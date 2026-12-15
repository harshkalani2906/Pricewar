"""
"Check price now" listener - runs all the time on the spare laptop (started by SCHEDULE DAILY RUN.bat).

The dashboard (from any laptop / phone) sends a request through the same free message server the
"watching" counter uses. This script receives it, checks the request is valid (only known channel
names and Top 10 / 20 / 50), runs the tracker for just those channels + SKUs, and sends the status
back so the dashboard can show: queued -> running -> done.

Only one check at a time. A new request while one is running is added to the next run.
Log: 2_Output\\_Logs\\check_now.txt
"""
from __future__ import annotations

import datetime as dt
import json
import os
import re
import subprocess
import sys
import threading
import time

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(HERE)
LOG = os.path.join(ROOT, "2_Output", "_Logs", "check_now.txt")
LOCK = os.path.join(HERE, "state", "run.lock")
ALIVE = os.path.join(HERE, "state", "listener.alive")     # touched every minute - the tracker starts us if it goes stale

BROKER, PORT = "broker.hivemq.com", 8884
if os.environ.get("PW_BROKER"):                       # testing only, e.g. localhost:8888
    BROKER, PORT = os.environ["PW_BROKER"].split(":")[0], int(os.environ["PW_BROKER"].split(":")[1])
BASE = "nathabit/pricewar-7f3k2q/"
T_CHECK, T_STATUS, T_LAPTOP = BASE + "check", BASE + "status", BASE + "laptop"
T_WATCH, T_VIEWERS = BASE + "watching", BASE + "viewers"
VIEW_LOG = os.path.join(ROOT, "2_Output", "viewers", "dashboard_viewers.csv")
VIEW_DAYS = 30

CHANNELS = ["amazon", "amazonnow", "flipkart", "myntra", "nykaa", "firstcry",
            "blinkit", "zepto", "instamart", "bigbasket", "fkminutes"]
TIERS = ["top10", "top20", "top50"]
MIN_GAP = 120            # seconds between two checks started from the dashboard
START = time.time()


def log(msg):
    line = f"[{dt.datetime.now():%d-%m %H:%M:%S}] {msg}"
    print(line, flush=True)
    try:
        os.makedirs(os.path.dirname(LOG), exist_ok=True)
        with open(LOG, "a", encoding="utf-8") as fh:
            fh.write(line + "\n")
    except OSError:
        pass


def need_paho():
    try:
        import paho.mqtt.client  # noqa: F401
    except ImportError:
        log("installing paho-mqtt (once)")
        subprocess.call([sys.executable, "-m", "pip", "install", "--quiet", "paho-mqtt"])
    import paho.mqtt.client as mqtt
    return mqtt


class Listener:
    def __init__(self):
        self.mqtt = need_paho()
        self.lock = threading.Lock()
        self.pending = None          # {"ch": set, "tier": str, "ids": [request ids]}
        self.visits = {}             # open dashboards: id -> {name, dev, start, last}
        self.running = None
        self.last_start = 0.0
        self.wake = threading.Event()
        try:
            self.c = self.mqtt.Client(self.mqtt.CallbackAPIVersion.VERSION2,
                                      client_id=f"pw_laptop_{os.getpid()}", transport="websockets")
        except AttributeError:       # paho-mqtt 1.x
            self.c = self.mqtt.Client(client_id=f"pw_laptop_{os.getpid()}", transport="websockets")
        self.c.ws_set_options(path="/mqtt")
        if not os.environ.get("PW_BROKER"):
            self.c.tls_set()
        self.c.will_set(T_LAPTOP, json.dumps({"online": False}), retain=True)
        self.c.on_connect = self.on_connect
        self.c.on_message = self.on_message
        self.c.reconnect_delay_set(5, 120)

    # ---- messages ------------------------------------------------------
    def status(self, **kw):
        kw["at"] = dt.datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        try:
            self.c.publish(T_STATUS, json.dumps(kw), retain=True)
        except Exception:
            pass

    def heartbeat(self):
        try:
            os.makedirs(os.path.dirname(ALIVE), exist_ok=True)
            with open(ALIVE, "w") as fh:
                fh.write(f"{os.getpid()}|{START}")      # the tracker restarts us when this file's code is newer
        except OSError:
            pass
        busy = os.path.exists(LOCK) and time.time() - os.path.getmtime(LOCK) < 3600
        try:
            self.c.publish(T_LAPTOP, json.dumps({"online": True, "busy": busy, "at": int(time.time() * 1000)}), retain=True)
        except Exception:
            pass

    def on_connect(self, client, userdata, *rest):
        log("connected to the message server - waiting for 'Check price now' requests")
        client.subscribe(T_CHECK)
        client.subscribe(T_WATCH)
        self.heartbeat()

    # ---- who is watching the dashboard ---------------------------------
    # every open dashboard pings {id, n: name, d: device} every 15 s and {id, bye: 1} when closed.
    # A visit is logged when it ends (bye, or no ping for 60 s) to 2_Output\viewers\dashboard_viewers.csv
    def on_watch(self, d):
        vid = str(d.get("id") or "")
        if not re.fullmatch(r"[a-z0-9]{4,16}", vid):
            return
        name = re.sub(r"[^\w .@&()+-]", "", str(d.get("n") or ""))[:60].strip().lower()
        if name and not re.fullmatch(r"[a-z0-9._%+-]+@nathabit\.in", name):
            name = ""                                         # only Nat Habit emails are logged by name
        dev = "Mobile" if d.get("d") == "m" else "Computer"
        now = time.time()
        with self.lock:
            v = self.visits.setdefault(vid, {"name": name or "Guest", "dev": dev, "start": now, "last": now})
            v["last"] = now
            if name and (name != "Guest" or v["name"] == "Guest"):
                v["name"] = name                              # a real name always wins over "Guest"
            ended = d.get("bye")
        if ended:
            self.close_visit(vid)

    def close_visit(self, vid):
        with self.lock:
            v = self.visits.pop(vid, None)
        if not v:
            return
        mins = max(0.1, (v["last"] - v["start"]) / 60)
        row = [dt.datetime.fromtimestamp(v["start"]).strftime("%Y-%m-%d"), v["name"], v["dev"],
               dt.datetime.fromtimestamp(v["start"]).strftime("%H:%M"),
               dt.datetime.fromtimestamp(v["last"]).strftime("%H:%M"), round(mins, 1)]
        try:
            import csv
            os.makedirs(os.path.dirname(VIEW_LOG), exist_ok=True)
            new = not os.path.exists(VIEW_LOG)
            with open(VIEW_LOG, "a", newline="", encoding="utf-8-sig") as fh:
                w = csv.writer(fh)
                if new:
                    w.writerow(["Date", "Name", "Device", "Opened", "Closed", "Minutes"])
                w.writerow(row)
        except Exception as e:
            log(f"viewer log not written: {e}")
        self.publish_viewers()

    def publish_viewers(self):
        """Last 30 days per person (visits, minutes, last seen) -> retained message the dashboard shows."""
        try:
            import csv
            rows = []
            if os.path.exists(VIEW_LOG):
                with open(VIEW_LOG, encoding="utf-8-sig") as fh:
                    rows = list(csv.DictReader(fh))
            cut = (dt.date.today() - dt.timedelta(days=VIEW_DAYS)).isoformat()
            keep = [r for r in rows if r["Date"] >= cut]
            if len(keep) != len(rows):                       # older than 30 days -> deleted
                with open(VIEW_LOG, "w", newline="", encoding="utf-8-sig") as fh:
                    w = csv.DictWriter(fh, fieldnames=["Date", "Name", "Device", "Opened", "Closed", "Minutes"])
                    w.writeheader()
                    w.writerows(keep)
            per = {}
            for r in keep:
                p = per.setdefault(r["Name"], {"n": r["Name"], "v": 0, "m": 0.0, "last": "", "today": 0})
                p["v"] += 1
                p["m"] += float(r["Minutes"] or 0)
                p["last"] = max(p["last"], r["Date"] + " " + r["Closed"])
                p["today"] += r["Date"] == dt.date.today().isoformat()
            out = sorted(per.values(), key=lambda x: x["last"], reverse=True)[:60]
            for p in out:
                p["m"] = round(p["m"])
                if "@" in p["n"]:                             # the page shows names, not email ids
                    p["n"] = " ".join(w.capitalize() for w in re.split(r"[._-]+", p["n"].split("@")[0]) if w)
            self.c.publish(T_VIEWERS, json.dumps({"at": dt.datetime.now().strftime("%Y-%m-%d %H:%M"), "people": out}), retain=True)
        except Exception as e:
            log(f"viewer summary not sent: {e}")

    def sweep_visits(self):
        now = time.time()
        with self.lock:
            gone = [k for k, v in self.visits.items() if now - v["last"] > 60]
        for k in gone:
            self.close_visit(k)

    def on_message(self, client, userdata, msg):
        if msg.topic == T_WATCH:
            try:
                self.on_watch(json.loads(msg.payload.decode("utf-8")))
            except Exception:
                pass
            return
        try:
            d = json.loads(msg.payload.decode("utf-8"))
        except Exception:
            return
        rid = str(d.get("id") or "")
        if not re.fullmatch(r"[a-z0-9]{4,16}", rid):
            return
        ch = [c for c in (d.get("ch") or []) if c in CHANNELS]           # only known names, nothing else
        tier = d.get("tier") if d.get("tier") in TIERS else None
        if not ch or not tier:
            self.status(id=rid, state="rejected", msg="pick at least one platform and Top 10 / 20 / 50")
            return
        with self.lock:
            if self.pending:                                              # merge into the next run
                self.pending["ch"] |= set(ch)
                self.pending["tier"] = max(self.pending["tier"], tier, key=TIERS.index)
                self.pending["ids"].append(rid)
            else:
                self.pending = {"ch": set(ch), "tier": tier, "ids": [rid]}
            ahead = self.running is not None
        log(f"request {rid}: {', '.join(ch)} - {tier}")
        self.status(id=rid, state="queued",
                    msg="waiting for the check that is running now" if ahead else "starting in a moment")
        self.wake.set()

    # ---- runs ----------------------------------------------------------
    def worker(self):
        while True:
            self.wake.wait(30)
            self.wake.clear()
            with self.lock:
                job = self.pending
            if not job:
                continue
            gap = MIN_GAP - (time.time() - self.last_start)
            if gap > 0:
                time.sleep(gap)
            # a scheduled run is going: wait for it (the tracker allows one run at a time)
            waited = 0
            while os.path.exists(LOCK) and time.time() - os.path.getmtime(LOCK) < 3600 and waited < 3 * 3600:
                if waited % 60 == 0:
                    for rid in job["ids"]:
                        self.status(id=rid, state="queued", msg="the automatic check is running - yours starts right after it")
                time.sleep(15)
                waited += 15
            with self.lock:
                job, self.pending = self.pending, None
                self.running = job
            self.run(job)
            with self.lock:
                self.running = None

    # ---- progress --------------------------------------------------------
    QC = ["blinkit", "zepto", "instamart", "bigbasket", "fkminutes"]
    MP = ["amazon", "amazonnow", "flipkart", "myntra", "nykaa", "firstcry"]
    NAMES = {"amazon": "Amazon", "amazonnow": "Amazon Now", "flipkart": "Flipkart", "myntra": "Myntra",
             "nykaa": "Nykaa", "firstcry": "FirstCry", "blinkit": "Blinkit", "zepto": "Zepto",
             "instamart": "Instamart", "bigbasket": "BigBasket", "fkminutes": "FK Minutes"}
    TIMES = os.path.join(HERE, "state", "check_now_times.json")

    def expected(self, n_units, tier):
        """Minutes a check usually takes (from earlier checks), else a safe guess."""
        try:
            with open(self.TIMES, encoding="utf-8") as fh:
                past = json.load(fh)
            same = [x["mins"] for x in past if x["tier"] == tier] or [x["mins"] for x in past]
            if same:
                return max(1.0, sum(same[-5:]) / len(same[-5:]))
        except Exception:
            pass
        return 3.0 + 0.5 * n_units + {"top10": 0, "top20": 0.5, "top50": 1.5}.get(tier, 1)

    def remember(self, tier, mins):
        try:
            past = []
            if os.path.exists(self.TIMES):
                with open(self.TIMES, encoding="utf-8") as fh:
                    past = json.load(fh)
            past = (past + [{"tier": tier, "mins": round(mins, 2)}])[-20:]
            with open(self.TIMES, "w", encoding="utf-8") as fh:
                json.dump(past, fh)
        except Exception:
            pass

    def run(self, job):
        ch, tier = sorted(job["ch"], key=CHANNELS.index), job["tier"]
        self.last_start = time.time()
        t0 = time.time()
        log(f"running: {', '.join(ch)} - {tier}")
        # the tracker checks each QC app + the marketplaces (together) as separate parts, at the same time
        mp = [c for c in ch if c in self.MP]
        units = [(c, self.NAMES[c]) for c in ch if c in self.QC]
        if mp:
            units.append(("mp", ", ".join(self.NAMES[c] for c in mp)))
        exp = self.expected(len(units), tier) * 60
        parts = os.path.join(ROOT, "2_Output", "_Logs", "_parts")

        def progress(final=False):
            done = []
            for u, _ in units:
                f = os.path.join(parts, f"{u}.json")
                done.append(os.path.exists(f) and os.path.getmtime(f) > t0)
            el = time.time() - t0
            by_time = min(0.92, el / exp * 0.92)
            by_parts = (sum(done) / len(units)) * 0.9 if len(units) > 1 else 0
            pct = 100 if final else int(round(max(by_time, by_parts) * 100))
            phase = ("saving the results and updating the dashboard" if len(units) > 1 and all(done)
                     else "checking prices now")
            left = max(0, exp - el)
            return dict(pct=pct, units=[{"n": n, "done": bool(d)} for (u, n), d in zip(units, done)],
                        left=int(left), msg=phase)

        def send(state, **kw):
            for rid in job["ids"]:
                self.status(id=rid, state=state, ch=ch, tier=tier, started=int(t0 * 1000), **kw)

        send("running", **progress())
        cmd = [sys.executable, os.path.join(HERE, "qc_price_tracker.py"), "--only", ",".join(ch), "--tier", tier]
        env = dict(os.environ, PYTHONIOENCODING="utf-8")
        code = -1
        try:
            with open(os.path.join(ROOT, "2_Output", "_Logs", "last_check_now_run.txt"), "w", encoding="utf-8") as out:
                p = subprocess.Popen(cmd, cwd=ROOT, stdin=subprocess.DEVNULL, stdout=out, stderr=subprocess.STDOUT,
                                     env=env, creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0))
                while True:
                    try:
                        code = p.wait(timeout=5)
                        break
                    except subprocess.TimeoutExpired:
                        if time.time() - t0 > 3 * 3600:
                            p.kill()
                            break
                        send("running", **progress())
        except Exception as e:
            log(f"run failed: {e}")
        mins = (time.time() - t0) / 60
        ok = code == 0
        if ok:
            self.remember(tier, mins)
        log(f"finished ({'ok' if ok else 'error ' + str(code)}) in {mins:.1f} min")
        fin = progress(final=True)
        if ok:
            for u in fin["units"]:
                u["done"] = True
        else:
            fin["pct"] = 0
        fin.pop("msg", None)
        send("done" if ok else "failed", mins=round(mins, 1), **fin,
             msg=("done - the dashboard on GitHub updates in 2-5 minutes" if ok
                  else "the check stopped with an error - see 2_Output\\_Logs\\last_check_now_run.txt"))

    def main(self):
        self.heartbeat()
        threading.Thread(target=self.worker, daemon=True).start()

        def beat():
            n = 0
            while True:
                time.sleep(30)
                self.sweep_visits()
                n += 1
                if n % 2 == 0:
                    self.heartbeat()
                if n == 2 or n % 20 == 0:
                    self.publish_viewers()
        threading.Thread(target=beat, daemon=True).start()
        while True:
            try:
                self.c.connect(BROKER, PORT, keepalive=60)
                self.c.loop_forever(retry_first_connection=True)
            except Exception as e:
                log(f"message server not reachable ({e}) - trying again in 60 s")
                time.sleep(60)


if __name__ == "__main__":
    Listener().main()
