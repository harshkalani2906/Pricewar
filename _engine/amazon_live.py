"""
AMAZON LIVE CHECK - is every Nat Habit ASIN live (deliverable) at each pincode?

Separate from Price War: own inputs, own history, own tab on the dashboard ("Amazon live").
Runs 2 times a day (SCHEDULE DAILY RUN.bat) or from the menu of RUN PRICE TRACKER.bat.

  1_Input\\Amazon ASIN List.xlsx      nh_sku | ASIN            (every ASIN to check)
  1_Input\\Amazon Live Pincodes.xlsx  Pincode | City           (10 pincodes, 2-3 per metro)

Uses the SLA Tracker v2 Amazon reader (direct + browser fallback), which opens each ASIN at
each pincode and reads: deliverable (with delivery date) / not serviceable / out of stock.

Output
  2_Output\\amazon_live\\amazon_live_history.csv   every check, kept 30 days (dashboard reads it)
  2_Output\\amazon_live\\Amazon_Live_DD-MM-YY-HH-MM.xlsx   one Excel per run, kept 7 days
"""
from __future__ import annotations

import csv
import datetime as dt
import glob
import importlib.util
import os
import re
import time

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(HERE)
IN_DIR = os.path.join(ROOT, "1_Input")
ASIN_FILE = os.path.join(IN_DIR, "Amazon ASIN List.xlsx")
PIN_FILE = os.path.join(IN_DIR, "Amazon Live Pincodes.xlsx")
OUT = os.path.join(ROOT, "2_Output", "amazon_live")
HIST = os.path.join(OUT, "amazon_live_history.csv")
COLS = ["Run Time", "ASIN", "NH SKU", "Pincode", "City", "Status", "Delivery", "TAT (days)",
        "Fastest", "Price", "Seller", "Product Name", "Note"]
KEEP_DAYS, FILE_DAYS = 30, 7

# Default pincodes (used to create 1_Input\Amazon Live Pincodes.xlsx the first time)
DEFAULT_PINS = [("110059", "Delhi NCR", "West Delhi"), ("110017", "Delhi NCR", "South Delhi"),
                ("122001", "Delhi NCR", "Gurugram"), ("400101", "Mumbai", "Kandivali"),
                ("400050", "Mumbai", "Bandra"), ("400703", "Mumbai", "Navi Mumbai (Vashi)"),
                ("560076", "Bengaluru", "Bannerghatta Rd"), ("560037", "Bengaluru", "Marathahalli"),
                ("500084", "Hyderabad", "Kondapur"), ("500081", "Hyderabad", "Madhapur / HITEC City")]


def _rows(path):
    import openpyxl
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    rows = list(wb.worksheets[0].iter_rows(values_only=True))
    wb.close()
    return rows


def _key(s):
    return re.sub(r"[^a-z]", "", str(s or "").lower())


def read_asins(log):
    """[(asin, nh_sku)] in file order, duplicates removed."""
    if not os.path.exists(ASIN_FILE):
        raise SystemExit(f"Missing {ASIN_FILE}")
    rows = _rows(ASIN_FILE)
    head = [_key(h) for h in rows[0]]
    ai = next((i for i, h in enumerate(head) if h in ("asin", "channelid", "id")), 1)
    si = next((i for i, h in enumerate(head) if "sku" in h), 0)
    out, seen = [], set()
    for r in rows[1:]:
        if not r or ai >= len(r) or not r[ai]:
            continue
        m = re.search(r"(?<![A-Z0-9])(B0[A-Z0-9]{8}|\d{9}[\dX])(?![A-Z0-9])", str(r[ai]).strip().upper())
        if not m or m.group(1) in seen:
            continue
        seen.add(m.group(1))
        sku = str(r[si] or "").strip() if si < len(r) else ""
        out.append((m.group(1), sku[3:] if sku.upper().startswith("BL-") else sku))
    log(f"Amazon ASIN List: {len(out)} ASIN(s)")
    return out


def make_pin_file():
    import openpyxl
    from openpyxl.styles import Font, PatternFill
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Pincodes"
    ws.append(["Pincode", "City", "Area"])
    for c in ws[1]:
        c.font, c.fill = Font(bold=True, color="FFFFFF"), PatternFill("solid", fgColor="1F2937")
    for p in DEFAULT_PINS:
        ws.append(list(p))
    for col, w in zip("ABC", (12, 14, 26)):
        ws.column_dimensions[col].width = w
    h = wb.create_sheet("How to fill")
    for line in ("Pincodes for the AMAZON LIVE check (separate from Price War).",
                 "One row per pincode. City groups the columns on the dashboard.",
                 "Keep it around 10: every ASIN is checked at every pincode, 2 times a day."):
        h.append([line])
    os.makedirs(IN_DIR, exist_ok=True)
    wb.save(PIN_FILE)


def read_pins(log):
    if not os.path.exists(PIN_FILE):
        make_pin_file()
        log(f"Created {os.path.relpath(PIN_FILE, ROOT)} with 10 pincodes")
    rows = _rows(PIN_FILE)
    head = [_key(h) for h in rows[0]]
    pi = head.index("pincode") if "pincode" in head else 0
    ci = head.index("city") if "city" in head else 1
    out = []
    for r in rows[1:]:
        p = re.sub(r"\D", "", str((r or [None])[pi] or "").split(".")[0])
        if len(p) == 6 and p not in [x[0] for x in out]:
            out.append((p, str(r[ci] or "").strip() if ci < len(r) else ""))
    log(f"Amazon Live Pincodes: {len(out)} pincode(s)")
    return out


def _sla_amazon():
    """The SLA Tracker v2 Amazon reader (..\\SLA TRACKER\\SLA Tracker v2\\_engine\\channels\\amazon.py)."""
    ps = os.path.dirname(ROOT)
    for pat in ("SLA Tracker v2", os.path.join("*", "SLA Tracker v2"), os.path.join("*", "*", "SLA Tracker v2")):
        for d in glob.glob(os.path.join(ps, pat)):
            f = os.path.join(d, "_engine", "channels", "amazon.py")
            if os.path.isfile(f):
                spec = importlib.util.spec_from_file_location("sla_amazon_live", f)
                mod = importlib.util.module_from_spec(spec)
                spec.loader.exec_module(mod)
                return mod
    raise SystemExit("SLA Tracker v2 not found next to the QC Price Tracker folder (needed for Amazon)")


def names_from_master():
    """{ASIN: product name} from 1_Input/Product Master.xlsx (so Amazon titles need not be fetched)."""
    try:
        import inputs as IN
        m = IN.read_master(os.path.join(IN_DIR, "Product Master.xlsx"), lambda *a: None, [])
        return {cid: d.get("name") or "" for (k, cid), d in m.items() if k == "amazon"}
    except Exception:
        return {}


def fast_read(mod, ctx, jobs, n_pins, names, log, api=True, per=15):
    """FAST: every pincode at the same time, 15 ASINs at once per pincode, and no extra page per
    ASIN for its title (names come from the Product Master). Direct method first; whatever Amazon
    refuses goes through the hidden browser."""
    st = ctx.settings
    st["sessions"] = min(10, max(1, n_pins))
    st["per_session"] = per
    st.update(api_sessions=min(10, max(1, n_pins)), api_per_session=8)
    left = list(jobs)
    if api:
        try:
            import curl_cffi.requests  # noqa: F401
            runner = mod._ApiRunner(jobs, ctx)
            runner.main()
            left = [j for j in jobs if j not in runner.emitted]
        except Exception as e:
            log(f"  direct method not used ({str(e).splitlines()[0][:100]})")
    if left:
        info = {a: {"name": names.get(a) or "-", "brand": "Nat Habit"} for a in {a for a, _ in left}}
        log(f"  reading {len(left)} check(s) in the hidden browser: {st['sessions']} pincodes at once, "
            f"{st['per_session']} ASINs at once each")
        mod._drive_browser(mod._Runner(left, ctx, info))


def status_of(row):
    st = row.get("Status") or "Error"
    if st == "Deliverable":
        return "Live"
    if st == "Not serviceable":
        return "Not deliverable"
    if st == "Out of stock":
        return "Out of stock"
    if "404" in str(row.get("Note") or ""):
        return "ASIN not found"
    return "Not read"


def run(log=print):
    import threading
    t0 = time.time()
    run_time = dt.datetime.now().replace(second=0, microsecond=0)
    asins = read_asins(log)
    pins = read_pins(log)
    city = dict(pins)
    mod = _sla_amazon()
    from marketplaces import _SlaCtx                       # same context object Price War uses
    ctx = _SlaCtx(mod, "amazon_live", log)
    jobs = [(a, p) for p, _ in pins for a in [x[0] for x in asins]]
    log(f"=== Amazon live check: {len(asins)} ASIN(s) x {len(pins)} pincode(s) = {len(jobs)} checks ===")
    fast_read(mod, ctx, jobs, len(pins), names_from_master(), log)
    got = {}
    for r in ctx.rows:
        got[(str(r.get("PID")), str(r.get("Pincode")))] = r
    redo = [j for j in jobs if status_of(got.get(j) or {}) == "Not read"]
    if redo and len(redo) < len(jobs) * 0.5:                  # second, gentler pass for the few not read
        log(f"  {len(redo)} check(s) not read - reading them again")
        ctx.rows = []
        fast_read(mod, ctx, redo, 4, names_from_master(), log, api=False, per=6)
        for r in ctx.rows:
            k = (str(r.get("PID")), str(r.get("Pincode")))
            if status_of(r) != "Not read":
                got[k] = r
    sku = dict(asins)
    names = names_from_master()
    rows, n_live = [], 0
    for p, _ in pins:
        for a, _s in asins:
            r = got.get((a, p)) or {"Status": "Error", "Note": "no result"}
            st = status_of(r)
            n_live += st == "Live"
            rows.append({"Run Time": run_time.strftime("%Y-%m-%d %H:%M"), "ASIN": a, "NH SKU": sku.get(a, ""),
                         "Pincode": p, "City": city.get(p, ""), "Status": st,
                         "Delivery": r.get("Delivery Date") or "", "TAT (days)": r.get("TAT (days)"),
                         "Fastest": r.get("Fastest Delivery") or "", "Price": r.get("Price (Rs)"),
                         "Seller": r.get("Seller") or "",
                         "Product Name": (r.get("Product Name") if r.get("Product Name") not in (None, "-") else "") or names.get(a, ""),
                         "Note": r.get("Note") or ""})
    save(rows, run_time, log)
    nr = sum(1 for r in rows if r["Status"] == "Not read")
    log(f"Amazon live check done in {(time.time() - t0) / 60:.1f} min: {n_live} of {len(rows)} live"
        + (f", {nr} not read" if nr else ""))
    return rows


def save(rows, run_time, log):
    os.makedirs(OUT, exist_ok=True)
    old = []
    if os.path.exists(HIST):
        with open(HIST, encoding="utf-8-sig") as fh:
            old = list(csv.DictReader(fh))
    cut = (dt.datetime.now() - dt.timedelta(days=KEEP_DAYS)).strftime("%Y-%m-%d %H:%M")
    keep = [r for r in old if (r.get("Run Time") or "") >= cut] + rows
    tmp = HIST + ".tmp"
    with open(tmp, "w", newline="", encoding="utf-8-sig") as fh:
        w = csv.DictWriter(fh, fieldnames=COLS, extrasaction="ignore")
        w.writeheader()
        w.writerows(keep)
    os.replace(tmp, HIST)
    # one Excel per run (kept 7 days)
    try:
        import openpyxl
        from openpyxl.styles import Font, PatternFill
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "Amazon live"
        ws.append(COLS)
        fill = {"Live": "D9F2D9", "Not deliverable": "F8D0D0", "Out of stock": "E5E5E5",
                "ASIN not found": "F3C6E8", "Not read": "FFF4CC"}
        for r in rows:
            ws.append([r.get(c) for c in COLS])
            f = fill.get(r["Status"])
            if f:
                ws.cell(ws.max_row, 6).fill = PatternFill("solid", fgColor=f)
        for c in ws[1]:
            c.font, c.fill = Font(bold=True, color="FFFFFF"), PatternFill("solid", fgColor="1F2937")
        ws.auto_filter.ref = ws.dimensions
        ws.freeze_panes = "A2"
        for col, wd in zip("ABCDEFGHIJKLM", (17, 13, 16, 9, 12, 15, 16, 9, 16, 9, 24, 40, 30)):
            ws.column_dimensions[col].width = wd
        path = os.path.join(OUT, f"Amazon_Live_{run_time:%d-%m-%y-%H-%M}.xlsx")
        wb.save(path)
        log(f"Saved {os.path.relpath(path, ROOT)}")
    except Exception as e:
        log(f"Excel not saved: {e}")
    lim = time.time() - FILE_DAYS * 86400
    for f in glob.glob(os.path.join(OUT, "Amazon_Live_*.xlsx")):
        try:
            if os.path.getmtime(f) < lim:
                os.remove(f)
        except OSError:
            pass


SALES_FILES = ("Amazon SKU Sales.csv", "Amazon SKU Sales.xlsx")


def read_sales():
    """{NH SKU: average monthly Amazon sales (Rs, last 3 months)} from 1_Input/Amazon SKU Sales.csv
    (the 'sku-analysis-data' export: SKU Code | ... | Revenue - Last 3 Month | Revenue - Last Month ...)."""
    for fn in SALES_FILES:
        path = os.path.join(IN_DIR, fn)
        if not os.path.exists(path):
            continue
        if path.endswith(".csv"):
            with open(path, encoding="utf-8-sig") as fh:
                rows = list(csv.reader(fh))
        else:
            rows = [list(r) for r in _rows(path)]
        head = [re.sub(r"[^a-z0-9]", "", str(h or "").lower()) for h in rows[0]]
        si = next((i for i, h in enumerate(head) if h in ("skucode", "nhsku", "sku")), None)
        col = next((i for i, h in enumerate(head) if h in ("revenuelast3month", "revenuelast3months")), None)
        if col is None:
            col = next((i for i, h in enumerate(head) if h == "revenuelastmonth"), None)
        if si is None or col is None:
            continue
        out = {}
        for r in rows[1:]:
            try:
                sku = str(r[si]).strip()
                out[sku[3:] if sku.upper().startswith("BL-") else sku] = float(str(r[col]).replace(",", "") or 0)
            except (ValueError, IndexError):
                pass
        return out
    return {}


def for_dashboard(names=None):
    """Compact data for the dashboard's Amazon live tab.
    {times, pins:[{pin, city}], asins:[{a, sku, n}], st:{time: "LNOX-?" string, one char per asin x pin},
     last: {"asin|pin": [delivery, price, seller]} for the newest run}"""
    if not os.path.exists(HIST):
        return None
    with open(HIST, encoding="utf-8-sig") as fh:
        rows = list(csv.DictReader(fh))
    if not rows:
        return None
    times = sorted({r["Run Time"] for r in rows})
    pins, asins = {}, {}
    for r in rows:
        pins.setdefault(r["Pincode"], r["City"])
        d = asins.setdefault(r["ASIN"], {"a": r["ASIN"], "sku": r["NH SKU"], "n": ""})
        if r["Product Name"] and not d["n"]:
            d["n"] = r["Product Name"][:90]
    dp = [x[0] for x in DEFAULT_PINS]
    order = [p for p in dp if p in pins] + sorted(p for p in pins if p not in dp)
    try:                                                     # the order of the pincode file, if any
        if os.path.exists(PIN_FILE):
            fp = [p for p, _ in read_pins(lambda *a: None)]
            order = [p for p in fp if p in pins] + [p for p in order if p not in fp]
    except Exception:
        pass
    alist = list(asins.values())
    ai = {d["a"]: i for i, d in enumerate(alist)}
    pi = {p: i for i, p in enumerate(order)}
    code = {"Live": "L", "Not deliverable": "N", "Out of stock": "O", "ASIN not found": "X", "Not read": "?"}
    st = {t: ["-"] * (len(alist) * len(order)) for t in times}
    last = {}
    for r in rows:
        k = ai[r["ASIN"]] * len(order) + pi[r["Pincode"]]
        st[r["Run Time"]][k] = code.get(r["Status"], "?")
    for r in rows:
        if r["Run Time"] == times[-1]:
            last[r["ASIN"] + "|" + r["Pincode"]] = [r["Delivery"], r["Price"], r["Seller"][:40]]
    sales = read_sales()
    # only the sales RANK goes to the dashboard (1 = best seller) - no sales numbers on the page
    order_ = sorted((v, k) for k, v in sales.items() if v > 0)
    rank = {k: i for i, (v, k) in enumerate(sorted(order_, reverse=True), 1)}
    for d in alist:
        if d["sku"] in rank:
            d["rk"] = rank[d["sku"]]
    if names:
        for d in alist:
            if not d["n"]:
                d["n"] = names.get(d["sku"], "")
    return {"times": times, "pins": [{"pin": p, "city": pins[p]} for p in order], "asins": alist,
            "st": {t: "".join(v) for t, v in st.items()}, "last": last}
