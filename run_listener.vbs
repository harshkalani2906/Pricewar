' Starts the "Check price now" listener with no window (started by Windows at log-on).
Set sh = CreateObject("WScript.Shell")
dir = CreateObject("Scripting.FileSystemObject").GetParentFolderName(WScript.ScriptFullName)
sh.CurrentDirectory = dir
sh.Environment("PROCESS")("PYTHONIOENCODING") = "utf-8"
sh.Run "python """ & dir & "\_engine\check_now_listener.py""", 0, False
