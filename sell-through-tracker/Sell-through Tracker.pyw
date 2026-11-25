"""Sell-through Tracker desktop app - opens the tracker in its own window (no browser, no console), the same way
as the Tradeplan app.

Double-click this file (or the Sell-through Tracker Desktop / Start-menu shortcut). It:
  1. runs tracker_server.py on a background thread (http://127.0.0.1:8767);
  2. opens a native window (pywebview -> Microsoft Edge WebView2), shows "Updating..." while it rebuilds the
     tracker from the latest Tradeplan data, Buying Report and Next L+ files, then shows the tracker;
  3. on close, stops the server with it.
Only one copy runs at a time: launching it again brings the open window to the front.
If "Run Tracker.bat" already has the tracker server running on :8767, the window just uses it.
The "Import Next L+ files" button works inside the window.

Needs: pip install pywebview   (the WebView2 runtime ships with Windows 11)
Log:   %LOCALAPPDATA%\\Sell-through Tracker\\tracker.log  (no console under pythonw)
"""
import ctypes
import os
import sys
import threading
import time
import traceback
import urllib.request
from pathlib import Path

APP_DIR = Path(__file__).resolve().parent
TITLE = "Sell-through Tracker"
APP_ID = "CharlesBentley.SellThroughTracker"   # groups the taskbar button under our icon, not Python's
ICON = APP_DIR / "tracker.ico"
HOME = Path(os.environ.get("LOCALAPPDATA", str(Path.home()))) / "Sell-through Tracker"
HOME.mkdir(parents=True, exist_ok=True)

# pythonw has no console: send print/tracebacks to a log file instead
if sys.stdout is None or sys.stderr is None or "pythonw" in Path(sys.executable).name.lower():
    log_file = HOME / "tracker.log"
    if log_file.exists() and log_file.stat().st_size > 1_000_000:
        log_file.write_text("\n".join(log_file.read_text(encoding="utf-8", errors="replace").splitlines()[-500:]) + "\n", encoding="utf-8")
    sys.stdout = sys.stderr = open(log_file, "a", encoding="utf-8", buffering=1)
print(f"\n=== Sell-through Tracker start {time.strftime('%Y-%m-%d %H:%M:%S')} ===")

user32 = ctypes.windll.user32


def message(text, title=TITLE, error=True):
    user32.MessageBoxW(None, text, title, 0x10 if error else 0x40)


# ---- single instance: a second launch just brings the open window forward ----
_mutex = ctypes.windll.kernel32.CreateMutexW(None, False, "Local\\SellThroughTrackerApp")
if ctypes.windll.kernel32.GetLastError() == 183:          # ERROR_ALREADY_EXISTS
    hwnd = user32.FindWindowW(None, TITLE)
    if hwnd:
        if user32.IsIconic(hwnd):
            user32.ShowWindow(hwnd, 9)                      # SW_RESTORE only if minimised (keeps it maximised)
        user32.SetForegroundWindow(hwnd)
    sys.exit(0)

try:
    ctypes.windll.shell32.SetCurrentProcessExplicitAppUserModelID(APP_ID)
except Exception:
    pass

try:
    import webview
except ImportError:
    message("The Sell-through Tracker needs the 'pywebview' package.\n\nOpen a command prompt and run:\n\n    pip install pywebview\n\n"
            "(or use Run Tracker.bat to open it in the browser meanwhile).")
    sys.exit(1)

sys.path.insert(0, str(APP_DIR))
os.chdir(APP_DIR)
import tracker_server as ts  # noqa: E402

URL = f"http://127.0.0.1:{ts.PORT}/"


def tracker_already_serving():
    try:
        with urllib.request.urlopen(URL + "api/status", timeout=2) as r:
            return b"sell-through-tracker" in r.read()
    except Exception:
        return False


httpd, external = None, False
try:
    httpd = ts.make_server()
    threading.Thread(target=httpd.serve_forever, name="tracker-server", daemon=True).start()
    print("server on", URL)
except OSError:
    if tracker_already_serving():
        external = True
        print("port busy - using the tracker server already running on", URL)
    else:
        message(f"Port {ts.PORT} is already in use by another program, so the Sell-through Tracker can't start.\n\n"
                "Close whatever is using it (or restart the PC) and try again.")
        sys.exit(1)

LOADING = """<!doctype html><html><head><meta charset="utf-8"><style>
body{margin:0;height:100vh;display:grid;place-items:center;background:#fcfcfb;font-family:Segoe UI,system-ui,sans-serif;color:#1f2a24}
.b{text-align:center}.t{font-size:20px;font-weight:600;color:#1e3a2f;margin-top:14px}.s{font-size:13px;color:#7a857f;margin-top:6px}
.sp{width:34px;height:34px;border:3px solid #e3eae6;border-top-color:#1e3a2f;border-radius:50%;margin:auto;animation:r 0.9s linear infinite}
@keyframes r{to{transform:rotate(360deg)}}</style></head><body><div class="b"><div class="sp"></div>
<div class="t">Sell-through Tracker</div><div class="s">Updating from the latest Tradeplan data&hellip;</div></div></body></html>"""


def start_up(window):
    """Background: rebuild from the latest data, then show the tracker (the last good version if the rebuild fails)."""
    try:
        res = ts.rebuild() if not external else dict(ok=True)
        if not res["ok"] and not ts.PAGE.exists():
            message("The tracker couldn't be built:\n\n" + "\n".join(res.get("log") or [res.get("error", "")])[-900:])
            window.destroy()
            return
        window.load_url(URL)
        if not res["ok"]:
            message("The tracker couldn't be updated, so it's showing the last good version.\n\n"
                    "Details are in %LOCALAPPDATA%\\Sell-through Tracker\\tracker.log", error=False)
    except Exception:
        traceback.print_exc()


# pywebview only allows the browser keys (F5 / Ctrl+R reload, Ctrl+F find, Ctrl +/- zoom) and the right-click
# Copy menu in its "debug" mode - so run in it, but keep the developer tools closed (F12 opens them).
webview.settings["OPEN_DEVTOOLS_IN_DEBUG"] = False
webview.settings["OPEN_EXTERNAL_LINKS_IN_BROWSER"] = True
os.environ.setdefault("PYWEBVIEW_LOG", "warning")

win = webview.create_window(TITLE, html=LOADING, width=1500, height=900, min_size=(1000, 650), maximized=True,
                            text_select=True, zoomable=True, background_color="#fcfcfb")

try:
    webview.start(start_up, win, private_mode=False, storage_path=str(HOME / "webview"),
                  icon=str(ICON) if ICON.exists() else None, debug=True)
except Exception:
    traceback.print_exc()
    message("The tracker's window couldn't open (see %LOCALAPPDATA%\\Sell-through Tracker\\tracker.log).\n\n"
            "Run Tracker.bat still opens it in the browser.")
finally:
    if httpd:
        httpd.shutdown()
    print("=== Sell-through Tracker closed ===")
