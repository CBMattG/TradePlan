"""Shared Sell-through Tracker viewer - the source of the stand-alone .exe that make_share_app.py builds.

The .exe carries its own Python and the day's shared tracker page inside it, so colleagues just double-click it:
no Python, no install, no network share needed. It opens the tracker in its own window (Microsoft Edge WebView2,
built into Windows 10/11), the same way as the full app, but read-only: a snapshot of the day it was made
(no rebuild, no Next L+ import).
"""
import ctypes
import os
import sys
from pathlib import Path

BUNDLE = Path(getattr(sys, "_MEIPASS", Path(__file__).resolve().parent))
PAGE = BUNDLE / "tracker.html"
STAMP = (BUNDLE / "stamp.txt").read_text(encoding="utf-8").strip() if (BUNDLE / "stamp.txt").exists() else ""
TITLE = f"Sell-through Tracker · {STAMP}" if STAMP else "Sell-through Tracker"
HOME = Path(os.environ.get("LOCALAPPDATA", str(Path.home()))) / "Sell-through Tracker (shared)"
HOME.mkdir(parents=True, exist_ok=True)
if sys.stdout is None or sys.stderr is None:
    sys.stdout = sys.stderr = open(HOME / "viewer.log", "a", encoding="utf-8", buffering=1)

user32 = ctypes.windll.user32


def message(text):
    user32.MessageBoxW(None, text, "Sell-through Tracker", 0x10)


# one window per snapshot: opening it again brings the open window forward
_mutex = ctypes.windll.kernel32.CreateMutexW(None, False, "Local\\SellThroughTrackerShared_" + STAMP.replace(" ", ""))
if ctypes.windll.kernel32.GetLastError() == 183:
    hwnd = user32.FindWindowW(None, TITLE)
    if hwnd:
        if user32.IsIconic(hwnd):
            user32.ShowWindow(hwnd, 9)
        user32.SetForegroundWindow(hwnd)
    sys.exit(0)
try:
    ctypes.windll.shell32.SetCurrentProcessExplicitAppUserModelID("CharlesBentley.SellThroughTracker.Shared")
except Exception:
    pass

import webview  # noqa: E402

webview.settings["OPEN_DEVTOOLS_IN_DEBUG"] = False
webview.settings["OPEN_EXTERNAL_LINKS_IN_BROWSER"] = True
os.environ.setdefault("PYWEBVIEW_LOG", "warning")

win = webview.create_window(TITLE, url=str(PAGE), width=1500, height=900, min_size=(1000, 650), maximized=True,
                            text_select=True, zoomable=True, background_color="#fcfcfb")
try:
    # debug=True only to allow F5 / Ctrl+F / zoom keys and right-click Copy; developer tools stay closed
    webview.start(private_mode=False, storage_path=str(HOME / "webview"), icon=str(BUNDLE / "tracker.ico"), debug=True)
except Exception as e:
    print(repr(e))
    message("The tracker's window couldn't open. It needs Microsoft Edge WebView2, which comes with Windows 10/11.\n\n"
            f"({e})")
