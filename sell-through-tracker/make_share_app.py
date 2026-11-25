"""Package the latest shared tracker page as a stand-alone Windows app colleagues can run without Python.

Run after make_share.py:   python make_share_app.py
Output: Shared/Sell-through Tracker <date>.exe  (one file; double-click to open the tracker in its own window)

Needs (on THIS machine only): pip install pyinstaller pywebview
"""
import re
import shutil
import subprocess
import sys
import tempfile
from pathlib import Path

HERE = Path(__file__).resolve().parent
SHARED = Path.home() / "Claude Projects" / "Tradeplan Reports" / "Christmas Decor Tracker" / "Shared"
pages = sorted(SHARED.glob("Tradeplan Sell-through Tracker *.html"), key=lambda p: p.stat().st_mtime)
if not pages:
    sys.exit("No shared page yet - run make_share.py first.")
page = pages[-1]
stamp = re.search(r"Tracker (.+)\.html$", page.name).group(1)
name = f"Sell-through Tracker {stamp}"

with tempfile.TemporaryDirectory() as tmp:
    tmp = Path(tmp)
    shutil.copy(page, tmp / "tracker.html")
    (tmp / "stamp.txt").write_text(stamp, encoding="utf-8")
    sep = ";"
    cmd = [sys.executable, "-m", "PyInstaller", "--noconfirm", "--clean", "--onefile", "--windowed",
           "--name", name, "--icon", str(HERE / "tracker.ico"),
           "--add-data", f"{tmp / 'tracker.html'}{sep}.", "--add-data", f"{tmp / 'stamp.txt'}{sep}.",
           "--add-data", f"{HERE / 'tracker.ico'}{sep}.",
           "--distpath", str(SHARED), "--workpath", str(tmp / "build"), "--specpath", str(tmp),
           str(HERE / "share_viewer.pyw")]
    r = subprocess.run(cmd, capture_output=True, text=True)
    if r.returncode:
        print(r.stderr[-3000:])
        sys.exit("PyInstaller failed")
exe = SHARED / f"{name}.exe"
print(f"saved {exe.name}: {exe.stat().st_size / 1e6:.1f} MB (from {page.name})")
