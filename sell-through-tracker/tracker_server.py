"""Local server for the Tradeplan sell-through tracker: serves the dashboard and lets its "Import Next L+ files"
button add Next's L+ reports, then rebuilds the tracker.

Normally started by the "Sell-through Tracker" Desktop shortcut (Sell-through Tracker.pyw, no console window), which
opens http://localhost:8767. "Run Tracker.bat" does the same with a console window, useful for seeing errors.

Imported files are checked (name, and the columns the build reads) and saved in "Next L+ imports\\". A rebuild
runs build_tracker.py, which also picks up the latest Tradeplan data, Buying Report and PIM export.
"Import product images" posts a PIM image export (SKU Images List layout) to /api/import-images: its images are
downloaded once and stored in "Embedded images.json" (embed_images.py) - builds only read that file.
The Tradeplan app's data is only ever read, never written.
"""
import io, json, re, subprocess, sys, threading, time, warnings
from datetime import datetime
from http.server import ThreadingHTTPServer, BaseHTTPRequestHandler
from pathlib import Path
from urllib.parse import urlparse, parse_qs
import openpyxl

HERE = Path(__file__).resolve().parent
PAGE = HERE / "Tradeplan Sell-through Tracker.html"
LP_DIR = HERE / "Next L+ imports"
PORT = 8767
MAX_BYTES = 30 * 1024 * 1024
KINDS = {   # file name pattern -> columns the build needs
    "weekly": (re.compile(r"BrandWeeklyStock_(\d\d)-(\d\d)-(\d\d) - (\d\d)-(\d\d)-(\d\d)\.(xlsx|csv)$", re.I),
               ["ProductStyle", "SupplierCode", "Sales", "Returns", "ClosingStockBalance"]),
    "daily": (re.compile(r"BrandDailySales(\d{4})(\d\d)(\d\d)\.(xlsx|csv)$", re.I),
              ["ProductStyle", "SupplierCode", "SaleUnits", "ReturnUnits", "VATExclusive", "SaleValue", "ReturnValue", "SubgroupDescription"]),
}
build_lock = threading.Lock()
image_lock = threading.Lock()
DATA = HERE.parent / "data"                   # the Tradeplan's data, read only (for which product codes to fetch)


def plan_codes():
    codes = set()
    for y in sorted(p.name for p in DATA.iterdir() if p.is_dir() and p.name.isdigit()) if DATA.exists() else []:
        try:
            codes |= {s["code"] for s in json.loads((DATA / y / "master.json").read_text(encoding="utf-8"))["skus"]}
        except Exception:
            pass
    return codes
last_seen = time.time()                       # last request, for the idle shutdown


def log(msg):
    sys.stdout.write("[%s] %s\n" % (datetime.now().strftime("%d/%m %H:%M:%S"), msg))
    sys.stdout.flush()


def python_exe():
    """python.exe for the build (pythonw has no console to print to)."""
    exe = Path(sys.executable)
    return str(exe.with_name("python.exe")) if exe.name.lower() == "pythonw.exe" and exe.with_name("python.exe").exists() else str(exe)


def rebuild():
    """Run build_tracker.py; returns dict(ok, log, lp, built). Never runs two at once."""
    if not build_lock.acquire(blocking=False):
        return dict(ok=False, error="A rebuild is already running.", busy=True)
    try:
        r = subprocess.run([python_exe(), "-X", "utf8", str(HERE / "build_tracker.py")], cwd=HERE, capture_output=True, text=True,
                           encoding="utf-8", timeout=600, creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0))
    except Exception as e:
        return dict(ok=False, error=f"Rebuild couldn't run: {e}", log=[])
    finally:
        build_lock.release()
    out = (r.stdout + r.stderr).strip().splitlines()
    res = dict(ok=r.returncode == 0, log=out[-12:], lp=next((x for x in out if x.startswith("L+ weekly:")), "")[:400],
               built=datetime.now().strftime("%d/%m/%Y %H:%M"))
    log("rebuild " + ("ok" if res["ok"] else "FAILED:\n  " + "\n  ".join(out[-8:])))
    return res


def check(name, data):
    """Return (kind, label, A63831 row count) or raise ValueError with a message for the user."""
    name = Path(name).name
    kind = next((k for k, (rx, _) in KINDS.items() if rx.search(name)), None)
    if not kind:
        raise ValueError(f"'{name}' isn't a Next L+ report name. Expected 'Charles Bentley_BrandWeeklyStock_dd-mm-yy - dd-mm-yy' "
                         "or 'Charles Bentley_BrandDailySalesYYYYMMDD', as .xlsx or .csv (as Next send them).")
    if name.lower().endswith(".csv"):
        import csv
        if data[:2] == b"PK":
            raise ValueError(f"'{name}' is an Excel file named .csv - save it as .xlsx and import that.")
        rows = list(csv.reader(data.decode("utf-8-sig", errors="replace").splitlines()))
        rows = [r for r in rows if r]
    else:
        if data[:2] != b"PK":
            raise ValueError(f"'{name}' isn't an Excel .xlsx file.")
        with warnings.catch_warnings():
            warnings.simplefilter("ignore")
            ws = openpyxl.load_workbook(io.BytesIO(data), read_only=True, data_only=True).worksheets[0]
            rows = list(ws.iter_rows(values_only=True))
    hdr = [str(c or "").strip() for c in rows[0]] if rows else []
    missing = [c for c in KINDS[kind][1] if c not in hdr]
    if missing:
        raise ValueError(f"'{name}' is missing column(s) {', '.join(missing)} - is it the right report?")
    si = hdr.index("SupplierCode")
    n = sum(1 for r in rows[1:] if str(r[si] or "").strip() == "A63831")
    g = KINDS[kind][0].search(name).groups()
    label = (f"weekly report {g[0]}/{g[1]}–{g[3]}/{g[4]}" if kind == "weekly" else f"daily report {g[2]}/{g[1]}/{g[0]}")
    return kind, label, n


def files_in_use():
    return [dict(name=f.name, saved=datetime.fromtimestamp(f.stat().st_mtime).strftime("%d/%m %H:%M"))
            for f in (sorted(x for x in LP_DIR.glob("*.*") if x.suffix.lower() in (".xlsx", ".csv")) if LP_DIR.exists() else [])]


class H(BaseHTTPRequestHandler):
    def _send(self, code, body, ctype="application/json"):
        b = body if isinstance(body, bytes) else json.dumps(body).encode()
        self.send_response(code)
        self.send_header("Content-Type", ctype)
        self.send_header("Cache-Control", "no-store")
        self.send_header("Content-Length", str(len(b)))
        self.end_headers()
        self.wfile.write(b)

    def log_message(self, fmt, *args):
        pass                                   # keep the log to imports and rebuilds

    def do_GET(self):
        global last_seen
        last_seen = time.time()
        path = urlparse(self.path).path
        if path in ("/", "/index.html"):
            if not PAGE.exists():
                return self._send(404, b"Tracker not built yet - run build_tracker.py", "text/plain")
            return self._send(200, PAGE.read_bytes(), "text/html; charset=utf-8")
        if path == "/api/status":
            return self._send(200, dict(ok=True, app="sell-through-tracker", imports=files_in_use()))
        self._send(404, dict(ok=False, error="not found"))

    def do_POST(self):
        global last_seen
        last_seen = time.time()
        u = urlparse(self.path)
        if u.path == "/api/import":
            name = (parse_qs(u.query).get("name") or [""])[0]
            size = int(self.headers.get("Content-Length") or 0)
            if not name or size <= 0 or size > MAX_BYTES:
                return self._send(400, dict(ok=False, error="No file received (or over 30 MB)."))
            data = self.rfile.read(size)
            try:
                kind, label, n = check(name, data)
            except Exception as e:
                return self._send(400, dict(ok=False, name=name, error=str(e) if isinstance(e, ValueError) else f"Couldn't read '{name}': {e}"))
            LP_DIR.mkdir(exist_ok=True)
            dest = LP_DIR / Path(name).name
            replaced = dest.exists()
            tmp = dest.with_suffix(".part")
            tmp.write_bytes(data)
            tmp.replace(dest)
            log(f"imported {dest.name} ({n} L+ rows{', replaced' if replaced else ''})")
            return self._send(200, dict(ok=True, name=dest.name, kind=kind, label=label, rows=n, replaced=replaced))
        if u.path == "/api/import-images":
            name = Path((parse_qs(u.query).get("name") or [""])[0]).name
            size = int(self.headers.get("Content-Length") or 0)
            if not name or size <= 0 or size > MAX_BYTES:
                return self._send(400, dict(ok=False, error="No file received (or over 30 MB)."))
            data = self.rfile.read(size)
            if data[:2] != b"PK":
                return self._send(400, dict(ok=False, name=name, error=f"'{name}' isn't an Excel .xlsx file."))
            if not image_lock.acquire(blocking=False):
                return self._send(409, dict(ok=False, error="An image import is already running."))
            try:
                import embed_images
                res = embed_images.embed(data, name, only=plan_codes() or None, log=log)
            except ValueError as e:
                return self._send(400, dict(ok=False, name=name, error=str(e)))
            except Exception as e:
                return self._send(500, dict(ok=False, name=name, error=f"Couldn't import images from '{name}': {e}"))
            finally:
                image_lock.release()
            return self._send(200, dict(ok=True, name=name, **res))
        if u.path == "/api/rebuild":
            res = rebuild()
            return self._send(200 if res["ok"] else (409 if res.get("busy") else 500), res)
        self._send(404, dict(ok=False, error="not found"))


class Server(ThreadingHTTPServer):
    # on Windows, address reuse lets a second copy bind the same port silently; refuse it so only one tracker serves
    allow_reuse_address = False
    allow_reuse_port = False

    def server_bind(self):
        import socket
        if hasattr(socket, "SO_EXCLUSIVEADDRUSE"):
            self.socket.setsockopt(socket.SOL_SOCKET, socket.SO_EXCLUSIVEADDRUSE, 1)
        super().server_bind()

    def handle_error(self, request, client_address):
        if not isinstance(sys.exc_info()[1], (ConnectionAbortedError, ConnectionResetError, BrokenPipeError)):
            super().handle_error(request, client_address)      # a browser cancelling a page load isn't an error


def make_server():
    return Server(("127.0.0.1", PORT), H)


def serve(srv, idle_hours=None):
    """Serve until stopped; with idle_hours, stop after that long with no requests (the windowless launcher uses this)."""
    if not idle_hours:
        return srv.serve_forever()
    threading.Thread(target=srv.serve_forever, daemon=True).start()
    while time.time() - last_seen < idle_hours * 3600:
        time.sleep(60)
    log(f"no use for {idle_hours} hours - stopping")
    srv.shutdown()


if __name__ == "__main__":
    srv = make_server()
    print(f"Tradeplan sell-through tracker: http://localhost:{PORT}  (close this window to stop)")
    serve(srv)
