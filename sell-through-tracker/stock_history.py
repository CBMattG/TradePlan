"""Weekly stock history for the tracker's chart, from the archived weekly Buying Reports.

The Tradeplan only holds weekly stock snapshots from W38 2026 (when its Buying Report import started). Earlier weeks
come from the buying team's archive, one report per week:
    S:\\Buying\\WEEKLY TRADING\\Weekly Sales & Buying Report\\Buying Reports 2026\\WKnn Buying Report 2026*.xlsx
"WKnn" = the plan week the report was run in, so its Stock column = stock at the start of that week (WEBSA rows,
the same column the Tradeplan's import uses). Two layouts occur: the formatted report (header on row 8 of the
first sheet) and the raw export (header on row 1); the header row is found by looking for Product / Location / Stock.

Reading ~45 workbooks takes a few minutes, so each one is read once and kept in "Stock history.json" next to this
file (re-read only if the file changes). A machine without the S: drive just uses what's stored.
"""
import json, re, warnings
from pathlib import Path
import openpyxl

HERE = Path(__file__).resolve().parent
CACHE = HERE / "Stock history.json"
ARCHIVE = Path(r"S:\Buying\WEEKLY TRADING\Weekly Sales & Buying Report\Buying Reports 2026")
NAME = re.compile(r"^WK(\d{1,2}) Buying Report 2026(?! - Copy)[^~]*\.xlsx$", re.I)


def _num(v):
    try:
        return float(v)
    except (TypeError, ValueError):
        return 0.0


def read_report(path):
    """{code: stock} from one Buying Report workbook (WEBSA rows)."""
    with warnings.catch_warnings():
        warnings.simplefilter("ignore")
        wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    try:
        for ws in wb.worksheets:
            ci, out = None, {}
            for i, r in enumerate(ws.iter_rows(values_only=True)):
                if ci is None:
                    if i > 15:
                        break
                    h = [str(c or "").strip().lower() for c in r]
                    if {"product", "location", "stock"} <= set(h):
                        ci = {k: h.index(k) for k in ("product", "location", "stock")}
                    continue
                code = str(r[ci["product"]] or "").strip() if len(r) > ci["product"] else ""
                if code and str(r[ci["location"]] or "").strip().upper() == "WEBSA":
                    out[code] = _num(r[ci["stock"]])
            if ci is not None:
                return out
    finally:
        wb.close()
    return None


def load(log=print):
    """{week: {code: stock}} for every archived week, reading only new or changed reports."""
    cache = json.loads(CACHE.read_text(encoding="utf-8")) if CACHE.exists() else {"files": {}}
    files = cache["files"]
    changed = False
    if ARCHIVE.exists():
        for f in sorted(ARCHIVE.iterdir()):
            m = NAME.match(f.name)
            if not m or f.name.lower().startswith("as copy"):
                continue
            mt = int(f.stat().st_mtime)
            if files.get(f.name, {}).get("mtime") == mt:
                continue
            try:
                stock = read_report(f)
            except Exception as e:                     # an unreadable / locked file: skip it this time
                log(f"  stock history: couldn't read {f.name} ({str(e)[:60]})")
                continue
            if stock is None:
                log(f"  stock history: no Product/Location/Stock columns in {f.name}")
                stock = {}
            files[f.name] = dict(mtime=mt, week=int(m.group(1)), stock=stock)
            changed = True
            log(f"  stock history: read {f.name} (W{m.group(1)}, {len(stock)} products)")
    if changed:
        CACHE.write_text(json.dumps(cache, separators=(",", ":")), encoding="utf-8")
    weeks = {}
    for name, rec in sorted(files.items()):            # one report per week; if two, the larger one
        if rec["stock"] and len(rec["stock"]) >= len(weeks.get(rec["week"], {})):
            weeks[rec["week"]] = rec["stock"]
    return weeks


if __name__ == "__main__":
    w = load()
    print({k: len(v) for k, v in sorted(w.items())})
