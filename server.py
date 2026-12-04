"""Local server for the Tradeplan app. Python stdlib only, plus openpyxl for Excel files.

Run:  python server.py        (or double-click run.bat)
Then open http://localhost:8765 (opens automatically).
"""
import json
import math
import os
import re
import socket
import threading
import time
import urllib.request
import webbrowser
from datetime import date, datetime, timedelta
from http.server import SimpleHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
from urllib.parse import urlparse, parse_qs, unquote

import supplier_form
import product_images

ROOT = Path(__file__).resolve().parent
DATA = ROOT / "data"
PORT = 8765
WEEK1_START = date(2025, 12, 29)
_weather_cache = {}   # (lat,lon) -> (timestamp, payload)


def _today_iso():
    return date.today().isoformat()


def rechain_running_stock(master, orders, start, closed_through):
    """Rebuild each SKU's weekly CLOSING stock over [start, closed_through], anchored on
    real Buying Report snapshots wherever we hold one.

    `stock_snap[w]` is the free stock read off the Buying Report on the Monday of week
    w — i.e. that week's OPENING position, measured rather than inferred. Two things
    follow, and both are exact:

      * closing[w-1] == snapshot[w].  The stock standing on Monday morning IS what last
        week closed with, so a snapshot repairs the preceding week for free.
      * the chain RE-ANCHORS at every snapshot instead of carrying forward from week 1.

    That second point is the whole reason for doing this. The old chain was
    "previous closing + committed arrivals - actual sales" from a single starting point,
    so any receipt not keyed as a committed order was lost permanently — and the
    max(0, ...) floor then pinned the line at zero while it carried on selling. Drift can
    now only build up inside one week before a real reading corrects it.

    Weeks with no snapshot still chain, so nothing is lost where we have no reading.
    The walk runs one week past `closed_through`: the reading taken on the Monday of the
    current week is what the last closed week ended on, so it anchors that week too.
    """
    WEEKS = 53
    for s in master["skus"]:
        rs = s.get("running_stock") or [0] * WEEKS
        while len(rs) < WEEKS:
            rs.append(0)
        snap = s.get("stock_snap") or [None] * WEEKS
        while len(snap) < WEEKS:
            snap.append(None)
        act = s.get("actual") or [0] * WEEKS
        ordv = orders.get(s.get("id")) or [0] * WEEKS
        for w in range(max(1, start), min(closed_through + 1, WEEKS) + 1):
            sn = snap[w - 1]
            if sn is not None and w >= 2:
                rs[w - 2] = float(sn)        # last week closed on exactly this figure
            if w > closed_through:
                break                        # current week: anchor only, nothing to close
            if sn is not None:
                opening = float(sn)
            else:
                opening = float(rs[w - 2] or 0) if w >= 2 else float(s.get("stock_now") or 0)
            arrivals = float(ordv[w - 1] or 0) if w - 1 < len(ordv) else 0.0
            sold = float(act[w - 1] or 0) if w - 1 < len(act) else 0.0
            rs[w - 1] = max(0.0, opening + arrivals - sold)
        s["running_stock"] = rs
        s["stock_snap"] = snap


def drop_not_live_proposals(ydir, master):
    """Remove proposed rebuys for Not Live products from a year's proposed.json.

    A Not Live line is being run down, never rebought, so a proposal on it can only be
    left over from when it was Live. Left in place it would still feed the arrivals
    outlook, the supplier forms and the plan's selling units. Committed orders are real
    POs and are never touched. Returns the number of products cleared."""
    pp = ydir / "proposed.json"
    prop = read_json(pp, None)
    if not isinstance(prop, dict) or not prop:
        return 0
    nl = {s.get("id") for s in master.get("skus", []) if s.get("status") == "Not Live"}
    gone = [k for k in prop if k in nl]
    for k in gone:
        del prop[k]
    if gone:
        write_atomic(pp, json.dumps(prop))
    return len(gone)


def graveyard_remove(s):
    """Move a product into the Graveyard: flagged `removed_at`, set Not Live (so it is never
    rebought and its forecast runs down with its stock). The status it had is kept in
    `removed_status` so a restore can put it back. Its history stays in every total."""
    if s.get("removed_at"):
        return False
    s["removed_status"] = s.get("status")
    s["removed_at"] = _today_iso()
    s["status"] = "Not Live"
    return True


def graveyard_restore(s):
    """Bring a product back out of the Graveyard (its pre-removal status returns)."""
    if not s.get("removed_at"):
        return False
    prev = s.pop("removed_status", None)
    s.pop("removed_at", None)
    if prev:
        s["status"] = prev
    return True


# ---- channel sales history (per plan week, per product, per customer) ----
# data/channel_sales.json = {"weeks": {"2026|45": {code: {cust: [units, sales £]}}},
#                            "customers": {cust: name}, "updatedAt": iso}
# Seeded from the daily sales-by-channel exports, then one week per Sales by Account upload.
# The channel index the screens use (each product's share by customer) is rebuilt from it.
CHANNEL_SALES = "channel_sales.json"
BUDGET_UNITS = "budget_units.json"
PRODUCT_IMAGES = "product_images.json"   # thumbnails embedded from the PIM image export (global, by product code)
_IMG = {"mtime": None, "store": None, "index": None}
IMG_JOB = {"state": "idle"}              # the background image import (one at a time)


def image_store():
    """The embedded image store, re-read only when the file changes (an import / a revert)."""
    path = DATA / PRODUCT_IMAGES
    try:
        mt = path.stat().st_mtime
    except OSError:
        _IMG.update(mtime=None, store={"images": {}}, index=None)
        return _IMG["store"]
    if _IMG["mtime"] != mt or _IMG["store"] is None:
        _IMG.update(mtime=mt, store=read_json(path, None) or {"images": {}}, index=None)
    return _IMG["store"]


def image_index():
    """{importedAt, v: {code: version}} — what the client needs to build each product's
    /api/img URL (the version changes when a product's picture does, so caching is safe)."""
    store = image_store()
    if _IMG["index"] is None:
        _IMG["index"] = {"importedAt": store.get("importedAt"), "source": store.get("source"),
                         "v": {c: product_images.version(e) for c, e in (store.get("images") or {}).items() if e.get("data")}}
    return _IMG["index"]


def plan_codes():
    """Every product code in any plan year."""
    yrs, _ = years_index()
    codes = set()
    for y in yrs:
        m = read_json(DATA / str(y) / "master.json", None) or {}
        codes |= {s.get("code") for s in m.get("skus") or [] if s.get("code")}
    return codes


def run_image_import(raw, fname):
    """Background job: pick + download + store the first Product Image of every plan product."""
    try:
        cands, lifestyle_only = product_images.read_export(raw)
        codes = plan_codes()
        store = image_store()
        existing = dict(store.get("images") or {})
        IMG_JOB.update(total=len([c for c in codes if c in cands]), done=0)

        def prog(n, total):
            IMG_JOB.update(done=n, total=total)
        done, failed, same = product_images.embed(cands, codes, existing, progress=prog)
        merged = dict(existing)
        merged.update(done)
        new = {"images": merged, "importedAt": datetime.now().isoformat(timespec="seconds"), "source": fname}
        not_in_file = sorted(c for c in codes if c not in cands and c not in lifestyle_only)
        no_product_image = sorted(c for c in codes if c in lifestyle_only)
        with WRITE_LOCK:
            record_change("upload", "Product images",
                          f"{len(done)} products from {fname or 'the image export'} ({len(done) - same} downloaded, {same} unchanged)"
                          + (f" · {len(failed)} wouldn't load" if failed else ""), [PRODUCT_IMAGES])
            write_atomic(DATA / PRODUCT_IMAGES, json.dumps(new, separators=(",", ":")))
        IMG_JOB.update(state="done", result={"stored": len(done), "downloaded": len(done) - same, "unchanged": same,
                                             "failed": failed, "noProductImage": no_product_image,
                                             "notInFile": len(not_in_file), "planProducts": len(codes),
                                             "total": len(merged)})
    except Exception as exc:
        IMG_JOB.update(state="error", error=str(exc))   # weekly budget units per product (global — spans plan years by date)
CHANNEL_WINDOW = 52          # weeks of history behind each product's channel mix


def week_key_sort(k):
    y, w = str(k).split("|")
    return int(y), int(w)


# Next L+ (customer 0000007025) is reported in Sales by Account at Next's own retail price INC VAT; every other
# account is ex VAT. Its £ are divided by LPLUS_VAT_DIV as each upload is read (aggregate_wksales), so the weekly
# ASP, the channel history and the channel split are all ex VAT. History loaded before this fix is converted once
# (normalise_channel_history), marked by "lplus_ex_vat" in channel_sales.json so it never runs twice.
LPLUS_CUSTOMER = "0000007025"
LPLUS_VAT_DIV = 1.2


def normalise_channel_history(hist):
    """Convert Next L+ £ in the channel history to ex VAT, once. Returns True if anything changed."""
    if hist.get("lplus_ex_vat"):
        return False
    for custs_by_code in (hist.get("weeks") or {}).values():
        for custs in custs_by_code.values():
            e = custs.get(LPLUS_CUSTOMER)
            if e:
                custs[LPLUS_CUSTOMER] = [e[0], round(float(e[1]) / LPLUS_VAT_DIV, 2)]
    hist["lplus_ex_vat"] = True
    return True


def rebuild_channel_index(hist, window=CHANNEL_WINDOW):
    """Channel index from the last `window` weeks of history: per product, each customer's
    net units over the window (weight r) and sales £ / units (price p). Customers with no
    net units are left out; a product with none at all has no rows (→ outside the split)."""
    keys = sorted((hist.get("weeks") or {}).keys(), key=week_key_sort)[-window:]
    tot = {}
    for k in keys:
        for code, custs in hist["weeks"][k].items():
            for cust, (q, v) in custs.items():
                e = tot.setdefault(code, {}).setdefault(cust, [0.0, 0.0])
                e[0] += q
                e[1] += v
    skus, rows = {}, 0
    for code, custs in tot.items():
        for cust, (q, v) in custs.items():
            if q <= 0:
                continue
            skus.setdefault(code, []).append({"c": cust, "r": round(q, 4),
                                              "p": round(v / q, 4) if v > 0 else None})
            rows += 1
    span = (f"{keys[0].replace('|', ' W')} – {keys[-1].replace('|', ' W')}") if keys else ""
    return {"skus": skus, "customers": dict(hist.get("customers") or {}), "basis": "52wk", "window": span,
            "importedAt": datetime.now().isoformat(timespec="seconds")}, rows


def safe_filename(name):
    return re.sub(r'[\\/:*?"<>|]+', " ", str(name)).strip() or "supplier"


def years_index():
    idx = read_json(DATA / "years.json", None)
    if idx and idx.get("years"):
        return idx["years"], str(idx.get("default") or idx["years"][-1])
    yrs = sorted(p.name for p in DATA.iterdir() if p.is_dir() and p.name.isdigit())
    return yrs, (yrs[-1] if yrs else None)


def year_dir(qs):
    """Resolve the data folder for the requested ?year=, falling back to default."""
    yrs, default = years_index()
    y = (qs.get("year") or [default])[0] if qs else default
    if y not in yrs:
        y = default
    return (DATA / str(y)) if y else DATA, y


def planning_week(d, week1=WEEK1_START):
    return (d - week1).days // 7 + 1


def _num(v):
    try:
        return float(v)
    except (TypeError, ValueError):
        return 0.0


def _isodate(v):
    """Normalise a spreadsheet date cell to an ISO 'YYYY-MM-DD' string, or None."""
    if isinstance(v, datetime):
        return v.date().isoformat()
    if isinstance(v, date):
        return v.isoformat()
    if isinstance(v, str):
        s = v.strip()
        if s in ("", "-", "N/A", "n/a", "TBC", "tbc"):
            return None
        for fmt in ("%Y-%m-%d %H:%M:%S", "%Y-%m-%d", "%d/%m/%Y", "%d-%m-%Y", "%d/%m/%y"):
            try:
                return datetime.strptime(s, fmt).date().isoformat()
            except ValueError:
                pass
    return None


# Container 'Order' cells are messy: several PO numbers per cell, inconsistent spacing,
# typos (POI→PO, P0→PO, missing 'O'), concatenated 'PO..PO..', and non-PO charter refs
# (CHN-/CHA/LOT). Returns (sorted distinct PO numbers, has_etc) — has_etc flags an
# incomplete list ('etc'/'more'/'+'/'…') so a consolidated container can be reported as
# possibly referencing more POs than listed.
def po_tokens(order_str):
    s = str(order_str).upper()
    has_etc = bool(re.search(r"\bETC\b|\bMORE\b|\.\.\.|…|\+", s))
    s = s.replace("POI", "PO")                       # POI057193 → PO057193
    found = set(re.findall(r"PO\d{4,7}", s))         # also splits concatenated PO..PO..
    # missing-O variant e.g. 'P059604' (a P followed by 5-6 digits, not part of a PO token)
    for m in re.findall(r"(?<![A-Z0-9])P(\d{5,6})(?![\d])", s):
        found.add("PO" + m)
    return sorted(found), has_etc


def seasonal_normal(doy):
    # crude UK daily-mean climatology: ~4°C late Jan, ~17°C mid-July
    return 10.5 - 6.5 * math.cos(2 * math.pi * (doy - 15) / 365)


def fetch_weather(lat, lon, week1=WEEK1_START):
    """Daily forecast -> per planning-week temperature anomaly, numbered against
    `week1` (the Monday of week 1 of the year being modelled), so a 2027 plan gets
    2027 week numbers and late-December days roll into the next year's week 1."""
    key = (round(lat, 2), round(lon, 2), week1.isoformat())
    hit = _weather_cache.get(key)
    if hit and (time.time() - hit[0]) < 3 * 3600:
        return hit[1]
    url = (f"https://api.open-meteo.com/v1/forecast?latitude={lat}&longitude={lon}"
           "&daily=temperature_2m_max,temperature_2m_min&forecast_days=16&timezone=auto")
    try:
        with urllib.request.urlopen(url, timeout=8) as resp:
            raw = json.loads(resp.read().decode("utf-8"))
        daily = raw["daily"]
        agg = {}   # planning week -> [temps], [normals]
        for ds, tmax, tmin in zip(daily["time"], daily["temperature_2m_max"], daily["temperature_2m_min"]):
            if tmax is None or tmin is None:
                continue
            d = datetime.strptime(ds, "%Y-%m-%d").date()
            wk = planning_week(d, week1)
            mean = (tmax + tmin) / 2.0
            agg.setdefault(wk, [[], []])
            agg[wk][0].append(mean)
            agg[wk][1].append(seasonal_normal(d.timetuple().tm_yday))
        weeks = {}
        for wk, (temps, normals) in agg.items():
            t = sum(temps) / len(temps)
            n = sum(normals) / len(normals)
            weeks[wk] = {"temp": round(t, 1), "normal": round(n, 1), "anomaly": round(t - n, 1)}
        payload = {"ok": True, "weeks": weeks, "lat": lat, "lon": lon, "week1": week1.isoformat(),
                   "generated": datetime.now().isoformat(timespec="minutes")}
    except Exception as exc:
        payload = {"ok": False, "error": str(exc)}
    _weather_cache[key] = (time.time(), payload)
    return payload


def write_atomic(path, text):
    """Write a data file crash-safely: write a temp file beside it, flush it to disk,
    then swap it into place in one step. A crash or full disk mid-write leaves the
    old file intact instead of a truncated one (which read_json would quietly turn
    into an empty default, and the client could then save back over real data).
    os.replace can briefly fail on Windows while antivirus/indexing holds the file,
    so it is retried."""
    path = Path(path)
    tmp = path.with_name(path.name + ".tmp")
    with open(tmp, "w", encoding="utf-8", newline="") as f:
        f.write(text)
        f.flush()
        os.fsync(f.fileno())
    for attempt in range(10):
        try:
            os.replace(tmp, path)
            return
        except PermissionError:
            if attempt == 9:
                raise
            time.sleep(0.05 * (attempt + 1))


# Serialises every request that writes data files: ThreadingHTTPServer handles
# requests in parallel, and the read-modify-write of master.json / changelog.json
# would otherwise lose an update when two land together (e.g. an autosave during
# an upload). Read-only export routes skip it so a long zip build never blocks saves.
WRITE_LOCK = threading.RLock()


def read_json(path, default):
    try:
        return json.loads(path.read_text(encoding="utf-8"))
    except (OSError, json.JSONDecodeError):
        return default


def supplier_form_cfg():
    """Lead-time / payment assumptions the supplier order-planning form embeds,
    set in the app under Settings → Supplier forms (global, all years), plus the
    app's container size so the form's container counts match the plan's."""
    st = read_json(DATA / "settings.json", {}) or {}
    cfg = dict(st.get("supplier_form") or {})
    try:
        if float(st.get("container_cbm") or 0) > 0:
            cfg["container_cbm"] = float(st["container_cbm"])
    except (TypeError, ValueError):
        pass
    return cfg


def with_imported_at(path):
    """Read a JSON dict and guarantee an 'importedAt' field — backfilled from the file's
    modification time for uploads made before we started stamping them."""
    data = read_json(path, None)
    if isinstance(data, dict) and not data.get("importedAt"):
        try:
            data["importedAt"] = datetime.fromtimestamp(path.stat().st_mtime).isoformat(timespec="seconds")
        except OSError:
            pass
    return data


# ---- change log + revert -------------------------------------------------
# A timestamped history of file uploads and data edits. Each entry may carry a
# "before" snapshot of the data files it touched, enabling a one-click revert.
# The full history (metadata) is kept in changelog.json; to bound disk use we
# keep the actual revert snapshots only for the most recent few changes.
CHANGELOG_PATH = DATA / "changelog.json"
SNAP_DIR = DATA / "change_snapshots"
CHANGELOG_MAX = 300            # metadata entries kept in the full log
CHANGELOG_KEEP_SNAPSHOTS = 5   # most-recent revertable changes that keep a snapshot
COALESCE_WINDOW_S = 600        # merge same-label edits within 10 minutes into one entry


def _read_changelog():
    obj = read_json(CHANGELOG_PATH, None)
    return obj if isinstance(obj, dict) and isinstance(obj.get("entries"), list) else {"entries": []}


def _write_changelog(obj):
    write_atomic(CHANGELOG_PATH, json.dumps(obj))


def _delete_snapshot(cid):
    if not cid:
        return
    try:
        (SNAP_DIR / (cid + ".json")).unlink()
    except OSError:
        pass


def _prune_changelog(obj):
    """Keep snapshots for only the most-recent CHANGELOG_KEEP_SNAPSHOTS revertable
    entries (older ones stay in the log but lose their revert ability), and cap the
    total number of metadata entries."""
    kept = 0
    for e in obj["entries"]:                       # newest first
        if e.get("revertable") and e.get("snap"):
            kept += 1
            if kept > CHANGELOG_KEEP_SNAPSHOTS:
                _delete_snapshot(e.get("id"))
                e["revertable"] = False
                e["snap"] = False
    if len(obj["entries"]) > CHANGELOG_MAX:
        for e in obj["entries"][CHANGELOG_MAX:]:
            if e.get("snap"):
                _delete_snapshot(e.get("id"))
        obj["entries"] = obj["entries"][:CHANGELOG_MAX]


def record_change(kind, label, detail, rel_files, coalesce_key=None):
    """Log a change (kind 'upload'|'edit'), snapshotting the CURRENT contents of
    rel_files (paths relative to DATA) BEFORE the caller mutates them. Consecutive
    same-key changes within COALESCE_WINDOW_S merge into the first entry (keeping its
    original snapshot) so a burst of manual edits is one revert point, not dozens."""
    now = datetime.now()
    obj = _read_changelog()
    entries = obj["entries"]
    if coalesce_key and entries:
        top = entries[0]
        try:
            age = (now - datetime.fromisoformat(top.get("ts"))).total_seconds()
        except (ValueError, TypeError):
            age = 1e9
        if (top.get("coalesceKey") == coalesce_key and top.get("revertable")
                and not top.get("reverted") and age <= COALESCE_WINDOW_S):
            top["ts"] = now.isoformat(timespec="seconds")
            top["detail"] = detail
            top["count"] = int(top.get("count", 1)) + 1
            _write_changelog(obj)
            return
    cid = now.strftime("%Y%m%d%H%M%S%f")
    snap = {}
    for rel in rel_files:
        p = DATA / rel
        try:
            snap[rel] = p.read_text(encoding="utf-8") if p.exists() else None
        except OSError:
            snap[rel] = None
    SNAP_DIR.mkdir(exist_ok=True)
    write_atomic(SNAP_DIR / (cid + ".json"), json.dumps({"files": snap}))
    entries.insert(0, {
        "id": cid, "ts": now.isoformat(timespec="seconds"), "kind": kind,
        "label": label, "detail": detail, "files": list(rel_files),
        "coalesceKey": coalesce_key, "revertable": True, "reverted": False,
        "snap": True, "count": 1,
    })
    _prune_changelog(obj)
    _write_changelog(obj)


class Handler(SimpleHTTPRequestHandler):
    def __init__(self, *args, **kwargs):
        super().__init__(*args, directory=str(ROOT / "static"), **kwargs)

    def log_message(self, fmt, *args):
        pass  # keep the console quiet

    def end_headers(self):
        # never cache app files, so a refresh always shows the latest version
        self.send_header("Cache-Control", "no-store")
        super().end_headers()

    def send_json(self, obj, status=200):
        body = json.dumps(obj).encode("utf-8")
        self.send_response(status)
        self.send_header("Content-Type", "application/json; charset=utf-8")
        self.send_header("Content-Length", str(len(body)))
        self.end_headers()
        self.wfile.write(body)

    def do_GET(self):
        parsed = urlparse(self.path)
        qs = parse_qs(parsed.query)
        if parsed.path == "/api/years":
            yrs, default = years_index()
            self.send_json({"years": yrs, "default": default})
        elif parsed.path == "/api/data":
            ydir, year = year_dir(qs)
            master = read_json(ydir / "master.json", None)
            if master is None:
                self.send_json({"error": f"data for year {year} missing - run import_data.py --year {year}"}, 500)
                return
            self.send_json({
                "year": year,
                "master": master,
                "orders": read_json(ydir / "orders.json", {}),
                "settings": read_json(DATA / "settings.json", {}),
                # saved per-year proposed-rebuy layer. null = never run for this year,
                # {} = the user cleared it: the client restores either as-is and only
                # ever builds suggestions when "Run rebuy" is clicked.
                "proposed": read_json(ydir / "proposed.json", None),
                # prior-year-end stock this (forecast) year was last chained to
                "stockbase": read_json(ydir / "stockbase.json", None),
                # global PO ↔ container linking data (shared across years; null until uploaded)
                "poWebsa": with_imported_at(DATA / "po_websa.json"),
                "poContainers": with_imported_at(DATA / "po_containers.json"),
                "channelIndex": with_imported_at(DATA / "channel_index.json"),
                # budget forecast units by w/c date (the Plan's "Budget units" toggle)
                "budgetUnits": read_json(DATA / BUDGET_UNITS, None),
                # embedded product thumbnails: which products have one (+ a version for /api/img)
                "imageIndex": image_index(),
            })
        elif parsed.path == "/api/image-index":
            self.send_json(image_index())
        elif parsed.path == "/api/images-job":
            self.send_json(dict(IMG_JOB))
        elif parsed.path == "/api/img":
            code = (qs.get("code") or [""])[0]
            entry = (image_store().get("images") or {}).get(code)
            if not entry or not entry.get("data"):
                self.send_response(404)
                self.send_header("Content-Length", "0")
                self.end_headers()
                return
            body, mime = product_images.decode(entry)
            self.send_response(200)
            self.send_header("Content-Type", mime)
            self.send_header("Content-Length", str(len(body)))
            self.send_header("Cache-Control", "max-age=31536000, immutable")   # the URL carries the version
            self.end_headers()
            self.wfile.write(body)
        elif parsed.path == "/api/imported-orders":
            ydir, _ = year_dir(qs)
            self.send_json(read_json(ydir / "orders_imported.json", {}))
        elif parsed.path == "/api/export-supplier":
            self.export_supplier(parse_qs(parsed.query))
        elif parsed.path == "/api/configs":
            self.list_configs()
        elif parsed.path == "/api/changelog":
            self.send_json({"ok": True, "entries": _read_changelog()["entries"]})
        elif parsed.path == "/api/weather":
            q = parse_qs(parsed.query)
            try:
                lat = float((q.get("lat") or ["52.77"])[0])
                lon = float((q.get("lon") or ["-1.21"])[0])
                wk1 = q.get("week1")
                week1 = datetime.strptime(wk1[0], "%Y-%m-%d").date() if wk1 else WEEK1_START
            except ValueError:
                self.send_json({"ok": False, "error": "bad coordinates or week1"}, 400)
                return
            self.send_json(fetch_weather(lat, lon, week1))
        else:
            super().do_GET()

    def export_supplier(self, qs):
        name = unquote((qs.get("name") or [""])[0])
        if not name:
            self.send_json({"error": "missing supplier name"}, 400)
            return
        ydir, year = year_dir(qs)
        try:
            bio = supplier_form.export_supplier(name, data_dir=ydir, year=year, form_cfg=supplier_form_cfg())
            data = bio.getvalue()
        except Exception as exc:
            self.send_json({"error": f"export failed: {exc}"}, 500)
            return
        fname = f"{safe_filename(name)} - {year} Order Planning.xlsx"
        self.send_response(200)
        self.send_header("Content-Type", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
        self.send_header("Content-Disposition", f'attachment; filename="{fname}"')
        self.send_header("Content-Length", str(len(data)))
        self.end_headers()
        self.wfile.write(data)

    def export_suppliers_zip(self, qs):
        """Build one supplier form per requested name and return them as a single
        .zip (a 'folder download'), so multiple suppliers don't trigger many
        separate file downloads. An empty/missing name list means every supplier."""
        import io
        import zipfile
        ydir, year = year_dir(qs)
        try:
            length = int(self.headers.get("Content-Length", 0))
            body = json.loads(self.rfile.read(length)) if length else {}
        except (ValueError, json.JSONDecodeError):
            body = {}
        names = body.get("names") or []
        master = read_json(ydir / "master.json", {"skus": []})
        if not names:  # default: all suppliers, in workbook order
            names = list(dict.fromkeys(s["supplier"] for s in master["skus"]))
        buf = io.BytesIO()
        used = set()
        failed = []
        fcfg = supplier_form_cfg()
        with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as zf:
            for name in names:
                try:
                    bio = supplier_form.export_supplier(name, data_dir=ydir, year=year, form_cfg=fcfg)
                except Exception as exc:
                    # skip a supplier that fails rather than break the whole zip — but
                    # never silently: a missing form used to look like a missing supplier
                    failed.append(f"{name}: {type(exc).__name__}: {exc}")
                    continue
                fname = f"{safe_filename(name)} - {year} Order Planning.xlsx"
                n, base = 2, fname
                while fname in used:  # avoid collisions after filename sanitising
                    fname = base[:-5] + f" ({n})" + ".xlsx"
                    n += 1
                used.add(fname)
                zf.writestr(fname, bio.getvalue())
            if failed:
                zf.writestr(
                    "_FORMS THAT FAILED - PLEASE READ.txt",
                    f"{len(failed)} supplier form(s) could not be built for {year} and are "
                    "NOT in this zip:\r\n\r\n" + "\r\n".join(failed) + "\r\n",
                )
        data = buf.getvalue()
        zipname = f"{year} Order Planning forms.zip"
        self.send_response(200)
        self.send_header("Content-Type", "application/zip")
        self.send_header("Content-Disposition", f'attachment; filename="{zipname}"')
        self.send_header("Content-Length", str(len(data)))
        self.end_headers()
        self.wfile.write(data)

    def export_forecast(self, qs):
        """Return an .xlsx of the client-computed weekly sales-unit forecast
        (SKU in col A, W1..W53 across, Total at the end). `mode` picks which version
        the client sent: the full demand forecast, or 'achievable' — capped at
        projected stock, matching the plan's Sales Value row."""
        ydir, year = year_dir(qs)
        try:
            length = int(self.headers.get("Content-Length", 0))
            body = json.loads(self.rfile.read(length)) if length else {}
        except (ValueError, json.JSONDecodeError):
            body = {}
        mode = str(body.get("mode") or "demand")
        try:
            bio = supplier_form.export_forecast(body.get("rows") or [], year=year,
                                                week1=body.get("week1"), mode=mode)
            data = bio.getvalue()
        except Exception as exc:
            self.send_json({"error": f"export failed: {exc}"}, 500)
            return
        fname = (f"{year} Sales Unit Forecast (achievable).xlsx" if mode == "achievable"
                 else f"{year} Sales Unit Forecast.xlsx")
        self.send_response(200)
        self.send_header("Content-Type", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
        self.send_header("Content-Disposition", f'attachment; filename="{fname}"')
        self.send_header("Content-Length", str(len(data)))
        self.end_headers()
        self.wfile.write(data)

    def export_search(self):
        """Return the products behind the current sidebar search as an .xlsx — the
        client sends its already-computed rows (stock, cover, forecast, margin), so
        the file matches exactly what it is filtering to on screen."""
        try:
            length = int(self.headers.get("Content-Length", 0))
            body = json.loads(self.rfile.read(length)) if length else {}
        except (ValueError, json.JSONDecodeError):
            body = {}
        try:
            bio = supplier_form.export_search(body)
            data = bio.getvalue()
        except Exception as exc:
            self.send_json({"error": f"export failed: {exc}"}, 500)
            return
        label = safe_filename(str(body.get("label") or "search"))
        fname = f"{body.get('year', '')} {label} products.xlsx".strip()
        self.send_response(200)
        self.send_header("Content-Type", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
        self.send_header("Content-Disposition", f'attachment; filename="{fname}"')
        self.send_header("Content-Length", str(len(data)))
        self.end_headers()
        self.wfile.write(data)

    def export_cartons(self, qs):
        """Return an .xlsx of every product's carton sizes, storage type and maximum load
        quantity (Warehouse tab), from the client's rows."""
        ydir, year = year_dir(qs)
        try:
            length = int(self.headers.get("Content-Length", 0))
            body = json.loads(self.rfile.read(length)) if length else {}
        except (ValueError, json.JSONDecodeError):
            body = {}
        try:
            data = supplier_form.export_cartons(body.get("rows") or [], year=year, pallet=body.get("pallet"),
                                                stillage=body.get("stillage")).getvalue()
        except Exception as exc:
            self.send_json({"error": f"export failed: {exc}"}, 500)
            return
        fname = f"{year} Carton Data.xlsx"
        self.send_response(200)
        self.send_header("Content-Type", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
        self.send_header("Content-Disposition", f'attachment; filename="{fname}"')
        self.send_header("Content-Length", str(len(data)))
        self.end_headers()
        self.wfile.write(data)

    def export_marketing(self):
        """Return the marketing-plan workbook (Info / Products / Weekly) for the years the
        client computed and posted — see supplier_form.export_marketing."""
        try:
            length = int(self.headers.get("Content-Length", 0))
            body = json.loads(self.rfile.read(length)) if length else {}
        except (ValueError, json.JSONDecodeError):
            body = {}
        years = body.get("years") or []
        try:
            data = supplier_form.export_marketing(years, open_year=body.get("openYear")).getvalue()
        except Exception as exc:
            self.send_json({"error": f"export failed: {exc}"}, 500)
            return
        ys = [str(y.get("year")) for y in years] or ["plan"]
        fname = f"Tradeplan Marketing Export {ys[0]}{'-' + ys[-1] if len(ys) > 1 else ''}.xlsx"
        self.send_response(200)
        self.send_header("Content-Type", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
        self.send_header("Content-Disposition", f'attachment; filename="{fname}"')
        self.send_header("Content-Length", str(len(data)))
        self.end_headers()
        self.wfile.write(data)

    def export_stock(self, qs):
        """Return an .xlsx of the client-computed weekly stock level (SKU in col A,
        W1..W53 across), with two counts of weeks at zero at the far right: the full
        year, and the last four completed weeks."""
        ydir, year = year_dir(qs)
        try:
            length = int(self.headers.get("Content-Length", 0))
            body = json.loads(self.rfile.read(length)) if length else {}
        except (ValueError, json.JSONDecodeError):
            body = {}
        try:
            bio = supplier_form.export_stock(body.get("rows") or [], year=year,
                                             week1=body.get("week1"),
                                             current_week=body.get("currentWeek"))
            data = bio.getvalue()
        except Exception as exc:
            self.send_json({"error": f"export failed: {exc}"}, 500)
            return
        fname = f"{year} Weekly Stock Levels.xlsx"
        self.send_response(200)
        self.send_header("Content-Type", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
        self.send_header("Content-Disposition", f'attachment; filename="{fname}"')
        self.send_header("Content-Length", str(len(data)))
        self.end_headers()
        self.wfile.write(data)

    def export_arrivals(self):
        """Return the Arrivals page as an .xlsx — the client sends its already-joined
        upcoming-container rows (respecting the on-screen filter)."""
        try:
            length = int(self.headers.get("Content-Length", 0))
            body = json.loads(self.rfile.read(length)) if length else {}
        except (ValueError, json.JSONDecodeError):
            body = {}
        try:
            bio = supplier_form.export_arrivals(body)
            data = bio.getvalue()
        except Exception as exc:
            self.send_json({"error": f"export failed: {exc}"}, 500)
            return
        self.send_response(200)
        self.send_header("Content-Type", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
        self.send_header("Content-Disposition", 'attachment; filename="Upcoming Containers.xlsx"')
        self.send_header("Content-Length", str(len(data)))
        self.end_headers()
        self.wfile.write(data)

    def do_POST(self):
        parsed = urlparse(self.path)
        if parsed.path.startswith("/api/export-"):
            return self._do_POST(parsed)       # read-only: never blocks behind a save
        with WRITE_LOCK:
            return self._do_POST(parsed)

    def _do_POST(self, parsed):
        if parsed.path == "/api/save":
            try:
                ydir, _ = year_dir(parse_qs(parsed.query))
                length = int(self.headers.get("Content-Length", 0))
                body = json.loads(self.rfile.read(length))
                # log data edits (only real saves that carry the order layer — the
                # silent proposed/stockbase housekeeping saves are not logged)
                if "orders" in body:
                    yr = ydir.name
                    lbl = str(body.get("changeLabel") or "Manual edits")[:80]
                    snapf = [f"{yr}/orders.json"] + ([f"{yr}/proposed.json"] if "proposed" in body else [])
                    record_change("edit", lbl, f"{yr} plan", snapf, coalesce_key=f"{lbl}|{yr}")
                if "orders" in body:
                    write_atomic((ydir / "orders.json"), json.dumps(body["orders"]))
                if "settings" in body:   # settings are global across years
                    write_atomic((DATA / "settings.json"), json.dumps(body["settings"]))
                if "proposed" in body:   # editable rebuy suggestions (per year), for export merge
                    write_atomic((ydir / "proposed.json"), json.dumps(body["proposed"]))
                if "stockbase" in body:  # prior-year-end stock a forecast year was last chained to
                    write_atomic((ydir / "stockbase.json"), json.dumps(body["stockbase"]))
                self.send_json({"ok": True})
            except Exception as exc:  # report save failures to the UI
                self.send_json({"ok": False, "error": str(exc)}, 500)
        elif parsed.path == "/api/export-suppliers":
            self.export_suppliers_zip(parse_qs(parsed.query))
        elif parsed.path == "/api/export-forecast":
            self.export_forecast(parse_qs(parsed.query))
        elif parsed.path == "/api/export-stock":
            self.export_stock(parse_qs(parsed.query))
        elif parsed.path == "/api/export-marketing":
            self.export_marketing()
        elif parsed.path == "/api/export-cartons":
            self.export_cartons(parse_qs(parsed.query))
        elif parsed.path == "/api/export-arrivals":
            self.export_arrivals()
        elif parsed.path == "/api/export-search":
            self.export_search()
        elif parsed.path == "/api/import-supplier":
            self.import_supplier(parse_qs(parsed.query))
        elif parsed.path == "/api/parse-asp":
            self.parse_asp()
        elif parsed.path == "/api/apply-asp":
            self.apply_asp(parse_qs(parsed.query))
        elif parsed.path == "/api/parse-landed":
            self.parse_landed()
        elif parsed.path == "/api/apply-landed":
            self.apply_landed(parse_qs(parsed.query))
        elif parsed.path == "/api/apply-cbm":
            self.apply_cbm(parse_qs(parsed.query))
        elif parsed.path == "/api/add-product":
            self.add_product(parse_qs(parsed.query))
        elif parsed.path == "/api/apply-cartons":
            self.apply_cartons(parse_qs(parsed.query))
        elif parsed.path == "/api/apply-storage":
            self.apply_storage(parse_qs(parsed.query))
        elif parsed.path == "/api/parse-buying":
            self.parse_buying()
        elif parsed.path == "/api/apply-buying":
            self.apply_buying(parse_qs(parsed.query))
        elif parsed.path == "/api/set-removed":
            self.set_removed(parse_qs(parsed.query))
        elif parsed.path == "/api/parse-channelindex":
            self.parse_channelindex()
        elif parsed.path == "/api/parse-wksales":
            self.parse_wksales()
        elif parsed.path == "/api/apply-wksales":
            self.apply_wksales(parse_qs(parsed.query))
        elif parsed.path == "/api/apply-sku":
            self.apply_sku(parse_qs(parsed.query))
        elif parsed.path == "/api/parse-pim":
            self.parse_pim()
        elif parsed.path == "/api/apply-pim":
            self.apply_pim(parse_qs(parsed.query))
        elif parsed.path == "/api/parse-tixhi":
            self.parse_tixhi()
        elif parsed.path == "/api/apply-tixhi":
            self.apply_tixhi(parse_qs(parsed.query))
        elif parsed.path == "/api/parse-duty":
            self.parse_duty()
        elif parsed.path == "/api/apply-duty":
            self.apply_duty(parse_qs(parsed.query))
        elif parsed.path == "/api/revert-change":
            self.revert_change(parse_qs(parsed.query))
        elif parsed.path == "/api/parse-po":
            self.parse_po()
        elif parsed.path == "/api/parse-containers":
            self.parse_containers()
        elif parsed.path == "/api/parse-budget":
            self.parse_budget()
        elif parsed.path == "/api/parse-images":
            self.parse_images(parse_qs(parsed.query))
        elif parsed.path == "/api/save-config":
            self.save_config(parse_qs(parsed.query))
        elif parsed.path == "/api/load-config":
            self.load_config(parse_qs(parsed.query))
        elif parsed.path == "/api/revert-original":
            self.revert_original(parse_qs(parsed.query))
        elif parsed.path == "/api/save-year":
            self.save_year(parse_qs(parsed.query))
        else:
            self.send_json({"error": "not found"}, 404)

    def list_configs(self):
        """List the named saved configurations (newest first), with the years each covers."""
        cdir = DATA / "configs"
        out = []
        if cdir.is_dir():
            for f in cdir.glob("*.json"):
                d = read_json(f, None)
                if d:
                    out.append({"name": d.get("name", f.stem), "file": f.stem,
                                "saved_at": d.get("saved_at"),
                                "years": sorted((d.get("years") or {}).keys())})
        out.sort(key=lambda x: x.get("saved_at") or "", reverse=True)
        self.send_json({"configs": out})

    def save_config(self, qs):
        """Save a configuration under a name into data/configs/. scope=all snapshots
        every year + the global forecast settings; scope=<year> snapshots just that
        year's orders + proposed rebuys (plus settings, for context)."""
        name = unquote((qs.get("name") or [""])[0]).strip()
        scope = (qs.get("scope") or ["all"])[0]
        if not name:
            self.send_json({"ok": False, "error": "missing name"}, 400)
            return
        try:
            cdir = DATA / "configs"
            cdir.mkdir(parents=True, exist_ok=True)
            years = [p.name for p in DATA.iterdir() if p.is_dir() and p.name.isdigit()]
            if scope != "all":
                years = [scope] if scope in years else []
            snapshot = {
                "name": name,
                "saved_at": datetime.now().isoformat(timespec="seconds"),
                "scope": scope,
                "settings": read_json(DATA / "settings.json", {}),
                "years": {},
            }
            for y in years:
                p = DATA / y
                snapshot["years"][y] = {
                    "orders": read_json(p / "orders.json", {}),
                    "proposed": read_json(p / "proposed.json", {}),
                }
            stem = safe_filename(name)
            write_atomic(cdir / (stem + ".json"), json.dumps(snapshot))
            self.send_json({"ok": True, "name": name, "file": stem, "saved_at": snapshot["saved_at"]})
        except Exception as exc:
            self.send_json({"ok": False, "error": str(exc)}, 500)

    def load_config(self, qs):
        """Restore a named configuration to the working files (client reloads after).
        scope=all restores every year in the config + the global settings; scope=<year>
        restores just that year's orders + proposed (leaving global settings untouched)."""
        stem = safe_filename(unquote((qs.get("file") or qs.get("name") or [""])[0]).strip())
        scope = (qs.get("scope") or ["all"])[0]
        d = read_json(DATA / "configs" / (stem + ".json"), None) if stem else None
        if not d:
            self.send_json({"ok": False, "error": "configuration not found"}, 404)
            return
        try:
            yrs = d.get("years") or {}
            targets = list(yrs.keys()) if scope == "all" else ([scope] if scope in yrs else [])
            targets = [y for y in targets if (DATA / str(y)).is_dir()]
            files = (["settings.json"] if scope == "all" and isinstance(d.get("settings"), dict) else []) + \
                [f"{y}/{f}" for y in targets for f in ("orders.json", "proposed.json", "stockbase.json")]
            if files:
                record_change("edit", f"Load config: {d.get('name', stem)}"[:80],
                              ", ".join(map(str, targets)) or "settings", files)
            if scope == "all" and isinstance(d.get("settings"), dict):
                write_atomic((DATA / "settings.json"), json.dumps(d["settings"]))
            for y in targets:
                ydir = DATA / str(y)
                if not ydir.is_dir():
                    continue
                yd = yrs[y]
                write_atomic((ydir / "orders.json"), json.dumps(yd.get("orders", {})))
                write_atomic((ydir / "proposed.json"), json.dumps(yd.get("proposed", {})))
                if (ydir / "stockbase.json").exists():   # let forecast years re-chain cleanly
                    (ydir / "stockbase.json").unlink()
            self.send_json({"ok": True, "name": d.get("name", stem), "restored": targets})
        except Exception as exc:
            self.send_json({"ok": False, "error": str(exc)}, 500)

    def revert_original(self, qs):
        """Reset orders to the originally-imported figures and clear rebuys. scope=all
        does every year; scope=<year> does just that year."""
        _, year = year_dir(qs)
        scope = (qs.get("scope") or [year])[0]
        years = [p.name for p in DATA.iterdir() if p.is_dir() and p.name.isdigit()]
        targets = years if scope == "all" else [scope if scope in years else year]
        try:
            record_change("edit", "Revert orders to original import", ", ".join(map(str, targets)),
                          [f"{y}/{f}" for y in targets for f in ("orders.json", "proposed.json", "stockbase.json")])
            for y in targets:
                yd = DATA / str(y)
                imp = read_json(yd / "orders_imported.json", {})
                write_atomic((yd / "orders.json"), json.dumps(imp))
                write_atomic((yd / "proposed.json"), "{}")
                if (yd / "stockbase.json").exists():
                    (yd / "stockbase.json").unlink()
            self.send_json({"ok": True, "restored": targets})
        except Exception as exc:
            self.send_json({"ok": False, "error": str(exc)}, 500)

    def save_year(self, qs):
        """Persist a client-generated forecast year as its own data folder."""
        year = (qs.get("year") or [""])[0]
        if not year.isdigit():
            self.send_json({"ok": False, "error": "bad year"}, 400)
            return
        try:
            length = int(self.headers.get("Content-Length", 0))
            body = json.loads(self.rfile.read(length))
            ydir = DATA / year
            # only ever ADDS a year: overwriting one would wipe its committed orders and
            # any products added to it since it was built
            if (ydir / "master.json").exists():
                self.send_json({"ok": False, "error": f"{year} already exists - existing years are never rebuilt"}, 409)
                return
            ydir.mkdir(parents=True, exist_ok=True)
            write_atomic((ydir / "master.json"), json.dumps(body["master"]))
            write_atomic((ydir / "orders.json"), json.dumps(body.get("orders", {})))
            write_atomic((ydir / "orders_imported.json"), json.dumps(body.get("orders", {})))
            years = sorted(p.name for p in DATA.iterdir() if p.is_dir() and p.name.isdigit())
            write_atomic((DATA / "years.json"), json.dumps({"years": years, "default": years[-1] if years else year}))
            self.send_json({"ok": True, "year": year, "years": years})
        except Exception as exc:
            self.send_json({"ok": False, "error": str(exc)}, 500)

    def import_supplier(self, qs):
        import io
        name = unquote((qs.get("name") or [""])[0])
        ydir, _ = year_dir(qs)
        try:
            length = int(self.headers.get("Content-Length", 0))
            raw = self.rfile.read(length)
            parsed = supplier_form.parse_supplier_form(io.BytesIO(raw))
        except Exception as exc:
            self.send_json({"ok": False, "error": f"could not read form: {exc}"}, 400)
            return
        master = read_json(ydir / "master.json", {"skus": []})
        orders = read_json(ydir / "orders.json", {})
        # map SKU code -> id, preferring the named supplier when given
        by_code = {}
        for s in master["skus"]:
            if name and s["supplier"] != name:
                continue
            by_code.setdefault(s["code"], s["id"])
        if not name:  # no supplier hint: map across everything
            for s in master["skus"]:
                by_code.setdefault(s["code"], s["id"])

        updated, unmatched, weeks = [], [], set()
        for code, wkmap in parsed["orders"].items():
            sid = by_code.get(code)
            if not sid:
                unmatched.append(code)
                continue
            # mirror the form exactly: clear the SKU's whole schedule, then apply
            # the form's quantities. Any week not in the form (or 0/blank in it)
            # ends up blank.
            vec = [0] * supplier_form.WEEKS
            for wk, qty in wkmap.items():
                if 1 <= wk <= supplier_form.WEEKS:
                    vec[wk - 1] = qty
                    weeks.add(wk)
            orders[sid] = vec
            updated.append(code)

        if updated:
            record_change("upload", f"Supplier form import: {name or 'all suppliers'}"[:80],
                          f"{len(updated)} products · {ydir.name}", [f"{ydir.name}/orders.json"])
        write_atomic((ydir / "orders.json"), json.dumps(orders))
        self.send_json({"ok": True, "updated": len(updated), "unmatched": unmatched,
                        "weeks": sorted(weeks), "supplier": name,
                        "total_units": sum(sum(v.values()) for v in parsed["orders"].values())})

    @staticmethod
    def aggregate_asp(raw):
        """Read a 'Product Sales by Account' export and return ({code->basic ASP},
        {code->top-channel ASP}, file_sku_count). basic = total value / total units across
        every channel (volume-weighted). top = the per-unit price at the single channel with
        the highest sales VALUE for that product — so a product that sells mostly on a
        higher-priced marketplace isn't dragged down by low-priced DSV channels (or vice
        versa). Only positive results kept."""
        import io
        import openpyxl
        wb = openpyxl.load_workbook(io.BytesIO(raw), read_only=True, data_only=True)
        ws = wb.active
        rows = ws.iter_rows(values_only=True)
        header = next(rows)
        def col(*names):
            want = {n.lower() for n in names}
            for i, h in enumerate(header):
                if isinstance(h, str) and h.strip().lower() in want:
                    return i
            return None
        ci, vi, qi = col("product sku", "sku"), col("sales value ty", "sales value"), col("sales qty ty", "sales qty")
        if ci is None or vi is None or qi is None:
            raise ValueError("Expected columns 'Product SKU', 'Sales Value TY' and 'Sales Qty TY' in the file.")
        tot = {}          # code -> [sumValue, sumQty]   (basic)
        top = {}          # code -> [bestValue, bestQty]  (the single highest-value channel)
        for row in rows:
            code = row[ci]
            if not code:
                continue
            code = str(code).strip()
            v = row[vi] if isinstance(row[vi], (int, float)) else 0
            q = row[qi] if isinstance(row[qi], (int, float)) else 0
            if q <= 0 or v <= 0:
                continue
            a = tot.setdefault(code, [0.0, 0.0]); a[0] += v; a[1] += q
            b = top.get(code)
            if b is None or v > b[0]:
                top[code] = [v, q]
        basic = {c: round(v / q, 2) for c, (v, q) in tot.items() if q > 0}
        topm = {c: round(v / q, 2) for c, (v, q) in top.items() if q > 0}
        return basic, topm, len(tot)

    def parse_asp(self):
        """Parse an uploaded sales file and return the per-SKU average selling price
        (no data is changed yet — the client previews then applies)."""
        try:
            length = int(self.headers.get("Content-Length", 0))
            raw = self.rfile.read(length)
            basic, top, file_skus = self.aggregate_asp(raw)
        except Exception as exc:
            self.send_json({"ok": False, "error": str(exc)}, 400)
            return
        self.send_json({"ok": True, "basic": basic, "top": top,
                        "fileSkus": file_skus, "withSales": len(basic)})

    def apply_asp(self, qs):
        """Write new ASPs into master.json for an explicit list of years, matched by SKU
        code. Each updated product is tagged with how its price was set — src='upload'
        (from a sales file) or src='manual' (hand-edited) — so the UI can distinguish
        auto-updated, manually-set and not-yet-updated products."""
        try:
            length = int(self.headers.get("Content-Length", 0))
            body = json.loads(self.rfile.read(length)) if length else {}
            asp = body.get("asp") or {}
            src = body.get("src") or "upload"
            yrs, _ = years_index()
            targets = [str(y) for y in (body.get("years") or []) if str(y) in yrs]
            if targets:
                record_change("upload", "Selling prices (ASP)", f"{', '.join(targets)} · {src}",
                              [f"{y}/master.json" for y in targets])
            applied = {}
            for y in targets:
                mpath = DATA / y / "master.json"
                master = read_json(mpath, None)
                if not master:
                    continue
                n = 0
                for s in master["skus"]:
                    a = asp.get(s.get("code"))
                    if a is not None and a > 0:
                        s["asp_prev"] = s.get("asp")   # keep the prior price for variance reporting
                        s["asp"] = a
                        s["asp_src"] = src
                        n += 1
                write_atomic(mpath, json.dumps(master))
                applied[y] = n
            self.send_json({"ok": True, "applied": applied, "years": targets, "src": src})
        except Exception as exc:
            self.send_json({"ok": False, "error": str(exc)}, 500)

    # ---- FOB / landed-cost update (from a "Landed Costs" export) ----
    @staticmethod
    def aggregate_landed(raw):
        """Read a Landed Cost export → {code: {fob, landed, fobLast, landedLast}}.
        Columns: A=code, C=average landed (GBP), D=last landed (GBP),
        E=last-receipted FOB (USD), H=current-outstanding FOB (USD)."""
        import io
        import warnings
        import openpyxl
        def num(x):
            return float(x) if isinstance(x, (int, float)) else None
        out, n = {}, 0
        # The source file's date columns (e.g. F) can hold Excel error/overflow serials that
        # openpyxl warns about on read. We never use those columns, so silence the noise —
        # otherwise every bad date cell floods the console.
        with warnings.catch_warnings():
            warnings.simplefilter("ignore")
            wb = openpyxl.load_workbook(io.BytesIO(raw), read_only=True, data_only=True)
            ws = wb.active
            for i, row in enumerate(ws.iter_rows(values_only=True)):
                if i == 0 or not row or not row[0]:
                    continue                                   # header / blank
                code = str(row[0]).strip()
                if not code:
                    continue
                landed = num(row[2]) if len(row) > 2 else None       # C  average landed (GBP)
                landed_last = num(row[3]) if len(row) > 3 else None   # D  last landed (GBP)
                fob_last = num(row[4]) if len(row) > 4 else None      # E  last-receipted FOB (USD)
                fob = num(row[7]) if len(row) > 7 else None           # H  outstanding FOB (USD)
                rec = {}
                if fob and fob > 0: rec["fob"] = round(fob, 2)
                if landed and landed > 0: rec["landed"] = round(landed, 2)
                if fob_last and fob_last > 0: rec["fobLast"] = round(fob_last, 2)
                if landed_last and landed_last > 0: rec["landedLast"] = round(landed_last, 2)
                if rec:
                    out[code] = rec
                    n += 1
        return out, n

    def parse_landed(self):
        """Parse an uploaded Landed Cost file and return per-SKU FOB/landed costs
        (no data is changed yet — the client previews, allows overrides, then applies)."""
        try:
            length = int(self.headers.get("Content-Length", 0))
            landed, count = self.aggregate_landed(self.rfile.read(length))
        except Exception as exc:
            self.send_json({"ok": False, "error": str(exc)}, 400)
            return
        self.send_json({"ok": True, "landed": landed, "fileSkus": count})

    def apply_landed(self, qs):
        """Write new FOB (USD) + landed (GBP) costs into master.json for the given years,
        matched by code. Each value is tagged src='upload' (from the file) or 'manual'
        (overridden in the preview) so the UI can colour it on the plan."""
        try:
            length = int(self.headers.get("Content-Length", 0))
            body = json.loads(self.rfile.read(length)) if length else {}
            fob = body.get("fob") or {}
            landed = body.get("landed") or {}
            manual = set(body.get("manual") or [])
            yrs, _ = years_index()
            targets = [str(y) for y in (body.get("years") or []) if str(y) in yrs]
            if targets:
                record_change("upload", "FOB & landed costs", ", ".join(targets),
                              [f"{y}/master.json" for y in targets])
            applied = {}
            for y in targets:
                mpath = DATA / y / "master.json"
                master = read_json(mpath, None)
                if not master:
                    continue
                n = 0
                for s in master["skus"]:
                    c = s.get("code")
                    touched = False
                    if c in fob and fob[c] and fob[c] > 0:
                        s["fob_prev"] = s.get("fob")
                        s["fob"] = fob[c]
                        s["fob_src"] = "manual" if c in manual else "upload"
                        touched = True
                    if c in landed and landed[c] and landed[c] > 0:
                        s["landed_prev"] = s.get("landed")
                        s["landed"] = landed[c]
                        s["landed_src"] = "manual" if c in manual else "upload"
                        touched = True
                    if touched:
                        n += 1
                write_atomic(mpath, json.dumps(master))
                applied[y] = n
            self.send_json({"ok": True, "applied": applied, "years": targets})
        except Exception as exc:
            self.send_json({"ok": False, "error": str(exc)}, 500)

    def apply_cbm(self, qs):
        """Write hand-edited CBM (m³/unit) into master.json for the given years, matched
        by code. Each edited product is tagged cbm_src='manual' (vs the workbook-import
        default) and keeps cbm_prev, so the Data editor can show import-vs-manual."""
        try:
            length = int(self.headers.get("Content-Length", 0))
            body = json.loads(self.rfile.read(length)) if length else {}
            cbm = body.get("cbm") or {}
            yrs, _ = years_index()
            targets = [str(y) for y in (body.get("years") or []) if str(y) in yrs]
            if targets:
                record_change("upload", "Product CBM", f"{', '.join(targets)} · manual",
                              [f"{y}/master.json" for y in targets])
            applied = {}
            for y in targets:
                mpath = DATA / y / "master.json"
                master = read_json(mpath, None)
                if not master:
                    continue
                n = 0
                for s in master["skus"]:
                    v = cbm.get(s.get("code"))
                    if v is not None and v > 0:
                        s["cbm_prev"] = s.get("cbm")
                        s["cbm"] = v
                        s["cbm_src"] = "manual"
                        n += 1
                write_atomic(mpath, json.dumps(master))
                applied[y] = n
            self.send_json({"ok": True, "applied": applied, "years": targets})
        except Exception as exc:
            self.send_json({"ok": False, "error": str(exc)}, 500)

    def add_product(self, qs):
        """Create a brand-new product (and its supplier, if new) in master.json for the
        given years. No sales history: ly/actual seed to zero, stock history to the
        entered current stock, and base_forecast to the annual figure spread across the
        weeks by the product's seasonal curve (sent by the client; flat for continuity).
        Cost/CBM/ASP are tagged 'manual'. Logged as a revertable changelog entry."""
        try:
            length = int(self.headers.get("Content-Length", 0))
            b = json.loads(self.rfile.read(length)) if length else {}
            code = str(b.get("code") or "").strip()
            name = str(b.get("name") or "").strip()
            supplier = str(b.get("supplier") or "").strip()
            if not code or not name or not supplier:
                self.send_json({"ok": False, "error": "Product code, name and supplier are all required."}, 400)
                return
            yrs, _ = years_index()
            targets = [str(y) for y in (b.get("years") or []) if str(y) in yrs]
            if not targets:
                self.send_json({"ok": False, "error": "No valid target years."}, 400)
                return
            masters, clash = {}, []
            for y in targets:
                m = read_json(DATA / y / "master.json", None)
                if not m:
                    continue
                masters[y] = m
                if any(str(s.get("code", "")).strip() == code for s in m.get("skus", [])):
                    clash.append(y)
            if clash:
                self.send_json({"ok": False, "error": f"A product with code '{code}' already exists in {', '.join(clash)}."}, 400)
                return

            def num(v, d=None):
                try:
                    return float(v)
                except (TypeError, ValueError):
                    return d

            WEEKS = 53
            annual = num(b.get("annualForecast"), 0) or 0
            per = round(annual / WEEKS, 4) if annual > 0 else 0.0
            # The client sends the annual figure already split by the product's seasonal
            # curve (flat for continuity). Rescale it to the annual total so the two can
            # never disagree, and fall back to an even spread if it's missing/unusable.
            weekly = None
            bf = b.get("baseForecast")
            if isinstance(bf, list) and len(bf) == WEEKS and annual > 0:
                vals = [max(0.0, num(v, 0) or 0) for v in bf]
                tot = sum(vals)
                if tot > 0:
                    k = annual / tot
                    weekly = [round(v * k, 4) for v in vals]
            stock_now = num(b.get("stock_now"), 0) or 0
            common = {
                "code": code, "name": name, "supplier": supplier,
                "season": str(b.get("season") or "No Defined Season"),
                "category": (str(b.get("category")).strip() or None) if b.get("category") else None,
                "status": str(b.get("status") or "Live"),
                "fob": num(b.get("fob")), "fob_src": "manual",
                "landed": num(b.get("landed")), "landed_src": "manual",
                "asp": num(b.get("asp")), "asp_src": "manual",
                "cbm": num(b.get("cbm")), "cbm_src": "manual",
                "stock_now": stock_now,
                "fpq": num(b.get("fpq")),
                "pallet_type": (str(b.get("palletType")).strip() or None) if b.get("palletType") else None,
                "image": (str(b.get("image")).strip() or None) if b.get("image") else None,
                "duty_rate": None,
            }
            # optional carton data from the form: sizes/weights + pack size drive the
            # CBM and pallet loading, so tag those as calculated rather than imported
            cartons = []
            for c in (b.get("cartons") or []):
                cl, cw, ch = num(c.get("l")), num(c.get("w")), num(c.get("h"))
                if cl and cw and ch and cl > 0 and cw > 0 and ch > 0:
                    rec = {"l": round(cl, 2), "w": round(cw, 2), "h": round(ch, 2)}
                    ckg = num(c.get("kg"))
                    if ckg and ckg > 0:
                        rec["kg"] = round(ckg, 3)
                    cartons.append(rec)
            if cartons:
                common["cartons"] = cartons
                common["pack_size"] = max(1, int(num(b.get("packSize")) or 1))
                common["load_basis"] = "volume" if str(b.get("loadBasis")) == "volume" else "weight"
                common["cbm_src"] = "calc"
                common["fpq_src"] = "calc"
            # New Product Development tag: carried for the plan year the product was
            # entered for (the earliest target year) and dropped automatically from the
            # next year on, since the client only shows it while npd_year == the year
            # being viewed. Unticking the form's NPD box leaves it untagged (e.g. when
            # back-filling an older product).
            if b.get("npd"):
                common["npd_year"] = min(targets)
            ns = b.get("newSupplier") or {}
            supplier_rec = {"name": supplier, "number": ns.get("number"),
                            "contact": ns.get("contact") or None, "port": ns.get("port") or None,
                            "email": ns.get("email") or None, "origin": ns.get("origin") or None}
            record_change("edit", f"Add product {code}", f"{name} · {', '.join(targets)}",
                          [f"{y}/master.json" for y in targets])
            applied = {}
            for y in targets:
                m = masters.get(y)
                if not m:
                    continue
                ids = {s.get("id") for s in m.get("skus", [])}
                sid, n = code, 2
                while sid in ids:
                    sid = f"{code}#{n}"; n += 1
                sku = dict(common)
                sku["id"] = sid
                sku["ly"] = [0.0] * WEEKS
                sku["actual"] = [0.0] * WEEKS
                sku["base_forecast"] = list(weekly) if weekly else [per] * WEEKS
                # stock entered now is what's on hand at the START of the current week, so
                # it is last week's closing — the product held nothing in the plan before
                # that (it wasn't in it). Copying it into every past week made a product
                # added in October look like it had been in stock since January.
                dw = int(m.get("data_week") or 1)
                sku["running_stock"] = [float(stock_now) if w >= dw - 2 else 0.0 for w in range(WEEKS)]
                if 1 < dw <= WEEKS:
                    # ...and record it as this week's stock reading, so a later re-chain
                    # (weekly sales upload) anchors on it instead of chaining up from 0
                    snap = [None] * WEEKS
                    snap[dw - 1] = float(stock_now)
                    sku["stock_snap"] = snap
                m.setdefault("skus", []).append(sku)
                if not any(str(s.get("name", "")).strip() == supplier for s in m.get("suppliers", [])):
                    m.setdefault("suppliers", []).append(dict(supplier_rec))
                write_atomic((DATA / y / "master.json"), json.dumps(m))
                applied[y] = sid
            self.send_json({"ok": True, "code": code, "supplier": supplier, "years": targets, "applied": applied})
        except Exception as exc:
            self.send_json({"ok": False, "error": str(exc)}, 500)

    def apply_cartons(self, qs):
        """Store a product's carton dimensions + pack size, and the derived CBM /
        pallet-or-stillage loading qty (computed client-side against the global pallet
        dimensions), into master.json for the given years, matched by code. CBM is
        tagged src='calc' (from cartons). Logged as a revertable changelog entry."""
        try:
            length = int(self.headers.get("Content-Length", 0))
            b = json.loads(self.rfile.read(length)) if length else {}
            code = str(b.get("code") or "").strip()
            if not code:
                self.send_json({"ok": False, "error": "Missing product code."}, 400)
                return

            def num(v):
                try:
                    return float(v)
                except (TypeError, ValueError):
                    return None

            clean = []
            for c in (b.get("cartons") or []):
                l, w, h = num(c.get("l")), num(c.get("w")), num(c.get("h"))
                if l and w and h and l > 0 and w > 0 and h > 0:
                    rec = {"l": round(l, 2), "w": round(w, 2), "h": round(h, 2)}
                    kg = num(c.get("kg"))
                    if kg and kg > 0:
                        rec["kg"] = round(kg, 3)
                    clean.append(rec)
            if not clean:
                self.send_json({"ok": False, "error": "Enter at least one carton with length, width and height."}, 400)
                return
            pack = max(1, int(num(b.get("packSize")) or 1))
            cbm = num(b.get("cbm"))
            fpq = num(b.get("fpq"))
            pallet_type = str(b.get("palletType") or "Pallet")
            fpq_src = "manual" if str(b.get("fpqSrc")) == "manual" else "calc"
            load_basis = "volume" if str(b.get("loadBasis")) == "volume" else "weight"
            yrs, _ = years_index()
            targets = [str(y) for y in (b.get("years") or []) if str(y) in yrs]
            if targets:
                record_change("edit", f"Carton details {code}", ", ".join(targets),
                              [f"{y}/master.json" for y in targets])
            applied = {}
            for y in targets:
                mpath = DATA / y / "master.json"
                master = read_json(mpath, None)
                if not master:
                    continue
                n = 0
                for s in master["skus"]:
                    if str(s.get("code", "")).strip() != code:
                        continue
                    s["cartons"] = [dict(c) for c in clean]
                    s["pack_size"] = pack
                    s["load_basis"] = load_basis
                    if cbm is not None:
                        s["cbm_prev"] = s.get("cbm")
                        s["cbm"] = cbm
                        s["cbm_src"] = "calc"
                    if fpq is not None:
                        s["fpq"] = fpq
                    s["fpq_src"] = fpq_src
                    s["pallet_type"] = pallet_type
                    n += 1
                write_atomic(mpath, json.dumps(master))
                applied[y] = n
            self.send_json({"ok": True, "code": code, "years": targets, "applied": applied})
        except Exception as exc:
            self.send_json({"ok": False, "error": str(exc)}, 500)

    def apply_storage(self, qs):
        """Bulk storage recalculation from cartons (Settings → Capacity & weeks). Body:
        {"years": {"2026": [{code, palletType, fpq}], ...}} — the client has already worked
        out each product's storage type and max load qty from its carton sizes. Writes
        pallet_type + fpq (fpq_src = "calc") by code; one revertable change for all years."""
        ALLOWED = {"Pallet", "Large Pallet", "Stillage", "Racking"}
        try:
            length = int(self.headers.get("Content-Length", 0))
            b = json.loads(self.rfile.read(length)) if length else {}
            plan = b.get("years") or {}
            yrs, _ = years_index()
            targets = [str(y) for y in plan if str(y) in yrs and plan[y]]
            if not targets:
                self.send_json({"ok": False, "error": "Nothing to update."}, 400)
                return
            for y in targets:
                for it in plan[y]:
                    if str(it.get("palletType")) not in ALLOWED:
                        self.send_json({"ok": False, "error": f"Unknown storage type '{it.get('palletType')}'."}, 400)
                        return
            n_items = sum(len(plan[y]) for y in targets)
            record_change("edit", "Recalculate storage from cartons", f"{n_items} product-years · " + ", ".join(targets),
                          [f"{y}/master.json" for y in targets])
            applied = {}
            for y in targets:
                mpath = DATA / y / "master.json"
                master = read_json(mpath, None)
                if not master:
                    continue
                want = {str(it.get("code") or "").strip(): it for it in plan[y]}
                n = 0
                for s in master["skus"]:
                    it = want.get(str(s.get("code", "")).strip())
                    if not it:
                        continue
                    s["pallet_type"] = str(it["palletType"])
                    try:
                        s["fpq"] = float(it["fpq"])
                    except (TypeError, ValueError):
                        continue
                    s["fpq_src"] = "calc"
                    n += 1
                write_atomic(mpath, json.dumps(master))
                applied[y] = n
            self.send_json({"ok": True, "applied": applied})
        except Exception as exc:
            self.send_json({"ok": False, "error": str(exc)}, 500)

    def apply_sku(self, qs):
        """Hand-edited product details from the per-product Details dialog. Writes only the
        fields the client says changed into master.json for the given years, matched by
        code. Fields that carry provenance are stamped 'manual' (or 'calc' for a CBM that
        came from cartons). Optional baseForecast replaces the 53-week planner forecast.
        Logged as one revertable changelog entry.

        An optional `newCode` renames the product. The code is the key every import and
        the PO/container match run on, so it is handled apart from the ordinary fields:
        it must be non-empty and unused by any other product in each target year. The
        internal id never changes, so committed orders and proposed rebuys (keyed by id)
        follow the product across the rename untouched."""
        TEXT = {"name", "supplier", "season", "category", "status", "image", "pallet_type",
                "npd_year"}   # blank clears the NPD tag
        NUM = {"fob", "landed", "asp", "duty_rate", "cbm", "pack_size", "fpq", "stock_now"}
        SRC = {"fob": "fob_src", "landed": "landed_src", "asp": "asp_src",
               "cbm": "cbm_src", "fpq": "fpq_src"}
        try:
            length = int(self.headers.get("Content-Length", 0))
            b = json.loads(self.rfile.read(length)) if length else {}
            code = str(b.get("code") or "").strip()
            if not code:
                self.send_json({"ok": False, "error": "Missing product code."}, 400)
                return
            raw = b.get("fields") or {}
            fields = {}
            for k, v in raw.items():
                if k in TEXT:
                    s = str(v).strip() if v is not None else ""
                    fields[k] = s or None
                elif k in NUM:
                    if v is None or v == "":
                        fields[k] = None
                        continue
                    try:
                        n = float(v)
                    except (TypeError, ValueError):
                        self.send_json({"ok": False, "error": f"'{k}' must be a number."}, 400)
                        return
                    if k in ("pack_size", "fpq", "stock_now") and n < 0:
                        self.send_json({"ok": False, "error": f"'{k}' cannot be negative."}, 400)
                        return
                    fields[k] = round(n, 4)
                elif k == "fc_pinned":     # keep the typed weekly forecast out of the model
                    fields[k] = bool(v)
            if fields.get("name") is None and "name" in fields:
                self.send_json({"ok": False, "error": "The product name can't be empty."}, 400)
                return
            if "supplier" in fields and not fields["supplier"]:
                self.send_json({"ok": False, "error": "The supplier can't be empty."}, 400)
                return
            weekly = None
            bf = b.get("baseForecast")
            if isinstance(bf, list) and len(bf) == 53:
                try:
                    weekly = [max(0.0, round(float(v or 0), 4)) for v in bf]
                except (TypeError, ValueError):
                    self.send_json({"ok": False, "error": "The weekly forecast must be numbers."}, 400)
                    return
            new_code = str(b.get("newCode") or "").strip()
            if new_code == code:
                new_code = ""
            if not fields and weekly is None and not new_code:
                self.send_json({"ok": False, "error": "Nothing changed."}, 400)
                return
            yrs, _ = years_index()
            targets = [str(y) for y in (b.get("years") or []) if str(y) in yrs]
            if not targets:
                self.send_json({"ok": False, "error": "No valid target years."}, 400)
                return
            if new_code:
                # the code has to stay unique per year, or every code-matched lookup
                # (imports, PO matching, prev-year comparison) becomes ambiguous
                clash = []
                for y in targets:
                    m = read_json(DATA / y / "master.json", None)
                    if not m:
                        continue
                    if any(str(s.get("code", "")).strip() == new_code
                           and str(s.get("code", "")).strip() != code for s in m["skus"]):
                        clash.append(y)
                if clash:
                    self.send_json({"ok": False,
                                    "error": f"'{new_code}' is already used by another product in "
                                             f"{', '.join(clash)}. Product codes must be unique."}, 400)
                    return
            changed = sorted(list(fields.keys()) + (["base_forecast"] if weekly else [])
                             + (["code"] if new_code else []))
            record_change("edit", f"Product details {code}" + (f" → {new_code}" if new_code else ""),
                          f"{', '.join(changed)} · {', '.join(targets)}",
                          [f"{y}/master.json" for y in targets]
                          # setting Not Live drops that line's proposed rebuys
                          + ([f"{y}/proposed.json" for y in targets] if fields.get("status") == "Not Live" else []))
            applied, missing = {}, []
            for y in targets:
                mpath = DATA / y / "master.json"
                master = read_json(mpath, None)
                if not master:
                    continue
                n = 0
                for s in master["skus"]:
                    if str(s.get("code", "")).strip() != code:
                        continue
                    for k, v in fields.items():
                        if k == "cbm" and v is not None and s.get("cbm") != v:
                            s["cbm_prev"] = s.get("cbm")
                        if k == "fc_pinned" and not v:
                            s.pop("fc_pinned", None)
                            continue
                        s[k] = v
                        tag = SRC.get(k)
                        if tag:
                            s[tag] = "calc" if (k == "cbm" and str(b.get("cbmSrc")) == "calc") else "manual"
                    if weekly is not None:
                        s["base_forecast"] = list(weekly)
                        s["base_forecast_src"] = "manual"
                    if new_code:
                        s["code_prev"] = code       # what it was, so the rename is traceable
                        s["code"] = new_code
                    n += 1
                # a product moved to a supplier this year doesn't know about yet
                sup = fields.get("supplier")
                if n and sup and not any(str(x.get("name", "")).strip() == sup
                                         for x in master.get("suppliers", [])):
                    master.setdefault("suppliers", []).append({"name": sup})
                if not n:
                    missing.append(y)
                write_atomic(mpath, json.dumps(master))
                if fields.get("status") == "Not Live":
                    drop_not_live_proposals(DATA / y, master)
                applied[y] = n
            self.send_json({"ok": True, "code": new_code or code, "oldCode": code,
                            "renamed": bool(new_code), "years": targets, "applied": applied,
                            "changed": changed, "missing": missing})
        except Exception as exc:
            self.send_json({"ok": False, "error": str(exc)}, 500)

    # ---- bulk carton dimensions from the Tradeplan "TIxHI" sheet ----
    # ---- PIM product export: cartons (CARTONS tab) + Ti / Hi / Full Pallet Qty / Pallet Type (PRODUCT_CORE) ----
    # The PIM's pallet types group into the warehouse capacity pools the Tradeplan measures
    # (Settings → Capacity & weeks). A type not listed here keeps the product's current pool.
    PIM_POOL = {"STD_WHITE": "Pallet", "STD_CHEP": "Pallet", "EUR_WHITE": "Pallet",
                "SM_STILLAGE": "Stillage", "LG_STILLAGE": "Stillage", "CAGE": "Stillage",
                "OVERSIZE": "Large Pallet"}

    @staticmethod
    def aggregate_pim(raw):
        """Read a PIM product export → {code: {only the fields the export actually has}}:
          cartons  — from CARTONS: the 'Outer' cartons (pack = their 'Per') where a product has
                     them; a 'Single Product' box listed beside an 'Inner' (no Outer) is the outer,
                     pack = the Inner's Per / Full Pallet Qty ÷ (Ti x Hi) — when a full pallet of it as
                     one unit couldn't physically fit (see below); else its
                     'Single Product' boxes, repeated once per unit of the
                     Purchase Pack Size so the set covers `pack` units (the Tradeplan's carton
                     model: CBM = Σ volume ÷ pack; the largest box sets the pallet fit).
                     'Inner' cartons sit inside an outer and are ignored; '-' = no cartons set.
          pack     — Purchase Pack Size (order multiples) — or the outer's Per.
          ti, hi, fpq — Ti, Hi, Full Pallet Qty (units per space); 0 / blank = not set.
          pim      — Pallet Type (STD_WHITE, LG_STILLAGE, OVERSIZE…).
        A value that is blank / 0 in the export is simply absent, so the Tradeplan keeps its own."""
        import io
        import warnings
        import openpyxl
        with warnings.catch_warnings():
            warnings.simplefilter("ignore")
            wb = openpyxl.load_workbook(io.BytesIO(raw), read_only=True, data_only=True)
        names = {n.strip().upper(): n for n in wb.sheetnames}
        if "PRODUCT_CORE" not in names or "CARTONS" not in names:
            raise ValueError("This isn't a PIM product export — it needs the PRODUCT_CORE and CARTONS tabs.")

        def num(v):
            try:
                f = float(v)
                return f if f == f else None
            except (TypeError, ValueError):
                return None

        def table(sheet):
            rows = wb[names[sheet]].iter_rows(values_only=True)
            head = [str(c or "").strip().lower() for c in (next(rows, None) or [])]
            return head, rows

        h, rows = table("PRODUCT_CORE")
        need = ["product code", "pallet type", "full pallet qty", "ti", "hi"]
        miss = [k for k in need if k not in h]
        if miss:
            raise ValueError("PRODUCT_CORE is missing: " + ", ".join(miss))
        ix = {k: h.index(k) for k in h if k}
        core = {}
        for r in rows:
            if not r or ix["product code"] >= len(r):
                continue
            code = str(r[ix["product code"]] or "").strip()
            if not code:
                continue
            g = lambda k: r[ix[k]] if k in ix and ix[k] < len(r) else None
            rec = {}
            pt = str(g("pallet type") or "").strip().upper()
            if pt:
                rec["pim"] = pt
            fpq, ti, hi = num(g("full pallet qty")), num(g("ti")), num(g("hi"))
            if fpq and fpq > 0:
                rec["fpq"] = fpq
                if ti and ti > 0:
                    rec["ti"] = ti
                if hi and hi > 0:
                    rec["hi"] = hi
            pack = num(g("purchase pack size"))
            if pack and pack >= 1:
                rec["pack"] = int(round(pack))
            core[code] = rec

        h, rows = table("CARTONS")
        need = ["sku", "carton length", "carton width", "carton height", "carton type", "per"]
        miss = [k for k in need if k not in h]
        if miss:
            raise ValueError("CARTONS is missing: " + ", ".join(miss))
        ix = {k: h.index(k) for k in h if k}
        boxes = {}
        for r in rows:
            if not r or not r[ix["sku"]]:
                continue
            code = str(r[ix["sku"]]).strip()
            l, w, hh = num(r[ix["carton length"]]), num(r[ix["carton width"]]), num(r[ix["carton height"]])
            kind = str(r[ix["carton type"]] or "").strip().lower()
            if not (l and w and hh and l > 0 and w > 0 and hh > 0) or kind not in ("outer", "single product", "inner"):
                continue
            box = {"l": round(l, 2), "w": round(w, 2), "h": round(hh, 2)}
            kg = num(r[ix["carton weight"]]) if "carton weight" in ix else None
            if kg and kg > 0:
                box["kg"] = round(kg, 3)
            per = num(r[ix["per"]]) or 1
            boxes.setdefault(code, []).append((kind, max(1, int(round(per))), box))

        for code, bx in boxes.items():
            rec = core.setdefault(code, {})
            outers = [(p_, b) for k, p_, b in bx if k == "outer"]
            singles = [b for k, _, b in bx if k == "single product"]
            inners = [p_ for k, p_, _ in bx if k == "inner"]
            # Which box holds how many units is not always typed right in the PIM: a pack carton can
            # be typed "Single Product" (or an Outer with Per 1). The PIM's own pallet maths says how
            # many units a box would hold if Ti x Hi counted it — n = Full Pallet Qty / (Ti x Hi), or
            # an Inner's Per — and the pallet's volume decides: if a full pallet of the box as ONE unit
            # couldn't physically fit (FPQ x box volume > ~2 m3 a pallet, 3.2 m3 a stillage / large
            # pallet), the box is the n-unit pack carton. (BBQ cover: 300 x 0.036 m3 = 10.6 m3 → a
            # 10-pack; a smaller cover: 200 x 0.004 = 0.85 m3 → one cover a box, as listed.)
            n = None
            if rec.get("fpq") and rec.get("ti") and rec.get("hi"):
                n = rec["fpq"] / (rec["ti"] * rec["hi"])
                n = int(round(n)) if abs(n - round(n)) < 0.01 and round(n) >= 2 else None
            if not n and inners:
                n = max(inners) if max(inners) >= 2 else None
            cap = 2.0 if Handler.PIM_POOL.get(rec.get("pim"), "Pallet") == "Pallet" else 3.2

            def too_big_as_unit(set_boxes):
                vol = sum(b["l"] * b["w"] * b["h"] for b in set_boxes) / 1e6
                return bool(rec.get("fpq")) and rec["fpq"] * vol > cap
            if outers:
                rec["cartons"] = [dict(b) for _, b in outers]
                rec["pack"] = outers[0][0]
                if rec["pack"] == 1 and n and too_big_as_unit([b for _, b in outers]):
                    rec["pack"] = n
            elif n and singles and too_big_as_unit(singles):
                rec["cartons"] = [dict(b) for b in singles]
                rec["pack"] = n
            elif singles:
                pack = int(rec.get("pack") or 1)
                reps = max(1, min(pack, 40))            # sanity cap
                rec["cartons"] = [dict(b) for _ in range(reps) for b in singles]
                rec["pack"] = reps
        return {c: r for c, r in core.items() if r}

    def parse_pim(self):
        """Parse a PIM product export — preview only, nothing written."""
        try:
            length = int(self.headers.get("Content-Length", 0))
            data = self.aggregate_pim(self.rfile.read(length))
        except Exception as exc:
            self.send_json({"ok": False, "error": str(exc)}, 400)
            return
        types = {}
        for r in data.values():
            if r.get("pim"):
                types[r["pim"]] = types.get(r["pim"], 0) + 1
        self.send_json({"ok": True, "pim": data, "products": len(data), "palletTypes": types,
                        "pools": self.PIM_POOL})

    def apply_pim(self, qs):
        """Write the PIM export's carton sizes / pack / Ti / Hi / Full Pallet Qty / pallet type into
        master.json for the given years, by code. Only fields the export holds are written (blank /
        0 keeps the Tradeplan's value). Cartons also re-derive CBM per unit (Σ volume ÷ pack,
        cbm_src='calc', as the carton editor does); Full Pallet Qty becomes the units per space
        (fpq_src='pim'); the pallet type is kept as `pim_pallet` and sets the capacity pool
        (`pallet_type`) — Racking stays Racking within the pallet pool. One revertable change."""
        try:
            length = int(self.headers.get("Content-Length", 0))
            body = json.loads(self.rfile.read(length)) if length else {}
            src = body.get("pim") or {}
            yrs, _ = years_index()
            targets = [str(y) for y in (body.get("years") or []) if str(y) in yrs]
            if not targets or not src:
                self.send_json({"ok": False, "error": "Nothing to apply."}, 400)
                return
            record_change("upload", "PIM product data", "cartons, pack, Ti/Hi, full pallet qty, pallet type · " + ", ".join(targets),
                          [f"{y}/master.json" for y in targets])
            stats = {}
            for y in targets:
                mpath = DATA / y / "master.json"
                master = read_json(mpath, None)
                if not master:
                    continue
                st = {"products": 0, "cartons": 0, "cbm": 0, "fpq": 0, "pool": 0, "pim": 0}
                for sku in master["skus"]:
                    rec = src.get(str(sku.get("code", "")).strip())
                    if not rec:
                        continue
                    st["products"] += 1
                    cartons = [c for c in (rec.get("cartons") or []) if c.get("l") and c.get("w") and c.get("h")]
                    if cartons:
                        sku["cartons"] = [{k: float(v) for k, v in c.items() if k in ("l", "w", "h", "kg")} for c in cartons]
                        sku["cartons_src"] = "pim"
                        st["cartons"] += 1
                        pack = max(1, int(rec.get("pack") or 1))
                        sku["pack_size"] = pack
                        vol = sum(c["l"] * c["w"] * c["h"] for c in sku["cartons"])
                        cbm = round(vol / 1e6 / pack, 4)
                        if abs((sku.get("cbm") or 0) - cbm) > 1e-4:
                            st["cbm"] += 1
                            sku["cbm_prev"] = sku.get("cbm")
                        sku["cbm"] = cbm
                        sku["cbm_src"] = "calc"
                    elif rec.get("pack"):
                        sku["pack_size"] = max(1, int(rec["pack"]))
                    if rec.get("fpq"):
                        if abs((sku.get("fpq") or 0) - float(rec["fpq"])) > 1e-9:
                            st["fpq"] += 1
                        sku["fpq"] = float(rec["fpq"])
                        sku["fpq_src"] = "pim"
                    for k in ("ti", "hi"):
                        if rec.get(k):
                            sku[k] = float(rec[k])
                    pt = rec.get("pim")
                    if pt:
                        sku["pim_pallet"] = pt
                        st["pim"] += 1
                        pool = self.PIM_POOL.get(pt)
                        if pool:
                            new = "Racking" if (pool == "Pallet" and sku.get("pallet_type") == "Racking") else pool
                            if sku.get("pallet_type") != new:
                                st["pool"] += 1
                            sku["pallet_type"] = new
                write_atomic(mpath, json.dumps(master))
                stats[y] = st
            self.send_json({"ok": True, "years": targets, "stats": stats})
        except Exception as exc:
            self.send_json({"ok": False, "error": str(exc)}, 500)

    @staticmethod
    def aggregate_tixhi(raw):
        """Read the Tradeplan 'TIxHI' sheet → per-code carton dimensions + pack size.

        Columns are found by header name: Product, Pack Size, Number of Cartons,
        Length/Width/Height (one carton, cm) and — for comparison only — Full Pallet
        Qty and Pallet Type. A product listing N cartons is stored as N identical
        boxes, which reproduces the workbook's own CBM for 418 of 490 products
        (CBM = Σ L×W×H ÷ 1e6 ÷ pack size). The sheet carries no carton weights.
        First row per code wins (the sheet repeats codes)."""
        import io
        import warnings
        import openpyxl
        with warnings.catch_warnings():
            warnings.simplefilter("ignore")
            wb = openpyxl.load_workbook(io.BytesIO(raw), read_only=True, data_only=True)
            ws = wb["TIxHI"] if "TIxHI" in wb.sheetnames else wb.active
            rows = ws.iter_rows(values_only=True)
            header = next(rows, None)
            if not header:
                raise ValueError("The sheet is empty.")

            def find(*names):
                want = {x.lower() for x in names}
                return next((j for j, c in enumerate(header)
                             if isinstance(c, str) and c.strip().lower() in want), None)

            c_code, c_pack = find("product", "cmp_product"), find("pack size")
            c_ncart, c_fpq = find("number of cartons"), find("full pallet qty")
            c_type = find("pallet type")
            c_l, c_w, c_h = find("length"), find("width"), find("height")
            if c_code is None or c_l is None or c_w is None or c_h is None:
                raise ValueError("Expected a 'TIxHI' sheet with Product and Length/Width/Height columns.")

            def num(r, j):
                if j is None or j >= len(r):
                    return None
                try:
                    return float(r[j])
                except (TypeError, ValueError):
                    return None

            out, seen = {}, 0
            for r in rows:
                if not r or c_code >= len(r) or not isinstance(r[c_code], str):
                    continue
                code = r[c_code].strip()
                if not code or code in out:
                    continue
                seen += 1
                l, w, h = num(r, c_l), num(r, c_w), num(r, c_h)
                if not (l and w and h and l > 0 and w > 0 and h > 0):
                    continue
                pack = max(1, int(num(r, c_pack) or 1))
                ncart = max(1, int(num(r, c_ncart) or 1))
                ncart = min(ncart, 20)          # sanity cap: identical-box expansion
                box = {"l": round(l, 2), "w": round(w, 2), "h": round(h, 2)}
                ptype = r[c_type] if (c_type is not None and c_type < len(r)) else None
                out[code] = {"cartons": [dict(box) for _ in range(ncart)], "pack": pack,
                             "excelFpq": num(r, c_fpq),
                             "excelType": ptype.strip() if isinstance(ptype, str) else None}
            return out, seen

    def parse_tixhi(self):
        """Parse an uploaded Tradeplan workbook's TIxHI sheet — preview only, nothing written."""
        try:
            length = int(self.headers.get("Content-Length", 0))
            cartons, count = self.aggregate_tixhi(self.rfile.read(length))
        except Exception as exc:
            self.send_json({"ok": False, "error": str(exc)}, 400)
            return
        self.send_json({"ok": True, "cartons": cartons, "fileSkus": count})

    def apply_tixhi(self, qs):
        """Write carton dimensions + pack size into master.json for the given years,
        matched by code. Deliberately does NOT touch cbm, fpq or pallet_type: the
        workbook's own 'Full Pallet Qty' stays in charge of warehouse spacing until the
        user reviews a product in the carton editor. Revertable changelog entry."""
        try:
            length = int(self.headers.get("Content-Length", 0))
            body = json.loads(self.rfile.read(length)) if length else {}
            src = body.get("cartons") or {}
            yrs, _ = years_index()
            targets = [str(y) for y in (body.get("years") or []) if str(y) in yrs]
            if targets:
                record_change("upload", "Carton dimensions", ", ".join(targets),
                              [f"{y}/master.json" for y in targets])
            applied = {}
            for y in targets:
                mpath = DATA / y / "master.json"
                master = read_json(mpath, None)
                if not master:
                    continue
                n = 0
                for s in master["skus"]:
                    rec = src.get(s.get("code"))
                    if not rec or not rec.get("cartons"):
                        continue
                    s["cartons"] = [{"l": float(c["l"]), "w": float(c["w"]), "h": float(c["h"])}
                                    for c in rec["cartons"]
                                    if c.get("l") and c.get("w") and c.get("h")]
                    s["pack_size"] = max(1, int(rec.get("pack") or 1))
                    s["cartons_src"] = "import"
                    n += 1
                write_atomic(mpath, json.dumps(master))
                applied[y] = n
            self.send_json({"ok": True, "applied": applied, "years": targets})
        except Exception as exc:
            self.send_json({"ok": False, "error": str(exc)}, 500)

    # ---- catalogue status + outstanding purchases (from the "Buying Report") ----
    @staticmethod
    def aggregate_buying(raw):
        """Read a Buying Report → {code: {status, osPurchases, stock, buyer}} for WEBSA rows only.
        Columns: B=product code, D=location (keep only 'WEBSA'), E=catalog status
        (LIVE/NOT LIVE → Live/Not Live), F=Buyer ("Amy - CBON" → "Amy"), H=Stock (live
        warehouse stock), M=OS Purchases — or wherever a header row (Product / Location /
        Catalog Status / Buyer / Stock / OS Purchases) puts them, so a raw export starting
        at column A reads too."""
        import io
        import warnings
        import openpyxl
        def norm_status(v):
            s = str(v or "").strip().upper()
            if s == "LIVE":
                return "Live"
            if s in ("NOT LIVE", "NOTLIVE", "NOT-LIVE"):
                return "Not Live"
            return None
        out, n = {}, 0
        # fixed layout (B code, D location, E status, H stock, M OS) unless a header row
        # names the columns — a raw export starts at column A, with title rows above
        col = {"code": 1, "loc": 3, "status": 4, "buyer": 5, "stock": 7, "osp": 12}
        def header_cols(row):
            names = [str(c or "").strip().lower() for c in row]
            if "location" not in names or not ({"catalog status", "catalogue status"} & set(names)):
                return None
            found = {"loc": names.index("location"),
                     "status": names.index("catalog status" if "catalog status" in names else "catalogue status")}
            for key, want in (("code", ("product", "product code")), ("stock", ("stock",)),
                              ("osp", ("os purchases", "os")), ("buyer", ("buyer",))):
                j = next((names.index(w) for w in want if w in names), None)
                if j is not None:
                    found[key] = j
            return {**col, **found} if "code" in found else None
        with warnings.catch_warnings():
            warnings.simplefilter("ignore")
            wb = openpyxl.load_workbook(io.BytesIO(raw), read_only=True, data_only=True)
            ws = wb.active
            hdr_seen = False
            for i, row in enumerate(ws.iter_rows(values_only=True)):
                if not row:
                    continue
                if not hdr_seen and i < 30:
                    h = header_cols(row)
                    if h:
                        col, hdr_seen = h, True
                        continue                               # the header row itself
                if i == 0 or len(row) < 5:
                    continue                                   # header / too-short
                def cell(k):
                    j = col[k]
                    return row[j] if j < len(row) else None
                loc = str(cell("loc") or "").strip().upper()
                if loc != "WEBSA":
                    continue                                   # only the WEBSA location
                code = str(cell("code") or "").strip()         # product code
                if not code:
                    continue
                rec = {}
                st = norm_status(cell("status"))                # catalog status
                if st:
                    rec["status"] = st
                stk = cell("stock")                             # live warehouse stock
                if isinstance(stk, (int, float)):
                    rec["stock"] = float(stk)
                osp = cell("osp")                               # OS Purchases
                if isinstance(osp, (int, float)):
                    rec["osPurchases"] = round(float(osp))
                by = str(cell("buyer") or "").split(" - ")[0].strip()   # "Amy - CBON" → "Amy"
                if by and by.lower() != "none":
                    rec["buyer"] = by
                if rec:
                    out[code] = rec
                    n += 1
        return out, n

    def parse_buying(self):
        """Parse an uploaded Buying Report and return per-SKU catalogue status + outstanding
        purchases (WEBSA rows only). Nothing changes yet — the client previews then applies."""
        try:
            length = int(self.headers.get("Content-Length", 0))
            buying, count = self.aggregate_buying(self.rfile.read(length))
        except Exception as exc:
            self.send_json({"ok": False, "error": str(exc)}, 400)
            return
        self.send_json({"ok": True, "buying": buying, "fileSkus": count})

    def apply_buying(self, qs):
        """Write catalogue status + outstanding-purchase quantities into master.json for the
        given years, matched by code (WEBSA rows only, from the client).

        The report's free-stock figure is also RECORDED against the week it was taken in
        (`stock_snap[week]`), not just overwritten onto stock_now. That gives the plan a
        real, measured stock history — one reading per Monday — instead of a figure
        inferred by chaining arrivals and sales, which silently loses any receipt that
        was never keyed as a committed order."""
        try:
            length = int(self.headers.get("Content-Length", 0))
            body = json.loads(self.rfile.read(length)) if length else {}
            buying = body.get("buying") or {}
            # codes the user ticked for the Graveyard (no longer on the report)
            remove = {str(c).strip() for c in (body.get("remove") or []) if str(c).strip()}
            snap_week = int(body.get("week") or 0)
            yrs, _ = years_index()
            targets = [str(y) for y in (body.get("years") or []) if str(y) in yrs]
            if targets:
                record_change("upload", "Buying report", "catalogue status, stock & OS purchases · " + ", ".join(targets),
                              [f"{y}/master.json" for y in targets]
                              + [f"{y}/proposed.json" for y in targets])   # Not Live lines lose proposals
            applied, removed, restored = {}, {}, {}
            for y in targets:
                mpath = DATA / y / "master.json"
                master = read_json(mpath, None)
                if not master:
                    continue
                nrem = nres = 0
                for s in master["skus"]:
                    code = s.get("code")
                    if code in buying:
                        nres += graveyard_restore(s)    # back on the report → back in the plan
                    elif code in remove:
                        nrem += graveyard_remove(s)
                removed[y], restored[y] = nrem, nres
                # the reading is a stock position in the year being TRADED; a forecast
                # year (no actuals yet) takes the live figure but keeps no history, else
                # e.g. a 2026 W42 reading would land in October 2027
                trading = int(master.get("data_week") or 1) > 1
                year_snap = snap_week if trading else 0
                n = 0
                for s in master["skus"]:
                    rec = buying.get(s.get("code"))
                    if not rec:
                        continue
                    touched = False
                    if rec.get("status"):
                        s["status"] = rec["status"]
                        touched = True
                    if rec.get("osPurchases") is not None:
                        s["os_purchases"] = rec["osPurchases"]
                        touched = True
                    if rec.get("buyer"):                    # the report's buyer (read by the Sell-through Tracker)
                        s["buyer"] = rec["buyer"]
                        touched = True
                    if rec.get("stock") is not None:
                        s["stock_now"] = rec["stock"]
                        if 1 <= year_snap <= 53:
                            snap = s.get("stock_snap") or [None] * 53
                            while len(snap) < 53:
                                snap.append(None)
                            snap[year_snap - 1] = rec["stock"]
                            s["stock_snap"] = snap
                        touched = True
                    if touched:
                        n += 1
                if 1 <= year_snap <= 53:
                    weeks_meta = master.get("stock_snap_weeks") or {}
                    weeks_meta[str(year_snap)] = _today_iso()
                    master["stock_snap_weeks"] = weeks_meta
                    # re-chain from this reading up to the last actualised week, so the
                    # snapshot corrects the weeks around it straight away (a Monday
                    # reading of the current week anchors last week's closing)
                    ords = read_json(DATA / y / "orders.json", {}) or {}
                    closed = int(master.get("data_week") or 1) - 1
                    rechain_running_stock(master, ords, min(year_snap, closed + 1), closed)
                write_atomic(mpath, json.dumps(master))
                drop_not_live_proposals(DATA / y, master)
                applied[y] = n
            self.send_json({"ok": True, "applied": applied, "years": targets, "week": snap_week,
                            "removed": removed, "restored": restored})
        except Exception as exc:
            self.send_json({"ok": False, "error": str(exc)}, 500)

    def set_removed(self, qs):
        """Move products into (removed=true) or back out of (false) the Graveyard by hand,
        for the given years, matched by code."""
        try:
            length = int(self.headers.get("Content-Length", 0))
            b = json.loads(self.rfile.read(length)) if length else {}
            codes = {str(c).strip() for c in (b.get("codes") or []) if str(c).strip()}
            to_removed = bool(b.get("removed"))
            yrs, _ = years_index()
            targets = [str(y) for y in (b.get("years") or []) if str(y) in yrs]
            if not codes or not targets:
                self.send_json({"ok": False, "error": "No products or years given."}, 400)
                return
            first = sorted(codes)[0] + (f" +{len(codes) - 1}" if len(codes) > 1 else "")
            record_change("edit", ("Graveyard: removed " if to_removed else "Graveyard: restored ") + first,
                          f"{len(codes)} product(s) · {', '.join(targets)}",
                          [f"{y}/master.json" for y in targets] + [f"{y}/proposed.json" for y in targets])
            applied = {}
            for y in targets:
                mpath = DATA / y / "master.json"
                master = read_json(mpath, None)
                if not master:
                    continue
                n = 0
                for s in master["skus"]:
                    if str(s.get("code", "")).strip() in codes:
                        n += graveyard_remove(s) if to_removed else graveyard_restore(s)
                if n:
                    write_atomic(mpath, json.dumps(master))
                    drop_not_live_proposals(DATA / y, master)
                applied[y] = n
            self.send_json({"ok": True, "applied": applied, "years": targets})
        except Exception as exc:
            self.send_json({"ok": False, "error": str(exc)}, 500)

    # ---- per-product duty rates (from the Tradeplan "Landed Costs" sheet, col "Duty Rate") ----
    @staticmethod
    def aggregate_duty(raw):
        """Read the Tradeplan 'Landed Costs' sheet → {code: duty_pct}. Finds the header row
        containing 'Duty Rate', plus the product-code column ('cmp_product' or 'Product').
        Stored fractions (0.06) are returned as percentages (6.0); values already >=1 are kept."""
        import io
        import warnings
        import openpyxl
        out, n = {}, 0
        with warnings.catch_warnings():
            warnings.simplefilter("ignore")
            wb = openpyxl.load_workbook(io.BytesIO(raw), read_only=True, data_only=True)
            ws = wb.active
            rows = list(ws.iter_rows(values_only=True))
            hdr = next((i for i, r in enumerate(rows)
                        if r and any(isinstance(c, str) and c.strip().lower() == "duty rate" for c in r)), None)
            if hdr is None:
                raise ValueError("Couldn't find a 'Duty Rate' column in the sheet.")
            header = rows[hdr]
            def find(*names):
                want = {x.lower() for x in names}
                return next((j for j, c in enumerate(header)
                             if isinstance(c, str) and c.strip().lower() in want), None)
            code_col, duty_col = find("cmp_product", "product"), find("duty rate")
            if code_col is None or duty_col is None:
                raise ValueError("Expected 'cmp_product' (or 'Product') and 'Duty Rate' columns.")
            for r in rows[hdr + 1:]:
                if not r or code_col >= len(r) or not r[code_col]:
                    continue
                code = str(r[code_col]).strip()
                d = r[duty_col] if duty_col < len(r) else None
                if code and isinstance(d, (int, float)):
                    out[code] = round(d * 100, 2) if abs(d) < 1 else round(d, 2)   # fraction → %
                    n += 1
        return out, n

    def parse_duty(self):
        """Parse an uploaded Landed Costs sheet and return per-SKU duty % (nothing changes yet)."""
        try:
            length = int(self.headers.get("Content-Length", 0))
            duty, count = self.aggregate_duty(self.rfile.read(length))
        except Exception as exc:
            self.send_json({"ok": False, "error": str(exc)}, 400)
            return
        self.send_json({"ok": True, "duty": duty, "fileSkus": count})

    def apply_duty(self, qs):
        """Write per-product duty % into master.json for the given years, matched by code."""
        try:
            length = int(self.headers.get("Content-Length", 0))
            body = json.loads(self.rfile.read(length)) if length else {}
            duty = body.get("duty") or {}
            yrs, _ = years_index()
            targets = [str(y) for y in (body.get("years") or []) if str(y) in yrs]
            if targets:
                record_change("upload", "Duty rates", ", ".join(targets),
                              [f"{y}/master.json" for y in targets])
            applied = {}
            for y in targets:
                mpath = DATA / y / "master.json"
                master = read_json(mpath, None)
                if not master:
                    continue
                n = 0
                for s in master["skus"]:
                    r = duty.get(s.get("code"))
                    if r is not None:
                        s["duty_rate"] = r
                        n += 1
                write_atomic(mpath, json.dumps(master))
                applied[y] = n
            self.send_json({"ok": True, "applied": applied, "years": targets})
        except Exception as exc:
            self.send_json({"ok": False, "error": str(exc)}, 500)

    def live_year_data_week(self):
        """`data_week` of the year that contains today (matched by each master's
        week1_start), or None if no held year covers today. Used to gate the
        channel-index weight basis: data_week < 2 means this year has no completed
        week yet (a fresh January), so we lean on last year's channel mix."""
        today = datetime.now().date()
        for yd in DATA.iterdir():
            if not yd.is_dir():
                continue
            m = read_json(yd / "master.json", None)
            if not m:
                continue
            try:
                y, mo, d = (int(x) for x in str(m.get("week1_start") or "").split("-"))
                off = (today - datetime(y, mo, d).date()).days
            except (ValueError, TypeError):
                continue
            if 0 <= off < 53 * 7:
                return int(m.get("data_week") or 1)
        return None

    # ---- channel index (per-SKU per-customer unit share + selling price) ----
    @staticmethod
    def aggregate_channelindex(raw, ty_ready=True):
        """Build the per-SKU per-customer channel index. Returns
        ( { skus: {code: [{c, r, p}]}, customers: {code: name} }, kept_rows, basis )
        — the client renormalises `r` to shares summing to 1, so `r` is a raw weight.

        Weight basis (NEW 'Channel Sales' format): normally each customer's
        **this-year units** (Sales Qty TY) — the current channel mix. When
        `ty_ready` is False (start of a new year, before a full week of TY data),
        weight by **last-year units** (Sales Qty LY) instead. Per SKU the basis
        falls back to the other year when the preferred one has no units for that
        product, so a line that only sold in one of the two years is still split
        rather than dropped. Price = this-year Average Selling Price, else LY Av
        Selling Price, else null (→ SKU ASP). Columns matched by header name.

        OLD forecasting-workbook format (a 'CustomerIndex' sheet + 'Add-ons pc'
        names, pre-computed ratios) stays supported as a fallback; basis 'ratio'."""
        import io
        import warnings
        import openpyxl

        def num(v):
            return float(v) if isinstance(v, (int, float)) else None

        with warnings.catch_warnings():
            warnings.simplefilter("ignore")
            wb = openpyxl.load_workbook(io.BytesIO(raw), read_only=True, data_only=True)

            # --- OLD format: explicit CustomerIndex sheet with pre-computed ratios ---
            if "CustomerIndex" in wb.sheetnames:
                skus, rows = {}, 0
                it = wb["CustomerIndex"].iter_rows(values_only=True)
                next(it, None)                                 # header
                for row in it:
                    code = str(row[0] or "").strip()
                    cust = str(row[1] or "").strip()
                    ratio = row[2] if len(row) > 2 else None
                    if not code or not cust or not isinstance(ratio, (int, float)) or ratio <= 0:
                        continue
                    price = row[3] if len(row) > 3 else None
                    skus.setdefault(code, []).append({
                        "c": cust, "r": round(float(ratio), 6),
                        "p": round(float(price), 4) if isinstance(price, (int, float)) else None})
                    rows += 1
                customers = {}
                if "Add-ons pc" in wb.sheetnames:
                    it = wb["Add-ons pc"].iter_rows(values_only=True)
                    next(it, None)
                    for row in it:
                        no = str(row[0] or "").strip()
                        nm = str(row[1] or "").strip()
                        if no and nm:
                            customers[no] = nm
                return {"skus": skus, "customers": customers}, rows, "ratio"

            # --- flat exports, columns matched by header name. Two layouts supported:
            #   'flat' : Product SKU / Customer Code / Sales Qty TY / Sales Qty LY / ASP
            #            (both-years export — weight TY units, LY fallback)
            #   'soh'  : cmp_product / soh_cusndcode / Quantity / Average Channel Sale
            #            Price £ — a single-period, single-channel (online) export with
            #            no TY/LY split, so weight by Quantity and price = Sales / Qty.
            ws = wb.active
            it = ws.iter_rows(values_only=True)
            col = {}
            fmt = None
            for hdr in it:                                     # find + map the header row
                lower = [str(c or "").strip().lower() for c in hdr]
                if "product sku" in lower and "customer code" in lower:
                    fmt = "flat"
                    col = {name: i for i, name in enumerate(lower)}
                    break
                if "cmp_product" in lower and "soh_cusndcode" in lower:
                    fmt = "soh"
                    col = {name: i for i, name in enumerate(lower)}
                    break
            if not fmt:
                raise ValueError("Couldn't find a Channel Sales header row — expected either "
                                 "'Product SKU' + 'Customer Code', or 'cmp_product' + 'soh_cusndcode'. "
                                 "Is this the Channel Sales export?")

            def cell(row, name):
                i = col.get(name)
                return row[i] if (i is not None and i < len(row)) else None

            # --- 'soh' layout: one period, one channel. Weight = Quantity (summed per
            # SKU+customer, dropping returns/credits); price = Sales / Qty. ---
            if fmt == "soh":
                agg, customers = {}, {}
                for row in it:
                    code = str(cell(row, "cmp_product") or "").strip()
                    cust = str(cell(row, "soh_cusndcode") or "").strip()
                    if not code or not cust:
                        continue
                    nm = str(cell(row, "[soh source acc name]") or "").strip()
                    if nm:
                        customers[cust] = nm
                    qty = num(cell(row, "quantity")) or 0.0
                    if qty <= 0:                               # skip returns/credits + zero-qty rows
                        continue
                    sales = num(cell(row, "sales")) or 0.0
                    e = agg.setdefault((code, cust), {"qty": 0.0, "sales": 0.0})
                    e["qty"] += qty
                    e["sales"] += sales
                skus, rows = {}, 0
                for (code, cust), e in agg.items():
                    if e["qty"] <= 0:
                        continue
                    price = e["sales"] / e["qty"] if e["qty"] > 0 else None
                    skus.setdefault(code, []).append({
                        "c": cust, "r": round(e["qty"], 4),
                        "p": round(price, 4) if (price and price > 0) else None})
                    rows += 1
                return {"skus": skus, "customers": customers}, rows, "online"

            # gather every customer row per SKU with both years' units + a price
            raw_by_code, customers = {}, {}
            for row in it:
                code = str(cell(row, "product sku") or "").strip()
                cust = str(cell(row, "customer code") or "").strip()
                if not code or not cust:
                    continue
                name = str(cell(row, "customer name") or "").strip()
                if name:
                    customers[cust] = name
                ty = num(cell(row, "sales qty ty")) or 0.0
                ly = num(cell(row, "sales qty ly")) or 0.0
                if ty <= 0 and ly <= 0:                        # never bought this SKU → skip
                    continue
                price = num(cell(row, "average selling price"))
                if not (price and price > 0):
                    price = num(cell(row, "ly av selling price"))
                raw_by_code.setdefault(code, []).append({"c": cust, "ty": ty, "ly": ly, "p": price})

            primary, fallback = ("ty", "ly") if ty_ready else ("ly", "ty")
            skus, rows = {}, 0
            for code, lst in raw_by_code.items():
                # per SKU use the preferred year's units; fall back to the other year
                # only when the preferred year has no units for this product at all
                use = primary if sum(r[primary] for r in lst) > 0 else fallback
                for r in lst:
                    w = r[use]
                    if w <= 0:
                        continue
                    skus.setdefault(code, []).append({
                        "c": r["c"], "r": round(w, 4),
                        "p": round(r["p"], 4) if (r["p"] and r["p"] > 0) else None})
                    rows += 1
        return {"skus": skus, "customers": customers}, rows, primary

    def parse_channelindex(self):
        """Parse + persist the channel index (GLOBAL, like the PO uploads). The weight
        basis is this-year units, unless the live year has no completed week yet
        (data_week < 2) — a fresh January — in which case last-year units are used."""
        try:
            dw = self.live_year_data_week()
            ty_ready = (dw is None) or (dw >= 2)   # ≥1 full week banked → trust this year
            length = int(self.headers.get("Content-Length", 0))
            data, rows, basis = self.aggregate_channelindex(self.rfile.read(length), ty_ready=ty_ready)
        except Exception as exc:
            self.send_json({"ok": False, "error": str(exc)}, 400)
            return
        data["importedAt"] = datetime.now().isoformat(timespec="seconds")
        data["basis"] = basis
        record_change("upload", "Channel index", f"{len(data['skus'])} SKUs · {rows} shares · basis {basis}", ["channel_index.json"])
        write_atomic((DATA / "channel_index.json"), json.dumps(data))
        self.send_json({"ok": True, "skus": len(data["skus"]), "rows": rows,
                        "customers": len(data["customers"]), "basis": basis})

    # ---- weekly actual sales (the "WKnn Sales" export: Product SKU / Sales TY £ / Qty TY units) ----
    @staticmethod
    def aggregate_wksales(raw):
        """Read one week's sales → ({code: {"val": £, "qty": units}}, rows, extra).
        Layouts, matched by header name:
          'weekly'  : Product SKU / Sales TY / Qty TY — the Weekly Sales export.
          'account' : the Sales by Account export, in either of its forms —
                        (Nov 2026 on) Product SKU / Customer Code / Customer Name /
                        Sales Value TY / Sales Qty TY (+ budget, LY, GM columns, ignored),
                        one row per product × customer including zero rows;
                        (before) cmp_product / soh_cusndcode / [SOH Source Acc Name] /
                        Sales / Quantity, sales rows only;
                        (daily) Channel Code / Channel Name / SKU Code / Sale Date / Sales /
                        Quantity (+ budget, cost, margin, ignored) — one row per customer ×
                        product × DAY. Rows are grouped by week commencing (Monday) and the
                        week holding most of the sales is the one read; rows from any other
                        week are left out and reported in `extra["otherWeeks"]`, with
                        `extra["weekCommencing"]` and `extra["days"]` (dates present) so the
                        preview can say which week it is and whether it's complete.
                      Same totals per product, plus each customer's units + £, which
                      `extra` carries ({"layout", "byCust": {code: {cust: [qty, £]}},
                      "customers": {cust: name}, "qtyCol"}) for the channel history.
        Units are net (returns/credits included), as the weekly report has them."""
        import io
        import warnings
        import openpyxl
        out, n = {}, 0
        with warnings.catch_warnings():
            warnings.simplefilter("ignore")
            wb = openpyxl.load_workbook(io.BytesIO(raw), read_only=True, data_only=True)
            ws = wb.active
            code_c = sales_c = qty_c = cust_c = name_c = date_c = hdr = None
            layout = qty_col = None
            by_cust, customers = {}, {}
            weeks = {}                                 # daily layout: w/c ISO -> {"out", "by", "rows", "live", "days"}
            for i, row in enumerate(ws.iter_rows(values_only=True)):
                if hdr is None:
                    lower = [str(c or "").strip().lower() for c in row]
                    if "product sku" in lower and "sales ty" in lower and "qty ty" in lower:
                        hdr, layout, qty_col = i, "weekly", "Qty TY"
                        code_c, sales_c, qty_c = lower.index("product sku"), lower.index("sales ty"), lower.index("qty ty")
                    elif ("product sku" in lower and "customer code" in lower
                          and "sales qty ty" in lower and "sales value ty" in lower):
                        hdr, layout, qty_col = i, "account", "Sales Qty TY"
                        code_c, sales_c, qty_c = lower.index("product sku"), lower.index("sales value ty"), lower.index("sales qty ty")
                        cust_c = lower.index("customer code")
                        name_c = lower.index("customer name") if "customer name" in lower else None
                    elif ("sku code" in lower and "channel code" in lower and "sale date" in lower
                          and "quantity" in lower and "sales" in lower):
                        hdr, layout, qty_col = i, "account", "Quantity"
                        code_c, sales_c, qty_c = lower.index("sku code"), lower.index("sales"), lower.index("quantity")
                        cust_c, date_c = lower.index("channel code"), lower.index("sale date")
                        name_c = lower.index("channel name") if "channel name" in lower else None
                    elif "cmp_product" in lower and "soh_cusndcode" in lower and "quantity" in lower and "sales" in lower:
                        hdr, layout, qty_col = i, "account", "Quantity"
                        code_c, sales_c, qty_c = lower.index("cmp_product"), lower.index("sales"), lower.index("quantity")
                        cust_c = lower.index("soh_cusndcode")
                        name_c = lower.index("[soh source acc name]") if "[soh source acc name]" in lower else None
                    continue
                code = str(row[code_c] or "").strip() if len(row) > code_c else ""
                val = row[sales_c] if len(row) > sales_c else None
                qty = row[qty_c] if len(row) > qty_c else None
                if not code or not isinstance(qty, (int, float)):
                    continue
                v = float(val) if isinstance(val, (int, float)) else 0.0
                cust = (str(row[cust_c] or "").strip() if len(row) > cust_c else "") if layout == "account" else ""
                if cust == LPLUS_CUSTOMER:
                    v /= LPLUS_VAT_DIV                 # Next L+ is at Next's retail price inc VAT; everything else is ex VAT
                t_out, t_by = out, by_cust
                if date_c is not None:                 # daily rows → their week's bucket
                    dv = row[date_c] if len(row) > date_c else None
                    if isinstance(dv, datetime):
                        dv = dv.date()
                    elif not isinstance(dv, date):
                        try:
                            dv = datetime.strptime(str(dv).strip()[:10], "%Y-%m-%d").date()
                        except ValueError:
                            try:
                                dv = datetime.strptime(str(dv).strip()[:10], "%d/%m/%Y").date()
                            except ValueError:
                                continue               # no readable date → can't place the row in a week
                    wc = (dv - timedelta(days=dv.weekday())).isoformat()
                    b = weeks.setdefault(wc, {"out": {}, "by": {}, "rows": 0, "live": 0, "qty": 0.0, "val": 0.0, "days": set()})
                    b["rows"] += 1
                    b["days"].add(dv.isoformat())
                    b["qty"] += float(qty)
                    b["val"] += v
                    if qty or v:
                        b["live"] += 1
                    t_out, t_by = b["out"], b["by"]
                rec = t_out.setdefault(code, {"val": 0.0, "qty": 0.0})
                rec["qty"] += float(qty)
                rec["val"] += v
                if layout == "account":
                    if cust and name_c is not None and len(row) > name_c and row[name_c]:
                        customers.setdefault(cust, str(row[name_c]).strip())
                    if cust and (qty or v):          # the new layout lists every customer, mostly zeros
                        e = t_by.setdefault(code, {}).setdefault(cust, [0.0, 0.0])
                        e[0] += float(qty)
                        e[1] += v
                n += 1
            if hdr is None:
                raise ValueError("Couldn't find a weekly sales header — expected 'Product SKU' / 'Sales TY' / 'Qty TY' "
                                 "(Weekly Sales), or 'Product SKU' / 'Customer Code' / 'Sales Value TY' / 'Sales Qty TY', "
                                 "'SKU Code' / 'Channel Code' / 'Sale Date' / 'Sales' / 'Quantity' "
                                 "or 'cmp_product' / 'soh_cusndcode' / 'Sales' / 'Quantity' (Sales by Account).")
        extra = {"layout": layout, "byCust": by_cust, "customers": customers, "qtyCol": qty_col}
        if date_c is not None:
            if not weeks:
                raise ValueError("No rows with a readable Sale Date in this daily Sales by Account file.")
            main = max(weeks, key=lambda k: (weeks[k]["live"], weeks[k]["rows"]))
            out, extra["byCust"] = weeks[main]["out"], weeks[main]["by"]
            n = weeks[main]["rows"]
            extra["weekCommencing"] = main
            extra["days"] = sorted(weeks[main]["days"])
            extra["otherWeeks"] = [{"weekCommencing": k, "rows": b["rows"], "salesRows": b["live"],
                                    "qty": round(b["qty"], 2), "val": round(b["val"], 2), "days": sorted(b["days"])}
                                   for k, b in sorted(weeks.items()) if k != main]
        return out, n, extra

    def parse_wksales(self):
        """Parse an uploaded weekly sales export and return per-SKU sales £. Nothing
        changes yet — the client previews (converting £ → units by ASP) then applies."""
        try:
            length = int(self.headers.get("Content-Length", 0))
            sales, count, extra = self.aggregate_wksales(self.rfile.read(length))
        except Exception as exc:
            self.send_json({"ok": False, "error": str(exc)}, 400)
            return
        self.send_json({"ok": True, "sales": sales, "fileRows": count, "layout": extra["layout"],
                        "byCust": extra["byCust"], "customers": extra["customers"], "qtyCol": extra["qtyCol"],
                        "weekCommencing": extra.get("weekCommencing"), "days": extra.get("days"),
                        "otherWeeks": extra.get("otherWeeks")})

    def apply_wksales(self, qs):
        """Write one week's actual sales units (file's 'Qty TY') into the year's
        master.json, stamp each seller's weekly ASP (asp_wk = Sales TY / Qty TY),
        and advance the actuals/forecast boundary: data_week = max(data_week, week+1).
        Closing stock is CHAINED for every SKU (sold or not) from the uploaded week
        through the last actualised week: running_stock[w] = previous week's closing
        + committed arrivals − actual units sold, re-anchored on any Buying Report
        stock reading held for a week (see rechain_running_stock). Re-applying a past
        week simply re-chains it and every later actualised week.

        A Sales by Account upload also sends `channel` = {"byCust": {code: {cust: [qty, £]}},
        "customers": {...}}: that week's slot in the channel history is replaced with it and
        the channel index is rebuilt from the last 52 weeks."""
        try:
            ydir, year = year_dir(qs)
            length = int(self.headers.get("Content-Length", 0))
            body = json.loads(self.rfile.read(length)) if length else {}
            week = int(body.get("week") or 0)
            units = body.get("units") or {}
            wkasp = body.get("wkasp") or {}
            if not (1 <= week <= 53):
                self.send_json({"ok": False, "error": f"week {week} out of range"}, 400)
                return
            mpath = ydir / "master.json"
            master = read_json(mpath, None)
            if not master:
                self.send_json({"ok": False, "error": f"no master.json for {year}"}, 500)
                return
            orders = read_json(ydir / "orders.json", {}) or {}
            old_dw = int(master.get("data_week") or 1)
            closed_through = max(week, old_dw - 1)   # re-chain any later actualised weeks too
            n = 0
            for s in master["skus"]:
                code = s.get("code")
                u = units.get(code)
                act = s.get("actual") or [0] * 53
                while len(act) < 53:
                    act.append(0)
                if u is not None:
                    act[week - 1] = u
                    n += 1
                s["actual"] = act
                if wkasp.get(code) is not None:
                    s["asp_wk"] = wkasp[code]
                    s["asp_wk_week"] = week
            # closing stock is re-chained for every SKU, anchored on any real Buying
            # Report snapshot in the window (see rechain_running_stock)
            rechain_running_stock(master, orders, week, closed_through)
            new_dw = max(old_dw, week + 1)
            master["data_week"] = new_dw
            channel = body.get("channel") or None
            files = [f"{year}/master.json"] + ([CHANNEL_SALES, "channel_index.json"] if channel else [])
            label = f"Sales by Account · week {week}" if channel else f"Weekly sales · week {week}"
            record_change("upload", label, f"{n} products · {year}", files)
            write_atomic(mpath, json.dumps(master))
            idx_rows = None
            if channel:
                hist = read_json(DATA / CHANNEL_SALES, None) or {"weeks": {}, "customers": {}, "lplus_ex_vat": True}
                normalise_channel_history(hist)          # older history: Next L+ £ to ex VAT (once)
                hist.setdefault("weeks", {})[f"{year}|{week}"] = {
                    code: {c: [round(float(q), 4), round(float(v), 2)] for c, (q, v) in custs.items()}
                    for code, custs in (channel.get("byCust") or {}).items()}
                hist.setdefault("customers", {}).update(channel.get("customers") or {})
                hist["updatedAt"] = datetime.now().isoformat(timespec="seconds")
                write_atomic(DATA / CHANNEL_SALES, json.dumps(hist, separators=(",", ":")))
                index, idx_rows = rebuild_channel_index(hist)
                write_atomic(DATA / "channel_index.json", json.dumps(index))
            self.send_json({"ok": True, "applied": n, "week": week, "dataWeek": new_dw,
                            "year": year, "closedThrough": closed_through, "channelRows": idx_rows})
        except Exception as exc:
            self.send_json({"ok": False, "error": str(exc)}, 500)

    # ---- purchase-order / container parsing (PO ↔ container-date linking) ----
    @staticmethod
    def parse_po_websa(raw):
        """Parse a 'WEBSA Open PO Export'. One row per PO-line (PO × product). Returns
        { pos: {PO#: {supplier, lines:[{code, ordered, delivered, outstanding, due}]}},
          codes: [distinct product codes], rows }. Quantities outstanding = ordered-delivered."""
        import io
        import openpyxl
        wb = openpyxl.load_workbook(io.BytesIO(raw), read_only=True, data_only=True)
        ws = wb.active
        rows = ws.iter_rows(values_only=True)
        header = [("" if c is None else str(c)).strip().lower() for c in next(rows)]

        def col(*names):
            for want in names:
                for i, h in enumerate(header):
                    if h == want.lower():
                        return i
            # loose contains-match fallback
            for want in names:
                for i, h in enumerate(header):
                    if want.lower() in h:
                        return i
            return None

        ci_po = col("poit_costcode: websa", "po", "po number")
        ci_sup = col("plca applymap name", "supplier name", "supplier")
        ci_code = col("product code", "code")
        ci_ord = col("quantity ordered", "qty ordered", "ordered")
        ci_del = col("quantity delivered", "qty delivered", "delivered")
        ci_due = col("due date", "estimated uk arrival", "arrival date")
        if ci_po is None or ci_code is None:
            raise ValueError("Expected 'poit_costcode: WEBSA' and 'Product Code' columns.")
        pos, codes = {}, set()
        n = 0
        for row in rows:
            po = row[ci_po]
            code = row[ci_code]
            if not po or not code:
                continue
            n += 1
            po = str(po).strip().upper()
            code = str(code).strip()
            codes.add(code)
            ordered = _num(row[ci_ord]) if ci_ord is not None else 0
            delivered = _num(row[ci_del]) if ci_del is not None else 0
            entry = pos.setdefault(po, {"supplier": (str(row[ci_sup]).strip() if ci_sup is not None and row[ci_sup] else ""), "lines": []})
            entry["lines"].append({
                "code": code,
                "ordered": ordered,
                "delivered": delivered,
                "outstanding": max(0, ordered - delivered),
                "due": _isodate(row[ci_due]) if ci_due is not None else None,
            })
        wb.close()
        return {"pos": pos, "codes": sorted(codes), "rows": n}

    @staticmethod
    def parse_qlik(raw):
        """Parse a 'Qlik Container Export'. One row per container line; the 'Order' cell may
        list several PO numbers (consolidated container) and is often messy. Returns
        { dates: {PO#: [{deliveryCB, etaPort, etd, status, container, shipment, supplier}]},
          unparsed: [order cells with no PO], truncated: [cells ending 'etc'], rows }."""
        import io
        import openpyxl
        wb = openpyxl.load_workbook(io.BytesIO(raw), read_only=True, data_only=True)
        ws = wb.active
        rows = ws.iter_rows(values_only=True)
        header = [("" if c is None else str(c)).strip().lower() for c in next(rows)]

        def col(*names):
            for want in names:
                for i, h in enumerate(header):
                    if h == want.lower():
                        return i
            for want in names:
                for i, h in enumerate(header):
                    if want.lower() in h:
                        return i
            return None

        ci_ord = col("order")
        ci_sup = col("[supplier name]", "supplier name")
        ci_status = col("status")
        ci_etd = col("estimated date of departure", "etd")
        ci_eta = col("eta (arrival at uk port)", "eta")
        ci_cb = col("delivery date to cb", "delivery date")
        ci_cont = col("container no.", "container no", "container")
        ci_ship = col("shipment no", "shipment")
        if ci_ord is None:
            raise ValueError("Expected an 'Order' column in the container export.")
        dates, unparsed, truncated = {}, [], []
        n = 0
        for row in rows:
            order = row[ci_ord]
            if order is None or str(order).strip() == "":
                continue
            n += 1
            s = str(order)
            pos, has_etc = po_tokens(s)
            if has_etc:
                truncated.append(s.strip())
            if not pos:
                unparsed.append(s.strip())
                continue
            rec = {
                "deliveryCB": _isodate(row[ci_cb]) if ci_cb is not None else None,
                "etaPort": _isodate(row[ci_eta]) if ci_eta is not None else None,
                "etd": _isodate(row[ci_etd]) if ci_etd is not None else None,
                "status": (str(row[ci_status]).strip() if ci_status is not None and row[ci_status] is not None else ""),
                "container": (str(row[ci_cont]).strip() if ci_cont is not None and row[ci_cont] else ""),
                "shipment": (str(row[ci_ship]).strip() if ci_ship is not None and row[ci_ship] else ""),
                "supplier": (str(row[ci_sup]).strip() if ci_sup is not None and row[ci_sup] else ""),
            }
            for po in pos:
                dates.setdefault(po, []).append(rec)
        wb.close()
        # de-dupe diagnostic lists, keep them bounded
        unparsed = sorted(set(unparsed))
        truncated = sorted(set(truncated))
        return {"dates": dates, "unparsed": unparsed[:300], "unparsedCount": len(unparsed),
                "truncated": truncated[:300], "truncatedCount": len(truncated), "rows": n}

    def revert_change(self, qs):
        """Restore the data files a logged change touched, from its before-snapshot,
        then log the revert itself (not revertable). Returns the affected years so the
        client can reload."""
        try:
            cid = (qs.get("id") or [""])[0]
            obj = _read_changelog()
            entry = next((e for e in obj["entries"] if e.get("id") == cid), None)
            if not entry:
                self.send_json({"ok": False, "error": "change not found"}, 404)
                return
            if not entry.get("revertable") or entry.get("reverted"):
                self.send_json({"ok": False, "error": "this change can no longer be reverted"}, 400)
                return
            snap = read_json(SNAP_DIR / (cid + ".json"), None)
            if not snap or "files" not in snap:
                self.send_json({"ok": False, "error": "snapshot no longer available"}, 400)
                return
            restored = []
            for rel, content in snap["files"].items():
                p = DATA / rel
                if content is None:
                    if p.exists():
                        p.unlink()
                else:
                    p.parent.mkdir(parents=True, exist_ok=True)
                    write_atomic(p, content)
                restored.append(rel)
            entry["reverted"] = True
            entry["revertable"] = False
            entry["snap"] = False
            _delete_snapshot(cid)
            now = datetime.now()
            when = (entry.get("ts") or "")[:16].replace("T", " ")
            obj["entries"].insert(0, {
                "id": now.strftime("%Y%m%d%H%M%S%f"), "ts": now.isoformat(timespec="seconds"),
                "kind": "revert", "label": "Reverted: " + (entry.get("label") or ""),
                "detail": "Undid change from " + when, "files": [], "coalesceKey": None,
                "revertable": False, "reverted": False, "snap": False, "count": 1,
            })
            _write_changelog(obj)
            years = sorted({rel.split("/")[0] for rel in restored if "/" in rel})
            self.send_json({"ok": True, "restored": restored, "years": years})
        except Exception as exc:
            self.send_json({"ok": False, "error": str(exc)}, 500)

    def parse_po(self):
        """Parse + persist the WEBSA Open PO export (global, shared across years)."""
        try:
            length = int(self.headers.get("Content-Length", 0))
            data = self.parse_po_websa(self.rfile.read(length))
            data["importedAt"] = datetime.now().isoformat(timespec="seconds")
            record_change("upload", "WEBSA Open PO", f"{len(data['pos'])} POs · {data['rows']} lines", ["po_websa.json"])
            write_atomic((DATA / "po_websa.json"), json.dumps(data))
        except Exception as exc:
            self.send_json({"ok": False, "error": str(exc)}, 400)
            return
        self.send_json({"ok": True, "poCount": len(data["pos"]), "codes": len(data["codes"]), "rows": data["rows"]})

    @staticmethod
    def parse_budget_units(raw):
        """Read a budget forecast workbook's 'Units' tab → {"weeks": [w/c Monday ISO dates],
        "skus": {code: [units per week]}, "rows", "total"}. The tab has a row of w/c dates
        above a header row starting 'SKU'; then one row per product code with that week's
        units under each date. Columns without a date (#N/A padding) are ignored; duplicate
        codes are summed. Non-product rows (e.g. 'Forecast Adjustment') are kept as-is —
        they simply match no plan product."""
        import io
        import warnings
        import openpyxl
        with warnings.catch_warnings():
            warnings.simplefilter("ignore")
            wb = openpyxl.load_workbook(io.BytesIO(raw), read_only=True, data_only=True)
        if "Units" not in wb.sheetnames:
            raise ValueError("No 'Units' tab in this workbook — expected the budget forecast file with a 'Units' sheet.")
        ws = wb["Units"]
        date_cols, in_body, blank = None, False, 0
        skus, rows = {}, 0
        for row in ws.iter_rows(values_only=True):
            if date_cols is None:
                dc = [(c, v) for c, v in enumerate(row or ()) if isinstance(v, datetime)]
                if len(dc) >= 4:
                    date_cols = dc
                continue
            if not in_body:
                if row and str(row[0] or "").strip().lower() == "sku":
                    in_body = True
                continue
            code = str(row[0] or "").strip() if row else ""
            if not code:
                blank += 1
                if blank > 200:          # the sheet's used range runs to ~1m empty rows
                    break
                continue
            blank = 0
            vals = [float(row[c]) if c < len(row) and isinstance(row[c], (int, float)) else 0.0 for c, _ in date_cols]
            prev = skus.get(code)
            skus[code] = [round(a + b, 3) for a, b in zip(prev, vals)] if prev else [round(v, 3) for v in vals]
            rows += 1
        if not date_cols:
            raise ValueError("Couldn't find the row of week-commencing dates on the 'Units' tab.")
        if not in_body:
            raise ValueError("Couldn't find the 'SKU' header row on the 'Units' tab.")
        return {"weeks": [d.date().isoformat() for _, d in date_cols], "skus": skus, "rows": rows,
                "total": round(sum(sum(v) for v in skus.values()), 1)}

    def parse_images(self, qs):
        """Start the product image import in the background (downloading ~500 pictures takes a
        minute or two — saves must not wait behind it). The client polls /api/images-job."""
        if IMG_JOB.get("state") == "running":
            self.send_json({"ok": False, "error": "An image import is already running."}, 409)
            return
        try:
            length = int(self.headers.get("Content-Length", 0))
            raw = self.rfile.read(length)
            cands, _ = product_images.read_export(raw)          # fail fast on the wrong file
        except Exception as exc:
            self.send_json({"ok": False, "error": str(exc)}, 400)
            return
        fname = (qs.get("name") or [""])[0]
        IMG_JOB.clear()
        IMG_JOB.update(state="running", done=0, total=0, started=datetime.now().isoformat(timespec="seconds"), fname=fname)
        threading.Thread(target=run_image_import, args=(raw, fname), daemon=True, name="image-import").start()
        self.send_json({"ok": True, "products": len(cands)})

    def parse_budget(self):
        """Parse + persist the budget forecast units (global, mapped to plan years by date)."""
        try:
            length = int(self.headers.get("Content-Length", 0))
            data = self.parse_budget_units(self.rfile.read(length))
            data["importedAt"] = datetime.now().isoformat(timespec="seconds")
            w = data["weeks"]
            record_change("upload", "Budget units",
                          f"{len(data['skus'])} products · {len(w)} weeks (w/c {w[0]} – {w[-1]})", [BUDGET_UNITS])
            write_atomic(DATA / BUDGET_UNITS, json.dumps(data, separators=(",", ":")))
        except Exception as exc:
            self.send_json({"ok": False, "error": str(exc)}, 400)
            return
        self.send_json({"ok": True, "products": len(data["skus"]), "weeks": len(data["weeks"]),
                        "first": data["weeks"][0], "last": data["weeks"][-1], "total": data["total"]})

    def parse_containers(self):
        """Parse + persist the Qlik Container export (global, shared across years)."""
        try:
            length = int(self.headers.get("Content-Length", 0))
            data = self.parse_qlik(self.rfile.read(length))
            data["importedAt"] = datetime.now().isoformat(timespec="seconds")
            record_change("upload", "Qlik containers", f"{len(data['dates'])} POs · {data['rows']} rows", ["po_containers.json"])
            write_atomic((DATA / "po_containers.json"), json.dumps(data))
        except Exception as exc:
            self.send_json({"ok": False, "error": str(exc)}, 400)
            return
        self.send_json({"ok": True, "poCount": len(data["dates"]), "rows": data["rows"],
                        "unparsed": data["unparsedCount"], "truncated": data["truncatedCount"]})


class TradeplanServer(ThreadingHTTPServer):
    """The app's HTTP server, bound to its port exclusively. HTTPServer turns on address reuse, which on
    Windows lets a second copy bind the same port silently (two servers writing the same data/, requests
    split between them). Refusing the bind makes a second launch see the port as taken, so Tradeplan.pyw
    uses the copy already running instead."""
    allow_reuse_address = False
    allow_reuse_port = False

    def server_bind(self):
        if hasattr(socket, "SO_EXCLUSIVEADDRUSE"):
            self.socket.setsockopt(socket.SOL_SOCKET, socket.SO_EXCLUSIVEADDRUSE, 1)
        super().server_bind()


def main():
    server = TradeplanServer(("127.0.0.1", PORT), Handler)
    url = f"http://localhost:{PORT}"
    print(f"Tradeplan running at {url}  (Ctrl+C to stop)")
    threading.Timer(0.8, lambda: webbrowser.open(url)).start()
    try:
        server.serve_forever()
    except KeyboardInterrupt:
        print("\nStopped.")


if __name__ == "__main__":
    main()
