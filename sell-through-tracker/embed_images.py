"""Store product images INSIDE the tracker, from a PIM image export (the SKU Images List layout:
SKU / Image Seq / Image Type / ... / Image URL).

This is the only place images are downloaded: once per import. The tracker's "Import product images" button
runs it (via tracker_server.py), or from a command prompt:

    python embed_images.py "\\\\cb-fs1\\folderredirection$\\matthew.gwatkin\\Desktop\\SKU Images List.xlsx"

For each product in the export it picks an image the same way as before - the first 'Product Image'
(white background) in sequence order that loads, else the first 'Lifestyle' image that loads - shrinks it to
tile size and saves it in "Embedded images.json". build_tracker.py only ever reads that file, so rebuilds and
Next L+ imports never touch the web or the export again.

A product whose chosen image is already stored (same URL) is skipped, so re-importing the same list is quick.
Products not in the export keep whatever is stored for them.
"""
import base64, io, json, sys, urllib.parse, urllib.request, warnings
from concurrent.futures import ThreadPoolExecutor
from datetime import date
from pathlib import Path
import openpyxl
from PIL import Image

HERE = Path(__file__).resolve().parent
STORE = HERE / "Embedded images.json"
PX = 200                                    # stored size (longest side); tiles show it at 96px, cards at 56px
NEED = ("sku", "image seq", "image type", "image url")


def fetch(url):
    req = urllib.request.Request(urllib.parse.quote(url, safe=":/%?=&"), headers={"User-Agent": "Mozilla/5.0"})
    with urllib.request.urlopen(req, timeout=30) as r:
        im = Image.open(io.BytesIO(r.read()))
        im.load()
    if im.mode in ("RGBA", "LA", "P"):
        im = im.convert("RGBA")
        bg = Image.new("RGB", im.size, "white")
        bg.paste(im, mask=im.split()[-1])
        im = bg
    im = im.convert("RGB")
    im.thumbnail((PX, PX), Image.LANCZOS)
    buf = io.BytesIO()
    im.save(buf, "JPEG", quality=82, optimize=True)
    return "data:image/jpeg;base64," + base64.b64encode(buf.getvalue()).decode()


def read_export(src):
    """{code: [(is_lifestyle, seq, url, type), ...] sorted} from an export (path or bytes). Raises ValueError if the
    columns aren't there."""
    with warnings.catch_warnings():
        warnings.simplefilter("ignore")
        wb = openpyxl.load_workbook(io.BytesIO(src) if isinstance(src, (bytes, bytearray)) else src, read_only=True, data_only=True)
        rows = list(wb.worksheets[0].iter_rows(values_only=True))
    if not rows:
        raise ValueError("The file is empty.")
    h = [str(c or "").strip().lower() for c in rows[0]]
    missing = [k for k in NEED if k not in h]
    if missing:
        raise ValueError("This isn't a PIM image export - it needs the columns SKU, Image Seq, Image Type and Image URL "
                         f"(missing: {', '.join(missing)}).")
    ix = {k: h.index(k) for k in NEED}
    cands = {}
    for r in rows[1:]:
        code, url = str(r[ix["sku"]] or "").strip(), str(r[ix["image url"]] or "").strip()
        kind = r[ix["image type"]]
        if code and url.startswith("http") and kind in ("Product Image", "Lifestyle"):
            try:
                seq = int(float(r[ix["image seq"]] or 999))
            except (TypeError, ValueError):
                seq = 999
            cands.setdefault(code, []).append((kind != "Product Image", seq, url, kind))
    for c in cands.values():
        c.sort()
    return cands


def embed(src, name="", only=None, log=print):
    """Download + store one image per product in the export. `only` = set of codes to limit to (e.g. the tracker's
    lines). Returns a summary dict."""
    cands = read_export(src)
    if only is not None:
        cands = {c: v for c, v in cands.items() if c in only}
    store = json.loads(STORE.read_text(encoding="utf-8")) if STORE.exists() else {}
    kept = [c for c, cs in cands.items() if c in store and store[c].get("url") == cs[0][2]]   # top choice already stored

    def one(code):
        for _, seq, url, kind in cands[code]:
            try:
                return code, dict(data=fetch(url), url=url, type=kind, seq=seq, export=name, added=date.today().isoformat())
            except Exception:
                continue
        return code, None

    todo = [c for c in sorted(cands) if c not in kept]
    with ThreadPoolExecutor(12) as ex:
        got = list(ex.map(one, todo))
    failed = []
    for code, rec in got:
        if rec:
            store[code] = rec
        else:
            failed.append(code)
    tmp = STORE.with_suffix(".part")
    tmp.write_text(json.dumps(store, indent=1), encoding="utf-8")
    tmp.replace(STORE)
    res = dict(products=len(cands), added=len(todo) - len(failed), unchanged=len(kept), failed=len(failed),
               failed_codes=failed[:20], stored=len(store))
    log(f"images from {name or 'export'}: {res['added']} stored, {res['unchanged']} unchanged, {res['failed']} couldn't load"
        f" - {res['stored']} products have an image stored")
    return res


if __name__ == "__main__":
    p = Path(sys.argv[1])
    embed(str(p), p.name)
