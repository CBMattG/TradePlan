"""Product images stored INSIDE the Tradeplan (data/product_images.json), from a PIM image export.

The export ("Product Images.xlsx" / "SKU Images List.xlsx") has one row per image:
SKU / Image Seq / Image Type / Image Width / Image Height / Image Size / Image URL.
For each plan product we take its first 'Product Image' (lowest Image Seq) that downloads —
falling back to its next Product Image if one fails — shrink it to a thumbnail and keep the
JPEG in the store. That download happens once, at import (File Imports → Product Images);
the app then serves the stored thumbnails itself (/api/img), so opening the Tradeplan never
reads the export or goes to the PIM site again.

Store: {"images": {code: {"url", "seq", "data": "data:image/jpeg;base64,..."}},
        "importedAt", "source"}. Products with no Product Image in the export (or not in it at
all) keep whatever is stored for them — and, failing that, the plan's own image URL.
"""
import base64
import hashlib
import io
import urllib.parse
import urllib.request
import warnings
from concurrent.futures import ThreadPoolExecutor

PX = 240                    # stored size (longest side) — the Plan shows it at ~40px, room to spare for larger uses
NEED = ("sku", "image seq", "image type", "image url")


def read_export(raw):
    """{code: [(seq, url), ...] Product Images only, in sequence order} from the export's bytes.
    Raises ValueError if the columns aren't there."""
    import openpyxl
    with warnings.catch_warnings():
        warnings.simplefilter("ignore")
        wb = openpyxl.load_workbook(io.BytesIO(raw), read_only=True, data_only=True)
        rows = wb.worksheets[0].iter_rows(values_only=True)
        head = next(rows, None)
        if not head:
            raise ValueError("The file is empty.")
        h = [str(c or "").strip().lower() for c in head]
        missing = [k for k in NEED if k not in h]
        if missing:
            raise ValueError("This isn't a PIM image export — it needs the columns SKU, Image Seq, Image Type and "
                             f"Image URL (missing: {', '.join(missing)}).")
        ix = {k: h.index(k) for k in NEED}
        out, lifestyle_only = {}, set()
        for r in rows:
            if not r:
                continue
            code = str(r[ix["sku"]] or "").strip()
            url = str(r[ix["image url"]] or "").strip()
            kind = str(r[ix["image type"]] or "").strip()
            if not code or not url.lower().startswith("http"):
                continue
            if kind != "Product Image":
                lifestyle_only.add(code)
                continue
            try:
                seq = int(float(r[ix["image seq"]] or 999))
            except (TypeError, ValueError):
                seq = 999
            out.setdefault(code, []).append((seq, url))
    for c in out.values():
        c.sort()
    return out, lifestyle_only - set(out)


def fetch(url, px=PX):
    """Download one image → 'data:image/jpeg;base64,…' thumbnail (white background for transparency)."""
    from PIL import Image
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
    im.thumbnail((px, px), Image.LANCZOS)
    buf = io.BytesIO()
    im.save(buf, "JPEG", quality=84, optimize=True)
    return "data:image/jpeg;base64," + base64.b64encode(buf.getvalue()).decode()


def embed(cands, codes, existing, progress=None, workers=8):
    """Download the first loadable Product Image for every code in `codes` that has one in `cands`.
    A product whose chosen URL is already stored is kept without re-downloading. Returns
    (images: {code: entry} for the products done, failed: [code], skipped_same: int)."""
    todo = [c for c in sorted(codes) if c in cands]
    done, failed, same = {}, [], 0
    total = len(todo)

    def one(code):
        prev = existing.get(code) or {}
        for seq, url in cands[code]:
            if prev.get("url") == url and prev.get("data"):
                return code, {"url": url, "seq": seq, "data": prev["data"]}, True
            try:
                return code, {"url": url, "seq": seq, "data": fetch(url)}, False
            except Exception:
                continue                     # this one won't load — try the product's next Product Image
        return code, None, False

    n = 0
    with ThreadPoolExecutor(max_workers=workers) as pool:
        for code, entry, reused in pool.map(one, todo):
            n += 1
            if entry:
                done[code] = entry
                same += 1 if reused else 0
            else:
                failed.append(code)
            if progress:
                progress(n, total)
    return done, failed, same


def version(entry):
    """Short cache-busting tag for one stored image (changes when its picture does)."""
    return hashlib.md5((entry.get("url") or "").encode() + (entry.get("data") or "")[-64:].encode()).hexdigest()[:8]


def decode(entry):
    """Stored entry → (bytes, mime)."""
    data = entry.get("data") or ""
    head, _, b64 = data.partition(",")
    mime = head[5:].split(";")[0] if head.startswith("data:") else "image/jpeg"
    return base64.b64decode(b64), mime or "image/jpeg"
