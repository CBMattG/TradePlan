"""Store product images INSIDE the tracker, from a PIM image export (same layout as SKU Images List.xlsx:
SKU / Image Seq / Image Type / ... / Image URL).

For each product in the export it picks an image the same way as the bulk list - the first 'Product Image'
(white background) in sequence order that loads, else the first 'Lifestyle' image that loads - downloads it,
shrinks it to tile size and saves it in "Embedded images.json" in this folder. build_tracker.py uses these first,
so neither the export file nor the PIM website is needed for them afterwards.

    python embed_images.py "\\\\cb-fs1\\folderredirection$\\matthew.gwatkin\\Desktop\\Bauble PIM images.xlsx"

Running it again with another export adds to / replaces those products; other products are kept.
"""
import base64, io, json, sys, urllib.parse, urllib.request, warnings
from datetime import date
from pathlib import Path
import openpyxl
from PIL import Image

HERE = Path(__file__).resolve().parent
STORE = HERE / "Embedded images.json"
PX = 320                                    # stored size (longest side); tiles show it at 96px, cards at 56px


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
    im.save(buf, "JPEG", quality=85, optimize=True)
    return "data:image/jpeg;base64," + base64.b64encode(buf.getvalue()).decode()


def main(src):
    src = Path(src)
    with warnings.catch_warnings():
        warnings.simplefilter("ignore")
        rows = list(openpyxl.load_workbook(src, read_only=True, data_only=True).worksheets[0].iter_rows(values_only=True))
    h = [str(c or "").strip().lower() for c in rows[0]]
    ix = {k: h.index(k) for k in ("sku", "image seq", "image type", "image url")}
    cands = {}
    for r in rows[1:]:
        code, url = str(r[ix["sku"]] or "").strip(), str(r[ix["image url"]] or "").strip()
        if code and url.startswith("http") and r[ix["image type"]] in ("Product Image", "Lifestyle"):
            seq = int(float(r[ix["image seq"]] or 999))
            cands.setdefault(code, []).append((r[ix["image type"]] != "Product Image", seq, url, r[ix["image type"]]))
    store = json.loads(STORE.read_text(encoding="utf-8")) if STORE.exists() else {}
    for code, cs in sorted(cands.items()):
        for _, seq, url, kind in sorted(cs):
            try:
                data = fetch(url)
            except Exception as e:
                print(f"  {code}: seq {seq} failed ({str(e)[:50]}), trying the next")
                continue
            store[code] = dict(data=data, url=url, type=kind, seq=seq, export=src.name, added=date.today().isoformat())
            print(f"  {code}: {kind} seq {seq} stored ({len(data) // 1024} KB)")
            break
        else:
            print(f"  {code}: no image could be loaded")
    STORE.write_text(json.dumps(store, indent=1), encoding="utf-8")
    print(f"saved {STORE.name}: {len(store)} products")


if __name__ == "__main__":
    main(sys.argv[1])
