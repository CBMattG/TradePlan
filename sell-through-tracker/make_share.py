"""Make a shareable copy of the Tradeplan sell-through tracker: the same page with product images embedded
(downsized), so it opens identically for anyone, offline or off the network. Also prints a PDF copy.
Run after build_tracker.py.  Output: Shared/Tradeplan Sell-through Tracker <date>.html and .pdf

Images are embedded for the lines shown by default (live, or holding stock); hidden not-live lines keep their
web link. The PDF is one continuous page when the dashboard fits (under ~19,000px, the PDF page-size limit),
otherwise 1440px-wide pages that break between tiles.
"""
import base64, io, json, re, subprocess, urllib.parse, urllib.request
from concurrent.futures import ThreadPoolExecutor
from datetime import date
from pathlib import Path
from PIL import Image

HERE = Path(__file__).parent
SRC = HERE / "Tradeplan Sell-through Tracker.html"
OUTDIR = Path.home() / "Claude Projects" / "Tradeplan Reports" / "Christmas Decor Tracker" / "Shared"   # reports folder, not the repo
OUTDIR.mkdir(exist_ok=True)
stamp = date.today().strftime("%d %b %Y").lstrip("0")
OUT = OUTDIR / f"Tradeplan Sell-through Tracker {stamp}.html"
EDGE = r"C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe"
MAX_SINGLE_PAGE = 19000            # px; Chrome/PDF pages can't be taller than 200in

html = SRC.read_text(encoding="utf-8")
m = re.search(r"const D = (\{.*?\});\n", html, re.S)
D = json.loads(m.group(1))


def embed(url, px=240):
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
    im.save(buf, "JPEG", quality=80, optimize=True)
    return "data:image/jpeg;base64," + base64.b64encode(buf.getvalue()).decode()


def shown(l):                      # what the page shows by default (mirrors visible(): live, or stock & due)
    return l["status"] == "Live" or l["stock"] + sum(a["qty"] for a in l["arrivals"]) > 0


def try_embed(l):
    try:
        return l["code"], embed(l["image"]), None
    except Exception as e:
        return l["code"], None, str(e)[:60]


todo = [l for l in D["lines"] if shown(l) and l.get("image", "").startswith("http")]
with ThreadPoolExecutor(12) as ex:
    res = {c: (img, err) for c, img, err in ex.map(try_embed, todo)}
failed = []
for l in D["lines"]:
    if l["code"] in res:
        img, err = res[l["code"]]
        l["image"] = img or ""
        if err:
            failed.append((l["code"], err))
html = html[:m.start(1)] + json.dumps(D, separators=(",", ":")) + html[m.end(1):]
html = html.replace("/*__SHARED__*/false", "true")
html = html.replace("<title>Tradeplan sell-through tracker</title>", f"<title>Tradeplan sell-through tracker · {stamp}</title>")
OUT.write_text(html, encoding="utf-8")
print(f"saved {OUT.name}: {len(todo) - len(failed)} images embedded, {len(failed)} failed {failed[:5]} | {OUT.stat().st_size / 1e6:.2f} MB")

# ---- PDF ----
pdf = OUT.with_suffix(".pdf")
tmp = OUTDIR / "_pdf_tmp.html"
fit = """<style id="pgsz">@page { size: 1440px 20000px; margin: 0; }</style><script>
addEventListener('load', () => {
  document.body.style.width = '1440px';
  const s = document.createElement('style'); s.textContent = '.wrap{padding:24px 32px 32px!important}'; document.head.appendChild(s);
  const h = Math.ceil(document.documentElement.getBoundingClientRect().height) + 40 + (+location.hash.slice(1) || 0);
  document.getElementById('pgsz').textContent = h <= %d
    ? '@page { size: 1440px ' + h + 'px; margin: 0; }'
    : '@page { size: 1440px 2036px; margin: 24px 0; }';
});
</script></body>""" % MAX_SINGLE_PAGE
# apply the print rules on screen too, so the height measured is the height printed
# (and switch off the narrow-screen rule, which the printer would otherwise apply)
# the PDF keeps the full tile view (the shared page itself opens in compact view)
tmp.write_text(html.replace("setCompact(c == null ? SHARED", "setCompact(c == null ? false").replace("@media print {", "@media all {").replace("@media (max-width: 1100px)", "@media (max-width: 1px)")
               .replace("</body>", fit), encoding="utf-8")


def print_pdf(extra):
    subprocess.run([EDGE, "--headless=new", "--disable-gpu", "--no-pdf-header-footer", "--window-size=1440,1000",
                    "--virtual-time-budget=30000", f"--print-to-pdf={pdf}", tmp.as_uri() + f"#{extra}"],
                   check=True, capture_output=True, timeout=600)
    return len(re.findall(rb"/Type\s*/Page[^s]", pdf.read_bytes()))


extra, pages = 0, print_pdf(0)
if pages > 1 and pages <= 3:       # single-page mode spilled over slightly: make the page taller and print again
    for _ in range(5):
        extra += 150
        pages = print_pdf(extra)
        if pages <= 1:
            break
tmp.unlink()
print(f"saved {pdf.name}: {pages} page(s) | {pdf.stat().st_size / 1e6:.2f} MB")
