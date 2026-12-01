"""Tradeplan sell-through tracker (all products) - builds a single self-contained HTML dashboard from the live
Tradeplan (read-only), the latest Buying Report (stock, buyer), the PIM export (Group / Category / Type) and the
Next L+ weekly + daily reports. Each line is measured by its season: Winter = clear by W53, Summer = sell-through
and carry-over, Continuity = weeks of cover.

Per line: sell-through %, current gross margin %, weekly sales needed to clear stock (incl. booked
arrivals) by the last week of December (W53, w/c 28 Dec), projected sell-out week / leftover stock.
The projection logic runs in the page so the "include Next L+" toggle can recompute everything.
"""
import json, re, warnings
from collections import Counter, defaultdict
from datetime import date, timedelta
from pathlib import Path
import openpyxl

HERE = Path(__file__).parent
OUT = HERE / "Tradeplan Sell-through Tracker.html"
D = HERE.resolve().parent / "data"          # the Tradeplan app's live data (this folder sits inside tradeplan-app) - read only
DESK = "\\\\cb-fs1\\folderredirection$\\matthew.gwatkin\\Desktop\\"
# Next daily sales reports (Charles Bentley_BrandDailySalesYYYYMMDD.xlsx) - only the L+ account A63831 is used;
# A31780 (drop ship) is already in the weekly sales reports. Days inside a weekly L+ file's range are skipped.
LP_ACCOUNT, LP_COMMISSION = "A63831", 0.35
# Stock + OS Purchases: from the Tradeplan's latest Buying Report import (its newest stock_snap week) - no Desktop file
BUYING_REPORT_ON = True
W = 53
WK1 = date(2025, 12, 29)
SEASON_START = 27                     # w/c 29 Jun 2026 - earlier sales are the tail of last Christmas
END_WEEK = 53                         # last week in December (w/c 28 Dec) - Christmas lines clear by here
WINTER_END = 61                       # last week of February (w/c 22 Feb 2027) - other Winter lines clear by here
MAX_WEEK = WINTER_END                 # weeks after W53 come from the 2027 Tradeplan (its W1 = this W53)
CHART_END = 118                       # weekly chart runs to 2028 W14 (w/c 27 Mar 2028). Each plan's W53 = the next plan's W1:
                                      #   W1-W53 = 2026 plan, W54-W105 = 2027 W2-W53, W106-W118 = 2028 W2-W14
wk_of = lambda d: (date.fromisoformat(d) - WK1).days // 7 + 1
wk_start = lambda w: WK1 + timedelta(days=7 * (w - 1))
num = lambda v: float(v) if isinstance(v, (int, float)) else 0.0
arr = lambda a: [num(x) for x in (list(a or []) + [0] * W)[:W]]

# ---- Next L+ report files: found automatically on the Desktop and in "Next L+ imports" (where the tracker's Import
# button saves them; a file there wins over a Desktop file of the same name) ----
#   weekly: Charles Bentley_BrandWeeklyStock_dd-mm-yy - dd-mm-yy.xlsx  (Mon-Fri; plan week = the week of its first day)
#   daily:  Charles Bentley_BrandDailySalesYYYYMMDD.xlsx              (days inside a weekly file's range are skipped)
# Either may be .xlsx or .csv (Next's portal download): same columns, read the same way. If a day has both, the
# import folder's copy wins, then .xlsx.
LP_DIR = HERE / "Next L+ imports"
LP_WEEKLY_RE = re.compile(r"BrandWeeklyStock_(\d\d)-(\d\d)-(\d\d) - (\d\d)-(\d\d)-(\d\d)", re.I)
LP_DAILY_RE = re.compile(r"BrandDailySales(\d{4})(\d\d)(\d\d)", re.I)


def lp_found(rx):
    found = {}
    for folder in (Path(DESK), LP_DIR):
        if folder.exists():
            for f in sorted(folder.glob("*.*"), key=lambda f: f.suffix.lower() != ".csv"):   # .csv first, so .xlsx wins
                if f.suffix.lower() in (".xlsx", ".csv") and rx.search(f.name) and not f.name.startswith("~$"):
                    found[f.stem.lower()] = f
    return sorted(found.values(), key=lambda f: f.name.lower())


def read_rows(f):
    """Rows of a Next report (.xlsx, or .csv where every cell is text: numbers are turned back into numbers)."""
    if f.suffix.lower() == ".csv":
        import csv
        rows = list(csv.reader(f.read_text(encoding="utf-8-sig", errors="replace").splitlines()))

        def cell(v):
            try:
                return float(v) if v.strip() and v.strip().lstrip("-").replace(".", "", 1).isdigit() else v
            except ValueError:
                return v
        return [tuple(rows[0])] + [tuple(cell(v) for v in r) for r in rows[1:] if r]
    with warnings.catch_warnings():
        warnings.simplefilter("ignore")
        return list(openpyxl.load_workbook(f, read_only=True, data_only=True).worksheets[0].iter_rows(values_only=True))


LP_FILES, LP_WEEKLY_RANGES = {}, []
for f in lp_found(LP_WEEKLY_RE):
    g = [int(x) for x in LP_WEEKLY_RE.search(f.name).groups()]
    a, b = date(2000 + g[2], g[1], g[0]), date(2000 + g[5], g[4], g[3])
    LP_FILES[(a - WK1).days // 7 + 1] = f
    LP_WEEKLY_RANGES.append((a, b))
LP_DAILY = {date(*map(int, LP_DAILY_RE.search(f.name).groups())): f for f in lp_found(LP_DAILY_RE)}

M = json.load(open(D / "2026" / "master.json", encoding="utf-8"))
O = json.load(open(D / "2026" / "orders.json", encoding="utf-8"))
PW = json.load(open(D / "po_websa.json", encoding="utf-8"))
CT = json.load(open(D / "po_containers.json", encoding="utf-8"))
M27 = {s["code"]: s for s in json.load(open(D / "2027" / "master.json", encoding="utf-8"))["skus"]} if (D / "2027" / "master.json").exists() else {}
M28 = {s["code"]: s for s in json.load(open(D / "2028" / "master.json", encoding="utf-8"))["skus"]} if (D / "2028" / "master.json").exists() else {}
mult = json.load(open(D / "settings.json", encoding="utf-8")).get("multiplier", 1) or 1
cur = int(M["data_week"])             # first week without actuals
LAST = cur - 1

ACRONYMS = {"LED", "PVC", "PL", "DIY", "BBQ", "BBQS", "UK", "XL", "USB"}


def nice(name):
    out, small = [], {"of", "and", "with", "in", "for", "the", "x", "to", "on"}
    for i, w in enumerate((name or "").replace(",", ", ").split()):
        bare = w.strip("().,")
        if i and bare.lower() in small:
            out.append(w.lower())
        elif bare.upper() in ACRONYMS:
            out.append(w.upper())
        elif any(ch.isdigit() for ch in w):
            out.append(w.upper().replace("CM", "cm").replace("FT", "ft"))
        else:
            out.append(w[:1].upper() + w[1:].lower())
    return " ".join(out).replace(" ,", ",").replace(",,", ",")


SECTIONS = ["Standard non-lit trees", "Pre-lit trees", "Snowy trees", "Standard wreaths", "Pre-lit wreaths", "Garlands",
            "Baubles", "Other pre-lit decorations", "Tree skirts"]


def section(name):
    n = (name or "").upper()
    lit = any(k in n for k in ("PRE-LIT", "PRE LIT", "PRELIT", " LED", "LIGHT"))
    if "SKIRT" in n:
        return "Tree skirts"
    if "TREE" in n:
        return "Snowy trees" if "SNOW" in n else "Pre-lit trees" if lit else "Standard non-lit trees"
    if "WREATH" in n:
        return "Pre-lit wreaths" if lit else "Standard wreaths"
    if "GARLAND" in n:
        return "Garlands"
    if "BAUBLE" in n:
        return "Baubles"
    return "Other pre-lit decorations"


def sub(name):
    n = (name or "").upper()
    return "Tree skirts" if "SKIRT" in n else "Trees" if "TREE" in n else "Baubles" if "BAUBLE" in n else "Lit décor"


# ---- open POs, dated from Qlik containers (same rules as the November review) ----
incoming = defaultdict(list)
for po, rec in (PW.get("pos") or {}).items():
    legs = (CT.get("dates") or {}).get(po) or []
    deliv = sorted(l["deliveryCB"] for l in legs if l.get("deliveryCB"))
    port = sorted(l["etaPort"] for l in legs if l.get("etaPort"))
    for ln in rec.get("lines") or []:
        q = num(ln.get("outstanding"))
        if q <= 0:
            continue
        untouched = num(ln.get("delivered")) == 0
        if deliv and (deliv[0] >= wk_start(cur).isoformat() or untouched):
            incoming[ln["code"]].append(dict(qty=q, wk=max(cur, wk_of(deliv[0])), status=f"delivery booked {deliv[0][8:]}/{deliv[0][5:7]}", po=po, d=deliv[0]))
        elif port and port[0] >= wk_start(cur).isoformat():
            incoming[ln["code"]].append(dict(qty=q, wk=wk_of(port[0]) + 1, status=f"on the water, port {port[0][8:]}/{port[0][5:7]}", po=po, d=port[0]))
        elif port and untouched:
            incoming[ln["code"]].append(dict(qty=q, wk=cur + 1, status=f"at port since {port[0][8:]}/{port[0][5:7]}, no delivery date", po=po, d=port[0]))
        elif not legs and untouched:
            incoming[ln["code"]].append(dict(qty=q, wk=None, status=f"on order (due {(ln.get('due') or '')[8:]}/{(ln.get('due') or '')[5:7]}), no container booked", po=po, d=ln.get('due') or '9999'))

# ---- Next L+ weekly brand stock reports ----
lp = defaultdict(lambda: dict(u={}, close=0.0))
with warnings.catch_warnings():
    warnings.simplefilter("ignore")
    for w, fn in LP_FILES.items():
        rows = read_rows(fn)
        ix = {k: i for i, k in enumerate(rows[0])}
        for r in rows[1:]:
            code = str(r[ix["ProductStyle"]] or "").strip()
            if code and str(r[ix["SupplierCode"]] or "").strip() == LP_ACCOUNT:      # A31780 drop-ship rows are already in the sales reports
                lp[code]["u"][w] = lp[code]["u"].get(w, 0.0) - num(r[ix["Sales"]]) - num(r[ix["Returns"]])
                if LP_FILES and w == max(LP_FILES):
                    lp[code]["close"] = num(r[ix["ClosingStockBalance"]])

# ---- Next L+ daily sales (account A63831) ----
# Units = sale units + return units (returns are negative); value = VATExclusive (col X), already net of returns.
lpd = defaultdict(lambda: defaultdict(lambda: [0.0, 0.0, 0.0]))     # code -> polled date -> [units, ex VAT, inc VAT]
lpd_other = defaultdict(lambda: [0.0, 0.0])                         # Christmas-subgroup codes not in the tracker
lpd_days = []
with warnings.catch_warnings():
    warnings.simplefilter("ignore")
    for day, fp in sorted(LP_DAILY.items()):
        if any(a <= day <= b for a, b in LP_WEEKLY_RANGES):
            continue
        lpd_days.append(day.isoformat())
        rows = read_rows(fp)
        ix = {k: i for i, k in enumerate(rows[0])}
        for r in rows[1:]:
            if str(r[ix["SupplierCode"]] or "").strip() != LP_ACCOUNT:
                continue
            code = str(r[ix["ProductStyle"]] or "").strip()
            rec = lpd[code][day.isoformat()]
            rec[0] += num(r[ix["SaleUnits"]]) + num(r[ix["ReturnUnits"]])
            rec[1] += num(r[ix["VATExclusive"]])
            rec[2] += num(r[ix["SaleValue"]]) + num(r[ix["ReturnValue"]])
            if "CHRISTMAS" in str(r[ix["SubgroupDescription"]] or "").upper() or code.startswith(("HMX", "WOXMAS")):
                lpd_other[code][0] += num(r[ix["SaleUnits"]]) + num(r[ix["ReturnUnits"]])
                lpd_other[code][1] += num(r[ix["VATExclusive"]])

# ---- product images ----
# Images are downloaded ONCE, when an image list is imported (the tracker's "Import product images" button, or
# embed_images.py), and stored in "Embedded images.json". The build only reads that file - no web requests and no
# image list needed, so rebuilds and Next L+ imports are quick and don't depend on Desktop files. A line with nothing
# stored falls back to the Tradeplan's own image link, unchecked (the page hides an image that doesn't load).
EMBEDDED = json.load(open(HERE / "Embedded images.json", encoding="utf-8")) if (HERE / "Embedded images.json").exists() else {}
# ...and the Tradeplan's own image store (its File Imports -> Product Images, data/product_images.json, read only)
TP_IMAGES = ((json.load(open(D / "product_images.json", encoding="utf-8")) or {}).get("images") or {}) if (D / "product_images.json").exists() else {}


def pick_image(code, url):
    if code in EMBEDDED:
        return EMBEDDED[code]["data"], "stored in tracker"
    if (TP_IMAGES.get(code) or {}).get("data"):
        return TP_IMAGES[code]["data"], "stored in Tradeplan"
    if url and url.startswith("http"):
        return url, "tradeplan link"
    return "", "missing"


# ---- product hierarchy (Group / Category / Type / Buyer / Seasonality) from the PIM export ----
PIM_FILE = "PIM Product Core Details.xlsx"
BUYER_NAMES = {"AMYH": "Amy", "ACLA": "Amanda", "TGOO": "Terrie", "HDAV": "Hannah"}
pim = {}
if Path(DESK + PIM_FILE).exists():
    with warnings.catch_warnings():
        warnings.simplefilter("ignore")
        rows = list(openpyxl.load_workbook(DESK + PIM_FILE, read_only=True, data_only=True).worksheets[0].iter_rows(values_only=True))
    h = [str(c or "").strip().lower() for c in rows[0]]
    gi = {k: h.index(k) for k in ("product code", "group", "category", "type", "buyer", "seasonality") if k in h}
    for r in rows[1:]:
        if r[gi["product code"]]:
            pim[str(r[gi["product code"]]).strip()] = {k: str(r[i] or "").strip() for k, i in gi.items()}


def label(x):
    """'GARDEN & OUTDOOR LIVING' -> 'Garden & Outdoor Living' (acronyms kept)."""
    x = (x or "").strip()
    return nice(x).replace(" And ", " and ") if x else ""


# ---- live stock from the Tradeplan's latest Buying Report import ----
# The Tradeplan banks each Monday's Buying Report as stock_snap[week] (WEBSA "Stock", incl. goods received but not yet
# put away) and keeps the report's OS Purchases on each product, so the tracker reads both from there - nothing on the
# Desktop. OS Purchases = what's still outstanding, so POs beyond that have landed and are now in Stock: keep the
# latest-dated POs up to OS Purchases and drop the earliest, so nothing is counted twice.
# A product with no reading in that import keeps its last known stock and is listed in the page's warning.
_snapw = M.get("stock_snap_weeks") or {}
BR_WEEK = max((int(k) for k in _snapw if str(k).isdigit()), default=0)
BR_DATE = _snapw.get(str(BR_WEEK), "")
br, br_missed = {}, []
for s in M["skus"]:
    snap_ = (list(s.get("stock_snap") or []) + [None] * W)[:W]
    v = snap_[BR_WEEK - 1] if BR_WEEK else None
    if v is not None:
        br[s["code"]] = dict(stock=num(v), os=num(s.get("os_purchases")), buyer=s.get("buyer") or "")
    else:
        lastw = max((i + 1 for i, x in enumerate(snap_) if x is not None), default=0)
        br_missed.append(dict(code=s["code"], name=nice(s.get("name")), status=("Removed" if s.get("removed_at") else s.get("status") or ""),
                              stock=num(s.get("stock_now")), last=lastw, removed=bool(s.get("removed_at"))))
_brd = date.fromisoformat(BR_DATE) if BR_DATE else None
stock_label = (f"{_brd.strftime('%d/%m/%Y')} (Buying Report imported into the Tradeplan, W{BR_WEEK})" if _brd
               else "the Tradeplan's last stock figures (no Buying Report import found)")
print(f"stock from the Tradeplan's Buying Report import W{BR_WEEK} ({BR_DATE}): {len(br)} products"
      f" | not on it: {sum(1 for x in br_missed if not x['removed'])} + {sum(1 for x in br_missed if x['removed'])} in the Graveyard")


# ---- how each line is measured, from its season ----
#   clear  (Winter, incl. Christmas): clear stock by the last week of December, season from W27
#   summer (Summer): season-to-date sell-through since W1 and what's carried into next summer
#   cover  (Continuity / no season): weeks of stock cover at the current rate of sale
def mode_of(season):
    s = (season or "").lower()
    return "clear" if s == "winter" else "summer" if s == "summer" else "cover"


# ---- all Tradeplan lines (graveyard lines are included but hidden in the page unless they hold stock) ----
skus = list(M["skus"])
images = {s["code"]: pick_image(s["code"], s.get("image") or "") for s in skus}
lines = []
HIST0 = max(1, cur - 26)
# weekly stock for the chart: the Tradeplan's own snapshots where it has them (from W38, when its Buying Report import
# started), else the archived weekly Buying Report for that week (stock_history.py; WKnn report = stock in week nn,
# checked: archive W45 = Tradeplan W45 for all 486 products)
import stock_history
SH = stock_history.load()
snap_cov = defaultdict(int)
for s in skus:
    for i, v in enumerate(s.get("stock_snap") or []):
        if v is not None:
            snap_cov[i + 1] += 1
REAL_SNAP = {w for w, n in snap_cov.items() if n >= 100}      # weeks the Tradeplan snapshotted every line
print(f"stock history: Tradeplan snapshots W{min(REAL_SNAP, default=0)}+ | archive weeks {sorted(SH)}")


def week_stock(code, snap, w):
    if w in REAL_SNAP and snap[w - 1] is not None:
        return snap[w - 1]
    return SH.get(w, {}).get(code)


for s in skus:
    code = s["code"]
    p = pim.get(code, {})
    act, fc = arr(s.get("actual")), [v * mult for v in arr(s.get("base_forecast"))]
    ly = arr(s.get("ly"))
    s27 = M27.get(code, {})                       # 2027 plan: W54+ here = its W2+ (its W1 = w/c 28 Dec = our W53)
    fc += [v * mult for v in arr(s27.get("base_forecast"))[1:53]]                       # W54-W105 = 2027 W2-W53
    fc += [v * mult for v in arr(M28.get(code, {}).get("base_forecast"))[1:CHART_END - 104]]   # W106-W118 = 2028 W2-W14
    ly += act[1:MAX_WEEK - 52]                    # LY for W54+ (2027 W2-W9) = this year's 2026 sales, same weeks
    snap = (list(s.get("stock_snap") or []) + [None] * W)[:W]
    inc = incoming.get(code, [])
    is_xmas = "CHRISTMAS" in (p.get("category") or s.get("category") or "").upper()
    season = s.get("season") or p.get("seasonality") or "No Defined Season"
    mode = mode_of(season)
    end = WINTER_END if mode == "clear" and not is_xmas else END_WEEK
    booked = [x for x in inc if x["wk"] and x["wk"] <= end]
    if not inc:                                   # no open PO: fall back to the plan's committed orders from this week
        ordv = arr(O.get(s["id"]))
        booked = [dict(qty=ordv[w - 1], wk=w, status="plan order", po="") for w in range(cur, END_WEEK + 1) if ordv[w - 1] > 0]
    landed = num(s.get("landed"))
    asp = num(s.get("asp"))
    aw, aww = num(s.get("asp_wk")), s.get("asp_wk_week") or 0
    recent = aw > 0 and aww >= cur - 4 and act[aww - 1] >= 3          # latest weekly ASP, if recent and not a one-off
    price = aw if recent else asp
    category = label(p.get("category")) or label(s.get("category")) or "No category"
    # buyer: the Tradeplan's (saved by its Buying Report import), else the PIM export's
    buyer = s.get("buyer") or BUYER_NAMES.get(p.get("buyer"), p.get("buyer")) or "No buyer"
    img, img_src = images[code]
    lines.append(dict(
        code=code, name=nice(s.get("name")), status=("Removed" if s.get("removed_at") else s.get("status") or ""),
        group=label(p.get("group")) or "Not in PIM", category=category, ptype=label(p.get("type")), buyer=buyer,
        season=season, mode=mode, end=end, start=SEASON_START if mode == "clear" else 1,
        range=section(s.get("name")) if is_xmas else category,           # Christmas keeps its own sub-sections
        supplier=" ".join(str(s.get("supplier") or "").split()) or "No supplier", image=img,
        landed=landed, price=price, price_basis=f"W{aww} average selling price" if recent else "season average selling price",
        units={w: act[w - 1] for w in range(1, cur)},
        lp={w: lp[code]["u"].get(w, 0.0) for w in LP_FILES}, lp_close=lp[code]["close"],
        lpd=[dict(d=d, wk=wk_of(d), u=v[0], x=round(v[1], 2), p=round(v[2], 2)) for d, v in sorted(lpd[code].items())],
        stock=num(s.get("stock_now")),
        had_stock=all((snap[w - 1] or 0) > 0 for w in (LAST - 1, LAST)),
        arrivals=[dict(qty=x["qty"], wk=x["wk"], status=x["status"], po=x["po"], d=x.get("d")) for x in booked],
        unbooked=[dict(qty=x["qty"], status=x["status"], po=x["po"], d=x.get("d")) for x in inc if not x["wk"]],
        fc={w: fc[w - 1] for w in range(cur, CHART_END + 1)},
        # weekly chart on the details card (flip side): the last 26 weeks' Tradeplan forecast and stock snapshots,
        # and containers due after the line's season end (the projection only uses those up to it)
        hist=dict(f=[round(fc[w - 1], 1) for w in range(HIST0, cur)], s=[week_stock(code, snap, w) for w in range(HIST0, cur)]),
        later=[dict(qty=x["qty"], wk=x["wk"], status=x["status"], po=x["po"], d=x.get("d")) for x in inc if x["wk"] and x["wk"] > end],   # Tradeplan forecast to W9 '27 (used beyond the line's projection)
        ly={w: ly[w - 1] for w in range(1, MAX_WEEK + 1)},   # Tradeplan LY units, same plan week (2027 plan from W54)
    ))

# ---- apply the Buying Report stock, capping open POs at its OS Purchases ----
if BUYING_REPORT_ON and br:
    moved = 0
    for l in lines:
        if l["code"] not in br:
            continue
        new_stock, os_left = br[l["code"]]["stock"], br[l["code"]]["os"]
        pos = sorted([(a, "arrivals") for a in l["arrivals"] if a.get("po")] + [(a, "unbooked") for a in l["unbooked"]]
                     + [(a, "later") for a in l["later"]],
                     key=lambda x: x[0].get("d") or "", reverse=True)      # latest first
        keep_arr, keep_unb, keep_later, left = [a for a in l["arrivals"] if not a.get("po")], [], [], os_left
        for a, kind in pos:
            q = min(a["qty"], left)
            left -= q
            if q > 0:
                {"arrivals": keep_arr, "unbooked": keep_unb, "later": keep_later}[kind].append({**a, "qty": q})
        moved += new_stock != l["stock"]
        l["stock"], l["arrivals"], l["unbooked"], l["later"] = new_stock, keep_arr, keep_unb, keep_later
    print(f"stock applied: {moved} lines differ from stock_now, {sum(1 for l in lines if l['code'] not in br)} with no reading")
for l in lines:
    for a in l["arrivals"] + l["unbooked"] + l["later"]:
        a.pop("d", None)

# ---- net margin: commission & ads by channel, courier (BCR), warranty / returns / images ----
# Inputs: "Net Margin Inputs.xlsx" (filled in by the user, 18 Nov 2026) + PromoPlan's RRP book (RRP, BCR courier £).
# Same sum as the range plan:  NM £ = price ex VAT − landed − commission & ads − courier − warranty/returns/images.
# Worked out per sales channel from the line's channel mix this season (Tradeplan channel_sales.json, units & £ ex VAT),
# so each £ of sales carries its own channel's rates; only courier is a fixed £ per unit (for channels where we pay it).
NM_FILE = HERE / "Net Margin Inputs.xlsx"
PP = D.parents[1] / "promoplan-app" / "data" / "products.json"
L_PLUS = "0000007025"                         # Next L+: commission on the ex-VAT price (the user's L+ rule), not inc VAT


def money_in(v):
    if isinstance(v, (int, float)):
        return float(v)
    m = re.search(r"[\d.]+", str(v or "").replace(",", ""))
    return float(m.group()) if m else 0.0


nm_rates = dict(default=0.20, warranty=0.04, bcr_fallback=0.126, vat=0.20, basis="Selling price")
nm_ch, nm_prod = {}, {}
if NM_FILE.exists():
    wbn = openpyxl.load_workbook(NM_FILE, data_only=True)
    rv = {str(r[0]).strip(): r[1] for r in wbn["Rates"].iter_rows(min_row=2, values_only=True) if r[0]}
    nm_rates.update(default=num(rv.get("Commission & ads (default)", 0.2)), warranty=num(rv.get("Warranty / returns / images", 0.04)),
                    bcr_fallback=num(rv.get("BCR courier fallback", 0.126)), vat=num(rv.get("VAT", 0.2)) or 0.2,
                    basis=str(rv.get("Charge rates on") or "Selling price").strip())
    for r in wbn["Channels"].iter_rows(min_row=2, values_only=True):
        if r[0]:
            com, ads = r[6], r[7]
            nm_ch[str(r[0]).strip()] = dict(name=r[1], type=r[5] or "", rate=None if com is None and ads is None else num(com) + num(ads),
                                            bcr=str(r[8] or "Y").strip().upper().startswith("Y"))
    for r in wbn["Products missing data"].iter_rows(min_row=2, values_only=True):
        if r[0]:
            nm_prod[str(r[0]).strip()] = dict(rrp=money_in(r[7]), bcr=money_in(r[8]))
PPD = {x["code"]: x for x in json.load(open(PP, encoding="utf-8"))} if PP.exists() else {}
CS = json.load(open(D / "channel_sales.json", encoding="utf-8"))
VAT1 = 1 + nm_rates["vat"]
# Next L+ sales are recorded at Next's own retail price INC VAT (user, 23 Nov 2026); every other account is ex VAT.
# Convert L+ to ex VAT here (in memory only - the Tradeplan file isn't touched) so prices, margins and channel totals
# all compare like for like.
# Once the Tradeplan has converted its own history (from 24 Nov 2026 its Sales by Account import does it; the file is
# then marked "lplus_ex_vat"), the values are already ex VAT - skip, so L+ isn't divided twice.
if not CS.get("lplus_ex_vat"):
    for _wk in CS["weeks"].values():
        for _custs in _wk.values():
            if L_PLUS in _custs:
                _u, _x = _custs[L_PLUS]
                _custs[L_PLUS] = [_u, _x / VAT1]
on_rrp = nm_rates["basis"].lower().startswith("rrp")


def ch_rate(c):
    x = nm_ch.get(c)
    return nm_rates["default"] if not x or x["rate"] is None else x["rate"]


nm_src = Counter()
CH_IDX = {}
for l in lines:
    code = l["code"]
    pin, pp = nm_prod.get(code, {}), PPD.get(code, {})
    rrp = pin.get("rrp") or num(pp.get("rrp26"))
    bcr_q = pin.get("bcr") or num(pp.get("bcr"))
    # channel mix over the line's season this year (else everything on file)
    mix = defaultdict(lambda: [0.0, 0.0])
    for pick in (lambda y, w: y == 2026 and l["start"] <= w <= LAST, lambda y, w: True):
        for k, v in CS["weeks"].items():
            y, w = map(int, k.split("|"))
            if pick(y, w) and code in v:
                for c, (u, x) in v[code].items():
                    mix[c][0] += u; mix[c][1] += x
        mix = {c: ux for c, ux in mix.items() if ux[0] > 0 and ux[1] > 0.2 * ux[0] * max(l["price"], 1)}   # drops fee/adjustment rows
        if mix:
            break
        mix = defaultdict(lambda: [0.0, 0.0])
    U = sum(u for u, x in mix.values()); X = sum(x for u, x in mix.values())
    if U > 0:
        price_mix = X / U
        # % of the ex-VAT price: commission & ads (inc-VAT basis, except L+) and warranty/returns/images
        ca = sum(x * ch_rate(c) * (1 if c == L_PLUS else VAT1) for c, (u, x) in mix.items()) / X
        bshare = sum(u for c, (u, x) in mix.items() if (nm_ch.get(c) or {"bcr": True})["bcr"]) / U
        top = sorted(mix.items(), key=lambda z: -z[1][1])[:4]
        chans = [[(nm_ch.get(c) or {}).get("name") or CS["customers"].get(c, c), round(x / X, 3), round(ch_rate(c), 3)] for c, (u, x) in top]
        nm_src["channel mix"] += 1
    else:
        price_mix, ca, bshare, chans = l["price"], nm_rates["default"] * VAT1, 1.0, []
        nm_src["default rates (no channel sales)"] += 1
    wr = nm_rates["warranty"] * VAT1
    courier = bcr_q if bcr_q else nm_rates["bcr_fallback"] * (rrp or l["price"] * VAT1)
    nm = dict(caP=round(ca, 4), wrP=round(wr, 4), caF=0.0, wrF=0.0, cr=round(courier * bshare, 2), crQ=round(courier, 2),
              crSrc="BCR quote" if bcr_q else f"{nm_rates['bcr_fallback']:.1%} of {'RRP' if rrp else 'price'}",
              bshare=round(bshare, 3), rrp=rrp, ch=chans)
    if on_rrp and rrp:                            # range-plan basis: rates on RRP inc VAT, a fixed £ per unit
        nm.update(caF=round(rrp * ca / VAT1, 2), wrF=round(rrp * nm_rates["warranty"], 2), caP=0.0, wrP=0.0)
    l["nm"] = nm
    # this season's sales by channel (units, £ ex VAT) for the channel summary panel
    l["chs"] = [[CH_IDX.setdefault(c, len(CH_IDX)), round(u, 1), round(x, 2)] for c, (u, x) in sorted(mix.items(), key=lambda z: -z[1][1])] if U > 0 else []
# ---- selling price over the last 4 weeks, by channel (Tradeplan sales by customer account, £ ex VAT) ----
# The tile's price chip cycles through these windows (the pinned card's weekly-sales ranges: 4 wks, 8 wks, 26 wks,
# 1 year); 8 weeks = the tile's weekly units graph, the default. Weeks before 2026 W1 are 2025 plan weeks (W-n -> 2025
# W52-n; the channel history starts at 2025 W49).
PRICE_WEEKS = 8
PRICE_RANGES = (4, 8, 26, 52)
wkey = lambda w: f"2026|{w}" if w >= 1 else f"2025|{w + 52}"
wtag = lambda w: f"W{w}" if w >= 1 else f"W{w + 52} '25"
P_RANGES = {n: [wkey(w) for w in range(LAST - n + 1, LAST + 1)] for n in PRICE_RANGES}
for l in lines:
    l["p4r"] = {}
    for n, keys in P_RANGES.items():
        agg = defaultdict(lambda: [0.0, 0.0])
        for k in keys:
            for c, (u, x) in ((CS["weeks"].get(k) or {}).get(l["code"]) or {}).items():
                agg[c][0] += u
                agg[c][1] += x
        l["p4r"][n] = [[CH_IDX.setdefault(c, len(CH_IDX)), round(u, 1), round(x, 2)]
                       for c, (u, x) in sorted(agg.items(), key=lambda z: -z[1][0]) if u or x]
    l["p4"] = l["p4r"][PRICE_WEEKS]
for n, keys in P_RANGES.items():
    print(f"{n}-week prices:", sum(1 for l in lines if l["p4r"][n]), "lines with sales in", keys[0], "-", keys[-1],
          "" if all(k in CS["weeks"] for k in keys) else f"({sum(1 for k in keys if k not in CS['weeks'])} weeks not in the channel history)")
print("net margin:", dict(nm_src), "| RRP basis" if on_rrp else "| selling-price basis",
      f"| BCR quotes {sum(1 for l in lines if l['nm']['crSrc'] == 'BCR quote')} of {len(lines)} | channels on sheet {len(nm_ch)}")

codes = {l["code"] for l in lines}
DATA = dict(
    cur=cur, last=LAST, p4_weeks=[LAST - PRICE_WEEKS + 1, LAST],
    p4_ranges={n: [wtag(LAST - n + 1), wtag(LAST)] for n in PRICE_RANGES}, end=END_WEEK, winter_end=WINTER_END, max_end=MAX_WEEK, chart_end=CHART_END, season_start=SEASON_START, lp_weeks=sorted(LP_FILES),
    stock_date=(M.get("stock_snap_weeks") or {}).get(str(cur), ""), stock_label=stock_label,
    wk_dates={w: wk_start(w).strftime("%d %b %y").lstrip("0") if w > 53 else wk_start(w).strftime("%d %b").lstrip("0") for w in range(1, CHART_END + 1)},
    wk_lab={w: f"W{w}" if w <= 53 else f"W{w - 52} '27" if w <= 105 else f"W{w - 104} '28" for w in range(1, CHART_END + 1)},
    built=date.today().strftime("%d %b %Y").lstrip("0"),
    xmas_sections=SECTIONS, pim_file=PIM_FILE if pim else "",
    # products with no stock reading in the Tradeplan's latest Buying Report import (shown as a warning in the page)
    br=dict(week=BR_WEEK, date=BR_DATE, products=len(br),
            missed=[[x["code"], x["name"], x["status"], x["stock"], x["last"]] for x in br_missed if not x["removed"]],
            removed=sum(1 for x in br_missed if x["removed"])),
    nm_rates=dict(nm_rates, file=NM_FILE.name if NM_FILE.exists() else ""),
    channels=[dict(code=c, name=(nm_ch.get(c) or {}).get("name") or CS["customers"].get(c, c), type=(nm_ch.get(c) or {}).get("type") or "",
                   rate=ch_rate(c), bcr=(nm_ch.get(c) or {"bcr": True})["bcr"]) for c in sorted(CH_IDX, key=CH_IDX.get)],
    # every Next L+ file found, for the import calendar: weekly reports cover Mon-Fri, daily reports one day each
    lp_cal=dict(weekly=[[a.isoformat(), b.isoformat()] for a, b in LP_WEEKLY_RANGES],
                daily={d.isoformat(): f.suffix.lower().lstrip('.') for d, f in LP_DAILY.items()}),
    lp_daily=dict(days=lpd_days, account=LP_ACCOUNT, commission=LP_COMMISSION,
                  other={c: [round(v[0], 2), round(v[1], 2)] for c, d in lpd.items() if c not in codes
                         for v in [[sum(x[0] for x in d.values()), sum(x[1] for x in d.values())]] if v[0] or v[1]}),
    lines=lines,
)

html = (HERE / "tracker_template.html").read_text(encoding="utf-8").replace("/*__DATA__*/null", json.dumps(DATA, separators=(",", ":")))
OUT.write_text(html, encoding="utf-8")
print("saved", OUT.name, "|", len(lines), "lines |", f"{OUT.stat().st_size / 1e6:.2f} MB")
print("modes:", Counter(l["mode"] for l in lines), "| groups:", Counter(l["group"] for l in lines).most_common())
print("buyers:", Counter(l["buyer"] for l in lines), "| images:", Counter(v[1] for v in images.values()))
print("Christmas lines:", Counter(l["mode"] for l in lines if l["range"] in SECTIONS))
print("L+ weekly:", {w: f.name[-26:-5] for w, f in sorted(LP_FILES.items())}, "| L+ daily days:", lpd_days, "| units on tracker lines:", sum(x["u"] for l in lines for x in l["lpd"]),
      "| not in Tradeplan:", DATA["lp_daily"]["other"])
