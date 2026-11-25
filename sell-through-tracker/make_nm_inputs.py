"""Build 'Net Margin Inputs.xlsx' - the input sheet for net margin in the sell-through tracker.
Reads the Tradeplan (read-only) and PromoPlan, never writes to either.  Run once; the user fills in the yellow cells.
Rates follow the range plan (2028_ Range Plan Master - Sheds.xlsx, tab 'Range Plan RRP -2027', row 1)."""
import json, re
from collections import defaultdict
from pathlib import Path
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.comments import Comment

HERE = Path(__file__).parent
APP = HERE.resolve().parent / "data"                      # the Tradeplan app's live data (read only)
PP = HERE.resolve().parents[1] / "promoplan-app" / "data"
OUT = HERE / "Net Margin Inputs.xlsx"

cs = json.load(open(APP / "channel_sales.json", encoding="utf-8"))
P = {p["code"]: p for p in json.load(open(PP / "products.json", encoding="utf-8"))}
html = (HERE / "Tradeplan Sell-through Tracker.html").read_text(encoding="utf-8")
D = json.loads(re.search(r"const D = (\{.*?\});\n", html, re.S).group(1))

# ---- 2026 sales by customer, and price vs RRP ex VAT ----
t = defaultdict(lambda: [0.0, 0.0, 0.0])          # units, value ex VAT, value at RRP ex VAT
for k, v in cs["weeks"].items():
    if not k.startswith("2026|"):
        continue
    for sku, cc in v.items():
        rrp = (P.get(sku) or {}).get("rrp26") or 0
        for c, (u, x) in cc.items():
            t[c][0] += u; t[c][1] += x
            if rrp and u > 0:
                t[c][2] += u * rrp / 1.2


def kind(code, name, ratio):
    n = name.upper()
    if code == "0000007025": return "Next L+ (stock held at Next)"
    if "OUTLET" in n: return "Own website - outlet"
    if "CB ONLINE" in n or "PAYPAL" in n or "SHOPIFY" in n: return "Own website"
    if any(s in n for s in ("DROP SHIP", "DROPSHIP", "DSV", "DRSHP")): return "DSV / drop-ship"
    if any(s in n for s in ("AMAZON", "EBAY", "MARKET", "ONBUY", "FRUUGO", "TESCO")): return "Marketplace"
    return "DSV / drop-ship?" if ratio and ratio < 0.92 else "Marketplace?"


rows = []
for c, (u, x, r) in t.items():
    if x < 1:
        continue
    name = cs["customers"].get(c, c)
    ratio = x / r if r else None
    rows.append((c, name, u, x, ratio, kind(c, name, ratio)))
rows.sort(key=lambda z: -z[3])

# ---- styles ----
F = "Arial"
H = Font(name=F, bold=True, color="FFFFFF"); HF = PatternFill("solid", fgColor="1E3A2F")
B = Font(name=F); BOLD = Font(name=F, bold=True); BLUE = Font(name=F, color="0000FF"); GREY = Font(name=F, color="777777", italic=True)
Y = PatternFill("solid", fgColor="FFFF00"); EX = PatternFill("solid", fgColor="F3EBDD")
thin = Border(bottom=Side(style="thin", color="DDDDDD"))
WRAP = Alignment(wrap_text=True, vertical="top")


def header(ws, row, names, widths):
    for i, (n, w) in enumerate(zip(names, widths), 1):
        c = ws.cell(row, i, n); c.font = H; c.fill = HF; c.alignment = Alignment(wrap_text=True, vertical="center")
        ws.column_dimensions[c.column_letter].width = w
    ws.row_dimensions[row].height = 32
    ws.freeze_panes = ws.cell(row + 1, 1)


wb = Workbook()

# ---- How to fill ----
ws = wb.active; ws.title = "How to fill"
ws.column_dimensions["A"].width = 120
lines = [
    ("Net margin inputs for the Tradeplan sell-through tracker", Font(name=F, bold=True, size=14, color="1E3A2F")),
    ("Fill in the YELLOW cells only (blue text = a value you can change). Everything else is reference data from the Tradeplan and PromoPlan.", B),
    ("", B),
    ("How the tracker will work out net margin per unit (same as the range plan, tab 'Range Plan RRP -2027'):", BOLD),
    ("   Net margin £ = selling price ex VAT − landed cost − commission & ads − BCR courier − warranty / returns / images", B),
    ("   Gross margin £ = selling price ex VAT − landed cost (as now).   NM% = net margin £ ÷ selling price ex VAT.", B),
    ("   It's worked out for each sales channel the product sold through in 2026, at that channel's actual price, then blended by units sold.", B),
    ("", B),
    ("1. Rates tab: check the default rates (taken from the range plan). They apply wherever a channel has no rate of its own.", B),
    ("2. Channels tab: for each customer account enter Commission %, Ads % and whether we pay the BCR courier (Y/N).", B),
    ("   Row 2 (Next L+, shaded) is a worked example: Next's 35% commission, no ads, no courier because Next holds the stock.", B),
    ("   Leave a rate blank to use the default. Type is my guess from the account name and its price vs RRP - correct it if wrong.", B),
    ("3. Products missing data tab: RRP and/or BCR courier £ for lines that aren't in PromoPlan's RRP book. Blank = I'll use the fallbacks.", B),
    ("", B),
    ("Sources: channel sales = Tradeplan channel_sales.json (2026 W1–W46, value ex VAT); RRP and BCR courier £ = PromoPlan products.json (2026 RRP book);", GREY),
    ("landed cost = Tradeplan. Default rates = range plan '2028_ Range Plan Master - Sheds.xlsx' row 1 (Q1 20%, R1 12.6%, S1 4%).", GREY),
]
for i, (txt, f) in enumerate(lines, 1):
    c = ws.cell(i, 1, txt); c.font = f
ws.cell(2, 1).fill = Y

# ---- Rates ----
ws = wb.create_sheet("Rates")
header(ws, 1, ["Rate", "Value", "Applied to", "Source / note"], [40, 12, 34, 70])
rates = [
    ("Commission & ads (default)", 0.20, "% of selling price inc VAT", "Range plan Q1 (20% of RRP inc VAT). Used where a channel has no rate on the Channels tab."),
    ("Warranty / returns / images", 0.04, "% of selling price inc VAT", "Range plan S1 (4% of RRP inc VAT). Same for every channel."),
    ("BCR courier fallback", 0.126, "% of RRP inc VAT", "Range plan R1 (12.6%). Only used where a product has no BCR £ quote."),
    ("VAT", 0.20, "", "To turn ex-VAT prices into inc-VAT."),
]
for i, (a, v, b, n) in enumerate(rates, 2):
    ws.cell(i, 1, a).font = B
    c = ws.cell(i, 2, v); c.font = BLUE; c.fill = Y; c.number_format = "0.0%"
    ws.cell(i, 3, b).font = B; ws.cell(i, 4, n).font = GREY
ws.cell(7, 1, "Basis:").font = BOLD
ws.cell(8, 1, "The range plan charges these rates on RRP inc VAT. The tracker charges them on each channel's actual selling price inc VAT, so a "
              "sale at RRP gives exactly the range plan figure and discounted / DSV sales carry proportionally less. Change B9 to RRP if you'd rather match the range plan exactly.").font = B
ws.cell(8, 1).alignment = WRAP; ws.merge_cells("A8:D8"); ws.row_dimensions[8].height = 45
ws.cell(9, 1, "Charge rates on").font = B
c = ws.cell(9, 2, "Selling price"); c.font = BLUE; c.fill = Y
ws.cell(9, 3, "Selling price  or  RRP").font = GREY

# ---- Channels ----
ws = wb.create_sheet("Channels")
cols = ["Customer code", "Customer", "2026 units", "2026 sales £ ex VAT", "Price vs RRP ex VAT", "Type (my guess - correct if wrong)",
        "Commission %", "Ads %", "We pay BCR courier? (Y/N)", "Notes"]
header(ws, 1, cols, [15, 42, 11, 15, 12, 30, 13, 10, 14, 40])
first = [r for r in rows if r[0] == "0000007025"] + [r for r in rows if r[0] != "0000007025"]
for i, (c, name, u, x, ratio, k) in enumerate(first, 2):
    vals = [c, name, round(u), round(x), ratio, k]
    for j, v in enumerate(vals, 1):
        cell = ws.cell(i, j, v); cell.font = B; cell.border = thin
    ws.cell(i, 3).number_format = "#,##0"; ws.cell(i, 4).number_format = "£#,##0"; ws.cell(i, 5).number_format = "0%"
    ws.cell(i, 6).font = BLUE; ws.cell(i, 6).fill = Y
    for j in (7, 8, 9):
        cell = ws.cell(i, j); cell.fill = Y; cell.font = BLUE; cell.border = thin
        if j < 9: cell.number_format = "0.0%"
    ws.cell(i, 10).fill = Y; ws.cell(i, 10).font = BLUE
    if c == "0000007025":                         # worked example row (user's rule: L+ = 35% commission)
        ws.cell(i, 7, 0.35); ws.cell(i, 8, 0.0); ws.cell(i, 9, "N")
        ws.cell(i, 10, "Example row - 35% commission per your L+ rule; Next holds the stock so no courier")
        for j in range(1, 11):
            if j < 6: ws.cell(i, j).fill = EX
ws.cell(2, 7).comment = Comment("Source: user's Next L+ rule (35% commission), 17 Nov 2026.", "Tracker")
ws.auto_filter.ref = f"A1:J{len(first) + 1}"

# ---- Products missing data ----
ws = wb.create_sheet("Products missing data")
header(ws, 1, ["Code", "Product", "Category", "Buyer", "Landed £", "Avg selling price £ ex VAT", "In stock & due",
               "RRP £ inc VAT", "BCR courier £ per unit", "Missing"], [18, 44, 22, 10, 10, 14, 12, 13, 13, 18])
shown = [l for l in D["lines"] if l["status"] == "Live" or l["stock"] + sum(a["qty"] for a in l["arrivals"]) > 0]
miss = []
for l in shown:
    p = P.get(l["code"]) or {}
    need = [n for n, ok in (("RRP", p.get("rrp26")), ("BCR courier", p.get("bcr"))) if not ok]
    if need:
        miss.append((l, ", ".join(need)))
miss.sort(key=lambda z: -(z[0]["stock"] * z[0]["landed"]))
for i, (l, need) in enumerate(miss, 2):
    p = P.get(l["code"]) or {}
    vals = [l["code"], l["name"], l["category"], l["buyer"], l["landed"], l["price"],
            round(l["stock"] + sum(a["qty"] for a in l["arrivals"])), p.get("rrp26"), p.get("bcr"), need]
    for j, v in enumerate(vals, 1):
        cell = ws.cell(i, j, v); cell.font = B; cell.border = thin
    ws.cell(i, 5).number_format = ws.cell(i, 6).number_format = "£#,##0.00"; ws.cell(i, 7).number_format = "#,##0"
    for j in (8, 9):
        cell = ws.cell(i, j); cell.font = BLUE; cell.number_format = "£#,##0.00"
        if cell.value in (None, 0): cell.fill = Y
ws.auto_filter.ref = f"A1:J{len(miss) + 1}"

wb.save(OUT)
print(f"saved {OUT.name}: {len(first)} channels, {len(miss)} products missing data "
      f"(RRP {sum('RRP' in m for _, m in miss)}, BCR {sum('BCR' in m for _, m in miss)})")
for r in first[:40]:
    print(f"  {r[0]:12} {r[1][:38]:38} {round(r[2]):>7} £{round(r[3]):>9,} {('%.0f%%' % (100 * r[4])) if r[4] else '-':>5}  {r[5]}")
