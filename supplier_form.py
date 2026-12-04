"""Per-supplier Excel order-planning form: export and parse.

Mirrors the factory "Initial Order Planning / Scheduling" workbook style:
a fixed left reference block (SKU, FOB, CBM, totals) plus one 4-column shipment
group per week (New Order / Value / CBM / Remaining in factory), with the same
colour scheme, merged headers and frozen panes.

export_supplier(...)  -> writes the .xlsx for one supplier
parse_supplier_form(...) -> reads New Order quantities back out, keyed by SKU + week
"""
import io
import json
import re
from datetime import date, timedelta
from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

DATA = Path(__file__).resolve().parent / "data"
WEEKS = 53
WEEK1_START = date(2025, 12, 29)
CONTAINER_CBM = 68

# Lead-time / payment assumptions shown in each form's delivery footer + summary.
# The app overrides these from Settings → Supplier forms (data/settings.json →
# "supplier_form"); these are the fallbacks used when a value isn't set. Percentages
# are stored as fractions of order value (0.01 = 1%).
FORM_DEFAULTS = {
    "sailing_days": 50,     # port-to-port sea days
    "grace_days": 7,        # production grace period
    "inland_days": 7,       # UK inland transport days
    "marketing_pct": 0.01,  # marketing contribution
    "deposit_pct": 0.15,    # deposit
    "container_cbm": CONTAINER_CBM,   # the app's Settings → container CBM overrides this
}

# ---- palette (solid ARGB, approximating the sample's themed fills) ----
C_REF_HDR = "FFFFECAF"   # amber  – reference headers
C_INPUT_HDR = "FFFFC000"  # orange – the key input column (proposed order qty)
C_ARRIVAL = "FF00B0F0"   # blue   – estimated arrival week band
C_SHIP = "FF92D050"      # green  – shipment / week band
C_SUBHDR = "FFD9E1F2"    # light blue-grey – sub headers
C_STATUS = "FFFFFF00"    # yellow – status + current-year FOB (editable)
C_INPUT = "FFFFF2CC"     # light yellow – New Order input cells
C_SKU = "FFF2F2F2"       # very light grey – SKU column
C_TOTAL = "FFFCE4D6"     # light orange – totals row

FONT = "Calibri"
thin = Side(style="thin", color="FFBFBFBF")
BORDER = Border(left=thin, right=thin, top=thin, bottom=thin)
THICK = Side(style="thick", color="FF000000")   # heavy black – the A–K frozen block
MED = Side(style="medium", color="FF000000")     # black – separates each week group

FMT_USD = '[$$-409]#,##0.00'
FMT_PCT = '0.00%'
FMT_CBM = '0.000'
FMT_QTY = '0'
FMT_QTY_T = '#,##0'
DATE_FMT = 'mm-dd-yy'   # footer dates — matches the hand-built form (Excel's default date style)

GROUP_SUBHDRS = ["New Order", "Value", "CBM", "Remaining QTY in FTY after shipment"]
GROUP_WIDTHS = [9.5, 13, 7.5, 17]
HDR_ROW1, HDR_SHIP, HDR_SUB, DATA0 = 1, 2, 3, 4   # compact: no blank spacer rows


def box(ws, r1, c1, r2, c2, side):
    """Draw a heavy outer border around a rectangle, keeping inner thin lines."""
    for r in range(r1, r2 + 1):
        for c in range(c1, c2 + 1):
            cell = ws.cell(row=r, column=c)
            b = cell.border
            cell.border = Border(
                left=side if c == c1 else b.left,
                right=side if c == c2 else b.right,
                top=side if r == r1 else b.top,
                bottom=side if r == r2 else b.bottom,
            )


def _fill(c):
    return PatternFill("solid", fgColor=c)


def _num(v, default=0.0):
    """A numeric field out of master.json, coerced to a real number.

    A manually-added product carries null (or simply no) fob / cbm / asp until it's
    been costed — and `dict.get("fob", 0)` still hands back None when the key exists
    and is null, which then blows up the round() / arithmetic downstream. Every read
    of a number out of the master goes through here, so a half-filled new product
    exports as a zero rather than failing the whole workbook.
    """
    try:
        f = float(v)
    except (TypeError, ValueError):
        return default
    return default if f != f else f          # NaN -> default


def _year_totals_for_codes(ydir, codes, container_cbm=CONTAINER_CBM):
    """Order Quantity / Value / Containers for a set of SKU codes in one year's
    data folder. Years are matched by SKU code (supplier names differ between
    years), each year using its own FOB / CBM. Uses each year's full order plan
    (committed orders + any proposed rebuys), so a forecast year whose orders are
    all proposals (e.g. a fresh 2027) still shows its planned volume."""
    ydir = Path(ydir)
    try:
        master = json.loads((ydir / "master.json").read_text(encoding="utf-8"))
        orders = json.loads((ydir / "orders.json").read_text(encoding="utf-8"))
    except (OSError, ValueError):
        return 0.0, 0.0, 0.0
    prop = {}
    pp = ydir / "proposed.json"
    if pp.exists():
        try:
            prop = json.loads(pp.read_text(encoding="utf-8"))
        except (OSError, ValueError):
            prop = {}
    qty = val = cbm = 0.0
    for s in master["skus"]:
        if s["code"] not in codes:
            continue
        tot = sum(_num(v) for v in (orders.get(s["id"]) or [0] * WEEKS)) \
            + sum(_num(v) for v in (prop.get(s["id"]) or []))
        qty += tot
        val += tot * _num(s.get("fob"))
        cbm += tot * _num(s.get("cbm"))
    return qty, val, (cbm / container_cbm if container_cbm else 0.0)


def _ref_cols(year):
    """Reference-block headers, with the year labels matched to the export year:
    the previous year for the historical reference columns, the export year for
    the proposed-order columns."""
    cy = str(year) if year is not None else "This Year"
    py = str(int(year) - 1) if (year is not None and str(year).isdigit()) else "Last Year"
    return [
        ("SKU", 22, None, C_REF_HDR),
        ("Status", 9.5, None, C_REF_HDR),
        (f"{py} FOB", 11, FMT_USD, C_REF_HDR),
        (f"{cy} FOB", 10, FMT_USD, C_REF_HDR),
        ("% Variance", 9, FMT_PCT, C_REF_HDR),
        ("CBM", 8, FMT_CBM, C_REF_HDR),
        (f"{py} Volume", 11, FMT_QTY_T, C_REF_HDR),
        (f"Total FOB Value\n({py} FOB Cost)", 11, FMT_USD, C_REF_HDR),
        (f"{cy} Proposed Total Order QTY", 13, FMT_QTY_T, C_INPUT_HDR),
        (f"Total FOB Value\n({cy} FOB Cost)", 12, FMT_USD, C_REF_HDR),
        ("Total CBM", 8.5, '#,##0.00', C_REF_HDR),
    ]


def _prev_year_by_code(ddir, year, codes):
    """{code: {'fob':, 'units':}} for the previous year, matched by SKU code,
    using that year's committed order units (what was actually ordered, not sales).
    Empty if the previous year isn't held."""
    if year is None or not str(year).isdigit():
        return {}
    pdir = Path(ddir).parent / str(int(year) - 1)
    try:
        master = json.loads((pdir / "master.json").read_text(encoding="utf-8"))
        orders = json.loads((pdir / "orders.json").read_text(encoding="utf-8"))
    except (OSError, ValueError):
        return {}
    out = {}
    for s in master["skus"]:
        c = s["code"]
        if c not in codes:
            continue
        units = sum(_num(v) for v in (orders.get(s["id"]) or [0] * WEEKS))
        if c in out:
            out[c]["units"] += units
        else:
            # None = "last year's FOB was never recorded", which the caller turns into
            # this year's cost. Coercing it to 0 here would report the line as having
            # gone from £0 to its current price.
            out[c] = {"fob": _num(s.get("fob"), None), "units": units}
    return out


def export_supplier(supplier, master=None, orders=None, current_week=None, data_dir=None, year=None, form_cfg=None):
    """Build the workbook for one supplier; returns BytesIO of the .xlsx."""
    ddir = Path(data_dir) if data_dir else DATA
    if master is None:
        master = json.loads((ddir / "master.json").read_text(encoding="utf-8"))
    cfg = {**FORM_DEFAULTS, **(form_cfg or {})}
    try:
        ccbm = float(cfg.get("container_cbm") or CONTAINER_CBM)
    except (TypeError, ValueError):
        ccbm = CONTAINER_CBM
    ccbm = ccbm if ccbm > 0 else CONTAINER_CBM
    # Week-1 anchor for THIS year's calendar: a 2027 form must date its weeks from
    # 2026-12-28, not the module default (2025-12-29 = 2026's week 1). Each year's
    # master carries its own week1_start; fall back to the module constant.
    try:
        _y, _m, _d = (int(x) for x in str(master.get("week1_start")).split("-"))
        wk1 = date(_y, _m, _d)
    except (ValueError, AttributeError, TypeError):
        wk1 = WEEK1_START

    def wstart(w):
        return wk1 + timedelta(days=(w - 1) * 7)
    if orders is None:
        orders = json.loads((ddir / "orders.json").read_text(encoding="utf-8"))
        # merge proposed rebuy suggestions so the exported form = committed + proposed
        prop_path = ddir / "proposed.json"
        if prop_path.exists():
            try:
                prop = json.loads(prop_path.read_text(encoding="utf-8"))
                for sid, arr in prop.items():
                    base = orders.get(sid) or [0] * WEEKS
                    orders[sid] = [(base[w] if w < len(base) else 0) + (arr[w] if w < len(arr) else 0) for w in range(WEEKS)]
            except (OSError, ValueError):
                pass
    if current_week is None:
        current_week = int(master.get("data_week", 1))

    # Graveyard products (delisted, off the Buying Report) stay off the form unless an
    # order still sits against them
    skus = [s for s in master["skus"] if s["supplier"] == supplier
            and not (s.get("removed_at") and not any(orders.get(s["id"]) or []))]
    skus.sort(key=lambda s: s["code"])

    ref_cols = _ref_cols(year)                                   # year labels match the export year
    prevmap = _prev_year_by_code(ddir, year, {s["code"] for s in skus})  # prev-year FOB + order units by code

    def ordv(s):
        return orders.get(s["id"], [0] * WEEKS)

    # only show weeks that actually carry a planned order for this supplier
    has_order = [any(ordv(s)[w] for s in skus) for w in range(WEEKS)]
    weeks = sorted({w + 1 for w in range(WEEKS) if has_order[w]})

    wb = Workbook()
    ws = wb.active
    ws.title = "Scheduling"
    ws.sheet_view.showGridLines = False

    center = Alignment(horizontal="center", vertical="center", wrap_text=True)
    centerw = Alignment(horizontal="center", vertical="center", wrap_text=False)
    left = Alignment(horizontal="left", vertical="center")

    def put(r, c, val, fmt=None, fill=None, bold=False, align=center, size=9, color=None):
        cell = ws.cell(row=r, column=c, value=val)
        cell.font = Font(name=FONT, size=size, bold=bold, color=color)
        cell.alignment = align
        cell.border = BORDER
        if fmt:
            cell.number_format = fmt
        if fill:
            cell.fill = _fill(fill)
        return cell

    # ---- reference headers (merged vertically, header rows 1..3) ----
    for i, (hdr, width, _fmt, fill) in enumerate(ref_cols, start=1):
        put(HDR_ROW1, i, hdr, fill=fill, bold=True)
        ws.merge_cells(start_row=HDR_ROW1, start_column=i, end_row=DATA0 - 1, end_column=i)
        ws.column_dimensions[get_column_letter(i)].width = width
        for rr in range(HDR_ROW1, DATA0):
            ws.cell(row=rr, column=i).border = BORDER

    # ---- shipment group headers ----
    base = len(ref_cols) + 1  # first shipment column (L = 12)
    for gi, wk in enumerate(weeks):
        b = base + gi * 4
        cl = get_column_letter(b)
        # Blue arrival header is a FORMULA: it reads the week number out of the
        # green "Shipment – Week N" cell (row 3) and rebuilds the label + w/c date,
        # so editing row 3 auto-updates this header. (+4 after "Week" tolerates a
        # space or none.)
        wk_expr = f'VALUE(TRIM(MID({cl}{HDR_SHIP},FIND("Week",{cl}{HDR_SHIP})+4,20)))'
        date_expr = f'DATE({wk1.year},{wk1.month},{wk1.day})+({wk_expr}-1)*7'
        arrival = ('=IFERROR("Estimated Arrival"&CHAR(10)&"Week "&' + wk_expr +
                   '&"  (w/c "&TEXT(' + date_expr + ',"dd/mm/yy")&")","Estimated Arrival")')
        ws.merge_cells(start_row=HDR_ROW1, start_column=b, end_row=HDR_ROW1, end_column=b + 3)
        put(HDR_ROW1, b, arrival, fill=C_ARRIVAL, bold=True, size=11)
        ws.merge_cells(start_row=HDR_SHIP, start_column=b, end_row=HDR_SHIP, end_column=b + 3)
        put(HDR_SHIP, b, f"Shipment – Week {wk}", fill=C_SHIP, bold=True)
        for j, sub in enumerate(GROUP_SUBHDRS):
            put(HDR_SUB, b + j, sub, fill=C_SUBHDR, bold=False)
            ws.column_dimensions[get_column_letter(b + j)].width = GROUP_WIDTHS[j]

    # ---- data rows ----
    r = DATA0
    for s in skus:
        ov = ordv(s)
        total_order = sum(ov)
        prev = prevmap.get(s["code"], {})
        fob = _num(s.get("fob"))                                  # a new product may not be costed yet
        prev_units = int(round(_num(prev.get("units"))))          # previous year's ORDER units (not sales)
        prev_fob = round(_num(prev.get("fob"), fob), 2)           # previous year's FOB cost (fallback to current)
        status = {"Live": "LIVE", "Not Live": "NOT LIVE"}.get(s.get("status"), "")
        put(r, 1, s["code"], align=left, fill=C_SKU)
        put(r, 2, status, fill=C_STATUS if status else None)
        put(r, 3, prev_fob, fmt=FMT_USD)                              # previous-year FOB
        put(r, 4, round(fob, 2), fmt=FMT_USD, fill=C_STATUS)          # current-year FOB (editable)
        put(r, 5, f"=IFERROR((D{r}/C{r})-1,0)", fmt=FMT_PCT)
        put(r, 6, round(_num(s.get("cbm")), 6), fmt=FMT_CBM)
        put(r, 7, prev_units, fmt=FMT_QTY_T)                          # previous-year order units
        put(r, 8, f"=G{r}*C{r}", fmt=FMT_USD)
        put(r, 9, total_order, fmt=FMT_QTY_T, fill=C_INPUT, bold=True)  # current-year proposed total
        put(r, 10, f"=I{r}*D{r}", fmt=FMT_USD)
        put(r, 11, f"=I{r}*F{r}", fmt='#,##0.00')
        prev_rem = None
        for gi, wk in enumerate(weeks):
            b = base + gi * 4
            no_col = get_column_letter(b)
            qty = ov[wk - 1]
            put(r, b, qty if qty else None, fmt=FMT_QTY, fill=C_INPUT)
            put(r, b + 1, f"={no_col}{r}*$D{r}", fmt=FMT_USD)   # value at CURRENT-year FOB (col D)
            put(r, b + 2, f"={no_col}{r}*$F{r}", fmt=FMT_CBM)
            if prev_rem is None:
                put(r, b + 3, f"=$I{r}-{no_col}{r}", fmt=FMT_QTY)
            else:
                put(r, b + 3, f"={prev_rem}{r}-{no_col}{r}", fmt=FMT_QTY)
            prev_rem = get_column_letter(b + 3)
        r += 1

    last = r - 1
    # ---- totals row ----
    tr = r
    put(tr, 1, "Totals", bold=True, align=left, fill=C_TOTAL)
    for c in range(2, len(ref_cols) + 1):
        put(tr, c, None, fill=C_TOTAL)
    for c in (7, 8, 9, 10, 11):
        L = get_column_letter(c)
        fmt = FMT_QTY_T if c in (7, 9) else ('#,##0.00' if c == 11 else FMT_USD)
        put(tr, c, f"=SUM({L}{DATA0}:{L}{last})", fmt=fmt, bold=True, fill=C_TOTAL)
    for gi in range(len(weeks)):
        b = base + gi * 4
        for off, fmt in ((0, FMT_QTY_T), (1, FMT_USD), (2, '#,##0.00')):
            L = get_column_letter(b + off)
            put(tr, b + off, f"=SUM({L}{DATA0}:{L}{last})", fmt=fmt, bold=True, fill=C_TOTAL)
        put(tr, b + 3, None, fill=C_TOTAL)

    # ---- geometry for everything below the totals row (offsets from `tr`) ----
    foot0 = tr + 1          # first delivery-footer row (under each week block)
    sr = tr + 2             # 'Estimated # of Containers' line (cols I–K)
    b1 = tr + 6             # 'Order plan by year' table header (sits below the footer)
    ov_row = b1 + 2         # its Order Value row — drives the payment summary
    lt_hdr = tr + 11        # lead-time assumptions header (holds the master cells)
    sail_row, grace_row, inland_row = lt_hdr + 1, lt_hdr + 2, lt_hdr + 3
    pay_hdr = tr + 16       # payment terms header
    mkt_row, dep_row, fin_row = pay_hdr + 1, pay_hdr + 2, pay_hdr + 3

    # ---- delivery footer under each week block ----------------------------
    # Explains the Goods Ready date the factory must hit for us to receipt at the
    # requested arrival week. Sailing days / grace / inland days are FORMULAS that
    # each read a single master cell (in the summary below), so editing one master
    # value re-flows every block's Goods Ready date. Goods Ready = arrival week
    # (this block's w/c date) − inland − grace − sailing.
    C_GOODS = "FFE2EFDA"   # light green — the highlighted 'Goods Ready date' row
    for gi, wk in enumerate(weeks):
        b = base + gi * 4
        vc = get_column_letter(b + 3)          # value column for this block
        w = wstart(wk)
        footer = [
            ("Estimated Sailing Days:",   f"=$B${sail_row}",   None),
            ("Production grace period:",  f"=$B${grace_row}",  None),
            ("UK Inland transport days:", f"=$B${inland_row}", None),
            ("UK Arrival week est:",      f"=DATE({w.year},{w.month},{w.day})", DATE_FMT),
            ("Goods Ready date:",
             f"={vc}{foot0 + 3}-{vc}{foot0 + 2}-{vc}{foot0 + 1}-{vc}{foot0}", DATE_FMT),
        ]
        for j, (label, value, fmt) in enumerate(footer):
            row = foot0 + j
            last = (j == len(footer) - 1)       # 'Goods Ready date' row: bold + light-green fill
            fill = C_GOODS if last else None
            # label merged across the first three block columns, centred (no wrap)
            put(row, b, label, align=centerw, size=11, bold=last, fill=fill)
            ws.merge_cells(start_row=row, start_column=b, end_row=row, end_column=b + 2)
            if fill:
                for cc in (b + 1, b + 2):
                    ws.cell(row=row, column=cc).fill = _fill(fill)
            put(row, b + 3, value, fmt=fmt, align=centerw, size=11, bold=last, fill=fill)
        # borders: a medium box around the footer with a thin label|value divider,
        # no interior horizontal lines (matches the hand-built form exactly).
        for j in range(len(footer)):
            r = foot0 + j
            top = MED if (j == 0 or j == len(footer) - 1) else None
            bot = MED if j == len(footer) - 1 else None
            for k in range(4):
                lb = MED if k == 0 else None   # not `left`: that name is the Alignment used below
                right = MED if k == 3 else (thin if k in (0, 2) else None)
                ws.cell(row=r, column=b + k).border = Border(left=lb, right=right, top=top, bottom=bot)

    # ---- summary block ----
    kcol = get_column_letter(11)
    put(sr, 9, f'=CONCATENATE("Estimated # of Containers: ",ROUND({kcol}{tr}/{ccbm:g},2))',
        bold=True, align=left, fill=None)
    ws.merge_cells(start_row=sr, start_column=9, end_row=sr, end_column=11)

    # ---- cross-year order summary (Quantity / Value / Containers per year) ----
    # One column per plan year held in the app, matched to THIS supplier's SKU
    # codes across years. The exported year's column is a LIVE formula tied to
    # the form totals (so it updates as the factory edits the New Order cells);
    # the other years are static committed + proposed totals computed at export time. The
    # table grows automatically as new years are added.
    root_data = ddir.parent
    all_years = sorted(p.name for p in root_data.iterdir() if p.is_dir() and p.name.isdigit())
    exp_year = str(year) if year else (ddir.name if ddir.name.isdigit() else None)
    scodes = {s["code"] for s in skus}
    static = {y: _year_totals_for_codes(root_data / y, scodes, container_cbm=ccbm)
              for y in all_years if y != exp_year}

    ncol = {}
    put(b1, 1, "Order plan by year", align=left, bold=True, fill=C_REF_HDR)
    for i, y in enumerate(all_years):
        ncol[y] = 2 + i
        put(b1, ncol[y], int(y), bold=True, fill=C_REF_HDR)
    var_n = 2 + len(all_years)
    var_p = var_n + 1
    put(b1, var_n, "Variance #", bold=True, fill=C_REF_HDR)
    put(b1, var_p, "Variance %", bold=True, fill=C_REF_HDR)

    # the two most recent years drive the variance columns
    prev_y = all_years[-2] if len(all_years) >= 2 else None
    last_y = all_years[-1] if all_years else None

    rows = [
        ("Order Quantity",       FMT_QTY_T,   f"=I{tr}"),
        ("Order Value",          FMT_USD,     f"=J{tr}"),
        ("Number of Containers", "#,##0.00",  f"=K{tr}/{ccbm:g}"),
    ]
    for idx, (label, fmt, live_expr) in enumerate(rows):
        rr = b1 + 1 + idx
        put(rr, 1, label, align=left, bold=True)
        for y in all_years:
            c = ncol[y]
            if y == exp_year:
                put(rr, c, live_expr, fmt=fmt, bold=True, fill=C_INPUT)
            else:
                v = static[y][idx]
                put(rr, c, round(v) if idx == 0 else round(v, 2), fmt=fmt)
        if prev_y and last_y and prev_y != last_y:
            pc = get_column_letter(ncol[prev_y])
            lc = get_column_letter(ncol[last_y])
            put(rr, var_n, f"={lc}{rr}-{pc}{rr}", fmt=fmt, bold=True)
            # variance % = (new - old) / old  → negative when the latest year is lower
            put(rr, var_p, f"=IFERROR(({lc}{rr}-{pc}{rr})/{pc}{rr},0)", fmt="0%", bold=True)
        else:
            put(rr, var_n, None, fmt=fmt)
            put(rr, var_p, None)

    # the exported year's Order Value cell (falls back to the live form total)
    oval = f"{get_column_letter(ncol[exp_year])}{ov_row}" if exp_year in ncol else f"J{tr}"

    def hdr_merge(row, c1, c2, text, fill=C_REF_HDR):
        put(row, c1, text, align=left, bold=True, fill=fill)
        ws.merge_cells(start_row=row, start_column=c1, end_row=row, end_column=c2)
        for cc in range(c1 + 1, c2 + 1):           # style (not value) the covered cells
            cell = ws.cell(row=row, column=cc)
            cell.fill = _fill(fill); cell.border = BORDER

    # ---- lead-time assumptions: the master cells the delivery footer references ----
    # Editing one of these B-column cells re-flows every block's Goods Ready date.
    hdr_merge(lt_hdr, 1, 3, "Lead-time assumptions (drive every block's Goods Ready date)")
    for lbl, mrow, key in (("Estimated Sailing Days:", sail_row, "sailing_days"),
                           ("Production grace period:", grace_row, "grace_days"),
                           ("UK Inland transport days:", inland_row, "inland_days")):
        put(mrow, 1, lbl, align=left)
        put(mrow, 2, int(cfg[key]), fmt=FMT_QTY, fill=C_INPUT, bold=True)
        put(mrow, 3, "days", align=left)

    # ---- payment terms & contributions (percentages of the order value) ----
    hdr_merge(pay_hdr, 1, 3, "Payment terms & contributions (of order value)")
    put(mkt_row, 1, "Marketing Contribution:", align=left)
    put(mkt_row, 2, float(cfg["marketing_pct"]), fmt=FMT_PCT, fill=C_INPUT, bold=True)
    put(mkt_row, 3, f"=B{mkt_row}*{oval}", fmt=FMT_USD)
    put(dep_row, 1, "Deposit Terms:", align=left)
    put(dep_row, 2, float(cfg["deposit_pct"]), fmt=FMT_PCT, fill=C_INPUT, bold=True)
    put(dep_row, 3, f"=B{dep_row}*{oval}", fmt=FMT_USD)
    put(fin_row, 1, "Final Balance:", align=left, bold=True)
    put(fin_row, 3, f"={oval}-C{mkt_row}-C{dep_row}", fmt=FMT_USD, bold=True)

    # ---- heavy borders: the A–K frozen block, and each week group ----
    box(ws, HDR_ROW1, 1, tr, len(ref_cols), THICK)
    for gi in range(len(weeks)):
        b = base + gi * 4
        box(ws, HDR_ROW1, b, tr, b + 3, MED)   # the week block (its footer draws its own box below)
        # the arrival/shipment headers are merged across the whole group; openpyxl
        # draws a merged range from its anchor cell, so force left+right medium there
        ws.cell(row=HDR_ROW1, column=b).border = Border(left=MED, right=MED, top=MED, bottom=thin)
        ws.cell(row=HDR_SHIP, column=b).border = Border(left=MED, right=MED, top=thin, bottom=thin)

    # ---- sheet chrome ----
    ws.row_dimensions[HDR_ROW1].height = 34
    ws.row_dimensions[HDR_SHIP].height = 15
    ws.row_dimensions[HDR_SUB].height = 44
    ws.freeze_panes = ws.cell(row=DATA0, column=base)
    ws.sheet_properties.pageSetUpPr.fitToPage = False

    bio = io.BytesIO()
    wb.save(bio)
    bio.seek(0)
    return bio


def export_forecast(rows, year=None, week1=None, mode=None):
    """Sales-unit forecast workbook: SKU code in column A, catalogue status (Live /
    Not Live) in column B, then one column per week (W1..W53) of forecast sales
    units, with a Total at the far right. `rows` = [{code, status?, forecast:
    [..53..]}]; `week1` (ISO date) adds the week-commencing date under each header.

    `mode` only names the sheet — the client has already capped the numbers it sends.
    'achievable' = units capped at projected stock (what the plan's Sales Value row is
    built on); anything else = the full demand forecast, except that Not Live lines are
    capped at their stock in both (they're never rebought). The grid itself is identical
    either way, so anything reading these files keeps working."""
    wb = Workbook()
    ws = wb.active
    ws.title = "Achievable Forecast" if mode == "achievable" else "Sales Unit Forecast"
    hdr = _fill(C_REF_HDR)
    center = Alignment(horizontal="center", vertical="center", wrap_text=True)
    left = Alignment(horizontal="left", vertical="center")
    wk1 = None
    try:
        y, m, d = (int(x) for x in str(week1).split("-"))
        wk1 = date(y, m, d)
    except (ValueError, AttributeError, TypeError):
        wk1 = None

    def put(r, c, val, bold=False, fill=None, align=center, fmt=None):
        cell = ws.cell(row=r, column=c, value=val)
        cell.font = Font(name=FONT, size=9, bold=bold)
        cell.alignment = align
        cell.border = BORDER
        if fill:
            cell.fill = fill
        if fmt:
            cell.number_format = fmt
        return cell

    W0 = 3   # first week column (C) — A=SKU, B=Status
    put(1, 1, "SKU", bold=True, fill=hdr, align=left)
    put(1, 2, "Status", bold=True, fill=hdr)
    ws.column_dimensions["A"].width = 24
    ws.column_dimensions["B"].width = 10
    for w in range(WEEKS):
        lbl = f"W{w + 1}"
        if wk1:
            lbl += "\n" + (wk1 + timedelta(days=7 * w)).strftime("%d/%m/%y")
        put(1, W0 + w, lbl, bold=True, fill=hdr)
        ws.column_dimensions[get_column_letter(W0 + w)].width = 8.5
    tcol = W0 + WEEKS
    put(1, tcol, "Total", bold=True, fill=hdr)
    ws.column_dimensions[get_column_letter(tcol)].width = 11

    r = 2
    for row in rows:
        put(r, 1, row.get("code", ""), align=left, fill=_fill(C_SKU))
        status = row.get("status") or ""
        put(r, 2, status, align=left, fill=_fill(C_STATUS) if status else None)
        fc = row.get("forecast") or []
        for w in range(WEEKS):
            v = fc[w] if w < len(fc) else 0
            put(r, W0 + w, int(round(v or 0)), fmt=FMT_QTY)
        L, R = get_column_letter(W0), get_column_letter(W0 + WEEKS - 1)
        put(r, tcol, f"=SUM({L}{r}:{R}{r})", bold=True, fmt=FMT_QTY_T)
        r += 1

    ws.freeze_panes = "C2"
    ws.row_dimensions[1].height = 30
    bio = io.BytesIO()
    wb.save(bio)
    bio.seek(0)
    return bio


def export_stock(rows, year=None, week1=None, current_week=None):
    """Weekly stock-level workbook, laid out like the sales-unit forecast: SKU in column
    A, catalogue status in B, then one column per week (W1..W53) of closing stock units.

    Instead of the forecast's Total — a running stock level does not meaningfully sum —
    the two columns at the far right count weeks AT ZERO: across the whole 53-week year,
    and across the last four completed weeks. Zero is taken as out of stock, on the
    rounded figure actually printed in the row, so the counts match what is on screen.

    Weeks before `current_week` are history (measured or chained); the current week on is
    the plan's projection, which the header spells out so the two halves aren't confused.
    `rows` = [{code, status?, stock: [..53..]}].
    """
    NL = chr(10)                      # wrapped header labels
    wb = Workbook()
    ws = wb.active
    ws.title = "Weekly Stock"
    hdr = _fill(C_REF_HDR)
    center = Alignment(horizontal="center", vertical="center", wrap_text=True)
    left = Alignment(horizontal="left", vertical="center")
    try:
        y, m, d = (int(x) for x in str(week1).split("-"))
        wk1 = date(y, m, d)
    except (ValueError, AttributeError, TypeError):
        wk1 = None
    try:
        cur = int(current_week)
    except (TypeError, ValueError):
        cur = 0

    def put(r, c, val, bold=False, fill=None, align=center, fmt=None, colour=None):
        cell = ws.cell(row=r, column=c, value=val)
        cell.font = Font(name=FONT, size=9, bold=bold, color=colour)
        cell.alignment = align
        cell.border = BORDER
        if fill:
            cell.fill = fill
        if fmt:
            cell.number_format = fmt
        return cell

    W0 = 3   # first week column (C) — A=SKU, B=Status
    put(1, 1, "SKU", bold=True, fill=hdr, align=left)
    put(1, 2, "Status", bold=True, fill=hdr)
    ws.column_dimensions["A"].width = 24
    ws.column_dimensions["B"].width = 10
    for w in range(WEEKS):
        lbl = f"W{w + 1}"
        if wk1:
            lbl += NL + (wk1 + timedelta(days=7 * w)).strftime("%d/%m/%y")
        # the projected half of the year is tinted, so history and forecast read apart
        put(1, W0 + w, lbl, bold=True, fill=_fill(C_INPUT) if (cur and w + 1 >= cur) else hdr)
        ws.column_dimensions[get_column_letter(W0 + w)].width = 8.5

    # the last four COMPLETED weeks — the same window the app's recent-rate figures use
    r4_hi = max(0, cur - 1)
    r4_lo = max(0, r4_hi - 4)
    span = f"W{r4_lo + 1}–W{r4_hi}" if r4_hi > r4_lo else "n/a"
    c_year, c_recent = W0 + WEEKS, W0 + WEEKS + 1
    put(1, c_year, "Weeks at 0" + NL + "(full year, W1-W53)", bold=True, fill=_fill(C_TOTAL))
    put(1, c_recent, "Weeks at 0" + NL + f"(last 4: {span})", bold=True, fill=_fill(C_TOTAL))
    ws.column_dimensions[get_column_letter(c_year)].width = 13
    ws.column_dimensions[get_column_letter(c_recent)].width = 13

    r = 2
    for row in rows:
        put(r, 1, row.get("code", ""), align=left, fill=_fill(C_SKU))
        status = row.get("status") or ""
        put(r, 2, status, align=left, fill=_fill(C_STATUS) if status else None)
        stock = row.get("stock") or []
        shown = []
        for w in range(WEEKS):
            v = int(round(_num(stock[w] if w < len(stock) else 0)))
            shown.append(v)
            put(r, W0 + w, v, fmt=FMT_QTY,
                # a zero week is the thing being counted, so make it visible in the grid
                fill=_fill("FFFDE9E7") if v == 0 else (_fill(C_INPUT) if (cur and w + 1 >= cur) else None),
                colour="FFB23B2C" if v == 0 else None)
        put(r, c_year, sum(1 for v in shown if v == 0), bold=True, fmt=FMT_QTY_T, fill=_fill(C_TOTAL))
        put(r, c_recent, sum(1 for v in shown[r4_lo:r4_hi] if v == 0), bold=True, fmt=FMT_QTY_T, fill=_fill(C_TOTAL))
        r += 1

    ws.freeze_panes = "C2"
    ws.row_dimensions[1].height = 34
    ws.auto_filter.ref = f"A1:{get_column_letter(c_recent)}{max(r - 1, 1)}"
    bio = io.BytesIO()
    wb.save(bio)
    bio.seek(0)
    return bio


def export_cartons(rows, year=None, pallet=None, stillage=None):
    """Carton data per product (Warehouse tab): SKU, carton sizes, and the storage type +
    maximum load quantity the plan uses to count warehouse spaces (spaces = stock ÷ max
    load qty). Each carton gets its own L / W / H / kg columns so they filter and sort.

    The two "from cartons" columns re-work the storage type and load qty from the carton
    sizes against today's pallet / stillage dimensions (shown in the header), and "Check"
    flags any product whose saved figure no longer matches — e.g. an imported or hand-set
    quantity, or dimensions changed since the cartons were entered.
    `rows` = [{code, name, supplier, status, category, pack, cartons: [{l, w, h, kg}], cbm,
    cbmSrc, kgItem, loadBasis, storage, maxQty, maxQtySrc, calcType, calcQty}]."""
    NL = chr(10)
    wb = Workbook()
    ws = wb.active
    ws.title = "Carton Data"
    hdr, sub = _fill(C_REF_HDR), _fill(C_SUBHDR)
    center = Alignment(horizontal="center", vertical="center", wrap_text=True)
    left = Alignment(horizontal="left", vertical="center")

    def put(r, c, val, bold=False, fill=None, align=center, fmt=None, colour=None):
        cell = ws.cell(row=r, column=c, value=val)
        cell.font = Font(name=FONT, size=9, bold=bold, color=colour)
        cell.alignment = align
        cell.border = BORDER
        if fill:
            cell.fill = fill
        if fmt:
            cell.number_format = fmt
        return cell

    def dims(d, label):
        d = d or {}
        try:
            return (f"{label} {_num(d.get('l')):g} × {_num(d.get('w')):g} cm, {_num(d.get('h')):g} cm high, "
                    f"max {_num(d.get('maxKg')):g} kg")
        except (TypeError, ValueError):
            return ""

    ws.cell(row=1, column=1, value=f"{year or ''} carton data, storage type and maximum load quantity".strip()).font = \
        Font(name=FONT, size=13, bold=True)
    ws.cell(row=2, column=1, value=(
        "Max load qty = units per pallet / stillage space the plan uses for warehouse spacing (spaces = stock ÷ max load qty). "
        "'From cartons' columns are re-worked from the carton sizes against today's " + dims(pallet, "pallet") + "; "
        + dims(stillage, "stillage") + ".")).font = Font(name=FONT, size=9, italic=True, color="FF808080")

    n_cart = max([len(r.get("cartons") or []) for r in rows] + [1])
    lead = [("SKU", 20, left), ("Product", 34, left), ("Supplier", 26, left), ("Status", 9, center), ("Category", 18, left),
            ("Pack size" + NL + "(items)", 8, center), ("Cartons" + NL + "per pack", 8, center)]
    carton_cols = []
    for i in range(n_cart):
        for lab in ("L (cm)", "W (cm)", "H (cm)", "kg"):
            carton_cols.append((f"Carton {i + 1}" + NL + lab, 8, center))
    tail = [("Item CBM" + NL + "(m³)", 9, center), ("CBM" + NL + "source", 10, center), ("Item weight" + NL + "(kg)", 9, center),
            ("Load basis", 12, center), ("Storage" + NL + "type", 10, center), ("Max load" + NL + "qty", 9, center),
            ("Max qty" + NL + "source", 11, center), ("Storage type" + NL + "from cartons", 13, center),
            ("Max qty" + NL + "from cartons", 10, center), ("Check", 22, left)]
    cols = lead + carton_cols + tail
    HR = 4
    for c, (lab, width, _) in enumerate(cols, start=1):
        is_carton = len(lead) < c <= len(lead) + len(carton_cols)
        is_plan = c in (len(lead) + len(carton_cols) + 5, len(lead) + len(carton_cols) + 6)
        put(HR, c, lab, bold=True, fill=_fill(C_INPUT_HDR) if is_plan else (sub if is_carton else hdr))
        ws.column_dimensions[get_column_letter(c)].width = width

    def check(r):
        if not (r.get("cartons") or []):
            return "No carton data"
        msgs = []
        st, ct = r.get("storage") or "", r.get("calcType") or ""
        mq, cq = r.get("maxQty"), r.get("calcQty")
        if ct.startswith("Too big"):
            return "Too big for a stillage — max qty must be set by hand"
        if ct and st and ct != st and not (ct == "Pallet" and st == "Racking"):
            msgs.append(f"type: plan {st}, cartons {ct}")
        if mq and cq and abs(mq - cq) >= 0.5:
            msgs.append(f"qty: plan {mq:g}, cartons {cq:g}")
        elif not mq and cq:
            msgs.append("no max qty saved")
        return "; ".join(msgs) or "OK"

    rows = sorted(rows, key=lambda r: ((r.get("supplier") or "").lower(), r.get("code") or ""))
    r = HR + 1
    for row in rows:
        cartons = row.get("cartons") or []
        vals = [row.get("code", ""), row.get("name", ""), row.get("supplier", ""), row.get("status", ""),
                row.get("category", ""), row.get("pack") or 1, len(cartons) or None]
        for i in range(n_cart):
            c = cartons[i] if i < len(cartons) else {}
            vals += [c.get("l"), c.get("w"), c.get("h"), c.get("kg")]
        verdict = check(row)
        vals += [row.get("cbm"), {"calc": "from cartons", "manual": "manual", "import": "import"}.get(row.get("cbmSrc"), ""),
                 row.get("kgItem"), row.get("loadBasis") or "", row.get("storage") or "", row.get("maxQty"),
                 row.get("maxQtySrc") or "", row.get("calcType") or "", row.get("calcQty"), verdict]
        for c, v in enumerate(vals, start=1):
            _, _, al = cols[c - 1]
            label = cols[c - 1][0]
            fmt = (FMT_CBM if label.startswith("Item CBM") else
                   "0.0##" if (label.endswith("kg") or label.startswith("Item weight")) else
                   "0.#" if "(cm)" in label else (FMT_QTY_T if isinstance(v, (int, float)) else None))
            flag = c == len(cols) and verdict not in ("OK", "No carton data")
            put(r, c, v, align=al, fmt=fmt, fill=_fill(C_SKU) if c == 1 else (_fill("FFFDE9E7") if flag else None),
                colour="FFB23B2C" if flag else ("FF808080" if c == len(cols) and verdict == "No carton data" else None),
                bold=c in (len(lead) + len(carton_cols) + 5, len(lead) + len(carton_cols) + 6))
        r += 1

    ws.freeze_panes = ws.cell(row=HR + 1, column=2)
    ws.row_dimensions[HR].height = 30
    ws.auto_filter.ref = f"A{HR}:{get_column_letter(len(cols))}{max(r - 1, HR)}"
    bio = io.BytesIO()
    wb.save(bio)
    bio.seek(0)
    return bio


def export_search(payload):
    """Flat workbook of the products behind the current sidebar search — one row per
    product with supplier, category and the figures a promo/marketing plan needs
    (stock on hand and its retail value, weeks cover, remaining forecast, YTD vs plan,
    price and margin). `payload` is the client's already-computed rows, so the file
    matches the screen exactly. Sheet is autofiltered with a totals row on top."""
    GBP = '£#,##0.00'
    cols = [
        ("Product", 18, "code", None), ("Description", 40, "name", None),
        ("Supplier", 26, "supplier", None), ("Category", 20, "category", None),
        ("Season", 14, "season", None), ("Status", 9, "status", None),
        ("NPD", 6, "npd", None), ("Tags", 34, "tags", None),
        ("Stock Now", 10, "stock", FMT_QTY_T), ("Stock Value (RRP)", 14, "stockValue", GBP),
        ("Stock at Cost", 12, "stockCost", GBP),
        ("Weeks Cover", 11, "cover", "#,##0.0"), ("Out of Stock Wk", 12, "outWeek", "#,##0"),
        ("Forecast Left", 12, "fcRest", FMT_QTY_T), ("Forecast Year", 12, "fcYear", FMT_QTY_T),
        ("Sold YTD", 12, "soldValue", GBP), ("YTD vs Plan %", 12, "ytdPct", "+0.0;-0.0;0.0"),
        ("Committed Left", 12, "committed", FMT_QTY_T), ("Proposed", 10, "proposed", FMT_QTY_T),
        ("Selling Price", 11, "asp", GBP), ("Landed Cost", 11, "landed", GBP),
        ("FOB", 10, "fob", GBP), ("Margin %", 9, "margin", "0.0"),
        ("CBM", 8, "cbm", FMT_CBM), ("Units/Pallet", 11, "fpq", "#,##0"),
        ("Pallet Type", 11, "palletType", None),
    ]
    rows = payload.get("rows") or []
    wb = Workbook()
    ws = wb.active
    ws.title = "Products"
    left = Alignment(horizontal="left", vertical="center")
    center = Alignment(horizontal="center", vertical="center", wrap_text=True)

    what = payload.get("label") or payload.get("term") or "search"
    kind = "tagged" if payload.get("isTag") else "matching"
    ws.cell(row=1, column=1, value=f"{payload.get('year', '')} products {kind} “{what}”").font = \
        Font(name=FONT, size=13, bold=True)
    bits = [f"{len(rows)} product{'' if len(rows) == 1 else 's'}",
            f"as at week {payload.get('week', '')}",
            f"generated {payload.get('generated', '')}"]
    if payload.get("statusFilter"):
        bits.insert(1, payload["statusFilter"])
    ws.cell(row=2, column=1, value=" · ".join(bits) + (
        " · stock figures are the current week's; forecast/committed are what remains from"
        " this week on · sorted by stock value, highest first")
    ).font = Font(name=FONT, size=9, italic=True, color="FF808080")

    # Totals sit ABOVE the header, not below the data — anything inside the autofilter
    # range would be treated as a data row and get sorted/hidden with it.
    tr, hr = 4, 5
    SUMMED = {"stock", "stockValue", "stockCost", "fcRest", "fcYear", "soldValue", "committed", "proposed"}
    for c, (_l, _w, k, fmt) in enumerate(cols, start=1):
        v = "TOTAL" if k == "code" else (sum(r.get(k) or 0 for r in rows) if k in SUMMED else None)
        cell = ws.cell(row=tr, column=c, value=v)
        cell.font = Font(name=FONT, size=9, bold=True)
        cell.fill = _fill(C_REF_HDR)
        cell.border = BORDER
        cell.alignment = left if isinstance(v, str) else center
        if fmt and isinstance(v, (int, float)):
            cell.number_format = fmt

    for c, (label, width, _k, _f) in enumerate(cols, start=1):
        cell = ws.cell(row=hr, column=c, value=label)
        cell.font = Font(name=FONT, size=9, bold=True)
        cell.fill = _fill(C_SUBHDR)
        cell.border = BORDER
        cell.alignment = center
        ws.column_dimensions[get_column_letter(c)].width = width
    ws.row_dimensions[hr].height = 26

    r = hr + 1
    for row in rows:
        for c, (_l, _w, k, fmt) in enumerate(cols, start=1):
            v = row.get(k)
            if v == "":
                v = None
            cell = ws.cell(row=r, column=c, value=v)
            cell.font = Font(name=FONT, size=9)
            cell.alignment = left if isinstance(v, str) else center
            cell.border = BORDER
            if fmt and isinstance(v, (int, float)):
                cell.number_format = fmt
            # the two figures a buyer scans for: red when selling behind plan, and a
            # bold NPD flag
            if k == "ytdPct" and isinstance(v, (int, float)):
                cell.font = Font(name=FONT, size=9, bold=abs(v) >= 15,
                                 color="FFB23B2C" if v <= -15 else "FF1A7E34" if v >= 15 else "FF000000")
            elif k == "npd" and v:
                cell.font = Font(name=FONT, size=9, bold=True, color="FF5B3FA8")
        r += 1

    ws.freeze_panes = ws.cell(row=hr + 1, column=3)   # keep code + description in view
    ws.auto_filter.ref = f"A{hr}:{get_column_letter(len(cols))}{max(r - 1, hr)}"

    bio = io.BytesIO()
    wb.save(bio)
    bio.seek(0)
    return bio


def export_arrivals(payload):
    """"Upcoming Containers" workbook shared from the Arrivals page. One row per
    outstanding product line, flat and autofiltered so the team can sort/pivot:
    sheet 1 = booked Qlik containers by arrival date, sheet 2 = outstanding POs
    awaiting a booking. `payload` is the client's already-joined view (its
    buildArrivalEvents(), filtered as shown on screen), so the export always
    matches the page exactly."""
    wb = Workbook()
    center = Alignment(horizontal="center", vertical="center")
    left = Alignment(horizontal="left", vertical="center")

    def _date(iso):
        try:
            y, m, d = (int(x) for x in str(iso)[:10].split("-"))
            return date(y, m, d)
        except (ValueError, AttributeError, TypeError):
            return None

    C_WEEK_BAND = "FFE9F0F9"   # soft blue – shades every other calendar week's rows
    week_rule = Side(style="medium", color="FFA9BFDB")   # stronger rule where a new week starts

    def _week_key(row):   # default banding: Mon–Sun calendar week of the row's date
        dv = row.get("date")
        return dv.isocalendar()[:2] if isinstance(dv, date) else None

    def sheet(ws, title_txt, cols, rows, note, months=None, months_title="Monthly totals", band_key=None):
        band_key = band_key or _week_key
        ws.cell(row=1, column=1, value=title_txt).font = Font(name=FONT, size=13, bold=True)
        ws.cell(row=2, column=1, value=note).font = Font(name=FONT, size=9, italic=True, color="FF808080")
        hr = 4  # header row
        if months:
            # prominent per-month totals — one row per month actually present in the
            # data, so the block tracks whatever window the file covers. Each entry is
            # (label, col4_text, col5_text) so booked ("N containers"/"units") and
            # awaiting ("N to book"/"units") can share the same layout.
            ws.cell(row=4, column=1, value=months_title).font = Font(name=FONT, size=10, bold=True)
            for i, (label, c4_text, c5_text) in enumerate(months):
                rr = 5 + i
                lc = ws.cell(row=rr, column=1, value=label)
                lc.font = Font(name=FONT, size=10, bold=True)
                lc.alignment = left
                for col in range(1, 4):   # fill every cell of the merge-to-be
                    ws.cell(row=rr, column=col).fill = _fill(C_REF_HDR)
                    ws.cell(row=rr, column=col).border = BORDER
                cc = ws.cell(row=rr, column=4, value=c4_text)
                cc.font = Font(name=FONT, size=10, bold=True)
                cc.border = BORDER
                uc = ws.cell(row=rr, column=5, value=c5_text)
                uc.font = Font(name=FONT, size=10)
                uc.alignment = left
                for col in range(5, 8):
                    ws.cell(row=rr, column=col).border = BORDER
                ws.merge_cells(start_row=rr, start_column=1, end_row=rr, end_column=3)
                ws.merge_cells(start_row=rr, start_column=5, end_row=rr, end_column=7)
            hr = 5 + len(months) + 1
        for c, (label, width, _) in enumerate(cols, start=1):
            cell = ws.cell(row=hr, column=c, value=label)
            cell.font = Font(name=FONT, size=9, bold=True)
            cell.fill = _fill(C_SUBHDR)
            cell.border = BORDER
            cell.alignment = center
            ws.column_dimensions[get_column_letter(c)].width = width
        r = hr + 1  # first data row
        prev_group = object()
        prev_week = object()
        band = False
        band_fill = _fill(C_WEEK_BAND)
        for row in rows:
            new_group = row.get("_group") != prev_group
            prev_group = row.get("_group")
            # band_key drives the alternating shading + strong separating rule: the
            # booked sheet bands by calendar week, the awaiting sheet by booking month
            bkey = band_key(row)
            new_week = bkey != prev_week
            if new_week:
                band = not band
                prev_week = bkey
            for c, (_, _, k) in enumerate(cols, start=1):
                v = row.get(k)
                cell = ws.cell(row=r, column=c, value=v)
                cell.font = Font(name=FONT, size=9)
                cell.alignment = left if isinstance(v, str) else center
                if isinstance(v, date):
                    cell.number_format = "dd-mm-yyyy"
                elif isinstance(v, (int, float)):
                    cell.number_format = ("#,##0.0" if k in ("cbm", "containers", "cover", "avg4", "avg12")
                                      else "#,##0")
                # payment / overdue status text colouring (matches the page's badges)
                if k == "status" and isinstance(v, str) and v:
                    up = v.upper()
                    if "NOT" in up:
                        cell.font = Font(name=FONT, size=9, bold=True, color="FFC55A11")  # orange – NOT PAID
                    elif "PAID" in up:
                        cell.font = Font(name=FONT, size=9, bold=True, color="FF1A7E34")  # green – PAID
                elif k == "overdue" and v == "OVERDUE":
                    cell.font = Font(name=FONT, size=9, bold=True, color="FFB23B2C")      # red – overdue PO
                if band:
                    cell.fill = band_fill
                if new_week:      # strong rule where a new arrival week begins
                    cell.border = Border(top=week_rule)
                elif new_group:   # thin rule per container/PO group within the week
                    cell.border = Border(top=thin)
            r += 1
        # Deliberately NOT frozen. The pane would have to start below the month-totals
        # block, so it locks 5 + one-row-per-month + 1 rows to the top — with legacy POs
        # spanning many months that is most of the screen, and everyone was unfreezing it
        # by hand. The autofilter below still gives sortable, filterable headers.
        ws.auto_filter.ref = f"A{hr}:{get_column_letter(len(cols))}{max(r - 1, hr)}"

    booked_cols = [
        ("Arrival", 9, "date"), ("Wk", 5, "week"), ("PO", 11, "po"),
        ("Supplier", 30, "supplier"), ("Loading Port", 13, "port"), ("Container", 14, "container"), ("Status", 12, "status"),
        ("ETD", 9, "etd"), ("ETA UK Port", 11, "etaPort"), ("Delivery to CB", 13, "deliveryCB"),
        ("Product", 18, "code"), ("Description", 36, "name"), ("Season", 16, "season"),
        ("Arrival Units", 12, "qty"), ("Current Stock", 12, "stock"),
        # recent selling rate + the cover the delivery buys, so a container can be judged
        # against how the line is actually shifting rather than against the plan
        ("Cover Wks (stock+arrival)", 14, "cover"),
        ("Avg Units/Wk (4wk)", 13, "avg4"), ("Avg Units/Wk (12wk)", 13, "avg12"),
    ]
    rows = []
    for ev in payload.get("booked") or []:
        for ln in ev.get("lines") or [{}]:
            rows.append({
                "_group": (ev.get("po") or "") + (ev.get("container") or ""),
                "date": _date(ev.get("date")), "week": ev.get("week"), "po": ev.get("po", ""),
                "supplier": ev.get("supplier", ""), "port": ev.get("port") or "", "container": ev.get("container", ""),
                "status": (ev.get("status") or "") + (" · SPLIT" if ev.get("split") else ""),
                "etd": _date(ev.get("etd")), "etaPort": _date(ev.get("etaPort")),
                "deliveryCB": _date(ev.get("deliveryCB")),
                "code": ln.get("code", ""), "name": ln.get("name", ""), "season": ln.get("season", ""),
                "qty": ln.get("qty"), "stock": ln.get("stock"),
                "cover": ln.get("cover"), "avg4": ln.get("avg4"), "avg12": ln.get("avg12"),
            })
    # monthly totals derived from the rows themselves, so the block always follows
    # the arrival dates actually present in the uploaded Qlik file (months with no
    # arrivals simply don't appear); containers deduped by container no (PO fallback)
    MONTH_NAMES = ["January", "February", "March", "April", "May", "June",
                   "July", "August", "September", "October", "November", "December"]
    mon = {}
    for row in rows:
        dv = row.get("date")
        if not isinstance(dv, date):
            continue
        g = mon.setdefault((dv.year, dv.month), {"cont": set(), "units": 0.0})
        g["cont"].add(row.get("container") or row.get("po"))
        g["units"] += row.get("qty") or 0
    month_totals = [(f"{MONTH_NAMES[m - 1]} {y}",
                     f"{len(g['cont'])} container{'s' if len(g['cont']) != 1 else ''}",
                     f"{int(round(g['units'])):,} arrival units")
                    for (y, m), g in sorted(mon.items())]
    note = (f"Generated {payload.get('generated', '')} · arrival units = ordered − delivered (WEBSA Open PO)"
            " · arrival = delivery-to-CB, else UK-port ETA (Qlik)"
            " · loading port from the supplier's record in the plan (origin where no port is set)"
            " · Cover Wks = (current stock + arrival units) / the 4-week average, i.e. how long"
            " the delivery lasts at the recent selling rate; blank when nothing sold in those 4"
            " weeks · averages are banked actual sales per week over the last 4 / 12 completed weeks")
    ws = wb.active
    ws.title = "Upcoming Containers"
    sheet(ws, "Upcoming container arrivals", booked_cols, rows, note, months=month_totals)

    await_cols = [
        ("WEBSA Due", 10, "date"), ("Est. Booking", 11, "bookDate"), ("PO", 11, "po"),
        ("Supplier", 28, "supplier"), ("Loading Port", 13, "port"), ("Overdue", 9, "overdue"),
        ("Product", 18, "code"), ("Description", 36, "name"), ("Season", 16, "season"),
        ("Arrival Units", 12, "qty"), ("Current Stock", 12, "stock"),
    ]
    arows = []
    for ev in payload.get("awaiting") or []:
        for ln in ev.get("lines") or [{}]:
            arows.append({
                "_group": ev.get("po", ""),
                "date": _date(ev.get("date")), "bookDate": _date(ev.get("bookDate")),
                "po": ev.get("po", ""), "supplier": ev.get("supplier", ""), "port": ev.get("port") or "",
                "overdue": "OVERDUE" if ev.get("overdue") else "",
                "code": ln.get("code", ""), "name": ln.get("name", ""), "season": ln.get("season", ""),
                "qty": ln.get("qty"), "stock": ln.get("stock"),
            })
    # "to book" totals per estimated-booking month (due − 64d): how many containers
    # must be booked each month, deduped by PO
    amon = {}
    for row in arows:
        dv = row.get("bookDate")
        key = (dv.year, dv.month) if isinstance(dv, date) else None
        g = amon.setdefault(key, {"pos": set(), "units": 0.0})
        g["pos"].add(row.get("po"))
        g["units"] += row.get("qty") or 0
    await_month_totals = [
        ("No est. booking date" if k is None else f"{MONTH_NAMES[k[1] - 1]} {k[0]}",
         f"{len(g['pos'])} to book", f"{int(round(g['units'])):,} units")
        for k, g in sorted(amon.items(), key=lambda kv: (kv[0] is None, kv[0] or (0, 0)))]

    def _await_band(row):   # band the awaiting sheet by estimated booking month
        dv = row.get("bookDate")
        return (dv.year, dv.month) if isinstance(dv, date) else None

    lead = payload.get("lead") or {}
    ls = int(lead.get("sailing", 50)); lg = int(lead.get("grace", 7)); li = int(lead.get("inland", 7))
    lead_note = (f"est. booking = WEBSA due − {ls + lg + li} days "
                 f"({ls} sailing + {lg} factory grace + {li} UK inland)")
    sheet(wb.create_sheet("Awaiting Booking"), "Outstanding POs awaiting a container booking", await_cols, arows,
          f"POs with outstanding balance but no dated container in the Qlik export · {lead_note}, grouped by booking month"
          f" · Current Stock = the latest Buying Report{(' ' + payload['buyingReport']) if payload.get('buyingReport') else ''}"
          " (0 where the product wasn't on it).",
          months=await_month_totals, months_title="Containers to book per month", band_key=_await_band)

    # ---- optional plan-side sheets (the "Include plan orders" toggle) ----
    # Committed stock with no PO raised + proposed rebuys, straight off the plan, so the
    # booking outlook can be seen before anything is officially raised. Containers are an
    # estimate from CBM — nothing here is booked, so there is no real container count.
    plan = payload.get("plan") or []
    if plan:
        plan_cols = [
            ("Arrival w/c", 11, "date"), ("Wk", 5, "week"), ("Est. Booking", 11, "bookDate"),
            ("Type", 20, "kind"), ("Supplier", 28, "supplier"), ("Loading Port", 13, "port"),
            ("Product", 18, "code"), ("Description", 36, "name"), ("Season", 16, "season"),
            ("Arrival Units", 12, "qty"), ("CBM", 9, "cbm"), ("Current Stock", 12, "stock"),
        ]
        prows = []
        for ev in plan:
            kind = "Proposed rebuy" if ev.get("kind") == "proposed" else "Committed - no PO"
            for ln in ev.get("lines") or [{}]:
                prows.append({
                    "_group": f"{ev.get('supplier','')}|{ev.get('week')}|{ev.get('kind')}",
                    "date": _date(ev.get("date")), "week": ev.get("week"),
                    "bookDate": _date(ev.get("bookDate")), "kind": kind,
                    "supplier": ev.get("supplier", ""), "port": ev.get("port") or "",
                    "code": ln.get("code", ""), "name": ln.get("name", ""), "season": ln.get("season", ""),
                    "qty": ln.get("qty"), "cbm": ln.get("cbm"), "stock": ln.get("stock"),
                })
        ccbm = float(payload.get("containerCbm") or 68) or 68
        pmon = {}
        for row in prows:
            dv = row.get("bookDate")
            key = (dv.year, dv.month) if isinstance(dv, date) else None
            g = pmon.setdefault(key, {"cbm": 0.0, "units": 0.0})
            g["cbm"] += row.get("cbm") or 0
            g["units"] += row.get("qty") or 0
        plan_month_totals = [
            ("No est. booking date" if k is None else f"{MONTH_NAMES[k[1] - 1]} {k[0]}",
             f"~{g['cbm'] / ccbm:.1f} containers", f"{int(round(g['units'])):,} units ({g['cbm']:,.1f} cbm)")
            for k, g in sorted(pmon.items(), key=lambda kv: (kv[0] is None, kv[0] or (0, 0)))]

        def _plan_band(row):   # band by estimated booking month, like the awaiting sheet
            dv = row.get("bookDate")
            return (dv.year, dv.month) if isinstance(dv, date) else None

        sheet(wb.create_sheet("Plan Orders (No PO)"),
              f"{payload.get('year', '')} plan orders with no PO raised".strip(),
              plan_cols, prows,
              "Committed order units in a week with no matching PO/container, plus all proposed rebuys, "
              f"from the current week on · est. booking = arrival week − {ls + lg + li} days · "
              f"containers estimated at {ccbm:g} cbm each — nothing here is booked.",
              months=plan_month_totals, months_title="Plan orders to book per month", band_key=_plan_band)

        # ---- Full Outlook: one row per month, booked arrivals alongside everything
        # still to be booked (real POs + plan orders), so the whole forward view reads
        # off a single table.
        ws = wb.create_sheet("Full Outlook", 0)
        ws.cell(row=1, column=1, value="Full container outlook by month").font = Font(name=FONT, size=13, bold=True)
        ws.cell(row=2, column=1, value=(
            f"Generated {payload.get('generated', '')} · booked = dated Qlik containers, by arrival month · "
            "to book = outstanding POs and plan orders, by ESTIMATED BOOKING month (arrival − lead) · "
            f"plan containers estimated from CBM at {ccbm:g} cbm each")
        ).font = Font(name=FONT, size=9, italic=True, color="FF808080")
        oc = [("Month", 18), ("Booked containers arriving", 15), ("Booked units", 13),
              ("POs to book", 11), ("PO units", 12),
              ("Plan orders to book (est. containers)", 16), ("Plan units", 12),
              ("Total units to book", 15)]
        hr = 4
        for c, (label, width) in enumerate(oc, start=1):
            cell = ws.cell(row=hr, column=c, value=label)
            cell.font = Font(name=FONT, size=9, bold=True)
            cell.fill = _fill(C_SUBHDR)
            cell.border = BORDER
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            ws.column_dimensions[get_column_letter(c)].width = width
        ws.row_dimensions[hr].height = 30

        def _mkey(label):   # "January 2027" -> (2027, 1); the "no date" buckets sort last
            try:
                nm, yr = str(label).rsplit(" ", 1)
                return (int(yr), MONTH_NAMES.index(nm) + 1)
            except (ValueError, IndexError):
                return None

        cols_by_month = {}
        for label, cont, units in month_totals:          # booked arrivals
            cols_by_month.setdefault(_mkey(label), {})["booked"] = (cont, units)
        for label, pos, units in await_month_totals:     # POs awaiting a booking
            cols_by_month.setdefault(_mkey(label), {})["po"] = (pos, units)
        for label, cont, units in plan_month_totals:     # plan orders
            cols_by_month.setdefault(_mkey(label), {})["plan"] = (cont, units)

        def _n(txt):        # first number out of "12 containers" / "3,450 units (12.3 cbm)"
            m = re.match(r"~?([\d,]+(?:\.\d+)?)", str(txt or ""))
            return float(m.group(1).replace(",", "")) if m else 0.0

        r = hr + 1
        tot = [0.0] * 6
        for k in sorted(cols_by_month, key=lambda x: (x is None, x or (0, 0))):
            g = cols_by_month[k]
            label = "No date" if k is None else f"{MONTH_NAMES[k[1] - 1]} {k[0]}"
            vals = [_n(g.get("booked", ("", ""))[0]), _n(g.get("booked", ("", ""))[1]),
                    _n(g.get("po", ("", ""))[0]), _n(g.get("po", ("", ""))[1]),
                    _n(g.get("plan", ("", ""))[0]), _n(g.get("plan", ("", ""))[1])]
            tot = [a + b for a, b in zip(tot, vals)]
            for c, v in enumerate([label] + vals + [vals[3] + vals[5]], start=1):
                cell = ws.cell(row=r, column=c, value=v)
                cell.font = Font(name=FONT, size=10)
                cell.border = BORDER
                if isinstance(v, float):
                    cell.number_format = "#,##0.0" if c == 6 else "#,##0"
            r += 1
        for c, v in enumerate(["Total"] + tot + [tot[3] + tot[5]], start=1):
            cell = ws.cell(row=r, column=c, value=v)
            cell.font = Font(name=FONT, size=10, bold=True)
            cell.fill = _fill(C_REF_HDR)
            cell.border = BORDER
            if isinstance(v, float):
                cell.number_format = "#,##0.0" if c == 6 else "#,##0"
        # left unfrozen too, to match the other sheets in this workbook

    # ---- Bookings by Port: per month, how many containers there are and from which
    # loading ports. One block per kind, all counted exactly as their own tabs count
    # them, so every month's total here equals that tab's month total.
    def _mkey_of(dv):
        return (dv.year, dv.month) if isinstance(dv, date) else None

    NO_PORT = "No port set"

    def _distinct(rows_in, month_of, id_of):
        """(month -> port -> distinct ids, month -> distinct ids overall). The month total is
        counted on its own: a container shared by two suppliers' ports appears under both
        ports but is still one container."""
        out, tot = {}, {}
        for row in rows_in:
            m = month_of(row)
            out.setdefault(m, {}).setdefault(row.get("port") or NO_PORT, set()).add(id_of(row))
            tot.setdefault(m, set()).add(id_of(row))
        return ({m: {p: len(s) for p, s in ports.items()} for m, ports in out.items()},
                {m: len(s) for m, s in tot.items()})

    blocks = [(
        "Container bookings required",
        "Outstanding POs awaiting a container booking (one booking per PO), by ESTIMATED BOOKING month - "
        "the same counts as the Awaiting Booking tab's monthly totals.",
        *_distinct(arows, lambda r: _mkey_of(r.get("bookDate")), lambda r: r.get("po")), False)]
    if plan:
        pc = {}
        for row in prows:
            m = pc.setdefault(_mkey_of(row.get("bookDate")), {})
            p = row.get("port") or NO_PORT
            m[p] = m.get(p, 0.0) + (row.get("cbm") or 0) / ccbm
        blocks.append((
            "Plan orders to book (estimated containers)",
            f"Committed-without-PO and proposed plan orders, by estimated booking month - containers estimated "
            f"from CBM at {ccbm:g} cbm each, so these are part-containers until consolidated.", pc,
            {m: sum(v.values()) for m, v in pc.items()}, True))
    blocks.append((
        "Booked containers arriving",
        "Dated Qlik containers by ARRIVAL month (for reference - these are already booked).",
        *_distinct(rows, lambda r: _mkey_of(r.get("date")), lambda r: r.get("container") or r.get("po")), False))

    ws = wb.create_sheet("Bookings by Port", 1 if plan else 0)
    ws.cell(row=1, column=1, value="Container bookings by month and loading port").font = Font(name=FONT, size=13, bold=True)
    ws.cell(row=2, column=1, value=(
        f"Generated {payload.get('generated', '')} · loading port from the supplier's record in the plan "
        f"(origin where no port is set) · '{NO_PORT}' = supplier has neither in the plan")
    ).font = Font(name=FONT, size=9, italic=True, color="FF808080")
    ws.column_dimensions["A"].width = 22
    ws.column_dimensions["B"].width = 10
    hdr_align = Alignment(horizontal="center", vertical="center", wrap_text=True)
    r = 4
    for title_txt, note, data, totals, decimal in blocks:
        fmt = "#,##0.0" if decimal else "#,##0"
        port_tot = {}
        for ports in data.values():
            for p, v in ports.items():
                port_tot[p] = port_tot.get(p, 0) + v
        # busiest ports first; the no-port bucket always last
        port_cols = sorted((p for p in port_tot if p != NO_PORT), key=lambda p: (-port_tot[p], p.lower()))
        if NO_PORT in port_tot:
            port_cols.append(NO_PORT)
        ws.cell(row=r, column=1, value=title_txt).font = Font(name=FONT, size=11, bold=True)
        ws.cell(row=r + 1, column=1, value=note).font = Font(name=FONT, size=9, italic=True, color="FF808080")
        r += 2
        if not data:
            ws.cell(row=r, column=1, value="None.").font = Font(name=FONT, size=9)
            r += 2
            continue
        for c, label in enumerate(["Month", "Total"] + port_cols, start=1):
            cell = ws.cell(row=r, column=c, value=label)
            cell.font = Font(name=FONT, size=9, bold=True)
            cell.fill = _fill(C_SUBHDR)
            cell.border = BORDER
            cell.alignment = hdr_align
            if c > 2:
                ws.column_dimensions[get_column_letter(c)].width = max(
                    ws.column_dimensions[get_column_letter(c)].width or 0, 12)
        ws.row_dimensions[r].height = 28
        r += 1
        grand = 0
        for k in sorted(data, key=lambda x: (x is None, x or (0, 0))):
            ports = data[k]
            total = totals[k]
            grand += total
            vals = [("No est. date" if k is None else f"{MONTH_NAMES[k[1] - 1]} {k[0]}"), total] + \
                   [ports.get(p) or None for p in port_cols]       # blank, not 0, so the ports used stand out
            for c, v in enumerate(vals, start=1):
                cell = ws.cell(row=r, column=c, value=v)
                cell.font = Font(name=FONT, size=10, bold=(c <= 2))
                cell.border = BORDER
                cell.alignment = Alignment(horizontal="left" if c == 1 else "center", vertical="center")
                if c == 2:
                    cell.fill = _fill(C_REF_HDR)
                if isinstance(v, (int, float)):
                    cell.number_format = fmt
            r += 1
        for c, v in enumerate(["Total", grand] + [port_tot[p] for p in port_cols], start=1):
            cell = ws.cell(row=r, column=c, value=v)
            cell.font = Font(name=FONT, size=10, bold=True)
            cell.fill = _fill(C_REF_HDR)
            cell.border = BORDER
            cell.alignment = Alignment(horizontal="left" if c == 1 else "center", vertical="center")
            if isinstance(v, (int, float)):
                cell.number_format = fmt
        r += 3

    bio = io.BytesIO()
    wb.save(bio)
    bio.seek(0)
    return bio


# ---------------------------------------------------------------------------
def parse_supplier_form(path_or_bytes):
    """Read a scheduling form's New Order columns, mapping each column to its
    arrival week. Returns {"orders": {sku_code: {week: qty}}, "weeks": [week, ...]}."""
    wb = load_workbook(path_or_bytes, data_only=True)
    ws = wb["Scheduling"] if "Scheduling" in wb.sheetnames else wb.worksheets[0]

    # locate header row (col A == 'SKU') and the sub-header row (has 'New Order')
    hdr_row = None
    for r in range(1, 12):
        if str(ws.cell(row=r, column=1).value).strip().lower() == "sku":
            hdr_row = r
            break
    if hdr_row is None:
        hdr_row = 1
    sub_row = None
    for r in range(hdr_row, hdr_row + 8):
        for c in range(1, ws.max_column + 1):
            if str(ws.cell(row=r, column=c).value).strip().lower() == "new order":
                sub_row = r
                break
        if sub_row:
            break
    if sub_row is None:
        raise ValueError("Could not find a 'New Order' header row – is this a scheduling form?")

    # map columns -> week using any 'Week N' text in the header rows (incl. merged spans)
    col_week = {}
    wk_re = re.compile(r"week\s*#?\s*(\d+)", re.I)
    spans = list(ws.merged_cells.ranges)
    for r in range(1, sub_row):
        for c in range(1, ws.max_column + 1):
            v = ws.cell(row=r, column=c).value
            if not isinstance(v, str):
                continue
            m = wk_re.search(v)
            if not m:
                continue
            wk = int(m.group(1))
            # find the merged span this cell belongs to (else just this column)
            lo, hi = c, c
            for sp in spans:
                if sp.min_row <= r <= sp.max_row and sp.min_col <= c <= sp.max_col:
                    lo, hi = sp.min_col, sp.max_col
                    break
            for cc in range(lo, hi + 1):
                col_week[cc] = wk

    # New Order columns
    no_cols = [c for c in range(1, ws.max_column + 1)
               if str(ws.cell(row=sub_row, column=c).value).strip().lower() == "new order"]

    updates = {}
    weeks_seen = set()
    r = sub_row + 1
    while r <= ws.max_row:
        code = ws.cell(row=r, column=1).value
        if isinstance(code, str):
            cl = code.strip()
            if cl.lower() in ("totals", "total", ""):
                break
            if cl:
                row_upd = {}
                for c in no_cols:
                    wk = col_week.get(c)
                    if not wk:
                        continue
                    val = ws.cell(row=r, column=c).value
                    qty = int(round(val)) if isinstance(val, (int, float)) else 0
                    row_upd[wk] = row_upd.get(wk, 0) + qty
                    weeks_seen.add(wk)
                if row_upd:
                    updates[cl] = row_upd
        r += 1
    return {"orders": updates, "weeks": sorted(weeks_seen)}


def export_marketing(years, open_year=None):
    """Marketing-plan workbook: the whole plan, flat, for importing into another Excel plan.

    `years` = [{year, week1, currentWeek, dataWeeks, basis, lyFc:[53 bool], products:[{code,
    name, supplier, category, season, status, npd, buyer, asp, fob, landed, pack, cbm,
    stockNow, onOrder, nPo, next:{date, week, basis, po, qty}|None, coverNow, fc, act, ly,
    sold, value, com, prop, stock, stockCom, cover}]}] — computed client-side exactly as the
    Plan shows each year.

    Sheets: Info (what's in it and what each column means), Products (one row per product per
    year) and Weekly (one row per product per week — long format, so it filters, pivots and
    looks up cleanly). Written in write-only mode with plain cells to keep the file small.
    """
    from openpyxl.cell import WriteOnlyCell

    wb = Workbook(write_only=True)
    hdr_fill, hdr_font = _fill(C_REF_HDR), Font(name=FONT, size=10, bold=True)
    wrap = Alignment(vertical="top", wrap_text=True)

    def parse_d(s):
        try:
            y, m, d = (int(x) for x in str(s)[:10].split("-"))
            return date(y, m, d)
        except (ValueError, AttributeError, TypeError):
            return None

    def header(ws, cols):
        row = []
        for c in cols:
            cell = WriteOnlyCell(ws, value=c)
            cell.fill, cell.font = hdr_fill, hdr_font
            cell.alignment = Alignment(vertical="center", wrap_text=True)
            row.append(cell)
        ws.append(row)

    def widths(ws, ws_widths):
        for i, w in enumerate(ws_widths, 1):
            ws.column_dimensions[get_column_letter(i)].width = w

    def dcell(ws, d):
        if d is None:
            return None
        c = WriteOnlyCell(ws, value=d)
        c.number_format = "dd/mm/yyyy"
        return c

    yrs = [str(y.get("year")) for y in years]
    span = (yrs[0] + (("–" + yrs[-1]) if len(yrs) > 1 else "")) if yrs else ""
    n_prod = sum(len(y.get("products") or []) for y in years)

    # ---------------- Info ----------------
    info = wb.create_sheet("Info")
    widths(info, [28, 110])
    t = WriteOnlyCell(info, value=f"Tradeplan export for marketing — {span}")
    t.font = Font(name=FONT, size=14, bold=True)
    info.append([t])
    info.append(["Exported", date.today().strftime("%d/%m/%Y")])
    for y in years:
        dw = int(y.get("dataWeeks") or 0)
        traded = f"weeks 1–{dw} are actual sales, W{dw + 1}–W{WEEKS} the plan" if dw else "no weeks traded yet — all plan"
        info.append([f"{y.get('year')} basis",
                     f"{y.get('basis')} · {traded} · {len(y.get('products') or [])} products"])
    info.append([])

    def sec(title, rows):
        c = WriteOnlyCell(info, value=title)
        c.font = Font(name=FONT, size=11, bold=True)
        info.append([c])
        for k, v in rows:
            a, b = WriteOnlyCell(info, value=k), WriteOnlyCell(info, value=v)
            a.font = Font(name=FONT, bold=True)
            a.alignment, b.alignment = wrap, wrap
            info.append([a, b])
        info.append([])

    sec("Products sheet — one row per product per plan year", [
        ("Year / Code / Name", "Plan year and product. A product can appear in several years; join to Weekly on Year + Code."),
        ("Supplier / Category / Season", "As held in the Tradeplan."),
        ("Status", "Catalogue status (Live, Not Live, Discontinued …)."),
        ("NPD", "Yes = New Product Development in that plan year."),
        ("ASP £", "Average selling price used for Sales £."),
        ("FOB £ / Landed £", "Unit cost price (FOB) and landed cost. Internal costs — delete these two columns before sharing outside the business if needed."),
        ("Pack size / CBM", "Units per pack and cubic metres per unit."),
        ("Stock now", "Free stock at the latest Buying Report."),
        ("On order / POs", "Units on purchase (Buying Report) and the number of outstanding purchase orders landing in that plan year from now on."),
        ("Next arrival", "Date of the next purchase-order arrival. Booked = on a booked container (delivery date / port ETA); PO due = not booked yet, so the PO due date."),
        ("Cover now (wks)", "Weeks cover in the current week (closing stock ÷ average of the next 4 weeks' forecast)."),
        ("Year totals", "Sales units / £ for the year (actual so far + forecast for the rest, capped at stock), forecast units, LY units, and closing stock at W53."),
    ])
    sec("Weekly sheet — one row per product per week", [
        ("Year / Week / w/c", "Plan year, week number (1–53) and the week-commencing date (Monday)."),
        ("Phase", "Actual = a traded week (real sales); Forecast = a future week."),
        ("Forecast units", "The plan's forecast demand for the week — or the Budget units where the budget switch was on (see basis above)."),
        ("Actual units", "Real sales in traded weeks; blank for future weeks."),
        ("LY units", "Same week last year. 'LY is forecast' = Yes where last year's week hadn't traded yet, so it is last year's forecast."),
        ("Sales units / Sales £", "What is expected to sell: actuals for traded weeks, then the forecast capped at the stock available. Sales £ = Sales units × ASP."),
        ("Arrivals committed", "Stock committed to arrive that week (orders / POs)."),
        ("Rebuy proposed", "Suggested rebuy not yet ordered (the Plan's proposed layer)."),
        ("Closing stock", "Projected stock at the end of the week including proposed rebuys — as the Plan shows it."),
        ("Closing stock (committed)", "The same, counting committed orders only — the cautious view."),
        ("Weeks cover", "Closing stock ÷ average of the next 4 weeks' forecast (with proposed rebuys)."),
    ])

    # ---------------- Products ----------------
    pcols = ["Year", "Code", "Name", "Supplier", "Category", "Season", "Status", "NPD", "Buyer",
             "ASP £", "FOB £", "Landed £", "Pack size", "CBM", "Stock now", "On order", "POs",
             "Next arrival", "Next arrival basis", "Next arrival week", "Next arrival PO", "Next arrival qty",
             "Cover now (wks)", "Year sales units", "Year sales £", "Year forecast units", "LY units",
             "Closing stock W53"]
    ps = wb.create_sheet("Products")
    widths(ps, [6, 22, 40, 22, 20, 10, 11, 5, 8, 8, 8, 8, 6, 8, 9, 9, 5, 11, 11, 8, 12, 9, 9, 10, 11, 10, 9, 10])
    ps.freeze_panes = "C2"
    ps.auto_filter.ref = f"A1:{get_column_letter(len(pcols))}{1 + n_prod}"
    header(ps, pcols)
    for y in years:
        yr = int(y.get("year"))
        for p in y.get("products") or []:
            nx = p.get("next") or {}
            ps.append([yr, p.get("code"), p.get("name"), p.get("supplier"), p.get("category"), p.get("season"),
                       p.get("status"), "Yes" if p.get("npd") else "", p.get("buyer"),
                       p.get("asp"), p.get("fob"), p.get("landed"), p.get("pack"), p.get("cbm"),
                       p.get("stockNow"), p.get("onOrder"), p.get("nPo") or None,
                       dcell(ps, parse_d(nx.get("date"))), nx.get("basis"), nx.get("week"), nx.get("po"), nx.get("qty"),
                       p.get("coverNow"), sum(p.get("sold") or []), round(sum(p.get("value") or []), 2),
                       sum(p.get("fc") or []), sum(p.get("ly") or []), (p.get("stock") or [None])[-1]])

    # ---------------- Weekly ----------------
    wcols = ["Year", "Week", "w/c", "Code", "Supplier", "Category", "Phase", "Forecast units", "Actual units",
             "LY units", "LY is forecast", "Sales units", "Sales £", "Arrivals committed", "Rebuy proposed",
             "Closing stock", "Closing stock (committed)", "Weeks cover"]
    wk = wb.create_sheet("Weekly")
    widths(wk, [6, 6, 11, 22, 22, 20, 9, 9, 9, 9, 8, 9, 10, 10, 9, 10, 11, 8])
    wk.freeze_panes = "E2"
    wk.auto_filter.ref = f"A1:{get_column_letter(len(wcols))}{1 + n_prod * WEEKS}"
    header(wk, wcols)

    def at(p, k, w):
        a = p.get(k) or []
        return a[w] if w < len(a) else None

    for y in years:
        yr, w1 = int(y.get("year")), parse_d(y.get("week1"))
        dw = int(y.get("dataWeeks") or 0)
        lyfc = y.get("lyFc") or [False] * WEEKS
        dates = [w1 + timedelta(days=7 * w) if w1 else None for w in range(WEEKS)]
        for p in y.get("products") or []:
            code, sup, cat = p.get("code"), p.get("supplier"), p.get("category")
            for w in range(WEEKS):
                wk.append([yr, w + 1, dcell(wk, dates[w]), code, sup, cat,
                           "Actual" if w < dw else "Forecast", at(p, "fc", w), at(p, "act", w), at(p, "ly", w),
                           "Yes" if w < len(lyfc) and lyfc[w] else "", at(p, "sold", w), at(p, "value", w),
                           at(p, "com", w) or None, at(p, "prop", w) or None,
                           at(p, "stock", w), at(p, "stockCom", w), at(p, "cover", w)])

    bio = io.BytesIO()
    wb.save(bio)
    bio.seek(0)
    return bio
