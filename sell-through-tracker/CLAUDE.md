# Sell-through Tracker — Claude context

A separate desktop app that lives inside the Tradeplan repo: sell-through, margin and stock outlook for every Tradeplan
line, measured by season, with Next L+ sales folded in. It **reads** the Tradeplan's live `../data/` and never writes
to it. Moved here from `Tradeplan Reports\Christmas Decor Tracker\` on 25 Nov 2026; the old code copy there was
removed, leaving only `Shared\` and a MOVED note. Share copies still go to that `Shared\` folder.

## Files
- `build_tracker.py` + `tracker_template.html` → `Tradeplan Sell-through Tracker.html` (self-contained; the data is
  embedded as `const D = {...}`). It reads:
  - the Tradeplan data: `../data/2026|2027|2028/master.json` and `channel_sales.json`;
  - stock + OS Purchases from the **Tradeplan's latest Buying Report import** (2026 `stock_snap` at the newest
    `stock_snap_weeks` week + `os_purchases`) — no Desktop Buying Report. Products with no reading that week keep
    `stock_now` and are listed in the page's amber warning (`D.br.missed`; Graveyard lines only counted). Buyer = the
    Tradeplan's `buyer` (saved by its Buying Report import from 26 Nov 2026), else the PIM file's;
  - the Desktop `PIM Product Core Details.xlsx`, for group, category and type;
  - the Next L+ files on the Desktop and in `Next L+ imports/`;
  - `Net Margin Inputs.xlsx` (filled in by the user — **never regenerate it**);
  - `../../promoplan-app/data/products.json`, for RRP and BCR;
  - `Embedded images.json` — the **only** image source at build time (no web checks, no image list). Images are
    downloaded once per image import: the page's **Import product images** button → `/api/import-images` →
    `embed_images.embed()` (plan codes only; unchanged top-choice URLs skipped). Next comes the Tradeplan's own store
    (`../data/product_images.json`, its Product Images import), then the Tradeplan image link unchecked. Rebuilds and Next L+ imports never touch images;
  - `stock_history.py`, for weekly stock before W38, read from the S: drive archive and saved in
    `Stock history.json`.
- `Sell-through Tracker.pyw`: the desktop app (pywebview window, single instance, AppID
  `CharlesBentley.SellThroughTracker`). It runs `tracker_server.py` on **127.0.0.1:8767**, rebuilds when it opens, and
  has an "Import Next L+ files" upload button. `create_shortcuts.ps1` (re)makes the Desktop and Start-menu shortcuts.
  The log is `%LOCALAPPDATA%\Sell-through Tracker\tracker.log`. `Run Tracker.bat` is the browser fallback.
- `make_share.py`: makes the share copy, with images embedded, compact view by default and no Import button, plus a
  PDF. It writes to the reports `Shared\` folder, where `Open Sell-through Tracker.bat` opens the newest copy in Edge
  app mode. `make_share_app.py` / `share_viewer.pyw` build a PyInstaller .exe, but the company's security software
  blocks new unsigned .exe files, so this isn't in use.
- `embed_images.py` stores PIM images in the tracker (also runnable from the command line with an export path). `make_nm_inputs.py` made the Net Margin Inputs template.

- Tile price chip / price-by-channel table: `l.p4r` = channel units + £ for the last 4 / 8 / 26 / 52 weeks
  (`PRICE_RANGES`, keys back into `2025|49+`), `D.p4_ranges` labels; clicking any chip cycles `PRANGE` for all tiles
  (localStorage `tracker_price_range`, default 8 = the tile's weekly graph). `l.p4` = the 8-week set.
  GM% / NM% on tiles + KPIs follow the window (`calc`: `pr` = window avg ex VAT, commission/courier from the window's
  channel mix); the pinned card's channel table shows each channel's own GM / NM (`priceTable` → `marg`).

- **Re-sync** button (page header): `/api/rebuild` then reload; the view (`S` filters, pinned code, scroll) rides
  across the reload in sessionStorage `tracker_resync_view` and is restored before the filters are built (`RESYNC`).

## Rules
- **Data is not in git** (`.gitignore`): the built page, L+ imports, stock history, net margin inputs, embedded images
  and share copies.
- Next L+ (customer 0000007025): only supplier account A63831 counts. Its values in channel_sales are retail inc VAT,
  ÷1.2 unless `lplus_ex_vat`.
- Weeks run continuously: W1–53 = 2026, W54–105 = 2027 W2–53, W106–118 = 2028 W2–14. Christmas lines clear by W53,
  other Winter lines by W61.
- Only update the share copy when the user asks.
- Test with headless Edge (`--dump-dom` + an injected probe script). Screenshots of a scrolled page come out blank,
  so move the element into view first.
- Ports: Tradeplan 8765, PromoPlan 8766, tracker 8767.
