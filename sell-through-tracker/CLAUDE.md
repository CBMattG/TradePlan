# Sell-through Tracker — Claude context

A separate desktop app that lives inside the Tradeplan repo: sell-through, margin and stock outlook for every Tradeplan
line, measured by season, with Next L+ sales folded in. It **reads** the Tradeplan's live `../data/` and never writes
to it. Moved here from `Tradeplan Reports\Christmas Decor Tracker\` on 25 Nov 2026; the old code copy there was
removed, leaving only `Shared\` and a MOVED note. Share copies still go to that `Shared\` folder.

## Files
- `build_tracker.py` + `tracker_template.html` → `Tradeplan Sell-through Tracker.html` (self-contained; the data is
  embedded as `const D = {...}`). It reads:
  - the Tradeplan data: `../data/2026|2027|2028/master.json` and `channel_sales.json`;
  - the latest Desktop `Buying Report dd-mm-yy.xlsx`, for stock, buyer and OS Purchases;
  - the Desktop `PIM Product Core Details.xlsx`, for group, category and type;
  - the Next L+ files on the Desktop and in `Next L+ imports/`;
  - `Net Margin Inputs.xlsx` (filled in by the user — **never regenerate it**);
  - `../../promoplan-app/data/products.json`, for RRP and BCR;
  - `Embedded images.json`;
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
- `embed_images.py` stores PIM images in the tracker. `make_nm_inputs.py` made the Net Margin Inputs template.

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
