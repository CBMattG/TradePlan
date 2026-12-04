'use strict';
/* 2026 Tradeplan app — replicates the Excel tradeplan calculation chain.
   All recalculation happens here, instantly, as order quantities are edited. */

const WEEKS = 53;
let M = null;            // master data (read-only reference data)
let YEAR = '2026';       // active plan year
let YEARS = ['2026'];    // available years
let ORDERS = {};         // sku id -> [53] order quantities  (the editable input)
let IMPORTED = {};       // snapshot of Excel-imported orders (for "changed" markers)
let PO_WEBSA = null;     // { pos:{PO#:{supplier,lines:[{code,ordered,delivered,outstanding,due}]}}, codes, rows }
let PO_CONTAINERS = null;// { dates:{PO#:[{deliveryCB,etaPort,etd,status,container,shipment,supplier}]}, unparsed, truncated, rows }
let CHANNEL_INDEX = null; // { skus:{code:[{c,r,p}]}, customers:{no:name}, importedAt } — Channel Sales import (global)
let IMG_INDEX = null;     // { importedAt, source, v:{code:version} } — embedded product thumbnails (File Imports → Product Images)
let BUDGET = null;        // { weeks:[w/c ISO], skus:{code:[units per week]}, importedAt } — Budget Units import (global)
let BUDGET_ON = (() => { try { return JSON.parse(localStorage.getItem('tp_budget_on')) === true; } catch { return false; } })();
let CHANGELOG = [];       // change-log entries (newest first), fetched from /api/changelog
let CHANGE_LABEL = null;  // one-shot label for the next data-edit save (else "Manual edits")
function labelNextSave(lbl) { CHANGE_LABEL = lbl; }   // tag the next autosave with a semantic action name
let PO_UNMATCHED = null;  // snapshot list for the "no PO" review cycle
let poCycleIdx = -1;      // cursor into PO_UNMATCHED
let poReviewActive = false;
let PO_RETIME = null;     // last computed re-time plan (for the preview dialog)
let PO_APPLY_UNDO = null; // { snapshot:{id:[53]}, scope, label } to undo the last apply
let PO_WEEK_TIP = {};     // week -> rich hover-tooltip HTML (per-PO qty breakdown for the on-screen supplier)
let PO_SCHED_CUR = null;  // on-screen supplier: week -> PO arrival entries (raw, for per-product cell tooltips)
let PO_POS_CUR = null;    // on-screen supplier: Map PO# -> { lines, qty } (raw, for per-product cell tooltips)
let SETTINGS = {};
let RES = new Map();     // sku id -> computed results
let RESC = new Map();    // sku id -> computeSku result incl. proposed rebuys (only where any exist)
let AGG = null;          // aggregates
let skuById = new Map();
let supByName = new Map();
let currentSupplier = null;
// view prefs persisted across years and app restarts (localStorage)
function loadPref(key, fallback) {
  try { const v = localStorage.getItem(key); return v == null ? fallback : JSON.parse(v); }
  catch { return fallback; }
}
function savePref(key, val) { try { localStorage.setItem(key, JSON.stringify(val)); } catch {} }
const VIEWS = ['alerts', 'plan', 'summary', 'arrivals', 'warehouse', 'graveyard'];
let currentView = VIEWS.includes(loadPref('tp_view')) ? loadPref('tp_view') : 'plan';   // reopen on the last tab
let searchTerm = typeof loadPref('tp_search') === 'string' ? loadPref('tp_search') : '';   // carries across years + restarts
function setSearchTerm(t) { searchTerm = t; savePref('tp_search', t); }
let SUMMARIES_HIDDEN = loadPref('tp_hide_summaries', false);   // Plan: hide whole-plan band + supplier cards
document.documentElement.classList.toggle('hide-summaries', SUMMARIES_HIDDEN);
let GHOST_ON = loadPref('tp_ghost', true);   // supplier cards: draw the faint last-year trend line

/* ---------------- colour theme (light / dark) ---------------- */
// The saved theme is applied to <html data-theme> by an inline script in index.html
// (before first paint) and persisted under the plain key 'tp-theme'.
function currentTheme() { return document.documentElement.getAttribute('data-theme') === 'dark' ? 'dark' : 'light'; }
function applyTheme(theme) {
  if (theme === 'dark') document.documentElement.setAttribute('data-theme', 'dark');
  else document.documentElement.removeAttribute('data-theme');
  try { localStorage.setItem('tp-theme', theme); } catch {}
  updateThemeButton();
}
function toggleTheme() {
  applyTheme(currentTheme() === 'dark' ? 'light' : 'dark');
  // the Plan's chart rows blend their colours into the panel colour — redraw them for the new theme
  document.querySelectorAll('.grid tr.vrow[data-vz]').forEach(tr => refreshSkuPanel(tr.dataset.vz));
}
function updateThemeButton() {
  const b = document.getElementById('btn-theme');
  if (!b) return;
  const dark = currentTheme() === 'dark';
  // show the icon for the mode you'd switch TO
  b.textContent = dark ? '☀️' : '🌙';
  b.title = dark ? 'Switch to light mode' : 'Switch to dark mode';
}
const SORT_MODES = ['default', 'value-desc', 'value-asc', 'name'];
let sortMode = SORT_MODES.includes(loadPref('tp_sortMode')) ? loadPref('tp_sortMode') : 'default';
const STATUS_FILTERS = ['all', 'live', 'notlive'];
let statusFilter = STATUS_FILTERS.includes(loadPref('tp_statusFilter')) ? loadPref('tp_statusFilter') : 'all';   // rebuy catalog status
const REBUY_SCOPES = ['sup', 'all'];   // run/clear/commit rebuy suggestions for the current supplier only, or the whole year
let rebuyScope = REBUY_SCOPES.includes(loadPref('tp_rebuyScope')) ? loadPref('tp_rebuyScope') : 'sup';
let MODELED = new Map();     // sku id -> [53] seasonality-modelled forecast (when enabled)
let WEATHER = null;          // { ok, weeks: { wk: {temp,normal,anomaly} } }
let CALIB = null;            // empirical seasonal curves calibrated from sales history
const PROFILE_CACHE = new Map();       // group (season|category) curves
const SKU_PROFILE_CACHE = new Map();   // final per-SKU curves (group blended with own shape)
const FLAT = new Array(WEEKS).fill(1);
const EMPTY53 = new Array(WEEKS).fill(0);
function SEASON() { return SETTINGS.seasonality || {}; }
let saveTimer = null;
const DEFAULT_ROWS = ['ly', 'forecast', 'orders', 'proposed', 'stock', 'cover'];
const _savedRows = loadPref('tp_visibleRows');
let visible = new Set(Array.isArray(_savedRows) && _savedRows.length ? _savedRows : DEFAULT_ROWS);
// Plan-page product ordering within a supplier + which product accordions are open
const SUP_SORTS = ['orig', 'value', 'az'];
let supSort = SUP_SORTS.includes(loadPref('tp_supSort')) ? loadPref('tp_supSort') : 'orig';
let openSkus = new Set(Array.isArray(loadPref('tp_openSkus')) ? loadPref('tp_openSkus') : []);
let accForceOpen = false;    // search active → matching products render expanded
let reopenDD = null;         // keep a toolbar dropdown open across a renderPlan()

const ROWDEFS = [
  { key: 'ly',       label: 'LY Sales',            fmt: fmtU },
  { key: 'actual',   label: 'Actual Sales',        fmt: fmtU },
  { key: 'forecast', label: 'Sales Forecast',      fmt: fmtU },
  { key: 'value',    label: 'Sales Value',         fmt: fmtGBP },
  { key: 'orders',   label: 'Committed Orders',    edit: true },
  { key: 'proposed', label: 'Proposed Rebuy',      edit: true, prop: true },
  { key: 'fobRow',   label: 'Order FOB',           fmt: fmtGBP },
  { key: 'cbmRow',   label: 'CBM',                 fmt: fmt1 },
  { key: 'stock',    label: 'Stock Closing',       fmt: fmtU },
  { key: 'shv',      label: 'Stock Holding Value', fmt: fmtGBP },
  { key: 'cover',    label: 'Weeks Cover',         fmt: fmt1 },
];

/* ---------------- formatting ---------------- */
function fmtU(n) { return Math.abs(n) < .5 ? '–' : Math.round(n).toLocaleString('en-GB'); }
function fmt1(n) { return Math.abs(n) < .05 ? '–' : (Math.round(n * 10) / 10).toLocaleString('en-GB', { minimumFractionDigits: 1, maximumFractionDigits: 1 }); }
function fmtGBP(n) { return Math.abs(n) < .5 ? '–' : '£' + Math.round(n).toLocaleString('en-GB'); }
function fmtGBPk(n) { return '£' + (n >= 1e6 ? (n / 1e6).toFixed(2) + 'm' : Math.round(n / 1e3).toLocaleString() + 'k'); }
function esc(s) { return String(s ?? '').replace(/[&<>"]/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c])); }
function titleCase(s) { return String(s ?? '').toLowerCase().replace(/\b[a-z]/g, c => c.toUpperCase()); }

function isoWeek(d) {
  const date = new Date(Date.UTC(d.getFullYear(), d.getMonth(), d.getDate()));
  const day = date.getUTCDay() || 7;
  date.setUTCDate(date.getUTCDate() + 4 - day);
  const y0 = new Date(Date.UTC(date.getUTCFullYear(), 0, 1));
  return Math.ceil(((date - y0) / 864e5 + 1) / 7);
}
function weekDate(w) { // w/c date of week w for the loaded year (from its week1_start)
  const base = (typeof M !== 'undefined' && M && M.week1_start) ? M.week1_start : '2025-12-29';
  const [y, mo, dd] = base.split('-').map(Number);
  const d = new Date(y, mo - 1, dd);
  d.setDate(d.getDate() + (w - 1) * 7);
  return d.toLocaleDateString('en-GB', { day: 'numeric', month: 'short' });
}
function weekIso(w) { // w/c date of week w as 'YYYY-MM-DD' (the date form the Arrivals page works in)
  const base = (typeof M !== 'undefined' && M && M.week1_start) ? M.week1_start : '2025-12-29';
  const [y, mo, dd] = base.split('-').map(Number);
  const d = new Date(Date.UTC(y, mo - 1, dd));
  d.setUTCDate(d.getUTCDate() + (w - 1) * 7);
  return d.toISOString().slice(0, 10);
}
// The real current planning week — but only for the year that actually contains
// today (so past/future years get no "this week" highlight). 0 = no highlight.
function highlightWeek() {
  if (typeof M === 'undefined' || !M || !M.week1_start) return 0;
  const [y, mo, dd] = M.week1_start.split('-').map(Number);
  const w1 = Date.UTC(y, mo - 1, dd);                    // UTC midnights → whole-day diff, DST-safe
  const now = new Date();
  const today = Date.UTC(now.getFullYear(), now.getMonth(), now.getDate());
  const wk = Math.floor((today - w1) / (7 * 86400000)) + 1;
  return (wk >= 1 && wk <= WEEKS) ? wk : 0;
}

/* ---------------- Weeks Cover colour bands ---------------- */
function defaultCoverBands() {
  // Sweet-spot model: ~4 weeks is the green target; too low risks a stock-out,
  // too high means overstock. Every threshold/colour is editable in Settings.
  return [
    { max: 0,    bg: '#b30000' },  // stock-out (no cover)
    { max: 2,    bg: '#e06666' },  // critically low
    { max: 3,    bg: '#f0a35e' },  // low
    { max: 4,    bg: '#93c47d' },  // on target (~4 weeks) — good
    { max: 6,    bg: '#ffe066' },  // a little high
    { max: 8,    bg: '#f0a35e' },  // high
    { max: 12,   bg: '#e06666' },  // overstocked
    { max: null, bg: '#c27ba0' },  // heavily overstocked (catch-all)
  ];
}
function coverBand(v) {
  const bands = SETTINGS.cover_bands || [];
  for (const b of bands) {
    if (b.max === null || b.max === undefined || b.max === '') return b;  // catch-all
    if (v <= Number(b.max)) return b;
  }
  return bands[bands.length - 1] || { bg: '#ffffff' };
}
function parseColor(s) {            // '#rgb' / '#rrggbb' / 'rgb(r,g,b)' → [r,g,b]
  s = String(s).trim();
  if (s[0] === '#') { const c = s.slice(1); const f = c.length === 3 ? c.split('').map(x => x + x).join('') : c; return [parseInt(f.substr(0, 2), 16), parseInt(f.substr(2, 2), 16), parseInt(f.substr(4, 2), 16)]; }
  const m = s.match(/(\d+)[,\s]+(\d+)[,\s]+(\d+)/); return m ? [+m[1], +m[2], +m[3]] : [255, 255, 255];
}
function rgbStr(a) { return `rgb(${Math.round(a[0])},${Math.round(a[1])},${Math.round(a[2])})`; }
function mixColor(a, b, t) { const pa = parseColor(a), pb = parseColor(b); t = Math.max(0, Math.min(1, t)); return rgbStr([pa[0] + (pb[0] - pa[0]) * t, pa[1] + (pb[1] - pa[1]) * t, pa[2] + (pb[2] - pa[2]) * t]); }
function textOnColor(s) { const [r, g, b] = parseColor(s); return (0.299 * r + 0.587 * g + 0.114 * b) < 145 ? '#fff' : '#1c2733'; }
// Continuous weeks-cover colour: interpolate between the cover-band anchors (each band's
// `max` is the anchor value, its colour the anchor colour) so the scale is smooth, not blocky.
function coverColor(v) {
  const bands = (SETTINGS.cover_bands && SETTINGS.cover_bands.length) ? SETTINGS.cover_bands : defaultCoverBands();
  const fin = bands.filter(b => b.max !== null && b.max !== undefined && b.max !== '').map(b => ({ x: Number(b.max), c: b.bg })).sort((a, b) => a.x - b.x);
  const tail = bands.find(b => b.max === null || b.max === undefined || b.max === '');
  if (!fin.length) return rgbStr(parseColor(tail ? tail.bg : '#ffffff'));
  if (v <= fin[0].x) return rgbStr(parseColor(fin[0].c));
  for (let i = 0; i < fin.length - 1; i++) if (v <= fin[i + 1].x) return mixColor(fin[i].c, fin[i + 1].c, (v - fin[i].x) / (fin[i + 1].x - fin[i].x));
  const last = fin[fin.length - 1];
  if (tail) { const span = Math.max(2, last.x - (fin.length > 1 ? fin[fin.length - 2].x : 0)); return mixColor(last.c, tail.bg, Math.min(1, (v - last.x) / span)); }
  return rgbStr(parseColor(last.c));
}
// Gradient background for a cover cell at week w: blends from the midpoint with the previous
// cell to the midpoint with the next, so colours flow continuously across the row (boundaries
// match between neighbours). Returns { bg: linear-gradient, color: readable text }.
function coverCellStyle(arr, w) {
  const mid = coverColor(arr[w]);
  const left = w > 0 ? mixColor(coverColor(arr[w - 1]), mid, 0.5) : mid;
  const right = w < arr.length - 1 ? mixColor(mid, coverColor(arr[w + 1]), 0.5) : mid;
  return { bg: `linear-gradient(to right, ${left}, ${right})`, color: textOnColor(mid) };
}

/* ---------------- calculation engine (mirror of the Excel formulas) ---------------- */
/* ---- Budget units: the Plan's "Budget units" switch ----
   The budget workbook's weekly units (File Imports → Budget Units) are stored once, by
   week-commencing date, and mapped onto whichever plan year is open by matching each plan
   week's w/c date — so one file covers the end of 2026, all of 2027 and the start of 2028.
   With the switch on, computeSku uses the budget units as the Sales Forecast for every week
   the budget covers (weeks outside it, and products not in the budget, keep the plan
   forecast), so stock, cover, stock-outs, sales £, warehouse space and alerts all show the
   plan's orders against the budget. A view only: nothing is saved, and a forecast year's
   opening stock is re-chained on the same basis while it's on. */
let BUDGET_MAP = null;      // { key, idx:[53] budget column per plan week (-1 = not covered), n, first, last }
function budgetMap() {
  if (!BUDGET || !Array.isArray(BUDGET.weeks) || !BUDGET.skus || !M) return null;
  const key = (M.week1_start || '') + '|' + (BUDGET.importedAt || '');
  if (BUDGET_MAP && BUDGET_MAP.key === key) return BUDGET_MAP;
  const pos = new Map(BUDGET.weeks.map((d, i) => [d, i]));
  const idx = [];
  for (let w = 1; w <= WEEKS; w++) { const d = weekIso(w); idx.push(pos.has(d) ? pos.get(d) : -1); }
  const n = idx.filter(i => i >= 0).length;
  const first = idx.findIndex(i => i >= 0) + 1, last = WEEKS - idx.slice().reverse().findIndex(i => i >= 0);
  return (BUDGET_MAP = { key, idx, n, first, last });
}
function budgetAvailable() { const b = budgetMap(); return !!(b && b.n); }
function budgetActive() { return BUDGET_ON && budgetAvailable(); }
// [53] budget units per plan week (null = week the budget doesn't cover), or null if the product isn't in it.
function budgetSeries(sku) {
  const b = budgetMap(), row = b && BUDGET.skus[sku.code];
  if (!row) return null;
  return b.idx.map(i => i >= 0 ? (+row[i] || 0) : null);
}
function budgetFlagUpdate() {
  const f = document.getElementById('bud-flag');
  if (!f) return;
  const on = budgetActive(), b = on && budgetMap();
  f.hidden = !on;
  const by = document.getElementById('btn-build-year');   // the flag takes "+ year"'s place (blocked meanwhile)
  if (by) by.hidden = on;
  if (on) f.title = `The ${YEAR} forecast is the budget file's units for W${b.first}–W${b.last} — click to switch back to the plan forecast`;
}
async function toggleBudget() {
  if (saveTimer) await saveNow();
  BUDGET_ON = !BUDGET_ON;
  savePref('tp_budget_on', BUDGET_ON);
  const st = document.getElementById('save-status');
  if (st) st.textContent = BUDGET_ON ? 'Switching to budget units…' : 'Switching to the plan forecast…';
  const keep = planScrollSnap();
  await loadYear(YEAR);          // re-chains a forecast year's opening stock on the same basis
  if (currentView === 'plan') planScrollRestore(keep);
  if (st) st.textContent = BUDGET_ON ? 'Budget on' : 'Plan forecast';
}
async function budgetFileChosen(e) {
  const file = e.target.files[0];
  e.target.value = '';
  if (!file) return;
  const status = document.getElementById('save-status');
  status.textContent = 'Reading ' + file.name + '…';
  try {
    const r = await fetch('/api/parse-budget', { method: 'POST', body: await file.arrayBuffer() });
    const j = await r.json();
    if (!j.ok) { status.textContent = ''; alert('Could not read the budget file: ' + (j.error || 'unknown')); return; }
    BUDGET = (await (await fetch('/api/data?year=' + encodeURIComponent(YEAR))).json()).budgetUnits || null;
    BUDGET_MAP = null;
    renderUploadAges();
    const b = budgetMap();
    const inB = M.skus.filter(k => !isRemoved(k) && BUDGET && BUDGET.skus[k.code]).length;
    const live = M.skus.filter(k => !isRemoved(k)).length;
    status.textContent = 'Budget units saved';
    alert(`Budget units saved: ${j.products} products · ${j.weeks} weeks (w/c ${fmtUpDate(j.first)} – ${fmtUpDate(j.last)}) · ${Math.round(j.total).toLocaleString('en-GB')} units.

`
      + (b && b.n ? `${YEAR}: weeks ${b.first}–${b.last} covered · ${inB} of ${live} products are in the budget.` : `${YEAR}: none of its weeks are in this budget.`)
      + `

Use the “Budget units” switch on the Plan page to see the plan against it.`);
    if (BUDGET_ON) await loadYear(YEAR); else if (currentView === 'plan') renderPlan();
  } catch (err) { status.textContent = ''; alert('Budget upload error: ' + err.message); }
}
/* ---- Product images ----
   Thumbnails are embedded in the Tradeplan's own data by File Imports → Product Images
   (data/product_images.json, the first 'Product Image' of each product in a PIM export) and
   served by the app at /api/img — the export and the PIM site are only touched at import.
   A product without an embedded image falls back to its own image URL (Details dialog). */
function skuImgSrc(sku) {
  const v = IMG_INDEX && IMG_INDEX.v && IMG_INDEX.v[sku.code];
  if (v) return `/api/img?code=${encodeURIComponent(sku.code)}&v=${v}`;
  const u = String(sku.image || '');
  return /^https?:\/\//i.test(u) ? u : '';
}
/* ---- PIM product data (File Imports → PIM Product Data) ----
   The PIM export's CARTONS + PRODUCT_CORE tabs: carton sizes / weights, pack size, Ti, Hi,
   Full Pallet Qty and Pallet Type. The PIM is the master — any value it holds replaces the
   Tradeplan's (hand-entered ones too); blank / 0 keeps what the Tradeplan has. Its pallet type
   (STD_WHITE, LG_STILLAGE, OVERSIZE…) is kept as sku.pim_pallet and decides which capacity
   pool the product counts in (PIM_POOL server-side); Warehouse Capacity breaks the spaces
   down by it. Applied to every plan year. */
async function pimFileChosen(e) {
  const file = e.target.files[0];
  e.target.value = '';
  if (!file) return;
  const status = document.getElementById('save-status');
  status.textContent = 'Reading ' + file.name + '…';
  try {
    const r = await fetch('/api/parse-pim', { method: 'POST', body: await file.arrayBuffer() });
    const j = await r.json();
    if (!j.ok) { status.textContent = ''; alert('Could not read the PIM export: ' + (j.error || 'unknown')); return; }
    const pim = j.pim || {}, pools = j.pools || {};
    // the year being traded and every year after it — history (e.g. 2025) keeps its figures
    const nowYW = planYearWeek(arrTodayIso());
    const yrs = YEARS.filter(y => +y >= +(nowYW ? nowYW.year : YEAR));
    // preview against the year on screen
    let matched = 0, cart = 0, fpqCh = 0, poolCh = 0, typed = 0;
    for (const s of M.skus) {
      const rec = pim[s.code]; if (!rec) continue;
      matched++;
      if (rec.cartons) cart++;
      if (rec.fpq && Math.round(+s.fpq || 0) !== Math.round(rec.fpq)) fpqCh++;
      if (rec.pim) {
        typed++;
        const pool = pools[rec.pim];
        const now = (pool === 'Pallet' && s.pallet_type === 'Racking') ? 'Racking' : pool;
        if (pool && now !== s.pallet_type) poolCh++;
      }
    }
    const types = Object.entries(j.palletTypes || {}).sort((a, b) => b[1] - a[1]).map(([t, n]) => `${t} ${n}`).join(' · ');
    status.textContent = '';
    if (!confirm(`PIM export: ${j.products} products · pallet types ${types}.\n\n`
      + `${YEAR}: ${matched} of ${M.skus.length} products are in it —\n`
      + `  · ${cart} get the PIM's carton sizes (CBM per unit recalculated from them)\n`
      + `  · ${fpqCh} change units per space (Full Pallet Qty)\n`
      + `  · ${typed} take the PIM pallet type, ${poolCh} of them moving capacity pool\n`
      + `  (Pallets & racking = STD_WHITE / STD_CHEP / EUR_WHITE · Stillages = SM_STILLAGE / LG_STILLAGE / CAGE · Large pallets = OVERSIZE)\n\n`
      + `Values the PIM leaves blank or 0 keep the Tradeplan's. Applies to ${yrs.join(', ')} (earlier years keep their history); it can be undone from History.\n\nApply?`)) return;
    status.textContent = 'Applying PIM product data…';
    if (saveTimer) await saveNow();
    const a = await (await fetch('/api/apply-pim', { method: 'POST', headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ years: yrs, pim }) })).json();
    if (!a.ok) { status.textContent = ''; alert('PIM update failed: ' + (a.error || 'unknown')); return; }
    SETTINGS.pim_updated_at = new Date().toISOString(); markDirty();
    await loadYear(YEAR);            // re-read every product's new cartons / CBM / space figures
    renderUploadAges();
    const st = (a.stats || {})[YEAR] || {};
    status.textContent = 'PIM product data applied';
    alert(`PIM product data applied to ${(a.years || []).join(', ')}.\n\n${YEAR}: ${st.products || 0} products updated — `
      + `${st.cartons || 0} carton sets (${st.cbm || 0} CBM changes), ${st.fpq || 0} units-per-space changes, `
      + `${st.pim || 0} pallet types (${st.pool || 0} moved capacity pool).\n\nWarehouse Capacity now breaks the space down by PIM pallet type.`);
  } catch (err) { status.textContent = ''; alert('PIM import error: ' + err.message); }
}
async function imagesFileChosen(e) {
  const file = e.target.files[0];
  e.target.value = '';
  if (!file) return;
  const status = document.getElementById('save-status');
  status.textContent = 'Reading ' + file.name + '…';
  try {
    const r = await fetch('/api/parse-images?name=' + encodeURIComponent(file.name), { method: 'POST', body: await file.arrayBuffer() });
    const j = await r.json();
    if (!j.ok) { status.textContent = ''; alert('Could not import the images: ' + (j.error || 'unknown')); return; }
    // the server downloads + shrinks the pictures in the background — follow its progress
    let job = { state: 'running' };
    while (job.state === 'running') {
      await new Promise(res => setTimeout(res, 1000));
      try { job = await (await fetch('/api/images-job')).json(); } catch { /* keep polling */ }
      if (job.state === 'running') status.textContent = `Embedding product images… ${job.done || 0} / ${job.total || '?'}`;
    }
    if (job.state !== 'done') { status.textContent = ''; alert('Image import failed: ' + (job.error || 'unknown')); return; }
    IMG_INDEX = await (await fetch('/api/image-index')).json();
    renderUploadAges();
    if (currentView === 'plan') rerenderKeepingPlace();
    const x = job.result || {};
    status.textContent = `Product images: ${x.stored} embedded`;
    alert(`Product images embedded from ${file.name}.\n\n`
      + `${x.stored} product${x.stored === 1 ? '' : 's'} now use their first Product Image `
      + `(${x.downloaded} downloaded, ${x.unchanged} already stored and unchanged).`
      + (x.failed && x.failed.length ? `\n${x.failed.length} wouldn't download and keep their previous image: ${x.failed.slice(0, 12).join(', ')}${x.failed.length > 12 ? '…' : ''}` : '')
      + (x.noProductImage && x.noProductImage.length ? `\n${x.noProductImage.length} only have Lifestyle images in the file and keep their previous image: ${x.noProductImage.slice(0, 12).join(', ')}${x.noProductImage.length > 12 ? '…' : ''}` : '')
      + (x.notInFile ? `\n${x.notInFile} plan product${x.notInFile === 1 ? ' isn\'t' : 's aren\'t'} in the file and keep their previous image.` : '')
      + `\n\nThe pictures are stored in the Tradeplan's data — opening the app never reads the file or the PIM site.`);
  } catch (err) { status.textContent = ''; alert('Image import error: ' + err.message); }
}
function computeSku(sku, orderOverride) {
  const mult = SETTINGS.multiplier, cur = SETTINGS.current_week;
  const ord = orderOverride || ORDERS[sku.id] || new Array(WEEKS).fill(0);
  const fc = new Array(WEEKS), stock = new Array(WEEKS), value = new Array(WEEKS),
        cover = new Array(WEEKS), fobRow = new Array(WEEKS), cbmRow = new Array(WEEKS),
        shv = new Array(WEEKS), sold = new Array(WEEKS);
  const mod = MODELED.get(sku.id);   // seasonality model (future weeks only), if enabled
  for (let w = 0; w < WEEKS; w++) {
    const bf = (mod && (w + 1) >= cur) ? mod[w] : sku.base_forecast[w];
    fc[w] = Math.round(bf * mult);
  }
  if (BUDGET_ON) {                   // "Budget units" switch: the budget replaces the forecast where it has weeks
    const bs = budgetActive() ? budgetSeries(sku) : null;
    if (bs) for (let w = 0; w < WEEKS; w++) if (bs[w] != null) fc[w] = Math.round(bs[w]);
  }
  for (let w = 0; w < WEEKS; w++) {
    const wk = w + 1;
    if (wk === 1 && cur !== 1) stock[w] = sku.running_stock[w];
    else if (wk === cur) stock[w] = ord[w] + sku.stock_now;
    else if (wk < cur) stock[w] = sku.running_stock[w];
    else stock[w] = Math.max(0, stock[w - 1] + ord[w] - fc[w]);
  }
  for (let w = 0; w < WEEKS; w++) {
    // selling units = the units behind the sales £: actuals for traded weeks, then the
    // forecast capped at the stock on hand
    sold[w] = (w + 1) < cur ? (sku.actual[w] || 0) : Math.min(fc[w], stock[w]);
    value[w] = sold[w] * sku.asp;
    fobRow[w] = ord[w] * sku.fob;
    cbmRow[w] = ord[w] * sku.cbm;
    shv[w] = stock[w] * sku.landed;
    const seg = fc.slice(w, w + 4);
    const avg = seg.reduce((a, b) => a + b, 0) / seg.length;
    cover[w] = avg ? stock[w] / avg : stock[w];
  }
  // "Sales Forecast" row AS DISPLAYED: realised actuals for the weeks that have them
  // (1..data_week-1), then the forecast for the rest of the year — so the row reads as
  // the live full-year outturn (matching the Sales Value row, which already actualises)
  // and equals next year's "LY Sales". The pure forecast `fc` above still drives every
  // calculation (stock projection, cover, stock-out flags, rebuy demand, coverage %).
  const dataBnd = ((M && +M.data_week) || cur) - 1;
  const forecastDisp = fc.map((v, w) => (w < dataBnd ? (sku.actual[w] || 0) : v));
  return { ly: sku.ly, actual: sku.actual, forecast: fc, forecastDisp, orders: ord, stock, cover, value, sold, fobRow, cbmRow, shv };
}

function zeros() { return new Array(WEEKS).fill(0); }

/* ---------------- seasonality + weather forecast model ---------------- */
function circDist(a, b) { const d = Math.abs(a - b); return Math.min(d, 53 - d); }
function clamp(v, lo, hi) { return Math.max(lo, Math.min(hi, v)); }

function smoothCircular(arr, win) {
  const n = arr.length, half = Math.floor(win / 2), out = new Array(n);
  for (let i = 0; i < n; i++) { let s = 0; for (let k = -half; k <= half; k++) s += arr[(i + k + n) % n]; out[i] = s / (2 * half + 1); }
  return out;
}
function normMean1(arr) { const m = arr.reduce((a, b) => a + b, 0) / arr.length; return m > 0 ? arr.map(v => v / m) : arr.map(() => 1); }
function peakWeek(prof) { let mi = 0; for (let i = 1; i < prof.length; i++) if (prof[i] > prof[mi]) mi = i; return mi + 1; }
// Compress a mean-1 profile's deviation from its mean so its peak is at most `limit`×
// the mean, then renormalise. Used to stop a low-seasonality (continuity) product's
// own last-year shape — which may be sharply peaked from a one-off spike or an early
// stockout — from being imposed at full height and inflating the de-seasonalised rate.
function capProfilePeak(prof, limit) {
  let mx = 0; for (const v of prof) if (v > mx) mx = v;
  if (mx <= limit) return prof;
  const k = (limit - 1) / (mx - 1);
  return normMean1(prof.map(v => 1 + (v - 1) * k));
}
const CONT_PEAK_CAP = 2.0;   // max peak-to-mean for a continuity product's seasonal shape (backtest-tuned on 2025)

// Empirical weekly demand shape (mean ~1) aggregated from real sales across a set
// of SKUs: last-year full-year shape, refined by this year's actuals where we have
// them. Returns null if there isn't enough history to be trustworthy.
function buildEmpiricalProfile(skus, cur) {
  const ly = zeros(), ty = zeros();
  let lyTot = 0;
  for (const s of skus) {
    for (let w = 0; w < WEEKS; w++) { ly[w] += s.ly[w] || 0; if (w < cur - 1) ty[w] += s.actual[w] || 0; }
    lyTot += (s.ly || []).reduce((a, b) => a + b, 0);
  }
  if (lyTot < 40) return null;                         // too little history → caller falls back
  let raw = smoothCircular(ly, 5);
  const earlyEnd = Math.max(1, cur - 1);
  let lyEarly = 0, tyEarly = 0;
  for (let w = 0; w < earlyEnd; w++) { lyEarly += raw[w]; tyEarly += ty[w]; }
  if (tyEarly > 0 && lyEarly > 0) {                    // blend this year's actuals into the weeks we have
    const tys = smoothCircular(ty.map(v => v * (lyEarly / tyEarly)), 5);
    for (let w = 0; w < earlyEnd; w++) raw[w] = 0.6 * raw[w] + 0.4 * tys[w];
  }
  let prof = normMean1(raw);
  const floor = 0.12;
  prof = prof.map(v => v * (1 - floor) + floor);
  return normMean1(prof);
}

// Build calibrated curves per season-group and per category from sales history.
function calibrateSeasonalShapes(cur) {
  const bySeason = new Map(), byCat = new Map(), groupS = {}, groupC = {};
  for (const s of M.skus) {
    (groupS[s.season] = groupS[s.season] || []).push(s);
    (groupC[s.category] = groupC[s.category] || []).push(s);
  }
  for (const [k, arr] of Object.entries(groupS)) { const p = buildEmpiricalProfile(arr, cur); if (p) bySeason.set(k, p); }
  for (const [k, arr] of Object.entries(groupC)) { const p = buildEmpiricalProfile(arr, cur); if (p) byCat.set(k, p); }
  CALIB = { bySeason, byCat, cur };
  PROFILE_CACHE.clear();
  SKU_PROFILE_CACHE.clear();
}

// Hardcoded Gaussian fallback when there isn't enough history to calibrate.
function gaussianProfile(season, category) {
  const s = (season || '').toLowerCase(), cat = (category || '').toUpperCase();
  let peak = 28, width = 13;
  if (s.includes('winter')) { peak = 52; width = 11; }
  else if (!s.includes('summer')) {
    if (/HEATER|CHIMINEA|COVER|FLEECE|GRIT|SALT|SNOW/.test(cat)) { peak = 50; width = 12; }
    else if (/BBQ|COOK|PIZZA|GRILL/.test(cat)) { peak = 28; width = 9; }
  }
  let raw = new Array(WEEKS);
  for (let w = 0; w < WEEKS; w++) raw[w] = Math.exp(-0.5 * (circDist(w + 1, peak) / width) ** 2);
  let prof = normMean1(raw).map(v => v * 0.85 + 0.15);
  return normMean1(prof);
}

// Group (season + category) calibrated curve — shared by every SKU in the group:
// the calibrated season curve, nudged by the category curve when it peaks in the
// same part of the year. This is the broad average shape.
function groupProfile(sku) {
  const key = (sku.season || '') + '|' + (sku.category || '');
  if (PROFILE_CACHE.has(key)) return PROFILE_CACHE.get(key);
  let prof;
  const seasonP = CALIB && CALIB.bySeason.get(sku.season);
  const catP = CALIB && CALIB.byCat.get(sku.category);
  if (seasonP && catP && circDist(peakWeek(seasonP), peakWeek(catP)) <= 10) {
    prof = normMean1(seasonP.map((v, w) => 0.6 * v + 0.4 * catP[w]));   // blend, season-anchored
  } else {
    prof = seasonP || catP || gaussianProfile(sku.season, sku.category);
  }
  PROFILE_CACHE.set(key, prof);
  return prof;
}

// Final per-SKU profile: the baseline curve sharpened by blending in the product's OWN
// last-year sales shape, so a sharp single-product spike (e.g. a Christmas line peaking
// in week 50) isn't smeared flat by the broader season/category average. The own shape
// is only trusted in proportion to how much of its own history the product has (>=40
// units needed; full trust by ~200), and the blend weight is the Forecast setting
// "Own-shape weight" (default 60%).
//   - Seasonal lines start from the calibrated season+category GROUP curve.
//   - Continuity lines carry no shared season, so we don't impose a group curve on them;
//     they start FLAT but still pick up their own within-year uplifts/drops (continuity
//     products are less seasonal, but a storage line that consistently lifts in spring,
//     or one whose sales are simply growing, should not be flat-lined). Because the flat
//     baseline holds no shape, continuity leans harder on its own history.
function seasonProfile(sku) {
  const s = (sku.season || '').toLowerCase();
  if (SKU_PROFILE_CACHE.has(sku.id)) return SKU_PROFILE_CACHE.get(sku.id);
  const isCont = s.includes('continu');
  let prof = isCont ? FLAT.slice() : groupProfile(sku);
  const owBase = clamp(SEASON().ownShapeWeight != null ? +SEASON().ownShapeWeight : 0.6, 0, 1);
  const ow = isCont ? clamp(owBase * 1.4, 0, 0.85) : owBase;   // flat baseline → trust own shape more
  if (ow > 0) {
    const lyTot = (sku.ly || []).reduce((a, b) => a + (b || 0), 0);
    const owEff = ow * clamp(lyTot / 200, 0, 1);     // lean on the baseline when own history is thin
    const own = owEff > 0 ? buildEmpiricalProfile([sku], (CALIB && CALIB.cur) || SETTINGS.current_week) : null;
    if (own) prof = normMean1(prof.map((v, w) => (1 - owEff) * v + owEff * own[w]));
  }
  if (isCont) prof = capProfilePeak(prof, CONT_PEAK_CAP);   // continuity = low-seasonality: don't impose a sharp spike
  SKU_PROFILE_CACHE.set(sku.id, prof);
  return prof;
}

function ensureCalib() {
  if (!CALIB || CALIB.cur !== SETTINGS.current_week) calibrateSeasonalShapes(SETTINGS.current_week);
}

// Per-SKU model: returns the demand-rate signals, the applied profile, and the
// resulting (strength-blended) modelled weekly forecast. Used by the builder and
// the per-SKU explainer. Assumes calibration has run (call ensureCalib first).
function computeSkuModel(sku) {
  const se = SEASON(), cur = SETTINGS.current_week, strength = seasonStrengthFor(YEAR);
  const prof = seasonProfile(sku);
  const seasonal = /summer|winter/i.test(sku.season || '');
  const isCont = /continu/i.test(sku.season || '');
  // (a) this-year de-seasonalised rate, ignoring weeks that were out of stock
  let tyNum = 0, tyDen = 0;
  for (let w = 0; w < cur - 1 && w < WEEKS; w++) {
    const inStock = sku.running_stock[w] > 0 || sku.actual[w] > 0;
    if (inStock) { tyNum += sku.actual[w]; tyDen += prof[w]; }
  }
  const rateTy = tyDen > 0 ? tyNum / tyDen : null;
  // (b) last-year rate, excluding suspected peak-season stockouts (0 sales in a peak week)
  const peakThresh = 0.6 * Math.max(...prof);
  let lyNum = 0, lyDen = 0, suspectCount = 0;
  for (let w = 0; w < WEEKS; w++) {
    const v = sku.ly[w] || 0;
    const suspect = seasonal && v === 0 && prof[w] >= peakThresh &&
      ((sku.ly[w - 1] || 0) > 0 || (sku.ly[w + 1] || 0) > 0);
    lyNum += v;
    if (suspect) suspectCount++; else lyDen += prof[w];
  }
  // A product with NO last-year sales at all (a brand-new line) has *no* prior-year
  // signal — 53 zeros mean "no history", not "we sold nothing". Reading them as a
  // genuine rate of 0 gives that zero an ~80% vote and crushes the level towards
  // nothing, so a new line entered with a 70/yr forecast would model out at ~6/yr
  // and round to 0 in every week. Drop the LY term instead and let the planner's
  // own annual figure (rateOrig) carry the level.
  const rateLy = (lyDen > 0 && lyNum > 0) ? lyNum / lyDen : null;
  // (c) original planner forecast as a stabiliser
  const rateOrig = sku.base_forecast.reduce((a, b) => a + b, 0) / WEEKS;
  let wTy = rateTy != null ? Math.min(tyDen, 8) : 0;
  let wLy = rateLy != null ? Math.min(lyDen, 8) * 0.8 : 0;
  let wOrig = 2;
  if (isCont) { wTy *= 2.4; wLy *= 0.3; wOrig = 1; }   // continuity: track this year's actual run-rate
  // On a GENERATED forecast year the "original" base_forecast isn't an independent planner
  // forecast — it's just the previous model's rollover. Anchoring the level on it is circular
  // and biases low (any line that outsold its old plan gets dragged back down), so we keep it
  // only as a light stabiliser here and lean on realised sales (LY) instead.
  if (M && +M.data_week === 1) wOrig *= 0.25;
  // Down-weight this year's run-rate when only a small share of the product's annual
  // demand has actually been observed (e.g. a Christmas line seen only in its quiet
  // off-season): otherwise those near-zero off-season weeks drag the demand rate down
  // and the whole line gets under-forecast. Full weight only once ~half the year's
  // demand mass is in. Continuity lines (mild shape) accumulate mass ~linearly so are
  // barely affected once mid-year.
  if (rateTy != null) {
    const totProf = prof.reduce((a, b) => a + b, 0) || WEEKS;
    wTy *= clamp((tyDen / totProf) / 0.5, 0, 1);
  }
  let D = (wTy * (rateTy || 0) + wLy * (rateLy || 0) + wOrig * rateOrig) / (wTy + wLy + wOrig);
  if (!isFinite(D) || D < 0) D = rateOrig;
  const cap = 4 * Math.max(rateOrig, rateLy || 0, 0.5);   // guard runaway numbers; don't clip a strong realised rate by a low prior forecast
  // optional whole-forecast year-on-year growth uplift (Settings → Forecast). Applied to the
  // modelled output only, so Target Sales mode (which re-normalises to its £ target) is unaffected.
  const growth = 1 + clamp(growthPctFor(YEAR), -90, 500) / 100;
  const modeled = new Array(WEEKS);
  for (let w = 0; w < WEEKS; w++) {
    let m = Math.min(D, cap) * prof[w];
    if (se.useWeather && weatherWeeks()) {
      const an = weatherWeeks()[w + 1];
      if (an && typeof an.anomaly === 'number' && seasonal) {
        const sens = (se.weatherStrength ?? 0.5) * 0.06;
        const dir = /summer/i.test(sku.season) ? 1 : -1;
        m *= 1 + dir * clamp(an.anomaly, -8, 8) * sens;
      }
    }
    modeled[w] = Math.max(0, (1 - strength) * sku.base_forecast[w] + strength * m) * growth;
  }
  return { prof, seasonal, isCont, rateTy, rateLy, rateOrig, wTy, wLy, wOrig, D: Math.min(D, cap), suspectCount, modeled, growth };
}

// ---- per-year forecast mode + parameters ----
// SETTINGS.seasonality.byYear[year] = { mode:'off'|'seasonality'|'target', strength, growth, target }.
// Each year's forecast is built independently; weather / own-shape / location are shared.
function seasonCfg(year) {
  const by = (SETTINGS.seasonality && SETTINGS.seasonality.byYear) || {};
  return by[String(year)] || null;
}
function seasonModeFor(year) { const c = seasonCfg(year); return (c && c.mode) || 'off'; }
function seasonActiveFor(year) { return seasonModeFor(year) !== 'off'; }   // this year's forecast is re-modelled
function seasonStrengthFor(year) { const c = seasonCfg(year); return (c && c.strength != null) ? +c.strength : 0.7; }
function targetValueFor(year) {   // the £ sales target set for a year in Target mode (0 = none)
  const c = seasonCfg(year);
  return (c && c.mode === 'target' && +c.target > 0) ? +c.target : 0;
}
function growthPctFor(year) {      // YoY growth % applied in Seasonality mode (0 = none / other modes)
  const c = seasonCfg(year);
  return (c && c.mode === 'seasonality' && isFinite(+c.growth)) ? +c.growth : 0;
}
// ---- quick forecast controls (the Plan page's forecast pill) ----
// Change the loaded year's mode / strength / growth / target straight from the pill, with
// the same rules as Settings → Forecast: Original removes the year's entry; Target needs a
// positive £ target (seeded from the current modelled demand). Each committed change is
// saved + logged, re-models the forecast and leaves existing rebuys alone (flagged stale).
const FC_GROWTH_MIN = -30, FC_GROWTH_MAX = 50;
function fcTargetRange(base) {             // slider span for the £ target: 50%–200% of the base
  const b = Math.max(10000, base || 0);
  const step = b >= 5e6 ? 50000 : b >= 1e6 ? 10000 : 1000;
  return { min: Math.floor(b * 0.5 / step) * step, max: Math.ceil(b * 2 / step) * step, step };
}
function fcQuickHtml(mode, se) {
  const radio = (v, lbl) => `<label class="fcq-mode${mode === v ? ' on' : ''}"><input type="radio" name="fcq-mode" value="${v}"${mode === v ? ' checked' : ''}>${lbl}</label>`;
  let h = `<div class="dd-sec">${YEAR} forecast mode</div>`
    + `<div class="fcq-modes">${radio('off', '📈 Original')}${radio('seasonality', '🌦️ Seasonality')}${radio('target', '🎯 Target')}</div>`;
  if (mode === 'seasonality') {
    const pct = Math.round(seasonStrengthFor(YEAR) * 100), gp = growthPctFor(YEAR);
    h += `<label class="fcq-row">Model strength <span class="fcq-num"><input type="number" id="fcq-strength-num" min="0" max="100" step="1" value="${pct}" title="Type a strength (0–100) and press Enter">%</span>`
      + `<input type="range" id="fcq-strength" min="0" max="100" step="5" value="${pct}"></label>`
      + `<small>0% = original forecast · 100% = fully model-driven</small>`
      + `<label class="fcq-row">Year-on-year growth <span class="fcq-num"><input type="number" id="fcq-growth-num" min="-90" max="500" step="0.5" value="${gp}" title="Type a growth % (−90 to +500) and press Enter — beyond the slider's range is fine">%</span>`
      + `<input type="range" id="fcq-growth" min="${FC_GROWTH_MIN}" max="${FC_GROWTH_MAX}" step="1" value="${Math.max(FC_GROWTH_MIN, Math.min(FC_GROWTH_MAX, gp))}"></label>`
      + `<small>Scales the whole ${YEAR} forecast for expected growth beyond history (0 = pure history)</small>`
      + (se.useWeather ? `<small>${esc(weatherSummary())}</small>` : '');
  } else if (mode === 'target') {
    const tgt = targetValueFor(YEAR), r = fcTargetRange(tgt);
    h += `<label class="fcq-row">Target sales <b id="fcq-target-val">${fmtGBPk(tgt)}</b>`
      + `<input type="range" id="fcq-target" min="${r.min}" max="${r.max}" step="${r.step}" value="${Math.round(tgt)}"></label>`
      + `<div class="fcq-exact">Exact £ <input type="number" id="fcq-target-num" min="0" step="1000" value="${Math.round(tgt)}"></div>`
      + `<small>Modelled demand ${fmtGBPk(forecastDemandTotal())} · the slider spans 50%–200% of the target; type an exact figure for anything outside it</small>`;
  } else {
    h += `<small>The imported / rolled-over forecast is used as-is. Pick Seasonality or Target to re-model ${YEAR}.</small>`;
  }
  h += `<div class="fc-links"><a id="season-edit-link">All forecast settings…</a></div>`;
  return h;
}
function fcQuickSet(patch, label, keepOpen = true) {
  const by = seasonYears(), y = String(YEAR);
  const next = Object.assign({ mode: 'off' }, by[y] || {}, patch);
  if (next.mode === 'off') delete by[y];
  else {
    const o = { mode: next.mode, strength: next.strength != null ? +next.strength : 0.7 };
    if (next.mode === 'seasonality') o.growth = isFinite(+next.growth) ? +next.growth : 0;
    if (next.mode === 'target') o.target = +next.target > 0 ? Math.round(+next.target) : Math.round(forecastDemandTotal());
    by[y] = o;
  }
  labelNextSave(label || `Forecast mode · ${y}`);
  markDirty();
  if (PROPOSED && PROPOSED.size) REBUY_STALE = true;   // rebuys are never rebuilt for you
  if (keepOpen) reopenDD = 'dd-forecast';              // keep the pill open across the re-render
  applySeasonality();
}
function wireFcQuick() {
  const dd = document.getElementById('dd-forecast'); if (!dd) return;
  dd.querySelectorAll('input[name="fcq-mode"]').forEach(r => r.addEventListener('change', () => {
    const lbl = { off: 'Original', seasonality: 'Seasonality', target: 'Target sales' }[r.value];
    fcQuickSet({ mode: r.value }, `Forecast mode: ${lbl} · ${YEAR}`);
  }));
  // sliders: live readout while dragging, commit (re-model) on release
  const slider = (id, fmt, commit) => {
    const el = document.getElementById(id); if (!el) return;
    const out = document.getElementById(id + '-val');
    el.addEventListener('input', () => { if (out) out.textContent = fmt(+el.value); });
    el.addEventListener('change', () => commit(+el.value));
  };
  // a slider paired with a typeable % box: dragging updates the box, typing a value and
  // pressing Enter (or leaving the box) clamps it, moves the slider and commits
  const paired = (id, lo, hi, commit) => {
    const sl = document.getElementById(id), box = document.getElementById(id + '-num');
    if (!sl || !box) return;
    sl.addEventListener('input', () => { box.value = sl.value; });
    sl.addEventListener('change', () => commit(+sl.value));
    box.addEventListener('focus', () => box.select());
    box.addEventListener('change', () => {
      const v = parseFloat(box.value);
      if (!isFinite(v)) { box.value = sl.value; return; }
      const c = Math.min(hi, Math.max(lo, v));
      box.value = c; sl.value = c;
      commit(c, document.activeElement === box);   // Enter keeps the pill open; clicking away lets it close
    });
  };
  paired('fcq-strength', 0, 100, (v, keep) => fcQuickSet({ strength: v / 100 }, `Forecast strength ${v}% · ${YEAR}`, keep));
  paired('fcq-growth', -90, 500, (v, keep) => fcQuickSet({ growth: v }, `Forecast growth ${v > 0 ? '+' : ''}${v}% · ${YEAR}`, keep));
  slider('fcq-target', v => fmtGBPk(v), v => fcQuickSet({ target: v }, `Sales target ${fmtGBPk(v)} · ${YEAR}`));
  const num = document.getElementById('fcq-target-num');
  if (num) num.addEventListener('change', () => {
    const v = Math.round(parseFloat(num.value));
    if (v > 0) fcQuickSet({ target: v }, `Sales target ${fmtGBPk(v)} · ${YEAR}`, document.activeElement === num);
  });
}
function seasonYears() {           // forecast byYear map, creating it on first use
  const s = SETTINGS.seasonality || (SETTINGS.seasonality = {});
  return s.byYear || (s.byYear = {});
}
// Migrate the old global enabled/strength/targetMode + per-year target/growth maps into byYear.
function migrateSeasonality(s) {
  if (s && !s.byYear) {
    const by = {}, tby = s.targetByYear || {}, gby = s.growthByYear || {};
    const str = s.strength != null ? s.strength : 0.7;
    for (const y of new Set([...Object.keys(tby), ...Object.keys(gby)])) {
      const t = +tby[y] || 0, g = +gby[y] || 0;
      if (s.targetMode && t > 0) by[y] = { mode: 'target', target: t, strength: str, growth: g };
      else if (s.enabled) by[y] = { mode: 'seasonality', strength: str, growth: g, target: t };
    }
    s.byYear = by;
    delete s.enabled; delete s.strength; delete s.targetMode; delete s.targetByYear; delete s.growthByYear;
  }
  return s;
}
function buildModeledForecasts() {
  MODELED = new Map();
  const mode = seasonModeFor(YEAR);
  if (mode === 'off') return;
  calibrateSeasonalShapes(SETTINGS.current_week);   // calibrate peaks from actual sales history
  if (mode === 'target') { buildTargetForecasts(targetValueFor(YEAR)); return; }
  // A pinned forecast (sku.fc_pinned, e.g. a sell-through plan for a line with no sales
  // history) is a deliberate weekly plan: the seasonality / target model leaves it as set
  // rather than re-modelling it, so its base_forecast is what the plan shows and sells.
  for (const sku of M.skus) if (!sku.fc_pinned) MODELED.set(sku.id, computeSkuModel(sku).modeled);
}

// Target Sales mode: distribute an overall £ sales target across products by their
// recency-weighted historical sales weight (the model's de-seasonalised demand D,
// which favours the most recent year), shaped weekly by each product's seasonality
// + category profile, then normalised so the whole-sheet forecast value hits target.
function buildTargetForecasts(target) {
  const se = SEASON(), cur = SETTINGS.current_week;
  const info = [];
  let sumHistVal = 0;
  for (const sku of M.skus) {
    if (sku.fc_pinned) continue;                    // pinned plan: kept as set (counted as fixed below)
    const m = computeSkuModel(sku);                 // gives prof + D (recency-weighted demand rate)
    const histUnits = Math.max(0, m.D * WEEKS);     // annual units implied by weighted history
    const histVal = histUnits * (sku.asp || 0);     // weight the target by £ contribution
    sumHistVal += histVal;
    info.push({ sku, prof: m.prof, histUnits });
  }
  if (sumHistVal <= 0) { for (const sku of M.skus) if (!sku.fc_pinned) MODELED.set(sku.id, computeSkuModel(sku).modeled); return; }
  for (const it of info) {
    const U = target * it.histUnits / sumHistVal;   // annual target units for this product (Σ value = target)
    const profSum = it.prof.reduce((a, b) => a + b, 0) || WEEKS;
    const arr = new Array(WEEKS);
    for (let w = 0; w < WEEKS; w++) {
      let v = U * it.prof[w] / profSum;             // weekly split by seasonality (profile mean 1)
      if (se.useWeather && weatherWeeks() && /summer|winter/i.test(it.sku.season || '')) {
        const an = weatherWeeks()[w + 1];
        if (an && typeof an.anomaly === 'number') {
          const sens = (se.weatherStrength ?? 0.5) * 0.06, dir = /summer/i.test(it.sku.season) ? 1 : -1;
          v *= 1 + dir * clamp(an.anomaly, -8, 8) * sens;
        }
      }
      arr[w] = Math.max(0, v);
    }
    MODELED.set(it.sku.id, arr);
  }
  // normalise the modelled FUTURE weeks so past actuals + future forecast value = target
  // (exact for forecast years where cur=1; corrects rounding / weather / banked actuals)
  const mult = SETTINGS.multiplier || 1;
  let pastVal = 0, futureVal = 0;
  for (const sku of M.skus) {
    const mod = MODELED.get(sku.id), asp = sku.asp || 0;
    for (let w = 0; w < WEEKS; w++) {
      if ((w + 1) < cur) pastVal += (sku.actual[w] || 0) * asp;
      else if (!mod) pastVal += (sku.base_forecast[w] || 0) * mult * asp;   // pinned: a fixed part of the target
      else futureVal += (mod[w] || 0) * mult * asp;
    }
  }
  if (futureVal > 0) {
    const k = Math.max(0, (target - pastVal) / futureVal);
    for (const sku of M.skus) { const mod = MODELED.get(sku.id); if (mod) for (let w = 0; w < WEEKS; w++) if ((w + 1) >= cur) mod[w] *= k; }
  }
}
// Uncapped whole-sheet forecast demand value (Σ forecast units × ASP) — used to
// show how close the modelled forecast lands to the sales target.
function forecastDemandTotal() {
  let v = 0;
  for (const sku of M.skus) { const r = RES.get(sku.id); if (r) for (let w = 0; w < WEEKS; w++) v += r.forecast[w] * (sku.asp || 0); }
  return v;
}

function computeAll() {
  RES = new Map();
  RESC = new Map();      // results WITH proposed rebuys, only for SKUs that have any
  for (const sku of M.skus) {
    RES.set(sku.id, computeSku(sku));
    const prop = PROPOSED && PROPOSED.get(sku.id);
    // combined (committed + proposed) sales is stock-dependent, so re-simulate those SKUs
    if (prop && prop.some(v => v)) RESC.set(sku.id, computeSku(sku, combinedOrder(sku.id)));
  }
  AGG = aggregateOver(M.skus);
  tagsInvalidate();      // condition tags are derived from these results
}
// Roll the per-SKU results up into the whole-plan + per-supplier aggregates. Split out of
// computeAll so a filtered view (Summary) can re-aggregate a SUBSET from the same RES
// without recomputing anything, and get an object of exactly the same shape.
function aggregateOver(skus) {
  const bySup = new Map();
  const g = { sales: zeros(), units: zeros(), fob: zeros(), cbm: zeros(), shv: zeros(),
              fcUnits: zeros(), fcSales: zeros(), sold: zeros(), pallet: zeros(), stillage: zeros(), racking: zeros(), largePallet: zeros() };
  const cSales = zeros(), cSold = zeros();         // sales value / selling units with committed + proposed orders
  let propUnits = 0, propFob = 0, propCbm = 0;     // proposed-rebuy additions (purely additive)
  for (const sku of skus) {
    const r = RES.get(sku.id);
    if (!r) continue;
    let s = bySup.get(sku.supplier);
    if (!s) { s = { sales: zeros(), units: zeros(), fob: zeros(), cbm: zeros(), shv: zeros(), fcUnits: zeros(), fcSales: zeros(), sold: zeros(), fcValue: 0, covNum: 0, covDen: 0 }; bySup.set(sku.supplier, s); }
    // forecast value (uncapped) + stocked-in coverage (committed supply vs forecast demand)
    const fcUnitsSku = r.forecast.reduce((a, b) => a + b, 0);
    const supplySku = (sku.stock_now || 0) + (ORDERS[sku.id] || EMPTY53).reduce((a, b) => a + b, 0);
    const fcValueSku = fcUnitsSku * (sku.asp || 0);
    s.fcValue += fcValueSku;
    if (fcUnitsSku > 0) { const w8 = fcValueSku || fcUnitsSku; s.covNum += (supplySku / fcUnitsSku) * w8; s.covDen += w8; }
    const asp = sku.asp || 0;
    for (let w = 0; w < WEEKS; w++) {
      const fcv = r.forecast[w] * asp;             // uncapped forecast sales £ (the plan)
      s.sales[w] += r.value[w];  s.units[w] += r.orders[w]; s.fob[w] += r.fobRow[w];
      s.cbm[w] += r.cbmRow[w];   s.shv[w] += r.shv[w];      s.fcUnits[w] += r.forecast[w]; s.fcSales[w] += fcv;
      s.sold[w] += r.sold[w];    g.sold[w] += r.sold[w];
      g.sales[w] += r.value[w];  g.units[w] += r.orders[w]; g.fob[w] += r.fobRow[w];
      g.cbm[w] += r.cbmRow[w];   g.shv[w] += r.shv[w];      g.fcUnits[w] += r.forecast[w]; g.fcSales[w] += fcv;
      if (sku.fpq > 0 && sku.pallet_type) {
        const sp = Math.ceil(r.stock[w] / sku.fpq);
        if (sku.pallet_type === 'Pallet') g.pallet[w] += sp;
        else if (sku.pallet_type === 'Stillage') g.stillage[w] += sp;
        else if (sku.pallet_type === 'Racking') g.racking[w] += sp;
        else if (sku.pallet_type === 'Large Pallet') g.largePallet[w] += sp;
      }
    }
    // proposed-rebuy uplift: sales come from the pre-simulated combined run (RESC),
    // FOB/units/CBM are additive so they sum straight from the proposal row
    const prop = PROPOSED && PROPOSED.get(sku.id);
    const cRes = RESC && RESC.get(sku.id);
    const src = cRes || r;
    for (let w = 0; w < WEEKS; w++) { cSales[w] += src.value[w]; cSold[w] += src.sold[w]; }
    if (cRes && prop) for (let w = 0; w < WEEKS; w++) {
      const q = prop[w] || 0;
      if (q) { propUnits += q; propFob += q * (sku.fob || 0); propCbm += q * (sku.cbm || 0); }
    }
  }
  const cap = SETTINGS.capacities;
  const rackWebsa = cap.racking_websa + cap.racking_refit;
  const rackTotal = cap.racking_websa + cap.racking_express + cap.racking_refit;
  const stillTotal = cap.stillage_websa + cap.stillage_lough + cap.stillage_express + (cap.stillage_free || 0);
  g.containers = g.cbm.map(v => v / SETTINGS.container_cbm);
  g.rackUseWebsa = g.pallet.map((p, w) => (p + g.racking[w]) / rackWebsa);
  g.rackUseTotal = g.pallet.map((p, w) => (p + g.racking[w]) / rackTotal);
  g.stillUseWebsa = g.stillage.map(v => v / cap.stillage_websa);
  g.stillUseTotal = g.stillage.map(v => v / stillTotal);
  const largeTotal = +cap.large_pallet || 0;              // 0 until the capacity is entered in Settings
  g.largeUse = g.largePallet.map(v => largeTotal > 0 ? v / largeTotal : 0);
  const sum = a => a.reduce((x, y) => x + y, 0);
  g.totSales = sum(g.sales); g.totFob = sum(g.fob); g.totUnits = sum(g.units);
  g.totCbm = sum(g.cbm); g.totContainers = g.totCbm / SETTINGS.container_cbm;
  // committed / proposed split for the whole-plan totals band
  g.totSalesProposed = sum(cSales) - g.totSales;          // stock-dependent sales uplift
  g.totSold = sum(g.sold); g.totSoldProposed = sum(cSold) - g.totSold;   // selling units, same basis
  g.totFobProposed = propFob;
  g.totUnitsProposed = propUnits;
  g.totCbmProposed = propCbm;
  g.totContainersProposed = propCbm / SETTINGS.container_cbm;
  g.peakShv = Math.max(...g.shv); g.peakShvWk = g.shv.indexOf(g.peakShv) + 1;
  g.peakRack = Math.max(...g.rackUseTotal); g.peakRackWk = g.rackUseTotal.indexOf(g.peakRack) + 1;
  g.peakStill = Math.max(...g.stillUseTotal); g.peakStillWk = g.stillUseTotal.indexOf(g.peakStill) + 1;
  g.peakLarge = Math.max(...g.largeUse); g.peakLargeWk = g.largeUse.indexOf(g.peakLarge) + 1;
  for (const s of bySup.values()) {
    s.forecastValue = s.fcValue;
    s.stockedPct = s.covDen > 0 ? (s.covNum / s.covDen) * 100 : null;
  }
  return { g, bySup };
}

/* ---------------- persistence ---------------- */
function markDirty() {
  document.getElementById('save-status').textContent = 'Saving…';
  clearTimeout(saveTimer);
  saveTimer = setTimeout(saveNow, 1200);
}
async function saveNow() {
  clearTimeout(saveTimer); saveTimer = null;
  try {
    const label = CHANGE_LABEL || 'Manual edits'; CHANGE_LABEL = null;
    const r = await fetch('/api/save?year=' + encodeURIComponent(YEAR), { method: 'POST', headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ orders: ORDERS, settings: SETTINGS, proposed: serializeProposed(), changeLabel: label }) });
    const j = await r.json();
    document.getElementById('save-status').textContent = j.ok
      ? 'Saved ' + new Date().toLocaleTimeString('en-GB', { hour: '2-digit', minute: '2-digit' })
      : 'Save failed!';
  } catch { document.getElementById('save-status').textContent = 'Save failed!'; }
}
window.addEventListener('beforeunload', e => { savePlanPlace(); if (saveTimer) { saveNow(); e.preventDefault(); } });
window.addEventListener('pagehide', () => savePlanPlace());
// Remember the Plan grid's scroll position so reopening the app lands on the same rows.
// Keyed to the year/supplier/search it was taken in — restored only when those match.
function savePlanPlace() {
  const s = currentView === 'plan' ? planScrollSnap() : null;
  if (s) savePref('tp_planScroll', { year: YEAR, sup: currentSupplier, term: searchTerm, top: s.top, left: s.left });
}
function restorePlanPlace() {
  const p = loadPref('tp_planScroll', null);
  if (p && currentView === 'plan' && p.year === YEAR && p.sup === currentSupplier && p.term === searchTerm) planScrollRestore(p);
}
// Remember the prior-year-end stock a forecast year was last chained to, so we can tell
// when a year's rebuy suggestions have gone stale (not on every visit).
function persistStockbase(obj) {
  fetch('/api/save?year=' + encodeURIComponent(YEAR), { method: 'POST',
    headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify({ stockbase: obj }) }).catch(() => {});
}

/* ---------------- whole-plan totals band ---------------- */
function totalsHtml() {
  const g = AGG.g;
  let live = 0, notlive = 0;
  for (const s of M.skus) { if (isRemoved(s)) continue; if (s.status === 'Live') live++; else if (s.status === 'Not Live') notlive++; }
  const num = n => Math.round(n).toLocaleString('en-GB');
  const simple = (v, l) => `<div class="tb-item"><div class="v">${v}</div><div class="l">${l}</div></div>`;
  // committed / proposed / total: the big value is the total (committed + proposed); a
  // small teal "+x" shows the proposed-rebuy part only when there is one, and the full
  // committed + proposed split is on hover — keeps the band to one compact row
  const broken = (com, prop, fmt, l) => {
    const hasProp = Math.abs(prop) >= 0.5;
    const tip = `${l}: ${fmt(com)} committed + ${fmt(prop)} proposed = ${fmt(com + prop)}`;
    return `<div class="tb-item tb-bd" title="${esc(tip)}"><div class="v">${fmt(com + prop)}`
      + (hasProp ? `<span class="tb-prop">${prop > 0 ? '+' : ''}${fmt(prop)}</span>` : '')
      + `</div><div class="l">${l}</div></div>`;
  };
  return '<div class="tb-title">Whole&#8209;plan totals</div>'
    + broken(g.totSales, g.totSalesProposed, fmtGBPk, 'Forecast sales ' + YEAR)
    + broken(g.totSold, g.totSoldProposed, num, 'Selling units ' + YEAR)
    + broken(g.totFob, g.totFobProposed, fmtGBPk, 'Order FOB spend')
    + broken(g.totUnits, g.totUnitsProposed, num, 'Order units')
    + broken(g.totCbm, g.totCbmProposed, v => num(v) + ' cbm', 'Order volume')
    + broken(g.totContainers, g.totContainersProposed, v => v.toFixed(1), 'Containers')
    + simple(`<span class="c-live">${live}</span> / <span class="c-notlive">${notlive}</span>`, 'SKUs Live / Not Live')
    + simple(fmtGBPk(g.peakShv), 'Peak stock £ · W' + g.peakShvWk)
    + simple((g.peakRack * 100).toFixed(0) + '%', 'Peak racking · W' + g.peakRackWk)
    + simple((g.peakStill * 100).toFixed(0) + '%', 'Peak stillage · W' + g.peakStillWk);
}
function fillTotals() {
  const el = document.getElementById('totals-band');
  if (el) el.innerHTML = totalsHtml();
}

/* ---------------- sidebar ---------------- */
// A search term naming a condition tag ("overstocked", "npd", "nopo"…) filters by that
// tag rather than by text — no product code or name contains those words. Anything else
// stays a plain code/name search, and a supplier name still matches on text.
// Graveyard: a delisted product that has dropped off the Buying Report. It stays in
// every total (its history is real) but is kept off the Plan, sidebar, tags + search.
function isRemoved(sku) { return !!(sku && sku.removed_at); }
function skuMatchesTerm(k, term) {
  if (isRemoved(k)) return false;
  const tag = tagTermId(term);
  if (tag) return skuTags(k).includes(tag);
  return k.code.toLowerCase().includes(term) || (k.name || '').toLowerCase().includes(term);
}
function supplierMatches(sup, term) {
  if (!tagTermId(term) && sup.name.toLowerCase().includes(term)) return true;
  return M.skus.some(k => k.supplier === sup.name && skuMatchesTerm(k, term));
}
function supForecastValue(name) { const t = AGG.bySup.get(name); return t ? (t.forecastValue || 0) : 0; }
function stockedClass(pct) {
  if (pct == null) return 'stk-na';
  if (pct < 50) return 'stk-lo';
  if (pct < 90) return 'stk-mid';
  if (pct <= 115) return 'stk-ok';
  return 'stk-over';
}
// Supplier names that have any uncommitted Proposed Rebuy stock (one pass over PROPOSED).
function suppliersWithProposed() {
  const set = new Set();
  if (!PROPOSED) return set;
  for (const [id, arr] of PROPOSED) if (arr.some(v => v)) { const s = skuById.get(id); if (s) set.add(s.supplier); }
  return set;
}
// Toggle one supplier's sidebar caution flag without re-rendering the whole list.
function updateSupWarnIcon(supName) {
  const item = [...document.querySelectorAll('.sup-item')].find(el => el.dataset.sup === supName);
  if (!item) return;
  let has = false;
  if (PROPOSED) for (const sku of M.skus) { if (sku.supplier !== supName) continue; const p = PROPOSED.get(sku.id); if (p && p.some(v => v)) { has = true; break; } }
  const warn = item.querySelector('.si-warn');
  if (has && !warn) {
    const el = document.createElement('span');
    el.className = 'si-warn'; el.textContent = '⚠';
    el.title = 'Has Proposed Rebuy stock not yet committed — needs attention';
    item.insertBefore(el, item.firstChild);
  } else if (!has && warn) warn.remove();
}
function renderSidebar() {
  const term = searchTerm.toLowerCase();
  const liveSups = new Set(M.skus.filter(k => !isRemoved(k)).map(k => k.supplier));
  const anySkus = new Set(M.skus.map(k => k.supplier));
  let sups = M.suppliers.filter(s => (liveSups.has(s.name) || !anySkus.has(s.name)) && (!term || supplierMatches(s, term)));
  const metric = supForecastValue;
  if (sortMode === 'value-desc') sups = sups.slice().sort((a, b) => metric(b.name) - metric(a.name));
  else if (sortMode === 'value-asc') sups = sups.slice().sort((a, b) => metric(a.name) - metric(b.name));
  else if (sortMode === 'name') sups = sups.slice().sort((a, b) => a.name.localeCompare(b.name));

  const sortLabel = { 'value-desc': `forecast value, high→low`, 'value-asc': `forecast value, low→high`,
                      'name': 'supplier name (A–Z)', 'default': 'workbook order' }[sortMode];
  const legend = document.getElementById('sidebar-legend');
  legend.innerHTML =
    `Sorted by <b>${sortLabel}</b> · <b>£ = forecast sales value</b> (demand × price, uncapped) · <b>% = stocked-in</b> (committed supply vs forecast; &lt;100% needs orders, &gt;100% overstock)`;
  legend.title = legend.textContent;
  document.querySelectorAll('.sortbtn').forEach(b => b.classList.toggle('active', b.dataset.sort === sortMode));
  renderTagQuick(term);
  renderSearchExport();

  const list = document.getElementById('supplier-list');
  const withProp = suppliersWithProposed();
  list.innerHTML = sups.map(s => {
    const t = AGG.bySup.get(s.name) || {};
    const fc = t.forecastValue || 0, pct = t.stockedPct;
    const nm = titleCase(s.name);
    const pctTxt = pct == null ? '–' : (pct >= 1000 ? '999+%' : Math.round(pct) + '%');
    const warn = withProp.has(s.name) ? `<span class="si-warn" title="Has Proposed Rebuy stock not yet committed — needs attention">⚠</span>` : '';
    return `<div class="sup-item${s.name === currentSupplier ? ' active' : ''}" data-sup="${esc(s.name)}">
      ${warn}<span class="n" title="${esc(nm)}">${esc(nm)}</span>
      <span class="si-fc" title="Forecast sales value (uncapped)">${fmtGBPk(fc)}</span>
      <span class="si-stk ${stockedClass(pct)}" title="Stocked-in %: committed supply vs forecast demand">${pctTxt}</span></div>`;
  }).join('') || `<div class="empty">${searchEmptyNote(term)}</div>`;
}
// "Export N products" under the search — only while a search is actually filtering.
function renderSearchExport() {
  const box = document.getElementById('search-export');
  if (!box) return;
  const n = searchMatches().length;
  if (!n) { box.innerHTML = ''; return; }
  const label = searchLabel();
  box.innerHTML = `<button id="btn-search-export" title="Download these ${n} products as an Excel workbook — supplier, category, stock, cover, forecast, price and margin — for planning promotions or marketing">`
    + `&#11015; Export ${n} <b>${esc(label)}</b> product${n === 1 ? '' : 's'}</button>`;
  document.getElementById('btn-search-export').addEventListener('click', exportSearch);
}
// Why a search found nothing. A tag search that comes up empty is easy to mistake for a
// broken filter, so name the tag and — for the year-scoped NPD tag — say where to look.
function searchEmptyNote(term) {
  const id = tagTermId(term);
  if (!id) return 'No match';
  const d = TAG_DEF[id];
  let s = `No products are tagged <b>${esc(d.label)}</b> in ${YEAR}.`;
  if (id === 'npd') {
    s += ` NPD only shows in the plan year a product was entered for, so check the other`
      + ` years — and note a product added for a later year isn't in this year's plan at all.`;
  }
  return s;
}

/* ---------------- plan view ---------------- */
// Per-week sales value across the rows actually on screen, so the figure in the header
// describes the grid beneath it (identical to the whole supplier when nothing is
// filtered out). Uses the combined committed + proposed value where proposals exist.
function weekSalesFor(skus) {
  const out = zeros();
  for (const sku of skus) {
    const v = ((RESC && RESC.get(sku.id)) || RES.get(sku.id) || {}).value;
    if (!v) continue;
    for (let w = 0; w < WEEKS; w++) out[w] += v[w];
  }
  return out;
}
// Compact £ for the week header. Deliberately narrower than the w/c date already sitting
// under the week number, so adding it can never widen a column — with 53 of them, any
// extra width costs real horizontal space.
function fmtGBPtight(n) {
  const a = Math.abs(n);
  if (a < 0.5) return '';
  if (a < 1000) return '£' + Math.round(n);
  if (a < 10000) return '£' + (n / 1000).toFixed(1) + 'k';
  if (a < 1e6) return '£' + Math.round(n / 1000) + 'k';
  return '£' + (n / 1e6).toFixed(2) + 'm';
}
function headerRow(propWeeks, sales) {
  const hw = highlightWeek();
  let h = '<tr><th class="lbl">Week</th>';
  for (let w = 1; w <= WEEKS; w++) {
    const cls = [w === hw ? 'curwk' : '', propWeeks && propWeeks.has(w) ? 'has-prop' : ''].filter(Boolean).join(' ');
    const tip = propWeeks && propWeeks.has(w) ? ' title="Proposed rebuy orders present in this week"' : '';
    h += `<th class="${cls}"${tip}>W${w}<span class="d">${weekDate(w)}</span>`
      + (sales ? `<span class="hs" data-hs="${w - 1}" title="Week ${w} sales value on screen: ${fmtGBP(sales[w - 1])}">${fmtGBPtight(sales[w - 1])}</span>` : '')
      + `</th>`;
  }
  const tot = sales ? sales.reduce((a, b) => a + b, 0) : 0;
  return h + `<th>Total`
    + (sales ? `<span class="d">&nbsp;</span><span class="hs hs-tot" title="Total sales value on screen: ${fmtGBP(tot)}">${fmtGBPtight(tot)}</span>` : '')
    + `</th></tr>`;
}
// Keep the header's weekly sales in step with an order / rebuy edit, without re-rendering
// the whole grid (53 columns x every product is not cheap).
function refreshWeekSales() {
  const ths = document.querySelectorAll('.grid thead th .hs');
  if (!ths.length) return;
  const ids = new Set();
  // every rendered product, including ones collapsed shut — folding a row away
  // shouldn't change what the week totals say
  planSkuIdsOnScreen().forEach(id => ids.add(id));
  const skus = ids.size ? [...ids].map(id => skuById.get(id)).filter(Boolean)
                        : M.skus.filter(s => s.supplier === currentSupplier);
  const sales = weekSalesFor(skus);
  let tot = 0;
  for (const el of ths) {
    if (el.classList.contains('hs-tot')) continue;
    const w = +el.dataset.hs;
    tot += sales[w];
    el.textContent = fmtGBPtight(sales[w]);
    el.title = `Week ${w + 1} sales value on screen: ${fmtGBP(sales[w])}`;
  }
  const totEl = document.querySelector('.grid thead th .hs-tot');
  if (totEl) { totEl.textContent = fmtGBPtight(tot); totEl.title = `Total sales value on screen: ${fmtGBP(tot)}`; }
}

// Set of week numbers (1-based) that contain any proposed rebuy across the given SKUs.
function proposedWeekSet(skus) {
  const set = new Set();
  if (!PROPOSED) return set;
  for (const k of skus) {
    const arr = PROPOSED.get(k.id);
    if (!arr) continue;
    for (let w = 0; w < WEEKS; w++) if (arr[w]) set.add(w + 1);
  }
  return set;
}

// Rich hover-tooltip for one week of the PO row: each PO landing that week, its outstanding
// quantity, and the per-product breakdown — so when several containers share a week you can
// see what quantity is from which PO. `entries` = that week's schedule rows; `pos` = the
// supplier's PO→{lines} map (for the product lines).
function poWeekTipHtml(w, entries, pos) {
  let body = '', tot = 0;
  const seen = new Set();
  for (const e of entries) {
    if (seen.has(e.po)) continue; seen.add(e.po);
    const info = pos.get(e.po);
    const lines = info ? info.lines.slice().sort((a, b) => b.outstanding - a.outstanding) : [];
    const qty = info ? info.qty : e.qty;
    tot += qty;
    const tag = e.booked ? (e.container ? ` · ${esc(e.container)}` : '') : ' · not booked (PO due date)';
    body += `<div class="pt-po"><span class="pt-ponum${e.booked ? '' : ' pt-unbooked'}">${esc(e.po)}</span><b>${fmtU(qty)}</b></div>`
      + `<div class="pt-meta">${e.booked ? esc(e.basis) : 'awaiting container booking'}${e.status ? ' · ' + esc(e.status) : ''}${tag}</div>`;
    for (const l of lines.slice(0, 6)) body += `<div class="pt-line"><span>${esc(l.code)}</span><span>${fmtU(l.outstanding)}</span></div>`;
    if (lines.length > 6) body += `<div class="pt-line pt-more">…+${lines.length - 6} more product(s)</div>`;
  }
  const n = seen.size;
  return `<div class="st-wk">Week ${w} · w/c ${weekDate(w)}</div>${body}`
    + `<div class="pt-tot">${n} PO${n > 1 ? 's' : ''} · ${fmtU(tot)} units outstanding</div>`;
}
// Per-product hover tooltip for a Committed Orders cell: only the POs landing that week
// which carry THIS product, showing that product's outstanding units (not the whole week).
// Returns null if the hovered product isn't on any PO that week.
function poProductTipHtml(w, code) {
  if (!PO_SCHED_CUR || !PO_POS_CUR) return null;
  const entries = PO_SCHED_CUR[w];
  if (!entries || !entries.length) return null;
  let body = '', tot = 0, n = 0; const seen = new Set();
  for (const e of entries) {
    if (seen.has(e.po)) continue; seen.add(e.po);
    const info = PO_POS_CUR.get(e.po);
    const line = info && info.lines.find(l => l.code === code && l.outstanding > 0);
    if (!line) continue;                            // this PO doesn't carry the hovered product
    n++; tot += line.outstanding;
    const tag = e.booked ? (e.container ? ` · ${esc(e.container)}` : '') : ' · not booked (PO due date)';
    body += `<div class="pt-po"><span class="pt-ponum${e.booked ? '' : ' pt-unbooked'}">${esc(e.po)}</span><b>${fmtU(line.outstanding)}</b></div>`
      + `<div class="pt-meta">${e.booked ? esc(e.basis) : 'awaiting container booking'}${e.status ? ' · ' + esc(e.status) : ''}${tag}</div>`;
  }
  if (!n) return null;                              // hovered product not on any PO this week
  return `<div class="st-wk">Week ${w} · w/c ${weekDate(w)} · ${esc(code)}</div>${body}`
    + `<div class="pt-tot">${n} PO${n > 1 ? 's' : ''} · ${fmtU(tot)} units of this product</div>`;
}
// Sticky PO row (sits under the week header): which Purchase Order / container is bringing
// each week's stock for the supplier. Booked (from Qlik) vs not-yet-booked (PO due date);
// "No PO" where current/future committed stock has no matching booking. '' if no PO data.
function poRowHtml(supName) {
  PO_WEEK_TIP = {};
  if (!poDataReady()) return '';
  const sched = supplierPoSchedule(supName), com = supCommittedByWeek(supName), prop = supProposedByWeek(supName);
  const pos = supplierPOs(supName);                 // PO# -> { lines:[{code,outstanding,…}], qty }
  PO_SCHED_CUR = sched; PO_POS_CUR = pos;           // stash raw data for per-product cell tooltips
  const cur = SETTINGS.current_week, hw = highlightWeek();
  let cells = '', poCount = 0;
  for (let w = 1; w <= WEEKS; w++) {
    const entries = sched[w];
    let inner = '';
    if (entries && entries.length) {
      const seen = new Set();
      for (const e of entries) {
        if (seen.has(e.po)) continue; seen.add(e.po); poCount++;
        inner += `<span class="po-chip po-clk${e.booked ? '' : ' po-unbooked'}" data-po="${esc(e.po)}">${esc(e.po)}</span>`;
      }
      PO_WEEK_TIP[w] = poWeekTipHtml(w, entries, pos);   // rich per-PO breakdown for hover
    } else if (w >= cur && (com[w - 1] + prop[w - 1]) > 0.5) {
      inner = `<span class="po-chip po-none" title="Committed or proposed stock this week with no matching PO / container booking">No PO</span>`;
    }
    cells += `<td class="po-cell${w === hw ? ' curwk' : ''}" data-pw="${w}">${inner}</td>`;
  }
  return `<tr class="po-row"><td class="lbl">PO <span class="po-row-note">/ container</span></td>${cells}<td class="tot">${poCount || ''}</td></tr>`;
}

/* ---- NPD (New Product Development) tag ----
   A manually-entered product stores `npd_year` = the plan year it was entered for. The
   tag shows only while that year is the one being viewed, so a line added for 2027
   carries NPD across the whole 2027 plan and drops it as soon as you open 2028 — no
   dating logic or clean-up run needed. Clearing npd_year (Details dialog) removes it. */
function isNpd(sku) { return !!sku.npd_year && String(sku.npd_year) === String(YEAR); }
function npdBadge(sku) {
  if (!isNpd(sku)) return '';
  return `<span class="badge npd" title="New Product Development — first plan year (${esc(String(sku.npd_year))}). The tag drops automatically from ${+sku.npd_year + 1}.">NPD</span>`;
}
/* ================= product condition tags =================
   Derived, always-live labels ("Overstocked", "Overselling", …) computed from the plan
   itself rather than stored on the product. Each one is a quick search term on the Plan
   page and a chip on the product header, and every threshold is configurable in
   Settings → Tags. Tags are recomputed whenever the plan is recalculated. */
// `alert: false` = not raised on the Alerts tab by default (each tag's Alert switch in
// Settings → Tags & Alerts overrides it). Tests get (sku, metrics, params, result row).
const TAG_DEFS = [
  { id: 'npd', term: 'npd', label: 'NPD', sev: 'info', chip: false, alert: false, params: [],
    desc: 'Entered by hand for this plan year (drops next year).',
    test: (s) => isNpd(s) },
  { id: 'oos', term: 'oos', alias: ['out of stock'], label: 'Out of stock', sev: 'bad',
    params: [{ k: 'demand', lbl: 'with forecast over the next 4 weeks above N units', def: 4, step: 1 }],
    desc: 'No stock this week while the forecast still expects sales (Not Live lines excluded).',
    test: (s, m, p) => s.status !== 'Not Live' && m.stock <= 0 && m.fcNext4 > p.demand },
  { id: 'reorder', term: 'reorder', alias: ['needs ordering', 'order now'], label: 'Needs ordering', sev: 'bad',
    params: [{ k: 'buffer', lbl: 'stock (+ on order) runs out within lead time + N weeks', def: 4, step: 1 },
             { k: 'weeks', lbl: 'selling rate from the last N weeks of sales', def: 6, step: 1 },
             { k: 'rate', lbl: 'only if demand when it would land is at least N units / week', def: 2, step: 1 },
             { k: 'cover', lbl: 'suggested qty covers N weeks after arrival', def: 12, step: 1 }],
    desc: 'Live line whose stock plus everything on order runs out before a new order could land (at the higher of the forecast and the recent selling rate), with demand still there when it would arrive.',
    test: (s, m, p, r) => !!reorderInfo(s, m, p, r) },
  { id: 'nlorder', term: 'nlorder', alias: ['not live on order'], label: 'Not Live on order', sev: 'bad', params: [],
    desc: 'Marked Not Live but committed orders are still due to arrive — cancel them or set it Live.',
    test: (s, m) => s.status === 'Not Live' && m.comFuture > 0.5 },
  { id: 'overstocked', term: 'overstocked', label: 'Overstocked', sev: 'warn',
    params: [{ k: 'cover', lbl: 'weeks cover above', def: 20, step: 1 }],
    desc: 'Holding more cover than it needs at the current week.',
    test: (s, m, p) => m.cover != null && m.stock > 0 && m.cover > p.cover },
  { id: 'understocked', term: 'understocked', label: 'Understocked', sev: 'warn',
    params: [{ k: 'cover', lbl: 'weeks cover below', def: 4, step: 1 },
             { k: 'demand', lbl: 'and remaining forecast above N units', def: 50, step: 10 }],
    desc: 'Too little cover at the current week, with real demand still to come.',
    test: (s, m, p) => m.cover != null && m.fcRest > p.demand && m.cover < p.cover },
  { id: 'stockout', term: 'stockout', label: 'Stock-out', sev: 'bad',
    params: [{ k: 'weeks', lbl: 'within the next N weeks', def: 12, step: 1 },
             { k: 'demand', lbl: 'and remaining forecast above N units', def: 50, step: 10 }],
    desc: 'Projects to zero stock while the forecast still expects sales.',
    test: (s, m, p) => m.outWk > 0 && m.outWk <= SETTINGS.current_week + p.weeks && m.fcRest > p.demand },
  { id: 'trendup', term: 'trendup', alias: ['trending up'], label: 'Trending up', sev: 'good',
    params: [{ k: 'weeks', lbl: 'over the last N weeks', def: 6, step: 1 },
             { k: 'pct', lbl: 'ahead of forecast by more than %', def: 30, step: 5 },
             { k: 'units', lbl: 'and at least N units sold', def: 20, step: 5 }],
    desc: 'Recent weeks selling well ahead of forecast — check the forecast and cover before it runs short.',
    test: (s, m, p, r) => { const t = recentTrend(s, r, p.weeks); return !!t && t.fc > 0 && t.act >= p.units && t.pct >= p.pct; } },
  { id: 'trenddown', term: 'trenddown', alias: ['trending down'], label: 'Trending down', sev: 'warn',
    params: [{ k: 'weeks', lbl: 'over the last N weeks', def: 6, step: 1 },
             { k: 'pct', lbl: 'behind forecast by more than %', def: 30, step: 5 },
             { k: 'units', lbl: 'and at least N units forecast', def: 20, step: 5 }],
    desc: 'Recent weeks selling well behind forecast — the forecast (and any rebuy) may be too high.',
    test: (s, m, p, r) => { const t = recentTrend(s, r, p.weeks); return !!t && t.fc >= p.units && t.pct <= -p.pct; } },
  { id: 'nosales', term: 'nosales', alias: ['no sales'], label: 'No recent sales', sev: 'warn',
    params: [{ k: 'weeks', lbl: 'nothing sold in the last N weeks', def: 8, step: 1 },
             { k: 'units', lbl: 'while holding more than N units', def: 10, step: 5 }],
    desc: 'Holding stock but nothing has sold for weeks — dead, damaged or mis-listed stock.',
    test: (s, m, p) => m.stock > p.units && m.ytdWeeks >= p.weeks && m.noSaleWks >= p.weeks },
  { id: 'lowmargin', term: 'lowmargin', alias: ['low margin'], label: 'Low margin', sev: 'warn',
    params: [{ k: 'pct', lbl: 'margin on landed cost below %', def: 25, step: 1 }],
    desc: 'Selling price leaves little margin over the landed cost (ASP − landed) ÷ ASP.',
    test: (s, m, p) => m.margin != null && m.margin < p.pct },
  { id: 'overselling', term: 'overselling', label: 'Overselling', sev: 'good', alert: false,
    params: [{ k: 'pct', lbl: 'ahead of forecast by more than %', def: 15, step: 1 },
             { k: 'weeks', lbl: 'needs at least N weeks of actuals', def: 4, step: 1 }],
    desc: 'Banked sales running ahead of the plan year to date.',
    test: (s, m, p) => m.ytdWeeks >= p.weeks && m.ytdPct != null && m.ytdPct >= p.pct },
  { id: 'underselling', term: 'underselling', label: 'Underselling', sev: 'warn', alert: false,
    params: [{ k: 'pct', lbl: 'behind forecast by more than %', def: 15, step: 1 },
             { k: 'weeks', lbl: 'needs at least N weeks of actuals', def: 4, step: 1 }],
    desc: 'Banked sales running behind the plan year to date.',
    test: (s, m, p) => m.ytdWeeks >= p.weeks && m.ytdPct != null && m.ytdPct <= -p.pct },
  { id: 'rebuy', term: 'rebuy', label: 'Rebuy pending', sev: 'info', alert: false, params: [],
    desc: 'Has proposed rebuy stock that is not committed yet.',
    test: (s, m) => m.prop > 0.5 },
  { id: 'nopo', term: 'nopo', alias: ['no po'], label: 'No PO', sev: 'bad', alert: false, params: [],
    desc: 'Future stock arrivals with no matching PO or container booking.',
    test: (s, m) => m.noPo },
  { id: 'rundown', term: 'rundown', label: 'Run-down', sev: 'warn', alert: false,
    params: [{ k: 'units', lbl: 'stock still on hand above', def: 0, step: 1 }],
    desc: 'Not Live but still holding stock to sell through.',
    test: (s, m, p) => (s.status === 'Not Live') && m.stock > p.units },
  { id: 'slow', term: 'slow', label: 'Slow mover', sev: 'info', alert: false,
    params: [{ k: 'units', lbl: 'forecast units for the year below', def: 50, step: 10 }],
    desc: 'Very low forecast demand for the whole year.',
    test: (s, m, p) => m.fcYear < p.units },
  { id: 'nocost', term: 'nocost', label: 'Missing cost', sev: 'info', on: false, params: [],
    desc: 'No FOB, landed cost or selling price — figures will under-report.',
    test: (s) => !(+s.fob > 0) || !(+s.landed > 0) || !(+s.asp > 0) },
  { id: 'nospace', term: 'nospace', label: 'Missing space data', sev: 'info', on: false, params: [],
    desc: 'No units-per-pallet or pallet type — invisible to Warehouse Capacity.',
    test: (s) => !(+s.fpq > 0) || !s.pallet_type },
];
const TAG_DEF = Object.fromEntries(TAG_DEFS.map(d => [d.id, d]));
// Enabled state + thresholds, from SETTINGS.tags with each definition's defaults.
function tagCfg() {
  const saved = (SETTINGS && SETTINGS.tags) || {};
  const out = {};
  for (const d of TAG_DEFS) {
    const s = saved[d.id] || {};
    const p = {};
    for (const pr of d.params) p[pr.k] = Number.isFinite(+s[pr.k]) ? +s[pr.k] : pr.def;
    out[d.id] = { on: s.on != null ? !!s.on : (d.on !== false),
                  alert: s.alert != null ? !!s.alert : (d.alert !== false), p };
  }
  return out;
}
let TAG_CACHE = null;                       // sku.id -> [tag id]
let TAG_METRICS = null;                     // sku.id -> the derived figures the tags test on
let ALERT_TAGS = null;                      // sku.id -> [tag id] raised as alerts (own switch)
function tagsInvalidate() { TAG_CACHE = null; TAG_METRICS = null; ALERT_TAGS = null; ALERT_CACHE = null; }
/* ---- "Needs ordering": the reorder point, independent of the Rebuy planner ----
   Weekly demand from now = the higher of the plan's forecast and the recent selling rate
   (last N weeks of actual sales), the latter following the planner's seasonal shape
   (base forecast that week ÷ base forecast over the recent weeks, capped at 1) — so a line
   whose forecast is stale (sells 26/wk against 5/wk) trips, while a seasonal line winding
   down follows its curve. Past year end it reads next year's forecast (or this year's same
   week). Supply = stock this week + everything on order over the horizon (plan committed +
   proposed, this year and into next, or the Buying Report's outstanding purchases if
   larger). It fires when supply runs out within lead time + buffer weeks AND there is
   still real demand after an order placed now could land (avg ≥ the min rate) — so a
   Christmas line selling out in December doesn't ask for stock arriving in February. */
let NEXT_ORD = null;                        // { year, byCode: Map code -> { com, prop, fc } } for YEAR + 1
async function loadNextYearOrders() {
  const ny = String(+YEAR + 1), forYear = YEAR;
  NEXT_ORD = null;
  if (!YEARS.includes(ny)) return;
  try {
    const d = await (await fetch('/api/data?year=' + encodeURIComponent(ny))).json();
    if (forYear !== YEAR || !d || !d.master) return;          // the user moved on meanwhile
    const prop = d.proposed || {}, ord = d.orders || {}, byCode = new Map();
    const mult = +d.master.multiplier || 1;
    for (const k of d.master.skus || []) byCode.set(k.code, { com: ord[k.id] || null, prop: prop[k.id] || null,
      fc: (k.base_forecast || []).map(v => Math.round((+v || 0) * mult)) });
    NEXT_ORD = { year: ny, byCode };
    tagsInvalidate();
    updateAlertsTab();
    if (currentView === 'alerts') drawAlerts();
  } catch { /* next year unreadable — this year's orders still count */ }
}
function reorderInfo(s, m, p, r) {
  if (!r || s.status === 'Not Live' || isRemoved(s)) return null;
  const cur = SETTINGS.current_week || 1, i0 = Math.max(0, cur - 1);
  const mult = SETTINGS.multiplier || 1, base = s.base_forecast || EMPTY53;
  const nx = NEXT_ORD && NEXT_ORD.byCode.get(s.code);
  const lead = leadWeeks(supByName.get(s.supplier)), H = lead + Math.max(0, p.buffer), C = Math.max(1, p.cover);
  // recent selling rate + the planner's base forecast for the same weeks
  const n = Math.max(1, Math.round(p.weeks || 6)), aw = actualWeeks();
  let recent = 0, baseRecent = 0;
  if (aw >= n) for (let w = aw - n; w < aw; w++) { recent += +s.actual[w] || 0; baseRecent += (+base[w] || 0) * mult; }
  recent /= n; baseRecent /= n;
  const fcAt = i => i < WEEKS ? (r.forecast[i] || 0) : nx && nx.fc.length ? (nx.fc[i - WEEKS] || 0) : (r.forecast[i - WEEKS] || 0);
  const baseAt = i => i < WEEKS ? (+base[i] || 0) * mult : nx && nx.fc.length ? (nx.fc[i - WEEKS] || 0) : (+base[i - WEEKS] || 0) * mult;
  const dem = i => {
    const f = fcAt(i);
    if (!(recent > 0)) return f;
    const shape = baseRecent > 0 ? Math.min(1, baseAt(i) / baseRecent) : 1;
    return Math.max(f, recent * shape);
  };
  // demand after an order placed now could land — is there any point ordering?
  let post = 0;
  for (let i = i0 + lead; i < i0 + lead + C; i++) post += dem(i);
  if (!(post / C >= Math.max(0.01, p.rate))) return null;
  // what's on order over the horizon
  const com = ORDERS[s.id] || EMPTY53, prop = (PROPOSED && PROPOSED.get(s.id)) || EMPTY53;
  let planOn = 0;
  for (let i = i0 + 1; i <= i0 + H; i++) {
    if (i < WEEKS) planOn += (com[i] || 0) + (prop[i] || 0);
    else if (nx) planOn += ((nx.com && nx.com[i - WEEKS]) || 0) + ((nx.prop && nx.prop[i - WEEKS]) || 0);
  }
  const onOrder = Math.max(planOn, +s.os_purchases || 0);
  const stock = Math.max(0, m.stock || 0), supply = stock + onOrder;
  // walk demand forward until supply is used up
  let left = 0, rem = supply;
  for (let i = i0; i < i0 + H; i++) {
    const d = dem(i);
    if (rem >= d) { rem -= d; left++; continue; }
    left += d > 0 ? rem / d : 0; rem = -1; break;
  }
  if (rem >= 0) return null;                                   // lasts the whole horizon
  let need = 0;
  for (let i = i0; i < i0 + H + C; i++) need += dem(i);
  const rate = dem(i0), fc0 = fcAt(i0);
  return { rate, fc0, stale: rate > fc0 * 1.15 + 0.5, lead, H, stock, onOrder, left,
           runOut: cur + Math.floor(left), orderBy: cur + Math.floor(left) - lead,
           qty: Math.max(0, Math.ceil(need - supply)) };
}
// Last N completed weeks: banked actual units vs the forecast for the same weeks.
function recentTrend(sku, r, n) {
  const aw = actualWeeks();
  n = Math.max(1, Math.round(n || 1));
  if (!r || aw < n) return null;
  let act = 0, fc = 0;
  for (let w = aw - n; w < aw; w++) { act += +sku.actual[w] || 0; fc += +r.forecast[w] || 0; }
  return { act, fc, n, pct: fc > 0 ? ((act - fc) / fc) * 100 : null };
}
// Completed weeks holding actuals (the current week is still trading).
function actualWeeks() {
  const cur = SETTINGS.current_week || 1;
  return Math.max(0, Math.min(cur, (M && +M.data_week) || cur) - 1);
}
function buildTags() {
  const cfg = tagCfg(), cur = SETTINGS.current_week, aw = cur - 1;
  const ready = poDataReady(), sched = new Map();   // supplier -> PO schedule (built once each)
  TAG_CACHE = new Map();
  TAG_METRICS = new Map();
  ALERT_TAGS = new Map();
  const nAct = actualWeeks();
  for (const sku of M.skus) {
    const r = RES.get(sku.id);
    if (!r || isRemoved(sku)) { TAG_CACHE.set(sku.id, []); TAG_METRICS.set(sku.id, {}); ALERT_TAGS.set(sku.id, []); continue; }
    const prop = ((PROPOSED && PROPOSED.get(sku.id)) || EMPTY53);
    const com = ORDERS[sku.id] || EMPTY53;
    let outWk = 0;
    for (let w = cur - 1; w < WEEKS; w++) {
      if (r.stock[w] <= 0 && r.forecast[w] > 0) { outWk = w + 1; break; }
    }
    let noPo = false;
    // the PO lookup reaches outside the plan (uploaded PO/container files) — never let a
    // problem there take the whole tag build (and therefore the sidebar) down with it
    try {
      if (ready) {
        if (!sched.has(sku.supplier)) sched.set(sku.supplier, supplierPoSchedule(sku.supplier) || {});
        const sc = sched.get(sku.supplier) || {};
        for (let w = cur; w <= WEEKS && !noPo; w++) {
          if ((com[w - 1] || 0) + (prop[w - 1] || 0) > 0.5 && !(sc[w] && sc[w].length)) noPo = true;
        }
      }
    } catch { noPo = false; }
    const asp = +sku.asp || 0, landed = +sku.landed || 0;
    const actual = r.value.slice(0, Math.max(0, aw)).reduce((a, b) => a + b, 0);
    const fcast = r.forecast.slice(0, Math.max(0, aw)).reduce((a, b) => a + b, 0) * asp;
    let lastSale = 0, comFuture = 0;
    for (let w = 0; w < nAct; w++) if ((+sku.actual[w] || 0) > 0) lastSale = w + 1;
    for (let w = Math.max(0, cur - 1); w < WEEKS; w++) comFuture += com[w] || 0;
    const m = {
      cover: r.cover[Math.max(0, cur - 1)],
      stock: r.stock[Math.max(0, cur - 1)],
      fcRest: r.forecast.slice(Math.max(0, cur - 1)).reduce((a, b) => a + b, 0),
      fcYear: r.forecast.reduce((a, b) => a + b, 0),
      prop: prop.reduce((a, b) => a + b, 0),
      outWk, noPo, ytdWeeks: nAct,
      ytdPct: (aw >= 1 && fcast > 0) ? ((actual - fcast) / fcast) * 100 : null,
      ytdAct: actual, ytdFc: fcast,
      fcNext4: r.forecast.slice(Math.max(0, cur - 1), cur + 3).reduce((a, b) => a + b, 0),
      comFuture, lastSale, noSaleWks: nAct - lastSale,
      margin: (asp > 0 && landed > 0) ? ((asp - landed) / asp) * 100 : null,
    };
    const list = [], alerts = [];
    for (const d of TAG_DEFS) {
      const c = cfg[d.id];
      if (!c.on && !c.alert) continue;
      let hit = false;
      try { hit = !!d.test(sku, m, c.p, r); } catch { /* a tag never breaks a render */ }
      if (hit && c.on) list.push(d.id);
      if (hit && c.alert) alerts.push(d.id);
    }
    TAG_CACHE.set(sku.id, list);
    ALERT_TAGS.set(sku.id, alerts);
    TAG_METRICS.set(sku.id, m);
  }
}
function skuTags(sku) {
  if (!TAG_CACHE) buildTags();
  return TAG_CACHE.get(sku.id) || [];
}
// The same derived figures the tags are tested on (cover, stock, remaining forecast,
// YTD vs plan…), for anything that wants them per product — e.g. the search export.
function skuMetrics(sku) {
  if (!TAG_METRICS) buildTags();
  return TAG_METRICS.get(sku.id) || {};
}
function tagCounts() {                       // whole-plan count per tag id
  if (!TAG_CACHE) buildTags();
  const out = {};
  for (const d of TAG_DEFS) out[d.id] = 0;
  for (const list of TAG_CACHE.values()) for (const id of list) out[id]++;
  return out;
}
// A search term that names an enabled tag → that tag's id, else null (plain text search).
function tagTermId(term) {
  const t = String(term || '').trim().toLowerCase();
  if (!t) return null;
  const cfg = tagCfg();
  for (const d of TAG_DEFS) {
    if (!cfg[d.id].on) continue;
    if (d.term === t || (d.alias || []).includes(t) || d.label.toLowerCase() === t) return d.id;
  }
  return null;
}
// Sidebar quick filters: one chip per enabled tag that actually matches something, with
// its whole-plan count. Clicking sets the search term; clicking the active one clears it.
// Settings → Tags: one row per tag (enable, thresholds, live count). Reads/writes the
// live SETTINGS.tags so the counts move as thresholds are typed; Apply persists it.
function renderTagSettings() {
  const box = document.getElementById('tag-settings');
  if (!box) return;
  const cfg = tagCfg(), counts = tagCounts();
  box.innerHTML = TAG_DEFS.map(d => {
    const c = cfg[d.id];
    const params = d.params.map(pr =>
      `<label class="tsr-p">${esc(pr.lbl)}<input type="number" step="${pr.step}" data-tag="${d.id}" data-p="${pr.k}" value="${c.p[pr.k]}"></label>`).join('');
    return `<div class="tsr${c.on ? '' : ' off'}">
      <label class="tsr-on"><input type="checkbox" data-tag="${d.id}" data-on="1"${c.on ? ' checked' : ''}>
        <span class="tag-chip tg-${d.sev}">${esc(d.label)}</span></label>
      <div class="tsr-mid"><div class="tsr-desc">${esc(d.desc)}</div>
        <div class="tsr-params">${params || '<span class="muted-note">No threshold — it either applies or it doesn\'t.</span>'}</div></div>
      <div class="tsr-right"><label class="tsr-alert" title="Raise matching products on the Alerts tab (works even with the tag itself switched off)">`
      + `<input type="checkbox" data-tag="${d.id}" data-alert="1"${c.alert ? ' checked' : ''}> Alert</label>`
      + `<code>${esc(d.term)}</code><span class="tsr-count" data-count="${d.id}">${counts[d.id]}</span></div>
    </div>`;
  }).join('')
    + `<div class="tsr-sub">Order, PO &amp; plan alerts <span class="muted-note">— raised on the Alerts tab only</span></div>`
    + planAlertSettingsHtml();
  const refresh = () => {
    tagsInvalidate();
    const n = tagCounts();
    box.querySelectorAll('[data-count]').forEach(el => { el.textContent = n[el.dataset.count]; });
    markDirty();                                  // tag settings take effect immediately
    renderTagQuick(searchTerm.toLowerCase());     // keep the sidebar chips in step
  };
  const store = (id) => {
    SETTINGS.tags = SETTINGS.tags || {};
    SETTINGS.tags[id] = SETTINGS.tags[id] || {};
    return SETTINGS.tags[id];
  };
  box.querySelectorAll('input[data-on]').forEach(cb => cb.addEventListener('change', () => {
    store(cb.dataset.tag).on = cb.checked;
    cb.closest('.tsr').classList.toggle('off', !cb.checked);
    refresh();
  }));
  box.querySelectorAll('input[data-alert]').forEach(cb => cb.addEventListener('change', () => {
    store(cb.dataset.tag).alert = cb.checked;
    refresh(); updateAlertsTab();
  }));
  const pstore = (id) => {
    SETTINGS.alerts = SETTINGS.alerts || {};
    SETTINGS.alerts[id] = SETTINGS.alerts[id] || {};
    return SETTINGS.alerts[id];
  };
  box.querySelectorAll('input[data-pa-on]').forEach(cb => cb.addEventListener('change', () => {
    pstore(cb.dataset.pa).on = cb.checked;
    cb.closest('.tsr').classList.toggle('off', !cb.checked);
    ALERT_CACHE = null; markDirty(); updateAlertsTab();
  }));
  box.querySelectorAll('input[data-pa-p]').forEach(inp => inp.addEventListener('input', () => {
    const v = parseFloat(inp.value);
    if (isFinite(v)) { pstore(inp.dataset.pa)[inp.dataset.paP] = v; ALERT_CACHE = null; markDirty(); updateAlertsTab(); }
  }));
  box.querySelectorAll('input[data-p]').forEach(inp => inp.addEventListener('input', () => {
    const v = parseFloat(inp.value);
    if (isFinite(v)) { store(inp.dataset.tag)[inp.dataset.p] = v; refresh(); }
  }));
}
function renderTagQuick(term) {
  const box = document.getElementById('tag-quick');
  if (!box) return;
  const cfg = tagCfg(), counts = tagCounts(), active = tagTermId(term);
  const chips = TAG_DEFS.filter(d => cfg[d.id].on && counts[d.id] > 0).map(d =>
    `<button type="button" class="tq-chip tg-${d.sev}${active === d.id ? ' on' : ''}" data-tag="${esc(d.term)}"`
    + ` title="${esc(d.desc)} — ${counts[d.id]} product${counts[d.id] === 1 ? '' : 's'}. Same as typing “${esc(d.term)}”.">`
    + `${esc(d.label)} <b>${counts[d.id]}</b></button>`).join('');
  box.innerHTML = chips || '';
  box.querySelectorAll('.tq-chip').forEach(b => b.addEventListener('click', () => {
    const t = b.classList.contains('on') ? '' : b.dataset.tag;
    setSearchTerm(t);
    const inp = document.getElementById('search');
    if (inp) inp.value = t;
    renderSidebar();
    if (currentView === 'plan') renderPlan();
  }));
}
function tagChips(sku) {
  const list = skuTags(sku).filter(id => TAG_DEF[id].chip !== false);
  if (!list.length) return '';
  return `<div class="skh-pills skh-tags">` + list.map(id => {
    const d = TAG_DEF[id];
    return `<span class="tag-chip tg-${d.sev}" title="${esc(d.desc)} · search “${esc(d.term)}”">${esc(d.label)}</span>`;
  }).join('') + `</div>`;
}
function statusBadge(status) {
  const s = status || 'Unknown';
  const cls = s === 'Live' ? 'live' : s === 'Not Live' ? 'notlive' : 'unknown';
  const tip = s === 'Live' ? 'Live — plan for rebuy'
            : s === 'Not Live' ? 'Not Live — discontinued; run down remaining stock, do not rebuy'
            : 'Not found in Buying Report — catalog status unknown';
  return `<span class="badge ${cls}" title="${tip}">${s}</span>`;
}

// In a generated forecast year the "LY Sales" row is the prior year's realised actuals
// (weeks 1..lyActualWeeks) chained with its forecast for the remaining weeks — true for
// week index >= lyActualWeeks. Used to subtly tint the forecast tail of the row.
function lyIsForecast(w) { return M && M.lyActualWeeks != null && w >= M.lyActualWeeks; }

/* ================= Plan product panel (the CBAS Tradeplan's look) =================
   Each product is a card (status / tag pills, price & cost chips, and the headline stats:
   stock now, on order, next arrival, runs out, YTD vs forecast, cover now) and, when open,
   ONE chart row drawn one week-cell at a time (an SVG per <td>, viewBox 0 0 10 100,
   preserveAspectRatio=none) so it lines up with the week columns whatever their width:
   closing stock (area + line coloured by weeks cover, blended with the neighbouring weeks;
   hover a week for its arrivals) and, on their own scale, actual sales, the forecast (or
   Budget units when that switch is on) and LY sales dashed. The POs themselves are in the supplier's PO row under the week numbers.
   The editable number rows (Committed Orders, Proposed Rebuy, …) sit behind each product's
   "Show numbers" button (SKU_NUMS, remembered) or the toolbar's Numbers button. Only open
   products have body rows; the first PANEL_EAGER are drawn up front, the rest when they
   scroll near the screen (fillLazyPanels). */
let SKU_NUMS = new Set(Array.isArray(loadPref('tp_skuNums')) ? loadPref('tp_skuNums') : []);
const saveSkuNums = () => savePref('tp_skuNums', [...SKU_NUMS]);
const PANEL_EAGER = 8;
// What the stock line's HEIGHT shows (the colour is always weeks cover): 'cover' = weeks cover on a
// fixed 0–COVER_CAP scale for every product (default — "am I covered?"), 'units' = closing units on
// the product's own scale. Toolbar switch "Stock line", remembered (pref tp_stockLine).
let STOCK_LINE = loadPref('tp_stockLine') === 'units' ? 'units' : 'cover';
const COVER_CAP = 26;
function stockLineSeries(r) {
  return STOCK_LINE === 'units' ? r.stock.map(v => Math.max(0, v))
    : r.stock.map((v, w) => v <= 0 ? 0 : Math.max(0, Math.min(COVER_CAP, r.cover[w] || 0)));
}
function stockLineTop(pc) { return STOCK_LINE === 'units' ? Math.max(1, ...pc) : COVER_CAP; }
let VZ_ID = 0, PANEL_OBS = null, PANEL_IDX = new Map();   // sku id -> row index (keyboard nav between inputs)

function fmtK1(v) {
  const a = Math.abs(v || 0);
  return (v < 0 ? '−' : '') + (a >= 1e6 ? (a / 1e6).toFixed(a >= 1e7 ? 0 : 1) + 'm' : a >= 1e4 ? Math.round(a / 1e3) + 'k'
    : a >= 1e3 ? (a / 1e3).toFixed(1) + 'k' : Math.round(a).toLocaleString('en-GB'));
}
function wksTxt(v) { return (v == null || !isFinite(v)) ? '—' : v >= 99.5 ? '99+' : (Math.round(v * 10) / 10).toFixed(1); }
function coverPillHtml(v, big) {
  const c = coverColor(v);
  return `<span class="cover-pill${big ? ' big' : ''}" style="background:${c};color:${textOnColor(c)}">${wksTxt(v)} wks</span>`;
}
function isoShort(iso) {      // '2027-03-18' → '18 Mar'
  if (!iso) return '';
  const [y, m, d] = iso.split('-').map(Number);
  return new Date(y, m - 1, d).toLocaleDateString('en-GB', { day: 'numeric', month: 'short' });
}

// Outstanding PO lines per product code for the loaded year, each with its arrival week:
// the Qlik container's delivery-to-CB date (else UK port ETA) = booked; otherwise the PO's
// due date = not booked (poArrivalWeeks). Rebuilt when the PO / container data or the year changes.
let PO_CODE_IDX = null;
function poLinesFor(code) {
  if (!poDataReady() || !M) return [];
  if (!PO_CODE_IDX || PO_CODE_IDX.w !== PO_WEBSA || PO_CODE_IDX.c !== PO_CONTAINERS || PO_CODE_IDX.y !== M.week1_start) {
    const map = new Map();
    for (const po in PO_WEBSA.pos) {
      const info = PO_WEBSA.pos[po];
      let arr = null;
      for (const l of info.lines) {
        if (!(l.outstanding > 0)) continue;
        if (!arr) arr = poArrivalWeeks(po);
        if (!arr.length) continue;                     // lands outside this plan year
        const a = arr[0];
        if (!map.has(l.code)) map.set(l.code, []);
        map.get(l.code).push({ po, qty: l.outstanding, week: a.week, booked: a.booked, date: a.date, basis: a.basis,
          status: a.status, container: a.container, due: l.due || '', more: arr.slice(1) });
      }
    }
    PO_CODE_IDX = { w: PO_WEBSA, c: PO_CONTAINERS, y: M.week1_start, map };
  }
  return PO_CODE_IDX.map.get(code) || [];
}
function poLineTxt(l) {
  return `${l.po} · ${fmtU(l.qty)} · ${l.booked ? `booked, ${l.basis} ${isoShort(l.date)}${l.container ? ' · ' + l.container : ''}`
    : `not booked, PO due ${isoShort(l.date)}`}${l.status ? ' · ' + l.status : ''}${l.more.length ? ` (+${l.more.length} more container date${l.more.length > 1 ? 's' : ''})` : ''}`;
}

// Each week's arrivals split for the bars: committed stock matched to booked / unbooked PO
// lines landing that week, the rest of the committed qty (no PO), the proposed rebuy, and —
// before the current week — what was received.
function skuArrivals(sku) {
  const cur = SETTINGS.current_week;
  const com = ORDERS[sku.id] || EMPTY53, prop = (PROPOSED && PROPOSED.get(sku.id)) || EMPTY53;
  const bkW = zeros(), ubW = zeros(), lines = Array.from({ length: WEEKS }, () => []);
  for (const l of poLinesFor(sku.code)) { (l.booked ? bkW : ubW)[l.week - 1] += l.qty; lines[l.week - 1].push(l); }
  const o = { bk: zeros(), ub: zeros(), ot: zeros(), rc: zeros(), pr: zeros(), lines };
  for (let w = 0; w < WEEKS; w++) {
    const c = Math.max(0, com[w] || 0);
    o.pr[w] = Math.max(0, prop[w] || 0);
    if (w + 1 < cur) { o.rc[w] = c; continue; }
    const b = Math.min(bkW[w], c), u = Math.min(ubW[w], c - b);
    o.bk[w] = b; o.ub[w] = u; o.ot[w] = c - b - u;
  }
  return o;
}
function skuRunsOut(r) {       // first week (index) from the current week on with no stock but demand
  for (let w = Math.max(0, SETTINGS.current_week - 1); w < WEEKS; w++) if (r.stock[w] <= 0 && r.forecast[w] > 0) return w;
  return -1;
}
const fcWord = () => budgetActive() ? 'Budget units' : 'Forecast';

/* ---- chart rows ---- */
// One chart per product, drawn one week-cell at a time. Two scales share the cell:
//   stock (left scale) — closing stock as an area + line coloured by weeks cover (the week's
//     arrivals are in the hover tooltip; the arrival bars were removed at the user's request);
//   sales (own scale, so a 50-a-week line still reads against 2,000 in stock) — actual sales
//     (traded weeks), the forecast or Budget units, and LY sales dashed.
// The area is filled with the cover colour pre-blended into the panel colour (opaque) and
// drawn a little past each cell edge, so neighbouring cells overlap invisibly instead of
// leaving hairline seams between the weeks.
function vzPanelRowHtml(sku, r, a) {
  const cur = SETTINGS.current_week, hw = highlightWeek(), n = WEEKS, st = r.stock;
  const bnd = ((M && +M.data_week) || cur) - 1;        // weeks with real sales: 0..bnd-1
  const ly = r.ly || EMPTY53, act = r.actual || EMPTY53, fc = r.forecast, bud = budgetActive();
  const pc = stockLineSeries(r);
  let topS = stockLineTop(pc), topQ = 1;
  for (let w = 0; w < n; w++) {
    topQ = Math.max(topQ, ly[w] || 0, fc[w] || 0, w < bnd ? (act[w] || 0) : 0);
  }
  topS *= 1.08; topQ *= 1.15;
  // one graph: stock as the soft background area (its own scale), sales drawn over it on
  // theirs — actual = bars, forecast / budget = solid line, LY = dashed line
  const ys = v => (4 + (topS - v) / topS * 92).toFixed(2), y0 = ys(0);
  const yq = v => (8 + (topQ - Math.max(0, v || 0)) / topQ * 88).toFixed(2);
  // a line through the cell (edge, middle, edge), carried a hair past both edges along the same
  // slope so it overlaps its neighbour's piece — no gap or seam where two week cells meet
  const lineThru = (yl, yc, yr, ex = 0.35) => `${-ex},${(+yl + (+yl - +yc) * ex / 5).toFixed(2)} 0,${yl} 5,${yc} 10,${yr} ${10 + ex},${(+yr + (+yr - +yc) * ex / 5).toFixed(2)}`;
  const segQ = (s, w, from = 0, to = n - 1) => {      // line through the cell, meeting its neighbours half-way
    const c = s[w] || 0, p = w > from ? (s[w - 1] || 0) : c, q = w < to ? (s[w + 1] || 0) : c;
    return lineThru(yq((p + c) / 2), yq(c), yq((c + q) / 2));
  };
  const outI = skuRunsOut(r);
  let loI = -1;
  if (outI < 0) { let lo = Infinity; for (let w = Math.max(0, cur - 1); w < n; w++) if (pc[w] < lo) { lo = pc[w]; loI = w; } if (loI === n - 1 || lo <= 0) loI = -1; }
  const css = getComputedStyle(document.documentElement);
  const panel = (css.getPropertyValue('--panel') || '').trim() || '#ffffff';
  const dark = currentTheme() === 'dark';
  const cc = j => coverColor(r.cover[Math.max(0, Math.min(n - 1, j))]);
  const fillC = c => mixColor(panel, c, dark ? 0.30 : 0.26);          // opaque, pale version of the cover colour (a backdrop)
  const lineC = c => mixColor(c, dark ? '#ffffff' : '#1c2733', dark ? 0.12 : 0.28);
  let cells = '';
  for (let w = 0; w < n; w++) {
    const prev = w ? pc[w - 1] : pc[w], c = pc[w], next = w < n - 1 ? pc[w + 1] : c;
    const yl = ys((prev + c) / 2), yc = ys(c), yr = ys((c + next) / 2);
    const out = w + 1 >= cur && st[w] <= 0 && r.forecast[w] > 0;
    const mid = cc(w), left = mixColor(cc(w - 1), mid, 0.5), right = mixColor(mid, cc(w + 1), 0.5);
    const id = 'vg' + (++VZ_ID);
    const grad = `<defs><linearGradient id="${id}a" gradientUnits="userSpaceOnUse" x1="0" x2="10" y1="0" y2="0"><stop offset="0" stop-color="${fillC(left)}"/><stop offset=".5" stop-color="${fillC(mid)}"/><stop offset="1" stop-color="${fillC(right)}"/></linearGradient>`
      + `<linearGradient id="${id}l" gradientUnits="userSpaceOnUse" x1="0" x2="10" y1="0" y2="0"><stop offset="0" stop-color="${lineC(left)}"/><stop offset=".5" stop-color="${lineC(mid)}"/><stop offset="1" stop-color="${lineC(right)}"/></linearGradient></defs>`;
    // the area runs 0.6 units past each edge (same colour there as the neighbour's edge)
    const ex = 0.6, yle = (+yl + (+yl - +yc) * ex / 5).toFixed(2), yre = (+yr + (+yr - +yc) * ex / 5).toFixed(2);
    let svg = grad + `<polygon class="vz-area" style="fill:url(#${id}a)" points="${-ex},${y0} ${-ex},${yle} 0,${yl} 5,${yc} 10,${yr} ${10 + ex},${yre} ${10 + ex},${y0}"/>`;
    if (out) svg += `<rect class="vz-out" x="${-ex}" width="${10 + 2 * ex}" y="91" height="5"/>`;
    svg += `<polyline class="vz-line" style="stroke:url(#${id}l)" points="${lineThru(yl, yc, yr)}"/>`;
    // sales lines on their own scale
    // sales: actual = see-through bars (traded weeks), forecast / budget = solid line, LY = dashed line
    if (w < bnd && act[w] > 0) svg += `<rect class="vs-act" x="2" width="6" y="${yq(act[w])}" height="${(96 - yq(act[w])).toFixed(2)}"/>`;
    svg += `<polyline class="vs-ly" points="${segQ(ly, w)}"/><polyline class="vs-fc${bud ? ' bud' : ''}" points="${segQ(fc, w)}"/>`;
    const wk = w + 1, tip = [`W${wk} · w/c ${weekDate(wk)}`,
      out ? `OUT OF STOCK` : `Closing stock ${fmtU(st[w])} · ${wksTxt(r.cover[w])} wks cover`];
    if (a.rc[w]) tip.push(`Received ${fmtU(a.rc[w])}`);
    const lns = a.lines[w];
    if (a.bk[w] + a.ub[w] + a.ot[w] > 0 || lns.length) {
      tip.push(`Arriving ${fmtU(a.bk[w] + a.ub[w] + a.ot[w])}${lns.length ? ':' : ''}`);
      for (const l of lns.slice(0, 8)) tip.push('  ' + poLineTxt(l));
      if (lns.length > 8) tip.push(`  …+${lns.length - 8} more`);
      if (a.ot[w]) tip.push(`  ${fmtU(a.ot[w])} committed with no PO landing this week`);
    }
    if (a.pr[w]) tip.push(`Proposed rebuy ${fmtU(a.pr[w])}`);
    tip.push(`Sales: ${w < bnd ? `actual ${fmtU(act[w] || 0)} · ` : ''}${fcWord().toLowerCase()} ${fmtU(fc[w])} · LY ${fmtU(ly[w] || 0)}${lyIsForecast(w) ? ' (prior-year forecast)' : ''}`);
    const lab = w === outI ? `<span class="vz-lab neg">out W${wk}</span>` : w === loI ? `<span class="vz-lab">low ${STOCK_LINE === 'units' ? fmtK1(pc[w]) : wksTxt(r.cover[w]) + ' wks'}</span>` : '';
    cells += `<td class="vz${wk === hw ? ' curwk' : ''}" title="${esc(tip.join('\n'))}"><div class="vz-box">${lab}<svg viewBox="0 0 10 100" preserveAspectRatio="none">${svg}</svg></div></td>`;
  }
  const on = SKU_NUMS.has(sku.id);
  const lg = (cls, t, tip) => `<span class="lg"${tip ? ` title="${esc(tip)}"` : ''}><i class="${cls}"></i>${t}</span>`;
  const lab = `<div class="lgs"><b class="lg-h">Stock</b>${STOCK_LINE === 'units'
      ? lg('lg-line', 'closing units · coloured by cover', 'Height = closing stock in units (on this product’s own scale); colour = its weeks cover (your cover bands). Hover a week for the figures and what arrives.')
      : lg('lg-line', `weeks cover · 0–${COVER_CAP}+`, `Height = weeks cover, on the same 0–${COVER_CAP} week scale for every product (anything above ${COVER_CAP} sits at the top); colour = your cover bands. Hover a week for the closing units and what arrives. Switch to units with "Stock line" in the toolbar.`)}</div>`
    + `<div class="lgs"><b class="lg-h" title="Sales are drawn on their own scale so they read against the stock">Sales</b>${lg('lg-act', 'actual')}${lg('lg-fc' + (bud ? ' bud' : ''), bud ? 'budget' : 'forecast')}${lg('lg-ly', 'LY')}</div>`
    + `<button type="button" class="vz-nums${on ? ' on' : ''}" data-nums="${esc(sku.id)}" title="${on ? 'Hide' : 'Show'} this product's weekly figures — committed orders and rebuys are edited there">${on ? 'Hide numbers' : 'Show numbers'}</button>`;
  const outturn = r.forecastDisp.reduce((s, v) => s + v, 0), lyT = ly.reduce((s, v) => s + (v || 0), 0);
  const tot = `<div class="vz-tot" title="Closing stock at W${n} · weeks cover · year sales outturn (actual so far + ${fcWord().toLowerCase()} for the rest) vs LY ${fmtU(lyT)}">${fmtK1(st[n - 1])}<small>stock at W${n}</small>${coverPillHtml(r.cover[n - 1])}<small class="vz-sal">sales ${fmtK1(outturn)} · LY ${fmtK1(lyT)}</small></div>`;
  return `<tr class="vrow v-stock" data-skurow="${esc(sku.id)}" data-vz="${esc(sku.id)}"><td class="lbl">${lab}</td>${cells}<td class="tot">${tot}</td></tr>`;
}
function skuVizRowsHtml(sku, r) {
  return vzPanelRowHtml(sku, r, skuArrivals(sku));
}

/* ---- the weekly number rows (behind "Show numbers") ---- */
function skuNumRowsHtml(sku, r, idx) {
  const cur = SETTINGS.current_week, hw = highlightWeek();
  const committed = ORDERS[sku.id] || EMPTY53;
  const proposed = (PROPOSED && PROPOSED.get(sku.id)) || EMPTY53;
  const rowOpen = `<tr class="nrow" data-skurow="${esc(sku.id)}">`;
  let h = '';
  for (const def of ROWDEFS) {
    if (!visible.has(def.key)) continue;
    const src = def.key === 'orders' ? committed : def.key === 'proposed' ? proposed : r[def.key];
    h += `${rowOpen}<td class="lbl">${def.key === 'forecast' && budgetActive() ? '<span class="bud-lbl" title="Budget units for the weeks the budget covers (plan forecast elsewhere)">Budget Units</span>' : def.label}</td>`;
    let tot = 0;
    for (let w = 0; w < WEEKS; w++) {
      const v = src[w]; tot += v;
      const wk = w + 1;
      if (def.edit) {
        const cls = def.prop ? 'rb-prop' : (IMPORTED[sku.id] && IMPORTED[sku.id][w] !== v ? 'changed' : '');
        h += `<td class="ocell${def.prop ? ' rb-propcell' : ''}${wk === hw ? ' curwk' : ''}"><input data-sku="${esc(sku.id)}" data-r="${idx}" data-w="${w}" data-layer="${def.key}"
              class="${cls}" value="${v || ''}" inputmode="numeric"></td>`;
      } else {
        let cls = wk === hw ? 'curwk ' : '';
        let style = '';
        if (def.key === 'stock' && wk >= cur && v === 0 && r.forecast[w] > 0) cls += 'stockout ';
        else if (def.key === 'cover') { const cc = coverCellStyle(src, w); style = ` style="background:${cc.bg};color:${cc.color}"`; }
        if (def.key === 'forecast' && wk >= cur && seasonActiveFor(YEAR) && MODELED.has(sku.id)) cls += 'modeled ';
        if (def.key === 'ly' && lyIsForecast(w)) cls += 'ly-fc ';
        if (Math.abs(v) < .5 && def.key !== 'cover') cls += 'zero';
        let ttl = def.key === 'ly' && lyIsForecast(w) ? ' title="Forecast — prior-year actual sales not yet available for this week"' : '';
        // a week whose closing is fixed by a real Buying Report reading rather than chained
        if (def.key === 'stock' && wk < cur && stockSnapAt(sku, wk + 1) != null) {
          cls += 'stk-real ';
          ttl = ` title="Measured — the Buying Report read ${fmtU(stockSnapAt(sku, wk + 1))} units on the Monday of W${wk + 1}, so W${wk} closed here"`;
        } else if (def.key === 'stock' && wk < cur && stockSnapAt(sku, wk) != null) {
          cls += 'stk-real ';
          ttl = ` title="Anchored on the Buying Report reading of ${fmtU(stockSnapAt(sku, wk))} units taken on the Monday of W${wk}"`;
        }
        h += `<td class="${cls.trim()}"${style}${ttl} data-sku="${esc(sku.id)}" data-k="${def.key}" data-w="${w}">${def.fmt(v)}</td>`;
      }
    }
    if (def.key === 'forecast') {
      // weekly cells show the original forecast (tot = plan); the Total shows the
      // full-year OUTTURN (actuals banked so far + forecast for the rest), with the
      // plan total kept as a sub-value for tracking how the year is tracking vs target
      const outturn = r.forecastDisp.reduce((a, b) => a + b, 0);
      h += `<td class="tot tot-fc" data-sku="${esc(sku.id)}" data-k="forecast" data-w="T" title="Outturn = actual sales so far + forecast for the rest of the year">${fmtU(outturn)}<span class="tot-sub" title="Full-year sales forecast (plan) — compare with your target">plan ${fmtU(tot)}</span></td></tr>`;
    } else {
      const totFmt = def.edit ? fmtU : def.fmt;
      h += `<td class="tot" data-sku="${esc(sku.id)}" data-k="${def.key}" data-w="T">${totFmt(tot)}</td></tr>`;
    }
  }
  return h;
}
function skuBodyHtml(sku, idx, r) {
  r = r || computeSku(sku, combinedOrder(sku.id));
  return skuVizRowsHtml(sku, r) + (SKU_NUMS.has(sku.id) ? skuNumRowsHtml(sku, r, idx) : '')
    + `<tr class="pspacer" data-skurow="${esc(sku.id)}"><td colspan="${WEEKS + 2}"></td></tr>`;
}
function skuLazyHtml(sku) {
  const h = 118 + (SKU_NUMS.has(sku.id) ? visible.size * 24 : 0) + 10;
  return `<tr class="plazy" data-skurow="${esc(sku.id)}" data-lazy="${esc(sku.id)}"><td colspan="${WEEKS + 2}" style="height:${h}px"></td></tr>`;
}
// draw the placeholder bodies as they scroll near the screen
function fillLazyPanels() {
  if (PANEL_OBS) { PANEL_OBS.disconnect(); PANEL_OBS = null; }
  const wrap = document.querySelector('#main .gridwrap');
  if (!wrap) return;
  const rows = wrap.querySelectorAll('tr.plazy');
  if (!rows.length) return;
  PANEL_OBS = new IntersectionObserver(ents => {
    for (const en of ents) {
      if (!en.isIntersecting) continue;
      const tr = en.target, sku = skuById.get(tr.dataset.lazy);
      PANEL_OBS.unobserve(tr);
      if (!sku || !tr.parentNode) continue;
      insertSkuRows(tr, skuBodyHtml(sku, PANEL_IDX.get(sku.id) || 0));
      tr.remove();
    }
  }, { root: wrap, rootMargin: '800px 0px' });
  rows.forEach(r => PANEL_OBS.observe(r));
}
// insert row HTML after `anchor` and wire any order inputs in it
function insertSkuRows(anchor, html) {
  const tmp = document.createElement('tbody');
  tmp.innerHTML = html;
  const rows = [...tmp.children];
  anchor.after(...rows);
  for (const tr of rows) bindOrderInputs(tr);
  return rows;
}

/* ---- the product card ---- */
function skuStatsHtml(sku, r) {
  const cur = SETTINGS.current_week, ci = Math.max(0, Math.min(WEEKS - 1, cur - 1));
  const stat = (l, v, sub, tip, cls) => `<div class="st${cls ? ' ' + cls : ''}"${tip ? ` title="${esc(tip)}"` : ''}><div class="l">${l}</div><div class="v">${v}</div>${sub ? `<div class="sub">${sub}</div>` : ''}</div>`;
  // mini closing-stock line for the year, with a tick at the current week
  const pts = stockLineSeries(r), top = stockLineTop(pts);
  const yy = v => (2 + (top - v) / top * 24).toFixed(1);
  const xy = pts.map((v, i) => `${(i / (pts.length - 1) * 100).toFixed(1)},${yy(v)}`).join(' ');
  const outI = skuRunsOut(r);
  const cx = (ci / (WEEKS - 1) * 100).toFixed(1);
  const mini = `<svg class="mini-st${outI >= 0 ? ' neg' : ''}" viewBox="0 0 100 28" preserveAspectRatio="none"><title>${STOCK_LINE === 'units' ? 'Closing stock' : 'Weeks cover'} across ${YEAR}</title><polygon points="0,26 ${xy} 100,26"/><polyline points="${xy}"/>${highlightWeek() ? `<line x1="${cx}" x2="${cx}" y1="0" y2="28"/>` : ''}</svg>`;
  // on order + next arrival from the product's POs
  const ls = poLinesFor(sku.code).filter(l => l.week >= cur).sort((a, b) => a.week - b.week || (a.date < b.date ? -1 : 1));
  const nPo = new Set(ls.map(l => l.po)).size, nBk = new Set(ls.filter(l => l.booked).map(l => l.po)).size;
  const osp = sku.os_purchases;
  const onOrder = stat('On order', osp != null ? fmtK1(osp) : '—',
    nPo ? `${nPo} PO${nPo > 1 ? 's' : ''} · ${nBk} booked` : (osp > 0 && poDataReady() ? '<span class="warn">no PO</span>' : ''),
    `On purchase (Buying Report): ${osp != null ? fmtU(osp) : '—'}` + (ls.length ? '\n' + ls.map(poLineTxt).join('\n') : ''));
  const com = combinedOrder(sku.id);
  let next = null;
  if (ls.length) next = ls[0];
  let nextStat;
  if (next) {
    nextStat = stat('Next arrival', isoShort(next.date), `<span class="${next.booked ? 'bk' : 'ub'}">${next.booked ? 'booked' : 'PO due'}</span> · W${next.week}`,
      poLineTxt(next) + (ls.length > 1 ? `\n…then ${ls.length - 1} more PO line(s)` : ''), 'next');
  } else {
    let w = -1; for (let i = ci; i < WEEKS; i++) if (com[i] > 0.5) { w = i; break; }
    nextStat = w >= 0 ? stat('Next arrival', `W${w + 1}`, '<span class="no">no PO</span>', `${fmtU(com[w])} units committed / proposed for w/c ${weekDate(w + 1)} with no PO behind it`, 'next')
      : stat('Next arrival', '<span class="ok">—</span>', '', `Nothing due in to the end of ${YEAR}`, 'next');
  }
  const runs = outI < 0 ? stat('Runs out', '<span class="ok">—</span>', '', `Doesn't run out before the end of ${YEAR}`)
    : stat('Runs out', `<span class="bad">${outI === ci ? 'Now' : 'W' + (outI + 1)}</span>`, outI === ci ? '' : esc(weekDate(outI + 1)), `Closing stock first hits zero with demand still there in w/c ${weekDate(outI + 1)}`);
  // YTD to the last traded week: actual sales £ vs the forecast £
  const aw = cur - 1;
  let ytd = '';
  if (aw >= 1) {
    const actual = r.value.slice(0, aw).reduce((a, b) => a + b, 0);
    const fcast = r.forecast.slice(0, aw).reduce((a, b) => a + b, 0) * (sku.asp || 0);
    const vv = actual - fcast, pct = fcast ? vv / fcast * 100 : 0;
    ytd = stat(`YTD vs ${budgetActive() ? 'budget' : 'fcst'}`, fcast ? `<span class="${vv >= 0 ? 'c-up' : 'c-down'}">${vv >= 0 ? '+' : '−'}${Math.abs(pct).toFixed(0)}%</span>` : '—',
      `${fmtGBPk(actual)} actual`, `To W${aw}: actual ${fmtGBP(actual)} · ${fcWord().toLowerCase()} ${fmtGBP(fcast)} · variance ${vv >= 0 ? '+' : '−'}${fmtGBP(Math.abs(vv))}`);
  }
  return `<div class="pc-right">${mini}`
    + stat('Stock now', fmtK1(sku.stock_now), '', `${fmtU(sku.stock_now)} units`)
    + onOrder + nextStat + runs + ytd
    + `<div class="st cover" title="Weeks cover now (W${ci + 1}) · ${wksTxt(r.cover[ci])} wks"><div class="l">Cover</div>${coverPillHtml(r.cover[ci], true)}</div></div>`;
}
function skuRowsHtml(sku, idx, openRank = 0) {
  const r = computeSku(sku, combinedOrder(sku.id));   // projection includes proposed rebuys
  PANEL_IDX.set(sku.id, idx);
  const open = accForceOpen || openSkus.has(sku.id);
  const inf = [sku.category, sku.cbm ? sku.cbm.toFixed(3) + ' cbm' : null].filter(Boolean).join(' · ');
  const propUnits = ((PROPOSED && PROPOSED.get(sku.id)) || EMPTY53).reduce((a, b) => a + b, 0);
  const imgSrc = skuImgSrc(sku);
  const img = imgSrc ? `<img class="acc-hit" src="${esc(imgSrc)}" loading="lazy" onerror="this.remove()" title="Click to expand / collapse this product">` : '';
  const headCls = (sku.status === 'Not Live' ? 'skuhead notlive' : 'skuhead') + (aspSrc(sku) === 'orig' ? ' asp-stale' : '') + (open ? ' acc-open' : '');
  const tags = skuTags(sku).filter(id => TAG_DEF[id].chip !== false).map(id => {
    const d = TAG_DEF[id];
    return `<span class="tag-chip tg-${d.sev}" title="${esc(d.desc)} · search “${esc(d.term)}”">${esc(d.label)}</span>`;
  }).join('');
  const h = `<tr class="${headCls}" data-acc="${esc(sku.id)}" data-idx="${idx}"><td colspan="${WEEKS + 2}"><div class="skuhead-inner pcard">`
    + `<div class="pc-left"><span class="acc-car" title="Click to expand / collapse this product">▶</span>${img}<div class="pc-body">`
    +   `<div class="pc-title"><span class="code acc-hit" title="Click to expand / collapse this product">${esc(sku.code)}</span><span class="nm acc-hit" title="${esc(sku.name || '')} — click to expand / collapse this product">${esc(sku.name || '')}</span>`
    +     `<button class="sku-explain" data-sku="${esc(sku.id)}" title="Explain this forecast">&#9432;</button><button class="sku-details" data-sku="${esc(sku.id)}" title="Product details — edit every stored value (supplier, season, costs, packing, weekly forecast)">Details</button><span class="inf">${esc(inf)}</span></div>`
    +   `<div class="pc-meta">${statusBadge(sku.status)}${npdBadge(sku)}${tags}${propUnits > 0.5 ? `<span class="skh-prop" title="This product has uncommitted proposed rebuy stock">● rebuy ${fmtU(propUnits)}</span>` : ''}</div>`
    +   `<div class="pc-meta pc-chips">${aspChip(sku)}${wkAspChip(sku)}${fobChip(sku)}${landedChip(sku)}${cbmChip(sku)}${estLandedChip(sku)}${chanChip(sku)}</div>`
    + `</div></div>${skuStatsHtml(sku, r)}</div></td></tr>`;
  if (!open) return h;
  return h + (openRank < PANEL_EAGER ? skuBodyHtml(sku, idx, r) : skuLazyHtml(sku));
}
// After an edit: redraw this product's card stats and chart rows (the number rows are
// refreshed cell by cell in refreshSkuCells, so an input being typed in is never replaced).
function refreshSkuPanel(id) {
  const sku = skuById.get(id); if (!sku) return;
  const r = computeSku(sku, combinedOrder(id)), sel = CSS.escape(id);
  const head = document.querySelector(`.grid tr.skuhead[data-acc="${sel}"]`);
  if (head) {
    const pr = head.querySelector('.pc-right');
    if (pr) pr.outerHTML = skuStatsHtml(sku, r);
    const meta = head.querySelector('.pc-meta'), pu = ((PROPOSED && PROPOSED.get(id)) || EMPTY53).reduce((a, b) => a + b, 0);
    if (meta) {
      let pp = meta.querySelector('.skh-prop');
      if (pu > 0.5) { if (!pp) { meta.insertAdjacentHTML('beforeend', '<span class="skh-prop" title="This product has uncommitted proposed rebuy stock"></span>'); pp = meta.querySelector('.skh-prop'); } pp.textContent = `● rebuy ${fmtU(pu)}`; }
      else if (pp) pp.remove();
    }
  }
  const old = [...document.querySelectorAll(`.grid tr.vrow[data-vz="${sel}"]`)];
  if (old.length) {
    const tmp = document.createElement('tbody');
    tmp.innerHTML = skuVizRowsHtml(sku, r);
    old[0].before(...tmp.children);
    old.forEach(o => o.remove());
  }
}
// open / close one product in place (no full re-render, so the grid keeps its scroll position)
function setSkuOpen(id, nowOpen) {
  const head = document.querySelector(`.grid tr.skuhead[data-acc="${CSS.escape(id)}"]`);
  if (!head) return;
  head.classList.toggle('acc-open', nowOpen);
  if (nowOpen) openSkus.add(id); else openSkus.delete(id);
  savePref('tp_openSkus', [...openSkus]);
  document.querySelectorAll(`.grid tr[data-skurow="${CSS.escape(id)}"]`).forEach(tr => tr.remove());
  const sku = skuById.get(id);
  if (nowOpen && sku) insertSkuRows(head, skuBodyHtml(sku, +head.dataset.idx || 0));
}
// show / hide one product's number rows in place
function setSkuNums(id, on) {
  if (on) SKU_NUMS.add(id); else SKU_NUMS.delete(id);
  saveSkuNums();
  const sel = CSS.escape(id);
  document.querySelectorAll(`.grid tr.nrow[data-skurow="${sel}"]`).forEach(tr => tr.remove());
  const sku = skuById.get(id), vr = [...document.querySelectorAll(`.grid tr.vrow[data-vz="${sel}"]`)];
  const btn = vr.length && vr[0].querySelector('.vz-nums');
  if (btn) {
    btn.classList.toggle('on', on); btn.textContent = on ? 'Hide numbers' : 'Show numbers';
    btn.title = `${on ? 'Hide' : 'Show'} this product's weekly figures — committed orders and rebuys are edited there`;
  }
  if (on && sku && vr.length) {
    const head = document.querySelector(`.grid tr.skuhead[data-acc="${sel}"]`);
    insertSkuRows(vr[vr.length - 1], skuNumRowsHtml(sku, computeSku(sku, combinedOrder(id)), +(head && head.dataset.idx) || 0));
  }
}
// ids of every product on the Plan grid (open or shut)
function planSkuIdsOnScreen() {
  return [...document.querySelectorAll('.grid tbody tr.skuhead[data-acc]')].map(tr => tr.dataset.acc);
}

// The Buying Report free-stock reading recorded for a given week, or null.
function stockSnapAt(sku, wk) {
  const a = sku && sku.stock_snap;
  return (Array.isArray(a) && wk >= 1 && wk <= a.length && a[wk - 1] != null) ? +a[wk - 1] : null;
}

/* ---------------- supplier summary panel (visual subtotals) ---------------- */
function sparkline(arr, color, cur, label, fmt, ghost, extraAttrs) {
  const w = 160, h = 32, n = arr.length, gap = 0.8;
  const bw = (w - (n - 1) * gap) / n;
  const hasGhost = ghost && ghost.some(v => Math.abs(v) > 0);
  // scale bars AND the ghost line to a shared max so their heights are comparable
  const max = Math.max(1, ...arr.map(v => Math.abs(v)), ...(hasGhost ? ghost.map(v => Math.abs(v)) : []));
  let bars = '', hits = '';
  for (let i = 0; i < n; i++) {
    const bh = Math.abs(arr[i]) / max * (h - 1);
    const x = i * (bw + gap), y = h - bh, isCur = (i + 1) === cur;
    bars += `<rect${isCur ? ' class="spk-cur"' : ''} x="${x.toFixed(2)}" y="${y.toFixed(2)}" width="${bw.toFixed(2)}" height="${Math.max(0, bh).toFixed(2)}" `
          + `${isCur ? '' : `fill="${color}" opacity="0.8"`}></rect>`;
    // transparent full-height hit target so the whole week column is hoverable;
    // extraAttrs(i) can add this-week/LY/cumulative data for the rich tooltip
    hits += `<rect class="spk-hit" x="${(x - gap / 2).toFixed(2)}" y="0" width="${(bw + gap).toFixed(2)}" height="${h}" `
          + `fill="transparent" data-w="${i + 1}" data-l="${esc(label)}" data-v="${esc(fmt(arr[i]))}"${extraAttrs ? extraAttrs(i) : ''}></rect>`;
  }
  // faint dashed last-year line behind the bars (stock-holding card only)
  let ghostEl = '';
  if (hasGhost) {
    let gp = '';
    for (let i = 0; i < n; i++) {
      const gx = i * (bw + gap) + bw / 2, gy = h - Math.abs(ghost[i]) / max * (h - 1);
      gp += (i ? 'L' : 'M') + gx.toFixed(2) + ' ' + gy.toFixed(2) + ' ';
    }
    ghostEl = `<path class="spk-ghost" d="${gp}"/>`;
  }
  return `<svg class="spark" viewBox="0 0 ${w} ${h}" preserveAspectRatio="none">${ghostEl}${bars}${hits}</svg>`;
}
// vs-LY delta pill: arrow (actual direction) + signed value + %. Colour = green when
// higher than last year, red when lower; `invert` flips only the COLOUR (not the arrow)
// for metrics where less is better (stock holding). `pre` optionally labels the basis
// (e.g. 'avg'). Returns '' when there's no LY figure.
function fmtSigned(v, fmt) { return (v >= 0 ? '+' : '−') + fmt(Math.abs(v)); }
function deltaChip(cur, prev, fmt, lyYear, pre, invert, extra) {
  if (prev == null || !isFinite(prev)) return '';
  const d = cur - prev;
  const flatEps = Math.max(Math.abs(prev) * 0.005, 1e-9);
  const flat = Math.abs(d) <= flatEps;
  const dir = flat ? 'flat' : (((d > 0) !== !!invert) ? 'up' : 'down');   // COLOUR class; invert flips only the colour, not the arrow
  const arrow = flat ? '▬' : (d > 0 ? '▲' : '▼');
  const pct = prev !== 0 ? (d / prev) * 100 : (Math.abs(cur) > 0 ? null : 0);
  const pctTxt = pct == null ? 'new' : (d >= 0 ? '+' : '−') + Math.abs(pct).toFixed(0) + '%';
  const preEl = pre ? `<span class="scd-pre">${pre}</span>` : '';
  return `<span class="sc-delta ${dir}" title="${pre ? pre + ' ' : ''}vs ${lyYear}: ${fmtSigned(d, fmt)} (${pctTxt})">`
    + `${preEl}${arrow} <span class="scd-val">${fmtSigned(d, fmt)}</span> <span class="scd-pct">${pctTxt}</span>${extra || ''}</span>`;
}
function supCard(label, total, arr, color, sub, cur, fmt, delta, ghost, extraAttrs) {
  return `<div class="sup-card" style="--c:${color}">
    <div class="sc-top"><span class="sc-label">${label}</span><span class="sc-total">${total}</span></div>
    ${sparkline(arr, color, cur, label, fmt, ghost, extraAttrs)}
    <div class="sc-sub"><span class="scs-txt">${sub}</span>${delta || ''}</div></div>`;
}
// Weekly sales line chart for the Summary tab. `sales` = realised/stock-capped sales-value
// £ (actuals where banked, else min(forecast,stock)×asp); `forecast` = uncapped forecast £
// (the plan) — drawn together on a SHARED £ axis so the gap shows how far actual sales are
// tracking off plan. `stock` = stock-holding £ on its OWN scale (different magnitude).
// `cont` = container count (committed+proposed CBM / container size) → baseline markers.
// The hover tooltip shows the real £ values + the actual-vs-forecast drift for past weeks.
function salesChart(sales, cont, stock, forecast, opt) {
  opt = opt || {};
  const W = 1000, H = opt.h || 130, padT = 8, padB = 22, n = sales.length;
  const innerH = H - padT - padB, base = padT + innerH;
  const hasFc = forecast && forecast.some(v => v > 0);
  const maxS = Math.max(1, ...sales, ...(hasFc ? forecast : []));
  const x = i => (i / (n - 1)) * W;
  const y = v => padT + (1 - v / maxS) * innerH;
  let line = '', area = `M0 ${base.toFixed(1)}`;
  for (let i = 0; i < n; i++) {
    const px = x(i).toFixed(1), py = y(sales[i]).toFixed(1);
    line += (i ? 'L' : 'M') + px + ' ' + py + ' ';
    area += ` L${px} ${py}`;
  }
  area += ` L${W} ${base.toFixed(1)} Z`;
  // forecast (plan) line — same £ axis as the sales line
  let fcLine = '';
  if (hasFc) {
    let fp = '';
    for (let i = 0; i < n; i++) fp += (i ? 'L' : 'M') + x(i).toFixed(1) + ' ' + y(forecast[i]).toFixed(1) + ' ';
    fcLine = `<path class="sl-fc" d="${fp}"/>`;
  }
  // stock-holding-value line on its own scale
  let stockLine = '';
  const hasStock = stock && stock.some(v => v > 0);
  if (hasStock) {
    const maxK = Math.max(1, ...stock);
    let sp = '';
    for (let i = 0; i < n; i++) sp += (i ? 'L' : 'M') + x(i).toFixed(1) + ' ' + (padT + (1 - stock[i] / maxK) * innerH).toFixed(1) + ' ';
    stockLine = `<path class="sl-stock" d="${sp}"/>`;
  }
  // faint quarter dividers + labels
  let grid = '', axis = `<text class="sl-ax" x="2" y="${H - 4}" text-anchor="start">W1</text>`;
  [13, 26, 39].forEach(q => {
    const gx = x(q);
    grid += `<line class="sl-grid" x1="${gx.toFixed(1)}" y1="${padT}" x2="${gx.toFixed(1)}" y2="${base.toFixed(1)}"/>`;
    axis += `<text class="sl-ax" x="${gx.toFixed(1)}" y="${H - 4}" text-anchor="middle">W${q + 1}</text>`;
  });
  axis += `<text class="sl-ax" x="${(W - 2).toFixed(1)}" y="${H - 4}" text-anchor="end">W${n}</text>`;
  // current-week marker — always the live date-based week (0 if this year ≠ current)
  let curLine = '';
  const cw = highlightWeek();
  if (cw >= 1 && cw <= n) { const cx = x(cw - 1).toFixed(1); curLine = `<line class="sl-cur" x1="${cx}" y1="${padT}" x2="${cx}" y2="${base.toFixed(1)}"/>`; }
  // container-arrival markers along the baseline (size ∝ containers that week)
  let marks = '';
  for (let i = 0; i < n; i++) {
    const c = cont[i];
    if (!(c > 0.05)) continue;
    const cx = x(i), r = (2 + Math.sqrt(c) * 1.6).toFixed(1);
    const lbl = c >= 0.95 ? Math.round(c) : '';
    marks += `<g class="sl-cont">`
      + `<circle cx="${cx.toFixed(1)}" cy="${base.toFixed(1)}" r="${r}"/>`
      + (lbl ? `<text class="sl-cont-lbl" x="${cx.toFixed(1)}" y="${(base - parseFloat(r) - 2).toFixed(1)}" text-anchor="middle">${lbl}</text>` : '')
      + `</g>`;
  }
  // transparent full-height hit columns drive the hover tooltip (added last = on top)
  const hw = W / (n - 1);
  let hits = '', cSales = 0, cFc = 0;
  for (let i = 0; i < n; i++) {
    cSales += sales[i];
    cFc += hasFc ? forecast[i] : 0;
    hits += `<rect class="sl-hit" x="${(x(i) - hw / 2).toFixed(1)}" y="0" width="${hw.toFixed(1)}" height="${H}" fill="transparent"`
      + ` data-w="${i + 1}" data-sales="${Math.round(sales[i])}" data-fc="${Math.round(hasFc ? forecast[i] : 0)}" data-stock="${Math.round(hasStock ? stock[i] : 0)}" data-cont="${cont[i].toFixed(2)}"`
      + ` data-csales="${Math.round(cSales)}" data-cfc="${Math.round(cFc)}"></rect>`;
  }
  return `<svg class="saleschart" viewBox="0 0 ${W} ${H}">${grid}<path class="sl-area" d="${area}"/>`
    + `<path class="sl-line" d="${line}"/>${fcLine}${stockLine}${curLine}${marks}${axis}${hits}</svg>`;
}
function supplierPanelHtml(t, supName) {
  if (!t) return '';
  const cur = highlightWeek() || SETTINGS.current_week;   // spark current-week marker = live date
  const sum = a => a.reduce((x, y) => x + y, 0);
  const avg = a => a.length ? sum(a) / a.length : 0;
  const peak = a => { const m = Math.max(...a); return { v: m, w: a.indexOf(m) + 1 }; };
  const sales = sum(t.sales), fob = sum(t.fob), units = sum(t.units), cbm = sum(t.cbm);
  const orderWks = t.units.filter(v => v > 0.5).length;
  const pSales = peak(t.sales), pShv = peak(t.shv);
  // last-year comparison for the same products (matched by code, like the export)
  const codes = new Set(M.skus.filter(s => s.supplier === supName).map(s => s.code));
  const ly = lyAggForCodes(codes);
  const lyN = LY_CACHE && LY_CACHE.year;
  const salesD = ly ? deltaChip(sales, sum(ly.sales), fmtGBP, lyN) : '';
  const fobD   = ly ? deltaChip(fob, sum(ly.fob), fmtGBP, lyN) : '';
  const unitsD = ly ? deltaChip(units, sum(ly.units), fmtU, lyN) : '';
  const cc = SETTINGS.container_cbm || 68;
  const dCont = ly ? (cbm - sum(ly.cbm)) / cc : 0;   // estimated container variance vs LY
  const cbmExtra = ly ? `<span class="scd-extra" title="≈ container variance vs ${lyN}">≈ ${(dCont >= 0 ? '+' : '−') + Math.abs(dCont).toFixed(1)} cont</span>` : '';
  const cbmD   = ly ? deltaChip(cbm, sum(ly.cbm), fmt1, lyN, null, false, cbmExtra) : '';
  const shvD   = ly ? deltaChip(avg(t.shv), avg(ly.shv), fmtGBP, lyN, 'avg', true) : '';   // avg holding (invert: less stock = green)
  const g = (GHOST_ON && ly) ? ly : null;    // last-year trend line on every card when enabled
  // Rich per-week tooltip data on every card: this-week TY + LY-same-week, plus running
  // cumulatives of both through the hovered week. The Stock Holding card additionally
  // carries the SALES cumulatives so the tooltip can judge stock-vs-sales health
  // (more sales on less stock = good, more stock on less sales = bad).
  const cum = a => { let s = 0; return a.map(v => (s += v)); };
  const mkAttrs = (tyArr, lyArr, fk, extra) => {
    const cty = cum(tyArr), cly = lyArr ? cum(lyArr) : null;
    return i => ` data-fk="${fk}" data-ty="${tyArr[i]}" data-cty="${cty[i]}"`
      + (lyArr ? ` data-ly="${lyArr[i]}" data-cly="${cly[i]}"` : '')
      + (extra ? extra(i) : '');
  };
  const salesTyCum = cum(t.sales), salesLyCum = ly ? cum(ly.sales) : null;
  const shvExtra = i => ` data-inv="1" data-csty="${salesTyCum[i]}"` + (salesLyCum ? ` data-csly="${salesLyCum[i]}"` : '');
  return [
    supCard('Sales', fmtGBP(sales), t.sales, '#2e5545', `peak ${fmtGBP(pSales.v)} · W${pSales.w}`, cur, fmtGBP, salesD, g && g.sales, mkAttrs(t.sales, ly && ly.sales, 'gbp')),
    supCard('Order FOB', fmtGBP(fob), t.fob, '#5f9a7d', `${fmtU(units)} units to order`, cur, fmtGBP, fobD, g && g.fob, mkAttrs(t.fob, ly && ly.fob, 'gbp')),
    supCard('Order Units', fmtU(units), t.units, '#c08a2a', orderWks ? `ordered across ${orderWks} week${orderWks > 1 ? 's' : ''}` : 'no orders planned', cur, fmtU, unitsD, g && g.units, mkAttrs(t.units, ly && ly.units, 'u')),
    supCard('Order CBM', fmt1(cbm), t.cbm, '#ec835a', `≈ ${(cbm / SETTINGS.container_cbm).toFixed(1)} containers`, cur, fmt1, cbmD, g && g.cbm, mkAttrs(t.cbm, ly && ly.cbm, '1')),
    supCard('Stock Holding', fmtGBP(pShv.v), t.shv, '#9e2a3a', `peak value · W${pShv.w}`, cur, fmtGBP, shvD, g && g.shv, mkAttrs(t.shv, ly && ly.shv, 'gbp', shvExtra)),
  ].join('');
}
function combinedSupAgg(supName) {     // supplier panel reflects committed + proposed
  const a = { sales: zeros(), units: zeros(), fob: zeros(), cbm: zeros(), shv: zeros() };
  for (const sku of M.skus) {
    if (sku.supplier !== supName) continue;
    const r = computeSku(sku, combinedOrder(sku.id));
    for (let w = 0; w < WEEKS; w++) {
      a.sales[w] += r.value[w]; a.units[w] += r.orders[w]; a.fob[w] += r.fobRow[w];
      a.cbm[w] += r.cbmRow[w]; a.shv[w] += r.shv[w];
    }
  }
  return a;
}
function refreshSupplierPanel() {
  const el = document.getElementById('sup-panel');
  if (el && currentSupplier) el.innerHTML = supplierPanelHtml(combinedSupAgg(currentSupplier), currentSupplier);
}
// Per-week order CBM for a supplier, split into committed (Committed Orders) and
// proposed (rebuy suggestions) — feeds the grid's weekly container-fill footer.
// supName null/falsy = every supplier (whole-plan); ids = optional Set of sku ids to
// restrict to (the Summary filter), null = no restriction.
function supCbmByWeek(supName, ids) {
  const com = zeros(), prop = zeros();
  for (const sku of M.skus) {
    if ((supName && sku.supplier !== supName) || !(sku.cbm > 0)) continue;
    if (ids && !ids.has(sku.id)) continue;
    const o = ORDERS[sku.id], p = PROPOSED && PROPOSED.get(sku.id);
    for (let w = 0; w < WEEKS; w++) {
      if (o && o[w]) com[w] += o[w] * sku.cbm;
      if (p && p[w]) prop[w] += p[w] * sku.cbm;
    }
  }
  return { com, prop };
}
// Colour a weekly CBM cell by how close it is to filling a full container.
function cbmFillClass(cbm, CC) {
  if (cbm < 0.05) return '';
  const f = cbm / CC;
  if (f < 0.45) return 'cbm-lo';        // far from a full container
  if (f < 0.85) return 'cbm-mid';       // building up
  if (f <= 1.12) return 'cbm-full';     // ≈ a full container
  return 'cbm-over';                    // over a container (more than one)
}

/* ================= PO ↔ container matching (Phase 1: labelling) =================
   Links a supplier's planned/committed stock to live Purchase Orders + container
   bookings. WEBSA gives PO→product+outstanding-qty; Qlik gives PO→arrival date.
   Chain: app SKU → WEBSA PO(s) for that code → container arrival week → label. */
function poDataReady() { return !!(PO_WEBSA && PO_WEBSA.pos && PO_CONTAINERS && PO_CONTAINERS.dates); }

// ISO 'YYYY-MM-DD' → this year's plan week (1..53), or 0 if outside the year.
function isoToWeek(iso) {
  if (!iso) return 0;
  const base = (M && M.week1_start) ? M.week1_start : '2025-12-29';
  const [by, bm, bd] = base.split('-').map(Number);
  const [y, mo, d] = iso.split('-').map(Number);
  const wk = Math.floor((Date.UTC(y, mo - 1, d) - Date.UTC(by, bm - 1, bd)) / (7 * 86400000)) + 1;
  return (wk >= 1 && wk <= WEEKS) ? wk : 0;
}

// A PO's container arrival week(s) for the loaded year: [{week, booked, date, basis, status, container}].
// Delivery-to-CB preferred, else ETA UK Port; if no container booking, fall back to the
// PO's WEBSA Due Date (booked=false). Split/consolidated containers → multiple weeks.
function poArrivalWeeks(po) {
  const out = [];
  const rows = PO_CONTAINERS && PO_CONTAINERS.dates && PO_CONTAINERS.dates[po];
  if (rows && rows.length) {
    for (const r of rows) {
      const date = r.deliveryCB || r.etaPort;
      const wk = isoToWeek(date);
      if (wk) out.push({ week: wk, booked: true, date, basis: r.deliveryCB ? 'CB delivery' : 'UK port ETA', status: r.status || '', container: r.container || '' });
    }
  }
  if (!out.length) {
    const info = PO_WEBSA && PO_WEBSA.pos && PO_WEBSA.pos[po];
    const due = info && info.lines.map(l => l.due).find(Boolean);
    const wk = isoToWeek(due);
    if (wk) out.push({ week: wk, booked: false, date: due, basis: 'PO due date — not yet booked', status: '', container: '' });
  }
  const seen = new Set(), uniq = [];
  for (const e of out) if (!seen.has(e.week)) { seen.add(e.week); uniq.push(e); }
  return uniq;
}

// Outstanding POs that include any of a supplier's app SKUs (matched by code).
// Returns Map PO# -> { lines:[websa line], qty }.
function supplierPOs(supName) {
  const map = new Map();
  if (!poDataReady()) return map;
  const codes = new Set(M.skus.filter(s => s.supplier === supName).map(s => s.code));
  for (const po in PO_WEBSA.pos) {
    const lines = PO_WEBSA.pos[po].lines.filter(l => codes.has(l.code) && l.outstanding > 0);
    if (lines.length) map.set(po, { lines, qty: lines.reduce((a, l) => a + l.outstanding, 0) });
  }
  return map;
}

// Committed (raised-order) units per week for a supplier, from the editable ORDERS layer.
function supCommittedByWeek(supName) {
  const com = zeros();
  for (const sku of M.skus) {
    if (sku.supplier !== supName) continue;
    const o = ORDERS[sku.id];
    if (!o) continue;
    for (let w = 0; w < WEEKS; w++) if (o[w]) com[w] += o[w];
  }
  return com;
}
// Proposed-rebuy units per week for a supplier (includes "No PO" stock demoted by re-time).
function supProposedByWeek(supName) {
  const prop = zeros();
  if (!PROPOSED) return prop;
  for (const sku of M.skus) {
    if (sku.supplier !== supName) continue;
    const p = PROPOSED.get(sku.id);
    if (!p) continue;
    for (let w = 0; w < WEEKS; w++) if (p[w]) prop[w] += p[w];
  }
  return prop;
}

// Per-week PO schedule for a supplier: week(1..WEEKS) -> [{po, booked, status, container, basis, qty}].
function supplierPoSchedule(supName) {
  const byWeek = {};
  for (const [po, info] of supplierPOs(supName)) {
    for (const a of poArrivalWeeks(po)) {
      (byWeek[a.week] = byWeek[a.week] || []).push({ po, booked: a.booked, status: a.status, container: a.container, basis: a.basis, qty: info.qty });
    }
  }
  return byWeek;
}

// Build the diagnostic report (current+future weeks only — past stock has already landed).
function poDiagnostics() {
  const d = { notBooked: [], notRaised: [], notFoundWeeks: [], codesNotInApp: [],
              unparsed: (PO_CONTAINERS && PO_CONTAINERS.unparsed) || [],
              truncated: (PO_CONTAINERS && PO_CONTAINERS.truncated) || [] };
  if (!poDataReady()) return d;
  const cur = SETTINGS.current_week, appCodes = new Set(M.skus.map(s => s.code));
  const seenCode = new Set();
  for (const po in PO_WEBSA.pos) {
    const info = PO_WEBSA.pos[po];
    const appLines = info.lines.filter(l => l.outstanding > 0 && appCodes.has(l.code));
    for (const l of info.lines) {
      if (l.outstanding > 0 && !appCodes.has(l.code) && !seenCode.has(l.code)) { seenCode.add(l.code); d.codesNotInApp.push(l.code); }
    }
    if (!appLines.length) continue;
    const booked = !!(PO_CONTAINERS.dates[po] && PO_CONTAINERS.dates[po].length);
    if (!booked) {
      const wk = poArrivalWeeks(po)[0];
      d.notBooked.push({ po, supplier: info.supplier, qty: appLines.reduce((a, l) => a + l.outstanding, 0), week: wk ? wk.week : 0 });
    }
  }
  for (const s of M.suppliers) {
    const sched = supplierPoSchedule(s.name), com = supCommittedByWeek(s.name), supPos = supplierPOs(s.name);
    const weeks = [];
    for (let w = cur - 1; w < WEEKS; w++) if (com[w] > 0 && !(sched[w + 1] && sched[w + 1].length)) weeks.push(w + 1);
    if (weeks.length) d.notFoundWeeks.push({ supplier: s.name, weeks, hasPo: supPos.size > 0 });
    const poCodes = new Set();
    for (const [, info] of supPos) for (const l of info.lines) poCodes.add(l.code);
    for (const sku of M.skus) {
      if (sku.supplier !== s.name) continue;
      const o = ORDERS[sku.id];
      if (o && o.slice(cur - 1).some(v => v > 0) && !poCodes.has(sku.code)) d.notRaised.push({ supplier: s.name, code: sku.code });
    }
  }
  return d;
}

// Supplier names in the current sidebar sort order (so the review cycle follows the
// same order the user sees in the list).
function sortedSupplierNames() {
  const sups = M.suppliers.slice();
  if (sortMode === 'value-desc') sups.sort((a, b) => supForecastValue(b.name) - supForecastValue(a.name));
  else if (sortMode === 'value-asc') sups.sort((a, b) => supForecastValue(a.name) - supForecastValue(b.name));
  else if (sortMode === 'name') sups.sort((a, b) => a.name.localeCompare(b.name));
  return sups.map(s => s.name);
}

// Flat, sidebar-ordered list of committed weeks (current week on) with no PO match:
// [{supplier, week, units, hasPo}] — ordered by supplier (sidebar order) then week.
function poUnmatchedList() {
  if (!poDataReady()) return [];
  const cur = SETTINGS.current_week, out = [];
  for (const name of sortedSupplierNames()) {
    const sched = supplierPoSchedule(name), com = supCommittedByWeek(name), hasPo = supplierPOs(name).size > 0;
    for (let w = cur - 1; w < WEEKS; w++)
      if (com[w] > 0.5 && !(sched[w + 1] && sched[w + 1].length))
        out.push({ supplier: name, week: w + 1, units: Math.round(com[w]), hasPo });
  }
  return out;
}

/* ============ Phase 2: re-time committed arrivals to PO arrival weeks ============
   For each SKU on an outstanding PO, ensure the PO's arrival week holds the PO's
   outstanding qty, MOVING the shortfall in from that SKU's nearest mismatched future
   weeks (≥ current week, not themselves PO weeks) — a pure move (never invents or drops
   units, never touches past/delivered weeks). Arrival week = booked Qlik container week
   if booked, else the WEBSA PO due-date week — so the plan aligns to the PO/Qlik exports
   regardless of booking status. Stock not on any PO is left alone.
   scope: 'sup' = current supplier only; 'all' = whole year. Returns the proposed orders
   plus a per-SKU move list for the preview (nothing is written here). */
function computeRetime(scope) {
  const cur = SETTINGS.current_week;
  const res = { newOrders: {}, moves: [], skus: 0, placedUnits: 0, clearedUnits: 0, injectedUnits: 0, weeks: new Set() };
  if (!poDataReady()) return res;
  const inScope = sku => scope === 'all' ? true : sku.supplier === currentSupplier;
  // SKU code → PO arrival weeks (booked container week, else PO due-date fallback),
  // current week on, carrying each PO's outstanding qty. `poCodes` is every product on
  // an outstanding PO regardless of which YEAR it now arrives — so a product whose PO
  // has moved into another year (no in-year arrival) still gets its stale in-year
  // committed cleared, rather than lingering in an old arrival week.
  const arrivalByCode = {};
  const poCodes = new Set();
  for (const po in PO_WEBSA.pos) {
    for (const l of PO_WEBSA.pos[po].lines) if (l.outstanding > 0) poCodes.add(l.code);
    const weeks = poArrivalWeeks(po).filter(a => a.week >= cur);
    if (!weeks.length) continue;
    for (const l of PO_WEBSA.pos[po].lines) {
      if (l.outstanding <= 0) continue;
      (arrivalByCode[l.code] = arrivalByCode[l.code] || []).push(...weeks.map(a => ({ po, qty: l.outstanding, week: a.week })));
    }
  }
  for (const sku of M.skus) {
    if (!inScope(sku)) continue;
    if (!poCodes.has(sku.code)) continue;            // not on any outstanding PO → leave this product untouched
    const lines = arrivalByCode[sku.code] || [];     // empty ⇒ its PO now arrives in another year ⇒ clear in-year committed
    const before = (ORDERS[sku.id] || EMPTY53).slice();
    const target = {};                               // PO arrival week → outstanding qty
    for (const ln of lines) target[ln.week] = (target[ln.week] || 0) + ln.qty;
    // Set the committed row from the current week on to EXACTLY the PO schedule: each
    // PO arrival week holds its outstanding qty; every other future week is cleared to
    // zero (so old, superseded arrivals don't linger and double up). Past/delivered
    // weeks (< current week) are left untouched.
    const vec = before.slice();
    const placeWeeks = [], clearWeeks = [];
    let placed = 0, cleared = 0, injected = 0;
    for (let w = cur; w <= WEEKS; w++) {
      const want = target[w] || 0;
      const had = vec[w - 1] || 0;
      if (want > 0) {
        vec[w - 1] = want;
        placeWeeks.push({ week: w, qty: Math.round(want) });
        placed += want;
        if (want > had) injected += want - had;      // units the plan didn't previously hold
      } else if (had > 0) {
        vec[w - 1] = 0;
        clearWeeks.push({ week: w, units: Math.round(had) });
        cleared += had;
      }
    }
    if (!vec.some((v, i) => v !== before[i])) continue;   // no net change → skip
    res.newOrders[sku.id] = vec;
    res.skus++;
    res.placedUnits += placed; res.clearedUnits += cleared; res.injectedUnits += injected;
    placeWeeks.forEach(p => res.weeks.add(p.week));
    clearWeeks.forEach(c => res.weeks.add(c.week));
    const pos = [...new Set(lines.map(l => l.po))];
    res.moves.push({ id: sku.id, code: sku.code, name: sku.name || '', supplier: sku.supplier, placeWeeks, clearWeeks, pos, before, after: vec.slice() });
  }
  return res;
}
// Sticky grid footer: total order CBM (committed + proposed) per week, colour-coded by
// container fill, so you can see at a glance how close each week is to a full container.
function supCbmFooterHtml(supName, CC, hw) {
  const { com, prop } = supCbmByWeek(supName);
  let cells = '', totC = 0, totP = 0;
  for (let w = 0; w < WEEKS; w++) {
    const c = com[w], p = prop[w], v = c + p; totC += c; totP += p;
    const wk = w + 1;
    const tip = `Week ${wk}: ${fmt1(v)} CBM ≈ ${(v / CC).toFixed(2)} of a ${CC} CBM container`
      + (p > 0.05 ? ` — committed ${fmt1(c)} + proposed ${fmt1(p)}` : '');
    cells += `<td class="cbmf ${cbmFillClass(v, CC)}${wk === hw ? ' curwk' : ''}" data-cbmf="${w}" title="${esc(tip)}">${v > 0.05 ? fmt1(v) : ''}</td>`;
  }
  const tot = totC + totP;
  return `<tr class="cbm-foot"><td class="lbl">Order CBM <span class="cbmf-note">/ ${CC} = container</span></td>${cells}`
    + `<td class="tot" title="${fmt1(tot)} CBM total ≈ ${(tot / CC).toFixed(1)} containers">${fmt1(tot)}</td></tr>`;
}
function refreshCbmFooter() {
  const foot = document.querySelector('.grid .cbm-foot');
  if (!foot || !currentSupplier) return;
  const tmp = document.createElement('tbody');
  tmp.innerHTML = supCbmFooterHtml(currentSupplier, SETTINGS.container_cbm || 68, highlightWeek());
  foot.replaceWith(tmp.firstElementChild);
}
// Live-rebuild the sticky PO / "No PO" row so the flags follow committed/proposed edits:
// clears "No PO" when stock leaves a week, raises it when orders are keyed into a PO-less week.
function refreshPoRow() {
  const row = document.querySelector('.grid thead .po-row');
  if (!row || !currentSupplier || !poDataReady()) return;
  const tmp = document.createElement('table');
  tmp.innerHTML = `<thead>${poRowHtml(currentSupplier)}</thead>`;
  const fresh = tmp.querySelector('.po-row');
  if (fresh) row.replaceWith(fresh);
}
// Live-update the week-header proposed-order highlight for the SKUs currently on screen.
function refreshPropWeekHeaders() {
  const ths = document.querySelectorAll('.grid thead th');
  if (!ths.length || !PROPOSED) return;
  const ids = new Set();
  planSkuIdsOnScreen().forEach(id => ids.add(id));
  const set = new Set();
  for (const id of ids) {
    const arr = PROPOSED.get(id);
    if (!arr) continue;
    for (let w = 0; w < WEEKS; w++) if (arr[w]) set.add(w + 1);
  }
  // ths[0] is the "Week" label; ths[1..WEEKS] are W1..W53; last is Total.
  for (let w = 1; w <= WEEKS; w++) {
    const th = ths[w];
    if (!th) continue;
    const on = set.has(w);
    th.classList.toggle('has-prop', on);
    if (on && !th.title) th.title = 'Proposed rebuy orders present in this week';
    else if (!on && th.title) th.removeAttribute('title');
  }
}
function initSparkTooltip() {
  const tip = document.createElement('div');
  tip.id = 'spark-tip';
  tip.style.display = 'none';
  document.body.appendChild(tip);
  document.addEventListener('mousemove', e => {
    const t = e.target, cl = t.classList;
    const spk = cl && cl.contains('spk-hit') ? t : null;
    const sl = cl && cl.contains('sl-hit') ? t : null;
    // PO breakdown shows on the PO row cell AND on the matching Committed Orders cell (same week)
    let poTip = null;
    if (!spk && !sl && t.closest) {
      const poc = t.closest('.po-cell');
      if (poc) poTip = PO_WEEK_TIP[+poc.dataset.pw];   // PO row chip: full week breakdown (all POs/products)
      else {
        const oc = t.closest('td.ocell'), inp = oc && oc.querySelector('input');
        if (inp && inp.dataset.layer === 'orders') {   // committed cell: just this product's POs that week
          const sku = skuById.get(inp.dataset.sku);
          if (sku) poTip = poProductTipHtml(+inp.dataset.w + 1, sku.code);
        }
      }
    }
    if (!spk && !sl && !poTip) { if (tip.style.display !== 'none') tip.style.display = 'none'; return; }
    if (poTip) {
      tip.innerHTML = poTip;
    } else if (spk) {
      const w = +spk.dataset.w, d = spk.dataset;
      if (!d.fk) {   // plain sparkline (no rich data): label + value only
        tip.innerHTML = `<div class="st-wk">Week ${w} · w/c ${weekDate(w)}</div>`
                      + `<div class="st-val">${esc(d.l)}: <b>${esc(d.v)}</b></div>`;
      } else {
        // supplier KPI card: this week vs LY same week + cumulatives-to-week vs LY
        const fmt = { gbp: fmtGBP, u: fmtU, 1: fmt1 }[d.fk] || fmtGBP;
        const lyYr = (LY_CACHE && LY_CACHE.year) || 'LY';
        const ty = +d.ty, cty = +d.cty;
        const hasLy = d.ly != null;
        const ly = +d.ly, cly = +d.cly;
        const pct = (a, b) => b ? `${a - b >= 0 ? '+' : '−'}${Math.abs(((a - b) / b) * 100).toFixed(0)}%` : (a ? 'new' : '0%');
        const varTxt = (a, b) => `${fmtSigned(a - b, fmt)} (${pct(a, b)})`;
        let h = `<div class="st-wk">Week ${w} · w/c ${weekDate(w)} — ${esc(d.l)}</div>`
              + `<div class="st-val">This week: <b>${fmt(ty)}</b>`
              + (hasLy ? ` <span class="st-lywk">· ${lyYr} same week: ${fmt(ly)}</span>` : '') + `</div>`
              + `<div class="st-cum-head">Cumulative to W${w}</div>`
              + `<div class="st-cum">This year: <b>${fmt(cty)}</b></div>`;
        if (hasLy) {
          h += `<div class="st-cum">${lyYr}: <b>${fmt(cly)}</b></div>`;
          if (d.inv) {
            // Stock Holding: judge the variance against SALES over the same weeks —
            // more sales on less stock = green, more stock on less sales = red
            const csty = +d.csty, csly = +d.csly;
            const stockUp = cty > cly, salesUp = csty >= csly;
            const cls = (!stockUp && salesUp) ? 'st-var-up' : (stockUp && !salesUp) ? 'st-var-down' : 'st-var-flat';
            const note = (!stockUp && salesUp) ? 'less stock, more sales ✓'
                       : (stockUp && !salesUp) ? 'more stock, less sales ✗'
                       : stockUp ? 'more stock, more sales' : 'less stock, less sales';
            h += `<div class="st-cum st-cum-var">Stock vs ${lyYr}: <b class="${cls}">${varTxt(cty, cly)}</b></div>`
               + `<div class="st-cum">Sales vs ${lyYr}: <b>${varTxt(csty, csly)}</b></div>`
               + `<div class="st-cum st-note ${cls}">${note}</div>`;
          } else {
            const cls = cty >= cly ? 'st-var-up' : 'st-var-down';
            h += `<div class="st-cum st-cum-var">Variance: <b class="${cls}">${varTxt(cty, cly)}</b></div>`;
          }
        }
        tip.innerHTML = h;
      }
    } else if (sl.dataset.kind === 'cap') {
      const w = +sl.dataset.w, pallet = +sl.dataset.pallet, racking = +sl.dataset.racking, stillage = +sl.dataset.stillage;
      const ruse = +sl.dataset.ruse, suse = +sl.dataset.suse;
      const large = +sl.dataset.large || 0, hasLuse = (sl.dataset.luse || '') !== '', luse = hasLuse ? +sl.dataset.luse : 0;
      const rcls = ruse > 100 ? 'st-var-down' : 'st-var-up', scls = suse > 100 ? 'st-var-down' : 'st-var-up';
      tip.innerHTML = `<div class="st-wk">Week ${w} · w/c ${weekDate(w)}</div>`
        + `<div class="st-val st-sales">Pallets &amp; racking: <b>${fmtU(pallet + racking)}</b> spaces · <b class="${rcls}">${ruse}%</b> of capacity</div>`
        + (racking ? `<div class="st-val"><span class="st-lywk">${fmtU(pallet)} pallet + ${fmtU(racking)} racking</span></div>` : '')
        + `<div class="st-val st-stock">Stillages: <b>${fmtU(stillage)}</b> spaces · <b class="${scls}">${suse}%</b> of capacity</div>`
        + (large || hasLuse ? `<div class="st-val st-large">Large pallets: <b>${fmtU(large)}</b> spaces`
            + (hasLuse ? ` · <b class="${luse > 100 ? 'st-var-down' : 'st-var-up'}">${luse}%</b> of capacity` : ' · <i>no capacity set</i>') + `</div>` : '')
        + (ruse > 100 || suse > 100 || luse > 100 ? `<div class="st-cum st-note st-var-down">over capacity this week ✗</div>` : '');
    } else {
      const w = +sl.dataset.w, sales = +sl.dataset.sales, fc = +sl.dataset.fc, stock = +sl.dataset.stock, cont = +sl.dataset.cont;
      const csales = +sl.dataset.csales, cfc = +sl.dataset.cfc;
      const past = w < SETTINGS.current_week;     // weeks with banked actuals
      const variance = (cur, plan) => { const d = cur - plan, p = plan ? (d / plan) * 100 : 0, s = d >= 0 ? '+' : '−'; return `${s}${fmtGBP(Math.abs(d))} (${s}${Math.abs(p).toFixed(0)}%)`; };
      let drift = '';
      if (fc > 0 && past) drift = `<div class="st-val st-drift">vs forecast: <b>${variance(sales, fc)}</b></div>`;
      // cumulative (year-to-date through the hovered week)
      let cum = `<div class="st-cum-head">Cumulative to W${w}</div>`
        + `<div class="st-cum">${past ? 'Actual' : 'Sales (inc. projected)'}: <b>${fmtGBP(csales)}</b></div>`;
      if (cfc > 0) cum += `<div class="st-cum">Forecast: <b>${fmtGBP(cfc)}</b></div>`
        + `<div class="st-cum st-cum-var">Variance: <b>${variance(csales, cfc)}</b></div>`;
      tip.innerHTML = `<div class="st-wk">Week ${w} · w/c ${weekDate(w)}</div>`
        + `<div class="st-val st-sales">${past ? 'Actual' : 'Projected'} sales: <b>${fmtGBP(sales)}</b></div>`
        + (fc > 0 ? `<div class="st-val st-fc">Forecast sales: <b>${fmtGBP(fc)}</b></div>` : '')
        + drift
        + (stock > 0 ? `<div class="st-val st-stock">Stock holding: <b>${fmtGBP(stock)}</b></div>` : '')
        + (cont > 0.05 ? `<div class="st-val st-cont">Containers: <b>${cont.toFixed(1)}</b></div>` : '')
        + cum;
    }
    tip.style.display = 'block';
    const r = tip.getBoundingClientRect(), pad = 14;
    let x = e.clientX + pad, y = e.clientY + pad;
    if (x + r.width > window.innerWidth) x = e.clientX - r.width - pad;
    if (y + r.height > window.innerHeight) y = e.clientY - r.height - pad;
    tip.style.left = x + 'px';
    tip.style.top = y + 'px';
  });
}

function renderPlan() {
  const main = document.getElementById('main');
  const sup = supByName.get(currentSupplier);
  if (!sup) { main.innerHTML = '<div class="empty">Select a supplier</div>'; return; }
  const term = searchTerm.toLowerCase();
  const allSkus = M.skus.filter(k => k.supplier === sup.name && !isRemoved(k));
  const graveN = M.skus.filter(k => k.supplier === sup.name && isRemoved(k)).length;
  const liveN = allSkus.filter(k => k.status === 'Live').length;
  const notN = allSkus.filter(k => k.status === 'Not Live').length;
  const unkN = allSkus.length - liveN - notN;

  let skus = allSkus;
  if (statusFilter === 'live') skus = skus.filter(k => k.status === 'Live');
  else if (statusFilter === 'notlive') skus = skus.filter(k => k.status === 'Not Live');
  if (term) {
    const hit = skus.filter(k => skuMatchesTerm(k, term));
    // a text search that hits nothing shows the whole supplier (as before), but a TAG
    // search must be able to say "this supplier has none" rather than silently show all
    if (hit.length || tagTermId(term)) skus = hit;
  }
  const meta = [
    sup.number ? `No. <b>${esc(sup.number)}</b>` : null,
    sup.contact ? `Contact <b>${esc(sup.contact)}</b>` : null,
    sup.port ? `Port <b>${esc(sup.port)}</b>` : null,
    sup.origin ? `Group <b>${esc(sup.origin)}</b>` : null,
    `<b>${allSkus.length}</b> products · <b class="c-live">${liveN} Live</b> · <b class="c-notlive">${notN} Not Live</b>${unkN ? ` · ${unkN} unknown` : ''}${graveN ? ` · <a class="gy-link" data-gy-sup="${esc(sup.name)}" title="Delisted products no longer on the Buying Report — open the Graveyard">${graveN} in Graveyard</a>` : ''}`,
    sup.email ? `<b>${esc(sup.email)}</b>` : null,
  ].filter(Boolean).join(' &nbsp;·&nbsp; ');
  // product ordering within the supplier: original import order / sales value / A–Z
  if (supSort === 'value') {
    const val = k => { const rr = RES.get(k.id); return rr ? rr.value.reduce((a, b) => a + b, 0) : 0; };
    skus = skus.slice().sort((a, b) => val(b) - val(a));
  } else if (supSort === 'az') {
    skus = skus.slice().sort((a, b) => a.code.localeCompare(b.code));
  }
  accForceOpen = !!term;   // searching → matching products render expanded

  const sfOpts = { all: `All (${allSkus.length})`, live: `Live (${liveN})`, notlive: `Not Live (${notN})` };
  const allOn = ROWDEFS.every(d => visible.has(d.key));
  const statusDD = `<details class="dd" id="dd-status"><summary>Status: <b>${sfOpts[statusFilter] || sfOpts.all}</b> ▾</summary><div class="dd-pop">`
    + Object.keys(sfOpts).map(k => `<label><input type="radio" name="dd-sf" class="sfbtn" data-sf="${k}"${statusFilter === k ? ' checked' : ''}> ${sfOpts[k]}</label>`).join('')
    + `</div></details>`;
  const rowsDD = `<details class="dd" id="dd-rows"><summary title="Which weekly figures show under Show numbers">Number rows: <b>${visible.size} of ${ROWDEFS.length}</b> ▾</summary><div class="dd-pop">`
    + `<label class="dd-all"><input type="checkbox" class="chip" data-row="__all__"${allOn ? ' checked' : ''}> <b>All rows</b></label><hr>`
    + ROWDEFS.map(d => `<label><input type="checkbox" class="chip" data-row="${d.key}"${visible.has(d.key) ? ' checked' : ''}> ${d.label}</label>`).join('')
    + `</div></details>`;
  const sortSeg = `<span class="seg" title="Product order within this supplier">`
    + [['orig', 'Original'], ['value', 'Value'], ['az', 'A–Z']].map(([k, l]) =>
      `<button class="srtbtn${supSort === k ? ' on' : ''}" data-srt="${k}">${l}</button>`).join('') + `</span>`;

  const t = combinedSupAgg(sup.name);
  const CC = SETTINGS.container_cbm || 68, rbMode = (SETTINGS.rebuy && SETTINGS.rebuy.mode) || 'full';
  const pt = proposedSupTotals(sup.name), gt = proposedGrandTotals();
  // scope governs the Run rebuy / Clear / Commit buttons: this supplier only, or whole year
  const scoped = rebuyScope === 'sup' ? pt : gt;
  const scopeWord = rebuyScope === 'sup' ? 'this supplier' : 'the whole year';
  const sumLbl = rebuyScope === 'sup' ? esc(titleCase(sup.name)) : 'whole plan';
  const supProd = M.skus.filter(s => s.supplier === sup.name && PROPOSED.get(s.id) && PROPOSED.get(s.id).some(v => v)).length;
  const scopeProd = rebuyScope === 'sup' ? supProd : gt.skuCount;
  let body = '';
  PANEL_IDX = new Map();
  { let nOpen = 0;   // only the first PANEL_EAGER OPEN products are drawn up front
    skus.forEach((k, i) => { const o = accForceOpen || openSkus.has(k.id); body += skuRowsHtml(k, i, o ? nOpen++ : 0); }); }
  if (!skus.length) {
    const why = term
      ? (tagTermId(term) ? `products tagged “${esc(TAG_DEF[tagTermId(term)].label)}”` : `products matching “${esc(searchTerm)}”`)
      : `${statusFilter === 'live' ? 'Live' : statusFilter === 'notlive' ? 'Not Live' : 'matching'} products`;
    body = `<tr class="skuhead"><td colspan="${WEEKS + 2}"><div class="skuhead-inner" style="color:var(--dim);font-weight:400">No ${why} for this supplier.</div></td></tr>`;
  }

  const se = SEASON();
  const mode = seasonModeFor(YEAR);
  // Forecast mode for the year: a compact pill on the supplier-name row (was a full-width
  // banner). Its popover carries the detail + the same revert / adjust / turn-off links.
  let fcLabel;
  if (mode === 'target') fcLabel = `🎯 Target ${fmtGBPk(targetValueFor(YEAR))}`;
  else if (mode === 'seasonality') {
    const gp = growthPctFor(YEAR);
    fcLabel = `🌦️ Seasonality ${Math.round(seasonStrengthFor(YEAR) * 100)}%${gp ? ` · ${gp > 0 ? '+' : ''}${gp}%` : ''}`;
  } else fcLabel = '📈 Original forecast';
  const fcBody = fcQuickHtml(mode, se);
  const bm = budgetMap();
  let budBtn = '';
  if (bm && bm.n) {
    const inB = M.skus.filter(k => !isRemoved(k) && BUDGET.skus[k.code]).length, all = M.skus.filter(k => !isRemoved(k)).length;
    budBtn = `<button type="button" id="btn-budget" class="bud-tog${BUDGET_ON ? ' on' : ''}" title="${BUDGET_ON
      ? `Using the budget file's weekly units as the ${YEAR} forecast for W${bm.first}–W${bm.last} (${inB} of ${all} products are in it; the rest, and other weeks, keep the plan forecast). Click to switch back.`
      : `Switch the ${YEAR} forecast to the budget file's weekly units (W${bm.first}–W${bm.last}, ${inB} of ${all} products) to check planned arrivals against it. Nothing is saved — switch back any time.`}">`
      + `📊 Budget units <b>${BUDGET_ON ? 'On' : 'Off'}</b></button>`;
  }
  const forecastDD = `<details class="dd fc-dd fc-${mode}${budgetActive() ? ' fc-overridden' : ''}" id="dd-forecast"><summary title="How the ${YEAR} Sales Forecast is built — click for details">${fcLabel} ▾</summary><div class="dd-pop fc-pop">${fcBody}</div></details>`;
  const allOpen = skus.length > 0 && skus.every(k => accForceOpen || openSkus.has(k.id));
  const openIds = skus.filter(k => accForceOpen || openSkus.has(k.id)).map(k => k.id);
  const numsAll = openIds.length > 0 && openIds.every(id => SKU_NUMS.has(id));
  const rebuyDD = `<details class="dd" id="dd-rebuy"><summary>⟳ Rebuy: <b>${rbMode === 'full' ? `Full ${CC}` : 'Partial'}</b> · ${rebuyScope === 'sup' ? 'supplier' : 'year'} ▾</summary><div class="dd-pop">`
    + `<div class="dd-sec">Container basket</div>`
    + `<label><input type="radio" name="dd-rm" class="rb-mode" data-mode="full"${rbMode === 'full' ? ' checked' : ''}> Full ${CC} CBM</label>`
    + `<label><input type="radio" name="dd-rm" class="rb-mode" data-mode="partial"${rbMode === 'partial' ? ' checked' : ''}> Allow partial</label>`
    + `<hr><div class="dd-sec">Run / clear / commit apply to</div>`
    + `<label><input type="radio" name="dd-rs" class="rb-scope" data-scope="sup"${rebuyScope === 'sup' ? ' checked' : ''}> This supplier</label>`
    + `<label><input type="radio" name="dd-rs" class="rb-scope" data-scope="all"${rebuyScope === 'all' ? ' checked' : ''}> Whole year</label>`
    + `</div></details>`;
  const moreDD = `<details class="dd dd-right" id="dd-more"><summary title="Export / import / container dates / revert">⋯</summary><div class="dd-pop dd-menu">`
    + `<button id="btn-export-sup" title="Download this supplier's order-planning form, including proposed rebuys (Excel)">&#x2913; Export to Excel</button>`
    + `<button id="btn-export-multi" title="Export all suppliers or a selection — one form each, delivered as a single .zip">&#x2913; Export multiple…</button>`
    + `<button id="btn-import-sup" title="Upload an edited form to confirm those orders">&#x2911; Import from Excel</button>`
    + (poDataReady() ? `<button id="btn-sup-retime" title="Re-time this supplier's committed stock arrivals to their PO arrival weeks (booked Qlik container date, else PO due date)">&#8635; Apply Qlik Container Dates</button>${PO_APPLY_UNDO ? `<button id="btn-sup-retime-undo" title="Undo the last container re-time (${esc(PO_APPLY_UNDO.label)})">&#8624; Undo re-time</button>` : ''}` : '')
    + `<hr><button id="btn-revert-orders" class="danger" title="Revert all ${YEAR} orders — choose the most recent saved configuration or the original imported file">&#8634; Revert orders</button>`
    + `</div></details>`;
  main.innerHTML = `
    <div id="totals-band">${totalsHtml()}</div>
    <div id="plan-toolbar">
      <div class="ptb-row1"><h1>${esc(sup.name)}</h1>${forecastDD}${budBtn}<div class="meta">${meta}</div><span class="rb-bar-sum">${sumLbl}: <b>${scopeProd}</b> products · <b>${(scoped.cbm / CC).toFixed(1)}</b> containers · <b>${fmtGBPk(scoped.fob)}</b> FOB proposed</span></div>
      <div class="ptb-row2">
        ${sortSeg}
        ${statusDD}
        ${rowsDD}
        ${rebuyDD}
        <button id="btn-acc-all" class="tbtn" title="${allOpen ? 'Collapse every product to its summary strip' : 'Expand every product to its full weekly grid'}">${allOpen ? '⌃ Collapse all' : '⌄ Expand all'}</button>
        <span class="seg" id="seg-stockline" title="What the height of each product's stock line shows — its colour is always weeks cover"><span class="seg-l">Stock line</span>${[['cover', 'Cover'], ['units', 'Units']].map(([k, l]) => `<button type="button" class="slbtn${STOCK_LINE === k ? ' on' : ''}" data-sl="${k}" title="${k === 'cover' ? `Weeks cover, same 0–${COVER_CAP} week scale for every product` : "Closing units, each product's own scale"}">${l}</button>`).join('')}</span>
        <button id="btn-nums-all" class="tbtn" title="Show or hide the weekly number rows (committed orders, proposed rebuy, forecast… — pick which in Number rows) for every open product">${numsAll ? '# Hide numbers' : '# Show numbers'}</button>
        <button id="btn-summaries" class="tbtn" title="Show or hide the whole-plan totals and the supplier cards above the grid, to give the products more room (remembered)">${SUMMARIES_HIDDEN ? '▾ Summaries' : '▴ Summaries'}</button>
        ${LY_CACHE ? `<label class="ghost-toggle" title="Overlay each supplier card with a faint dashed ${LY_CACHE.year} trend line"><input type="checkbox" id="ghost-chk"${GHOST_ON ? ' checked' : ''}><span>${LY_CACHE.year} trend</span></label>` : ''}
        <span class="spacer"></span>
        <span class="ptb-actions">
        ${REBUY_STALE ? `<span class="rb-stale" title="Suggestions are only ever built when you click Run rebuy — nothing has been changed for you.">⚠ suggestions may be out of date</span>` : ''}
        <button id="btn-run-rebuy" class="tbtn${REBUY_STALE ? ' rb-nudge' : ''}" title="(Re)build the Proposed Rebuy row for ${scopeWord} from the current committed orders.">&#8635; Run rebuy</button>
        <button id="btn-clear-prop" class="tbtn"${scoped.units ? '' : ' disabled'} title="Remove proposed rebuy suggestions for ${scopeWord}">Clear</button>
        <button id="btn-commit-all" class="tbtn primary"${scoped.units ? '' : ' disabled'} title="Add ${scopeWord}'s proposed rebuys (teal row) to Committed Orders as confirmed orders">&#10003; Commit ${fmtU(scoped.units)}</button>
        ${moreDD}
        </span>
        <input type="file" id="import-file" accept=".xlsx" hidden>
      </div>
    </div>
    <div id="sup-panel">${supplierPanelHtml(t, sup.name)}</div>
    <div class="gridwrap"><table class="grid"><thead>${headerRow(proposedWeekSet(skus), weekSalesFor(skus))}${poRowHtml(sup.name)}</thead>
      <tbody>${body}</tbody>
      <tfoot>${supCbmFooterHtml(sup.name, CC, highlightWeek())}</tfoot></table></div>`;
  if (reopenDD) { const dd = document.getElementById(reopenDD); if (dd) { dd.open = true; placeDD(dd); } reopenDD = null; }
  const ptbMeta = main.querySelector('#plan-toolbar .meta');   // truncates on narrow screens: full text on hover
  if (ptbMeta) ptbMeta.title = ptbMeta.textContent.replace(/\s+/g, ' ').trim();

  const ghostChk = main.querySelector('#ghost-chk');
  if (ghostChk) ghostChk.addEventListener('change', e => {
    GHOST_ON = e.target.checked; savePref('tp_ghost', GHOST_ON); refreshSupplierPanel();
  });
  main.querySelectorAll('.chip').forEach(c => c.addEventListener('change', () => {
    const k = c.dataset.row;
    if (k === '__all__') {
      const allOn = ROWDEFS.every(d => visible.has(d.key));
      visible = new Set(allOn ? DEFAULT_ROWS : ROWDEFS.map(d => d.key));
    } else {
      visible.has(k) ? visible.delete(k) : visible.add(k);
    }
    savePref('tp_visibleRows', [...visible]);
    reopenDD = 'dd-rows';   // keep the Rows popover open while ticking
    renderPlan();
  }));
  main.querySelectorAll('.sfbtn').forEach(b => b.addEventListener('change', () => {
    statusFilter = b.dataset.sf;
    savePref('tp_statusFilter', statusFilter);
    renderPlan();
  }));
  main.querySelectorAll('.srtbtn').forEach(b => b.addEventListener('click', () => {
    supSort = b.dataset.srt;
    savePref('tp_supSort', supSort);
    renderPlan();
  }));
  // product accordion: only the image, code, name and caret toggle the grid rows —
  // the rest of the banner (chips, stats, YTD) is inert so nothing mis-clicks
  main.querySelectorAll('tr.skuhead[data-acc]').forEach(hr => hr.addEventListener('click', e => {
    if (!e.target.closest('.acc-hit, .acc-car')) return;
    setSkuOpen(hr.dataset.acc, !hr.classList.contains('acc-open'));
  }));
  // per-product "Show numbers" (the button is redrawn with the chart rows, so delegate)
  main.querySelector('.gridwrap').addEventListener('click', e => {
    const b = e.target.closest('.vz-nums');
    if (b) setSkuNums(b.dataset.nums, !SKU_NUMS.has(b.dataset.nums));
  });
  main.querySelectorAll('.slbtn').forEach(b => b.addEventListener('click', () => {
    if (STOCK_LINE === b.dataset.sl) return;
    STOCK_LINE = b.dataset.sl; savePref('tp_stockLine', STOCK_LINE);
    main.querySelectorAll('.slbtn').forEach(x => x.classList.toggle('on', x.dataset.sl === STOCK_LINE));
    planSkuIdsOnScreen().forEach(id => refreshSkuPanel(id));   // redraw in place (keeps the scroll position)
  }));
  document.getElementById('btn-nums-all').addEventListener('click', () => {
    const shown = skus.filter(k => accForceOpen || openSkus.has(k.id)).map(k => k.id);
    const all = shown.length && shown.every(id => SKU_NUMS.has(id));
    shown.forEach(id => all ? SKU_NUMS.delete(id) : SKU_NUMS.add(id));
    saveSkuNums(); renderPlan();
  });
  document.getElementById('btn-summaries').addEventListener('click', e => {
    SUMMARIES_HIDDEN = !SUMMARIES_HIDDEN; savePref('tp_hide_summaries', SUMMARIES_HIDDEN);
    document.documentElement.classList.toggle('hide-summaries', SUMMARIES_HIDDEN);
    e.currentTarget.textContent = SUMMARIES_HIDDEN ? '▾ Summaries' : '▴ Summaries';
  });
  document.getElementById('btn-acc-all').addEventListener('click', () => {
    const shown = skus.map(k => k.id);
    const everyOpen = shown.length && shown.every(id => accForceOpen || openSkus.has(id));
    if (everyOpen) shown.forEach(id => openSkus.delete(id));
    else shown.forEach(id => openSkus.add(id));
    savePref('tp_openSkus', [...openSkus]);
    renderPlan();
  });
  document.getElementById('btn-export-sup').addEventListener('click', () => exportSupplier(sup.name));
  { const bb = document.getElementById('btn-budget'); if (bb) bb.addEventListener('click', toggleBudget); }
  document.getElementById('btn-export-multi').addEventListener('click', openExportDialog);
  document.getElementById('btn-import-sup').addEventListener('click', () => document.getElementById('import-file').click());
  document.getElementById('btn-revert-orders').addEventListener('click', openRevertDialog);
  document.getElementById('import-file').addEventListener('change', e => importSupplier(e, sup.name));
  { const rb = document.getElementById('btn-sup-retime'); if (rb) rb.addEventListener('click', applySupplierRetime); }
  { const ub = document.getElementById('btn-sup-retime-undo'); if (ub) ub.addEventListener('click', undoRetime); }
  const scopeArg = () => rebuyScope === 'sup' ? sup.name : null;
  const scopeTag = () => rebuyScope === 'sup' ? titleCase(sup.name) : 'whole year';
  main.querySelectorAll('.rb-scope').forEach(b => b.addEventListener('change', () => {
    rebuyScope = b.dataset.scope; savePref('tp_rebuyScope', rebuyScope);
    reopenDD = 'dd-rebuy'; renderPlan();
  }));
  document.getElementById('btn-commit-all').addEventListener('click', () => { labelNextSave(`Commit rebuy · ${scopeTag()}`); commitRebuy(scopeArg()); });
  document.getElementById('btn-run-rebuy').addEventListener('click', () => {
    labelNextSave(`Run rebuy · ${scopeTag()}`);
    REBUY_STALE = false;
    resetProposed(scopeArg()); computeAll(); markDirty(); renderPlan();
    document.getElementById('save-status').textContent = `Rebuy re-run · ${scopeTag()}`;
  });
  document.getElementById('btn-clear-prop').addEventListener('click', () => {
    labelNextSave(`Clear suggestions · ${scopeTag()}`);
    clearProposed(scopeArg()); computeAll(); markDirty(); renderPlan();
    document.getElementById('save-status').textContent = `Suggestions cleared · ${scopeTag()}`;
  });
  main.querySelectorAll('.rb-mode').forEach(b => b.addEventListener('change', () => {
    // remember the container basket, but don't re-run anything: it applies on the next
    // "Run rebuy" click, so switching the setting can't wipe suggestions already curated
    SETTINGS.rebuy.mode = b.dataset.mode; markDirty();
    REBUY_STALE = true;
    reopenDD = 'dd-rebuy'; renderPlan();
  }));
  wireFcQuick();
  const ed = document.getElementById('season-edit-link');
  if (ed) ed.addEventListener('click', () => { document.getElementById('dd-forecast')?.removeAttribute('open'); openSettings(); });
  main.querySelectorAll('.sku-explain').forEach(b => b.addEventListener('click', () => explainSku(b.dataset.sku)));
  main.querySelectorAll('.sku-details').forEach(b => b.addEventListener('click', () => openSkuDialog(b.dataset.sku)));
  main.querySelectorAll('.asp-chip').forEach(b => b.addEventListener('click', () => editAspInline(b.dataset.aspSku)));
  main.querySelectorAll('.cost-chip:not(.cbm-chip)').forEach(b => b.addEventListener('click', () => editCostInline(b.dataset.costSku, b.dataset.costK)));
  main.querySelectorAll('.cbm-chip').forEach(b => b.addEventListener('click', () => openCartonDialog(b.dataset.cbmSku)));
  main.querySelectorAll('.chan-chip').forEach(b => b.addEventListener('click', () => openChannelDialog(b.dataset.chanSku)));
  bindOrderInputs(main);
  fillLazyPanels();
  const cw = main.querySelector('thead th.curwk');
  if (cw) cw.scrollIntoView({ block: 'nearest', inline: 'center' });
}

/* ---- editing ---- */
// Highlight an order/rebuy input when the qty isn't a whole multiple of the product's
// pack size (non-blocking — just flags it, with the nearest valid quantities).
function flagPackSize(inp, id, v) {
  const sku = skuById.get(id);
  const ps = sku && Math.round(+sku.pack_size || 0);
  const bad = ps > 1 && v > 0 && (v % ps !== 0);
  inp.classList.toggle('pack-warn', bad);
  if (bad) {
    const lo = Math.floor(v / ps) * ps, hi = lo + ps;
    inp.title = `⚠ ${v} isn't a multiple of the pack size (${ps}) — nearest ${lo ? lo + ' or ' : ''}${hi}`;
  } else if (inp.title) {
    inp.title = '';
  }
}
function bindOrderInputs(root) {
  root.querySelectorAll('td.ocell input').forEach(inp => {
    inp.addEventListener('change', () => commitEdit(inp));
    inp.addEventListener('keydown', e => orderKeyNav(e, inp));
    inp.addEventListener('paste', e => orderPaste(e, inp));
    inp.addEventListener('focus', () => inp.select());
    flagPackSize(inp, inp.dataset.sku, +inp.value || 0);   // flag any pre-existing non-multiples on render
  });
}
function commitEdit(inp) {
  const id = inp.dataset.sku, w = +inp.dataset.w, layer = inp.dataset.layer || 'orders';
  let v = parseFloat(String(inp.value).replace(/[^0-9.\-]/g, ''));
  if (!isFinite(v) || v < 0) v = 0;
  v = Math.round(v);
  inp.value = v || '';
  flagPackSize(inp, id, v);          // warn if the qty isn't a whole multiple of the pack size
  if (layer === 'proposed') {
    if (!PROPOSED) PROPOSED = new Map();
    if (!PROPOSED.has(id)) PROPOSED.set(id, zeros());
    if (PROPOSED.get(id)[w] === v) return;
    PROPOSED.get(id)[w] = v;
    computeAll();               // refresh combined committed+proposed whole-plan totals
    refreshSkuCells(id);        // projection (committed + proposed) updates live
    refreshSupplierPanel();
    refreshCbmFooter();         // weekly container-fill footer updates live
    refreshWeekSales();         // the header's weekly sales follow the edit live
    refreshPropWeekHeaders();   // week-number highlight follows the edit live
    refreshPoRow();             // "No PO" flags follow the edit live
    fillTotals();               // whole-plan band proposed breakdown updates live
    const sk = skuById.get(id); if (sk) updateSupWarnIcon(sk.supplier);   // sidebar caution flag
    markDirty();                // saves proposed alongside orders/settings
    return;
  }
  if (!ORDERS[id]) ORDERS[id] = zeros();
  if (ORDERS[id][w] === v) return;
  ORDERS[id][w] = v;
  inp.classList.toggle('changed', IMPORTED[id] && IMPORTED[id][w] !== v);
  computeAll();                 // committed totals + sidebar KPIs
  refreshSkuCells(id);
  refreshSupplierPanel();
  refreshCbmFooter();           // weekly container-fill footer updates live
  refreshWeekSales();           // the header's weekly sales follow the edit live
  refreshPoRow();               // "No PO" flags follow the edit live
  fillTotals();
  updateSidebarKpi(skuById.get(id).supplier);
  markDirty();
}
function refreshSkuCells(id) {
  const sku = skuById.get(id);
  const r = computeSku(sku, combinedOrder(id)), cur = SETTINGS.current_week, hw = highlightWeek();
  const committed = ORDERS[id] || EMPTY53, proposed = (PROPOSED && PROPOSED.get(id)) || EMPTY53;
  document.querySelectorAll(`td[data-sku="${CSS.escape(id)}"]`).forEach(td => {
    const k = td.dataset.k; if (!k) return;
    const def = ROWDEFS.find(d => d.key === k);
    const src = k === 'orders' ? committed : k === 'proposed' ? proposed : r[k];
    if (td.dataset.w === 'T') {
      if (k === 'forecast') {   // Total = outturn (actuals + remaining forecast) + plan sub-value
        const outturn = r.forecastDisp.reduce((a, b) => a + b, 0);
        td.innerHTML = `${fmtU(outturn)}<span class="tot-sub" title="Full-year sales forecast (plan) — compare with your target">plan ${fmtU(src.reduce((a, b) => a + b, 0))}</span>`;
      } else {
        td.textContent = (def.edit ? fmtU : def.fmt)(src.reduce((a, b) => a + b, 0));
      }
      return;
    }
    if (def.edit) return;       // edit-row cells are inputs, not refreshed here
    const w = +td.dataset.w, v = src[w], wk = w + 1;
    td.textContent = def.fmt(v);
    td.className = '';
    td.style.background = ''; td.style.color = '';
    if (wk === hw) td.classList.add('curwk');
    if (k === 'stock' && wk >= cur && v === 0 && r.forecast[w] > 0) td.classList.add('stockout');
    else if (k === 'cover') { const cc = coverCellStyle(src, w); td.style.background = cc.bg; td.style.color = cc.color; }
    if (k === 'forecast' && wk >= cur && seasonActiveFor(YEAR)) td.classList.add('modeled');
    if (k === 'ly' && lyIsForecast(w)) td.classList.add('ly-fc');
    if (Math.abs(v) < .5 && k !== 'cover') td.classList.add('zero');
  });
  refreshSkuPanel(id);
}
function updateSidebarKpi(supName) {           // refresh one supplier's stocked-in % chip
  const t = AGG.bySup.get(supName); if (!t) return;
  const item = [...document.querySelectorAll('.sup-item')].find(el => el.dataset.sup === supName);
  if (!item) return;
  const el = item.querySelector('.si-stk'); if (!el) return;
  const pct = t.stockedPct;
  el.textContent = pct == null ? '–' : (pct >= 1000 ? '999+%' : Math.round(pct) + '%');
  el.className = 'si-stk ' + stockedClass(pct);
}
function orderKeyNav(e, inp) {
  const r = +inp.dataset.r, w = +inp.dataset.w;
  let tr = null, tw = null;
  if (e.key === 'Enter' || e.key === 'ArrowDown') { tr = r + 1; tw = w; }
  else if (e.key === 'ArrowUp') { tr = r - 1; tw = w; }
  else if (e.key === 'ArrowRight' && inp.selectionStart >= inp.value.length) { tr = r; tw = w + 1; }
  else if (e.key === 'ArrowLeft' && inp.selectionStart <= 0) { tr = r; tw = w - 1; }
  if (tr === null) return;
  const next = document.querySelector(`input[data-r="${tr}"][data-w="${tw}"]`);
  if (next) { e.preventDefault(); commitEdit(inp); next.focus(); }
}
function orderPaste(e, inp) {
  const text = (e.clipboardData || window.clipboardData).getData('text');
  if (!/[\t\n]/.test(text)) return;       // single value: default behaviour
  e.preventDefault();
  const rows = text.replace(/\r/g, '').split('\n').filter(s => s.length);
  const r0 = +inp.dataset.r, w0 = +inp.dataset.w;
  rows.forEach((line, dr) => {
    line.split('\t').forEach((cell, dw) => {
      const target = document.querySelector(`input[data-r="${r0 + dr}"][data-w="${w0 + dw}"]`);
      if (target) { target.value = cell.trim(); commitEdit(target); }
    });
  });
}

/* ---------------- summary view ---------------- */
function weeklyTable(rows) {
  const hw = highlightWeek();
  let h = '<div class="gridwrap"><table class="grid"><thead>' + headerRow() + '</thead><tbody>';
  for (const [label, arr, fmt] of rows) {
    let tot = 0;
    h += `<tr><td class="lbl">${label}</td>`;
    for (let w = 0; w < WEEKS; w++) {
      tot += arr[w];
      h += `<td class="${w + 1 === hw ? 'curwk' : ''}${Math.abs(arr[w]) < .005 ? ' zero' : ''}">${fmt(arr[w])}</td>`;
    }
    const isPct = fmt === fmtPct;
    h += `<td class="tot">${isPct ? '' : fmt(tot)}</td></tr>`;
  }
  return h + '</tbody></table></div>';
}
function fmtPct(v) { return Math.abs(v) < .0005 ? '–' : (v * 100).toFixed(0) + '%'; }

/* ---- Summary filters ----
   Narrow the whole Summary to a subset of products: code, name, status, supplier,
   category, NPD. All active criteria AND together. Because every figure is re-aggregated
   from the same per-SKU results, a filtered Summary is the real plan for that subset —
   cards, chart, channel split, weekly totals, quarters and supplier blocks all agree. */
const SUM_FILT = { code: '', name: '', status: '', supplier: '', category: '', npd: false };
function sumFiltering() {
  return !!(SUM_FILT.code.trim() || SUM_FILT.name.trim() || SUM_FILT.status
            || SUM_FILT.supplier || SUM_FILT.category || SUM_FILT.npd);
}
function sumMatches(sku) {
  const c = SUM_FILT.code.trim().toLowerCase(), n = SUM_FILT.name.trim().toLowerCase();
  if (c && !(sku.code || '').toLowerCase().includes(c)) return false;
  if (n && !(sku.name || '').toLowerCase().includes(n)) return false;
  if (SUM_FILT.status && (sku.status || '') !== SUM_FILT.status) return false;
  if (SUM_FILT.supplier && sku.supplier !== SUM_FILT.supplier) return false;
  if (SUM_FILT.category && (sku.category || '') !== SUM_FILT.category) return false;
  if (SUM_FILT.npd && !isNpd(sku)) return false;
  return true;
}
function sumSkus() { return sumFiltering() ? M.skus.filter(sumMatches) : M.skus; }
function sumFilterBar() {
  const cats = [...new Set(M.skus.map(s => s.category).filter(Boolean))].sort();
  const sups = [...M.suppliers].map(s => s.name).sort((a, b) => a.localeCompare(b));
  const opt = (v, lbl, cur) => `<option value="${esc(v)}"${v === cur ? ' selected' : ''}>${esc(lbl)}</option>`;
  return `<div class="sum-filter" id="sum-filter">
    <span class="sf-lbl">Filter</span>
    <input type="search" id="sf-code" placeholder="product code" value="${esc(SUM_FILT.code)}" autocomplete="off">
    <input type="search" id="sf-name" placeholder="product name" value="${esc(SUM_FILT.name)}" autocomplete="off">
    <select id="sf-status">${opt('', 'any status', SUM_FILT.status)}${opt('Live', 'Live', SUM_FILT.status)}${opt('Not Live', 'Not Live', SUM_FILT.status)}</select>
    <select id="sf-supplier">${opt('', 'any supplier', SUM_FILT.supplier)}${sups.map(s => opt(s, titleCase(s), SUM_FILT.supplier)).join('')}</select>
    <select id="sf-category">${opt('', 'any category', SUM_FILT.category)}${cats.map(c => opt(c, c, SUM_FILT.category)).join('')}</select>
    <label class="sf-npd" title="Only products tagged NPD for ${YEAR}"><input type="checkbox" id="sf-npd"${SUM_FILT.npd ? ' checked' : ''}> <b>NPD</b> only</label>
    <button type="button" id="sf-clear"${sumFiltering() ? '' : ' disabled'}>Clear</button>
    <span class="sf-count" id="sf-count"></span>
  </div>`;
}
// Combined Summary tab: whole-plan totals + sales-shape chart at the top, then
// per-supplier breakdowns (value split + sales chart with container markers).
// The filter bar renders once; everything below it is redrawn on each change so typing
// in a filter box never loses focus.
function renderSummary() {
  sumSupLoad();     // restore the saved supplier ranking / filters
  const main = document.getElementById('main');
  main.innerHTML = sumFilterBar() + `<div id="sum-body"></div>`;
  const draw = () => {
    renderSummaryBody();
    document.getElementById('sf-clear').disabled = !sumFiltering();
  };
  for (const [id, key] of [['sf-code', 'code'], ['sf-name', 'name']]) {
    document.getElementById(id).addEventListener('input', e => { SUM_FILT[key] = e.target.value; draw(); });
  }
  for (const [id, key] of [['sf-status', 'status'], ['sf-supplier', 'supplier'], ['sf-category', 'category']]) {
    document.getElementById(id).addEventListener('change', e => { SUM_FILT[key] = e.target.value; draw(); });
  }
  document.getElementById('sf-npd').addEventListener('change', e => { SUM_FILT.npd = e.target.checked; draw(); });
  document.getElementById('sf-clear').addEventListener('click', () => {
    SUM_FILT.code = ''; SUM_FILT.name = ''; SUM_FILT.status = '';
    SUM_FILT.supplier = ''; SUM_FILT.category = ''; SUM_FILT.npd = false;
    document.getElementById('sf-code').value = ''; document.getElementById('sf-name').value = '';
    document.getElementById('sf-status').value = ''; document.getElementById('sf-supplier').value = '';
    document.getElementById('sf-category').value = ''; document.getElementById('sf-npd').checked = false;
    draw();
  });
  draw();
}
/* ---- Summary: ranking + filtering the per-supplier blocks ----
   The blocks used to be a fixed list sorted by sales value. These let the same set be
   ranked on any of the measures a buyer actually reviews suppliers on, and narrowed to
   the ones worth looking at. Everything here works off the rows the page has already
   aggregated, so a re-rank never re-computes the plan. */
const SUM_SORTS = [
  { k: 'sales',   lbl: 'Sales value (full year)',      fmt: r => fmtGBP(r.sales) },
  { k: 'fcast',   lbl: 'Forecast value (full year)',   fmt: r => fmtGBP(r.fcast) },
  { k: 'ytdAct',  lbl: 'Actual value (YTD)',           fmt: r => fmtGBP(r.ytdAct) },
  { k: 'ytdFc',   lbl: 'Forecast value (YTD)',         fmt: r => fmtGBP(r.ytdFc) },
  { k: 'vari',    lbl: 'Variance value (YTD)',         fmt: r => fmtGBP(r.vari) },
  { k: 'variPct', lbl: 'Variance % (YTD)',             fmt: r => (r.variPct == null ? '–' : r.variPct.toFixed(1) + '%') },
  { k: 'share',   lbl: 'Share of sales %',             fmt: r => r.share.toFixed(1) + '%' },
  { k: 'units',   lbl: 'Order units',                  fmt: r => fmtU(r.units) },
  { k: 'fob',     lbl: 'Order FOB spend',              fmt: r => fmtGBP(r.fob) },
  { k: 'cont',    lbl: 'Containers',                   fmt: r => fmt1(r.cont) },
  { k: 'peakShv', lbl: 'Peak stock holding £',         fmt: r => fmtGBP(r.peakShv) },
  { k: 'stocked', lbl: 'Stocked-in %',                 fmt: r => (r.stocked == null ? '–' : r.stocked.toFixed(0) + '%') },
  { k: 'skus',    lbl: 'Number of products',           fmt: r => fmtU(r.skus) },
  { k: 'name',    lbl: 'Supplier name (A–Z)',          fmt: r => '' },
];
const SUM_SORT = Object.fromEntries(SUM_SORTS.map(d => [d.k, d]));
const SUM_SUP = { sort: 'sales', dir: -1, find: '', origin: '', vari: '', top: 0 };
let SUM_SUPROWS = [];                       // rows built by renderSummaryBody
let SUM_SUPCTX = { ids: null, CC: 68 };     // what the blocks need to draw
function sumSupLoad() {
  const s = (SETTINGS && SETTINGS.sum_sup) || {};
  if (SUM_SORT[s.sort]) SUM_SUP.sort = s.sort;
  SUM_SUP.dir = s.dir === 1 ? 1 : -1;
  SUM_SUP.find = s.find || '';
  SUM_SUP.origin = s.origin || '';
  SUM_SUP.vari = s.vari || '';
  SUM_SUP.top = +s.top || 0;
}
function sumSupSave() { SETTINGS.sum_sup = { ...SUM_SUP }; markDirty(); }
// The rows that survive the filters, in the chosen order. `name` always sorts A–Z on the
// text; everything else is numeric, with missing values pushed to the bottom either way.
function sumSupView() {
  const q = SUM_SUP.find.trim().toLowerCase();
  let rows = SUM_SUPROWS.filter(r => {
    if (q && !(r.name.toLowerCase().includes(q) || (r.origin || '').toLowerCase().includes(q))) return false;
    if (SUM_SUP.origin && (r.origin || '') !== SUM_SUP.origin) return false;
    if (SUM_SUP.vari === 'ahead' && !(r.vari > 0)) return false;
    if (SUM_SUP.vari === 'behind' && !(r.vari < 0)) return false;
    return true;
  });
  const k = SUM_SUP.sort, d = SUM_SUP.dir;   // d = -1 is the "first" direction, +1 the reverse
  // the name sort reads A–Z in its default direction; every numeric measure reads high-first
  if (k === 'name') rows.sort((a, b) => -d * a.name.localeCompare(b.name));
  else rows.sort((a, b) => {
    const av = a[k], bv = b[k];
    if (av == null && bv == null) return 0;
    if (av == null) return 1;                 // no value always sinks, whichever way round
    if (bv == null) return -1;
    return d * (av - bv);                     // d=-1 -> b-a (high first); d=+1 -> a-b
  });
  if (SUM_SUP.top > 0) rows = rows.slice(0, SUM_SUP.top);
  return rows;
}
// The direction button reads differently for a name sort than for a number.
function sumSupDirLabel() {
  const name = SUM_SUP.sort === 'name';
  if (SUM_SUP.dir === 1) return name ? 'Z &rarr; A' : '&#8593; Low &rarr; High';
  return name ? 'A &rarr; Z' : '&#8595; High &rarr; Low';
}
function sumSupToolbar() {
  const origins = [...new Set(SUM_SUPROWS.map(r => r.origin).filter(Boolean))].sort();
  const opt = (v, l, cur) => `<option value="${esc(v)}"${v === cur ? ' selected' : ''}>${esc(l)}</option>`;
  return `<div class="sum-suptools">
    <label class="sst-f">Rank by
      <select id="sst-sort">${SUM_SORTS.map(d => opt(d.k, d.lbl, SUM_SUP.sort)).join('')}</select></label>
    <button type="button" id="sst-dir" class="sst-dir" title="Reverse the order">${sumSupDirLabel()}</button>
    <input type="search" id="sst-find" placeholder="supplier or group…" value="${esc(SUM_SUP.find)}" autocomplete="off">
    ${origins.length ? `<select id="sst-origin">${opt('', 'any group', SUM_SUP.origin)}${origins.map(o => opt(o, o, SUM_SUP.origin)).join('')}</select>` : ''}
    <select id="sst-vari" title="Filter on year-to-date performance against the plan">
      ${opt('', 'any performance', SUM_SUP.vari)}${opt('ahead', 'Ahead of plan', SUM_SUP.vari)}${opt('behind', 'Behind plan', SUM_SUP.vari)}</select>
    <select id="sst-top">${[0, 10, 20, 50].map(n => opt(String(n), n ? `top ${n}` : 'show all', String(SUM_SUP.top))).join('')}</select>
    <span class="sst-n" id="sst-n"></span>
    <button type="button" id="sst-reset" class="sst-reset">Reset</button>
  </div>`;
}
function sumSupBlocksHtml(rows) {
  if (!rows.length) return '<p class="muted-note">No suppliers match these filters.</p>';
  const d = SUM_SORT[SUM_SUP.sort];
  return rows.map((r, idx) => {
    const metrics = [
      ['Sales', fmtGBP(r.sales)], ['Share', r.share.toFixed(1) + '%'],
      ['Units', fmtU(r.units)], ['FOB', fmtGBP(r.fob)],
      ['Containers', fmt1(r.cont)], ['Peak stock', fmtGBP(r.peakShv)],
    ].map(([l, v]) => `<span>${l} <b>${v}</b></span>`).join('');
    const ytdHtml = r.hasYtd ? `<div class="sum-sup-ytd"><span class="ssy-lbl">YTD to W${r.aw}:</span>`
      + `<span>actual <b>${fmtGBP(r.ytdAct)}</b></span>`
      + `<span>forecast <b>${fmtGBP(r.ytdFc)}</b></span>`
      + `<span>variance <b class="${r.vari >= 0 ? 'c-up' : 'c-down'}">${r.vari >= 0 ? '+' : '−'}${fmtGBP(Math.abs(r.vari))} (${r.vari >= 0 ? '+' : '−'}${Math.abs(r.variPct || 0).toFixed(0)}%)</b></span></div>` : '';
    // when ranked on something other than sales, show that measure beside the rank so
    // the ordering is legible rather than mysterious
    const by = (d && d.k !== 'sales' && d.fmt(r)) ? `<span class="ssh-by" title="${esc(d.lbl)}">${d.fmt(r)}</span>` : '';
    return `<div class="sum-sup">
      <div class="sum-sup-head">
        <h3><span class="sum-sup-rank">#${idx + 1}</span><a data-sup="${esc(r.name)}" title="Open in Plan view">${esc(r.name)}</a>${r.origin ? `<span class="ssh-grp">${esc(r.origin)}</span>` : ''}${by}</h3>
        <div class="sum-sup-metrics">${metrics}</div>
      </div>
      ${ytdHtml}
      ${salesChart(r.t.sales, r.cont7, r.t.shv, r.t.fcSales, { h: 84 })}</div>`;
  }).join('');
}
function bindSupLinks(root) {
  root.querySelectorAll('a[data-sup]').forEach(a => a.addEventListener('click', () => {
    currentSupplier = a.dataset.sup; savePref('tp_supplier', currentSupplier); setView('plan');
  }));
}
// Re-draw only the supplier section — the charts above it are untouched by a re-rank.
function renderSupBlocks() {
  const box = document.getElementById('sum-sups');
  if (!box) return;
  const rows = sumSupView();
  box.innerHTML = sumSupBlocksHtml(rows);
  bindSupLinks(box);
  const n = document.getElementById('sst-n');
  if (n) {
    const shown = rows.length;
    n.innerHTML = shown === SUM_SUPROWS.length
      ? `<b>${shown}</b> supplier${shown === 1 ? '' : 's'}`
      : `<b>${shown}</b> of ${SUM_SUPROWS.length}`;
  }
}
function bindSupTools() {
  const re = () => { sumSupSave(); renderSupBlocks(); };
  const sel = (id, key, num) => {
    const el = document.getElementById(id);
    if (el) el.addEventListener('change', e => { SUM_SUP[key] = num ? +e.target.value : e.target.value; re(); });
  };
  const sortSel = document.getElementById('sst-sort');
  if (sortSel) sortSel.addEventListener('change', e => {
    SUM_SUP.sort = e.target.value;
    const d = document.getElementById('sst-dir');
    if (d) d.innerHTML = sumSupDirLabel();   // "A → Z" for a name sort, arrows for a number
    re();
  });
  sel('sst-origin', 'origin'); sel('sst-vari', 'vari'); sel('sst-top', 'top', true);
  const find = document.getElementById('sst-find');
  if (find) find.addEventListener('input', e => { SUM_SUP.find = e.target.value; re(); });
  const dir = document.getElementById('sst-dir');
  if (dir) dir.addEventListener('click', () => {
    SUM_SUP.dir = SUM_SUP.dir === 1 ? -1 : 1;
    dir.innerHTML = sumSupDirLabel();
    re();
  });
  const reset = document.getElementById('sst-reset');
  if (reset) reset.addEventListener('click', () => {
    Object.assign(SUM_SUP, { sort: 'sales', dir: -1, find: '', origin: '', vari: '', top: 0 });
    sumSupSave();
    const tools = document.getElementById('sum-suptools-wrap');
    if (tools) { tools.innerHTML = sumSupToolbar(); bindSupTools(); }
    renderSupBlocks();
  });
}
function renderSummaryBody() {
  const skus = sumSkus();
  const filtered = sumFiltering();
  const ids = filtered ? new Set(skus.map(s => s.id)) : null;
  const A = filtered ? aggregateOver(skus) : AGG;
  const g = A.g;
  document.getElementById('sf-count').innerHTML = filtered
    ? `<b>${skus.length}</b> of ${M.skus.length} products`
    : `all <b>${M.skus.length}</b> products`;
  const CC = SETTINGS.container_cbm || 68;
  const sum = (a, from, to) => a.slice(from, to).reduce((x, y) => x + y, 0);
  const sumAll = a => a.reduce((x, y) => x + y, 0);
  const q = [[0, 13], [13, 26], [26, 39], [39, 53]];
  const hist = (M.history && M.history.quarters) || {};

  // Year-to-date comparison through the most recent actual data week (= week before
  // the current week). `salesArr` holds banked actuals over those weeks; `fcArr` the plan.
  const aw = SETTINGS.current_week - 1;
  const ytd = (salesArr, fcArr) => {
    if (aw < 1) return null;
    const actual = sum(salesArr, 0, aw), fcast = sum(fcArr, 0, aw);
    const v = actual - fcast, pct = fcast ? (v / fcast) * 100 : 0;
    return { actual, fcast, v, pct, sign: v >= 0 ? '+' : '−', cls: v >= 0 ? 'c-up' : 'c-down' };
  };
  const gy = ytd(g.sales, g.fcSales);
  const gSub = gy ? `<div class="kpi-ytd">
      <div class="kpi-ytd-h">YTD to W${aw} (banked actuals)</div>
      <div class="kpi-ytd-r"><span>Actual sales</span><b>${fmtGBPk(gy.actual)}</b></div>
      <div class="kpi-ytd-r"><span>Forecast</span><b>${fmtGBPk(gy.fcast)}</b></div>
      <div class="kpi-ytd-r"><span>Variance</span><b class="${gy.cls}">${gy.sign}${fmtGBPk(Math.abs(gy.v))} (${gy.sign}${Math.abs(gy.pct).toFixed(0)}%)</b></div>
    </div>` : '';

  const cards = [
    [fmtGBPk(g.totSales), 'Forecast sales ' + YEAR, gSub],
    [Math.round(g.totSold).toLocaleString(), 'Selling units ' + YEAR],
    [fmtGBPk(g.totFob), 'Order FOB spend'],
    [Math.round(g.totUnits).toLocaleString(), 'Order units'],
    [Math.round(g.totCbm).toLocaleString() + ' cbm', 'Order volume'],
    [g.totContainers.toFixed(1), 'Containers (' + CC + ' cbm)'],
    [fmtGBPk(g.peakShv), 'Peak stock holding (W' + g.peakShvWk + ')'],
    [(g.peakRack * 100).toFixed(0) + '%', 'Peak racking use (W' + g.peakRackWk + ')'],
    [(g.peakStill * 100).toFixed(0) + '%', 'Peak stillage use (W' + g.peakStillWk + ')'],
  ].map(([v, l, s]) => `<div class="card${s ? ' card-wide' : ''}"><div class="v">${v}</div><div class="l">${l}</div>${s || ''}</div>`).join('');

  // container arrivals per week (committed + proposed) across the products in view
  const gc = supCbmByWeek(null, ids);
  const gCont = gc.com.map((c, w) => (c + gc.prop[w]) / CC);

  // Prior-year quarters are whole-plan history — there is no per-product breakdown of
  // them — so while filtered we drop those columns rather than invite a false comparison.
  const priorYears = filtered ? [] : Object.keys(hist);
  let qt = `<table class="flat"><thead><tr><th></th>${priorYears.map(y => `<th>${y} actual</th>`).join('')}
            <th>${YEAR} forecast</th><th>${YEAR} import FOB</th></tr></thead><tbody>`;
  ['Q1', 'Q2', 'Q3', 'Q4'].forEach((qn, i) => {
    qt += `<tr><td>${qn}</td>${priorYears.map(y => `<td>${fmtGBP(hist[y][i])}</td>`).join('')}
           <td>${fmtGBP(sum(g.sales, ...q[i]))}</td><td>${fmtGBP(sum(g.fob, ...q[i]))}</td></tr>`;
  });
  qt += `<tr class="tot"><td>Year</td>${priorYears.map(y => `<td>${fmtGBP(hist[y].reduce((a, b) => a + b, 0))}</td>`).join('')}
         <td>${fmtGBP(g.totSales)}</td><td>${fmtGBP(g.totFob)}</td></tr></tbody></table>`;

  const chartLegend = `<div class="sum-legend">
    <span class="lg-line">Sales £ (actual / projected)</span>
    <span class="lg-fc">Forecast sales £ (plan)</span>
    <span class="lg-stock">Stock holding £ (own scale)</span>
    <span class="lg-cont">Containers arriving (committed + proposed)</span>
    ${highlightWeek() ? '<span class="lg-cur">Current week</span>' : ''}
    <span class="lg-hint">Hover a chart for weekly detail</span></div>`;

  // per-supplier breakdown rows (sorted by sales, suppliers with any sales)
  const totSales = g.totSales || 1;
  const skuCount = {};
  for (const k of skus) skuCount[k.supplier] = (skuCount[k.supplier] || 0) + 1;
  const supRows = M.suppliers.map(s => {
    const t = A.bySup.get(s.name);
    if (!t) return null;
    const sales = sumAll(t.sales);
    const cb = supCbmByWeek(s.name, ids);
    const y = ytd(t.sales, t.fcSales);
    return { name: s.name, origin: s.origin || '', t, aw,
             sales, fcast: sumAll(t.fcSales), units: sumAll(t.units), fob: sumAll(t.fob),
             cbm: sumAll(t.cbm), cont: sumAll(t.cbm) / CC, peakShv: Math.max(0, ...t.shv),
             share: 100 * sales / totSales, stocked: t.stockedPct,
             skus: skuCount[s.name] || 0,
             cont7: cb.com.map((c, w) => (c + cb.prop[w]) / CC),
             hasYtd: !!y, ytdAct: y ? y.actual : null, ytdFc: y ? y.fcast : null,
             vari: y ? y.v : null, variPct: y ? y.pct : null };
  }).filter(r => r && r.sales > 0.5);
  SUM_SUPROWS = supRows;
  SUM_SUPCTX = { ids, CC };

  const scope = filtered
    ? `${skus.length} selected product${skus.length === 1 ? '' : 's'}`
    : 'all suppliers';
  const body = document.getElementById('sum-body');
  body.innerHTML = `
    <div class="cards">${cards}</div>
    <div class="sum-grand">
      <div class="sum-sec-title">Whole-year sales shape — ${esc(scope)}</div>
      ${salesChart(g.sales, gCont, g.shv, g.fcSales, { h: 150 })}
      ${chartLegend}
    </div>
    ${chanSummaryHtml(skus)}
    <h2 class="sect">Weekly totals — ${YEAR}${filtered ? ' · selection' : ''}</h2>
    ${weeklyTable([
      ['Sales £', g.sales, fmtGBP],
      ['Selling units', g.sold, fmtU],
      ['Forecast units', g.fcUnits, fmtU],
      ['Order units', g.units, fmtU],
      ['Order FOB £', g.fob, fmtGBP],
      ['Arrival CBM', g.cbm, fmt1],
      ['Containers', g.containers, fmt1],
      ['Stock holding £', g.shv, fmtGBP],
      ['Pallet spaces', g.pallet, fmtU],
      ['Large pallet spaces', g.largePallet, fmtU],
      ['Stillage spaces', g.stillage, fmtU],
      ['Racking spaces', g.racking, fmtU],
      ['Racking use (WEBSA)', g.rackUseWebsa, fmtPct],
      ['Racking use (total)', g.rackUseTotal, fmtPct],
      ['Stillage use (WEBSA)', g.stillUseWebsa, fmtPct],
      ['Stillage use (total)', g.stillUseTotal, fmtPct],
      ['Large pallet use', g.largeUse, fmtPct],
    ])}
    <h2 class="sect">Quarterly sales${filtered ? ' — selection' : ' vs history'}</h2>
    ${filtered ? '<p class="muted-note">Prior-year quarters are whole-plan actuals only, so they are left out while a filter is on.</p>' : ''}${qt}
    <h2 class="sect">Supplier breakdown${filtered ? ' (selection)' : ''}</h2>
    ${supRows.length ? `<div id="sum-suptools-wrap">${sumSupToolbar()}</div>` : ''}
    <div id="sum-sups">${supRows.length ? '' : `<p class="muted-note">No products match these filters.${SUM_FILT.npd
      ? ` No products are tagged NPD in ${YEAR} — the tag only shows in the plan year a product was entered for, so try another year.` : ''}</p>`}</div>
    <div style="height:30px"></div>`;
  bindSupLinks(body);
  if (supRows.length) { bindSupTools(); renderSupBlocks(); }
}

/* ================= Warehouse Capacity view ================= */
let WH_WEEK = 0;    // the week the leaderboards show (follows the graph hover)
let WH_PIN = 0;     // clicked week: holds WH_WEEK against hover until clicked again
const WH_FIND = { pal: '', still: '' };   // per-table search (code / name / supplier)
let WH_NPD = false;                       // narrow both tables + the chart to NPD lines
const WH_TOP = 15;  // leaderboard length — always rendered, so the panels never resize
// Capacity utilisation chart — same visual language as salesChart. Pallets+racking and
// stillage lines, plus large pallets as an orange shaded line (once a large-pallet
// capacity is set), each as a % of its capacity, with a dashed 100% reference. Hit
// columns drive the shared hover tooltip (kind='cap').
function capacityChart(d, opt) {
  opt = opt || {};
  const W = 1000, H = opt.h || 150, padT = 12, padB = 22, n = d.rackUse.length;
  const innerH = H - padT - padB, base = padT + innerH;
  const large = !!(d.largeUse && d.largeTotal > 0);       // no capacity → no % to plot
  const maxV = Math.max(1.05, ...d.rackUse, ...d.stillUse, ...(large ? d.largeUse : [0])) * 1.05;
  const x = i => (i / (n - 1)) * W;
  const y = v => padT + (1 - v / maxV) * innerH;
  let rl = '', area = `M0 ${base.toFixed(1)}`;
  for (let i = 0; i < n; i++) { const px = x(i).toFixed(1), py = y(d.rackUse[i]).toFixed(1); rl += (i ? 'L' : 'M') + px + ' ' + py + ' '; area += ` L${px} ${py}`; }
  area += ` L${W} ${base.toFixed(1)} Z`;
  let sl2 = '';
  for (let i = 0; i < n; i++) sl2 += (i ? 'L' : 'M') + x(i).toFixed(1) + ' ' + y(d.stillUse[i]).toFixed(1) + ' ';
  let ll = '', larea = `M0 ${base.toFixed(1)}`;
  if (large) {
    for (let i = 0; i < n; i++) { const px = x(i).toFixed(1), py = y(d.largeUse[i]).toFixed(1); ll += (i ? 'L' : 'M') + px + ' ' + py + ' '; larea += ` L${px} ${py}`; }
    larea += ` L${W} ${base.toFixed(1)} Z`;
  }
  const capY = y(1).toFixed(1);
  const capLine = `<line class="cap-100" x1="0" y1="${capY}" x2="${W}" y2="${capY}"/>`
    + `<text class="sl-ax cap-100-lbl" x="4" y="${(+capY - 3).toFixed(1)}" text-anchor="start">capacity 100%</text>`;
  let grid = '', axis = `<text class="sl-ax" x="2" y="${H - 4}" text-anchor="start">W1</text>`;
  [13, 26, 39].forEach(qk => {
    const gx = x(qk);
    grid += `<line class="sl-grid" x1="${gx.toFixed(1)}" y1="${padT}" x2="${gx.toFixed(1)}" y2="${base.toFixed(1)}"/>`;
    axis += `<text class="sl-ax" x="${gx.toFixed(1)}" y="${H - 4}" text-anchor="middle">W${qk + 1}</text>`;
  });
  axis += `<text class="sl-ax" x="${(W - 2).toFixed(1)}" y="${H - 4}" text-anchor="end">W${n}</text>`;
  let curLine = ''; const cw = highlightWeek();
  if (cw >= 1 && cw <= n) { const cx = x(cw - 1).toFixed(1); curLine = `<line class="sl-cur" x1="${cx}" y1="${padT}" x2="${cx}" y2="${base.toFixed(1)}"/>`; }
  let pinLine = '';                                     // clicked (held) week
  if (opt.pin >= 1 && opt.pin <= n) {
    const px = x(opt.pin - 1).toFixed(1);
    pinLine = `<line class="sl-pin" x1="${px}" y1="${padT}" x2="${px}" y2="${base.toFixed(1)}"/>`;
  }
  const hw = W / (n - 1); let hits = '';
  for (let i = 0; i < n; i++) {
    hits += `<rect class="sl-hit" x="${(x(i) - hw / 2).toFixed(1)}" y="0" width="${hw.toFixed(1)}" height="${H}" fill="transparent"`
      + ` data-kind="cap" data-w="${i + 1}" data-pallet="${Math.round(d.pallet[i])}" data-racking="${Math.round(d.racking[i])}"`
      + ` data-stillage="${Math.round(d.stillage[i])}" data-ruse="${(d.rackUse[i] * 100).toFixed(0)}" data-suse="${(d.stillUse[i] * 100).toFixed(0)}"`
      + ` data-large="${Math.round((d.largePallet || [])[i] || 0)}" data-luse="${large ? (d.largeUse[i] * 100).toFixed(0) : ''}"></rect>`;
  }
  const largeSvg = large ? `<path class="sl-large-area" d="${larea}"/><path class="sl-large" d="${ll}"/>` : '';
  return `<svg class="saleschart" viewBox="0 0 ${W} ${H}">${grid}${capLine}<path class="sl-area" d="${area}"/>`
    + `<path class="sl-line" d="${rl}"/>${largeSvg}<path class="sl-stock" d="${sl2}"/>${curLine}${pinLine}${axis}${hits}</svg>`;
}
// ---- product selection: each leaderboard has its own search over code / name / supplier ----
function whHolds(sku) { return sku.fpq > 0 && !!sku.pallet_type; }   // takes warehouse space at all
function whIsStill(sku) { return sku.pallet_type === 'Stillage'; }
function whSide(sku) { return whIsStill(sku) ? 'still' : 'pal'; }    // pallets+racking vs stillages
function whMatch(sku, q) {
  if (!q) return true;
  return (sku.code || '').toLowerCase().includes(q)
      || (sku.name || '').toLowerCase().includes(q)
      || (sku.supplier || '').toLowerCase().includes(q);
}
function whQuery(side) { return (WH_FIND[side] || '').trim().toLowerCase(); }
function whFiltering() { return !!(whQuery('pal') || whQuery('still') || WH_NPD); }
// the NPD toggle applies to both sides and combines with each side's text search
function whPass(sku, q) { return (!WH_NPD || isNpd(sku)) && whMatch(sku, q); }
// The set of SKUs the chart / cards / weekly table should cover: null = everything,
// otherwise the products matching whichever searches are active (each search only
// applies to its own side, so a pallet search never hides stillage lines).
function whSelectedIds() {
  if (!whFiltering()) return null;
  const qp = whQuery('pal'), qs = whQuery('still');
  const ids = new Set();
  for (const sku of M.skus) {
    if (!whHolds(sku)) continue;
    const q = whSide(sku) === 'still' ? qs : qp;
    // with only the NPD toggle on, both sides are in scope; a side's text search narrows it
    if ((q || WH_NPD) && whPass(sku, q)) ids.add(sku.id);
  }
  return ids;
}
// Weekly space series for a subset (null = all). Mirrors the computeAll maths exactly,
// so the unfiltered result equals AGG.g.
// The PIM pallet type a product's spaces are filed under on the Warehouse page — its PIM
// type, else "<pool> (no PIM type)" so the breakdown still adds up to the pool totals.
function whPimKey(sku) { return sku.pim_pallet || `${sku.pallet_type || 'Pallet'} · no PIM type`; }
const WH_POOL_OF = t => t === 'Stillage' ? 'still' : t === 'Large Pallet' ? 'large' : 'pal';
function whSeries(ids) {
  const pallet = zeros(), racking = zeros(), stillage = zeros(), largePallet = zeros();
  const byPim = {}, pimPool = {};
  let products = 0;
  for (const sku of M.skus) {
    if (!whHolds(sku)) continue;
    if (ids && !ids.has(sku.id)) continue;
    const r = RES.get(sku.id); if (!r) continue;
    products++;
    const tgt = sku.pallet_type === 'Stillage' ? stillage : sku.pallet_type === 'Racking' ? racking
              : sku.pallet_type === 'Large Pallet' ? largePallet : pallet;
    const k = whPimKey(sku);
    if (!byPim[k]) { byPim[k] = zeros(); pimPool[k] = WH_POOL_OF(sku.pallet_type); }
    for (let w = 0; w < WEEKS; w++) {
      const sp = Math.ceil(r.stock[w] / sku.fpq);
      tgt[w] += sp;
      byPim[k][w] += sp;
    }
  }
  const cap = SETTINGS.capacities || {};
  const rackTotal = (+cap.racking_websa || 0) + (+cap.racking_express || 0) + (+cap.racking_refit || 0);
  const stillTotal = (+cap.stillage_websa || 0) + (+cap.stillage_lough || 0) + (+cap.stillage_express || 0) + (+cap.stillage_free || 0);
  const rackUse = pallet.map((p, w) => rackTotal > 0 ? (p + racking[w]) / rackTotal : 0);
  const stillUse = stillage.map(v => stillTotal > 0 ? v / stillTotal : 0);
  const largeTotal = +cap.large_pallet || 0;
  const largeUse = largePallet.map(v => largeTotal > 0 ? v / largeTotal : 0);
  const peakRack = Math.max(...rackUse), peakStill = Math.max(...stillUse), peakLarge = Math.max(...largeUse);
  return { pallet, racking, stillage, largePallet, rackUse, stillUse, largeUse, rackTotal, stillTotal, largeTotal, products, byPim, pimPool,
           peakRack, peakRackWk: rackUse.indexOf(peakRack) + 1,
           peakStill, peakStillWk: stillUse.indexOf(peakStill) + 1,
           peakLarge, peakLargeWk: largeUse.indexOf(peakLarge) + 1 };
}
// Ranked products for one side in one week, honouring that side's search.
function whRank(week, side) {
  const w = week - 1, q = whQuery(side), out = [];
  for (const sku of M.skus) {
    if (!whHolds(sku) || whSide(sku) !== side || !whPass(sku, q)) continue;
    const r = RES.get(sku.id); if (!r) continue;
    const spaces = Math.ceil((r.stock[w] || 0) / sku.fpq);
    if (spaces <= 0) continue;
    out.push({ code: sku.code, name: sku.name || '', supplier: sku.supplier, spaces, type: sku.pallet_type });
  }
  out.sort((a, b) => b.spaces - a.spaces);
  return out;
}
// Always renders WH_TOP rows (hidden filler for the remainder) plus a fixed footer line,
// so the panels are a constant height no matter how many products a week holds.
function whRowsHtml(arr, cls, searching) {
  const top = arr.slice(0, WH_TOP), max = (top[0] && top[0].spaces) || 1;
  let html = top.map(r => `<div class="wh-row">`
    + `<div class="wh-bar-wrap"><div class="wh-bar ${cls}" style="width:${(r.spaces / max * 100).toFixed(1)}%"></div>`
    + `<span class="wh-code">${esc(r.code)}</span><span class="wh-nm" title="${esc(r.supplier)}">${esc(r.name)}</span></div>`
    + `<span class="wh-sp"><b>${fmtU(r.spaces)}</b> ${r.type === 'Racking' ? 'rack' : r.type === 'Large Pallet' ? 'LP' : 'sp'}</span></div>`).join('');
  if (!arr.length) html = `<div class="wh-row wh-none"><div class="muted-note">${searching ? 'Nothing matching this search holds stock in this week.' : 'No stock held in this week.'}</div></div>`;
  const filled = arr.length ? top.length : 1;
  for (let i = filled; i < WH_TOP; i++)
    html += `<div class="wh-row wh-ghost"><div class="wh-bar-wrap"><span class="wh-code">&nbsp;</span></div><span class="wh-sp">&nbsp;</span></div>`;
  const more = arr.length > top.length ? `+${arr.length - top.length} more` : '&nbsp;';
  return html + `<div class="wh-more muted-note">${more}</div>`;
}
// One column shell: title + its own search box + a rows container. The shell is rendered
// once so typing in the search survives every week change (only the rows are redrawn).
function whColShell(side, title, ph) {
  return `<div class="wh-col">
    <div class="wh-col-h">${title}<span class="wh-col-tot" id="wh-tot-${side}"></span></div>
    <div class="wh-find"><input type="search" id="wh-find-${side}" placeholder="${ph}" autocomplete="off" value="${esc(WH_FIND[side])}">
      <button type="button" class="wh-find-x" data-side="${side}" title="Clear this search">✕</button></div>
    <div id="wh-rows-${side}"></div>
  </div>`;
}
let WH_LAST = null;                 // the series last drawn (whole warehouse or the selection)
// PIM types in pool order (pallets & racking → large pallets → stillages), biggest first,
// with the "no PIM type" remainder last in each pool.
function whPimOrder(s) {
  const rank = { pal: 0, large: 1, still: 2 };
  const peak = k => Math.max(0, ...s.byPim[k]);
  return Object.keys(s.byPim).filter(k => peak(k) > 0).sort((a, b) =>
    (rank[s.pimPool[a]] - rank[s.pimPool[b]]) || (a.includes('no PIM') - b.includes('no PIM')) || peak(b) - peak(a));
}
// The "Spaces by pallet type" panel: each capacity pool for week `wk`, its total against
// capacity, and a bar per PIM pallet type.
function whDrawPim(s, wk) {
  const box = document.getElementById('wh-pim'); if (!box || !s) return;
  const w = Math.max(1, Math.min(WEEKS, wk || 1)) - 1;
  const pools = [['pal', 'Pallets & racking', s.rackTotal], ['large', 'Large pallets', s.largeTotal], ['still', 'Stillages', s.stillTotal]];
  box.innerHTML = pools.map(([pool, title, cap]) => {
    const keys = whPimOrder(s).filter(k => s.pimPool[k] === pool);
    const tot = keys.reduce((a, k) => a + (s.byPim[k][w] || 0), 0);
    // every bar measures against the pool's capacity (100% = full), so the three pools read
    // alike; with no capacity set they fall back to the largest type in the pool
    const scale = cap > 0 ? cap : Math.max(1, ...keys.map(k => s.byPim[k][w] || 0));
    const pct = cap > 0 ? tot / cap * 100 : null;
    const capTxt = cap > 0 ? `${fmtU(tot)} of ${fmtU(cap)} · <b class="${pct > 100 ? 'wpr-over' : ''}">${Math.round(pct)}%</b>` : `${fmtU(tot)} spaces · <span class="wh-pim-nocap">capacity not set</span>`;
    const poolBar = cap > 0
      ? `<div class="wpr-pool" title="${fmtU(tot)} of ${fmtU(cap)} spaces (${Math.round(pct)}%)"><i class="p-${pool}${pct > 100 ? ' over' : ''}" style="width:${Math.min(100, pct).toFixed(1)}%"></i></div>` : '';
    const rows = keys.map(k => {
      const v = s.byPim[k][w] || 0;
      const share = cap > 0 ? ` <span class="wpr-pc">${Math.round(v / cap * 100)}%</span>` : '';
      return `<div class="wh-pim-row${k.includes('no PIM') ? ' none' : ''}"><span class="wpr-k">${esc(k)}</span>`
        + `<span class="wpr-bar" title="${cap > 0 ? `${fmtU(v)} of the ${fmtU(cap)} ${esc(title.toLowerCase())} capacity` : ''}"><i class="p-${pool}" style="width:${Math.min(100, v / scale * 100).toFixed(1)}%"></i></span><b>${fmtU(v)}${share}</b></div>`;
    }).join('') || '<div class="muted-note">No products in this pool.</div>';
    return `<div class="wh-pim-col"><div class="wh-pim-t">${title}<span>${capTxt}</span></div>${poolBar}${rows}</div>`;
  }).join('');
  const lbl = document.getElementById('wh-pim-week');
  if (lbl) lbl.textContent = `week ${w + 1} · w/c ${weekDate(w + 1)}`;
}
// Headline tiles, one per capacity pool, in the same panel style as "Spaces by pallet type":
// the pool's peak use with a bar to 100%, and its spaces against capacity in that week.
// (Copied in static/wh_share.html — keep the two alike.)
function whKpiHtml(s) {
  const tile = (pool, title, spaces, cap, wk) => {
    const pk = Math.max(0, ...spaces), w = cap > 0 ? wk : spaces.indexOf(pk) + 1;
    const at = spaces[w - 1] || 0, pct = cap > 0 ? at / cap * 100 : null, over = pct > 100;
    return `<div class="wh-kpi k-${pool}">
      <div class="wk-t">${title}<span>peak W${w} · w/c ${weekDate(w)}</span></div>
      <div class="wk-v"><b class="${over ? 'over' : ''}">${cap > 0 ? Math.round(pct) + '%' : fmtU(at) || '0'}</b>
        <span>${cap > 0 ? `${fmtU(at)} of ${fmtU(cap)} spaces` : 'spaces · capacity not set'}</span></div>
      ${cap > 0 ? `<div class="wpr-pool"><i class="p-${pool}${over ? ' over' : ''}" style="width:${Math.min(100, pct).toFixed(1)}%"></i></div>` : '<div class="wpr-pool"></div>'}
    </div>`;
  };
  return tile('pal', 'Pallets &amp; racking', s.pallet.map((p, w) => p + s.racking[w]), s.rackTotal, s.peakRackWk)
       + tile('large', 'Large pallets', s.largePallet, s.largeTotal, s.peakLargeWk)
       + tile('still', 'Stillages', s.stillage, s.stillTotal, s.peakStillWk);
}
function renderWarehouse() {
  const cap = SETTINGS.capacities || {};
  const g = AGG.g;
  const combo = g.pallet.map((p, w) => p + g.racking[w] + g.stillage[w] + g.largePallet[w]);
  const peakW = combo.indexOf(Math.max(...combo)) + 1;
  const defW = (WH_WEEK >= 1 && WH_WEEK <= WEEKS) ? WH_WEEK : (highlightWeek() || peakW);
  WH_WEEK = defW;
  const weekOpts = Array.from({ length: WEEKS }, (_, i) =>
    `<option value="${i + 1}"${i + 1 === defW ? ' selected' : ''}>Week ${i + 1} · w/c ${weekDate(i + 1)}</option>`).join('');
  const legend = `<div class="sum-legend">
    <span class="lg-line">Pallets &amp; racking (% of capacity)</span>
    <span class="lg-large">Large pallets (% of capacity)${(+cap.large_pallet || 0) > 0 ? '' : ' — set the capacity in Settings to plot'}</span>
    <span class="lg-stock">Stillages (% of capacity)</span>
    <span class="lg-cap">100% capacity</span>
    ${highlightWeek() ? '<span class="lg-cur">Current week</span>' : ''}
    <span class="lg-hint">Hover to follow · click to hold a week</span></div>`;
  const main = document.getElementById('main');
  main.innerHTML = `
    <div class="wh-kpis" id="wh-cards"></div>
    <div class="sum-grand">
      <div class="sum-sec-title" id="wh-chart-title">Warehouse space utilisation — ${YEAR}</div>
      <div id="wh-banner"></div>
      <div id="wh-chart"></div>
      ${legend}
    </div>
    <div class="wh-pim-wrap">
      <div class="wh-pim-head"><h2 class="sect" style="margin:0">Spaces by pallet type</h2>
        <span class="wh-follow" id="wh-pim-week"></span></div>
      <div id="wh-pim" class="wh-pim"></div>
    </div>
    <div class="wh-head">
      <h2 class="sect" style="margin:0">Most space-demanding products</h2>
      <span class="wh-follow" id="wh-follow"></span>
      <label class="wh-npd" title="Show only products tagged NPD for ${YEAR}"><input type="checkbox" id="wh-npd"${WH_NPD ? ' checked' : ''}> <b>NPD</b> only</label>
      <label class="wh-wk">Week <select id="wh-week">${weekOpts}</select></label>
      <button type="button" id="wh-export-cartons" class="wh-export" title="Export every product's carton sizes, storage type and maximum load quantity to Excel">Export carton data</button>
      <button type="button" id="wh-share" class="wh-export" title="Save this page as a single HTML file to share — every year's graph, the week-by-week leaderboards and a PIM import, no Tradeplan needed to open it">Share page</button>
    </div>
    <div id="wh-lists" class="wh-lists">
      ${whColShell('pal', 'Pallets, large pallets &amp; racking', 'search code / product / supplier…')}
      ${whColShell('still', 'Stillages', 'search code / product / supplier…')}
    </div>
    <div style="height:30px"></div>`;

  const sel = document.getElementById('wh-week');
  // ---- the chart / cards / weekly table, for the current selection ----
  const drawView = () => {
    const ids = whSelectedIds();
    const s = whSeries(ids);
    document.getElementById('wh-chart').innerHTML = capacityChart(
      { rackUse: s.rackUse, stillUse: s.stillUse, pallet: s.pallet, racking: s.racking, stillage: s.stillage,
        largePallet: s.largePallet, largeUse: s.largeUse, largeTotal: s.largeTotal },
      { h: 150, pin: WH_PIN });
    document.getElementById('wh-cards').innerHTML = whKpiHtml(s);
    const terms = ['pal', 'still'].filter(k => whQuery(k)).map(k => `“${esc(WH_FIND[k].trim())}”`);
    if (WH_NPD) terms.unshift(`<b>NPD ${YEAR}</b>`);
    const npdNote = (WH_NPD && s.products === 0)
      ? ` <span class="wh-selnote">No products are tagged NPD in ${YEAR} — the tag only shows in the plan year a product was entered for.</span>` : '';
    document.getElementById('wh-banner').innerHTML = ids
      ? `<div class="wh-sel">Showing <b>${s.products}</b> product${s.products === 1 ? '' : 's'} matching ${terms.join(' + ')}${npdNote}`
        + ` — still measured against full warehouse capacity. <button type="button" id="wh-sel-clear">show everything</button></div>`
      : '';
    document.getElementById('wh-chart-title').textContent =
      `Warehouse space utilisation — ${YEAR}${ids ? ' · selection' : ''}`;
    WH_LAST = s;
    const clr = document.getElementById('wh-sel-clear');
    if (clr) clr.addEventListener('click', () => {
      WH_FIND.pal = ''; WH_FIND.still = ''; WH_NPD = false;
      document.getElementById('wh-find-pal').value = '';
      document.getElementById('wh-find-still').value = '';
      document.getElementById('wh-npd').checked = false;
      drawView(); drawRows();
    });
  };
  // ---- the two leaderboards + the pallet-type breakdown, for WH_WEEK ----
  const drawRows = () => {
    whDrawPim(WH_LAST, WH_WEEK);
    for (const [side, cls] of [['pal', 'wh-bar-pal'], ['still', 'wh-bar-still']]) {
      const arr = whRank(WH_WEEK, side);
      document.getElementById(`wh-rows-${side}`).innerHTML = whRowsHtml(arr, cls, !!whQuery(side));
      const tot = arr.reduce((a, b) => a + b.spaces, 0);
      document.getElementById(`wh-tot-${side}`).innerHTML =
        `${fmtU(tot)} spaces · ${arr.length} product${arr.length === 1 ? '' : 's'}`;
    }
    document.getElementById('wh-follow').innerHTML = WH_PIN
      ? `<span class="wh-pinned">📌 week ${WH_PIN} held — click it again on the graph to release</span>`
      : 'follows the graph as you hover · click a week to hold it';
  };
  const setWeek = w => { if (w === WH_WEEK) return; WH_WEEK = w; sel.value = String(w); drawRows(); };

  sel.addEventListener('change', () => {
    WH_WEEK = +sel.value;
    if (WH_PIN) { WH_PIN = WH_WEEK; drawView(); }   // keep the hold on the week now chosen
    drawRows();
  });
  // Hovering the chart follows the week under the cursor; clicking holds it (click the
  // same week again to release). Listeners sit on the wrapper so redrawing the svg
  // (selection change / pin marker) never loses them.
  const chartBox = document.getElementById('wh-chart');
  const hitWeek = e => {
    const hit = e.target.closest('.sl-hit');
    if (!hit || hit.dataset.kind !== 'cap') return 0;
    const w = +hit.dataset.w;
    return (w >= 1 && w <= WEEKS) ? w : 0;
  };
  chartBox.addEventListener('mousemove', e => { const w = hitWeek(e); if (w && !WH_PIN) setWeek(w); });
  chartBox.addEventListener('click', e => {
    const w = hitWeek(e); if (!w) return;
    WH_PIN = (WH_PIN === w) ? 0 : w;                // same week again = release
    if (WH_PIN) setWeek(w);
    drawView(); drawRows();
  });
  for (const side of ['pal', 'still']) {
    document.getElementById(`wh-find-${side}`).addEventListener('input', e => {
      WH_FIND[side] = e.target.value;
      drawView(); drawRows();
    });
  }
  document.getElementById('wh-export-cartons').addEventListener('click', exportCartons);
  document.getElementById('wh-share').addEventListener('click', exportWarehouseShare);
  document.getElementById('wh-npd').addEventListener('change', e => {
    WH_NPD = e.target.checked;
    drawView(); drawRows();
  });
  main.querySelectorAll('.wh-find-x').forEach(b => b.addEventListener('click', () => {
    const side = b.dataset.side;
    WH_FIND[side] = '';
    document.getElementById(`wh-find-${side}`).value = '';
    drawView(); drawRows();
  }));
  drawView();
  drawRows();
}

/* ---- shareable Warehouse page: one self-contained HTML file (static/wh_share.html) ----
   Carries each year's weekly closing stock per product (what the graph is built from) plus
   the storage fields — so the copy redraws exactly like this page and can re-run the space
   maths after a PIM import (spaces = ceil(stock / units per space), pooled by pallet type). */
function whShareSkus(stockOf) {
  const out = [];
  for (const sku of M.skus) {
    const st = stockOf(sku) || [];
    let stock = st.map(v => Math.max(0, Math.round(v || 0)));
    // every live product is carried (the page's Excel export lists them all); one that never
    // holds stock takes no space, so its weekly array is left out (null) to keep the file small
    if (!stock.some(v => v > 0)) { if (isRemoved(sku)) continue; stock = null; }
    out.push({ code: sku.code, name: sku.name || '', supplier: sku.supplier || '', status: sku.status || '', pallet_type: sku.pallet_type || '',
      pim_pallet: sku.pim_pallet || '', fpq: +sku.fpq || 0, fpq_src: sku.fpq_src || '', npd: isNpd(sku),
      ti: +sku.ti || 0, hi: +sku.hi || 0, pack: +sku.pack_size || 0, cbm: +sku.cbm || 0, load_basis: sku.load_basis || '',
      cartons: (sku.cartons || []).map(c => ({ l: +c.l || 0, w: +c.w || 0, h: +c.h || 0, kg: +c.kg || 0 })), stock });
  }
  return out;
}
function whShareYearRec(skus) {
  return { week1_start: M.week1_start, weeks: WEEKS, capacities: Object.assign({}, SETTINGS.capacities || {}), skus };
}
// Another year, computed in a sandbox exactly as computeLyAgg does (globals restored after).
async function whShareOtherYear(year) {
  // committed orders only — the Warehouse page reads RES, which leaves proposed rebuys out
  return withYearLoaded(year, () => whShareYearRec(whShareSkus(sku => computeSku(sku).stock)));
}
// Load another plan year into the globals just long enough to run fn() (the same set-up
// loadYear does: settings defaults, live week, modelled forecasts, proposed rebuys), then
// put the open year back exactly as it was. Returns fn()'s result, or null on failure.
async function withYearLoaded(year, fn) {
  let data;
  try { data = await (await fetch('/api/data?year=' + encodeURIComponent(year))).json(); } catch { return null; }
  if (!data || data.error || !data.master) return null;
  await chainFromPriorYear(data, year, 1);
  const snap = { YEAR, M, ORDERS, SETTINGS, MODELED, CALIB, RES, RESC, AGG, PROPOSED, skuById, supByName };
  const profSnap = new Map(PROFILE_CACHE);
  try {
    YEAR = String(year);
    M = data.master;
    ORDERS = data.orders || {};
    SETTINGS = Object.assign({ multiplier: M.multiplier || 1, container_cbm: M.container_cbm || 68, capacities: M.capacities, cover_bands: defaultCoverBands() }, data.settings || {});
    if (!SETTINGS.capacities) SETTINGS.capacities = M.capacities;
    if (!SETTINGS.cover_bands || !SETTINGS.cover_bands.length) SETTINGS.cover_bands = defaultCoverBands();
    SETTINGS.seasonality = migrateSeasonality(Object.assign({ useWeather: true, weatherStrength: 0.5, lat: 52.77, lon: -1.21, locationName: 'Loughborough, UK', ownShapeWeight: 0.6, byYear: undefined }, SETTINGS.seasonality || {}));
    SETTINGS.rebuy = Object.assign({ mode: 'full', maxWait: 4, suppliers: null, coverTarget: REBUY_TARGET, coverBySeason: {}, peakBoost: 0, oneProductSuppliers: [], seasonalCutoff: 0.40, partialCbm: 28 }, SETTINGS.rebuy || {});
    const cwby = SETTINGS.current_week_by_year || {};
    const dateWk = highlightWeek();                       // the year holding today tracks the live week, as loadYear does
    SETTINGS.current_week = dateWk ? Math.min(dateWk, M.data_week || dateWk) : (cwby[YEAR] || M.data_week || isoWeek(new Date()));
    skuById = new Map(); supByName = new Map(); MODELED = new Map(); CALIB = null; PROPOSED = null; PROFILE_CACHE.clear();
    for (const sku of M.skus) { skuById.set(sku.id, sku); if (!ORDERS[sku.id]) ORDERS[sku.id] = zeros(); }
    for (const s of M.suppliers) supByName.set(s.name, s);
    restoreProposed(data.proposed || {});
    buildModeledForecasts();
    return fn();
  } catch (e) { console.error(e); return null; }
  finally {
    YEAR = snap.YEAR; M = snap.M; ORDERS = snap.ORDERS; SETTINGS = snap.SETTINGS; MODELED = snap.MODELED;
    CALIB = snap.CALIB; RES = snap.RES; RESC = snap.RESC; AGG = snap.AGG; PROPOSED = snap.PROPOSED; skuById = snap.skuById; supByName = snap.supByName;
    PROFILE_CACHE.clear(); for (const [k, v] of profSnap) PROFILE_CACHE.set(k, v);
  }
}
async function exportWarehouseShare() {
  const btn = document.getElementById('wh-share');
  const status = document.getElementById('save-status');
  if (btn) { btn.disabled = true; btn.textContent = 'Building…'; }
  try {
    const years = {};
    for (const y of YEARS) {
      if (status) status.textContent = `Share page: working out ${y}…`;
      const rec = y === YEAR ? whShareYearRec(whShareSkus(sku => (RES.get(sku.id) || {}).stock))
                             : await whShareOtherYear(y);
      if (rec) years[y] = rec;
    }
    const [tpl, css] = await Promise.all([
      fetch('wh_share.html?v=' + Date.now()).then(r => { if (!r.ok) throw new Error('template ' + r.status); return r.text(); }),
      fetch('style.css?v=' + Date.now()).then(r => r.text())]);
    const now = new Date();
    const data = { built: now.toISOString(), year: YEAR, basis: budgetActive() ? 'budget' : 'plan',
                   theme: currentTheme(), pools: { STD_WHITE: 'Pallet', STD_CHEP: 'Pallet', EUR_WHITE: 'Pallet',
                     SM_STILLAGE: 'Stillage', LG_STILLAGE: 'Stillage', CAGE: 'Stillage', OVERSIZE: 'Large Pallet' },
                   // space sizes for the share page's "Recalculate storage from cartons"
                   settings: { pallet_dims: palletDims(), large_pallet_dims: largePalletDims(), stillage_dims: stillageDims() },
                   years, pim: null };
    const json = JSON.stringify(data).replace(/</g, '\\u003c');
    const html = tpl.replace('/*__TRADEPLAN_CSS__*/', () => css.replace(/<\/style/gi, '<\\/style'))
                    .replace('"__WH_DATA__"', () => json);
    const blob = new Blob([html], { type: 'text/html' });
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    const stamp = `${String(now.getDate()).padStart(2, '0')}-${String(now.getMonth() + 1).padStart(2, '0')}-${String(now.getFullYear()).slice(2)}`;
    a.href = url; a.download = `Warehouse Capacity ${stamp}.html`;
    document.body.appendChild(a); a.click(); a.remove();
    setTimeout(() => URL.revokeObjectURL(url), 4000);
    if (status) status.textContent = `Share page saved (${Object.keys(years).join(', ')})`;
  } catch (e) {
    if (status) status.textContent = 'Share page failed!';
    alert('Could not build the share page: ' + e.message);
  } finally {
    if (btn) { btn.disabled = false; btn.textContent = 'Share page'; }
  }
}

/* ---------------- seasonality apply / weather ---------------- */
async function loadWeather() {
  const se = SEASON();
  try {
    const wk1 = (M && M.week1_start) ? `&week1=${encodeURIComponent(M.week1_start)}` : '';
    const r = await fetch(`/api/weather?lat=${se.lat || 52.77}&lon=${se.lon || -1.21}${wk1}`);
    WEATHER = await r.json();
  } catch (e) { WEATHER = { ok: false, error: e.message }; }
  return WEATHER;
}
// The live weather's week numbers, but only when they were filed against THIS year's
// week 1 — so switching year never applies another year's weeks (refetched on load).
function weatherWeeks() {
  if (!WEATHER || !WEATHER.ok || !WEATHER.weeks) return null;
  if (WEATHER.week1 && M && M.week1_start && WEATHER.week1 !== M.week1_start) return null;
  return WEATHER.weeks;
}
function weatherSummary() {
  if (!seasonActiveFor(YEAR) || !SEASON().useWeather) return '';
  if (!WEATHER) return 'weather: loading…';
  if (!WEATHER.ok) return 'weather: unavailable (using seasonal curve only)';
  const wks = Object.keys(WEATHER.weeks || {}).map(Number).sort((a, b) => a - b);
  if (!wks.length) return 'weather: no forecast weeks in range';
  return `weather: W${wks[0]}–W${wks[wks.length - 1]} live (${WEATHER.lat?.toFixed?.(2)}, ${WEATHER.lon?.toFixed?.(2)})`;
}
// Never touches the proposed-rebuy layer: changing the forecast makes the existing
// suggestions stale (flagged in the Plan toolbar), but only a "Run rebuy" click may
// rebuild them — otherwise applying a forecast setting would silently undo every
// supplier the user had already reviewed and cleared.
async function applySeasonality(opts = {}) {
  const se = SEASON();
  const status = document.getElementById('season-status');
  if (seasonActiveFor(YEAR) && se.useWeather) {
    if (status) status.textContent = 'Fetching live weather…';
    await loadWeather();
  }
  buildModeledForecasts();
  computeAll();
  renderSidebar(); setView(currentView);
  if (status) status.textContent = seasonActiveFor(YEAR) ? weatherSummary() : 'Model off — showing original figures.';
}

/* ---------------- settings tabs + seasonal-curve diagnostic ---------------- */
// Defaults mirror supplier_form.FORM_DEFAULTS (server-side). Percentages are stored
// as fractions of order value (0.01 = 1%); the Settings inputs show them as whole %.
const SUPPLIER_FORM_DEFAULTS = { sailing_days: 50, grace_days: 7, inland_days: 7, marketing_pct: 0.01, deposit_pct: 0.15 };
function formCfg() { return Object.assign({}, SUPPLIER_FORM_DEFAULTS, SETTINGS.supplier_form || {}); }
let settingsTab = 'forecast';
// Open a toolbar dropdown toward the side with room: right-aligned menus flip to
// left-aligned (and vice versa) when they would cross the edge of the page area.
function placeDD(dd) {
  const pop = dd.querySelector('.dd-pop'), area = document.getElementById('main');
  if (!pop || !area) return;
  dd.classList.remove('dd-flip');
  const a = area.getBoundingClientRect(), b = pop.getBoundingClientRect();
  if (b.left < a.left + 6 || b.right > a.right - 6) dd.classList.add('dd-flip');
}
function setSettingsTab(name) {
  settingsTab = name;
  document.querySelectorAll('.stab').forEach(b => b.classList.toggle('active', b.dataset.tab === name));
  document.querySelectorAll('.stab-panel').forEach(p => p.classList.toggle('hidden', p.dataset.panel !== name));
}

function diagCurveSvg(prof) {
  const w = 150, h = 38, n = prof.length, max = Math.max(...prof, 1.0001);
  const y = v => (h - 2 - (v / max) * (h - 6));
  const pts = prof.map((v, i) => `${(i / (n - 1) * w).toFixed(1)},${y(v).toFixed(1)}`);
  const area = `0,${h} ` + pts.join(' ') + ` ${w},${h}`;
  const pk = peakWeek(prof), pkx = ((pk - 1) / (n - 1) * w).toFixed(1);
  return `<svg viewBox="0 0 ${w} ${h}" preserveAspectRatio="none" class="diag-curve">
    <line class="diag-mean" x1="0" y1="${y(1).toFixed(1)}" x2="${w}" y2="${y(1).toFixed(1)}"/>
    <polygon class="diag-line" points="${area}"/>
    <line class="diag-peak" x1="${pkx}" y1="2" x2="${pkx}" y2="${h - 2}"/>
  </svg>`;
}
function renderSeasonDiag() {
  const el = document.getElementById('season-diag');
  if (!el) return;
  calibrateSeasonalShapes(SETTINGS.current_week);
  const stat = {};   // key -> { n, lyVol }
  for (const s of M.skus) {
    for (const [g, k] of [['s', s.season], ['c', s.category]]) {
      const id = g + '|' + k; (stat[id] = stat[id] || { n: 0, vol: 0 });
      stat[id].n++; stat[id].vol += (s.ly || []).reduce((a, b) => a + b, 0);
    }
  }
  const card = (label, kind, prof, key) => {
    const st = stat[key] || { n: 0, vol: 0 };
    return `<div class="diag-card"><div class="dc-top"><span class="dc-name" title="${esc(label)}">${esc(label)}</span>
      <span class="dc-peak">peak W${peakWeek(prof)}</span></div>${diagCurveSvg(prof)}
      <div class="dc-sub">${kind} · ${st.n} SKUs · ${Math.round(st.vol).toLocaleString()} LY units</div></div>`;
  };
  let html = '<div class="diag-head">Calibrated weekly demand shape (mean = 1). Orange line = peak week; dashed = average.</div>';
  html += '<div class="diag-head">By season group</div>';
  for (const [k, p] of CALIB.bySeason) html += card(k, 'season', p, 's|' + k);
  html += '<div class="diag-head">By category (top by volume)</div>';
  const cats = [...CALIB.byCat.entries()]
    .map(([k, p]) => ({ k, p, vol: (stat['c|' + k] || { vol: 0 }).vol }))
    .sort((a, b) => b.vol - a.vol).slice(0, 12);
  for (const c of cats) html += card(c.k, 'category', c.p, 'c|' + c.k);
  el.innerHTML = html;
}

function explainSku(id) {
  const sku = skuById.get(id);
  if (!sku) return;
  ensureCalib();
  const d = computeSkuModel(sku);
  const cur = SETTINGS.current_week;
  const futOrig = sku.base_forecast.slice(cur - 1).reduce((a, b) => a + b, 0);
  const futMod = d.modeled.slice(cur - 1).reduce((a, b) => a + b, 0);
  const pct = futOrig > 0 ? (futMod / futOrig - 1) * 100 : 0;
  const sig = (val, weight, label) => `<div class="xp-sig"><div class="v">${val == null ? 'n/a' : fmt1(val)}</div>
    <div class="l">${label}${val == null ? '' : ` · weight ${weight.toFixed(1)}`}</div></div>`;
  // weather note
  let weatherNote = '';
  if (d.seasonal && SEASON().useWeather && weatherWeeks()) {
    const dir = /summer/i.test(sku.season) ? 1 : -1, sens = (SEASON().weatherStrength ?? 0.5) * 0.06;
    const ww = weatherWeeks();
    const parts = Object.keys(ww).map(Number).filter(wk => wk >= 1 && wk <= WEEKS).sort((a, b) => a - b).map(wk => {
      const an = ww[wk].anomaly, f = dir * clamp(an, -8, 8) * sens;
      return `W${wk} ${an >= 0 ? '+' : ''}${an}°C → ${f >= 0 ? '+' : ''}${(f * 100).toFixed(0)}%`;
    });
    weatherNote = `<div class="xp-note"><b>Weather</b> (${esc(SEASON().locationName || '')}): ${parts.join(' · ')} applied to these near weeks.</div>`;
  }
  const offNote = seasonActiveFor(YEAR) ? '' :
    `<div class="xp-off">The seasonality model is <b>off for ${YEAR}</b>, so the plan shows the original forecast. Figures below are what enabling it (at ${Math.round(seasonStrengthFor(YEAR) * 100)}% strength) would produce.</div>`;
  document.getElementById('explain-content').innerHTML = `
    <h3><span class="code">${esc(sku.code)}</span> ${esc(sku.name || '')}</h3>
    <div class="xp-meta">${statusBadge(sku.status)}<span class="badge" style="background:#eef;color:#446">${esc(sku.season)}</span>
      <span class="badge" style="background:#efe;color:#464">${esc(sku.category || '')}</span></div>
    ${offNote}
    <div class="xp-section">Baseline weekly demand — blended from</div>
    <div class="xp-signals">
      ${sig(d.rateTy, d.wTy, 'This-year actual run-rate (in-stock weeks)')}
      ${sig(d.rateLy, d.wLy, `Last-year rate${d.suspectCount ? ` (excl. ${d.suspectCount} stock-out wk)` : ''}`)}
      ${sig(d.rateOrig, d.wOrig, 'Original planner forecast')}
      <div class="xp-sig blend"><div class="v">${fmt1(d.D)}</div><div class="l">Blended baseline (units/wk)</div></div>
    </div>
    <div class="xp-section">Applied seasonal shape — ${esc(sku.season)}, peak week ${peakWeek(d.prof)}</div>
    ${diagCurveSvg(d.prof).replace('diag-curve', 'xp-curve')}
    <div class="xp-section">Resulting future forecast (W${cur}–53)</div>
    <div class="xp-result">
      <div><div class="big">${Math.round(futOrig).toLocaleString()}</div><div class="l">original</div></div>
      <div style="color:var(--dim)">→</div>
      <div><div class="big" style="color:var(--accent)">${Math.round(futMod).toLocaleString()}</div><div class="l">modelled (${pct >= 0 ? '+' : ''}${pct.toFixed(0)}%)</div></div>
    </div>
    ${weatherNote}
    <div class="xp-note">Baseline = how many units/week this line sells once season is stripped out; the shape redistributes that across the year; strength blends model vs original. Past weeks are never changed.</div>`;
  document.getElementById('explain-dialog').showModal();
}

/* ---------------- settings ---------------- */
let coverDraft = [];   // working copy of cover bands while the dialog is open

function renderCoverBands() {
  const wrap = document.getElementById('cover-bands');
  wrap.innerHTML = coverDraft.map((b, i) => {
    const isLast = (b.max === null || b.max === undefined || b.max === '');
    return `<div class="band-row" data-i="${i}">
      <input type="color" class="band-col" value="${b.bg}">
      ${isLast
        ? '<span class="band-lbl">everything higher</span>'
        : `<span class="band-lbl">up to <input type="number" step="0.5" min="0" class="band-max" value="${b.max}"> weeks</span>
           <button type="button" class="band-del" title="Remove band">&times;</button>`}
    </div>`;
  }).join('');
  wrap.querySelectorAll('.band-max').forEach(inp => inp.addEventListener('input', e => {
    coverDraft[+e.target.closest('.band-row').dataset.i].max = e.target.value === '' ? 0 : parseFloat(e.target.value);
  }));
  wrap.querySelectorAll('.band-col').forEach(inp => inp.addEventListener('input', e => {
    coverDraft[+e.target.closest('.band-row').dataset.i].bg = e.target.value;
  }));
  wrap.querySelectorAll('.band-del').forEach(btn => btn.addEventListener('click', e => {
    coverDraft.splice(+e.target.closest('.band-row').dataset.i, 1);
    renderCoverBands();
  }));
}

// ---- upload freshness (Settings › Data): last-updated date + weekly staleness badge ----
function fmtUpDate(iso) {
  const p = String(iso).slice(0, 10).split('-').map(Number);
  const mon = ['Jan','Feb','Mar','Apr','May','Jun','Jul','Aug','Sep','Oct','Nov','Dec'][p[1] - 1] || '';
  return `${p[2]} ${mon} ${p[0]}`;
}
// Whole Mon–Sun calendar weeks between the upload date and today (0 = this week, 1 = last week…).
function uploadWeekDiff(iso) {
  const ep = ((M && M.week1_start) || '2025-12-29').split('-').map(Number);   // week1_start is a Monday
  const eMs = Date.UTC(ep[0], ep[1] - 1, ep[2]);
  const bucket = ms => Math.floor((ms - eMs) / (7 * 86400000));
  const u = String(iso).slice(0, 10).split('-').map(Number);
  const n = new Date();
  return bucket(Date.UTC(n.getFullYear(), n.getMonth(), n.getDate())) - bucket(Date.UTC(u[0], u[1] - 1, u[2]));
}
// ---- File Imports tab: freshness-coloured, drag-reorderable import tiles ----
const IMPORT_DEFS = [
  { id: 'websa',  label: 'WEBSA Open PO',  input: 'po-file',         when: () => (PO_WEBSA && PO_WEBSA.importedAt) || null },
  { id: 'qlik',   label: 'Qlik Container', input: 'containers-file', when: () => (PO_CONTAINERS && PO_CONTAINERS.importedAt) || null },
  { id: 'buying', label: 'Buying Report',  input: 'buying-file',     when: () => (SETTINGS && SETTINGS.buying_updated_at) || null },
  { id: 'wksales', label: 'Weekly Sales',  input: 'wksales-file',    when: () => (SETTINGS && SETTINGS.wksales_updated_at) || null },
  { id: 'asp',    label: 'Sales / ASP',    input: 'asp-file',        when: () => (SETTINGS && SETTINGS.asp_updated_at) || null },
  { id: 'landed', label: 'Landed Costs',   input: 'landed-file',     when: () => (SETTINGS && SETTINGS.landed_updated_at) || null },
  { id: 'duty',   label: 'Duty Rates',     input: 'duty-file',       when: () => (SETTINGS && SETTINGS.duty_updated_at) || null },
  { id: 'chanidx', label: 'Sales by Account', input: 'chanidx-file', when: () => (SETTINGS && SETTINGS.sba_updated_at) || (CHANNEL_INDEX && CHANNEL_INDEX.importedAt) || null },
  { id: 'cartons', label: 'Carton Sizes',  input: 'cartons-file',   when: () => (SETTINGS && SETTINGS.cartons_updated_at) || null },
  { id: 'budget', label: 'Budget Units',   input: 'budget-file',     cadence: 'monthly', noAlert: true, when: () => (BUDGET && BUDGET.importedAt) || null },
  { id: 'pim',    label: 'PIM Product Data', input: 'pim-file',      cadence: 'monthly', noAlert: true, when: () => (SETTINGS && SETTINGS.pim_updated_at) || null },
  { id: 'images', label: 'Product Images', input: 'images-file',     cadence: 'monthly', noAlert: true, when: () => (IMG_INDEX && IMG_INDEX.importedAt) || null },
];
const IMPORT_DEF = Object.fromEntries(IMPORT_DEFS.map(d => [d.id, d]));
const DEFAULT_IMPORT_GROUPS = [
  { name: 'Weekly',  cadence: 'weekly',  items: ['websa', 'qlik', 'buying', 'wksales'] },
  { name: 'Monthly', cadence: 'monthly', items: ['asp', 'landed', 'duty', 'chanidx', 'cartons'] },
];
// Persisted groups (SETTINGS.import_groups), validated so every import appears exactly once.
function importGroups() {
  const saved = SETTINGS.import_groups;
  const groups = (Array.isArray(saved) && saved.length ? saved : DEFAULT_IMPORT_GROUPS)
    .map(g => ({ name: g.name, cadence: g.cadence === 'monthly' ? 'monthly' : 'weekly',
                 items: (g.items || []).filter(id => IMPORT_DEF[id]) }));
  const seen = new Set();
  for (const g of groups) g.items = g.items.filter(id => !seen.has(id) && seen.add(id));
  const missing = IMPORT_DEFS.map(d => d.id).filter(id => !seen.has(id));
  if (missing.length) {
    if (!groups.length) groups.push({ name: 'Weekly', cadence: 'weekly', items: [] });
    for (const id of missing) {                 // a new import joins the group of its own cadence
      const g = groups.find(x => x.cadence === (IMPORT_DEF[id].cadence || 'weekly')) || groups[0];
      g.items.push(id);
    }
  }
  return groups;
}
function saveImportGroups(groups) {
  SETTINGS.import_groups = groups.map(g => ({ name: g.name, cadence: g.cadence, items: g.items.slice() }));
  markDirty();
}
// Whole calendar months between an upload date and today (0 = this month, 1 = last month…).
function monthDiff(iso) {
  const u = String(iso).slice(0, 10).split('-').map(Number);
  const n = new Date();
  return (n.getFullYear() * 12 + n.getMonth()) - (u[0] * 12 + (u[1] - 1));
}
function importFreshness(iso, cadence) {
  if (!iso) return { cls: 'if-old', t: 'Never uploaded' };
  const d = cadence === 'monthly' ? monthDiff(iso) : uploadWeekDiff(iso);
  const unit = cadence === 'monthly' ? 'month' : 'week';
  if (d <= 0) return { cls: 'if-live', t: cadence === 'monthly' ? 'This month' : 'This week' };
  if (d === 1) return { cls: 'if-aged', t: 'Last ' + unit };
  return { cls: 'if-old', t: 'Outdated' };
}
let impDragId = null;
function renderUploadAges() {              // renders the File Imports tab tiles (name kept = existing call sites)
  const wrap = document.getElementById('imports-groups');
  if (!wrap) return;
  wrap.innerHTML = importGroups().map((g, gi) => {
    const tiles = g.items.map(id => {
      const def = IMPORT_DEF[id]; if (!def) return '';
      const iso = def.when(), f = importFreshness(iso, g.cadence);
      const when = iso ? 'Updated ' + fmtUpDate(iso) : 'Not uploaded yet';
      return `<button type="button" class="imp-tile ${f.cls}" draggable="true" data-imp="${id}" title="Click to upload · drag to reorder / move group">`
        + `<span class="imp-name">${esc(def.label)}</span>`
        + `<span class="imp-badge">${esc(f.t)}</span>`
        + `<span class="imp-when">${esc(when)}</span></button>`;
    }).join('');
    return `<div class="imp-group"><div class="imp-group-head">${esc(g.name)}<span class="imp-cadence">${esc(g.cadence)}</span></div>`
      + `<div class="imp-tiles" data-gi="${gi}">${tiles}<span class="imp-drop-end"></span></div></div>`;
  }).join('');
  wireImportDnd();
}
function wireImportDnd() {
  const wrap = document.getElementById('imports-groups'); if (!wrap) return;
  wrap.querySelectorAll('.imp-tile').forEach(t => {
    t.addEventListener('click', () => { if (impDragId) return; const d = IMPORT_DEF[t.dataset.imp]; const inp = d && document.getElementById(d.input); if (inp) inp.click(); });
    t.addEventListener('dragstart', e => { impDragId = t.dataset.imp; t.classList.add('imp-dragging'); e.dataTransfer.effectAllowed = 'move'; try { e.dataTransfer.setData('text/plain', t.dataset.imp); } catch (_) {} });
    t.addEventListener('dragend', () => { impDragId = null; wrap.querySelectorAll('.imp-over,.imp-dragging').forEach(x => x.classList.remove('imp-over', 'imp-dragging')); });
    t.addEventListener('dragover', e => { e.preventDefault(); t.classList.add('imp-over'); });
    t.addEventListener('dragleave', () => t.classList.remove('imp-over'));
    t.addEventListener('drop', e => { e.preventDefault(); e.stopPropagation(); dropImport(t.dataset.imp, +t.closest('.imp-tiles').dataset.gi); });
  });
  wrap.querySelectorAll('.imp-tiles').forEach(z => {
    z.addEventListener('dragover', e => e.preventDefault());
    z.addEventListener('drop', e => { e.preventDefault(); dropImport(null, +z.dataset.gi); });
  });
}
function dropImport(beforeId, targetGi) {
  if (!impDragId || beforeId === impDragId) return;
  const dragged = impDragId, groups = importGroups();
  for (const g of groups) g.items = g.items.filter(id => id !== dragged);
  const tg = groups[targetGi]; if (!tg) return;
  const idx = beforeId ? tg.items.indexOf(beforeId) : -1;
  if (idx >= 0) tg.items.splice(idx, 0, dragged); else tg.items.push(dragged);
  saveImportGroups(groups);
  renderUploadAges();
}
function openSettings() {
  renderChanMap();
  fetchChangelog().then(renderChangelog);
  const dlg = document.getElementById('settings-dialog');
  document.getElementById('po-status').textContent = poStatusText();
  renderUploadAges();
  document.getElementById('btn-po-undo').hidden = !PO_APPLY_UNDO;
  renderUnmatchedTable();
  document.getElementById('set-multiplier').value = SETTINGS.multiplier;
  document.getElementById('set-week').value = SETTINGS.current_week;
  document.getElementById('set-container').value = SETTINGS.container_cbm;
  { const lc = landedCalc();
    document.getElementById('lc-container-rate').value = lc.container_rate;
    document.getElementById('lc-fx').value = lc.fx;
    document.getElementById('lc-full-cbm').value = lc.full_container_cbm;
    document.getElementById('lc-inland-rate').value = lc.inland_rate;
    document.getElementById('lc-duty-pct').value = lc.duty_pct; }
  renderTagSettings();
  document.getElementById('iso-week-now').textContent = isoWeek(new Date());
  for (const k of Object.keys(SETTINGS.capacities)) {
    const el = document.getElementById('cap-' + k);
    if (el) el.value = SETTINGS.capacities[k];
  }
  { const P = palletDims(); ['l', 'w', 'h', 'maxKg'].forEach(k => { const el = document.getElementById('pd-' + k); if (el) el.value = P[k]; }); }
  { const S = stillageDims(); ['l', 'w', 'h', 'maxKg'].forEach(k => { const el = document.getElementById('sd-' + k); if (el) el.value = S[k]; }); }
  { const L = largePalletDims(); ['l', 'w', 'h', 'maxKg'].forEach(k => { const el = document.getElementById('lp-' + k); if (el) el.value = L[k]; }); }
  { const el = document.getElementById('cap-large_pallet'); if (el) el.value = +SETTINGS.capacities.large_pallet || 0; }
  coverDraft = (SETTINGS.cover_bands || defaultCoverBands()).map(b => ({ max: b.max, bg: b.bg }));
  if (!coverDraft.length || coverDraft[coverDraft.length - 1].max !== null)
    coverDraft.push({ max: null, bg: '#c27ba0' });   // ensure a catch-all exists
  renderCoverBands();
  // shared (all-year) model settings
  const se = SEASON();
  document.getElementById('season-ownshape').value = Math.round((se.ownShapeWeight != null ? se.ownShapeWeight : 0.6) * 100);
  document.getElementById('season-ownshape-val').textContent = Math.round((se.ownShapeWeight != null ? se.ownShapeWeight : 0.6) * 100) + '%';
  document.getElementById('season-weather').checked = se.useWeather !== false;
  document.getElementById('season-weatherStrength').value = Math.round((se.weatherStrength ?? 0.5) * 100);
  document.getElementById('season-weatherStrength-val').textContent = Math.round((se.weatherStrength ?? 0.5) * 100) + '%';
  document.getElementById('season-locname').value = se.locationName || '';
  document.getElementById('season-lat').value = se.lat ?? 52.77;
  document.getElementById('season-lon').value = se.lon ?? -1.21;
  document.getElementById('season-status').textContent = seasonActiveFor(YEAR) ? weatherSummary() : '';
  // per-year forecast mode: build a working draft, default the loaded year selected
  FC_DRAFT = {};
  for (const y of YEARS) { const c = seasonCfg(y); FC_DRAFT[y] = c ? { mode: c.mode, strength: c.strength, growth: c.growth, target: c.target } : { mode: 'off' }; }
  fcSelectedYear = null;
  fcSelectYear(String(YEAR));
  renderRebuySettings();
  { const f = formCfg();
    document.getElementById('sf-sailing').value = f.sailing_days;
    document.getElementById('sf-grace').value = f.grace_days;
    document.getElementById('sf-inland').value = f.inland_days;
    document.getElementById('sf-marketing').value = +(f.marketing_pct * 100).toFixed(2);
    document.getElementById('sf-deposit').value = +(f.deposit_pct * 100).toFixed(2); }
  renderAspEditor();
  renderCbmEditor();
  const diag = document.getElementById('season-diag');
  diag.classList.add('hidden'); diag.innerHTML = '';
  setSettingsTab('forecast');
  dlg.showModal();
}
function updateTargetReadout() {
  const el = document.getElementById('target-readout'); if (!el) return;
  const tv = parseFloat(document.getElementById('target-value').value) || 0;
  if (fcSelectedYear !== String(YEAR)) {   // demand comparison only available for the loaded year
    el.textContent = tv > 0 ? `Target for ${fcSelectedYear}. Switch the app to ${fcSelectedYear} to see how it compares with that year's forecast.` : '';
    return;
  }
  const cur = forecastDemandTotal();
  let s = `Current modelled forecast demand (${YEAR}): ${fmtGBPk(cur)}.`;
  if (tv > 0 && cur > 0) { const d = tv / cur * 100 - 100; s += ` Target = ${(d >= 0 ? '+' : '') + d.toFixed(1)}% vs current.`; }
  el.textContent = s;
}
/* ---- per-year forecast-mode editor (Settings → Forecast) ---- */
let FC_DRAFT = {};            // { year -> { mode, strength, growth, target } } working copy while the dialog is open
let fcSelectedYear = null;    // which year's config the controls currently show
function fcRenderYearTabs() {
  const wrap = document.getElementById('fc-year-tabs'); if (!wrap) return;
  wrap.innerHTML = YEARS.slice().sort().map(y => {
    const mode = (FC_DRAFT[y] && FC_DRAFT[y].mode) || 'off';
    const tag = mode === 'off' ? 'Original' : mode === 'target' ? 'Target' : 'Seasonality';
    return `<button type="button" class="fc-yr-tab fc-${mode}${y === fcSelectedYear ? ' on' : ''}" data-year="${y}">`
      + `<span class="fc-yr-y">${y}</span><span class="fc-yr-mode">${tag}</span></button>`;
  }).join('');
}
function fcUpdateModeUI() {
  const mode = (document.querySelector('input[name="fc-mode"]:checked') || {}).value || 'off';
  document.getElementById('fc-seasonality-params').classList.toggle('hidden', mode !== 'seasonality');
  document.getElementById('fc-target-params').classList.toggle('hidden', mode !== 'target');
}
function fcWriteControls(cfg) {
  cfg = cfg || { mode: 'off' };
  const mode = cfg.mode || 'off';
  document.querySelectorAll('input[name="fc-mode"]').forEach(r => { r.checked = (r.value === mode); });
  const str = cfg.strength != null ? cfg.strength : 0.7;
  document.getElementById('season-strength').value = Math.round(str * 100);
  document.getElementById('season-strength-val').textContent = Math.round(str * 100) + '%';
  document.getElementById('season-growth').value = (cfg.growth != null && +cfg.growth !== 0) ? cfg.growth : '';
  // only ever put a value in the target box while in Target mode; a stray number left in
  // the (hidden) box outside Target mode is step/min-valid now but still confusing, and
  // historically blocked the form from submitting. Pre-fill the current demand as a
  // starting point when entering Target mode with nothing saved.
  const tv = +cfg.target || 0;
  document.getElementById('target-value').value = (mode === 'target')
    ? (tv || (fcSelectedYear === String(YEAR) ? Math.round(forecastDemandTotal()) : '')) : '';
  fcUpdateModeUI();
  updateTargetReadout();
}
function fcReadControls() {
  const mode = (document.querySelector('input[name="fc-mode"]:checked') || {}).value || 'off';
  const strength = (parseFloat(document.getElementById('season-strength').value) || 0) / 100;
  const growth = parseFloat(document.getElementById('season-growth').value);
  const target = parseFloat(document.getElementById('target-value').value) || 0;
  const cfg = { mode };
  if (mode === 'seasonality') { cfg.strength = strength; cfg.growth = isFinite(growth) ? growth : 0; }
  if (mode === 'target') { cfg.target = target; cfg.strength = strength; }
  return cfg;
}
function fcSelectYear(year) {
  if (fcSelectedYear) FC_DRAFT[fcSelectedYear] = fcReadControls();   // stash the year we're leaving
  fcSelectedYear = String(year);
  fcRenderYearTabs();
  fcWriteControls(FC_DRAFT[fcSelectedYear]);
}
function seasonsList() {                 // distinct product seasons, friendly order
  const order = ['Summer', 'Winter', 'Continuity', 'No Defined Season'];
  const set = new Set(M.skus.map(s => s.season).filter(Boolean));
  return [...set].sort((a, b) => { const ia = order.indexOf(a), ib = order.indexOf(b); return (ia < 0 ? 99 : ia) - (ib < 0 ? 99 : ib) || a.localeCompare(b); });
}
function renderRebuySettings() {
  const rb = SETTINGS.rebuy || {};
  const def = rb.coverTarget != null ? rb.coverTarget : REBUY_TARGET;
  document.getElementById('rb-cover').value = def;
  document.getElementById('rb-peakboost').value = rb.peakBoost || 0;
  document.getElementById('rb-seasoncutoff').value = Math.round((rb.seasonalCutoff != null ? rb.seasonalCutoff : 0.40) * 100);
  document.getElementById('rb-maxwait').value = rb.maxWait != null ? rb.maxWait : 4;
  document.getElementById('rb-partialcbm').value = rb.partialCbm != null ? rb.partialCbm : 28;
  document.querySelectorAll('.rb-cc').forEach(el => el.textContent = SETTINGS.container_cbm || 68);
  const cs = rb.coverBySeason || {};
  document.getElementById('rb-season-cover').innerHTML = seasonsList().map(s =>
    `<label class="rb-season-row"><span>${esc(s)}</span><input type="number" step="0.5" min="0" class="rb-cov" data-season="${esc(s)}" value="${cs[s] != null ? cs[s] : ''}" placeholder="${def}"></label>`).join('');
  const sel = new Set(rb.oneProductSuppliers || []);
  const list = document.getElementById('rb-op-list');
  list.innerHTML = M.suppliers.map(s =>
    `<label class="ex-item"><input type="checkbox" value="${esc(s.name)}"${sel.has(s.name) ? ' checked' : ''}><span>${esc(titleCase(s.name))}</span></label>`).join('');
  document.getElementById('rb-op-search').oninput = e => {
    const q = e.target.value.toLowerCase();
    list.querySelectorAll('.ex-item').forEach(it => { it.style.display = it.textContent.toLowerCase().includes(q) ? '' : 'none'; });
  };
}
function applySettings() {
  SETTINGS.multiplier = parseFloat(document.getElementById('set-multiplier').value) || 1;
  SETTINGS.current_week = Math.min(53, Math.max(1, parseInt(document.getElementById('set-week').value) || 1));
  SETTINGS.current_week_by_year = Object.assign({}, SETTINGS.current_week_by_year, { [YEAR]: SETTINGS.current_week });
  SETTINGS.container_cbm = parseFloat(document.getElementById('set-container').value) || 68;
  { const d = LC_DEFAULTS, num = (id, def) => { const v = parseFloat(document.getElementById(id).value); return isFinite(v) && v >= 0 ? v : def; };
    SETTINGS.landed_calc = {
      container_rate: num('lc-container-rate', d.container_rate),
      fx: (parseFloat(document.getElementById('lc-fx').value) > 0 ? parseFloat(document.getElementById('lc-fx').value) : d.fx),
      full_container_cbm: (parseFloat(document.getElementById('lc-full-cbm').value) > 0 ? parseFloat(document.getElementById('lc-full-cbm').value) : d.full_container_cbm),
      inland_rate: num('lc-inland-rate', d.inland_rate),
      duty_pct: num('lc-duty-pct', d.duty_pct),
    }; }
  for (const k of Object.keys(SETTINGS.capacities)) {
    const el = document.getElementById('cap-' + k);
    if (el) SETTINGS.capacities[k] = parseFloat(el.value) || 0;
  }
  { const pd = SETTINGS.pallet_dims || {}; ['l', 'w', 'h', 'maxKg'].forEach(k => { const el = document.getElementById('pd-' + k); if (el) pd[k] = parseFloat(el.value) || PALLET_DEFAULT[k]; }); SETTINGS.pallet_dims = pd; }
  { const sd = SETTINGS.stillage_dims || {}; ['l', 'w', 'h', 'maxKg'].forEach(k => { const el = document.getElementById('sd-' + k); if (el) sd[k] = parseFloat(el.value) || STILLAGE_DEFAULT[k]; }); SETTINGS.stillage_dims = sd; }
  { const ld = SETTINGS.large_pallet_dims || {}; ['l', 'w', 'h', 'maxKg'].forEach(k => { const el = document.getElementById('lp-' + k); if (el) ld[k] = parseFloat(el.value) || LARGE_PALLET_DEFAULT[k]; }); SETTINGS.large_pallet_dims = ld; }
  { const el = document.getElementById('cap-large_pallet'); if (el) SETTINGS.capacities.large_pallet = parseFloat(el.value) || 0; }
  // normalise cover bands: finite thresholds sorted ascending, single catch-all last
  const cat = coverDraft.find(b => b.max === null || b.max === undefined || b.max === '');
  const finite = coverDraft.filter(b => !(b.max === null || b.max === undefined || b.max === ''))
    .map(b => ({ max: Number(b.max), bg: b.bg })).sort((a, b) => a.max - b.max);
  SETTINGS.cover_bands = [...finite, { max: null, bg: cat ? cat.bg : '#c27ba0' }];
  // forecast mode is PER-YEAR: commit the working draft (after capturing the year on screen)
  FC_DRAFT[fcSelectedYear] = fcReadControls();
  const byYear = {};
  for (const y of Object.keys(FC_DRAFT)) {
    const c = FC_DRAFT[y];
    if (!c || c.mode === 'off') continue;
    if (c.mode === 'target' && !(+c.target > 0)) continue;   // target with no value = original
    const o = { mode: c.mode };
    if (c.strength != null) o.strength = c.strength;
    if (c.mode === 'seasonality') o.growth = +c.growth || 0;
    if (c.mode === 'target') o.target = +c.target || 0;
    byYear[y] = o;
  }
  SETTINGS.seasonality = {
    ownShapeWeight: Math.min(1, Math.max(0, (parseFloat(document.getElementById('season-ownshape').value) || 0) / 100)),
    useWeather: document.getElementById('season-weather').checked,
    weatherStrength: (parseFloat(document.getElementById('season-weatherStrength').value) || 0) / 100,
    locationName: document.getElementById('season-locname').value.trim(),
    lat: parseFloat(document.getElementById('season-lat').value) || 52.77,
    lon: parseFloat(document.getElementById('season-lon').value) || -1.21,
    byYear,
  };
  // rebuy algorithm parameters
  const coverBySeason = {};
  document.querySelectorAll('#rb-season-cover .rb-cov').forEach(inp => {
    const v = inp.value.trim();
    if (v !== '') coverBySeason[inp.dataset.season] = parseFloat(v);
  });
  const oneProductSuppliers = [...document.querySelectorAll('#rb-op-list input:checked')].map(i => i.value);
  SETTINGS.rebuy = Object.assign({}, SETTINGS.rebuy, {
    coverTarget: parseFloat(document.getElementById('rb-cover').value) || REBUY_TARGET,
    peakBoost: parseFloat(document.getElementById('rb-peakboost').value) || 0,
    seasonalCutoff: Math.min(1, Math.max(0, (parseFloat(document.getElementById('rb-seasoncutoff').value) || 0) / 100)),
    maxWait: Math.max(0, parseInt(document.getElementById('rb-maxwait').value) || 0),
    partialCbm: Math.max(1, parseFloat(document.getElementById('rb-partialcbm').value) || 28),
    coverBySeason, oneProductSuppliers,
  });
  // supplier order-planning form assumptions (global; used by the Excel export)
  { const d = SUPPLIER_FORM_DEFAULTS;
    const intv = (id, def) => { const v = parseInt(document.getElementById(id).value, 10); return isFinite(v) && v >= 0 ? v : def; };
    const pct = (id, def) => { const v = parseFloat(document.getElementById(id).value); return isFinite(v) && v >= 0 ? v / 100 : def; };
    SETTINGS.supplier_form = {
      sailing_days: intv('sf-sailing', d.sailing_days),
      grace_days: intv('sf-grace', d.grace_days),
      inland_days: intv('sf-inland', d.inland_days),
      marketing_pct: pct('sf-marketing', d.marketing_pct),
      deposit_pct: pct('sf-deposit', d.deposit_pct),
    }; }
  markDirty();
  // rebuilds the forecast model, recomputes and re-renders. Existing rebuy suggestions
  // are LEFT ALONE (just flagged stale) — only "Run rebuy" may rebuild them.
  if (PROPOSED && PROPOSED.size) REBUY_STALE = true;
  applySeasonality();
}
/* ---- recalculate every product's storage type + max load qty from its cartons ----
   Runs the carton fit (pallet → large pallet → stillage, smallest that takes it) for every
   product with carton sizes, in every plan year, against the dimensions on screen. Products
   too big for every space keep their hand-entered figure. One revertable change. */
async function recalcStorageFromCartons() {
  applySettings();                                   // use the dimensions as typed in the form
  const status = document.getElementById('save-status');
  status.textContent = 'Recalculating storage…';
  const plan = {}, tally = { withCartons: 0, oversize: 0, toLarge: 0, typeChanged: 0, qtyChanged: 0, manualReplaced: 0 };
  const byType = {};
  for (const y of YEARS) {
    let skus;
    if (String(y) === String(YEAR)) skus = M.skus;
    else {
      try { const d = await (await fetch('/api/data?year=' + encodeURIComponent(y))).json(); skus = (d.master && d.master.skus) || []; }
      catch { continue; }
    }
    const items = [];
    for (const sku of skus) {
      const cartons = cartonList(sku).filter(c => +c.l > 0 && +c.w > 0 && +c.h > 0);
      if (!cartons.length) continue;
      tally.withCartons++;
      if (sku.fpq_src === 'pim') { tally.pim = (tally.pim || 0) + 1; continue; }   // the PIM's Full Pallet Qty is the master

      const m = cartonMetrics(cartons, sku.pack_size || 1);
      if (m.oversize) { tally.oversize++; continue; }          // needs a hand-entered qty — leave it
      const type = cartonStorageType(m, sku), qty = cartonLoadQty(m, sku.load_basis !== 'volume');
      if (String(y) === String(YEAR)) byType[type] = (byType[type] || 0) + 1;
      const typeCh = type !== (sku.pallet_type || ''), qtyCh = Math.round(+sku.fpq || 0) !== qty;
      if (!typeCh && !qtyCh && sku.fpq_src === 'calc') continue;
      if (typeCh) tally.typeChanged++;
      if (typeCh && type === 'Large Pallet') tally.toLarge++;
      if (qtyCh) tally.qtyChanged++;
      if (sku.fpq_src === 'manual') tally.manualReplaced++;
      items.push({ code: sku.code, palletType: type, fpq: qty });
    }
    if (items.length) plan[y] = items;
  }
  const yrs = Object.keys(plan), total = yrs.reduce((a, y) => a + plan[y].length, 0);
  status.textContent = '';
  if (!total) { alert(`Every product with carton sizes already matches its calculated storage type and loading quantity (${tally.withCartons} checked).`); return; }
  const mix = Object.entries(byType).map(([t, n]) => `${n} ${t}`).join(', ');
  if (!confirm(`Recalculate storage from carton sizes?\n\n`
      + `${tally.withCartons} product-years have carton sizes. ${total} will change, across ${yrs.join(', ')}:\n`
      + `• ${tally.typeChanged} change storage type (${tally.toLarge} move to Large Pallet)\n`
      + `• ${tally.qtyChanged} change max load quantity\n`
      + (tally.manualReplaced ? `• ${tally.manualReplaced} replace a hand-entered quantity\n` : '')
      + (tally.oversize ? `• ${tally.oversize} are too big for every space and keep their hand-entered figure\n` : '')
      + (mix ? `\n${YEAR} with cartons after this: ${mix}.\n` : '')
      + `\nProducts without carton sizes are not touched. You can undo this from History.`)) return;
  status.textContent = 'Saving storage types…';
  try {
    const r = await fetch('/api/apply-storage', { method: 'POST', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify({ years: plan }) });
    const j = await r.json();
    if (!j.ok) { status.textContent = ''; alert('Recalculation failed: ' + (j.error || 'unknown')); return; }
    const mine = plan[String(YEAR)] || [];
    const byCode = new Map(mine.map(it => [it.code, it]));
    for (const s of M.skus) {
      const it = byCode.get(s.code); if (!it) continue;
      s.pallet_type = it.palletType; s.fpq = it.fpq; s.fpq_src = 'calc';
    }
    computeAll(); setView(currentView);
    status.textContent = `Storage recalculated — ${total} product-years updated`;
  } catch (e) { status.textContent = ''; alert('Recalculation error: ' + e.message); }
}
async function restoreImportedOrders() {
  if (!confirm(`Replace ALL ${YEAR} order quantities with the ones imported from the Excel file? Your edits will be lost.`)) return;
  const r = await fetch('/api/imported-orders?year=' + encodeURIComponent(YEAR));
  ORDERS = await r.json();
  IMPORTED = JSON.parse(JSON.stringify(ORDERS));
  document.getElementById('settings-dialog').close();
  computeAll(); renderSidebar(); setView(currentView); markDirty();
}

/* ---------------- update ASP from a "Product Sales by Account" sales file ---------- */
let ASP_PARSED = null;    // { basic:{code:asp}, top:{code:asp}, fileSkus, withSales, fname } awaiting a choice
let ASP_CHOICE = null;    // 'original' | 'basic' | 'top' — the comparison row the user picked
async function aspFileChosen(e) {
  const file = e.target.files[0];
  e.target.value = '';
  if (!file) return;
  const status = document.getElementById('asp-status');
  status.textContent = 'Reading ' + file.name + '…';
  try {
    const r = await fetch('/api/parse-asp', { method: 'POST', body: await file.arrayBuffer() });
    const j = await r.json();
    if (!j.ok) { status.textContent = ''; alert('Could not read the file: ' + (j.error || 'unknown')); return; }
    ASP_PARSED = { basic: j.basic || {}, top: j.top || {}, fileSkus: j.fileSkus, withSales: j.withSales, fname: file.name };
    ASP_CHOICE = null;
    status.textContent = '';
    openAspDialog();
  } catch (err) { status.textContent = ''; alert('Read error: ' + err.message); }
}

/* ---- PO / container uploads + diagnostics ---- */
function poStatusText() {
  const w = (PO_WEBSA && PO_WEBSA.pos) ? Object.keys(PO_WEBSA.pos).length : 0;
  const c = (PO_CONTAINERS && PO_CONTAINERS.dates) ? Object.keys(PO_CONTAINERS.dates).length : 0;
  if (!w && !c) return 'No PO data loaded yet — upload both files to label arrivals.';
  return `Loaded: WEBSA ${w} POs · containers ${c} POs.${w && c ? '' : ' Upload both files to match arrivals.'}`;
}
async function poFileChosen(e, kind) {
  const file = e.target.files[0];
  e.target.value = '';
  if (!file) return;
  const status = document.getElementById('po-status');
  status.textContent = 'Reading ' + file.name + '…';
  const ep = kind === 'po' ? '/api/parse-po' : '/api/parse-containers';
  try {
    const r = await fetch(ep + '?year=' + encodeURIComponent(YEAR), { method: 'POST', body: await file.arrayBuffer() });
    const j = await r.json();
    if (!j.ok) { status.textContent = ''; alert('Could not read the file: ' + (j.error || 'unknown')); return; }
    const data = await (await fetch('/api/data?year=' + encodeURIComponent(YEAR))).json();
    PO_WEBSA = data.poWebsa || null;
    PO_CONTAINERS = data.poContainers || null;
    status.textContent = kind === 'po'
      ? `WEBSA loaded: ${j.poCount} POs / ${j.rows} lines. ${poStatusText()}`
      : `Containers loaded: ${j.poCount} POs over ${j.rows} rows (${j.unparsed} non-PO, ${j.truncated} "etc"). ${poStatusText()}`;
    renderUploadAges();         // refresh the "last updated" / staleness badge
    if (currentView === 'plan') renderPlan();
  } catch (err) { status.textContent = ''; alert('Read error: ' + err.message); }
}
function openPoDiag() {
  const c = document.getElementById('po-diag-content');
  if (!poDataReady()) {
    c.innerHTML = '<p class="muted-note">Upload both the WEBSA Open PO export and the Qlik Container export first.</p>';
  } else {
    const d = poDiagnostics();
    const sec = (title, n, blurb, arr, fmt, ok) =>
      `<div class="po-diag-sec"><h3>${title} <span class="${arr.length ? 'pd-n' : 'pd-ok'}">${arr.length}</span></h3><small>${blurb}</small>`
      + (arr.length ? '<ul class="po-diag-list">' + arr.slice(0, 200).map(fmt).join('')
          + (arr.length > 200 ? `<li>…and ${arr.length - 200} more</li>` : '') + '</ul>'
        : `<p class="po-diag-ok">✓ ${ok}</p>`) + '</div>';
    c.innerHTML =
      sec('POs awaiting a container booking', d.notBooked.length,
        "Outstanding POs covering your products that aren't on a Qlik booking yet (shown on their PO due date).",
        d.notBooked, o => `<li><b>${esc(o.po)}</b> — ${esc(titleCase(o.supplier || ''))} · ${fmtU(o.qty)} units${o.week ? ` · due ~W${o.week}` : ''}</li>`, 'All covered POs have a booking.')
      + sec('Committed weeks with no PO match', d.notFoundWeeks.length,
        'Suppliers where the plan shows committed stock from the current week on, but no PO / container arrives that week.',
        d.notFoundWeeks, o => `<li><b>${esc(titleCase(o.supplier))}</b> — W${o.weeks.join(', W')}${o.hasPo ? '' : ' · no PO raised for this supplier'}</li>`, 'Every committed week maps to a PO.')
      + sec('Planned stock not yet raised', d.notRaised.length,
        "Products with committed orders from the current week on that aren't on any outstanding PO.",
        d.notRaised, o => `<li><b>${esc(o.code)}</b> — ${esc(titleCase(o.supplier))}</li>`, 'All planned stock is on a PO.')
      + sec('Unmatched container rows', d.unparsed.length,
        "Qlik 'Order' cells with no recognisable PO number (charter refs, samples, blanks).",
        d.unparsed, o => `<li>${esc(o)}</li>`, 'Every container row carried a PO.')
      + sec('Possibly-incomplete consolidated containers', d.truncated.length,
        'Qlik \'Order\' cells ending in "etc" / "and more" / "+" — may reference more POs than listed.',
        d.truncated, o => `<li>${esc(o)}</li>`, 'No truncated PO lists.')
      + sec('WEBSA product codes not in the app', d.codesNotInApp.length,
        "Outstanding PO lines whose product code doesn't match an app SKU (new lines, barcodes, variants).",
        d.codesNotInApp, o => `<li>${esc(o)}</li>`, 'Every PO line matched an app SKU.');
  }
  document.getElementById('po-diag-dialog').showModal();
}

// Full details for a single PO (clicked from the PO row): supplier, arrival/booking,
// container leg(s), and every order line with ordered/delivered/outstanding.
function openPoDetail(po) {
  const c = document.getElementById('po-detail-content');
  const ttl = document.getElementById('po-detail-title');
  ttl.textContent = po;
  const info = PO_WEBSA && PO_WEBSA.pos && PO_WEBSA.pos[po];
  if (!info) { c.innerHTML = `<p class="muted-note">${esc(po)} isn't in the loaded WEBSA Open PO export.</p>`; document.getElementById('po-detail-dialog').showModal(); return; }
  const ctn = (PO_CONTAINERS && PO_CONTAINERS.dates && PO_CONTAINERS.dates[po]) || [];
  const arr = poArrivalWeeks(po)[0];
  const booked = !!ctn.length;
  const nameOf = code => { const s = M.skus.find(x => x.code === code); return s ? (s.name || '') : ''; };
  const appCodes = new Set(M.skus.map(s => s.code));
  // header: supplier + arrival summary
  const arrLine = arr
    ? (booked
        ? `Arriving <b>week ${arr.week}</b> (w/c ${weekDate(arr.week)}) · <span class="pd-badge pd-booked">booked</span> <span class="muted-note">${esc(arr.basis)}</span>`
        : `On <b>week ${arr.week}</b> (w/c ${weekDate(arr.week)}) by PO due date · <span class="pd-badge pd-unbooked">not booked</span>`)
    : '<span class="pd-badge pd-unbooked">no arrival date</span>';
  let h = `<div class="pd-head"><div><b>${esc(titleCase(info.supplier || ''))}</b></div><div>${arrLine}</div></div>`;
  // booking legs
  if (booked) {
    h += `<div class="po-diag-sec"><h3>Container booking${ctn.length > 1 ? 's' : ''} <span class="pd-n">${ctn.length}</span></h3>`
      + `<table class="flat pd-table"><thead><tr><th>Departure</th><th>ETA UK port</th><th>Delivery to CB</th><th>Status</th><th>Container</th><th>Shipment</th></tr></thead><tbody>`
      + ctn.map(r => `<tr><td>${fmtDate(r.etd)}</td><td>${fmtDate(r.etaPort)}</td><td>${fmtDate(r.deliveryCB)}</td><td>${esc(r.status || '–')}</td><td>${esc(r.container || '–')}</td><td>${esc(r.shipment || '–')}</td></tr>`).join('')
      + `</tbody></table></div>`;
  } else {
    h += `<p class="rt-short">No container booking in the Qlik export yet — shown on its PO due date (${fmtDate(info.lines.map(l => l.due).find(Boolean))}). It won't be moved by "Apply Qlik Container Dates" until a container is booked.</p>`;
  }
  // order lines
  const lines = info.lines.slice().sort((a, b) => b.outstanding - a.outstanding);
  const tot = lines.reduce((a, l) => ({ o: a.o + l.ordered, d: a.d + l.delivered, u: a.u + l.outstanding }), { o: 0, d: 0, u: 0 });
  h += `<div class="po-diag-sec"><h3>Order lines <span class="pd-n">${lines.length}</span></h3>`
    + `<table class="flat pd-table pd-lines"><thead><tr><th>Code</th><th>Description</th><th>Ordered</th><th>Delivered</th><th>Outstanding</th><th>Due</th></tr></thead><tbody>`
    + lines.map(l => `<tr${appCodes.has(l.code) ? '' : ' class="pd-notapp"'}><td class="pd-code">${esc(l.code)}${appCodes.has(l.code) ? '' : ' <span class="pum-flag">not in app</span>'}</td><td class="pd-name">${esc(nameOf(l.code))}</td><td>${fmtU(l.ordered)}</td><td>${fmtU(l.delivered)}</td><td><b>${fmtU(l.outstanding)}</b></td><td>${fmtDate(l.due)}</td></tr>`).join('')
    + `<tr class="tot"><td>Total</td><td></td><td>${fmtU(tot.o)}</td><td>${fmtU(tot.d)}</td><td>${fmtU(tot.u)}</td><td></td></tr>`
    + `</tbody></table></div>`;
  c.innerHTML = h;
  document.getElementById('po-detail-dialog').showModal();
}
function fmtDate(iso) {
  if (!iso) return '–';
  const [y, m, d] = iso.split('-').map(Number);
  return `${String(d).padStart(2, '0')}/${String(m).padStart(2, '0')}/${String(y).slice(2)}`;
}

/* ---- "No PO" review: settings table + guided cycle through unmatched weeks ---- */
// Renders the actionable table into #po-unmatched (called when Settings opens).
function renderUnmatchedTable() {
  const wrap = document.getElementById('po-unmatched');
  const cnt = document.getElementById('pum-count');
  const btn = document.getElementById('btn-pum-cycle');
  if (!wrap) return;
  if (!poDataReady()) { wrap.innerHTML = '<p class="muted-note">Upload the WEBSA + Qlik files above to populate this.</p>'; cnt.textContent = ''; if (btn) btn.disabled = true; return; }
  const list = poUnmatchedList();
  PO_UNMATCHED = list; poCycleIdx = -1;
  if (!list.length) { wrap.innerHTML = `<p class="po-diag-ok">✓ Every committed week from W${SETTINGS.current_week} on matches a PO.</p>`; cnt.textContent = ''; if (btn) btn.disabled = true; return; }
  if (btn) btn.disabled = false;
  const groups = [];
  for (const e of list) { let g = groups[groups.length - 1]; if (!g || g.supplier !== e.supplier) { g = { supplier: e.supplier, items: [] }; groups.push(g); } g.items.push(e); }
  let h = '<table class="flat pum-table"><thead><tr><th>Supplier</th><th>Weeks with no PO</th><th>Committed units</th></tr></thead><tbody>';
  for (const g of groups) {
    const chips = g.items.map(e => `<button type="button" class="pum-wk" data-sup="${esc(e.supplier)}" data-w="${e.week}" title="Go to ${esc(titleCase(e.supplier))} week ${e.week}">W${e.week} · ${fmtU(e.units)}</button>`).join(' ');
    h += `<tr><td>${esc(titleCase(g.supplier))}${g.items[0].hasPo ? '' : ' <span class="pum-flag">no PO raised</span>'}</td><td>${chips}</td><td>${fmtU(g.items.reduce((a, e) => a + e.units, 0))}</td></tr>`;
  }
  wrap.innerHTML = h + '</tbody></table>';
  cnt.textContent = `${list.length} week${list.length > 1 ? 's' : ''} across ${groups.length} supplier${groups.length > 1 ? 's' : ''}`;
  wrap.querySelectorAll('.pum-wk').forEach(b => b.addEventListener('click', () => {
    const i = PO_UNMATCHED.findIndex(e => e.supplier === b.dataset.sup && e.week === +b.dataset.w);
    if (i >= 0) startPoReview(i);
  }));
}
// Begin the guided review (close Settings, jump to the entry, show the floating bar).
function startPoReview(idx) {
  PO_UNMATCHED = (PO_UNMATCHED && PO_UNMATCHED.length) ? PO_UNMATCHED : poUnmatchedList();
  if (!PO_UNMATCHED.length) return;
  if (idx == null) {                       // start at the current supplier's first unmatched week
    idx = PO_UNMATCHED.findIndex(e => e.supplier === currentSupplier);
    if (idx < 0) idx = 0;
  }
  poReviewActive = true;
  const dlg = document.getElementById('settings-dialog'); if (dlg && dlg.open) dlg.close();
  gotoUnmatched(idx);
}
function poReviewStep(dir) {
  if (!PO_UNMATCHED || !PO_UNMATCHED.length) return;
  gotoUnmatched((poCycleIdx + dir + PO_UNMATCHED.length) % PO_UNMATCHED.length);
}
function endPoReview() {
  poReviewActive = false;
  const bar = document.getElementById('po-review-bar'); if (bar) bar.remove();
}
// Navigate to a given unmatched entry: select supplier, show Plan, scroll to + flash the week.
function gotoUnmatched(idx) {
  if (!PO_UNMATCHED || idx < 0 || idx >= PO_UNMATCHED.length) return;
  poCycleIdx = idx;
  const e = PO_UNMATCHED[idx];
  if (currentSupplier !== e.supplier) { currentSupplier = e.supplier; savePref('tp_supplier', currentSupplier); renderSidebar(); }
  setView('plan');
  renderPoReviewBar();
  flashWeek(e.week);   // grid DOM is ready synchronously after setView
}
// Scroll the grid so the week is centred and briefly flash its header + PO cell.
function flashWeek(w) {
  const wrap = document.querySelector('.gridwrap'); if (!wrap) return;
  const ths = document.querySelectorAll('.grid thead tr:first-child th');
  const th = ths[w];                       // ths[0] = the "Week" label, ths[w] = W{w}
  if (th) wrap.scrollLeft = Math.max(0, th.offsetLeft - wrap.clientWidth / 2);
  const poCell = document.querySelectorAll('.grid thead .po-row td.po-cell')[w - 1];
  [th, poCell].forEach(el => { if (el) { el.classList.remove('pum-flash'); void el.offsetWidth; el.classList.add('pum-flash'); } });
}
// The floating review toolbar on the Plan (persists across re-renders since it lives on body).
function renderPoReviewBar() {
  if (!poReviewActive) return;
  let bar = document.getElementById('po-review-bar');
  if (!bar) {
    bar = document.createElement('div');
    bar.id = 'po-review-bar';
    document.body.appendChild(bar);
    bar.addEventListener('click', ev => {
      const a = ev.target.dataset.act;
      if (a === 'prev') poReviewStep(-1);
      else if (a === 'next') poReviewStep(1);
      else if (a === 'done') endPoReview();
    });
  }
  const e = PO_UNMATCHED[poCycleIdx] || {};
  bar.innerHTML = `<span class="prv-ttl">⚠ No-PO review</span>`
    + `<span class="prv-pos">${poCycleIdx + 1}/${PO_UNMATCHED.length}</span>`
    + `<span class="prv-loc"><b>${esc(titleCase(e.supplier || ''))}</b> · week <b>${e.week}</b> · ${fmtU(e.units || 0)} committed units with no PO</span>`
    + `<button type="button" data-act="prev" title="Previous">← Prev</button>`
    + `<button type="button" data-act="next" title="Next">Next →</button>`
    + `<button type="button" data-act="done" class="prv-done" title="End review">✕ Done</button>`;
}

/* ---- Phase 2 apply: whole-sheet preview dialog (Settings) + per-supplier apply (Plan) + undo ---- */
// Settings dialog = whole sheet (all suppliers). Per-supplier re-timing lives on the Plan view.
function openRetimeDialog() {
  document.getElementById('settings-dialog').close();
  document.getElementById('po-apply-dialog').showModal();
  renderRetimePreview();
}
function renderRetimePreview() {
  const box = document.getElementById('po-apply-body');
  const applyBtn = document.getElementById('po-apply-go');
  const r = computeRetime('all');
  PO_RETIME = r;
  if (!poDataReady()) { box.innerHTML = '<p class="muted-note">Upload the WEBSA + Qlik files first.</p>'; applyBtn.disabled = true; return; }
  if (!r.skus) {
    box.innerHTML = `<p class="po-diag-ok">✓ Nothing to re-time — every product on an outstanding PO already sits on its PO arrival week.</p>`;
    applyBtn.disabled = true; return;
  }
  applyBtn.disabled = false;
  let rows = '';
  for (const m of r.moves.slice(0, 400)) {
    const parts = m.placeWeeks.map(p => `→ <b>W${p.week}</b> ${fmtU(p.qty)}`);
    (m.clearWeeks || []).forEach(c => parts.push(`<span class="rt-demote">cleared W${c.week} ${fmtU(c.units)}</span>`));
    rows += `<tr><td class="rt-code">${esc(m.code)}</td><td class="rt-sup">${esc(titleCase(m.supplier))}</td><td class="rt-po">${m.pos.map(esc).join(', ') || '—'}</td><td>${parts.join(', ') || '—'}</td></tr>`;
  }
  const clearedNote = r.clearedUnits
    ? `<b>${fmtU(r.clearedUnits)}</b> units cleared from non-PO weeks · ` : '';
  const injectNote = r.injectedUnits
    ? `<b>${fmtU(r.injectedUnits)}</b> units newly added · ` : '';
  box.innerHTML =
    `<div class="rt-summary"><b>${r.skus}</b> product(s) · <b>${fmtU(r.placedUnits)}</b> units placed on PO weeks · ${clearedNote}${injectNote}<b>${r.weeks.size}</b> week(s) affected · scope: <b>whole year (all suppliers)</b></div>`
    + `<p class="muted-note">Each product on an outstanding PO has its committed arrivals (current week on) set to <b>exactly its PO schedule</b> — the PO's outstanding units on its arrival week (booked container date, else PO due date), with <b>every other future week cleared</b> so superseded arrivals don't linger. Products with <b>no outstanding PO are left untouched</b>. Past/delivered weeks are left alone. Undo immediately after applying.</p>`
    + `<table class="flat rt-table"><thead><tr><th>Code</th><th>Supplier</th><th>PO</th><th>Change (set / cleared)</th></tr></thead><tbody>${rows}</tbody></table>`
    + (r.moves.length > 400 ? `<p class="muted-note">…and ${r.moves.length - 400} more.</p>` : '');
}
// Shared apply: snapshot affected committed rows for undo, then set them to the PO
// schedule + save + re-render. (Only the committed layer is touched now — proposed is
// left alone, so the snapshot only needs the committed vectors.)
function doApplyRetime(plan, label) {
  if (!plan || !plan.skus) return false;
  const oIds = Object.keys(plan.newOrders);
  const snapO = {}, snapP = {};
  for (const id of oIds) snapO[id] = (ORDERS[id] || EMPTY53).slice();
  const parts = [`${plan.skus} product(s)`, `${fmtU(plan.placedUnits)} on PO weeks`];
  if (plan.clearedUnits) parts.push(`${fmtU(plan.clearedUnits)} cleared`);
  if (plan.injectedUnits) parts.push(`${fmtU(plan.injectedUnits)} added`);
  const detail = parts.join(', ');
  PO_APPLY_UNDO = { snapO, snapP, label, detail };
  for (const id of oIds) ORDERS[id] = plan.newOrders[id].slice();
  computeAll(); markDirty();
  renderSidebar();
  if (currentView === 'plan') renderPlan(); else setView(currentView);
  document.getElementById('save-status').textContent = `Re-timed ${label} (${detail}) — Undo available`;
  showRetimeToast();
  return true;
}
function applyRetime() {                 // from the Settings whole-sheet dialog
  if (!PO_RETIME || !PO_RETIME.skus) return;
  document.getElementById('po-apply-dialog').close();
  doApplyRetime(PO_RETIME, 'whole year');
}
function applySupplierRetime() {         // from the Plan supplier-header button (current supplier only)
  const status = document.getElementById('save-status');
  if (!poDataReady()) { status.textContent = 'Upload PO + container files first (Settings → Data)'; return; }
  const plan = computeRetime('sup');
  if (!plan.skus) { status.textContent = `Nothing to re-time for ${titleCase(currentSupplier)} — every PO'd product already matches its PO weeks`; return; }
  doApplyRetime(plan, titleCase(currentSupplier));
}
function undoRetime() {
  if (!PO_APPLY_UNDO) return;
  if (!PROPOSED) PROPOSED = new Map();
  for (const id in PO_APPLY_UNDO.snapO) ORDERS[id] = PO_APPLY_UNDO.snapO[id].slice();
  for (const id in PO_APPLY_UNDO.snapP) PROPOSED.set(id, PO_APPLY_UNDO.snapP[id].slice());
  computeAll(); markDirty();
  PO_APPLY_UNDO = null;
  const t = document.getElementById('po-retime-toast'); if (t) t.remove();
  renderSidebar();
  if (currentView === 'plan') renderPlan(); else setView(currentView);
  document.getElementById('save-status').textContent = 'Re-time undone — committed + proposed restored';
}
// Small floating Undo affordance after applying (mirrors the review bar; lives on body).
function showRetimeToast() {
  let t = document.getElementById('po-retime-toast');
  if (!t) {
    t = document.createElement('div'); t.id = 'po-retime-toast'; document.body.appendChild(t);
    t.addEventListener('click', ev => {
      const act = ev.target.dataset.act;
      if (act === 'undo') undoRetime();
      else if (act === 'apply') commitRetime();
      else if (act === 'dismiss') t.remove();
    });
  }
  t.innerHTML = `<span class="rt-msg">✓ Re-timed ${PO_APPLY_UNDO ? esc(PO_APPLY_UNDO.detail || PO_APPLY_UNDO.label) : ''}</span>`
    + `<button type="button" data-act="apply" class="rt-apply" title="Accept these changes and save them now — the sheet will reopen with them applied">✓ Apply &amp; save</button>`
    + `<button type="button" data-act="undo">↶ Undo</button><button type="button" data-act="dismiss" class="prv-done" title="Hide this — changes stay and autosave">✕</button>`;
}
// Accept the re-time: persist immediately and finalise (drop the undo affordances).
function commitRetime() {
  saveNow();                                     // write orders + proposed to disk now (clears the pending autosave)
  PO_APPLY_UNDO = null;                           // accepted — no longer offer Undo
  document.getElementById('btn-sup-retime-undo')?.remove();
  const pu = document.getElementById('btn-po-undo'); if (pu) pu.hidden = true;
  const t = document.getElementById('po-retime-toast'); if (t) t.remove();
}
// Per-SKU price function for a pricing basis ('original' = current app price, else the
// uploaded map with a fall-back to the current price for products not in the file).
function aspMapFor(basis) {
  if (basis === 'basic') return s => (ASP_PARSED.basic[s.code] != null ? ASP_PARSED.basic[s.code] : (+s.asp || 0));
  if (basis === 'top')   return s => (ASP_PARSED.top[s.code]   != null ? ASP_PARSED.top[s.code]   : (+s.asp || 0));
  return s => (+s.asp || 0);
}
// Whole-loaded-year totals under a given price function: average realised price per sold
// unit, stock-capped sales value (what you'd actually sell given projected stock) and the
// uncapped forecast plan value. Sold units are price-independent, so this isolates ASP.
function aspScenarioTotals(aspOf) {
  const cur = SETTINGS.current_week;
  let sales = 0, plan = 0, units = 0;
  for (const s of M.skus) {
    const r = computeSku(s, combinedOrder(s.id));
    let sold = 0, pl = 0;
    for (let w = 0; w < WEEKS; w++) {
      sold += (w + 1) < cur ? (s.actual[w] || 0) : Math.min(r.forecast[w], r.stock[w]);
      pl += r.forecast[w];
    }
    const a = aspOf(s) || 0; sales += sold * a; plan += pl * a; units += sold;
  }
  return { avg: units ? sales / units : 0, sales, plan };
}
function openAspDialog() {
  const p = ASP_PARSED;
  const matched = M.skus.filter(s => p.basic[s.code] != null).length;
  document.getElementById('asp-summary').innerHTML =
    `<p>From <b>${esc(p.fname)}</b>: <b>${p.withSales}</b> products with sales (of ${p.fileSkus} in the file). `
    + `<b>${matched}</b> of ${YEAR}'s ${M.skus.length} products matched; the rest keep their current price.</p>`
    + `<p class="muted-note">Totals are for <b>${YEAR}</b> — "sales" is stock-capped (what you'd actually sell given projected stock). <b>Click a row</b> to choose that pricing basis.</p>`;
  const bases = [
    { key: 'original', label: 'Original — current prices in app' },
    { key: 'basic', label: 'Basic average — all channels (volume-weighted)' },
    { key: 'top', label: 'Highest-selling customer — price at the top channel' },
  ];
  const base = aspScenarioTotals(aspMapFor('original')).sales;
  const rows = bases.map(b => {
    const t = aspScenarioTotals(aspMapFor(b.key));
    const d = b.key === 'original' ? null : t.sales - base, dPct = (d != null && base) ? d / base * 100 : 0;
    const vs = d == null ? '<span class="muted-note">baseline</span>'
      : `<span class="${d > 0 ? 'c-up' : d < 0 ? 'c-down' : ''}">${(d >= 0 ? '+' : '') + fmtGBPk(d)} (${(dPct >= 0 ? '+' : '') + dPct.toFixed(1)}%)</span>`;
    return `<tr class="asp-cmp-row" data-basis="${b.key}" tabindex="0"><td class="acl">${b.label}</td>`
      + `<td>£${t.avg.toFixed(2)}</td><td><b>${fmtGBPk(t.sales)}</b></td><td>${fmtGBPk(t.plan)}</td><td>${vs}</td></tr>`;
  }).join('');
  document.getElementById('asp-compare').innerHTML =
    `<table class="asp-cmp"><thead><tr><th>Pricing basis</th><th>Avg £/unit</th><th>Sales (stock‑capped)</th><th>Forecast plan</th><th>vs current</th></tr></thead><tbody>${rows}</tbody></table>`;
  ASP_CHOICE = null;
  document.getElementById('asp-detail').classList.add('hidden');
  document.getElementById('asp-preview').innerHTML = '';
  document.getElementById('asp-apply').disabled = true;
  document.getElementById('asp-dialog').showModal();
}
// User clicked a comparison row → lock that basis and (for an actual update) reveal the
// year picker + the largest price movers, then enable Apply.
function aspChooseBasis(basis) {
  ASP_CHOICE = basis;
  document.querySelectorAll('#asp-compare .asp-cmp-row').forEach(tr => tr.classList.toggle('sel', tr.dataset.basis === basis));
  const detail = document.getElementById('asp-detail'), apply = document.getElementById('asp-apply');
  if (basis === 'original') {   // keep current prices → nothing to apply
    detail.classList.add('hidden');
    document.getElementById('asp-preview').innerHTML = '<div class="muted-note">“Original” keeps your current prices — nothing to apply. Pick Basic or Top‑channel to update.</div>';
    detail.classList.remove('hidden');
    apply.disabled = true;
    return;
  }
  const map = basis === 'top' ? ASP_PARSED.top : ASP_PARSED.basic;
  document.getElementById('asp-years').innerHTML = YEARS.slice().sort().map(y =>
    `<label class="asp-yr"><input type="checkbox" value="${y}"${y >= String(YEAR) ? ' checked' : ''}> ${y}</label>`).join('');
  const changes = M.skus.filter(s => map[s.code] != null).map(s => {
    const cur = +(s.asp || 0), neu = map[s.code]; return { code: s.code, cur, neu, pct: cur ? (neu - cur) / cur * 100 : 0 };
  }).sort((a, b) => Math.abs(b.pct) - Math.abs(a.pct));
  const rows = changes.slice(0, 12).map(c =>
    `<tr><td>${esc(c.code)}</td><td>£${c.cur.toFixed(2)}</td><td>£${c.neu.toFixed(2)}</td>`
    + `<td class="${c.pct >= 0 ? 'c-up' : 'c-down'}">${(c.pct >= 0 ? '+' : '') + c.pct.toFixed(1)}%</td></tr>`).join('');
  document.getElementById('asp-preview').innerHTML =
    `<div class="asp-prev-note">Largest price moves under <b>${basis === 'top' ? 'highest-selling customer' : 'basic average'}</b> (vs current):</div>`
    + `<table class="asp-prev"><thead><tr><th>SKU</th><th>Current</th><th>New</th><th>&Delta;</th></tr></thead><tbody>${rows}</tbody></table>`;
  detail.classList.remove('hidden');
  apply.disabled = false;
}
async function applyAspUpdates() {
  if (!ASP_PARSED || !ASP_CHOICE || ASP_CHOICE === 'original') return;
  const map = ASP_CHOICE === 'top' ? ASP_PARSED.top : ASP_PARSED.basic;
  const years = [...document.querySelectorAll('#asp-years input:checked')].map(i => i.value);
  if (!years.length) { alert('Pick at least one year to apply to.'); return; }
  const status = document.getElementById('save-status');
  status.textContent = 'Updating ASPs…';
  try {
    const j = await postAsp(map, years, 'upload');
    if (!j.ok) { status.textContent = ''; alert('Update failed: ' + (j.error || 'unknown')); return; }
    const n = applyAspToMemory(map, years, 'upload');   // reflect immediately if loaded year was included
    SETTINGS.asp_updated_at = new Date().toISOString(); markDirty();   // stamp the ASP upload time
    renderUploadAges();
    document.getElementById('asp-dialog').close();
    document.getElementById('settings-dialog').close();
    status.textContent = `ASP updated (${(j.years || []).join(', ')})`;
    alert(`Average Selling Prices updated — ${ASP_CHOICE === 'top' ? 'highest-selling customer' : 'basic average'} basis.\n\n`
      + `Applied to ${(j.years || []).join(', ')}${years.includes(String(YEAR)) ? ` — ${n} products in ${YEAR}` : ''}.`);
    ASP_PARSED = null; ASP_CHOICE = null;
  } catch (err) { status.textContent = ''; alert('Update error: ' + err.message); }
}
// POST a {code:asp} map to the server for the given years, tagging the source.
function postAsp(aspMap, years, src) {
  return fetch('/api/apply-asp', { method: 'POST', headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify({ asp: aspMap, years, src }) }).then(r => r.json());
}
// Mirror an ASP change into the in-memory loaded year (so it shows without a reload).
function applyAspToMemory(aspMap, years, src) {
  if (!years.includes(String(YEAR))) return 0;
  let n = 0;
  for (const s of M.skus) { const a = aspMap[s.code]; if (a != null && a > 0) { s.asp_prev = (+s.asp || 0); s.asp = a; s.asp_src = src; n++; } }
  computeAll(); rerenderKeepingPlace();   // stay where the reader was in the grid
  return n;
}
/* ---------------- update FOB + landed costs from a "Landed Costs" export ---------- */
let LANDED_PARSED = null;   // { map:{code:{fob,landed,fobLast,landedLast}}, fileSkus, fname }
let LANDED_EDITS = {};      // code -> {fob?, landed?}  manual overrides made in the preview
let LANDED_MANUAL = new Set();
// Effective imported FOB for a product: current outstanding (col H), else last-receipted (col E).
function landedEffFob(m) { return m.fob != null ? m.fob : (m.fobLast != null ? m.fobLast : null); }
async function landedFileChosen(e) {
  const file = e.target.files[0];
  e.target.value = '';
  if (!file) return;
  const status = document.getElementById('landed-status');
  status.textContent = 'Reading ' + file.name + '…';
  try {
    const r = await fetch('/api/parse-landed', { method: 'POST', body: await file.arrayBuffer() });
    const j = await r.json();
    if (!j.ok) { status.textContent = ''; alert('Could not read the file: ' + (j.error || 'unknown')); return; }
    LANDED_PARSED = { map: j.landed || {}, fileSkus: j.fileSkus, fname: file.name };
    LANDED_EDITS = {}; LANDED_MANUAL = new Set();
    status.textContent = '';
    openLandedDialog();
  } catch (err) { status.textContent = ''; alert('Read error: ' + err.message); }
}
function openLandedDialog() {
  const p = LANDED_PARSED; if (!p) return;
  document.getElementById('landed-years').innerHTML = YEARS.slice().sort().map(y =>
    `<label class="asp-yr"><input type="checkbox" value="${y}"${y >= String(YEAR) ? ' checked' : ''}> ${y}</label>`).join('');
  const matched = M.skus.filter(s => p.map[s.code]);
  let fobN = 0, lndN = 0, fbN = 0;
  for (const s of matched) {
    const m = p.map[s.code], ef = landedEffFob(m);
    if (ef != null && Math.abs(ef - (+s.fob || 0)) > 0.005) fobN++;
    if (m.landed != null && Math.abs(m.landed - (+s.landed || 0)) > 0.005) lndN++;
    if (m.fob == null && m.fobLast != null) fbN++;
  }
  document.getElementById('landed-summary').innerHTML =
    `<p>From <b>${esc(p.fname)}</b>: <b>${matched.length}</b> of ${YEAR}'s ${M.skus.length} products matched by code (${p.fileSkus} in the file).</p>`
    + `<p class="muted-note">FOB (USD) &larr; current outstanding, or last-receipted where nothing is outstanding (<b>${fbN}</b>). Landed (&pound;) &larr; historical average. `
    + `<b>${fobN}</b> FOB and <b>${lndN}</b> landed values differ from the app. Edit any cell to override it (&ldquo;manual&rdquo;); untouched values are tagged &ldquo;from import&rdquo;.</p>`;
  renderLandedPreview();
  document.getElementById('landed-apply').disabled = matched.length === 0;
  document.getElementById('landed-dialog').showModal();
}
function renderLandedPreview() {
  const p = LANDED_PARSED; if (!p) return;
  const q = (document.getElementById('landed-search').value || '').trim().toLowerCase();
  const rows = M.skus.filter(s => p.map[s.code])
    .filter(s => !q || s.code.toLowerCase().includes(q) || (s.name || '').toLowerCase().includes(q));
  const pctCell = (neu, cur) => {
    if (neu == null || !cur) return '<span class="lc-d">—</span>';
    const pct = (neu - cur) / cur * 100;
    return `<span class="lc-d ${pct > 0.05 ? 'c-up' : pct < -0.05 ? 'c-down' : ''}">${(pct >= 0 ? '+' : '') + pct.toFixed(1)}%</span>`;
  };
  const body = rows.slice(0, 800).map(s => {
    const m = p.map[s.code], ed = LANDED_EDITS[s.code] || {};
    const impFob = landedEffFob(m), impLnd = m.landed != null ? m.landed : null;
    const newFob = ed.fob != null ? ed.fob : impFob, newLnd = ed.landed != null ? ed.landed : impLnd;
    const curF = +s.fob || 0, curL = +s.landed || 0;
    const fb = m.fob == null && m.fobLast != null;
    const man = LANDED_MANUAL.has(s.code);
    return `<div class="lc-row${man ? ' lc-manual' : ''}" data-code="${esc(s.code)}">`
      + `<span class="lc-code">${esc(s.code)}${fb ? ' <span class="lc-fb" title="No outstanding order — using last-receipted FOB (col E)">E</span>' : ''}</span>`
      + `<span class="lc-name" title="${esc(s.name || '')}">${esc(s.name || '')}</span>`
      + `<span class="lc-cur">$${curF.toFixed(2)}</span>`
      + `<input class="lc-in" data-k="fob" data-code="${esc(s.code)}" value="${newFob != null ? Number(newFob).toFixed(2) : ''}" inputmode="decimal">`
      + pctCell(newFob, curF)
      + `<span class="lc-cur">£${curL.toFixed(2)}</span>`
      + `<input class="lc-in" data-k="landed" data-code="${esc(s.code)}" value="${newLnd != null ? Number(newLnd).toFixed(2) : ''}" inputmode="decimal">`
      + pctCell(newLnd, curL)
      + `</div>`;
  }).join('');
  document.getElementById('landed-list').innerHTML = body || '<div class="muted-note">No matching products.</div>';
  document.getElementById('landed-count').textContent = `${rows.length} product(s)`;
}
// Record a manual override typed into the preview (persists across filtering).
function landedEditInput(inp) {
  const code = inp.dataset.code, k = inp.dataset.k;
  const v = parseFloat(String(inp.value).replace(/[^0-9.]/g, ''));
  LANDED_EDITS[code] = LANDED_EDITS[code] || {};
  if (isFinite(v) && v > 0) LANDED_EDITS[code][k] = +v.toFixed(2); else delete LANDED_EDITS[code][k];
  LANDED_MANUAL.add(code);
  const row = inp.closest('.lc-row'); if (row) row.classList.add('lc-manual');
}
async function applyLandedUpdates() {
  const p = LANDED_PARSED; if (!p) return;
  const years = [...document.querySelectorAll('#landed-years input:checked')].map(i => i.value);
  if (!years.length) { alert('Pick at least one year to apply to.'); return; }
  const fob = {}, landed = {};
  for (const s of M.skus) {
    const m = p.map[s.code]; if (!m) continue;
    const ed = LANDED_EDITS[s.code] || {};
    const ef = ed.fob != null ? ed.fob : landedEffFob(m);
    const ln = ed.landed != null ? ed.landed : (m.landed != null ? m.landed : null);
    if (ef != null && ef > 0) fob[s.code] = +Number(ef).toFixed(2);
    if (ln != null && ln > 0) landed[s.code] = +Number(ln).toFixed(2);
  }
  const manual = [...LANDED_MANUAL];
  const status = document.getElementById('save-status'); status.textContent = 'Updating costs…';
  try {
    const r = await fetch('/api/apply-landed', { method: 'POST', headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ fob, landed, manual, years }) });
    const j = await r.json();
    if (!j.ok) { status.textContent = ''; alert('Update failed: ' + (j.error || 'unknown')); return; }
    const n = applyLandedToMemory(fob, landed, new Set(manual), years);
    SETTINGS.landed_updated_at = new Date().toISOString(); markDirty(); renderUploadAges();
    document.getElementById('landed-dialog').close();
    document.getElementById('settings-dialog').close();
    status.textContent = `FOB & landed costs updated (${(j.years || []).join(', ')})`;
    alert(`FOB & landed costs updated.\n\nApplied to ${(j.years || []).join(', ')}${years.includes(String(YEAR)) ? ` — ${n} products in ${YEAR}` : ''}.`
      + (manual.length ? `\n${manual.length} product(s) manually overridden.` : ''));
    LANDED_PARSED = null; LANDED_EDITS = {}; LANDED_MANUAL = new Set();
  } catch (err) { status.textContent = ''; alert('Update error: ' + err.message); }
}
// Mirror a cost update into the in-memory loaded year (so it shows without a reload).
function applyLandedToMemory(fobMap, landedMap, manualSet, years) {
  if (!years.includes(String(YEAR))) return 0;
  let n = 0;
  for (const s of M.skus) {
    let touched = false;
    if (fobMap[s.code] != null) { s.fob_prev = (+s.fob || 0); s.fob = fobMap[s.code]; s.fob_src = manualSet.has(s.code) ? 'manual' : 'upload'; touched = true; }
    if (landedMap[s.code] != null) { s.landed_prev = (+s.landed || 0); s.landed = landedMap[s.code]; s.landed_src = manualSet.has(s.code) ? 'manual' : 'upload'; touched = true; }
    if (touched) n++;
  }
  computeAll(); rerenderKeepingPlace();   // stay where the reader was in the grid
  return n;
}
// Cost provenance for the FOB / Landed figures on the plan: 'upload' (from a cost file),
// 'manual' (overridden), or 'orig' (never updated from a cost file).
function costSrc(sku, which) { const v = sku[which + '_src']; return (v === 'upload' || v === 'manual') ? v : 'orig'; }

/* ------------- update catalogue status + outstanding purchases from Buying Report ------------ */
let BUYING_PARSED = null;   // { map:{code:{status,osPurchases}}, fileSkus, fname }
async function buyingFileChosen(e) {
  const file = e.target.files[0];
  e.target.value = '';
  if (!file) return;
  const status = document.getElementById('buying-status');
  status.textContent = 'Reading ' + file.name + '…';
  try {
    const r = await fetch('/api/parse-buying', { method: 'POST', body: await file.arrayBuffer() });
    const j = await r.json();
    if (!j.ok) { status.textContent = ''; alert('Could not read the file: ' + (j.error || 'unknown')); return; }
    BUYING_PARSED = { map: j.buying || {}, fileSkus: j.fileSkus, fname: file.name };
    status.textContent = '';
    openBuyingDialog();
  } catch (err) { status.textContent = ''; alert('Read error: ' + err.message); }
}
function openBuyingDialog() {
  const p = BUYING_PARSED; if (!p) return;
  const matched = M.skus.filter(s => p.map[s.code]);
  const changes = matched.filter(s => p.map[s.code].status && p.map[s.code].status !== s.status)
    .map(s => ({ code: s.code, name: s.name || '', from: s.status || 'Unknown', to: p.map[s.code].status }));
  let live = 0, notlive = 0, ospN = 0, stkN = 0;
  for (const s of matched) {
    const r = p.map[s.code];
    if (r.status === 'Live') live++; else if (r.status === 'Not Live') notlive++;
    if (r.osPurchases != null && r.osPurchases !== (s.os_purchases || 0)) ospN++;
    if (r.stock != null && r.stock !== (+s.stock_now || 0)) stkN++;
  }
  document.getElementById('buying-years').innerHTML = YEARS.slice().sort().map(y =>
    `<label class="asp-yr"><input type="checkbox" value="${y}"${y >= String(YEAR) ? ' checked' : ''}> ${y}</label>`).join('');
  // the reading is a Monday snapshot — stamp it against the week it was TAKEN in (from
  // today's date), not the plan's current week: on a Monday the Buying Report usually goes
  // in before that week's sales import, when the current week still reads as last week,
  // and defaulting to it filed every reading a week early
  const bw0 = defaultSnapWeek();
  document.getElementById('buying-week').innerHTML =
    `<label class="bw-lbl">Stock reading taken in week
       <input type="number" id="buying-week-n" min="1" max="53" step="1" value="${bw0}"></label>`
    + `<span class="bw-note">w/c <b id="buying-week-d">${weekDate(bw0)}</b> — the report's free stock is that week's`
    + ` opening position (so last week's closing), building the stock history the plan reads back.</span>`;
  document.getElementById('buying-week-n').addEventListener('input', e => {
    const w = Math.max(1, Math.min(WEEKS, parseInt(e.target.value, 10) || 1));
    document.getElementById('buying-week-d').textContent = weekDate(w);
  });
  document.getElementById('buying-summary').innerHTML =
    `<p>From <b>${esc(p.fname)}</b>: <b>${matched.length}</b> of ${YEAR}'s ${M.skus.length} products matched (WEBSA rows only; ${p.fileSkus} in the file).</p>`
    + `<p class="muted-note">Status in file: <b>${live}</b> Live · <b>${notlive}</b> Not Live. <b>${changes.length}</b> status change(s), <b>${ospN}</b> outstanding-purchase update(s), <b>${stkN}</b> live-stock update(s) (Stock now refreshes from this report).</p>`;
  const badgeCls = st => st === 'Live' ? 'live' : st === 'Not Live' ? 'notlive' : 'unknown';
  const rows = changes.slice(0, 400).map(c =>
    `<div class="bc-row"><span class="bc-code">${esc(c.code)}</span><span class="bc-name" title="${esc(c.name)}">${esc(c.name)}</span>`
    + `<span class="badge ${badgeCls(c.from)}">${esc(c.from)}</span><span class="bc-arrow">→</span>`
    + `<span class="badge ${badgeCls(c.to)}">${esc(c.to)}</span></div>`).join('');
  document.getElementById('buying-changes').innerHTML = (changes.length
    ? `<div class="bc-headline">Catalogue status changes (${changes.length})</div><div class="bc-list">${rows}</div>`
    : '<p class="muted-note">No catalogue-status changes — matched products already match the report. Outstanding purchases will still update.</p>')
    + buyingGraveyardHtml(p);
  document.getElementById('buying-apply').disabled = matched.length === 0;
  document.getElementById('buying-dialog').showModal();
}
// Products the Buying Report no longer lists. One that was on an earlier report (a known
// Live / Not Live status) with no stock, no open orders and no outstanding purchases is
// ticked for the Graveyard; one still holding stock or orders is listed but left unticked.
// "Unknown" products were never on the report, and an NPD line launching this year or
// later isn't on it yet (it is entered as Live) — both are left alone.
function buyingGraveyardCandidates(p) {
  const cur = SETTINGS.current_week || 1;
  const out = [];
  for (const s of M.skus) {
    if (p.map[s.code] || isRemoved(s) || (s.status !== 'Live' && s.status !== 'Not Live')) continue;
    if (s.npd_year && +s.npd_year >= +YEAR) continue;
    const stock = +s.stock_now || 0, osp = +s.os_purchases || 0;
    const ord = (ORDERS[s.id] || []).slice(cur - 1).reduce((a, b) => a + (+b || 0), 0);
    const why = [stock > 0 ? `${Math.round(stock).toLocaleString('en-GB')} in stock` : null,
                 ord > 0 ? `${Math.round(ord).toLocaleString('en-GB')} on order` : null,
                 osp > 0 ? `${osp.toLocaleString('en-GB')} OS purchases` : null].filter(Boolean);
    out.push({ s, why });
  }
  return out;
}
function buyingGraveyardHtml(p) {
  const cand = buyingGraveyardCandidates(p);
  const back = M.skus.filter(s => isRemoved(s) && p.map[s.code]).length;
  const h = back ? `<p class="muted-note">${back} Graveyard product${back === 1 ? ' is' : 's are'} back on the report and will be restored to the Plan.</p>` : '';
  if (!cand.length) return h;
  // a report that drops a big slice of the range is more likely a partial / filtered export
  const known = M.skus.filter(s => !isRemoved(s) && (s.status === 'Live' || s.status === 'Not Live')).length;
  const suspicious = cand.length > Math.max(20, known * 0.15);
  const clean = cand.filter(c => !c.why.length).length;
  const rows = cand.sort((a, b) => a.why.length - b.why.length || a.s.code.localeCompare(b.s.code)).map(({ s, why }) =>
    `<label class="bc-row gy-row"><input type="checkbox" class="gy-cand" data-code="${esc(s.code)}"${!why.length && !suspicious ? ' checked' : ''}>`
    + `<span class="bc-code">${esc(s.code)}</span><span class="bc-name" title="${esc(s.name || '')}">${esc(s.name || '')}</span>`
    + `<span class="gy-why${why.length ? ' warn' : ''}">${why.length ? esc(why.join(' · ')) : 'no stock · no orders'}</span></label>`).join('');
  return h + `<div class="bc-headline">Not on this report — move to the Graveyard? (${cand.length})</div>`
    + (suspicious ? `<p class="gy-alert">⚠ ${cand.length} of ${known} products are missing from this file — is it a full Buying Report? Nothing is ticked; tick any you do want removed.</p>`
                  : `<p class="muted-note">${clean} with no stock or orders ${clean === 1 ? 'is' : 'are'} ticked. Removed products leave the Plan and supplier screens but stay in every total; restore any time from the Graveyard tab.</p>`)
    + `<div class="bc-list">${rows}</div>`;
}
// The plan week the Buying Report's stock reading belongs to (its Monday).
function buyingSnapWeek() {
  const el = document.getElementById('buying-week-n');
  const w = parseInt(el && el.value, 10);
  return (w >= 1 && w <= WEEKS) ? w : defaultSnapWeek();
}
// The week containing today, when the loaded year is the one being traded.
function defaultSnapWeek() { return highlightWeek() || SETTINGS.current_week; }
async function applyBuyingUpdates() {
  const p = BUYING_PARSED; if (!p) return;
  const years = [...document.querySelectorAll('#buying-years input:checked')].map(i => i.value);
  if (!years.length) { alert('Pick at least one year to apply to.'); return; }
  const remove = [...document.querySelectorAll('#buying-changes .gy-cand:checked')].map(c => c.dataset.code);
  const status = document.getElementById('save-status'); status.textContent = 'Updating catalogue…';
  try {
    const r = await fetch('/api/apply-buying', { method: 'POST', headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ buying: p.map, years, week: buyingSnapWeek(), remove }) });
    const j = await r.json();
    if (!j.ok) { status.textContent = ''; alert('Update failed: ' + (j.error || 'unknown')); return; }
    const n = applyBuyingToMemory(p.map, years, buyingSnapWeek(), remove);
    const gyN = (j.removed && j.removed[YEAR]) || 0, backN = (j.restored && j.restored[YEAR]) || 0;
    SETTINGS.buying_updated_at = new Date().toISOString(); markDirty(); renderUploadAges();
    document.getElementById('buying-dialog').close();
    document.getElementById('settings-dialog').close();
    status.textContent = `Catalogue status & purchases updated (${(j.years || []).join(', ')})`;
    alert(`Catalogue status & outstanding purchases updated.\n\nApplied to ${(j.years || []).join(', ')}${years.includes(String(YEAR)) ? ` — ${n} products in ${YEAR}` : ''}.`
      + (gyN ? `\n${gyN} product${gyN === 1 ? '' : 's'} moved to the Graveyard.` : '')
      + (backN ? `\n${backN} product${backN === 1 ? '' : 's'} back on the report — restored from the Graveyard.` : ''));
    BUYING_PARSED = null;
  } catch (err) { status.textContent = ''; alert('Update error: ' + err.message); }
}
function applyBuyingToMemory(map, years, snapWeek, remove) {
  if (!years.includes(String(YEAR))) return 0;
  if (!(+M.data_week > 1)) snapWeek = 0;   // forecast year: live figure only, no history (as the server)
  const gone = new Set(remove || []);
  for (const s of M.skus) {                // Graveyard in/out, as the server did
    if (map[s.code]) graveyardRestore(s);
    else if (gone.has(s.code)) graveyardRemove(s);
  }
  let n = 0;
  for (const s of M.skus) {
    const rec = map[s.code]; if (!rec) continue;
    let touched = false;
    if (rec.status) { s.status = rec.status; touched = true; }
    if (rec.osPurchases != null) { s.os_purchases = rec.osPurchases; touched = true; }
    if (rec.buyer) { s.buyer = rec.buyer; touched = true; }
    if (rec.stock != null) {
      s.stock_now = rec.stock;                                  // live warehouse stock
      if (snapWeek >= 1 && snapWeek <= WEEKS) {                 // ...and keep it as history
        if (!Array.isArray(s.stock_snap)) s.stock_snap = new Array(WEEKS).fill(null);
        while (s.stock_snap.length < WEEKS) s.stock_snap.push(null);
        s.stock_snap[snapWeek - 1] = rec.stock;
      }
      touched = true;
    }
    if (touched) n++;
  }
  if (snapWeek >= 1 && snapWeek <= WEEKS) rechainRunningStock(Math.min(snapWeek, +M.data_week));
  dropNotLiveProposals();                 // lines the report turned Not Live (the server did the same)
  computeAll(); rerenderKeepingPlace();   // stay where the reader was in the grid
  return n;
}
/* ---- weekly closing stock, anchored on the real Buying Report readings ----
   Mirrors the server's rechain_running_stock so the grid matches what was just written
   without a reload. A snapshot is the OPENING position of its week, so it also fixes the
   previous week's closing exactly, and the chain re-anchors on it rather than carrying
   drift forward from week 1. The walk runs one week past the last closed week, so the
   current week's Monday reading anchors last week's closing. */
function rechainRunningStock(start) {
  const closed = (+M.data_week || SETTINGS.current_week) - 1;
  for (const s of M.skus) {
    if (!Array.isArray(s.running_stock)) s.running_stock = new Array(WEEKS).fill(0);
    const rs = s.running_stock, snap = s.stock_snap || [], act = s.actual || [];
    const ordv = ORDERS[s.id] || EMPTY53;
    for (let w = Math.max(1, start); w <= Math.min(closed + 1, WEEKS); w++) {
      const sn = snap[w - 1];
      if (sn != null && w >= 2) rs[w - 2] = +sn;   // last week closed on exactly this figure
      if (w > closed) break;                       // current week: anchor only
      const opening = sn != null ? +sn : (w >= 2 ? (+rs[w - 2] || 0) : (+s.stock_now || 0));
      rs[w - 1] = Math.max(0, opening + (+ordv[w - 1] || 0) - (+act[w - 1] || 0));
    }
  }
}

/* ---------- update per-product duty rates from the Tradeplan "Landed Costs" sheet ---------- */
let DUTY_PARSED = null;   // { map:{code:pct}, fileSkus, fname }
async function dutyFileChosen(e) {
  const file = e.target.files[0];
  e.target.value = '';
  if (!file) return;
  const status = document.getElementById('duty-status');
  status.textContent = 'Reading ' + file.name + '…';
  try {
    const r = await fetch('/api/parse-duty', { method: 'POST', body: await file.arrayBuffer() });
    const j = await r.json();
    if (!j.ok) { status.textContent = ''; alert('Could not read the file: ' + (j.error || 'unknown')); return; }
    DUTY_PARSED = { map: j.duty || {}, fileSkus: j.fileSkus, fname: file.name };
    status.textContent = '';
    openDutyDialog();
  } catch (err) { status.textContent = ''; alert('Read error: ' + err.message); }
}
function openDutyDialog() {
  const p = DUTY_PARSED; if (!p) return;
  const matched = M.skus.filter(s => p.map[s.code] != null);
  const changes = matched.filter(s => Math.abs((+p.map[s.code]) - (+s.duty_rate || 0)) > 0.005)
    .map(s => ({ code: s.code, name: s.name || '', from: (+s.duty_rate || 0), to: +p.map[s.code] }));
  const nonzero = matched.filter(s => +p.map[s.code] > 0).length;
  document.getElementById('duty-years').innerHTML = YEARS.slice().sort().map(y =>
    `<label class="asp-yr"><input type="checkbox" value="${y}"${y >= String(YEAR) ? ' checked' : ''}> ${y}</label>`).join('');
  document.getElementById('duty-summary').innerHTML =
    `<p>From <b>${esc(p.fname)}</b>: <b>${matched.length}</b> of ${YEAR}'s ${M.skus.length} products matched (${p.fileSkus} in the file).</p>`
    + `<p class="muted-note"><b>${nonzero}</b> products carry a non-zero duty; <b>${changes.length}</b> rate change(s) vs the app.</p>`;
  const rows = changes.slice(0, 500).map(c =>
    `<div class="bc-row"><span class="bc-code">${esc(c.code)}</span><span class="bc-name" title="${esc(c.name)}">${esc(c.name)}</span>`
    + `<span class="bc-num">${c.from.toFixed(1)}%</span><span class="bc-arrow">→</span><span class="bc-num"><b>${c.to.toFixed(1)}%</b></span></div>`).join('');
  document.getElementById('duty-changes').innerHTML = changes.length
    ? `<div class="bc-headline">Duty rate changes (${changes.length})</div><div class="bc-list">${rows}</div>`
    : '<p class="muted-note">No changes — matched products already carry these duty rates.</p>';
  document.getElementById('duty-apply').disabled = matched.length === 0;
  document.getElementById('duty-dialog').showModal();
}
async function applyDutyUpdates() {
  const p = DUTY_PARSED; if (!p) return;
  const years = [...document.querySelectorAll('#duty-years input:checked')].map(i => i.value);
  if (!years.length) { alert('Pick at least one year to apply to.'); return; }
  const status = document.getElementById('save-status'); status.textContent = 'Updating duty rates…';
  try {
    const r = await fetch('/api/apply-duty', { method: 'POST', headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ duty: p.map, years }) });
    const j = await r.json();
    if (!j.ok) { status.textContent = ''; alert('Update failed: ' + (j.error || 'unknown')); return; }
    const n = applyDutyToMemory(p.map, years);
    SETTINGS.duty_updated_at = new Date().toISOString(); markDirty(); renderUploadAges();
    document.getElementById('duty-dialog').close();
    document.getElementById('settings-dialog').close();
    status.textContent = `Duty rates updated (${(j.years || []).join(', ')})`;
    alert(`Duty rates updated.\n\nApplied to ${(j.years || []).join(', ')}${years.includes(String(YEAR)) ? ` — ${n} products in ${YEAR}` : ''}.`);
    DUTY_PARSED = null;
  } catch (err) { status.textContent = ''; alert('Update error: ' + err.message); }
}
function applyDutyToMemory(map, years) {
  if (!years.includes(String(YEAR))) return 0;
  let n = 0;
  for (const s of M.skus) { const r = map[s.code]; if (r != null) { s.duty_rate = +r; n++; } }
  if (currentView === 'plan') renderPlan(); else setView(currentView);   // refresh the est-landed chips
  return n;
}

/* ---------- bulk carton dimensions from the Tradeplan workbook's "TIxHI" sheet ----------
   Fills each product's carton sizes + pack size so the pallet-space maths, the item-CBM
   calculation and the pack-size order warnings have real data to work from. It does
   NOT change any product's CBM, loading qty or Pallet/Stillage flag: warehouse spacing
   keeps using the workbook's own "Full Pallet Qty" until a product is reviewed in the
   carton editor, where the calculated figure is shown next to the one in use. */
let CARTONS_PARSED = null;   // { map:{code:{cartons,pack,excelFpq,excelType}}, fileSkus, fname }
async function cartonsFileChosen(e) {
  const file = e.target.files[0];
  e.target.value = '';
  if (!file) return;
  const status = document.getElementById('cartons-status');
  status.textContent = 'Reading ' + file.name + '… (the Tradeplan workbook is large)';
  try {
    const r = await fetch('/api/parse-tixhi', { method: 'POST', body: await file.arrayBuffer() });
    const j = await r.json();
    if (!j.ok) { status.textContent = ''; alert('Could not read the file: ' + (j.error || 'unknown')); return; }
    CARTONS_PARSED = { map: j.cartons || {}, fileSkus: j.fileSkus, fname: file.name };
    status.textContent = '';
    openCartonsImportDialog();
  } catch (err) { status.textContent = ''; alert('Read error: ' + err.message); }
}
function openCartonsImportDialog() {
  const p = CARTONS_PARSED; if (!p) return;
  const matched = M.skus.filter(s => p.map[s.code]);
  const P = palletDims();
  let multi = 0, packs = 0, agree = 0, higher = 0, lower = 0, nofit = 0, noFpq = 0;
  for (const s of matched) {
    const rec = p.map[s.code];
    if (rec.cartons.length > 1) multi++;
    if (rec.pack > 1) packs++;
    const m = cartonMetrics(rec.cartons, rec.pack);
    const excel = +s.fpq || 0;
    if (m.beyondPallet) { nofit++; continue; }
    if (!excel) { noFpq++; continue; }
    const d = Math.abs(m.volumeQty - excel) / excel;
    if (d <= 0.05) agree++; else if (m.volumeQty > excel) higher++; else lower++;
  }
  document.getElementById('cartons-years').innerHTML = YEARS.slice().sort().map(y =>
    `<label class="asp-yr"><input type="checkbox" value="${y}"${y >= String(YEAR) ? ' checked' : ''}> ${y}</label>`).join('');
  document.getElementById('cartons-summary').innerHTML =
    `<p>From <b>${esc(p.fname)}</b> (TIxHI sheet): <b>${matched.length}</b> of ${YEAR}'s ${M.skus.length} products matched (${p.fileSkus} rows read).</p>`
    + `<p class="muted-note"><b>${multi}</b> products ship in more than one carton · <b>${packs}</b> have a pack size above 1.`
    + ` Carton weights aren't in this sheet — add those per product when you need weight-limited loading.</p>`;
  document.getElementById('cartons-compare').innerHTML =
    `<div class="bc-headline">For information: calculated loading vs the workbook's Full Pallet Qty</div>`
    + `<p class="muted-note">Against your pallet space of ${P.l}×${P.w}×${P.h} cm. <b>Nothing here is applied</b> —`
    + ` each product keeps the Full Pallet Qty it uses today, and the carton editor shows both figures so you can switch the ones you want.</p>`
    + `<div class="ci-grid">`
    + `<div class="ci-cell"><b>${agree}</b><span>agree (±5%)</span></div>`
    + `<div class="ci-cell"><b>${higher}</b><span>calculated higher</span></div>`
    + `<div class="ci-cell"><b>${lower}</b><span>calculated lower</span></div>`
    + `<div class="ci-cell"><b>${nofit}</b><span>wouldn't fit a pallet → large pallet / stillage</span></div>`
    + (noFpq ? `<div class="ci-cell"><b>${noFpq}</b><span>no qty in the app</span></div>` : '')
    + `</div>`;
  document.getElementById('cartons-apply').disabled = matched.length === 0;
  document.getElementById('cartons-dialog').showModal();
}
async function applyCartonsImport() {
  const p = CARTONS_PARSED; if (!p) return;
  const years = [...document.querySelectorAll('#cartons-years input:checked')].map(i => i.value);
  if (!years.length) { alert('Pick at least one year to apply to.'); return; }
  const status = document.getElementById('save-status'); status.textContent = 'Importing carton sizes…';
  try {
    const r = await fetch('/api/apply-tixhi', { method: 'POST', headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ cartons: p.map, years }) });
    const j = await r.json();
    if (!j.ok) { status.textContent = ''; alert('Import failed: ' + (j.error || 'unknown')); return; }
    const n = applyCartonsImportToMemory(p.map, years);
    SETTINGS.cartons_updated_at = new Date().toISOString(); markDirty(); renderUploadAges();
    document.getElementById('cartons-dialog').close();
    document.getElementById('settings-dialog').close();
    status.textContent = `Carton sizes imported (${(j.years || []).join(', ')})`;
    alert(`Carton sizes imported.\n\nApplied to ${(j.years || []).join(', ')}${years.includes(String(YEAR)) ? ` — ${n} products in ${YEAR}` : ''}.\n\nCBM, loading quantities and Pallet/Stillage flags are unchanged: open a product's CBM chip to compare the calculated figures and switch that product over.`);
    CARTONS_PARSED = null;
  } catch (err) { status.textContent = ''; alert('Import error: ' + err.message); }
}
function applyCartonsImportToMemory(map, years) {
  if (!years.includes(String(YEAR))) return 0;
  let n = 0;
  for (const s of M.skus) {
    const rec = map[s.code];
    if (!rec || !rec.cartons || !rec.cartons.length) continue;
    s.cartons = rec.cartons.map(c => ({ l: +c.l, w: +c.w, h: +c.h }));
    s.pack_size = Math.max(1, Math.round(rec.pack || 1));
    s.cartons_src = 'import';
    n++;
  }
  if (currentView === 'plan') renderPlan(); else setView(currentView);   // chips + pack-size warnings
  return n;
}

/* ---------- weekly actual sales upload (the "WKnn Sales" export) ----------
   File = Product SKU + Sales TY (£) + Qty TY (units) for ONE week. Applies to the
   VIEWED year only: sets each matched SKU's actual[week] (units straight from the
   file's Qty TY), stamps its weekly ASP (Sales TY / Qty TY, shown as a chip beside
   the main ASP pill), closes the week's stock (running_stock = stock_now + arrivals
   − sold, so the app trusts its own imports without waiting for import_data), and
   advances data_week to week+1 — which is what flips that week from forecast to
   actuals in the value/YTD/outturn boundaries. */
let WKSALES_PARSED = null;   // { map:{code:{val,qty}}, fileRows, fname, week }
async function wksalesFileChosen(e) {
  const file = e.target.files[0];
  e.target.value = '';
  if (!file) return;
  const status = document.getElementById('wksales-status');
  status.textContent = 'Reading ' + file.name + '…';
  try {
    const r = await fetch('/api/parse-wksales', { method: 'POST', body: await file.arrayBuffer() });
    const j = await r.json();
    if (!j.ok) { status.textContent = ''; alert('Could not read the file: ' + (j.error || 'unknown')); return; }
    const mWk = /wk\s*0?(\d{1,2})/i.exec(file.name);   // "WK28 Sales.xlsx" → 28
    // "Sales by Account 09-11-26.xlsx" is run on a Monday for the week just gone → that week
    const mDt = /(\d{1,2})[-.](\d{1,2})[-.](\d{2,4})/.exec(file.name);
    let week = mWk ? +mWk[1] : 0;
    if (!week && mDt && M.week1_start) {
      const yy = +mDt[3] < 100 ? 2000 + +mDt[3] : +mDt[3];
      const [y1, m1, d1] = M.week1_start.split('-').map(Number);
      const days = Math.round((Date.UTC(yy, +mDt[2] - 1, +mDt[1]) - Date.UTC(y1, m1 - 1, d1)) / 86400000);
      const wk = Math.floor(days / 7);                   // the plan week BEFORE the file's date
      if (wk >= 1 && wk <= WEEKS) week = wk;
    }
    // a daily file carries its own dates: its week commencing decides the week
    const fileYW = j.weekCommencing ? planYearWeek(j.weekCommencing) : null;
    if (fileYW && String(fileYW.year) === String(YEAR)) week = fileYW.week;
    if (!week) week = +M.data_week || SETTINGS.current_week || 1;
    WKSALES_PARSED = { map: j.sales || {}, fileRows: j.fileRows, fname: file.name, week,
      layout: j.layout || 'weekly', byCust: j.byCust || {}, customers: j.customers || {}, qtyCol: j.qtyCol || null,
      weekCommencing: j.weekCommencing || null, days: j.days || null, otherWeeks: j.otherWeeks || [], fileYW };
    status.textContent = '';
    openWksalesDialog();
  } catch (err) { status.textContent = ''; alert('Read error: ' + err.message); }
}
// Per matched SKU: units straight from the file's Qty TY, plus that week's realised
// ASP (Sales TY / Qty TY) for the chip beside the main ASP pill.
function wksalesUnits() {
  const p = WKSALES_PARSED, units = {}, wkasp = {};
  let matched = 0, totalVal = 0, totalQty = 0;
  for (const s of M.skus) {
    const r = p.map[s.code];
    if (r == null) continue;
    matched++;
    units[s.code] = r.qty;
    totalQty += r.qty;
    totalVal += r.val || 0;
    if (r.qty > 0 && r.val > 0) wkasp[s.code] = Math.round((r.val / r.qty) * 100) / 100;
  }
  return { units, wkasp, matched, totalVal, totalQty };
}
function openWksalesDialog() {
  const p = WKSALES_PARSED; if (!p) return;
  const { matched, totalVal, totalQty } = wksalesUnits();
  const appCodes = new Set(M.skus.map(s => s.code));
  const unmatched = Object.keys(p.map).filter(c => !appCodes.has(c));
  const wkSel = document.getElementById('wksales-week');
  wkSel.innerHTML = Array.from({ length: WEEKS }, (_, i) =>
    `<option value="${i + 1}"${i + 1 === p.week ? ' selected' : ''}>Week ${i + 1} · w/c ${weekDate(i + 1)}</option>`).join('');
  document.getElementById('wksales-summary').innerHTML =
    `<p>From <b>${esc(p.fname)}</b>: <b>${matched}</b> of ${YEAR}'s ${M.skus.length} products matched `
    + `(${p.fileRows} rows in the file) · <b>${Math.round(totalQty).toLocaleString('en-GB')}</b> units / <b>${fmtGBP(totalVal)}</b> to apply to <b>${esc(YEAR)}</b>.</p>`
    + (p.layout === 'account'
        ? `<p class="muted-note"><b>Sales by Account</b>: each product's units are the sum across its customers `
          + `(${Object.keys(p.customers).length} accounts in the file). The week's sales by customer are also saved to the `
          + `<b>channel history</b>, and every product's channel split is rebuilt from its last 52 weeks.</p>`
        : '')
    + `<p class="muted-note">Units come straight from the file's <b>${esc(p.qtyCol || (p.layout === 'account' ? 'Quantity' : 'Qty TY'))}</b>; each seller's weekly ASP (Sales ÷ Qty) is stamped `
    + `on its ASP chip. Each product's closing stock for the week is chained as <b>previous week's closing + arrivals − sales</b> `
    + `(re-uploading a past week re-chains every later week too). Products not in the file keep their existing sales for the `
    + `chosen week (0 for a new week).</p>`
    + (unmatched.length ? `<details class="muted-note"><summary>${unmatched.length} file code(s) not in the ${esc(YEAR)} plan</summary>${esc(unmatched.join(', '))}</details>` : '')
    + wksalesDailyNote(p);
  wksalesWeekNote();
  document.getElementById('wksales-apply').disabled = matched === 0;
  document.getElementById('wksales-dialog').showModal();
}
// Daily Sales by Account file: which days it covers, whether the week is complete, and any
// rows from other weeks that were left out.
function wksalesDailyNote(p) {
  if (!p.days || !p.days.length) return '';
  const dayName = iso => { const [y, m, d] = iso.split('-').map(Number); const t = new Date(Date.UTC(y, m - 1, d));
    return t.toLocaleDateString('en-GB', { weekday: 'short', day: 'numeric', month: 'short', timeZone: 'UTC' }); };
  const first = p.days[0], last = p.days[p.days.length - 1], n = p.days.length;
  const yw = p.fileYW;
  const where = yw ? (String(yw.year) === String(YEAR) ? `week ${yw.week}` : `${yw.year} week ${yw.week} — not the ${esc(YEAR)} plan you have open`) : 'a week outside the plan years';
  let h = `<p class="${n < 7 ? 'gy-alert' : 'muted-note'}"><b>Daily file:</b> ${n} day${n === 1 ? '' : 's'} of sales, ${esc(dayName(first))}`
    + (n > 1 ? ` – ${esc(dayName(last))}` : '') + ` (w/c ${esc(dayName(p.weekCommencing))}, ${where}).`
    + (n < 7 ? ` <b>The week isn't complete</b> — applying now replaces that week's actual sales with these ${n} days; `
      + `re-import the full week once it has closed.` : '') + `</p>`;
  if (p.otherWeeks && p.otherWeeks.length) {
    h += `<p class="muted-note">Left out — rows dated in other weeks: ` + p.otherWeeks.map(o =>
      `w/c ${esc(dayName(o.weekCommencing))} (${o.salesRows} sales row${o.salesRows === 1 ? '' : 's'}, ${Math.round(o.qty).toLocaleString('en-GB')} units, ${fmtGBP(o.val)})`).join('; ')
      + `. Import a file for that week to include them.</p>`;
  }
  return h;
}
function wksalesWeekNote() {
  const wk = +document.getElementById('wksales-week').value;
  const dw = +M.data_week || 1;
  const el = document.getElementById('wksales-week-note');
  if (wk < dw) el.innerHTML = `<b>Week ${wk} already has actuals</b> — applying will overwrite them.`;
  else if (wk > dw) el.innerHTML = `Heads-up: the next week expecting actuals is <b>week ${dw}</b> — applying week ${wk} leaves ${wk - dw === 1 ? `week ${dw}` : `weeks ${dw}–${wk - 1}`} un-actualised.`;
  else el.innerHTML = `Week ${wk} is the next week expecting actuals — the actuals boundary will advance to week ${wk + 1}.`;
}
async function applyWksalesUpdates() {
  const p = WKSALES_PARSED; if (!p) return;
  const week = +document.getElementById('wksales-week').value;
  const { units, wkasp, matched } = wksalesUnits();
  if (!matched) return;
  const status = document.getElementById('save-status'); status.textContent = 'Saving weekly sales…';
  try {
    const r = await fetch('/api/apply-wksales?year=' + encodeURIComponent(YEAR),
      { method: 'POST', headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ week, units, wkasp,
          channel: p.layout === 'account' ? { byCust: p.byCust, customers: p.customers } : undefined }) });
    const j = await r.json();
    if (!j.ok) { status.textContent = ''; alert('Update failed: ' + (j.error || 'unknown')); return; }
    if (p.layout === 'account') {             // the channel index was rebuilt from the history
      try { CHANNEL_INDEX = (await (await fetch('/api/data?year=' + encodeURIComponent(YEAR))).json()).channelIndex || CHANNEL_INDEX; } catch {}
      SETTINGS.sba_updated_at = new Date().toISOString();
    }
    applyWksalesToMemory(units, wkasp, week, j.dataWeek, j.closedThrough);
    SETTINGS.wksales_updated_at = new Date().toISOString(); markDirty(); renderUploadAges();
    document.getElementById('wksales-dialog').close();
    document.getElementById('settings-dialog').close();
    status.textContent = `Week ${week} actual sales saved (${YEAR})`;
    alert(`Week ${week} actual sales saved for ${YEAR}.\n\n${j.applied} products updated · actuals boundary now week ${j.dataWeek}.`
      + (j.channelRows != null ? `\nChannel history updated · channel split rebuilt from the last 52 weeks (${j.channelRows} customer shares).` : ''));
    WKSALES_PARSED = null;
  } catch (err) { status.textContent = ''; alert('Update error: ' + err.message); }
}
function applyWksalesToMemory(units, wkasp, week, dataWeek, closedThrough) {
  for (const s of M.skus) {
    const u = units[s.code];
    if (!s.actual) s.actual = zeros();
    if (u != null) s.actual[week - 1] = u;
    if (wkasp[s.code] != null) { s.asp_wk = wkasp[s.code]; s.asp_wk_week = week; }
  }
  M.data_week = dataWeek;
  // chain the closing stock (every sku; unsold = 0 sales) from the uploaded week through
  // the last actualised week, anchored on Buying Report readings — mirrors apply_wksales
  rechainRunningStock(week);
  // live year: let the date-derived current week advance now the boundary allows it
  const dateWk = highlightWeek();
  if (dateWk) SETTINGS.current_week = Math.min(dateWk, M.data_week || dateWk);
  buildModeledForecasts();   // models anchor on this-year actuals — refresh them
  computeAll(); rerenderKeepingPlace();   // stay where the reader was in the grid
}

// ASP provenance for a SKU: 'upload' (sales file), 'manual' (hand-edited), or 'orig'
// (still the originally-imported price — not yet updated, needs review).
function aspSrc(sku) { return (sku.asp_src === 'upload' || sku.asp_src === 'manual') ? sku.asp_src : 'orig'; }
function aspChip(sku) {
  const src = aspSrc(sku);
  const lbl = { orig: 'not yet updated — click to set', upload: 'from sales upload', manual: 'manually set' }[src];
  return `<button class="asp-chip asp-${src}" data-asp-sku="${esc(sku.id)}" title="Average Selling Price — ${lbl}. Click to edit by hand.">ASP £${(+sku.asp || 0).toFixed(2)}</button>`;
}
// Display-only chip: the realised ASP from the last weekly-sales upload (Sales TY ÷
// Qty TY), tinted vs the main ASP so weekly price drift is visible at a glance.
function wkAspChip(sku) {
  const wa = +sku.asp_wk;
  if (!(wa > 0)) return '';
  const base = +sku.asp || 0;
  const pct = base > 0 ? ((wa - base) / base) * 100 : 0;
  const cls = pct > 2 ? 'wa-up' : pct < -2 ? 'wa-down' : 'wa-flat';
  const vs = base > 0 ? ` — ${pct >= 0 ? '+' : ''}${pct.toFixed(1)}% vs the ASP in use (£${base.toFixed(2)})` : '';
  return `<span class="wkasp-chip ${cls}" title="Realised ASP in the week-${sku.asp_wk_week || '?'} sales file (Sales ÷ Qty)${vs}.">Wk £${wa.toFixed(2)}</span>`;
}
// Years a manual price edit applies to: the year being viewed and all later (forecast) years.
function manualAspYears() { return YEARS.filter(y => y >= String(YEAR)); }
async function editAspInline(id) {
  const sku = skuById.get(id); if (!sku) return;
  const cur = +(sku.asp || 0);
  const raw = prompt(`Average Selling Price for ${sku.code}\n(${sku.name || ''})\n\nApplies to ${manualAspYears().join(', ')}.`, cur.toFixed(2));
  if (raw == null) return;
  const n = parseFloat(String(raw).replace(/[^0-9.]/g, ''));
  if (!isFinite(n) || n <= 0) { alert('Enter a positive price.'); return; }
  const years = manualAspYears();
  const j = await postAsp({ [sku.code]: +n.toFixed(2) }, years, 'manual');
  if (!j.ok) { alert('Could not save: ' + (j.error || 'unknown')); return; }
  applyAspToMemory({ [sku.code]: +n.toFixed(2) }, years, 'manual');
  document.getElementById('save-status').textContent = `ASP set for ${sku.code}`;
}
// FOB / Landed Cost chips — styled + click-to-edit like the ASP chip, coloured by provenance
// (green = from cost-file import, orange = manually set, amber = not yet updated).
function fobChip(sku) {
  const src = costSrc(sku, 'fob');
  const lbl = { orig: 'not yet updated — click to set', upload: 'from cost-file import', manual: 'manually set' }[src];
  return `<button class="cost-chip cc-${src}" data-cost-sku="${esc(sku.id)}" data-cost-k="fob" title="FOB item cost (USD) — ${lbl}. Click to edit by hand.">FOB $${(+sku.fob || 0).toFixed(2)}</button>`;
}
function landedChip(sku) {
  const src = costSrc(sku, 'landed');
  const lbl = { orig: 'not yet updated — click to set', upload: 'from cost-file import', manual: 'manually set' }[src];
  return `<button class="cost-chip cc-${src}" data-cost-sku="${esc(sku.id)}" data-cost-k="landed" title="Landed cost (GBP) — ${lbl}. Click to edit by hand.">Landed Cost £${(+sku.landed || 0).toFixed(2)}</button>`;
}
async function editCostInline(id, which) {
  const sku = skuById.get(id); if (!sku) return;
  const isFob = which === 'fob';
  const cur = +(isFob ? sku.fob : sku.landed) || 0;
  const label = isFob ? 'FOB item cost ($ USD)' : 'Landed cost (£ GBP)';
  const years = manualAspYears();
  const raw = prompt(`${label} for ${sku.code}\n(${sku.name || ''})\n\nApplies to ${years.join(', ')}.`, cur.toFixed(2));
  if (raw == null) return;
  const n = parseFloat(String(raw).replace(/[^0-9.]/g, ''));
  if (!isFinite(n) || n <= 0) { alert('Enter a positive value.'); return; }
  const v = +n.toFixed(2);
  const payload = isFob ? { fob: { [sku.code]: v } } : { landed: { [sku.code]: v } };
  try {
    const r = await fetch('/api/apply-landed', { method: 'POST', headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ ...payload, manual: [sku.code], years }) });
    const j = await r.json();
    if (!j.ok) { alert('Could not save: ' + (j.error || 'unknown')); return; }
  } catch (err) { alert('Save error: ' + err.message); return; }
  applyLandedToMemory(isFob ? { [sku.code]: v } : {}, isFob ? {} : { [sku.code]: v }, new Set([sku.code]), years);
  document.getElementById('save-status').textContent = `${isFob ? 'FOB' : 'Landed cost'} set for ${sku.code}`;
}

/* ---- keep the reader's place across a re-render ----
   The Plan grid scrolls inside .gridwrap, so rebuilding it (any per-product save) would
   otherwise drop the view back to the first product. Snapshot before, restore after —
   with one animation-frame retry in case the rebuilt grid hasn't laid out yet. */
function planScrollSnap() {
  const gw = document.querySelector('#main.plan .gridwrap');
  return gw ? { top: gw.scrollTop, left: gw.scrollLeft } : null;
}
function planScrollRestore(s) {
  if (!s) return;
  const put = () => {
    const gw = document.querySelector('#main.plan .gridwrap');
    if (gw) { gw.scrollTop = s.top; gw.scrollLeft = s.left; }
  };
  put();
  requestAnimationFrame(put);
}
// Re-render the plan (or whichever view is open) leaving the user where they were.
function rerenderKeepingPlace() {
  const s = planScrollSnap();
  renderSidebar();
  if (currentView === 'plan') renderPlan(); else setView(currentView);
  updateGraveyardTab(); updateAlertsTab();
  planScrollRestore(s);
}

/* ================= per-product Details dialog =================
   Everything the app stores about one product, editable in one place: identity and
   classification (including moving it to another supplier), costs, space/packing, stock
   and the 53-week planner forecast. Only the fields actually changed are sent, so an
   untouched cost never gets re-stamped 'manual'. Code + id are the keys every import
   matches on, so they are shown read-only. */
let SKU_EDIT = null;   // { id, code, weekly:[53], weekly0:[53] }
const SKU_SRC_LABEL = { manual: 'manual', upload: 'import', import: 'import', calc: 'from cartons', orig: 'original import', sellthrough: 'sell-through plan (pinned)', pim: 'PIM export' };
function srcPill(src, extra) {
  const s = src || 'orig';
  const cls = (s === 'manual' || s === 'sellthrough') ? 's-manual' : s === 'calc' ? 's-calc' : s === 'orig' ? 's-orig' : 's-import';
  return `<span class="sku-src ${cls}">${esc(SKU_SRC_LABEL[s] || s)}${extra ? ' · ' + esc(extra) : ''}</span>`;
}
function skuNumField(id, label, value, step, note) {
  const v = (value == null || value === '') ? '' : value;
  return `<label>${label} ${note || ''}<input type="number" id="sku-${id}" step="${step}" value="${v}"></label>`;
}
function skuSelField(id, label, value, options, note, pretty) {
  const opts = [...new Set(options)].map(o =>
    `<option value="${esc(o)}"${o === value ? ' selected' : ''}>${o === '' ? '— none —' : esc(pretty ? titleCase(o) : o)}</option>`).join('');
  return `<label>${label} ${note || ''}<select id="sku-${id}">${opts}</select></label>`;
}
function openSkuDialog(id) {
  const sku = skuById.get(id); if (!sku) return;
  const r = RES.get(id) || computeSku(sku);
  const base = (sku.base_forecast || []).slice(0, WEEKS);
  while (base.length < WEEKS) base.push(0);
  SKU_EDIT = { id, code: sku.code, weekly: base.map(v => +v || 0), weekly0: base.map(v => +v || 0) };
  document.getElementById('sku-dlg-title').innerHTML = `${esc(sku.code)} <span class="sku-dlg-nm">${esc(sku.name || '')}</span>`;
  document.getElementById('sku-dlg-sub').innerHTML =
    `Editing the stored ${YEAR} values. Changes apply to the year(s) ticked at the bottom and are logged in History, so they can be reverted.`;

  // --- identity ---
  const sups = [...M.suppliers].map(s => s.name).sort((a, b) => a.localeCompare(b));
  if (sku.supplier && !sups.includes(sku.supplier)) sups.unshift(sku.supplier);
  const cats = [...new Set(M.skus.map(s => s.category).filter(Boolean))].sort();
  document.getElementById('sku-f-id').innerHTML =
    `<label>Product code <small>the import &amp; PO match key</small><input type="text" id="sku-code" value="${esc(sku.code)}" spellcheck="false" autocomplete="off"></label>`
    + `<label>Product name<input type="text" id="sku-name" value="${esc(sku.name || '')}"></label>`
    + skuSelField('supplier', 'Supplier', sku.supplier, sups, '<small>moves the product</small>', true)
    + skuSelField('season', 'Season', sku.season || 'No Defined Season',
        [sku.season || 'No Defined Season', 'Continuity', 'Summer', 'Winter', 'No Defined Season'],
        '<small>drives the forecast shape</small>')
    + `<label>Category<input type="text" id="sku-category" list="sku-cat-list" value="${esc(sku.category || '')}">`
    + `<datalist id="sku-cat-list">${cats.map(c => `<option value="${esc(c)}"></option>`).join('')}</datalist></label>`
    + skuSelField('status', 'Status', sku.status || 'Live', ['Live', 'Not Live'])
    + skuSelField('npd_year', 'NPD year', String(sku.npd_year || ''), ['', ...YEARS.slice().sort()],
        `<small>${isNpd(sku) ? 'tagged NPD in ' + YEAR : (sku.npd_year ? 'tag applies to ' + sku.npd_year : 'not tagged')}</small>`)
    + `<label class="ap-wide">Image URL<input type="text" id="sku-image" value="${esc(sku.image || '')}">`
    + (IMG_INDEX && IMG_INDEX.v && IMG_INDEX.v[sku.code]
        ? `<small>Showing the image embedded from the Product Images import — this URL is only used for products without one.</small>` : '')
    + `</label>`;
  document.getElementById('sku-id-note').innerHTML = `Internal id <code>${esc(sku.id)}</code>`
    + (sku.supplier ? ` · currently under <b>${esc(titleCase(sku.supplier))}</b>` : '')
    + (sku.code_prev ? ` · renamed from <code>${esc(sku.code_prev)}</code>` : '')
    + `. Moving a product to another supplier re-groups it in the sidebar and in every supplier export.`;
  document.getElementById('sku-code-warn').innerHTML = '';

  // --- costs ---
  document.getElementById('sku-f-cost').innerHTML =
    skuNumField('fob', 'FOB cost (USD)', sku.fob, '0.01', `<small>${srcPill(sku.fob_src)}</small>`)
    + skuNumField('landed', 'Landed cost (GBP)', sku.landed, '0.01', `<small>${srcPill(sku.landed_src)}</small>`)
    + skuNumField('asp', 'ASP (GBP)', sku.asp, '0.01', `<small>${srcPill(sku.asp_src)}</small>`)
    + skuNumField('duty_rate', 'Duty rate (%)', sku.duty_rate, '0.1', `<small>${sku.duty_rate == null ? 'using the global default' : srcPill('upload')}</small>`);

  // --- space ---
  const nC = cartonList(sku).length;
  document.getElementById('sku-f-space').innerHTML =
    skuNumField('cbm', 'Item CBM (m³)', sku.cbm, '0.0001', `<small>${srcPill(sku.cbm_src)}</small>`)
    + skuNumField('pack_size', 'Pack size', sku.pack_size || 1, '1', '<small>order-qty multiples</small>')
    + skuNumField('fpq', `<span id="sku-fpq-lbl">Units per ${storageUnit(sku.pallet_type)}</span>`,
        sku.fpq, '1', `<small>${srcPill(sku.fpq_src)}</small>`)
    + skuSelField('pallet_type', 'Storage type', sku.pallet_type || 'Pallet', ['Pallet', 'Large Pallet', 'Stillage', 'Racking']);
  const cm = nC ? cartonMetrics(cartonList(sku), sku.pack_size || 1) : null;
  document.getElementById('sku-space-note').innerHTML =
    (nC ? `<b>${nC}</b> carton${nC > 1 ? 's' : ''} on file: ${cartonList(sku).map(c => `${c.l}×${c.w}×${c.h}${c.kg ? ` @${c.kg}kg` : ''}`).join(', ')} cm`
        + (cm ? ` → calculated CBM <b>${cm.cbm.toFixed(4)}</b>${cm.beyondPallet
          ? (cm.oversize ? ' · <b>too big for a pallet, large pallet or stillage</b>'
             : ` · too big for a pallet → <b>${cm.bigQty}</b>/${storageUnit(cm.storage)} by volume${cm.hasWeight ? `, <b>${cm.bigEffQty}</b> weight-limited` : ''}`)
          : ` · <b>${cm.volumeQty}</b>/pallet by volume${cm.hasWeight ? `, <b>${cm.effWeightQty}</b> weight-limited` : ''}`}` : '')
        : 'No carton dimensions on file.')
    + ` <button type="button" id="sku-cartons-btn">Edit carton sizes…</button>`
    + `<div class="muted-note">Warehouse space uses <b>units per ${storageUnit(sku.pallet_type)}</b> above, not the CBM.</div>`;

  // --- stock + measured stats ---
  document.getElementById('sku-f-stock').innerHTML =
    // the raw stored value, not a rounded one — else saving would silently re-write it
    skuNumField('stock_now', 'Current stock (units)', sku.stock_now == null ? 0 : sku.stock_now, '1',
      `<small>week ${SETTINGS.current_week} opening</small>`);
  const cur = SETTINGS.current_week, aw = cur - 1;
  const committed = (ORDERS[id] || EMPTY53).reduce((a, b) => a + b, 0);
  const prop = ((PROPOSED && PROPOSED.get(id)) || EMPTY53).reduce((a, b) => a + b, 0);
  const lyU = (sku.ly || []).reduce((a, b) => a + (b || 0), 0);
  const ytdU = (sku.actual || []).slice(0, Math.max(0, aw)).reduce((a, b) => a + (b || 0), 0);
  const el = estLanded(sku);
  const stat = (l, v) => `<div class="sku-stat"><span>${l}</span><b>${v}</b></div>`;
  document.getElementById('sku-stats').innerHTML =
    stat('Forecast units ' + YEAR, fmtU(r.forecast.reduce((a, b) => a + b, 0)))
    + stat('Forecast sales', fmtGBP(r.forecast.reduce((a, b) => a + b, 0) * (sku.asp || 0)))
    + stat('Committed orders', fmtU(committed))
    + stat('Proposed rebuy', prop ? fmtU(prop) : '—')
    + stat('Projected closing stock', fmtU(r.stock[WEEKS - 1]))
    + stat('Cover now', fmt1(r.cover[Math.max(0, cur - 1)]) + ' wks')
    + stat(`Actual units to W${Math.max(0, aw)}`, aw >= 1 ? fmtU(ytdU) : '—')
    + stat('Last-year units', lyU ? fmtU(lyU) : 'no history')
    + stat('On purchase', sku.os_purchases != null ? fmtU(sku.os_purchases) : '—')
    + stat('Est. landed', el ? fmtGBP(el.est) : '—');

  // --- weekly forecast ---
  const mode = seasonModeFor(YEAR);
  document.getElementById('sku-fc-warn').innerHTML = mode === 'off' ? '' :
    `<div class="sku-warn">${YEAR} runs the <b>${mode === 'target' ? 'Target sales' : 'Seasonality'}</b> forecast mode`
    + (mode === 'seasonality' ? ` at <b>${(seasonStrengthFor(YEAR) * 100).toFixed(0)}%</b> strength` : '')
    + `, so the <i>displayed</i> forecast is re-modelled from this baseline rather than shown as typed.`
    + ` The numbers below still set the level the model anchors on — for a brand-new product they drive it entirely.`
    + ` Tick below to keep <i>this</i> product exactly as typed, or set ${YEAR} to <b>Original</b> in Settings → Forecast to plan every product literally.`
    + `<label class="sku-pin"><input type="checkbox" id="sku-fc-pin"${sku.fc_pinned ? ' checked' : ''}>`
    + ` <b>Use these weekly numbers as typed</b> — pin this product's forecast so the ${mode === 'target' ? 'Target sales' : 'Seasonality'} model (season curve${mode === 'seasonality' ? ', growth %' : ''}) leaves it alone</label></div>`;
  document.getElementById('sku-years').innerHTML = YEARS.slice().sort().map(y =>
    `<label class="asp-yr"><input type="checkbox" value="${y}"${y === String(YEAR) ? ' checked' : ''}> ${y}</label>`).join('');
  document.getElementById('sku-msg').textContent = '';

  // --- provenance / raw stored values ---
  const myTags = skuTags(sku);
  const rows = [
    ['Condition tags', myTags.length
      ? myTags.map(id => `<span class="tag-chip tg-${TAG_DEF[id].sev}" title="${esc(TAG_DEF[id].desc)}">${esc(TAG_DEF[id].label)}</span>`).join(' ')
      : 'none'],
    ['Season / category', `${esc(sku.season || '—')} · ${esc(sku.category || '—')}`],
    ['Weekly forecast', srcPill(sku.base_forecast_src || 'orig', sku.fc_pinned ? 'pinned' : '')],
    ['Stock readings', (() => {
      const w = (sku.stock_snap || []).map((v, i) => v != null ? i + 1 : 0).filter(Boolean);
      if (!w.length) return 'none yet — weekly stock is chained from arrivals and sales, not measured';
      const list = w.length > 8 ? `W${w[0]}–W${w[w.length - 1]} (${w.length})` : w.map(x => 'W' + x).join(', ');
      return `${srcPill('import', list)} Buying Report free stock, one reading per week`;
    })()],
    ['Cartons', nC ? srcPill(sku.cartons_src || 'manual', `${nC} box${nC > 1 ? 'es' : ''}`) : '—'],
    ['PIM pallet type', sku.pim_pallet ? `${esc(sku.pim_pallet)} · counts as ${esc(sku.pallet_type || '—')}` : '—'],
    ['Ti × Hi', (+sku.ti > 0 && +sku.hi > 0) ? `${+sku.ti} × ${+sku.hi}${+sku.fpq ? ` · ${fmtU(sku.fpq)} per space` : ''}` : '—'],
    ['Loading basis', sku.load_basis === 'volume' ? 'carton volume' : (sku.load_basis === 'weight' ? 'weight-limited' : '—')],
    ['Previous CBM', sku.cbm_prev != null ? (+sku.cbm_prev).toFixed(4) : '—'],
    ['Weekly ASP (last upload)', sku.asp_wk != null ? fmtGBP(sku.asp_wk) : '—'],
    ['Rows in this year', `${(sku.actual || []).filter(v => v).length} weeks of actuals · ${(sku.ly || []).filter(v => v).length} weeks last year`],
  ];
  document.getElementById('sku-f-meta').innerHTML =
    rows.map(([k, v]) => `<div class="sku-mrow"><span>${k}</span><span>${v}</span></div>`).join('');

  skuFcRender();
  document.getElementById('sku-cartons-btn').addEventListener('click', () => {
    document.getElementById('sku-dialog').close(); openCartonDialog(id);
  });
  document.getElementById('sku-pallet_type').addEventListener('change', e => {
    const lbl = document.getElementById('sku-fpq-lbl');
    if (lbl) lbl.textContent = `Units per ${storageUnit(e.target.value)}`;
  });
  document.getElementById('sku-code').addEventListener('input', skuCodeWarn);
  document.getElementById('sku-dialog').showModal();
}
/* ---- renaming the product code ----
   The code is the key every code-matched lookup runs on (cost/status/sales imports, the
   WEBSA/Qlik PO match, the previous-year comparison), so a typo here quietly detaches a
   product from all of it. Committed orders and proposed rebuys are keyed by the internal
   id, so those follow the product regardless. Warn live while typing, then confirm. */
function skuCodeIssue(next) {
  if (!next) return 'The product code can\'t be empty.';
  if (M.skus.some(s => s.id !== SKU_EDIT.id && s.code === next))
    return `<b>${esc(next)}</b> is already used by another product in ${YEAR} — codes must be unique.`;
  return '';
}
function skuCodeWarn() {
  const box = document.getElementById('sku-code-warn');
  if (!box) return;
  const next = (document.getElementById('sku-code').value || '').trim();
  if (next === SKU_EDIT.code) { box.innerHTML = ''; return; }
  const bad = skuCodeIssue(next);
  if (bad) { box.innerHTML = `<div class="sku-warn sku-codebad">${bad}</div>`; return; }
  box.innerHTML = `<div class="sku-warn sku-codebad">Renaming <code>${esc(SKU_EDIT.code)}</code> &rarr; <code>${esc(next)}</code>.`
    + ` The code is what the cost, status and sales imports match on, and what the WEBSA/Qlik`
    + ` <b>PO match</b> and the previous-year comparison look up — those will follow the <i>new</i>`
    + ` code from now on. Committed orders and proposed rebuys are unaffected.`
    + ` You'll be asked to confirm.</div>`;
}
// The typed-in code if it differs and is valid; '' if unchanged; null if it can't be used.
function skuCodeChange(msg) {
  const next = (document.getElementById('sku-code').value || '').trim();
  if (next === SKU_EDIT.code) return '';
  const bad = skuCodeIssue(next);
  if (bad) { msg.innerHTML = bad; return null; }
  const ok = confirm(
    `Change this product's code?\n\n`
    + `    ${SKU_EDIT.code}   →   ${next}\n\n`
    + `The product code is the match key for:\n`
    + `  · the cost, status and weekly sales imports\n`
    + `  · the WEBSA / Qlik purchase-order and container match\n`
    + `  · the previous-year FOB and order-unit comparison\n\n`
    + `From now on those will look for "${next}", so the source reports need to use the new code too.\n`
    + `Committed orders and proposed rebuys are keyed internally and will NOT be affected.\n\n`
    + `This is logged in History and can be reverted. Continue?`);
  if (!ok) { msg.textContent = 'Code left as ' + SKU_EDIT.code + '.'; return null; }
  return next;
}
// 53 editable weekly cells + a live annual total
function skuFcRender() {
  const box = document.getElementById('sku-fc-grid');
  box.innerHTML = SKU_EDIT.weekly.map((v, w) =>
    `<label class="sku-fcw"><span>W${w + 1}</span><input type="number" step="0.1" min="0" data-w="${w}" value="${+(+v).toFixed(2)}"></label>`).join('');
  box.querySelectorAll('input').forEach(inp => inp.addEventListener('input', () => {
    SKU_EDIT.weekly[+inp.dataset.w] = Math.max(0, parseFloat(inp.value) || 0);
    skuFcTotals();
  }));
  skuFcTotals(true);
}
function skuFcTotals(setAnnual) {
  const tot = SKU_EDIT.weekly.reduce((a, b) => a + b, 0);
  const was = SKU_EDIT.weekly0.reduce((a, b) => a + b, 0);
  if (setAnnual) document.getElementById('sku-fc-annual').value = Math.round(tot);
  const d = tot - was;
  // In a re-modelling forecast mode (Seasonality / Target) a typed weekly forecast is only the
  // model's anchor unless the product is pinned — so editing the weeks ticks "use as typed"
  // (once; a deliberate untick is respected). Otherwise the edit saves but never shows.
  const pin = document.getElementById('sku-fc-pin');
  if (pin && !pin.dataset.wired) { pin.dataset.wired = '1'; pin.addEventListener('change', () => { SKU_EDIT.pinTouched = true; skuFcTotals(); }); }
  const edited = SKU_EDIT.weekly.some((v, w) => Math.abs(v - SKU_EDIT.weekly0[w]) > 0.0005);
  if (pin && edited && !pin.checked && !SKU_EDIT.pinTouched && !SKU_EDIT.autoPinned) { pin.checked = true; SKU_EDIT.autoPinned = true; }
  document.getElementById('sku-fc-note').innerHTML =
    `Total <b>${fmtU(tot)}</b> units/year · peak <b>${fmtU(Math.max(0, ...SKU_EDIT.weekly))}</b> in W${SKU_EDIT.weekly.indexOf(Math.max(...SKU_EDIT.weekly)) + 1}`
    + (Math.abs(d) > 0.5 ? ` · <b class="${d > 0 ? 'c-up' : 'c-down'}">${d > 0 ? '+' : '−'}${fmtU(Math.abs(d))}</b> vs the stored ${fmtU(was)}` : ' · unchanged')
    + (pin && edited ? (pin.checked ? ` · <b>pinned</b> — saved as typed, the ${seasonModeFor(YEAR) === 'target' ? 'Target' : 'Seasonality'} model leaves it alone`
                                    : ` · <b class="c-down">not pinned</b> — the ${seasonModeFor(YEAR) === 'target' ? 'Target' : 'Seasonality'} model will re-shape these numbers`) : '');
}
function skuFcSet(arr) {
  SKU_EDIT.weekly = arr.map(v => Math.max(0, Math.round((+v || 0) * 100) / 100));
  skuFcRender();
}
function skuFcAnnual() { const n = parseFloat(document.getElementById('sku-fc-annual').value); return isFinite(n) && n >= 0 ? n : null; }
async function submitSkuDetails() {
  const sku = skuById.get(SKU_EDIT.id); if (!sku) return;
  const msg = document.getElementById('sku-msg');
  const years = [...document.querySelectorAll('#sku-years input:checked')].map(i => i.value);
  if (!years.length) { msg.textContent = 'Pick at least one year to apply to.'; return; }
  const txt = id => (document.getElementById('sku-' + id).value || '').trim();
  const nOf = id => { const raw = txt(id); if (raw === '') return null; const n = parseFloat(raw); return isFinite(n) ? n : null; };
  const fields = {};
  const setIf = (key, val, cur) => {
    const a = val == null ? null : (typeof val === 'number' ? +val.toFixed(4) : val);
    const b = cur == null || cur === '' ? null : (typeof val === 'number' ? +(+cur).toFixed(4) : String(cur));
    if (a !== b) fields[key] = a;
  };
  const name = txt('name');
  if (!name) { msg.textContent = 'The product name is required.'; return; }
  setIf('name', name, sku.name);
  setIf('supplier', txt('supplier'), sku.supplier);
  setIf('season', txt('season'), sku.season);
  setIf('category', txt('category') || null, sku.category);
  setIf('status', txt('status'), sku.status);
  setIf('npd_year', txt('npd_year') || null, sku.npd_year);   // blank = drop the NPD tag
  setIf('image', txt('image') || null, sku.image);
  setIf('pallet_type', txt('pallet_type'), sku.pallet_type);
  for (const k of ['fob', 'landed', 'asp', 'duty_rate', 'cbm', 'pack_size', 'fpq', 'stock_now']) setIf(k, nOf(k), sku[k]);
  const pin = document.getElementById('sku-fc-pin');   // only shown when the year re-models forecasts
  if (pin && pin.checked !== !!sku.fc_pinned) fields.fc_pinned = pin.checked;
  const wChanged = SKU_EDIT.weekly.some((v, w) => Math.abs(v - SKU_EDIT.weekly0[w]) > 0.0005);
  const newCode = skuCodeChange(msg);        // '' = unchanged, null = rejected/cancelled
  if (newCode === null) return;
  if (!Object.keys(fields).length && !wChanged && !newCode) { msg.textContent = 'Nothing changed yet.'; return; }
  const payload = { code: sku.code, newCode: newCode || null, years, fields, baseForecast: wChanged ? SKU_EDIT.weekly : null };
  msg.textContent = 'Saving…';
  try {
    const r = await fetch('/api/apply-sku', { method: 'POST', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify(payload) });
    const j = await r.json();
    if (!j.ok) { msg.textContent = j.error || 'Save failed.'; return; }
    applySkuToMemory(sku.code, fields, wChanged ? SKU_EDIT.weekly : null, years, newCode);
    document.getElementById('sku-dialog').close();
    const what = (j.changed || []).length;
    document.getElementById('save-status').textContent =
      `${newCode || sku.code}: ${what} field${what === 1 ? '' : 's'} updated (${years.join(', ')})`;
    if (newCode) alert(`Renamed ${payload.code} to ${newCode} in ${years.join(', ')}.\n\n`
      + `Any future cost, status or sales import — and the PO/container match — will now look for "${newCode}".\n\n`
      + `Undo it from History if that wasn't intended.`);
    else if (fields.supplier) alert(`${sku.code} moved to ${titleCase(fields.supplier)}.\n\nIt now appears under that supplier in the sidebar and in their export.`);
  } catch (e) { msg.textContent = 'Error: ' + e.message; }
}
function applySkuToMemory(code, fields, weekly, years, newCode) {
  if (!years.includes(String(YEAR))) return;
  const moved = fields.supplier;
  for (const s of M.skus) {
    if (s.code !== code) continue;
    for (const k in fields) {
      if (k === 'fc_pinned' && !fields[k]) { delete s.fc_pinned; continue; }
      s[k] = fields[k];
      const tag = { fob: 'fob_src', landed: 'landed_src', asp: 'asp_src', cbm: 'cbm_src', fpq: 'fpq_src' }[k];
      if (tag) s[tag] = 'manual';
    }
    if (weekly) { s.base_forecast = weekly.slice(); s.base_forecast_src = 'manual'; }
    if (newCode) { s.code_prev = s.code; s.code = newCode; }   // last: it's the loop's match key
  }
  if (moved && !M.suppliers.some(s => s.name === moved)) M.suppliers.push({ name: moved });
  if (fields.status === 'Not Live') dropNotLiveProposals();   // as the server did
  supByName = new Map(M.suppliers.map(s => [s.name, s]));
  SKU_PROFILE_CACHE.clear(); PROFILE_CACHE.clear();
  buildModeledForecasts();      // season / category / baseline changes re-shape the model
  computeAll();
  rerenderKeepingPlace();       // stay on the product just edited, not back at the top
}

/* ---- carton dimensions → item CBM + storage type + loading ----
   Item CBM = (Σ carton L×W×H ÷ 1,000,000) ÷ pack size. Loading = cartons that fit per
   layer (best footprint orientation) × layers under the max stack height, scaled to
   items, capped by the weight limit. A product goes in the SMALLEST space it fits —
   pallet, then large pallet, then stillage — so the bigger spaces are kept for the
   lines that need them. Too big for all three ⇒ a hand-entered qty. */
const PALLET_DEFAULT = { l: 120, w: 100, h: 180, maxKg: 1000 };   // cm + max load weight (kg)
function palletDims() { const p = SETTINGS.pallet_dims || {}; return { l: +p.l || PALLET_DEFAULT.l, w: +p.w || PALLET_DEFAULT.w, h: +p.h || PALLET_DEFAULT.h, maxKg: +p.maxKg || PALLET_DEFAULT.maxKg }; }
// Stillage loading space, from the supplied spec. Loading uses the INTERNAL clear space
// (1780 x 1035 mm), not the 2025 x 1180 mm external — products sit inside the frame, and
// the 245 mm difference is more than the two Ø60 mm posts, so internal is the real limit.
// Stack height is the 1680 mm post. No load rating was supplied, so maxKg is a
// placeholder to confirm; the settings panel says so.
const STILLAGE_DEFAULT = { l: 178, w: 103.5, h: 168, maxKg: 1000 };
function stillageDims() { const p = SETTINGS.stillage_dims || {}; return { l: +p.l || STILLAGE_DEFAULT.l, w: +p.w || STILLAGE_DEFAULT.w, h: +p.h || STILLAGE_DEFAULT.h, maxKg: +p.maxKg || STILLAGE_DEFAULT.maxKg }; }
// Large pallet: 120 x 150 cm footprint, 160 cm stack, 1000 kg — between a pallet and a stillage.
const LARGE_PALLET_DEFAULT = { l: 120, w: 150, h: 160, maxKg: 1000 };
function largePalletDims() { const p = SETTINGS.large_pallet_dims || {}; return { l: +p.l || LARGE_PALLET_DEFAULT.l, w: +p.w || LARGE_PALLET_DEFAULT.w, h: +p.h || LARGE_PALLET_DEFAULT.h, maxKg: +p.maxKg || LARGE_PALLET_DEFAULT.maxKg }; }
// The storage spaces a carton is tested against, smallest first.
function storageSpaces() { return [['Pallet', palletDims()], ['Large Pallet', largePalletDims()], ['Stillage', stillageDims()]]; }
// "units per pallet / large pallet / stillage / rack space" for a storage type
function storageUnit(t) { return { 'Large Pallet': 'large pallet', Stillage: 'stillage', Racking: 'rack space' }[t] || 'pallet'; }
// How many units of a carton set fit a space of the given dimensions, by volume and by
// its weight cap. One routine for every storage type, so they can never drift apart.
function spaceFit(rep, S, pack, N, kgPerItem) {
  let perUnit = 0, fits = false;
  if (rep) {
    const perLayer = Math.max(Math.floor(S.l / rep.l) * Math.floor(S.w / rep.w),
                              Math.floor(S.l / rep.w) * Math.floor(S.w / rep.l));
    const layers = Math.floor(S.h / rep.h);
    if (perLayer > 0 && layers > 0) { fits = true; perUnit = perLayer * layers; }
  }
  const volumeQty = fits ? Math.max(1, Math.floor(perUnit * (pack / Math.max(1, N)))) : 0;
  const volWeight = volumeQty * kgPerItem;
  const weightQty = (S.maxKg > 0 && kgPerItem > 0) ? Math.floor(S.maxKg / kgPerItem) : null;
  const effWeightQty = weightQty != null ? Math.max(0, Math.min(volumeQty, weightQty)) : volumeQty;
  const overweightPct = (S.maxKg > 0 && volWeight > S.maxKg) ? (volWeight / S.maxKg - 1) * 100 : 0;
  return { fits, volumeQty, volWeight, weightQty, effWeightQty, overweightPct, maxKg: S.maxKg };
}
function cartonList(sku) { return Array.isArray(sku.cartons) ? sku.cartons : []; }
function cartonMetrics(cartons, packSize) {
  const P = palletDims();
  const pack = Math.max(1, Math.round(packSize || 1));
  const valid = (cartons || []).filter(c => +c.l > 0 && +c.w > 0 && +c.h > 0);
  const N = valid.length;
  const vol = valid.reduce((a, c) => a + (+c.l) * (+c.w) * (+c.h), 0);   // cm³ total across the pack's cartons
  const cbm = N ? +((vol / 1e6) / pack).toFixed(4) : null;              // m³ per single item
  const packKg = valid.reduce((a, c) => a + (+c.kg || 0), 0);          // kg per pack (Σ carton weights)
  const kgPerItem = packKg > 0 ? packKg / pack : 0;                    // kg per single item
  let rep = null, area = -1;                                            // largest-footprint carton drives the fit
  for (const c of valid) { const a = (+c.l) * (+c.w); if (a > area) { area = a; rep = c; } }
  // a space takes the product when its cartons fit and one item isn't over the weight limit
  const takes = f => f.fits && !(kgPerItem > 0 && f.weightQty === 0);
  let storage = null, big = null, bigDims = null, pal = null;
  for (const [name, S] of storageSpaces()) {
    const f = spaceFit(rep, S, pack, N, kgPerItem);
    if (name === 'Pallet') pal = f;
    if (N > 0 && !storage && takes(f)) { storage = name; if (name !== 'Pallet') { big = f; bigDims = S; } }
  }
  const beyondPallet = N > 0 && storage !== 'Pallet';
  return { cbm, fits: pal.fits, palletQty: pal.volumeQty, volumeQty: pal.volumeQty,
           weightQty: pal.weightQty, effWeightQty: pal.effWeightQty, volWeight: pal.volWeight, kgPerItem,
           overweightPct: pal.overweightPct, maxKg: pal.maxKg, hasWeight: kgPerItem > 0,
           storage, beyondPallet, cartons: N, pack,
           // the bigger space it moved to (large pallet or stillage) — only when beyondPallet
           bigName: big ? storage : null, bigDims, bigQty: big ? big.volumeQty : 0,
           bigEffQty: big ? big.effWeightQty : 0, bigWeight: big ? big.volWeight : 0,
           bigOverPct: big ? big.overweightPct : 0, bigMaxKg: big ? big.maxKg : 0,
           // too big for every space: the only case that still needs a hand-entered qty
           oversize: N > 0 && !storage };
}
// The loading qty to use for warehouse spacing, given the weight-limit toggle.
function cartonLoadQty(m, weightLimited) {
  if (!m.storage) return null;                                         // too big for every space → manual
  if (m.beyondPallet) return (weightLimited && m.hasWeight) ? m.bigEffQty : m.bigQty;
  return (weightLimited && m.hasWeight) ? m.effWeightQty : m.volumeQty;
}
// The storage type to save for a product: what its cartons fit, except a line already
// kept in racking stays there when it fits a pallet (racking holds pallet-sized loads).
function cartonStorageType(m, sku) {
  if (!m.storage) return 'Stillage';                                   // oversize: hand-entered stillage qty
  return (m.storage === 'Pallet' && sku && sku.pallet_type === 'Racking') ? 'Racking' : m.storage;
}
// CBM chip — clickable like the cost chips; opens the carton editor. Provenance:
// 'calc' (from carton sizes), 'manual' (hand-set), else 'import'.
function cbmSrcTag(sku) { return sku.cbm_src === 'calc' ? 'calc' : sku.cbm_src === 'manual' ? 'manual' : 'import'; }
function cbmChip(sku) {
  const src = cbmSrcTag(sku);
  const lbl = { import: 'from the last import', manual: 'manually set', calc: 'calculated from carton sizes' }[src];
  const cc = src === 'calc' ? 'cc-calc' : src === 'manual' ? 'cc-manual' : 'cc-orig';
  const nC = cartonList(sku).length;
  const extra = nC ? ` · ${nC} carton${nC > 1 ? 's' : ''}${(+sku.pack_size > 1) ? ` · pack ${sku.pack_size}` : ''}` : '';
  const still = (sku.pallet_type === 'Stillage' || sku.pallet_type === 'Large Pallet') ? ' · ' + sku.pallet_type : '';
  return `<button class="cost-chip cbm-chip ${cc}" data-cbm-sku="${esc(sku.id)}" title="Item CBM (m³) — ${lbl}${extra}. Click to edit carton sizes &amp; pack.">CBM ${sku.cbm ? (+sku.cbm).toFixed(3) : '—'}${still}</button>`;
}
// ---- carton editor dialog ----
let CARTON_EDIT = null;
function openCartonDialog(id) {
  const sku = skuById.get(id); if (!sku) return;
  const cartons = cartonList(sku).map(c => ({ l: +c.l || '', w: +c.w || '', h: +c.h || '', kg: +c.kg || '' }));
  if (!cartons.length) cartons.push({ l: '', w: '', h: '', kg: '' });
  CARTON_EDIT = { id, code: sku.code, pack: +sku.pack_size || 1, cartons };
  document.getElementById('carton-title').textContent = `${sku.code} — ${sku.name || ''}`;
  document.getElementById('carton-pack').value = CARTON_EDIT.pack;
  document.getElementById('carton-weightlimit').checked = (sku.load_basis !== 'volume');   // default: weight-limited
  const P = palletDims();
  document.getElementById('carton-pallet-note').textContent = `Pallet space: ${P.l}×${P.w}×${P.h} cm, max ${P.maxKg} kg (edit in Settings → Capacity)`;
  const qtyInp = document.getElementById('carton-qty');
  qtyInp.value = (sku.fpq_src === 'manual' && sku.fpq) ? Math.round(sku.fpq) : '';
  document.getElementById('carton-msg').textContent = '';
  cartonRenderRows();
  document.getElementById('carton-dialog').showModal();
}
function cartonRenderRows() {
  const box = document.getElementById('carton-rows');
  box.innerHTML = CARTON_EDIT.cartons.map((c, i) => `<div class="carton-row" data-i="${i}">`
    + `<span class="carton-n">#${i + 1}</span>`
    + `<input type="number" class="carton-l" min="0" step="0.1" value="${c.l}" placeholder="L">`
    + `<input type="number" class="carton-w" min="0" step="0.1" value="${c.w}" placeholder="W">`
    + `<input type="number" class="carton-h" min="0" step="0.1" value="${c.h}" placeholder="H">`
    + `<input type="number" class="carton-kg" min="0" step="0.01" value="${c.kg}" placeholder="kg">`
    + `<button type="button" class="carton-del" data-i="${i}" title="Remove carton"${CARTON_EDIT.cartons.length > 1 ? '' : ' disabled'}>✕</button></div>`).join('');
  box.querySelectorAll('.carton-row input').forEach(inp => inp.addEventListener('input', cartonReadState));
  box.querySelectorAll('.carton-del').forEach(b => b.addEventListener('click', () => {
    CARTON_EDIT.cartons.splice(+b.dataset.i, 1); cartonRenderRows();
  }));
  cartonRecalc();
}
function cartonReadState() {
  CARTON_EDIT.pack = Math.max(1, parseInt(document.getElementById('carton-pack').value, 10) || 1);
  document.querySelectorAll('#carton-rows .carton-row').forEach(row => {
    const i = +row.dataset.i;
    CARTON_EDIT.cartons[i] = { l: parseFloat(row.querySelector('.carton-l').value) || 0,
      w: parseFloat(row.querySelector('.carton-w').value) || 0, h: parseFloat(row.querySelector('.carton-h').value) || 0,
      kg: parseFloat(row.querySelector('.carton-kg').value) || 0 };
  });
  cartonRecalc();
}
function cartonRecalc() {
  const m = cartonMetrics(CARTON_EDIT.cartons, CARTON_EDIT.pack);
  const out = document.getElementById('carton-calc');
  const wrap = document.getElementById('carton-qty-wrap');
  const lbl = document.getElementById('carton-qty-lbl');
  const qty = document.getElementById('carton-qty');
  const wlWrap = document.getElementById('carton-wl-wrap');
  const weightLimited = document.getElementById('carton-weightlimit').checked;
  if (m.cbm == null) {
    out.innerHTML = `<div class="muted-note">Enter at least one carton's dimensions to calculate CBM and loading.</div>`;
    wrap.hidden = true; wlWrap.hidden = true; return;
  }
  const cbmLine = `<div class="carton-cbm">Item CBM: <b>${m.cbm.toFixed(4)}</b> m³${m.hasWeight ? ` · item weight <b>${m.kgPerItem.toFixed(2)}</b> kg` : ''}</div>`;
  if (m.beyondPallet) {
    const SD = stillageDims(), LD = largePalletDims();
    if (m.oversize) {
      out.innerHTML = `<div class="carton-flag stillage">⚠ Too large for a pallet, the ${LD.l}×${LD.w}×${LD.h} cm large pallet <b>and</b> the ${SD.l}×${SD.w}×${SD.h} cm stillage — needs a hand-entered loading qty.</div>` + cbmLine;
      lbl.textContent = 'Stillage loading qty (units) *'; wrap.hidden = false; qty.placeholder = 'units per stillage'; wlWrap.hidden = true;
      return;
    }
    const unit = storageUnit(m.storage);
    const why = m.storage === 'Large Pallet' ? 'Too large for a pallet' : 'Too large for a pallet or a large pallet';
    let sl = `<div class="carton-flag stillage">${why} → flagged <b>${m.storage}</b>.</div>` + cbmLine
      + `<div class="carton-cbm">By volume: <b>${m.bigQty.toLocaleString()}</b> units/${unit}`;
    if (m.hasWeight) {
      sl += ` — weighs <b>${Math.round(m.bigWeight).toLocaleString()}</b> kg`;
      sl += m.bigOverPct > 0.5 ? ` <span class="carton-flag">(${m.bigOverPct.toFixed(0)}% over the ${m.bigMaxKg} kg limit)</span>` : ` (within the ${m.bigMaxKg} kg limit)`;
      sl += `</div><div class="carton-cbm">By weight limit: <b>${m.bigEffQty.toLocaleString()}</b> units/${unit}</div>`;
    } else {
      sl += `</div><div class="muted-note">Add carton weights to also cap loading by the ${unit} weight limit.</div>`;
    }
    const usedS = cartonLoadQty(m, weightLimited);
    sl += `<div class="carton-used">Used for spacing: <b>${usedS.toLocaleString()}</b> units/${unit} <span class="carton-basis">(${weightLimited && m.hasWeight ? 'weight-limited' : 'by volume'})</span></div>`;
    const skuS = skuById.get(CARTON_EDIT.id);
    const liveS = skuS && +skuS.fpq > 0 ? Math.round(skuS.fpq) : null;
    if (liveS && skuS.fpq_src !== 'calc') {
      const diff = usedS > 0 ? Math.round((usedS / liveS - 1) * 100) : 0;
      sl += `<div class="carton-live">In use now: <b>${liveS.toLocaleString()}</b> units/${storageUnit(skuS.pallet_type)} `
        + `<span class="carton-basis">(from the ${skuS.fpq_src === 'manual' ? 'manual entry' : skuS.fpq_src === 'pim' ? 'PIM export' : 'Excel import'})</span>`
        + (Math.abs(diff) >= 5 ? ` · calculated is <b>${diff > 0 ? '+' : ''}${diff}%</b>` : ` · calculated agrees`)
        + ` <button type="button" id="carton-keep" class="carton-keeplink" title="Keep ${liveS.toLocaleString()} units — saves the carton sizes without changing warehouse spacing">keep ${liveS.toLocaleString()}</button></div>`;
    }
    out.innerHTML = sl;
    { const kb = document.getElementById('carton-keep');
      if (kb) kb.addEventListener('click', () => { document.getElementById('carton-qty').value = liveS; }); }
    wlWrap.hidden = !m.hasWeight;
    lbl.textContent = 'Override loading qty (optional)'; wrap.hidden = false; qty.placeholder = String(usedS);
    return;
  }
  // both loading figures: by volume (dimensions) and by the weight cap
  let lines = cbmLine + `<div class="carton-cbm">By volume: <b>${m.volumeQty.toLocaleString()}</b> units/pallet`;
  if (m.hasWeight) {
    lines += ` — weighs <b>${Math.round(m.volWeight).toLocaleString()}</b> kg`;
    lines += m.overweightPct > 0.5 ? ` <span class="carton-flag">(${m.overweightPct.toFixed(0)}% over the ${m.maxKg} kg limit)</span>` : ` (within the ${m.maxKg} kg limit)`;
    lines += `</div><div class="carton-cbm">By weight limit: <b>${m.effWeightQty.toLocaleString()}</b> units/pallet</div>`;
  } else {
    lines += `</div><div class="muted-note">Add carton weights to also cap loading by the pallet weight limit.</div>`;
  }
  const used = cartonLoadQty(m, weightLimited);
  lines += `<div class="carton-used">Used for spacing: <b>${used.toLocaleString()}</b> units/pallet <span class="carton-basis">(${weightLimited && m.hasWeight ? 'weight-limited' : 'by volume'})</span></div>`;
  // What the warehouse graph uses RIGHT NOW. Until this product is saved from here its
  // spacing comes from the imported "Full Pallet Qty", which may disagree with the
  // calculation above — show both so the switch is a deliberate, informed one.
  const sku = skuById.get(CARTON_EDIT.id);
  const live = sku && +sku.fpq > 0 ? Math.round(sku.fpq) : null;
  if (live && sku.fpq_src !== 'calc') {
    const diff = used > 0 ? Math.round((used / live - 1) * 100) : 0;
    lines += `<div class="carton-live">In use now: <b>${live.toLocaleString()}</b> units/pallet `
      + `<span class="carton-basis">(from the ${sku.fpq_src === 'manual' ? 'manual entry' : sku.fpq_src === 'pim' ? 'PIM export' : 'Excel import'})</span>`
      + (Math.abs(diff) >= 5 ? ` · calculated is <b>${diff > 0 ? '+' : ''}${diff}%</b>` : ` · calculated agrees`)
      + ` <button type="button" id="carton-keep" class="carton-keeplink" title="Keep ${live.toLocaleString()} units/pallet — saves the carton sizes without changing warehouse spacing">keep ${live.toLocaleString()}</button></div>`;
  }
  out.innerHTML = lines;
  { const kb = document.getElementById('carton-keep');
    if (kb) kb.addEventListener('click', () => { document.getElementById('carton-qty').value = live; }); }
  wlWrap.hidden = !m.hasWeight;
  lbl.textContent = 'Override loading qty (optional)'; wrap.hidden = false; qty.placeholder = String(used);
}
async function submitCartons() {
  cartonReadState();
  const sku = skuById.get(CARTON_EDIT.id); if (!sku) return;
  const msg = document.getElementById('carton-msg');
  const cartons = CARTON_EDIT.cartons.filter(c => c.l > 0 && c.w > 0 && c.h > 0);
  if (!cartons.length) { msg.textContent = 'Enter at least one carton with L, W and H.'; return; }
  const m = cartonMetrics(cartons, CARTON_EDIT.pack);
  const weightLimited = document.getElementById('carton-weightlimit').checked;
  const raw = (document.getElementById('carton-qty').value || '').trim();
  const override = raw ? Math.max(1, Math.round(parseFloat(raw))) : null;
  const loadingQty = override != null ? override : cartonLoadQty(m, weightLimited);
  if (m.oversize && loadingQty == null) { msg.textContent = 'Enter the stillage loading qty.'; return; }
  const years = manualAspYears();
  const payload = { code: sku.code, cartons, packSize: CARTON_EDIT.pack, cbm: m.cbm,
    palletType: cartonStorageType(m, sku),
    fpq: loadingQty, fpqSrc: override != null ? 'manual' : 'calc', loadBasis: weightLimited ? 'weight' : 'volume', years };
  msg.textContent = 'Saving…';
  try {
    const r = await fetch('/api/apply-cartons', { method: 'POST', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify(payload) });
    const j = await r.json();
    if (!j.ok) { msg.textContent = j.error || 'Save failed.'; return; }
    applyCartonsToMemory(sku.code, payload);
    document.getElementById('carton-dialog').close();
    document.getElementById('save-status').textContent = `Carton details saved for ${sku.code} (${years.join(', ')})`;
  } catch (e) { msg.textContent = 'Error: ' + e.message; }
}
function applyCartonsToMemory(code, p) {
  for (const s of M.skus) if (s.code === code) {
    s.cartons = p.cartons; s.pack_size = p.packSize; s.load_basis = p.loadBasis;
    if (p.cbm != null) { s.cbm = p.cbm; s.cbm_src = 'calc'; }
    s.pallet_type = p.palletType; if (p.fpq != null) s.fpq = p.fpq; s.fpq_src = p.fpqSrc;
  }
  computeAll(); rerenderKeepingPlace();   // stay where the reader was in the grid
}

/* ------------- estimated future landed cost (mirrors the old Excel "Landed Costs" calc) ------- */
const LC_DEFAULTS = { container_rate: 3000, fx: 1.31, full_container_cbm: 67, inland_rate: 1100, duty_pct: 0 };
function landedCalc() { return Object.assign({}, LC_DEFAULTS, SETTINGS.landed_calc || {}); }
// Build a product's estimated landed cost (£/unit) from FOB + freight → £ → +duty → +inland haulage.
function estLanded(sku) {
  const cbm = +sku.cbm || 0;
  if (cbm <= 0) return null;                                     // needs the product's CBM
  const P = landedCalc();
  const qtyPer = P.full_container_cbm / cbm;                     // units per full container
  if (!(qtyPer > 0)) return null;
  const freightPerItem = P.container_rate / qtyPer;             // sea freight $/unit
  const fob = +sku.fob || 0;
  const cf = fob > 0 ? Math.round((fob + freightPerItem) * 100) / 100 : (+sku.landed || 0); // cost+freight ($, rounded like the Excel) — fall back to current landed £ if no FOB
  const gbp = cf / (P.fx > 0 ? P.fx : 1);                        // → £
  const inlandPerItem = P.inland_rate / qtyPer;                 // UK haulage £/unit
  const dutyPct = sku.duty_rate != null ? +sku.duty_rate : (+P.duty_pct || 0);  // per-product rate, else global default
  const est = gbp * (1 + dutyPct / 100) + inlandPerItem;
  const cur = +sku.landed || 0;
  return { est, qtyPer, freightPerItem, gbp, inlandPerItem, cur, dutyPct,
           diff: est - cur, diffPct: cur ? (est / cur - 1) * 100 : null };
}
function estLandedChip(sku) {
  const e = estLanded(sku);
  if (!e) return `<span class="est-chip est-na" title="Estimated landed cost needs the product's CBM">Est. landed n/a</span>`;
  const dir = e.diffPct == null ? '' : e.diffPct > 0.5 ? 'est-dearer' : e.diffPct < -0.5 ? 'est-cheaper' : '';
  const pct = e.diffPct == null ? '' : ` <span class="est-diff">(${e.diffPct >= 0 ? '+' : ''}${e.diffPct.toFixed(1)}%)</span>`;
  const tip = `Estimated future landed cost £${e.est.toFixed(2)} vs current £${e.cur.toFixed(2)} — `
    + `FOB $${(+sku.fob || 0).toFixed(2)} + freight $${e.freightPerItem.toFixed(2)}/unit ÷ FX = £${e.gbp.toFixed(2)}, `
    + `+${e.dutyPct}% duty, +£${e.inlandPerItem.toFixed(2)} inland (${Math.round(e.qtyPer)} units/container)`;
  return `<span class="est-chip ${dir}" title="${esc(tip)}">Est. landed £${e.est.toFixed(2)}${pct}</span>`;
}
const ASP_SRC_LABEL = { orig: 'not updated', upload: 'upload', manual: 'manual' };
// Bulk manual-price editor (Settings → Data): a filterable list of products with an
// editable ASP each, tagged by source so not-yet-updated products stand out.
function renderAspEditor() {
  const list = document.getElementById('asp-edit-list'); if (!list || !M) return;
  const q = (document.getElementById('asp-edit-search').value || '').toLowerCase().trim();
  const staleOnly = document.getElementById('asp-edit-stale-only').checked;
  const rows = M.skus.filter(s => {
    if (staleOnly && aspSrc(s) !== 'orig') return false;
    if (q && !((s.code || '').toLowerCase().includes(q) || (s.name || '').toLowerCase().includes(q))) return false;
    return true;
  }).sort((a, b) => (aspSrc(a) === 'orig' ? 0 : 1) - (aspSrc(b) === 'orig' ? 0 : 1) || a.code.localeCompare(b.code));
  const staleTotal = M.skus.filter(s => aspSrc(s) === 'orig').length;
  document.getElementById('asp-edit-count').textContent = `${staleTotal} not updated · ${rows.length} shown`;
  list.innerHTML = rows.map(s => {
    const src = aspSrc(s);
    const cur = +s.asp || 0;
    const prev = (s.asp_prev != null && +s.asp_prev > 0) ? +s.asp_prev : null;   // price before the last update
    const vpct = prev ? (cur - prev) / prev * 100 : null;
    return `<div class="asp-edit-row asp-${src}"><span class="aer-code">${esc(s.code)}</span>`
      + `<span class="aer-name">${esc(s.name || '')}</span>`
      + `<span class="aer-src" title="price source">${ASP_SRC_LABEL[src]}</span>`
      + `<span class="aer-prev" title="price before the last update">${prev != null ? '£' + prev.toFixed(2) : '—'}</span>`
      + `<span class="aer-var ${vpct == null ? '' : vpct >= 0 ? 'c-up' : 'c-down'}" data-prev="${prev != null ? prev : ''}" title="change from the previous price">${vpct == null ? '—' : (vpct >= 0 ? '+' : '') + vpct.toFixed(1) + '%'}</span>`
      + `<input class="aer-input" type="number" step="0.01" min="0" data-code="${esc(s.code)}" data-orig="${cur.toFixed(2)}" value="${cur.toFixed(2)}"></div>`;
  }).join('') || '<div class="muted-note">No products match.</div>';
  list.querySelectorAll('.aer-input').forEach(inp => inp.addEventListener('input', () => { updateManualAspButton(); updateAerVariance(inp); }));
  updateManualAspButton();
}
// Live-update one manual-editor row's variance cell as its price input changes.
function updateAerVariance(inp) {
  const row = inp.closest('.asp-edit-row'); if (!row) return;
  const cell = row.querySelector('.aer-var'); if (!cell) return;
  const prev = parseFloat(cell.dataset.prev), cur = parseFloat(inp.value);
  if (!isFinite(prev) || prev <= 0 || !isFinite(cur)) { cell.textContent = '—'; cell.className = 'aer-var'; return; }
  const v = (cur - prev) / prev * 100;
  cell.textContent = (v >= 0 ? '+' : '') + v.toFixed(1) + '%';
  cell.className = 'aer-var ' + (v >= 0 ? 'c-up' : 'c-down');
}
function collectManualAspChanges() {
  const out = {};
  document.querySelectorAll('#asp-edit-list .aer-input').forEach(inp => {
    const v = parseFloat(inp.value);
    if (isFinite(v) && v > 0 && Math.abs(v - parseFloat(inp.dataset.orig)) > 0.005) out[inp.dataset.code] = +v.toFixed(2);
  });
  return out;
}
function updateManualAspButton() {
  const n = Object.keys(collectManualAspChanges()).length;
  const btn = document.getElementById('btn-apply-manual-asp');
  if (!btn) return;
  btn.disabled = !n;
  btn.textContent = n ? `Apply ${n} manual price${n > 1 ? 's' : ''}` : 'Apply manual prices';
}
async function applyManualAsp() {
  const changes = collectManualAspChanges();
  const codes = Object.keys(changes);
  if (!codes.length) return;
  const years = manualAspYears();
  const status = document.getElementById('save-status');
  status.textContent = 'Saving prices…';
  try {
    const j = await postAsp(changes, years, 'manual');
    if (!j.ok) { status.textContent = ''; alert('Save failed: ' + (j.error || 'unknown')); return; }
    applyAspToMemory(changes, years, 'manual');
    renderAspEditor();   // refresh tags (now 'manual')
    status.textContent = `Set ${codes.length} manual price${codes.length > 1 ? 's' : ''} (${years.join(', ')})`;
  } catch (err) { status.textContent = ''; alert('Save error: ' + err.message); }
}

// Bulk manual-CBM editor (Settings → Data): mirrors the ASP editor. CBM has two
// provenance states — 'import' (from the workbook build) and 'manual' (hand-edited) —
// so you can see which m³/unit figures came straight from the last import.
const CBM_SRC_LABEL = { import: 'import', manual: 'manual' };
function cbmSrc(sku) { return (sku.cbm_src === 'manual' || sku.cbm_src === 'calc') ? 'manual' : 'import'; }
function postCbm(cbmMap, years) {
  return fetch('/api/apply-cbm', { method: 'POST', headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify({ cbm: cbmMap, years }) }).then(r => r.json());
}
// Mirror a CBM change into the in-memory loaded year (so it shows without a reload).
function applyCbmToMemory(cbmMap, years) {
  if (!years.includes(String(YEAR))) return 0;
  let n = 0;
  for (const s of M.skus) { const v = cbmMap[s.code]; if (v != null && v > 0) { s.cbm_prev = (+s.cbm || 0); s.cbm = v; s.cbm_src = 'manual'; n++; } }
  computeAll(); rerenderKeepingPlace();   // stay where the reader was in the grid
  return n;
}
function renderCbmEditor() {
  const list = document.getElementById('cbm-edit-list'); if (!list || !M) return;
  const q = (document.getElementById('cbm-edit-search').value || '').toLowerCase().trim();
  const manualOnly = document.getElementById('cbm-edit-manual-only').checked;
  const rows = M.skus.filter(s => {
    if (manualOnly && cbmSrc(s) !== 'manual') return false;
    if (q && !((s.code || '').toLowerCase().includes(q) || (s.name || '').toLowerCase().includes(q))) return false;
    return true;
  }).sort((a, b) => a.code.localeCompare(b.code));
  const manualTotal = M.skus.filter(s => cbmSrc(s) === 'manual').length;
  document.getElementById('cbm-edit-count').textContent = `${manualTotal} manually edited · ${rows.length} shown`;
  list.innerHTML = rows.map(s => {
    const src = cbmSrc(s);
    const tint = src === 'manual' ? 'asp-manual' : 'asp-upload';   // reuse the ASP editor tints
    const cur = +s.cbm || 0;
    const prev = (s.cbm_prev != null && +s.cbm_prev > 0) ? +s.cbm_prev : null;
    const vpct = prev ? (cur - prev) / prev * 100 : null;
    return `<div class="asp-edit-row ${tint}"><span class="aer-code">${esc(s.code)}</span>`
      + `<span class="aer-name">${esc(s.name || '')}</span>`
      + `<span class="aer-src" title="CBM source">${CBM_SRC_LABEL[src]}</span>`
      + `<span class="aer-prev" title="CBM before the last manual edit">${prev != null ? prev.toFixed(3) : '—'}</span>`
      + `<span class="aer-var ${vpct == null ? '' : vpct >= 0 ? 'c-up' : 'c-down'}" data-prev="${prev != null ? prev : ''}" title="change from the previous CBM">${vpct == null ? '—' : (vpct >= 0 ? '+' : '') + vpct.toFixed(1) + '%'}</span>`
      + `<input class="aer-input" type="number" step="0.001" min="0" data-code="${esc(s.code)}" data-orig="${cur.toFixed(3)}" value="${cur.toFixed(3)}"></div>`;
  }).join('') || '<div class="muted-note">No products match.</div>';
  list.querySelectorAll('.aer-input').forEach(inp => inp.addEventListener('input', () => { updateManualCbmButton(); updateAerVariance(inp); }));
  updateManualCbmButton();
}
function collectManualCbmChanges() {
  const out = {};
  document.querySelectorAll('#cbm-edit-list .aer-input').forEach(inp => {
    const v = parseFloat(inp.value);
    if (isFinite(v) && v > 0 && Math.abs(v - parseFloat(inp.dataset.orig)) > 0.0005) out[inp.dataset.code] = +v.toFixed(3);
  });
  return out;
}
function updateManualCbmButton() {
  const n = Object.keys(collectManualCbmChanges()).length;
  const btn = document.getElementById('btn-apply-manual-cbm');
  if (!btn) return;
  btn.disabled = !n;
  btn.textContent = n ? `Apply ${n} manual CBM${n > 1 ? 's' : ''}` : 'Apply manual CBM';
}
async function applyManualCbm() {
  const changes = collectManualCbmChanges();
  const codes = Object.keys(changes);
  if (!codes.length) return;
  const years = manualAspYears();
  const status = document.getElementById('save-status');
  status.textContent = 'Saving CBM…';
  try {
    const j = await postCbm(changes, years);
    if (!j.ok) { status.textContent = ''; alert('Save failed: ' + (j.error || 'unknown')); return; }
    applyCbmToMemory(changes, years);
    renderCbmEditor();   // refresh tags (now 'manual')
    status.textContent = `Set ${codes.length} manual CBM${codes.length > 1 ? 's' : ''} (${years.join(', ')})`;
  } catch (err) { status.textContent = ''; alert('Save error: ' + err.message); }
}

/* ---------------- Add a new product (Settings → Data) ----------------
   Builds a full SKU (+ supplier if new) in master.json for the current year and all
   later years, then reloads so the supplier appears in the sidebar and its product in
   the Plan grid. No sales history: ly/actual seed to zero, base_forecast to the annual
   figure spread by the season curve (see newProductProfile); costs/CBM/ASP tag as 'manual'. */
function openAddProductDialog() {
  if (!M) return;
  const dlg = document.getElementById('addprod-dialog');
  const sups = [...M.suppliers].sort((a, b) => a.name.localeCompare(b.name));
  document.getElementById('ap-supplier').innerHTML =
    sups.map(s => `<option value="${esc(s.name)}">${esc(titleCase(s.name))}</option>`).join('')
    + `<option value="__new__">➕ New supplier…</option>`;
  document.getElementById('ap-supplier').value =
    (currentSupplier && sups.some(s => s.name === currentSupplier)) ? currentSupplier : (sups[0] && sups[0].name) || '__new__';
  const cats = [...new Set(M.skus.map(s => s.category).filter(Boolean))].sort();
  document.getElementById('ap-cat-list').innerHTML = cats.map(c => `<option value="${esc(c)}"></option>`).join('');
  ['ap-code', 'ap-name', 'ap-fob', 'ap-landed', 'ap-asp', 'ap-cbm', 'ap-stock', 'ap-forecast', 'ap-fpq',
   'ap-image', 'ap-category', 'ap-sup-name', 'ap-sup-origin', 'ap-sup-port', 'ap-sup-contact', 'ap-sup-email',
   'ap-sup-number'].forEach(id => { const e = document.getElementById(id); if (e) e.value = ''; });
  // season + category stick between entries (like the supplier) — several new products
  // for one supplier are usually the same season and category
  const seasonSel = document.getElementById('ap-season');
  const lastSeason = loadPref('tp_ap_season', 'Continuity');
  seasonSel.value = [...seasonSel.options].some(o => o.value === lastSeason) ? lastSeason : 'Continuity';
  document.getElementById('ap-category').value = loadPref('tp_ap_category', '') || '';
  document.getElementById('ap-status').value = 'Live';
  document.getElementById('ap-npd').checked = true;   // on by default every time the form opens
  document.getElementById('ap-pallet').value = '';
  document.getElementById('ap-msg').textContent = '';
  apForecastNote();
  apCartonReset();
  apToggleNewSupplier();
  dlg.showModal();
}
function apToggleNewSupplier() {
  document.getElementById('ap-newsup').hidden = document.getElementById('ap-supplier').value !== '__new__';
}
// ---- carton mini-editor embedded in the Add-product form (auto-fills the CBM field) ----
let AP_CARTONS = [], AP_CBM_MANUAL = false, AP_FPQ_MANUAL = false, AP_PALLET_MANUAL = false;
function apCartonReset() {
  AP_CARTONS = [{ l: '', w: '', h: '', kg: '' }];
  AP_CBM_MANUAL = false; AP_FPQ_MANUAL = false; AP_PALLET_MANUAL = false;
  document.getElementById('ap-pack').value = 1;
  document.getElementById('ap-weightlimit').checked = true;
  apCartonRender();
}
function apCartonRender() {
  const box = document.getElementById('ap-cartons');
  box.innerHTML = AP_CARTONS.map((c, i) => `<div class="carton-row" data-i="${i}">`
    + `<span class="carton-n">#${i + 1}</span>`
    + `<input type="number" class="apc-l" min="0" step="0.1" value="${c.l}" placeholder="L">`
    + `<input type="number" class="apc-w" min="0" step="0.1" value="${c.w}" placeholder="W">`
    + `<input type="number" class="apc-h" min="0" step="0.1" value="${c.h}" placeholder="H">`
    + `<input type="number" class="apc-kg" min="0" step="0.01" value="${c.kg}" placeholder="kg">`
    + `<button type="button" class="carton-del" data-i="${i}"${AP_CARTONS.length > 1 ? '' : ' disabled'}>✕</button></div>`).join('');
  box.querySelectorAll('input').forEach(inp => inp.addEventListener('input', apCartonRead));
  box.querySelectorAll('.carton-del').forEach(b => b.addEventListener('click', () => { AP_CARTONS.splice(+b.dataset.i, 1); apCartonRender(); }));
  apCartonRecalc();
}
function apCartonRead() {
  document.querySelectorAll('#ap-cartons .carton-row').forEach(row => {
    const i = +row.dataset.i;
    AP_CARTONS[i] = { l: parseFloat(row.querySelector('.apc-l').value) || 0, w: parseFloat(row.querySelector('.apc-w').value) || 0,
      h: parseFloat(row.querySelector('.apc-h').value) || 0, kg: parseFloat(row.querySelector('.apc-kg').value) || 0 };
  });
  AP_CBM_MANUAL = false;   // a carton change re-derives CBM
  apCartonRecalc();
}
function apCartonMetrics() { return cartonMetrics(AP_CARTONS, Math.max(1, parseInt(document.getElementById('ap-pack').value, 10) || 1)); }
// Keeps CBM, Units per pallet and Pallet type in step with the carton entries. Each of
// the three is auto-filled until the user types in it themselves, after which their
// value wins (the *_MANUAL flags). A product too big for a pallet flips to Stillage,
// where no loading qty can be derived — so the field turns into a required entry.
function apCartonRecalc() {
  const m = apCartonMetrics();
  const out = document.getElementById('ap-carton-calc');
  const weightLimited = document.getElementById('ap-weightlimit').checked;
  const fpqEl = document.getElementById('ap-fpq'), palEl = document.getElementById('ap-pallet');
  const fpqLbl = document.getElementById('ap-fpq-lbl'), fpqNote = document.getElementById('ap-fpq-note');
  const palNote = document.getElementById('ap-pallet-note');
  if (m.cbm == null) {                       // no dimensions yet → nothing to derive
    out.innerHTML = `<span class="muted-note">Optional — add carton sizes to auto-calculate CBM, pallet loading and pallet type.</span>`;
    fpqLbl.textContent = 'Units per pallet'; fpqNote.textContent = 'optional';
    fpqEl.classList.remove('ap-need'); palNote.textContent = '';
    return;
  }
  if (!AP_CBM_MANUAL) document.getElementById('ap-cbm').value = m.cbm.toFixed(4);   // auto-fill CBM (still editable)
  if (m.beyondPallet) {
    if (!AP_PALLET_MANUAL) palEl.value = m.storage || 'Stillage';
    palNote.textContent = 'auto: too big for a pallet';
    const PD = palletDims(), LD = largePalletDims(), SD = stillageDims();
    if (m.oversize) {                        // too big for every space → a figure has to be typed
      fpqLbl.textContent = 'Units per stillage *';
      fpqNote.textContent = 'enter this — too big for any space to calculate';
      fpqEl.placeholder = 'units per stillage';
      fpqEl.classList.toggle('ap-need', !(parseFloat(fpqEl.value) > 0));
      out.innerHTML = `<span class="carton-flag">⚠ ${m.cartons > 1 ? 'A carton is' : 'The carton is'} too big for the ${PD.l}×${PD.w}×${PD.h} cm pallet, the ${LD.l}×${LD.w}×${LD.h} cm large pallet <b>and</b> the ${SD.l}×${SD.w}×${SD.h} cm stillage. Enter how many units fit.</span> · CBM <b>${m.cbm.toFixed(4)}</b>`;
      return;
    }
    const usedS = cartonLoadQty(m, weightLimited), unit = storageUnit(m.storage);
    fpqLbl.textContent = `Units per ${unit}`;
    fpqNote.textContent = AP_FPQ_MANUAL ? 'your figure — clear it to go back to auto' : 'auto from cartons — editable';
    fpqEl.classList.remove('ap-need');
    fpqEl.placeholder = String(usedS);
    if (!AP_FPQ_MANUAL) fpqEl.value = usedS;
    let ss = `Too big for a pallet → <b>${m.storage}</b> · CBM <b>${m.cbm.toFixed(4)}</b> m³ · volume <b>${m.bigQty}</b>/${unit}`;
    if (m.hasWeight) ss += ` (${Math.round(m.bigWeight)} kg${m.bigOverPct > 0.5 ? `, <span class="carton-flag">${m.bigOverPct.toFixed(0)}% over</span>` : ''}) · weight-limit <b>${m.bigEffQty}</b>/${unit}`;
    ss += ` · using <b>${usedS}</b>/${unit}`;
    out.innerHTML = ss;
    return;
  }
  const used = cartonLoadQty(m, weightLimited);
  if (!AP_PALLET_MANUAL && palEl.value !== 'Racking') palEl.value = 'Pallet';
  palNote.textContent = AP_PALLET_MANUAL ? '' : 'auto from cartons';
  fpqLbl.textContent = 'Units per pallet';
  fpqNote.textContent = AP_FPQ_MANUAL ? 'your figure — clear it to go back to auto' : 'auto from cartons — editable';
  fpqEl.classList.remove('ap-need');
  fpqEl.placeholder = String(used);
  if (!AP_FPQ_MANUAL) fpqEl.value = used;
  let s = `CBM <b>${m.cbm.toFixed(4)}</b> m³ · volume <b>${m.volumeQty}</b>/pallet`;
  if (m.hasWeight) s += ` (${Math.round(m.volWeight)} kg${m.overweightPct > 0.5 ? `, <span class="carton-flag">${m.overweightPct.toFixed(0)}% over</span>` : ''}) · weight-limit <b>${m.effWeightQty}</b>/pallet`;
  s += ` · using <b>${used}</b>/pallet`;
  out.innerHTML = s;
}
// Weekly shape to spread a new product's ANNUAL forecast over the 53 weeks. A new line
// has no sales history of its own, so we use the same baseline curve the forecast model
// would give it: the calibrated season+category group curve (Summer/Winter land their
// units in the right part of the year), and a flat line for continuity — which really
// is the same units every week. Returns a mean-1 profile, so the annual total is kept.
function newProductProfile(season, category) {
  if (!M || /continu/i.test(season || '')) return FLAT.slice();
  ensureCalib();
  return groupProfile({ season: season || '', category: category || null });
}
function apSpreadForecast(annual, season, category) {
  if (!(annual > 0)) return null;
  const prof = newProductProfile(season, category);
  return prof.map(v => +((annual / WEEKS) * v).toFixed(4));
}
// Live hint under the annual-forecast field: shows how the units will be spread.
function apForecastNote() {
  const el = document.getElementById('ap-fc-note');
  if (!el) return;
  const annual = parseFloat(document.getElementById('ap-forecast').value);
  const season = document.getElementById('ap-season').value;
  const cat = (document.getElementById('ap-category').value || '').trim();
  if (!(annual > 0)) { el.textContent = ''; return; }
  const bf = apSpreadForecast(annual, season, cat);
  if (/continu/i.test(season)) { el.textContent = `≈ ${(annual / WEEKS).toFixed(1)} units every week`; return; }
  const pk = peakWeek(bf);
  el.textContent = `spread by the ${season} curve — peaks wk ${pk} at ~${Math.round(bf[pk - 1])}/wk`;
}
async function submitAddProduct() {
  const val = id => (document.getElementById(id).value || '').trim();
  const numv = id => { const n = parseFloat(val(id).replace(/[^0-9.\-]/g, '')); return isFinite(n) ? n : null; };
  const msg = document.getElementById('ap-msg');
  const code = val('ap-code'), name = val('ap-name');
  if (!code || !name) { msg.textContent = 'Product code and name are required.'; return; }
  let supplier = document.getElementById('ap-supplier').value;
  const newSup = {};
  if (supplier === '__new__') {
    supplier = val('ap-sup-name');
    if (!supplier) { msg.textContent = 'Enter the new supplier name.'; return; }
    newSup.origin = val('ap-sup-origin'); newSup.port = val('ap-sup-port');
    newSup.contact = val('ap-sup-contact'); newSup.email = val('ap-sup-email');
    const sn = parseInt(val('ap-sup-number'), 10); if (isFinite(sn)) newSup.number = sn;
  }
  const years = manualAspYears();
  // carton data (optional): derives CBM + pallet/stillage loading, and the pack size
  const cartons = AP_CARTONS.filter(c => c.l > 0 && c.w > 0 && c.h > 0);
  const pack = Math.max(1, parseInt(val('ap-pack'), 10) || 1);
  const weightLimited = document.getElementById('ap-weightlimit').checked;
  const cm = cartons.length ? cartonMetrics(cartons, pack) : null;
  // Only a product too big even for a stillage has no derivable loading qty; anything
  // that fits one is now estimated from the stillage dimensions like a pallet line is.
  if (cm && cm.oversize && !(numv('ap-fpq') > 0)) {
    const el = document.getElementById('ap-fpq');
    el.classList.add('ap-need'); el.focus();
    msg.textContent = 'This product is too big for a pallet or a stillage — enter how many units fit.';
    return;
  }
  const cbmField = numv('ap-cbm');
  const payload = {
    code, name, supplier,
    season: val('ap-season') || 'No Defined Season', category: val('ap-category'),
    status: val('ap-status') || 'Live',
    fob: numv('ap-fob'), landed: numv('ap-landed'), asp: numv('ap-asp'),
    cbm: cbmField != null ? cbmField : (cm ? cm.cbm : null),
    stock_now: numv('ap-stock') || 0, annualForecast: numv('ap-forecast') || 0,
    // weekly split of the annual figure, shaped by the product's season (flat for continuity)
    baseForecast: apSpreadForecast(numv('ap-forecast') || 0, val('ap-season'), val('ap-category')),
    fpq: numv('ap-fpq') != null ? numv('ap-fpq') : (cm ? cartonLoadQty(cm, weightLimited) : null),
    palletType: val('ap-pallet') || (cm ? cartonStorageType(cm, null) : ''),
    image: val('ap-image'),
    cartons, packSize: pack, loadBasis: weightLimited ? 'weight' : 'volume',
    npd: document.getElementById('ap-npd').checked,   // tags its first plan year
    newSupplier: newSup, years,
  };
  msg.textContent = 'Adding…';
  try {
    const r = await fetch('/api/add-product', { method: 'POST', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify(payload) });
    const j = await r.json();
    if (!j.ok) { msg.textContent = j.error || 'Could not add the product.'; return; }
    document.getElementById('addprod-dialog').close();
    document.getElementById('settings-dialog').close();
    currentSupplier = supplier;                       // focus the (possibly new) supplier
    try { localStorage.setItem('tp_supplier', supplier); } catch {}
    savePref('tp_ap_season', payload.season);         // pre-fill the next entry
    savePref('tp_ap_category', payload.category || '');
    await loadYear(YEAR);                             // reload so the SKU + supplier show up
    setView('plan');
    document.getElementById('save-status').textContent = `Added ${code} (${supplier.slice(0, 20)}) to ${years.join(', ')}`;
  } catch (e) { msg.textContent = 'Error: ' + e.message; }
}

/* ---------------- per-supplier Excel form export / import ---------------- */
async function exportSupplier(name) {
  // Always flush first so the server has the latest orders AND the current
  // proposed-rebuy layer on disk (proposed.json) — the proposal layer is built
  // in memory at year-load without marking dirty, so a conditional flush would
  // skip it and the exported form would omit every suggested order.
  await saveNow();
  const a = document.createElement('a');
  a.href = '/api/export-supplier?year=' + encodeURIComponent(YEAR) + '&name=' + encodeURIComponent(name);
  document.body.appendChild(a);
  a.click();
  a.remove();
  document.getElementById('save-status').textContent = 'Exported ' + name.slice(0, 22);
}

// Export several suppliers at once: one form each, bundled into a single .zip so
// the browser does one download instead of one prompt per supplier.
function openExportDialog() {
  const dlg = document.getElementById('export-dialog');
  document.getElementById('ex-year').textContent = YEAR;
  const list = document.getElementById('ex-list');
  list.innerHTML = M.suppliers.map(s =>
    `<label class="ex-item"><input type="checkbox" value="${esc(s.name)}"${s.name === currentSupplier ? ' checked' : ''}><span>${esc(titleCase(s.name))}</span></label>`).join('');
  const go = document.getElementById('ex-go');
  const upd = () => {
    const n = list.querySelectorAll('input:checked').length;
    document.getElementById('ex-count').textContent = `${n} selected`;
    go.textContent = n ? `Export ${n} supplier${n > 1 ? 's' : ''}` : 'Export';
    go.disabled = !n;
  };
  list.oninput = upd;
  document.getElementById('ex-search').oninput = e => {
    const q = e.target.value.toLowerCase();
    list.querySelectorAll('.ex-item').forEach(it => { it.style.display = it.textContent.toLowerCase().includes(q) ? '' : 'none'; });
  };
  document.getElementById('ex-all').onclick = () =>
    { list.querySelectorAll('.ex-item').forEach(it => { if (it.style.display !== 'none') it.querySelector('input').checked = true; }); upd(); };
  document.getElementById('ex-none').onclick = () =>
    { list.querySelectorAll('input').forEach(i => { i.checked = false; }); upd(); };
  document.getElementById('ex-cancel').onclick = () => dlg.close();
  go.onclick = async () => {
    const names = [...list.querySelectorAll('input:checked')].map(i => i.value);
    dlg.close();
    await exportSuppliersZip(names);
  };
  upd();
  dlg.showModal();
}
// True if any of the supplier's SKUs has a planned order (committed + proposed) —
// i.e. the export form would actually contain a week of orders.
function supplierHasOrders(name) {
  for (const sku of M.skus) {
    if (sku.supplier !== name) continue;
    if (combinedOrder(sku.id).some(v => v)) return true;
  }
  return false;
}
function showNotice(title, html) {
  document.getElementById('notice-title').textContent = title;
  document.getElementById('notice-body').innerHTML = html;
  document.getElementById('notice-dialog').showModal();
}
function skippedNoticeHtml(skipped) {
  return `<p>${skipped.length} supplier${skipped.length > 1 ? 's were' : ' was'} skipped — no orders planned for ${YEAR}:</p>
    <ul class="notice-list">${skipped.map(n => `<li>${esc(titleCase(n))}</li>`).join('')}</ul>`;
}
async function exportSuppliersZip(names) {
  if (!names || !names.length) return;
  // skip suppliers with nothing planned, and tell the user which were left out
  const withOrders = [], skipped = [];
  for (const n of names) (supplierHasOrders(n) ? withOrders : skipped).push(n);
  if (!withOrders.length) {
    showNotice('Nothing to export',
      `None of the selected suppliers have any orders planned for ${YEAR}, so no forms were created.` + skippedNoticeHtml(skipped));
    document.getElementById('save-status').textContent = 'Export skipped — no planned orders';
    return;
  }
  const note = () => { if (skipped.length) showNotice('Some suppliers skipped', skippedNoticeHtml(skipped)); };
  if (withOrders.length === 1) { await exportSupplier(withOrders[0]); note(); return; }   // single → plain .xlsx
  const status = document.getElementById('save-status');
  status.textContent = `Exporting ${withOrders.length} forms…`;
  await saveNow();                       // flush orders + proposed so every form is current
  try {
    const r = await fetch('/api/export-suppliers?year=' + encodeURIComponent(YEAR),
      { method: 'POST', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify({ names: withOrders }) });
    if (!r.ok) throw new Error('server ' + r.status);
    const blob = await r.blob();
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url; a.download = `${YEAR} Order Planning forms.zip`;
    document.body.appendChild(a); a.click(); a.remove();
    setTimeout(() => URL.revokeObjectURL(url), 4000);
    status.textContent = `Exported ${withOrders.length} forms (.zip)` + (skipped.length ? `, ${skipped.length} skipped` : '');
    note();
  } catch (err) {
    status.textContent = 'Export failed!';
    alert('Export failed: ' + err.message);
  }
}
async function importSupplier(e, name) {
  const file = e.target.files[0];
  e.target.value = '';
  if (!file) return;
  if (!confirm(`Import "${file.name}"?\n\nThis confirms ${name}'s orders from the form: each product's Order Forecast is set to match the file exactly (committed + any proposed rebuys you exported and edited), and any week 0/blank in the form becomes blank. ${titleCase(name)}'s proposed suggestions are cleared (they are now committed) — no new ones are generated unless you click Run rebuy. Other suppliers are untouched.`))
    return;
  const status = document.getElementById('save-status');
  status.textContent = 'Importing…';
  try {
    const buf = await file.arrayBuffer();
    const r = await fetch('/api/import-supplier?year=' + encodeURIComponent(YEAR) + '&name=' + encodeURIComponent(name), { method: 'POST', body: buf });
    const j = await r.json();
    if (!j.ok) { status.textContent = ''; alert('Import failed: ' + (j.error || 'unknown error')); return; }
    const data = await (await fetch('/api/data?year=' + encodeURIComponent(YEAR))).json();
    ORDERS = data.orders || {};
    for (const sku of M.skus) if (!ORDERS[sku.id]) ORDERS[sku.id] = zeros();
    // the form's quantities are now COMMITTED, so this supplier's old suggestions would
    // double-count — clear just those, and leave every other supplier exactly as-is
    clearProposed(name); computeAll(); markDirty(); renderSidebar(); setView('plan');
    status.textContent = 'Imported ' + new Date().toLocaleTimeString('en-GB', { hour: '2-digit', minute: '2-digit' });
    let msg = `Imported from ${file.name}\n\nUpdated ${j.updated} product${j.updated !== 1 ? 's' : ''} across ${j.weeks.length} week${j.weeks.length !== 1 ? 's' : ''} (${(j.total_units || 0).toLocaleString()} units in the form).`;
    if (j.unmatched && j.unmatched.length)
      msg += `\n\n${j.unmatched.length} code(s) not found for this supplier and skipped:\n${j.unmatched.slice(0, 20).join(', ')}`;
    alert(msg);
  } catch (err) {
    status.textContent = '';
    alert('Import error: ' + err.message);
  }
}

/* ---------------- export ---------------- */
function exportCsv() {
  const head = ['SKU', 'Supplier', 'Product'];
  for (let w = 1; w <= WEEKS; w++) head.push('W' + w);
  head.push('Total');
  const lines = [head.join(',')];
  for (const sku of M.skus) {
    const ord = ORDERS[sku.id] || zeros();
    const tot = ord.reduce((a, b) => a + b, 0);
    if (!tot) continue;
    const q = s => '"' + String(s ?? '').replace(/"/g, '""') + '"';
    lines.push([q(sku.code), q(sku.supplier), q(sku.name), ...ord.map(v => v || ''), tot].join(','));
  }
  const blob = new Blob([lines.join('\r\n')], { type: 'text/csv' });
  const a = document.createElement('a');
  a.href = URL.createObjectURL(blob);
  a.download = `tradeplan-orders-${YEAR}.csv`;
  a.click();
}
/* ---- weekly sales-unit forecast export (SKU + W1..W53) ----
   Two versions, because they answer different questions:
     demand     — every forecast unit, whether or not stock covers it. What the line
                  would sell given supply; the basis for buying decisions.
     achievable — the units actually behind the plan's Sales Value row: banked actuals
                  for the weeks already traded, then the forecast capped at the stock
                  projected to be on hand. A line that runs out contributes nothing
                  after that point, exactly as its £ value shows.
   Both use the client-computed forecast, so both reflect the multiplier and the
   seasonality / target mode.
   Not Live lines are discontinued — never rebought — so there is no "demand given
   supply" to speak of: in BOTH versions their current and future weeks are capped at
   the stock actually held (a Not Live line with no stock forecasts 0). */
const FCEXP_MODES = {
  demand: { sheet: 'Sales Unit Forecast', file: 'Sales Unit Forecast' },
  achievable: { sheet: 'Achievable Forecast', file: 'Sales Unit Forecast (achievable)' },
};
// The weekly series for one product under the chosen mode.
function fcExportSeries(sku, mode) {
  const r = RES.get(sku.id) || {};
  const fc = r.forecast || [];
  if (!r.stock) return fc;
  const cur = SETTINGS.current_week;
  // the stock cap mirrors computeSku's `value` row exactly, minus the × ASP: the stock
  // row lags a week, so a line sells down exactly the stock it holds, then nothing
  const cap = (v, w) => Math.min(v, r.stock[w]);
  if (mode === 'achievable') return fc.map((v, w) => (w + 1) < cur ? (sku.actual[w] || 0) : cap(v, w));
  if (sku.status === 'Not Live') return fc.map((v, w) => (w + 1) < cur ? v : cap(v, w));
  return fc;
}
// Weekly stock level per product (SKU + W1..W53), plus two counts of weeks at zero.
// Uses the same stock series the plan's "Stock Closing" row shows: measured history up
// to the current week, the plan's projection from there on.
// Carton data per product (Warehouse tab): the carton sizes and the storage type + maximum
// load quantity the plan uses for warehouse spacing, plus what the carton sizes work out to
// against the current pallet / stillage dimensions — so a figure that's drifted shows up.
// Every product in the year (delisted Graveyard lines excepted), not just those in stock.
async function exportCartons() {
  const rows = M.skus.filter(s => !isRemoved(s)).map(sku => {
    const cartons = cartonList(sku).filter(c => +c.l > 0 && +c.w > 0 && +c.h > 0)
      .map(c => ({ l: +c.l, w: +c.w, h: +c.h, kg: +c.kg || null }));
    const pack = Math.max(1, Math.round(+sku.pack_size || 1));
    const weightLimited = sku.load_basis !== 'volume';          // the carton editor's default
    let calcType = '', calcQty = null, kgItem = null;
    if (cartons.length) {
      const m = cartonMetrics(cartons, pack);
      calcType = m.oversize ? 'Too big for a stillage' : cartonStorageType(m, sku);
      calcQty = cartonLoadQty(m, weightLimited);
      kgItem = m.hasWeight ? +m.kgPerItem.toFixed(3) : null;
    }
    return { code: sku.code, name: sku.name || '', supplier: sku.supplier || '', status: sku.status || '',
      category: sku.category || '', pack, cartons, cbm: +sku.cbm || null, cbmSrc: cbmSrcTag(sku), kgItem,
      loadBasis: !cartons.length ? '' : !weightLimited ? 'Carton volume' : (kgItem ? 'Weight-limited' : 'Carton volume (no weights)'),
      storage: sku.pallet_type || '', maxQty: +sku.fpq || null,
      maxQtySrc: sku.fpq_src === 'calc' ? 'from cartons' : sku.fpq_src === 'manual' ? 'manual' : sku.fpq_src === 'pim' ? 'PIM export' : (+sku.fpq ? 'import' : ''),
      calcType, calcQty };
  });
  const status = document.getElementById('save-status');
  status.textContent = 'Building carton workbook…';
  try {
    const r = await fetch('/api/export-cartons?year=' + encodeURIComponent(YEAR),
      { method: 'POST', headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ rows, pallet: palletDims(), stillage: stillageDims() }) });
    if (!r.ok) throw new Error('server ' + r.status);
    const blob = await r.blob();
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url; a.download = `${YEAR} Carton Data.xlsx`;
    document.body.appendChild(a); a.click(); a.remove();
    setTimeout(() => URL.revokeObjectURL(url), 4000);
    status.textContent = `Exported carton data (${rows.length} products)`;
  } catch (e) { status.textContent = 'Export failed!'; alert('Carton export failed: ' + e.message); }
}
/* ---- Marketing export (Plan header "Marketing xlsx") ----
   Everything a colleague needs to drop the plan into their own (Excel) marketing plan, for
   this year and every later plan year: one row per product per year (attributes, prices,
   stock, next arrival) and one row per product per week (forecast or budget units, actual,
   LY, sales £, arrivals, closing stock, cover). Each year is computed exactly as the Plan
   shows it (withYearLoaded for the years not open), then the server builds the workbook.
   Sent as arrays per product to keep the request small; the server writes the long rows. */
function mktYearRec() {
  const cur = SETTINGS.current_week, bnd = ((M && +M.data_week) || cur) - 1, bud = budgetActive();
  const r1 = v => Math.round(v || 0), r2 = v => Math.round((v || 0) * 100) / 100;
  const products = M.skus.map(sku => {
    const com = ORDERS[sku.id] || EMPTY53, prop = (PROPOSED && PROPOSED.get(sku.id)) || EMPTY53;
    const r = computeSku(sku, combinedOrder(sku.id));          // the Plan's view: committed + proposed rebuys
    const rc = computeSku(sku);                                // committed orders only
    const ls = poLinesFor(sku.code).filter(l => l.week >= cur).sort((a, b) => a.week - b.week || (a.date < b.date ? -1 : 1));
    const nx = ls[0] || null, ci = Math.max(0, Math.min(WEEKS - 1, cur - 1));
    return {
      code: sku.code, name: sku.name || '', supplier: sku.supplier || '', category: sku.category || '',
      season: sku.season || '', status: sku.status || '', npd: isNpd(sku), buyer: sku.buyer || '',
      asp: r2(sku.asp), fob: r2(sku.fob), landed: r2(sku.landed), pack: sku.pack_size || null, cbm: sku.cbm || null,
      stockNow: r1(sku.stock_now), onOrder: sku.os_purchases != null ? r1(sku.os_purchases) : null,
      nPo: new Set(ls.map(l => l.po)).size,
      next: nx ? { date: nx.date || '', week: nx.week, basis: nx.booked ? 'Booked' : 'PO due', po: nx.po, qty: r1(nx.qty) } : null,
      coverNow: r2(r.cover[ci]),
      fc: r.forecast.map(r1), act: (r.actual || EMPTY53).map((v, w) => w < bnd ? r1(v) : null),
      ly: (r.ly || EMPTY53).map(r1), sold: r.sold.map(r1), value: r.value.map(r2),
      com: Array.from({ length: WEEKS }, (_, w) => r1(com[w])), prop: Array.from({ length: WEEKS }, (_, w) => r1(prop[w])),
      stock: r.stock.map(r1), stockCom: rc.stock.map(r1), cover: r.cover.map(v => Math.round(v * 10) / 10),
    };
  });
  const lyFc = Array.from({ length: WEEKS }, (_, w) => lyIsForecast(w));
  const b = bud && budgetMap();
  return { year: YEAR, week1: M.week1_start, currentWeek: cur, dataWeeks: bnd, lyFc,
           basis: bud ? `Budget units (W${b.first}–W${b.last}; plan forecast outside those weeks)` : 'Plan forecast',
           products };
}
async function exportMarketing() {
  const btn = document.getElementById('btn-export-mkt'), status = document.getElementById('save-status');
  if (saveTimer) await saveNow();
  const years = YEARS.filter(y => +y >= new Date().getFullYear());   // this calendar year and every later plan year
  if (btn) btn.disabled = true;
  try {
    const out = [];
    for (const y of years) {
      if (status) status.textContent = `Marketing export: working out ${y}…`;
      const rec = y === YEAR ? mktYearRec() : await withYearLoaded(y, mktYearRec);
      if (rec) out.push(rec); else throw new Error(`couldn't work out ${y}`);
    }
    if (status) status.textContent = 'Marketing export: building the workbook…';
    const r = await fetch('/api/export-marketing', { method: 'POST', headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ years: out, openYear: YEAR, budgetOn: budgetActive() }) });
    if (!r.ok) throw new Error('server ' + r.status);
    const blob = await r.blob();
    const d = new Date(), dd = `${String(d.getDate()).padStart(2, '0')}-${String(d.getMonth() + 1).padStart(2, '0')}-${String(d.getFullYear()).slice(2)}`;
    const url = URL.createObjectURL(blob), a = document.createElement('a');
    a.href = url; a.download = `Tradeplan Marketing Export ${years[0]}${years.length > 1 ? '-' + years[years.length - 1] : ''} ${dd}.xlsx`;
    document.body.appendChild(a); a.click(); a.remove();
    setTimeout(() => URL.revokeObjectURL(url), 4000);
    if (status) status.textContent = `Marketing export ready (${(blob.size / 1048576).toFixed(1)} MB)`;
  } catch (e) { if (status) status.textContent = 'Export failed!'; alert('Marketing export failed: ' + e.message); }
  finally { if (btn) btn.disabled = false; }
}
async function exportStock() {
  const rows = M.skus.map(sku => ({ code: sku.code, status: sku.status || '',
    stock: (RES.get(sku.id) || {}).stock || [] }));
  const status = document.getElementById('save-status');
  status.textContent = 'Building stock workbook…';
  try {
    const r = await fetch('/api/export-stock?year=' + encodeURIComponent(YEAR),
      { method: 'POST', headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ rows, week1: M.week1_start, currentWeek: SETTINGS.current_week }) });
    if (!r.ok) throw new Error('server ' + r.status);
    const blob = await r.blob();
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url; a.download = `${YEAR} Weekly Stock Levels.xlsx`;
    document.body.appendChild(a); a.click(); a.remove();
    setTimeout(() => URL.revokeObjectURL(url), 4000);
    status.textContent = 'Exported weekly stock levels';
  } catch (e) { status.textContent = 'Export failed!'; alert('Stock export failed: ' + e.message); }
}
function openForecastExportDialog() {
  const dlg = document.getElementById('fcexp-dialog');
  const saved = SETTINGS.fc_export_mode === 'achievable' ? 'achievable' : 'demand';
  dlg.querySelectorAll('input[name="fcexp-mode"]').forEach(i => { i.checked = i.value === saved; });
  // what the two versions actually differ by, split into its two causes, so the
  // choice is informed and the actuals swap isn't a surprise in the numbers
  const cur = SETTINGS.current_week;
  let demand = 0, ach = 0, capped = 0, banked = 0, nlUnits = 0, nlLines = 0;
  for (const sku of M.skus) {
    const r = RES.get(sku.id) || {};
    if (!r.forecast || !r.stock) continue;
    const d = fcExportSeries(sku, 'demand'), a = fcExportSeries(sku, 'achievable');
    for (let w = 0; w < WEEKS; w++) {
      demand += d[w];
      if ((w + 1) < cur) banked += a[w] - d[w];
      else capped += d[w] - a[w];
      if (r.forecast[w] - d[w] > 0.5) { nlUnits += r.forecast[w] - d[w]; }
    }
    if (r.forecast.some((v, w) => v - d[w] > 0.5)) nlLines++;
    ach += a.reduce((x, y) => x + y, 0);
  }
  document.getElementById('fcexp-note').innerHTML =
    (nlLines ? `Not Live lines forecast only the stock they hold, in both versions — that takes <b>${fmtU(nlUnits)}</b> units off ${nlLines} line${nlLines !== 1 ? 's' : ''}. ` : '')
    + `${YEAR}: <b>${fmtU(demand)}</b> demand units · <b>${fmtU(ach)}</b> achievable`
    + (capped > 0.5 ? ` — the stock cap removes <b>${fmtU(capped)}</b> future units (${(100 * capped / (demand || 1)).toFixed(1)}%) that no stock covers`
                    : ` — no future week is currently stock-capped`)
    + (Math.abs(banked) > 0.5
        ? `, and weeks 1–${cur - 1} switch to banked actuals, ${banked > 0 ? 'adding' : 'removing'} <b>${fmtU(Math.abs(banked))}</b>.`
        : '.');
  document.getElementById('fcexp-msg').textContent = '';
  dlg.showModal();
}
async function exportForecast(mode) {
  const M_ = FCEXP_MODES[mode] || FCEXP_MODES.demand;
  const rows = M.skus.map(sku => ({ code: sku.code, status: sku.status || '', forecast: fcExportSeries(sku, mode) }));
  const status = document.getElementById('save-status');
  status.textContent = 'Building forecast workbook…';
  try {
    const r = await fetch('/api/export-forecast?year=' + encodeURIComponent(YEAR),
      { method: 'POST', headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ rows, week1: M.week1_start, mode }) });
    if (!r.ok) throw new Error('server ' + r.status);
    const blob = await r.blob();
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url; a.download = `${YEAR} ${M_.file}.xlsx`;
    document.body.appendChild(a); a.click(); a.remove();
    setTimeout(() => URL.revokeObjectURL(url), 4000);
    status.textContent = `Exported ${mode === 'achievable' ? 'achievable' : 'demand'} forecast`;
  } catch (e) { status.textContent = 'Export failed!'; alert('Forecast export failed: ' + e.message); }
}

/* ---------------- search export ----------------
   Pulls whatever the sidebar search is currently filtering to — a condition tag
   ("overstocked"), a product code/name, or a supplier — into a flat workbook for
   planning promotions or marketing off the back of it. */
// Every product the current term picks out, across all suppliers: the same set the
// sidebar + plan show. A tag search takes its tagged products; a text search takes
// code/name hits plus the whole range of any supplier whose NAME matches. The Live /
// Not Live filter applies, so the file matches what's on screen.
function searchMatches() {
  const term = searchTerm.trim().toLowerCase();
  if (!term || !M) return [];
  const tag = tagTermId(term);
  let out = M.skus.filter(k => skuMatchesTerm(k, term) || (!tag && !isRemoved(k) && (k.supplier || '').toLowerCase().includes(term)));
  if (statusFilter === 'live') out = out.filter(k => k.status === 'Live');
  else if (statusFilter === 'notlive') out = out.filter(k => k.status === 'Not Live');
  return out;
}
// What the search is called in the file + its name ("Overstocked" / “fika”).
function searchLabel() {
  const id = tagTermId(searchTerm.trim().toLowerCase());
  return id ? TAG_DEF[id].label : searchTerm.trim();
}
async function exportSearch() {
  const skus = searchMatches();
  if (!skus.length) return;
  const cur = SETTINGS.current_week, sum = a => a.reduce((x, y) => x + y, 0);
  const n2 = v => (v == null ? null : +v.toFixed(2));
  const rows = skus.map(sku => {
    const r = RES.get(sku.id) || {}, m = skuMetrics(sku);
    const com = ORDERS[sku.id] || EMPTY53;
    const asp = +sku.asp || 0, landed = +sku.landed || 0, stock = Math.round(m.stock || 0);
    return {
      code: sku.code, name: sku.name || '', supplier: titleCase(sku.supplier || ''),
      category: sku.category || '', season: sku.season || '', status: sku.status || '',
      npd: isNpd(sku) ? 'NPD' : '',
      tags: skuTags(sku).map(id => (TAG_DEF[id] || {}).label).filter(Boolean).join(', '),
      stock, cover: m.cover == null ? null : n2(m.cover), outWeek: m.outWk || null,
      fcRest: Math.round(m.fcRest || 0), fcYear: Math.round(m.fcYear || 0),
      soldValue: n2(sum((r.value || []).slice(0, Math.max(0, cur - 1)))),
      ytdPct: m.ytdPct == null ? null : n2(m.ytdPct),
      committed: Math.round(sum(com.slice(Math.max(0, cur - 1)))),
      proposed: Math.round(m.prop || 0),
      asp: asp || null, landed: landed || null, fob: +sku.fob || null,
      margin: (asp > 0 && landed > 0) ? n2(((asp - landed) / asp) * 100) : null,
      stockValue: n2(stock * asp), stockCost: n2(stock * landed),
      cbm: +sku.cbm || null, fpq: +sku.fpq || null, palletType: sku.pallet_type || '',
    };
  });
  // biggest retail value of stock on hand first — the lines worth promoting
  rows.sort((a, b) => (b.stockValue || 0) - (a.stockValue || 0));
  const label = searchLabel();
  const payload = {
    rows, year: YEAR, term: searchTerm.trim(), label,
    isTag: !!tagTermId(searchTerm.trim().toLowerCase()),
    week: cur, generated: arrTodayUk(),
    statusFilter: statusFilter === 'live' ? 'Live only' : statusFilter === 'notlive' ? 'Not Live only' : '',
  };
  const status = document.getElementById('save-status');
  status.textContent = 'Building product workbook…';
  try {
    const res = await fetch('/api/export-search', { method: 'POST', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify(payload) });
    if (!res.ok) throw new Error('server ' + res.status);
    const blob = await res.blob();
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    const safe = label.replace(/[\\\/:*?"<>|]/g, '-');   // nothing illegal in a filename
    a.download = `${YEAR} ${safe} products.xlsx`;
    document.body.appendChild(a); a.click(); a.remove();
    setTimeout(() => URL.revokeObjectURL(url), 4000);
    status.textContent = `Exported ${rows.length} product${rows.length === 1 ? '' : 's'}`;
  } catch (e) { status.textContent = 'Export failed!'; alert('Product export failed: ' + e.message); }
}

/* ---------------- 12-month auto-rebuy container scheduler ---------------- */
const REBUY_TARGET = 4;          // weeks cover to maintain
const REBUY_H = 52;              // rolling horizon (weeks ahead), crossing into next year
let PLAN = null;                 // proposed rebuy plan (separate layer)
let PROPOSED = null;             // editable Map sku.id -> [53] proposed additional orders (this year)
// True when something the suggestions were derived from has since moved (a forecast
// year's opening stock re-chained, the container basket / supplier filter changed).
// Purely advisory: it shows a hint next to "Run rebuy" — it never rebuilds anything.
let REBUY_STALE = false;

let CONFIGS = [];                  // saved named configurations (newest first)
// Refresh the saved-config list + the topbar "Load config" dropdown.
async function refreshConfigList() {
  try { CONFIGS = (await (await fetch('/api/configs')).json()).configs || []; } catch { CONFIGS = []; }
  const sel = document.getElementById('config-select');
  if (sel) sel.innerHTML = '<option value="">Load config…</option>' +
    CONFIGS.map(c => `<option value="${esc(c.file)}">${esc(c.name)}</option>`).join('');
}
// Build scope <option>s for a select: "All years" + each year in `years`.
function scopeOptions(sel, years, includeAll = true) {
  sel.innerHTML = (includeAll ? '<option value="all">All years</option>' : '')
    + years.map(y => `<option value="${y}">${y} only</option>`).join('');
}
// Save a configuration under a name (all years, or just the current year).
function openSaveConfigDialog() {
  const dlg = document.getElementById('saveconfig-dialog');
  const inp = document.getElementById('saveconfig-name');
  const exSel = document.getElementById('saveconfig-existing-sel');
  const ok = document.getElementById('saveconfig-ok');
  inp.value = '';
  const scope = document.getElementById('saveconfig-scope');
  scope.innerHTML = `<option value="all">All years</option><option value="${YEAR}">${YEAR} only</option>`;
  // dropdown of existing configs to overwrite; blank = brand-new config
  exSel.innerHTML = '<option value="">— New configuration —</option>'
    + CONFIGS.map(c => `<option value="${esc(c.name)}">${esc(c.name)}</option>`).join('');
  exSel.value = '';
  const syncOk = () => {                 // reflect whether the typed name overwrites an existing config
    const exists = CONFIGS.some(c => c.name === inp.value.trim());
    ok.textContent = exists ? 'Overwrite' : 'Save';
  };
  exSel.onchange = () => { if (exSel.value) inp.value = exSel.value; syncOk(); inp.focus(); };
  inp.oninput = () => {                   // keep the dropdown in step when the name is typed/edited
    const m = CONFIGS.find(c => c.name === inp.value.trim());
    exSel.value = m ? m.name : '';
    syncOk();
  };
  document.getElementById('saveconfig-existing').innerHTML = CONFIGS.length
    ? `${CONFIGS.length} saved configuration(s) — pick one above to replace it, or type a new name.`
    : 'No saved configurations yet — type a name to create your first.';
  syncOk();
  document.getElementById('saveconfig-cancel').onclick = () => dlg.close();
  ok.onclick = () => doSaveConfig(inp.value.trim(), scope.value);
  inp.onkeydown = e => { if (e.key === 'Enter') doSaveConfig(inp.value.trim(), scope.value); };
  dlg.showModal(); inp.focus();
}
async function doSaveConfig(name, scope) {
  if (!name) { document.getElementById('saveconfig-name').focus(); return; }
  document.getElementById('saveconfig-dialog').close();
  const status = document.getElementById('save-status');
  status.textContent = 'Saving configuration…';
  await saveNow();                 // flush the current year's working state into the json files first
  try {
    const r = await fetch(`/api/save-config?name=${encodeURIComponent(name)}&scope=${encodeURIComponent(scope || 'all')}`, { method: 'POST' });
    const j = await r.json();
    if (!j.ok) throw new Error(j.error || 'failed');
    await refreshConfigList();
    status.textContent = `Saved “${name}” (${scope === 'all' || !scope ? 'all years' : scope})`;
  } catch (e) { status.textContent = 'Save failed!'; alert('Save configuration failed: ' + e.message); }
}
// Restore a named configuration (scope = 'all' or a single year) and reload.
async function loadConfig(file, scope, label) {
  clearTimeout(saveTimer); saveTimer = null;   // discard pending working-state save
  const status = document.getElementById('save-status');
  status.textContent = 'Loading configuration…';
  try {
    const r = await fetch(`/api/load-config?file=${encodeURIComponent(file)}&scope=${encodeURIComponent(scope || 'all')}`, { method: 'POST' });
    const j = await r.json();
    if (!j.ok) throw new Error(j.error || 'failed');
    await loadYear(YEAR);          // reload from the restored orders / proposed / settings
    // the restored committed + proposed layers belong together, so nothing is stale
    if (REBUY_STALE) { REBUY_STALE = false; if (currentView === 'plan') renderPlan(); }
    status.textContent = `Loaded “${label || j.name || file}” (${scope === 'all' || !scope ? 'all years' : scope})`;
  } catch (e) { status.textContent = 'Load failed!'; alert('Load configuration failed: ' + e.message); }
}
// Picking a config from the dropdown → choose scope, then load.
function openLoadConfigDialog(file, defaultScope) {
  const c = CONFIGS.find(x => x.file === file);
  if (!c) return;
  const dlg = document.getElementById('loadconfig-dialog');
  document.getElementById('loadconfig-info').innerHTML =
    `<b>${esc(c.name)}</b> — saved ${new Date(c.saved_at).toLocaleString('en-GB', { day: '2-digit', month: 'short', hour: '2-digit', minute: '2-digit' })}. Covers ${(c.years || []).join(', ') || '—'}.`;
  const scope = document.getElementById('loadconfig-scope');
  scopeOptions(scope, c.years || []);
  if (defaultScope && (c.years || []).includes(String(defaultScope))) scope.value = String(defaultScope);
  document.getElementById('loadconfig-cancel').onclick = () => dlg.close();
  document.getElementById('loadconfig-ok').onclick = () => { dlg.close(); loadConfig(c.file, scope.value, c.name); };
  dlg.showModal();
}
async function openRevertDialog() {
  const dlg = document.getElementById('revert-dialog');
  await refreshConfigList();
  scopeOptions(document.getElementById('revert-scope'), YEARS);
  document.getElementById('revert-scope').value = YEAR;   // default to the current year
  const saveBtn = document.getElementById('revert-to-save');
  const when = document.getElementById('revert-save-when');
  if (CONFIGS.length) {
    saveBtn.disabled = false;
    const c = CONFIGS[0];
    when.textContent = `“${c.name}” — saved ${new Date(c.saved_at).toLocaleString('en-GB', { day: '2-digit', month: 'short', hour: '2-digit', minute: '2-digit' })}`;
    saveBtn.onclick = () => { dlg.close(); loadConfig(c.file, document.getElementById('revert-scope').value, c.name); };
  } else {
    saveBtn.disabled = true;
    when.textContent = 'No saved configuration yet — use “Save config” first';
    saveBtn.onclick = null;
  }
  document.getElementById('revert-to-original').onclick = () => revertToOriginal(document.getElementById('revert-scope').value);
  document.getElementById('revert-cancel').onclick = () => dlg.close();
  dlg.showModal();
}
async function revertToOriginal(scope) {
  document.getElementById('revert-dialog').close();
  const label = scope === 'all' ? 'ALL years' : `${scope || YEAR}`;
  if (!confirm(`Revert ${label} order quantities back to the originally imported Excel figures?\n\nThis removes committed rebuys, manual edits and proposed suggestions for ${label}. Use "Run rebuy" afterwards to regenerate suggestions.`)) return;
  clearTimeout(saveTimer); saveTimer = null;
  const status = document.getElementById('save-status');
  try {
    const r = await fetch(`/api/revert-original?year=${encodeURIComponent(YEAR)}&scope=${encodeURIComponent(scope || YEAR)}`, { method: 'POST' });
    const j = await r.json();
    if (!j.ok) throw new Error(j.error || 'failed');
    await loadYear(YEAR);
    status.textContent = `Reverted ${label} to original Excel`;
  } catch (e) { status.textContent = 'Revert failed!'; alert('Revert failed: ' + e.message); }
}
function leadWeeks(sup) {        // order placed -> stock arrives
  const s = ((sup && sup.origin) || '') + ' ' + ((sup && sup.port) || '');
  return /none|eur|europe|baltic|domestic|poland|turkey/i.test(s) ? 3 : 11;
}
// Next-year (rollover) annual weekly forecast for a SKU = the de-seasonalised demand
// rate (D, recency-weighted: this year's sell-through + stock-out-corrected last year
// + the original planner forecast as a stabiliser) × the calibrated seasonal profile.
// This is ALWAYS model-driven — a generated forecast year must be rebuilt from sales
// patterns (so fast movers / stock-out lines rise and slow movers decline), not copied
// verbatim from the prior year. The seasonality DISPLAY toggle only controls whether
// the currently-viewed year is re-modelled on screen; it does not turn this off, else
// a rolled-over year would just clone the year it came from.
//
// The exception is rolling forward FROM a generated forecast year (e.g. 2027 → 2028):
// that year has no sales of its own yet, so re-running the model would just re-derive
// it from the same prior-year sales — dropping the planning judgement layered on top
// (its growth %, Target Sales £, hand-entered NPD forecasts). There's no new evidence
// between the two years, so the new year starts from the forecast year's live forecast,
// week for week; give the new year its own growth % in Settings → Forecast.
function nextYearForecast(sku) {
  const mult = SETTINGS.multiplier;
  if (M && +M.data_week === 1) {
    const mod = MODELED.get(sku.id);
    return roundKeepTotal(sku.base_forecast.map((b, w) => Math.max(0, (mod ? mod[w] : b) * mult)));
  }
  ensureCalib();
  const d = computeSkuModel(sku);
  return roundKeepTotal(d.prof.map(p => Math.max(0, d.D * p * mult)));   // fractional weekly demand
}
function roundKeepTotal(raw) {
  // Round to whole weekly units WITHOUT losing the annual total: per-week Math.round
  // would zero out a low-volume line (e.g. 12 units/yr spread so thin no single week
  // reaches 0.5 → every week rounds to 0). Largest-remainder keeps the year's total.
  const total = Math.round(raw.reduce((a, b) => a + b, 0));
  const out = raw.map(v => Math.floor(v));
  let rem = total - out.reduce((a, b) => a + b, 0);
  const order = raw.map((v, w) => ({ w, frac: v - Math.floor(v) })).sort((a, b) => b.frac - a.frac);
  for (let i = 0; i < order.length && rem > 0; i++, rem--) out[order[i].w]++;
  return out;
}

// Weeks-of-cover target for a SKU — per-season (Settings), plus an optional extra
// "in-season boost" so seasonal lines carry more buffer through their whole season
// (not just the single peak week). The boost scales with how far above the yearly
// average demand is over the weeks this order will actually STOCK (from arrival =
// decision week + lead), so the extra buffer is built ahead of and across the season.
function coverTargetFor(sku, woy, lead) {
  const rb = SETTINGS.rebuy || {};
  const cs = rb.coverBySeason && rb.coverBySeason[sku.season];
  let T = (cs != null && cs !== '') ? +cs : (rb.coverTarget != null ? +rb.coverTarget : REBUY_TARGET);
  const boost = +rb.peakBoost || 0;
  if (boost > 0 && /summer|winter/i.test(sku.season || '')) {
    const prof = seasonProfile(sku);                 // mean-1 profile: 1 = yearly average
    const span = Math.max(3, Math.round(T));
    let sum = 0;
    for (let k = 0; k < span; k++) { const wk = (((woy + (lead || 0) + k) % WEEKS) + WEEKS) % WEEKS; sum += prof[wk]; }
    const intensity = sum / span;                    // avg demand over the stocked weeks vs average
    const frac = clamp(intensity - 1, 0, 1);         // 0 off-season → full boost at ~2× average (broad in-season window)
    T += boost * frac;
  }
  return Math.max(0, T);
}

// Whether to rebuy a seasonal SKU for an order ARRIVING at time-index arrIdx: only
// when the demand around the arrival is "in season" (≥ cutoff × the line's peak-week
// demand). This stops summer/winter lines being restocked into their off-season (e.g.
// summer stock arriving in winter) — they run down instead — UNLESS the demand there
// is genuinely strong (then it passes). Non-seasonal lines always rebuy.
function seasonalRebuyOk(sku, arrIdx, demArr, cover, cutoff) {
  if (!/summer|winter/i.test(sku.season || '')) return true;
  let peak = 0;
  for (let k = 0; k < demArr.length; k++) if (demArr[k] > peak) peak = demArr[k];
  if (peak <= 0) return true;
  const span = Math.max(1, Math.round(cover));
  let sum = 0, n = 0;
  for (let k = arrIdx; k < arrIdx + span && k < demArr.length; k++) { sum += demArr[k] || 0; n++; }
  return (n ? sum / n : 0) >= peak * cutoff;
}

// Forward auto-rebuy scheduler over a rolling 12 months. Existing app orders are
// treated as committed incoming supply; the plan only proposes ADDITIONAL units
// where a deficit remains, consolidated into container shipments timed by lead.
// On a forecast year (cur=1) the simulation starts L weeks "before" week 1 so
// stock can arrive in weeks 1..L (those orders are placed in the prior year's tail).
// Per-supplier one-product-per-container mode ships each SKU alone in full-container lots.
function buildRebuyPlan() {
  const cur = SETTINGS.current_week, CC = SETTINGS.container_cbm || 68;
  const rb = SETTINGS.rebuy || {};
  const mode = rb.mode || 'full', maxWait = rb.maxWait || 4;
  // how full a shipment aims to be before it goes: a full container, or — in "Allow
  // partial" mode — a half-container target (default 28 CBM) so partial shipments build
  // up to a worthwhile load instead of going out as tiny amounts.
  const fillTarget = mode === 'partial' ? Math.min(CC, Math.max(1, +rb.partialCbm || 28)) : CC;
  const cutoff = rb.seasonalCutoff != null ? +rb.seasonalCutoff : 0.40;   // off-season rebuy threshold
  const supSel = (rb.suppliers && rb.suppliers.length) ? new Set(rb.suppliers) : null;  // null = all
  const oneProd = new Set(rb.oneProductSuppliers || []);
  if ((+rb.peakBoost || 0) > 0) ensureCalib();      // peak boost needs calibrated profiles
  const maxCover = Math.max(+rb.coverTarget || REBUY_TARGET, REBUY_TARGET,
    ...Object.values(rb.coverBySeason || {}).map(v => +v || 0)) + (+rb.peakBoost || 0);
  const Lmax = 11, H2 = REBUY_H + Lmax + Math.ceil(maxCover) + 4;
  const proposed = new Map(), containers = [];
  const bySup = new Map();
  for (const sku of M.skus) {
    if (sku.status !== 'Live' || !RES.get(sku.id)) continue;
    if (supSel && !supSel.has(sku.supplier)) continue;
    if (!bySup.has(sku.supplier)) bySup.set(sku.supplier, []);
    bySup.get(sku.supplier).push(sku);
  }
  const woyOf = t => (cur - 1) + t;                  // absolute week offset from this year's week 1
  for (const [supName, skus] of bySup) {
    const L = leadWeeks(supByName.get(supName));
    const single = oneProd.has(supName);
    const start = cur === 1 ? -L : 0;                // forecast year: allow arrivals in weeks 1..L
    const proj = {}, propArr = {}, dem = {};
    for (const sku of skus) {
      proj[sku.id] = sku.stock_now || 0;
      propArr[sku.id] = new Array(H2).fill(0);
      const ty = RES.get(sku.id).forecast, ny = nextYearForecast(sku), d = new Array(H2);
      for (let t = 0; t < H2; t++) { const woy = woyOf(t); d[t] = woy < WEEKS ? (ty[woy] || 0) : (woy < 2 * WEEKS ? (ny[woy - WEEKS] || 0) : 0); }
      dem[sku.id] = d;
    }
    const demAt = (id, k) => (k >= 0 && k < H2) ? dem[id][k] : 0;
    const propAt = (id, k) => (k >= 0 && k < H2) ? propArr[id][k] : 0;
    const committed = (id, t) => { const woy = woyOf(t); return (woy >= 0 && woy < WEEKS) ? (ORDERS[id] ? ORDERS[id][woy] || 0 : 0) : 0; };
    const ship = (t, lines, cbm) => {
      const arr = t + L; if (arr < 0 || arr >= REBUY_H) return;
      let fob = 0; const out = [];
      for (const ln of lines) {
        if (ln.qty <= 0) continue;
        propArr[ln.id][arr] += ln.qty;
        const woy = woyOf(arr);
        if (woy >= 0 && woy < WEEKS) { if (!proposed.has(ln.id)) proposed.set(ln.id, zeros()); proposed.get(ln.id)[woy] += ln.qty; }
        const sk = skuById.get(ln.id); fob += ln.qty * (sk.fob || 0); out.push({ code: sk.code, qty: ln.qty });
      }
      if (!out.length) return;
      const aw = woyOf(arr), ow = woyOf(t);
      const yrWk = (woy, base) => woy < 0 ? { y: base - 1, w: woy + WEEKS + 1 } : (woy < WEEKS ? { y: base, w: woy + 1 } : { y: base + 1, w: woy - WEEKS + 1 });
      const a = yrWk(aw, +YEAR), o = yrWk(ow, +YEAR);
      containers.push({ supplier: supName, lead: L, cbm: +cbm.toFixed(1), nContainers: +(cbm / CC).toFixed(2), fob, lines: out,
        arrYear: a.y, arrWeek: a.w, ordYear: o.y, ordWeek: o.w, arrAbs: aw, single });
    };

    if (single) {
      // one product per container: order each SKU alone in whole-container lots
      for (const sku of skus) {
        if (!(sku.cbm > 0)) continue;
        const perC = Math.max(1, Math.round(CC / sku.cbm));   // units that fill ~one container
        let p = sku.stock_now || 0;
        for (let t = start; t < REBUY_H; t++) {
          if (t >= 0) p = Math.max(0, p + committed(sku.id, t) + propAt(sku.id, t) - demAt(sku.id, t));
          const T = coverTargetFor(sku, woyOf(t + 1), L);
          const end = t + 1 + L + T;
          let D = 0, incoming = 0;
          for (let k = t + 1; k < end; k++) { D += demAt(sku.id, k); incoming += committed(sku.id, k) + propAt(sku.id, k); }
          const deficit = D - p - incoming;
          if (deficit > 0 && seasonalRebuyOk(sku, t + L, dem[sku.id], T, cutoff)) {
            const nC = Math.max(1, Math.ceil(deficit / perC)), qty = nC * perC;
            ship(t, [{ id: sku.id, qty }], qty * sku.cbm);
          }
        }
        proj[sku.id] = p;
      }
      continue;
    }

    // mixed basket (default): consolidate the supplier's SKUs into ~full containers
    // Will any line already in the basket run out within the lead window? If so we must
    // ship now so the container ARRIVES (t+L) by the stockout instead of after it.
    const stockoutWithinLead = (t) => {
      for (const sku of skus) {
        if (!basket[sku.id]) continue;            // only lines we're actively rebuying
        let p = proj[sku.id] || 0;
        for (let k = t + 1; k <= t + L && k < H2; k++) {
          p += committed(sku.id, k) + propAt(sku.id, k) - demAt(sku.id, k);
          if (p <= 0 && demAt(sku.id, k) > 0) return true;
        }
      }
      return false;
    };
    // FULL mode only: when we're forced to ship before the basket naturally fills (to
    // beat an imminent stockout), top the container up toward CC by pulling the
    // supplier's SOONEST upcoming demand forward — so a container we're paying for
    // anyway goes out close to full instead of half-empty. Only adds units genuinely
    // needed later (walks each line's projected stock forward from the arrival and adds
    // real shortfalls, soonest first), capped at the container, and respects the
    // seasonal off-season guard. Never invents demand, so thin suppliers still ship light.
    const topUpToContainer = (t, target) => {
      if (basketCbm >= target) return;
      const arr = t + L; if (arr < 0 || arr >= REBUY_H) return;
      const rp = {}, okLine = {};
      for (const sku of skus) {
        let p = proj[sku.id] || 0;
        for (let k = t + 1; k <= arr && k < H2; k++) p += committed(sku.id, k) + propAt(sku.id, k) - demAt(sku.id, k);
        rp[sku.id] = p + (basket[sku.id] || 0);   // stock right after this shipment lands
        okLine[sku.id] = (sku.cbm > 0) &&
          seasonalRebuyOk(sku, arr, dem[sku.id], coverTargetFor(sku, woyOf(t + 1), L), cutoff);
      }
      for (let k = arr + 1; k < H2 && basketCbm < target - 1e-6; k++) {
        for (const sku of skus) {
          if (!okLine[sku.id]) continue;
          rp[sku.id] += committed(sku.id, k) + propAt(sku.id, k) - demAt(sku.id, k);
          if (rp[sku.id] < 0) {
            const space = Math.floor((target - basketCbm) / sku.cbm);
            if (space <= 0) continue;             // no whole unit of this line fits
            const addU = Math.min(Math.ceil(-rp[sku.id]), space);
            basket[sku.id] = (basket[sku.id] || 0) + addU;
            basketCbm += addU * sku.cbm;
            rp[sku.id] += addU;
          }
        }
      }
    };
    let basketCbm = 0, basketStart = -1; const basket = {};
    for (let t = start; t < REBUY_H; t++) {
      for (const sku of skus) if (t >= 0) proj[sku.id] = Math.max(0, proj[sku.id] + committed(sku.id, t) + propAt(sku.id, t) - demAt(sku.id, t));
      for (const sku of skus) {
        if (!(sku.cbm > 0)) continue;
        const T = coverTargetFor(sku, woyOf(t + 1), L);
        if (!seasonalRebuyOk(sku, t + L, dem[sku.id], T, cutoff)) continue;   // off-season seasonal line → let it run down
        const end = t + 1 + L + T;
        let D = 0, incoming = 0;
        for (let k = t + 1; k < end; k++) { D += demAt(sku.id, k); incoming += committed(sku.id, k) + propAt(sku.id, k); }
        const already = basket[sku.id] || 0;
        const deficit = Math.round(D - (proj[sku.id] || 0) - incoming - already);
        if (deficit > 0) { if (basketStart < 0) basketStart = t; basket[sku.id] = already + deficit; basketCbm += deficit * sku.cbm; }
      }
      const waited = mode === 'partial' && basketStart >= 0 && (t - basketStart) >= maxWait && basketCbm > 0;
      // ship when the fill target is reached (full container / partial half-load), after
      // the partial max-wait, or to beat an imminent stock-out (avoids gaps)
      if (basketCbm >= fillTarget || waited || (basketCbm > 0 && stockoutWithinLead(t))) {
        topUpToContainer(t, fillTarget);   // forced/early ship → build up toward the target
        ship(t, Object.keys(basket).map(id => ({ id, qty: basket[id] })), basketCbm);
        basketCbm = 0; basketStart = -1; for (const k in basket) delete basket[k];
      }
    }
    // flush any leftover basket so demand isn't dropped (topped up toward the target)
    if (basketCbm > 0) { topUpToContainer(REBUY_H - 1 - L, fillTarget); ship(REBUY_H - 1 - L, Object.keys(basket).map(id => ({ id, qty: basket[id] })), basketCbm); }
  }
  let totFob = 0, totCbm = 0, totUnits = 0, totC = 0;
  for (const c of containers) { totFob += c.fob; totCbm += c.cbm; totC += c.nContainers; for (const l of c.lines) totUnits += l.qty; }
  PLAN = { proposed, containers, totFob, totCbm, totUnits, totContainers: totC,
           skuCount: proposed.size, supCount: new Set(containers.map(c => c.supplier)).size, cur, mode };
  return PLAN;
}

// (re)build the editable proposal layer by running the algorithm. supName: rebuild only
// that supplier's suggestions, leaving every other supplier's proposals untouched;
// null/omitted = rebuild the whole year. (buildRebuyPlan derives proposals purely from
// committed ORDERS per supplier, so one supplier's slice of a full rebuild is the same
// as a supplier-only rebuild.)
function resetProposed(supName) {
  buildRebuyPlan();
  if (!supName) {
    PROPOSED = new Map();
    for (const [id, arr] of PLAN.proposed) PROPOSED.set(id, arr.slice());
    return;
  }
  if (!PROPOSED) PROPOSED = new Map();
  for (const sku of M.skus) if (sku.supplier === supName) PROPOSED.delete(sku.id);   // drop old suggestions for this supplier
  for (const [id, arr] of PLAN.proposed) {
    const s = skuById.get(id);
    if (s && s.supplier === supName) PROPOSED.set(id, arr.slice());
  }
}
// empty the proposal layer (teal Proposed Rebuy row → blank). supName: clear only that
// supplier's suggestions; null/omitted = clear the whole year.
function clearProposed(supName) {
  if (!PROPOSED || !supName) { PROPOSED = new Map(); return; }
  for (const sku of M.skus) if (sku.supplier === supName) PROPOSED.delete(sku.id);
}
function restoreProposed(obj) {       // rebuild the proposal layer from a saved {id:[53]} map
  PROPOSED = new Map();
  for (const id in obj) if (skuById.has(id) && Array.isArray(obj[id])) PROPOSED.set(id, obj[id].slice());
  return dropNotLiveProposals();
}
// Not Live lines are run down, never rebought: a proposed rebuy on one can only be left
// over from when it was Live, so it's dropped wherever the layer is (re)built or a line
// turns Not Live. Committed orders are real POs and are left alone. Returns what went.
function dropNotLiveProposals() {
  let n = 0, units = 0;
  if (!PROPOSED) return { n, units };
  for (const [id, arr] of [...PROPOSED]) {
    const s = skuById.get(id);
    if (s && s.status === 'Not Live') { units += arr.reduce((a, b) => a + b, 0); PROPOSED.delete(id); n++; }
  }
  return { n, units };
}
function serializeProposed() {        // non-empty proposed arrays, for server export merge
  const o = {};
  if (PROPOSED) for (const [id, arr] of PROPOSED) if (arr.some(v => v)) o[id] = arr;
  return o;
}
function proposedGrandTotals() {
  let units = 0, cbm = 0, fob = 0; const sups = new Set();
  for (const [id, arr] of PROPOSED) {
    const s = skuById.get(id); if (!s) continue;
    const q = arr.reduce((a, b) => a + b, 0);
    units += q; cbm += q * (s.cbm || 0); fob += q * (s.fob || 0); if (q > 0) sups.add(s.supplier);
  }
  return { units, cbm, fob, skuCount: PROPOSED.size, supCount: sups.size };
}
function proposedSupTotals(name) {    // proposed units/cbm/fob for one supplier
  let units = 0, cbm = 0, fob = 0;
  for (const sku of M.skus) {
    if (sku.supplier !== name) continue;
    const arr = PROPOSED.get(sku.id); if (!arr) continue;
    const q = arr.reduce((a, b) => a + b, 0);
    units += q; cbm += q * (sku.cbm || 0); fob += q * (sku.fob || 0);
  }
  return { units, cbm, fob };
}
function combinedOrder(id) {
  const c = ORDERS[id] || EMPTY53, p = (PROPOSED && PROPOSED.get(id)) || EMPTY53;
  return c.map((v, w) => (v || 0) + (p[w] || 0));
}
function commitRebuy(supName) {
  const cur = SETTINGS.current_week;
  const ids = [...PROPOSED.keys()].filter(id => !supName || (skuById.get(id) && skuById.get(id).supplier === supName));
  const units = ids.reduce((a, id) => a + PROPOSED.get(id).reduce((x, y) => x + y, 0), 0);
  if (!units) { alert('Nothing to commit.'); return; }
  const who = supName ? titleCase(supName) : 'all suppliers';
  if (!confirm(`Commit proposed rebuys for ${who}?\n\nAdds ${Math.round(units).toLocaleString()} units across ${ids.length} product(s) on top of existing ${YEAR} orders. They become editable (blue) order quantities in the Plan view and flow into supplier exports.`)) return;
  for (const id of ids) {
    if (!ORDERS[id]) ORDERS[id] = zeros();
    const p = PROPOSED.get(id);
    for (let w = cur - 1; w < WEEKS; w++) ORDERS[id][w] += p[w];
    PROPOSED.delete(id);
  }
  computeAll(); markDirty();
  renderSidebar(); renderPlan();
  document.getElementById('save-status').textContent = `Committed rebuys: ${who}`;
}

/* ---------------- add a forecast-only year (e.g. 2028) ---------------- */
// Builds a master for `newYear` from the currently-loaded year: forecasted sales
// = the rollover forecast (see nextYearForecast), starting stock = this year's
// projected closing stock, so projected stock then depletes by forecast. Every
// product attribute carries over (cartons, duty, pack size, cost sources…) except the
// fields that belong to one year's trading; those start empty.
const YEAR_ONLY_FIELDS = ['actual', 'running_stock', 'stock_snap', 'ly', 'base_forecast', 'base_forecast_src',
  'stock_now', 'asp_wk', 'asp_wk_week', 'code_prev'];
function buildForecastYear(newYear) {
  const bnd = (+M.data_week || SETTINGS.current_week || WEEKS) - 1;   // actuals run weeks 1..bnd
  const skus = M.skus.map(sku => {
    const r = RES.get(sku.id);
    const ny = nextYearForecast(sku);
    const ly = sku.actual.map((a, w) => (w < bnd ? a : (r ? r.forecast[w] : 0)));   // this year's realised+forecast sales
    // closing stock after committed + proposed orders — the same basis loadYear chains from
    const rs = r ? computeSku(sku, combinedOrder(sku.id)) : null;
    const endStock = rs ? Math.max(0, Math.round(rs.stock[WEEKS - 1])) : (sku.stock_now || 0);
    const out = JSON.parse(JSON.stringify(sku));
    for (const k of YEAR_ONLY_FIELDS) delete out[k];
    return Object.assign(out, { stock_now: endStock, ly, actual: zeros(), base_forecast: ny.slice(), running_stock: zeros() });
  });
  const orders = {}; for (const s of skus) orders[s.id] = zeros();
  const w1 = new Date(M.week1_start); w1.setDate(w1.getDate() + 364);
  const master = {
    generated: new Date().toISOString().slice(0, 19), source: `forecast generated from ${YEAR}`, year: +newYear,
    weeks: WEEKS, week1_start: w1.toISOString().slice(0, 10), data_week: 1,
    suppliers: M.suppliers.map(s => Object.assign({}, s)),
    skus, history: M.history, capacities: M.capacities, container_cbm: M.container_cbm || 68, multiplier: 1,
  };
  return { master, orders };
}

// The button only ever ADDS the year after the latest one — it never rebuilds a year
// that already exists. An existing forecast year doesn't need rebuilding: its starting
// stock and LY Sales re-chain to the year before every time it's opened, and its
// forecast can be re-modelled in Settings → Forecast. Rebuilding would have wiped its
// committed orders and any products added to it since. (The server refuses too.)
function nextBuildYear() { return Math.max(...YEARS.map(Number)) + 1; }
async function buildForecastYearAction() {
  const newYear = nextBuildYear(), baseYear = newYear - 1;
  if (YEARS.includes(String(newYear))) return;   // can't happen — the button is always the next new year
  if (budgetActive()) { alert('Switch “Budget units” off on the Plan page first — a new year is built from the plan forecast, not the budget.'); return; }
  if (!confirm(`Add ${newYear} as a new forecast year?\n\nIt is built from ${baseYear}: every ${baseYear} product, its forecasted weekly sales carried into ${newYear}, and its projected ${baseYear} closing stock (committed + proposed orders) as the starting stock.\n\n${baseYear} and every other existing year are left exactly as they are. ${newYear} starts with no orders — run its own rebuy plan once it's open.`)) return;
  const status = document.getElementById('save-status');
  status.textContent = `Building ${newYear}…`;
  try {
    if (saveTimer) await saveNow();
    if (String(YEAR) !== String(baseYear)) await loadYear(String(baseYear));
    buildModeledForecasts(); computeAll();
    const payload = buildForecastYear(newYear);
    const r = await fetch('/api/save-year?year=' + newYear, { method: 'POST', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify(payload) });
    const j = await r.json();
    if (!j.ok) { status.textContent = ''; alert('Build failed: ' + (j.error || 'unknown')); return; }
    YEARS = j.years;
    const sel = document.getElementById('year-select');
    sel.innerHTML = YEARS.map(y => `<option value="${y}">${y}</option>`).join('');
    refreshBuildYearBtn();
    await loadYear(String(newYear));
    status.textContent = `${newYear} forecast built`;
  } catch (e) { status.textContent = ''; alert('Build error: ' + e.message); }
}
function refreshBuildYearBtn() {
  const btn = document.getElementById('btn-build-year');
  if (!btn) return;
  const next = nextBuildYear();
  btn.textContent = '+ ' + next;
  btn.title = `Add ${next} as a new forecast year, built from ${next - 1} (existing years are never rebuilt)`;
}

/* ---------------- view switching / init ---------------- */
/* ================= Sales channels (Channel Sales import) =================
   The 'Channel Sales' export gives, per SKU, each customer's units (TY + LY) and
   selling price. The importer turns units into a historical unit-share weight per
   customer; customers roll up to four channels via a user-maintained mapping in
   Settings (SETTINGS.channel_map) — Marketplace / DSV / Direct / Ex-Works;
   anything unassigned reports as Unmapped. Split units = year forecast × share;
   split value = units × customer price (falling back to the SKU's ASP). */
const CHANNELS = ['Marketplace', 'DSV', 'Direct', 'Ex-Works'];
function chanReady() { return !!(CHANNEL_INDEX && CHANNEL_INDEX.skus); }
function chanMap() { if (!SETTINGS.channel_map) SETTINGS.channel_map = {}; return SETTINGS.channel_map; }
function custChannel(c) { return chanMap()[c] || 'Unmapped'; }
function custName(c) { return (CHANNEL_INDEX && CHANNEL_INDEX.customers && CHANNEL_INDEX.customers[c]) || ''; }
// normalised customer rows for one SKU: [{c, name, ratio, price}] (ratios sum to 1)
function skuChannelRows(sku) {
  const rows = chanReady() ? CHANNEL_INDEX.skus[sku.code] : null;
  if (!rows || !rows.length) return null;
  const tot = rows.reduce((a, r) => a + r.r, 0);
  if (!(tot > 0)) return null;
  return rows.map(r => ({ c: r.c, name: custName(r.c), ratio: r.r / tot, price: r.p })).sort((a, b) => b.ratio - a.ratio);
}
// aggregate a SKU's rows to channel level: {name: {ratio, price(weighted), custs:[...]}}
function skuChannelSplit(sku) {
  const rows = skuChannelRows(sku);
  if (!rows) return null;
  const ch = {};
  for (const r of rows) {
    const k = custChannel(r.c);
    const g = ch[k] || (ch[k] = { ratio: 0, pxr: 0, custs: [] });
    g.ratio += r.ratio;
    g.pxr += (r.price != null ? r.price : sku.asp || 0) * r.ratio;
    g.custs.push(r);
  }
  for (const g of Object.values(ch)) g.price = g.ratio ? g.pxr / g.ratio : 0;
  return ch;
}
function chanChip(sku) {
  if (!chanReady() || !CHANNEL_INDEX.skus[sku.code]) return '';
  return `<button class="chan-chip" data-chan-sku="${esc(sku.id)}" title="Channel split — forecast units & value allocated by each customer's historical share. Click for the breakdown.">⇄ Channels</button>`;
}
function openChannelDialog(id) {
  const sku = skuById.get(id);
  if (!sku) return;
  const split = skuChannelSplit(sku);
  const body = document.getElementById('channel-body');
  if (!split) { body.innerHTML = '<p class="muted-note">No channel index rows for this product.</p>'; }
  else {
    const r = RES.get(id) || {};
    const fcTot = (r.forecast || []).reduce((a, b) => a + b, 0);
    const names = [...CHANNELS.filter(c => split[c]), ...(split.Unmapped ? ['Unmapped'] : [])];
    const blended = Object.values(split).reduce((a, g) => a + g.pxr, 0);
    const rowsH = names.map(n => {
      const g = split[n];
      const u = fcTot * g.ratio;
      const custs = g.custs.map(c =>
        `<div class="chd-cust"><span>${esc(c.name || c.c)}</span><span>${(c.ratio * 100).toFixed(1)}%</span><span>${c.price != null ? '£' + c.price.toFixed(2) : '– (ASP)'}</span></div>`).join('');
      return `<div class="chd-ch${n === 'Unmapped' ? ' chd-unm' : ''}">
        <div class="chd-head"><b>${esc(n)}</b><span>${(g.ratio * 100).toFixed(1)}% of units</span>
          <span>${fmtU(u)} units</span><span>${fmtGBP(u * g.price)}</span><span>avg £${g.price.toFixed(2)}</span></div>
        <div class="chd-custs">${custs}</div></div>`;
    }).join('');
    const vsAsp = sku.asp > 0 ? ((blended - sku.asp) / sku.asp) * 100 : null;
    body.innerHTML = `<p class="muted-note">${esc(sku.code)} — full-year forecast <b>${fmtU(fcTot)}</b> units, allocated by
      each customer's historical unit share. Blended channel ASP <b>£${blended.toFixed(2)}</b>${vsAsp != null ? ` (${vsAsp >= 0 ? '+' : ''}${vsAsp.toFixed(1)}% vs the ASP in use £${(+sku.asp).toFixed(2)})` : ''}.
      ${split.Unmapped ? 'Assign customers to channels in Settings → Data → Sales channels.' : ''}</p>` + rowsH;
  }
  document.getElementById('channel-title').textContent = `${sku.code} — channel split`;
  document.getElementById('channel-dialog').showModal();
}
// channel table for the Summary tab (forecast plan units × ratio × price). `skus`
// defaults to the whole plan; the Summary passes its filtered subset.
function chanSummaryHtml(skus) {
  if (!chanReady()) return '';
  const agg = {};
  let totU = 0, totV = 0, missing = 0;
  for (const sku of (skus || M.skus)) {
    const rows = skuChannelRows(sku);
    const r = RES.get(sku.id);
    const fcTot = r ? r.forecast.reduce((a, b) => a + b, 0) : 0;
    if (!fcTot) continue;
    if (!rows) { missing++; continue; }
    for (const c of rows) {
      const k = custChannel(c.c);
      const g = agg[k] || (agg[k] = { u: 0, v: 0 });
      const u = fcTot * c.ratio;
      g.u += u;
      g.v += u * (c.price != null ? c.price : sku.asp || 0);
      totU += u;
      g.v && 0;
    }
  }
  totV = Object.values(agg).reduce((a, g) => a + g.v, 0);
  if (!totU) return '';
  const names = [...CHANNELS.filter(c => agg[c]), ...(agg.Unmapped ? ['Unmapped'] : [])];
  const rows = names.map(n => {
    const g = agg[n];
    return `<tr${n === 'Unmapped' ? ' class="chs-unm"' : ''}><td>${esc(n)}</td>
      <td class="r">${fmtU(g.u)}</td><td class="r">${(100 * g.u / totU).toFixed(1)}%</td>
      <td class="r">${fmtGBP(g.v)}</td><td class="r">${(100 * g.v / (totV || 1)).toFixed(1)}%</td>
      <td class="r">£${(g.v / (g.u || 1)).toFixed(2)}</td></tr>`;
  }).join('');
  return `<div class="sum-grand chan-sum">
    <div class="sum-sec-title">Channel split — full-year forecast (units × customer share × channel price)</div>
    <table class="chs-tbl"><thead><tr><th>Channel</th><th class="r">Units</th><th class="r">% units</th>
      <th class="r">Sales value</th><th class="r">% value</th><th class="r">Blended ASP</th></tr></thead>
    <tbody>${rows}</tbody></table>
    <div class="muted-note">${agg.Unmapped ? 'Unmapped customers — assign them to channels in Settings → Data → Sales channels. ' : ''}${missing ? missing + ' forecast products have no channel index rows (fall entirely outside the split).' : ''}</div></div>`;
}
// Settings → Data: customer → channel mapping editor
function renderChanMap() {
  const wrap = document.getElementById('chan-map-wrap');
  if (!wrap) return;
  if (!chanReady()) { wrap.innerHTML = '<p class="muted-note">Upload the Channel Sales export (Settings → File Imports → Channel Index) to list customers.</p>'; return; }
  const weight = {};
  for (const rows of Object.values(CHANNEL_INDEX.skus))
    for (const r of rows) weight[r.c] = (weight[r.c] || 0) + r.r;
  const custs = Object.keys(weight).sort((a, b) => weight[b] - weight[a]);
  wrap.innerHTML = `<table class="chm-tbl"><thead><tr><th>Customer</th><th>Name</th><th class="r">Weight</th><th>Channel</th></tr></thead><tbody>` +
    custs.map(c => `<tr><td>${esc(c)}</td><td>${esc(custName(c) || '—')}</td><td class="r">${weight[c].toFixed(1)}</td>
      <td><select class="chm-sel" data-cust="${esc(c)}">${['Unmapped', ...CHANNELS].map(n =>
        `<option${custChannel(c) === n ? ' selected' : ''}>${n}</option>`).join('')}</select></td></tr>`).join('') +
    `</tbody></table>`;
  wrap.querySelectorAll('.chm-sel').forEach(sel => sel.addEventListener('change', () => {
    if (sel.value === 'Unmapped') delete chanMap()[sel.dataset.cust];
    else chanMap()[sel.dataset.cust] = sel.value;
    markDirty();
  }));
}
async function chanFileChosen(e) {
  const file = e.target.files[0];
  e.target.value = '';
  if (!file) return;
  const status = document.getElementById('chanidx-status');
  status.textContent = 'Reading ' + file.name + '…';
  try {
    const r = await fetch('/api/parse-channelindex', { method: 'POST', body: await file.arrayBuffer() });
    const j = await r.json();
    if (!j.ok) { status.textContent = ''; alert('Could not read the file: ' + (j.error || 'unknown')); return; }
    const data = await (await fetch('/api/data?year=' + encodeURIComponent(YEAR))).json();
    CHANNEL_INDEX = data.channelIndex || null;
    const basisTxt = j.basis === 'ly' ? ' · weighted by last-year units (start-of-year fallback)'
      : j.basis === 'ty' ? ' · weighted by this-year units'
      : j.basis === 'online' ? ' · weighted by online (CB Online) units' : '';
    status.textContent = `Channel index loaded: ${j.skus} SKUs · ${j.rows} customer shares · ${j.customers} customer names${basisTxt}.`;
    renderUploadAges(); renderChanMap();
    if (currentView === 'plan') renderPlan();
  } catch (err) { status.textContent = ''; alert('Read error: ' + err.message); }
}

/* ================= Change log + revert =================
   The server logs every file upload ('upload') and data-edit save ('edit') with a
   timestamp and a before-snapshot (kept for the most recent 5 revertable changes).
   The topbar quick menu reverts the last few; the full history lives in
   Settings → Changelog. Reverting restores the affected data files and reloads. */
async function fetchChangelog() {
  try { const j = await (await fetch('/api/changelog')).json(); CHANGELOG = (j && j.entries) || []; }
  catch { CHANGELOG = []; }
}
function clTime(iso) {
  const d = new Date(iso);
  if (isNaN(d)) return iso || '';
  return d.toLocaleDateString('en-GB', { day: '2-digit', month: 'short', year: '2-digit' })
    + ' ' + d.toLocaleTimeString('en-GB', { hour: '2-digit', minute: '2-digit' });
}
function clKindChip(k) {
  const m = { upload: ['cl-up', 'Upload'], edit: ['cl-ed', 'Edit'], revert: ['cl-rv', 'Revert'] };
  const [c, t] = m[k] || ['cl-ed', k];
  return `<span class="cl-kind ${c}">${esc(t)}</span>`;
}
function clRowHtml(e) {
  const cnt = e.count > 1 ? ` <span class="cl-count">×${e.count}</span>` : '';
  const rev = (e.revertable && !e.reverted)
    ? `<button class="cl-revert" data-cl="${esc(e.id)}" title="Undo this change — restores the data exactly as it was immediately before it">↺ Revert</button>` : '';
  const done = e.reverted ? '<span class="cl-done">reverted</span>' : '';
  return `<div class="cl-row"><span class="cl-time">${clTime(e.ts)}</span>${clKindChip(e.kind)}`
    + `<span class="cl-label">${esc(e.label)}${cnt}${e.detail ? `<span class="cl-detail">${esc(e.detail)}</span>` : ''}</span>${done}${rev}</div>`;
}
async function revertChange(id) {
  const e = CHANGELOG.find(x => x.id === id);
  if (!e) return;
  if (!confirm(`Revert this change?\n\n${e.label} — ${clTime(e.ts)}\n\nThis restores the data exactly as it was immediately before the change. Anything done since will be undone.`)) return;
  const status = document.getElementById('save-status'); status.textContent = 'Reverting…';
  try {
    const j = await (await fetch('/api/revert-change?id=' + encodeURIComponent(id), { method: 'POST' })).json();
    if (!j.ok) { status.textContent = ''; alert('Revert failed: ' + (j.error || 'unknown')); return; }
    await fetchChangelog();
    await loadYear(YEAR);          // reload the viewed year + globals from the restored files
    renderChangelog(); renderHistoryQuick();
    status.textContent = 'Change reverted';
    alert('Reverted: ' + e.label + '.');
  } catch (err) { status.textContent = ''; alert('Revert error: ' + err.message); }
}
// topbar quick menu — the 5 most recent revertable changes
function renderHistoryQuick() {
  const pop = document.getElementById('history-menu');
  if (!pop) return;
  const recent = CHANGELOG.filter(e => e.revertable && !e.reverted).slice(0, 5);
  const rows = recent.length ? recent.map(clRowHtml).join('') : '<div class="cl-empty">No revertable changes yet.</div>';
  pop.innerHTML = `<div class="cl-qhead">Recent changes</div><div class="cl-qlist">${rows}</div>`
    + `<div class="cl-qfoot"><a id="cl-fulllink">Full changelog →</a></div>`;
  const fl = document.getElementById('cl-fulllink');
  if (fl) fl.addEventListener('click', () => { closeHistoryMenu(); openSettings(); setSettingsTab('changelog'); renderChangelog(); });
  pop.querySelectorAll('.cl-revert').forEach(b => b.addEventListener('click', () => revertChange(b.dataset.cl)));
}
let CL_FILTER = 'all';
function renderChangelog() {
  const wrap = document.getElementById('changelog-list');
  if (!wrap) return;
  document.querySelectorAll('#changelog-panel .cl-fbtn').forEach(b => b.classList.toggle('on', b.dataset.f === CL_FILTER));
  const list = CHANGELOG.filter(e => CL_FILTER === 'all' || e.kind === CL_FILTER);
  wrap.innerHTML = list.length ? list.map(clRowHtml).join('') : '<div class="cl-empty">Nothing logged in this view yet.</div>';
  wrap.querySelectorAll('.cl-revert').forEach(b => b.addEventListener('click', () => revertChange(b.dataset.cl)));
}
function toggleHistoryMenu() {
  const pop = document.getElementById('history-menu');
  if (!pop) return;
  if (pop.classList.contains('open')) { closeHistoryMenu(); return; }
  fetchChangelog().then(() => {
    renderHistoryQuick();
    const r = document.getElementById('btn-history').getBoundingClientRect();
    pop.style.top = (r.bottom + 6) + 'px';
    pop.style.right = Math.max(8, window.innerWidth - r.right) + 'px';
    pop.classList.add('open');
    setTimeout(() => document.addEventListener('click', historyOutside), 0);
  });
}
function closeHistoryMenu() {
  const pop = document.getElementById('history-menu');
  if (pop) pop.classList.remove('open');
  document.removeEventListener('click', historyOutside);
}
function historyOutside(e) {
  if (!e.target.closest('#history-menu') && e.target.id !== 'btn-history') closeHistoryMenu();
}

/* ================= Arrivals view: upcoming container arrivals =================
   Joins the two global PO uploads (WEBSA Open PO lines <-> Qlik container bookings)
   with the loaded year's master (name / season / current stock by product code) —
   the live replacement for the manual "Container Arrivals Summary" workbook.
   Balance units = ordered − delivered (WEBSA outstanding); arrival date =
   delivery-to-CB else UK-port ETA (same convention as the Plan's PO row). */
let ARR_FILTER = '';
let ARR_PLAN = false;   // include plan-side orders that aren't on a PO yet (toolbar toggle)
const ARR_MONTHS = ['January', 'February', 'March', 'April', 'May', 'June', 'July', 'August', 'September', 'October', 'November', 'December'];
// Booking lead time deducted from a PO's WEBSA due date to get its estimated
// booking date. User-adjustable in the Arrivals toolbar; persisted in SETTINGS.
const ARR_LEAD_DEFAULT = { sailing: 50, grace: 7, inland: 7 };
function arrLead() {
  const s = SETTINGS.arr_lead || {};
  const pick = k => Number.isFinite(+s[k]) ? Math.max(0, Math.round(+s[k])) : ARR_LEAD_DEFAULT[k];
  return { sailing: pick('sailing'), grace: pick('grace'), inland: pick('inland') };
}
function arrLeadDays() { const l = arrLead(); return l.sailing + l.grace + l.inland; }
// Estimated booking date for an outstanding PO = its WEBSA due date − the total lead.
function arrBookDate(iso) {
  if (!iso) return '';
  const [y, m, d] = iso.split('-').map(Number);
  const dt = new Date(Date.UTC(y, m - 1, d));
  dt.setUTCDate(dt.getUTCDate() - arrLeadDays());
  return `${dt.getUTCFullYear()}-${String(dt.getUTCMonth() + 1).padStart(2, '0')}-${String(dt.getUTCDate()).padStart(2, '0')}`;
}
function arrMonthLabel(key) { return key === 'none' ? 'No due date' : `${ARR_MONTHS[+key.slice(5) - 1]} ${key.slice(0, 4)}`; }
function arrTodayIso() { const n = new Date(); return `${n.getFullYear()}-${String(n.getMonth() + 1).padStart(2, '0')}-${String(n.getDate()).padStart(2, '0')}`; }
function arrTodayUk() { const n = new Date(); return `${String(n.getDate()).padStart(2, '0')}-${String(n.getMonth() + 1).padStart(2, '0')}-${n.getFullYear()}`; }   // DD-MM-YYYY for export note + filename
function arrDow(iso) { const [y, m, d] = iso.split('-').map(Number); return ['Sun', 'Mon', 'Tue', 'Wed', 'Thu', 'Fri', 'Sat'][new Date(Date.UTC(y, m - 1, d)).getUTCDay()]; }

// Booked = every future-dated Qlik container leg (one card per PO+leg; a split PO
// appears on each of its containers). Awaiting = outstanding WEBSA POs with no dated
// booking at all — shown by due date, flagged overdue when that's already past.
function buildArrivalEvents() {
  const today = arrTodayIso();
  const skuByCode = new Map(M.skus.map(s => [s.code, s]));
  const poLines = po => (((PO_WEBSA.pos[po] || {}).lines) || [])
    .filter(l => l.outstanding > 0 && l.code !== 'POMARKETING')
    .map(l => ({ code: l.code, qty: l.outstanding, due: l.due, sku: skuByCode.get(l.code) || null }));
  const booked = [], awaiting = [];
  for (const po in PO_CONTAINERS.dates) {
    const dated = (PO_CONTAINERS.dates[po] || []).filter(l => l.deliveryCB || l.etaPort);
    for (const leg of dated) {
      const date = leg.deliveryCB || leg.etaPort;
      if (date < today) continue;
      booked.push({ po, date, leg, split: dated.length > 1, lines: poLines(po),
        supplier: (PO_WEBSA.pos[po] && PO_WEBSA.pos[po].supplier) || leg.supplier || '' });
    }
  }
  for (const po in PO_WEBSA.pos) {
    const legs = PO_CONTAINERS.dates && PO_CONTAINERS.dates[po];
    if (legs && legs.some(l => l.deliveryCB || l.etaPort)) continue;
    const lines = poLines(po);
    if (!lines.length) continue;
    const due = lines.map(l => l.due).find(Boolean) || '';
    awaiting.push({ po, date: due, lines, overdue: !!due && due < today, supplier: PO_WEBSA.pos[po].supplier || '' });
  }
  booked.sort((a, b) => a.date < b.date ? -1 : a.date > b.date ? 1 : a.po < b.po ? -1 : 1);
  awaiting.sort((a, b) => (a.date || '9999') < (b.date || '9999') ? -1 : 1);
  return { booked, awaiting };
}
/* ---- plan-side arrivals: the outlook the PO files can't see yet ----
   Two sources, both from the loaded year's plan, current week onwards:
     committed — order units sitting in a week with no matching PO/container booking
                 for that supplier (the same rule as the "No PO" tag), i.e. stock the
                 buyer has committed to in the plan but hasn't raised a PO for;
     proposed  — every proposed rebuy, which by definition has no PO.
   Grouped one event per supplier + arrival week + kind, so each reads like a container
   still to be booked. Arrival date = the w/c date of the plan week, so the same
   "book by = arrival − lead" maths as an awaiting PO applies. */
function buildPlanArrivals() {
  const out = [];
  if (!M || !M.skus) return out;
  const cur = SETTINGS.current_week || 1;
  const CC = SETTINGS.container_cbm || 68;
  const bySup = new Map();
  for (const sku of M.skus) {
    if (!bySup.has(sku.supplier)) bySup.set(sku.supplier, []);
    bySup.get(sku.supplier).push(sku);
  }
  for (const [supplier, skus] of bySup) {
    // the PO lookup reaches into the uploaded files — a problem there must not take the page down
    let sched = {};
    try { sched = supplierPoSchedule(supplier) || {}; } catch { sched = {}; }
    const buckets = new Map();                       // `week|kind` -> event
    const add = (week, kind, sku, qty) => {
      const key = week + '|' + kind;
      let ev = buckets.get(key);
      if (!ev) {
        ev = { plan: true, kind, po: '', supplier, week, date: weekIso(week), lines: [], cbm: 0 };
        buckets.set(key, ev);
        out.push(ev);
      }
      ev.lines.push({ code: sku.code, qty, due: '', sku });
      ev.cbm += qty * (+sku.cbm || 0);
    };
    for (const sku of skus) {
      const com = ORDERS[sku.id], prop = (PROPOSED && PROPOSED.get(sku.id)) || null;
      for (let w = cur; w <= WEEKS; w++) {
        const c = com ? (com[w - 1] || 0) : 0;
        if (c > 0.5 && !(sched[w] && sched[w].length)) add(w, 'committed', sku, c);
        const p = prop ? (prop[w - 1] || 0) : 0;
        if (p > 0.5) add(w, 'proposed', sku, p);
      }
    }
  }
  for (const ev of out) {
    ev.containers = ev.cbm / CC;
    ev.lines.sort((a, b) => b.qty - a.qty);
  }
  out.sort((a, b) => a.date < b.date ? -1 : a.date > b.date ? 1
    : a.supplier < b.supplier ? -1 : a.supplier > b.supplier ? 1 : a.kind < b.kind ? -1 : 1);
  return out;
}
// Recent selling rate from banked actual sales: mean units per week over the last N
// COMPLETED weeks (weeks 1..current-1 are the ones holding actuals). Returns null when
// there is no completed week to average yet, so early in a year it reads blank rather
// than as a misleading zero.
function arrAvgUnits(sku, n) {
  if (!sku) return null;
  const end = Math.max(0, (SETTINGS.current_week || 1) - 1);
  const start = Math.max(0, end - n);
  if (end <= start) return null;
  const a = sku.actual || [];
  let sum = 0;
  for (let w = start; w < end; w++) sum += (a[w] || 0);
  return sum / (end - start);
}
function arrMatch(ev, q) {
  if (!q) return true;
  if (ev.po.toLowerCase().includes(q) || (ev.supplier || '').toLowerCase().includes(q)) return true;
  if (ev.leg && (ev.leg.container || '').toLowerCase().includes(q)) return true;
  return ev.lines.some(l => l.code.toLowerCase().includes(q) || (l.sku && l.sku.name.toLowerCase().includes(q)));
}
function arrLinesHtml(lines) {
  if (!lines.length) return '<div class="arr-nolines">No outstanding product lines on the WEBSA report for this PO.</div>';
  const num = n => Math.round(n).toLocaleString('en-GB');
  const tot = lines.reduce((a, l) => a + l.qty, 0);
  return '<table class="arr-lines"><thead><tr><th>Product</th><th>Description</th><th>Season</th>'
    + '<th class="r">Balance units</th><th class="r">Current stock</th></tr></thead><tbody>'
    + lines.map(l => `<tr><td class="arr-code">${esc(l.code)}</td><td>${esc(l.sku ? l.sku.name : '—')}</td>`
      + `<td>${esc(l.sku ? (l.sku.season || '—') : '—')}</td><td class="r"><b>${num(l.qty)}</b></td>`
      + `<td class="r">${l.sku ? num(l.sku.stock_now || 0) : '—'}</td></tr>`).join('')
    + (lines.length > 1 ? `</tbody><tfoot><tr><td colspan="3">Total</td><td class="r"><b>${num(tot)}</b></td><td></td></tr></tfoot></table>` : '</tbody></table>');
}
function arrCardHtml(ev) {
  if (ev.plan) {
    const prop = ev.kind === 'proposed';
    const units = ev.lines.reduce((a, l) => a + l.qty, 0);
    return `<div class="arr-card arr-planc"><div class="arr-card-head">`
      + `<span class="arr-badge ${prop ? 'arr-propb' : 'arr-commb'}">${prop ? 'PROPOSED REBUY' : 'COMMITTED — NO PO'}</span>`
      + `<span class="arr-sup">${esc(ev.supplier || '—')}</span>`
      + `<span class="arr-cno" title="Estimated from the products' CBM at ${SETTINGS.container_cbm || 68} cbm per container">`
      + `&asymp; ${ev.containers.toFixed(1)} container${ev.containers >= 0.95 && ev.containers < 1.05 ? '' : 's'} &middot; ${fmt1(ev.cbm)} cbm &middot; ${Math.round(units).toLocaleString('en-GB')} units</span>`
      + `<span class="arr-dates">Plan week ${ev.week} (w/c ${fmtDate(ev.date)})`
      + `${ev.date ? ` &middot; book by ${fmtDate(arrBookDate(ev.date))}` : ''}</span></div>`
      + arrLinesHtml(ev.lines) + '</div>';
  }
  const lg = ev.leg || {};
  const st = (lg.status || '').toUpperCase();
  const badge = ev.leg
    ? `<span class="arr-badge ${st.includes('NOT') ? 'arr-notpaid' : 'arr-paid'}">${esc(lg.status || '—')}</span>`
    : `<span class="arr-badge ${ev.overdue ? 'arr-over' : 'arr-notpaid'}">${ev.overdue ? 'OVERDUE — NOT BOOKED' : 'NOT BOOKED'}</span>`;
  const dates = ev.leg
    ? `ETD ${fmtDate(lg.etd)} → UK port ${fmtDate(lg.etaPort)} → CB ${fmtDate(lg.deliveryCB)}`
    : `WEBSA due ${fmtDate(ev.date || null)}${ev.date ? ` · book by ${fmtDate(arrBookDate(ev.date))}` : ''}`;
  return `<div class="arr-card"><div class="arr-card-head">`
    + `<span class="po-chip po-clk" data-po="${esc(ev.po)}">${esc(ev.po)}</span>`
    + `<span class="arr-sup">${esc(ev.supplier || '—')}</span>${badge}`
    + (ev.split ? '<span class="arr-badge arr-splitb" title="This PO ships across more than one container — the balance shown is the whole PO\'s">SPLIT SHIPMENT</span>' : '')
    + (lg.container ? `<span class="arr-cno">${esc(lg.container)}</span>` : '')
    + `<span class="arr-dates">${dates}</span></div>`
    + arrLinesHtml(ev.lines) + '</div>';
}
function arrFilteredEvents() {
  const q = ARR_FILTER.trim().toLowerCase();
  const all = buildArrivalEvents();
  return { booked: all.booked.filter(ev => arrMatch(ev, q)), awaiting: all.awaiting.filter(ev => arrMatch(ev, q)),
           plan: ARR_PLAN ? buildPlanArrivals().filter(ev => arrMatch(ev, q)) : [] };
}
// Plan orders per estimated booking month — containers are an estimate from CBM,
// since nothing has been booked (or even raised) for these yet.
function arrPlanMonthCounts(plan) {
  const CC = SETTINGS.container_cbm || 68;
  const byMonth = new Map();
  for (const ev of plan) {
    const bd = arrBookDate(ev.date);
    const k = bd ? bd.slice(0, 7) : 'none';
    const g = byMonth.get(k) || { cbm: 0, units: 0, groups: 0 };
    g.cbm += ev.cbm; g.units += ev.lines.reduce((a, l) => a + l.qty, 0); g.groups++;
    byMonth.set(k, g);
  }
  return [...byMonth.keys()].sort().map(k => {
    const g = byMonth.get(k);
    return { key: k, label: arrMonthLabel(k), cbm: g.cbm, units: g.units, groups: g.groups, containers: g.cbm / CC };
  });
}
// One entry per estimated booking month, carrying both sides of the workload: real
// outstanding POs to book, and the plan's own orders with no PO. Both are keyed the
// same way (arrival − lead), so they belong on one tile; booked containers don't —
// those are counted by the month they LAND, and stay in their own row.
function arrBookingMonths(awaiting, plan) {
  const rows = new Map();
  const get = k => {
    let g = rows.get(k);
    if (!g) rows.set(k, g = { key: k, label: arrMonthLabel(k), pos: 0, containers: 0, cbm: 0, units: 0, groups: 0 });
    return g;
  };
  for (const m of arrBookMonthCounts(awaiting)) get(m.key).pos = m.count;
  for (const m of arrPlanMonthCounts(plan)) Object.assign(get(m.key), { containers: m.containers, cbm: m.cbm, units: m.units, groups: m.groups });
  return [...rows.values()].sort((a, b) => a.key < b.key ? -1 : a.key > b.key ? 1 : 0);   // 'none' sorts last
}
// Physical upcoming containers per 'YYYY-MM' (dedup by container no; PO as fallback key).
function arrMonthCounts(booked) {
  const byMonth = new Map();
  for (const ev of booked) {
    const k = ev.date.slice(0, 7);
    if (!byMonth.has(k)) byMonth.set(k, new Set());
    byMonth.get(k).add(ev.leg.container || ev.po);
  }
  return [...byMonth.keys()].sort().map(k => ({ key: k, label: arrMonthLabel(k), count: byMonth.get(k).size }));
}
// Outstanding POs to book per 'YYYY-MM', keyed by the month of their estimated
// booking date (WEBSA due − 64d) — how many containers must be booked each month.
function arrBookMonthCounts(awaiting) {
  const byMonth = new Map();
  for (const ev of awaiting) {
    const bd = arrBookDate(ev.date);
    const k = bd ? bd.slice(0, 7) : 'none';
    byMonth.set(k, (byMonth.get(k) || 0) + 1);
  }
  return [...byMonth.keys()].sort().map(k => ({ key: k, label: arrMonthLabel(k), count: byMonth.get(k) }));
}
// Wrap awaiting POs into alternately-shaded blocks by estimated booking month.
function arrBookMonthBlocks(awaiting, body) {
  const months = [];
  for (const ev of awaiting) {
    const bd = arrBookDate(ev.date);
    const key = bd ? bd.slice(0, 7) : 'none';
    if (!months.length || months[months.length - 1].key !== key) months.push({ key, label: arrMonthLabel(key), events: [] });
    months[months.length - 1].events.push(ev);
  }
  return months.map((mo, i) =>
    `<div class="arr-week${i % 2 ? ' wband' : ''}"><div class="arr-week-head">${esc(mo.label)}`
    + `<span class="awh-sub">est. booking month</span>`
    + `<span class="awh-n">${mo.events.length} to book</span></div>${body(mo.events)}</div>`).join('');
}
function arrBodyHtml() {
  const q = ARR_FILTER.trim().toLowerCase();
  const { booked, awaiting, plan } = arrFilteredEvents();
  const landCards = arrMonthCounts(booked).map(m =>
    `<div class="arr-mcard"><b>${m.count}</b><span>${esc(m.label)} · landing UK</span></div>`).join('');
  // one tile per booking month: outstanding POs alongside the plan's own orders
  const bookCards = arrBookingMonths(awaiting, plan).map(m => ARR_PLAN
    ? `<div class="arr-mcard arr-mbook arr-m2" title="${m.pos} outstanding PO${m.pos === 1 ? '' : 's'} to book`
      + ` · plan: ${Math.round(m.units).toLocaleString('en-GB')} units, ${fmt1(m.cbm)} cbm across ${m.groups} supplier week${m.groups === 1 ? '' : 's'}">`
      + `<div class="am2"><span class="am2v${m.pos ? '' : ' am2z'}"><b>${m.pos}</b><i>POs</i></span>`
      + `<span class="am2v am2p${m.containers ? '' : ' am2z'}"><b>&asymp;${m.containers.toFixed(1)}</b><i>plan</i></span></div>`
      + `<span>${esc(m.label)} · to book</span></div>`
    : `<div class="arr-mcard arr-mbook"><b>${m.pos}</b><span>${esc(m.label)} · to book</span></div>`).join('');
  const mcards = landCards + bookCards;
  // booked cards grouped into Mon–Sun week blocks (alternating band shading, like
  // the export), each holding its day sub-groups
  const days = arrWeekBlocks(booked, w => {
    const n = new Set(w.events.map(e => e.leg.container || e.po)).size;
    return `${n} container${n === 1 ? '' : 's'}`;
  }, evs => {
    let inner = '', cur = '';
    for (const ev of evs) {
      if (ev.date !== cur) { cur = ev.date; inner += `<div class="arr-day-head">${arrDow(ev.date)} ${fmtDate(ev.date)}</div>`; }
      inner += arrCardHtml(ev);
    }
    return inner;
  }) || `<div class="empty">${q ? 'No upcoming containers match the filter.' : 'No future-dated containers in the Qlik export.'}</div>`;
  const await_ = awaiting.length
    ? `<details class="arr-awaiting" open><summary>${awaiting.length} outstanding PO${awaiting.length === 1 ? '' : 's'} awaiting a container booking — grouped by estimated booking month (WEBSA due − ${arrLeadDays()} days)</summary>`
      + arrBookMonthBlocks(awaiting, evs => evs.map(arrCardHtml).join(''))
      + '</details>'
    : '';
  const planUnits = plan.reduce((a, ev) => a + ev.lines.reduce((b, l) => b + l.qty, 0), 0);
  const planSec = !ARR_PLAN ? ''
    : plan.length
      ? `<details class="arr-awaiting arr-plansec" open><summary>${plan.length} plan order group${plan.length === 1 ? '' : 's'} not on a PO `
        + `— committed stock with no PO plus proposed rebuys (${Math.round(planUnits).toLocaleString('en-GB')} units, `
        + `&asymp;${(plan.reduce((a, ev) => a + ev.cbm, 0) / (SETTINGS.container_cbm || 68)).toFixed(1)} containers), `
        + `grouped by estimated booking month</summary>`
        + arrBookMonthBlocks(plan, evs => evs.map(arrCardHtml).join(''))
        + '</details>'
      : `<div class="arr-plansec empty">${q ? 'No plan orders match the filter.'
          : `No committed-without-a-PO or proposed stock in the ${YEAR} plan from week ${SETTINGS.current_week} on.`}</div>`;
  return `<div class="arr-mcards">${mcards}</div>${days}${await_}${planSec}`;
}
// Monday of a date's calendar week + display label (plan week number when in-year,
// else just the w/c date — e.g. an overdue PO due back in a prior year).
function arrWeekInfo(iso) {
  const [y, m, d] = iso.split('-').map(Number);
  const dt = new Date(Date.UTC(y, m - 1, d));
  dt.setUTCDate(dt.getUTCDate() - (dt.getUTCDay() + 6) % 7);
  const mon = `${dt.getUTCFullYear()}-${String(dt.getUTCMonth() + 1).padStart(2, '0')}-${String(dt.getUTCDate()).padStart(2, '0')}`;
  const wk = isoToWeek(iso);
  return { key: mon, label: wk ? `Week ${wk}` : `w/c ${fmtDate(mon)}`, sub: wk ? `w/c ${fmtDate(mon)}` : '' };
}
// Wrap sorted events into alternately-shaded week blocks. `counts(w)` renders the
// block's count chip, `body(events)` its cards. Returns '' when there are no events.
function arrWeekBlocks(events, counts, body) {
  const weeks = [];
  for (const ev of events) {
    const wi = ev.date ? arrWeekInfo(ev.date) : { key: 'none', label: 'No due date', sub: '' };
    if (!weeks.length || weeks[weeks.length - 1].key !== wi.key) weeks.push({ ...wi, events: [] });
    weeks[weeks.length - 1].events.push(ev);
  }
  return weeks.map((w, i) =>
    `<div class="arr-week${i % 2 ? ' wband' : ''}"><div class="arr-week-head">${esc(w.label)}`
    + (w.sub ? `<span class="awh-sub">${esc(w.sub)}</span>` : '')
    + `<span class="awh-n">${counts(w)}</span></div>${body(w.events)}</div>`).join('');
}
// Loading port for an arrival/order event, from the supplier record in the plan (the same
// field that sets the lead time). The Qlik / WEBSA supplier name can differ in case or
// spacing from the plan's, so the event's own products identify the supplier first, then
// a loose name match. Suppliers with no port recorded fall back to their origin.
function arrPort(ev) {
  const norm = n => String(n || '').toLowerCase().replace(/[^a-z0-9]+/g, '');
  const recFor = name => {
    if (!name) return null;
    if (supByName.has(name)) return supByName.get(name);
    const k = norm(name);
    return M.suppliers.find(s => norm(s.name) === k) || null;
  };
  const viaSku = (ev.lines || []).map(l => l.sku && l.sku.supplier).find(Boolean);
  const rec = recFor(viaSku) || recFor(ev.supplier);
  return rec ? String(rec.port || rec.origin || '').trim() : '';
}
/* ---- Awaiting Booking sheet: Current Stock = the latest Buying Report reading ----
   Plan week 1 of a year starts on the Monday on/before 1 January (2026 → 29 Dec 2025,
   2027 → 28 Dec 2026), so the plan year + week for any date can be found without loading
   that year. A date in the overlap week belongs to the LATER year's W1 (it is chained). */
function planWeek1(year) {
  const d = new Date(Date.UTC(+year, 0, 1));
  d.setUTCDate(d.getUTCDate() - ((d.getUTCDay() + 6) % 7));
  return d;
}
function planYearWeek(iso) {                 // 'YYYY-MM-DD' → { year, week } in a plan year we hold
  if (!iso) return null;
  const [y, m, dd] = iso.split('-').map(Number);
  const t = Date.UTC(y, m - 1, dd);
  for (const yr of YEARS.slice().sort().reverse()) {
    const w = Math.floor((t - planWeek1(yr).getTime()) / (7 * 86400000)) + 1;
    if (w >= 1) return w <= WEEKS ? { year: yr, week: w } : null;
  }
  return null;
}
// Latest Buying Report stock per product code: the most recent Monday reading banked in the
// trading year (stock_snap at its newest stock_snap_weeks week). A product the report didn't
// list has no reading that week → 0. Returns { map: Map code → units, week, date }.
async function latestBuyingStock() {
  const today = planYearWeek(arrTodayIso());
  const yr = today ? today.year : YEAR;
  let master = M;
  if (String(yr) !== String(YEAR)) {
    try { master = (await (await fetch('/api/data?year=' + encodeURIComponent(yr))).json()).master || null; } catch { master = null; }
  }
  const weeks = (master && master.stock_snap_weeks) || {};
  const wk = Math.max(0, ...Object.keys(weeks).map(Number).filter(n => n >= 1 && n <= WEEKS));
  const map = new Map();
  if (master && wk) for (const s of master.skus) {
    const v = (s.stock_snap || [])[wk - 1];
    map.set(s.code, v == null ? 0 : Math.round(+v || 0));
  }
  return { map, week: wk, date: wk ? weeks[String(wk)] : null, year: yr };
}
// Export the page (as filtered on screen) to a shareable .xlsx — the client sends
// its already-joined rows so the workbook always matches what the user is looking at.
async function exportArrivals() {
  const { booked, awaiting, plan } = arrFilteredEvents();
  const line = l => {
    const a4 = arrAvgUnits(l.sku, 4), a12 = arrAvgUnits(l.sku, 12);
    const stock = l.sku ? Math.round(l.sku.stock_now || 0) : null;
    // weeks of cover the delivery buys: what's on hand PLUS what's landing, divided by
    // the recent selling rate. Blank when nothing has sold in the window — dividing by
    // a zero rate would read as infinite cover, which is not a number worth printing.
    const cover = (a4 > 0 && stock != null) ? +(((stock + l.qty) / a4).toFixed(1)) : null;
    return { code: l.code, name: l.sku ? l.sku.name : '', season: l.sku ? (l.sku.season || '') : '',
      qty: l.qty, stock, cover,
      avg4: a4 == null ? null : +a4.toFixed(1), avg12: a12 == null ? null : +a12.toFixed(1) };
  };
  const flt = ARR_FILTER.trim();
  // Awaiting sheet: Current Stock = the latest Buying Report reading (0 if the product wasn't on it)
  const br = await latestBuyingStock();
  const awaitLine = l => Object.assign(line(l), {
    stock: br.week ? (br.map.has(l.code) ? br.map.get(l.code) : 0) : (l.sku ? Math.round(l.sku.stock_now || 0) : 0) });
  const payload = {
    generated: `${arrTodayUk()}${flt ? ` · filtered: "${flt}"` : ''}`,
    lead: arrLead(),
    year: YEAR, containerCbm: SETTINGS.container_cbm || 68,
    plan: plan.map(ev => ({ date: ev.date, week: ev.week, supplier: ev.supplier, port: arrPort(ev), kind: ev.kind,
      cbm: +ev.cbm.toFixed(2), containers: +ev.containers.toFixed(2), bookDate: arrBookDate(ev.date) || null,
      lines: ev.lines.map(l => Object.assign(line(l), { cbm: +((l.qty * (+l.sku.cbm || 0)).toFixed(2)) })) })),
    months: arrMonthCounts(booked),
    booked: booked.map(ev => ({ date: ev.date, week: isoToWeek(ev.date) || null, po: ev.po, supplier: ev.supplier, port: arrPort(ev),
      container: ev.leg.container || '', status: ev.leg.status || '', split: ev.split,
      etd: ev.leg.etd || null, etaPort: ev.leg.etaPort || null, deliveryCB: ev.leg.deliveryCB || null,
      lines: ev.lines.map(line) })),
    awaiting: awaiting.map(ev => ({ date: ev.date || null, bookDate: arrBookDate(ev.date) || null, po: ev.po,
      supplier: ev.supplier, port: arrPort(ev), overdue: ev.overdue, lines: ev.lines.map(awaitLine) })),
    buyingReport: br.week ? `${br.year} W${br.week}${br.date ? ' (' + fmtUpDate(br.date) + ')' : ''}` : '',
  };
  const status = document.getElementById('save-status');
  status.textContent = 'Building arrivals workbook…';
  try {
    const r = await fetch('/api/export-arrivals', { method: 'POST', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify(payload) });
    if (!r.ok) throw new Error('server ' + r.status);
    const blob = await r.blob();
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url; a.download = `Upcoming Containers ${arrTodayUk()}.xlsx`;
    document.body.appendChild(a); a.click(); a.remove();
    setTimeout(() => URL.revokeObjectURL(url), 4000);
    status.textContent = 'Exported upcoming containers';
  } catch (e) { status.textContent = 'Export failed!'; alert('Arrivals export failed: ' + e.message); }
}
function renderArrivals() {
  const main = document.getElementById('main');
  ARR_PLAN = !!SETTINGS.arr_plan;   // persisted toggle (follows the loaded config / year)
  if (!poDataReady()) {
    main.innerHTML = '<div class="arr-wrap"><div class="empty">Upload the WEBSA Open PO and Qlik Container exports (Settings → File Imports) to build this page.</div></div>';
    return;
  }
  const L = arrLead();
  const leadInput = (id, label, val) => `<label class="arr-lead-f">${label}<input type="number" id="${id}" min="0" max="365" step="1" value="${val}"> days</label>`;
  main.innerHTML = `<div class="arr-wrap"><div class="arr-top"><h2>Upcoming containers</h2>`
    + `<input id="arr-search" type="search" placeholder="Filter by PO, product, supplier, container…" value="${esc(ARR_FILTER)}">`
    + `<label class="arr-plan-t" title="Add the ${YEAR} plan's own orders — committed stock with no PO raised, plus proposed rebuys — so you can see the full booking outlook before anything is officially raised. Included in the page and in the export.">`
    + `<input type="checkbox" id="arr-plan"${ARR_PLAN ? ' checked' : ''}> Include plan orders (no PO)</label>`
    + `<button id="btn-arr-export" title="Download this page as an Excel workbook to share with the team — respects the current filter and the plan-orders toggle">Export xlsx</button>`
    + `<span class="arr-note">Balance units = ordered − delivered (WEBSA Open PO) · arrival = delivery-to-CB, else UK-port ETA (Qlik) · current stock as of the last weekly data import · click a PO for full detail</span></div>`
    + `<div class="arr-leadbar"><span class="arr-lead-label" title="How far before a PO's due date the container must be booked. The est. booking date used for the ‘to book’ months is the due date minus this total.">Booking lead time</span>`
    + leadInput('arr-lead-sailing', 'Sailing', L.sailing)
    + leadInput('arr-lead-grace', 'Factory grace', L.grace)
    + leadInput('arr-lead-inland', 'UK inland', L.inland)
    + `<span class="arr-lead-total" id="arr-lead-total">= <b>${arrLeadDays()}</b> days before the PO due date</span></div>`
    + `<div id="arr-body">${arrBodyHtml()}</div></div>`;
  const inp = document.getElementById('arr-search');
  inp.addEventListener('input', () => { ARR_FILTER = inp.value; document.getElementById('arr-body').innerHTML = arrBodyHtml(); });
  document.getElementById('btn-arr-export').addEventListener('click', exportArrivals);
  document.getElementById('arr-plan').addEventListener('change', e => {
    ARR_PLAN = e.target.checked;
    SETTINGS.arr_plan = ARR_PLAN; markDirty();
    document.getElementById('arr-body').innerHTML = arrBodyHtml();
  });
  ['arr-lead-sailing', 'arr-lead-grace', 'arr-lead-inland'].forEach(id =>
    document.getElementById(id).addEventListener('change', arrApplyLead));
}
// Read the three lead inputs, persist them, and re-render with the new booking dates.
function arrApplyLead() {
  const g = id => Math.max(0, Math.min(365, parseInt(document.getElementById(id).value, 10) || 0));
  const v = { sailing: g('arr-lead-sailing'), grace: g('arr-lead-grace'), inland: g('arr-lead-inland') };
  SETTINGS.arr_lead = v; markDirty();
  document.getElementById('arr-lead-sailing').value = v.sailing;   // reflect clamped values
  document.getElementById('arr-lead-grace').value = v.grace;
  document.getElementById('arr-lead-inland').value = v.inland;
  document.getElementById('arr-lead-total').innerHTML = `= <b>${arrLeadDays()}</b> days before the PO due date`;
  document.getElementById('arr-body').innerHTML = arrBodyHtml();
}

function setView(v) {
  currentView = v;
  savePref('tp_view', v);
  document.querySelectorAll('.tab').forEach(t => t.classList.toggle('active', t.dataset.view === v));
  document.getElementById('sidebar').style.display = v === 'plan' ? '' : 'none';
  document.getElementById('main').classList.toggle('plan', v === 'plan');
  if (v === 'plan') renderPlan();
  else if (v === 'arrivals') renderArrivals();
  else if (v === 'warehouse') renderWarehouse();
  else if (v === 'graveyard') renderGraveyard();
  else if (v === 'alerts') renderAlerts();
  else renderSummary();
  updateGraveyardTab();
  updateAlertsTab();
}
function updateGraveyardTab() {
  const el = document.getElementById('gy-count');
  if (!el || !M) return;
  const n = M.skus.filter(isRemoved).length;
  el.textContent = n ? String(n) : '';
}

/* ================= Alerts =================
   One page gathering everything in the loaded year that needs attention, most urgent first:
     • product alerts — every condition tag whose Alert switch is on (Settings → Tags &
       Alerts), each with the figures that matter for it (lost sales, excess stock £, margin…);
     • order & PO alerts — proposed rebuys / committed plan lines whose order-by date
       (arrival week − supplier lead time) is due, and open POs still to book on a container;
     • plan alerts — warehouse space over capacity, file imports out of date.
   Nothing is stored but dismissals: SETTINGS.alerts_dismissed[key] = signature. A dismissed
   alert stays hidden until its signature changes (e.g. the stock-out week moves) or it
   clears — a cleared alert's dismissal is dropped, so if it comes back it shows again. */
const PLAN_ALERT_DEFS = [
  { id: 'order', label: 'Rebuys to order', sev: 'bad',
    params: [{ k: 'weeks', lbl: 'order-by date within the next N weeks', def: 2, step: 1 }],
    desc: 'Proposed rebuys whose order-by date (arrival week − supplier lead time) is due or already past.' },
  { id: 'unpo', label: 'Committed, no PO', sev: 'bad',
    params: [{ k: 'weeks', lbl: 'order-by date within the next N weeks', def: 4, step: 1 }],
    desc: 'Committed plan orders with no matching PO or container booking, by supplier and arrival week.' },
  { id: 'book', label: 'POs to book', sev: 'warn',
    params: [{ k: 'days', lbl: 'book-by date within the next N days', def: 14, step: 1 }],
    desc: 'Open WEBSA POs with no container booking yet. Book by = PO due date − the Arrivals lead time.' },
  { id: 'space', label: 'Warehouse space', sev: 'warn',
    params: [{ k: 'pct', lbl: 'utilisation above %', def: 100, step: 5 }],
    desc: 'Weeks ahead where pallet & racking, large pallet or stillage space runs over capacity.' },
  { id: 'imports', label: 'Imports out of date', sev: 'info', params: [],
    desc: 'File imports not refreshed within their cadence (Settings → File Imports).' },
  { id: 'minval', label: 'Minimum value', sev: 'info',
    params: [{ k: 'gbp', lbl: 'leave out product warnings worth less than £', def: 1000, step: 100 }],
    desc: 'Keeps the Alerts tab to what matters: product warnings (overstock, trending, no recent sales, low margin…) below this £ figure are left out. Urgent alerts always show.' },
];
const PLAN_ALERT_DEF = Object.fromEntries(PLAN_ALERT_DEFS.map(d => [d.id, d]));
function planAlertCfg() {
  const saved = (SETTINGS && SETTINGS.alerts) || {};
  const out = {};
  for (const d of PLAN_ALERT_DEFS) {
    const s = saved[d.id] || {};
    const p = {};
    for (const pr of d.params) p[pr.k] = Number.isFinite(+s[pr.k]) ? +s[pr.k] : pr.def;
    out[d.id] = { on: s.on != null ? !!s.on : true, p };
  }
  return out;
}
function planAlertSettingsHtml() {
  const cfg = planAlertCfg();
  return PLAN_ALERT_DEFS.map(d => {
    const c = cfg[d.id];
    const params = d.params.map(pr =>
      `<label class="tsr-p">${esc(pr.lbl)}<input type="number" step="${pr.step}" data-pa="${d.id}" data-pa-p="${pr.k}" value="${c.p[pr.k]}"></label>`).join('');
    return `<div class="tsr${c.on ? '' : ' off'}">
      <label class="tsr-on"><input type="checkbox" data-pa="${d.id}" data-pa-on="1"${c.on ? ' checked' : ''}>
        <span class="tag-chip tg-${d.sev}">${esc(d.label)}</span></label>
      <div class="tsr-mid"><div class="tsr-desc">${esc(d.desc)}</div>
        <div class="tsr-params">${params || '<span class="muted-note">No threshold.</span>'}</div></div>
      <div class="tsr-right"></div>
    </div>`;
  }).join('');
}

const SEV_LABEL = { bad: 'Urgent', warn: 'Warning', good: 'Positive', info: 'Info' };
let ALERT_CACHE = null;                     // { sections, byKey } — dropped by tagsInvalidate()
let AL_FILTER = '';
let AL_SEV = loadPref('tp_al_sev', 'all');  // all | bad | warn | other
let AL_SHOW_DIS = false;
let AL_DETAIL = null;                       // alert type opened from its tile (null = the tile overview)

const alN = n => Math.round(+n || 0).toLocaleString('en-GB');
const alPct = v => v == null ? '–' : (v > 0 ? '+' : '') + Math.round(v) + '%';
const alCover = v => v == null || !isFinite(v) ? '–' : (v >= 99 ? '99+' : (+v).toFixed(1));
// "W12 16 Mar"; a week before this plan year starts (an order-by date for an early
// arrival) reads as its w/c date in the previous year instead of a negative week number.
function alWk(w) {
  if (w >= 1 && w <= WEEKS) return `W${w} <span class="al-dim">${esc(weekDate(w))}</span>`;
  if (w > WEEKS) return `w/c ${esc(weekDate(w))} <span class="al-dim">${+YEAR + 1}</span>`;
  return w < 1 ? `w/c ${esc(weekDate(w))} <span class="al-dim">${+YEAR - 1}</span>` : '–';
}
// Plan week number of today in the LOADED year's numbering (≤ 0 before it starts, > 53 after).
function todayPlanWeek() {
  const base = (M && M.week1_start) || '2025-12-29';
  const [y, m, d] = base.split('-').map(Number);
  const n = new Date();
  return Math.floor((Date.UTC(n.getFullYear(), n.getMonth(), n.getDate()) - Date.UTC(y, m - 1, d)) / (7 * 86400000)) + 1;
}
function alIsoPlusDays(days) {
  const n = new Date();
  const dt = new Date(Date.UTC(n.getFullYear(), n.getMonth(), n.getDate() + days));
  return dt.toISOString().slice(0, 10);
}
// First stock-out at/after week index `from` (stock gone while forecast expects sales),
// how long it lasts, the demand lost meanwhile and whether a proposed rebuy would fill it.
function alStockGap(sku, r, from) {
  let out = -1;
  for (let w = Math.max(0, from); w < WEEKS; w++) if (r.stock[w] <= 0 && r.forecast[w] > 0) { out = w; break; }
  if (out < 0) return null;
  let back = -1, lost = 0;
  for (let w = out; w < WEEKS; w++) { if (r.stock[w] > 0) { back = w; break; } lost += r.forecast[w] || 0; }
  const end = back < 0 ? WEEKS : back;
  const rc = RESC.get(sku.id);
  let fix = 0;
  if (rc) for (let w = out; w < end; w++) if (rc.stock[w] > 0) { fix = w + 1; break; }
  return { out: out + 1, back: back < 0 ? 0 : back + 1, weeks: end - out, lostU: lost, lostGBP: lost * (+sku.asp || 0), fix };
}
function alPastDue(iso, today) {
  const wks = Math.floor((Date.parse(today) - Date.parse(iso)) / (7 * 86400000));
  return wks >= 8 ? `${wks} wks past due — close or chase?` : wks >= 1 ? `${wks} wk${wks === 1 ? '' : 's'} past due` : 'due date passed';
}
function alNextArrival(sku, from) {
  const com = ORDERS[sku.id] || EMPTY53;
  for (let w = Math.max(0, from); w < WEEKS; w++) if ((com[w] || 0) > 0.5) return w + 1;
  return 0;
}
function alBackCell(g) {
  if (!g) return '–';
  const fix = g.fix ? `<div class="al-note">proposed rebuy restocks W${g.fix}</div>` : '';
  return (g.back ? `W${g.back} <span class="al-dim">${g.weeks} wk${g.weeks === 1 ? '' : 's'} out</span>`
                 : `<span class="al-neg">nothing due in ${YEAR}</span>`) + fix;
}
// Per-tag table columns ([header, cell(ctx)]), sort impact (£, biggest first), the
// dismissal signature, and the section's headline total.
const AL_GBP = n => fmtGBPk(Math.round(+n || 0));
const ALERT_PRODUCT = {
  reorder: {
    prep: c => { c.ro = reorderInfo(c.sku, c.m, c.p, c.r); },
    sev: c => c.ro && c.ro.orderBy <= todayPlanWeek() ? 'bad' : 'warn',
    cols: [['Stock', c => alN(c.ro.stock)], ['On order', c => c.ro.onOrder ? alN(c.ro.onOrder) : '<span class="al-neg">none</span>'],
           ['Selling / wk', c => `${(+c.ro.rate).toFixed(1)}` + (c.ro.stale
             ? `<div class="al-warn">forecast only ${(+c.ro.fc0).toFixed(1)} / wk</div>` : '')],
           ['Runs out', c => c.ro.left < 0.5 ? '<span class="al-neg">now</span>' : `${alWk(c.ro.runOut)}<div class="al-dim">${(+c.ro.left).toFixed(1)} wks</div>`],
           ['Order by', c => { const late = todayPlanWeek() - c.ro.orderBy;
             if (late > 0) return `<span class="al-neg">now</span><div class="al-dim">was due ${c.ro.orderBy >= 1 && c.ro.orderBy <= WEEKS ? 'W' + c.ro.orderBy : 'w/c ' + esc(weekDate(c.ro.orderBy))} · ${c.ro.lead} wk lead</div>`;
             return `${alWk(c.ro.orderBy)}<div class="${late === 0 ? 'al-warn' : 'al-dim'}">${late === 0 ? 'this week' : `in ${-late} wk${late === -1 ? '' : 's'}`} · ${c.ro.lead} wk lead</div>`; }],
           ['Suggested qty', c => `${alN(c.ro.qty)}<div class="al-dim">≈ ${c.p.cover} wks after arrival</div>`],
           ['FOB', c => fmtGBP(c.ro.qty * (+c.sku.fob || 0))]],
    impact: c => c.ro ? c.ro.qty * (+c.sku.asp || 0) : 0, sig: c => c.ro ? c.ro.orderBy : '',
    total: t => `${AL_GBP(t)} sales value to reorder` },
  oos: {
    prep: c => { c.g = alStockGap(c.sku, c.r, c.cur - 1); },
    cols: [['Stock', c => alN(c.m.stock)], ['Next 4 wks demand', c => alN(c.m.fcNext4)],
           ['Back in stock', c => alBackCell(c.g)], ['Lost sales est.', c => c.g ? fmtGBP(c.g.lostGBP) : '–']],
    impact: c => c.g ? c.g.lostGBP : 0, sig: c => c.g ? c.g.back : '',
    total: t => `${AL_GBP(t)} lost sales est. until restocked` },
  stockout: {
    prep: c => { c.g = alStockGap(c.sku, c.r, c.cur - 1); },
    cols: [['Stock', c => alN(c.m.stock)], ['Cover', c => alCover(c.m.cover)],
           ['Runs out', c => c.g ? alWk(c.g.out) : '–'], ['Back in stock', c => alBackCell(c.g)],
           ['Lost sales est.', c => c.g ? fmtGBP(c.g.lostGBP) : '–']],
    impact: c => c.g ? c.g.lostGBP : 0, sig: c => c.g ? c.g.out + '>' + c.g.back : '',
    total: t => `${AL_GBP(t)} lost sales est.` },
  understocked: { money: true,
    prep: c => { c.next = alNextArrival(c.sku, c.cur - 1); },
    cols: [['Stock', c => alN(c.m.stock)], ['Cover', c => alCover(c.m.cover)],
           ['Forecast to come', c => alN(c.m.fcRest)], ['Next arrival', c => c.next ? alWk(c.next) : '<span class="al-neg">none</span>']],
    impact: c => c.m.fcRest * (+c.sku.asp || 0) },
  overstocked: { money: true,
    prep: c => { c.ex = c.m.cover > 0 ? c.m.stock * Math.max(0, 1 - c.p.cover / c.m.cover) : 0; },
    cols: [['Stock', c => alN(c.m.stock)], ['Cover', c => alCover(c.m.cover)],
           ['Excess units', c => alN(c.ex)], ['Excess at landed', c => fmtGBP(c.ex * (+c.sku.landed || 0))]],
    impact: c => c.ex * (+c.sku.landed || 0),
    total: t => `${AL_GBP(t)} excess stock at landed cost` },
  trendup: { money: true,
    prep: c => { c.t = recentTrend(c.sku, c.r, c.p.weeks); },
    cols: [['Sold', c => alN(c.t && c.t.act)], ['Forecast', c => alN(c.t && c.t.fc)],
           ['Vs forecast', c => `<span class="al-pos">${alPct(c.t && c.t.pct)}</span>`],
           ['Stock', c => alN(c.m.stock)], ['Cover', c => alCover(c.m.cover)]],
    head: c => `Last ${c.p.weeks} wks`,
    impact: c => c.t ? Math.abs(c.t.act - c.t.fc) * (+c.sku.asp || 0) : 0 },
  trenddown: { money: true,
    prep: c => { c.t = recentTrend(c.sku, c.r, c.p.weeks); },
    cols: [['Sold', c => alN(c.t && c.t.act)], ['Forecast', c => alN(c.t && c.t.fc)],
           ['Vs forecast', c => `<span class="al-neg">${alPct(c.t && c.t.pct)}</span>`],
           ['Stock', c => alN(c.m.stock)], ['Cover', c => alCover(c.m.cover)]],
    head: c => `Last ${c.p.weeks} wks`,
    impact: c => c.t ? Math.abs(c.t.act - c.t.fc) * (+c.sku.asp || 0) : 0 },
  overselling: { money: true,
    cols: [['Sales YTD', c => fmtGBP(c.m.ytdAct)], ['Forecast YTD', c => fmtGBP(c.m.ytdFc)],
           ['Vs forecast', c => `<span class="al-pos">${alPct(c.m.ytdPct)}</span>`]],
    impact: c => Math.abs((c.m.ytdAct || 0) - (c.m.ytdFc || 0)) },
  underselling: { money: true,
    cols: [['Sales YTD', c => fmtGBP(c.m.ytdAct)], ['Forecast YTD', c => fmtGBP(c.m.ytdFc)],
           ['Vs forecast', c => `<span class="al-neg">${alPct(c.m.ytdPct)}</span>`]],
    impact: c => Math.abs((c.m.ytdAct || 0) - (c.m.ytdFc || 0)),
    total: t => `${AL_GBP(t)} behind forecast YTD` },
  nosales: { money: true,
    cols: [['Stock', c => alN(c.m.stock)], ['Stock at landed', c => fmtGBP(c.m.stock * (+c.sku.landed || 0))],
           ['Last sale', c => c.m.lastSale ? alWk(c.m.lastSale) : `none in ${YEAR}`], ['Status', c => statusBadge(c.sku.status)]],
    impact: c => c.m.stock * (+c.sku.landed || +c.sku.asp || 0),
    total: t => `${AL_GBP(t)} stock not moving` },
  nlorder: {
    prep: c => { c.next = alNextArrival(c.sku, c.cur - 1); },
    cols: [['On order', c => alN(c.m.comFuture)], ['First arrival', c => alWk(c.next)],
           ['FOB value', c => fmtGBP(c.m.comFuture * (+c.sku.fob || 0))], ['Stock', c => alN(c.m.stock)]],
    impact: c => c.m.comFuture * (+c.sku.fob || 0),
    total: t => `${AL_GBP(t)} FOB still on order` },
  lowmargin: { money: true,
    cols: [['ASP', c => fmtGBP2(c.sku.asp)], ['Landed', c => fmtGBP2(c.sku.landed)],
           ['Margin', c => `<span class="${c.m.margin < 0 ? 'al-neg' : ''}">${(+c.m.margin).toFixed(1)}%</span>`],
           ['Forecast to come', c => fmtGBP(c.m.fcRest * (+c.sku.asp || 0))]],
    impact: c => c.m.fcRest * (+c.sku.asp || 0), sig: c => Math.round(c.m.margin) },
  rundown: { money: true,
    cols: [['Stock', c => alN(c.m.stock)], ['Stock at landed', c => fmtGBP(c.m.stock * (+c.sku.landed || 0))],
           ['Left at year end', c => alN(c.r.stock[WEEKS - 1])]],
    impact: c => c.m.stock * (+c.sku.landed || 0) },
  slow: { money: true,
    cols: [['Year forecast', c => alN(c.m.fcYear)], ['Stock', c => alN(c.m.stock)], ['Status', c => statusBadge(c.sku.status)]],
    impact: c => c.m.stock * (+c.sku.landed || 0) },
  nocost: {
    cols: [['Missing', c => ['fob', 'landed', 'asp'].filter(k => !(+c.sku[k] > 0)).map(k => k === 'asp' ? 'ASP' : k === 'fob' ? 'FOB' : 'Landed').join(', ')]],
    impact: c => c.m.fcRest },
  nospace: {
    cols: [['Missing', c => [!(+c.sku.fpq > 0) ? 'units per pallet' : '', !c.sku.pallet_type ? 'storage type' : ''].filter(Boolean).join(', ')],
           ['Stock', c => alN(c.m.stock)]],
    impact: c => c.m.stock },
};
const ALERT_PRODUCT_DEFAULT = {
  cols: [['Stock', c => alN(c.m.stock)], ['Cover', c => alCover(c.m.cover)], ['Forecast to come', c => alN(c.m.fcRest)]],
  impact: c => c.m.fcRest * (+c.sku.asp || 0) };
function fmtGBP2(n) { return +n > 0 ? '£' + (+n).toFixed(2) : '–'; }

// Section groups, in page order; each lists its sections (tag ids or plan-alert ids).
const ALERT_GROUPS = [
  { name: 'Orders & POs', ids: ['reorder', 'order', 'unpo', 'book', 'nlorder'] },
  { name: 'Stock', ids: ['oos', 'stockout', 'understocked', 'overstocked', 'nosales', 'rundown', 'rebuy', 'nopo'] },
  { name: 'Sales vs forecast', ids: ['trenddown', 'underselling', 'trendup', 'overselling', 'slow'] },
  { name: 'Warehouse & data', ids: ['space', 'imports', 'lowmargin', 'nocost', 'nospace', 'npd'] },
];

function buildAlerts() {
  if (ALERT_CACHE) return ALERT_CACHE;
  const sections = new Map();
  if (!M || !M.skus || !RES) return (ALERT_CACHE = { sections, byKey: new Map() });
  if (!ALERT_TAGS) buildTags();
  const cur = SETTINGS.current_week || 1, tcfg = tagCfg(), pcfg = planAlertCfg();
  const minGbp = pcfg.minval.on ? Math.max(0, +pcfg.minval.p.gbp || 0) : 0;
  const sec = (id, def, extra) => {
    if (!sections.has(id)) sections.set(id, Object.assign({ id, label: def.label, sev: def.sev, desc: def.desc, items: [] }, extra || {}));
    return sections.get(id);
  };
  // ---- product alerts (tags with their Alert switch on) ----
  for (const sku of M.skus) {
    const ids = ALERT_TAGS.get(sku.id);
    if (!ids || !ids.length) continue;
    const r = RES.get(sku.id), m = TAG_METRICS.get(sku.id) || {};
    for (const id of ids) {
      if (id === 'stockout' && ids.includes('oos')) continue;     // already out — one alert is enough
      if (id === 'underselling' && ids.includes('trenddown')) continue;
      if (id === 'overselling' && ids.includes('trendup')) continue;
      const def = TAG_DEF[id], spec = ALERT_PRODUCT[id] || ALERT_PRODUCT_DEFAULT;
      const c = { sku, r, m, p: tcfg[id].p, cur };
      try {
        if (spec.prep) spec.prep(c);
        if (minGbp > 0 && spec.money && def.sev !== 'bad' && (+spec.impact(c) || 0) < minGbp) continue;
        const s = sec(id, def, { kind: 'product', term: def.term, spec, params: tcfg[id].p });
        s.items.push({ key: `${YEAR}|${id}|${sku.code}`, sig: String(spec.sig ? spec.sig(c) : ''), sev: spec.sev ? spec.sev(c) : def.sev,
          sku, supplier: sku.supplier, find: `${sku.code} ${sku.name || ''} ${sku.supplier || ''}`.toLowerCase(),
          impact: +spec.impact(c) || 0, cells: spec.cols.map(([, f]) => f(c)) });
      } catch { /* one bad product never takes the page down */ }
    }
  }
  // ---- rebuys to order / committed with no PO (from the plan-side arrivals) ----
  const tw = todayPlanWeek();
  for (const kind of ['order', 'unpo']) {
    if (!pcfg[kind].on) continue;
    sec(kind, PLAN_ALERT_DEF[kind], { kind: 'supply' });
  }
  if (pcfg.order.on || pcfg.unpo.on) {
    let evs = [];
    try { evs = buildPlanArrivals(); } catch { evs = []; }
    for (const ev of evs) {
      const id = ev.kind === 'proposed' ? 'order' : 'unpo';
      if (!pcfg[id].on) continue;
      if (id === 'unpo' && !poDataReady()) continue;            // can't tell "no PO" without the PO files
      const lead = leadWeeks(supByName.get(ev.supplier));
      const by = ev.week - lead;
      if (by > tw + pcfg[id].p.weeks) continue;
      const units = ev.lines.reduce((a, l) => a + l.qty, 0);
      const fob = ev.lines.reduce((a, l) => a + l.qty * (+(l.sku && l.sku.fob) || 0), 0);
      const late = tw - by;
      const byTxt = late > 0 ? `${alWk(by)}<div class="al-neg">${late} wk${late === 1 ? '' : 's'} overdue</div>`
                  : late === 0 ? `${alWk(by)}<div class="al-warn">this week</div>`
                  : `${alWk(by)}<div class="al-dim">in ${-late} wk${late === -1 ? '' : 's'}</div>`;
      const codes = ev.lines.map(l => l.code);
      sections.get(id).items.push({ key: `${YEAR}|${id}|${ev.supplier}|${ev.week}`, sig: String(Math.round(units)),
        sev: late > 0 ? 'bad' : 'warn', supplier: ev.supplier, week: ev.week,
        find: `${ev.supplier} ${codes.join(' ')}`.toLowerCase(), impact: fob,
        cells: [`<a data-sup="${esc(ev.supplier)}" data-wk="${ev.week}">${esc(titleCase(ev.supplier))}</a>`,
                alWk(ev.week), byTxt, `<span class="al-dim">${lead} wks</span>`, alN(units), ev.cbm.toFixed(1),
                ev.containers.toFixed(2), fmtGBP(fob),
                `<span class="al-codes" title="${esc(codes.join(', '))}">${esc(codes.slice(0, 3).join(', '))}${codes.length > 3 ? ` +${codes.length - 3}` : ''}</span>`] });
    }
  }
  // ---- open POs still to book ----
  if (pcfg.book.on && poDataReady()) {
    const s = sec('book', PLAN_ALERT_DEF.book, { kind: 'po' });
    let ev = { awaiting: [] };
    try { ev = buildArrivalEvents(); } catch { /* PO files unreadable */ }
    const today = arrTodayIso(), horizon = alIsoPlusDays(pcfg.book.p.days);
    for (const a of ev.awaiting) {
      if (!a.date) continue;
      const by = arrBookDate(a.date);
      if (by > horizon) continue;
      const units = a.lines.reduce((x, l) => x + l.qty, 0);
      const fob = a.lines.reduce((x, l) => x + l.qty * (+(l.sku && l.sku.fob) || 0), 0);
      const sevI = (a.overdue || by < today) ? 'bad' : 'warn';
      s.items.push({ key: `g|book|${a.po}`, sig: a.date, sev: sevI, supplier: a.supplier, global: true,
        find: `${a.po} ${a.supplier} ${a.lines.map(l => l.code).join(' ')}`.toLowerCase(), impact: fob,
        cells: [`<b>${esc(a.po)}</b>`, `<a data-sup="${esc(a.supplier)}">${esc(titleCase(a.supplier))}</a>`,
                fmtDate(a.date) + (a.overdue ? `<div class="al-neg">${alPastDue(a.date, today)}</div>` : ''),
                fmtDate(by) + (by < today && !a.overdue ? '<div class="al-neg">late to book</div>' : ''),
                alN(units), String(a.lines.length), fmtGBP(fob)] });
    }
  }
  // ---- warehouse space over capacity (current week onwards) ----
  if (pcfg.space.on) {
    const s = sec('space', PLAN_ALERT_DEF.space, { kind: 'plan' });
    try {
      const d = whSeries(null), lim = pcfg.space.p.pct / 100;
      const sides = [['Pallets & racking', d.rackUse, d.rackTotal], ['Large pallets', d.largeUse, d.largeTotal], ['Stillages', d.stillUse, d.stillTotal]];
      for (const [name, use, total] of sides) {
        if (!(total > 0)) continue;
        let first = 0, n = 0, peak = 0, peakW = 0;
        for (let w = Math.max(0, cur - 1); w < WEEKS; w++) {
          if (use[w] > lim) { n++; if (!first) first = w + 1; }
          if (use[w] > peak) { peak = use[w]; peakW = w + 1; }
        }
        if (!n) continue;
        s.items.push({ key: `${YEAR}|space|${name}`, sig: String(first), sev: peak > 1 ? 'bad' : 'warn', find: name.toLowerCase(),
          impact: peak, cells: [`<a data-view="warehouse">${esc(name)}</a>`, String(n), alWk(first),
            `${Math.round(peak * 100)}% <span class="al-dim">W${peakW}</span>`, alN(total)] });
      }
    } catch { /* capacity settings incomplete */ }
  }
  // ---- imports out of date ----
  if (pcfg.imports.on) {
    const s = sec('imports', PLAN_ALERT_DEF.imports, { kind: 'plan' });
    for (const g of importGroups()) for (const id of g.items) {
      const def = IMPORT_DEF[id]; if (!def || def.noAlert) continue;
      const iso = def.when(), f = importFreshness(iso, g.cadence);
      if (f.cls !== 'if-old') continue;
      s.items.push({ key: `g|imp|${id}`, sig: String(iso || ''), sev: g.cadence === 'weekly' ? 'warn' : 'info', global: true,
        find: def.label.toLowerCase(), impact: g.cadence === 'weekly' ? 1 : 0,
        cells: [`<a data-imports="1">${esc(def.label)}</a>`, esc(g.cadence), iso ? esc(fmtUpDate(iso)) : 'never', esc(f.t)] });
    }
  }
  const byKey = new Map();
  for (const s of sections.values()) {
    s.items.sort((a, b) => (a.sev === b.sev ? 0 : a.sev === 'bad' ? -1 : b.sev === 'bad' ? 1 : 0) || b.impact - a.impact
      || String(a.sku ? a.sku.code : a.key).localeCompare(String(b.sku ? b.sku.code : b.key)));
    for (const it of s.items) byKey.set(it.key, it);
  }
  return (ALERT_CACHE = { sections, byKey });
}
const ALERT_HEADS = {
  order: ['Supplier', 'Arrives', 'Order by', 'Lead', 'Units', 'CBM', 'Containers', 'FOB', 'Products'],
  unpo: ['Supplier', 'Arrives', 'Order by', 'Lead', 'Units', 'CBM', 'Containers', 'FOB', 'Products'],
  book: ['PO', 'Supplier', 'Due', 'Book by', 'Units', 'Lines', 'FOB'],
  space: ['Storage', 'Weeks over', 'First week over', 'Peak', 'Capacity'],
  imports: ['Import', 'Cadence', 'Last updated', 'Status'],
};
function alDismissed() { SETTINGS.alerts_dismissed = SETTINGS.alerts_dismissed || {}; return SETTINGS.alerts_dismissed; }
function alIsDismissed(it) { const d = (SETTINGS && SETTINGS.alerts_dismissed) || {}; return d[it.key] != null && d[it.key] === it.sig; }
// Forget dismissals that no longer apply (the alert cleared, or its signature moved on) —
// only for this year's keys and the global ones, never another year's.
function alPruneDismissed() {
  const d = (SETTINGS && SETTINGS.alerts_dismissed) || {};
  const { byKey } = buildAlerts();
  let changed = false;
  for (const k of Object.keys(d)) {
    if (!(k.startsWith(YEAR + '|') || k.startsWith('g|'))) continue;
    const it = byKey.get(k);
    if (!it || it.sig !== d[k]) { delete d[k]; changed = true; }
  }
  if (changed) { labelNextSave('Alerts: cleared dismissals'); markDirty(); }
}
function alVisible(it) {
  if (AL_SEV === 'bad' && it.sev !== 'bad') return false;
  if (AL_SEV === 'warn' && it.sev !== 'warn') return false;
  if (AL_SEV === 'other' && (it.sev === 'bad' || it.sev === 'warn')) return false;
  if (AL_FILTER && !it.find.includes(AL_FILTER.trim().toLowerCase())) return false;
  return true;
}
function alertCounts() {
  const { sections } = buildAlerts();
  const n = { bad: 0, warn: 0, good: 0, info: 0, dismissed: 0 };
  for (const s of sections.values()) for (const it of s.items) {
    if (alIsDismissed(it)) n.dismissed++; else n[it.sev]++;
  }
  return n;
}
function updateAlertsTab() {
  const el = document.getElementById('al-count');
  if (!el || !M) return;
  let n = 0;
  try { n = alertCounts().bad; } catch { n = 0; }
  el.textContent = n ? String(n) : '';
  el.title = n ? `${n} urgent alert${n === 1 ? '' : 's'}` : '';
}

function renderAlerts() {
  alPruneDismissed();
  const main = document.getElementById('main');
  const cur = SETTINGS.current_week || 1;
  main.innerHTML = `<div class="arr-wrap al-wrap"><div class="arr-top"><h2>Alerts</h2>`
    + `<span class="al-when">${YEAR} · week ${cur} <span class="al-dim">w/c ${esc(weekDate(cur))}</span></span>`
    + `<input type="search" id="al-filter" placeholder="Filter code / product / supplier / PO" value="${esc(AL_FILTER)}" autocomplete="off">`
    + `<div class="al-seg" id="al-seg"></div>`
    + `<label class="al-dis"><input type="checkbox" id="al-show-dis"${AL_SHOW_DIS ? ' checked' : ''}> Show dismissed <span id="al-dis-n"></span></label>`
    + `<button type="button" id="al-settings" title="Choose which tags raise alerts and set every threshold">Alert settings</button></div>`
    + `<div id="al-body"></div></div>`;
  document.getElementById('al-filter').addEventListener('input', e => { AL_FILTER = e.target.value; drawAlerts(); });
  document.getElementById('al-show-dis').addEventListener('change', e => { AL_SHOW_DIS = e.target.checked; drawAlerts(); });
  document.getElementById('al-settings').addEventListener('click', () => { openSettings(); setSettingsTab('tags'); });
  document.getElementById('al-seg').addEventListener('click', e => {
    const b = e.target.closest('[data-sev]'); if (!b) return;
    AL_SEV = b.dataset.sev; savePref('tp_al_sev', AL_SEV); drawAlerts();
  });
  const body = document.getElementById('al-body');
  const scrollTop = () => { const m = document.getElementById('main'); if (m) m.scrollTop = 0; };
  body.addEventListener('click', e => {
    const open = e.target.closest('[data-open]');
    if (open && !e.target.closest('a')) { AL_DETAIL = open.dataset.open; drawAlerts(); scrollTop(); return; }
    if (e.target.closest('[data-back]')) { AL_DETAIL = null; drawAlerts(); scrollTop(); return; }
    const a = e.target.closest('a[data-sku]');
    if (a) { alertGotoSku(a.dataset.sku); return; }
    const sa = e.target.closest('a[data-sup]');
    if (sa) {
      currentSupplier = sa.dataset.sup; savePref('tp_supplier', currentSupplier);
      if (searchTerm) { setSearchTerm(''); const inp = document.getElementById('search'); if (inp) inp.value = ''; }
      renderSidebar(); setView('plan');
      if (sa.dataset.wk) flashWeek(+sa.dataset.wk);
      return;
    }
    if (e.target.closest('a[data-view]')) { setView(e.target.closest('a[data-view]').dataset.view); return; }
    if (e.target.closest('a[data-imports]')) { openSettings(); setSettingsTab('imports'); return; }
    if (e.target.closest('a[data-settings]')) { openSettings(); setSettingsTab('tags'); return; }
    const det = e.target.closest('button[data-det]');
    if (det) { openSkuDialog(det.dataset.det); return; }
    const tag = e.target.closest('button[data-term]');
    if (tag) {
      setSearchTerm(tag.dataset.term); const inp = document.getElementById('search'); if (inp) inp.value = tag.dataset.term;
      const first = M.skus.find(k => skuMatchesTerm(k, tag.dataset.term));
      if (first) { currentSupplier = first.supplier; savePref('tp_supplier', currentSupplier); }
      renderSidebar(); setView('plan');
      return;
    }
    const dis = e.target.closest('button[data-dismiss]');
    if (dis) {
      const it = buildAlerts().byKey.get(dis.dataset.dismiss); if (!it) return;
      const d = alDismissed();
      if (d[it.key] === it.sig) { delete d[it.key]; labelNextSave('Alert restored'); }
      else { d[it.key] = it.sig; labelNextSave('Alert dismissed'); }
      markDirty(); drawAlerts(); updateAlertsTab();
    }
  });
  drawAlerts();
}
function alertGotoSku(id) {
  const sku = M.skus.find(s => String(s.id) === String(id)); if (!sku) return;
  currentSupplier = sku.supplier; savePref('tp_supplier', currentSupplier);
  setSearchTerm(sku.code);
  const inp = document.getElementById('search'); if (inp) inp.value = sku.code;
  renderSidebar(); setView('plan');
}
// Alert types switched on, in page order: tags whose Alert switch is on + the enabled plan alerts.
function alEnabledIds() {
  const tc = tagCfg(), pc = planAlertCfg();
  const on = id => (tc[id] ? tc[id].alert : pc[id] ? pc[id].on : false) && id !== 'minval';
  const ids = ALERT_GROUPS.flatMap(g => g.ids).filter(on);
  for (const d of TAG_DEFS) if (on(d.id) && !ids.includes(d.id)) ids.push(d.id);
  return ids;
}
function alDef(id) { return TAG_DEF[id] || PLAN_ALERT_DEF[id] || { label: id, sev: 'info', desc: '' }; }
// Rows of one section that pass the severity / text filter (and dismissal, unless shown).
function alVisibleItems(s) {
  return s ? s.items.filter(it => alVisible(it) && (AL_SHOW_DIS || !alIsDismissed(it))) : [];
}
// The one-line headline figure for a tile / detail header.
function alHeadline(s, live) {
  if (!s || !live.length) return '';
  const tot = live.reduce((a, it) => a + it.impact, 0);
  if (s.spec && s.spec.total) return tot > 0 ? s.spec.total(tot) : '';
  if (s.kind === 'supply' || s.kind === 'po') return tot > 0 ? `${AL_GBP(tot)} FOB` : '';
  if (s.id === 'space') return live.map(it => `${it.cells[0].replace(/<[^>]*>/g, '')} peak ${it.cells[3].replace(/<[^>]*>/g, '').replace(/\s+/g, ' ')}`).join(' · ');
  return '';
}
// Short label for an item in a tile's preview list.
function alPreviewText(it) {
  if (it.sku) return `<b>${esc(it.sku.code)}</b> ${esc(it.sku.name || '')}`;
  const t = c => String(c || '').replace(/<div[^>]*>.*?<\/div>/g, '').replace(/<[^>]*>/g, '').trim();
  return `<b>${esc(t(it.cells[0]))}</b> ${esc(t(it.cells[1]))}`;
}
function drawAlerts() {
  const { sections } = buildAlerts();
  const n = alertCounts();
  const other = n.good + n.info;
  document.getElementById('al-seg').innerHTML = [['all', 'All', n.bad + n.warn + other], ['bad', 'Urgent', n.bad],
    ['warn', 'Warning', n.warn], ['other', 'Info', other]]
    .map(([k, l, c]) => `<button type="button" data-sev="${k}" class="${AL_SEV === k ? 'on' : ''} sev-${k}">${l} <b>${c}</b></button>`).join('');
  document.getElementById('al-dis-n').textContent = n.dismissed ? `(${n.dismissed})` : '';
  const ids = alEnabledIds();
  if (AL_DETAIL && !ids.includes(AL_DETAIL)) AL_DETAIL = null;
  const body = document.getElementById('al-body');
  body.innerHTML = AL_DETAIL ? alDetailHtml(sections, ids, AL_DETAIL) : alOverviewHtml(sections, ids);
}
// Overview: one tile per alert type, grouped by category; click a tile for its full list.
function alOverviewHtml(sections, ids) {
  const filtering = !!(AL_FILTER.trim() || AL_SEV !== 'all');
  let html = '', any = false;
  const groups = ALERT_GROUPS.map(g => ({ name: g.name, ids: g.ids.filter(id => ids.includes(id)) }));
  const extra = ids.filter(id => !ALERT_GROUPS.some(g => g.ids.includes(id)));
  if (extra.length) groups.push({ name: 'Other', ids: extra });
  for (const g of groups) {
    if (!g.ids.length) continue;
    const tiles = g.ids.map(id => {
      const s = sections.get(id), def = alDef(id);
      const vis = alVisibleItems(s), live = vis.filter(it => !alIsDismissed(it));
      const nBad = live.filter(it => it.sev === 'bad').length;
      if (live.length) any = true;
      const sev = nBad ? 'bad' : def.sev;
      if (!vis.length) {
        return `<div class="al-tile al-clear" title="${esc(def.desc || '')}"><div class="alt-head"><span class="alt-name">${esc(def.label)}</span>`
          + `<span class="alt-n">0</span></div><div class="alt-ok">${filtering ? 'None match the filter' : '✓ All clear'}</div></div>`;
      }
      const head = alHeadline(s, live);
      const prev = vis.slice(0, 3).map(it => `<li class="sv-${it.sev}">${alPreviewText(it)}</li>`).join('');
      return `<button type="button" class="al-tile tl-${sev}" data-open="${id}" title="${esc(def.desc || '')}">`
        + `<div class="alt-head"><span class="alt-name">${esc(def.label)}</span><span class="alt-n">${live.length}</span></div>`
        + `<div class="alt-sub">${nBad && nBad < live.length ? `<span class="alt-urg">${nBad} urgent</span>` : nBad ? '<span class="alt-urg">urgent</span>' : `<span class="alt-sev">${SEV_LABEL[def.sev] || ''}</span>`}`
        + `${head ? `<span class="alt-fig">${head}</span>` : ''}</div>`
        + `<div class="alt-desc">${esc(def.desc || '')}</div>`
        + `<ul class="alt-prev">${prev}</ul>`
        + `<div class="alt-more">${vis.length > 3 ? `+ ${vis.length - 3} more · ` : ''}View all →</div></button>`;
    }).join('');
    html += `<div class="al-group">${esc(g.name)}</div><div class="al-tiles">${tiles}</div>`;
  }
  if (!ids.length) html = `<div class="empty">No alerts are switched on — choose them in <a data-settings="1">Alert settings</a>.</div>`;
  else if (!any && !filtering) html = `<div class="al-allclear">Nothing needs attention in ${YEAR} right now.</div>` + html;
  const pc = planAlertCfg();
  if (pc.minval.on && +pc.minval.p.gbp > 0)
    html += `<p class="muted-note al-foot">Product warnings worth less than <b>£${alN(pc.minval.p.gbp)}</b> are left out — change it, or switch alerts on and off, in <a data-settings="1">Alert settings</a>.</p>`;
  return html;
}
// Detail: one alert type's full table, with a strip to hop between types.
function alDetailHtml(sections, ids, id) {
  const s = sections.get(id), def = alDef(id);
  const vis = alVisibleItems(s), live = vis.filter(it => !alIsDismissed(it));
  const strip = ids.map(k => {
    const sk = sections.get(k), lv = alVisibleItems(sk).filter(it => !alIsDismissed(it));
    const sv = lv.some(it => it.sev === 'bad') ? 'bad' : alDef(k).sev;
    return `<button type="button" class="tq-chip tg-${sv}${k === id ? ' on' : ''}${lv.length ? '' : ' al-zero'}" data-open="${k}">${esc(alDef(k).label)} <b>${lv.length}</b></button>`;
  }).join('');
  const head = alHeadline(s, live);
  const tagBtn = s && s.kind === 'product' && tagCfg()[id] && tagCfg()[id].on
    ? `<button type="button" class="al-btn" data-term="${esc(s.term)}" title="Search the Plan for “${esc(s.term)}”">Show in Plan</button>` : '';
  let html = `<div class="al-nav"><button type="button" class="al-back" data-back="1">← All alerts</button><div class="al-jump">${strip}</div></div>`
    + `<section class="al-detail tl-${live.some(it => it.sev === 'bad') ? 'bad' : def.sev}">`
    + `<div class="ald-head"><h3>${esc(def.label)}</h3><b class="al-n">${live.length}</b>${head ? `<span class="al-tot">${head}</span>` : ''}${tagBtn}</div>`
    + `<div class="ald-desc">${esc(def.desc || '')}</div>`;
  html += vis.length ? alTableHtml(s, vis)
    : `<div class="empty">${AL_FILTER.trim() || AL_SEV !== 'all' ? 'Nothing here matches the filter.' : '✓ All clear — nothing to action.'}</div>`;
  return html + `</section>`;
}
function alTableHtml(s, items) {
  const product = s.kind === 'product';
  let heads;
  if (product) {
    const sub = s.spec.head ? s.spec.head({ p: s.params }) : '';
    heads = ['Code', 'Product', 'Supplier', ...s.spec.cols.map(([h]) => h + (sub && ['Sold', 'Forecast'].includes(h) ? ` <span class="al-dim">${esc(sub)}</span>` : ''))];
  } else heads = ALERT_HEADS[s.id] || [];
  const LEFT = new Set(['Code', 'Product', 'Supplier', 'PO', 'Storage', 'Import', 'Products', 'Cadence', 'Status', 'Missing']);
  const left = heads.map(h => LEFT.has(String(h).replace(/<[^>]*>/g, '').trim()));
  const off = product ? 3 : 0;                  // product rows lead with their own code / name / supplier cells
  const rows = items.map(it => {
    const dis = alIsDismissed(it);
    const lead = product
      ? `<td class="al-code"><a data-sku="${esc(it.sku.id)}" title="Open ${esc(it.sku.code)} in the Plan">${esc(it.sku.code)}</a></td>`
        + `<td class="al-name" title="${esc(it.sku.name || '')}">${esc(it.sku.name || '')}</td>`
        + `<td class="al-sup"><a data-sup="${esc(it.sku.supplier)}">${esc(titleCase(it.sku.supplier || ''))}</a></td>`
      : '';
    const acts = (product ? `<button type="button" class="al-btn" data-det="${esc(it.sku.id)}" title="Product details">Details</button>` : '')
      + `<button type="button" class="al-btn al-x" data-dismiss="${esc(it.key)}" title="${dis ? 'Restore this alert' : 'Dismiss — hidden until it changes or clears'}">${dis ? 'Restore' : '✕'}</button>`;
    return `<tr class="al-row sv-${it.sev}${dis ? ' al-dismissed' : ''}"><td class="al-sev"><i></i></td>${lead}`
      + it.cells.map((c, i) => `<td${left[i + off] ? ' class="l"' : ''}>${c}</td>`).join('') + `<td class="al-acts">${acts}</td></tr>`;
  }).join('');
  return `<div class="ald-body"><table class="flat al-table"><thead><tr><th></th>${heads.map((h, i) => `<th${left[i] ? ' class="l"' : ''}>${h}</th>`).join('')}<th></th></tr></thead>`
    + `<tbody>${rows}</tbody></table></div>`;
}

/* ---------------- Graveyard (delisted products off the Buying Report) ---------------- */
let GY_FILTER = '';
function renderGraveyard() {
  const main = document.getElementById('main');
  main.innerHTML = `<div class="arr-wrap gy-wrap"><div class="arr-top"><h2>Graveyard</h2>`
    + `<input type="search" id="gy-filter" placeholder="Filter code / name / supplier" value="${esc(GY_FILTER)}" autocomplete="off">`
    + `<button type="button" id="gy-restore-sel" disabled>Restore selected</button>`
    + `<span class="arr-note">Delisted products that dropped off the Buying Report — kept out of the Plan, supplier list, tags, search and supplier forms. `
    + `They still count in every ${YEAR} total (their sales history is real). A product that reappears on a later Buying Report comes back automatically.</span></div>`
    + `<div id="gy-body"></div></div>`;
  const draw = () => { document.getElementById('gy-body').innerHTML = graveyardBodyHtml(); syncGySel(); };
  document.getElementById('gy-filter').addEventListener('input', e => { GY_FILTER = e.target.value; draw(); });
  const body = document.getElementById('gy-body');
  body.addEventListener('change', e => {
    if (e.target.id === 'gy-all') body.querySelectorAll('.gy-pick').forEach(c => { c.checked = e.target.checked; });
    syncGySel();
  });
  body.addEventListener('click', e => {
    const b = e.target.closest('.gy-restore');
    if (b) setRemoved([b.dataset.code], false);
  });
  document.getElementById('gy-restore-sel').addEventListener('click', () => {
    const codes = [...body.querySelectorAll('.gy-pick:checked')].map(c => c.dataset.code);
    if (codes.length) setRemoved(codes, false);
  });
  draw();
}
function syncGySel() {
  const n = document.querySelectorAll('#gy-body .gy-pick:checked').length;
  const b = document.getElementById('gy-restore-sel');
  if (b) { b.disabled = !n; b.textContent = n ? `Restore ${n} selected` : 'Restore selected'; }
}
function graveyardBodyHtml() {
  const f = GY_FILTER.trim().toLowerCase();
  const all = M.skus.filter(isRemoved);
  if (!all.length) return `<div class="empty">No products in the Graveyard for ${YEAR}. When a Buying Report no longer lists a product, the import offers to move it here.</div>`;
  const rows = all.filter(k => !f || k.code.toLowerCase().includes(f) || (k.name || '').toLowerCase().includes(f)
                                 || (k.supplier || '').toLowerCase().includes(f))
    .sort((a, b) => (a.supplier || '').localeCompare(b.supplier || '') || a.code.localeCompare(b.code));
  const aw = Math.max(0, (SETTINGS.current_week || 1) - 1);
  const sum = a => (a || []).reduce((x, y) => x + (+y || 0), 0);
  const fmtD = iso => { const d = new Date(iso + 'T00:00:00'); return isNaN(d) ? esc(iso) : d.toLocaleDateString('en-GB', { day: 'numeric', month: 'short', year: 'numeric' }); };
  const num = n => Math.round(n).toLocaleString('en-GB');
  const body = rows.map(k => {
    const act = (k.actual || []).slice(0, aw);
    const lastWk = act.reduce((last, v, w) => (+v ? w + 1 : last), 0);
    return `<tr><td><input type="checkbox" class="gy-pick" data-code="${esc(k.code)}"></td>`
      + `<td class="gy-code">${esc(k.code)}</td><td class="gy-name" title="${esc(k.name || '')}">${esc(k.name || '')}</td>`
      + `<td>${esc(titleCase(k.supplier || ''))}</td><td>${statusBadge(k.removed_status || 'Unknown')}</td>`
      + `<td>${fmtD(k.removed_at)}</td><td>${num(+k.stock_now || 0)}</td>`
      + `<td>${num(sum(act))}</td><td>${lastWk ? 'W' + lastWk : '–'}</td><td>${num(sum(k.ly))}</td>`
      + `<td><button type="button" class="gy-restore" data-code="${esc(k.code)}" title="Put ${esc(k.code)} back in the Plan">Restore</button></td></tr>`;
  }).join('');
  return `<div class="gy-count"><b>${rows.length}</b>${rows.length !== all.length ? ` of ${all.length}` : ''} product${all.length === 1 ? '' : 's'} in the ${YEAR} Graveyard</div>`
    + `<table class="flat gy-table"><thead><tr><th><input type="checkbox" id="gy-all" title="Select all shown"></th><th>Code</th><th>Name</th><th>Supplier</th>`
    + `<th title="Catalogue status before it was removed">Was</th><th>Removed</th><th>Stock now</th>`
    + `<th title="Units sold this year to W${aw}">${YEAR} sold</th><th title="Last week with a sale this year">Last sale</th><th>LY units</th><th></th></tr></thead>`
    + `<tbody>${body || `<tr><td colspan="11" class="empty">Nothing matches “${esc(GY_FILTER)}”.</td></tr>`}</tbody></table>`;
}
// Move products into (removed=true) or out of the Graveyard by hand. Defaults to the
// viewed year and every later one (the same default as the imports).
async function setRemoved(codes, removed, years) {
  years = years || YEARS.filter(y => y >= String(YEAR));
  const status = document.getElementById('save-status');
  if (saveTimer) await saveNow();
  try {
    const r = await fetch('/api/set-removed', { method: 'POST', headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ codes, removed, years }) });
    const j = await r.json();
    if (!j.ok) { alert('Graveyard update failed: ' + (j.error || 'unknown')); return false; }
    if (years.includes(String(YEAR))) {
      const want = new Set(codes);
      for (const s of M.skus) if (want.has(s.code)) { if (removed) graveyardRemove(s); else graveyardRestore(s); }
      if (removed) dropNotLiveProposals();   // the server cleared them too
      computeAll(); rerenderKeepingPlace();
    }
    status.textContent = `${removed ? 'Moved to' : 'Restored from'} the Graveyard: ${codes.length === 1 ? codes[0] : codes.length + ' products'} (${(j.years || []).join(', ')})`;
    return true;
  } catch (err) { alert('Graveyard update error: ' + err.message); return false; }
}
// in-memory mirrors of the server's graveyard_remove / graveyard_restore
function graveyardRemove(s) {
  if (s.removed_at) return false;
  s.removed_status = s.status; s.removed_at = new Date().toISOString().slice(0, 10); s.status = 'Not Live';
  return true;
}
function graveyardRestore(s) {
  if (!s.removed_at) return false;
  if (s.removed_status) s.status = s.removed_status;
  delete s.removed_status; delete s.removed_at;
  return true;
}

// Project a year's per-SKU year-end stock (committed orders PLUS proposed rebuys —
// matching what the Plan grid's Stock Closing shows) AND its rolled-forward "LY Sales"
// row (the prior year's realised actuals where they exist, then its forecast for the
// rest of the year), computed in a sandbox so it doesn't disturb the currently-loaded
// year. Chains a forecast year's starting stock + LY reference to the prior year's
// CURRENT data, so re-imported actuals and Order Forecast / Proposed Rebuy edits carry
// forward live (no rebuild needed). Returns Map id -> { stock, ly:[53] }.
async function computeYearEndStocks(year, depth = 0) {
  let data;
  try { data = await (await fetch('/api/data?year=' + encodeURIComponent(year))).json(); }
  catch { return null; }
  if (!data || data.error || !data.master) return null;
  await chainFromPriorYear(data, year, depth);
  const snap = { YEAR, M, ORDERS, SETTINGS, MODELED, CALIB, RES, RESC, AGG, PROPOSED, skuById, supByName };
  const profSnap = new Map(PROFILE_CACHE);
  try {
    YEAR = String(year);
    M = data.master;
    ORDERS = data.orders || {};
    SETTINGS = Object.assign({ multiplier: M.multiplier || 1, container_cbm: M.container_cbm || 68, capacities: M.capacities, cover_bands: defaultCoverBands() }, data.settings || {});
    if (!SETTINGS.capacities) SETTINGS.capacities = M.capacities;
    if (!SETTINGS.cover_bands || !SETTINGS.cover_bands.length) SETTINGS.cover_bands = defaultCoverBands();
    SETTINGS.seasonality = migrateSeasonality(Object.assign({ useWeather: true, weatherStrength: 0.5, lat: 52.77, lon: -1.21, locationName: 'Loughborough, UK', ownShapeWeight: 0.6, byYear: undefined }, SETTINGS.seasonality || {}));
    SETTINGS.rebuy = Object.assign({ mode: 'full', maxWait: 4, suppliers: null, coverTarget: REBUY_TARGET, coverBySeason: {}, peakBoost: 0, oneProductSuppliers: [], seasonalCutoff: 0.40, partialCbm: 28 }, SETTINGS.rebuy || {});
    const cwby = SETTINGS.current_week_by_year || {};
    SETTINGS.current_week = cwby[YEAR] || M.data_week || isoWeek(new Date());
    skuById = new Map(); supByName = new Map(); MODELED = new Map(); CALIB = null; PROPOSED = null; PROFILE_CACHE.clear();
    for (const sku of M.skus) { skuById.set(sku.id, sku); if (!ORDERS[sku.id]) ORDERS[sku.id] = zeros(); }
    for (const s of M.suppliers) supByName.set(s.name, s);
    restoreProposed(data.proposed || {});   // include the prior year's proposed rebuys in the projection
    buildModeledForecasts();
    // actuals exist for weeks 1..(data_week-1); the rest of the prior year is forecast
    const bnd = (+M.data_week || SETTINGS.current_week || WEEKS) - 1;
    const out = new Map();
    for (const sku of M.skus) {
      const r = computeSku(sku, combinedOrder(sku.id));   // committed + proposed → year-end stock
      const ly = sku.actual.map((a, w) => (w < bnd ? a : r.forecast[w]));   // realised + forecast
      out.set(sku.id, { stock: Math.max(0, Math.round(r.stock[WEEKS - 1])), ly });
    }
    out.lyActualWeeks = bnd;   // weeks 0..bnd-1 are prior-year actuals; bnd.. are forecast
    return out;
  } catch { return null; }
  finally {
    YEAR = snap.YEAR; M = snap.M; ORDERS = snap.ORDERS; SETTINGS = snap.SETTINGS; MODELED = snap.MODELED;
    CALIB = snap.CALIB; RES = snap.RES; RESC = snap.RESC; AGG = snap.AGG; PROPOSED = snap.PROPOSED; skuById = snap.skuById; supByName = snap.supByName;
    PROFILE_CACHE.clear(); for (const [k, v] of profSnap) PROFILE_CACHE.set(k, v);
  }
}

// A forecast year's saved starting stock + LY Sales are only what they were when it was
// built; loadYear re-chains them live, but a sandboxed read of that year (as the year
// before 2028, say) gets the saved copy. Apply the same chain here — recursively, so
// 2028 → 2027 → 2026 — so the sandbox sees the year exactly as it shows on screen.
async function chainFromPriorYear(data, year, depth) {
  if (+data.master.data_week !== 1 || !YEARS.includes(String(+year - 1)) || depth >= 5) return;
  const ends = await computeYearEndStocks(String(+year - 1), depth + 1);
  if (!ends) return;
  data.master.lyActualWeeks = ends.lyActualWeeks;
  for (const sku of data.master.skus) {
    const e = ends.get(sku.id);
    if (e) { sku.stock_now = e.stock; if (e.ly) sku.ly = e.ly; }
  }
}

/* ---- last-year comparison for the supplier cards (vs-LY deltas + stock ghost) ----
   Swaps the prior year's data into the globals, runs the same calc engine, and
   returns per-product-code weekly aggregates. Snapshot/restore mirrors
   computeYearEndStocks so the live year is untouched. Cached per year-load. */
let LY_CACHE = null;   // { year, byCode: Map(code -> {sales,fob,units,cbm,shv}) } or null
async function computeLyAgg(lyYear) {
  let data;
  try { data = await (await fetch('/api/data?year=' + encodeURIComponent(lyYear))).json(); }
  catch { return null; }
  if (!data || data.error || !data.master) return null;
  await chainFromPriorYear(data, lyYear, 1);
  const snap = { YEAR, M, ORDERS, SETTINGS, MODELED, CALIB, RES, RESC, AGG, PROPOSED, skuById, supByName };
  const profSnap = new Map(PROFILE_CACHE);
  try {
    YEAR = String(lyYear);
    M = data.master;
    ORDERS = data.orders || {};
    SETTINGS = Object.assign({ multiplier: M.multiplier || 1, container_cbm: M.container_cbm || 68, capacities: M.capacities, cover_bands: defaultCoverBands() }, data.settings || {});
    if (!SETTINGS.capacities) SETTINGS.capacities = M.capacities;
    if (!SETTINGS.cover_bands || !SETTINGS.cover_bands.length) SETTINGS.cover_bands = defaultCoverBands();
    SETTINGS.seasonality = migrateSeasonality(Object.assign({ useWeather: true, weatherStrength: 0.5, lat: 52.77, lon: -1.21, locationName: 'Loughborough, UK', ownShapeWeight: 0.6, byYear: undefined }, SETTINGS.seasonality || {}));
    SETTINGS.rebuy = Object.assign({ mode: 'full', maxWait: 4, suppliers: null, coverTarget: REBUY_TARGET, coverBySeason: {}, peakBoost: 0, oneProductSuppliers: [], seasonalCutoff: 0.40, partialCbm: 28 }, SETTINGS.rebuy || {});
    // pin the LY year's OWN current week (its actuals/forecast + stock-projection
    // boundary) — without this the aggregate is computed with the live year's week,
    // which misplaces the whole stock curve and inflates the stock-holding ghost
    const cwby = SETTINGS.current_week_by_year || {};
    SETTINGS.current_week = cwby[YEAR] || M.data_week || isoWeek(new Date());
    skuById = new Map(); supByName = new Map(); MODELED = new Map(); CALIB = null; PROPOSED = null; PROFILE_CACHE.clear();
    for (const sku of M.skus) { skuById.set(sku.id, sku); if (!ORDERS[sku.id]) ORDERS[sku.id] = zeros(); }
    for (const s of M.suppliers) supByName.set(s.name, s);
    restoreProposed(data.proposed || {});      // committed + proposed, like the live cards
    buildModeledForecasts();
    const byCode = new Map();
    for (const sku of M.skus) {
      const r = computeSku(sku, combinedOrder(sku.id));
      let e = byCode.get(sku.code);
      if (!e) { e = { sales: zeros(), fob: zeros(), units: zeros(), cbm: zeros(), shv: zeros() }; byCode.set(sku.code, e); }
      for (let w = 0; w < WEEKS; w++) {
        e.sales[w] += r.value[w]; e.fob[w] += r.fobRow[w]; e.units[w] += r.orders[w];
        e.cbm[w] += r.cbmRow[w]; e.shv[w] += r.shv[w];
      }
    }
    return byCode;
  } catch { return null; }
  finally {
    YEAR = snap.YEAR; M = snap.M; ORDERS = snap.ORDERS; SETTINGS = snap.SETTINGS; MODELED = snap.MODELED;
    CALIB = snap.CALIB; RES = snap.RES; RESC = snap.RESC; AGG = snap.AGG; PROPOSED = snap.PROPOSED; skuById = snap.skuById; supByName = snap.supByName;
    PROFILE_CACHE.clear(); for (const [k, v] of profSnap) PROFILE_CACHE.set(k, v);
  }
}
async function refreshLyCache() {
  const ly = String(+YEAR - 1);
  if (LY_CACHE && LY_CACHE.year === ly) return;      // already have it
  if (!YEARS.includes(ly)) { LY_CACHE = null; return; }   // earliest year → no LY
  const byCode = await computeLyAgg(ly);
  LY_CACHE = byCode ? { year: ly, byCode } : null;
}
function lyAggForCodes(codes) {   // sum the LY weekly arrays across a supplier's product codes
  if (!LY_CACHE) return null;
  const a = { sales: zeros(), fob: zeros(), units: zeros(), cbm: zeros(), shv: zeros() };
  let hit = false;
  for (const code of codes) {
    const e = LY_CACHE.byCode.get(code);
    if (!e) continue;
    hit = true;
    for (let w = 0; w < WEEKS; w++) { a.sales[w] += e.sales[w]; a.fob[w] += e.fob[w]; a.units[w] += e.units[w]; a.cbm[w] += e.cbm[w]; a.shv[w] += e.shv[w]; }
  }
  return hit ? a : null;
}

async function loadYear(year) {
  YEAR = String(year);
  const resp = await fetch('/api/data?year=' + encodeURIComponent(YEAR));
  const data = await resp.json();
  if (data.error) { document.getElementById('main').innerHTML = `<div class="empty">${esc(data.error)}</div>`; return; }
  M = data.master;
  ORDERS = data.orders || {};
  PO_WEBSA = data.poWebsa || null;          // global PO ↔ container linking (shared across years)
  CHANNEL_INDEX = data.channelIndex || null;
  BUDGET = data.budgetUnits || null;        // budget units by w/c date (global)
  IMG_INDEX = data.imageIndex || null;      // embedded product thumbnails (global)
  BUDGET_MAP = null;
  PO_CONTAINERS = data.poContainers || null;
  SETTINGS = Object.assign({
    multiplier: M.multiplier || 1,
    container_cbm: M.container_cbm || 68,
    capacities: M.capacities,
    cover_bands: defaultCoverBands(),
  }, data.settings || {});
  if (!SETTINGS.capacities) SETTINGS.capacities = M.capacities;
  if (!SETTINGS.cover_bands || !SETTINGS.cover_bands.length) SETTINGS.cover_bands = defaultCoverBands();
  SETTINGS.seasonality = migrateSeasonality(Object.assign(
    { useWeather: true, weatherStrength: 0.5,
      lat: 52.77, lon: -1.21, locationName: 'Loughborough, UK', ownShapeWeight: 0.6 },
    SETTINGS.seasonality || {}));
  if (!SETTINGS.seasonality.byYear) SETTINGS.seasonality.byYear = {};
  SETTINGS.rebuy = Object.assign({ mode: 'full', maxWait: 4, suppliers: null,
    coverTarget: REBUY_TARGET, coverBySeason: {}, peakBoost: 0, oneProductSuppliers: [], seasonalCutoff: 0.40, partialCbm: 28 }, SETTINGS.rebuy || {});
  if (!SETTINGS.rebuy.coverBySeason) SETTINGS.rebuy.coverBySeason = {};
  if (!Array.isArray(SETTINGS.rebuy.oneProductSuppliers)) SETTINGS.rebuy.oneProductSuppliers = [];
  // Current week: for the year that actually contains today, always track the live
  // computer date (via highlightWeek, which reads M.week1_start) so the "current week"
  // stays accurate without re-saving — capped at data_week so the actuals/forecast
  // boundary never claims weeks that haven't been imported yet. Other (past/future)
  // years fall back to their saved override / import week.
  const cwby = SETTINGS.current_week_by_year || {};
  const dateWk = highlightWeek();
  SETTINGS.current_week = dateWk ? Math.min(dateWk, M.data_week || dateWk)
                                 : (cwby[YEAR] || M.data_week || isoWeek(new Date()));
  // reset per-year state
  skuById = new Map(); supByName = new Map(); MODELED = new Map(); CALIB = null; PROPOSED = null;
  for (const sku of M.skus) { skuById.set(sku.id, sku); if (!ORDERS[sku.id]) ORDERS[sku.id] = zeros(); }
  for (const s of M.suppliers) supByName.set(s.name, s);
  try { IMPORTED = await (await fetch('/api/imported-orders?year=' + encodeURIComponent(YEAR))).json(); } catch { IMPORTED = {}; }
  // keep the selected supplier across years when it exists in the new year,
  // else fall back to the last saved one, then the first supplier
  const wantSup = currentSupplier || loadPref('tp_supplier', null);
  currentSupplier = (wantSup && M.suppliers.some(s => s.name === wantSup))
    ? wantSup : (M.suppliers[0] && M.suppliers[0].name);
  // the search (like statusFilter) carries across years, so a product code stays in view
  const sb = document.getElementById('search'); if (sb) sb.value = searchTerm;
  const ys = document.getElementById('year-select'); if (ys) ys.value = YEAR;
  refreshBuildYearBtn();   // button targets the year AFTER the one now being viewed
  try { localStorage.setItem('tp_year', YEAR); } catch {}

  // forecast year (all-forecast, data_week=1): re-derive each product's starting
  // stock AND its "LY Sales" row from the prior year's CURRENT data, so re-imported
  // actuals and Order Forecast / Proposed Rebuy edits flow through live (no rebuild).
  let stockChainChanged = false;
  if (+M.data_week === 1 && YEARS.includes(String(+YEAR - 1))) {
    const ends = await computeYearEndStocks(String(+YEAR - 1));
    if (ends) {
      M.lyActualWeeks = ends.lyActualWeeks;   // boundary where "LY Sales" switches actuals→forecast
      const base = data.stockbase, newBase = {};
      for (const sku of M.skus) {
        const neu = ends.get(sku.id);
        if (neu == null) { newBase[sku.id] = sku.stock_now; continue; }
        const ref = (base && base[sku.id] != null) ? base[sku.id] : sku.stock_now;
        if (!budgetActive() && Math.abs(neu.stock - ref) > 0.5) stockChainChanged = true;
        sku.stock_now = neu.stock; newBase[sku.id] = neu.stock;
        if (neu.ly) sku.ly = neu.ly;   // live "LY Sales" = prior year's realised actuals + forecast
      }
      // remember the basis so future loads only rebuild rebuys on a real change — but not
      // while the Budget units switch is on (that chain is a what-if, not the plan's basis)
      if (!budgetActive()) persistStockbase(newBase);
    }
  }

  buildModeledForecasts();
  computeAll();
  // Restore the saved proposed layer EXACTLY as the user left it — including an empty
  // one, and including a year that has never been run (no suggestions at all). The
  // rebuy algorithm only ever runs when the user clicks "Run rebuy", so re-opening
  // the app / restarting the server never re-fills suggestions already cleared or
  // committed. If a forecast year's starting stock moved because the prior year was
  // edited, we only FLAG that the suggestions are stale (see the toolbar hint).
  const dropped = restoreProposed(data.proposed || {});
  if (dropped.n) {                 // persist the clean-up so exports read the same layer
    labelNextSave(`Cleared proposed rebuys on ${dropped.n} Not Live line${dropped.n > 1 ? 's' : ''}`);
    markDirty();
  }
  REBUY_STALE = stockChainChanged && PROPOSED.size > 0;
  computeAll();                    // band reflects the proposed layer
  await refreshLyCache();          // prior-year aggregates for the supplier cards' vs-LY deltas
  // a carried-over search: if the kept supplier has no match this year, jump to the
  // first supplier that does (after computeAll, as tag searches read computed figures)
  const term = searchTerm.toLowerCase();
  if (term && !M.suppliers.some(s => s.name === currentSupplier && supplierMatches(s, term))) {
    const hit = M.suppliers.find(s => supplierMatches(s, term));
    if (hit) currentSupplier = hit.name;
  }
  renderSidebar(); setView(currentView);   // stay on the page the user was viewing (Plan or Summary)
  loadNextYearOrders();            // "Needs ordering" looks past year end for orders already placed
  if (seasonActiveFor(YEAR) && SEASON().useWeather) applySeasonality();   // refine with live weather (never touches proposals)
  document.title = `${YEAR} Tradeplan — week ${SETTINGS.current_week}`;
  budgetFlagUpdate();
}

async function init() {
  let years = ['2026'], def = '2026';
  try { const yj = await (await fetch('/api/years')).json(); years = yj.years || years; def = yj.default || years[years.length - 1]; } catch {}
  YEARS = years;
  const sel = document.getElementById('year-select');
  sel.innerHTML = years.map(y => `<option value="${y}">${y}</option>`).join('');
  sel.addEventListener('change', async () => { if (saveTimer) await saveNow(); loadYear(sel.value); });
  document.getElementById('btn-build-year').addEventListener('click', buildForecastYearAction);
  refreshBuildYearBtn();
  let active = null;
  try { active = localStorage.getItem('tp_year'); } catch {}
  if (!years.includes(active)) active = def;

  initSparkTooltip();
  document.querySelectorAll('.tab').forEach(t => t.addEventListener('click', () => setView(t.dataset.view)));
  document.getElementById('supplier-list').addEventListener('click', e => {
    const item = e.target.closest('.sup-item');
    if (item) { currentSupplier = item.dataset.sup; savePref('tp_supplier', currentSupplier); renderSidebar(); renderPlan(); }
  });
  document.getElementById('search').addEventListener('input', e => {
    setSearchTerm(e.target.value.trim());
    renderSidebar();
    if (currentView === 'plan') renderPlan();
  });
  document.querySelectorAll('.sortbtn').forEach(b => b.addEventListener('click', () => {
    sortMode = b.dataset.sort;
    savePref('tp_sortMode', sortMode);
    renderSidebar();
  }));
  document.getElementById('btn-theme').addEventListener('click', toggleTheme);
  updateThemeButton();
  document.getElementById('btn-settings').addEventListener('click', openSettings);
  document.getElementById('btn-history').addEventListener('click', e => { e.stopPropagation(); toggleHistoryMenu(); });
  document.querySelectorAll('#changelog-panel .cl-fbtn').forEach(b =>
    b.addEventListener('click', () => { CL_FILTER = b.dataset.f; renderChangelog(); }));
  document.getElementById('btn-settings-cancel').addEventListener('click', () => document.getElementById('settings-dialog').close());
  document.getElementById('settings-form').addEventListener('submit', e => { e.preventDefault(); document.getElementById('settings-dialog').close(); applySettings(); });
  document.getElementById('btn-add-band').addEventListener('click', () => {
    coverDraft.splice(Math.max(0, coverDraft.length - 1), 0, { max: 5, bg: '#ffd966' });
    renderCoverBands();
  });
  document.getElementById('btn-restore-bands').addEventListener('click', () => {
    coverDraft = defaultCoverBands().map(b => ({ max: b.max, bg: b.bg }));
    renderCoverBands();
  });
  document.getElementById('btn-restore-orders').addEventListener('click', restoreImportedOrders);
  // upload is triggered by the File Imports tiles (wireImportDnd); only the file-input change handlers live here
  document.getElementById('asp-file').addEventListener('change', aspFileChosen);
  document.getElementById('po-file').addEventListener('change', e => poFileChosen(e, 'po'));
  document.getElementById('containers-file').addEventListener('change', e => poFileChosen(e, 'containers'));
  document.getElementById('btn-po-diag').addEventListener('click', openPoDiag);
  document.getElementById('po-diag-close').addEventListener('click', () => document.getElementById('po-diag-dialog').close());
  document.getElementById('po-detail-close').addEventListener('click', () => document.getElementById('po-detail-dialog').close());
  document.addEventListener('click', e => { const chip = e.target.closest && e.target.closest('.po-chip[data-po]'); if (chip) openPoDetail(chip.dataset.po); });
  document.getElementById('btn-pum-cycle').addEventListener('click', () => startPoReview());
  document.getElementById('btn-po-apply').addEventListener('click', openRetimeDialog);
  document.getElementById('po-apply-cancel').addEventListener('click', () => document.getElementById('po-apply-dialog').close());
  document.getElementById('po-apply-go').addEventListener('click', applyRetime);
  document.getElementById('btn-po-undo').addEventListener('click', undoRetime);
  document.getElementById('asp-cancel').addEventListener('click', () => document.getElementById('asp-dialog').close());
  document.getElementById('asp-apply').addEventListener('click', applyAspUpdates);
  document.getElementById('landed-file').addEventListener('change', landedFileChosen);
  document.getElementById('landed-cancel').addEventListener('click', () => document.getElementById('landed-dialog').close());
  document.getElementById('landed-apply').addEventListener('click', applyLandedUpdates);
  document.getElementById('landed-search').addEventListener('input', renderLandedPreview);
  document.getElementById('landed-list').addEventListener('input', e => { if (e.target.classList.contains('lc-in')) landedEditInput(e.target); });
  document.getElementById('buying-file').addEventListener('change', buyingFileChosen);
  document.getElementById('main').addEventListener('click', e => {
    const a = e.target.closest('.gy-link');
    if (a) { GY_FILTER = a.dataset.gySup || ''; setView('graveyard'); }
  });
  document.getElementById('sku-grave').addEventListener('click', async () => {
    if (!SKU_EDIT) return;
    const years = [...document.querySelectorAll('#sku-years input:checked')].map(i => i.value);
    if (!years.length) { alert('Pick at least one year to apply to.'); return; }
    const code = SKU_EDIT.code;
    if (!confirm(`Move ${code} to the Graveyard for ${years.join(', ')}?\n\nIt leaves the Plan and supplier screens (set Not Live, proposed rebuys cleared) but stays in every total. Restore it any time from the Graveyard tab.`)) return;
    document.getElementById('sku-dialog').close();
    await setRemoved([code], true, years);
  });
  document.getElementById('buying-cancel').addEventListener('click', () => document.getElementById('buying-dialog').close());
  document.getElementById('buying-apply').addEventListener('click', applyBuyingUpdates);
  document.getElementById('duty-file').addEventListener('change', dutyFileChosen);
  document.getElementById('budget-file').addEventListener('change', budgetFileChosen);
  document.getElementById('images-file').addEventListener('change', imagesFileChosen);
  document.getElementById('pim-file').addEventListener('change', pimFileChosen);
  document.getElementById('bud-flag').addEventListener('click', toggleBudget);
  document.getElementById('duty-cancel').addEventListener('click', () => document.getElementById('duty-dialog').close());
  document.getElementById('duty-apply').addEventListener('click', applyDutyUpdates);
  // per-product Details dialog
  document.getElementById('sku-cancel').addEventListener('click', () => document.getElementById('sku-dialog').close());
  document.getElementById('sku-save').addEventListener('click', submitSkuDetails);
  document.getElementById('sku-fc-annual').addEventListener('keydown', e => { if (e.key === 'Enter') { e.preventDefault(); document.getElementById('sku-fc-scale').click(); } });
  document.getElementById('sku-fc-season').addEventListener('click', () => {
    const a = skuFcAnnual(); if (a == null) return;
    const sku = skuById.get(SKU_EDIT.id);
    skuFcSet(newProductProfile(document.getElementById('sku-season').value, document.getElementById('sku-category').value || sku.category)
      .map(v => (a / WEEKS) * v));
  });
  document.getElementById('sku-fc-scale').addEventListener('click', () => {
    const a = skuFcAnnual(); if (a == null) return;
    const tot = SKU_EDIT.weekly.reduce((x, y) => x + y, 0);
    skuFcSet(tot > 0 ? SKU_EDIT.weekly.map(v => v * (a / tot)) : new Array(WEEKS).fill(a / WEEKS));
  });
  document.getElementById('sku-fc-flat').addEventListener('click', () => {
    const a = skuFcAnnual(); if (a == null) return;
    skuFcSet(new Array(WEEKS).fill(a / WEEKS));
  });
  document.getElementById('sku-fc-ly').addEventListener('click', () => {
    const sku = skuById.get(SKU_EDIT.id);
    const ly = (sku.ly || []).slice(0, WEEKS);
    if (!ly.some(v => v)) { document.getElementById('sku-msg').textContent = 'This product has no last-year sales to copy.'; return; }
    skuFcSet(ly);
  });
  document.getElementById('sku-fc-reset').addEventListener('click', () => skuFcSet(SKU_EDIT.weekly0));
  document.getElementById('cartons-file').addEventListener('change', cartonsFileChosen);
  document.getElementById('cartons-cancel').addEventListener('click', () => document.getElementById('cartons-dialog').close());
  document.getElementById('cartons-apply').addEventListener('click', applyCartonsImport);
  // Sales by Account runs through the weekly-sales flow: it banks the week's actual units AND
  // that week's sales by customer (channel history → the 52-week channel index)
  document.getElementById('chanidx-file').addEventListener('change', wksalesFileChosen);
  document.getElementById('channel-close').addEventListener('click', () => document.getElementById('channel-dialog').close());
  document.getElementById('wksales-file').addEventListener('change', wksalesFileChosen);
  document.getElementById('wksales-cancel').addEventListener('click', () => document.getElementById('wksales-dialog').close());
  document.getElementById('wksales-apply').addEventListener('click', applyWksalesUpdates);
  document.getElementById('wksales-week').addEventListener('change', wksalesWeekNote);
  document.getElementById('asp-compare').addEventListener('click', e => {
    const tr = e.target.closest('.asp-cmp-row'); if (tr) aspChooseBasis(tr.dataset.basis);
  });
  document.getElementById('asp-edit-search').addEventListener('input', renderAspEditor);
  document.getElementById('asp-edit-stale-only').addEventListener('change', renderAspEditor);
  document.getElementById('btn-apply-manual-asp').addEventListener('click', applyManualAsp);
  document.getElementById('cbm-edit-search').addEventListener('input', renderCbmEditor);
  document.getElementById('cbm-edit-manual-only').addEventListener('change', renderCbmEditor);
  document.getElementById('btn-apply-manual-cbm').addEventListener('click', applyManualCbm);
  document.getElementById('btn-add-product').addEventListener('click', openAddProductDialog);
  document.getElementById('ap-supplier').addEventListener('change', apToggleNewSupplier);
  document.getElementById('ap-forecast').addEventListener('input', apForecastNote);
  document.getElementById('ap-season').addEventListener('change', apForecastNote);
  document.getElementById('ap-category').addEventListener('input', apForecastNote);
  document.getElementById('ap-cancel').addEventListener('click', () => document.getElementById('addprod-dialog').close());
  document.getElementById('ap-save').addEventListener('click', submitAddProduct);
  document.getElementById('ap-pack').addEventListener('input', apCartonRecalc);
  document.getElementById('ap-weightlimit').addEventListener('change', apCartonRecalc);
  document.getElementById('ap-carton-add').addEventListener('click', () => { AP_CARTONS.push({ l: '', w: '', h: '', kg: '' }); apCartonRender(); });
  document.getElementById('ap-cbm').addEventListener('input', () => { AP_CBM_MANUAL = true; });   // hand-edited CBM wins
  // same for the loading qty + pallet type: a typed value wins, blanking it hands back to auto
  document.getElementById('ap-fpq').addEventListener('input', e => {
    AP_FPQ_MANUAL = (e.target.value || '').trim() !== '';
    if (!AP_FPQ_MANUAL) apCartonRecalc(); else e.target.classList.remove('ap-need');
  });
  document.getElementById('ap-pallet').addEventListener('change', e => {
    AP_PALLET_MANUAL = (e.target.value || '') !== '';
    apCartonRecalc();
  });
  document.getElementById('carton-pack').addEventListener('input', cartonReadState);
  document.getElementById('carton-weightlimit').addEventListener('change', cartonRecalc);
  document.getElementById('carton-add').addEventListener('click', () => { CARTON_EDIT.cartons.push({ l: '', w: '', h: '', kg: '' }); cartonRenderRows(); });
  document.getElementById('carton-cancel').addEventListener('click', () => document.getElementById('carton-dialog').close());
  document.getElementById('carton-save').addEventListener('click', submitCartons);
  document.getElementById('btn-export').addEventListener('click', exportCsv);
  document.getElementById('btn-export-forecast').addEventListener('click', openForecastExportDialog);
  document.getElementById('btn-export-stock').addEventListener('click', exportStock);
  document.getElementById('btn-export-mkt').addEventListener('click', exportMarketing);
  document.getElementById('btn-recalc-storage').addEventListener('click', recalcStorageFromCartons);
  document.getElementById('fcexp-go').addEventListener('click', () => {
    const mode = (document.querySelector('input[name="fcexp-mode"]:checked') || {}).value || 'demand';
    SETTINGS.fc_export_mode = mode; markDirty();     // remember the last choice
    document.getElementById('fcexp-dialog').close();
    exportForecast(mode);
  });
  document.getElementById('btn-save-config').addEventListener('click', openSaveConfigDialog);
  document.getElementById('config-select').addEventListener('change', e => {
    const file = e.target.value; e.target.value = '';
    if (file) openLoadConfigDialog(file);
  });
  refreshConfigList();
  const ss = document.getElementById('season-strength');
  ss.addEventListener('input', () => document.getElementById('season-strength-val').textContent = ss.value + '%');
  const os = document.getElementById('season-ownshape');
  os.addEventListener('input', () => document.getElementById('season-ownshape-val').textContent = os.value + '%');
  const ws = document.getElementById('season-weatherStrength');
  ws.addEventListener('input', () => document.getElementById('season-weatherStrength-val').textContent = ws.value + '%');
  document.getElementById('target-value').addEventListener('input', updateTargetReadout);
  document.getElementById('fc-year-tabs').addEventListener('click', e => {
    const b = e.target.closest('.fc-yr-tab'); if (b) fcSelectYear(b.dataset.year);
  });
  document.querySelectorAll('input[name="fc-mode"]').forEach(r =>
    r.addEventListener('change', () => {
      const mode = (document.querySelector('input[name="fc-mode"]:checked') || {}).value;
      const box = document.getElementById('target-value');
      if (mode === 'target') { if (!box.value && fcSelectedYear === String(YEAR)) box.value = Math.round(forecastDemandTotal()); }
      else box.value = '';   // leaving Target mode clears the box so nothing stale lingers
      fcUpdateModeUI(); updateTargetReadout();
      if (fcSelectedYear) { FC_DRAFT[fcSelectedYear] = fcReadControls(); fcRenderYearTabs(); }
    }));
  document.getElementById('btn-season-revert').addEventListener('click', () => {
    fcWriteControls({ mode: 'off' });   // reset the selected year to Original
    applySettings();
  });
  document.querySelectorAll('.stab').forEach(b => b.addEventListener('click', () => setSettingsTab(b.dataset.tab)));
  // Toolbar dropdowns (<details class="dd">) close like normal menus: a click anywhere
  // outside, Escape, opening another one, or picking an action from a menu. (Re-renders
  // that must keep one open — ticking several Rows — reopen it via reopenDD.)
  const closeDDs = keep => document.querySelectorAll('details.dd[open]').forEach(d => { if (d !== keep) d.open = false; });
  document.addEventListener('click', e => {
    if (!e.target.isConnected) return;   // the click's element was re-rendered away (e.g. a slider release re-modelled the plan)
    const inDD = e.target.closest && e.target.closest('details.dd');
    closeDDs(inDD);
    if (inDD && e.target.closest('.dd-menu button')) inDD.open = false;
  });
  document.addEventListener('keydown', e => { if (e.key === 'Escape') closeDDs(null); });
  document.addEventListener('toggle', e => {
    if (e.target.matches && e.target.matches('details.dd') && e.target.open) { closeDDs(e.target); placeDD(e.target); }
  }, true);
  document.getElementById('explain-close').addEventListener('click', () => document.getElementById('explain-dialog').close());
  document.getElementById('notice-close').addEventListener('click', () => document.getElementById('notice-dialog').close());
  document.getElementById('btn-season-diag').addEventListener('click', () => {
    const diag = document.getElementById('season-diag');
    if (diag.classList.contains('hidden')) { renderSeasonDiag(); diag.classList.remove('hidden'); }
    else diag.classList.add('hidden');
  });
  document.addEventListener('keydown', e => {
    if ((e.ctrlKey || e.metaKey) && e.key === 's') { e.preventDefault(); saveNow(); }
  });
  document.addEventListener('visibilitychange', () => { if (document.visibilityState === 'hidden') savePlanPlace(); });
  await loadYear(active);
  restorePlanPlace();   // back to the rows the user was looking at when the app was closed
}

init();
