/**
 * 30-Day Outflow Chart with Risk Threshold
 * Source: 'Own Funds movements' tab — columns from "Reporting Date" through "Operational - Payroll".
 *
 * What it does
 *  1. Finds the header row and the "Reporting Date" + "Operational - Payroll" columns by name.
 *  2. Treats every column in that block as an outflow component, sums them per row -> daily outflow.
 *  3. Keeps only the most recent 30 calendar days of data.
 *  4. Aggregates total outflow per day onto a helper sheet.
 *  5. Builds/refreshes a combo chart: daily outflow columns + a flat 3,000,000 USD risk-threshold line.
 *
 * Run: Extensions ▸ Apps Script ▸ paste this ▸ run buildOutflowChart() (authorise on first run).
 * A custom "Liquidity" menu is also added on open.
 */

// ─────────────────────────────── CONFIG ───────────────────────────────
const CONFIG = {
  SOURCE_SHEET: 'Own Funds movements',   // tab to read from
  HEADER_START: 'Reporting Date',        // first column of the block (the date)
  HEADER_END:   'Operational - Payroll', // last column of the block
  DATE_HEADER:  'Reporting Date',        // which column holds the date used for the 30-day window

  WINDOW_DAYS:  30,                      // length of the look-back window
  THRESHOLD:    3000000,                 // 3M USD risk line
  ANCHOR:       'latest',                // 'latest' = 30 days up to newest data row; 'today' = up to today

  // Outflows in liquidity sheets are often stored as negatives.
  //  'abs'      -> plot magnitude of the summed block (recommended, compares to +3M)
  //  'negonly'  -> sum only the negative components, flip to positive
  //  'asis'     -> plot the raw signed sum
  OUTFLOW_MODE: 'abs',

  OUTPUT_SHEET: 'Outflow 30d (auto)',    // helper sheet for chart data (created/overwritten)
};
// ───────────────────────────────────────────────────────────────────────

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('Liquidity')
    .addItem('Build / refresh 30-day outflow chart', 'buildOutflowChart')
    .addToUi();
}

function buildOutflowChart() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const src = ss.getSheetByName(CONFIG.SOURCE_SHEET);
  if (!src) throw new Error('Sheet not found: ' + CONFIG.SOURCE_SHEET);

  const values = src.getDataRange().getValues();

  // --- locate header row + the relevant columns -------------------------
  const norm = s => String(s).trim().toLowerCase();
  let headerRow = -1, cStart = -1, cEnd = -1, cDate = -1;
  for (let r = 0; r < Math.min(values.length, 50); r++) {
    const row = values[r].map(norm);
    const s = row.indexOf(norm(CONFIG.HEADER_START));
    const e = row.indexOf(norm(CONFIG.HEADER_END));
    if (s !== -1 && e !== -1) {
      headerRow = r; cStart = s; cEnd = e;
      cDate = row.indexOf(norm(CONFIG.DATE_HEADER));
      break;
    }
  }
  if (headerRow === -1)
    throw new Error('Could not find headers "' + CONFIG.HEADER_START + '" and "' +
      CONFIG.HEADER_END + '" in the first 50 rows of ' + CONFIG.SOURCE_SHEET);
  if (cEnd < cStart) { const t = cStart; cStart = cEnd; cEnd = t; }
  if (cDate === -1) cDate = cStart;

  // outflow component columns = the block, excluding the date column itself
  const outflowCols = [];
  for (let c = cStart; c <= cEnd; c++) if (c !== cDate) outflowCols.push(c);

  // --- collect & aggregate daily outflow --------------------------------
  const dayTotals = {};                          // 'yyyy-MM-dd' -> number
  let maxDate = null;
  for (let r = headerRow + 1; r < values.length; r++) {
    const raw = values[r][cDate];
    const d = toDate(raw);
    if (!d) continue;

    let sum = 0;
    for (const c of outflowCols) {
      const v = values[r][c];
      if (typeof v !== 'number' || !isFinite(v)) continue;
      if (CONFIG.OUTFLOW_MODE === 'negonly') { if (v < 0) sum += v; }
      else sum += v;
    }
    if (CONFIG.OUTFLOW_MODE === 'abs' || CONFIG.OUTFLOW_MODE === 'negonly') sum = Math.abs(sum);

    const key = fmt(d);
    dayTotals[key] = (dayTotals[key] || 0) + sum;
    if (!maxDate || d > maxDate) maxDate = d;
  }
  if (!maxDate) throw new Error('No valid dates found under "' + CONFIG.DATE_HEADER + '".');

  // --- 30-day window ----------------------------------------------------
  const anchor = CONFIG.ANCHOR === 'today' ? stripTime(new Date()) : stripTime(maxDate);
  const start = new Date(anchor); start.setDate(start.getDate() - (CONFIG.WINDOW_DAYS - 1));

  const out = [['Date', 'Total Outflow (USD)', 'Risk Threshold (3M USD)']];
  for (let i = 0; i < CONFIG.WINDOW_DAYS; i++) {
    const d = new Date(start); d.setDate(start.getDate() + i);
    out.push([d, dayTotals[fmt(d)] || 0, CONFIG.THRESHOLD]);
  }

  // --- write helper sheet ----------------------------------------------
  let dst = ss.getSheetByName(CONFIG.OUTPUT_SHEET);
  if (!dst) dst = ss.insertSheet(CONFIG.OUTPUT_SHEET);
  dst.clear();
  dst.getRange(1, 1, out.length, 3).setValues(out);
  dst.getRange(2, 1, out.length - 1, 1).setNumberFormat('yyyy-mm-dd');
  dst.getRange(2, 2, out.length - 1, 2).setNumberFormat('#,##0');
  dst.getRange(1, 1, 1, 3).setFontWeight('bold');
  dst.setFrozenRows(1);

  // --- (re)build the chart ---------------------------------------------
  dst.getCharts().forEach(c => dst.removeChart(c));
  const chart = dst.newChart()
    .asComboChart()
    .addRange(dst.getRange(1, 1, out.length, 3))
    .setNumHeaders(1)
    .setOption('title', CONFIG.WINDOW_DAYS + '-Day Own-Funds Outflow vs 3M USD Risk Threshold')
    .setOption('legend', { position: 'bottom' })
    .setOption('hAxis', { title: 'Reporting Date', format: 'MMM d' })
    .setOption('vAxis', { title: 'Outflow (USD)', format: 'short' })
    .setOption('series', {
      0: { type: 'bars', labelInLegend: 'Daily Outflow', color: '#1f77b4' },
      1: { type: 'line', labelInLegend: 'Risk Threshold (3M)', color: '#d62728',
           lineDashStyle: [6, 3], pointSize: 0 },
    })
    .setPosition(2, 5, 0, 0)
    .build();
  dst.insertChart(chart);

  SpreadsheetApp.getActive().toast(
    'Built chart from ' + fmt(start) + ' to ' + fmt(anchor) +
    ' (' + outflowCols.length + ' outflow columns).', 'Outflow chart', 6);
}

// ───────────────────────────── helpers ─────────────────────────────────
function toDate(v) {
  if (v instanceof Date && !isNaN(v)) return stripTime(v);
  if (typeof v === 'number' && v > 59) {                 // Sheets serial date
    const d = new Date(Date.UTC(1899, 11, 30) + v * 86400000);
    return stripTime(d);
  }
  if (typeof v === 'string' && v.trim()) {
    const d = new Date(v);
    if (!isNaN(d)) return stripTime(d);
  }
  return null;
}
function stripTime(d) { return new Date(d.getFullYear(), d.getMonth(), d.getDate()); }
function fmt(d) {
  return Utilities.formatDate(d, Session.getScriptTimeZone() || 'UTC', 'yyyy-MM-dd');
}
