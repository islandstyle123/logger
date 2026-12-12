/**
 * Leadership → Google Sheets sync
 *
 * One-time setup (about 5 minutes):
 *  1. Create a new Google Sheet in your own Drive (not in a shared folder).
 *  2. Extensions → Apps Script. Delete what's there, paste this whole file, click Save.
 *  3. In the function menu at the top choose "setup" and click Run. Approve the permissions.
 *     A "Setup" tab appears in the sheet with your sync key.
 *  4. Deploy → New deployment → gear icon → Web app.
 *     Execute as: Me.  Who has access: Anyone.  Click Deploy and copy the Web app URL.
 *  5. In the Leadership app: ⚙ Setup → Google Sheets sync → paste the URL and the key → Connect.
 *
 * The web address only accepts data that carries your key; it never sends any data back out.
 * Keep the key private. To change it, run "setup" again and paste the new key into the app.
 */

const DAILY_COLS = ["Date", "Day", "Weight", "7-day avg", "Plan", "Calories", "Jacking", "Fucking", "Grades",
  "Grade avg", "Marital +", "Marital −", "Marital net", "Reflection"];
const WEEKLY_COLS = ["Week of", "Through", "Focuses met", "Focuses total", "Completion", "7-day avg", "Weight change",
  "Weigh-ins", "Avg calories", "Calorie days", "Jacking", "Fucking", "Grade avg", "Marital +", "Marital −",
  "Marital net", "Successes", "Obstacles", "Coach report"];
const DATE_COLS = { "Date": 1, "Week of": 1, "Through": 1 };

/* ---------- one-time setup ---------- */
function setup() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  ensureSheet_(ss, "Daily", DAILY_COLS);
  ensureSheet_(ss, "Weekly", WEEKLY_COLS);
  const dash = ss.getSheetByName("Dashboard") || ss.insertSheet("Dashboard", 0);
  dash.getRange("A1").setValue("Leadership dashboard").setFontSize(16).setFontWeight("bold");
  dash.getRange("A2").setValue("Waiting for the first sync from the app.").setFontColor("#777777");
  const key = Utilities.getUuid().replace(/-/g, "");
  PropertiesService.getScriptProperties().setProperty("SYNC_KEY", key);
  const s = ss.getSheetByName("Setup") || ss.insertSheet("Setup");
  s.clear();
  s.getRange("A1:B4").setValues([
    ["Sync key", key],
    ["Next step", "Deploy → New deployment → Web app (Execute as: Me, Who has access: Anyone). Copy the Web app URL."],
    ["Then", "In the app: ⚙ Setup → Google Sheets sync → paste the URL and this key → Connect."],
    ["Privacy", "Keep this sheet in your own Drive, not a shared folder. Delete this tab after connecting if you like."]
  ]);
  s.getRange("A1:A4").setFontWeight("bold");
  s.setColumnWidth(1, 110); s.setColumnWidth(2, 640);
  const def = ss.getSheetByName("Sheet1");
  if (def && def.getLastRow() === 0 && ss.getSheets().length > 1) ss.deleteSheet(def);
  ss.setActiveSheet(s);
}

function onOpen() {
  SpreadsheetApp.getUi().createMenu("Leadership")
    .addItem("Rebuild dashboard charts", "rebuildDashboard")
    .addToUi();
}
function rebuildDashboard() { buildDashboard_(SpreadsheetApp.getActiveSpreadsheet(), true); }

/* ---------- receiving data from the app ---------- */
function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(25000);
  try {
    const body = JSON.parse(e.postData.contents);
    const key = PropertiesService.getScriptProperties().getProperty("SYNC_KEY");
    if (!key || body.key !== key) return out_({ ok: false, error: "Wrong sync key" });
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    if (body.ping) return out_({ ok: true, ping: true, sheet: ss.getName() });
    const added = upsert_(ss, "Daily", DAILY_COLS, body.daily || [], "Date")
      + upsert_(ss, "Weekly", WEEKLY_COLS, body.weekly || [], "Week of");
    if (body.summary) writeSummary_(ss, body.summary);
    buildDashboard_(ss, added > 0);
    return out_({ ok: true, daily: (body.daily || []).length, weekly: (body.weekly || []).length });
  } catch (err) {
    return out_({ ok: false, error: String(err && err.message || err) });
  } finally {
    lock.releaseLock();
  }
}
function doGet() { return out_({ ok: true, note: "Leadership sync is running. It only accepts data from the app." }); }
function out_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }

function ensureSheet_(ss, name, cols) {
  let sh = ss.getSheetByName(name);
  if (!sh) sh = ss.insertSheet(name);
  if (sh.getLastRow() === 0) {
    sh.getRange(1, 1, 1, cols.length).setValues([cols]).setFontWeight("bold");
    sh.setFrozenRows(1);
    sh.getRange("A:A").setNumberFormat("yyyy-mm-dd");
  }
  return sh;
}
function toDate_(s) { const p = String(s).split("-").map(Number); return new Date(p[0], p[1] - 1, p[2]); }
function keyOf_(v, tz) {
  if (v instanceof Date) return Utilities.formatDate(v, tz, "yyyy-MM-dd");
  return String(v || "").slice(0, 10);
}

/* Each row from the app is an object of column name → value, keyed by its date.
   Existing rows are replaced; new rows are added; new columns (e.g. a new focus) are created. */
function upsert_(ss, name, fixed, rows, keyCol) {
  const sh = ensureSheet_(ss, name, fixed);
  if (!rows.length) return 0;
  const tz = ss.getSpreadsheetTimeZone();
  let headers = sh.getRange(1, 1, 1, Math.max(1, sh.getLastColumn())).getValues()[0].map(String);
  let added = 0;
  rows.forEach(r => Object.keys(r).forEach(k => {
    if (headers.indexOf(k) < 0) { headers.push(k); added++; }
  }));
  if (added) sh.getRange(1, 1, 1, headers.length).setValues([headers]).setFontWeight("bold");
  const last = sh.getLastRow();
  const keys = last > 1 ? sh.getRange(2, 1, last - 1, 1).getValues().map(v => keyOf_(v[0], tz)) : [];
  const fresh = [];
  rows.forEach(r => {
    const line = headers.map(h => {
      if (!(h in r) || r[h] === null || r[h] === undefined) return "";
      return DATE_COLS[h] && r[h] ? toDate_(r[h]) : r[h];
    });
    const i = keys.indexOf(String(r[keyCol]));
    if (i >= 0) sh.getRange(i + 2, 1, 1, headers.length).setValues([line]);
    else fresh.push(line);
  });
  if (fresh.length) {
    sh.getRange(sh.getLastRow() + 1, 1, fresh.length, headers.length).setValues(fresh);
    sh.getRange(2, 1, sh.getLastRow() - 1, headers.length).sort(1);
  }
  formatSheet_(sh, headers);
  return added;
}
function formatSheet_(sh, headers) {
  const n = Math.max(1, sh.getMaxRows() - 1);
  headers.forEach((h, i) => {
    const col = sh.getRange(2, i + 1, n, 1);
    if (DATE_COLS[h]) col.setNumberFormat("yyyy-mm-dd");
    else if (h === "Completion" || / %$/.test(h)) col.setNumberFormat("0%");
    else if (h === "Calories" || h === "Avg calories") col.setNumberFormat("#,##0");
  });
}

/* ---------- dashboard ---------- */
function writeSummary_(ss, summary) {
  const d = ss.getSheetByName("Dashboard") || ss.insertSheet("Dashboard", 0);
  const rows = Object.keys(summary).map(k => [k, summary[k]]);
  d.getRange("A1").setValue("Leadership dashboard").setFontSize(16).setFontWeight("bold");
  d.getRange("A2:B14").clearContent();
  if (rows.length) d.getRange(2, 1, rows.length, 2).setValues(rows);
  d.getRange(2, 1, rows.length || 1, 1).setFontColor("#777777");
  d.getRange(2, 2, rows.length || 1, 1).setFontWeight("bold").setHorizontalAlignment("left");
  d.setColumnWidth(1, 150); d.setColumnWidth(2, 220);
}
function col_(sh, name) { const h = sh.getRange(1, 1, 1, Math.max(1, sh.getLastColumn())).getValues()[0]; return h.indexOf(name) + 1; }

function buildDashboard_(ss, force) {
  const d = ss.getSheetByName("Dashboard") || ss.insertSheet("Dashboard", 0);
  if (d.getCharts().length && !force) return;
  d.getCharts().forEach(c => d.removeChart(c));
  const daily = ss.getSheetByName("Daily"), weekly = ss.getSheetByName("Weekly");
  if (!daily || !weekly) return;
  const N = 2000;
  const dr = name => { const c = col_(daily, name); return c ? daily.getRange(1, c, N, 1) : null; };
  const wr = name => { const c = col_(weekly, name); return c ? weekly.getRange(1, c, N, 1) : null; };
  const fixedW = WEEKLY_COLS.length;
  const whead = weekly.getRange(1, 1, 1, Math.max(1, weekly.getLastColumn())).getValues()[0];
  const focusPct = whead.slice(fixedW).filter(h => / %$/.test(h)).map(h => wr(h));
  const charts = [
    { title: "Weight · 7-day average · plan", type: Charts.ChartType.LINE, ranges: [dr("Date"), dr("Weight"), dr("7-day avg"), dr("Plan")],
      opts: { colors: ["#bbbbbb", "#c6a467", "#555555"], pointSize: 3, lineWidth: 2, interpolateNulls: true, "series.0.lineWidth": 0, "series.2.lineDashStyle": [4, 4] } },
    { title: "Weekly focus completion", type: Charts.ChartType.COLUMN, ranges: [wr("Week of"), wr("Completion")],
      opts: { colors: ["#87a98d"], "vAxis.format": "percent", "vAxis.viewWindow.min": 0, "vAxis.viewWindow.max": 1, legend: "none" } },
    { title: "Completion by focus", type: Charts.ChartType.LINE, ranges: [wr("Week of")].concat(focusPct),
      opts: { "vAxis.format": "percent", "vAxis.viewWindow.min": 0, "vAxis.viewWindow.max": 1, pointSize: 4 } },
    { title: "Calories per day", type: Charts.ChartType.COLUMN, ranges: [dr("Date"), dr("Calories")], opts: { colors: ["#c6a467"], legend: "none" } },
    { title: "Wasted time on phone (min per day)", type: Charts.ChartType.COLUMN, ranges: [dr("Date"), dr("Wasted time on phone (min)")], opts: { colors: ["#c4705f"], legend: "none" } },
    { title: "Marital interactions per week", type: Charts.ChartType.COLUMN, ranges: [wr("Week of"), wr("Marital +"), wr("Marital −"), wr("Marital net")],
      opts: { colors: ["#87a98d", "#c4705f", "#c6a467"] } },
    { title: "Jacking & Fucking per week", type: Charts.ChartType.COLUMN, ranges: [wr("Week of"), wr("Jacking"), wr("Fucking")], opts: { colors: ["#8d8a82", "#c6a467"] } },
    { title: "Grade average (A = 4 … F = 0)", type: Charts.ChartType.LINE, ranges: [wr("Week of"), wr("Grade avg")],
      opts: { colors: ["#c6a467"], pointSize: 5, interpolateNulls: true, "vAxis.viewWindow.min": 0, "vAxis.viewWindow.max": 4, legend: "none" } }
  ];
  let i = 0;
  charts.forEach(c => {
    const rs = c.ranges.filter(Boolean);
    if (rs.length < 2) return;
    let b = d.newChart().setChartType(c.type).setNumHeaders(1).setOption("title", c.title)
      .setOption("legend", { position: "bottom" }).setOption("width", 560).setOption("height", 300)
      .setPosition(16 + Math.floor(i / 2) * 16, 1 + (i % 2) * 7, 0, 0);
    rs.forEach(r => { b = b.addRange(r); });
    Object.keys(c.opts).forEach(k => { b = b.setOption(k, c.opts[k]); });
    d.insertChart(b.build());
    i++;
  });
}
