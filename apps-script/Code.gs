/**
 * Cascade Tropicals — Outgoing Shipments
 * Standalone Apps Script project, bound by id to "CT Routes - Fleet".
 *
 * Everything is prefixed lp_ / LP_ except doGet(), which Apps Script requires by
 * that exact name. Reads the ERP-outFuture tab; never writes to it.
 *
 * Run from the editor when needed:
 *   lp_selfTest()             — check the wiring
 *   lp_peek()                 — dump how orders map to columns
 *   lp_setApiKeyPrompt()      — change the Anthropic key
 *   lp_removeRefreshTrigger() — delete the hourly trigger
 *   lp_setupStandalone()      — first-time setup (sheet id is baked in)
 */

var LP_CSV_URL = 'https://cascade-tropicalserp.growflo.us/system/data-grab/export/csv/outgoing-shipments-v1.csv';

/* ---- your sheet ---- */
var LP_SHEET_ID_DEFAULT = '1jJznrf1ULQuu4XYcdjEcHks4UWOK-OVA7da-WpmzQzQ';
var LP_ORDERS_SHEET = 'ERP-outFuture';   // read-only: the planner never writes here
var LP_HEADER_ROW = 8;                   // 1-based. 0 = find the "ship date" row automatically
var LP_PLAN_SHEET = 'SavedRoutes';       // where the board saves truck assignments

/**
 * Where lp_refreshOrders() may WRITE the CSV. Empty = refuse to write anywhere.
 * Left empty on purpose: ERP-outFuture already has 7 rows above the header, and
 * refreshing CLEARS THE WHOLE TAB. Only set this to a tab you're happy to lose,
 * and never to ERP-outFuture unless that tab is a plain CSV dump.
 */
var LP_REFRESH_TARGET = '';

/**
 * The deployed web-app URL (the one ending /exec). getUrl() misbehaves when called
 * from a dialog, so we store the real one. Set it once via lp_setPlannerUrl(), or
 * paste it here between the quotes.
 */
var LP_EXEC_URL = '';
var LP_MODEL = 'claude-sonnet-4-6';

/** Bound project -> active sheet. Standalone -> set LP_SHEET_ID in Script Properties. */
function lp_ss() {
  var id = PropertiesService.getScriptProperties().getProperty('LP_SHEET_ID') || LP_SHEET_ID_DEFAULT;
  if (id) return SpreadsheetApp.openById(id);
  var bound = SpreadsheetApp.getActiveSpreadsheet();
  if (bound) return bound;
  throw new Error('No spreadsheet: set LP_SHEET_ID_DEFAULT at the top of this file.');
}

/** The published web-app URL, however we can get it. */
function lp_webAppUrl() {
  var stored = PropertiesService.getScriptProperties().getProperty('LP_EXEC_URL') || LP_EXEC_URL;
  if (stored) return stored;
  try { return ScriptApp.getService().getUrl() || ''; } catch (e) { return ''; }
}

/**
 * The routing rules sent to Claude as the system prompt. Editable from the board;
 * LP_ROUTING_PROMPT above is the factory default it falls back to.
 */
function lp_getPrompt() {
  var saved = PropertiesService.getScriptProperties().getProperty('LP_PROMPT');
  return { text: (saved && saved.trim()) ? saved : LP_ROUTING_PROMPT, isCustom: !!(saved && saved.trim()) };
}

/** Called by the board. Pass an empty string to go back to the built-in default. */
function lp_savePrompt(text) {
  var p = PropertiesService.getScriptProperties();
  if (!text || !String(text).trim()) {
    p.deleteProperty('LP_PROMPT');
  } else {
    p.setProperty('LP_PROMPT', String(text));
  }
  return lp_getPrompt();
}

/** Your key may already be here under another name — try the usual suspects. */
function lp_apiKey() {
  var p = PropertiesService.getScriptProperties();
  var names = ['ANTHROPIC_API_KEY', 'ANTHROPIC_KEY', 'CLAUDE_API_KEY', 'API_KEY', 'anthropic_api_key'];
  for (var i = 0; i < names.length; i++) {
    var v = p.getProperty(names[i]);
    if (v && v.indexOf('sk-ant') === 0) return v;
  }
  return null;
}

var LP_ROUTING_PROMPT = [
  '### SYSTEM INSTRUCTIONS:',
  '- START/END: ALWAYS Cascade Tropicals LLC (8711 160th St SE, Snohomish). ',
  '- FIRST STOP: Day 1 of every route begins with a row for departing Cascade Tropicals LLC (truck emoji), as early as possible, to arrive at the first customer 5 mins before they open/request. Days after Day 1 do NOT depart from Cascade — see OVERNIGHTS below.',
  '- OVERNIGHTS: Some trucks run more than one day. The user message marks each day with a DAY header and states where that leg starts. '
  + 'Day 1 starts at Cascade Tropicals. Every later day starts from the PREVIOUS day\'s last stop (the driver stayed overnight nearby) and must NOT return to Cascade first — '
  + 'add a row for THAT departure too (truck emoji, e.g. "🚛 Depart <name>, <address> (overnight stop)"), using the exact name/address given in that day\'s header, as the first row of that day, before its deliveries. '
  + 'Keep each day\'s stops together and in the given day order. Only the FINAL day of the trip returns to Cascade — add that return row too (checkmark emoji). Any earlier day shown does NOT return to Cascade. '
  + 'Put a row reading "— DAY 2 —" (etc.) in the table right before that day\'s depart row, where each new day begins.',
  '- EFFICIENCY: Build the most efficient route.',
  '- STOP DURATION: 20 mins per stop to unload (do not show as a separate row).',
  '- DRIVE TIME: Never schedule two stops back-to-back with only the stop duration between them — every stop\'s time must equal the '
  + 'previous stop\'s departure (its arrival + unload time) PLUS the real driving time to get there. If a stop lists '
  + '"Estimated drive from previous stop: ~X min", use that number exactly — do not recalculate or shorten it. If no estimate is given, '
  + 'use your best judgment on real driving distance between the two addresses; never assume 0–5 minutes just because both are in the Seattle area.',
  '- CONSOLIDATION: Same address (same street and zip, whatever customer name or email is typed in the address) = ONE stop with ONE arrival time for ALL its customers. Combine names with a comma (Name1, Name2) or use (2x). Use only ONE 20-min duration for consolidated stops, except the SeaTac cargo address below.',
  '- SEATAC RULE: The SeaTac cargo address 2600 S 165th (Alaska Airlines Cargo, any customer) = ONE stop for ALL its customers, ONE arrival time, 1 hour in total to complete the delivery. These stops must be done before 9:00 AM.',
  '- PORTLAND TRUCKS: When a truck has 4 or more Portland-area stops, go clockwise from east to west (east side first, then south, then west, ending in the north-west). Start and end at Cascade Tropicals. Customer windows and typed instructions come first.',
  '- TIMING: Round all times UP to the next 5-minute increment.',
  '- CUTOFF: Last delivery must be by 6:00 PM. If route continues, resume next day at 7:00 AM.',
  '- FERRY: If going to the peninsula, recommend the ideal ferry name & sail time.',
  '- SPOKANE/ID RULE: If route includes Spokane or ID and has 4+ deliveries, ALWAYS start Day 1 at 4:30 AM.',
  '- CT GREENHOUSES: Always the LAST stop of the day prior to returning to Cascade Tropicals.',
  '',
  '### OUTPUT FORMAT — READ THIS BEFORE YOU ANSWER:',
  'Work out ferries, overnight legs, priority overrides, and timing SILENTLY. Do not show that work. '
  + 'Your entire reply must be the Markdown table and nothing else — no preamble, no numbered walkthrough, no "Detailed timing" '
  + 'section, no explanation of how you resolved conflicting instructions, no draft attempts, nothing after the table either. '
  + 'The very first characters of your reply must be the table\'s header row.',
  'Table columns (exactly 6): #, Time, Customer, Address, Order Notes, Delivery Notes',
  'Show only one row per stop (plus the depart/return/day-header rows described above). List every single stop. Do not truncate.'
].join('\n');

/* ------------------------------------------------------------------ */
/*  Menu + web app                                                     */
/* ------------------------------------------------------------------ */

/**
 * If your project has NO onOpen yet, uncomment this:
 *
 *   function onOpen() { lp_addMenu(); }
 *
 * If you ALREADY have an onOpen somewhere, don't add a second one —
 * just call lp_addMenu(); from inside the one you have.
 */
function lp_addMenu() {
  // One item on purpose. lp_selfTest(), lp_peek(), lp_setApiKeyPrompt() and
  // lp_removeRefreshTrigger() still exist — run them from the Apps Script editor.
  SpreadsheetApp.getUi()
    .createMenu('Outgoing Shipments')
    .addItem('Open board', 'lp_openPlanner')
    .addToUi();
}

/** Menu click -> opens the web app in a new tab. */
function lp_openPlanner() {
  var ui = SpreadsheetApp.getUi();
  var url = PropertiesService.getScriptProperties().getProperty('LP_EXEC_URL') || LP_EXEC_URL;
  // No stored URL, and we do NOT guess — getUrl() returns the wrong host from a dialog.
  if (!url || url.indexOf('/exec') === -1) {
    ui.alert('One-time setup needed',
      'Run lp_setPlannerUrl() once (in the Apps Script editor) and paste the web-app link that ends in /exec — ' +
      'the same URL that opens the planner when you visit it directly. Then this menu will work.',
      ui.ButtonSet.OK);
    return;
  }
  // No auto-redirect and no URL surgery. Just show the exact link, as a button.
  var html = HtmlService.createHtmlOutput(
    '<style>body{font:14px -apple-system,Arial,sans-serif;padding:20px;text-align:center;margin:0}' +
    'a.btn{display:inline-block;background:#1F5C8B;color:#fff;padding:12px 20px;border-radius:6px;' +
    'text-decoration:none;font-weight:500}.u{font-size:11px;color:#999;word-break:break-all;margin-top:14px}</style>' +
    '<p>Open Outgoing Shipments in a new tab:</p>' +
    '<p><a class="btn" href="' + url + '" target="_blank" rel="noopener" ' +
    'onclick="google.script.host.close()">Open Outgoing Shipments &#8599;</a></p>' +
    '<div class="u">' + url + '</div>'
  ).setWidth(340).setHeight(180);
  ui.showModalDialog(html, 'Outgoing Shipments');
}

/** Run once with your deployed /exec URL so the menu can open it reliably. */
function lp_setPlannerUrl(url) {
  var ui = SpreadsheetApp.getUi();
  if (!url) {
    var r = ui.prompt('Planner URL', 'Paste the web-app URL that ends in /exec:', ui.ButtonSet.OK_CANCEL);
    if (r.getSelectedButton() !== ui.Button.OK) return;
    url = r.getResponseText().trim();
  }
  if (url.indexOf('/exec') === -1) { ui.alert('That is not an /exec URL. Deploy > Manage deployments, copy the Web app URL.'); return; }
  PropertiesService.getScriptProperties().setProperty('LP_EXEC_URL', url);
  ui.alert('Saved. "Outgoing Shipments > Open board" will use this link now.');
}

/** Web app entry point. This is a standalone project, so nothing collides.
 *  Moving this into a project that already has a doGet? Delete this one and
 *  call lp_doGet(e) from theirs instead. */
function doGet(e) {
  return lp_doGet(e);
}

function lp_doGet(e) {
  if (e && e.parameter && e.parameter.page === 'help') {
    return HtmlService.createHtmlOutput(lp_helpHtml())
      .setTitle('How Outgoing Shipments / Routing works')
      .addMetaTag('viewport', 'width=device-width, initial-scale=1');
  }
  return lp_movedPage_();
}

/** The board now lives on GitHub Pages. The old Apps Script link only shows this notice (help page above still works). */
function lp_movedPage_() {
  var url = 'https://cascadetropicals.github.io/routing/';
  var html = '<!DOCTYPE html><html><head><base target="_top"><meta charset="utf-8">'
    + '<style>body{margin:0;min-height:100vh;display:flex;align-items:center;justify-content:center;font-family:system-ui,-apple-system,Segoe UI,Roboto,sans-serif;background:#F4F6F8;color:#1F2D3A}'
    + '.c{background:#fff;border:1px solid #D9DEE3;border-radius:12px;padding:28px 24px;max-width:380px;margin:16px;text-align:center}'
    + 'h1{font-size:20px;margin:0 0 8px}p{font-size:14px;color:#55606B;margin:0 0 18px}'
    + 'a{display:inline-block;background:#1F5C8B;color:#fff;text-decoration:none;padding:12px 20px;border-radius:8px;font-weight:600}'
    + '@media(prefers-color-scheme:dark){body{background:#14181C;color:#E8EDF1}.c{background:#1E242A;border-color:#33404B}p{color:#A9B4BE}}</style></head>'
    + '<body><div class="c"><h1>The board has moved</h1><p>Outgoing Shipments / Routing now lives at a new address. Please use the new link and sign in with your Google account.</p>'
    + '<a href="' + url + '" target="_top">Open the new board</a></div></body></html>';
  return HtmlService.createHtmlOutput(html)
    .setTitle('Outgoing Shipments / Routing has moved')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

/* ------------------------------------------------------------------ */
/*  CSV -> Orders tab.  Runs on Google's servers, so CORS is not a      */
/*  thing here. This is the whole reason Apps Script solves the problem.*/
/* ------------------------------------------------------------------ */

function lp_refreshOrders() {
  var opts = { muteHttpExceptions: true, followRedirects: true, validateHttpsCertificates: true };
  var token = PropertiesService.getScriptProperties().getProperty('LP_ERP_TOKEN') ||
              PropertiesService.getScriptProperties().getProperty('ERP_TOKEN');
  if (token) opts.headers = { Authorization: 'Bearer ' + token };

  var res = UrlFetchApp.fetch(LP_CSV_URL, opts);
  var code = res.getResponseCode();
  if (code !== 200) throw new Error('ERP returned HTTP ' + code + ' — ' + res.getContentText().slice(0, 200));

  var text = res.getContentText();
  if (text.slice(0, 400).toLowerCase().indexOf('<html') !== -1)
    throw new Error('Got an HTML page, not CSV. The export needs a token — set LP_ERP_TOKEN in Script Properties.');

  var target = PropertiesService.getScriptProperties().getProperty('LP_REFRESH_TARGET') || LP_REFRESH_TARGET;
  if (!target) throw new Error(
    'Refresh is off. "' + LP_ORDERS_SHEET + '" already has content above the header and refreshing CLEARS the tab.\n\n' +
    'If that tab is filled by something else (an IMPORTDATA formula, another script), leave this alone — the planner ' +
    'just reads it.\n\nTo let this script write the CSV instead, set LP_REFRESH_TARGET to a throwaway tab name.');
  if (target === LP_ORDERS_SHEET && LP_HEADER_ROW > 4) throw new Error(
    'Refusing to overwrite "' + target + '": its header is on row ' + LP_HEADER_ROW + ', so it is not a raw CSV dump. ' +
    'Point LP_REFRESH_TARGET at a different tab.');

  var rows = Utilities.parseCsv(text);
  var ss = lp_ss();
  var sh = ss.getSheetByName(target) || ss.insertSheet(target);
  sh.clear();
  // pad ragged rows so setValues doesn't throw
  var width = 0;
  rows.forEach(function (r) { width = Math.max(width, r.length); });
  rows = rows.map(function (r) {
    var c = r.slice();
    while (c.length < width) c.push('');
    return c;
  });
  sh.getRange(1, 1, rows.length, width).setValues(rows);
  PropertiesService.getScriptProperties().setProperty('LP_LAST_SYNC', new Date().toISOString());
  return rows.length;
}

function lp_refreshOrdersMenu() {
  try {
    var n = lp_refreshOrders();
    SpreadsheetApp.getUi().alert('Loaded ' + n + ' rows into "' + LP_ORDERS_SHEET + '".');
  } catch (e) {
    SpreadsheetApp.getUi().alert('Refresh failed:\n\n' + e.message);
  }
}

function lp_installTrigger() {
  var target = PropertiesService.getScriptProperties().getProperty('LP_REFRESH_TARGET') || LP_REFRESH_TARGET;
  if (!target) {
    SpreadsheetApp.getUi().alert('Nothing to install: this script only reads "' + LP_ORDERS_SHEET +
      '". Whatever already fills that tab keeps doing so. Set LP_REFRESH_TARGET only if you want this script to fetch the CSV itself.');
    return;
  }
  ScriptApp.getProjectTriggers().forEach(function (t) {
    if (t.getHandlerFunction() === 'lp_refreshOrders') ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger('lp_refreshOrders').timeBased().everyHours(1).create();
  SpreadsheetApp.getUi().alert('"' + target + '" will refresh from the ERP every hour.');
}

/* ------------------------------------------------------------------ */
/*  Client API                                                         */
/* ------------------------------------------------------------------ */

/** Reads the Orders tab, skips the export's preamble, returns objects. */
function lp_getBoard() {
  var ss = lp_ss();
  var sh = ss.getSheetByName(LP_ORDERS_SHEET);
  if (!sh) throw new Error('No tab named "' + LP_ORDERS_SHEET + '" in this spreadsheet.');
  var values = sh.getDataRange().getDisplayValues();

  // Header is on a known row (LP_HEADER_ROW, 1-based); fall back to sniffing.
  var h = LP_HEADER_ROW > 0 ? LP_HEADER_ROW - 1 : -1;
  if (h < 0 || !String(values[h] && values[h][0] || '').trim()) {
    h = -1;
    for (var i = 0; i < Math.min(values.length, 20); i++) {
      if (String(values[i][0] || '').trim().toLowerCase() === 'ship date') { h = i; break; }
    }
  }
  if (h === -1 || !values[h]) throw new Error('No header row found in "' + LP_ORDERS_SHEET + '" (expected row ' + LP_HEADER_ROW + ').');

  var headers = values[h].map(function (x) { return String(x).trim(); });
  var exported = '';
  for (var j = 0; j < h; j++) {
    var c0 = String(values[j][0] || '').toLowerCase();
    if (c0.indexOf('exported') === 0 || c0.indexOf('updated') === 0) exported = String(values[j][1] || '') || String(values[j][0] || '');
  }

  var out = [];
  for (var r = h + 1; r < values.length; r++) {
    var row = values[r];
    if (!row.join('').trim()) continue;
    var o = {};
    for (var c = 0; c < headers.length; c++) if (headers[c]) o[headers[c]] = row[c];
    out.push(o);
  }
  return {
    rows: out,
    exported: exported,
    lastSync: PropertiesService.getScriptProperties().getProperty('LP_LAST_SYNC') || '',
    plan: lp_readPlan(),
    regions: lp_readRegions_(ss),
    feedback: lp_readFeedback(),
    hasKey: !!lp_apiKey(),
    execUrl: lp_webAppUrl(),
    user: (lp_user_() || 'someone')
  };
}

/**
 * "AI Feedback" tab — Eailani's per-route audit log, written from the routing board:
 *   Date | Truck/Route | Thumbs Up | What AI Did | What I Did To Fix It | Status | Review Notes |
 *   Added By | Date Added
 * One row per audit note ("what the AI did / what I did to fix it") or per one-click thumbs-up
 * (route came out right, nothing to fix).
 *
 * Redesigned 2026-10-12 (G's call): this log is NOT read by lp_buildRoute() / the AI prompt.
 * Feeding past notes into every route request makes an already-long instruction set bigger and
 * riskier. Instead the tab is reviewed in batches; each recurring problem is fixed ONCE in code or
 * in the system prompt, and its rows get Status = Fixed (or Won't fix) plus a Review Note saying
 * what changed. Thumbs-up vs. Open notes over time is the "are we improving" scoreboard.
 *
 * Unlike the old RoutingRules tab (reverted 2026-09-28) this isn't a copy of anything ERP holds —
 * it's her own observations, which exist nowhere else. Created (or upgraded with any missing
 * columns) automatically, so no one needs Apps Script access to set it up. The header row is
 * found by name (not assumed to be row 1) and columns are found by header name, so note rows
 * above it and column order can both change in the sheet without breaking anything.
 */
var LP_FEEDBACK_SHEET = 'AI Feedback';
var LP_FEEDBACK_HEADERS = ['Date', 'Truck/Route', 'Thumbs Up', 'What AI Did', 'What I Did To Fix It', 'Status', 'Review Notes', 'Added By', 'Date Added'];
var LP_FEEDBACK_STATUSES = ['Open', 'Fixed', "Won't fix"];

// Two short "read me" lines kept above the header row (rows 1-2, header in row 3). The header row
// is FOUND, not assumed to be row 1: the first row in the top 10 that has both "Date" and
// "Truck/Route" in it. So the note rows can be added, removed or reworded in the sheet without
// breaking anything.
var LP_FEEDBACK_TOP_NOTES = [
  'AI Feedback: one row per route, either a thumbs-up (route came out right) or an audit note (what the AI got wrong and what was done to fix it). Rows come from the buttons on each truck card in the routing app.',
  'The route builder does not read this tab. Open notes are reviewed every week or two, fixed in the app, then set to Fixed or Won\'t fix with a Review Note. Do not rename the headers below: the app finds its columns by these names.'
];

/** 1-based row number of the header row, or 0 if the sheet has none yet. */
function lp_feedbackHeaderRow_(sh) {
  var lastRow = sh.getLastRow();
  if (lastRow < 1) return 0;
  var n = Math.min(10, lastRow);
  var top = sh.getRange(1, 1, n, Math.max(1, sh.getLastColumn())).getDisplayValues();
  for (var r = 0; r < n; r++) {
    var cells = top[r].map(function (h) { return String(h || '').trim(); });
    if (cells.indexOf('Date') >= 0 && cells.indexOf('Truck/Route') >= 0) return r + 1;
  }
  return 0;
}

/** Returns the AI Feedback sheet, creating it or adding any missing header columns as needed. */
function lp_feedbackSheet_() {
  var ss = lp_ss();
  var sh = ss.getSheetByName(LP_FEEDBACK_SHEET);
  if (!sh) sh = ss.insertSheet(LP_FEEDBACK_SHEET);
  var hr = lp_feedbackHeaderRow_(sh);
  if (!hr) {
    // New (or emptied) tab: two note rows, then the header row. Notes are plain text in column A,
    // no merged cells and no italics (G's standing preference for notes in his sheets); they just
    // overflow across the empty cells to the right.
    var width = LP_FEEDBACK_HEADERS.length;
    LP_FEEDBACK_TOP_NOTES.forEach(function (text, i) {
      sh.getRange(i + 1, 1).setValue(text).setWrap(false);
    });
    hr = LP_FEEDBACK_TOP_NOTES.length + 1;
    sh.getRange(hr, 1, 1, width).setValues([LP_FEEDBACK_HEADERS]).setFontWeight('bold');
    sh.setFrozenRows(hr);
  } else {
    var lastCol = Math.max(1, sh.getLastColumn());
    var have = sh.getRange(hr, 1, 1, lastCol).getDisplayValues()[0].map(function (h) { return String(h || '').trim(); });
    var missing = LP_FEEDBACK_HEADERS.filter(function (h) { return have.indexOf(h) < 0; });
    if (missing.length) sh.getRange(hr, lastCol + 1, 1, missing.length).setValues([missing]).setFontWeight('bold');
  }
  // Status dropdown (Open / Fixed / Won't fix) on the whole column below the header, so marking a
  // note reviewed is one click in the sheet. Only (re)applied when it's missing, since this runs on
  // every board load.
  var headers = sh.getRange(hr, 1, 1, sh.getLastColumn()).getDisplayValues()[0].map(function (h) { return String(h || '').trim(); });
  var iStatus = headers.indexOf('Status');
  if (iStatus >= 0 && sh.getMaxRows() > hr && !sh.getRange(hr + 1, iStatus + 1).getDataValidation()) {
    var rule = SpreadsheetApp.newDataValidation().requireValueInList(LP_FEEDBACK_STATUSES, true).setAllowInvalid(true).build();
    sh.getRange(hr + 1, iStatus + 1, sh.getMaxRows() - hr, 1).setDataValidation(rule);
  }
  return sh;
}

function lp_feedbackHeaderIndex_(sh) {
  var hr = lp_feedbackHeaderRow_(sh) || 1;
  var headers = sh.getRange(hr, 1, 1, sh.getLastColumn()).getDisplayValues()[0].map(function (h) { return String(h || '').trim(); });
  var idx = {};
  LP_FEEDBACK_HEADERS.forEach(function (h) { idx[h] = headers.indexOf(h); });
  idx._width = headers.length;
  idx._headerRow = hr;
  return idx;
}

function lp_readFeedback() {
  var ss = lp_ss();
  var sh = lp_feedbackSheet_();
  var idx = lp_feedbackHeaderIndex_(sh);
  var first = idx._headerRow + 1;
  if (sh.getLastRow() < first) return [];
  var range = sh.getRange(first, 1, sh.getLastRow() - idx._headerRow, idx._width);
  var raw = range.getValues();
  var shown = range.getDisplayValues();
  // A "Date" cell typed or auto-parsed by Sheets comes back as a Date object; normalize it to the
  // same yyyy-MM-dd the board uses so "already thumbed up today?" still matches after a reload.
  // Formatted in the spreadsheet's OWN time zone (the one Sheets used to turn the text into a
  // date), not the script's — otherwise a mismatched project time zone could shift it a day.
  var tz = ss.getSpreadsheetTimeZone();
  var out = [];
  for (var i = 0; i < raw.length; i++) {
    var cell = function (h) { return idx[h] >= 0 ? String(shown[i][idx[h]] || '').trim() : ''; };
    var d = idx['Date'] >= 0 ? raw[i][idx['Date']] : '';
    var isDate = Object.prototype.toString.call(d) === '[object Date]' && !isNaN(d.getTime());
    var date = isDate ? Utilities.formatDate(d, tz, 'yyyy-MM-dd') : String(d || '').trim();
    if (!date) continue; // blank scratch row — ignore
    out.push({
      date: date,
      truck: cell('Truck/Route'),
      issue: cell('What AI Did'),
      fix: cell('What I Did To Fix It'),
      thumbsUp: /^(true|yes|y|1|👍)$/i.test(cell('Thumbs Up')),
      status: cell('Status')
    });
  }
  return out;
}

/** Appends one row to the "AI Feedback" tab, server-stamping who/when so the UI never has to. */
function lp_addFeedback(entry) {
  entry = entry || {};
  var sh = lp_feedbackSheet_();
  var idx = lp_feedbackHeaderIndex_(sh);
  var who = lp_user_() || 'unknown';
  var when = new Date().toISOString();
  var thumbs = !!entry.thumbsUp;
  var values = {
    'Date': String(entry.date || '').trim(),
    'Truck/Route': String(entry.truck || '').trim(),
    'Thumbs Up': thumbs,
    'What AI Did': String(entry.issue || '').trim(),
    'What I Did To Fix It': String(entry.fix || '').trim(),
    'Status': thumbs ? '' : 'Open',
    'Review Notes': '',
    'Added By': who,
    'Date Added': when
  };
  var row = [];
  for (var c = 0; c < idx._width; c++) row.push('');
  LP_FEEDBACK_HEADERS.forEach(function (h) { if (idx[h] >= 0) row[idx[h]] = values[h]; });
  sh.appendRow(row);
  return { addedBy: who, addedAt: when };
}

/** Plan tab: date | lane | seq | orderId | savedBy | savedAt */
function lp_readPlan() {
  var ss = lp_ss();
  var sh = ss.getSheetByName(LP_PLAN_SHEET);
  // Fall back to the old tab name so a rename never orphans saved work.
  if (!sh || sh.getLastRow() < 2) sh = ss.getSheetByName('LP-Plan') || sh;
  if (!sh || sh.getLastRow() < 2) return { byDate: {}, notes: {}, dateOverrides: {}, savedBy: '', savedAt: '' };
  var v = sh.getDataRange().getDisplayValues();
  var byDate = {}, savedBy = '', savedAt = '';
  var notes = {};          // notes[date][lane] = "custom instruction"
  var dateOverrides = {};  // dateOverrides[orderId] = "the day it was manually moved to"
  for (var i = 1; i < v.length; i++) {
    var date = v[i][0], lane = v[i][1], id = v[i][3];
    if (!date || !lane) continue;
    if (String(id).indexOf('__note__') === 0) {
      // The instruction text is stored in the seq column (v[i][2]).
      notes[date] = notes[date] || {};
      notes[date][lane] = String(v[i][2] || '');
      continue;
    }
    // Orders dragged onto a different day than the (read-only) ERP export shows for them ride
    // along the same way, tagged by lane instead of by the orderId prefix since the "lane" for a
    // date-override row isn't a real lane. See lp_savePlan and buildOrders/allOrders on the client.
    if (lane === '__dateoverride__' && String(id).indexOf('__dateoverride__:') === 0) {
      dateOverrides[String(id).slice('__dateoverride__:'.length)] = date;
      savedBy = v[i][4] || savedBy;
      savedAt = v[i][5] || savedAt;
      continue;
    }
    if (!id) continue;
    byDate[date] = byDate[date] || {};
    byDate[date][lane] = byDate[date][lane] || [];
    byDate[date][lane].push(String(id));
    savedBy = v[i][4] || savedBy;
    savedAt = v[i][5] || savedAt;
  }
  return { byDate: byDate, notes: notes, dateOverrides: dateOverrides, savedBy: savedBy, savedAt: savedAt };
}

/** Whole-plan rewrite. Last write wins — see the note in the README. */
function lp_savePlan(byDate, notes, dateOverrides) {
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var ss = lp_ss();
    var sh = ss.getSheetByName(LP_PLAN_SHEET) || ss.insertSheet(LP_PLAN_SHEET);
    sh.clear();
    var who = lp_user_() || 'unknown';
    var when = new Date().toISOString();
    var rows = [['date', 'lane', 'seq', 'orderId', 'savedBy', 'savedAt']];
    Object.keys(byDate).forEach(function (date) {
      Object.keys(byDate[date]).forEach(function (lane) {
        byDate[date][lane].forEach(function (id, i) {
          rows.push([date, lane, i + 1, String(id), who, when]);
        });
      });
    });
    // Per-truck custom instructions ride along as __note__ rows (text in the seq column).
    notes = notes || {};
    Object.keys(notes).forEach(function (date) {
      Object.keys(notes[date]).forEach(function (lane) {
        var txt = String(notes[date][lane] || '').trim();
        if (txt) rows.push([date, lane, txt, '__note__:' + lane, who, when]);
      });
    });
    // Orders manually dragged to a different day than the ERP export shows for them — never
    // written back to the read-only ERP tab, just carried as their own sentinel row here, the same
    // trick as __note__ above. See lp_readPlan and buildOrders/allOrders on the client.
    dateOverrides = dateOverrides || {};
    Object.keys(dateOverrides).forEach(function (orderId) {
      var d = String(dateOverrides[orderId] || '').trim();
      if (d) rows.push([d, '__dateoverride__', '', '__dateoverride__:' + orderId, who, when]);
    });
    sh.getRange(1, 1, rows.length, 6).setValues(rows);
    return { savedBy: who, savedAt: when };
  } finally {
    lock.releaseLock();
  }
}

/** The API key never leaves the server. */
function lp_buildRoute(payload) {
  var key = lp_apiKey();
  if (!key) throw new Error('No Anthropic key found in Script Properties (looked for ANTHROPIC_API_KEY, ANTHROPIC_KEY, CLAUDE_API_KEY, API_KEY).');
  var res = UrlFetchApp.fetch('https://api.anthropic.com/v1/messages', {
    method: 'post',
    contentType: 'application/json',
    muteHttpExceptions: true,
    headers: { 'x-api-key': key, 'anthropic-version': '2023-06-01' },
    payload: JSON.stringify({
      model: LP_MODEL,
      max_tokens: 8192,
      system: lp_getPrompt().text,
      messages: [{ role: 'user', content: payload.user }]
    })
  });
  var body = JSON.parse(res.getContentText());
  if (body.error) throw new Error(body.error.message || 'Anthropic API error');
  var text = (body.content || [])
    .filter(function (c) { return c.type === 'text'; })
    .map(function (c) { return c.text; })
    .join('\n');
  // A response that got cut off mid-answer (hit the token cap before finishing) is worse than no
  // response — it can end mid-table or mid-reasoning with no usable table at all. Surface that
  // distinctly so the board can retry instead of showing a truncated wall of text as if it were final.
  if (body.stop_reason === 'max_tokens') {
    throw new Error('The AI\'s response got cut off before it finished (this route needed more room to think than usual). Try Rebuild Route again.');
  }
  return text;
}


// =====================================================================================================
// Real drive times (Google Maps). Added 2026-11-10.
// The board calls lp_driveTimes ONCE per route (after the order is final) with the starting address and
// the stops in order, and gets back the road time and distance of each leg. It never throws to the
// board: any problem comes back as {ok:false, error} and the board falls back to its distance estimate.
// COST: the default is the built-in Apps Script Maps service: no key, no billing account, free within the
// Apps Script daily quota (10,000 direction queries/day on Workspace, 1,000 on consumer accounts).
//   1. Built-in Maps service first.
//   2. Only if that is refused or over its daily quota AND a Maps key is in Script Properties
//      (GOOGLE_MAPS_API_KEY, MAPS_API_KEY or GOOGLE_API_KEY) does it use the paid Google Routes API.
//      That request is kept on Google's cheapest tier: no live traffic, no departure time, no waypoint
//      optimization, and at most 10 intermediate stops per request (11 stops).
// Results are cached for 6 hours per (start + stop list), so re-clicking Build Route costs nothing.
// =====================================================================================================
var LP_MAPS_KEY_NAMES = ['GOOGLE_MAPS_API_KEY', 'MAPS_API_KEY', 'GOOGLE_API_KEY'];

function lp_mapsKey_() {
  var p = PropertiesService.getScriptProperties();
  for (var i = 0; i < LP_MAPS_KEY_NAMES.length; i++) {
    var v = p.getProperty(LP_MAPS_KEY_NAMES[i]);
    if (v) return String(v).trim();
  }
  return '';
}

function lp_fatalErr_(msg) {
  var e = new Error(msg);
  e.fatal = true;
  return e;
}

/** One Routes API request: from -> each address in order (last one is the destination). */
function lp_routesApiLegs_(from, chunk, key) {
  var body = {
    origin: { address: from },
    destination: { address: chunk[chunk.length - 1] },
    travelMode: 'DRIVE',
    routingPreference: 'TRAFFIC_UNAWARE'
  };
  if (chunk.length > 1) {
    body.intermediates = chunk.slice(0, -1).map(function (a) { return { address: a }; });
  }
  var res = UrlFetchApp.fetch('https://routes.googleapis.com/directions/v2:computeRoutes', {
    method: 'post',
    contentType: 'application/json',
    muteHttpExceptions: true,
    headers: { 'X-Goog-Api-Key': key, 'X-Goog-FieldMask': 'routes.legs.duration,routes.legs.distanceMeters' },
    payload: JSON.stringify(body)
  });
  var code = res.getResponseCode();
  if (code === 401 || code === 403 || code === 429) {
    throw lp_fatalErr_('Routes API refused the key (HTTP ' + code + ')');
  }
  var json = JSON.parse(res.getContentText() || '{}');
  if (code !== 200 || !json.routes || !json.routes.length) {
    throw new Error('Routes API: ' + ((json.error && json.error.message) || ('HTTP ' + code)));
  }
  return json.routes[0].legs.map(function (l) {
    var secs = parseFloat(String(l.duration || '0').replace('s', ''));
    return { min: Math.round(secs / 6) / 10, meters: l.distanceMeters || 0 };
  });
}

/** Same thing through the built-in Maps service (no key). Up to 20 stops per request. */
function lp_mapsServiceLegs_(from, chunk) {
  var f = Maps.newDirectionFinder()
    .setOrigin(from)
    .setDestination(chunk[chunk.length - 1])
    .setMode(Maps.DirectionFinder.Mode.DRIVING);
  for (var k = 0; k < chunk.length - 1; k++) f.addWaypoint(chunk[k]);
  var r = f.getDirections();
  if (r.status === 'OVER_QUERY_LIMIT' || r.status === 'REQUEST_DENIED') {
    throw lp_fatalErr_('Maps service: ' + r.status);
  }
  if (r.status !== 'OK' || !r.routes || !r.routes.length) throw new Error('Maps service: ' + r.status);
  return r.routes[0].legs.map(function (l) {
    return { min: Math.round(l.duration.value / 6) / 10, meters: l.distance.value };
  });
}

/** Walks the whole chain in chunks. A bad address sinks its whole chunk, so a failed chunk is retried leg by leg. */
function lp_chainLegs_(origin, addrs, mode, key) {
  var fn = function (from, chunk) { return mode === 'routes' ? lp_routesApiLegs_(from, chunk, key) : lp_mapsServiceLegs_(from, chunk); };
  var size = mode === 'routes' ? 11 : 20;   // 11 = 10 intermediates + destination: the cheapest Routes tier
  var out = [], i = 0, from = origin;
  while (i < addrs.length) {
    var chunk = addrs.slice(i, i + size), legs = null;
    try {
      legs = fn(from, chunk);
    } catch (e) {
      if (e && e.fatal) throw e;
      legs = null;
    }
    if (legs && legs.length === chunk.length) {
      out = out.concat(legs);
    } else {
      var f = from;
      for (var j = 0; j < chunk.length; j++) {
        var one = null;
        try { var r = fn(f, [chunk[j]]); one = r && r[0] ? r[0] : null; } catch (e2) { if (e2 && e2.fatal) throw e2; one = null; }
        out.push(one);
        f = chunk[j];
      }
    }
    from = chunk[chunk.length - 1];
    i += size;
  }
  return out;
}

function lp_driveTimes(payload) {
  try {
    var origin = String((payload && payload.origin) || '').trim();
    var stops = ((payload && payload.stops) || []).filter(function (s) { return s && s.id && s.address; });
    if (!origin || !stops.length) return { ok: false, error: 'nothing to look up' };
    if (stops.length > 60) return { ok: false, error: 'too many stops for one lookup' };
    var addrs = stops.map(function (s) { return String(s.address); });

    var cache = CacheService.getScriptCache();
    var ck = 'dt1:' + Utilities.base64EncodeWebSafe(
      Utilities.computeDigest(Utilities.DigestAlgorithm.MD5, origin + '|' + addrs.join('|')));
    var legs = null, source = '', warning = '';
    var hit = null;
    try { hit = cache.get(ck); } catch (ce) { hit = null; }
    if (hit) {
      var c = JSON.parse(hit);
      legs = c.legs; source = c.source;
    } else {
      try {
        legs = lp_chainLegs_(origin, addrs, 'maps', ''); source = 'maps';
      } catch (e) {
        if (!(e && e.fatal)) throw e;
        var key = lp_mapsKey_();
        if (!key) throw e;
        warning = e.message + '; used the Google Routes API instead';
        legs = lp_chainLegs_(origin, addrs, 'routes', key); source = 'routes';
      }
      if (legs.some(function (l) { return l; })) {
        try { cache.put(ck, JSON.stringify({ legs: legs, source: source }), 21600); } catch (pe) { /* cache is optional */ }
      }
    }
    var out = {};
    stops.forEach(function (s, i) { if (legs[i]) out[s.id] = legs[i]; });
    if (!Object.keys(out).length) return { ok: false, error: 'Google could not find these addresses' };
    return { ok: true, source: source, warning: warning, legs: out };
  } catch (err) {
    return { ok: false, error: String((err && err.message) || err).slice(0, 160) };
  }
}

/** Run once from the Apps Script editor to store a Google Maps key (Routes API enabled). Optional. */
function lp_setMapsKeyPrompt() {
  var ui = SpreadsheetApp.getUi();
  var r = ui.prompt('Google Maps API key', 'OPTIONAL backup key (Routes API enabled), used only if the free built-in Maps service is refused or over its daily quota. Stored in Script Properties (GOOGLE_MAPS_API_KEY). Leave empty to remove it.', ui.ButtonSet.OK_CANCEL);
  if (r.getSelectedButton() !== ui.Button.OK) return;
  var k = String(r.getResponseText() || '').trim();
  if (k) PropertiesService.getScriptProperties().setProperty('GOOGLE_MAPS_API_KEY', k);
  else PropertiesService.getScriptProperties().deleteProperty('GOOGLE_MAPS_API_KEY');
}

function lp_setApiKeyPrompt() {
  var ui = SpreadsheetApp.getUi();
  var r = ui.prompt('Anthropic API key', 'Paste the key (sk-ant-...). Stored in Script Properties — users never see it.', ui.ButtonSet.OK_CANCEL);
  if (r.getSelectedButton() !== ui.Button.OK) return;
  var k = r.getResponseText().trim();
  if (!k) return;
  PropertiesService.getScriptProperties().setProperty('ANTHROPIC_API_KEY', k);
  ui.alert('Saved. Build Route now works for everyone using this sheet.');
}


/* ------------------------------------------------------------------ */
/*  Run this once from the editor. It tells you what's wrong before     */
/*  anyone else finds out.                                              */
/* ------------------------------------------------------------------ */

function lp_selfTest() {
  var out = [];
  function ok(label, v) { out.push((v ? 'PASS  ' : 'FAIL  ') + label); return v; }

  // 1. spreadsheet reachable?
  var ss = null;
  try { ss = lp_ss(); ok('spreadsheet: ' + ss.getName(), true); }
  catch (e) { ok('spreadsheet — ' + e.message, false); }

  // 2. key present?
  var k = lp_apiKey();
  ok('Anthropic key found' + (k ? ' (…' + k.slice(-4) + ')' : ' — set one, or check its property name'), !!k);

  // 3. name collisions with the rest of the project
  var mine = ['lp_addMenu','lp_openPlanner','lp_doGet','lp_refreshOrders','lp_getBoard','lp_savePlan','lp_buildRoute','lp_ss','lp_apiKey'];
  var dupes = [];
  mine.forEach(function (n) { if (typeof this[n] !== 'function') dupes.push(n); }, this);
  ok('all lp_ functions defined' + (dupes.length ? ' — missing: ' + dupes.join(', ') : ''), !dupes.length);
  ok('doGet is wired up' + (typeof doGet === 'function' ? '' : ' — add: function doGet(e){ return lp_doGet(e); }'), typeof doGet === 'function');
  ok('onOpen calls lp_addMenu (check by hand)', true);

  // 4. can we actually reach the ERP?
  try {
    var res = UrlFetchApp.fetch(LP_CSV_URL, { muteHttpExceptions: true });
    var code = res.getResponseCode();
    var body = res.getContentText().slice(0, 120);
    var isCsv = body.toLowerCase().indexOf('<html') === -1;
    ok('ERP fetch HTTP ' + code + (isCsv ? ' and looks like CSV' : ' but returned HTML (needs LP_ERP_TOKEN)'), code === 200 && isCsv);
    out.push('      first bytes: ' + body.replace(/\n/g, ' | ').slice(0, 90));
  } catch (e) { ok('ERP fetch — ' + e.message, false); }

  // 5. the orders tab, in detail — this is where it usually goes wrong
  if (ss) {
    var sh = ss.getSheetByName(LP_ORDERS_SHEET);
    if (ok('"' + LP_ORDERS_SHEET + '" tab exists', !!sh)) {
      var v = sh.getDataRange().getDisplayValues();
      var hdr = v[LP_HEADER_ROW - 1] || [];
      ok('row ' + LP_HEADER_ROW + ' col A is "ship date" (found: "' + String(hdr[0] || '') + '")',
         String(hdr[0] || '').trim().toLowerCase() === 'ship date');
      out.push('      columns: ' + hdr.filter(String).length + ' | data rows: ' + Math.max(0, v.length - LP_HEADER_ROW));
      var need = ['ship date','delivery region','truck code','customer name','driver name',
                  'delivery address, including city','ship to state','total racks (per order)',
                  'order unit count','rack capacity','ship week','delivery fee',
                  'order value $ (not including delivery fee)','delivery note','order note','order #',
                  'total pallets (per order)','racks (per order)','delivery time',
                  'start time','customer code','pallets (per order)'];
      var have = hdr.map(function (x) { return String(x).trim().toLowerCase(); });
      var missing = need.filter(function (n) { return have.indexOf(n) === -1; });
      ok('all columns the planner needs are present' + (missing.length ? ' — MISSING: ' + missing.join(' | ') : ''), !missing.length);
      var extra = have.filter(function (x) { return x && need.indexOf(x) === -1; });
      if (extra.length) out.push('      extra columns (ignored): ' + extra.join(' | '));
      if (v.length > LP_HEADER_ROW) out.push('      first data row: ' + (v[LP_HEADER_ROW] || []).slice(0, 6).join(' | '));
    }
    out.push('      "' + LP_PLAN_SHEET + '" tab: ' + (ss.getSheetByName(LP_PLAN_SHEET) ? 'exists' : 'created on first save'));
    out.push('      refresh target: ' + (LP_REFRESH_TARGET || 'OFF — the planner only reads, never writes to ' + LP_ORDERS_SHEET));
  }

  // 6. web app url
  try {
    HtmlService.createHtmlOutputFromFile('OutgoingShipmentsUI');
    ok('HTML file "OutgoingShipmentsUI" found', true);
  } catch (e) {
    ok('HTML file "OutgoingShipmentsUI" MISSING — check the file name in the editor (no .html)', false);
  }
  var url = lp_webAppUrl();
  ok('web app URL resolves (needed for the "How this works" button)' + (url ? ': ' + url : ' — run lp_setPlannerUrl()'), !!url);

  var msg = out.join('\n');
  Logger.log(msg);
  try { SpreadsheetApp.getUi().alert('Outgoing Shipments — self-test', msg, SpreadsheetApp.getUi().ButtonSet.OK); } catch (e) {}
  return msg;
}


/* ------------------------------------------------------------------ */
/*  Standalone project setup                                           */
/*  Only needed if this script is NOT bound to the sheet (i.e. you made */
/*  a fresh project at script.google.com instead of Extensions > Apps   */
/*  Script). Run once, from the editor.                                 */
/* ------------------------------------------------------------------ */

/**
 * @param {string} sheetId  The long id from the sheet URL:
 *   docs.google.com/spreadsheets/d/<THIS BIT>/edit
 */
function lp_setupStandalone(sheetId) {
  sheetId = sheetId || LP_SHEET_ID_DEFAULT;
  if (!sheetId) throw new Error('Pass the spreadsheet id: lp_setupStandalone("1AbC...")');
  var ss = SpreadsheetApp.openById(sheetId);          // throws early if the id is wrong
  var p = PropertiesService.getScriptProperties();
  p.setProperty('LP_SHEET_ID', sheetId);

  // A standalone script gets no simple onOpen, so install one against this sheet.
  ScriptApp.getProjectTriggers().forEach(function (t) {
    if (t.getHandlerFunction() === 'lp_onSheetOpen' || t.getHandlerFunction() === 'lp_refreshOrders') ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger('lp_onSheetOpen').forSpreadsheet(ss).onOpen().create();
  if (LP_REFRESH_TARGET) ScriptApp.newTrigger('lp_refreshOrders').timeBased().everyHours(1).create();

  var msg = 'Bound to "' + ss.getName() + '".\nMenu trigger installed. Refresh: ' +
            (LP_REFRESH_TARGET ? 'hourly into "' + LP_REFRESH_TARGET + '".' : 'OFF (read-only, as intended).') + '\n' +
            'Now: set the API key (Script Properties > ANTHROPIC_API_KEY), deploy as a Web app, reload the sheet.';
  Logger.log(msg);
  return msg;
}

/** Handler for the installable open trigger above. */
function lp_onSheetOpen() {
  lp_addMenu();
}


/** The 2026-07-18 build installed an hourly refresh trigger it shouldn't have.
 *  Run this once to remove it (or delete it by hand under the clock icon). */
function lp_removeRefreshTrigger() {
  var n = 0;
  ScriptApp.getProjectTriggers().forEach(function (t) {
    if (t.getHandlerFunction() === 'lp_refreshOrders') { ScriptApp.deleteTrigger(t); n++; }
  });
  var msg = n ? 'Removed ' + n + ' refresh trigger(s). No more hourly failure emails.' : 'No refresh triggers found — nothing to do.';
  Logger.log(msg);
  try { SpreadsheetApp.getUi().alert(msg); } catch (e) {}
  return msg;
}


/* ------------------------------------------------------------------ */
/*  Diagnostic: how do orders actually map to columns?                  */
/*  Run this and send me the log. It answers two things I have been     */
/*  guessing at: what "delivery type" contains, and whether truck code  */
/*  "-" means "pick-up" or just "not assigned yet".                     */
/* ------------------------------------------------------------------ */

function lp_peek() {
  var sh = lp_ss().getSheetByName(LP_ORDERS_SHEET);
  var v = sh.getDataRange().getDisplayValues();
  var hdr = v[LP_HEADER_ROW - 1].map(function (x) { return String(x).trim().toLowerCase(); });
  var col = function (name) { return hdr.indexOf(name); };
  var iType = col('delivery type'), iTruck = col('truck code'), iDate = col('ship date'),
      iRegion = col('delivery region'), iCust = col('customer name'), iAddr = col('delivery address, including city');

  var rows = v.slice(LP_HEADER_ROW).filter(function (r) { return r.join('').trim(); });
  var out = ['rows: ' + rows.length];

  function tally(label, fn) {
    var c = {};
    rows.forEach(function (r) { var k = fn(r) || '(blank)'; c[k] = (c[k] || 0) + 1; });
    out.push('\n' + label);
    Object.keys(c).sort(function (a, b) { return c[b] - c[a]; }).slice(0, 12)
      .forEach(function (k) { out.push('   ' + String(k).slice(0, 40) + '  ×' + c[k]); });
  }

  tally('delivery type:', function (r) { return iType >= 0 ? r[iType] : 'COLUMN NOT FOUND'; });
  tally('truck code:', function (r) { return r[iTruck]; });

  // The question that matters: does "-" mean pick-up, or unassigned?
  out.push('\ndelivery type  x  truck code:');
  var x = {};
  rows.forEach(function (r) {
    var k = (iType >= 0 ? (r[iType] || '(blank)') : '?') + '   |   ' + (r[iTruck] === '-' || !r[iTruck] ? 'no truck' : 'has truck');
    x[k] = (x[k] || 0) + 1;
  });
  Object.keys(x).sort(function (a, b) { return x[b] - x[a]; }).forEach(function (k) { out.push('   ' + k + '  ×' + x[k]); });

  // Sample the rows my code currently dumps into "Pick Ups"
  out.push('\nrows with a ship date but NO truck (I currently call these Pick Ups):');
  rows.filter(function (r) {
    return r[iDate] && r[iDate].toLowerCase().indexOf('unalloc') === -1 && (!r[iTruck] || r[iTruck] === '-');
  }).slice(0, 12).forEach(function (r) {
    out.push('   ' + r[iDate] + ' | ' + (iType >= 0 ? String(r[iType]).slice(0, 14) : '?') + ' | ' + String(r[iRegion]).slice(0, 6) +
             ' | ' + String(r[iCust]).slice(0, 26) + ' | ' + String(r[iAddr]).slice(0, 34));
  });

  // Do Walk-ins carry a ship date, or are they the Unallocated backlog?
  out.push('\ndelivery type  x  ship date:');
  var y = {};
  rows.forEach(function (r) {
    var d = String(r[iDate] || '').trim();
    var bucket = !d ? 'blank date' : (d.toLowerCase().indexOf('unalloc') !== -1 ? 'ship date = Unallocated' : 'has a real date');
    var k = (iType >= 0 ? (r[iType] || '(blank)') : '?') + '   |   ' + bucket;
    y[k] = (y[k] || 0) + 1;
  });
  Object.keys(y).sort(function (a, b) { return y[b] - y[a]; }).forEach(function (k) { out.push('   ' + k + '  x' + y[k]); });

  out.push('\nsample Walk-in rows:');
  rows.filter(function (r) { return iType >= 0 && /walk/i.test(r[iType]); }).slice(0, 5).forEach(function (r) {
    out.push('   ' + String(r[iDate]).slice(0, 12) + ' | ' + String(r[iRegion]).slice(0, 6) + ' | ' +
             String(r[iCust]).slice(0, 26) + ' | ' + String(r[iAddr]).slice(0, 34));
  });

  var msg = out.join('\n');
  Logger.log(msg);
  return msg;
}


/* ==================================================================
 *  KEEP THE HELP PAGE IN STEP WITH THE APP.
 *
 *  lp_helpHtml() below is hand-written and does NOT update itself when
 *  the UI changes. Whenever you add, rename, or remove a button or a
 *  user-visible behaviour, update this function in the same commit.
 *
 *  Run lp_helpAudit() after any UI change: it lists every button label
 *  the guide documents and flags anything that looks out of date. It is
 *  a reminder, not a guarantee — read the page after real changes.
 * ================================================================== */

/**
 * Lightweight drift check. Reads the button names the help page documents
 * and prints them so you can eyeball them against the live board. Also
 * warns if a known-current feature name is missing from the guide.
 */
function lp_helpAudit() {
  var html = lp_helpHtml();
  var documented = (html.match(/<b>([^<]+)<\/b>/g) || [])
    .map(function (m) { return m.replace(/<\/?b>/g, ''); });

  // Features that currently exist in the app. If one is missing from
  // the guide, the guide has drifted and needs updating.
  var mustMention = [
    'Build Route (AI order)',
    'Add times (keep my order)',
    'Add instruction',
    'Optimise All Trucks',
    'Open in Maps',
    'Compare',
    'Routing rules',
    'Reset',
    'Day 1'   // the overnight badges
  ];
  var text = html.replace(/<[^>]+>/g, ' ');
  var missing = mustMention.filter(function (f) { return text.indexOf(f) < 0; });

  Logger.log('Help page documents these items:\n  - ' + documented.join('\n  - '));
  if (missing.length) {
    Logger.log('\n*** HELP PAGE MAY BE OUT OF DATE — not mentioned: ***\n  - ' + missing.join('\n  - '));
  } else {
    Logger.log('\nAll current features are mentioned. Still read the page to confirm wording.');
  }
  return { documented: documented, missing: missing };
}

/* ------------------------------------------------------------------ */
/*  The guide, served at <web app URL>?page=help                        */
/* ------------------------------------------------------------------ */


/** Inline SVG for the button reference on the help page. */
function lp_icon(name) {
  var p = {
    refresh: '<path d="M3 12a9 9 0 0 1 9-9 9.75 9.75 0 0 1 6.74 2.74L21 8" /> <path d="M21 3v5h-5" /> <path d="M21 12a9 9 0 0 1-9 9 9.75 9.75 0 0 1-6.74-2.74L3 16" /> <path d="M8 16H3v5" />',
    undo: '<path d="M9 14 4 9l5-5" /> <path d="M4 9h10.5a5.5 5.5 0 0 1 5.5 5.5a5.5 5.5 0 0 1-5.5 5.5H11" />',
    link: '<path d="M15 3h6v6" /> <path d="M10 14 21 3" /> <path d="M18 13v6a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2V8a2 2 0 0 1 2-2h6" />',
    settings: '<path d="M9.671 4.136a2.34 2.34 0 0 1 4.659 0 2.34 2.34 0 0 0 3.319 1.915 2.34 2.34 0 0 1 2.33 4.033 2.34 2.34 0 0 0 0 3.831 2.34 2.34 0 0 1-2.33 4.033 2.34 2.34 0 0 0-3.319 1.915 2.34 2.34 0 0 1-4.659 0 2.34 2.34 0 0 0-3.32-1.915 2.34 2.34 0 0 1-2.33-4.033 2.34 2.34 0 0 0 0-3.831A2.34 2.34 0 0 1 6.35 6.051a2.34 2.34 0 0 0 3.319-1.915" /> <circle cx="12" cy="12" r="3" />',
    help: '<circle cx="12" cy="12" r="10" /> <path d="M9.09 9a3 3 0 0 1 5.83 1c0 2-3 3-3 3" /> <path d="M12 17h.01" />',
    compare: '<circle cx="18" cy="18" r="3" /> <circle cx="6" cy="6" r="3" /> <path d="M13 6h3a2 2 0 0 1 2 2v7" /> <path d="M11 18H8a2 2 0 0 1-2-2V9" />',
    printer: '<path d="M6 18H4a2 2 0 0 1-2-2v-5a2 2 0 0 1 2-2h16a2 2 0 0 1 2 2v5a2 2 0 0 1-2 2h-2" /> <path d="M6 9V3a1 1 0 0 1 1-1h10a1 1 0 0 1 1 1v6" /> <rect x="6" y="14" width="12" height="8" rx="1" />',
    route: '<circle cx="6" cy="19" r="3" /> <path d="M9 19h8.5a3.5 3.5 0 0 0 0-7h-11a3.5 3.5 0 0 1 0-7H15" /> <circle cx="18" cy="5" r="3" />',
    clock: '<circle cx="12" cy="12" r="10" /> <path d="M12 6v6l4 2" />',
    note: '<path d="M22 17a2 2 0 0 1-2 2H6.828a2 2 0 0 0-1.414.586l-2.202 2.202A.71.71 0 0 1 2 21.286V5a2 2 0 0 1 2-2h16a2 2 0 0 1 2 2z" /> <path d="M12 8v6" /> <path d="M9 11h6" />',
    left: '<path d="m15 18-6-6 6-6" />',
    right: '<path d="m9 18 6-6-6-6" />',
    pin: '<path d="M20 10c0 4.993-5.539 10.193-7.399 11.799a1 1 0 0 1-1.202 0C9.539 20.193 4 14.993 4 10a8 8 0 0 1 16 0" /> <circle cx="12" cy="10" r="3" />',
  }[name] || '';
  return '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" ' +
         'stroke-linecap="round" stroke-linejoin="round" width="18" height="18">' + p + '</svg>';
}

function lp_helpHtml() {
  var sheet = ["https:/", "/docs.google.com/spreadsheets/d/"].join("") + LP_SHEET_ID_DEFAULT + "/edit";
  var orders = sheet + "?gid=1326579076#gid=1326579076";
  var plan = sheet + "?gid=1273901197#gid=1273901197";
  var board = lp_webAppUrl();

  return '<!DOCTYPE html><html><head><base target="_top"><meta charset="utf-8">'
  + '<style>'
  + 'body{font:16px/1.6 -apple-system,"Helvetica Neue",Arial,sans-serif;color:#333;margin:0;padding:36px 20px 70px;background:#fff}'
  + '.w{max-width:600px;margin:0 auto}'
  + 'h1{font-size:24px;font-weight:600;margin:0 0 6px}'
  + '.sub{color:#777;margin:0 0 30px}'
  + '.step{display:flex;gap:14px;margin:0 0 20px;align-items:flex-start}'
  + '.n{flex:none;width:28px;height:28px;border-radius:14px;background:#1F5C8B;color:#fff;'
  +   'font-size:15px;font-weight:600;display:flex;align-items:center;justify-content:center}'
  + '.step b{display:block;font-weight:600}'
  + '.step span{display:block;color:#666;font-size:15px}'
  + 'h2{font-size:15px;font-weight:600;margin:32px 0 10px;color:#555;'
  +   'text-transform:uppercase;letter-spacing:.04em}'
  + 'ul{margin:0;padding:0;list-style:none}'
  + 'li{padding:9px 0;border-bottom:1px solid #EEE;font-size:15px}'
  + '.foot{color:#777;font-size:14px;margin-top:14px}'
  + '.btns{margin:0}'
  + '.b{display:flex;gap:14px;align-items:flex-start;padding:11px 0;border-bottom:1px solid #EEE}'
  + '.b .i{flex:none;width:34px;height:34px;border:1px solid #DDD;border-radius:6px;color:#444;'
  +   'display:flex;align-items:center;justify-content:center;background:#fff}'
  + '.b .i.p{background:#1F5C8B;border-color:#1F5C8B;color:#fff}'
  + '.b .i.t{width:auto;padding:0 10px;font-size:12px;font-weight:600;white-space:nowrap}'
  + '.b .d{font-size:15px;padding-top:5px}'
  + '.b .d b{display:block;font-weight:600}'
  + '.b .d span{color:#666;font-size:14px}'
  + '.links{margin-top:34px;display:flex;gap:8px;flex-wrap:wrap}'
  + '.links a{flex:1;min-width:150px;text-align:center;background:#fff;border:1px solid #CFCFCF;'
  +   'border-radius:6px;padding:10px;text-decoration:none;color:#17496E;font-size:14px}'
  + '.links a.p{background:#1F5C8B;color:#fff;border-color:#1F5C8B}'
  + '</style></head><body><div class="w">'

  + '<h1>Outgoing Shipments / Routing</h1>'
  + '<p class="sub">Decide which orders go on which truck, and in what order to drive them.</p>'

  + '<div class="step"><div class="n">1</div><div>'
  +   '<b>Choose the day</b></div></div>'

  + '<div class="step"><div class="n">2</div><div>'
  +   '<b>Drag orders onto a truck</b>'
  +   '<span>From the Unallocated column on the left.</span>'
  +   '<span>You can also move orders within a truck column, or between trucks.</span>'
  +   '</div></div>'

  + '<div class="step"><div class="n">3</div><div>'
  +   '<b>Get arrival times</b>'
  +   '<span><b>Build Route (AI order)</b> — lets AI pick the most efficient order and adds times.</span>'
  +   '<span><b>Add times only</b> — keeps your exact order and just adds times.</span></div></div>'

  + '<div class="step"><div class="n">4</div><div>'
  +   '<b>Press Open in Maps</b>'
  +   '<span>To see and check the route in Google Maps.</span></div></div>'

  + '<h2>The buttons</h2><div class="btns">'

  + '<div class="b"><div class="i p">' + lp_icon('route') + '</div><div class="d">'
  +   '<b>Build Route (AI order)</b><span>Lets AI sort that truck&#39;s stops into the best driving order and adds arrival times. Changes the card order.</span></div></div>'

  + '<div class="b"><div class="i p">' + lp_icon('clock') + '</div><div class="d">'
  +   '<b>Add times only</b><span>Keeps the stops in the exact order you set and only works out the arrival times.</span></div></div>'

  + '<div class="b"><div class="i">' + lp_icon('note') + '</div><div class="d">'
  +   '<b>Add instruction</b><span>A one-off note for that truck and day (e.g. start from the furthest stop). The AI follows it before the standard rules. The app itself applies a start city (Start from Spokane), a departure time (Leave at 5am) and stop times (Ravenna at 7am, First stop at 9am, Airport before 9am). To allow a stop outside its delivery window write it, for example: Wilco is ok to arrive early.</span></div></div>'

  + '<div class="b"><div class="i">' + lp_icon('link') + '</div><div class="d">'
  +   '<b>Open in Maps</b><span>Opens the route in Google Maps. Long routes split into Maps 1 and Maps 2.</span></div></div>'

  + '<div class="b"><div class="i t">Optimise All Trucks</div><div class="d">'
  +   '<b>Optimise All Trucks</b><span>Spreads the whole day across the trucks to cut driving miles. Changes which truck orders sit on.</span></div></div>'

  + '<div class="b"><div class="i">' + lp_icon('compare') + '</div><div class="d">'
  +   '<b>Compare</b><span>Shows what the ERP had on this truck versus what you have now.</span></div></div>'

  + '<div class="b"><div class="i">' + lp_icon('printer') + '</div><div class="d">'
  +   '<b>Route sheet</b><span>Reopens the printable route after Build Route has run.</span></div></div>'

  + '<div class="b"><div class="i">' + lp_icon('undo') + '</div><div class="d">'
  +   '<b>Reset</b><span>Clears every truck assignment on every day, for everyone. Asks first.</span></div></div>'

  + '<div class="b"><div class="i">' + lp_icon('settings') + '</div><div class="d">'
  +   '<b>Routing rules</b><span>The instructions Build Route follows. Editable, and a change applies to everyone.</span></div></div>'

  + '<div class="b"><div class="i t">Give feedback</div><div class="d">'
  +   '<b>Give feedback</b><span>Tap the thing you mean. The app takes the screenshot, you choose Problem, Idea or Confusing and write a line. Your name is sent with it.</span></div></div>'

  + '</div>'

  + '<h2>Overnight trucks</h2>'
  + '<p style="font-size:15px;margin:0 0 10px">Some trucks run more than one day. Their orders show a '
  +   '<b>Day 1</b> or <b>Day 2</b> tag. Day 1 starts from Cascade; each later day starts from where the '
  +   'driver stopped the night before. Build Route keeps the days in order.</p>'

  + '<h2>Worth knowing</h2><ul>'
  + '<li>It saves by itself. There is no save button.</li>'
  + '<li>Orders are based on current ERP data.</li>'
  + '</ul>'
  + '<p class="foot">* Only delivery orders are shown. Pick-ups, walk-ins and FedEx orders are left out, unless they are already on a truck.</p>'

  + '<div class="links">'
  +   (board ? '<a class="p" href="' + board + '">Open the board</a>' : '')
  +   '<a href="' + orders + '">Orders (ERP tab)</a>'
  +   '<a href="' + plan + '">Saved routes tab</a>'
  + '</div>'

  + '</div></body></html>';
}

// ===== Feedback: monthly popup (2026-12-05) and "tap the thing" (2026-12-31) =====
// Answers go to the ONE central FEEDBACK tab in the Tech Projects workbook (column B = app name).
// If that workbook cannot be opened, the answer is kept in this app's own workbook (tab FEEDBACK)
// so nothing is lost. Every answer is also mailed. Feedback is NOT anonymous: the signed-in sender
// (from the session, never from the browser) is stored in column S and named in the mail.
var LP_FB_APP = 'AI Routing';
var LP_FB_VERSION = '2026-12-31';
var LP_FB_KINDS = ['Problem', 'Idea', 'Confusing'];
var LP_FB_CENTRAL_ID = '1yAnIV-9kSs0bNdCszVfXqQInZZMVT9tjtexDld_p3Ek';
var LP_FB_TAB = 'FEEDBACK';
var LP_FB_MAIL = 'cttechsupportdev@gmail.com';
var LP_FB_MAX_TEXT = 500;
var LP_FB_MAX_PHOTOS = 3;
var LP_FB_MAX_PHOTO_CHARS = 1100000;
var LP_FB_MAX_PER_MONTH = 300;
var LP_FB_FOLDER_NAME = 'App feedback photos';
var LP_FB_HEADERS = ['Date', 'App', 'Version', 'Language', 'Round', 'Segment', 'Q1 ID', 'Q1 score', 'Q1 note',
  'Q2 ID', 'Q2 score', 'Q2 note', 'Q3 text', 'Theme', 'Status', 'Reply shown in app', 'Linked change', 'Photos', 'Sent by'];

function lp_fbClean_(s) {
  s = String(s == null ? '' : s).replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F\u007F]/g, '').trim();
  if (s.length > LP_FB_MAX_TEXT) s = s.substring(0, LP_FB_MAX_TEXT);
  if (/^[=+\-@]/.test(s)) s = "'" + s;
  return s;
}

function lp_fbScore_(v) {
  var n = Number(v);
  if (!isFinite(n) || n < 1 || n > 5 || Math.floor(n) !== n) return '';
  return n;
}

function lp_fbFolder_() {
  var props = PropertiesService.getScriptProperties();
  var id = props.getProperty('FB_PHOTO_FOLDER');
  if (id) { try { return DriveApp.getFolderById(id); } catch (e) { /* recreate */ } }
  var folder = DriveApp.createFolder(LP_FB_FOLDER_NAME);
  folder.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  props.setProperty('FB_PHOTO_FOLDER', folder.getId());
  return folder;
}

/** Saves up to 3 JPEG photos (base64, no prefix) and returns their view links. */
function lp_fbPhotos_(photos, day, rowId) {
  var links = [];
  if (!photos || !photos.length) return links;
  var folder = lp_fbFolder_();
  for (var i = 0; i < photos.length && links.length < LP_FB_MAX_PHOTOS; i++) {
    var b64 = String(photos[i] || '');
    if (!b64 || b64.length > LP_FB_MAX_PHOTO_CHARS) continue;
    var bytes;
    try { bytes = Utilities.base64Decode(b64); } catch (e) { continue; }
    if (bytes.length < 4 || (bytes[0] & 255) !== 0xFF || (bytes[1] & 255) !== 0xD8) continue;
    var name = 'AI-Routing_' + day + '_' + rowId + '_' + (links.length + 1) + '.jpg';
    var file = folder.createFile(Utilities.newBlob(bytes, 'image/jpeg', name));
    links.push(file.getUrl());
  }
  return links;
}

function lp_fbOpenTab_(ss) {
  var sh = ss.getSheetByName(LP_FB_TAB);
  if (sh) return sh;
  sh = ss.insertSheet(LP_FB_TAB);
  sh.getRange(1, 1).setValue('FEEDBACK: feedback from the AI Routing app. Written by the app only, do not edit the answer columns by hand.').setFontWeight('bold');
  sh.getRange(2, 1).setValue('Column S shows who sent it. Photos and screenshots are saved in a Drive folder and linked in column R.');
  sh.getRange(3, 1).setValue('You fill Theme, Status, Reply shown in app and Linked change. Scores: 1 = Strongly disagree, 5 = Strongly agree. Every answer is also emailed to ' + LP_FB_MAIL + '.');
  sh.getRange(5, 1, 1, LP_FB_HEADERS.length).setValues([LP_FB_HEADERS]).setFontWeight('bold').setFontColor('#000000').setBackground('#FFFFFF');
  sh.setFrozenRows(5);
  return sh;
}

/** "Name (email)" of the signed-in person; the name comes from APP ACCESS. */
function lp_fbSender_() {
  var email = lp_user_();
  if (!email) return '';
  var list = null;
  try { list = lp_apiAccessList_(); } catch (e) { /* the email alone is enough */ }
  var name = list && list[email] && list[email].name;
  return name ? name + ' (' + email + ')' : email;
}

/**
 * Called by the page.
 * Tap feedback:  { kind: Problem | Idea | Confusing, text, where, photos: [base64 JPEG] }
 * Monthly popup: { q1, q2, text, photos }
 * Returns { ok: true, mailed: true | false } or throws an Error with a plain message.
 */
function lp_submitFeedback(payload) {
  payload = payload || {};
  var kind = LP_FB_KINDS.indexOf(payload.kind) >= 0 ? payload.kind : '';
  var q1 = kind ? '' : lp_fbScore_(payload.q1), q2 = kind ? '' : lp_fbScore_(payload.q2);
  var said = lp_fbClean_(payload.text);
  var where = lp_fbClean_(payload.where).substring(0, 200);
  var photos = (payload.photos && payload.photos.length) ? payload.photos : [];
  if (kind && said.length < 3) throw new Error('Please write a few words.');
  if (!q1 && !q2 && !said && !photos.length) throw new Error('Nothing to send.');
  var text = kind ? '[' + kind + '] ' + said + (where ? '\nWhere: ' + where : '') : said;
  var sender = lp_fbSender_();

  var tz = 'America/Los_Angeles';
  var now = new Date();
  var day = Utilities.formatDate(now, tz, 'yyyy-MM-dd');
  var month = Utilities.formatDate(now, tz, 'yyyy-MM');

  // One at a time, so a double tap cannot write two rows.
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  var links = [], written = false;
  try {
    // An identical repeat within 2 minutes is ignored. Remembered only AFTER saving, so a retry is never lost.
    var cache = CacheService.getScriptCache();
    var key = 'fb_' + Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.MD5,
      [sender, q1, q2, text, photos.length].join('|'), Utilities.Charset.UTF_8));
    if (cache.get(key)) return { ok: true, duplicate: true, mailed: true };

    var props = PropertiesService.getScriptProperties();
    var capKey = 'FB_COUNT_' + month;
    var count = Number(props.getProperty(capKey) || 0);
    if (count >= LP_FB_MAX_PER_MONTH) throw new Error('Too many answers this month.');

    var rowId = Utilities.getUuid().substring(0, 6);
    try { links = lp_fbPhotos_(photos, day, rowId); } catch (e) { console.error('Feedback photos failed: ' + e); }
    if (links.length < Math.min(photos.length, LP_FB_MAX_PHOTOS)) text += '\n(A picture could not be saved)';

    var row = [day, LP_FB_APP, LP_FB_VERSION, 'en', month, '', 'ease', q1, '', 'helps', q2, '', text, '', 'New', '', '', links.join('\n'), sender];
    try {
      var central = lp_fbOpenTab_(SpreadsheetApp.openById(LP_FB_CENTRAL_ID));
      central.getRange(central.getLastRow() + 1, 1, 1, row.length).setValues([row]);
      written = true;
    } catch (e) {
      console.error('Central FEEDBACK failed, using own workbook: ' + e);
    }
    if (!written) {
      var own = lp_fbOpenTab_(lp_ss());
      own.getRange(own.getLastRow() + 1, 1, 1, row.length).setValues([row]);
    }
    SpreadsheetApp.flush();
    props.setProperty(capKey, String(count + 1));
    cache.put(key, '1', 120);
  } finally {
    lock.releaseLock();
  }

  // The answer is saved. If the mail fails, the page says so (it used to be hidden in the log).
  var mailed = false;
  try {
    var low = (q1 && q1 <= 2) || (q2 && q2 <= 2);
    var title = kind ? '[' + kind + '] ' + said.replace(/\s+/g, ' ').substring(0, 60) : 'easy ' + (q1 || '-') + ', helps ' + (q2 || '-');
    var subject = (low ? 'LOW SCORE - ' : '') + '[' + LP_FB_APP + '] Feedback: ' + title + (links.length ? ' + ' + links.length + ' photo(s)' : '');
    var body = 'Sent by: ' + (sender || 'unknown') + '\n'
      + 'Date (Pacific): ' + day + '\n'
      + 'Version: ' + LP_FB_VERSION + '\n\n'
      + (kind ? '' : 'The app is easy to use: ' + (q1 || '-') + ' of 5\nThe app helps me do my work: ' + (q2 || '-') + ' of 5\n')
      + (text || '(no text)') + '\n\n'
      + (links.length ? 'Photos:\n' + links.join('\n') + '\n\n' : '')
      + 'Saved in: ' + (written ? 'Tech Projects > FEEDBACK\nhttps://docs.google.com/spreadsheets/d/' + LP_FB_CENTRAL_ID + '/edit' : 'Routing workbook > FEEDBACK (the central tab could not be opened)');
    MailApp.sendEmail(LP_FB_MAIL, subject, body);
    mailed = true;
  } catch (e) {
    console.error('Feedback mail failed: ' + e);
  }
  return { ok: true, mailed: mailed };
}

/** Run in the editor: checks that feedback can be saved and mailed. Writes no row and sends no mail. */
function lp_feedbackCheck() {
  var t = SpreadsheetApp.openById(LP_FB_CENTRAL_ID).getSheetByName(LP_FB_TAB);
  Logger.log('FEEDBACK tab: ' + (t ? 'ok, last row ' + t.getLastRow() : 'MISSING'));
  Logger.log('Photo folder: ' + lp_fbFolder_().getName());
  Logger.log('Mails left today: ' + MailApp.getRemainingDailyQuota());
}


/** Delivery Regions tab: header row (Name, Group, State, Delivery Fee, Minimum Order Value), found by its text. */
function lp_readRegions_(ss) {
  try {
    var sh = ss.getSheetByName('Delivery Regions');
    if (!sh) return [];
    var v = sh.getDataRange().getValues();
    var h = -1;
    for (var i = 0; i < Math.min(v.length, 20); i++) {
      if (String(v[i][0] || '').trim().toLowerCase() === 'name') { h = i; break; }
    }
    if (h < 0) return [];
    var head = v[h].map(function (x) { return String(x).trim().toLowerCase(); });
    var cName = head.indexOf('name'), cGroup = head.indexOf('group'), cFee = head.indexOf('delivery fee'), cMin = head.indexOf('minimum order value');
    var num = function (x) { var n = Number(String(x).replace(/[$,\s]/g, '')); return String(x).trim() === '' || isNaN(n) ? null : n; };
    var out = [];
    for (var r = h + 1; r < v.length; r++) {
      var name = String(v[r][cName] || '').trim();
      if (!name) continue;
      out.push({ name: name, group: cGroup >= 0 ? String(v[r][cGroup] || '') : '', fee: cFee >= 0 ? num(v[r][cFee]) : null, min: cMin >= 0 ? num(v[r][cMin]) : null });
    }
    return out;
  } catch (e) {
    Logger.log('Delivery Regions read failed: ' + e);
    return [];
  }
}
