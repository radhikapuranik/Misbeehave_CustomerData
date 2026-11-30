/**
 * Misbeehave survey → Google Sheet
 *
 * 1. Standalone Apps Script project (script.google.com) that writes to SHEET_ID below.
 * 2. Delete what's there, paste this whole file, click Save.
 * 3. Deploy → New deployment → type "Web app".
 *      Execute as: Me
 *      Who has access: Anyone
 *    Click Deploy, approve the permissions, copy the Web app URL.
 * 4. In index.html, paste that URL into RESPONSES_ENDPOINT = '...'
 *
 * Each response is one row on the "Responses" tab, in the fixed column order
 * below. The survey saves progress as people go, so a row is created after
 * Q1 and then updated in place (matched on Response ID) until it's completed;
 * a late "in progress" update never overwrites a completed row.
 * A typed "Other" answer is folded into its question's column
 * (e.g. "Nykaa; Other: Airport shop") rather than getting its own.
 * If the survey questions change, update COLUMNS and run rebuild() once from
 * the editor to re-lay-out existing rows (the old layout is copied to a dated
 * "Raw backup" tab first).
 *
 * A second tab, "Polished", is rebuilt from it after every answer: readable
 * headings, same row order as Responses, and only people who skipped at most
 * MAX_MISSING questions. POST {"action":"refresh"} to rebuild it on demand.
 *
 * A third tab, "Waitlist", holds one row per email address:
 *   Timestamp | Name | Email | Phone | Source | Survey completed
 * Rows come from POST {"action":"waitlist", name, email, phone, source,
 * survey_completed, response_id?} (the site's "Join the waitlist" form and the
 * thank-you screen button), and from a completed survey whose
 * joined_waitlist is "Yes". Signing up again with the same email only updates
 * that row's Timestamp. A waitlist sign-up with a response_id also sets that
 * response's "Joined waitlist" to Yes.
 */
var SHEET_ID = '1UMbkkVFPL-ZlbD9Y2fKVr9kN5XBhMtIO9Gc6UtpotbA';
var TAB = 'Responses';
var DATE_FORMAT = 'd mmm yyyy, h:mm am/pm';
var DATE_KEYS = ['date', 'updated_at'];
var HEADER_BG = '#2b1a14', ROW_BG = '#ffffff', ALT_ROW_BG = '#f1f1f1';

var POLISHED_NAME = 'Polished';
var POLISHED_HEADER_BG = '#8A1A14';
var MAX_MISSING = 2;

// Polished tab: payload key → heading. Columns appear in this order.
var POLISHED = [
  ['date', 'Date'],
  ['name', 'Name'],
  ['email', 'Email'],
  ['phone', 'Phone'],
  ['q1_last_used', 'Last used lip balm'],
  ['q2_brand_on_hand', 'Lip balm on them now'],
  ['q3_where_buy', 'Where they usually buy'],
  ['q4_last_paid', 'Paid for last one'],
  ['q5_why_stopped', 'Why they stopped the last one'],
  ['q6_how_long_lasts', 'How long one lasts'],
  ['q7_when_most', 'When they use it most'],
  ['q8_bought_6mo', 'Bought in last 6 months'],
  ['q9_what_mattered', 'What mattered most'],
  ['q10_age', 'Age'],
  ['q10_gender', 'Gender'],
  ['q10_city', 'City'],
  ['utm_source', 'Came from'],
  ['device', 'Device'],
  ['duration_sec', 'Time taken (min)'],
  ['status', 'Status']
];

// [payload key, column heading, column width]
var COLUMNS = [
  ['date', 'Date', 150],
  ['name', 'Name', 160],
  ['email', 'Email', 220],
  ['phone', 'Phone', 130],
  ['q1_last_used', 'Q1 · Last put on lip balm', 170],
  ['q2_brand_on_hand', 'Q2 · Lip balm on them right now', 220],
  ['q3_where_buy', 'Q3 · Where they usually buy', 220],
  ['q4_last_paid', 'Q4 · Paid for last one', 140],
  ['q5_why_stopped', 'Q5 · Why they stopped the last one', 240],
  ['q6_how_long_lasts', 'Q6 · How long one lasts', 170],
  ['q7_when_most', 'Q7 · When they use it most', 200],
  ['q8_bought_6mo', 'Q8 · Bought in last 6 months', 220],
  ['q9_what_mattered', 'Q9 · What mattered most', 260],
  ['q10_age', 'Age', 80],
  ['q10_gender', 'Gender', 110],
  ['q10_city', 'City', 130],
  ['utm_source', 'UTM source', 110],
  ['utm_medium', 'UTM medium', 110],
  ['utm_campaign', 'UTM campaign', 120],
  ['referrer', 'Referrer', 180],
  ['device', 'Device', 90],
  ['duration_sec', 'Time taken (sec)', 100],
  ['status', 'Status', 110],
  ['reached_question', 'Reached question', 100],
  ['updated_at', 'Updated at', 150],
  ['response_id', 'Response ID', 140],
  ['joined_waitlist', 'Joined waitlist', 110]
];

var WAITLIST_TAB = 'Waitlist';
var WAITLIST_HEADER_BG = '#8A6A14';
// [heading, column width]
var WAITLIST_COLUMNS = [['Timestamp', 160], ['Name', 160], ['Email', 240], ['Phone', 150], ['Source', 110], ['Survey completed', 130]];

// Keys used by earlier versions of the survey → their current key.
var RENAMED = {
  submitted_at: 'date', 'Submitted at': 'date',
  q3_last_bought_where: 'q3_where_buy', q3_last_bought_where_other: 'q3_where_buy_other',
  q6_bought_6mo: 'q8_bought_6mo', q6_bought_6mo_other: 'q8_bought_6mo_other',
  q9_age: 'q10_age', q9_gender: 'q10_gender', q9_city: 'q10_city'
};

function doPost(e) {
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var body = JSON.parse(e.postData.contents);
    if (body.action === 'refresh') { buildPolished_(); return ContentService.createTextOutput('refreshed'); }
    if (body.action === 'waitlist') return joinWaitlist_(body);
    var data = normalise(body);
    var sheet = responsesSheet();
    var keys = headerKeys(sheet);
    Object.keys(data).forEach(function (k) {
      if (keys.indexOf(k) === -1) { keys.push(k); addColumn_(sheet, keys.length, k); }
    });
    var row = keys.map(function (k) { return cell(k, data[k]); });

    var r = findRow(sheet, keys, data.response_id);
    if (r > 0) {
      var statusCol = keys.indexOf('status') + 1;
      if (statusCol > 0 && sheet.getRange(r, statusCol).getValue() === 'completed' && data.status !== 'completed') {
        return ContentService.createTextOutput('skipped');
      }
      sheet.getRange(r, 1, 1, row.length).setValues([row]);
    } else {
      sheet.appendRow(row);
      r = sheet.getLastRow();
    }
    sheet.getRange(r, 1, 1, keys.length).setWrap(true).setVerticalAlignment('top');
    DATE_KEYS.forEach(function (k) { var c = keys.indexOf(k) + 1; if (c > 0) sheet.getRange(r, c).setNumberFormat(DATE_FORMAT); });
    if (data.status === 'completed' && data.joined_waitlist === 'Yes' && (data.email || data.phone)) {
      try {
        upsertWaitlist_({ name: data.name, email: data.email, phone: data.phone, source: 'survey end', survey_completed: 'Yes' });
      } catch (err) { console.error(err); }
    }
    try { buildPolished_(); } catch (err) { console.error(err); }
    return ContentService.createTextOutput('ok');
  } finally {
    lock.releaseLock();
  }
}

// ---------------- waitlist ----------------

var SOURCES = ['nav', 'hero', 'mobile bar', 'survey end'];

// Handles {"action":"waitlist"}. Replies "ok", or "error: <reason>".
function joinWaitlist_(b) {
  var email = String(b.email || '').trim(), phone = String(b.phone || '').trim();
  if (email && !/^[^\s@]+@[^\s@]+\.[^\s@]{2,}$/.test(email)) return ContentService.createTextOutput('error: email');
  if (!email && !phone) return ContentService.createTextOutput('error: missing');
  try {
    upsertWaitlist_({
      name: String(b.name || '').trim().slice(0, 80), email: email, phone: phone.slice(0, 20),
      source: SOURCES.indexOf(b.source) > -1 ? b.source : 'nav',
      survey_completed: b.survey_completed === 'Yes' ? 'Yes' : 'No'
    });
    if (b.response_id) markJoined_(String(b.response_id));
    return ContentService.createTextOutput('ok');
  } catch (err) {
    console.error(err);
    return ContentService.createTextOutput('error: server');
  }
}

// Adds a Waitlist row, or (same email, else same phone) refreshes the existing row's Timestamp.
function upsertWaitlist_(w) {
  var sheet = waitlistSheet_(), last = sheet.getLastRow(), now = new Date(), r = -1;
  if (last > 1) {
    var col = w.email ? 3 : 4, val = w.email || w.phone;
    var hit = sheet.getRange(2, col, last - 1, 1).createTextFinder(val).matchCase(false).matchEntireCell(true).findNext();
    if (hit) r = hit.getRow();
  }
  if (r > 0) {
    var row = sheet.getRange(r, 1, 1, 6).getValues()[0];
    row[0] = now;
    if (!row[1] && w.name) row[1] = w.name;
    if (!row[3] && w.phone) row[3] = "'" + w.phone;
    if (w.survey_completed === 'Yes') row[5] = 'Yes';
    sheet.getRange(r, 1, 1, 6).setValues([row]);
  } else {
    // Leading apostrophe keeps "+91…" as text instead of a number.
    sheet.appendRow([now, w.name || '', w.email || '', w.phone ? "'" + w.phone : '', w.source, w.survey_completed]);
    r = sheet.getLastRow();
  }
  sheet.getRange(r, 1).setNumberFormat(DATE_FORMAT);
  sheet.getRange(r, 1, 1, 6).setVerticalAlignment('top');
}

function waitlistSheet_() {
  var ss = SpreadsheetApp.openById(SHEET_ID);
  var sheet = ss.getSheetByName(WAITLIST_TAB);
  if (sheet) return sheet;
  sheet = ss.insertSheet(WAITLIST_TAB, Math.min(2, ss.getSheets().length));
  var n = WAITLIST_COLUMNS.length, rows = sheet.getMaxRows();
  sheet.getRange(1, 1, 1, n).setValues([WAITLIST_COLUMNS.map(function (c) { return c[0]; })])
    .setFontWeight('bold').setFontColor('#ffffff').setVerticalAlignment('middle');
  sheet.getRange(1, 1, rows, n).applyRowBanding(SpreadsheetApp.BandingTheme.LIGHT_GREY)
    .setHeaderRowColor(WAITLIST_HEADER_BG).setFirstRowColor(ROW_BG).setSecondRowColor(ALT_ROW_BG);
  sheet.setRowHeight(1, 36);
  sheet.getRange(2, 1, rows - 1, 1).setNumberFormat(DATE_FORMAT);
  sheet.getRange(2, 4, rows - 1, 1).setNumberFormat('@');   // keep "+91…" as text
  WAITLIST_COLUMNS.forEach(function (c, i) { sheet.setColumnWidth(i + 1, c[1]); });
  sheet.setFrozenRows(1);
  if (sheet.getMaxColumns() > n) sheet.deleteColumns(n + 1, sheet.getMaxColumns() - n);
  return sheet;
}

// Sets "Joined waitlist" to Yes on the Responses row with this response_id.
function markJoined_(id) {
  var sheet = responsesSheet(), keys = headerKeys(sheet);
  var c = keys.indexOf('joined_waitlist') + 1;
  if (c < 1) { keys.push('joined_waitlist'); c = keys.length; addColumn_(sheet, c, 'joined_waitlist'); }
  var r = findRow(sheet, keys, id);
  if (r > 0) sheet.getRange(r, c).setValue('Yes');
}

// Writes a new column's heading (readable label when known) and stretches the row banding over it.
function addColumn_(sheet, c, key) {
  var known = COLUMNS.filter(function (col) { return col[0] === key; })[0];
  var head = sheet.getRange(1, c).setValue(known ? known[1] : key);
  var prev = sheet.getRange(1, Math.max(1, c - 1));
  head.setFontWeight(prev.getFontWeight()).setFontColor(prev.getFontColor()).setWrap(true).setVerticalAlignment('middle');
  if (known) sheet.setColumnWidth(c, known[2]);
  sheet.getBandings().forEach(function (b) {
    var g = b.getRange();
    if (g.getLastColumn() === c - 1) b.setRange(sheet.getRange(g.getRow(), g.getColumn(), g.getNumRows(), c - g.getColumn() + 1));
  });
}

/** Run once from the editor: backs up the current tab, then rewrites it in the COLUMNS layout. */
function rebuild() {
  var sheet = responsesSheet();
  var values = sheet.getDataRange().getValues();
  var ss = sheet.getParent();
  var name = 'Raw backup ' + Utilities.formatDate(new Date(), ss.getSpreadsheetTimeZone(), 'd MMM HH:mm');
  var backup = ss.insertSheet(name, ss.getSheets().length);
  backup.getRange(1, 1, values.length, values[0].length).setValues(values);

  var head = values[0].map(keyFor);
  var rows = values.slice(1).filter(function (r) { return r.join('') !== ''; }).map(function (r) {
    var o = {};
    head.forEach(function (k, i) { if (r[i] !== '') o[k] = r[i]; });
    // Rows from before progress saving were all final submissions.
    if (!o.status) { o.status = 'completed'; o.reached_question = 11; }
    return normalise(o);
  });

  sheet.clear();
  sheet.clearFormats();
  var keys = headerKeys(sheet);
  if (rows.length) {
    sheet.getRange(2, 1, rows.length, keys.length).setValues(rows.map(function (o) {
      return keys.map(function (k) { return cell(k, o[k]); });
    }));
  }
}

// Rewrites the Polished tab from the Responses tab.
function buildPolished_() {
  var raw = responsesSheet();
  if (raw.getLastRow() < 2) return;
  var values = raw.getRange(1, 1, raw.getLastRow(), raw.getLastColumn()).getValues();
  var idx = {};
  values[0].map(keyFor).forEach(function (k, i) { idx[k] = i; });
  var cols = POLISHED.filter(function (c) { return idx[c[0]] !== undefined; });
  var questions = cols.filter(function (c) { return /^q[1-9]_/.test(c[0]); });

  var rows = [];
  values.slice(1).forEach(function (src) {
    if (src.join('') === '') return;
    var missing = questions.filter(function (c) { return String(src[idx[c[0]]]).trim() === ''; }).length;
    if (missing > MAX_MISSING) return;
    rows.push(cols.map(function (c) {
      var v = src[idx[c[0]]];
      if (c[0] === 'date') return v instanceof Date ? v : cell('date', v);
      if (c[0] === 'duration_sec') return v === '' ? '' : Math.round(Number(v) / 6) / 10;
      if (c[0] === 'phone') return cell('phone', String(v));
      // Multi-choice answers arrive as "a; b"; "Other: …" is already merged in.
      return String(v).split(';').map(function (t) { return t.trim(); }).filter(String).join(', ');
    }));
  });

  var ss = raw.getParent();
  var sheet = ss.getSheetByName(POLISHED_NAME) || ss.insertSheet(POLISHED_NAME, 1);
  sheet.clear();
  sheet.getBandings().forEach(function (b) { b.remove(); });
  var n = cols.length;
  sheet.getRange(1, 1, 1, n).setValues([cols.map(function (c) { return c[1]; })]);
  if (rows.length) {
    sheet.getRange(2, 1, rows.length, n).setValues(rows);
    sheet.getRange(2, 1, rows.length, 1).setNumberFormat(DATE_FORMAT);
  }
  var all = sheet.getRange(1, 1, rows.length + 1, n);
  all.setWrap(true).setVerticalAlignment('top');
  all.applyRowBanding(SpreadsheetApp.BandingTheme.LIGHT_GREY, true, false)
    .setHeaderRowColor(POLISHED_HEADER_BG).setFirstRowColor(ROW_BG).setSecondRowColor(ALT_ROW_BG);
  sheet.getRange(1, 1, 1, n).setFontWeight('bold').setFontColor('#FFFFFF');
  sheet.setFrozenRows(1);
  sheet.setFrozenColumns(1);
  sheet.setColumnWidths(1, n, 190);
}

// Row number holding this response_id, or -1.
function findRow(sheet, keys, id) {
  var col = keys.indexOf('response_id') + 1, last = sheet.getLastRow();
  if (!id || col < 1 || last < 2) return -1;
  var found = sheet.getRange(2, col, last - 1, 1).createTextFinder(String(id)).matchEntireCell(true).findNext();
  return found ? found.getRow() : -1;
}

function responsesSheet() {
  var ss = SpreadsheetApp.openById(SHEET_ID);
  var sheet = ss.getSheetByName(TAB);
  if (!sheet) { sheet = ss.getSheets()[0]; sheet.setName(TAB); }
  return sheet;
}

// Returns the payload key for each column, writing and styling the header row if the tab is empty.
function headerKeys(sheet) {
  if (sheet.getLastRow() > 0) return sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0].map(keyFor);
  var n = COLUMNS.length, rows = sheet.getMaxRows();
  sheet.getRange(1, 1, 1, n).setValues([COLUMNS.map(function (c) { return c[1]; })])
    .setFontWeight('bold').setFontColor('#f6eedf')
    .setWrap(true).setVerticalAlignment('middle');
  sheet.getBandings().forEach(function (b) { b.remove(); });
  sheet.getRange(1, 1, rows, n).applyRowBanding(SpreadsheetApp.BandingTheme.LIGHT_GREY)
    .setHeaderRowColor(HEADER_BG).setFirstRowColor(ROW_BG).setSecondRowColor(ALT_ROW_BG);
  sheet.setRowHeight(1, 44);
  sheet.getRange(2, 1, rows - 1, n).setWrap(true).setVerticalAlignment('top');
  DATE_KEYS.forEach(function (k) {
    var c = COLUMNS.map(function (col) { return col[0]; }).indexOf(k) + 1;
    if (c > 0) sheet.getRange(2, c, rows - 1, 1).setNumberFormat(DATE_FORMAT);
  });
  COLUMNS.forEach(function (c, i) { sheet.setColumnWidth(i + 1, c[2]); });
  sheet.setFrozenRows(1);
  sheet.setFrozenColumns(1);
  return COLUMNS.map(function (c) { return c[0]; });
}

function keyFor(heading) {
  for (var i = 0; i < COLUMNS.length; i++) if (COLUMNS[i][1] === heading) return COLUMNS[i][0];
  // Older layouts had a separate "Q3 · Other (typed)" column per question.
  var m = /^(Q\d+) · Other \(typed\)$/.exec(heading);
  if (m) for (var j = 0; j < COLUMNS.length; j++) if (COLUMNS[j][1].indexOf(m[1] + ' · ') === 0) return COLUMNS[j][0] + '_other';
  return RENAMED[heading] || heading;
}

function normalise(data) {
  var out = {};
  Object.keys(data).forEach(function (k) {
    var nk = RENAMED[k] || k;
    if (out[nk] === undefined || out[nk] === '') out[nk] = data[k];
  });
  return mergeOther(out);
}

// Folds each "<question>_other" answer into its question, replacing the "Other" choice with "Other: <typed text>".
function mergeOther(data) {
  Object.keys(data).forEach(function (k) {
    var m = /^(.*)_other$/.exec(k);
    if (!m) return;
    var typed = String(data[k] || '').trim();
    if (typed) {
      var parts = String(data[m[1]] || '').split('; ').filter(Boolean);
      var i = parts.indexOf('Other');
      if (i > -1) parts[i] = 'Other: ' + typed; else parts.push('Other: ' + typed);
      data[m[1]] = parts.join('; ');
    }
    delete data[k];
  });
  return data;
}

function cell(key, v) {
  if (v === undefined || v === null) return '';
  if (DATE_KEYS.indexOf(key) > -1 && !(v instanceof Date) && v !== '') {
    // The survey sends Indian time as "YYYY-MM-DD HH:mm"; older rows used ISO timestamps.
    var s = String(v), d = /^\d{4}-\d{2}-\d{2} \d{2}:\d{2}$/.test(s) ? new Date(s.replace(' ', 'T') + ':00+05:30') : new Date(s);
    return isNaN(d) ? v : d;
  }
  // Leading apostrophe keeps "+91…" as text instead of a number.
  if (key === 'phone' && v !== '') return "'" + v;
  return v;
}
