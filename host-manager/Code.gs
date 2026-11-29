/**
 * HOST MANAGER — free booking manager for Airbnb, Booking.com, Agoda and Trip.com.
 *
 * Runs inside a Google Sheet (Extensions → Apps Script). It:
 *   1. Reads each unit's calendar (iCal) links every hour → dates, check-ins, check-outs.
 *   2. Reads booking confirmation emails in Gmail → guest, booking number, price, currency.
 *   3. Builds the Today and Calendar tabs, and the Monthly Report for the owner.
 *   4. Serves a private web dashboard (Deploy → Web app).
 *
 * See README.md for step-by-step setup.
 */

// ───────────────────────────── Constants ─────────────────────────────

const SHEET = {
  TODAY: 'Today', BOOKINGS: 'Bookings', CALENDAR: 'Calendar', EXPENSES: 'Expenses',
  UNITS: 'Units', REPORT: 'Monthly Report', FX: 'FX', SETTINGS: 'Settings', LOG: 'Email Log'
};

const PLATFORMS = ['Airbnb', 'Booking.com', 'Agoda', 'Trip.com'];
const PLATFORM_SHORT = { 'Airbnb': 'AB', 'Booking.com': 'BK', 'Agoda': 'AG', 'Trip.com': 'TC', 'Direct': 'DR' };
const PLATFORM_COLORS = {
  'Airbnb': '#f8c9cd', 'Booking.com': '#c6d8f5', 'Agoda': '#dcc8f2', 'Trip.com': '#bfe6e0',
  'Direct': '#fde9b5', 'Blocked': '#dadce0'
};
const STATUS = ['Confirmed', 'Cancelled', 'Cancelled?', 'Blocked'];
const PENDING_GUEST = '(details pending)';

const UNIT_HEADERS = ['Unit', 'Name / Address', 'Owner', 'Active', 'Default cleaning fee (MYR)',
  'Email match words', 'Airbnb iCal URL', 'Booking.com iCal URL', 'Agoda iCal URL', 'Trip.com iCal URL',
  'Airbnb listing name', 'Booking.com listing name', 'Agoda listing name', 'Trip.com listing name'];

const BOOKING_HEADERS = ['Platform', 'Booking #', 'Unit', 'Guest', 'Phone', 'Pax', 'Check-in', 'Check-out',
  'Nights', 'Currency', 'Amount received', 'FX rate', 'Amount MYR', 'Commission MYR', 'Cleaning MYR',
  'Net MYR', 'Status', 'Cleaning status', 'Source', 'Notes', 'Calendar UID', 'Last updated'];

const EXPENSE_HEADERS = ['Date', 'Unit', 'Category', 'Description', 'Amount MYR', 'Paid by', 'Receipt link'];
const EXPENSE_CATEGORIES = ['Cleaning', 'Laundry', 'Utilities', 'Internet', 'Repairs', 'Supplies',
  'Management fee', 'Maintenance fee', 'Other'];
const LOG_HEADERS = ['Email date', 'Platform', 'Subject', 'Result', 'Booking #', 'Unit', 'Message ID'];

const SETTINGS_DEFAULTS = [
  ['Base currency', 'MYR', 'All totals are converted to this currency.'],
  ['Dashboard key', '', 'Secret part of the dashboard link. Change it to revoke old links.'],
  ['Dashboard URL', '', 'Paste the web app URL here after deploying (README step 5).'],
  ['Owner email', '', 'Monthly report is emailed here.'],
  ['Manager email', '', 'Gets a copy of the monthly report (optional).'],
  ['Gmail look-back days', 30, 'How far back to read booking emails.'],
  ['Default commission % - Airbnb', 0, 'Airbnb emails show your payout after fees, so 0.'],
  ['Default commission % - Booking.com', 15, 'Used when the email does not show the commission.'],
  ['Default commission % - Agoda', 15, ''],
  ['Default commission % - Trip.com', 15, ''],
  ['Default commission % - Direct', 0, '']
];

// ───────────────────────────── Menu & setup ─────────────────────────────

function onOpen() {
  SpreadsheetApp.getUi().createMenu('🏠 Host Manager')
    .addItem('Sync now (calendars + emails)', 'syncAll')
    .addItem('Refresh Today & Calendar tabs', 'refreshViews')
    .addSeparator()
    .addItem('Build monthly report…', 'menuBuildReport')
    .addItem('Email monthly report to owner…', 'menuEmailReport')
    .addSeparator()
    .addItem('Show dashboard link', 'menuShowDashboardLink')
    .addItem('Turn ON automatic sync', 'installTriggers')
    .addItem('Turn OFF automatic sync', 'removeTriggers')
    .addSeparator()
    .addItem('First-time setup', 'setup')
    .addToUi();
}

/** Creates all tabs, headers and settings. Safe to run again: it never deletes your data. */
function setup() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  PropertiesService.getScriptProperties().setProperty('SPREADSHEET_ID', ss.getId());
  ss.setSpreadsheetTimeZone(Session.getScriptTimeZone());

  const order = [SHEET.TODAY, SHEET.BOOKINGS, SHEET.CALENDAR, SHEET.EXPENSES, SHEET.UNITS,
    SHEET.REPORT, SHEET.FX, SHEET.SETTINGS, SHEET.LOG];
  order.forEach((name, i) => {
    let sh = ss.getSheetByName(name);
    if (!sh) sh = ss.insertSheet(name, i);
  });
  const sheet1 = ss.getSheetByName('Sheet1');
  if (sheet1 && sheet1.getLastRow() === 0 && ss.getSheets().length > 1) ss.deleteSheet(sheet1);

  // Settings
  const set = ss.getSheetByName(SHEET.SETTINGS);
  if (set.getLastRow() === 0) {
    set.getRange(1, 1, 1, 3).setValues([['Setting', 'Value', 'Notes']]);
    set.getRange(2, 1, SETTINGS_DEFAULTS.length, 3).setValues(SETTINGS_DEFAULTS);
    set.getRange('B3').setValue(Utilities.getUuid().replace(/-/g, '').slice(0, 20));
    styleHeader_(set, 3);
    set.setColumnWidth(1, 260); set.setColumnWidth(2, 320); set.setColumnWidth(3, 420);
  } else {
    // Add any settings introduced in newer versions.
    const have = set.getRange(1, 1, set.getLastRow(), 1).getValues().map(r => r[0]);
    SETTINGS_DEFAULTS.forEach(row => { if (have.indexOf(row[0]) < 0) set.appendRow(row); });
  }

  // Units
  const units = ss.getSheetByName(SHEET.UNITS);
  if (units.getLastRow() === 0) {
    units.getRange(1, 1, 1, UNIT_HEADERS.length).setValues([UNIT_HEADERS]);
    const rows = [];
    for (let i = 1; i <= 11; i++) rows.push(['Unit ' + (i < 10 ? '0' + i : i), '', '', 'Yes', 80].concat(new Array(UNIT_HEADERS.length - 5).fill('')));
    units.getRange(2, 1, rows.length, UNIT_HEADERS.length).setValues(rows);
    styleHeader_(units, UNIT_HEADERS.length);
    units.setColumnWidths(1, 6, 160); units.setColumnWidths(7, 4, 300);
    units.getRange('D2:D').setDataValidation(SpreadsheetApp.newDataValidation()
      .requireValueInList(['Yes', 'No'], true).build());
    units.getRange('F1').setNote('Fallback: words that appear in booking emails from ANY platform for this unit. ' +
      'One per line. Prefer the per-platform listing name columns K–N.');
  }

  addMissingHeaders_(units, UNIT_HEADERS);
  if (units.getRange('K1').getValue() === 'Airbnb listing name') units.getRange('K1:N1').setNote('The listing / property name exactly as this platform writes it in booking emails. ' +
    'One name per line if there are several (Alt+Enter for a new line in a cell).');

  // Bookings
  const bk = ss.getSheetByName(SHEET.BOOKINGS);
  if (bk.getLastRow() === 0) {
    bk.getRange(1, 1, 1, BOOKING_HEADERS.length).setValues([BOOKING_HEADERS]);
    styleHeader_(bk, BOOKING_HEADERS.length);
    bk.getRange('G2:H').setNumberFormat('d mmm yyyy');
    bk.getRange('K2:K').setNumberFormat('#,##0.00');
    bk.getRange('L2:L').setNumberFormat('0.0000');
    bk.getRange('M2:P').setNumberFormat('#,##0.00');
    bk.getRange('B2:B').setNumberFormat('@');
    bk.getRange('E2:E').setNumberFormat('@');
    bk.getRange('A2:A').setDataValidation(SpreadsheetApp.newDataValidation()
      .requireValueInList(PLATFORMS.concat(['Direct']), true).build());
    bk.getRange('Q2:Q').setDataValidation(SpreadsheetApp.newDataValidation()
      .requireValueInList(STATUS, true).build());
    bk.getRange('R2:R').setDataValidation(SpreadsheetApp.newDataValidation()
      .requireValueInList(['Pending', 'Done'], true).build());
    bk.setColumnWidth(4, 170); bk.setColumnWidth(20, 220);
    const rules = PLATFORMS.concat(['Direct']).map(p => SpreadsheetApp.newConditionalFormatRule()
      .whenTextEqualTo(p).setBackground(PLATFORM_COLORS[p]).setRanges([bk.getRange('A2:A')]).build());
    rules.push(SpreadsheetApp.newConditionalFormatRule().whenTextEqualTo('Cancelled')
      .setFontColor('#c5221f').setRanges([bk.getRange('Q2:Q')]).build());
    rules.push(SpreadsheetApp.newConditionalFormatRule().whenTextEqualTo('Cancelled?')
      .setBackground('#fce8b2').setRanges([bk.getRange('Q2:Q')]).build());
    rules.push(SpreadsheetApp.newConditionalFormatRule().whenTextEqualTo(PENDING_GUEST)
      .setFontColor('#b06000').setRanges([bk.getRange('D2:D')]).build());
    bk.setConditionalFormatRules(rules);
  }

  // Expenses
  const ex = ss.getSheetByName(SHEET.EXPENSES);
  if (ex.getLastRow() === 0) {
    ex.getRange(1, 1, 1, EXPENSE_HEADERS.length).setValues([EXPENSE_HEADERS]);
    styleHeader_(ex, EXPENSE_HEADERS.length);
    ex.getRange('A2:A').setNumberFormat('d mmm yyyy');
    ex.getRange('E2:E').setNumberFormat('#,##0.00');
    ex.getRange('C2:C').setDataValidation(SpreadsheetApp.newDataValidation()
      .requireValueInList(EXPENSE_CATEGORIES, true).build());
    ex.setColumnWidth(4, 260);
  }

  // FX
  const fx = ss.getSheetByName(SHEET.FX);
  if (fx.getLastRow() === 0) {
    fx.getRange(1, 1, 1, 3).setValues([['Currency', 'Rate to MYR (live)', 'Notes']]);
    styleHeader_(fx, 3);
    const curs = ['MYR', 'USD', 'SGD', 'EUR', 'GBP', 'CNY', 'HKD', 'TWD', 'KRW', 'JPY', 'THB', 'IDR',
      'PHP', 'VND', 'AUD', 'INR'];
    fx.getRange(2, 1, curs.length, 3).setValues(curs.map(c => [c,
      c === 'MYR' ? 1 : '=GOOGLEFINANCE("CURRENCY:' + c + 'MYR")',
      c === 'MYR' ? '' : 'Live rate. Each booking keeps the rate from the day it was recorded.']));
    fx.getRange('B2:B').setNumberFormat('0.0000');
    fx.setColumnWidth(2, 160); fx.setColumnWidth(3, 420);
  }

  // Email log
  const lg = ss.getSheetByName(SHEET.LOG);
  if (lg.getLastRow() === 0) {
    lg.getRange(1, 1, 1, LOG_HEADERS.length).setValues([LOG_HEADERS]);
    styleHeader_(lg, LOG_HEADERS.length);
    lg.setColumnWidth(3, 380); lg.setColumnWidth(4, 260);
  }

  ss.getSheetByName(SHEET.UNITS).activate();
  let msg = 'Setup done.\n\nNext: fill in the Units tab (unit names, calendar links, email match words), ' +
    'then use 🏠 Host Manager → Sync now.';
  if (Session.getScriptTimeZone() !== 'Asia/Kuala_Lumpur') {
    msg += '\n\n⚠️ The script time zone is ' + Session.getScriptTimeZone() +
      '. Set it to (GMT+08:00) Kuala Lumpur in Apps Script → Project Settings, then run setup again.';
  }
  SpreadsheetApp.getUi().alert(msg);
}

/** Adds any header from `headers` that is missing in row 1, at the end. Never moves existing columns. */
function addMissingHeaders_(sh, headers) {
  const lastCol = Math.max(sh.getLastColumn(), 1);
  const have = sh.getRange(1, 1, 1, lastCol).getValues()[0].map(h => String(h).trim());
  let col = have.filter(h => h).length ? lastCol + 1 : 1;
  headers.forEach(h => {
    if (have.indexOf(h) >= 0) return;
    sh.getRange(1, col).setValue(h).setFontWeight('bold').setBackground('#1d2433').setFontColor('#ffffff');
    sh.setColumnWidth(col, 220);
    col++;
  });
}

function styleHeader_(sh, cols) {
  sh.getRange(1, 1, 1, cols).setFontWeight('bold').setBackground('#1d2433').setFontColor('#ffffff');
  sh.setFrozenRows(1);
}

/**
 * Updates follow your bookings, not a fixed timer:
 *  - A quick check every 10 minutes looks ONLY for new booking / change / cancellation emails.
 *    If there is none it stops straight away; if there is one, it runs a full sync.
 *  - One full sync every morning at 6am to pick up calendar-only changes and refresh the Today tab.
 *  - Monthly report emailed to the owner on the 1st at 9am.
 */
function installTriggers() {
  removeTriggers(true);
  ScriptApp.newTrigger('checkForNewBookings').timeBased().everyMinutes(10).create();
  ScriptApp.newTrigger('syncAll').timeBased().everyDays(1).atHour(6).create();
  ScriptApp.newTrigger('autoMonthlyReport').timeBased().onMonthDay(1).atHour(9).create();
  SpreadsheetApp.getActive().toast('Automatic updates ON: whenever a booking email arrives, plus 6am daily refresh. ' +
    'Monthly report emails on the 1st.', 'Host Manager', 10);
}

function removeTriggers(silent) {
  ScriptApp.getProjectTriggers().forEach(t => {
    if (['syncAll', 'checkForNewBookings', 'autoMonthlyReport'].indexOf(t.getHandlerFunction()) >= 0) ScriptApp.deleteTrigger(t);
  });
  if (silent !== true) SpreadsheetApp.getActive().toast('Automatic sync is OFF.', 'Host Manager', 5);
}

// ───────────────────────────── Sync ─────────────────────────────

function syncAll() {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(30000)) return;
  try {
    PropertiesService.getScriptProperties().setProperty('LAST_SYNC_MS', String(Date.now()));
    const ctx = loadContext_();
    const icalErrors = syncICal_(ctx);
    const mail = syncGmail_(ctx);
    saveBookings_(ctx);
    buildTodaySheet_(ctx);
    buildCalendarSheet_(ctx);
    const msg = 'Sync done. Emails read: ' + mail.processed + ', needing review: ' + mail.review +
      (icalErrors.length ? '\nCalendar errors: ' + icalErrors.join('; ') : '');
    try { ctx.ss.toast(msg, 'Host Manager', 10); } catch (e) { /* no UI when run by trigger */ }
    Logger.log(msg);
  } finally {
    lock.releaseLock();
  }
}

const BOOKING_MAIL_QUERY = '(from:airbnb.com OR from:booking.com OR from:agoda.com OR from:trip.com OR from:ctrip.com)';

/** Cheap check: only runs a full sync when a booking email has arrived since the last sync. */
function checkForNewBookings() {
  const threads = GmailApp.search(BOOKING_MAIL_QUERY + ' newer_than:1d', 0, 20);
  if (!threads.length) return;
  const props = PropertiesService.getScriptProperties();
  const lastSync = Number(props.getProperty('LAST_SYNC_MS') || 0);
  const newest = Math.max.apply(null, threads.map(t => t.getLastMessageDate().getTime()));
  if (newest > lastSync) syncAll();
}

function refreshViews() {
  const ctx = loadContext_();
  buildTodaySheet_(ctx);
  buildCalendarSheet_(ctx);
}

function getSS_() {
  const id = PropertiesService.getScriptProperties().getProperty('SPREADSHEET_ID');
  return id ? SpreadsheetApp.openById(id) : SpreadsheetApp.getActiveSpreadsheet();
}

function loadContext_() {
  const ss = getSS_();
  const tz = Session.getScriptTimeZone();
  const now = new Date();
  return {
    ss: ss, tz: tz,
    today: Utilities.formatDate(now, tz, 'yyyy-MM-dd'),
    stamp: Utilities.formatDate(now, tz, 'yyyy-MM-dd HH:mm'),
    settings: loadSettings_(ss),
    units: loadUnits_(ss),
    bookings: loadBookings_(ss, tz),
    expenses: loadExpenses_(ss, tz),
    fx: loadFx_(ss)
  };
}

function loadSettings_(ss) {
  const sh = ss.getSheetByName(SHEET.SETTINGS);
  const out = {};
  if (!sh || sh.getLastRow() < 2) return out;
  sh.getRange(2, 1, sh.getLastRow() - 1, 2).getValues().forEach(r => { if (r[0]) out[String(r[0]).trim()] = r[1]; });
  return out;
}

function loadUnits_(ss) {
  const sh = ss.getSheetByName(SHEET.UNITS);
  if (!sh || sh.getLastRow() < 2) return [];
  const cols = sh.getLastColumn();
  const head = sh.getRange(1, 1, 1, cols).getValues()[0].map(h => String(h).trim());
  const rows = sh.getRange(2, 1, sh.getLastRow() - 1, cols).getValues();
  return rows.map(r => {
    const o = {};
    head.forEach((h, i) => { if (h) o[h] = r[i]; });
    return unitFromRow(o);
  }).filter(u => u.unit);
}

/** Turns one Units row (header → value) into a unit object. */
function unitFromRow(o) {
  const feeds = {}, platformWords = {};
  PLATFORMS.forEach(p => {
    // A cell may hold several calendar links (one per line), e.g. two Airbnb listings for one unit.
    feeds[p] = splitUrls(o[p + ' iCal URL']);
    platformWords[p] = splitNames(o[p + ' listing name']);
  });
  return {
    unit: String(o['Unit'] || '').trim(),
    name: String(o['Name / Address'] || ''),
    owner: String(o['Owner'] || ''),
    active: !/^(no|false|0)$/i.test(String(o['Active'] == null ? '' : o['Active']).trim()),
    cleaning: Number(o['Default cleaning fee (MYR)']) || 0,
    matchWords: splitNames(o['Email match words']),
    platformWords: platformWords,
    feeds: feeds
  };
}

function loadBookings_(ss, tz) {
  const sh = ss.getSheetByName(SHEET.BOOKINGS);
  const last = sh.getLastRow();
  const list = [];
  list.nextRow = last + 1;
  if (last < 2) return list;
  sh.getRange(2, 1, last - 1, BOOKING_HEADERS.length).getValues().forEach((r, i) => {
    if (!r[0] && !r[2] && !r[6]) return;
    const o = { _row: i + 2 };
    BOOKING_HEADERS.forEach((h, j) => {
      let v = r[j];
      if (v instanceof Date) v = Utilities.formatDate(v, tz, (h === 'Last updated') ? 'yyyy-MM-dd HH:mm' : 'yyyy-MM-dd');
      o[h] = (typeof v === 'string') ? v.trim() : v;
    });
    list.push(o);
  });
  return list;
}

function loadExpenses_(ss, tz) {
  const sh = ss.getSheetByName(SHEET.EXPENSES);
  if (!sh || sh.getLastRow() < 2) return [];
  return sh.getRange(2, 1, sh.getLastRow() - 1, EXPENSE_HEADERS.length).getValues()
    .filter(r => r[0] && r[4] !== '')
    .map(r => ({
      date: r[0] instanceof Date ? Utilities.formatDate(r[0], tz, 'yyyy-MM-dd') : String(r[0]),
      unit: String(r[1] || ''), category: String(r[2] || ''), description: String(r[3] || ''),
      amount: Number(r[4]) || 0, paidBy: String(r[5] || '')
    }));
}

function loadFx_(ss) {
  const sh = ss.getSheetByName(SHEET.FX);
  const fx = { MYR: 1 };
  if (!sh || sh.getLastRow() < 2) return fx;
  sh.getRange(2, 1, sh.getLastRow() - 1, 2).getValues().forEach(r => {
    const c = String(r[0]).trim().toUpperCase();
    if (c && typeof r[1] === 'number' && r[1] > 0) fx[c] = r[1];
  });
  return fx;
}

/** Live rate for a currency; adds it to the FX tab if it is not there yet. */
function fxRate_(ctx, cur) {
  cur = String(cur || '').toUpperCase();
  if (!cur) return '';
  if (ctx.fx[cur]) return ctx.fx[cur];
  const sh = ctx.ss.getSheetByName(SHEET.FX);
  sh.appendRow([cur, '=GOOGLEFINANCE("CURRENCY:' + cur + 'MYR")', 'Added automatically']);
  SpreadsheetApp.flush();
  const v = sh.getRange(sh.getLastRow(), 2).getValue();
  if (typeof v === 'number' && v > 0) { ctx.fx[cur] = v; return v; }
  return '';
}

function saveBookings_(ctx) {
  const sh = ctx.ss.getSheetByName(SHEET.BOOKINGS);
  let next = Math.max(ctx.bookings.nextRow || 2, 2);
  ctx.bookings.forEach(b => {
    if (!b._dirty) return;
    if (!b._row) b._row = next++;
    const n = b._row;
    const row = BOOKING_HEADERS.map(h => {
      const v = b[h];
      if (h === 'Nights') return '=IF(AND(ISNUMBER(G' + n + '),ISNUMBER(H' + n + ')),H' + n + '-G' + n + ',"")';
      if (h === 'Amount MYR') return '=IF(AND(ISNUMBER(K' + n + '),ISNUMBER(L' + n + ')),ROUND(K' + n + '*L' + n + ',2),"")';
      if (h === 'Net MYR') return '=IF(ISNUMBER(M' + n + '),ROUND(M' + n + '-N(N' + n + ')-N(O' + n + '),2),"")';
      if ((h === 'Check-in' || h === 'Check-out') && v) return toDate_(v);
      if ((h === 'Booking #' || h === 'Phone') && v !== '' && v != null) return "'" + v;
      return v == null ? '' : v;
    });
    sh.getRange(n, 1, 1, row.length).setValues([row]);
    b._dirty = false;
  });
  ctx.bookings.nextRow = next;
}

function toDate_(s) {
  const p = String(s).split('-').map(Number);
  return new Date(p[0], p[1] - 1, p[2]);
}

// ── Calendars (iCal) ──

function syncICal_(ctx) {
  const errors = [];
  ctx.units.filter(u => u.active).forEach(u => {
    const events = [];
    let allOk = true, anyFeed = false;
    PLATFORMS.forEach(p => u.feeds[p].forEach((url, n) => {
      anyFeed = true;
      const label = u.unit + ' ' + p + (u.feeds[p].length > 1 ? ' link ' + (n + 1) : '');
      try {
        const res = UrlFetchApp.fetch(url, { muteHttpExceptions: true, followRedirects: true });
        if (res.getResponseCode() !== 200) throw new Error('HTTP ' + res.getResponseCode());
        const text = res.getContentText();
        if (text.indexOf('BEGIN:VCALENDAR') < 0) throw new Error('not a calendar link');
        parseICal(text).forEach(ev => events.push(Object.assign({ platform: p }, ev, classifyEvent(p, ev))));
      } catch (e) {
        allOk = false;
        errors.push(label + ' (' + e.message + ')');
      }
    }));
    if (anyFeed) applyUnitEvents(ctx.bookings, u, events, allOk, ctx.today, ctx.stamp);
  });
  return errors;
}

// ── Gmail ──

function syncGmail_(ctx) {
  const days = Number(ctx.settings['Gmail look-back days']) || 30;
  const query = BOOKING_MAIL_QUERY + ' newer_than:' + days + 'd';
  const logSh = ctx.ss.getSheetByName(SHEET.LOG);
  const seen = {};
  if (logSh.getLastRow() > 1) {
    logSh.getRange(2, 7, logSh.getLastRow() - 1, 1).getValues().forEach(r => { seen[r[0]] = true; });
  }
  const logRows = [];
  let processed = 0, review = 0;
  const threads = GmailApp.search(query, 0, 200);
  threads.forEach(t => t.getMessages().forEach(m => {
    const id = m.getId();
    if (seen[id]) return;
    const subject = m.getSubject() || '';
    const parsed = parseBookingEmail({ from: m.getFrom(), subject: subject, body: m.getPlainBody(), date: m.getDate() });
    let result;
    if (!parsed) {
      result = 'skipped (not a booking email)';
    } else {
      processed++;
      result = applyEmail(ctx.bookings, parsed, ctx.units, ctx.settings, cur => fxRate_(ctx, cur), ctx.stamp);
      if (/review/i.test(result)) review++;
    }
    logRows.push([m.getDate(), parsed ? parsed.platform : '', subject.slice(0, 200), result,
      parsed && parsed.bookingNo ? "'" + parsed.bookingNo : '', parsed ? (parsed.unit || '') : '', id]);
  }));
  if (logRows.length) logSh.getRange(logSh.getLastRow() + 1, 1, logRows.length, LOG_HEADERS.length).setValues(logRows);
  return { processed: processed, review: review };
}

// ───────────────────────────── Pure logic (tested in test/run-tests.js) ─────────────────────────────

/** One name per line. (Not commas: listing names often contain commas.) */
function splitNames(cell) {
  return String(cell || '').split(/\r?\n/).map(x => x.trim()).filter(x => x.length >= 3);
}

function splitUrls(cell) {
  return String(cell || '').split(/[\s,]+/).map(x => x.trim()).filter(x => /^https?:\/\//i.test(x));
}

function addDays(ymd, n) {
  const p = ymd.split('-').map(Number);
  const d = new Date(Date.UTC(p[0], p[1] - 1, p[2] + n));
  return d.toISOString().slice(0, 10);
}

function daysBetween(a, b) {
  const pa = a.split('-').map(Number), pb = b.split('-').map(Number);
  return Math.round((Date.UTC(pb[0], pb[1] - 1, pb[2]) - Date.UTC(pa[0], pa[1] - 1, pa[2])) / 86400000);
}

function overlaps(a, b) { return a.start < b.end && b.start < a.end; }

function unescapeIcal(s) {
  return String(s).replace(/\\n/gi, '\n').replace(/\\,/g, ',').replace(/\\;/g, ';').replace(/\\\\/g, '\\');
}

function parseICal(text) {
  const lines = String(text).replace(/\r?\n[ \t]/g, '').split(/\r?\n/);
  const events = [];
  let cur = null;
  lines.forEach(line => {
    if (line === 'BEGIN:VEVENT') { cur = {}; return; }
    if (line === 'END:VEVENT') {
      if (cur && cur.start) {
        if (!cur.end || cur.end <= cur.start) cur.end = addDays(cur.start, 1);
        events.push(cur);
      }
      cur = null; return;
    }
    if (!cur) return;
    const i = line.indexOf(':');
    if (i < 0) return;
    const key = line.slice(0, i).split(';')[0].toUpperCase();
    const val = line.slice(i + 1);
    const m = val.match(/^(\d{4})(\d{2})(\d{2})/);
    if (key === 'DTSTART' && m) cur.start = m[1] + '-' + m[2] + '-' + m[3];
    else if (key === 'DTEND' && m) cur.end = m[1] + '-' + m[2] + '-' + m[3];
    else if (key === 'SUMMARY') cur.summary = unescapeIcal(val).trim();
    else if (key === 'DESCRIPTION') cur.description = unescapeIcal(val);
    else if (key === 'UID') cur.uid = val.trim();
  });
  return events;
}

/** Decides whether a calendar event is a real reservation or a block, and pulls any extra details. */
function classifyEvent(platform, ev) {
  const s = String(ev.summary || '').toLowerCase();
  const d = String(ev.description || '');
  const out = { status: 'Confirmed', bookingNo: '', phone: '' };
  if (platform === 'Airbnb') {
    // Airbnb: "Reserved" = guest booking; "Airbnb (Not available)" = blocked or imported from another platform.
    if (s.indexOf('reserved') < 0) out.status = 'Blocked';
    const code = d.match(/details\/([A-Z0-9]{8,12})/i);
    if (code) out.bookingNo = code[1].toUpperCase();
    const ph = d.match(/Last 4 Digits\)?\s*:\s*(\d{4})/i);
    if (ph) out.phone = '***' + ph[1];
  } else if (/\b(blocked|owner|maintenance)\b/.test(s)) {
    out.status = 'Blocked';
  }
  return out;
}

function newBooking_(fields, stamp) {
  const b = {};
  BOOKING_HEADERS.forEach(h => { b[h] = ''; });
  Object.assign(b, fields);
  b['Last updated'] = stamp;
  b._dirty = true;
  return b;
}

function touch_(b, stamp) { b['Last updated'] = stamp; b._dirty = true; }

function addSource_(b, src) {
  const parts = String(b['Source'] || '').split('+').map(s => s.trim()).filter(Boolean);
  if (parts.indexOf(src) < 0) parts.push(src);
  b['Source'] = parts.join(' + ');
}

/**
 * Merges one unit's calendar events (from all platforms) into the bookings list.
 * Each platform's calendar also shows dates imported from the others, so the same stay can
 * appear in several feeds: we keep one row per stay and prefer the platform the email says.
 */
function applyUnitEvents(bookings, unit, events, allFeedsOk, today, stamp) {
  const cutoff = addDays(today, -120);
  events = events.filter(e => e.start && e.end && e.end >= cutoff);
  const real = events.filter(e => e.status !== 'Blocked');
  const blocks = events.filter(e => e.status === 'Blocked' && !real.some(r => overlaps(r, e)));
  const unitRows = bookings.filter(b => b['Unit'] === unit.unit);
  const used = [];

  const groups = {};
  real.forEach(e => { const k = e.start + '|' + e.end; (groups[k] = groups[k] || []).push(e); });

  Object.keys(groups).forEach(k => {
    const g = groups[k];
    const uids = g.map(e => e.uid).filter(Boolean);
    let row = unitRows.find(b => used.indexOf(b) < 0 && b['Calendar UID'] && uids.indexOf(b['Calendar UID']) >= 0)
      || unitRows.find(b => used.indexOf(b) < 0 && b['Check-in'] === g[0].start &&
        b['Status'] !== 'Cancelled' && b['Status'] !== 'Blocked');

    const emailConfirmed = row && /Email|Manual/.test(String(row['Source'])) && row['Platform'];
    let platform;
    if (emailConfirmed) platform = row['Platform'];
    else if (g.some(e => e.platform === 'Airbnb')) platform = 'Airbnb';
    else if (row && g.some(e => e.platform === row['Platform'])) platform = row['Platform'];
    else platform = g[0].platform;
    const best = g.find(e => e.platform === platform) || g[0];

    if (!row) {
      row = newBooking_({
        'Platform': platform, 'Booking #': best.bookingNo || '', 'Unit': unit.unit, 'Guest': PENDING_GUEST,
        'Phone': best.phone || '', 'Check-in': best.start, 'Check-out': best.end, 'Currency': '',
        'Cleaning MYR': unit.cleaning || '', 'Status': 'Confirmed', 'Cleaning status': 'Pending',
        'Source': 'iCal', 'Calendar UID': best.uid || ''
      }, stamp);
      bookings.push(row);
      unitRows.push(row);
    } else {
      let changed = false;
      const set = (h, v) => { if (v !== '' && v != null && row[h] !== v) { row[h] = v; changed = true; } };
      set('Check-in', best.start);
      set('Check-out', best.end);
      if (!emailConfirmed) set('Platform', platform);
      if (!row['Booking #']) set('Booking #', best.bookingNo);
      if (!row['Phone']) set('Phone', best.phone);
      if (!row['Calendar UID']) set('Calendar UID', best.uid);
      if (row['Status'] === 'Cancelled?' || row['Status'] === '') set('Status', 'Confirmed');
      if (String(row['Source']).indexOf('iCal') < 0) { addSource_(row, 'iCal'); changed = true; }
      if (changed) touch_(row, stamp);
    }
    used.push(row);
  });

  blocks.forEach(e => {
    let row = unitRows.find(b => used.indexOf(b) < 0 && b['Status'] === 'Blocked' &&
      ((e.uid && b['Calendar UID'] === e.uid) || b['Check-in'] === e.start));
    if (!row) {
      row = newBooking_({
        'Platform': e.platform, 'Unit': unit.unit, 'Guest': '(blocked)', 'Check-in': e.start, 'Check-out': e.end,
        'Status': 'Blocked', 'Source': 'iCal', 'Calendar UID': e.uid || '', 'Notes': e.summary || ''
      }, stamp);
      bookings.push(row);
      unitRows.push(row);
    } else if (row['Check-in'] !== e.start || row['Check-out'] !== e.end) {
      row['Check-in'] = e.start; row['Check-out'] = e.end; touch_(row, stamp);
    }
    used.push(row);
  });

  // Upcoming stays that disappeared from every calendar were probably cancelled.
  if (allFeedsOk) {
    unitRows.forEach(b => {
      if (used.indexOf(b) >= 0 || String(b['Source']).indexOf('iCal') < 0 || !b['Check-out'] || b['Check-out'] < today) return;
      if (b['Status'] === 'Confirmed') { b['Status'] = 'Cancelled?'; touch_(b, stamp); }
      else if (b['Status'] === 'Blocked') { b['Status'] = 'Cancelled'; touch_(b, stamp); }
    });
  }
}

// ── Email parsing ──

const MONTHS = { jan: 1, feb: 2, mar: 3, apr: 4, may: 5, jun: 6, jul: 7, aug: 8, sep: 9, oct: 10, nov: 11, dec: 12 };
const MONTH_RE = '(January|February|March|April|May|June|July|August|September|October|November|December|' +
  'Jan|Feb|Mar|Apr|Jun|Jul|Aug|Sept|Sep|Oct|Nov|Dec)\\.?';

const CURRENCY_TOKENS = [
  ['US$', 'USD'], ['S$', 'SGD'], ['HK$', 'HKD'], ['NT$', 'TWD'], ['A$', 'AUD'], ['CN¥', 'CNY'], ['RMB', 'CNY'],
  ['MYR', 'MYR'], ['RM', 'MYR'], ['USD', 'USD'], ['SGD', 'SGD'], ['EUR', 'EUR'], ['GBP', 'GBP'], ['CNY', 'CNY'],
  ['HKD', 'HKD'], ['TWD', 'TWD'], ['KRW', 'KRW'], ['JPY', 'JPY'], ['THB', 'THB'], ['IDR', 'IDR'], ['PHP', 'PHP'],
  ['VND', 'VND'], ['AUD', 'AUD'], ['INR', 'INR'], ['Rp', 'IDR'], ['€', 'EUR'], ['£', 'GBP'], ['¥', 'CNY'],
  ['₩', 'KRW'], ['฿', 'THB'], ['₱', 'PHP'], ['₫', 'VND'], ['₹', 'INR'], ['$', 'USD']
];

function escRe_(s) { return s.replace(/[.*+?^${}()|[\]\\]/g, '\\$&'); }

const CUR_ALT = CURRENCY_TOKENS.map(t => escRe_(t[0])).join('|');
const AMOUNT_BEFORE_RE = new RegExp('(' + CUR_ALT + ')\\s?(\\d[\\d,]*(?:\\.\\d{1,2})?)');
const AMOUNT_AFTER_RE = new RegExp('(\\d[\\d,]*(?:\\.\\d{1,2})?)\\s?(MYR|USD|SGD|EUR|GBP|CNY|RMB|HKD|TWD|KRW|JPY|THB|IDR|PHP|VND|AUD|INR)\\b');

function currencyCode_(token) {
  const t = CURRENCY_TOKENS.find(x => x[0] === token);
  return t ? t[1] : token.toUpperCase();
}

/** Finds the first money amount in a piece of text. */
function findAmount(text) {
  const a = text.match(AMOUNT_BEFORE_RE);
  const b = text.match(AMOUNT_AFTER_RE);
  let cur, num;
  if (a && (!b || a.index <= b.index)) { cur = currencyCode_(a[1]); num = a[2]; }
  else if (b) { cur = currencyCode_(b[2]); num = b[1]; }
  else return null;
  const amount = Number(num.replace(/,/g, ''));
  return isNaN(amount) ? null : { currency: cur, amount: amount };
}

function pad2_(n) { return (n < 10 ? '0' : '') + n; }

/** Finds the first date in text. Missing year → the year that puts the date nearest to refYmd. */
function parseLooseDate(text, refYmd) {
  const cands = [];
  let m;
  const iso = /(\d{4})[-\/.](\d{1,2})[-\/.](\d{1,2})/;
  if ((m = text.match(iso))) cands.push({ i: m.index, y: +m[1], mo: +m[2], d: +m[3] });
  const dmy = new RegExp('\\b(\\d{1,2})(?:st|nd|rd|th)?\\s+' + MONTH_RE + ',?\\s*(\\d{4})?', 'i');
  if ((m = text.match(dmy))) cands.push({ i: m.index, y: m[3] ? +m[3] : 0, mo: MONTHS[m[2].slice(0, 3).toLowerCase()], d: +m[1] });
  const mdy = new RegExp('\\b' + MONTH_RE + '\\s+(\\d{1,2})(?:st|nd|rd|th)?\\b,?\\s*(\\d{4})?', 'i');
  if ((m = text.match(mdy))) cands.push({ i: m.index, y: m[3] ? +m[3] : 0, mo: MONTHS[m[1].slice(0, 3).toLowerCase()], d: +m[2] });
  const slash = /\b(\d{1,2})\/(\d{1,2})\/(\d{4})\b/; // Malaysian style: day/month/year
  if ((m = text.match(slash))) cands.push({ i: m.index, y: +m[3], mo: +m[2], d: +m[1] });
  if (!cands.length) return null;
  cands.sort((a, b) => a.i - b.i);
  const c = cands[0];
  if (!c.mo || c.d < 1 || c.d > 31 || c.mo > 12) return null;
  let y = c.y;
  if (!y) {
    const ry = Number(refYmd.slice(0, 4));
    let best = null;
    [ry - 1, ry, ry + 1].forEach(yy => {
      const s = yy + '-' + pad2_(c.mo) + '-' + pad2_(c.d);
      const dist = Math.abs(daysBetween(refYmd, s));
      if (!best || dist < best.dist) best = { s: s, dist: dist };
    });
    return best.s;
  }
  return y + '-' + pad2_(c.mo) + '-' + pad2_(c.d);
}

function labelledText_(text, labelRe, len) {
  const m = text.match(labelRe);
  return m ? text.substr(m.index + m[0].length, len || 80) : '';
}

function ymd_(d) {
  if (typeof d === 'string') return d.slice(0, 10);
  return d.getFullYear() + '-' + pad2_(d.getMonth() + 1) + '-' + pad2_(d.getDate());
}

/**
 * Reads a booking email from Airbnb, Booking.com, Agoda or Trip.com.
 * Returns null if it doesn't look like a booking / cancellation email.
 */
function parseBookingEmail(msg) {
  const from = String(msg.from || '').toLowerCase();
  const subject = String(msg.subject || '');
  const body = String(msg.body || '').replace(/ /g, ' ').replace(/[ \t]+/g, ' ');
  const all = subject + '\n' + body;
  const ref = ymd_(msg.date || new Date());

  let platform = null;
  if (/airbnb\./.test(from)) platform = 'Airbnb';
  else if (/booking\.com/.test(from)) platform = 'Booking.com';
  else if (/agoda\./.test(from)) platform = 'Agoda';
  else if (/(trip\.com|ctrip\.)/.test(from)) platform = 'Trip.com';
  if (!platform) return null;

  const isCancel = /cancel/i.test(subject);
  const isBookingSubject = /(reservation|booking|confirmed|new order|order|cancel|reserv)/i.test(subject);
  if (!isBookingSubject) return null;
  if (/(review|payout|payment sent|invoice|statement|newsletter|promotion|tips)/i.test(subject) && !isCancel) return null;

  const r = { platform: platform, type: isCancel ? 'cancel' : (/(alter|change|modif|updated)/i.test(subject) ? 'change' : 'new'),
    bookingNo: '', guest: '', checkIn: '', checkOut: '', currency: '', amount: '', commission: null, pax: '', text: all };

  // Booking number
  let m;
  if (platform === 'Airbnb' && (m = all.match(/\b(HM[A-Z0-9]{6,10})\b/))) r.bookingNo = m[1];
  if (!r.bookingNo && (m = all.match(/(?:booking|reservation|confirmation|order)\s*(?:number|no\.?|id|code|#)\s*[:#]?\s*([A-Z0-9-]{6,20})/i))) r.bookingNo = m[1];
  if (!r.bookingNo && platform === 'Booking.com' && (m = subject.match(/\b(\d{9,11})\b/))) r.bookingNo = m[1];

  // Guest name
  if (platform === 'Airbnb' && (m = subject.match(/(?:confirmed|request|inquiry)\s*[-–:]\s*(.+?)\s+(?:arrives|is arriving|wants)/i))) r.guest = m[1];
  if (!r.guest && (m = body.match(/(?:guest name|name of guest|booker name|booked by|lead guest|customer name|guest)\s*[:\-]\s*([^\n]{2,60})/i))) r.guest = m[1];
  r.guest = r.guest.replace(/\s{2,}.*/, '').replace(/[|•].*$/, '').trim();

  // Dates
  const ciText = labelledText_(all, /(check[\s-]?in(?:\s*date)?|arrival(?:\s*date)?)\s*[:\-]?/i, 90);
  const coText = labelledText_(all, /(check[\s-]?out(?:\s*date)?|departure(?:\s*date)?)\s*[:\-]?/i, 90);
  r.checkIn = ciText ? parseLooseDate(ciText, ref) || '' : '';
  r.checkOut = coText ? parseLooseDate(coText, r.checkIn || ref) || '' : '';
  if (!r.checkIn && platform === 'Booking.com') r.checkIn = parseLooseDate(subject, ref) || '';
  if (!r.checkIn) { // e.g. "Dec 1 – 3" or "1–3 Dec 2026"
    const range = all.match(new RegExp(MONTH_RE + '\\s+(\\d{1,2})\\s*[–-]\\s*(?:' + MONTH_RE + '\\s+)?(\\d{1,2})', 'i'));
    if (range) {
      r.checkIn = parseLooseDate(range[1] + ' ' + range[2], ref) || '';
      r.checkOut = parseLooseDate((range[3] || range[1]) + ' ' + range[4], r.checkIn || ref) || '';
    }
  }
  if (r.checkIn && r.checkOut && r.checkOut <= r.checkIn) r.checkOut = addDays(r.checkOut, 365);
  if (r.checkIn && r.checkOut && daysBetween(r.checkIn, r.checkOut) > 120) r.checkOut = '';

  // Amount — the label order matters: payout first, then totals.
  const labels = [/you(?:'ll)? earn/i, /(?:total |your )?payout/i, /amount (?:payable|due) to (?:you|property|hotel)/i,
    /net (?:rate|amount|price)/i, /total (?:price|amount|room price|charge)/i, /\btotal\b/i, /\bprice\b/i, /\bamount\b/i];
  for (let i = 0; i < labels.length && r.amount === ''; i++) {
    const seg = labelledText_(all, labels[i], 70);
    const a = seg && findAmount(seg);
    if (a) { r.currency = a.currency; r.amount = a.amount; r.amountLabel = String(labels[i]); }
  }
  const cseg = labelledText_(all, /commission/i, 60);
  const c = cseg && findAmount(cseg);
  if (c) r.commission = c.amount;

  if ((m = body.match(/(\d{1,2})\s+(?:guests?|adults?|persons?|pax)\b/i))) r.pax = Number(m[1]);

  if (!r.bookingNo && !r.checkIn) return null;
  return r;
}

/** Lowercase, and turn every symbol (• | – , . etc.) into a space, so small formatting differences don't matter. */
function normText(s) {
  return ' ' + String(s || '').toLowerCase().replace(/[^\p{L}\p{N}]+/gu, ' ').trim() + ' ';
}

/**
 * Finds which unit an email is about. The platform's own listing-name column wins over the
 * general "Email match words"; among matches, the longest name wins.
 */
function matchUnit(units, text, platform) {
  const t = normText(text);
  let best = null;
  units.forEach(u => {
    const cands = [];
    ((u.platformWords && u.platformWords[platform]) || []).forEach(w => cands.push({ w: w, bonus: 100000 }));
    (u.matchWords || []).forEach(w => cands.push({ w: w, bonus: 0 }));
    if (u.unit.length >= 4) cands.push({ w: u.unit, bonus: 0 });
    cands.forEach(c => {
      const w = normText(c.w);
      if (w.trim() && t.indexOf(w) >= 0) {
        const score = c.bonus + w.length;
        if (!best || score > best.score) best = { unit: u, score: score };
      }
    });
  });
  return best ? best.unit : null;
}

/** Puts a parsed email into the bookings list. Returns a short result for the Email Log. */
function applyEmail(bookings, p, units, settings, fxFn, stamp) {
  const u = matchUnit(units, p.text, p.platform);
  p.unit = u ? u.unit : '';
  let row = null;
  if (p.bookingNo) row = bookings.find(b => String(b['Booking #']) === String(p.bookingNo) && b['Platform'] === p.platform);
  if (!row && p.bookingNo) row = bookings.find(b => String(b['Booking #']) === String(p.bookingNo));
  if (!row && u && p.checkIn) {
    row = bookings.find(b => b['Unit'] === u.unit && b['Check-in'] === p.checkIn &&
      b['Status'] !== 'Cancelled' && b['Status'] !== 'Blocked');
  }

  if (p.type === 'cancel') {
    if (!row) return 'needs review: cancellation for a booking not in the sheet';
    row['Status'] = 'Cancelled';
    addSource_(row, 'Email');
    touch_(row, stamp);
    return 'cancelled';
  }

  const isNew = !row;
  if (!row) {
    if (!p.checkIn) return 'needs review: no dates found';
    row = newBooking_({ 'Status': 'Confirmed', 'Cleaning status': 'Pending' }, stamp);
    bookings.push(row);
  }
  const fill = (h, v) => { if (v !== '' && v != null && (row[h] === '' || row[h] == null)) row[h] = v; };

  row['Platform'] = p.platform;
  fill('Booking #', p.bookingNo);
  fill('Unit', p.unit);
  if (p.guest && (!row['Guest'] || row['Guest'] === PENDING_GUEST)) row['Guest'] = p.guest;
  fill('Pax', p.pax);
  if (p.checkIn) row['Check-in'] = p.checkIn;
  if (p.checkOut) row['Check-out'] = p.checkOut;
  if (row['Amount received'] === '' && p.amount !== '') {
    row['Currency'] = p.currency;
    row['Amount received'] = p.amount;
    const rate = p.currency === 'MYR' ? 1 : fxFn(p.currency);
    if (row['FX rate'] === '' && rate) row['FX rate'] = rate;
    if (row['Commission MYR'] === '' && rate) {
      if (p.commission != null) row['Commission MYR'] = round2(p.commission * rate);
      else {
        const pct = Number(settings['Default commission % - ' + p.platform]) || 0;
        row['Commission MYR'] = round2(p.amount * rate * pct / 100);
      }
    }
  }
  if (u) fill('Cleaning MYR', u.cleaning || '');
  if (row['Status'] === 'Cancelled?' || !row['Status']) row['Status'] = 'Confirmed';
  addSource_(row, 'Email');
  touch_(row, stamp);

  const missing = [];
  if (!row['Unit']) missing.push('unit (add a match word in Units)');
  if (!row['Check-out']) missing.push('check-out');
  if (row['Amount received'] === '') missing.push('amount');
  return (isNew ? 'added' : 'updated') + (missing.length ? ' — needs review: ' + missing.join(', ') : '');
}

function round2(n) { return Math.round(n * 100) / 100; }

// ── Money helpers shared by the report and dashboard ──

function bookingMoney(b) {
  const amt = Number(b['Amount received']);
  const rate = Number(b['FX rate']) || (b['Currency'] === 'MYR' ? 1 : 0);
  const gross = (b['Amount received'] !== '' && rate) ? round2(amt * rate) : 0;
  const comm = Number(b['Commission MYR']) || 0;
  const clean = Number(b['Cleaning MYR']) || 0;
  return { gross: gross, commission: comm, cleaning: clean, net: round2(gross - comm - clean),
    currency: b['Currency'] || '', received: b['Amount received'] === '' ? 0 : amt };
}

/** Monthly numbers. Stays crossing month-end are split by nights. */
function computeReport(month, bookings, units, expenses) {
  const start = month + '-01';
  const y = Number(month.slice(0, 4)), mo = Number(month.slice(5, 7));
  const end = (mo === 12 ? (y + 1) + '-01' : y + '-' + pad2_(mo + 1)) + '-01';
  const days = daysBetween(start, end);
  const active = units.filter(u => u.active);
  const rep = {
    month: month, days: days, units: active.length, availableNights: active.length * days,
    bookings: 0, nights: 0, blockedNights: 0, gross: 0, commission: 0, cleaning: 0, net: 0,
    expenses: 0, ownerNet: 0, occupancy: 0, adr: 0, pendingAmounts: 0,
    platforms: {}, unitRows: {}, expenseRows: [], cancelled: 0
  };
  PLATFORMS.concat(['Direct']).forEach(p => {
    rep.platforms[p] = { bookings: 0, nights: 0, gross: 0, commission: 0, net: 0, received: {} };
  });
  active.forEach(u => { rep.unitRows[u.unit] = { nights: 0, gross: 0, commission: 0, cleaning: 0, expenses: 0, net: 0 }; });

  bookings.forEach(b => {
    if (!b['Check-in'] || !b['Check-out']) return;
    const s = b['Check-in'] > start ? b['Check-in'] : start;
    const e = b['Check-out'] < end ? b['Check-out'] : end;
    const n = daysBetween(s, e);
    if (n <= 0) return;
    if (b['Status'] === 'Cancelled') { if (b['Check-in'] >= start && b['Check-in'] < end) rep.cancelled++; return; }
    if (b['Status'] === 'Blocked') { rep.blockedNights += n; return; }
    const total = daysBetween(b['Check-in'], b['Check-out']) || 1;
    const f = n / total;
    const money = bookingMoney(b);
    const plat = rep.platforms[b['Platform']] || (rep.platforms[b['Platform']] =
      { bookings: 0, nights: 0, gross: 0, commission: 0, net: 0, received: {} });
    const startsHere = b['Check-in'] >= start;
    if (startsHere) { rep.bookings++; plat.bookings++; }
    rep.nights += n; plat.nights += n;
    rep.gross += money.gross * f; plat.gross += money.gross * f;
    rep.commission += money.commission * f; plat.commission += money.commission * f;
    rep.cleaning += money.cleaning * f;
    plat.net += (money.gross - money.commission) * f;
    if (money.currency) plat.received[money.currency] = (plat.received[money.currency] || 0) + money.received * f;
    if (b['Amount received'] === '') rep.pendingAmounts++;
    const ur = rep.unitRows[b['Unit']] || (rep.unitRows[b['Unit'] || '(no unit)'] =
      { nights: 0, gross: 0, commission: 0, cleaning: 0, expenses: 0, net: 0 });
    ur.nights += n; ur.gross += money.gross * f; ur.commission += money.commission * f; ur.cleaning += money.cleaning * f;
  });

  expenses.forEach(x => {
    if (x.date >= start && x.date < end) {
      rep.expenses += x.amount;
      rep.expenseRows.push(x);
      if (x.unit && rep.unitRows[x.unit]) rep.unitRows[x.unit].expenses += x.amount;
    }
  });

  Object.keys(rep.unitRows).forEach(k => {
    const r = rep.unitRows[k];
    r.net = round2(r.gross - r.commission - r.cleaning - r.expenses);
    r.occupancy = days ? r.nights / days : 0;
    ['gross', 'commission', 'cleaning'].forEach(f => { r[f] = round2(r[f]); });
  });
  Object.keys(rep.platforms).forEach(k => {
    const p = rep.platforms[k];
    ['gross', 'commission', 'net'].forEach(f => { p[f] = round2(p[f]); });
    Object.keys(p.received).forEach(c => { p.received[c] = round2(p.received[c]); });
  });
  rep.gross = round2(rep.gross); rep.commission = round2(rep.commission); rep.cleaning = round2(rep.cleaning);
  rep.expenses = round2(rep.expenses);
  rep.net = round2(rep.gross - rep.commission);
  rep.ownerNet = round2(rep.gross - rep.commission - rep.cleaning - rep.expenses);
  rep.occupancy = rep.availableNights ? rep.nights / rep.availableNights : 0;
  rep.adr = rep.nights ? round2(rep.gross / rep.nights) : 0;
  rep.expenseRows.sort((a, b) => a.date < b.date ? -1 : 1);
  return rep;
}

// ───────────────────────────── Tabs: Today & Calendar ─────────────────────────────

function buildTodaySheet_(ctx) {
  const sh = ctx.ss.getSheetByName(SHEET.TODAY);
  sh.clear();
  const today = ctx.today, tomorrow = addDays(today, 1);
  const live = ctx.bookings.filter(b => b['Status'] === 'Confirmed' || b['Status'] === 'Cancelled?');
  const cols = ['Unit', 'Guest', 'Platform', 'Booking #', 'Phone', 'Pax', 'Check-in', 'Check-out', 'Nights', 'Received', 'Cleaning', 'Notes'];
  const toRow = b => [b['Unit'], b['Guest'], b['Platform'], b['Booking #'], b['Phone'], b['Pax'], b['Check-in'], b['Check-out'],
    b['Check-in'] && b['Check-out'] ? daysBetween(b['Check-in'], b['Check-out']) : '',
    b['Amount received'] !== '' ? b['Currency'] + ' ' + Number(b['Amount received']).toLocaleString() : '',
    b['Cleaning status'], b['Notes']];
  const sections = [
    ['🟢 Check-ins today (' + today + ')', live.filter(b => b['Check-in'] === today)],
    ['🔴 Check-outs today', live.filter(b => b['Check-out'] === today)],
    ['🟢 Check-ins tomorrow', live.filter(b => b['Check-in'] === tomorrow)],
    ['🔴 Check-outs tomorrow', live.filter(b => b['Check-out'] === tomorrow)],
    ['🛏️ Staying tonight', live.filter(b => b['Check-in'] <= today && b['Check-out'] > today)],
    ['⚠️ Needs attention (details missing or possibly cancelled)', ctx.bookings.filter(b =>
      b['Check-out'] >= today && b['Status'] !== 'Cancelled' && b['Status'] !== 'Blocked' &&
      (b['Guest'] === PENDING_GUEST || !b['Unit'] || b['Status'] === 'Cancelled?' || b['Amount received'] === ''))]
  ];
  let r = 1;
  sh.getRange(r, 1).setValue('Today — updated ' + ctx.stamp).setFontSize(14).setFontWeight('bold');
  r += 2;
  sections.forEach(sec => {
    sh.getRange(r, 1).setValue(sec[0] + '  ·  ' + sec[1].length).setFontWeight('bold').setFontSize(12);
    r++;
    sh.getRange(r, 1, 1, cols.length).setValues([cols]).setFontWeight('bold').setBackground('#eef0f4');
    r++;
    const rows = sec[1].sort((a, b) => a['Unit'] < b['Unit'] ? -1 : 1).map(toRow);
    if (rows.length) {
      sh.getRange(r, 1, rows.length, cols.length).setValues(rows);
      sh.getRange(r, 3, rows.length, 1).setBackgrounds(sec[1].map(b => [PLATFORM_COLORS[b['Platform']] || '#ffffff']));
      r += rows.length;
    } else {
      sh.getRange(r, 1).setValue('—').setFontColor('#9aa0a6');
      r++;
    }
    r++;
  });
  sh.setColumnWidth(2, 170); sh.setColumnWidth(12, 240);
}

function buildCalendarSheet_(ctx) {
  const sh = ctx.ss.getSheetByName(SHEET.CALENDAR);
  sh.clear();
  const DAYS = 45;
  const start = addDays(ctx.today, -3);
  const dates = [];
  for (let i = 0; i < DAYS; i++) dates.push(addDays(start, i));
  const units = ctx.units.filter(u => u.active);
  const wd = ['Sun', 'Mon', 'Tue', 'Wed', 'Thu', 'Fri', 'Sat'];
  const header = ['Unit'].concat(dates.map(d => {
    const dt = new Date(Date.UTC(+d.slice(0, 4), +d.slice(5, 7) - 1, +d.slice(8, 10)));
    return wd[dt.getUTCDay()] + '\n' + Number(d.slice(8, 10)) + '/' + Number(d.slice(5, 7));
  }));
  const values = [header], bgs = [header.map((_, i) => i && dates[i - 1] === ctx.today ? '#fff3b0' : '#eef0f4')];
  units.forEach(u => {
    const rowV = [u.unit], rowB = ['#ffffff'];
    const stays = ctx.bookings.filter(b => b['Unit'] === u.unit && b['Status'] !== 'Cancelled' && b['Check-in'] && b['Check-out']);
    dates.forEach(d => {
      const b = stays.find(s => s['Check-in'] <= d && s['Check-out'] > d);
      if (!b) { rowV.push(''); rowB.push(d === ctx.today ? '#fffbe0' : '#ffffff'); return; }
      const blocked = b['Status'] === 'Blocked';
      const label = blocked ? '—' : (b['Check-in'] === d || d === dates[0]
        ? (PLATFORM_SHORT[b['Platform']] || '') + ' ' + String(b['Guest'] === PENDING_GUEST ? '' : b['Guest']).split(' ')[0]
        : '');
      rowV.push(label);
      rowB.push(blocked ? PLATFORM_COLORS.Blocked : (PLATFORM_COLORS[b['Platform']] || '#e8eaed'));
    });
    values.push(rowV); bgs.push(rowB);
  });
  const rng = sh.getRange(1, 1, values.length, values[0].length);
  rng.setValues(values).setBackgrounds(bgs).setFontSize(9).setVerticalAlignment('middle');
  sh.getRange(1, 1, 1, values[0].length).setFontWeight('bold').setWrap(true).setHorizontalAlignment('center');
  sh.getRange(1, 1, values.length, 1).setFontWeight('bold');
  sh.setColumnWidth(1, 110);
  sh.setColumnWidths(2, DAYS, 58);
  sh.setFrozenRows(1); sh.setFrozenColumns(1);
  const legendRow = values.length + 2;
  const legend = [['Legend', 'AB Airbnb', 'BK Booking.com', 'AG Agoda', 'TC Trip.com', 'DR Direct', '— Blocked']];
  sh.getRange(legendRow, 1, 1, 7).setValues(legend)
    .setBackgrounds([['#ffffff', PLATFORM_COLORS.Airbnb, PLATFORM_COLORS['Booking.com'], PLATFORM_COLORS.Agoda,
      PLATFORM_COLORS['Trip.com'], PLATFORM_COLORS.Direct, PLATFORM_COLORS.Blocked]]);
}

// ───────────────────────────── Monthly report ─────────────────────────────

function previousMonth_(tz) {
  const d = new Date();
  d.setDate(1); d.setMonth(d.getMonth() - 1);
  return Utilities.formatDate(d, tz || Session.getScriptTimeZone(), 'yyyy-MM');
}

function askMonth_() {
  const ui = SpreadsheetApp.getUi();
  const def = previousMonth_();
  const res = ui.prompt('Monthly report', 'Which month? (YYYY-MM, e.g. ' + def + ')\nLeave blank for ' + def + '.', ui.ButtonSet.OK_CANCEL);
  if (res.getSelectedButton() !== ui.Button.OK) return null;
  const v = res.getResponseText().trim() || def;
  if (!/^\d{4}-\d{2}$/.test(v)) { ui.alert('Please type the month like ' + def); return null; }
  return v;
}

function menuBuildReport() {
  const month = askMonth_();
  if (month) { buildMonthlyReport(month); getSS_().getSheetByName(SHEET.REPORT).activate(); }
}

function menuEmailReport() {
  const month = askMonth_();
  if (!month) return;
  const sent = emailMonthlyReport(month);
  SpreadsheetApp.getUi().alert(sent ? 'Report for ' + month + ' emailed to ' + sent : 'Fill in "Owner email" in the Settings tab first.');
}

function autoMonthlyReport() {
  emailMonthlyReport(previousMonth_());
}

function monthLabel_(month) {
  const names = ['January', 'February', 'March', 'April', 'May', 'June', 'July', 'August', 'September', 'October', 'November', 'December'];
  return names[Number(month.slice(5, 7)) - 1] + ' ' + month.slice(0, 4);
}

function receivedText_(obj) {
  return Object.keys(obj).filter(c => obj[c]).map(c => c + ' ' + obj[c].toLocaleString('en-US', { maximumFractionDigits: 2 })).join(', ');
}

function buildMonthlyReport(month) {
  const ctx = loadContext_();
  const rep = computeReport(month, ctx.bookings, ctx.units, ctx.expenses);
  const sh = ctx.ss.getSheetByName(SHEET.REPORT);
  sh.clear();
  sh.clearFormats();
  let r = 1;
  const put = (rows, opts) => {
    if (!rows.length) return;
    const width = Math.max.apply(null, rows.map(x => x.length));
    const norm = rows.map(x => x.concat(new Array(width - x.length).fill('')));
    const rng = sh.getRange(r, 1, norm.length, width);
    rng.setValues(norm);
    if (opts && opts.header) sh.getRange(r, 1, 1, width).setFontWeight('bold').setBackground('#1d2433').setFontColor('#ffffff');
    if (opts && opts.boldLast) sh.getRange(r + norm.length - 1, 1, 1, width).setFontWeight('bold').setBackground('#eef0f4');
    r += norm.length;
  };

  sh.getRange(r, 1).setValue('Monthly Owner Report — ' + monthLabel_(month)).setFontSize(16).setFontWeight('bold'); r++;
  sh.getRange(r, 1).setValue('Generated ' + ctx.stamp + '  ·  ' + rep.units + ' active units  ·  amounts in MYR')
    .setFontColor('#6b7385'); r += 2;

  put([
    ['Summary', 'Value'],
    ['Bookings (check-in this month)', rep.bookings],
    ['Nights sold', rep.nights],
    ['Available nights', rep.availableNights],
    ['Occupancy', rep.occupancy],
    ['Average nightly rate (MYR)', rep.adr],
    ['Gross revenue (MYR)', rep.gross],
    ['Platform commission (MYR)', -rep.commission],
    ['Cleaning fees (MYR)', -rep.cleaning],
    ['Other expenses (MYR)', -rep.expenses],
    ['NET INCOME TO OWNER (MYR)', rep.ownerNet]
  ], { header: true, boldLast: true });
  sh.getRange(r - 7, 2).setNumberFormat('0.0%');
  sh.getRange(r - 6, 2, 6, 1).setNumberFormat('#,##0.00;[Red]-#,##0.00');
  r++;

  const pRows = [['Platform', 'Bookings', 'Nights', 'Received (original currency)', 'Gross MYR', 'Commission MYR', 'Net MYR']];
  Object.keys(rep.platforms).forEach(p => {
    const x = rep.platforms[p];
    if (!x.nights && !x.bookings) return;
    pRows.push([p, x.bookings, x.nights, receivedText_(x.received) || '—', x.gross, -x.commission, x.net]);
  });
  pRows.push(['Total', rep.bookings, rep.nights, '', rep.gross, -rep.commission, rep.net]);
  const pStart = r;
  put(pRows, { header: true, boldLast: true });
  sh.getRange(pStart + 1, 5, pRows.length - 1, 3).setNumberFormat('#,##0.00;[Red]-#,##0.00');
  r++;

  const uRows = [['Unit', 'Nights', 'Occupancy', 'Gross MYR', 'Commission', 'Cleaning', 'Expenses', 'Net MYR']];
  Object.keys(rep.unitRows).sort().forEach(k => {
    const x = rep.unitRows[k];
    uRows.push([k, x.nights, x.occupancy, x.gross, -x.commission, -x.cleaning, -x.expenses, x.net]);
  });
  const uStart = r;
  put(uRows, { header: true });
  if (uRows.length > 1) {
    sh.getRange(uStart + 1, 3, uRows.length - 1, 1).setNumberFormat('0%');
    sh.getRange(uStart + 1, 4, uRows.length - 1, 5).setNumberFormat('#,##0.00;[Red]-#,##0.00');
  }
  r++;

  const eRows = [['Expense date', 'Unit', 'Category', 'Description', 'Amount MYR']];
  rep.expenseRows.forEach(x => eRows.push([x.date, x.unit, x.category, x.description, x.amount]));
  eRows.push(['Total expenses', '', '', '', rep.expenses]);
  const eStart = r;
  put(eRows, { header: true, boldLast: true });
  sh.getRange(eStart + 1, 5, eRows.length - 1, 1).setNumberFormat('#,##0.00');
  r++;

  const notes = [];
  if (rep.pendingAmounts) notes.push('⚠️ ' + rep.pendingAmounts + ' stay(s) have no amount yet — fill them in the Bookings tab for an exact total.');
  if (rep.cancelled) notes.push(rep.cancelled + ' booking(s) were cancelled this month.');
  notes.push('Stays that cross into the next month are split by nights.');
  notes.forEach(n => { sh.getRange(r, 1).setValue(n).setFontColor('#6b7385'); r++; });

  sh.setColumnWidth(1, 260); sh.setColumnWidths(2, 7, 130); sh.setColumnWidth(4, 230);
  return rep;
}

function emailMonthlyReport(month) {
  const ss = getSS_();
  const settings = loadSettings_(ss);
  const to = String(settings['Owner email'] || '').trim();
  if (!to) return '';
  const rep = buildMonthlyReport(month);
  SpreadsheetApp.flush();
  const sh = ss.getSheetByName(SHEET.REPORT);
  const url = 'https://docs.google.com/spreadsheets/d/' + ss.getId() + '/export?format=pdf&gid=' + sh.getSheetId() +
    '&portrait=true&fitw=true&gridlines=false&printtitle=false&sheetnames=false';
  const pdf = UrlFetchApp.fetch(url, { headers: { Authorization: 'Bearer ' + ScriptApp.getOAuthToken() } })
    .getBlob().setName('Owner report ' + month + '.pdf');
  const dash = String(settings['Dashboard URL'] || '');
  const fmt = n => 'MYR ' + Number(n).toLocaleString('en-US', { minimumFractionDigits: 2, maximumFractionDigits: 2 });
  const body = 'Monthly report — ' + monthLabel_(month) + '\n\n' +
    'Occupancy: ' + Math.round(rep.occupancy * 100) + '% (' + rep.nights + ' of ' + rep.availableNights + ' nights)\n' +
    'Gross revenue: ' + fmt(rep.gross) + '\n' +
    'Commission: ' + fmt(rep.commission) + '\n' +
    'Cleaning + expenses: ' + fmt(rep.cleaning + rep.expenses) + '\n' +
    'Net income: ' + fmt(rep.ownerNet) + '\n\n' +
    'Full report attached.' + (dash ? '\nLive dashboard: ' + dash + (dash.indexOf('key=') < 0 ? '?key=' + settings['Dashboard key'] : '') : '');
  const cc = String(settings['Manager email'] || '').trim();
  MailApp.sendEmail({ to: to, cc: cc || undefined, subject: 'Owner report — ' + monthLabel_(month), body: body, attachments: [pdf] });
  return to + (cc ? ' (cc ' + cc + ')' : '');
}

// ───────────────────────────── Web dashboard ─────────────────────────────

function doGet(e) {
  const settings = loadSettings_(getSS_());
  const key = String(settings['Dashboard key'] || '');
  if (!key || !e || !e.parameter || e.parameter.key !== key) {
    return HtmlService.createHtmlOutput('<p style="font-family:sans-serif;padding:24px">Access denied. Ask the host for the full dashboard link.</p>')
      .setTitle('Host Manager');
  }
  const t = HtmlService.createTemplateFromFile('Dashboard');
  t.key = key;
  return t.evaluate().setTitle('Host Manager').addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

function menuShowDashboardLink() {
  const s = loadSettings_(getSS_());
  const url = String(s['Dashboard URL'] || '');
  const msg = url
    ? 'Share this link with your owner/manager (keep it private):\n\n' + url + (url.indexOf('key=') < 0 ? '?key=' + s['Dashboard key'] : '')
    : 'Deploy the web app first (README step 5), then paste its URL into Settings → Dashboard URL.';
  SpreadsheetApp.getUi().alert(msg);
}

/** Called by the dashboard page. */
function getDashboardData(key, month) {
  const ctx = loadContext_();
  if (!key || key !== String(ctx.settings['Dashboard key'])) throw new Error('Access denied');
  month = /^\d{4}-\d{2}$/.test(month || '') ? month : ctx.today.slice(0, 7);
  const from = addDays(ctx.today, -40), to = addDays(ctx.today, 60);
  const strip = b => {
    const o = {};
    BOOKING_HEADERS.forEach(h => { o[h] = (b[h] instanceof Date) ? String(b[h]) : b[h]; });
    o.money = bookingMoney(b);
    return o;
  };
  const near = ctx.bookings.filter(b => b['Check-out'] >= from && b['Check-in'] <= to).map(strip);
  const months = {};
  ctx.bookings.forEach(b => { if (b['Check-in']) months[b['Check-in'].slice(0, 7)] = true; });
  months[ctx.today.slice(0, 7)] = true;
  return {
    today: ctx.today, stamp: ctx.stamp, month: month,
    months: Object.keys(months).sort().reverse(),
    units: ctx.units.filter(u => u.active).map(u => ({ unit: u.unit, name: u.name })),
    bookings: near,
    report: computeReport(month, ctx.bookings, ctx.units, ctx.expenses)
  };
}
