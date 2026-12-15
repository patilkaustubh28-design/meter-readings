/**
 * Meter Readings — Apps Script backend (v2)
 * ------------------------------------------
 * The app itself lives on GitHub Pages. This script is only a small JSON API
 * that reads and writes the Google Sheet. Every request must carry the secret
 * API token (created by setup(), kept in Script Properties).
 *
 * Kept from v1: label-based lookups (rows can move), sheet formulas do the bill
 * maths and the script reads them back after SpreadsheetApp.flush().
 *
 * Reminders: one monthly Google Calendar event per meter, with a pop-up
 * notification, on the day and time you choose in the app's Settings.
 */

const SPREADSHEET_ID = '1L4A4ELVQe3WJunA-pZ2DrLLMXl2iBVaOGoOqwlsEIBQ';
const SETTINGS_SHEET = 'Settings';
const MASTER_LOG_SHEET = 'Reading Log';

// Used only the first time, to create the Settings tab. After that the
// Settings tab (or the app's Settings screen) is the single source of truth.
const DEFAULT_METERS = [
  { key: 'upper', label: 'Upper Meter', tenant: 'Shreya',   whatsapp: '', rate: 10, reminderDay: 1,  reminderTime: '09:00', calcSheet: 'Upper Meter', logSheet: 'Upper Meter Log' },
  { key: 'lower', label: 'Lower Meter', tenant: 'Super 30', whatsapp: '', rate: 10, reminderDay: 10, reminderTime: '09:00', calcSheet: 'Lower Meter', logSheet: 'Lower Meter Log' }
];

const SETTINGS_HEADERS = ['Key', 'Label', 'Tenant', 'WhatsApp (91XXXXXXXXXX)', 'Rate per unit (₹)',
  'Reminder day (1-28)', 'Reminder time (HH:mm)', 'Calc sheet', 'Log sheet', 'Calendar reminder ID'];

// Log sheet columns (1-based)
const LOG = { DATE: 1, TIME: 2, PREV: 3, CUR: 4, UNITS: 5, MSEB_RATE: 6, MSEB_BILL: 7, RATE: 8, BILL: 9, SENT: 10 };
const LOG_COLS = 10;

// Typo guard
const GUARD = { HIGH_X: 3, LOW_X: 0.2, MIN_DAYS: 20, NO_HISTORY_MAX_UNITS: 3000, AVG_OF_LAST: 6 };

// ======================================================================
// One-time setup — run this ONCE from the editor (select setup, click Run)
// ======================================================================

function setup() {
  const props = PropertiesService.getScriptProperties();
  let token = props.getProperty('API_TOKEN');
  if (!token) {
    token = Utilities.getUuid().replace(/-/g, '');
    props.setProperty('API_TOKEN', token);
  }
  const ss = getSS_();
  ensureSettingsSheet_(ss);
  const meters = readSettings_(ss);
  meters.forEach(function (m) {
    const log = ss.getSheetByName(m.logSheet);
    if (log) ensureLogColumns_(log);
    m.seriesId = syncReminder_(m);
    writeSettingsRow_(ss, m);
  });
  Logger.log('Setup done. Your API token (paste it into the app once):\n\n' + token + '\n');
}

/** Run this if you ever want a new token (the old one stops working). */
function resetToken() {
  PropertiesService.getScriptProperties().deleteProperty('API_TOKEN');
  setup();
}

// ======================================================================
// HTTP entry points
// ======================================================================

function doGet() {
  return json_({ ok: true, app: 'Meter Readings API', hint: 'Use the app — this URL only answers POST requests.' });
}

function doPost(e) {
  let req;
  try {
    req = JSON.parse(e.postData.contents);
  } catch (err) {
    return json_({ ok: false, error: 'Bad request.' });
  }
  try {
    checkToken_(req.token);
    let data;
    switch (req.action) {
      case 'dashboard':    data = getDashboard_(); break;
      case 'submit':       data = withLock_(function () { return submitReading_(req); }); break;
      case 'correct':      data = withLock_(function () { return correctLastReading_(req); }); break;
      case 'markSent':     data = withLock_(function () { return markSent_(req); }); break;
      case 'saveSettings': data = withLock_(function () { return saveSettings_(req); }); break;
      default: throw new Error('Unknown action: ' + req.action);
    }
    return json_({ ok: true, data: data });
  } catch (err) {
    if (!err.code) console.error(err && err.stack ? err.stack : err);
    return json_({ ok: false, error: err.message || String(err), code: err.code || null, details: err.details || null });
  }
}

// ======================================================================
// Actions
// ======================================================================

function getDashboard_() {
  const ss = getSS_();
  ensureSettingsSheet_(ss);
  const meters = readSettings_(ss).map(function (m) { return meterStatus_(ss, m); });
  return { sheetUrl: ss.getUrl(), meters: meters, serverTime: new Date().toISOString() };
}

function submitReading_(req) {
  const ss = getSS_();
  const m = getMeter_(ss, req.meter);
  const calc = sheetOrThrow_(ss, m.calcSheet);
  const log = sheetOrThrow_(ss, m.logSheet);
  ensureLogColumns_(log);

  const newCur = toNum_(req.current, 'current reading');
  let map = labelMap_(calc);
  const hasOverride = req.previous !== undefined && req.previous !== null && req.previous !== '';
  const base = hasOverride ? toNum_(req.previous, 'previous reading') : num_(findLabel_(map, 'Current Reading', calc).value);

  if (newCur <= base) {
    throw new Error('New reading (' + newCur + ') must be higher than the last reading (' + base + ').');
  }

  const units = round2_(newCur - base);
  if (!req.force) {
    const warnings = guardWarnings_(log, units, true);
    if (warnings.length) throw confirmError_(warnings, { units: units, bill: units * m.rate });
  }

  const now = new Date();
  calc.getRange(findLabel_(map, 'Previous Reading', calc).row, 3).setValue(base);
  calc.getRange(findLabel_(map, 'Current Reading', calc).row, 3).setValue(newCur);
  calc.getRange(findLabel_(map, 'Reading Date', calc).row, 3).setValue(now);
  SpreadsheetApp.flush();

  map = labelMap_(calc);
  const sheetUnits = num_(findLabel_(map, 'Total Units Consumed', calc).value);
  const msebBill = num_(findLabel_(map, 'TOTAL PAYABLE', calc).value);
  const msebRate = sheetUnits > 0 ? msebBill / sheetUnits : 0;
  const ourBill = round2_(sheetUnits * m.rate);

  log.appendRow([now, Utilities.formatDate(now, tz_(), 'HH:mm'), base, newCur, sheetUnits, msebRate, msebBill, m.rate, ourBill, '']);
  const row = log.getLastRow();
  log.getRange(row, LOG.DATE).setNumberFormat('dd-MMM-yyyy');
  log.getRange(row, LOG.MSEB_RATE).setNumberFormat('0.00');

  safeMasterLog_(m, now, base, newCur, sheetUnits, msebBill, ourBill);
  return meterStatus_(ss, m);
}

function correctLastReading_(req) {
  const ss = getSS_();
  const m = getMeter_(ss, req.meter);
  const calc = sheetOrThrow_(ss, m.calcSheet);
  const log = sheetOrThrow_(ss, m.logSheet);
  ensureLogColumns_(log);

  const corrected = toNum_(req.current, 'corrected reading');
  let map = labelMap_(calc);
  const prev = num_(findLabel_(map, 'Previous Reading', calc).value);
  const old = num_(findLabel_(map, 'Current Reading', calc).value);
  if (corrected <= prev) {
    throw new Error('Corrected reading must be higher than the previous reading of ' + prev + '.');
  }
  const units = round2_(corrected - prev);
  if (!req.force) {
    const warnings = guardWarnings_(log, units, false);
    if (warnings.length) throw confirmError_(warnings, { units: units, bill: units * m.rate });
  }

  calc.getRange(findLabel_(map, 'Current Reading', calc).row, 3).setValue(corrected);
  SpreadsheetApp.flush();

  map = labelMap_(calc);
  const sheetUnits = num_(findLabel_(map, 'Total Units Consumed', calc).value);
  const msebBill = num_(findLabel_(map, 'TOTAL PAYABLE', calc).value);
  const msebRate = sheetUnits > 0 ? msebBill / sheetUnits : 0;
  const ourBill = round2_(sheetUnits * m.rate);

  const lastRow = log.getLastRow();
  if (lastRow >= 2) {
    log.getRange(lastRow, LOG.CUR, 1, 5).setValues([[corrected, sheetUnits, msebRate, msebBill, m.rate]]);
    log.getRange(lastRow, LOG.BILL).setValue(ourBill);
    const stamp = Utilities.formatDate(new Date(), tz_(), 'dd-MMM-yyyy HH:mm');
    const oldNote = log.getRange(lastRow, LOG.CUR).getNote();
    log.getRange(lastRow, LOG.CUR).setNote((oldNote ? oldNote + '\n' : '') + 'Corrected from ' + old + ' to ' + corrected + ' on ' + stamp);
    const d = parseDate_(log.getRange(lastRow, LOG.DATE).getValue()) || new Date();
    safeMasterLog_(m, d, prev, corrected, sheetUnits, msebBill, ourBill);
  }
  return meterStatus_(ss, m);
}

function markSent_(req) {
  const ss = getSS_();
  const m = getMeter_(ss, req.meter);
  const log = sheetOrThrow_(ss, m.logSheet);
  ensureLogColumns_(log);
  const lastRow = log.getLastRow();
  if (lastRow >= 2) {
    log.getRange(lastRow, LOG.SENT).setValue(new Date()).setNumberFormat('dd-MMM-yyyy HH:mm');
  }
  return meterStatus_(ss, m);
}

function saveSettings_(req) {
  const ss = getSS_();
  ensureSettingsSheet_(ss);
  if (req.appUrl) PropertiesService.getScriptProperties().setProperty('APP_URL', String(req.appUrl).slice(0, 300));
  const current = readSettings_(ss);
  (req.meters || []).forEach(function (u) {
    const m = current.filter(function (x) { return x.key === u.key; })[0];
    if (!m) return;
    const day = parseInt(u.reminderDay, 10);
    if (!(day >= 1 && day <= 28)) throw new Error(m.label + ': reminder day must be between 1 and 28.');
    if (!/^([01]\d|2[0-3]):[0-5]\d$/.test(String(u.reminderTime))) throw new Error(m.label + ': reminder time must look like 09:00.');
    const rate = Number(u.rate);
    if (!(rate > 0)) throw new Error(m.label + ': rate must be more than 0.');
    const phone = String(u.whatsapp || '').replace(/\D/g, '');
    if (phone && !/^91\d{10}$/.test(phone)) throw new Error(m.label + ': WhatsApp number should be 91 followed by 10 digits.');

    m.tenant = String(u.tenant || '').trim() || m.tenant;
    m.whatsapp = phone;
    m.rate = rate;
    m.reminderDay = day;
    m.reminderTime = u.reminderTime;
    m.seriesId = syncReminder_(m);
    writeSettingsRow_(ss, m);
  });
  return getDashboard_();
}

// ======================================================================
// Meter status for the app
// ======================================================================

function meterStatus_(ss, m) {
  const calc = sheetOrThrow_(ss, m.calcSheet);
  const log = sheetOrThrow_(ss, m.logSheet);
  const map = labelMap_(calc);
  const v = function (label) { return num_(findLabel_(map, label, calc).value); };

  const previousReading = v('Previous Reading');
  const currentReading = v('Current Reading');
  const unitsConsumed = v('Total Units Consumed');
  const msebBill = v('TOTAL PAYABLE');

  const history = readHistory_(log, 12);
  return {
    key: m.key, label: m.label, tenant: m.tenant, whatsapp: m.whatsapp, rate: m.rate,
    reminderDay: m.reminderDay, reminderTime: m.reminderTime,
    previousReading: previousReading,
    currentReading: currentReading,
    unitsConsumed: unitsConsumed,
    ourBill: round2_(unitsConsumed * m.rate),
    msebBill: msebBill,
    needsBaseline: currentReading === 0,
    avgUnits: averageUnits_(history),
    history: history,
    logUrl: ss.getUrl() + '#gid=' + log.getSheetId()
  };
}

function readHistory_(log, count) {
  const lastRow = log.getLastRow();
  if (lastRow < 2) return [];
  const n = Math.min(count, lastRow - 1);
  const cols = Math.min(LOG_COLS, log.getMaxColumns());
  const range = log.getRange(lastRow - n + 1, 1, n, cols);
  const vals = range.getValues();
  const disp = range.getDisplayValues();
  const zone = tz_();
  return vals.map(function (r, i) {
    const d = parseDate_(r[LOG.DATE - 1]);
    const sent = cols >= LOG.SENT ? parseDate_(r[LOG.SENT - 1]) : null;
    return {
      date: d ? d.toISOString() : null,
      dateText: d ? Utilities.formatDate(d, zone, 'd MMM yyyy') : disp[i][LOG.DATE - 1],
      timeText: disp[i][LOG.TIME - 1],
      prev: num_(r[LOG.PREV - 1]),
      cur: num_(r[LOG.CUR - 1]),
      units: num_(r[LOG.UNITS - 1]),
      msebBill: num_(r[LOG.MSEB_BILL - 1]),
      bill: num_(r[LOG.BILL - 1]),
      sent: sent ? sent.toISOString() : null
    };
  });
}

function averageUnits_(history) {
  const recent = history.filter(function (h) { return h.units > 0; }).slice(-GUARD.AVG_OF_LAST);
  if (!recent.length) return 0;
  return round2_(recent.reduce(function (s, h) { return s + h.units; }, 0) / recent.length);
}

// ======================================================================
// Typo guard
// ======================================================================

function guardWarnings_(log, units, checkDays) {
  const history = readHistory_(log, GUARD.AVG_OF_LAST + 1);
  const avg = averageUnits_(history);
  const w = [];
  if (avg > 0 && units > avg * GUARD.HIGH_X) {
    w.push(fmt_(units) + ' units is ' + Math.round(units / avg) + '× the recent average of ' + fmt_(avg) + '. Check the decimal point.');
  } else if (avg > 0 && units < avg * GUARD.LOW_X) {
    w.push(fmt_(units) + ' units is much lower than the recent average of ' + fmt_(avg) + '.');
  } else if (!avg && units > GUARD.NO_HISTORY_MAX_UNITS) {
    w.push(fmt_(units) + ' units is unusually high for one month.');
  }
  if (checkDays && history.length) {
    const last = history[history.length - 1];
    if (last.date) {
      const days = Math.floor((Date.now() - new Date(last.date).getTime()) / 86400000);
      if (days < GUARD.MIN_DAYS) w.push('The last reading was only ' + days + ' day' + (days === 1 ? '' : 's') + ' ago (' + last.dateText + ').');
    }
  }
  return w;
}

function confirmError_(warnings, extra) {
  const e = new Error('Please confirm this reading.');
  e.code = 'CONFIRM';
  e.details = { warnings: warnings, units: extra.units, bill: extra.bill };
  return e;
}

// ======================================================================
// Calendar reminders (pop-up notification on your phone via Google Calendar)
// ======================================================================

function syncReminder_(m) {
  const cal = CalendarApp.getDefaultCalendar();
  if (m.seriesId) {
    try {
      const old = cal.getEventSeriesById(m.seriesId);
      if (old) old.deleteEventSeries();
    } catch (e) { /* already gone */ }
  }
  const parts = String(m.reminderTime || '09:00').split(':');
  const hh = parseInt(parts[0], 10) || 9, mm = parseInt(parts[1], 10) || 0;
  const now = new Date();
  let start = new Date(now.getFullYear(), now.getMonth(), m.reminderDay, hh, mm);
  if (start < now) start = new Date(now.getFullYear(), now.getMonth() + 1, m.reminderDay, hh, mm);
  const end = new Date(start.getTime() + 15 * 60000);
  const appUrl = PropertiesService.getScriptProperties().getProperty('APP_URL') || '';
  const series = cal.createEventSeries(
    'Take ' + m.label + ' reading',
    start, end,
    CalendarApp.newRecurrence().addMonthlyRule().onlyOnMonthDay(m.reminderDay),
    { description: 'Read the meter and record it in Meter Readings.' + (appUrl ? '\n' + appUrl : '') }
  );
  series.removeAllReminders();
  series.addPopupReminder(0);
  return series.getId();
}

// ======================================================================
// Master "Reading Log" sheet (best effort; failures are logged, not hidden)
// ======================================================================

function safeMasterLog_(m, date, previous, current, units, msebBill, ourBill) {
  try {
    upsertMasterLog_(m.key, date, previous, current, units, msebBill);
  } catch (e) {
    console.error('Reading Log update failed: ' + (e.stack || e));
  }
}

function upsertMasterLog_(meterKey, date, previous, current, units, bill) {
  const ss = getSS_();
  const master = ss.getSheetByName(MASTER_LOG_SHEET);
  if (!master) return;

  const monthLabel = Utilities.formatDate(date, tz_(), 'MMM-yyyy');
  let totalRow = findLabelRowLegacy_(master, 'TOTAL (all months)'); // `let`: v1 used const here, so every new month crashed silently

  let targetRow = -1;
  for (let r = 5; r < totalRow; r++) {
    if (master.getRange(r, 2).getDisplayValue() === monthLabel) { targetRow = r; break; }
  }
  if (targetRow === -1) {
    master.insertRowBefore(totalRow);
    targetRow = totalRow;
    totalRow++;
    master.getRange(targetRow, 2).setValue(monthLabel);
  }
  master.getRange(targetRow, 3).setValue(date);
  const col = meterKey === 'upper' ? 4 : 8;
  master.getRange(targetRow, col, 1, 4).setValues([[previous, current, units, bill]]);
  const upperBill = num_(master.getRange(targetRow, 7).getValue());
  const lowerBill = num_(master.getRange(targetRow, 11).getValue());
  master.getRange(targetRow, 12).setValue(upperBill + lowerBill);
}

function findLabelRowLegacy_(sheet, labelSubstr) {
  const values = sheet.getRange('B1:B' + Math.max(1, sheet.getLastRow())).getValues();
  const needle = labelSubstr.toLowerCase();
  for (let i = 0; i < values.length; i++) {
    if (String(values[i][0] || '').toLowerCase().indexOf(needle) !== -1) return i + 1;
  }
  throw new Error('Could not find "' + labelSubstr + '" on ' + sheet.getName());
}

// ======================================================================
// Settings tab
// ======================================================================

function ensureSettingsSheet_(ss) {
  let sh = ss.getSheetByName(SETTINGS_SHEET);
  if (sh) return sh;
  sh = ss.insertSheet(SETTINGS_SHEET);
  sh.getRange(1, 1, 1, SETTINGS_HEADERS.length).setValues([SETTINGS_HEADERS]).setFontWeight('bold');
  const rows = DEFAULT_METERS.map(function (m) {
    return [m.key, m.label, m.tenant, m.whatsapp, m.rate, m.reminderDay, m.reminderTime, m.calcSheet, m.logSheet, ''];
  });
  sh.getRange(2, 1, rows.length, SETTINGS_HEADERS.length).setValues(rows);
  sh.getRange(2, 4, rows.length, 1).setNumberFormat('@');  // keep phone numbers as text
  sh.getRange(2, 7, rows.length, 1).setNumberFormat('@');  // keep 09:00 as text
  sh.setFrozenRows(1);
  sh.autoResizeColumns(1, SETTINGS_HEADERS.length);
  return sh;
}

function readSettings_(ss) {
  const sh = ss.getSheetByName(SETTINGS_SHEET);
  const last = sh.getLastRow();
  if (last < 2) throw new Error('The Settings tab has no meters.');
  const rows = sh.getRange(2, 1, last - 1, SETTINGS_HEADERS.length).getDisplayValues();
  return rows.filter(function (r) { return r[0]; }).map(function (r, i) {
    return {
      row: i + 2,
      key: String(r[0]).trim(),
      label: String(r[1]).trim(),
      tenant: String(r[2]).trim(),
      whatsapp: String(r[3]).replace(/\D/g, ''),
      rate: num_(r[4]) || 10,
      reminderDay: parseInt(r[5], 10) || 1,
      reminderTime: String(r[6]).trim() || '09:00',
      calcSheet: String(r[7]).trim(),
      logSheet: String(r[8]).trim(),
      seriesId: String(r[9]).trim()
    };
  });
}

function writeSettingsRow_(ss, m) {
  const sh = ss.getSheetByName(SETTINGS_SHEET);
  sh.getRange(m.row, 3, 1, 5).setValues([[m.tenant, m.whatsapp, m.rate, m.reminderDay, m.reminderTime]]);
  sh.getRange(m.row, 10).setValue(m.seriesId || '');
}

function getMeter_(ss, key) {
  ensureSettingsSheet_(ss);
  const m = readSettings_(ss).filter(function (x) { return x.key === key; })[0];
  if (!m) throw new Error('Unknown meter: ' + key);
  return m;
}

function ensureLogColumns_(log) {
  if (log.getMaxColumns() < LOG_COLS) log.insertColumnsAfter(log.getMaxColumns(), LOG_COLS - log.getMaxColumns());
  if (!log.getRange(1, LOG.SENT).getValue()) log.getRange(1, LOG.SENT).setValue('Bill Sent').setFontWeight('bold');
}

// ======================================================================
// Helpers
// ======================================================================

function getSS_() { return SpreadsheetApp.openById(SPREADSHEET_ID); }

function tz_() { return Session.getScriptTimeZone() || 'Asia/Kolkata'; }

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

function checkToken_(token) {
  const expected = PropertiesService.getScriptProperties().getProperty('API_TOKEN');
  if (!expected) throw new Error('Server not set up yet: run setup() in the Apps Script editor.');
  if (!token || token !== expected) {
    const e = new Error('Wrong API token.');
    e.code = 'AUTH';
    throw e;
  }
}

function withLock_(fn) {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(20000)) throw new Error('Another save is in progress. Try again in a moment.');
  try { return fn(); } finally { lock.releaseLock(); }
}

function sheetOrThrow_(ss, name) {
  const sh = ss.getSheetByName(name);
  if (!sh) throw new Error('Sheet "' + name + '" not found. Check the Settings tab.');
  return sh;
}

/** Reads column B labels and column C values in ONE call. */
function labelMap_(sheet) {
  const last = Math.max(1, sheet.getLastRow());
  return sheet.getRange(1, 2, last, 2).getValues().map(function (r, i) {
    return { label: String(r[0] || '').trim().toLowerCase(), row: i + 1, value: r[1] };
  });
}

/** Exact label first, then "starts with", then "contains". */
function findLabel_(map, label, sheet) {
  const n = label.toLowerCase();
  const hit = map.filter(function (x) { return x.label === n; })[0]
    || map.filter(function (x) { return x.label.indexOf(n) === 0; })[0]
    || map.filter(function (x) { return x.label.indexOf(n) !== -1; })[0];
  if (!hit) throw new Error('Could not find a row labelled "' + label + '" on sheet "' + sheet.getName() + '".');
  return hit;
}

function num_(val) {
  if (typeof val === 'number') return val;
  const n = parseFloat(String(val === null || val === undefined ? '' : val).replace(/[^0-9.\-]/g, ''));
  return isNaN(n) ? 0 : n;
}

function toNum_(val, what) {
  const n = parseFloat(String(val).replace(/,/g, ''));
  if (isNaN(n) || n < 0) throw new Error('Please enter a valid number for the ' + what + '.');
  return n;
}

function round2_(n) { return Math.round(n * 100) / 100; }

function fmt_(n) { return Number(n).toLocaleString('en-IN', { maximumFractionDigits: 1 }); }

/** Accepts real dates and the text formats found in the old logs. */
function parseDate_(v) {
  if (v instanceof Date && !isNaN(v)) return v;
  const s = String(v || '').trim();
  if (!s) return null;
  const months = { jan: 0, feb: 1, mar: 2, apr: 3, may: 4, jun: 5, jul: 6, aug: 7, sep: 8, oct: 9, nov: 10, dec: 11 };
  let m = s.match(/^(\d{1,2})[-\/ ]([A-Za-z]{3})[A-Za-z]*[-\/ ,]+(\d{4})/);
  if (m && months[m[2].toLowerCase()] !== undefined) return new Date(+m[3], months[m[2].toLowerCase()], +m[1]);
  m = s.match(/^(\d{1,2})[\/\-.](\d{1,2})[\/\-.](\d{4})/);   // dd/MM/yyyy (India)
  if (m) return new Date(+m[3], +m[2] - 1, +m[1]);
  const d = new Date(s);
  return isNaN(d) ? null : d;
}
