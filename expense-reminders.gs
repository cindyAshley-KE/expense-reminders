/**
 * Expense reminders (Google Sheets + Apps Script)
 *
 * Reads your existing tabs exactly as they are:
 *   "MONTHLY EXPENSES"  columns: ITEM | AMOUNT | DUE DATES   (e.g. "27th each month")
 *   "WEEKLY EXPENSES"   columns: ITEM | AMOUNT
 * and adds one new tab, "EXPENSE LOG", where you record what was actually paid.
 *
 * What it sends to your email:
 *   - Monthly items: a reminder 3 days before the due date and again on the day
 *   - Monthly overview: on the 1st of each month, a list of everything due that month
 *   - Weekly items: every Monday, the list of weekly expenses, their total,
 *     and what you logged as spent in the last 7 days
 *
 * To start: paste this into Extensions > Apps Script, then run setup() once.
 */

const NOTIFY_EMAIL = '';                 // leave blank to use the Google account running the script
const CURRENCY = 'KES';
const REMIND_DAYS_BEFORE = [3, 0];       // reminders go out this many days before the due date
const WEEKLY_DAY = ScriptApp.WeekDay.MONDAY;
const SEND_HOUR = 7;                     // 7 = about 7am in the spreadsheet's time zone

const MONTHLY_SHEET = 'MONTHLY EXPENSES';
const WEEKLY_SHEET = 'WEEKLY EXPENSES';
const LOG_SHEET = 'EXPENSE LOG';

function setup() {
  ensureLog_();
  ScriptApp.getProjectTriggers().forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('dailyCheck').timeBased().everyDays(1).atHour(SEND_HOUR).create();
  ScriptApp.newTrigger('weeklyReminder').timeBased().onWeekDay(WEEKLY_DAY).atHour(SEND_HOUR).create();
  SpreadsheetApp.getUi().alert('Setup done. Reminders are scheduled. Use the EXPENSE LOG tab to record payments.');
}

/** Runs every day. Sends monthly due-date reminders, plus the overview on the 1st. */
function dailyCheck() {
  const today = startOfDay_(new Date());
  const props = PropertiesService.getScriptProperties();
  const reminders = [];

  readTable_(MONTHLY_SHEET).forEach(r => {
    const day = dueDay_(r.due);
    if (!day) return;
    const due = nextDue_(day, today);
    const left = Math.round((due - today) / 86400000);
    if (REMIND_DAYS_BEFORE.indexOf(left) < 0) return;

    const key = r.row + '|' + iso_(due) + '|' + left;   // makes sure each reminder is sent once
    if (props.getProperty(key)) return;
    props.setProperty(key, '1');

    const when = left === 0 ? 'TODAY' : 'in ' + left + ' days';
    reminders.push('- ' + r.item + ': ' + money_(r.amount) + ', due ' + iso_(due) + ' (' + when + ')');
  });

  if (reminders.length) {
    send_('Expense reminder: due soon', reminders.join('\n') +
      '\n\nAfter paying, add it to the EXPENSE LOG tab.');
  }

  if (today.getDate() === 1) monthlyOverview_(today, props);
}

/** Runs once a week. Lists the weekly expenses and what was logged in the last 7 days. */
function weeklyReminder() {
  const items = readTable_(WEEKLY_SHEET);
  let total = 0;
  const lines = items.map(r => {
    if (r.amount !== null) total += r.amount;
    return '- ' + r.item + ': ' + money_(r.amount);
  });

  const spent = loggedLast7Days_();
  send_('Weekly expenses',
    'This week\'s expenses:\n\n' + lines.join('\n') +
    '\n\nTotal for the week: ' + money_(total) +
    '\nLogged as spent in the last 7 days: ' + money_(spent) +
    '\n\nRecord payments in the EXPENSE LOG tab so this stays accurate.');
}

/** Sends a test email so you can confirm delivery. Run it manually once. */
function sendTestEmail() {
  send_('Expense reminders test', 'If you can read this, reminders will reach you.');
}

/* ---------- monthly overview ---------- */

function monthlyOverview_(today, props) {
  const key = 'overview|' + today.getFullYear() + '-' + (today.getMonth() + 1);
  if (props.getProperty(key)) return;
  props.setProperty(key, '1');

  const withDate = [];
  const missing = [];
  readTable_(MONTHLY_SHEET).forEach(r => {
    const day = dueDay_(r.due);
    if (day) {
      withDate.push({ day: day, text: '- ' + iso_(dateIn_(today.getFullYear(), today.getMonth(), day)) +
        '  ' + r.item + ': ' + money_(r.amount) });
    } else {
      missing.push('- ' + r.item + ' (' + money_(r.amount) + ')');
    }
  });
  withDate.sort((a, b) => a.day - b.day);

  let body = 'Monthly expenses due this month:\n\n' + withDate.map(x => x.text).join('\n');
  if (missing.length) {
    body += '\n\nNo due date set (no reminders will be sent for these):\n' + missing.join('\n');
  }
  send_('Monthly expenses overview', body);
}

/* ---------- reading the sheets ---------- */

function readTable_(name) {
  const sh = SpreadsheetApp.getActive().getSheetByName(name);
  if (!sh) throw new Error('Sheet not found: ' + name + '. Tab names must match exactly.');
  const v = sh.getDataRange().getValues();
  let start = v.findIndex(r => String(r[0]).trim().toUpperCase() === 'ITEM');
  if (start < 0) start = 2;                          // fall back to the usual header row

  const out = [];
  for (let i = start + 1; i < v.length; i++) {
    const item = String(v[i][0] || '').trim();
    if (!item) continue;
    const raw = v[i][1];
    const amount = (raw !== '' && isFinite(Number(raw))) ? Number(raw) : null;   // "---" becomes null
    out.push({ row: i + 1, item: item, amount: amount, due: v[i][2] });
  }
  return out;
}

/** Turns "27th each month" (or a date) into the day number 27. Returns null if there is none. */
function dueDay_(v) {
  if (v instanceof Date) return v.getDate();
  const m = String(v || '').match(/\d{1,2}/);
  if (!m) return null;
  const n = Number(m[0]);
  return n >= 1 && n <= 31 ? n : null;
}

function loggedLast7Days_() {
  const sh = ensureLog_();
  const since = new Date();
  since.setDate(since.getDate() - 7);
  let sum = 0;
  sh.getDataRange().getValues().slice(1).forEach(r => {
    if (r[0] instanceof Date && r[0] >= since && isFinite(Number(r[2]))) sum += Number(r[2]);
  });
  return sum;
}

function ensureLog_() {
  const ss = SpreadsheetApp.getActive();
  let sh = ss.getSheetByName(LOG_SHEET);
  if (!sh) {
    sh = ss.insertSheet(LOG_SHEET);
    sh.getRange(1, 1, 1, 4).setValues([['DATE', 'ITEM', 'AMOUNT', 'NOTES']]).setFontWeight('bold');
    sh.getRange('A2:A1000').setNumberFormat('yyyy-mm-dd');
    sh.setFrozenRows(1);
  }
  return sh;
}

/* ---------- dates and formatting ---------- */

function nextDue_(day, today) {
  let d = dateIn_(today.getFullYear(), today.getMonth(), day);
  if (d < today) d = dateIn_(today.getFullYear(), today.getMonth() + 1, day);
  return d;
}

/** Date in a given month; a day like 31 becomes the last day of shorter months. */
function dateIn_(y, m, day) {
  const last = new Date(y, m + 1, 0).getDate();
  return new Date(y, m, Math.min(day, last));
}

function startOfDay_(d) {
  return new Date(d.getFullYear(), d.getMonth(), d.getDate());
}

function iso_(d) {
  return Utilities.formatDate(d, Session.getScriptTimeZone(), 'yyyy-MM-dd');
}

function money_(n) {
  if (n === null || n === undefined) return 'amount not set';
  return CURRENCY + ' ' + String(n).replace(/\B(?=(\d{3})+(?!\d))/g, ',');
}

function send_(subject, body) {
  const to = NOTIFY_EMAIL || Session.getEffectiveUser().getEmail();
  MailApp.sendEmail(to, 'Expense reminders: ' + subject, body);
}
