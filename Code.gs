/**
 * CreamyCheers cake order form -> Google Sheet
 * Paste this whole file into Extensions > Apps Script of your Google Sheet,
 * then Deploy > New deployment > Web app (Execute as: Me, Access: Anyone).
 */
const SHEET_NAME = 'Orders';
const NOTIFY_EMAIL = ''; // optional: put your email here to get a mail per order

const HEADERS = [
  'Received', 'Order Ref', 'Name', 'Phone', 'Delivery Type', 'Address',
  'Event Date', 'Time Needed', 'Occasion', 'Cake Type', 'Flavour', 'Weight (kg)',
  'Shape', 'Eggless', 'Message on Cake', 'Design / Theme', 'Reference Link',
  'Budget', 'Allergies', 'Notes', 'Status'
];
const FIELDS = [
  'ref', 'name', 'phone', 'delivery', 'address', 'date', 'time', 'occasion',
  'cakeType', 'flavour', 'weight', 'shape', 'eggless', 'message', 'design',
  'link', 'budget', 'allergies', 'notes'
];

function doPost(e) {
  try {
    const p = e.parameter || {};
    if (p.website) return out('ok');            // honeypot: bots fill this
    if (!p.name || !p.phone) return out('missing');

    const lock = LockService.getScriptLock();
    lock.waitLock(20000);
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    let sh = ss.getSheetByName(SHEET_NAME) || ss.insertSheet(SHEET_NAME);
    if (sh.getLastRow() === 0) {
      sh.appendRow(HEADERS);
      sh.getRange(1, 1, 1, HEADERS.length).setFontWeight('bold')
        .setBackground('#7b2d8e').setFontColor('#ffffff');
      sh.setFrozenRows(1);
    }
    const row = [new Date()].concat(FIELDS.map(k => clean(p[k])), ['New']);
    sh.appendRow(row);
    lock.releaseLock();

    if (NOTIFY_EMAIL) {
      MailApp.sendEmail(NOTIFY_EMAIL, 'New cake order ' + clean(p.ref),
        FIELDS.map((k, i) => HEADERS[i + 1] + ': ' + clean(p[k])).join('\n'));
    }
    return out('ok');
  } catch (err) {
    return out('error');
  }
}

/* ---------- Daily reminder email: cakes pending for today ----------
 * 1. Put your email in REMINDER_EMAIL below (keep it only in the script editor,
 *    not in a public copy of this file).
 * 2. Run setupDailyReminder() ONCE (Run button) and approve the permissions.
 * 3. Every morning ~7-8am you get a mail listing cakes due today (and any overdue).
 * An order counts as pending until its Status is Delivered or Cancelled.
 */
const REMINDER_EMAIL = '';   // <- your email
const REMINDER_HOUR = 7;     // 7 = about 7-8 am (script time zone)

function setupDailyReminder() {
  ScriptApp.getProjectTriggers().filter(t => t.getHandlerFunction() === 'sendDailyReminder')
    .forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('sendDailyReminder').timeBased().everyDays(1).atHour(REMINDER_HOUR).create();
}

function sendDailyReminder() {
  if (!REMINDER_EMAIL) return;
  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAME);
  if (!sh || sh.getLastRow() < 2) return;
  const tz = Session.getScriptTimeZone();
  const today = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd');
  const rows = sh.getRange(2, 1, sh.getLastRow() - 1, HEADERS.length).getValues();
  const col = n => HEADERS.indexOf(n);
  const dayOf = v => v instanceof Date ? Utilities.formatDate(v, tz, 'yyyy-MM-dd') : String(v).slice(0, 10);
  const todays = [], overdue = [];
  rows.forEach(r => {
    const status = String(r[col('Status')]).trim().toLowerCase();
    if (status === 'delivered' || status === 'cancelled') return;
    const d = dayOf(r[col('Event Date')]);
    if (d === today) todays.push(r); else if (d && d < today) overdue.push(r);
  });
  if (!todays.length && !overdue.length) return;   // nothing pending: no mail
  const line = r => '• ' + [r[col('Order Ref')], r[col('Name')], r[col('Phone')],
    r[col('Cake Type')], r[col('Flavour')], r[col('Weight (kg)')] + ' kg',
    r[col('Message on Cake')] ? '"' + r[col('Message on Cake')] + '"' : '',
    String(r[col('Time Needed')] || ''), r[col('Delivery Type')] +
      (r[col('Address')] ? ' – ' + r[col('Address')] : ''),
    'Status: ' + r[col('Status')]].filter(String).join(' | ');
  let body = 'Cakes pending for today (' + today + '): ' + todays.length + '\n\n' +
    (todays.map(line).join('\n') || '—');
  if (overdue.length) body += '\n\nOverdue, not marked Delivered/Cancelled: ' + overdue.length + '\n\n' +
    overdue.map(line).join('\n');
  MailApp.sendEmail(REMINDER_EMAIL, 'CreamyCheers: ' + todays.length + ' cake(s) due today', body);
}

function doGet() { return out('CreamyCheers order endpoint is running'); }

// Stop spreadsheet formula injection (=, +, -, @ at start) and cap length
function clean(v) {
  v = String(v == null ? '' : v).trim().slice(0, 1000);
  return /^[=+\-@]/.test(v) ? "'" + v : v;
}
function out(t) { return ContentService.createTextOutput(t); }
