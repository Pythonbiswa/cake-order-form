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

function doGet() { return out('CreamyCheers order endpoint is running'); }

// Stop spreadsheet formula injection (=, +, -, @ at start) and cap length
function clean(v) {
  v = String(v == null ? '' : v).trim().slice(0, 1000);
  return /^[=+\-@]/.test(v) ? "'" + v : v;
}
function out(t) { return ContentService.createTextOutput(t); }
