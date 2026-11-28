// Mortezaee Christmas RSVP — Google Sheet backend.
// Paste this into Extensions → Apps Script of your RSVP Google Sheet,
// then Deploy → New deployment → Web app (Execute as: Me, Who has access: Anyone).
//
// - Every RSVP becomes (or updates) a row in the "RSVPs" tab.
// - You get an email for each RSVP (sent to the Google account that owns this script).
// - The website reads the list (names, headcount, side dish — never the notes) to show "Who's coming".

const SHEET_NAME = 'RSVPs';
const HEADERS = ['Updated', 'Name', 'Coming?', 'Everyone coming', 'Total people', 'Side dish', 'Note'];

function sheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(SHEET_NAME);
  if (!sh) {
    sh = ss.insertSheet(SHEET_NAME);
    sh.appendRow(HEADERS);
    sh.setFrozenRows(1);
    sh.getRange(1, 1, 1, HEADERS.length).setFontWeight('bold');
  }
  return sh;
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

// Plain text, one line, length-limited, and never treated as a spreadsheet formula.
function clean_(v, max) {
  let s = String(v == null ? '' : v).replace(/[\r\n\t]+/g, ' ').trim().slice(0, max || 200);
  if (/^[=+\-@]/.test(s)) s = "'" + s;
  return s;
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const d = JSON.parse(e.postData.contents);
    if (d._honey) return json_({ ok: true });
    const name = clean_(d.name, 80);
    if (!name) return json_({ ok: false, error: 'Missing name' });
    const coming = d.attending === 'Yes';
    const guests = coming && Array.isArray(d.guests)
      ? d.guests.map(g => clean_(g, 80)).filter(String).slice(0, 30) : [];
    const everyone = coming ? [name].concat(guests).join(', ') : '';
    const total = coming ? 1 + guests.length : 0;
    const side = coming ? clean_(d.side, 200) : '';
    const note = clean_(d.note, 500);
    const row = [new Date(), name, coming ? 'Yes' : 'No', everyone, total, side, note];

    // Same name RSVPs again → update their row instead of adding a duplicate.
    const sh = sheet_();
    const last = sh.getLastRow();
    let rowIndex = -1;
    if (last > 1) {
      const names = sh.getRange(2, 2, last - 1, 1).getValues();
      for (let i = 0; i < names.length; i++) {
        if (String(names[i][0]).trim().toLowerCase() === name.toLowerCase()) { rowIndex = i + 2; break; }
      }
    }
    if (rowIndex > 0) sh.getRange(rowIndex, 1, 1, row.length).setValues([row]);
    else sh.appendRow(row);

    try {
      const plainName = name.replace(/^'/, '');
      const subject = '🎄 RSVP: ' + plainName + ' — ' + (coming ? 'YES (' + total + ')' : "can't make it") + (rowIndex > 0 ? ' (updated)' : '');
      const body = [
        'Name: ' + plainName,
        'Coming? ' + (coming ? 'YES' : 'No'),
        "Who's coming: " + (everyone || '—'),
        'Total people: ' + total,
        'Side dish: ' + (side || '—'),
        'Note: ' + (note || '—'),
        '',
        'Full list: ' + SpreadsheetApp.getActiveSpreadsheet().getUrl(),
      ].join('\n');
      MailApp.sendEmail(Session.getEffectiveUser().getEmail(), subject, body);
    } catch (err) { /* the RSVP is saved even if the email fails */ }

    return json_({ ok: true, updated: rowIndex > 0 });
  } finally {
    lock.releaseLock();
  }
}

// Public list for the website. Notes are private and are not included.
function doGet() {
  const sh = sheet_();
  const last = sh.getLastRow();
  const rows = last > 1 ? sh.getRange(2, 1, last - 1, HEADERS.length).getValues() : [];
  const unq = s => String(s).replace(/^'/, '');
  const rsvps = rows.filter(r => r[1]).map(r => ({
    name: unq(r[1]),
    coming: r[2] === 'Yes',
    everyone: r[3] ? String(r[3]).split(', ').map(unq) : [],
    total: Number(r[4]) || 0,
    side: unq(r[5] || ''),
    updated: r[0] instanceof Date ? r[0].toISOString() : '',
  }));
  return json_({ ok: true, rsvps: rsvps });
}

// Optional: run this once from the editor to approve permissions before deploying.
function setup() {
  sheet_();
}
