/**
 * RSVP receiver for olia-and-will.com
 *
 * Paste this into a Google Sheet: Extensions → Apps Script.
 * Then Deploy → New deployment → Web app
 *   Execute as: Me
 *   Who has access: Anyone
 * Copy the Web app URL into RSVP_ENDPOINT in index.html.
 *
 * Each RSVP is added as a row on the "RSVPs" tab, and (if NOTIFY_BY_EMAIL
 * is true) emailed to the Google account that owns this script.
 */

const SHEET_NAME = 'RSVPs';
const NOTIFY_BY_EMAIL = true;
const HEADERS = ['Received', 'Attending', 'Name', 'Email', 'Also coming', 'Dietary needs', 'Note'];

function doPost(e) {
  const p = (e && e.parameter) || {};

  // Spam trap: real guests never fill this hidden field.
  if (p['bot-field']) return json_({ ok: true });

  if (!p.name || !p.attending) return json_({ ok: false, error: 'Missing name or answer' });

  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const sheet = getSheet_();
    const row = [
      new Date(),
      clean_(p.attending),
      clean_(p.name),
      clean_(p.email),
      clean_(p.other_guests),
      clean_(p.dietary),
      clean_(p.message)
    ];
    sheet.appendRow(row);

    if (NOTIFY_BY_EMAIL) {
      const coming = p.attending === 'Yes' ? 'is coming' : 'can’t make it';
      MailApp.sendEmail({
        to: Session.getEffectiveUser().getEmail(),
        subject: `RSVP: ${clean_(p.name)} ${coming}`,
        body: HEADERS.map((h, i) => `${h}: ${row[i] || '—'}`).join('\n')
      });
    }
    return json_({ ok: true });
  } catch (err) {
    return json_({ ok: false, error: String(err) });
  } finally {
    lock.releaseLock();
  }
}

// Visiting the Web app URL in a browser shows this, so you can check it's live.
function doGet() {
  return json_({ ok: true, message: 'RSVP form is connected.' });
}

function getSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(SHEET_NAME);
  if (!sheet) sheet = ss.insertSheet(SHEET_NAME);
  if (sheet.getLastRow() === 0) {
    sheet.appendRow(HEADERS);
    sheet.setFrozenRows(1);
    sheet.getRange(1, 1, 1, HEADERS.length).setFontWeight('bold');
  }
  return sheet;
}

// Trim, cap length, and stop text like "=SUM(...)" being treated as a formula.
function clean_(value) {
  const s = String(value || '').trim().slice(0, 2000);
  return /^[=+\-@]/.test(s) ? "'" + s : s;
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}
