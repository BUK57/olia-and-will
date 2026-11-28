/**
 * RSVP receiver for olia-and-will.com
 *
 * Paste this into the RSVP Google Sheet: Extensions → Apps Script.
 * To update an existing deployment (keeps the same URL):
 *   Deploy → Manage deployments → pencil icon → Version: New version → Deploy
 *
 * Everything is saved in the planning spreadsheet (PLANNING_SHEET_ID):
 *  1. General link: one row on the "RSVPs" tab.
 *  2. Personal invite link (?invite=CODE): one row on the "Invite replies" tab,
 *     and that invitation's row on the "Invites" tab is updated
 *     (Replied, Coming, Not coming, Headcount, Email, Note).
 *
 * Moving from the old setup? Run copyEarlierReplies() once from the Apps Script
 * editor to copy replies saved in the spreadsheet this script is attached to.
 *
 * The page also asks this script (doGet with ?invite=CODE) for one invitation's
 * names, so the guest list itself never sits on the public website.
 */

// The planning spreadsheet that holds the "Invites" tab (the long ID in its URL).
const PLANNING_SHEET_ID = 'PASTE_PLANNING_SHEET_ID_HERE';
const INVITES_TAB = 'Invites';

const SHEET_NAME = 'RSVPs';
const INVITE_REPLIES_TAB = 'Invite replies';
const NOTIFY_BY_EMAIL = true;

const HEADERS = ['Received', 'Attending', 'Name', 'Email', 'Also coming', 'Dietary needs', 'Note'];
const INVITE_HEADERS = ['Received', 'Invite', 'Invitation for', 'Coming', 'Not coming', 'Headcount', 'Email', 'Note'];

// Invites tab columns (1-based): A Code, B Group, C Guests, D Plus one,
// E Link, F Replied, G Coming, H Not coming, I Headcount, J Email, K Note
const COL = { code: 1, guests: 3, plusOne: 4, replied: 6 };

/* ---------------- Lookups (GET) ---------------- */

function doGet(e) {
  const code = String((e && e.parameter && e.parameter.invite) || '').trim().toLowerCase();
  if (!code) return json_({ ok: true, message: 'RSVP form is connected.' });

  const found = findInvite_(code);
  if (!found) return json_({ ok: false, error: 'Invitation not found' });

  const inv = found.invite;
  const out = { code: inv.code, name: inv.name, guests: inv.guests, plusOne: inv.plusOne, replied: inv.replied };
  if (inv.replied) out.previous = previousAnswer_(found);
  return json_({ ok: true, invite: out });
}

/* ---------------- Replies (POST) ---------------- */

function doPost(e) {
  const p = (e && e.parameter) || {};

  // Spam trap: real guests never fill this hidden field.
  if (p['bot-field']) return json_({ ok: true });

  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    return p.invite ? saveInviteReply_(p) : saveGeneralReply_(p);
  } catch (err) {
    return json_({ ok: false, error: String(err) });
  } finally {
    lock.releaseLock();
  }
}

function saveGeneralReply_(p) {
  if (!p.name || !p.attending) return json_({ ok: false, error: 'Missing name or answer' });

  const sheet = getTab_(planning_(), SHEET_NAME, HEADERS);
  const row = [new Date(), clean_(p.attending), clean_(p.name), clean_(p.email),
               clean_(p.other_guests), clean_(p.dietary), clean_(p.message)];
  sheet.appendRow(row);

  notify_(`RSVP: ${clean_(p.name)} ${p.attending === 'Yes' ? 'is coming' : 'can’t make it'}`,
          HEADERS.map((h, i) => `${h}: ${row[i] || '—'}`).join('\n'));
  return json_({ ok: true });
}

function saveInviteReply_(p) {
  const found = findInvite_(String(p.invite).trim().toLowerCase());
  if (!found) return json_({ ok: false, error: 'Invitation not found' });
  const inv = found.invite;

  // Work out who is coming from the invitation's own guest list, not from names sent by the page.
  const coming = [], notComing = [];
  inv.guests.forEach((g, i) => {
    const answer = p['guest_' + i];
    if (answer === 'Yes') coming.push(g);
    else if (answer === 'No') notComing.push(g);
  });
  if (coming.length + notComing.length !== inv.guests.length) {
    return json_({ ok: false, error: 'Please answer for everyone on the invitation' });
  }
  if (inv.plusOne && p.plusone === 'Yes') {
    const guestName = clean_(p.plusone_name);
    coming.push(guestName ? `${guestName} (guest of ${inv.name})` : `Guest of ${inv.name}`);
  }

  const now = new Date();
  const comingText = coming.join(', ');
  const notComingText = notComing.join(', ');

  // 1) Log the reply on the planning spreadsheet's "Invite replies" tab.
  const log = getTab_(found.sheet.getParent(), INVITE_REPLIES_TAB, INVITE_HEADERS);
  log.appendRow([now, inv.code, inv.name, comingText, notComingText, coming.length, clean_(p.email), clean_(p.message)]);

  // 2) Update the invitation's status on the planning sheet (latest reply wins).
  found.sheet.getRange(found.row, COL.replied, 1, 6)
    .setValues([[now, comingText, notComingText, coming.length, clean_(p.email), clean_(p.message)]]);

  notify_(`RSVP: ${inv.name}, ${coming.length} coming`,
          [`Invitation: ${inv.name} (${inv.code})`, `Coming: ${comingText || '—'}`,
           `Not coming: ${notComingText || '—'}`, `Email: ${clean_(p.email) || '—'}`,
           `Note: ${clean_(p.message) || '—'}`].join('\n'));
  return json_({ ok: true, coming: coming.length });
}

/* ---------------- Helpers ---------------- */

function planning_() {
  return SpreadsheetApp.openById(PLANNING_SHEET_ID);
}

function findInvite_(code) {
  if (!/^[a-z0-9]{4,12}$/.test(code)) return null;
  const sheet = planning_().getSheetByName(INVITES_TAB);
  if (!sheet) return null;
  const values = sheet.getRange(2, 1, Math.max(sheet.getLastRow() - 1, 1), 11).getDisplayValues();
  for (let i = 0; i < values.length; i++) {
    const r = values[i];
    if (String(r[COL.code - 1]).trim().toLowerCase() !== code) continue;
    const guests = String(r[COL.guests - 1]).split(',').map(s => s.trim()).filter(Boolean);
    if (!guests.length) return null;
    return {
      sheet: sheet,
      row: i + 2,
      values: r,
      invite: {
        code: code,
        guests: guests,
        name: joinNames_(guests),
        plusOne: /^y/i.test(String(r[COL.plusOne - 1]).trim()),
        replied: String(r[COL.replied - 1]).trim() !== ''
      }
    };
  }
  return null;
}

// The invitation's latest saved answer, read back from its Invites row,
// so a returning guest can see (and change) what they told us.
function previousAnswer_(found) {
  const r = found.values, inv = found.invite;
  const comingText = String(r[6] || ''), notComingText = String(r[7] || '');
  const split = s => s.split(',').map(x => x.trim()).filter(Boolean);
  const coming = split(comingText), notComing = split(notComingText);
  const answers = inv.guests.map(g => coming.indexOf(g) >= 0 ? 'Yes' : notComing.indexOf(g) >= 0 ? 'No' : '');
  // The plus one is always saved last, as "Name (guest of …)" or "Guest of …"
  let plusOne = '', plusOneName = '';
  if (inv.plusOne) {
    const named = comingText.match(/(?:^|, )([^,]+?) \(guest of [^)]*\)$/);
    if (named) { plusOne = 'Yes'; plusOneName = named[1].trim(); }
    else if (/(?:^|, )Guest of /.test(comingText)) plusOne = 'Yes';
    else plusOne = 'No';
  }
  return { answers: answers, plusOne: plusOne, plusOneName: plusOneName,
           email: String(r[9] || ''), note: String(r[10] || '') };
}

// "Anna" / "Anna & Tom" / "Anna, Tom & Sam"
function joinNames_(names) {
  if (names.length < 2) return names.join('');
  return names.slice(0, -1).join(', ') + ' & ' + names[names.length - 1];
}

function getTab_(ss, name, headers) {
  let sheet = ss.getSheetByName(name);
  if (!sheet) sheet = ss.insertSheet(name);
  if (sheet.getLastRow() === 0) {
    sheet.appendRow(headers);
    sheet.setFrozenRows(1);
    sheet.getRange(1, 1, 1, headers.length).setFontWeight('bold');
  }
  return sheet;
}

function notify_(subject, body) {
  if (!NOTIFY_BY_EMAIL) return;
  MailApp.sendEmail({ to: Session.getEffectiveUser().getEmail(), subject: subject, body: body });
}

// Trim, cap length, and stop text like "=SUM(...)" being treated as a formula.
function clean_(value) {
  const s = String(value || '').trim().slice(0, 2000);
  return /^[=+\-@]/.test(s) ? "'" + s : s;
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

/* ---------------- One-off move from the old RSVP spreadsheet ---------------- */

// Run once by hand (select it in the toolbar, then Run). Copies any replies saved
// in the spreadsheet this script is attached to into the planning spreadsheet.
// Safe to run again: rows already copied are skipped.
function copyEarlierReplies() {
  const from = SpreadsheetApp.getActiveSpreadsheet();
  const to = planning_();
  if (from.getId() === to.getId()) return Logger.log('Already using the planning spreadsheet; nothing to copy.');
  [[SHEET_NAME, HEADERS], [INVITE_REPLIES_TAB, INVITE_HEADERS]].forEach(([name, headers]) => {
    const src = from.getSheetByName(name);
    if (!src || src.getLastRow() < 2) return Logger.log(`${name}: nothing to copy`);
    const rows = src.getRange(2, 1, src.getLastRow() - 1, headers.length).getValues();
    const dest = getTab_(to, name, headers);
    const seen = new Set(dest.getLastRow() < 2 ? [] :
      dest.getRange(2, 1, dest.getLastRow() - 1, headers.length).getValues().map(r => JSON.stringify(r)));
    const fresh = rows.filter(r => !seen.has(JSON.stringify(r)));
    if (fresh.length) dest.getRange(dest.getLastRow() + 1, 1, fresh.length, headers.length).setValues(fresh);
    Logger.log(`${name}: copied ${fresh.length} of ${rows.length} rows`);
  });
}
