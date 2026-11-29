/**
 * Guestbook backend for the wedding invitation.
 *
 * Setup (once):
 *  1. Create a new Google Sheet (e.g. "Livre d'or Ahmed & Rim").
 *  2. In the sheet: Extensions > Apps Script. Delete the sample code and paste this whole file. Save.
 *  3. Deploy > New deployment > type "Web app".
 *       Execute as: Me      Who has access: Anyone
 *     Click Deploy, allow the permissions, and copy the "Web app URL" (ends with /exec).
 *  4. Put that URL in GUESTBOOK_URL in index.html.
 *
 * Every message becomes a row in the sheet. To hide a message from the page, delete its row.
 */

const MAX_SHOWN = 200;

function sheet_() {
  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheets()[0];
  if (sh.getLastRow() === 0) sh.appendRow(["Date", "Nom", "Message"]);
  return sh;
}

// Stop text like "=HYPERLINK(...)" from being treated as a formula in the sheet.
function clean_(value, max) {
  let s = String(value || "").trim().slice(0, max);
  if (/^[=+\-@]/.test(s)) s = "'" + s;
  return s;
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

// GET: newest messages first, used by the page to show the wishes.
function doGet() {
  const rows = sheet_().getDataRange().getValues().slice(1).filter(r => r[1] && r[2]);
  const out = rows.reverse().slice(0, MAX_SHOWN).map(r => ({
    date: r[0] instanceof Date ? r[0].toISOString() : String(r[0]),
    name: String(r[1]).replace(/^'/, ""),
    message: String(r[2]).replace(/^'/, "")
  }));
  return json_(out);
}

// POST: a guest sends a message (fields: name, message).
function doPost(e) {
  const p = (e && e.parameter) || {};
  const name = clean_(p.name, 60);
  const message = clean_(p.message, 500);
  if (!name || !message) return json_({ ok: false });
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    sheet_().appendRow([new Date(), name, message]);
  } finally {
    lock.releaseLock();
  }
  return json_({ ok: true });
}
