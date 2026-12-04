/**
 * Retreat registrations → Google Sheet
 * 1. Create a new Google Sheet (name it e.g. "Ubeji Retreat 2026 Registrations").
 * 2. In the sheet: Extensions → Apps Script. Delete what's there and paste ALL of this.
 * 3. Click Deploy → New deployment → type "Web app".
 *      Execute as: Me      Who has access: Anyone
 *    Click Deploy, allow the permissions, and COPY the Web app URL.
 * 4. In index.html, paste that URL into:  sheetURL: "https://script.google.com/macros/s/....../exec",
 */
const SHEET_NAME = "Registrations";
const HEADERS = ["Time", "Full name", "Phone", "Member / invitee", "Church", "District church",
                 "Group district church", "Invited by", "Category", "Stay", "People"];

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sh = ss.getSheetByName(SHEET_NAME) || ss.insertSheet(SHEET_NAME);
    if (sh.getLastRow() === 0) {
      sh.appendRow(HEADERS);
      sh.getRange(1, 1, 1, HEADERS.length).setFontWeight("bold").setBackground("#0b2a6b").setFontColor("#ffffff");
      sh.setFrozenRows(1);
    }
    const p = e.parameter;
    sh.appendRow([new Date(), p.name, "'" + (p.phone || ""), p.status, p.church, p.district,
                  p.group, p.inviter, p.category, p.stay, p.people]);
    return ContentService.createTextOutput(JSON.stringify({ ok: true })).setMimeType(ContentService.MimeType.JSON);
  } finally {
    lock.releaseLock();
  }
}
