// Google Apps Script: receives RSVP posts from the wedding site, appends a row
// to the bound Google Sheet and emails the owner. See README for setup.
const NOTIFY_EMAIL = "";  // optional: email to notify on each reply (blank = the script owner)

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const d = JSON.parse(e.postData.contents);
    const sh = SpreadsheetApp.getActiveSpreadsheet().getSheets()[0];
    if (sh.getLastRow() === 0) {
      sh.appendRow(["Time", "Coming", "Name", "Phone", "Members", "Marriage (3 Feb)", "Reception (6 Feb)", "Note"]);
    }
    const row = [new Date(), d.coming, d.name, d.phone, d.members, d.marriage, d.reception, d.note]
      .map(v => (typeof v === "string" && /^[=+\-@]/.test(v)) ? "'" + v : v);  // block formula injection
    sh.appendRow(row);
    MailApp.sendEmail(NOTIFY_EMAIL || Session.getEffectiveUser().getEmail(),
      "RSVP: " + d.name + " – " + d.coming,
      "Coming: " + d.coming + "\nName: " + d.name + "\nPhone: " + d.phone + "\nMembers: " + d.members +
      "\nMarriage (3 Feb): " + d.marriage + "\nReception (6 Feb): " + d.reception + "\nNote: " + d.note);
    return ContentService.createTextOutput(JSON.stringify({ ok: true })).setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    return ContentService.createTextOutput(JSON.stringify({ ok: false })).setMimeType(ContentService.MimeType.JSON);
  } finally {
    lock.releaseLock();
  }
}
