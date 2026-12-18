// Google Apps Script RSVP receiver
// 1) Create a Google Sheet, then Extensions > Apps Script.
// 2) Paste this code. Replace ADMIN_EMAIL with the email address that should receive alerts.
// 3) In Project Settings > Script Properties, add SHEET_ID = your spreadsheet ID.
// 4) Deploy > New deployment > Web app; Execute as: Me; Who has access: Anyone.
// 5) Copy the Web App URL into RSVP_ENDPOINT in index.html and redeploy your website.

const ADMIN_EMAIL = "REPLACE_WITH_YOUR_EMAIL";

function doPost(e) {
  const data = JSON.parse(e.postData.contents || "{}");
  const first = String(data.firstName || "").trim();
  const last = String(data.lastName || "").trim();
  const attendance = String(data.attendance || "").trim();
  const dietary = String(data.dietary || "").trim();

  if (!first || !last || !attendance) {
    return ContentService.createTextOutput(JSON.stringify({ok:false, message:"Missing required fields"}))
      .setMimeType(ContentService.MimeType.JSON);
  }

  const sheetId = PropertiesService.getScriptProperties().getProperty("SHEET_ID");
  if (!sheetId) throw new Error("Set SHEET_ID in Script Properties.");
  const ss = SpreadsheetApp.openById(sheetId);
  const sheet = ss.getSheetByName("RSVPs") || ss.insertSheet("RSVPs");
  if (sheet.getLastRow() === 0) {
    sheet.appendRow(["Submitted at (Manila)", "First name", "Last name", "Attendance", "Dietary notes"]);
  }

  const submitted = new Date();
  sheet.appendRow([Utilities.formatDate(submitted, "Asia/Manila", "yyyy-MM-dd HH:mm:ss"), first, last, attendance, dietary]);

  if (ADMIN_EMAIL && !ADMIN_EMAIL.startsWith("REPLACE_")) {
    MailApp.sendEmail({
      to: ADMIN_EMAIL,
      subject: "New wedding RSVP: " + first + " " + last,
      body: "A new RSVP was received.\n\nName: " + first + " " + last +
            "\nAttendance: " + attendance + "\nDietary notes: " + (dietary || "None") +
            "\nSubmitted: " + Utilities.formatDate(submitted, "Asia/Manila", "MMMM d, yyyy 'at' h:mm a")
    });
  }

  return ContentService.createTextOutput(JSON.stringify({ok:true})).setMimeType(ContentService.MimeType.JSON);
}
