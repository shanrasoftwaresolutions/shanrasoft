// SHANRA enquiry form -> Google Sheet + email notification
// Setup: Google Sheet > Extensions > Apps Script > paste this > Deploy > New deployment
// > Web app, Execute as: Me, Who has access: Anyone > copy the URL into SHEET_URL in shanra-website.html

const NOTIFY_EMAIL = "shanrasoftwaresolutions@gmail.com";
const SHEET_ID = "1dUmudRTqhG_jkueMfI71GOT2l_nVFkLFf-bN8rbiOqM";

function doPost(e) {
  const p = e.parameter;
  const sheet = SpreadsheetApp.openById(SHEET_ID).getSheets()[0];
  if (sheet.getLastRow() === 0) {
    sheet.appendRow(["Date", "Name", "Phone", "Email", "Service", "Details", "Page"]);
  }
  sheet.appendRow([new Date(), p.name, p.phone, p.email, p.service, p.details, p.page]);

  MailApp.sendEmail({
    to: NOTIFY_EMAIL,
    replyTo: p.email || NOTIFY_EMAIL,
    subject: "New enquiry: " + p.service + " - " + p.name,
    body:
      "Name: " + p.name + "\n" +
      "Phone: " + p.phone + "\n" +
      "Email: " + (p.email || "-") + "\n" +
      "Service: " + p.service + "\n" +
      "Details: " + (p.details || "-") + "\n\n" +
      "Sheet: " + SpreadsheetApp.openById(SHEET_ID).getUrl()
  });

  return ContentService.createTextOutput("ok");
}
