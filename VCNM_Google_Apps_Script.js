// ═══════════════════════════════════════════════════════════════════
// VINTAGE CLOTHING NEAR ME — Book of Standards Signature Receiver
// Google Apps Script — Deploy as Web App
// ═══════════════════════════════════════════════════════════════════
//
// SETUP INSTRUCTIONS (5 minutes):
//
// 1. Go to https://script.google.com and click "New project"
// 2. Delete the default code and paste this entire file
// 3. Click the project name at top-left, rename it to:
//    "VCNM Book of Standards Receiver"
// 4. Click the 💾 save icon (or Ctrl+S / Cmd+S)
// 5. Click "Deploy" → "New deployment"
// 6. Click the gear icon ⚙️ next to "Select type" → choose "Web app"
// 7. Set these options:
//    - Description: "Book of Standards signature receiver"
//    - Execute as: "Me" (your Google account)
//    - Who has access: "Anyone"
//      (This allows the HTML form to send data without Google login.
//       The URL is secret — only people with the link can submit.)
// 8. Click "Deploy"
// 9. Click "Authorize access" → choose your Google account → Allow
// 10. Copy the Web App URL (looks like: https://script.google.com/macros/s/XXXXX/exec)
// 11. Paste that URL into the HTML file where it says:
//     const GOOGLE_APPS_SCRIPT_URL = 'YOUR_APPS_SCRIPT_URL_HERE';
//
// DONE! Signed PDFs will now auto-save to your Google Drive.
//
// ═══════════════════════════════════════════════════════════════════

// ─── CONFIGURATION ───
// Change this folder name if you want PDFs saved somewhere else.
const FOLDER_NAME = 'VCNM Employee Acknowledgments';

// ─── MAIN HANDLER ───
function doPost(e) {
  try {
    // Parse the incoming data
    const data = JSON.parse(e.postData.contents);

    const filename = data.filename || 'Unsigned_Document.pdf';
    const pdfBase64 = data.pdfBase64;
    const employeeName = data.employeeName || 'Unknown';
    const employeeEmail = data.employeeEmail || '';
    const employeePhone = data.employeePhone || '';
    const signedAt = data.signedAt || new Date().toISOString();

    // Get or create the target folder
    const folder = getOrCreateFolder(FOLDER_NAME);

    // Decode the base64 PDF and save it
    const pdfBlob = Utilities.newBlob(
      Utilities.base64Decode(pdfBase64),
      'application/pdf',
      filename
    );

    const file = folder.createFile(pdfBlob);

    // Add a description to the file with employee info
    file.setDescription(
      'Employee: ' + employeeName + '\n' +
      'Email: ' + employeeEmail + '\n' +
      'Phone: ' + employeePhone + '\n' +
      'Signed: ' + signedAt + '\n' +
      'Document: Book of Standards v1.0'
    );

    // Log to the tracking spreadsheet
    logSignature(employeeName, employeeEmail, employeePhone, signedAt, file.getUrl());

    // Return success
    return ContentService
      .createTextOutput(JSON.stringify({
        status: 'success',
        message: 'PDF saved to Google Drive',
        fileUrl: file.getUrl()
      }))
      .setMimeType(ContentService.MimeType.JSON);

  } catch (error) {
    return ContentService
      .createTextOutput(JSON.stringify({
        status: 'error',
        message: error.toString()
      }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}

// Handle GET requests (for testing — visit the URL in browser to verify it's deployed)
function doGet(e) {
  return ContentService
    .createTextOutput(JSON.stringify({
      status: 'ok',
      message: 'VCNM Book of Standards receiver is active.',
      folder: FOLDER_NAME
    }))
    .setMimeType(ContentService.MimeType.JSON);
}

// ─── HELPER: Get or create folder ───
function getOrCreateFolder(name) {
  const folders = DriveApp.getFoldersByName(name);
  if (folders.hasNext()) {
    return folders.next();
  }
  return DriveApp.createFolder(name);
}

// ─── HELPER: Log signature to a tracking spreadsheet ───
function logSignature(name, email, phone, signedAt, fileUrl) {
  const SHEET_NAME = 'VCNM Signature Log';

  // Find or create the spreadsheet
  let spreadsheet;
  const files = DriveApp.getFilesByName(SHEET_NAME);

  if (files.hasNext()) {
    spreadsheet = SpreadsheetApp.open(files.next());
  } else {
    // Create new spreadsheet in the same folder
    spreadsheet = SpreadsheetApp.create(SHEET_NAME);

    // Move it to the acknowledgments folder
    const folder = getOrCreateFolder(FOLDER_NAME);
    const ssFile = DriveApp.getFileById(spreadsheet.getId());
    folder.addFile(ssFile);
    DriveApp.getRootFolder().removeFile(ssFile);

    // Set up headers
    const sheet = spreadsheet.getActiveSheet();
    sheet.appendRow([
      'Employee Name',
      'Email',
      'Phone',
      'Signed At (UTC)',
      'PDF Link',
      'Received At'
    ]);

    // Bold the header row
    sheet.getRange('1:1').setFontWeight('bold');
    sheet.setFrozenRows(1);

    // Auto-resize columns
    for (let i = 1; i <= 6; i++) {
      sheet.autoResizeColumn(i);
    }
  }

  // Append the new signature record
  const sheet = spreadsheet.getActiveSheet();
  sheet.appendRow([
    name,
    email,
    phone,
    signedAt,
    fileUrl,
    new Date().toISOString()
  ]);
}
