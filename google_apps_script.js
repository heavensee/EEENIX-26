/**
 * Google Apps Script for Sympo Registration Form with File Upload
 * 
 * INSTRUCTIONS:
 * 1. Go to Google Sheets and create a new spreadsheet.
 * 2. Name the sheet (tab) "Registrations".
 * 3. Add the following headers in row 1:
 *    A1: Timestamp
 *    B1: Name
 *    C1: College
 *    D1: Department
 *    E1: Phone
 *    F1: Email
 *    G1: PaymentStatus
 *    H1: Receipt URL
 * 4. Go to Extensions > Apps Script.
 * 5. Delete the existing code and paste this entire script.
 * 6. Click "Deploy" (top right) > "New deployment".
 * 7. Choose type "Web App".
 * 8. Set "Execute as" to "Me".
 * 9. Set "Who has access" to "Anyone".
 * 10. Click "Deploy" and authorize the app when prompted.
 *     (It will require permission to view and manage Google Drive files in order to save the screenshots)
 * 11. Copy the resulting "Web app URL".
 * 12. Paste the URL into `sympo.html` replacing `YOUR_GOOGLE_APPS_SCRIPT_WEB_APP_URL_HERE`.
 */

const sheetName = 'Registrations';

function doPost(e) {
  try {
    const doc = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = doc.getSheetByName(sheetName);

    // Create or get folder
    const folderName = "Symposium_Receipts";
    let folders = DriveApp.getFoldersByName(folderName);
    let folder = folders.hasNext() ? folders.next() : DriveApp.createFolder(folderName);

    const timestamp = new Date();

    // Extract parameters
    const name = e.parameter.Name || '';
    const college = e.parameter.College || '';
    const department = e.parameter.Department || '';
    const phone = e.parameter.Phone || '';
    const email = e.parameter.Email || '';
    const paymentStatus = e.parameter.PaymentStatus || '';
    const teamMembers = e.parameter.TeamMembers || '';

    let fileUrl = '';

    // Handle the screenshot file if provided
    if (e.parameter.FileBase64) {
      const decoded = Utilities.base64Decode(e.parameter.FileBase64);
      // Give the file a name containing the participant's name and phone number
      const safeName = name.replace(/[^a-zA-Z0-9]/g, '_');
      const filename = safeName + "_" + (e.parameter.FileName || "receipt.png");
      const blob = Utilities.newBlob(decoded, e.parameter.MimeType || 'image/png', filename);

      const file = folder.createFile(blob);
      // Optional: Set sharing so anyone with the link can view it (useful for admins without Drive access)
      file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
      fileUrl = file.getUrl();
    }

    // Append to the next available row
    sheet.appendRow([timestamp, name, college, department, phone, email, paymentStatus, fileUrl, teamMembers]);

    return ContentService.createTextOutput(JSON.stringify({ 'result': 'success', 'fileUrl': fileUrl }))
      .setMimeType(ContentService.MimeType.JSON);

  } catch (error) {
    return ContentService.createTextOutput(JSON.stringify({ 'result': 'error', 'error': error.toString() }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}

// Optional: Add a doGet to verify the script is running if someone visits the URL directly
function doGet(e) {
  return ContentService.createTextOutput("The Sympo Registration Web App is running.");
}
