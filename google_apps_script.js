// Instructions:
// 1. Open your Google Sheet.
// 2. Click on Extensions > Apps Script in the top menu.
// 3. Delete any existing code in the Code.gs file.
// 4. Paste this entire script into the editor.
// 5. Click the Save icon (or press Ctrl+S / Cmd+S).
// 6. Click on Deploy > New deployment at the top right.
// 7. Click the 'Select type' gear icon and choose 'Web app'.
// 8. Under 'Execute as', select 'Me (your email)'.
// 9. Under 'Who has access', select 'Anyone'.
// 10. Click Deploy.
// 11. You will be prompted to authorize access. Follow the prompts (Review permissions -> Choose account -> Advanced -> Go to script (unsafe) -> Allow).
// 12. Copy the 'Web app URL' provided.
// 13. Paste that URL into the 'GOOGLE_SCRIPT_URL' variable in your index.html file.

const SHEET_NAME = 'Sheet1'; // Change this if your sheet tab has a different name

function doPost(e) {
  try {
    const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAME);
    
    // Parse the payload sent from the form
    const data = JSON.parse(e.postData.contents);
    
    // Check if the sheet is empty, if so, add headers
    if (sheet.getLastRow() === 0) {
      sheet.appendRow([
        "Timestamp",
        "Company Name",
        "Full Name",
        "Phone Number",
        "Email Address",
        "Residential Address",
        "Finance Required",
        "Has Updated Financial Records (6 months)"
      ]);
      // Optional: make the header row bold and give it a slight background color
      sheet.getRange(1, 1, 1, 8).setFontWeight("bold").setBackground("#f3f4f6");
    }
    
    // Append the new submission to the sheet
    sheet.appendRow([
      data.timestamp || new Date().toLocaleString(),
      data.company || "",
      data.fullname || "",
      data.phone || "",
      data.email || "",
      data.address || "",
      data.amount || "",
      data.records || ""
    ]);
    
    // Return a success JSON response
    return ContentService.createTextOutput(JSON.stringify({ "status": "success" }))
      .setMimeType(ContentService.MimeType.JSON);
    
  } catch (error) {
    // Return an error JSON response if something goes wrong
    return ContentService.createTextOutput(JSON.stringify({ "status": "error", "message": error.message }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}
