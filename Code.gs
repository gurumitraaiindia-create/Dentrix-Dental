/**
 * Receives name, email, and phone as URL query parameters and logs them in
 * the "Responses" tab of this spreadsheet-bound Apps Script project.
 */
function doGet(e) {
  return saveResponse_(e);
}

function doPost(e) {
  return saveResponse_(e);
}

function saveResponse_(e) {
  try {
    var params = (e && e.parameter) || {};
    var name = params.name || '';
    var email = params.email || '';
    var phone = params.phone || '';

    var spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = spreadsheet.getSheetByName('Responses');

    if (!sheet) {
      sheet = spreadsheet.insertSheet('Responses');
      sheet.getRange(1, 1, 1, 4)
        .setValues([['Timestamp', 'Name', 'Email', 'Phone']])
        .setFontWeight('bold');
    }

    sheet.appendRow([new Date(), name, email, phone]);
    return jsonResponse_({ success: true });
  } catch (error) {
    return jsonResponse_({ success: false, error: error.message });
  }
}

function jsonResponse_(data) {
  return ContentService
    .createTextOutput(JSON.stringify(data))
    .setMimeType(ContentService.MimeType.JSON);
}
