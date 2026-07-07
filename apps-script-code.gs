// Extensions > Apps Script > paste this > Deploy > New deployment > Web app
// Execute as: Me | Who has access: Anyone
// Copy the resulting /exec URL into index.html and news-detail.html (FEED_URL)

function doGet(e) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Sheet1');
  const data = sheet.getDataRange().getValues();
  const headers = data.shift(); // first row = column names

  const items = data
    .filter(row => row[0]) // skip blank rows
    .map(row => {
      const obj = {};
      headers.forEach((header, i) => {
        obj[header] = row[i];
      });
      obj.body = String(obj.body || '').split('||').map(s => s.trim()).filter(Boolean);
      obj.tags = String(obj.tags || '').split(',').map(s => s.trim()).filter(Boolean);
      return obj;
    });

  return ContentService
    .createTextOutput(JSON.stringify(items))
    .setMimeType(ContentService.MimeType.JSON);
}
