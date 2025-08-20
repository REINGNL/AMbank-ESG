function doGet() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Courses"); // << match tab name
  if (!sheet) {
    return ContentService.createTextOutput("Sheet not found");
  }

  const data = sheet.getDataRange().getValues();
  const headers = data[0];
  const rows = data.slice(1);

  const result = rows.map(row => {
    let obj = {};
    headers.forEach((header, i) => {
      obj[header] = row[i];
    });
    return obj;
  });

  return ContentService
    .createTextOutput(JSON.stringify(result))
    .setMimeType(ContentService.MimeType.JSON);
}
