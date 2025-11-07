function doGet(e) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Sheet1");
  const data = sheet.getDataRange().getValues();

  const json = data.slice(1).map(function(row) {
    return {
      fname: row[0],
      lname: row[1],
      tel: row[2],
      date: row[3]
    }
  })

  return ContentService.createTextOutput(
    JSON.stringify(json)
    ).setMimeType(ContentService.MimeType.JSON);
}
