function doGet() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();
  const data = sheet.getDataRange().getValues();
  
  const headers = data[0];
  const jsonArray = [];

  for (let i = 1; i < data.length; i++) {
    const row = data[i];
    
    if (row[4] !== '') {
      let obj = {};
      headers.forEach((header, index) => {
        obj[header] = row[index];
      });
      jsonArray.push(obj);
    }
  }

  return ContentService
           .createTextOutput(JSON.stringify(jsonArray))
           .setMimeType(ContentService.MimeType.JSON);
}
