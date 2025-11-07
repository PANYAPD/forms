function doPost(e) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Sheet1");
  const data = JSON.parse(e.postData.contents);

  let nextRow = sheet.getLastRow() + 1;
  if (nextRow < 2) nextRow = 2;

  sheet.getRange(nextRow, 1).setValue(data.fname);
  sheet.getRange(nextRow, 2).setValue(data.lname);
  sheet.getRange(nextRow, 3).setValue(data.tel);
  sheet.getRange(nextRow, 4).setValue(new Date());

  return ContentService.createTextOutput(
    JSON.stringify({
      status: "success",
      message: "บันทึกข้อมูลเรียบร้อย!"
    })
  ).setMimeType(ContentService.MimeType.JSON);
}
