function onOpen() {
  const ui = SpreadsheetApp.getUi();
  ui.createMenu("📁 Tùy chọn")
    .addItem("📤 Thêm file vào thư mục", "showDriveUploadForm")
    .addItem("📝 Tạo nhận xét", "taoNhanXetBangLuaChonUI")
    .addToUi();
}

function showDriveUploadForm() {
  const html = HtmlService.createHtmlOutputFromFile('UploadForm')
    .setWidth(450)
    .setHeight(520);
  SpreadsheetApp.getUi().showModalDialog(html, 'Thêm file vào thư mục');
}

function include(filename) {
  return HtmlService.createHtmlOutputFromFile(filename).getContent();
}

function getDanhSachKhuVuc() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('0. Setting');
  const data = sheet.getRange("B6:B").getValues();
  const khuVucSet = new Set();

  for (let i = 0; i < data.length; i++) {
    const khuVuc = data[i][0];
    if (khuVuc && khuVuc.toString().trim() !== '' && khuVuc.toString().toLowerCase() !== 'tất cả') {
      khuVucSet.add(khuVuc.toString().trim());
    }
  }

  return Array.from(khuVucSet);
}
