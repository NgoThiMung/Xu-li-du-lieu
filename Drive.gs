function getOrCreateFolder(parent, name) {
  if (!name || name.toString().trim() === "")
    throw new Error("❌ Thiếu tên thư mục con.");
  const folders = parent.getFoldersByName(name);
  return folders.hasNext() ? folders.next() : parent.createFolder(name);
}

function createNestedFolder(khuVuc, truong, thang) {
  // Ghi log để kiểm tra đầu vào
  Logger.log("🔍 Kiểm tra đầu vào:");
  Logger.log("📁 Khu vực: " + khuVuc);
  Logger.log("🏫 Trường: " + truong);
  Logger.log("📆 Tháng: " + thang);

  if (!khuVuc || !truong || !thang) {
    throw new Error("❌ Thiếu thông tin khu vực, trường hoặc tháng.");
  }

  const rootName = "Nhận xét BC theo khu vực";
  const root = DriveApp.getFoldersByName(rootName).hasNext()
    ? DriveApp.getFoldersByName(rootName).next()
    : DriveApp.createFolder(rootName);

  const khuVucFolder = getOrCreateFolder(root, khuVuc);
  const truongFolder = getOrCreateFolder(khuVucFolder, truong);
  const thangFolder = getOrCreateFolder(truongFolder, `Tháng ${thang}`);

  return thangFolder;
}

function getDanhSachKhuVuc() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("0. Setting");
  const values = sheet.getRange("B6:B").getValues().flat()
    .filter(x => x && x.toString().trim() !== '' && x !== "Tất cả");
  return values;
}

function uploadFileToDrive(data) {
  Logger.log("🧪 Dữ liệu nhận được: " + JSON.stringify(data));

  const { khuVuc, truong, thang, giaiDoan, fileName, mimeType, base64 } = data;

  if (!khuVuc || !truong || !thang || isNaN(thang) || !base64) {
    throw new Error("❌ Dữ liệu không hợp lệ: " + JSON.stringify(data));
  }

  const folder = createNestedFolder(khuVuc, truong, thang);
  const folderUrl = folder.getUrl();

  let finalFileName = fileName;
  let count = 1;
  while (folder.getFilesByName(finalFileName).hasNext()) {
    const ext = fileName.lastIndexOf('.') !== -1 ? fileName.substring(fileName.lastIndexOf('.')) : '';
    const nameOnly = fileName.lastIndexOf('.') !== -1 ? fileName.substring(0, fileName.lastIndexOf('.')) : fileName;
    finalFileName = `${nameOnly} (${count})${ext}`;
    count++;
  }

  const blob = Utilities.newBlob(Utilities.base64Decode(base64), mimeType, finalFileName);
  const tempFile = folder.createFile(blob);

  // ✅ Convert Excel → Google Sheet
  const converted = Drive.Files.insert(
    {
      title: finalFileName,
      mimeType: MimeType.GOOGLE_SHEETS,
      parents: [{ id: folder.getId() }]
    },
    blob
  );
  Utilities.sleep(2000); // Delay 2 giây để file convert xong
  const fileUrl = `https://docs.google.com/spreadsheets/d/${converted.id}`;
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Tạo nhận xét");

  const tuNgay = giaiDoan === "Giai đoạn 1" ? sheet.getRange("B5").getValue() : sheet.getRange("B7").getValue();
  const denNgay = giaiDoan === "Giai đoạn 1" ? sheet.getRange("E5").getValue() : sheet.getRange("E7").getValue();

  const tuDenNgayStr = tuNgay && denNgay
    ? Utilities.formatDate(new Date(tuNgay), Session.getScriptTimeZone(), "dd/MM/yyyy") + " → " +
      Utilities.formatDate(new Date(denNgay), Session.getScriptTimeZone(), "dd/MM/yyyy")
    : "";

  const chipText = tuDenNgayStr.replace(/"/g, '""');
  const formula = `=HYPERLINK("${fileUrl}"; "📄 ${chipText}")`;
  const nguoiTao = Session.getActiveUser().getEmail();
  const ngayTao = new Date();

  const lastRow = sheet.getLastRow();
  let dataRange = [];
  if (lastRow >= 10) {
    dataRange = sheet.getRange(10, 2, lastRow - 9, 3).getValues(); // B10:D
  }

  let found = false;
  for (let i = 0; i < dataRange.length; i++) {
    const [kv, tr, th] = dataRange[i];
    if (kv === khuVuc && tr === truong && parseInt(th) === parseInt(thang)) {
      const row = i + 10;
      const col = giaiDoan === "Giai đoạn 1" ? 5 : 6;
      sheet.getRange(row, col).setFormula(formula);
      sheet.getRange(row, 7).setValue(nguoiTao); // G
      sheet.getRange(row, 8).setValue(ngayTao);  // H
      sheet.getRange(row, 12).setFormula(`=HYPERLINK("${folderUrl}"; "📁 Thư mục")`); // L
      found = true;
      break;
    }
  }

  if (!found) {
    let row = 10;
    while (sheet.getRange(row, 2).getValue() !== "" && row < 1000) {
      row++;
    }

    const stt = row - 9;
    const values = Array(12).fill(""); // A → L
    values[0] = stt;
    values[1] = khuVuc;
    values[2] = truong;
    values[3] = parseInt(thang);
    values[4] = giaiDoan === "Giai đoạn 1" ? formula : "";
    values[5] = giaiDoan === "Giai đoạn 2" ? formula : "";
    values[6] = nguoiTao;
    values[7] = ngayTao;
    values[11] = `=HYPERLINK("${folderUrl}"; "📁 Thư mục")`; // L

    sheet.getRange(row, 1, 1, 12).setValues([values]);
  }

  tempFile.setTrashed(true);

  return `✅ Đã tải và chuyển đổi file "${finalFileName}" sang Google Sheet, đồng thời chèn link vào ${giaiDoan}.`;
}
