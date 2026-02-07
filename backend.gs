function doGet() {
  return HtmlService.createTemplateFromFile('Index')
    .evaluate()
    .setTitle('LAUNDRY PRO DASHBOARD')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

const MASTER_FOLDER_ID = "1Sx7BEcpFKU6tRosxqKvM9zu8h7-dQiN0";

function getLaundryData() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName("Transaksi");
  if (!sheet) return [];
  const data = sheet.getDataRange().getValues();
  data.shift(); 
  
  return data.map(r => [
    r[0] instanceof Date ? Utilities.formatDate(r[0], "GMT+8", "yyyy-MM-dd") : "", // A: Tgl Order
    r[1], // B: Nota
    r[2], // C: Nama
    r[3], // D: Alamat
    r[4], // E: No Kamar
    r[5] ? r[5].toString().replace(',', '.') : "0", // F: Berat
    r[6], // G: Layanan
    r[7], // H: Harga
    r[8], // I: Status Order
    r[9] instanceof Date ? Utilities.formatDate(r[9], "GMT+8", "dd/MM/yyyy, HH:mm") : r[9], // J: Estimasi
    r[10] || "Belum Bayar", // K: Status Bayar
    r[11] instanceof Date ? Utilities.formatDate(r[11], "GMT+8", "yyyy-MM-dd") : "", // L: Tgl Bayar
    r[12] || "" // M: Link Folder
  ]);
}

function saveOrder(obj) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName("Transaksi");
  const tglSekarang = new Date();
  
  // FIX BERAT: Tambahkan tanda petik (') agar Sheets membacanya sebagai teks/angka murni, bukan tanggal
  const beratBersih = "'" + obj.berat.replace(',', '.');
  
  sheet.appendRow([
    tglSekarang, obj.nota, obj.nama, obj.alamat, obj.no_kamar, 
    beratBersih, obj.layanan, parseInt(obj.harga), "MASUK", 
    obj.jam_selesai, obj.status_bayar, (obj.status_bayar === "Lunas" ? tglSekarang : ""), ""
  ]);
  return true;
}

// FUNGSI UPDATE BAYAR YANG HILANG
function updatePaymentStatus(notaId) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName("Transaksi");
  const data = sheet.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    if (data[i][1].toString() == notaId.toString()) {
      sheet.getRange(i + 1, 11).setValue("Lunas");
      sheet.getRange(i + 1, 12).setValue(new Date());
      return true;
    }
  }
}

function updateOrderStatus(notaId, statusNew) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName("Transaksi");
  const data = sheet.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    if (data[i][1].toString() == notaId.toString()) {
      sheet.getRange(i + 1, 9).setValue(statusNew);
      return true;
    }
  }
}

function uploadFoto(base64Data, notaId, namaPelanggan, tipe) {
  const masterFolder = DriveApp.getFolderById(MASTER_FOLDER_ID);
  let customerFolder;
  const folders = masterFolder.getFoldersByName(namaPelanggan);
  if (folders.hasNext()) customerFolder = folders.next();
  else customerFolder = masterFolder.createFolder(namaPelanggan);
  
  const contentType = base64Data.split(",")[0].split(":")[1].split(";")[0];
  const bytes = Utilities.base64Decode(base64Data.split(",")[1]);
  const blob = Utilities.newBlob(bytes, contentType, tipe + "_" + notaId + ".jpg");
  customerFolder.createFile(blob);
  const url = customerFolder.getUrl();
  
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName("Transaksi");
  const data = sheet.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    if (data[i][1].toString() == notaId.toString()) {
      sheet.getRange(i + 1, 13).setValue(url);
      break;
    }
  }
}
