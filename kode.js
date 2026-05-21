// Nama-nama Sheet
const SH_USERS = "Users";
const SH_BERITA = "Berita";
const SH_GALERI = "Galeri";
const SH_PENGURUS = "Pengurus";
const SH_PENDAFTAR = "Pendaftar";

// FUNGSI WAJIB: Jalankan fungsi ini SATU KALI saja dari editor GAS
// untuk membuat semua sheet dan header secara otomatis.
function setupDatabase() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  
  // Array konfigurasi sheets
  const sheetsConfig = [
    { name: SH_USERS, headers: ["id", "username", "password", "role"] },
    { name: SH_BERITA, headers: ["id", "tanggal", "judul", "gambar", "konten"] },
    { name: SH_GALERI, headers: ["id", "nama", "gambar"] },
    { name: SH_PENGURUS, headers: ["id", "nama", "jabatan", "foto"] },
    { name: SH_PENDAFTAR, headers: ["id", "timestamp", "nama", "wa", "alasan"] }
  ];

  sheetsConfig.forEach(config => {
    let sheet = ss.getSheetByName(config.name);
    if (!sheet) {
      sheet = ss.insertSheet(config.name);
      sheet.appendRow(config.headers);
      // Format header agar rapi
      sheet.getRange(1, 1, 1, config.headers.length).setFontWeight("bold").setBackground("#d9ead3");
      sheet.setFrozenRows(1);
    }
  });

  // Masukkan default Admin jika belum ada
  const userSheet = ss.getSheetByName(SH_USERS);
  const data = userSheet.getDataRange().getValues();
  if (data.length <= 1) { // Hanya ada header
    userSheet.appendRow(["U1", "admin", "admin2026", "admin"]);
  }
  
  Logger.log("Setup Database Berhasil! Silakan Deploy Web App.");
}

// Endpoint untuk menerima HTTP Request (CORS handled via Post Body text/plain)
function doPost(e) {
  let response = { status: "error", message: "Unknown Error", data: null };
  
  try {
    // Parser data dari Frontend (text/plain body)
    const requestData = JSON.parse(e.postData.contents);
    const action = requestData.action;
    const payload = requestData.payload || {};

    if (action === 'getPublicData') {
      response = getPublicData();
    } else if (action === 'login') {
      response = doLogin(payload.username, payload.password);
    } else if (action === 'addPendaftar') {
      response = insertPendaftar(payload.data);
    } 
    // ADMIN ACTIONS (Membutuhkan verifikasi kredensial di setiap request)
    else if (isAdminValid(payload.user, payload.pass)) {
      if (action === 'getAdminData') response = getAdminData();
      else if (action === 'saveBerita') response = saveRecord(SH_BERITA, payload.data);
      else if (action === 'deleteBerita') response = deleteRecord(SH_BERITA, payload.id);
      else if (action === 'saveGaleri') response = saveRecord(SH_GALERI, payload.data);
      else if (action === 'deleteGaleri') response = deleteRecord(SH_GALERI, payload.id);
      else if (action === 'savePengurus') response = saveRecord(SH_PENGURUS, payload.data);
      else if (action === 'deletePengurus') response = deleteRecord(SH_PENGURUS, payload.id);
      else if (action === 'deletePendaftar') response = deleteRecord(SH_PENDAFTAR, payload.id);
      else response.message = "Action Admin tidak dikenali.";
    } else {
      response = { status: "error", message: "Akses Ditolak! Kredensial Admin tidak valid." };
    }
  } catch (error) {
    response = { status: "error", message: error.toString() };
  }

  return ContentService.createTextOutput(JSON.stringify(response))
                       .setMimeType(ContentService.MimeType.JSON);
}

// Untuk jaga-jaga jika ada GET request terkirim
function doGet(e) {
  return ContentService.createTextOutput(JSON.stringify({status: "error", message: "Use POST method."})).setMimeType(ContentService.MimeType.JSON);
}

// Verifikasi Login (Membaca Sheet Users)
function doLogin(username, password) {
  const data = getSheetData(SH_USERS);
  for (let i = 0; i < data.length; i++) {
    if (data[i].username === username && data[i].password === password) {
      return { status: "success", data: { username: username, role: data[i].role }, message: "Login OK" };
    }
  }
  return { status: "error", message: "Username atau Password salah." };
}

// Fungsi Internal Verifikasi Admin untuk aksi CRUD
function isAdminValid(username, password) {
  if(!username || !password) return false;
  const data = getSheetData(SH_USERS);
  return data.some(user => user.username === username && user.password === password && user.role === 'admin');
}

// Mengambil Data untuk Halaman Publik
function getPublicData() {
  const berita = getSheetData(SH_BERITA);
  // Balikkan urutan berita agar yang terbaru di atas
  berita.reverse(); 
  return {
    status: "success",
    data: {
      berita: berita,
      galeri: getSheetData(SH_GALERI).reverse(),
      pengurus: getSheetData(SH_PENGURUS)
    }
  };
}

// Mengambil Semua Data untuk Dasbor Admin
function getAdminData() {
  const data = getPublicData().data;
  data.pendaftar = getSheetData(SH_PENDAFTAR).reverse(); // Ambil juga pendaftar
  return { status: "success", data: data };
}

// Menyimpan Pendaftaran Anggota Baru
function insertPendaftar(data) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(SH_PENDAFTAR);
  const id = "DF" + new Date().getTime();
  
  // Format Tanggal Waktu Jakarta
  const timestamp = Utilities.formatDate(new Date(), "Asia/Jakarta", "dd/MM/yyyy HH:mm");
  
  sheet.appendRow([id, timestamp, data.nama, data.wa, data.alasan]);
  return { status: "success", message: "Pendaftaran berhasil!" };
}

// FUNGSI UNIVERSAL SIMPAN (Add/Edit)
function saveRecord(sheetName, itemData) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(sheetName);
  const dataRange = sheet.getDataRange().getValues();
  
  // Mapping objek ke array berdasarkan header sheet
  const headers = dataRange[0];
  
  if (itemData.id) {
    // EDIT MODE
    for (let r = 1; r < dataRange.length; r++) {
      if (dataRange[r][0] == itemData.id) {
        let rowArray = headers.map(h => itemData[h] !== undefined ? itemData[h] : dataRange[r][headers.indexOf(h)]);
        sheet.getRange(r + 1, 1, 1, rowArray.length).setValues([rowArray]);
        return { status: "success", message: "Data diupdate!" };
      }
    }
  } 
  
  // ADD MODE (Jika ID tidak ada atau tidak ditemukan)
  itemData.id = sheetName.charAt(0) + new Date().getTime();
  let rowArray = headers.map(h => itemData[h] !== undefined ? itemData[h] : "");
  sheet.appendRow(rowArray);
  
  return { status: "success", message: "Data baru ditambahkan!" };
}

// FUNGSI UNIVERSAL HAPUS
function deleteRecord(sheetName, id) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(sheetName);
  const dataRange = sheet.getDataRange().getValues();
  
  for (let r = 1; r < dataRange.length; r++) {
    if (dataRange[r][0] == id) {
      sheet.deleteRow(r + 1); // +1 karena index JS mulai 0, row Sheet mulai 1
      return { status: "success", message: "Data dihapus!" };
    }
  }
  return { status: "error", message: "Data tidak ditemukan." };
}

// Helper: Convert Sheet to Array of Objects
function getSheetData(sheetName) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(sheetName);
  if (!sheet) return [];
  const data = sheet.getDataRange().getValues();
  if (data.length <= 1) return [];
  
  const headers = data[0];
  const result = [];
  
  for (let i = 1; i < data.length; i++) {
    let obj = {};
    for (let j = 0; j < headers.length; j++) {
      obj[headers[j]] = data[i][j];
    }
    result.push(obj);
  }
  return result;
}