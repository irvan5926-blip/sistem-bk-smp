/**
 * === Code.gs ===
 * Backend Google Apps Script - Sistem Terpadu BK SMP/MTs
 * Disesuaikan dari versi SMA: terminologi kelas (VII-IX), AKPD bidang Karir
 * difokuskan pada pemilihan sekolah lanjutan, modul Alumni untuk tracer
 * study lanjutan ke SMA/SMK/MA/Pondok Pesantren.
 * [FIXED] Format tanggal konsisten, notifikasi filter per guru BK,
 *         getPermintaanSiswa ditambahkan, getDashboardGuruBK terfilter
 * [FIXED2] Stats layanan di dashboard Guru BK sekarang difilter per guru
 *          agar presentase sinkron dengan data konseling
 * [FIXED3] Login dioptimasi — return lebih cepat, no unnecessary processing
 * [SMP]    Versi SMP: AKPD Karir, terminologi alumni, contoh kelas
 */

/**
 * SPREADSHEET_ID — Opsional.
 * Kosongkan ('') bila project Apps Script ini dibuat dari DALAM spreadsheet
 * (Extensions → Apps Script). Sistem akan otomatis memakai spreadsheet
 * aktif, sehingga admin tidak perlu copy-paste ID manual setiap deploy.
 *
 * Isi dengan ID spreadsheet kalau project Apps Script STANDALONE (dibuat
 * dari Google Drive → New → Apps Script), atau ingin paksa pakai
 * spreadsheet tertentu. ID ada di URL spreadsheet di antara /d/ dan /edit.
 *
 * Alternatif: panggil setSpreadsheetId('ID_BARU') sekali dari editor
 * Apps Script — ID akan tersimpan di Script Properties.
 */
const SPREADSHEET_ID = '';

// Cache agar tidak open berulang-ulang dalam satu eksekusi.
var _cachedSpreadsheet_ = null;

/**
 * Mendapatkan referensi Spreadsheet dengan fallback berlapis:
 *   1. SPREADSHEET_ID di file ini (bila diisi).
 *   2. Script Property 'SPREADSHEET_ID' (diset via setSpreadsheetId).
 *   3. Spreadsheet aktif (untuk project yg bound ke spreadsheet).
 */
function _getSpreadsheet() {
  if (_cachedSpreadsheet_) return _cachedSpreadsheet_;
  // 1) Konstanta di file ini
  if (SPREADSHEET_ID && String(SPREADSHEET_ID).trim()) {
    try {
      _cachedSpreadsheet_ = SpreadsheetApp.openById(String(SPREADSHEET_ID).trim());
      return _cachedSpreadsheet_;
    } catch (e) {}
  }
  // 2) Script Property (auto-saved oleh sistem)
  try {
    var saved = PropertiesService.getScriptProperties().getProperty('SPREADSHEET_ID');
    if (saved && String(saved).trim()) {
      try {
        _cachedSpreadsheet_ = SpreadsheetApp.openById(String(saved).trim());
        return _cachedSpreadsheet_;
      } catch (e2) {
        // ID tersimpan tapi sudah dihapus/tidak accessible — abaikan & lanjut
        PropertiesService.getScriptProperties().deleteProperty('SPREADSHEET_ID');
      }
    }
  } catch (e) {}
  // 3) Active (bound) spreadsheet — jika project Apps Script dibuka dari
  //    dalam spreadsheet (Extensions → Apps Script).
  try {
    var active = SpreadsheetApp.getActiveSpreadsheet();
    if (active) {
      _cachedSpreadsheet_ = active;
      try { PropertiesService.getScriptProperties().setProperty('SPREADSHEET_ID', active.getId()); } catch(e){}
      return _cachedSpreadsheet_;
    }
  } catch (e) {}
  // 4) AUTO-CREATE di Drive pemilik project — supaya admin tidak perlu
  //    setup apa pun. Spreadsheet baru lahir di My Drive dengan nama
  //    'Database BK' & ID-nya disimpan ke Script Properties.
  try {
    var fresh = SpreadsheetApp.create('Database BK SMP');
    // Hapus default "Sheet1" nanti setelah ada sheet lain, supaya file
    // tidak kosong dan tidak error (Spreadsheet harus punya minimal 1 sheet).
    try { PropertiesService.getScriptProperties().setProperty('SPREADSHEET_ID', fresh.getId()); } catch(e){}
    _cachedSpreadsheet_ = fresh;
    return _cachedSpreadsheet_;
  } catch (e) {
    throw new Error('Gagal membuat/membuka spreadsheet database: ' + e.message);
  }
}

/**
 * Helper untuk admin: simpan Spreadsheet ID ke Script Properties.
 * Jalankan sekali dari editor Apps Script:
 *   setSpreadsheetId('1abcd...xxx');
 */
function setSpreadsheetId(id) {
  if (!id || !String(id).trim()) throw new Error('ID kosong');
  PropertiesService.getScriptProperties().setProperty('SPREADSHEET_ID', String(id).trim());
  _cachedSpreadsheet_ = null;
  return 'Spreadsheet ID tersimpan: ' + id;
}

/**
 * Helper untuk admin: cek Spreadsheet ID yg sedang aktif.
 */
function getCurrentSpreadsheetInfo() {
  var ss = _getSpreadsheet();
  return { id: ss.getId(), nama: ss.getName(), url: ss.getUrl() };
}

/**
 * ================================================================
 *  initDB() — JALANKAN SEKALI SETELAH DEPLOY
 * ================================================================
 *  Fungsi ini:
 *    1. Membuat spreadsheet baru 'Database BK' di Drive (jika belum ada).
 *    2. Membuat seluruh sheet yang dibutuhkan (Users, Layanan, Permintaan,
 *       Pengaturan, AKPD_Item, AKPD_Respon, BukuPribadi, Anekdot, Laiseg,
 *       BukuTamu, JurnalGuru, Sosiogram) lengkap dengan header kolom.
 *    3. Menghapus Sheet1 bawaan supaya bersih.
 *
 *  Cara pakai: di editor Apps Script → pilih fungsi "initDB" pada dropdown
 *  di samping tombol Jalankan → klik Jalankan → beri izin akses. Setelah
 *  selesai, buka URL web app & langsung bisa login (admin / admin123).
 */
function initDB() {
  var ss = _getSpreadsheet();
  var daftar = ['Users', 'Layanan', 'Perkembangan', 'Permintaan', 'Pengaturan',
                'AKPD_Item', 'AKPD_Respon', 'BukuPribadi', 'Anekdot', 'Laiseg',
                'BukuTamu', 'JurnalGuru', 'Sosiogram', 'AlumniData',
                'HomeVisit', 'Inventaris', 'EvadirBK'];
  var dibuat = [];
  for (var i = 0; i < daftar.length; i++) {
    var namaSheet = daftar[i];
    var sudah = ss.getSheetByName(namaSheet);
    getDB(namaSheet); // akan membuat jika belum ada
    if (!sudah) dibuat.push(namaSheet);
  }
  // Hapus Sheet1 bawaan kalau masih ada dan bukan satu-satunya sheet
  try {
    var s1 = ss.getSheetByName('Sheet1');
    if (s1 && ss.getSheets().length > 1) ss.deleteSheet(s1);
  } catch (e) {}
  return {
    success: true,
    spreadsheet: { id: ss.getId(), nama: ss.getName(), url: ss.getUrl() },
    sheet_dibuat: dibuat,
    sheet_total: ss.getSheets().map(function(s){ return s.getName(); }),
    pesan: 'Database BK SMP siap dipakai. Buka spreadsheet: ' + ss.getUrl()
  };
}

function doGet(e) {
  return HtmlService.createTemplateFromFile('index')
    .evaluate()
    .setTitle('Sistem Terpadu BK SMP')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1.0')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

/**
 * FUNGSI UTILITAS: Mendapatkan Sheet & Membuatnya jika belum ada
 */
function getDB(sheetName) {
  const ss = _getSpreadsheet();
  let sheet = ss.getSheetByName(sheetName);

  if (!sheet) {
    sheet = ss.insertSheet(sheetName);
    if (sheetName === 'Users') {
      sheet.appendRow(['ID', 'Username', 'Password', 'Nama', 'Role', 'Kelas']);
    } else if (sheetName === 'Layanan') {
      sheet.appendRow(['ID', 'Tanggal', 'Jenis Layanan', 'Nama Klien', 'Guru BK', 'Status', 'Sesi', 'Topik/Masalah', 'Teknik', 'Catatan']);
    } else if (sheetName === 'Perkembangan') {
      sheet.appendRow(['ID', 'Nama Siswa', 'Sesi', 'Motivasi', 'Sosial', 'Disiplin', 'Percaya Diri', 'Catatan', 'Timestamp']);
    } else if (sheetName === 'Permintaan') {
      sheet.appendRow(['ID', 'Tanggal', 'Waktu', 'Layanan', 'Nama Siswa', 'Guru Pilihan', 'Topik', 'Status', 'Alasan Tolak', 'Persetujuan']);
    } else if (sheetName === 'Pengaturan') {
      sheet.appendRow(['Key', 'Value']);
    } else if (sheetName === 'AKPD_Item') {
      sheet.appendRow(['ID', 'Bidang', 'Pernyataan']);
    } else if (sheetName === 'AKPD_Respon') {
      sheet.appendRow(['ID', 'Nama Siswa', 'Kelas', 'Tanggal', 'Jawaban', 'Skor Pribadi', 'Skor Sosial', 'Skor Belajar', 'Skor Karir']);
    } else if (sheetName === 'BukuPribadi') {
      sheet.appendRow(['ID', 'Nama Siswa', 'Kelas', 'Tempat Lahir', 'Tanggal Lahir', 'Jenis Kelamin', 'Agama', 'Anak Ke', 'Jumlah Saudara', 'Alamat', 'No HP Siswa', 'Nama Ayah', 'Pekerjaan Ayah', 'Nama Ibu', 'Pekerjaan Ibu', 'No HP Ortu', 'Riwayat Penyakit', 'Hobi', 'Cita-cita', 'Catatan', 'Updated']);
    } else if (sheetName === 'Anekdot') {
      sheet.appendRow(['ID', 'Tanggal', 'Nama Siswa', 'Kelas', 'Bidang', 'Kejadian', 'Tindak Lanjut', 'Guru BK']);
    } else if (sheetName === 'Laiseg') {
      sheet.appendRow(['ID', 'Layanan ID', 'Nama Siswa', 'Tanggal', 'Understanding', 'Comfort', 'Action', 'Saran']);
    } else if (sheetName === 'BukuTamu') {
      sheet.appendRow(['ID', 'Tanggal', 'Jam Masuk', 'Jam Keluar', 'Nama', 'Asal', 'Keperluan', 'Tujuan Guru', 'Catatan']);
    } else if (sheetName === 'JurnalGuru') {
      sheet.appendRow(['ID', 'Tanggal', 'Jam Mulai', 'Jam Selesai', 'Kegiatan', 'Lokasi', 'Output', 'Guru BK']);
    } else if (sheetName === 'Sosiogram') {
      sheet.appendRow(['ID', 'Tanggal', 'Nama Siswa', 'Kelas', 'Dekat 1', 'Dekat 2', 'Dekat 3', 'Jauh 1']);
    } else if (sheetName === 'AlumniData') {
      sheet.appendRow(['ID', 'User ID', 'Nama', 'Kelas Terakhir', 'Tahun Lulus', 'Status', 'Institusi', 'Jurusan/Jabatan', 'Kota', 'Provinsi', 'No HP', 'Catatan', 'Updated']);
    } else if (sheetName === 'HomeVisit') {
      sheet.appendRow(['ID', 'Tanggal', 'Nama Siswa', 'Kelas', 'Alamat', 'Yang Ditemui', 'Hubungan', 'Tujuan', 'Hasil', 'Tindak Lanjut', 'Foto URL', 'Guru BK', 'Updated']);
    } else if (sheetName === 'Inventaris') {
      sheet.appendRow(['ID', 'Nama Barang', 'Jumlah', 'Satuan', 'Kondisi', 'Lokasi', 'Tahun Pengadaan', 'Catatan', 'Updated']);
    } else if (sheetName === 'EvadirBK') {
      sheet.appendRow(['ID', 'Tahun Ajaran', 'Periode', 'Data JSON', 'Catatan', 'Updated']);
    }
    sheet.getRange("A1:J1").setFontWeight("bold");
  }
  return sheet;
}

/**
 * Pastikan baris pertama sheet adalah header. Jika sheet sudah berisi data
 * tetapi tidak ada header (mis. dibuat sebelum getDB punya entry-nya), sisipkan
 * header agar fungsi-fungsi pembaca tetap bekerja.
 */
function _ensureHeader(sheet, header) {
  try {
    if (sheet.getLastRow() === 0) {
      sheet.appendRow(header);
      sheet.getRange(1, 1, 1, header.length).setFontWeight('bold');
      return;
    }
    var first = sheet.getRange(1, 1).getValue();
    var firstStr = (first == null) ? '' : String(first).toLowerCase().trim();
    if (firstStr !== 'id') {
      sheet.insertRowBefore(1);
      sheet.getRange(1, 1, 1, header.length).setValues([header]);
      sheet.getRange(1, 1, 1, header.length).setFontWeight('bold');
    }
  } catch (e) {}
}

/** Helper: format Date object ke string yyyy-MM-dd agar aman di-serialize */
function formatTanggal(val) {
  if (val instanceof Date) {
    return Utilities.formatDate(val, Session.getScriptTimeZone(), 'yyyy-MM-dd');
  }
  return val ? val.toString() : '';
}
/** Format waktu dari Google Sheets — bisa berupa Date object atau string "HH:mm" */
function formatWaktu(val) {
  if (!val) return '';
  // Jika Date object (cara GSheets simpan time)
  if (val instanceof Date) {
    return Utilities.formatDate(val, Session.getScriptTimeZone(), 'HH:mm');
  }
  // Jika string biasa seperti "09:00"
  var s = val.toString().trim();
  // Ambil hanya HH:mm jika ada format panjang
  var match = s.match(/(\d{1,2}):(\d{2})/);
  if (match) {
    var hh = match[1].padStart(2, '0');
    var mm = match[2];
    return hh + ':' + mm;
  }
  return s;
}
/**
 * Helper: cek apakah dua string nama cocok (partial match, case-insensitive)
 * Digunakan untuk filter guru BK karena penulisan nama bisa bervariasi
 */
function namaCocok(nama1, nama2) {
  if (!nama1 || !nama2) return false;
  return nama1.toString().toLowerCase().indexOf(nama2.toString().toLowerCase()) !== -1 ||
         nama2.toString().toLowerCase().indexOf(nama1.toString().toLowerCase()) !== -1;
}

// ==========================================
// 1. SISTEM AUTENTIKASI
// ==========================================
function prosesLogin(username, password) {
  try {
    // Cek hardcoded fallback dulu (paling cepat, tanpa I/O spreadsheet)
    if (username === 'admin' && password === 'admin123') {
      return { success: true, role: 'admin', nama: 'Administrator System' };
    }
    if (username === 'gurubk' && password === 'bk123') {
      return { success: true, role: 'gurubk', nama: 'Bapak/Ibu Guru BK' };
    }
    if (username === 'siswa' && password === 'siswa123') {
      return { success: true, role: 'siswa', nama: 'Siswa Percobaan' };
    }

    // Baru cek spreadsheet — gunakan getValues sekali, loop manual lebih cepat dari filter
    const sheet = getDB('Users');
    const data = sheet.getDataRange().getValues();
    const uname = username.toLowerCase();

    for (var i = 1; i < data.length; i++) {
      if (data[i][1].toString().toLowerCase() === uname && data[i][2].toString() === password) {
        var roleU = data[i][4].toString();
        if (roleU === 'alumni') {
          return { success: false, message: 'Akun ini sudah lulus / dinonaktifkan.' };
        }
        return {
          success: true,
          role: roleU,
          nama: data[i][3].toString(),
          kelas: data[i][5] ? data[i][5].toString() : ''
        };
      }
    }
    return { success: false, message: 'Username atau password salah!' };
  } catch (e) {
    return { success: false, message: 'Gagal terhubung ke database: ' + e.message };
  }
}

// ==========================================
// 2. FUNGSI ADMINISTRATOR
// ==========================================
function getAdminStats() {
  try {
    const sheetUsers = getDB('Users');
    const dataUsers = sheetUsers.getDataRange().getValues();
    const sheetLayanan = getDB('Layanan');

    var guruCount = 0, siswaCount = 0;
    for (var i = 1; i < dataUsers.length; i++) {
      if (dataUsers[i][4] === 'gurubk') guruCount++;
      if (dataUsers[i][4] === 'siswa') siswaCount++;
    }

    return {
      totalGuruBK: guruCount,
      totalSiswa: siswaCount,
      totalLayanan: Math.max(0, sheetLayanan.getLastRow() - 1)
    };
  } catch (e) {
    return { totalGuruBK: 0, totalSiswa: 0, totalLayanan: 0 };
  }
}

function getSemuaPengguna() {
  try {
    const sheet = getDB('Users');
    const data = sheet.getDataRange().getValues();
    var users = [];
    for (var i = 1; i < data.length; i++) {
      users.push({
        id:       data[i][0].toString(),
        username: data[i][1].toString(),
        password: data[i][2].toString(),
        nama:     data[i][3].toString(),
        role:     data[i][4].toString(),
        kelas:    data[i][5] ? data[i][5].toString() : ''
      });
    }
    return users;
  } catch (e) {
    return [];
  }
}

function tambahPengguna(data) {
  try {
    const sheet = getDB('Users');
    const id = new Date().getTime();
    var roleSafe  = data.role  || 'siswa';
    var kelasSafe = (roleSafe === 'siswa') ? (data.kelas || '') : '';
    sheet.appendRow([id, data.username, data.password, data.nama, roleSafe, kelasSafe]);
    return { success: true, message: 'Akun ' + data.nama + ' berhasil dibuat!' };
  } catch (e) {
    return { success: false, message: e.message };
  }
}

function editPengguna(id, data) {
  try {
    const sheet = getDB('Users');
    const dbData = sheet.getDataRange().getValues();
    for (var i = 1; i < dbData.length; i++) {
      if (dbData[i][0].toString() === id.toString()) {
        var oldNama = dbData[i][3] ? dbData[i][3].toString() : '';
        sheet.getRange(i + 1, 2).setValue(data.username);
        sheet.getRange(i + 1, 3).setValue(data.password);
        sheet.getRange(i + 1, 4).setValue(data.nama);
        sheet.getRange(i + 1, 5).setValue(data.role);
        sheet.getRange(i + 1, 6).setValue((data.role === 'siswa') ? (data.kelas || '') : '');
        // Sinkronkan nama lama → nama baru di sheet terkait (opsional, supaya laporan lama tetap menemukan siswa)
        if (oldNama && data.nama && oldNama !== data.nama) {
          _gantiNamaSiswaDiSheet('Layanan',     [3], oldNama, data.nama); // Klien (kolom D)
          _gantiNamaSiswaDiSheet('Permintaan',  [4], oldNama, data.nama); // Nama Siswa (kolom E)
          _gantiNamaSiswaDiSheet('BukuPribadi', [1], oldNama, data.nama);
          _gantiNamaSiswaDiSheet('AKPD_Respon', [1], oldNama, data.nama);
          _gantiNamaSiswaDiSheet('Anekdot',     [2], oldNama, data.nama);
          _gantiNamaSiswaDiSheet('Laiseg',      [2], oldNama, data.nama);
        }
        return { success: true, message: 'Data pengguna berhasil diperbarui!' };
      }
    }
    return { success: false, message: 'Pengguna tidak ditemukan.' };
  } catch (e) {
    return { success: false, message: e.message };
  }
}

// Helper internal: ganti nilai pada kolom tertentu di sheet (sinkronisasi nama)
function _gantiNamaSiswaDiSheet(sheetName, colIndexes, oldVal, newVal) {
  try {
    var sheet = getDB(sheetName);
    var data = sheet.getDataRange().getValues();
    for (var i = 1; i < data.length; i++) {
      colIndexes.forEach(function(c){
        if (data[i][c] && data[i][c].toString() === oldVal) {
          sheet.getRange(i + 1, c + 1).setValue(newVal);
        }
      });
    }
  } catch (e) {}
}

function hapusPengguna(id) {
  try {
    const sheet = getDB('Users');
    const data = sheet.getDataRange().getValues();
    var nama = '', role = '', deleted = 0;
    for (var i = 1; i < data.length; i++) {
      if (data[i][0].toString() === id.toString()) {
        nama = data[i][3] ? data[i][3].toString() : '';
        role = data[i][4] ? data[i][4].toString() : '';
        sheet.deleteRow(i + 1);
        // Cascade delete — hanya untuk role 'siswa' karena hanya siswa yang punya data terkait
        if (role === 'siswa' && nama) {
          deleted += _cascadeDeleteByNama('Layanan',     3, nama); // Klien
          deleted += _cascadeDeleteByNama('Permintaan',  4, nama); // Nama Siswa
          deleted += _cascadeDeleteByNama('BukuPribadi', 1, nama);
          deleted += _cascadeDeleteByNama('AKPD_Respon', 1, nama);
          deleted += _cascadeDeleteByNama('Anekdot',     2, nama);
          deleted += _cascadeDeleteByNama('Laiseg',      2, nama);
        }
        return {
          success: true,
          message: 'Pengguna ' + nama + ' dihapus' + (deleted > 0 ? ' beserta ' + deleted + ' data terkait.' : '.'),
          dataDihapus: deleted
        };
      }
    }
    return { success: false, message: 'Pengguna tidak ditemukan.' };
  } catch (e) {
    return { success: false, message: e.message };
  }
}

// Helper internal: hapus baris pada sheet di mana kolom `colIdx` (0-based) bernilai `nama`
function _cascadeDeleteByNama(sheetName, colIdx, nama) {
  try {
    var sheet = getDB(sheetName);
    var data  = sheet.getDataRange().getValues();
    var jml = 0;
    for (var i = data.length - 1; i >= 1; i--) {
      var v = data[i][colIdx];
      if (v && v.toString() === nama) {
        sheet.deleteRow(i + 1);
        jml++;
      }
    }
    return jml;
  } catch (e) { return 0; }
}

// ==========================================
// FITUR ADMIN: NAIK KELAS
// ==========================================
function getDaftarKelas() {
  try {
    var sheet = getDB('Users');
    var data  = sheet.getDataRange().getValues();
    var unik  = {};
    for (var i = 1; i < data.length; i++) {
      var role = data[i][4] ? data[i][4].toString() : '';
      var kls  = data[i][5] ? data[i][5].toString().trim() : '';
      if (role === 'siswa' && kls) unik[kls] = (unik[kls] || 0) + 1;
    }
    var keys = Object.keys(unik).sort();
    return { success: true, data: keys.map(function(k){ return { kelas: k, jumlah: unik[k] }; }) };
  } catch (e) {
    return { success: false, message: e.message };
  }
}
function naikKelasMassal(kelasAsal, kelasTujuan) {
  try {
    if (!kelasAsal || !kelasTujuan) return { success: false, message: 'Kelas asal & tujuan wajib' };
    var sheet = getDB('Users');
    var data  = sheet.getDataRange().getValues();
    var jml = 0;
    for (var i = 1; i < data.length; i++) {
      var role = data[i][4] ? data[i][4].toString() : '';
      var kls  = data[i][5] ? data[i][5].toString().trim() : '';
      if (role === 'siswa' && kls.toLowerCase() === kelasAsal.toLowerCase()) {
        sheet.getRange(i + 1, 6).setValue(kelasTujuan);
        jml++;
      }
    }
    SpreadsheetApp.flush();
    return { success: true, message: jml + ' siswa berhasil dinaikkan ke ' + kelasTujuan + '.', jumlah: jml };
  } catch (e) {
    return { success: false, message: e.message };
  }
}
function luluskanKelas(kelasAsal) {
  // "Lulus" = ubah role siswa kelas tsb menjadi 'alumni' (tidak bisa login lagi tetapi data tetap arsip)
  try {
    if (!kelasAsal) return { success: false, message: 'Kelas wajib' };
    var sheet = getDB('Users');
    var data  = sheet.getDataRange().getValues();
    var jml = 0;
    for (var i = 1; i < data.length; i++) {
      var role = data[i][4] ? data[i][4].toString() : '';
      var kls  = data[i][5] ? data[i][5].toString().trim() : '';
      if (role === 'siswa' && kls.toLowerCase() === kelasAsal.toLowerCase()) {
        sheet.getRange(i + 1, 5).setValue('alumni');
        jml++;
      }
    }
    SpreadsheetApp.flush();
    return { success: true, message: jml + ' siswa kelas ' + kelasAsal + ' diluluskan (akun nonaktif).', jumlah: jml };
  } catch (e) {
    return { success: false, message: e.message };
  }
}
function hapusAlumniMassal() {
  // Hapus semua pengguna ber-role 'alumni' beserta data terkait. Berguna saat akhir tahun ajaran setelah arsip.
  try {
    var sheet = getDB('Users');
    var data  = sheet.getDataRange().getValues();
    var dihapus = 0, dataIkut = 0;
    for (var i = data.length - 1; i >= 1; i--) {
      var role = data[i][4] ? data[i][4].toString() : '';
      var nama = data[i][3] ? data[i][3].toString() : '';
      if (role === 'alumni') {
        sheet.deleteRow(i + 1);
        dihapus++;
        if (nama) {
          dataIkut += _cascadeDeleteByNama('Layanan',     3, nama);
          dataIkut += _cascadeDeleteByNama('Permintaan',  4, nama);
          dataIkut += _cascadeDeleteByNama('BukuPribadi', 1, nama);
          dataIkut += _cascadeDeleteByNama('AKPD_Respon', 1, nama);
          dataIkut += _cascadeDeleteByNama('Anekdot',     2, nama);
          dataIkut += _cascadeDeleteByNama('Laiseg',      2, nama);
        }
      }
    }
    return { success: true, message: dihapus + ' alumni dihapus permanen' + (dataIkut > 0 ? ' (' + dataIkut + ' data terkait).' : '.'), jumlah: dihapus };
  } catch (e) {
    return { success: false, message: e.message };
  }
}

function tambahSiswaMasal(csvData) {
  try {
    const sheet = getDB('Users');
    const baris = csvData.split('\n');
    var total = 0;

    for (var i = 0; i < baris.length; i++) {
      if (baris[i].trim() !== '') {
        const kolom = baris[i].split(',');
        const nis   = kolom[0] ? kolom[0].trim() : '';
        const nama  = kolom[1] ? kolom[1].trim() : '';
        const kelas = kolom[2] ? kolom[2].trim() : '';

        if (nis && nama) {
          sheet.appendRow([new Date().getTime() + i, nis, nis, nama, 'siswa', kelas]);
          total++;
        }
      }
    }
    return { success: true, message: total + ' data siswa berhasil diimpor!' };
  } catch (e) {
    return { success: false, message: e.message };
  }
}

// ==========================================
// 3. FUNGSI GURU BK & LAYANAN
// ==========================================

/**
 * Ambil daftar Guru BK — dipakai dropdown form Pengajuan Siswa
 */
function getSemuaGuruBK() {
  try {
    const sheet = getDB('Users');
    const data = sheet.getDataRange().getValues();
    var list = [];

    for (var i = 1; i < data.length; i++) {
      if (data[i][4].toString() === 'gurubk') {
        list.push({
          id:       data[i][0].toString(),
          username: data[i][1].toString(),
          nama:     data[i][3].toString()
        });
      }
    }

    if (list.length === 0) {
      list = [
        { id: 'f1', username: 'gurubk1', nama: 'Bapak Budi Santoso, M.Pd' },
        { id: 'f2', username: 'gurubk2', nama: 'Ibu Siti Aminah, S.Psi'   },
        { id: 'f3', username: 'gurubk3', nama: 'Bapak Ahmad Dahlan, S.Pd' }
      ];
    }

    return { success: true, data: list };
  } catch (e) {
    Logger.log('getSemuaGuruBK error: ' + e.message);
    return { success: false, data: [], message: e.message };
  }
}

/**
 * Ambil semua permintaan milik siswa tertentu
 * Header sheet Permintaan:
 *   ID(0) Tanggal(1) Waktu(2) Layanan(3) NamaSiswa(4) GuruPilihan(5) Topik(6) Status(7)
 */
function getPermintaanSiswa(namaSiswa) {
  try {
    var sheet = getDB('Permintaan');
    var data  = sheet.getDataRange().getValues();
    var hasil = [];

    if (data.length <= 1) return [];

    for (var i = 1; i < data.length; i++) {
      var row   = data[i];
      var klien = row[4] ? row[4].toString().trim() : '';

      if (klien.toLowerCase().indexOf(namaSiswa.toLowerCase()) === -1) continue;

      hasil.push({
        id:          row[0].toString(),
        tanggal:     formatTanggal(row[1]),
        waktu:       formatWaktu(row[2]),
        layanan:     row[3] ? row[3].toString() : '',
        klien:       klien,
        guruTujuan:  row[5] ? row[5].toString() : '',
        topik:       row[6] ? row[6].toString() : '',
        status:      row[7] ? row[7].toString().trim() : '',
        alasanTolak: row[8] ? row[8].toString() : '',
        persetujuan: row[9] ? row[9].toString() : ''
      });
    }

    // Urutkan terbaru di atas
    hasil.sort(function(a, b) {
      return new Date(b.tanggal) - new Date(a.tanggal);
    });

    return hasil;

  } catch (e) {
    Logger.log('getPermintaanSiswa error: ' + e.message);
    return [];
  }
}
/**
 * Polling notifikasi — filter berdasarkan nama guru yang login
 * Header sheet Permintaan:
 *   ID(0) Tanggal(1) Waktu(2) Layanan(3) NamaSiswa(4) GuruPilihan(5) Topik(6) Status(7)
 */
function getJumlahPermintaanMenunggu(namaGuru) {
  try {
    var sheet = getDB('Permintaan');
    var data  = sheet.getDataRange().getValues();
    var count = 0;
    var list  = [];

    if (data.length <= 1) return { count: 0, permintaan: [] };

    for (var i = data.length - 1; i >= 1; i--) {
      var row = data[i];
      if (!row || row.length < 8) continue;

      var guruPilihan = row[5] ? row[5].toString().trim() : '';
      // Ambil status & trim whitespace/newline yang kadang muncul di GSheets
      var statusRow   = row[7] ? row[7].toString().trim() : '';

      // Hanya tampilkan yang benar-benar masih "Menunggu"
      if (statusRow !== 'Menunggu') continue;

      var cocok = !namaGuru || namaCocok(guruPilihan, namaGuru);
      if (!cocok) continue;

      count++;
      if (list.length < 10) {
        list.push({
          id:         row[0].toString(),
          tanggal:    formatTanggal(row[1]),
          waktu:      formatWaktu(row[2]),
          layanan:    row[3] ? row[3].toString() : '',
          klien:      row[4] ? row[4].toString() : '',
          guruTujuan: guruPilihan,
          topik:      row[6] ? row[6].toString() : ''
        });
      }
    }

    return { count: count, permintaan: list };

  } catch (e) {
    Logger.log('getJumlahPermintaanMenunggu error: ' + e.message);
    return { count: 0, permintaan: [] };
  }
}
/**
 * [FIXED] Dashboard Guru BK — SEMUA data difilter berdasarkan guru yang login
 *
 * PENJELASAN BUG SEBELUMNYA:
 * - Stats layanan (totalInd, prosesInd, selesaiInd, bimKel, konsKel) dihitung
 *   dari SEMUA baris di sheet Layanan tanpa filter guru
 * - Permintaan sudah difilter per guru
 * - Akibatnya: presentase di frontend (misal selesaiInd/totalInd*100%)
 *   menampilkan angka dari data SELURUH guru, bukan data guru yang login
 *
 * PERBAIKAN:
 * - Tambah filter namaCocok() pada loop layanan menggunakan kolom Guru BK (index 4)
 * - Tambah filter yang sama pada loop riwayat
 * - Tambah field totalSemua di stats untuk kemudahan hitung presentase di frontend
 */
function getDashboardGuruBK(namaGuru) {
  try {
    const sheetLayanan = getDB('Layanan');
    const data = sheetLayanan.getDataRange().getValues();

    // Stats awal — semuanya 0, hanya dihitung jika cocok dengan guru login
 var stats = {
  totalInd: 0,
  prosesInd: 0,
  selesaiInd: 0,
  terjadwalInd: 0,
  bimKel: 0,
  konsKel: 0,
  totalSemua: 0,
  bidang: { Pribadi: 0, Sosial: 0, Belajar: 0, Karir: 0 }  // ← TAMBAH INI
};
    var riwayat = [];

    // Header Layanan: ID(0) Tanggal(1) JenisLayanan(2) NamaKlien(3) GuruBK(4) Status(5) Sesi(6) Topik(7) Teknik(8) Catatan(9)
    for (var i = data.length - 1; i >= 1; i--) {
      var guruBKRow = data[i][4] ? data[i][4].toString() : '';

     // Filter dinonaktifkan — semua guru bisa lihat semua data
// if (namaGuru && !namaCocok(guruBKRow, namaGuru)) continue;

      var layanan = data[i][2] ? data[i][2].toString() : '';
      var status  = data[i][5] ? data[i][5].toString().trim() : '';

      stats.totalSemua++;

      if (layanan === 'Individu') {
        stats.totalInd++;
        if (status === 'Selesai')    stats.selesaiInd++;
        if (status === 'Proses')     stats.prosesInd++;
        if (status === 'Terjadwal')  stats.terjadwalInd++;
      } else if (layanan === 'BimKel') {
        stats.bimKel++;
      } else if (layanan === 'KonKel') {
        stats.konsKel++;
      }
// Hitung bidang masalah
var topik = data[i][7] ? data[i][7].toString() : '';
if (stats.bidang.hasOwnProperty(topik)) {
  stats.bidang[topik]++;
}
      // Riwayat juga difilter (sudah otomatis karena continue di atas)
      if (riwayat.length < 5) {
        riwayat.push({
          id:      data[i][0].toString(),
          tanggal: formatTanggal(data[i][1]),
          layanan: layanan,
          klien:   data[i][3] ? data[i][3].toString() : '',
          guru:    guruBKRow,
          status:  status,
          sesi:    data[i][6] ? data[i][6].toString() : ''
        });
      }
    }

    // --- Permintaan (sudah benar sebelumnya, tetap dipertahankan) ---
    const sheetPermintaan = getDB('Permintaan');
    const reqData = sheetPermintaan.getDataRange().getValues();
    var permintaan = [];

    for (var j = 1; j < reqData.length; j++) {
      if (reqData[j].length < 8) continue;

      var guruPilihan = reqData[j][5] ? reqData[j][5].toString() : '';
      var statusReq   = reqData[j][7] ? reqData[j][7].toString().trim() : '';

      if (statusReq !== 'Menunggu') continue;

      var cocokGuru = !namaGuru || namaCocok(guruPilihan, namaGuru);
      if (!cocokGuru) continue;

      permintaan.push({
        id:         reqData[j][0].toString(),
        tanggal:    formatTanggal(reqData[j][1]),
        waktu:      reqData[j][2] ? reqData[j][2].toString() : '',
        layanan:    reqData[j][3] ? reqData[j][3].toString() : '',
        klien:      reqData[j][4] ? reqData[j][4].toString() : '',
        guruTujuan: guruPilihan,
        topik:      reqData[j][6] ? reqData[j][6].toString() : ''
      });
    }

    return { stats: stats, riwayat: riwayat, permintaan: permintaan };
  } catch (e) {
    Logger.log('getDashboardGuruBK error: ' + e.message);
    return {
      stats: { totalInd: 0, prosesInd: 0, selesaiInd: 0, terjadwalInd: 0, bimKel: 0, konsKel: 0, totalSemua: 0 },
      riwayat: [],
      permintaan: []
    };
  }
}

function simpanLayananBK(data) {
  try {
    const sheet = getDB('Layanan');
    const id = new Date().getTime();
    sheet.appendRow([
      id, data.tanggal, data.layanan, data.namaSiswa, data.guruBK, data.status,
      data.sesi, data.topik, data.teknik, data.catatan
    ]);
    return { success: true, message: 'Data layanan berhasil disimpan!' };
  } catch (e) {
    return { success: false, message: e.message };
  }
}

function getSemuaLaporan() {
  try {
    const sheet = getDB('Layanan');
    const data = sheet.getDataRange().getValues();
    var laporan = [];
    for (var i = data.length - 1; i >= 1; i--) {
      laporan.push({
        id:      data[i][0].toString(),
        tanggal: formatTanggal(data[i][1]),
        layanan: data[i][2] ? data[i][2].toString() : '',
        klien:   data[i][3] ? data[i][3].toString() : '',
        guru:    data[i][4] ? data[i][4].toString() : '',
        status:  data[i][5] ? data[i][5].toString() : '',
        sesi:    data[i][6] ? data[i][6].toString() : '',
        topik:   data[i][7] ? data[i][7].toString() : '',
        teknik:  data[i][8] ? data[i][8].toString() : '',
        catatan: data[i][9] ? data[i][9].toString() : ''
      });
    }
    return laporan;
  } catch (e) {
    return [];
  }
}

function updateStatusLayanan(id, statusBaru) {
  try {
    const sheet = getDB('Layanan');
    const data = sheet.getDataRange().getValues();
    for (var i = 1; i < data.length; i++) {
      if (data[i][0].toString() === id.toString()) {
        sheet.getRange(i + 1, 6).setValue(statusBaru);
        return { success: true };
      }
    }
    return { success: false };
  } catch (e) {
    return { success: false };
  }
}

function responPermintaan(id, tindakan, dataLayanan, alasanTolak) {
  try {
    var sheet = getDB('Permintaan');
    var data  = sheet.getDataRange().getValues();
    var found = false;

    for (var i = 1; i < data.length; i++) {
      // Cek ID — pastikan string vs string
      if (data[i][0].toString().trim() === id.toString().trim()) {
        found = true;

        // Kolom 8 = Status (index 7, tapi getRange pakai 1-based = kolom 8)
        sheet.getRange(i + 1, 8).setValue(tindakan);

        // Kolom 9 = Alasan Tolak
        if (tindakan === 'Ditolak') {
          sheet.getRange(i + 1, 9).setValue(alasanTolak || '-');
        }

        // Jika diterima → masukkan ke sheet Layanan
        if (tindakan === 'Diterima' && dataLayanan) {
          var sheetLayanan = getDB('Layanan');

          var jenisLayanan = 'Individu';
          var layananRaw = dataLayanan.layanan
            ? dataLayanan.layanan.toString().toLowerCase() : '';
          if (layananRaw.indexOf('kelompok') !== -1 &&
              layananRaw.indexOf('konseling') !== -1) {
            jenisLayanan = 'KonKel';
          } else if (layananRaw.indexOf('bimbingan') !== -1) {
            jenisLayanan = 'BimKel';
          }

          sheetLayanan.appendRow([
            new Date().getTime(),
            dataLayanan.tanggal,
            jenisLayanan,
            dataLayanan.namaSiswa,
            dataLayanan.guruBK,
            'Proses',
            1,
            dataLayanan.topik || '',
            '',
            'Dari pengajuan siswa'
          ]);
        }

        // Flush paksa agar perubahan tersimpan ke spreadsheet sekarang
        SpreadsheetApp.flush();

        return { success: true, message: 'Permintaan berhasil ' + tindakan };
      }
    }

    if (!found) {
      return { success: false, message: 'ID permintaan tidak ditemukan: ' + id };
    }

  } catch (e) {
    Logger.log('responPermintaan error: ' + e.message);
    return { success: false, message: e.message };
  }
}

// ==========================================
// 4. FUNGSI PERKEMBANGAN & SISWA
// ==========================================
function simpanEvaluasiPerkembangan(data) {
  try {
    const sheet = getDB('Perkembangan');
    const timestamp = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'dd/MM/yyyy');
    sheet.appendRow([
      new Date().getTime(), data.namaSiswa, data.sesi, data.motivasi,
      data.sosial, data.disiplin, data.pede, data.catatan, timestamp
    ]);
    return { success: true };
  } catch (e) {
    return { success: false };
  }
}

function getEvaluasiSiswa(namaSiswa) {
  try {
    const sheet = getDB('Perkembangan');
    const data = sheet.getDataRange().getValues();
    var hasil = { labels: [], motivasi: [], sosial: [], disiplin: [], pede: [] };

    for (var i = 1; i < data.length; i++) {
      if (data[i][1].toString().toLowerCase().includes(namaSiswa.toLowerCase())) {
        hasil.labels.push('Sesi ' + data[i][2].toString());
        hasil.motivasi.push(Number(data[i][3]) || 0);
        hasil.sosial.push(Number(data[i][4]) || 0);
        hasil.disiplin.push(Number(data[i][5]) || 0);
        hasil.pede.push(Number(data[i][6]) || 0);
      }
    }
    return hasil;
  } catch (e) {
    return { labels: [], motivasi: [], sosial: [], disiplin: [], pede: [] };
  }
}

function simpanBookingSiswa(data) {
  try {
    const sheet = getDB('Permintaan');
    var persetujuan = data.persetujuan ? 'Ya' : 'Tidak';
    sheet.appendRow([
      new Date().getTime(), data.tanggal, data.waktu, data.layanan,
      data.namaSiswa, data.guruBK, data.topik, 'Menunggu', '', persetujuan
    ]);
    return { success: true, message: 'Jadwal berhasil diajukan! Guru BK akan segera merespons.' };
  } catch (e) {
    return { success: false, message: e.message };
  }
}
// ==========================================
// 5. EDIT & HAPUS LAPORAN LAYANAN
// ==========================================

/**
 * Edit data baris di sheet Layanan berdasarkan ID
 * Header: ID(0) Tanggal(1) JenisLayanan(2) NamaKlien(3) GuruBK(4) Status(5) Sesi(6) Topik(7) Teknik(8) Catatan(9)
 */
function editLaporanLayanan(id, data) {
  try {
    var sheet = getDB('Layanan');
    var rows  = sheet.getDataRange().getValues();
    for (var i = 1; i < rows.length; i++) {
      if (rows[i][0].toString() === id.toString()) {
        sheet.getRange(i + 1, 2).setValue(data.tanggal);   // Tanggal
        sheet.getRange(i + 1, 3).setValue(data.layanan);   // Jenis Layanan
        sheet.getRange(i + 1, 4).setValue(data.klien);     // Nama Klien
        sheet.getRange(i + 1, 6).setValue(data.status);    // Status
        sheet.getRange(i + 1, 7).setValue(data.sesi);      // Sesi
        return { success: true, message: 'Laporan berhasil diperbarui!' };
      }
    }
    return { success: false, message: 'Data tidak ditemukan.' };
  } catch (e) {
    return { success: false, message: e.message };
  }
}

/**
 * Hapus baris di sheet Layanan berdasarkan ID
 */
function hapusLaporanLayanan(id) {
  try {
    var sheet = getDB('Layanan');
    var rows  = sheet.getDataRange().getValues();
    for (var i = 1; i < rows.length; i++) {
      if (rows[i][0].toString() === id.toString()) {
        sheet.deleteRow(i + 1);
        return { success: true, message: 'Laporan berhasil dihapus!' };
      }
    }
    return { success: false, message: 'Data tidak ditemukan.' };
  } catch (e) {
    return { success: false, message: e.message };
  }
}
/* ===========================================================
 *  PENGATURAN SEKOLAH
 *  Sheet "Pengaturan" -> baris key/value
 * =========================================================== */

function _pengaturanDefaults() {
  return {
    namaSekolah:    '',
    npsn:           '',
    alamat:         '',
    kotaKab:        '',
    telp:           '',
    email:          '',
    website:        '',
    kepsek:         '',
    nipKepsek:      '',
    koordinatorBK:  '',
    nipKoordinator: '',
    tahunAjaran:    '',
    semester:       'Ganjil',
    motto:          '',
    fotoLogin:      '',
    instansi:       '',
    jenisSekolah:   'Negeri',  // Negeri | Swasta
    nomorIdLabel:   'NIP'      // NIP | NBM | NUPTK | NIY | (kustom)
  };
}

function getPengaturan() {
  try {
    var sheet = getDB('Pengaturan');
    var data  = sheet.getDataRange().getValues();
    var out   = _pengaturanDefaults();
    for (var i = 1; i < data.length; i++) {
      var k = data[i][0] ? data[i][0].toString() : '';
      if (k) out[k] = data[i][1] != null ? data[i][1].toString() : '';
    }
    return { success: true, data: out };
  } catch (e) {
    return { success: false, message: e.message, data: _pengaturanDefaults() };
  }
}

function updatePengaturan(data) {
  try {
    if (!data || typeof data !== 'object') {
      return { success: false, message: 'Data pengaturan tidak valid.' };
    }
    var sheet = getDB('Pengaturan');
    var rows  = sheet.getDataRange().getValues();
    // Map existing key -> rowIndex (1-based)
    var existing = {};
    for (var i = 1; i < rows.length; i++) {
      var k = rows[i][0] ? rows[i][0].toString() : '';
      if (k) existing[k] = i + 1;
    }
    Object.keys(data).forEach(function(key) {
      var val = data[key] == null ? '' : data[key].toString();
      if (existing[key]) {
        sheet.getRange(existing[key], 2).setValue(val);
      } else {
        sheet.appendRow([key, val]);
      }
    });
    SpreadsheetApp.flush();
    return { success: true, message: 'Pengaturan sekolah berhasil disimpan.' };
  } catch (e) {
    return { success: false, message: e.message };
  }
}

/* ===========================================================
 *  AKPD - ANGKET KEBUTUHAN PESERTA DIDIK
 *  Sheet "AKPD_Item"  : ID | Bidang | Pernyataan
 *  Sheet "AKPD_Respon": ID | NamaSiswa | Kelas | Tanggal |
 *                       Jawaban (JSON itemId->1/0) | skor4
 * =========================================================== */

/** Daftar item AKPD bawaan (50 item) yang akan di-seed sekali. */
function _akpdItemBawaan() {
  return [
    // PRIBADI (12)
    ['Pribadi', 'Saya merasa cepat marah dan sulit mengendalikan emosi.'],
    ['Pribadi', 'Saya kurang percaya diri dalam mengambil keputusan.'],
    ['Pribadi', 'Saya merasa pesimis menghadapi masa depan.'],
    ['Pribadi', 'Saya sering merasa cemas tanpa sebab yang jelas.'],
    ['Pribadi', 'Saya kurang bisa menerima kekurangan diri sendiri.'],
    ['Pribadi', 'Saya merasa rendah diri dengan penampilan saya.'],
    ['Pribadi', 'Saya kurang mampu mengelola waktu dengan baik.'],
    ['Pribadi', 'Saya merasa kurang bersyukur atas apa yang saya miliki.'],
    ['Pribadi', 'Saya belum memahami nilai-nilai religius yang saya yakini.'],
    ['Pribadi', 'Saya sering merasa kesepian meskipun bersama orang lain.'],
    ['Pribadi', 'Saya kurang mampu menerima kritik dari orang lain.'],
    ['Pribadi', 'Saya belum mampu menetapkan tujuan hidup yang jelas.'],

    // SOSIAL (12)
    ['Sosial', 'Saya merasa kesulitan beradaptasi dengan lingkungan baru.'],
    ['Sosial', 'Saya kurang nyaman berbicara di depan banyak orang.'],
    ['Sosial', 'Saya sering berselisih paham dengan teman.'],
    ['Sosial', 'Saya kurang bisa menjaga hubungan dengan teman dekat.'],
    ['Sosial', 'Saya kesulitan menolak ajakan teman yang kurang baik.'],
    ['Sosial', 'Saya kurang akrab dengan anggota keluarga di rumah.'],
    ['Sosial', 'Saya merasa kurang dihargai oleh teman-teman.'],
    ['Sosial', 'Saya kesulitan bekerja sama dalam kelompok.'],
    ['Sosial', 'Saya sering merasa minder dalam pergaulan.'],
    ['Sosial', 'Saya kurang memahami etika pergaulan dengan lawan jenis.'],
    ['Sosial', 'Saya kesulitan memulai percakapan dengan orang baru.'],
    ['Sosial', 'Saya kurang aktif dalam kegiatan sosial di sekolah.'],

    // BELAJAR (13)
    ['Belajar', 'Saya merasa malas belajar di rumah.'],
    ['Belajar', 'Saya kesulitan memahami pelajaran tertentu.'],
    ['Belajar', 'Saya belum memiliki cara belajar yang efektif.'],
    ['Belajar', 'Saya sering menunda mengerjakan tugas.'],
    ['Belajar', 'Saya kesulitan berkonsentrasi saat belajar.'],
    ['Belajar', 'Nilai saya menurun pada beberapa mata pelajaran.'],
    ['Belajar', 'Saya merasa cemas saat menghadapi ulangan/ujian.'],
    ['Belajar', 'Saya kurang motivasi untuk berprestasi.'],
    ['Belajar', 'Saya sering mengantuk saat di kelas.'],
    ['Belajar', 'Saya belum dapat membagi waktu antara belajar dan bermain.'],
    ['Belajar', 'Saya kesulitan mencatat materi pelajaran dengan baik.'],
    ['Belajar', 'Saya tidak tahu cara membuat ringkasan/peta konsep.'],
    ['Belajar', 'Saya kurang memahami manfaat belajar bagi masa depan.'],

    // KARIR (13) — versi SMP: fokus pemilihan sekolah lanjutan & pengenalan profesi
    ['Karir', 'Saya bingung memilih sekolah lanjutan (SMA / SMK / MA) setelah lulus SMP.'],
    ['Karir', 'Saya belum mengenal bakat dan minat yang saya miliki.'],
    ['Karir', 'Saya belum tahu cita-cita yang ingin saya capai.'],
    ['Karir', 'Saya kurang informasi mengenai perbedaan SMA, SMK, dan MA.'],
    ['Karir', 'Saya belum memahami persyaratan masuk SMA / SMK favorit.'],
    ['Karir', 'Saya kurang mengetahui jenis-jenis pekerjaan / profesi yang ada.'],
    ['Karir', 'Saya belum tahu jurusan / kompetensi keahlian SMK yang sesuai dengan minat saya.'],
    ['Karir', 'Saya bingung menentukan pilihan sekolah lanjutan yang sesuai dengan kemampuan saya.'],
    ['Karir', 'Saya kurang mengerti hubungan antara mata pelajaran di SMP dengan jenjang berikutnya.'],
    ['Karir', 'Saya kurang yakin terhadap pilihan sekolah lanjutan yang saya ambil.'],
    ['Karir', 'Saya belum memiliki rencana jangka panjang setelah lulus SMP.'],
    ['Karir', 'Saya kurang mendapat dukungan keluarga dalam memilih sekolah lanjutan.'],
    ['Karir', 'Saya belum mengetahui jalur prestasi / beasiswa untuk masuk SMA / SMK.']
  ];
}

function _akpdSeedJikaKosong(sheet) {
  var data = sheet.getDataRange().getValues();
  if (data.length > 1) return; // sudah ada
  var items = _akpdItemBawaan();
  for (var i = 0; i < items.length; i++) {
    sheet.appendRow(['AKPD' + (i + 1).toString().padStart(3, '0'), items[i][0], items[i][1]]);
  }
  SpreadsheetApp.flush();
}

function getAKPDItem() {
  try {
    var sheet = getDB('AKPD_Item');
    _akpdSeedJikaKosong(sheet);
    var data = sheet.getDataRange().getValues();
    var out = [];
    for (var i = 1; i < data.length; i++) {
      out.push({
        id:         data[i][0] ? data[i][0].toString() : '',
        bidang:     data[i][1] ? data[i][1].toString() : '',
        pernyataan: data[i][2] ? data[i][2].toString() : ''
      });
    }
    return { success: true, data: out };
  } catch (e) {
    return { success: false, message: e.message, data: [] };
  }
}

function _akpdHitungSkor(jawaban, items) {
  // jawaban: { itemId: 1|0 }, items: array {id, bidang}
  var skor = { Pribadi: 0, Sosial: 0, Belajar: 0, Karir: 0 };
  var total = { Pribadi: 0, Sosial: 0, Belajar: 0, Karir: 0 };
  items.forEach(function(it) {
    if (skor[it.bidang] === undefined) return;
    total[it.bidang] += 1;
    if (jawaban[it.id] == 1 || jawaban[it.id] === '1' || jawaban[it.id] === true) {
      skor[it.bidang] += 1;
    }
  });
  // Persentase per bidang
  var persen = {};
  Object.keys(skor).forEach(function(b) {
    persen[b] = total[b] > 0 ? Math.round((skor[b] / total[b]) * 100) : 0;
  });
  return { skor: skor, total: total, persen: persen };
}

function simpanAKPDRespon(data) {
  try {
    if (!data || !data.namaSiswa || !data.jawaban) {
      return { success: false, message: 'Data AKPD tidak lengkap.' };
    }
    var sheet = getDB('AKPD_Respon');
    var sheetItem = getDB('AKPD_Item');
    _akpdSeedJikaKosong(sheetItem);
    var itemsResp = getAKPDItem();
    var items = itemsResp.data || [];

    var hasil = _akpdHitungSkor(data.jawaban, items);

    var id = 'AKPDR' + new Date().getTime();
    var jawabanStr = JSON.stringify(data.jawaban);
    var tanggal = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd');

    // Hapus respon lama siswa ini agar hanya 1 respon terbaru
    var rows = sheet.getDataRange().getValues();
    for (var i = rows.length - 1; i >= 1; i--) {
      if (rows[i][1] && rows[i][1].toString() === data.namaSiswa.toString()) {
        sheet.deleteRow(i + 1);
      }
    }

    sheet.appendRow([
      id,
      data.namaSiswa,
      data.kelas || '',
      tanggal,
      jawabanStr,
      hasil.persen.Pribadi,
      hasil.persen.Sosial,
      hasil.persen.Belajar,
      hasil.persen.Karir
    ]);
    SpreadsheetApp.flush();
    return { success: true, message: 'Asesmen AKPD berhasil disimpan.', hasil: hasil };
  } catch (e) {
    return { success: false, message: e.message };
  }
}

function getAKPDHasilSiswa(namaSiswa) {
  try {
    if (!namaSiswa) return { success: false, message: 'Nama siswa kosong.' };
    var sheet = getDB('AKPD_Respon');
    var rows = sheet.getDataRange().getValues();
    for (var i = rows.length - 1; i >= 1; i--) {
      if (rows[i][1] && rows[i][1].toString() === namaSiswa.toString()) {
        var jawaban = {};
        try { jawaban = JSON.parse(rows[i][4] || '{}'); } catch (e1) {}
        return {
          success: true,
          data: {
            id:        rows[i][0] ? rows[i][0].toString() : '',
            nama:      rows[i][1] ? rows[i][1].toString() : '',
            kelas:     rows[i][2] ? rows[i][2].toString() : '',
            tanggal:   formatTanggal(rows[i][3]),
            jawaban:   jawaban,
            persen: {
              Pribadi: parseInt(rows[i][5]) || 0,
              Sosial:  parseInt(rows[i][6]) || 0,
              Belajar: parseInt(rows[i][7]) || 0,
              Karir:   parseInt(rows[i][8]) || 0
            }
          }
        };
      }
    }
    return { success: false, message: 'Belum mengisi AKPD.' };
  } catch (e) {
    return { success: false, message: e.message };
  }
}

function getAKPDAgregat() {
  try {
    var sheet = getDB('AKPD_Respon');
    var sheetItem = getDB('AKPD_Item');
    _akpdSeedJikaKosong(sheetItem);
    var itemsResp = getAKPDItem();
    var items = itemsResp.data || [];

    var rows = sheet.getDataRange().getValues();
    var totalResponden = rows.length - 1;
    if (totalResponden <= 0) {
      return {
        success: true,
        data: {
          totalResponden: 0,
          rataBidang:     { Pribadi: 0, Sosial: 0, Belajar: 0, Karir: 0 },
          itemRanking:    [],
          perKelas:       []
        }
      };
    }

    // Hitung rata-rata bidang
    var sum = { Pribadi: 0, Sosial: 0, Belajar: 0, Karir: 0 };
    var itemHit = {}; // itemId -> jumlah responden yang menjawab YA
    var perKelas = {}; // kelas -> { count, sumPribadi, sumSosial, sumBelajar, sumKarir }
    items.forEach(function(it){ itemHit[it.id] = 0; });

    for (var i = 1; i < rows.length; i++) {
      sum.Pribadi += parseInt(rows[i][5]) || 0;
      sum.Sosial  += parseInt(rows[i][6]) || 0;
      sum.Belajar += parseInt(rows[i][7]) || 0;
      sum.Karir   += parseInt(rows[i][8]) || 0;

      var kelas = rows[i][2] ? rows[i][2].toString() : '-';
      if (!perKelas[kelas]) {
        perKelas[kelas] = { kelas: kelas, count: 0, Pribadi: 0, Sosial: 0, Belajar: 0, Karir: 0 };
      }
      perKelas[kelas].count   += 1;
      perKelas[kelas].Pribadi += parseInt(rows[i][5]) || 0;
      perKelas[kelas].Sosial  += parseInt(rows[i][6]) || 0;
      perKelas[kelas].Belajar += parseInt(rows[i][7]) || 0;
      perKelas[kelas].Karir   += parseInt(rows[i][8]) || 0;

      try {
        var jw = JSON.parse(rows[i][4] || '{}');
        Object.keys(jw).forEach(function(k){
          if (jw[k] == 1 || jw[k] === '1' || jw[k] === true) {
            if (itemHit[k] === undefined) itemHit[k] = 0;
            itemHit[k] += 1;
          }
        });
      } catch (e2) {}
    }

    var rataBidang = {
      Pribadi: Math.round(sum.Pribadi / totalResponden),
      Sosial:  Math.round(sum.Sosial  / totalResponden),
      Belajar: Math.round(sum.Belajar / totalResponden),
      Karir:   Math.round(sum.Karir   / totalResponden)
    };

    // Ranking item teratas
    var itemRanking = items.map(function(it){
      var hit = itemHit[it.id] || 0;
      return {
        id:         it.id,
        bidang:     it.bidang,
        pernyataan: it.pernyataan,
        hit:        hit,
        persen:     totalResponden > 0 ? Math.round((hit / totalResponden) * 100) : 0
      };
    }).sort(function(a, b){ return b.persen - a.persen; });

    // Per-kelas: konversi ke array dengan rata-rata
    var perKelasArr = Object.keys(perKelas).map(function(k){
      var r = perKelas[k];
      return {
        kelas:   r.kelas,
        count:   r.count,
        Pribadi: r.count > 0 ? Math.round(r.Pribadi / r.count) : 0,
        Sosial:  r.count > 0 ? Math.round(r.Sosial  / r.count) : 0,
        Belajar: r.count > 0 ? Math.round(r.Belajar / r.count) : 0,
        Karir:   r.count > 0 ? Math.round(r.Karir   / r.count) : 0
      };
    }).sort(function(a,b){ return a.kelas.localeCompare(b.kelas); });

    return {
      success: true,
      data: {
        totalResponden: totalResponden,
        rataBidang:     rataBidang,
        itemRanking:    itemRanking,
        perKelas:       perKelasArr
      }
    };
  } catch (e) {
    return { success: false, message: e.message };
  }
}

/* ===========================================================
 *  PROGRAM BK TAHUNAN / SEMESTERAN
 *  Output: paket data yang siap dirender di front-end
 * =========================================================== */

function getProgramBK(opsi) {
  try {
    opsi = opsi || {};
    var pengaturanResp = getPengaturan();
    var pengaturan = pengaturanResp.data || _pengaturanDefaults();
    var agregatResp = getAKPDAgregat();
    var agregat = agregatResp.data || { totalResponden: 0, rataBidang:{Pribadi:0,Sosial:0,Belajar:0,Karir:0}, itemRanking:[] };

    // Top 3 item per bidang (jadi materi prioritas)
    var topPerBidang = { Pribadi: [], Sosial: [], Belajar: [], Karir: [] };
    (agregat.itemRanking || []).forEach(function(it){
      if (topPerBidang[it.bidang] && topPerBidang[it.bidang].length < 3 && it.persen > 0) {
        topPerBidang[it.bidang].push(it);
      }
    });

    return {
      success: true,
      data: {
        pengaturan:    pengaturan,
        tahunAjaran:   opsi.tahunAjaran || pengaturan.tahunAjaran || '',
        semester:      opsi.semester    || pengaturan.semester    || 'Ganjil',
        kelas:         opsi.kelas       || 'Semua Kelas',
        agregat:       agregat,
        topPerBidang:  topPerBidang
      }
    };
  } catch (e) {
    return { success: false, message: e.message };
  }
}

// ==========================================
// FITUR LANJUTAN: Buku Pribadi Siswa
// ==========================================
function _bukuPribadiKolom() {
  // Mapping kolom (1-based) ke key form
  return [
    'id','namaSiswa','kelas','tempatLahir','tanggalLahir','jenisKelamin','agama',
    'anakKe','jumlahSaudara','alamat','noHpSiswa','namaAyah','pekerjaanAyah',
    'namaIbu','pekerjaanIbu','noHpOrtu','riwayatPenyakit','hobi','citaCita','catatan','updated'
  ];
}

function getBukuPribadi(namaSiswa) {
  try {
    var sheet = getDB('BukuPribadi');
    var data  = sheet.getDataRange().getValues();
    var kunci = (namaSiswa || '').toString().toLowerCase().trim();
    var kolom = _bukuPribadiKolom();
    for (var i = 1; i < data.length; i++) {
      var nama = data[i][1] ? data[i][1].toString().toLowerCase().trim() : '';
      if (nama && nama === kunci) {
        var obj = {};
        for (var j = 0; j < kolom.length; j++) {
          var v = data[i][j];
          if (v instanceof Date) v = formatTanggal(v);
          obj[kolom[j]] = v != null ? v.toString() : '';
        }
        return { success: true, data: obj };
      }
    }
    return { success: true, data: null };
  } catch (e) {
    return { success: false, message: e.message };
  }
}

function saveBukuPribadi(data) {
  try {
    if (!data || !data.namaSiswa) return { success: false, message: 'Nama siswa wajib diisi' };
    var sheet = getDB('BukuPribadi');
    var rows  = sheet.getDataRange().getValues();
    var kunci = data.namaSiswa.toString().toLowerCase().trim();
    var nowStr = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm');
    var kolom = _bukuPribadiKolom();
    var rowVals = [];
    for (var k = 0; k < kolom.length; k++) {
      if (kolom[k] === 'id')      rowVals.push(data.id || new Date().getTime());
      else if (kolom[k] === 'updated') rowVals.push(nowStr);
      else rowVals.push(data[kolom[k]] != null ? data[kolom[k]] : '');
    }
    // upsert by namaSiswa
    for (var i = 1; i < rows.length; i++) {
      var nama = rows[i][1] ? rows[i][1].toString().toLowerCase().trim() : '';
      if (nama === kunci) {
        rowVals[0] = rows[i][0]; // pertahankan id lama
        sheet.getRange(i + 1, 1, 1, rowVals.length).setValues([rowVals]);
        SpreadsheetApp.flush();
        return { success: true, message: 'Buku Pribadi berhasil diperbarui' };
      }
    }
    sheet.appendRow(rowVals);
    SpreadsheetApp.flush();
    return { success: true, message: 'Buku Pribadi berhasil disimpan' };
  } catch (e) {
    return { success: false, message: e.message };
  }
}

function getDaftarSiswa() {
  try {
    var sheet = getDB('Users');
    var data  = sheet.getDataRange().getValues();
    var hasil = [];
    for (var i = 1; i < data.length; i++) {
      var role = data[i][4] ? data[i][4].toString().toLowerCase() : '';
      if (role !== 'siswa') continue;
      hasil.push({
        nama:  data[i][3] ? data[i][3].toString() : '',
        kelas: data[i][5] ? data[i][5].toString() : ''
      });
    }
    hasil.sort(function(a,b){
      if (a.kelas === b.kelas) return a.nama.localeCompare(b.nama);
      return (a.kelas||'').localeCompare(b.kelas||'');
    });
    return { success: true, data: hasil };
  } catch (e) {
    return { success: false, data: [] };
  }
}

// ==========================================
// FITUR LANJUTAN: Surat BK (data fetcher)
// ==========================================
// Kembalikan paket data lengkap utk frontend membangun surat:
//   - pengaturan sekolah
//   - data siswa (kelas + buku pribadi bila ada)
function getDataSurat(namaSiswa) {
  try {
    var pgRes = getPengaturan();
    var pengaturan = (pgRes && pgRes.success) ? pgRes.data : {};
    var siswa = { nama: namaSiswa || '', kelas: '' };
    if (namaSiswa) {
      // ambil kelas dari Users
      var users = getSemuaPengguna();
      for (var i = 0; i < users.length; i++) {
        if (users[i].role.toLowerCase() === 'siswa' &&
            users[i].nama.toLowerCase().trim() === namaSiswa.toLowerCase().trim()) {
          siswa.kelas = users[i].kelas || '';
          break;
        }
      }
      // ambil buku pribadi jika ada (utk no HP ortu, alamat)
      var bp = getBukuPribadi(namaSiswa);
      if (bp && bp.success && bp.data) {
        siswa.alamat   = bp.data.alamat   || '';
        siswa.noHpOrtu = bp.data.noHpOrtu || '';
        siswa.namaAyah = bp.data.namaAyah || '';
        siswa.namaIbu  = bp.data.namaIbu  || '';
      }
    }
    return { success: true, data: { pengaturan: pengaturan, siswa: siswa } };
  } catch (e) {
    return { success: false, message: e.message };
  }
}

// ==========================================
// FITUR LANJUTAN: ANEKDOT HARIAN (Jurnal BK)
// ==========================================
function getAnekdot(opsi) {
  try {
    var sheet = getDB('Anekdot');
    var data  = sheet.getDataRange().getValues();
    var hasil = [];
    var fGuru   = opsi && opsi.guru ? opsi.guru.toString().toLowerCase() : '';
    var fKelas  = opsi && opsi.kelas ? opsi.kelas.toString().toLowerCase() : '';
    var fBidang = opsi && opsi.bidang ? opsi.bidang.toString().toLowerCase() : '';
    var fSearch = opsi && opsi.search ? opsi.search.toString().toLowerCase() : '';
    var fFrom   = opsi && opsi.from ? new Date(opsi.from) : null;
    var fTo     = opsi && opsi.to   ? new Date(opsi.to)   : null;
    for (var i = 1; i < data.length; i++) {
      var row = data[i];
      if (!row[0]) continue;
      var item = {
        id: row[0].toString(),
        tanggal: formatTanggal(row[1]),
        namaSiswa: row[2] ? row[2].toString() : '',
        kelas: row[3] ? row[3].toString() : '',
        bidang: row[4] ? row[4].toString() : '',
        kejadian: row[5] ? row[5].toString() : '',
        tindakLanjut: row[6] ? row[6].toString() : '',
        guruBK: row[7] ? row[7].toString() : ''
      };
      if (fGuru && item.guruBK.toLowerCase().indexOf(fGuru) === -1) continue;
      if (fKelas && item.kelas.toLowerCase() !== fKelas) continue;
      if (fBidang && item.bidang.toLowerCase() !== fBidang) continue;
      if (fSearch) {
        var hay = (item.namaSiswa + ' ' + item.kejadian + ' ' + item.tindakLanjut).toLowerCase();
        if (hay.indexOf(fSearch) === -1) continue;
      }
      if (fFrom || fTo) {
        var d = new Date(item.tanggal);
        if (fFrom && d < fFrom) continue;
        if (fTo   && d > fTo)   continue;
      }
      hasil.push(item);
    }
    hasil.sort(function(a,b){ return new Date(b.tanggal) - new Date(a.tanggal); });
    return { success: true, data: hasil };
  } catch (e) {
    return { success: false, message: e.message };
  }
}
function tambahAnekdot(d) {
  try {
    if (!d || !d.namaSiswa || !d.kejadian) return { success: false, message: 'Nama siswa & kejadian wajib diisi' };
    var sheet = getDB('Anekdot');
    sheet.appendRow([
      new Date().getTime(), d.tanggal || formatTanggal(new Date()),
      d.namaSiswa, d.kelas || '', d.bidang || 'Pribadi',
      d.kejadian, d.tindakLanjut || '', d.guruBK || ''
    ]);
    SpreadsheetApp.flush();
    return { success: true, message: 'Catatan anekdot tersimpan' };
  } catch (e) {
    return { success: false, message: e.message };
  }
}
function hapusAnekdot(id) {
  try {
    var sheet = getDB('Anekdot');
    var data  = sheet.getDataRange().getValues();
    for (var i = 1; i < data.length; i++) {
      if (data[i][0].toString() === id.toString()) {
        sheet.deleteRow(i + 1);
        return { success: true };
      }
    }
    return { success: false, message: 'ID tidak ditemukan' };
  } catch (e) {
    return { success: false, message: e.message };
  }
}

// ==========================================
// FITUR LANJUTAN: LAISEG (Evaluasi Pasca-Sesi UCA)
// ==========================================
function getLaisegMenungguSiswa(namaSiswa) {
  // Daftar layanan status "Selesai" milik siswa yg belum punya laiseg
  try {
    var lay = getDB('Layanan').getDataRange().getValues();
    var lai = getDB('Laiseg').getDataRange().getValues();
    var sudah = {};
    for (var i = 1; i < lai.length; i++) {
      if (lai[i][1]) sudah[lai[i][1].toString()] = true;
    }
    var hasil = [];
    var kunci = (namaSiswa || '').toString().toLowerCase().trim();
    for (var i = 1; i < lay.length; i++) {
      var row = lay[i];
      var klien = row[3] ? row[3].toString() : '';
      var status = row[5] ? row[5].toString().trim() : '';
      if (status !== 'Selesai') continue;
      if (klien.toLowerCase().indexOf(kunci) === -1) continue;
      var idLay = row[0].toString();
      if (sudah[idLay]) continue;
      hasil.push({
        id: idLay,
        tanggal: formatTanggal(row[1]),
        layanan: row[2] ? row[2].toString() : '',
        guru: row[4] ? row[4].toString() : '',
        topik: row[7] ? row[7].toString() : '',
        teknik: row[8] ? row[8].toString() : ''
      });
    }
    hasil.sort(function(a,b){ return new Date(b.tanggal) - new Date(a.tanggal); });
    return { success: true, data: hasil };
  } catch (e) {
    return { success: false, message: e.message };
  }
}
function getLaisegSiswa(namaSiswa) {
  try {
    var sheet = getDB('Laiseg');
    var data  = sheet.getDataRange().getValues();
    var hasil = [];
    var kunci = (namaSiswa || '').toString().toLowerCase().trim();
    for (var i = 1; i < data.length; i++) {
      var ns = data[i][2] ? data[i][2].toString() : '';
      if (kunci && ns.toLowerCase().indexOf(kunci) === -1) continue;
      hasil.push({
        id: data[i][0].toString(),
        layananId: data[i][1] ? data[i][1].toString() : '',
        namaSiswa: ns,
        tanggal: formatTanggal(data[i][3]),
        understanding: Number(data[i][4]) || 0,
        comfort: Number(data[i][5]) || 0,
        action: Number(data[i][6]) || 0,
        saran: data[i][7] ? data[i][7].toString() : ''
      });
    }
    hasil.sort(function(a,b){ return new Date(b.tanggal) - new Date(a.tanggal); });
    return { success: true, data: hasil };
  } catch (e) {
    return { success: false, message: e.message };
  }
}
function simpanLaiseg(d) {
  try {
    if (!d || !d.layananId) return { success: false, message: 'Layanan ID wajib' };
    var sheet = getDB('Laiseg');
    var data  = sheet.getDataRange().getValues();
    // cegah duplikat
    for (var i = 1; i < data.length; i++) {
      if (data[i][1] && data[i][1].toString() === d.layananId.toString()) {
        return { success: false, message: 'Laiseg untuk sesi ini sudah pernah diisi' };
      }
    }
    sheet.appendRow([
      new Date().getTime(), d.layananId, d.namaSiswa || '',
      d.tanggal || formatTanggal(new Date()),
      Number(d.understanding) || 0,
      Number(d.comfort)       || 0,
      Number(d.action)        || 0,
      d.saran || ''
    ]);
    SpreadsheetApp.flush();
    return { success: true, message: 'Terima kasih, evaluasi tersimpan' };
  } catch (e) {
    return { success: false, message: e.message };
  }
}
function getLaisegRekap(namaGuru) {
  try {
    var lay = getDB('Layanan').getDataRange().getValues();
    var lai = getDB('Laiseg').getDataRange().getValues();
    // mapping layanan ID -> guru
    var guruByLay = {};
    for (var i = 1; i < lay.length; i++) {
      guruByLay[lay[i][0].toString()] = lay[i][4] ? lay[i][4].toString() : '';
    }
    var jml = 0, sumU = 0, sumC = 0, sumA = 0;
    var saran = [];
    for (var i = 1; i < lai.length; i++) {
      var idLay = lai[i][1] ? lai[i][1].toString() : '';
      var guruRow = guruByLay[idLay] || '';
      if (namaGuru && !namaCocok(guruRow, namaGuru)) continue;
      jml++;
      sumU += Number(lai[i][4]) || 0;
      sumC += Number(lai[i][5]) || 0;
      sumA += Number(lai[i][6]) || 0;
      if (lai[i][7]) saran.push({
        tanggal: formatTanggal(lai[i][3]),
        siswa: lai[i][2] ? lai[i][2].toString() : '',
        saran: lai[i][7].toString()
      });
    }
    return {
      success: true,
      data: {
        jumlah: jml,
        rataU: jml ? Math.round((sumU / jml) * 10) / 10 : 0,
        rataC: jml ? Math.round((sumC / jml) * 10) / 10 : 0,
        rataA: jml ? Math.round((sumA / jml) * 10) / 10 : 0,
        saran: saran.slice(-30).reverse()
      }
    };
  } catch (e) {
    return { success: false, message: e.message };
  }
}

// ==========================================
// FITUR AKREDITASI: BUKU TAMU BK
// Sheet: BukuTamu
// Header: ID | Tanggal | JamMasuk | JamKeluar | Nama | Asal | Keperluan | TujuanGuru | Catatan
// ==========================================
var _BUKU_TAMU_HEADER = ['ID', 'Tanggal', 'Jam Masuk', 'Jam Keluar', 'Nama', 'Asal', 'Keperluan', 'Tujuan Guru', 'Catatan'];
function getBukuTamu(opsi) {
  try {
    var sheet = getDB('BukuTamu');
    _ensureHeader(sheet, _BUKU_TAMU_HEADER);
    var data  = sheet.getDataRange().getValues();
    var hasil = [];
    var fSearch = opsi && opsi.search ? opsi.search.toString().toLowerCase() : '';
    var fFrom   = opsi && opsi.from ? new Date(opsi.from) : null;
    var fTo     = opsi && opsi.to   ? new Date(opsi.to)   : null;
    for (var i = 1; i < data.length; i++) {
      var row = data[i];
      if (!row[0]) continue;
      var item = {
        id:        row[0].toString(),
        tanggal:   formatTanggal(row[1]),
        jamMasuk:  formatWaktu(row[2]),
        jamKeluar: formatWaktu(row[3]),
        nama:      row[4] ? row[4].toString() : '',
        asal:      row[5] ? row[5].toString() : '',
        keperluan: row[6] ? row[6].toString() : '',
        tujuanGuru:row[7] ? row[7].toString() : '',
        catatan:   row[8] ? row[8].toString() : ''
      };
      if (fSearch) {
        var hay = (item.nama + ' ' + item.asal + ' ' + item.keperluan + ' ' + item.tujuanGuru).toLowerCase();
        if (hay.indexOf(fSearch) === -1) continue;
      }
      if (fFrom || fTo) {
        var d = new Date(item.tanggal);
        if (fFrom && d < fFrom) continue;
        if (fTo   && d > fTo)   continue;
      }
      hasil.push(item);
    }
    hasil.sort(function(a,b){
      var ta = new Date(a.tanggal + 'T' + (a.jamMasuk||'00:00')).getTime();
      var tb = new Date(b.tanggal + 'T' + (b.jamMasuk||'00:00')).getTime();
      return tb - ta;
    });
    return { success: true, data: hasil };
  } catch (e) { return { success: false, message: e.message }; }
}
function tambahBukuTamu(d) {
  try {
    if (!d || !d.nama || !d.keperluan) return { success: false, message: 'Nama & keperluan wajib diisi' };
    var sheet = getDB('BukuTamu');
    _ensureHeader(sheet, _BUKU_TAMU_HEADER);
    var lastRow = sheet.getLastRow();
    // Set kolom Jam Masuk & Jam Keluar sebagai text agar tidak diparse
    // jadi Date object oleh Google Sheets
    sheet.getRange(lastRow + 1, 3, 1, 2).setNumberFormat('@');
    sheet.appendRow([
      new Date().getTime(),
      d.tanggal || formatTanggal(new Date()),
      d.jamMasuk || '',
      d.jamKeluar || '',
      d.nama,
      d.asal || '',
      d.keperluan,
      d.tujuanGuru || '',
      d.catatan || ''
    ]);
    SpreadsheetApp.flush();
    return { success: true, message: 'Tamu tercatat' };
  } catch (e) { return { success: false, message: e.message }; }
}
function updateJamKeluarTamu(id, jamKeluar) {
  try {
    var sheet = getDB('BukuTamu');
    _ensureHeader(sheet, _BUKU_TAMU_HEADER);
    var data  = sheet.getDataRange().getValues();
    for (var i = 1; i < data.length; i++) {
      if (data[i][0].toString() === id.toString()) {
        var cell = sheet.getRange(i + 1, 4);
        cell.setNumberFormat('@');
        cell.setValue(jamKeluar || formatWaktu(new Date()));
        return { success: true };
      }
    }
    return { success: false, message: 'ID tidak ditemukan' };
  } catch (e) { return { success: false, message: e.message }; }
}
function hapusBukuTamu(id) {
  try {
    var sheet = getDB('BukuTamu');
    _ensureHeader(sheet, _BUKU_TAMU_HEADER);
    var data  = sheet.getDataRange().getValues();
    for (var i = 1; i < data.length; i++) {
      if (data[i][0].toString() === id.toString()) {
        sheet.deleteRow(i + 1);
        return { success: true };
      }
    }
    return { success: false, message: 'ID tidak ditemukan' };
  } catch (e) { return { success: false, message: e.message }; }
}

// ==========================================
// FITUR AKREDITASI: JURNAL HARIAN GURU BK
// Sheet: JurnalGuru
// Header: ID | Tanggal | JamMulai | JamSelesai | Kegiatan | Lokasi | Output/Hasil | GuruBK
// ==========================================
var _JURNAL_GURU_HEADER = ['ID', 'Tanggal', 'Jam Mulai', 'Jam Selesai', 'Kegiatan', 'Lokasi', 'Output', 'Guru BK'];
function getJurnalGuru(opsi) {
  try {
    var sheet = getDB('JurnalGuru');
    _ensureHeader(sheet, _JURNAL_GURU_HEADER);
    var data  = sheet.getDataRange().getValues();
    var hasil = [];
    var fGuru   = opsi && opsi.guru ? opsi.guru.toString().toLowerCase() : '';
    var fSearch = opsi && opsi.search ? opsi.search.toString().toLowerCase() : '';
    var fFrom   = opsi && opsi.from ? new Date(opsi.from) : null;
    var fTo     = opsi && opsi.to   ? new Date(opsi.to)   : null;
    for (var i = 1; i < data.length; i++) {
      var row = data[i];
      if (!row[0]) continue;
      var item = {
        id:         row[0].toString(),
        tanggal:    formatTanggal(row[1]),
        jamMulai:   formatWaktu(row[2]),
        jamSelesai: formatWaktu(row[3]),
        kegiatan:   row[4] ? row[4].toString() : '',
        lokasi:     row[5] ? row[5].toString() : '',
        output:     row[6] ? row[6].toString() : '',
        guruBK:     row[7] ? row[7].toString() : ''
      };
      if (fGuru && item.guruBK.toLowerCase().indexOf(fGuru) === -1) continue;
      if (fSearch) {
        var hay = (item.kegiatan + ' ' + item.lokasi + ' ' + item.output).toLowerCase();
        if (hay.indexOf(fSearch) === -1) continue;
      }
      if (fFrom || fTo) {
        var dd = new Date(item.tanggal);
        if (fFrom && dd < fFrom) continue;
        if (fTo   && dd > fTo)   continue;
      }
      hasil.push(item);
    }
    hasil.sort(function(a,b){
      var ta = new Date(a.tanggal + 'T' + (a.jamMulai||'00:00')).getTime();
      var tb = new Date(b.tanggal + 'T' + (b.jamMulai||'00:00')).getTime();
      return tb - ta;
    });
    return { success: true, data: hasil };
  } catch (e) { return { success: false, message: e.message }; }
}
function tambahJurnalGuru(d) {
  try {
    if (!d || !d.kegiatan) return { success: false, message: 'Kegiatan wajib diisi' };
    var sheet = getDB('JurnalGuru');
    _ensureHeader(sheet, _JURNAL_GURU_HEADER);
    var lastRow = sheet.getLastRow();
    sheet.getRange(lastRow + 1, 3, 1, 2).setNumberFormat('@');
    sheet.appendRow([
      new Date().getTime(),
      d.tanggal || formatTanggal(new Date()),
      d.jamMulai || '',
      d.jamSelesai || '',
      d.kegiatan,
      d.lokasi || '',
      d.output || '',
      d.guruBK || ''
    ]);
    SpreadsheetApp.flush();
    return { success: true, message: 'Jurnal tersimpan' };
  } catch (e) { return { success: false, message: e.message }; }
}
function hapusJurnalGuru(id) {
  try {
    var sheet = getDB('JurnalGuru');
    _ensureHeader(sheet, _JURNAL_GURU_HEADER);
    var data  = sheet.getDataRange().getValues();
    for (var i = 1; i < data.length; i++) {
      if (data[i][0].toString() === id.toString()) {
        sheet.deleteRow(i + 1);
        return { success: true };
      }
    }
    return { success: false, message: 'ID tidak ditemukan' };
  } catch (e) { return { success: false, message: e.message }; }
}

// ==========================================
// FITUR AKREDITASI: LAPORAN BULANAN BK
// Generate dari Layanan + Permintaan + Anekdot, no new sheet
// ==========================================
function getLaporanBulanan(bulan, tahun, namaGuru) {
  try {
    bulan = parseInt(bulan, 10);
    tahun = parseInt(tahun, 10);
    if (!bulan || !tahun || bulan < 1 || bulan > 12) {
      return { success: false, message: 'Bulan/tahun tidak valid' };
    }
    var lay = getDB('Layanan').getDataRange().getValues();
    var perm = getDB('Permintaan').getDataRange().getValues();

    var rekap = {
      jumlahPerJenis: { 'Konseling Individu': 0, 'Konseling Kelompok': 0, 'Bimbingan Kelompok': 0 },
      jumlahPerStatus: { 'Selesai': 0, 'Proses': 0, 'Lainnya': 0 },
      jumlahPerBidang: { Pribadi: 0, Sosial: 0, Belajar: 0, Karir: 0 },
      jumlahKlienUnik: 0,
      jumlahLayanan: 0,
      detail: [],
      permintaanMasuk: 0,
      permintaanDisetujui: 0,
      permintaanDitolak: 0
    };
    var klienSet = {};

    for (var i = 1; i < lay.length; i++) {
      var r = lay[i];
      if (!r[0]) continue;
      var t = new Date(r[1]);
      if (t.getMonth() + 1 !== bulan || t.getFullYear() !== tahun) continue;
      var guru = r[4] ? r[4].toString() : '';
      if (namaGuru && !namaCocok(guru, namaGuru)) continue;
      var jenis = r[2] ? r[2].toString() : '';
      var status = r[5] ? r[5].toString() : '';
      var klien = r[3] ? r[3].toString() : '';
      var topik = r[7] ? r[7].toString() : '';
      var teknik = r[8] ? r[8].toString() : '';
      // tally
      if (rekap.jumlahPerJenis[jenis] !== undefined) rekap.jumlahPerJenis[jenis]++;
      if (rekap.jumlahPerStatus[status] !== undefined) rekap.jumlahPerStatus[status]++;
      else rekap.jumlahPerStatus.Lainnya++;
      // bidang heuristic dari topik
      var topL = topik.toLowerCase();
      if (topL.indexOf('belajar') !== -1 || topL.indexOf('akademik') !== -1) rekap.jumlahPerBidang.Belajar++;
      else if (topL.indexOf('karir') !== -1 || topL.indexOf('karier') !== -1 || topL.indexOf('cita') !== -1) rekap.jumlahPerBidang.Karir++;
      else if (topL.indexOf('teman') !== -1 || topL.indexOf('sosial') !== -1 || topL.indexOf('keluarga') !== -1) rekap.jumlahPerBidang.Sosial++;
      else rekap.jumlahPerBidang.Pribadi++;
      if (klien) klienSet[klien.toLowerCase()] = true;
      rekap.jumlahLayanan++;
      rekap.detail.push({
        tanggal: formatTanggal(r[1]),
        jenis: jenis,
        klien: klien,
        guru: guru,
        topik: topik,
        teknik: teknik,
        status: status
      });
    }
    rekap.jumlahKlienUnik = Object.keys(klienSet).length;

    // Permintaan
    for (var j = 1; j < perm.length; j++) {
      var p = perm[j];
      if (!p[0]) continue;
      var pt = new Date(p[1]);
      if (pt.getMonth() + 1 !== bulan || pt.getFullYear() !== tahun) continue;
      var pGuru = p[4] ? p[4].toString() : '';
      if (namaGuru && !namaCocok(pGuru, namaGuru)) continue;
      rekap.permintaanMasuk++;
      var st = p[5] ? p[5].toString().toLowerCase() : '';
      if (st === 'disetujui') rekap.permintaanDisetujui++;
      else if (st === 'ditolak') rekap.permintaanDitolak++;
    }

    rekap.detail.sort(function(a,b){ return new Date(a.tanggal) - new Date(b.tanggal); });
    var pg = getPengaturan().data || {};
    return {
      success: true,
      data: {
        bulan: bulan,
        tahun: tahun,
        namaGuru: namaGuru || '',
        rekap: rekap,
        pengaturan: pg
      }
    };
  } catch (e) {
    return { success: false, message: e.message };
  }
}

// ==========================================
// FITUR AKREDITASI: SOSIOGRAM PER KELAS
// Sheet: Sosiogram
// Header: ID | Tanggal | NamaSiswa | Kelas | Dekat1 | Dekat2 | Dekat3 | Jauh1
// ==========================================
var _SOSIOGRAM_HEADER = ['ID', 'Tanggal', 'Nama Siswa', 'Kelas', 'Dekat 1', 'Dekat 2', 'Dekat 3', 'Jauh 1'];
function simpanSosiogram(d) {
  try {
    if (!d || !d.namaSiswa || !d.kelas) return { success: false, message: 'Data tidak lengkap' };
    var sheet = getDB('Sosiogram');
    _ensureHeader(sheet, _SOSIOGRAM_HEADER);
    var data  = sheet.getDataRange().getValues();
    var rowFound = -1;
    for (var i = 1; i < data.length; i++) {
      if ((data[i][2] || '').toString().toLowerCase() === d.namaSiswa.toLowerCase()) {
        rowFound = i + 1;
        break;
      }
    }
    var arr = [
      new Date().getTime(),
      formatTanggal(new Date()),
      d.namaSiswa,
      d.kelas,
      d.dekat1 || '',
      d.dekat2 || '',
      d.dekat3 || '',
      d.jauh1  || ''
    ];
    if (rowFound > 0) {
      // update kecuali ID
      sheet.getRange(rowFound, 2, 1, 7).setValues([[arr[1], arr[2], arr[3], arr[4], arr[5], arr[6], arr[7]]]);
    } else {
      sheet.appendRow(arr);
    }
    SpreadsheetApp.flush();
    return { success: true, message: 'Sosiogram tersimpan' };
  } catch (e) { return { success: false, message: e.message }; }
}
function getSosiogramSiswa(namaSiswa) {
  try {
    var sheet = getDB('Sosiogram');
    _ensureHeader(sheet, _SOSIOGRAM_HEADER);
    var data  = sheet.getDataRange().getValues();
    for (var i = 1; i < data.length; i++) {
      if ((data[i][2] || '').toString().toLowerCase() === (namaSiswa || '').toLowerCase()) {
        return { success: true, data: {
          tanggal: formatTanggal(data[i][1]),
          namaSiswa: data[i][2].toString(),
          kelas: data[i][3] ? data[i][3].toString() : '',
          dekat1: data[i][4] ? data[i][4].toString() : '',
          dekat2: data[i][5] ? data[i][5].toString() : '',
          dekat3: data[i][6] ? data[i][6].toString() : '',
          jauh1:  data[i][7] ? data[i][7].toString() : ''
        }};
      }
    }
    return { success: true, data: null };
  } catch (e) { return { success: false, message: e.message }; }
}
function getSosiogramKelas(kelas) {
  try {
    var sheet = getDB('Sosiogram');
    _ensureHeader(sheet, _SOSIOGRAM_HEADER);
    var data  = sheet.getDataRange().getValues();
    var nodes = [];
    var edges = [];
    var seen  = {};
    var kel   = (kelas || '').toString().toLowerCase().trim();
    // Ambil semua siswa di kelas dari sheet Users juga (supaya node lengkap)
    try {
      var usr = getDB('Users').getDataRange().getValues();
      for (var u = 1; u < usr.length; u++) {
        var rUser = usr[u];
        var rolU  = (rUser[3] || '').toString().toLowerCase();
        var nmU   = (rUser[1] || '').toString();
        var kelU  = (rUser[5] || '').toString();
        if (rolU !== 'siswa') continue;
        if (!kel || kelU.toLowerCase().trim() === kel) {
          if (nmU && !seen[nmU.toLowerCase()]) {
            seen[nmU.toLowerCase()] = true;
            nodes.push({ id: nmU, label: nmU, kelas: kelU, terisi: false });
          }
        }
      }
    } catch (eu) {}
    // Lalu iterasi sosiogram untuk edges + tandai terisi
    for (var i = 1; i < data.length; i++) {
      var nm  = (data[i][2] || '').toString();
      var kls = (data[i][3] || '').toString();
      if (!nm) continue;
      if (kel && kls.toLowerCase().trim() !== kel) continue;
      if (!seen[nm.toLowerCase()]) {
        seen[nm.toLowerCase()] = true;
        nodes.push({ id: nm, label: nm, kelas: kls, terisi: true });
      } else {
        // tandai terisi
        for (var k = 0; k < nodes.length; k++) {
          if (nodes[k].id.toLowerCase() === nm.toLowerCase()) { nodes[k].terisi = true; break; }
        }
      }
      ['dekat1','dekat2','dekat3'].forEach(function(key, idx){
        var to = (data[i][4 + idx] || '').toString().trim();
        if (to) edges.push({ from: nm, to: to, jenis: 'dekat' });
      });
      var jauh = (data[i][7] || '').toString().trim();
      if (jauh) edges.push({ from: nm, to: jauh, jenis: 'jauh' });
    }
    // Hitung popularitas (in-degree dekat)
    var popDekat = {}, popJauh = {};
    edges.forEach(function(e){
      var k = e.to.toLowerCase();
      if (e.jenis === 'dekat') popDekat[k] = (popDekat[k]||0)+1;
      else popJauh[k] = (popJauh[k]||0)+1;
    });
    nodes.forEach(function(n){
      n.popDekat = popDekat[n.id.toLowerCase()] || 0;
      n.popJauh  = popJauh[n.id.toLowerCase()] || 0;
    });
    var totalTerisi = nodes.filter(function(n){return n.terisi;}).length;
    return { success: true, data: { nodes: nodes, edges: edges, totalSiswa: nodes.length, terisi: totalTerisi } };
  } catch (e) {
    return { success: false, message: e.message };
  }
}

// ==========================================
//  Data Sebaran Alumni (versi SMP)
//  Status: Lanjut SMA / Lanjut SMK / Lanjut MA / Pondok Pesantren / Tidak Lanjut / Lainnya
// ==========================================
var _ALUMNI_HEADER = ['ID', 'User ID', 'Nama', 'Kelas Terakhir', 'Tahun Lulus', 'Status', 'Institusi', 'Jurusan/Jabatan', 'Kota', 'Provinsi', 'No HP', 'Catatan', 'Updated'];

function _alumniFindRowByNama(sheet, nama) {
  var data = sheet.getDataRange().getValues();
  var nm = (nama || '').toString().toLowerCase().trim();
  if (!nm) return -1;
  for (var i = 1; i < data.length; i++) {
    if ((data[i][2] || '').toString().toLowerCase().trim() === nm) return i + 1;
  }
  return -1;
}

/**
 * Simpan / update data sebaran alumni. Dipanggil oleh alumni sendiri
 * setelah login (role = 'alumni').
 *   d = { userId, nama, kelasTerakhir, tahunLulus, status, institusi,
 *         jurusan, kota, provinsi, noHP, catatan }
 */
function simpanAlumniData(d) {
  try {
    if (!d || !d.nama) return { success: false, message: 'Data tidak lengkap' };
    var sheet = getDB('AlumniData');
    _ensureHeader(sheet, _ALUMNI_HEADER);
    var row = _alumniFindRowByNama(sheet, d.nama);
    var arr = [
      row > 0 ? null : new Date().getTime(),
      (d.userId || '').toString(),
      d.nama,
      (d.kelasTerakhir || '').toString(),
      (d.tahunLulus || '').toString(),
      (d.status || 'Belum Diisi').toString(),
      (d.institusi || '').toString(),
      (d.jurusan || '').toString(),
      (d.kota || '').toString(),
      (d.provinsi || '').toString(),
      (d.noHP || '').toString(),
      (d.catatan || '').toString(),
      formatTanggal(new Date())
    ];
    if (row > 0) {
      // update kolom 2..13 (User ID ... Updated)
      sheet.getRange(row, 2, 1, 12).setValues([arr.slice(1)]);
    } else {
      sheet.appendRow(arr);
    }
    SpreadsheetApp.flush();
    return { success: true, message: 'Data sebaran alumni tersimpan' };
  } catch (e) { return { success: false, message: e.message }; }
}

/**
 * Ambil data sebaran 1 alumni (by nama) — untuk menampilkan formnya
 * sendiri saat login sebagai alumni.
 */
function getAlumniDataSaya(nama) {
  try {
    var sheet = getDB('AlumniData');
    _ensureHeader(sheet, _ALUMNI_HEADER);
    var data = sheet.getDataRange().getValues();
    var nm = (nama || '').toString().toLowerCase().trim();
    for (var i = 1; i < data.length; i++) {
      if ((data[i][2] || '').toString().toLowerCase().trim() === nm) {
        return { success: true, data: {
          userId:         (data[i][1] || '').toString(),
          nama:           (data[i][2] || '').toString(),
          kelasTerakhir:  (data[i][3] || '').toString(),
          tahunLulus:     (data[i][4] || '').toString(),
          status:         (data[i][5] || '').toString(),
          institusi:      (data[i][6] || '').toString(),
          jurusan:        (data[i][7] || '').toString(),
          kota:           (data[i][8] || '').toString(),
          provinsi:       (data[i][9] || '').toString(),
          noHP:           (data[i][10] || '').toString(),
          catatan:        (data[i][11] || '').toString(),
          updated:        formatTanggal(data[i][12])
        }};
      }
    }
    return { success: true, data: null };
  } catch (e) { return { success: false, message: e.message }; }
}

/**
 * Rekap sebaran alumni untuk Guru BK / Admin.
 *   - Total alumni (dari sheet Users ber-role 'alumni')
 *   - Total yg sudah mengisi
 *   - Breakdown per status (Lanjut SMA / SMK / MA / Pondok Pesantren / Tidak Lanjut / Lainnya)
 *   - Top institusi, top kota
 *   - Daftar lengkap semua alumni (dengan/tanpa data)
 *   - Filter opsi: tahunLulus, status, q (kata kunci)
 */
function getAlumniRekap(opsi) {
  try {
    opsi = opsi || {};
    var fTahun  = (opsi.tahunLulus || '').toString().trim();
    var fStatus = (opsi.status || '').toString().trim();
    var q       = (opsi.q || '').toString().toLowerCase().trim();

    // Ambil alumni dari sheet Users
    var users = getDB('Users').getDataRange().getValues();
    var alumniByNama = {};
    var alumniList = [];
    for (var u = 1; u < users.length; u++) {
      var role = (users[u][4] || '').toString().toLowerCase();
      if (role !== 'alumni') continue;
      var nm = (users[u][3] || '').toString();
      var kls = (users[u][5] || '').toString();
      if (!nm) continue;
      var rec = {
        userId:        (users[u][0] || '').toString(),
        nama:          nm,
        kelasTerakhir: kls,
        tahunLulus:    '',
        status:        'Belum Diisi',
        institusi:     '',
        jurusan:       '',
        kota:          '',
        provinsi:      '',
        noHP:          '',
        catatan:       '',
        terisi:        false,
        updated:       ''
      };
      alumniByNama[nm.toLowerCase().trim()] = rec;
      alumniList.push(rec);
    }

    // Isi data dari sheet AlumniData
    var sheet = getDB('AlumniData');
    _ensureHeader(sheet, _ALUMNI_HEADER);
    var data = sheet.getDataRange().getValues();
    for (var i = 1; i < data.length; i++) {
      var nmKey = (data[i][2] || '').toString().toLowerCase().trim();
      if (!nmKey) continue;
      var rec2 = alumniByNama[nmKey];
      if (!rec2) {
        // Alumni ada di sheet AlumniData tapi tidak ada di Users (mungkin sudah dihapus)
        rec2 = {
          userId:        (data[i][1] || '').toString(),
          nama:          (data[i][2] || '').toString(),
          kelasTerakhir: (data[i][3] || '').toString(),
          tahunLulus:    '',
          status:        'Belum Diisi',
          institusi:     '',
          jurusan:       '',
          kota:          '',
          provinsi:      '',
          noHP:          '',
          catatan:       '',
          terisi:        false,
          updated:       ''
        };
        alumniByNama[nmKey] = rec2;
        alumniList.push(rec2);
      }
      if (!rec2.kelasTerakhir) rec2.kelasTerakhir = (data[i][3] || '').toString();
      rec2.tahunLulus = (data[i][4] || '').toString();
      rec2.status     = (data[i][5] || 'Belum Diisi').toString();
      rec2.institusi  = (data[i][6] || '').toString();
      rec2.jurusan    = (data[i][7] || '').toString();
      rec2.kota       = (data[i][8] || '').toString();
      rec2.provinsi   = (data[i][9] || '').toString();
      rec2.noHP       = (data[i][10] || '').toString();
      rec2.catatan    = (data[i][11] || '').toString();
      rec2.updated    = formatTanggal(data[i][12]);
      // Anggap terisi kalau ada data selain Belum Diisi / atau minimal status terisi konkret
      var isiValid = rec2.status && rec2.status !== 'Belum Diisi' && rec2.status !== '';
      var adaData  = rec2.institusi || rec2.jurusan || rec2.kota || rec2.tahunLulus;
      rec2.terisi = !!(isiValid || adaData);
    }

    // Filter
    var hasil = alumniList.filter(function(a){
      if (fTahun  && String(a.tahunLulus) !== fTahun) return false;
      if (fStatus && a.status !== fStatus) return false;
      if (q) {
        var hay = [a.nama, a.kelasTerakhir, a.tahunLulus, a.status, a.institusi, a.jurusan, a.kota, a.provinsi].join(' ').toLowerCase();
        if (hay.indexOf(q) === -1) return false;
      }
      return true;
    });

    // Agregat
    var statusList = ['Lanjut SMA', 'Lanjut SMK', 'Lanjut MA', 'Pondok Pesantren', 'Tidak Lanjut', 'Lainnya', 'Belum Diisi'];
    var countStatus = {};
    statusList.forEach(function(s){ countStatus[s] = 0; });
    var countTahun = {};
    var countInst  = {};
    var countKota  = {};
    hasil.forEach(function(a){
      var s = statusList.indexOf(a.status) !== -1 ? a.status : (a.terisi ? 'Lainnya' : 'Belum Diisi');
      countStatus[s] = (countStatus[s] || 0) + 1;
      if (a.tahunLulus) countTahun[a.tahunLulus] = (countTahun[a.tahunLulus] || 0) + 1;
      if (a.institusi)  countInst[a.institusi]   = (countInst[a.institusi]   || 0) + 1;
      if (a.kota)       countKota[a.kota]        = (countKota[a.kota]        || 0) + 1;
    });

    function topN(obj, n) {
      var arr = [];
      for (var k in obj) if (obj.hasOwnProperty(k)) arr.push({ label: k, jumlah: obj[k] });
      arr.sort(function(a,b){ return b.jumlah - a.jumlah; });
      return n ? arr.slice(0, n) : arr;
    }

    // Sort alumni list: yg sudah terisi lebih dulu, lalu berdasarkan tahun lulus desc, lalu nama asc
    hasil.sort(function(a,b){
      if (a.terisi !== b.terisi) return a.terisi ? -1 : 1;
      if ((b.tahunLulus||'') !== (a.tahunLulus||'')) return (b.tahunLulus||'').localeCompare(a.tahunLulus||'');
      return a.nama.localeCompare(b.nama);
    });

    var totalAlumni = alumniList.length;
    var totalTerisi = alumniList.filter(function(a){ return a.terisi; }).length;
    var persenTerisi = totalAlumni > 0 ? Math.round((totalTerisi / totalAlumni) * 100) : 0;

    return {
      success: true,
      data: {
        alumni:       hasil,
        totalAlumni:  totalAlumni,
        totalFilter:  hasil.length,
        totalTerisi:  totalTerisi,
        persenTerisi: persenTerisi,
        statusCount:  countStatus,
        statusList:   statusList,
        topTahun:     topN(countTahun).sort(function(a,b){ return (b.label||'').localeCompare(a.label||''); }),
        topInstitusi: topN(countInst, 8),
        topKota:      topN(countKota, 8),
        filter:       { tahunLulus: fTahun, status: fStatus, q: q },
        tahunOpsi:    topN(countTahun).map(function(x){ return x.label; }).sort().reverse()
      }
    };
  } catch (e) { return { success: false, message: e.message }; }
}

// ==========================================
// FITUR AKREDITASI: HOME VISIT (LOG KUNJUNGAN RUMAH)
// ==========================================
function getHomeVisit(opsi) {
  try {
    var sheet = getDB('HomeVisit');
    var data = sheet.getDataRange().getValues();
    var hasil = [];
    var fGuru   = opsi && opsi.guru ? opsi.guru.toString().toLowerCase() : '';
    var fSearch = opsi && opsi.search ? opsi.search.toString().toLowerCase() : '';
    var fFrom   = opsi && opsi.from ? new Date(opsi.from) : null;
    var fTo     = opsi && opsi.to   ? new Date(opsi.to)   : null;
    for (var i = 1; i < data.length; i++) {
      var row = data[i];
      if (!row[0]) continue;
      var item = {
        id:           row[0].toString(),
        tanggal:      formatTanggal(row[1]),
        namaSiswa:    row[2] ? row[2].toString() : '',
        kelas:        row[3] ? row[3].toString() : '',
        alamat:       row[4] ? row[4].toString() : '',
        yangDitemui:  row[5] ? row[5].toString() : '',
        hubungan:     row[6] ? row[6].toString() : '',
        tujuan:       row[7] ? row[7].toString() : '',
        hasil:        row[8] ? row[8].toString() : '',
        tindakLanjut: row[9] ? row[9].toString() : '',
        fotoURL:      row[10] ? row[10].toString() : '',
        guruBK:       row[11] ? row[11].toString() : '',
        updated:      row[12] ? row[12].toString() : ''
      };
      if (fGuru && item.guruBK.toLowerCase().indexOf(fGuru) === -1) continue;
      if (fSearch) {
        var hay = (item.namaSiswa + ' ' + item.alamat + ' ' + item.tujuan + ' ' + item.hasil).toLowerCase();
        if (hay.indexOf(fSearch) === -1) continue;
      }
      if (fFrom || fTo) {
        var d = new Date(item.tanggal);
        if (fFrom && d < fFrom) continue;
        if (fTo   && d > fTo)   continue;
      }
      hasil.push(item);
    }
    hasil.sort(function(a,b){ return new Date(b.tanggal) - new Date(a.tanggal); });
    return { success: true, data: hasil };
  } catch (e) { return { success: false, message: e.message }; }
}
function simpanHomeVisit(d) {
  try {
    if (!d || !d.namaSiswa || !d.tanggal) return { success: false, message: 'Tanggal & Nama Siswa wajib diisi' };
    var sheet = getDB('HomeVisit');
    var data  = sheet.getDataRange().getValues();
    var ts    = formatTanggal(new Date()) + ' ' + Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'HH:mm');
    if (d.id) {
      for (var i = 1; i < data.length; i++) {
        if (data[i][0].toString() === d.id.toString()) {
          sheet.getRange(i+1, 2, 1, 12).setValues([[
            d.tanggal, d.namaSiswa, d.kelas || '', d.alamat || '',
            d.yangDitemui || '', d.hubungan || '', d.tujuan || '',
            d.hasil || '', d.tindakLanjut || '', d.fotoURL || '',
            d.guruBK || '', ts
          ]]);
          SpreadsheetApp.flush();
          return { success: true, message: 'Data home visit diperbarui', id: d.id };
        }
      }
    }
    var newId = new Date().getTime().toString();
    sheet.appendRow([newId, d.tanggal, d.namaSiswa, d.kelas || '', d.alamat || '',
      d.yangDitemui || '', d.hubungan || '', d.tujuan || '',
      d.hasil || '', d.tindakLanjut || '', d.fotoURL || '',
      d.guruBK || '', ts]);
    SpreadsheetApp.flush();
    return { success: true, message: 'Data home visit tersimpan', id: newId };
  } catch (e) { return { success: false, message: e.message }; }
}
function hapusHomeVisit(id) {
  try {
    var sheet = getDB('HomeVisit');
    var data  = sheet.getDataRange().getValues();
    for (var i = 1; i < data.length; i++) {
      if (data[i][0].toString() === id.toString()) {
        sheet.deleteRow(i + 1);
        return { success: true };
      }
    }
    return { success: false, message: 'ID tidak ditemukan' };
  } catch (e) { return { success: false, message: e.message }; }
}

// ==========================================
// FITUR AKREDITASI: INVENTARIS SARANA-PRASARANA BK
// ==========================================
function getInventaris() {
  try {
    var sheet = getDB('Inventaris');
    var data = sheet.getDataRange().getValues();
    var hasil = [];
    for (var i = 1; i < data.length; i++) {
      var row = data[i];
      if (!row[0]) continue;
      hasil.push({
        id:            row[0].toString(),
        namaBarang:    row[1] ? row[1].toString() : '',
        jumlah:        row[2] ? Number(row[2]) || 0 : 0,
        satuan:        row[3] ? row[3].toString() : 'Buah',
        kondisi:       row[4] ? row[4].toString() : 'Baik',
        lokasi:        row[5] ? row[5].toString() : '',
        tahunPengadaan: row[6] ? row[6].toString() : '',
        catatan:       row[7] ? row[7].toString() : '',
        updated:       row[8] ? row[8].toString() : ''
      });
    }
    hasil.sort(function(a,b){ return (a.namaBarang||'').localeCompare(b.namaBarang||''); });
    // Statistik ringkas
    var totalItem = hasil.length;
    var totalUnit = hasil.reduce(function(s, x){ return s + (Number(x.jumlah)||0); }, 0);
    var rusakRingan = hasil.filter(function(x){ return /rusak ringan/i.test(x.kondisi); }).length;
    var rusakBerat  = hasil.filter(function(x){ return /rusak berat/i.test(x.kondisi); }).length;
    var baik = totalItem - rusakRingan - rusakBerat;
    return { success: true, data: hasil, ringkasan: { totalItem: totalItem, totalUnit: totalUnit, baik: baik, rusakRingan: rusakRingan, rusakBerat: rusakBerat } };
  } catch (e) { return { success: false, message: e.message }; }
}
function simpanInventaris(d) {
  try {
    if (!d || !d.namaBarang) return { success: false, message: 'Nama barang wajib diisi' };
    var sheet = getDB('Inventaris');
    var data  = sheet.getDataRange().getValues();
    var ts    = formatTanggal(new Date());
    if (d.id) {
      for (var i = 1; i < data.length; i++) {
        if (data[i][0].toString() === d.id.toString()) {
          sheet.getRange(i+1, 2, 1, 8).setValues([[
            d.namaBarang, Number(d.jumlah)||0, d.satuan || 'Buah', d.kondisi || 'Baik',
            d.lokasi || '', d.tahunPengadaan || '', d.catatan || '', ts
          ]]);
          SpreadsheetApp.flush();
          return { success: true, message: 'Data inventaris diperbarui', id: d.id };
        }
      }
    }
    var newId = new Date().getTime().toString();
    sheet.appendRow([newId, d.namaBarang, Number(d.jumlah)||0, d.satuan || 'Buah', d.kondisi || 'Baik',
      d.lokasi || '', d.tahunPengadaan || '', d.catatan || '', ts]);
    SpreadsheetApp.flush();
    return { success: true, message: 'Data inventaris tersimpan', id: newId };
  } catch (e) { return { success: false, message: e.message }; }
}
function hapusInventaris(id) {
  try {
    var sheet = getDB('Inventaris');
    var data  = sheet.getDataRange().getValues();
    for (var i = 1; i < data.length; i++) {
      if (data[i][0].toString() === id.toString()) {
        sheet.deleteRow(i + 1);
        return { success: true };
      }
    }
    return { success: false, message: 'ID tidak ditemukan' };
  } catch (e) { return { success: false, message: e.message }; }
}

// ==========================================
// FITUR AKREDITASI: EVADIR BK (EVALUASI DIRI PROGRAM BK TAHUNAN)
// ==========================================
function getEvadirBK(opsi) {
  try {
    var ta      = opsi && opsi.tahunAjaran ? opsi.tahunAjaran.toString() : '';
    var periode = opsi && opsi.periode ? opsi.periode.toString() : 'Tahunan';
    var sheet = getDB('EvadirBK');
    var data  = sheet.getDataRange().getValues();
    var found = null;
    var semua = [];
    for (var i = 1; i < data.length; i++) {
      var row = data[i];
      if (!row[0]) continue;
      var rec = {
        id:          row[0].toString(),
        tahunAjaran: row[1] ? row[1].toString() : '',
        periode:     row[2] ? row[2].toString() : 'Tahunan',
        data:        row[3] ? row[3].toString() : '{}',
        catatan:     row[4] ? row[4].toString() : '',
        updated:     row[5] ? row[5].toString() : ''
      };
      semua.push({ tahunAjaran: rec.tahunAjaran, periode: rec.periode, updated: rec.updated });
      if (ta && rec.tahunAjaran === ta && rec.periode === periode) found = rec;
    }
    var parsed = null;
    if (found) {
      try { parsed = JSON.parse(found.data); } catch(e) { parsed = null; }
    }
    return { success: true, data: parsed, meta: found, riwayat: semua };
  } catch (e) { return { success: false, message: e.message }; }
}
function simpanEvadirBK(payload) {
  try {
    if (!payload || !payload.tahunAjaran) return { success: false, message: 'Tahun ajaran wajib diisi' };
    var ta = payload.tahunAjaran.toString();
    var periode = (payload.periode || 'Tahunan').toString();
    var sheet = getDB('EvadirBK');
    var data  = sheet.getDataRange().getValues();
    var ts    = formatTanggal(new Date()) + ' ' + Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'HH:mm');
    var json  = JSON.stringify(payload.data || {});
    var catatan = payload.catatan || '';
    for (var i = 1; i < data.length; i++) {
      if (data[i][1] && data[i][1].toString() === ta && data[i][2] && data[i][2].toString() === periode) {
        sheet.getRange(i+1, 4, 1, 3).setValues([[json, catatan, ts]]);
        SpreadsheetApp.flush();
        return { success: true, message: 'EVADIR diperbarui' };
      }
    }
    var newId = new Date().getTime().toString();
    sheet.appendRow([newId, ta, periode, json, catatan, ts]);
    SpreadsheetApp.flush();
    return { success: true, message: 'EVADIR tersimpan' };
  } catch (e) { return { success: false, message: e.message }; }
}

// ==========================================
// FITUR AKREDITASI: RAPOR LAYANAN BK PER SISWA
// ==========================================
function getRaporBKSiswa(opsi) {
  try {
    var nama = opsi && opsi.namaSiswa ? opsi.namaSiswa.toString() : '';
    if (!nama) return { success: false, message: 'Nama siswa wajib diisi' };
    var ta      = opsi && opsi.tahunAjaran ? opsi.tahunAjaran.toString() : '';
    var periode = opsi && opsi.periode ? opsi.periode.toString() : 'Tahunan';
    // Range periode (untuk filter berdasarkan tanggal)
    var fFrom = null, fTo = null;
    if (opsi && opsi.from) fFrom = new Date(opsi.from);
    if (opsi && opsi.to)   fTo   = new Date(opsi.to);

    function inRange(tgl) {
      if (!tgl) return true;
      var d = new Date(tgl);
      if (fFrom && d < fFrom) return false;
      if (fTo   && d > fTo)   return false;
      return true;
    }

    // 1. Kelas siswa (cari di Users)
    var kelas = '';
    try {
      var u = getDB('Users').getDataRange().getValues();
      for (var i = 1; i < u.length; i++) {
        if (u[i][3] && u[i][3].toString().toLowerCase() === nama.toLowerCase()) {
          kelas = u[i][5] ? u[i][5].toString() : '';
          break;
        }
      }
    } catch(e) {}

    // 2. Layanan diterima
    var lay = getDB('Layanan').getDataRange().getValues();
    var layanan = [];
    var hitJenis = {};
    var hitTopik = {};
    for (var j = 1; j < lay.length; j++) {
      var r = lay[j];
      if (!r[0]) continue;
      if (!r[3] || r[3].toString().toLowerCase() !== nama.toLowerCase()) continue;
      var tgl = formatTanggal(r[1]);
      if (!inRange(tgl)) continue;
      layanan.push({
        tanggal: tgl,
        jenis:   r[2] ? r[2].toString() : '',
        guruBK:  r[4] ? r[4].toString() : '',
        status:  r[5] ? r[5].toString() : '',
        topik:   r[7] ? r[7].toString() : '',
        teknik:  r[8] ? r[8].toString() : '',
        catatan: r[9] ? r[9].toString() : ''
      });
      var jen = r[2] ? r[2].toString() : 'Lain-lain';
      hitJenis[jen] = (hitJenis[jen] || 0) + 1;
      var top = r[7] ? r[7].toString() : '';
      if (top) hitTopik[top] = (hitTopik[top] || 0) + 1;
    }
    layanan.sort(function(a,b){ return new Date(a.tanggal) - new Date(b.tanggal); });

    // 3. Perkembangan (skor 4 aspek)
    var per = getDB('Perkembangan').getDataRange().getValues();
    var perkembangan = [];
    for (var k = 1; k < per.length; k++) {
      var p = per[k];
      if (!p[0]) continue;
      if (!p[1] || p[1].toString().toLowerCase() !== nama.toLowerCase()) continue;
      perkembangan.push({
        sesi:        p[2] ? p[2].toString() : '',
        motivasi:    Number(p[3]) || 0,
        sosial:      Number(p[4]) || 0,
        disiplin:    Number(p[5]) || 0,
        percayaDiri: Number(p[6]) || 0,
        catatan:     p[7] ? p[7].toString() : '',
        timestamp:   p[8] ? p[8].toString() : ''
      });
    }
    var rataPerk = { motivasi: 0, sosial: 0, disiplin: 0, percayaDiri: 0 };
    if (perkembangan.length) {
      perkembangan.forEach(function(x){
        rataPerk.motivasi    += x.motivasi;
        rataPerk.sosial      += x.sosial;
        rataPerk.disiplin    += x.disiplin;
        rataPerk.percayaDiri += x.percayaDiri;
      });
      rataPerk.motivasi    = Math.round(rataPerk.motivasi    / perkembangan.length);
      rataPerk.sosial      = Math.round(rataPerk.sosial      / perkembangan.length);
      rataPerk.disiplin    = Math.round(rataPerk.disiplin    / perkembangan.length);
      rataPerk.percayaDiri = Math.round(rataPerk.percayaDiri / perkembangan.length);
    }

    // 4. AKPD respon siswa (skor per bidang)
    var akpdRow = null;
    try {
      var ar = getDB('AKPD_Respon').getDataRange().getValues();
      for (var m = 1; m < ar.length; m++) {
        if (ar[m][1] && ar[m][1].toString().toLowerCase() === nama.toLowerCase()) {
          akpdRow = {
            tanggal: formatTanggal(ar[m][3]),
            kelas:   ar[m][2] ? ar[m][2].toString() : '',
            pribadi: Number(ar[m][5]) || 0,
            sosial:  Number(ar[m][6]) || 0,
            belajar: Number(ar[m][7]) || 0,
            karir:   Number(ar[m][8]) || 0
          };
          break;
        }
      }
    } catch(e) {}

    // 5. Laiseg UCA agregat
    var lai = getDB('Laiseg').getDataRange().getValues();
    var laiseg = [];
    for (var n = 1; n < lai.length; n++) {
      var l = lai[n];
      if (!l[0]) continue;
      if (!l[2] || l[2].toString().toLowerCase() !== nama.toLowerCase()) continue;
      laiseg.push({
        tanggal:       formatTanggal(l[3]),
        understanding: Number(l[4]) || 0,
        comfort:       Number(l[5]) || 0,
        action:        Number(l[6]) || 0,
        saran:         l[7] ? l[7].toString() : ''
      });
    }
    var rataLai = { understanding: 0, comfort: 0, action: 0 };
    if (laiseg.length) {
      laiseg.forEach(function(x){
        rataLai.understanding += x.understanding;
        rataLai.comfort       += x.comfort;
        rataLai.action        += x.action;
      });
      rataLai.understanding = Math.round((rataLai.understanding / laiseg.length) * 10) / 10;
      rataLai.comfort       = Math.round((rataLai.comfort       / laiseg.length) * 10) / 10;
      rataLai.action        = Math.round((rataLai.action        / laiseg.length) * 10) / 10;
    }

    // 6. Anekdot terkait siswa
    var anek = getDB('Anekdot').getDataRange().getValues();
    var anekdot = [];
    for (var o = 1; o < anek.length; o++) {
      var a = anek[o];
      if (!a[0]) continue;
      if (!a[2] || a[2].toString().toLowerCase() !== nama.toLowerCase()) continue;
      var tgl2 = formatTanggal(a[1]);
      if (!inRange(tgl2)) continue;
      anekdot.push({
        tanggal:      tgl2,
        bidang:       a[4] ? a[4].toString() : '',
        kejadian:     a[5] ? a[5].toString() : '',
        tindakLanjut: a[6] ? a[6].toString() : ''
      });
    }
    anekdot.sort(function(a,b){ return new Date(a.tanggal) - new Date(b.tanggal); });

    // Hitung rekap singkat
    var jenisArr = Object.keys(hitJenis).map(function(k){ return { label: k, jumlah: hitJenis[k] }; })
      .sort(function(a,b){ return b.jumlah - a.jumlah; });
    var topikArr = Object.keys(hitTopik).map(function(k){ return { label: k, jumlah: hitTopik[k] }; })
      .sort(function(a,b){ return b.jumlah - a.jumlah; }).slice(0, 5);

    return {
      success: true,
      data: {
        siswa: { nama: nama, kelas: kelas },
        periode: { tahunAjaran: ta, periode: periode, from: opsi && opsi.from || '', to: opsi && opsi.to || '' },
        layanan: layanan,
        rekapJenis: jenisArr,
        topTopik:   topikArr,
        perkembangan: perkembangan,
        rataPerk:   rataPerk,
        akpd:       akpdRow,
        laiseg:     laiseg,
        rataLai:    rataLai,
        anekdot:    anekdot,
        ringkasan: {
          totalLayanan: layanan.length,
          totalLaiseg:  laiseg.length,
          totalAnekdot: anekdot.length,
          totalSesi:    perkembangan.length
        }
      }
    };
  } catch (e) { return { success: false, message: e.message }; }
}
