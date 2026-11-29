/**
 * Form Penilaian Kompetensi Interview — MMSGI
 * --------------------------------------------
 * File: Code.gs (server), Seed.gs (data awal), Index.html (tampilan)
 *
 * KONSEP
 *  - Setiap POSISI punya profil penilaian sendiri (menu "Kelola Posisi"):
 *      kompetensi dari Kamus dan/atau parameter custom, bobot, target level (min–max),
 *      kompetensi kritikal, kriteria skor 1–5, dan pertanyaan panduan.
 *  - Interviewer memberi nilai 1–4 per kompetensi dibanding target jabatan (1 jauh di bawah · 2 sedikit di bawah · 3 sesuai · 4 melebihi)
 *    → lulus jika level ≥ target minimum → % bobot lulus → Rekomendasi otomatis.
 *
 * CARA PASANG
 * 1. script.google.com (standalone) ATAU Google Sheet → Extensions → Apps Script.
 * 2. Buat 3 file: Code.gs, Seed.gs, Index.html → paste isinya. Simpan.
 * 3. Jalankan setupSheets() sekali (izinkan akses). Link spreadsheet ada di Execution log.
 * 4. Deploy → New deployment → Web app
 *      Execute as: Me | Who has access: Anyone
 *    Tidak ada login. Jalankan linkDashboard() → link dashboard HR (berisi kunci) tampil di Execution log.
 *    Buka link itu sekali di browser HR; berikutnya cukup buka URL web app. Link bocor → gantiKunciDashboard().
 *    Setiap kali kode diubah: Deploy → Manage deployments → Edit → Version: New version.
 *
 * ALUR
 *    HR (lewat link dashboard) menambahkan kandidat (import dari JAF / manual) → klik "Salin Link" pada tahap
 *    (HR → User → 2nd User) → kirim link ke interviewer. Interviewer TIDAK perlu login: buka link,
 *    isi nama sendiri & penilaian, submit → link hangus, hasil kembali ke dashboard admin.
 *    Setiap hasil tahap dikirim ke Recruitment Tracking Report lewat email + Power Automate.
 */

// ===================== PENGATURAN =====================
var CONFIG = {
  SPREADSHEET_ID: '',      // isi jika ingin memakai spreadsheet tertentu
  // ---- Akses dashboard HR (tanpa login) ----
  // Dashboard hanya terbuka lewat "link dashboard HR" (berisi kunci rahasia). Jalankan linkDashboard() untuk melihat link-nya.
  // Kunci dibuat otomatis & disimpan di Script Properties. Bila link bocor → jalankan gantiKunciDashboard().
  APP_URL: 'https://script.google.com/macros/s/AKfycbxAMkV_AAlSiVhLgI7Xkh4KS2c7PpVZqHPxs9Y4E7q46scvjVDrCKfwQDTkeB1phDGC/exec',                       // URL web app (/exec). Kosong = otomatis. Isi jika link di email salah (mis. mengarah ke /dev)
  // Link pendek untuk form interviewer lewat project Vercel khusus (redirect /<kode> → web app ?f=<kode>). Kosong = pakai link panjang.
  LINK_PENDEK: 'https://itv-mmsresources.vercel.app/',

  // ---- Sumber kandidat: spreadsheet JAF (Google Sheet) ----
  JAF_SPREADSHEET_ID: '1WRtZU4AyRU2iR17H_UkO92zeP-Quv3EaCL-0fsUNwjI',            // ID spreadsheet JAF (bagian URL di antara /d/ dan /edit)
  JAF_SHEET_NAME: 'Submissions',                // kosong = sheet pertama
  JAF_KOLOM_NAMA: 'Full Name',    // judul kolom nama lengkap di sheet JAF
  JAF_KOLOM_POSISI: 'Posisi Dilamar',        // judul kolom posisi yang dilamar (dicari yang mengandung kata ini)
  JAF_KOLOM_CV: 'Doc CV',                // judul kolom link CV di sheet JAF (dicari yang mengandung kata ini)

  // ---- Sinkron ke Recruitment Tracking Report (Excel SharePoint) via email + Power Automate ----
  SYNC_EMAIL: 'migel.sugiarto@mmsresources.com',                    // mailbox yang dipantau flow "Interview Sync". Kosong = sinkron mati
  SYNC_SECRET: 'ITV-D5F49AF7BB39',                   // harus sama dengan kondisi di flow Power Automate
  SYNC_SUBJECT: 'INTERVIEW-SYNC',
  SYNC_JAM: 0,                       // jam kirim otomatis harian (WIB). 0 = ± 00:00–01:00. Jalankan pasangJadwalSync() setelah mengubah
  // Hasil di aplikasi → nilai dropdown "Hasil Interview" di Excel (sheet Referensi)
  SYNC_HASIL: { 'Recommended': 'Recommended', 'Consider': 'KIV', 'Not Recommended': 'Reject' },
  SYNC_SISTEM_DI_HASIL: false,        // true = kolom Hasil berisi "Recommended (Sistem: Reject)"; false = hanya rekomendasi interviewer
  SYNC_TANPA_INTERVIEWER: 'By HR',   // isi kolom User Name / 2nd User Name bila tahap di-skip / override HR tanpa interviewer
  HASIL_SKIP: 'Skipped',             // nilai kolom "Hasil ..." di Excel jika tahap dilewati (tambahkan juga ke Referensi)

  // Tahapan interview. kolomTanggal/kolomHasil = judul kolom di tblKandidat (Excel)
  // Semua tahap bisa dimulai kapan saja (tanpa urutan). Opsional: setelah = kode tahap yang harus selesai dulu.
  TAHAP: [
    { kode: 'HR', nama: 'HR Interview', kolomTanggal: 'HR Interview', kolomHasil: 'Hasil HR' },
    { kode: 'USER', nama: 'User Interview', kolomTanggal: 'User Interview', kolomHasil: 'Hasil User', kolomNama: 'User Name' },
    { kode: 'USER2', nama: '2nd User Interview', kolomTanggal: '2nd User Interview', kolomHasil: 'Hasil 2nd User', kolomNama: '2nd User Name' },
    { kode: 'USER3', nama: '3rd User Interview', kolomTanggal: '3rd User Interview', kolomHasil: 'Hasil 3rd User', kolomNama: '3rd User Name' }
  ],

  // ---- Sistem skor (sederhana, skala 1–4 dibanding target jabatan) ----
  //   1 = Jauh di bawah target · 2 = Sedikit di bawah target · 3 = Sesuai target · 4 = Melebihi target  (lulus = 3 ke atas)
  // Skor Akhir = rata-rata tertimbang bobot (1–4). Ambang default (bisa diubah per posisi di Kelola Posisi):
  AMBANG_REC: 3,       // rata-rata ≥ 3,0 → Recommended
  AMBANG_CONS: 2.5,    // rata-rata ≥ 2,5 → Consider, di bawahnya → Not Recommended
  // Kompetensi kritikal yang mendapat 1 atau 2 → selalu Not Recommended.
  NILAI_LABEL: ['Jauh di bawah target', 'Sedikit di bawah target', 'Sesuai target', 'Melebihi target'],
  NOTIF_SUBMIT: true,  // kirim email ke HR saat interviewer submit form
  NOTIF_EMAIL: '',     // penerima notifikasi (pisahkan dengan koma). Kosong = akun pemilik script
  APP_TITLE: 'Penilaian Kompetensi Interview',
  // Ikon tab browser: URL gambar PNG/ICO yang bisa diakses publik. Kosong = ikon bawaan Google.
  // Google Drive: 'https://drive.google.com/uc?export=download&id=FILE_ID&format=png' (file di-share "Anyone with the link").
  FAVICON_URL: '',
  TZ: 'Asia/Jakarta'
};

var REK = { YES: 'Recommended', MAYBE: 'Consider', NO: 'Not Recommended' };

var SH = {
  KAMUS: 'Kamus Kompetensi',
  FRAMEWORK: 'Proficiency Level',
  JABATAN: 'Jabatan',
  MAPPING: 'Mapping Kompetensi',
  PERTANYAAN: 'Pertanyaan Interview',
  POSISI: 'Profil Posisi',
  PARAM: 'Parameter Posisi',
  HASIL: 'Hasil Interview',
  DETAIL: 'Detail Skor',
  USERS: 'Users',
  KANDIDAT: 'Kandidat',
  TAHAP: 'Tahap Kandidat',
  RIWAYAT: 'Riwayat Kandidat',
  ANTRIAN: 'Antrian Sync'
};

var HEADERS = {};
HEADERS[SH.KAMUS] = ['Cluster', 'Kompetensi', 'Definisi', 'Level 1 – Awareness', 'Level 2 – Applied', 'Level 3 – Proficient', 'Level 4 – Advanced', 'Level 5 – Expert', 'Ringkasan (1 baris)'];
HEADERS[SH.FRAMEWORK] = ['Level', 'Nama Level', 'Definisi Umum', 'Fokus Perilaku', 'Dampak / Scope'];
HEADERS[SH.JABATAN] = ['Jabatan', 'Target Min', 'Target Max', 'Fokus Utama', 'Keterangan'];
HEADERS[SH.MAPPING] = ['Jabatan', 'Cluster', 'Kompetensi', 'Kritikal (Y/N)'];
HEADERS[SH.PERTANYAAN] = ['Kompetensi', 'No', 'Pertanyaan'];
HEADERS[SH.POSISI] = ['Posisi ID', 'Nama Posisi', 'Level Jabatan', 'Deskripsi', '(tidak dipakai)', 'Aktif (Y/N)', 'Diubah Oleh', 'Diubah Pada',
  'Recommended jika % Bobot Lulus ≥', 'Consider jika % Bobot Lulus ≥'];
HEADERS[SH.PARAM] = ['Posisi ID', 'Urutan', 'Kode', 'Parameter', 'Kategori / Cluster', 'Deskripsi', 'Sumber', 'Metode', 'Bobot (%)',
  'Target Min', 'Target Max', 'Kritikal (Y/N)', 'Kriteria 1', 'Kriteria 2', 'Kriteria 3', 'Kriteria 4', 'Kriteria 5', 'Pertanyaan Panduan'];
HEADERS[SH.HASIL] = ['ID', 'Timestamp', 'Posisi ID', 'Nama Posisi', 'Level Jabatan', 'Nama Kandidat', 'Tanggal Interview',
  'Nama Interviewer', 'Email Interviewer', 'Skor Akhir (1-4)', 'Jumlah di Bawah Target', 'Rekomendasi Sistem', 'Alasan',
  'Rekomendasi Interviewer', 'Kekuatan', 'Area Pengembangan', 'Catatan Tambahan', '% Bobot Lulus Target', 'Kandidat ID', 'Tahap'];
// sheet "Users" tidak dipakai lagi (tanpa login). Sheet lama dibiarkan apa adanya.
var HEADERS_USERS_LAMA = ['Email', 'Nama', 'Role', 'Password Hash', 'Salt', 'Aktif (Y/N)', 'Password dari Admin (Y/N)', 'Dibuat Pada', 'Login Terakhir', 'Password'];
HEADERS[SH.KANDIDAT] = ['Kandidat ID', 'Nama Lengkap', 'Posisi ID', 'Posisi Dilamar', 'Sumber', 'Ref JAF', 'Status', 'Dibuat Oleh', 'Dibuat Pada', 'Catatan', 'Link CV', 'Jabatan'];
HEADERS[SH.TAHAP] = ['Kandidat ID', 'Tahap', 'Interviewer', 'Status', 'Hasil', 'Tanggal', 'Skor Akhir', 'Penilaian ID',
  'Override (Y)', 'Alasan Admin', 'Diubah Oleh', 'Diubah Pada', 'Sync Terakhir', 'Link Token', 'Link Dibuat Oleh', 'Link Dibuat Pada'];
HEADERS[SH.ANTRIAN] = ['Waktu', 'Kandidat ID', 'Tahap', 'Jenis'];
HEADERS[SH.RIWAYAT] = ['Waktu', 'Kandidat ID', 'Nama Kandidat', 'Jenis', 'Tahap', 'Dari', 'Ke', 'Alasan', 'Oleh', 'Ref Penilaian'];
HEADERS[SH.DETAIL] = ['ID', 'Nama Kandidat', 'Posisi ID', 'Kode', 'Parameter', 'Kategori / Cluster', 'Sumber', 'Bobot (%)',
  'Target Min', 'Target Max', 'Nilai (1-4)', 'Lulus Target (Y)', 'Status', 'Kritikal', 'Kriteria Terpilih', 'Bukti / Catatan', 'Nilai'];

// Header versi sebelumnya → diganti langsung di tempat (data lama tetap ada, sheet tidak diganti nama)
var HEADERS_LAMA = {};
HEADERS_LAMA[SH.HASIL] = [['ID', 'Timestamp', 'Posisi ID', 'Nama Posisi', 'Level Jabatan', 'Nama Kandidat', 'Tanggal Interview',
  'Nama Interviewer', 'Email Interviewer', 'Skor Kecocokan (%)', 'Jumlah Gap', 'Rekomendasi Sistem', 'Alasan',
  'Rekomendasi Interviewer', 'Kekuatan', 'Area Pengembangan', 'Catatan Tambahan'],
  ['ID', 'Timestamp', 'Posisi ID', 'Nama Posisi', 'Level Jabatan', 'Nama Kandidat', 'Tanggal Interview',
  'Nama Interviewer', 'Email Interviewer', 'Skor Akhir (1-100)', 'Jumlah Gap', 'Rekomendasi Sistem', 'Alasan',
  'Rekomendasi Interviewer', 'Kekuatan', 'Area Pengembangan', 'Catatan Tambahan']];
HEADERS_LAMA[SH.HASIL].push(['ID', 'Timestamp', 'Posisi ID', 'Nama Posisi', 'Level Jabatan', 'Nama Kandidat', 'Tanggal Interview',
  'Nama Interviewer', 'Email Interviewer', 'Skor Akhir (1-100)', 'Jumlah di Bawah Target', 'Rekomendasi Sistem', 'Alasan',
  'Rekomendasi Interviewer', 'Kekuatan', 'Area Pengembangan', 'Catatan Tambahan', 'Peringatan (skor < 40)']);
HEADERS_LAMA[SH.HASIL].push(['ID', 'Timestamp', 'Posisi ID', 'Nama Posisi', 'Level Jabatan', 'Nama Kandidat', 'Tanggal Interview',
  'Nama Interviewer', 'Email Interviewer', 'Skor Akhir (1-100)', 'Jumlah di Bawah Target', 'Rekomendasi Sistem', 'Alasan',
  'Rekomendasi Interviewer', 'Kekuatan', 'Area Pengembangan', 'Catatan Tambahan', 'Peringatan (skor ≤ 20)']);
HEADERS_LAMA[SH.HASIL].push(['ID', 'Timestamp', 'Posisi ID', 'Nama Posisi', 'Level Jabatan', 'Nama Kandidat', 'Tanggal Interview',
  'Nama Interviewer', 'Email Interviewer', 'Skor Akhir (1-100)', 'Jumlah di Bawah Target', 'Rekomendasi Sistem', 'Alasan',
  'Rekomendasi Interviewer', 'Kekuatan', 'Area Pengembangan', 'Catatan Tambahan', 'Peringatan (skor ≤ 20)', 'Kandidat ID', 'Tahap']);
HEADERS_LAMA[SH.KANDIDAT] = [['Kandidat ID', 'Nama Lengkap', 'Posisi ID', 'Posisi Dilamar', 'Sumber', 'Ref JAF', 'Status', 'Dibuat Oleh', 'Dibuat Pada', 'Catatan'],
  ['Kandidat ID', 'Nama Lengkap', 'Posisi ID', 'Posisi Dilamar', 'Sumber', 'Ref JAF', 'Status', 'Dibuat Oleh', 'Dibuat Pada', 'Catatan', 'Link CV']];
HEADERS_LAMA[SH.TAHAP] = [['Kandidat ID', 'Tahap', 'Interviewer Email', 'Status', 'Hasil', 'Tanggal', 'Skor Akhir', 'Penilaian ID',
  'Override (Y)', 'Alasan Admin', 'Diubah Oleh', 'Diubah Pada', 'Sync Terakhir']];
HEADERS_LAMA[SH.POSISI] = [['Posisi ID', 'Nama Posisi', 'Level Jabatan', 'Deskripsi', 'Maks Gap untuk Consider', 'Aktif (Y/N)', 'Diubah Oleh', 'Diubah Pada'],
  ['Posisi ID', 'Nama Posisi', 'Level Jabatan', 'Deskripsi', '(tidak dipakai)', 'Aktif (Y/N)', 'Diubah Oleh', 'Diubah Pada', 'Ambang Recommended', 'Ambang Consider']];
HEADERS_LAMA[SH.HASIL].push(['ID', 'Timestamp', 'Posisi ID', 'Nama Posisi', 'Level Jabatan', 'Nama Kandidat', 'Tanggal Interview',
  'Nama Interviewer', 'Email Interviewer', 'Skor Akhir (1-100)', 'Jumlah di Bawah Target', 'Rekomendasi Sistem', 'Alasan',
  'Rekomendasi Interviewer', 'Kekuatan', 'Area Pengembangan', 'Catatan Tambahan', '% Bobot Lulus Target', 'Kandidat ID', 'Tahap']);
HEADERS_LAMA[SH.DETAIL] = [['ID', 'Nama Kandidat', 'Posisi ID', 'Kode', 'Parameter', 'Kategori / Cluster', 'Sumber', 'Bobot (%)',
  'Target Min', 'Target Max', 'Skor (0-100)', 'Lulus Target (Y)', 'Status', 'Kritikal', 'Kriteria Terpilih', 'Bukti / Catatan', 'Level'],
  ['ID', 'Nama Kandidat', 'Posisi ID', 'Kode', 'Parameter', 'Kategori / Cluster', 'Sumber', 'Bobot (%)',
  'Target Min', 'Target Max', 'Skor (1-100)', 'Lulus Target (Y)', 'Status', 'Kritikal', 'Kriteria Terpilih', 'Bukti / Catatan', 'Level'], ['ID', 'Nama Kandidat', 'Posisi ID', 'Kode', 'Parameter', 'Kategori / Cluster', 'Sumber', 'Bobot (%)',
  'Target Min', 'Target Max', 'Skor', 'Gap', 'Status', 'Kritikal', 'Kriteria Terpilih', 'Bukti / Catatan'],
  ['ID', 'Nama Kandidat', 'Posisi ID', 'Kode', 'Parameter', 'Kategori / Cluster', 'Sumber', 'Bobot (%)',
  'Target Min', 'Target Max', 'Skor (1-100)', 'Gap (level)', 'Status', 'Kritikal', 'Kriteria Terpilih', 'Bukti / Catatan', 'Level'],
  ['ID', 'Nama Kandidat', 'Posisi ID', 'Kode', 'Parameter', 'Kategori / Cluster', 'Sumber', 'Bobot (%)',
  'Target Min', 'Target Max', 'Skor (1-100)', 'Gap (level)', 'Status', 'Kritikal', 'Kriteria Terpilih', 'Bukti / Catatan', 'Kategori Skor'],
  ['ID', 'Nama Kandidat', 'Posisi ID', 'Kode', 'Parameter', 'Kategori / Cluster', 'Sumber', 'Bobot (%)',
  'Target Min', 'Target Max', 'Skor (1-100)', 'Peringatan (< 40)', 'Status', 'Kritikal', 'Kriteria Terpilih', 'Bukti / Catatan', 'Level Setara'],
  ['ID', 'Nama Kandidat', 'Posisi ID', 'Kode', 'Parameter', 'Kategori / Cluster', 'Sumber', 'Bobot (%)',
  'Target Min', 'Target Max', 'Skor (1-100)', 'Peringatan (≤ 20)', 'Status', 'Kritikal', 'Kriteria Terpilih', 'Bukti / Catatan', 'Level Setara'],
  ['ID', 'Nama Kandidat', 'Posisi ID', 'Kode', 'Parameter', 'Kategori / Cluster', 'Sumber', 'Bobot (%)',
  'Target Min', 'Target Max', 'Skor (1-100)', 'Lulus Target (Y)', 'Status', 'Kritikal', 'Kriteria Terpilih', 'Bukti / Catatan', 'Level']];

// ===================== SPREADSHEET =====================
function getSS_(createIfMissing) {
  if (CONFIG.SPREADSHEET_ID) return SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID);
  var props = PropertiesService.getScriptProperties();
  var id = props.getProperty('SPREADSHEET_ID');
  if (id) return SpreadsheetApp.openById(id);
  var active = SpreadsheetApp.getActiveSpreadsheet();
  if (active) return active;
  if (!createIfMissing) throw new Error('Spreadsheet belum dibuat. Jalankan setupSheets() dulu dari editor Apps Script.');
  var ss = SpreadsheetApp.create('Database Penilaian Kompetensi Interview');
  props.setProperty('SPREADSHEET_ID', ss.getId());
  return ss;
}

function sheet_(name) {
  var sh = getSS_().getSheetByName(name);
  if (!sh) throw new Error('Sheet "' + name + '" belum ada. Jalankan setupSheets() dulu.');
  return sh;
}

/** Seperti sheet_, tapi membuat sheet (dengan header) bila belum ada — untuk sheet baru tanpa perlu setupSheets() ulang. */
function sheetAuto_(name) {
  var ss = getSS_(), sh = ss.getSheetByName(name);
  if (sh) return sh;
  var head = HEADERS[name];
  sh = ss.insertSheet(name);
  sh.getRange(1, 1, 1, head.length).setValues([head]).setFontWeight('bold').setBackground('#1f4e79').setFontColor('#ffffff');
  sh.setFrozenRows(1);
  return sh;
}

function readSheet_(name) {
  var v = sheet_(name).getDataRange().getValues();
  v.shift();
  return v.filter(function (r) { return String(r[0]).trim() !== ''; });
}

function rewrite_(name, rows) {
  var sh = sheet_(name), n = HEADERS[name].length;
  var last = sh.getLastRow();
  if (last > 1) sh.getRange(2, 1, last - 1, Math.max(n, sh.getLastColumn())).clearContent();
  if (rows.length) sh.getRange(2, 1, rows.length, n).setValues(rows);
}

// ===================== SETUP =====================
/**
 * Jalankan sekali (aman diulang). Sheet yang sudah ada dengan header yang sama tidak disentuh.
 * Sheet lama dengan header berbeda (dari versi sebelumnya) diganti nama menjadi "... (lama)".
 */
function setupSheets() {
  var ss = getSS_(true);
  var seeds = {};
  seeds[SH.KAMUS] = SEED_KAMUS.map(function (r) { return r.concat([SEED_RINGKAS[r[1]] || '']); });
  seeds[SH.FRAMEWORK] = SEED_FRAMEWORK;
  seeds[SH.JABATAN] = SEED_JABATAN;
  seeds[SH.MAPPING] = SEED_MAPPING;
  seeds[SH.PERTANYAAN] = SEED_PERTANYAAN;

  migrasiRingkasan_(ss);
  Object.keys(HEADERS_LAMA).forEach(function (name) { migrasiHeader_(ss, name); });
  migrasiAmbang_(ss);
  var posisiBaru = false;
  Object.keys(HEADERS).forEach(function (name) {
    var head = HEADERS[name];
    var sh = ss.getSheetByName(name);
    if (sh) {
      var cur = sh.getLastColumn() ? sh.getRange(1, 1, 1, head.length).getValues()[0] : [];
      if (cur.join('|') === head.join('|')) return;
      sh.setName(name + ' (lama ' + Utilities.formatDate(new Date(), CONFIG.TZ, 'yyMMdd-HHmm') + ')');
    }
    sh = ss.insertSheet(name);
    sh.getRange(1, 1, 1, head.length).setValues([head])
      .setFontWeight('bold').setBackground('#1f4e79').setFontColor('#ffffff');
    sh.setFrozenRows(1);
    var data = seeds[name];
    if (data && data.length) sh.getRange(2, 1, data.length, head.length).setValues(data).setWrap(true).setVerticalAlignment('top');
    if (name === SH.POSISI) posisiBaru = true;
  });
  var def = ss.getSheetByName('Sheet1');
  if (def && ss.getSheets().length > 1 && def.getLastRow() === 0) ss.deleteSheet(def);

  if (posisiBaru) seedPosisi_();
  Logger.log('Setup selesai. Spreadsheet: ' + ss.getUrl());
  if (CONFIG.SYNC_EMAIL) { try { pasangJadwalSync(); } catch (e) { Logger.log('Jadwal sync: jalankan pasangJadwalSync() manual.'); } }
  try { linkDashboard(); } catch (e) { Logger.log('Link dashboard: deploy web app dulu, lalu jalankan linkDashboard().'); }
  return 'Setup selesai: ' + ss.getUrl();
}

/**
 * RESET SEMUA DATA (jalankan dari editor). Sebelum menghapus, spreadsheet otomatis di-backup (salinan lengkap di Drive).
 * Dihapus: Kandidat, Tahap Kandidat, Hasil Interview, Detail Skor, Riwayat Kandidat, Antrian Sync,
 *          sheet "Users" (tidak dipakai lagi) dan sheet "(lama …)" sisa versi sebelumnya.
 * Tetap: Profil Posisi, Parameter Posisi, Jabatan, Kamus, Mapping, Pertanyaan, Proficiency Level, link dashboard & jadwal sync.
 * Link form yang sudah dikirim ke interviewer otomatis tidak berlaku.
 */
function resetSemuaData() {
  var ss = getSS_();
  var backup = ss.copy('BACKUP ' + Utilities.formatDate(new Date(), CONFIG.TZ, 'yyyy-MM-dd HHmm') + ' – ' + ss.getName());
  Logger.log('Backup dibuat: ' + backup.getUrl());
  [SH.KANDIDAT, SH.TAHAP, SH.HASIL, SH.DETAIL, SH.RIWAYAT, SH.ANTRIAN].forEach(function (name) {
    var sh = sheetAuto_(name);
    if (sh.getMaxRows() > 1) sh.getRange(2, 1, sh.getMaxRows() - 1, sh.getMaxColumns()).clear();
  });
  var hapus = [];
  ss.getSheets().forEach(function (sh) {
    var n = sh.getName();
    if (n === SH.USERS || /\(lama/.test(n)) { hapus.push(n); ss.deleteSheet(sh); }
  });
  if (hapus.length) Logger.log('Sheet dihapus: ' + hapus.join(', '));
  rapikanSheet();
  Logger.log('Reset selesai. Semua data kandidat & penilaian kosong; profil posisi & kamus tetap.');
}

/**
 * Rapikan tampilan spreadsheet (aman dijalankan kapan saja, data tidak berubah):
 * urutan sheet, header, baris beku, format tanggal, lebar kolom, kolom teknis disembunyikan.
 */
function rapikanSheet() {
  var ss = getSS_();
  var urut = [SH.KANDIDAT, SH.TAHAP, SH.HASIL, SH.DETAIL, SH.RIWAYAT, SH.ANTRIAN,
    SH.POSISI, SH.PARAM, SH.JABATAN, SH.KAMUS, SH.MAPPING, SH.PERTANYAAN, SH.FRAMEWORK];
  var tgl = 'dd mmm yyyy', jam = 'dd mmm yyyy hh:mm';
  var fmt = {};   // kolom (1-based) → format tanggal
  fmt[SH.KANDIDAT] = { 9: tgl };
  fmt[SH.TAHAP] = { 6: tgl, 12: jam, 13: jam, 16: jam };
  fmt[SH.HASIL] = { 2: jam, 7: tgl };
  fmt[SH.RIWAYAT] = { 1: jam };
  fmt[SH.ANTRIAN] = { 1: jam };
  fmt[SH.POSISI] = { 8: jam };
  var sembunyi = {};   // kolom teknis
  sembunyi[SH.TAHAP] = [14];        // Link Token
  sembunyi[SH.KANDIDAT] = [3];      // Posisi ID
  urut.forEach(function (name, i) {
    var sh = ss.getSheetByName(name);
    if (!sh) return;
    var n = HEADERS[name].length;
    ss.setActiveSheet(sh); ss.moveActiveSheet(i + 1);
    sh.setFrozenRows(1);
    sh.getRange(1, 1, 1, n).setValues([HEADERS[name]]).setFontWeight('bold').setBackground('#1f4e79').setFontColor('#ffffff')
      .setVerticalAlignment('middle').setWrap(true);
    sh.setRowHeight(1, 36);
    var rows = Math.max(1, sh.getMaxRows() - 1);
    sh.getRange(2, 1, rows, n).setVerticalAlignment('top');
    Object.keys(fmt[name] || {}).forEach(function (c) { sh.getRange(2, Number(c), rows, 1).setNumberFormat(fmt[name][c]); });
    sh.setColumnWidths(1, n, 150);
    (sembunyi[name] || []).forEach(function (c) { sh.hideColumns(c); });
  });
  ss.setActiveSheet(ss.getSheetByName(SH.KANDIDAT) || ss.getSheets()[0]);
  Logger.log('Spreadsheet dirapikan.');
}

/** Ganti header lama → baru tanpa memindahkan data (kolom baru ditambahkan di ujung). */
function migrasiHeader_(ss, name) {
  var sh = ss.getSheetByName(name), baru = HEADERS[name];
  if (!sh) return;
  var cur = sh.getRange(1, 1, 1, baru.length).getValues()[0];
  var cocok = HEADERS_LAMA[name].some(function (lama) {
    return cur.slice(0, lama.length).join('|') === lama.join('|') && cur.slice(lama.length).join('') === '';
  });
  if (!cocok) return;
  sh.getRange(1, 1, 1, baru.length).setValues([baru]).setFontWeight('bold').setBackground('#1f4e79').setFontColor('#ffffff');
}

/** Ambang default versi lama (skor 70/60 atau 61/41) → ambang baru (% bobot lulus 80/60). */
function ambangLama_(rec, cons) { return rec > 4 || cons > 4; }   // ambang versi lama (skor/persen) → pakai default skala 1–4
function migrasiAmbang_(ss) {
  var sh = ss.getSheetByName(SH.POSISI);
  if (!sh || sh.getLastRow() < 2 || sh.getLastColumn() < 10) return;
  var rng = sh.getRange(2, 9, sh.getLastRow() - 1, 2), v = rng.getValues(), n = 0;
  v.forEach(function (r) { if (ambangLama_(Number(r[0]), Number(r[1]))) { r[0] = CONFIG.AMBANG_REC; r[1] = CONFIG.AMBANG_CONS; n++; } });
  if (n) { rng.setValues(v); Logger.log(n + ' posisi: ambang lama diperbarui ke rata-rata ' + CONFIG.AMBANG_REC + ' / ' + CONFIG.AMBANG_CONS); }
}

/** Kamus versi lama (8 kolom) → tambah kolom "Ringkasan (1 baris)" tanpa mengganti sheet. */
function migrasiRingkasan_(ss) {
  var sh = ss.getSheetByName(SH.KAMUS);
  if (!sh) return;
  var head = HEADERS[SH.KAMUS], n = head.length;
  var cur = sh.getRange(1, 1, 1, n).getValues()[0];
  if (cur.slice(0, n - 1).join('|') !== head.slice(0, n - 1).join('|') || String(cur[n - 1]) !== '') return;
  sh.getRange(1, n).setValue(head[n - 1]).setFontWeight('bold').setBackground('#1f4e79').setFontColor('#ffffff');
  var last = sh.getLastRow();
  if (last < 2) return;
  var names = sh.getRange(2, 2, last - 1, 1).getValues();
  sh.getRange(2, n, last - 1, 1).setValues(names.map(function (r) { return [SEED_RINGKAS[String(r[0]).trim()] || '']; }));
}

/** Profil awal: 1 per level jabatan (sama seperti versi pertama) + contoh General Affairs. */
function seedPosisi_() {
  var lib = getLibrary_();
  var list = [];
  lib.jabatan.forEach(function (j) {
    var maps = lib.mapping[j.nama] || [];
    var w = Math.round(10000 / maps.length) / 100;
    var sisa = Math.round((100 - w * (maps.length - 1)) * 100) / 100;
    list.push({
      nama: j.nama , level: j.nama,
      deskripsi: 'Paket kompetensi standar ' + j.nama + ' dari Competency Dictionary. Duplikat & sesuaikan untuk posisi spesifik.',
      params: maps.map(function (m, i) {
        var p = paramFromKamus_(lib, m.kompetensi, j);
        p.bobot = i === maps.length - 1 ? sisa : w;
        p.kritikal = m.kritikal;
        return p;
      })
    });
  });
  var ga = SEED_TEMPLATE_GA;
  list.push({
    nama: 'General Affairs Officer (contoh)', level: 'Staff/Non-Staff',
    deskripsi: ga.deskripsi + ' Target level (3–4) dan kritikal masih contoh — silakan disesuaikan.',
    params: ga.params.map(function (p) {
      return {
        kode: p.kode, nama: p.nama, kategori: 'Teknis / Pengalaman', deskripsi: p.deskripsi, sumber: 'Custom', metode: p.metode,
        bobot: p.bobot, min: 3, max: 4, kritikal: p.kode === 'P7', kriteria: p.kriteria, pertanyaan: ''
      };
    })
  });
  list.forEach(function (t) { savePosisi_(t, 'setup'); });
}

/**
 * Jalankan sekali dari editor (opsional): tambahkan jabatan standar yang belum ada di sheet Jabatan.
 * Baris yang sudah ada TIDAK diubah. Fokus & keterangan disalin dari jabatan lain dengan target yang sama.
 */
function tambahJabatanStandar() {
  var std = [['Non-Staff', 1, 2], ['Officer', 1, 2], ['Specialist', 1, 2], ['Coordinator', 1, 2], ['Supervisor', 1, 2], ['Section Head', 2, 3],
    ['Department Head', 3, 4], ['Division Head', 4, 4], ['Head of', 4, 5], ['Director', 4, 5]];
  var sh = sheet_(SH.JABATAN), v = readSheet_(SH.JABATAN), ada = {}, tambah = [];
  v.forEach(function (r) { ada[String(r[0]).trim().toLowerCase()] = r; });
  if (ada['staff/non-staff']) ada['non-staff'] = ada['staff/non-staff'];
  std.forEach(function (j) {
    if (ada[j[0].toLowerCase()]) return;
    var ref = v.filter(function (r) { return Number(r[1]) === j[1] && Number(r[2]) === j[2]; })[0] || ['', '', '', '', ''];
    tambah.push([j[0], j[1], j[2], ref[3], ref[4]]);
  });
  if (tambah.length) sh.getRange(sh.getLastRow() + 1, 1, tambah.length, 5).setValues(tambah).setWrap(true).setVerticalAlignment('top');
  Logger.log(tambah.length ? 'Ditambahkan: ' + tambah.map(function (r) { return r[0]; }).join(', ') : 'Semua jabatan standar sudah ada.');
}

function paramFromKamus_(lib, nama, jab) {
  var k = lib.kompetensi[nama] || { cluster: '', definisi: '', levels: ['', '', '', '', ''] };
  return {
    kode: '', nama: nama, kategori: k.cluster, deskripsi: k.definisi, sumber: 'Kamus', metode: 'Wawancara', bobot: 0,
    min: jab ? jab.min : 3, max: jab ? jab.max : 3, kritikal: false,
    kriteria: k.levels.slice(), pertanyaan: (lib.pertanyaan[nama] || []).join('\n')
  };
}

// ===================== WEB APP =====================
function doGet() {
  var out = HtmlService.createHtmlOutputFromFile('Index')
    .setTitle(CONFIG.APP_TITLE)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
  if (CONFIG.FAVICON_URL) {
    try { out.setFaviconUrl(CONFIG.FAVICON_URL); }
    catch (e) { console.warn('Favicon dilewati: ' + e.message); }   // URL favicon tidak valid → tetap pakai ikon bawaan
  }
  return out;
}

// ===================== AKSES DASHBOARD HR (TANPA LOGIN) =====================
/*
 * Tidak ada login. Dashboard HR dibuka lewat link berisi kunci rahasia (?k=...), browser HR menyimpan kunci itu
 * sehingga selanjutnya cukup buka URL web app biasa. Interviewer hanya menerima link form (?f=...) yang tidak
 * bisa membuka dashboard. Kunci disimpan di Script Properties.
 */
function cache_() { return CacheService.getScriptCache(); }

function normEmail_(e) { return String(e || '').trim().toLowerCase(); }

function pemilik_() {
  try { return normEmail_(Session.getEffectiveUser().getEmail()); } catch (x) { return ''; }
}

function kunciDashboard_() {
  var props = PropertiesService.getScriptProperties(), k = props.getProperty('DASHBOARD_KEY');
  if (!k) { k = (Utilities.getUuid() + Utilities.getUuid()).replace(/-/g, ''); props.setProperty('DASHBOARD_KEY', k); }
  return k;
}

/** Jalankan dari editor: link dashboard HR tampil di Execution log. Bagikan HANYA ke tim HR. */
function linkDashboard() {
  var url = appUrl_() + '?k=' + kunciDashboard_();
  if (/\/dev(\?|$)/.test(url)) Logger.log('⚠ Link berakhiran /dev (hanya bisa dibuka pemilik script & memakai kode yang belum di-deploy). ' +
    'Isi CONFIG.APP_URL dengan Web app URL dari Deploy → Manage deployments (berakhiran /exec), lalu jalankan linkDashboard() lagi.');
  Logger.log('LINK DASHBOARD HR (jangan dibagikan ke interviewer): ' + url);
  return url;
}

/** Jalankan dari editor bila link dashboard bocor: link lama langsung tidak berlaku. */
function gantiKunciDashboard() {
  PropertiesService.getScriptProperties().deleteProperty('DASHBOARD_KEY');
  return linkDashboard();
}

/**
 * URL web app untuk link yang dikirim (form interviewer, reset password, notifikasi).
 * Diubah ke format /a/~/macros/ agar tidak muncul error "not found / file tidak bisa dibuka"
 * bila penerima login ke beberapa akun Google sekaligus di browser.
 */
function appUrl_() {
  var u = String(CONFIG.APP_URL || ScriptApp.getService().getUrl() || '');
  return u.replace(/^https:\/\/script\.google\.com\/(?:a\/[^\/]+\/macros\/|a\/macros\/[^\/]+\/|macros\/)/, 'https://script.google.com/a/~/macros/');
}

/** Cek kunci dashboard. Return "HR" (dipakai sebagai nama pengubah di log). Salah / kosong → 'AKSES_DITOLAK'. */
function auth_(req) {
  var k = String((req && req.token) || '');
  if (!k || k !== kunciDashboard_()) throw new Error('AKSES_DITOLAK');
  return 'HR';
}
function isAdmin_() { return true; }
function wajibAdmin_(req) { return auth_(req); }
function bolehLihat_() { return true; }

function getLibrary_() {
  var kompetensi = {};
  readSheet_(SH.KAMUS).forEach(function (r) {
    kompetensi[String(r[1]).trim()] = { cluster: r[0], definisi: r[2], levels: [r[3], r[4], r[5], r[6], r[7]], ringkas: String(r[8] || '') };
  });
  var jabatan = readSheet_(SH.JABATAN).map(function (r) {
    return { nama: String(r[0]).trim(), min: Number(r[1]), max: Number(r[2]), fokus: r[3], ket: r[4] };
  });
  var mapping = {};
  readSheet_(SH.MAPPING).forEach(function (r) {
    var j = String(r[0]).trim();
    (mapping[j] = mapping[j] || []).push({ kompetensi: String(r[2]).trim(), kritikal: String(r[3]).trim().toUpperCase() === 'Y' });
  });
  var pertanyaan = {};
  readSheet_(SH.PERTANYAAN).forEach(function (r) {
    var k = String(r[0]).trim();
    (pertanyaan[k] = pertanyaan[k] || []).push(r[2]);
  });
  // Jabatan yang belum punya baris di sheet Mapping (mis. Officer, Specialist) memakai paket jabatan lain dengan target Min–Max yang sama
  jabatan.forEach(function (j) {
    if (mapping[j.nama]) return;
    var sama = jabatan.filter(function (x) { return x.min === j.min && x.max === j.max && mapping[x.nama]; })[0];
    if (!sama) Object.keys(mapping).some(function (nm) {
      var x = SEED_JABATAN.filter(function (r) { return r[0] === nm; })[0];
      if (x && Number(x[1]) === j.min && Number(x[2]) === j.max) { sama = { nama: nm }; return true; }
      return false;
    });
    if (sama) mapping[j.nama] = mapping[sama.nama];
  });
  // nama jabatan versi awal yang sudah diganti di sheet (mis. "Staff/Non-Staff") → targetnya, untuk profil lama
  var jabatanLama = {};
  SEED_JABATAN.forEach(function (r) {
    if (!jabatan.some(function (j) { return j.nama === r[0]; })) jabatanLama[r[0]] = { min: Number(r[1]), max: Number(r[2]) };
  });
  return { kompetensi: kompetensi, jabatan: jabatan, mapping: mapping, pertanyaan: pertanyaan, jabatanLama: jabatanLama };
}

function getPosisi_(includeInactive) {
  var params = {};
  readSheet_(SH.PARAM).forEach(function (r) {
    var id = String(r[0]);
    (params[id] = params[id] || []).push({
      urutan: Number(r[1]), kode: String(r[2]), nama: String(r[3]), kategori: String(r[4]), deskripsi: String(r[5]),
      sumber: String(r[6] || 'Custom'), metode: String(r[7] || ''), bobot: Number(r[8]) || 0,
      min: Number(r[9]) || 1, max: Number(r[10]) || Number(r[9]) || 1, kritikal: String(r[11]).toUpperCase() === 'Y',
      kriteria: [r[12], r[13], r[14], r[15], r[16]].map(String), pertanyaan: String(r[17] || '')
    });
  });
  return readSheet_(SH.POSISI).map(function (r) {
    var id = String(r[0]);
    return {
      id: id, nama: String(r[1]), level: String(r[2]), deskripsi: String(r[3]),
      ambangRec: ambangLama_(Number(r[8]), Number(r[9])) ? CONFIG.AMBANG_REC : (Number(r[8]) || CONFIG.AMBANG_REC),
      ambangCons: ambangLama_(Number(r[8]), Number(r[9])) ? CONFIG.AMBANG_CONS : (Number(r[9]) || CONFIG.AMBANG_CONS),
      aktif: String(r[5]).toUpperCase() !== 'N', diubahOleh: r[6], diubahPada: fmt_(r[7], 'dd MMM yyyy HH:mm'),
      params: (params[id] || []).sort(function (a, b) { return a.urutan - b.urutan; })
    };
  }).filter(function (t) { return includeInactive || t.aktif; });
}

/** Semua data awal aplikasi dalam satu panggilan. */
function getConfig(req) {
  auth_(req);
  return { isAdmin: true,
    tahap: CONFIG.TAHAP, syncAktif: !!CONFIG.SYNC_EMAIL, jafAktif: !!CONFIG.JAF_SPREADSHEET_ID, posisi: getPosisi_(true), library: getLibrary_(), skor: { rec: CONFIG.AMBANG_REC, cons: CONFIG.AMBANG_CONS } };
}

// ===================== KELOLA POSISI (ADMIN) =====================
/** req: {token, data: posisi} */
function savePosisi(req) {
  var me = auth_(req), t = req.data;
  if (!isAdmin_(me)) throw new Error('Anda tidak punya akses untuk mengubah profil posisi.');
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try { return savePosisi_(t, me); } finally { lock.releaseLock(); }
}

function savePosisi_(t, by) {
  if (!t || !String(t.nama || '').trim()) throw new Error('Nama posisi wajib diisi.');
  if (!t.params || !t.params.length) throw new Error('Posisi minimal punya 1 parameter.');
  t.params.forEach(function (p, i) {
    var label = p.nama || ('ke-' + (i + 1));
    if (!String(p.nama || '').trim()) throw new Error('Nama parameter ke-' + (i + 1) + ' masih kosong.');
    if (!(Number(p.bobot) > 0)) throw new Error('Bobot "' + label + '" harus lebih dari 0.');
    var mn = Number(p.min), mx = Number(p.max);
    if (!(mn >= 1 && mn <= 5 && mx >= 1 && mx <= 5)) throw new Error('Target "' + label + '" harus 1–5.');
    if (mn > mx) throw new Error('Target Min "' + label + '" lebih besar dari Target Max.');
  });
  var rec = Number(t.ambangRec) || CONFIG.AMBANG_REC, cons = Number(t.ambangCons) || CONFIG.AMBANG_CONS;
  if (!(rec >= 1 && rec <= 4 && cons >= 1 && cons <= 4)) throw new Error('Ambang rata-rata harus antara 1 dan 4.');
  if (cons > rec) throw new Error('Ambang Consider tidak boleh lebih besar dari ambang Recommended.');

  var sh = sheet_(SH.POSISI), all = sh.getDataRange().getValues();
  var id = t.id || ('POS-' + Utilities.getUuid().replace(/-/g, '').slice(0, 10).toUpperCase());
  var row = [id, String(t.nama).trim(), t.level || '', t.deskripsi || '', '', t.aktif === false ? 'N' : 'Y', by || '', new Date(), rec, cons];
  var idx = -1;
  for (var i = 1; i < all.length; i++) if (String(all[i][0]) === id) { idx = i; break; }
  if (idx > 0) sh.getRange(idx + 1, 1, 1, row.length).setValues([row]);
  else sh.appendRow(row);

  var others = readSheet_(SH.PARAM).filter(function (r) { return String(r[0]) !== id; });
  var mine = t.params.map(function (p, i) {
    var k = (p.kriteria || []).concat(['', '', '', '', '']).slice(0, 5);
    return [id, i + 1, p.kode || ('P' + (i + 1)), String(p.nama).trim(), p.kategori || '', p.deskripsi || '', p.sumber || 'Custom',
      p.metode || '', Number(p.bobot), Number(p.min), Number(p.max), p.kritikal ? 'Y' : '', k[0], k[1], k[2], k[3], k[4], p.pertanyaan || ''];
  });
  rewrite_(SH.PARAM, others.concat(mine));
  return { id: id };
}

/** req: {token, data: {id, aktif}} */
function setPosisiAktif(req) {
  var me = auth_(req), arg = req.data;
  if (!isAdmin_(me)) throw new Error('Anda tidak punya akses untuk mengubah profil posisi.');
  var sh = sheet_(SH.POSISI), v = sh.getDataRange().getValues();
  for (var i = 1; i < v.length; i++) if (String(v[i][0]) === arg.id) {
    sh.getRange(i + 1, 6).setValue(arg.aktif ? 'Y' : 'N');
    return true;
  }
  throw new Error('Posisi tidak ditemukan.');
}

// ===================== PERHITUNGAN =====================
function skalaTeks_() {
  return 'Nilai 1–4 dibanding target jabatan: 1 = jauh di bawah target · 2 = sedikit di bawah target · 3 = sesuai target · 4 = melebihi target.';
}

/**
 * Nilai 1–4 per kompetensi (relatif terhadap target jabatan); lulus = 3 ke atas.
 * Skor Akhir = rata-rata tertimbang bobot (2 desimal).
 * Rekomendasi (ambang per posisi, default 3,0 / 2,5):
 *  - Kompetensi kritikal dengan nilai 1 atau 2 → Not Recommended
 *  - rata-rata ≥ ambang Recommended → Recommended
 *  - rata-rata ≥ ambang Consider    → Consider
 *  - selain itu                     → Not Recommended
 */
function hitung_(params, scores, rec, cons) {
  var below = 0, kritLow = [], num = 0, den = 0, lulusW = 0;
  rec = Number(rec) > 4 || !Number(rec) ? CONFIG.AMBANG_REC : Number(rec);
  cons = Number(cons) > 4 || !Number(cons) ? CONFIG.AMBANG_CONS : Number(cons);
  var detail = params.map(function (p, i) {
    var n = Number(scores[i]), lulus = n >= 3;
    if (!lulus) { below++; if (p.kritikal) kritLow.push(p.nama + ' (' + n + ')'); } else lulusW += p.bobot;
    num += p.bobot * n; den += p.bobot;
    var L = n === 4 ? Math.min(5, Number(p.max) + 1) : n === 3 ? Number(p.min) : n === 2 ? Number(p.min) - 1 : 0;
    return { skor: n, level: L, lulus: lulus, status: CONFIG.NILAI_LABEL[n - 1], setara: String(n),
      teks: n === 1 ? 'Belum terlihat / tidak ada bukti.' : ((L >= 1 && p.kriteria && p.kriteria[L - 1]) || '') };
  });
  var fit = den ? Math.round(num / den * 100) / 100 : 0, pct = den ? Math.round(lulusW / den * 100) : 0, rek, alasan;
  var f = function (x) { return String(x).replace('.', ','); };
  if (kritLow.length) { rek = REK.NO; alasan = 'Kompetensi kritikal di bawah target: ' + kritLow.join(', ') + '.'; }
  else if (fit >= rec) { rek = REK.YES; alasan = 'Rata-rata ' + f(fit) + ' (≥ ' + f(rec) + ').'; }
  else if (fit >= cons) { rek = REK.MAYBE; alasan = 'Rata-rata ' + f(fit) + ' (antara ' + f(cons) + ' dan ' + f(rec) + ').'; }
  else { rek = REK.NO; alasan = 'Rata-rata ' + f(fit) + ' (< ' + f(cons) + ').'; }
  return { detail: detail, below: below, fit: fit, pct: pct, rek: rek, alasan: alasan };
}

function targetTeks_(p) { return 'L' + (p.min === p.max ? p.min : p.min + '–L' + p.max); }

// ===================== SIMPAN PENILAIAN =====================
/**
 * Simpan satu penilaian untuk kandidat k + tahap kode. p: {tanggal, interviewer, posisiTeks, levelTeks, scores[],
 * kekuatan, pengembangan, catatan, rekInterviewer}. Dipanggil dari form link (submitFormLink).
 */
function simpanPenilaian_(k, kode, p, oleh) {
  var tRow = k.tahap.filter(function (x) { return x.kode === kode; })[0];
  if (!tRow) throw new Error('Tahap interview tidak dikenal.');
  if (tRow.status === 'Dilewati') throw new Error('Tahap ini sudah ditandai dilewati oleh HR.');
  var kunci = tahapTerkunci_(k, kode);
  if (kunci) throw new Error('Tahap sebelumnya (' + kunci + ') belum selesai.');
  var namaInt = String(p.interviewer || '').trim();
  if (!namaInt) throw new Error('Nama interviewer wajib diisi.');
  if (!p.tanggal) throw new Error('Tanggal interview wajib diisi.');
  if (!String(p.kekuatan || '').trim()) throw new Error('Kekuatan Utama Kandidat wajib diisi.');
  if (!String(p.pengembangan || '').trim()) throw new Error('Area Pengembangan wajib diisi.');
  if ([REK.YES, REK.MAYBE, REK.NO].indexOf(p.rekInterviewer) < 0) throw new Error('Rekomendasi Interviewer wajib dipilih.');
  var semua = getPosisi_(true), t = semua.filter(function (x) { return x.id === k.posisiId; })[0];
  if (!t) throw new Error('Profil posisi kandidat tidak ditemukan. Hubungi HR.');
  // Jabatan diganti interviewer → profil penilaian jabatan itu, target semua parameter = target jabatan (sama seperti form)
  var lib = getLibrary_(), lvPilih = String(p.levelTeks || '').trim();
  var jab = lib.jabatan.filter(function (j) { return j.nama === lvPilih; })[0];
  if (jab && lvPilih !== k.jabatan) {
    var pj = profilUntukJabatan_(lib, semua, lvPilih, t);
    if (pj) t = JSON.parse(JSON.stringify(pj));
    t.params = t.params.map(function (prm) { var c = JSON.parse(JSON.stringify(prm)); c.min = jab.min; c.max = jab.max; return c; });
  }
  var scores = t.params.map(function (prm, i) {
    var raw = (p.scores || [])[i];
    var s = (raw === null || raw === undefined || raw === '') ? NaN : Number(raw);
    if ([1, 2, 3, 4].indexOf(s) < 0) throw new Error('Nilai "' + prm.nama + '" harus 1, 2, 3, atau 4.');
    return s;
  });
  var res = hitung_(t.params, scores, t.ambangRec, t.ambangCons);
  var posTeks = String(p.posisiTeks || '').trim() || k.posisiDilamar || t.nama;
  var lvTeks = lvPilih || k.jabatan || t.level;
  var tgl = new Date(p.tanggal);
  if (isNaN(tgl.getTime())) throw new Error('Tanggal interview tidak valid.');

  var id = 'INT-' + Utilities.formatDate(new Date(), CONFIG.TZ, 'yyyyMMdd') + '-' + Utilities.getUuid().replace(/-/g, '').slice(0, 6).toUpperCase();
  sheet_(SH.HASIL).appendRow([
    id, new Date(), t.id, posTeks, lvTeks, k.nama, tgl,
    namaInt, oleh || '', res.fit, res.below, res.rek, res.alasan,
    p.rekInterviewer, p.kekuatan || '', p.pengembangan || '', p.catatan || '', res.pct,
    k.id, kode
  ]);
  var rows = t.params.map(function (prm, i) {
    var d = res.detail[i];
    return [id, k.nama, t.id, prm.kode, prm.nama, prm.kategori, prm.sumber, prm.bobot, prm.min, prm.max,
      d.skor, d.lulus ? 'Y' : '', d.status, prm.kritikal ? 'Y' : '', d.teks, '', d.setara];
  });
  var det = sheet_(SH.DETAIL);
  det.getRange(det.getLastRow() + 1, 1, rows.length, rows[0].length).setValues(rows);
  // hasil tahap = rekomendasi interviewer (penilaian terbaru menggantikan yang lama; riwayat tetap di Hasil Interview)
  updateTahap_(k.id, kode, { status: 'Dinilai', hasil: p.rekInterviewer, tanggal: tgl, interviewer: namaInt,
    skor: res.fit, penilaianId: id, override: '', alasan: '' }, oleh || namaInt);
  return { id: id, res: res };
}

// ===================== FORM LINK (TANPA LOGIN) =====================
/** Cari tahap berdasarkan token link. → {k, t} atau error ramah. */
function tahapDariToken_(token) {
  token = String(token || '').trim();
  if (!/^[A-Za-z0-9]{10,}$/.test(token)) throw new Error('LINK_TIDAK_VALID');
  var v = sheet_(SH.TAHAP).getDataRange().getValues(), kid = '', kode = '';
  for (var i = 1; i < v.length; i++) if (String(v[i][13]) === token) { kid = String(v[i][0]); kode = String(v[i][1]); break; }
  if (!kid) throw new Error('LINK_TIDAK_VALID');
  var k = kandidat_(kid);
  if (!k) throw new Error('LINK_TIDAK_VALID');
  return { k: k, t: k.tahap.filter(function (x) { return x.kode === kode; })[0] };
}

function pesanLink_(e) {
  return e.message === 'LINK_TIDAK_VALID'
    ? 'Link ini sudah tidak berlaku (sudah dipakai untuk submit, atau HR membuat link baru). Hubungi HR jika perlu menilai lagi.'
    : e.message;
}

/** Nama jabatan lama (mis. "Staff/Non-Staff") yang sudah tidak ada di sheet Jabatan → jabatan pertama dengan target yang sama. */
function jabatanSekarang_(lib, nama) {
  if (!nama || lib.jabatan.some(function (j) { return j.nama === nama; })) return nama;
  var s = SEED_JABATAN.filter(function (r) { return r[0] === nama; })[0];
  if (!s) return nama;
  var j = lib.jabatan.filter(function (x) { return x.min === Number(s[1]) && x.max === Number(s[2]); })[0];
  return j ? j.nama : nama;
}

/** Target (min–max) sebuah profil posisi: dari Level Jabatan-nya di sheet Jabatan, atau target parameter terbanyak. */
function targetProfil_(lib, p) {
  var j = lib.jabatan.filter(function (x) { return x.nama === p.level; })[0] || (lib.jabatanLama || {})[p.level];
  if (j) return { min: Number(j.min), max: Number(j.max) };
  var hit = {}, best = '';
  (p.params || []).forEach(function (x) { var k = x.min + '-' + x.max; hit[k] = (hit[k] || 0) + 1; if (!best || hit[k] > hit[best]) best = k; });
  return best ? { min: Number(best.split('-')[0]), max: Number(best.split('-')[1]) } : { min: 0, max: 0 };
}

/**
 * Profil penilaian (form) untuk sebuah jabatan: profil pilihan (prefer) bila targetnya sama, lalu profil aktif yang
 * Level Jabatan-nya persis jabatan itu, lalu profil aktif lain dengan target yang sama. Null bila tidak ada.
 */
function profilUntukJabatan_(lib, daftar, jabNama, prefer) {
  var j = lib.jabatan.filter(function (x) { return x.nama === jabNama; })[0];
  if (!j) return prefer || null;
  var sama = function (p) { var t = targetProfil_(lib, p); return t.min === j.min && t.max === j.max; };
  if (prefer && sama(prefer)) return prefer;
  var aktif = daftar.filter(function (p) { return p.aktif; });
  return aktif.filter(function (p) { return p.level === jabNama; })[0] || aktif.filter(sama)[0] || null;
}

function paramForm_(lib, p) {
  var kk = p.sumber === 'Kamus' && lib.kompetensi[p.nama];
  return { kode: p.kode, nama: p.nama, kategori: p.kategori, deskripsi: p.deskripsi, sumber: p.sumber, bobot: p.bobot, min: p.min, max: p.max,
    kritikal: p.kritikal, kriteria: p.kriteria, pertanyaan: p.pertanyaan, ringkas: (kk && kk.ringkas) || p.deskripsi || p.kategori || '' };
}
function posisiForm_(lib, pos) {
  return { id: pos.id, nama: pos.nama, level: pos.level, deskripsi: pos.deskripsi, ambangRec: pos.ambangRec, ambangCons: pos.ambangCons,
    params: pos.params.map(function (p) { return paramForm_(lib, p); }) };
}

/** Data untuk form link. arg: {t} — hanya data kandidat & parameter posisinya (tanpa data lain). */
function getFormLink(arg) {
  try {
    var x = tahapDariToken_(arg && arg.t), k = x.k, t = x.t;
    if (k.status !== 'Aktif') throw new Error('Proses rekrutmen kandidat ini sudah ditutup. Hubungi HR.');
    if (t.status === 'Dilewati') throw new Error('Tahap ini sudah ditandai dilewati oleh HR. Hubungi HR.');
    var kunci = tahapTerkunci_(k, t.kode);
    if (kunci) throw new Error('Form belum bisa diisi karena tahap ' + kunci + ' belum selesai. Hubungi HR.');
    var semua = getPosisi_(true), pos = semua.filter(function (p) { return p.id === k.posisiId; })[0];
    if (!pos) throw new Error('Profil posisi kandidat tidak ditemukan. Hubungi HR.');
    var lib = getLibrary_();
    // Jabatan diganti di form → form penilaian ikut berganti ke profil jabatan itu
    var profil = {}, jabProfil = {};
    profil[pos.id] = posisiForm_(lib, pos);
    lib.jabatan.forEach(function (j) {
      var pj = profilUntukJabatan_(lib, semua, j.nama, pos);
      if (!pj) return;
      jabProfil[j.nama] = pj.id;
      if (!profil[pj.id]) profil[pj.id] = posisiForm_(lib, pj);
    });
    return {
      nama: k.nama, tahap: t.kode, tahapNama: t.nama, ulang: t.status === 'Dinilai', cv: k.cv,
      posisiTeks: k.posisiDilamar || pos.nama, levelTeks: k.jabatan,
      levelList: lib.jabatan.map(function (j) { return { nama: j.nama, min: j.min, max: j.max }; }),   // dibaca langsung dari sheet Jabatan
      posisi: profil[pos.id], profil: profil, jabProfil: jabProfil
    };
  } catch (e) { throw new Error(pesanLink_(e)); }
}

/** Submit dari form link. arg: {t, data}. Setelah tersimpan link langsung hangus. */
function submitFormLink(arg) {
  var lock = LockService.getScriptLock(), hasil, x;
  lock.waitLock(20000);
  try {
    try { x = tahapDariToken_(arg && arg.t); } catch (e) { throw new Error(pesanLink_(e)); }
    if (x.k.status !== 'Aktif') throw new Error('Proses rekrutmen kandidat ini sudah ditutup. Hubungi HR.');
    hasil = simpanPenilaian_(x.k, x.t.kode, (arg && arg.data) || {}, '');
    updateTahap_(x.k.id, x.t.kode, { token: '' }, 'Form link: ' + String((arg.data || {}).interviewer || '').trim());   // link hangus
  } finally { lock.releaseLock(); }
  var sync = antriSync_(x.k.id, x.t.kode, 'Dinilai');
  notifSubmit_(x.k, x.t, hasil, (arg.data || {}).interviewer);
  return { ok: true, nama: x.k.nama, tahapNama: x.t.nama, fit: hasil.res.fit, pct: hasil.res.pct, rek: hasil.res.rek };
}

function notifSubmit_(k, t, hasil, namaInt) {
  var to = CONFIG.NOTIF_EMAIL || pemilik_();
  if (!CONFIG.NOTIF_SUBMIT || !to) return;
  try {
    MailApp.sendEmail({ to: to, subject: 'Penilaian masuk: ' + k.nama + ' — ' + t.nama,
      htmlBody: '<div style="font-family:Arial,sans-serif;font-size:14px">' +
        '<p><b>' + esc_(namaInt || '-') + '</b> sudah submit penilaian <b>' + esc_(t.nama) + '</b> untuk <b>' + esc_(k.nama) + '</b>.</p>' +
        '<p>Skor Akhir ' + String(hasil.res.fit).replace('.', ',') + ' / 4 · Rekomendasi sistem: <b>' + esc_(hasil.res.rek) + '</b></p>' +
        '<p><a href="' + appUrl_() + '">Buka dashboard</a></p></div>' });
  } catch (e) { console.warn('Notif submit: ' + e.message); }
}

/** Kode link form: 12 huruf/angka acak (cukup pendek untuk dibagikan, sulit ditebak). */
function tokenBaru_() {
  var abc = 'ABCDEFGHJKLMNPQRSTUVWXYZabcdefghijkmnpqrstuvwxyz23456789', hex = Utilities.getUuid().replace(/-/g, '') + Utilities.getUuid().replace(/-/g, ''), out = '';
  for (var i = 0; i < 12; i++) out += abc.charAt(parseInt(hex.substr(i * 4, 4), 16) % abc.length);
  return out;
}

/** Link form untuk interviewer: link pendek Vercel bila CONFIG.LINK_PENDEK diisi, selain itu link web app. */
function linkForm_(token, base) {
  return CONFIG.LINK_PENDEK ? CONFIG.LINK_PENDEK + token : (base || appUrl_()) + '?f=' + token;
}

/** Admin: ambil link form untuk satu tahap (dibuat bila belum ada). data: {kandidatId, tahap, baru?} → {url} */
function linkTahap(req) {
  var me = wajibAdmin_(req), d = req.data || {};
  var k = kandidat_(d.kandidatId);
  if (!k) throw new Error('Kandidat tidak ditemukan.');
  var t = k.tahap.filter(function (x) { return x.kode === d.tahap; })[0];
  if (!t) throw new Error('Tahap tidak dikenal.');
  if (k.status !== 'Aktif') throw new Error('Kandidat ini sudah tidak aktif.');
  if (t.status === 'Dilewati') throw new Error('Tahap ini dilewati. Batalkan skip dulu untuk membuat link.');
  var kunci = tahapTerkunci_(k, t.kode);
  if (kunci) throw new Error('Tahap ' + kunci + ' belum selesai. Link tahap ini baru bisa dibuat setelahnya.');
  var token = t.token;
  if (!token || d.baru) {
    token = tokenBaru_();
    updateTahap_(k.id, t.kode, { token: token, linkOleh: me, linkPada: new Date() }, me);
    if (d.baru && t.token) logRiwayat_(k.id, k.nama, [['Link Baru', t.kode, 'Link lama', 'Link baru (link lama tidak berlaku)', '', '']], me);
  }
  return { url: linkForm_(token), baru: token !== t.token };
}

// ===================== REKAP & DETAIL =====================
function fmt_(v, pattern) {
  return v instanceof Date ? Utilities.formatDate(v, CONFIG.TZ, pattern || 'dd MMM yyyy') : (v == null ? '' : v);
}

function hasilRow_(r) {
  return {
    id: r[0], timestamp: fmt_(r[1], 'dd MMM yyyy HH:mm'), posisiId: r[2], posisi: r[3], level: r[4], nama: r[5],
    tanggal: fmt_(r[6]), tanggalIso: r[6] instanceof Date ? Utilities.formatDate(r[6], CONFIG.TZ, 'yyyy-MM-dd') : '', interviewer: r[7], email: r[8], fit: Number(r[9]), gap: Number(r[10]), rek: r[11], alasan: r[12],
    rekInterviewer: r[13], kekuatan: r[14], pengembangan: r[15], catatan: r[16],
    pct: r[17] === '' || isNaN(Number(r[17])) ? '' : Number(r[17]),   // % bobot lulus (penilaian versi lama: kosong)
    kandidatId: r[18] || '', tahap: r[19] || '', tahapNama: namaTahap_(r[19])
  };
}

function getRekap(req) {
  var me = auth_(req), admin = isAdmin_(me);
  return readSheet_(SH.HASIL).filter(function (r) { return bolehLihat_(r, me, admin); }).map(hasilRow_).reverse();
}

/** req: {token, data: id} */
function getDetail(req) {
  return detail_(req.data, auth_(req));
}

function detail_(id, me) {
  var admin = isAdmin_(me);
  var h = readSheet_(SH.HASIL).filter(function (r) { return r[0] === id && bolehLihat_(r, me, admin); })[0];
  if (!h) throw new Error('Data tidak ditemukan atau Anda tidak punya akses.');
  var d = hasilRow_(h);
  var pos = getPosisi_(true).filter(function (x) { return x.id === d.posisiId; })[0];
  if (pos) { d.ambangRec = pos.ambangRec; d.ambangCons = pos.ambangCons; }
  d.detail = readSheet_(SH.DETAIL).filter(function (r) { return r[0] === id; }).map(function (r) {
    return {
      kode: r[3], nama: r[4], kategori: r[5], sumber: r[6], bobot: r[7], min: r[8], max: r[9], skor: r[10],
      lulus: r[11] === 'Y', status: r[12], kritikal: r[13] === 'Y', kriteria: r[14], bukti: r[15],
      // Level Setara (versi sekarang). Data uji coba lama bisa berisi angka level atau teks lain.
      setara: r[16] === '' || r[16] == null ? '' : (isNaN(Number(r[16])) ? String(r[16]) : 'L' + r[16])
    };
  });
  return d;
}

// ===================== PDF =====================
function esc_(s) {
  return String(s == null ? '' : s).replace(/[&<>"]/g, function (c) { return { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]; });
}

/** Mengembalikan {filename, base64} — diunduh langsung di browser. */
/** req: {token, data: id} */
function getPdf(req) {
  var d = detail_(req.data, auth_(req));
  var blob = Utilities.newBlob(pdfHtml_(d), 'text/html', 'p.html').getAs('application/pdf');
  var filename = ('Penilaian_' + d.nama + '_' + d.posisi).replace(/[^\w\-]+/g, '_').replace(/_+/g, '_') + '.pdf';
  return { filename: filename, base64: Utilities.base64Encode(blob.getBytes()) };
}

function pdfHtml_(d) {
  var rc = d.rek === REK.YES ? '#1e8e4f' : d.rek === REK.MAYBE ? '#b7791f' : '#c53030';
  var sc = { 'Di bawah target': '#c53030', 'Sesuai target': '#1e8e4f', 'Di atas target': '#2b6cb0', Gap: '#c53030', Meet: '#1e8e4f', Strong: '#2b6cb0' };
  var lvBeda = d.level && String(d.level).trim() !== String(d.posisi).trim();   // hindari "Staff/Non-Staff · Staff/Non-Staff"
  var rows = d.detail.map(function (x) {
    return '<tr><td><b>' + esc_(x.kode) + ' · ' + esc_(x.nama) + '</b>' + (x.kritikal ? ' <span style="color:#c53030">(Kritikal)</span>' : '') +
      '<br><span class="m">' + esc_(x.kategori) + '</span></td>' +
      '<td class="c">' + esc_(x.bobot) + '%</td>' +
      '<td class="c">' + targetTeks_(x) + '</td>' +
      '<td class="c"><b>' + esc_(x.skor) + '</b></td>' +
      '<td class="c"><b style="color:' + (sc[x.status] || '#333') + '">' + esc_(x.status) + '</b></td>' +
      '<td>' + esc_(x.kriteria) + '</td></tr>';
  }).join('');
  return '<html><head><meta charset="utf-8"><style>' +
    'body{font-family:Arial,sans-serif;font-size:10pt;color:#1d2733}' +
    'h1{font-size:15pt;color:#1f4e79;margin:0 0 2px}' +
    'table{width:100%;border-collapse:collapse;margin-top:8px}' +
    'th{background:#1f4e79;color:#fff;font-size:9pt;padding:6px;text-align:left}' +
    'td{border:1px solid #d5dce4;padding:6px;vertical-align:top;font-size:9pt}' +
    '.c{text-align:center}.m{color:#667385;font-size:8pt}.box{border:1px solid #d5dce4;padding:8px;margin-top:8px}' +
    '.k td{border:none;padding:2px 6px 2px 0;font-size:10pt}' +
    '</style></head><body>' +
    '<h1>Hasil Penilaian Kompetensi Interview</h1><div class="m">ID ' + esc_(d.id) + '</div>' +
    '<table class="k" style="margin-top:10px">' +
    '<tr><td width="20%">Nama Kandidat</td><td width="40%"><b>' + esc_(d.nama) + '</b></td><td width="18%">Skor Akhir</td><td><b style="font-size:16pt;color:#1f4e79">' + esc_(String(d.fit).replace('.', ',')) + '</b> ' + (Number(d.fit) <= 4 ? '/ 4' : '/ 100') + '</td></tr>' +
    '<tr><td>Posisi</td><td>' + esc_(d.posisi) + (lvBeda ? ' <span class="m">(' + esc_(d.level) + ')</span>' : '') + '</td><td>Di bawah target</td><td>' + esc_(d.gap) + ' kompetensi</td></tr>' +
    (d.tahapNama ? '<tr><td>Tahap</td><td>' + esc_(d.tahapNama) + '</td><td></td><td></td></tr>' : '') +
    '<tr><td></td><td></td><td>Rekomendasi Sistem</td><td><b style="color:' + rc + '">' + esc_(d.rek) + '</b></td></tr>' +
    '<tr><td>Tanggal Interview</td><td>' + esc_(d.tanggal || d.timestamp) + '</td><td>Alasan</td><td>' + esc_(d.alasan) + '</td></tr>' +
    '<tr><td>Interviewer</td><td>' + esc_(d.interviewer) + '</td><td>Rek. Interviewer</td><td><b>' + esc_(d.rekInterviewer || '-') + '</b></td></tr>' +
    '</table>' +
    '<table><tr><th width="25%">Parameter</th><th width="7%">Bobot</th><th width="8%">Target</th><th width="7%">Nilai</th><th width="15%">Status</th><th>Keterangan</th></tr>' + rows + '</table>' +
    '<div class="m" style="margin-top:4px">' + esc_(skalaTeks_()) + ' Skor Akhir = rata-rata tertimbang bobot. Recommended ≥ ' + esc_(String(d.ambangRec || CONFIG.AMBANG_REC).replace('.', ',')) +
      ' · Consider ≥ ' + esc_(String(d.ambangCons || CONFIG.AMBANG_CONS).replace('.', ',')) + ' · kompetensi kritikal bernilai 1–2 → Not Recommended.</div>' +
    '<div class="box"><b>Kekuatan:</b> ' + esc_(d.kekuatan || '-') + '</div>' +
    '<div class="box"><b>Area Pengembangan:</b> ' + esc_(d.pengembangan || '-') + '</div>' +
    '<div class="box"><b>Catatan:</b> ' + esc_(d.catatan || '-') + '</div>' +
    '<table class="k" style="margin-top:28px"><tr><td>Interviewer,<br><br><br><br>( ' + esc_(d.interviewer) + ' )</td></tr></table>' +
    '</body></html>';
}

// ===================== KANDIDAT & TAHAP INTERVIEW =====================
function namaTahap_(kode) {
  var t = CONFIG.TAHAP.filter(function (x) { return x.kode === kode; })[0];
  return t ? t.nama : (kode || '');
}

/** Semua kandidat lengkap dengan tahapannya. */
function kandidatAll_() {
  var um = {}, pos = {}, lib = getLibrary_();
  getPosisi_(true).forEach(function (p) { pos[p.id] = p; });
  var tahap = {};
  var tv = sheet_(SH.TAHAP).getDataRange().getValues();
  // rekomendasi sistem & interviewer per penilaian (sheet Hasil Interview)
  var hasilMap = {};
  readSheet_(SH.HASIL).forEach(function (h) { hasilMap[String(h[0])] = { sistem: String(h[11] || ''), interviewer: String(h[13] || '') }; });
  for (var i = 1; i < tv.length; i++) {
    var r = tv[i], kid = String(r[0]);
    if (!kid) continue;
    var iv = String(r[2] || '').trim(), em = normEmail_(iv), hm = hasilMap[String(r[7] || '')] || {};   // nama interviewer (dari form). Data lama berisi email.
    (tahap[kid] = tahap[kid] || {})[String(r[1])] = {
      row: i + 1, kode: String(r[1]), nama: namaTahap_(r[1]), interviewer: iv, interviewerNama: (um[em] && um[em].nama) || iv,
      token: String(r[13] || ''), linkOleh: String(r[14] || ''), linkPada: fmt_(r[15], 'dd MMM yyyy HH:mm'),
      status: String(r[3] || 'Belum'), hasil: String(r[4] || ''), tanggal: fmt_(r[5]), tanggalIso: r[5] instanceof Date ? Utilities.formatDate(r[5], CONFIG.TZ, 'yyyy-MM-dd') : '', skor: r[6] === '' ? '' : Number(r[6]),
      penilaianId: String(r[7] || ''), rekSistem: hm.sistem || '', rekInterviewer: hm.interviewer || '', override: String(r[8]).toUpperCase() === 'Y', alasan: String(r[9] || ''),
      diubahOleh: String(r[10] || ''), diubahPada: fmt_(r[11], 'dd MMM yyyy HH:mm'), sync: fmt_(r[12], 'dd MMM yyyy HH:mm')
    };
  }
  return readSheet_(SH.KANDIDAT).map(function (r) {
    var id = String(r[0]), p = pos[String(r[2])];
    var tl = CONFIG.TAHAP.map(function (t) {
      return (tahap[id] && tahap[id][t.kode]) || { kode: t.kode, nama: t.nama, interviewer: '', interviewerNama: '', status: 'Belum', hasil: '', tanggal: '', tanggalIso: '', skor: '', penilaianId: '', override: false, alasan: '', sync: '', token: '', linkOleh: '', linkPada: '' };
    });
    var aktif = tl.filter(function (t) { return t.status === 'Belum'; })[0];
    return {
      id: id, nama: String(r[1]), posisiId: String(r[2]), posisiNama: p ? p.nama : '(posisi tidak ditemukan)', level: p ? p.level : '',
      posisiDilamar: String(r[3] || ''), sumber: String(r[4] || ''), refJaf: String(r[5] || ''), status: String(r[6] || 'Aktif'),
      dibuatOleh: String(r[7] || ''), dibuatPada: fmt_(r[8]), catatan: String(r[9] || ''), cv: String(r[10] || ''),
      jabatan: String(r[11] || '') || (p ? jabatanSekarang_(lib, p.level) : ''),
      tahap: tl, tahapBerikut: aktif ? aktif.kode : ''
    };
  });
}

function kandidat_(id) { return kandidatAll_().filter(function (k) { return k.id === id; })[0]; }

/** Ubah satu baris tahap (dibuat bila belum ada). f: {interviewer (nama), status, hasil, tanggal, skor, penilaianId, override, alasan, sync, token, linkOleh, linkPada} */
function updateTahap_(kid, kode, f, by) {
  var sh = sheet_(SH.TAHAP), v = sh.getDataRange().getValues(), row = -1;
  for (var i = 1; i < v.length; i++) if (String(v[i][0]) === kid && String(v[i][1]) === kode) { row = i + 1; break; }
  var cur = row > 0 ? v[row - 1].slice(0, HEADERS[SH.TAHAP].length) : [kid, kode, '', 'Belum'];
  while (cur.length < HEADERS[SH.TAHAP].length) cur.push('');
  if (f.interviewer !== undefined) cur[2] = String(f.interviewer || '').trim();
  if (f.status !== undefined) cur[3] = f.status;
  if (f.hasil !== undefined) cur[4] = f.hasil;
  if (f.tanggal !== undefined) cur[5] = f.tanggal;
  if (f.skor !== undefined) cur[6] = f.skor;
  if (f.penilaianId !== undefined) cur[7] = f.penilaianId;
  if (f.override !== undefined) cur[8] = f.override ? 'Y' : '';
  if (f.alasan !== undefined) cur[9] = f.alasan;
  if (f.sync !== undefined) cur[12] = f.sync;
  if (f.token !== undefined) cur[13] = f.token;
  if (f.linkOleh !== undefined) cur[14] = f.linkOleh;
  if (f.linkPada !== undefined) cur[15] = f.linkPada;
  if (f.sync === undefined) { cur[10] = by || ''; cur[11] = new Date(); }
  if (row > 0) sh.getRange(row, 1, 1, cur.length).setValues([cur]);
  else sh.appendRow(cur);
}

/** Nama tahap sebelumnya yang belum selesai (status Belum), atau '' jika tahap ini sudah boleh dimulai. */
function tahapTerkunci_(k, kode) {
  var def = CONFIG.TAHAP.filter(function (x) { return x.kode === kode; })[0];
  if (!def || !def.setelah) return '';
  var syarat = k.tahap.filter(function (x) { return x.kode === def.setelah; })[0];
  return syarat && syarat.status === 'Belum' ? syarat.nama : '';
}

/** Daftar kandidat (admin). Setiap tahap membawa url link form bila sudah dibuat. */
function getKandidatList(req) {
  wajibAdmin_(req);
  var base = appUrl_();
  return kandidatAll_().map(function (k) {
    k.tahap.forEach(function (t) { t.url = t.token ? linkForm_(t.token, base) : ''; delete t.token; });
    return k;
  }).reverse();
}

/** Baca sheet JAF → [{ref, nama, posisi, tanggal, cv}] (urut terbaru dulu). */
function jafRows_() {
  if (!CONFIG.JAF_SPREADSHEET_ID) throw new Error('JAF_SPREADSHEET_ID belum diisi di CONFIG (Code.gs).');
  var ss = SpreadsheetApp.openById(CONFIG.JAF_SPREADSHEET_ID);
  var sh = CONFIG.JAF_SHEET_NAME ? ss.getSheetByName(CONFIG.JAF_SHEET_NAME) : ss.getSheets()[0];
  if (!sh) throw new Error('Sheet JAF "' + CONFIG.JAF_SHEET_NAME + '" tidak ditemukan.');
  var v = sh.getDataRange().getValues();
  if (v.length < 2) return [];
  var head = v[0].map(function (h) { return String(h).trim().toLowerCase(); });
  var cari = function (kata) { kata = String(kata).toLowerCase(); var i = head.indexOf(kata); if (i < 0) i = head.findIndex(function (h) { return h.indexOf(kata) >= 0; }); return i; };
  var iNama = cari(CONFIG.JAF_KOLOM_NAMA); if (iNama < 0) iNama = cari('nama');
  var iPos = cari(CONFIG.JAF_KOLOM_POSISI);
  var iTgl = -1;
  ['timestamp', 'submitted', 'tanggal', 'waktu', 'date'].some(function (k) { iTgl = cari(k); return iTgl >= 0; });
  var iCv = cari(CONFIG.JAF_KOLOM_CV);
  if (iNama < 0) throw new Error('Kolom "' + CONFIG.JAF_KOLOM_NAMA + '" tidak ditemukan di sheet JAF.');
  // link CV: isi sel berupa URL, atau teks ber-hyperlink, atau ID file Google Drive
  var rich = null;
  if (iCv >= 0) { try { rich = sh.getRange(1, iCv + 1, v.length, 1).getRichTextValues(); } catch (e) { rich = null; } }
  var linkCv = function (i) {
    if (iCv < 0) return '';
    var url = rich && rich[i] && rich[i][0] && rich[i][0].getLinkUrl ? rich[i][0].getLinkUrl() : '';
    var raw = String(v[i][iCv] || '').trim();
    if (url) return url;
    var m = raw.match(/https?:\/\/\S+/);
    if (m) return m[0];
    if (/^[\w-]{25,}$/.test(raw)) return 'https://drive.google.com/open?id=' + raw;
    return '';
  };
  var out = [];
  for (var i = 1; i < v.length; i++) {
    var nama = String(v[i][iNama] || '').trim();
    if (!nama) continue;
    out.push({ ref: sh.getName() + '!' + (i + 1), nama: nama, posisi: iPos >= 0 ? String(v[i][iPos] || '') : '',
      tanggal: iTgl >= 0 ? fmt_(v[i][iTgl]) : '', cv: linkCv(i) });
  }
  return out.reverse();
}

/** Jalankan dari editor untuk mengecek koneksi ke JAF: kolom yang terbaca & 3 pelamar terbaru tampil di Execution log. */
function tesJaf() {
  var ss = SpreadsheetApp.openById(CONFIG.JAF_SPREADSHEET_ID);
  var sh = CONFIG.JAF_SHEET_NAME ? ss.getSheetByName(CONFIG.JAF_SHEET_NAME) : ss.getSheets()[0];
  if (!sh) throw new Error('Sheet "' + CONFIG.JAF_SHEET_NAME + '" tidak ada. Sheet yang tersedia: ' + ss.getSheets().map(function (x) { return x.getName(); }).join(', '));
  var head = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0].map(String);
  var cek = function (kata) { var k = String(kata).toLowerCase(); var i = head.findIndex(function (h) { return h.trim().toLowerCase() === k; });
    if (i < 0) i = head.findIndex(function (h) { return h.toLowerCase().indexOf(k) >= 0; }); return i < 0 ? '✗ TIDAK DITEMUKAN' : '✓ kolom "' + head[i] + '"'; };
  Logger.log('Sheet: ' + sh.getName() + ' · ' + (sh.getLastRow() - 1) + ' baris');
  Logger.log('Nama   (' + CONFIG.JAF_KOLOM_NAMA + '): ' + cek(CONFIG.JAF_KOLOM_NAMA));
  Logger.log('Posisi (' + CONFIG.JAF_KOLOM_POSISI + '): ' + cek(CONFIG.JAF_KOLOM_POSISI));
  Logger.log('CV     (' + CONFIG.JAF_KOLOM_CV + '): ' + cek(CONFIG.JAF_KOLOM_CV));
  var tg = ['timestamp', 'submitted', 'tanggal', 'waktu', 'date'].map(cek).filter(function (x) { return x.charAt(0) === '✓'; })[0];
  Logger.log('Tanggal: ' + (tg || '✗ tidak ditemukan (opsional, hanya untuk tampilan)'));
  jafRows_().slice(0, 3).forEach(function (j) { Logger.log('• ' + j.nama + ' | ' + (j.posisi || '-') + ' | CV: ' + (j.cv || '(kosong / bukan link)')); });
}

/** Daftar pelamar dari spreadsheet JAF (admin). */
function getJafList(req) {
  wajibAdmin_(req);
  var sudah = {};
  readSheet_(SH.KANDIDAT).forEach(function (r) { sudah[String(r[1]).trim().toLowerCase()] = true; });
  return jafRows_().map(function (j) { j.sudah = !!sudah[j.nama.toLowerCase()]; return j; });
}

/** Cari pelamar di JAF berdasarkan nama (admin) → maks 10 hasil terbaru. data: nama */
function cariJaf(req) {
  wajibAdmin_(req);
  var q = String(req.data || '').trim().toLowerCase().replace(/\s+/g, ' ');
  if (q.length < 3) throw new Error('Ketik minimal 3 huruf nama kandidat.');
  return jafRows_().filter(function (j) { return j.nama.toLowerCase().replace(/\s+/g, ' ').indexOf(q) >= 0; }).slice(0, 10);
}

/**
 * Tambah / ubah kandidat (admin).
 * data: {id?, nama, posisiId, posisiDilamar, sumber, refJaf, status, catatan, interviewer:{HR:email,...}, alasan?, resetTahap?:[kode]}
 *  - Ganti profil posisi setelah ada tahap berjalan → wajib lewat pindahPosisi() (agar tercatat & tahap bisa di-reset).
 *  - resetTahap: tahap yang dikembalikan ke "Belum" (mis. interviewer diganti & harus menilai ulang). Penilaian lama tetap di Hasil Interview.
 *  - Semua perubahan posisi / interviewer / status dicatat di sheet "Riwayat Kandidat".
 */
function saveKandidat(req) {
  var me = wajibAdmin_(req), d = req.data || {};
  var nama = String(d.nama || '').trim().replace(/\s+/g, ' ');
  if (!nama) throw new Error('Nama lengkap kandidat wajib diisi.');
  var lama0 = d.id ? kandidat_(d.id) : null;
  var lib = getLibrary_(), semua = getPosisi_(true), jabatan = String(d.jabatan || '').trim();
  if (jabatan) {   // jabatan dipilih → profil penilaian otomatis (profil sekarang dipertahankan bila targetnya sama)
    if (!lib.jabatan.some(function (j) { return j.nama === jabatan; })) throw new Error('Jabatan "' + jabatan + '" tidak ada di sheet Jabatan.');
    var prefer = semua.filter(function (p) { return p.id === (d.posisiId || (lama0 && lama0.posisiId)); })[0];
    var pj = profilUntukJabatan_(lib, semua, jabatan, prefer);
    if (!pj) throw new Error('Belum ada profil posisi aktif untuk jabatan ' + jabatan + '. Buat dulu di Kelola Posisi.');
    d.posisiId = pj.id;
  } else if (lama0) jabatan = lama0.jabatan;
  if (!semua.some(function (p) { return p.id === d.posisiId; })) throw new Error('Pilih jabatan kandidat.');
  if (!jabatan) jabatan = jabatanSekarang_(lib, (semua.filter(function (p) { return p.id === d.posisiId; })[0] || {}).level || '');
  var um = {};
  var cv = String(d.cv || '').trim();
  if (cv && !/^https?:\/\//i.test(cv)) throw new Error('Link CV harus diawali http:// atau https://');
  var lama = lama0;
  if (d.id && !lama) throw new Error('Kandidat tidak ditemukan.');
  if (lama && (lama.posisiId !== d.posisiId || lama.jabatan !== jabatan) && !d._pindah && lama.tahap.some(function (t) { return t.status !== 'Belum'; }))
    throw new Error('Kandidat ini sudah punya tahap yang dinilai / dilewati. Gunakan tombol "Pindah Posisi" untuk mengganti posisi.');
  var reset = (d.resetTahap || []).filter(function (kode) { return CONFIG.TAHAP.some(function (t) { return t.kode === kode; }); });
  var alasan = String(d.alasan || '').trim();
  var lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    var sh = sheet_(SH.KANDIDAT), v = sh.getDataRange().getValues(), id = d.id, row = -1;
    for (var i = 1; i < v.length; i++) {
      if (id && String(v[i][0]) === id) row = i + 1;
      else if (String(v[i][1]).trim().toLowerCase() === nama.toLowerCase() && String(v[i][6]) !== 'Batal' && String(v[i][0]) !== id)
        throw new Error('Kandidat "' + nama + '" sudah ada. Gunakan data yang sudah ada (nama dipakai untuk mencocokkan ke Recruitment Tracking).');
    }
    if (!id) id = 'KDT-' + Utilities.getUuid().replace(/-/g, '').slice(0, 8).toUpperCase();
    var old = row > 0 ? v[row - 1] : null;
    var rowData = [id, nama, d.posisiId, d.posisiDilamar || '', d.sumber || (old ? old[4] : 'Manual'), d.refJaf || (old ? old[5] : ''),
      d.status || (old ? old[6] : 'Aktif'), old ? old[7] : me, old ? old[8] : new Date(), d.catatan || '',
      d.cv !== undefined ? cv : (old ? (old[10] || '') : ''), jabatan];
    if (row > 0) sh.getRange(row, 1, 1, rowData.length).setValues([rowData]); else sh.appendRow(rowData);
    var log = [];
    if (lama) {
      if (lama.nama !== nama) log.push(['Ganti Nama', '', lama.nama, nama, alasan, '']);
      if (lama.jabatan !== jabatan && !d._pindah) log.push(['Ganti Jabatan', '', lama.jabatan, jabatan, alasan, '']);
      if (lama.posisiId !== d.posisiId && !d._pindah) log.push(['Ganti Profil Penilaian', '', lama.posisiNama, namaPosisi_(d.posisiId), alasan, '']);
      if (lama.posisiDilamar !== String(d.posisiDilamar || '')) log.push(['Ganti Posisi Dilamar', '', lama.posisiDilamar, d.posisiDilamar || '', alasan, '']);
      if (lama.status !== rowData[6]) log.push(['Ganti Status', '', lama.status, rowData[6], alasan, '']);
    }
    CONFIG.TAHAP.forEach(function (t) {
      var e = d.interviewer ? d.interviewer[t.kode] : undefined, f = {};
      var cur = lama ? lama.tahap.filter(function (x) { return x.kode === t.kode; })[0] : null;
      if (e !== undefined) {
        f.interviewer = e;
        if (cur && cur.interviewer !== normEmail_(e))
          log.push(['Ganti Interviewer', t.kode, cur.interviewerNama || '(kosong)', e ? ((um[normEmail_(e)] || {}).nama || e) : '(kosong)', alasan, '']);
      }
      if (cur && reset.indexOf(t.kode) >= 0 && cur.token) f.token = '';   // link yang sudah dikirim ikut tidak berlaku
      if (cur && reset.indexOf(t.kode) >= 0 && cur.status !== 'Belum') {
        resetField_(f);
        log.push(['Reset Tahap', t.kode, cur.status + (cur.hasil ? ' · ' + cur.hasil : ''), 'Belum dinilai', alasan, cur.penilaianId]);
      }
      updateTahap_(id, t.kode, f, me);
    });
    logRiwayat_(id, nama, log, me);
  } finally { lock.releaseLock(); }
  // tahap yang di-reset → kosongkan tanggal & hasil di Recruitment Tracking
  if (lama) reset.forEach(function (kode) {
    var cur = lama.tahap.filter(function (x) { return x.kode === kode; })[0];
    if (cur && cur.status !== 'Belum') antriSync_(id, kode, 'Reset');
  });
  // posisi dilamar diubah lewat Edit → update kolom Posisi di Excel
  if (lama && lama.posisiDilamar !== String(d.posisiDilamar || '') && d.posisiDilamar) antriSyncPosisi_(id);
  return { id: id };
}

/** Isi field updateTahap_ untuk mengembalikan tahap ke "Belum dinilai". */
function resetField_(f) {
  f.interviewer = '';
  f.status = 'Belum'; f.hasil = ''; f.tanggal = ''; f.skor = ''; f.penilaianId = ''; f.override = false; f.alasan = '';
  return f;
}

function namaPosisi_(id) {
  var p = getPosisi_(true).filter(function (x) { return x.id === id; })[0];
  return p ? p.nama : id;
}

/** rows: [[jenis, tahap, dari, ke, alasan, refPenilaian], ...] */
function logRiwayat_(kid, nama, rows, by) {
  if (!rows.length) return;
  var sh = sheetAuto_(SH.RIWAYAT), now = new Date();
  var data = rows.map(function (r) { return [now, kid, nama, r[0], r[1] ? namaTahap_(r[1]) : '', r[2] || '', r[3] || '', r[4] || '', by, r[5] || '']; });
  sh.getRange(sh.getLastRow() + 1, 1, data.length, data[0].length).setValues(data);
}

/**
 * Pindah posisi / department kandidat (admin), mis. FAT → HR.
 * data: {kandidatId, posisiId, posisiDilamar, alasan, mode}
 *  mode 'awal'  = tahap pertama (HR) dipertahankan, tahap setelahnya di-reset (default)
 *       'semua' = semua tahap di-reset · 'tidak' = semua tahap dipertahankan
 *  Tahap yang di-reset → Belum dinilai (salin link baru untuk interviewer department baru).
 *  Penilaian lama tidak dihapus: tetap di Rekap dengan nama posisi lama.
 */
function pindahPosisi(req) {
  var me = wajibAdmin_(req), d = req.data || {};
  var k = kandidat_(d.kandidatId);
  if (!k) throw new Error('Kandidat tidak ditemukan.');
  var lib = getLibrary_(), semua = getPosisi_(true), jabatan = String(d.jabatan || '').trim();
  if (!lib.jabatan.some(function (j) { return j.nama === jabatan; })) throw new Error('Pilih jabatan baru.');
  var pos = profilUntukJabatan_(lib, semua, jabatan, semua.filter(function (p) { return p.id === k.posisiId; })[0]);
  if (!pos) throw new Error('Belum ada profil posisi aktif untuk jabatan ' + jabatan + '. Buat dulu di Kelola Posisi.');
  var alasan = String(d.alasan || '').trim();
  if (!alasan) throw new Error('Alasan pindah posisi wajib diisi.');
  var dilamar = String(d.posisiDilamar || '').trim();
  if (jabatan === k.jabatan && dilamar === k.posisiDilamar) throw new Error('Posisi & jabatan baru sama dengan sekarang.');
  var kodes = CONFIG.TAHAP.map(function (t) { return t.kode; });
  var reset = d.mode === 'semua' ? kodes : d.mode === 'tidak' ? [] : kodes.slice(1);
  saveKandidat({ token: req.token, data: {
    id: k.id, nama: k.nama, posisiId: k.posisiId, posisiDilamar: k.posisiDilamar, status: k.status, catatan: k.catatan,
    resetTahap: reset, alasan: 'Pindah posisi: ' + alasan } });
  // ganti posisi langsung di sheet (melewati cek "sudah ada tahap" di saveKandidat)
  var lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    var sh = sheet_(SH.KANDIDAT), v = sh.getDataRange().getValues();
    for (var i = 1; i < v.length; i++) if (String(v[i][0]) === k.id) { sh.getRange(i + 1, 3, 1, 2).setValues([[pos.id, dilamar]]); sh.getRange(i + 1, 12).setValue(jabatan); break; }
  } finally { lock.releaseLock(); }
  var dari = (k.posisiDilamar ? k.posisiDilamar + ' · ' : '') + k.jabatan;
  var ke = (dilamar ? dilamar + ' · ' : '') + jabatan;
  logRiwayat_(k.id, k.nama, [['Pindah Posisi', '', dari, ke, alasan, '']], me);
  var sync = dilamar ? antriSyncPosisi_(k.id) : 'Posisi dilamar kosong — kolom Posisi di Excel tidak diubah';
  return { id: k.id, reset: reset.map(namaTahap_), sync: sync };
}

/**
 * Edit data hasil penilaian (admin, dari Kelola): hanya Posisi, Jabatan, Nama Interviewer, Tanggal.
 * data: {id, posisiTeks, levelTeks, interviewer, tanggal}. Jabatan diganti → target parameter mengikuti jabatan baru
 * dan rekomendasi sistem dihitung ulang dari skor yang sama (daftar parameter tidak berubah).
 */
function editHasil(req) {
  var me = wajibAdmin_(req), d = req.data || {};
  var namaInt = String(d.interviewer || '').trim(), posTeks = String(d.posisiTeks || '').trim(), lv = String(d.levelTeks || '').trim();
  if (!namaInt) throw new Error('Nama interviewer wajib diisi.');
  var tgl = new Date(d.tanggal);
  if (!d.tanggal || isNaN(tgl.getTime())) throw new Error('Tanggal interview tidak valid.');
  var lib = getLibrary_(), jab = lib.jabatan.filter(function (j) { return j.nama === lv; })[0];
  if (lv && !jab) throw new Error('Jabatan "' + lv + '" tidak ada di sheet Jabatan.');
  var lock = LockService.getScriptLock(), info, log = [];
  lock.waitLock(20000);
  try {
    var sh = sheet_(SH.HASIL), v = sh.getDataRange().getValues(), row = -1;
    for (var i = 1; i < v.length; i++) if (String(v[i][0]) === d.id) { row = i + 1; break; }
    if (row < 0) throw new Error('Hasil penilaian tidak ditemukan.');
    var h = v[row - 1], kid = String(h[18] || ''), kode = String(h[19] || '');
    var lamaTgl = h[6] instanceof Date ? Utilities.formatDate(h[6], CONFIG.TZ, 'yyyy-MM-dd') : String(h[6] || '');
    if (String(h[3]) !== posTeks) log.push(['Edit Hasil · Posisi', kode, h[3], posTeks, '', d.id]);
    if (lv && String(h[4]) !== lv) log.push(['Edit Hasil · Jabatan', kode, h[4], lv, '', d.id]);
    if (String(h[7]) !== namaInt) log.push(['Edit Hasil · Interviewer', kode, h[7], namaInt, '', d.id]);
    if (lamaTgl !== Utilities.formatDate(tgl, CONFIG.TZ, 'yyyy-MM-dd')) log.push(['Edit Hasil · Tanggal', kode, lamaTgl, Utilities.formatDate(tgl, CONFIG.TZ, 'yyyy-MM-dd'), '', d.id]);
    sh.getRange(row, 4, 1, 2).setValues([[posTeks, lv || h[4]]]);
    sh.getRange(row, 7, 1, 2).setValues([[tgl, namaInt]]);
    // jabatan berubah → hitung ulang dengan target jabatan baru
    if (jab && String(h[4]) !== lv) {
      var det = sheet_(SH.DETAIL), dv = det.getDataRange().getValues(), idx = [];
      for (var j = 1; j < dv.length; j++) if (String(dv[j][0]) === d.id) idx.push(j);
      if (idx.length) {
        var params = idx.map(function (j) { return { nama: dv[j][4], bobot: Number(dv[j][7]) || 0, min: jab.min, max: jab.max, kritikal: dv[j][13] === 'Y', kriteria: [] }; });
        var scores = idx.map(function (j) { return Number(dv[j][10]); });
        var pos = getPosisi_(true).filter(function (p) { return p.id === String(h[2]); })[0] || {};
        var res = hitung_(params, scores, pos.ambangRec || CONFIG.AMBANG_REC, pos.ambangCons || CONFIG.AMBANG_CONS);
        idx.forEach(function (j, n) {
          det.getRange(j + 1, 9, 1, 2).setValues([[jab.min, jab.max]]);
          det.getRange(j + 1, 12, 1, 2).setValues([[res.detail[n].lulus ? 'Y' : '', res.detail[n].status]]);
        });
        sh.getRange(row, 11, 1, 3).setValues([[res.below, res.rek, res.alasan]]);
        sh.getRange(row, 18).setValue(res.pct);
        if (res.rek !== String(h[11])) log.push(['Edit Hasil · Rek. Sistem', kode, h[11], res.rek + ' (target ' + targetTeks_(jab) + ')', '', d.id]);
      }
    }
    // tahap yang memakai penilaian ini ikut diperbarui (nama interviewer & tanggal) → masuk antrian sync
    var k = kid ? kandidat_(kid) : null, t = k ? k.tahap.filter(function (x) { return x.kode === kode; })[0] : null;
    if (t && t.penilaianId === d.id) updateTahap_(kid, kode, { interviewer: namaInt, tanggal: tgl }, me);
    if (k) logRiwayat_(kid, k.nama, log, me);
    info = { kid: kid, kode: kode, aktif: !!(t && t.penilaianId === d.id), k: k };
  } finally { lock.releaseLock(); }
  if (info.aktif && log.length) antriSync_(info.kid, info.kode, 'Edit hasil');
  return { berubah: log.length };
}

/** Riwayat perubahan satu kandidat (admin), terbaru di atas. */
function getRiwayat(req) {
  wajibAdmin_(req);
  sheetAuto_(SH.RIWAYAT);
  return readSheet_(SH.RIWAYAT).filter(function (r) { return String(r[1]) === req.data; }).map(function (r) {
    return { waktu: fmt_(r[0], 'dd MMM yyyy HH:mm'), jenis: r[3], tahap: r[4], dari: r[5], ke: r[6], alasan: r[7], oleh: r[8], ref: r[9] };
  }).reverse();
}

/**
 * Aksi pada satu tahap — admin (semua tahap) atau interviewer yang di-assign pada tahap tersebut. data: {kandidatId, tahap, aksi, hasil?, alasan?}
 *  aksi = 'skip'   → status Dilewati, hasil "Skipped" (wajib alasan)
 *         'unskip' → kembali ke Belum dinilai
 *         'override' → ganti hasil tahap (wajib alasan); penilaian asli tetap tersimpan
 */
function aksiTahap(req) {
  var me = wajibAdmin_(req), d = req.data || {};
  var k = kandidat_(d.kandidatId);
  if (!k) throw new Error('Kandidat tidak ditemukan.');
  var t = k.tahap.filter(function (x) { return x.kode === d.tahap; })[0];
  if (!t) throw new Error('Tahap tidak dikenal.');
  var kunci = tahapTerkunci_(k, t.kode);
  if (kunci && d.aksi !== 'unskip') throw new Error('Tahap sebelumnya (' + kunci + ') belum selesai.');
  var alasan = String(d.alasan || '').trim(), jenis;
  if (d.aksi === 'skip') {
    updateTahap_(k.id, t.kode, { status: 'Dilewati', hasil: CONFIG.HASIL_SKIP, tanggal: '', skor: '', override: false, alasan: alasan }, me);
    jenis = 'Dilewati';
  } else if (d.aksi === 'unskip') {
    updateTahap_(k.id, t.kode, { status: t.penilaianId ? 'Dinilai' : 'Belum', hasil: '', tanggal: '', override: false, alasan: '' }, me);
    if (t.penilaianId) {   // kembalikan hasil penilaian terakhir
      var h = readSheet_(SH.HASIL).filter(function (r) { return r[0] === t.penilaianId; })[0];
      if (h) updateTahap_(k.id, t.kode, { hasil: h[13], tanggal: h[6], skor: h[9] }, me);
    }
    jenis = 'Dibatalkan';
  } else if (d.aksi === 'override') {
    if ([REK.YES, REK.MAYBE, REK.NO].indexOf(d.hasil) < 0) throw new Error('Pilih hasil override.');
    updateTahap_(k.id, t.kode, { status: 'Dinilai', hasil: d.hasil, tanggal: t.tanggal ? undefined : new Date(), override: true, alasan: alasan }, me);
    jenis = 'Override';
  } else throw new Error('Aksi tidak dikenal.');
  return { sync: antriSync_(k.id, t.kode, jenis) };
}

// ===================== SINKRON KE RECRUITMENT TRACKING (ANTRIAN + KIRIM TERJADWAL) =====================
/*
 * Perubahan (dinilai / override / skip / reset / pindah posisi) TIDAK langsung dikirim, tapi masuk sheet "Antrian Sync".
 * Antrian dikirim sebagai SATU email (berisi semua perubahan) setiap hari ± pukul 00:00 WIB (trigger syncHarian),
 * atau saat HR klik "Sync Excel sekarang" di dashboard. Data yang dikirim = kondisi terbaru saat dikirim.
 */
function antriSync_(kid, kode, jenis) {
  if (!CONFIG.SYNC_EMAIL) return 'Sinkron belum diaktifkan';
  try {
    sheetAuto_(SH.ANTRIAN).appendRow([new Date(), kid, kode, jenis || '']);
    return 'Masuk antrian (dikirim ± pukul ' + ('0' + CONFIG.SYNC_JAM).slice(-2) + ':00 WIB atau lewat tombol Sync Excel)';
  } catch (e) { return 'Gagal antri: ' + e.message; }
}
function antriSyncPosisi_(kid) { return antriSync_(kid, 'POSISI', 'Pindah Posisi'); }

/** Satu item payload dari kondisi terbaru kandidat k + tahap kode. */
function itemSync_(k, kode, jenis) {
  // tahapExcel = isi "Tahap Saat Ini" bila flow perlu membuat baris baru (kandidat belum ada di Excel)
  var adaUser = k.tahap.some(function (x) { return x.kode !== 'HR' && x.status !== 'Belum'; });
  var item = { namaLengkap: k.nama, posisi: k.posisiDilamar || k.posisiNama, tahap: kode, tanggal: '', hasil: '', interviewer: '', skor: '', jenis: jenis || '', kandidatId: k.id,
    tahapExcel: adaUser ? 'Interview User' : 'Interview HR' };
  if (kode === 'POSISI') return item;
  var t = k.tahap.filter(function (x) { return x.kode === kode; })[0];
  if (!t) return null;
  if (t.status === 'Dinilai') {
    item.tanggal = t.tanggalIso || '';
    item.hasil = CONFIG.SYNC_HASIL[t.hasil] || t.hasil;
    var sistem = t.rekSistem ? (CONFIG.SYNC_HASIL[t.rekSistem] || t.rekSistem) : '';
    // Kolom Hasil di Excel = rekomendasi interviewer/override + rekomendasi sistem, mis. "Recommended (Sistem: Reject)"
    if (sistem && CONFIG.SYNC_SISTEM_DI_HASIL) item.hasil += ' (Sistem: ' + sistem + ')';
    item.skor = t.skor === '' ? '' : String(t.skor);
  } else if (t.status === 'Dilewati') item.hasil = CONFIG.HASIL_SKIP;
  item.interviewer = t.interviewerNama || '';
  // tahap diputuskan HR tanpa interviewer (skip / override tanpa penilaian) → kolom nama diisi "By HR"
  if (!item.interviewer && t.status !== 'Belum') item.interviewer = CONFIG.SYNC_TANPA_INTERVIEWER;
  return item;
}

/** Kirim seluruh antrian dalam satu email. Return teks status. */
function kirimAntrian_() {
  if (!CONFIG.SYNC_EMAIL) return 'Sinkron belum diaktifkan (SYNC_EMAIL kosong).';
  var lock = LockService.getScriptLock(); lock.waitLock(30000);
  try {
    var sh = sheetAuto_(SH.ANTRIAN), rows = readSheet_(SH.ANTRIAN);
    if (!rows.length) return 'Tidak ada perubahan untuk dikirim.';
    var semua = {}, urut = [];
    kandidatAll_().forEach(function (k) { semua[k.id] = k; });
    rows.forEach(function (r) {   // satu item per kandidat + tahap (yang terbaru)
      var key = r[1] + '|' + r[2];
      if (urut.indexOf(key) < 0) urut.push(key);
    });
    var items = [];
    urut.forEach(function (key) {
      var kid = key.split('|')[0], kode = key.split('|')[1], k = semua[kid];
      if (!k) return;
      var jenis = rows.filter(function (r) { return r[1] + '|' + r[2] === key; }).map(function (r) { return r[3]; }).pop();
      var it = itemSync_(k, kode, jenis);
      if (it) items.push(it);
    });
    if (items.length) {
      var payload = { secret: CONFIG.SYNC_SECRET, jumlah: items.length, waktu: Utilities.formatDate(new Date(), CONFIG.TZ, "yyyy-MM-dd'T'HH:mm:ss"), items: items };
      MailApp.sendEmail({ to: CONFIG.SYNC_EMAIL, subject: CONFIG.SYNC_SUBJECT + ' | ' + items.length + ' perubahan', body: JSON.stringify(payload) });
      var now = new Date();
      items.forEach(function (it) { if (it.tahap !== 'POSISI') updateTahap_(it.kandidatId, it.tahap, { sync: now }); });
    }
    sh.getRange(2, 1, Math.max(1, sh.getLastRow() - 1), 4).clearContent();
    return items.length + ' perubahan terkirim ke Recruitment Tracking (1 email).';
  } finally { lock.releaseLock(); }
}

/** Dijalankan trigger harian (± 00:00 WIB). */
function syncHarian() { Logger.log(kirimAntrian_()); }

/** Jalankan sekali dari editor: pasang jadwal sync harian ± pukul CONFIG.SYNC_JAM WIB (jadwal lama diganti). */
function pasangJadwalSync() {
  ScriptApp.getProjectTriggers().forEach(function (tr) { if (tr.getHandlerFunction() === 'syncHarian') ScriptApp.deleteTrigger(tr); });
  ScriptApp.newTrigger('syncHarian').timeBased().everyDays(1).atHour(CONFIG.SYNC_JAM).nearMinute(0).inTimezone(CONFIG.TZ).create();
  Logger.log('Jadwal sync harian terpasang: ± pukul ' + ('0' + CONFIG.SYNC_JAM).slice(-2) + ':00 WIB.');
}

/** Dashboard: jumlah perubahan di antrian. */
function infoSync(req) {
  wajibAdmin_(req);
  return { aktif: !!CONFIG.SYNC_EMAIL, antrian: CONFIG.SYNC_EMAIL ? (sheetAuto_(SH.ANTRIAN), readSheet_(SH.ANTRIAN).length) : 0, jam: CONFIG.SYNC_JAM };
}

/** Dashboard: kirim antrian sekarang. */
function syncSekarang(req) { wajibAdmin_(req); return kirimAntrian_(); }

/** Dashboard: kirim ulang semua tahap satu kandidat (masuk antrian lalu langsung dikirim bersama antrian lain). */
function syncUlangKandidat(req) {
  wajibAdmin_(req);
  var k = kandidat_(req.data);
  if (!k) throw new Error('Kandidat tidak ditemukan.');
  var n = 0;
  if (k.posisiDilamar) { antriSyncPosisi_(k.id); n++; }
  k.tahap.forEach(function (t) { if (t.status !== 'Belum') { antriSync_(k.id, t.kode, 'Kirim ulang'); n++; } });
  if (!n) return 'Belum ada tahap yang dinilai.';
  return kirimAntrian_();
}

/** Uji coba dari editor: kirim antrian sekarang (atau kirim ulang kandidat pertama yang sudah dinilai bila antrian kosong). */
function tesSync() {
  if (!CONFIG.SYNC_EMAIL) throw new Error('Isi CONFIG.SYNC_EMAIL dan SYNC_SECRET dulu.');
  if (!readSheet_(SH.ANTRIAN).length) {
    var k = kandidatAll_().filter(function (x) { return x.tahap.some(function (t) { return t.status !== 'Belum'; }); }).pop();
    if (!k) throw new Error('Belum ada tahap yang dinilai. Nilai satu kandidat dulu (nama harus sama dengan kolom Nama Kandidat di Excel).');
    k.tahap.forEach(function (t) { if (t.status !== 'Belum') antriSync_(k.id, t.kode, 'Tes'); });
  }
  Logger.log(kirimAntrian_());
}
