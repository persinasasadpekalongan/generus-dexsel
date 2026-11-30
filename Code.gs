/**
 * GENERUS DEXSEL - Backend Google Apps Script (Google Sheets + Gmail)
 * 
 * Cara pasang:
 * 1. Buat Google Sheet baru di Google Drive (akun Gmail Anda).
 * 2. Klik menu: Ekstensi (Extensions) -> Apps Script.
 * 3. Hapus kode bawaan, tempel seluruh kode ini, lalu Simpan (Ctrl+S).
 * 4. Klik Terapkan (Deploy) -> Deployment Baru (New deployment).
 * 5. Pilih jenis: Aplikasi Web (Web app).
 *    - Jalankan sebagai (Execute as): Saya (Me)
 *    - Yang memiliki akses (Who has access): Siapa saja (Anyone)
 * 6. Klik Terapkan, izinkan akses (Authorize), lalu salin URL Web App ke menu Pengaturan di aplikasi.
 */

const SHEET_SETTINGS = 'Settings';
const SHEET_WILAYAH = 'Wilayah';
const SHEET_MEMBERS = 'Members';
const SHEET_ATTENDANCE = 'Attendance';
const SHEET_JOURNAL = 'Journal';

const DEFAULT_DESA_LIST = ['Desa Selatan'];

function getSpreadsheet_() {
  return SpreadsheetApp.getActiveSpreadsheet();
}

function jsonOutput_(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}


function seedInitialMembers_(ss) {
  const sheet = ss.getSheetByName(SHEET_MEMBERS);
  if (sheet.getLastRow() > 1) return;
  const initial = [{"id": "DXS-BYM-001", "nama": "Novi Fitriyani", "gender": "Perempuan", "desa": "Desa Selatan", "wilayah": "Banyumatis", "sabuk": "Usia Mandiri", "noHp": "", "status": "Aktif", "photo": "", "createdAt": "", "updatedAt": ""}, {"id": "DXS-BYM-002", "nama": "Amar Ardiansyah Zulhelmi", "gender": "Laki-laki", "desa": "Desa Selatan", "wilayah": "Banyumatis", "sabuk": "Usia Mandiri", "noHp": "", "status": "Aktif", "photo": "", "createdAt": "", "updatedAt": ""}, {"id": "DXS-BYM-003", "nama": "Anang Irwansyah Zulhelmi", "gender": "Laki-laki", "desa": "Desa Selatan", "wilayah": "Banyumatis", "sabuk": "Usia Mandiri", "noHp": "", "status": "Aktif", "photo": "", "createdAt": "", "updatedAt": ""}, {"id": "DXS-BYM-004", "nama": "Reka Devi Fadhilah Zulhilmi", "gender": "Perempuan", "desa": "Desa Selatan", "wilayah": "Banyumatis", "sabuk": "Usia Mandiri", "noHp": "", "status": "Aktif", "photo": "", "createdAt": "", "updatedAt": ""}, {"id": "DXS-BYM-005", "nama": "Afida Yudawati Zulhilmi", "gender": "Perempuan", "desa": "Desa Selatan", "wilayah": "Banyumatis", "sabuk": "Usia Mandiri", "noHp": "", "status": "Aktif", "photo": "", "createdAt": "", "updatedAt": ""}, {"id": "DXS-BYM-006", "nama": "Afina Naila Rosyida", "gender": "Perempuan", "desa": "Desa Selatan", "wilayah": "Banyumatis", "sabuk": "Usia Mandiri", "noHp": "", "status": "Aktif", "photo": "", "createdAt": "", "updatedAt": ""}, {"id": "DXS-BYM-007", "nama": "Afiska Ikhtiara", "gender": "Perempuan", "desa": "Desa Selatan", "wilayah": "Banyumatis", "sabuk": "Usia Mandiri", "noHp": "", "status": "Aktif", "photo": "", "createdAt": "", "updatedAt": ""}, {"id": "DXS-BYM-008", "nama": "Berliana Atistalinta", "gender": "Perempuan", "desa": "Desa Selatan", "wilayah": "Banyumatis", "sabuk": "Usia Mandiri", "noHp": "", "status": "Aktif", "photo": "", "createdAt": "", "updatedAt": ""}, {"id": "DXS-BYM-009", "nama": "Jonathan Firdaus Zulhelmi", "gender": "Laki-laki", "desa": "Desa Selatan", "wilayah": "Banyumatis", "sabuk": "Usia Mandiri", "noHp": "", "status": "Aktif", "photo": "", "createdAt": "", "updatedAt": ""}, {"id": "DXS-BYM-010", "nama": "Amanda Septia Rohmah", "gender": "Perempuan", "desa": "Desa Selatan", "wilayah": "Banyumatis", "sabuk": "Usia Mandiri", "noHp": "", "status": "Aktif", "photo": "", "createdAt": "", "updatedAt": ""}, {"id": "DXS-BYM-011", "nama": "Ely Afriani", "gender": "Perempuan", "desa": "Desa Selatan", "wilayah": "Banyumatis", "sabuk": "Usia Mandiri", "noHp": "", "status": "Aktif", "photo": "", "createdAt": "", "updatedAt": ""}, {"id": "DXS-BYM-012", "nama": "Fina Ambarwati", "gender": "Perempuan", "desa": "Desa Selatan", "wilayah": "Banyumatis", "sabuk": "Usia Mandiri", "noHp": "", "status": "Aktif", "photo": "", "createdAt": "", "updatedAt": ""}, {"id": "DXS-BYM-013", "nama": "Imam Budi Raharjo", "gender": "Laki-laki", "desa": "Desa Selatan", "wilayah": "Banyumatis", "sabuk": "Usia Mandiri", "noHp": "", "status": "Aktif", "photo": "", "createdAt": "", "updatedAt": ""}, {"id": "DXS-BYM-014", "nama": "Shahsada Alena Fazila", "gender": "Perempuan", "desa": "Desa Selatan", "wilayah": "Banyumatis", "sabuk": "Usia Mandiri", "noHp": "", "status": "Aktif", "photo": "", "createdAt": "", "updatedAt": ""}, {"id": "DXS-BYM-015", "nama": "Salsa Noni Anggraini", "gender": "Perempuan", "desa": "Desa Selatan", "wilayah": "Banyumatis", "sabuk": "Usia Mandiri", "noHp": "", "status": "Aktif", "photo": "", "createdAt": "", "updatedAt": ""}, {"id": "DXS-BYM-016", "nama": "Werdaya Alambana", "gender": "Perlu konfirmasi", "desa": "Desa Selatan", "wilayah": "Banyumatis", "sabuk": "Usia Mandiri", "noHp": "", "status": "Aktif", "photo": "", "createdAt": "", "updatedAt": ""}, {"id": "DXS-BYM-017", "nama": "Belinto Sakti Ramdhani", "gender": "Laki-laki", "desa": "Desa Selatan", "wilayah": "Banyumatis", "sabuk": "Usia Mandiri", "noHp": "", "status": "Aktif", "photo": "", "createdAt": "", "updatedAt": ""}, {"id": "DXS-SJB-001", "nama": "Khoirul Misbah", "gender": "Laki-laki", "desa": "Desa Selatan", "wilayah": "Sangkanjoyo Barat", "sabuk": "Usia Mandiri", "noHp": "", "status": "Aktif", "photo": "", "createdAt": "", "updatedAt": ""}, {"id": "DXS-SJB-002", "nama": "Putra Handika Al Sarisih", "gender": "Laki-laki", "desa": "Desa Selatan", "wilayah": "Sangkanjoyo Barat", "sabuk": "Usia Mandiri", "noHp": "", "status": "Aktif", "photo": "", "createdAt": "", "updatedAt": ""}, {"id": "DXS-SJB-003", "nama": "Ahmad Rosyid", "gender": "Laki-laki", "desa": "Desa Selatan", "wilayah": "Sangkanjoyo Barat", "sabuk": "Usia Mandiri", "noHp": "", "status": "Aktif", "photo": "", "createdAt": "", "updatedAt": ""}, {"id": "DXS-SJB-004", "nama": "Chiko Raditya Akbar Juliawan", "gender": "Laki-laki", "desa": "Desa Selatan", "wilayah": "Sangkanjoyo Barat", "sabuk": "Usia Mandiri", "noHp": "", "status": "Aktif", "photo": "", "createdAt": "", "updatedAt": ""}, {"id": "DXS-SJB-005", "nama": "Sekar Ringgit Putri Kajen", "gender": "Perempuan", "desa": "Desa Selatan", "wilayah": "Sangkanjoyo Barat", "sabuk": "Usia Mandiri", "noHp": "", "status": "Aktif", "photo": "", "createdAt": "", "updatedAt": ""}, {"id": "DXS-SJB-006", "nama": "Nur Azizah", "gender": "Perempuan", "desa": "Desa Selatan", "wilayah": "Sangkanjoyo Barat", "sabuk": "Usia Mandiri", "noHp": "", "status": "Aktif", "photo": "", "createdAt": "", "updatedAt": ""}, {"id": "DXS-SJB-007", "nama": "Putri Shoba Ni'matul Jannah", "gender": "Perempuan", "desa": "Desa Selatan", "wilayah": "Sangkanjoyo Barat", "sabuk": "Usia Mandiri", "noHp": "", "status": "Aktif", "photo": "", "createdAt": "", "updatedAt": ""}, {"id": "DXS-SJB-008", "nama": "Aghnia Oriza Sativa", "gender": "Perempuan", "desa": "Desa Selatan", "wilayah": "Sangkanjoyo Barat", "sabuk": "Usia Mandiri", "noHp": "", "status": "Aktif", "photo": "", "createdAt": "", "updatedAt": ""}, {"id": "DXS-SJB-009", "nama": "Ainun Miftahul Jannah", "gender": "Perempuan", "desa": "Desa Selatan", "wilayah": "Sangkanjoyo Barat", "sabuk": "Usia Mandiri", "noHp": "", "status": "Aktif", "photo": "", "createdAt": "", "updatedAt": ""}, {"id": "DXS-SJB-010", "nama": "Ana Finurul Aliyah", "gender": "Perempuan", "desa": "Desa Selatan", "wilayah": "Sangkanjoyo Barat", "sabuk": "Usia Mandiri", "noHp": "", "status": "Aktif", "photo": "", "createdAt": "", "updatedAt": ""}, {"id": "DXS-SJB-011", "nama": "Sri Hayuningsih", "gender": "Perempuan", "desa": "Desa Selatan", "wilayah": "Sangkanjoyo Barat", "sabuk": "Usia Mandiri", "noHp": "", "status": "Aktif", "photo": "", "createdAt": "", "updatedAt": ""}, {"id": "DXS-SJB-012", "nama": "Sarah Estuning Tias", "gender": "Perempuan", "desa": "Desa Selatan", "wilayah": "Sangkanjoyo Barat", "sabuk": "Usia Mandiri", "noHp": "", "status": "Aktif", "photo": "", "createdAt": "", "updatedAt": ""}, {"id": "DXS-SJB-013", "nama": "Riski Mei Linda", "gender": "Perempuan", "desa": "Desa Selatan", "wilayah": "Sangkanjoyo Barat", "sabuk": "Usia Mandiri", "noHp": "", "status": "Aktif", "photo": "", "createdAt": "", "updatedAt": ""}, {"id": "DXS-SJB-014", "nama": "Mauly Sindi", "gender": "Perempuan", "desa": "Desa Selatan", "wilayah": "Sangkanjoyo Barat", "sabuk": "Usia Mandiri", "noHp": "", "status": "Aktif", "photo": "", "createdAt": "", "updatedAt": ""}, {"id": "DXS-SJB-015", "nama": "Dinda Marshella", "gender": "Perempuan", "desa": "Desa Selatan", "wilayah": "Sangkanjoyo Barat", "sabuk": "Usia Mandiri", "noHp": "", "status": "Aktif", "photo": "", "createdAt": "", "updatedAt": ""}, {"id": "DXS-SJB-016", "nama": "Agrie Alinta Putri", "gender": "Perempuan", "desa": "Desa Selatan", "wilayah": "Sangkanjoyo Barat", "sabuk": "Usia Mandiri", "noHp": "", "status": "Aktif", "photo": "", "createdAt": "", "updatedAt": ""}, {"id": "DXS-SJB-017", "nama": "Sintani Afiyata Novita", "gender": "Perempuan", "desa": "Desa Selatan", "wilayah": "Sangkanjoyo Barat", "sabuk": "Usia Mandiri", "noHp": "", "status": "Aktif", "photo": "", "createdAt": "", "updatedAt": ""}, {"id": "DXS-SJB-018", "nama": "Akbar Nasrulloh", "gender": "Laki-laki", "desa": "Desa Selatan", "wilayah": "Sangkanjoyo Barat", "sabuk": "Usia Mandiri", "noHp": "", "status": "Aktif", "photo": "", "createdAt": "", "updatedAt": ""}, {"id": "DXS-SJB-019", "nama": "Nur Hikmah", "gender": "Perempuan", "desa": "Desa Selatan", "wilayah": "Sangkanjoyo Barat", "sabuk": "Usia Mandiri", "noHp": "", "status": "Aktif", "photo": "", "createdAt": "", "updatedAt": ""}, {"id": "DXS-SJB-020", "nama": "Abdul Goni", "gender": "Laki-laki", "desa": "Desa Selatan", "wilayah": "Sangkanjoyo Barat", "sabuk": "Usia Mandiri", "noHp": "", "status": "Aktif", "photo": "", "createdAt": "", "updatedAt": ""}, {"id": "DXS-SJB-021", "nama": "Saiful Mukmin", "gender": "Laki-laki", "desa": "Desa Selatan", "wilayah": "Sangkanjoyo Barat", "sabuk": "Usia Mandiri", "noHp": "", "status": "Aktif", "photo": "", "createdAt": "", "updatedAt": ""}, {"id": "DXS-SJB-022", "nama": "Rodini", "gender": "Perlu konfirmasi", "desa": "Desa Selatan", "wilayah": "Sangkanjoyo Barat", "sabuk": "Usia Mandiri", "noHp": "", "status": "Aktif", "photo": "", "createdAt": "", "updatedAt": ""}, {"id": "DXS-SJB-023", "nama": "Rofiq Ubaidillah", "gender": "Laki-laki", "desa": "Desa Selatan", "wilayah": "Sangkanjoyo Barat", "sabuk": "Usia Mandiri", "noHp": "", "status": "Aktif", "photo": "", "createdAt": "", "updatedAt": ""}, {"id": "DXS-SJB-024", "nama": "Muhammad Zaky Arifudin", "gender": "Laki-laki", "desa": "Desa Selatan", "wilayah": "Sangkanjoyo Barat", "sabuk": "Usia Mandiri", "noHp": "", "status": "Aktif", "photo": "", "createdAt": "", "updatedAt": ""}, {"id": "DXS-SJB-025", "nama": "Fatimah Al Zahra Warid", "gender": "Perempuan", "desa": "Desa Selatan", "wilayah": "Sangkanjoyo Barat", "sabuk": "Usia Mandiri", "noHp": "", "status": "Aktif", "photo": "", "createdAt": "", "updatedAt": ""}, {"id": "DXS-SJB-026", "nama": "Khikmatul Oktafiya (MT)", "gender": "Perempuan", "desa": "Desa Selatan", "wilayah": "Sangkanjoyo Barat", "sabuk": "Usia Mandiri", "noHp": "", "status": "Aktif", "photo": "", "createdAt": "", "updatedAt": ""}, {"id": "DXS-SJT-001", "nama": "Muhsinin", "gender": "Laki-laki", "desa": "Desa Selatan", "wilayah": "Sangkanjoyo Timur", "sabuk": "Usia Mandiri", "noHp": "", "status": "Aktif", "photo": "", "createdAt": "", "updatedAt": ""}, {"id": "DXS-SJT-002", "nama": "Yusron Royani", "gender": "Laki-laki", "desa": "Desa Selatan", "wilayah": "Sangkanjoyo Timur", "sabuk": "Usia Mandiri", "noHp": "", "status": "Aktif", "photo": "", "createdAt": "", "updatedAt": ""}, {"id": "DXS-SJT-003", "nama": "Rama Aldiansyah Lubis", "gender": "Laki-laki", "desa": "Desa Selatan", "wilayah": "Sangkanjoyo Timur", "sabuk": "Usia Mandiri", "noHp": "", "status": "Aktif", "photo": "", "createdAt": "", "updatedAt": ""}, {"id": "DXS-SJT-004", "nama": "Jibran Alhuda", "gender": "Laki-laki", "desa": "Desa Selatan", "wilayah": "Sangkanjoyo Timur", "sabuk": "Usia Mandiri", "noHp": "", "status": "Aktif", "photo": "", "createdAt": "", "updatedAt": ""}, {"id": "DXS-SJT-005", "nama": "Fadli Arya Saputra", "gender": "Laki-laki", "desa": "Desa Selatan", "wilayah": "Sangkanjoyo Timur", "sabuk": "Usia Mandiri", "noHp": "", "status": "Aktif", "photo": "", "createdAt": "", "updatedAt": ""}, {"id": "DXS-SJT-006", "nama": "Khamida Sova Kumala", "gender": "Perempuan", "desa": "Desa Selatan", "wilayah": "Sangkanjoyo Timur", "sabuk": "Usia Mandiri", "noHp": "", "status": "Aktif", "photo": "", "createdAt": "", "updatedAt": ""}, {"id": "DXS-SJT-007", "nama": "Nadia Kurin Maharani", "gender": "Perempuan", "desa": "Desa Selatan", "wilayah": "Sangkanjoyo Timur", "sabuk": "Usia Mandiri", "noHp": "", "status": "Aktif", "photo": "", "createdAt": "", "updatedAt": ""}, {"id": "DXS-SJT-008", "nama": "Tusripah", "gender": "Perempuan", "desa": "Desa Selatan", "wilayah": "Sangkanjoyo Timur", "sabuk": "Usia Mandiri", "noHp": "", "status": "Aktif", "photo": "", "createdAt": "", "updatedAt": ""}, {"id": "DXS-SJT-009", "nama": "Anjas Atikah", "gender": "Perlu konfirmasi", "desa": "Desa Selatan", "wilayah": "Sangkanjoyo Timur", "sabuk": "Usia Mandiri", "noHp": "", "status": "Aktif", "photo": "", "createdAt": "", "updatedAt": ""}, {"id": "DXS-SJT-010", "nama": "Silvia Hikmah", "gender": "Perempuan", "desa": "Desa Selatan", "wilayah": "Sangkanjoyo Timur", "sabuk": "Usia Mandiri", "noHp": "", "status": "Aktif", "photo": "", "createdAt": "", "updatedAt": ""}, {"id": "DXS-SJT-011", "nama": "Aulia Gressita", "gender": "Perempuan", "desa": "Desa Selatan", "wilayah": "Sangkanjoyo Timur", "sabuk": "Usia Mandiri", "noHp": "", "status": "Aktif", "photo": "", "createdAt": "", "updatedAt": ""}, {"id": "DXS-SJT-012", "nama": "Fahrul Afandi", "gender": "Laki-laki", "desa": "Desa Selatan", "wilayah": "Sangkanjoyo Timur", "sabuk": "Usia Mandiri", "noHp": "", "status": "Aktif", "photo": "", "createdAt": "", "updatedAt": ""}, {"id": "DXS-SJT-013", "nama": "Nur Fatiha Isnaini", "gender": "Perempuan", "desa": "Desa Selatan", "wilayah": "Sangkanjoyo Timur", "sabuk": "Usia Mandiri", "noHp": "", "status": "Aktif", "photo": "", "createdAt": "", "updatedAt": ""}, {"id": "DXS-SJT-014", "nama": "Wanda Ayunda", "gender": "Perempuan", "desa": "Desa Selatan", "wilayah": "Sangkanjoyo Timur", "sabuk": "Usia Mandiri", "noHp": "", "status": "Aktif", "photo": "", "createdAt": "", "updatedAt": ""}, {"id": "DXS-SJT-015", "nama": "Mila Lil Alfiyah", "gender": "Perempuan", "desa": "Desa Selatan", "wilayah": "Sangkanjoyo Timur", "sabuk": "Usia Mandiri", "noHp": "", "status": "Aktif", "photo": "", "createdAt": "", "updatedAt": ""}, {"id": "DXS-SJT-016", "nama": "Kayisa Akfi Maulina", "gender": "Perempuan", "desa": "Desa Selatan", "wilayah": "Sangkanjoyo Timur", "sabuk": "Usia Mandiri", "noHp": "", "status": "Aktif", "photo": "", "createdAt": "", "updatedAt": ""}, {"id": "DXS-PDB-001", "nama": "Amar Fadhilah", "gender": "Laki-laki", "desa": "Desa Selatan", "wilayah": "Podosari Barat", "sabuk": "Usia Mandiri", "noHp": "", "status": "Aktif", "photo": "", "createdAt": "", "updatedAt": ""}, {"id": "DXS-PDB-002", "nama": "M. Aldin Faturahman", "gender": "Laki-laki", "desa": "Desa Selatan", "wilayah": "Podosari Barat", "sabuk": "Usia Mandiri", "noHp": "", "status": "Aktif", "photo": "", "createdAt": "", "updatedAt": ""}, {"id": "DXS-PDB-003", "nama": "M. Arlan Falik Faza", "gender": "Laki-laki", "desa": "Desa Selatan", "wilayah": "Podosari Barat", "sabuk": "Usia Mandiri", "noHp": "", "status": "Aktif", "photo": "", "createdAt": "", "updatedAt": ""}, {"id": "DXS-PDB-004", "nama": "Daniel", "gender": "Laki-laki", "desa": "Desa Selatan", "wilayah": "Podosari Barat", "sabuk": "Usia Mandiri", "noHp": "", "status": "Aktif", "photo": "", "createdAt": "", "updatedAt": ""}, {"id": "DXS-PDB-005", "nama": "Furqon", "gender": "Laki-laki", "desa": "Desa Selatan", "wilayah": "Podosari Barat", "sabuk": "Usia Mandiri", "noHp": "", "status": "Aktif", "photo": "", "createdAt": "", "updatedAt": ""}, {"id": "DXS-PDB-006", "nama": "M. Iqbal", "gender": "Laki-laki", "desa": "Desa Selatan", "wilayah": "Podosari Barat", "sabuk": "Usia Mandiri", "noHp": "", "status": "Aktif", "photo": "", "createdAt": "", "updatedAt": ""}, {"id": "DXS-PDB-007", "nama": "Vidya Isnaeni", "gender": "Perempuan", "desa": "Desa Selatan", "wilayah": "Podosari Barat", "sabuk": "Usia Mandiri", "noHp": "", "status": "Aktif", "photo": "", "createdAt": "", "updatedAt": ""}, {"id": "DXS-PDB-008", "nama": "Naza", "gender": "Perlu konfirmasi", "desa": "Desa Selatan", "wilayah": "Podosari Barat", "sabuk": "Usia Mandiri", "noHp": "", "status": "Aktif", "photo": "", "createdAt": "", "updatedAt": ""}, {"id": "DXS-PDT-001", "nama": "Firsta", "gender": "Perempuan", "desa": "Desa Selatan", "wilayah": "Podosari Timur", "sabuk": "Usia Mandiri", "noHp": "", "status": "Aktif", "photo": "", "createdAt": "", "updatedAt": ""}, {"id": "DXS-PDT-002", "nama": "Tsania", "gender": "Perempuan", "desa": "Desa Selatan", "wilayah": "Podosari Timur", "sabuk": "Usia Mandiri", "noHp": "", "status": "Aktif", "photo": "", "createdAt": "", "updatedAt": ""}, {"id": "DXS-PDT-003", "nama": "Rida", "gender": "Perlu konfirmasi", "desa": "Desa Selatan", "wilayah": "Podosari Timur", "sabuk": "Usia Mandiri", "noHp": "", "status": "Aktif", "photo": "", "createdAt": "", "updatedAt": ""}, {"id": "DXS-PDT-004", "nama": "Sita", "gender": "Perempuan", "desa": "Desa Selatan", "wilayah": "Podosari Timur", "sabuk": "Usia Mandiri", "noHp": "", "status": "Aktif", "photo": "", "createdAt": "", "updatedAt": ""}, {"id": "DXS-PDT-005", "nama": "Siva", "gender": "Perlu konfirmasi", "desa": "Desa Selatan", "wilayah": "Podosari Timur", "sabuk": "Usia Mandiri", "noHp": "", "status": "Aktif", "photo": "", "createdAt": "", "updatedAt": ""}, {"id": "DXS-PDT-006", "nama": "Dina", "gender": "Perempuan", "desa": "Desa Selatan", "wilayah": "Podosari Timur", "sabuk": "Usia Mandiri", "noHp": "", "status": "Aktif", "photo": "", "createdAt": "", "updatedAt": ""}, {"id": "DXS-PDT-007", "nama": "Hanif", "gender": "Laki-laki", "desa": "Desa Selatan", "wilayah": "Podosari Timur", "sabuk": "Usia Mandiri", "noHp": "", "status": "Aktif", "photo": "", "createdAt": "", "updatedAt": ""}, {"id": "DXS-PDT-008", "nama": "Ikhsan", "gender": "Laki-laki", "desa": "Desa Selatan", "wilayah": "Podosari Timur", "sabuk": "Usia Mandiri", "noHp": "", "status": "Aktif", "photo": "", "createdAt": "", "updatedAt": ""}, {"id": "DXS-PDT-009", "nama": "Agiv", "gender": "Perlu konfirmasi", "desa": "Desa Selatan", "wilayah": "Podosari Timur", "sabuk": "Usia Mandiri", "noHp": "", "status": "Aktif", "photo": "", "createdAt": "", "updatedAt": ""}, {"id": "DXS-PDT-010", "nama": "Agus", "gender": "Laki-laki", "desa": "Desa Selatan", "wilayah": "Podosari Timur", "sabuk": "Usia Mandiri", "noHp": "", "status": "Aktif", "photo": "", "createdAt": "", "updatedAt": ""}, {"id": "DXS-SBW-001", "nama": "Feby", "gender": "Perlu konfirmasi", "desa": "Desa Selatan", "wilayah": "Sabarwangi", "sabuk": "Usia Mandiri", "noHp": "", "status": "Aktif", "photo": "", "createdAt": "", "updatedAt": ""}, {"id": "DXS-SBW-002", "nama": "Azel", "gender": "Perlu konfirmasi", "desa": "Desa Selatan", "wilayah": "Sabarwangi", "sabuk": "Usia Mandiri", "noHp": "", "status": "Aktif", "photo": "", "createdAt": "", "updatedAt": ""}, {"id": "DXS-SBW-003", "nama": "Fani", "gender": "Perempuan", "desa": "Desa Selatan", "wilayah": "Sabarwangi", "sabuk": "Usia Mandiri", "noHp": "", "status": "Aktif", "photo": "", "createdAt": "", "updatedAt": ""}, {"id": "DXS-SBW-004", "nama": "Sita", "gender": "Perempuan", "desa": "Desa Selatan", "wilayah": "Sabarwangi", "sabuk": "Usia Mandiri", "noHp": "", "status": "Aktif", "photo": "", "createdAt": "", "updatedAt": ""}, {"id": "DXS-KDS-001", "nama": "Dia Meita Fajarita", "gender": "Perempuan", "desa": "Desa Selatan", "wilayah": "Kandangserang", "sabuk": "Usia Mandiri", "noHp": "", "status": "Aktif", "photo": "", "createdAt": "", "updatedAt": ""}, {"id": "DXS-KDS-002", "nama": "Masayu Dinar", "gender": "Perempuan", "desa": "Desa Selatan", "wilayah": "Kandangserang", "sabuk": "Usia Mandiri", "noHp": "", "status": "Aktif", "photo": "", "createdAt": "", "updatedAt": ""}, {"id": "DXS-KDS-003", "nama": "Dinda Azzahra", "gender": "Perempuan", "desa": "Desa Selatan", "wilayah": "Kandangserang", "sabuk": "Usia Mandiri", "noHp": "", "status": "Aktif", "photo": "", "createdAt": "", "updatedAt": ""}, {"id": "DXS-KDS-004", "nama": "Dinda", "gender": "Perempuan", "desa": "Desa Selatan", "wilayah": "Kandangserang", "sabuk": "Usia Mandiri", "noHp": "", "status": "Aktif", "photo": "", "createdAt": "", "updatedAt": ""}, {"id": "DXS-KDS-005", "nama": "Safira Ayuna", "gender": "Perempuan", "desa": "Desa Selatan", "wilayah": "Kandangserang", "sabuk": "Usia Mandiri", "noHp": "", "status": "Aktif", "photo": "", "createdAt": "", "updatedAt": ""}, {"id": "DXS-KDS-006", "nama": "Fajar Risky MT", "gender": "Laki-laki", "desa": "Desa Selatan", "wilayah": "Kandangserang", "sabuk": "Usia Mandiri", "noHp": "", "status": "Aktif", "photo": "", "createdAt": "", "updatedAt": ""}, {"id": "DXS-KDS-007", "nama": "Dio Aenul Achyar", "gender": "Laki-laki", "desa": "Desa Selatan", "wilayah": "Kandangserang", "sabuk": "Usia Mandiri", "noHp": "", "status": "Aktif", "photo": "", "createdAt": "", "updatedAt": ""}];
  const now = new Date().toISOString();
  const rows = initial.map(function(m) { return [m.id,m.nama,m.gender,m.desa,m.wilayah,m.sabuk,m.noHp,m.status,m.photo,m.createdAt || now,m.updatedAt || now]; });
  if (rows.length) sheet.getRange(2,1,rows.length,11).setValues(rows);
}

function ensureSetup_() {
  const ss = getSpreadsheet_();

  let settingsSheet = ss.getSheetByName(SHEET_SETTINGS);
  if (!settingsSheet) {
    settingsSheet = ss.insertSheet(SHEET_SETTINGS);
    settingsSheet.appendRow(['Key', 'Value']);
    settingsSheet.appendRow(['pin', '62687146']);
    settingsSheet.appendRow(['reportEmail', Session.getEffectiveUser().getEmail() || '']);
    settingsSheet.appendRow(['orgTitle', 'ABSENSI PENGAJIAN MUDA MUDI DESA SELATAN PEKALONGAN']);
    settingsSheet.appendRow(['updatedAt', new Date().toISOString()]);
  }

  let wilayahSheet = ss.getSheetByName(SHEET_WILAYAH);
  if (!wilayahSheet) {
    wilayahSheet = ss.insertSheet(SHEET_WILAYAH);
    wilayahSheet.appendRow(['Id', 'Desa', 'NamaWilayah']);
    const defaults = [
      ['WIL-KDS', 'Desa Selatan', 'Kandangserang'],
      ['WIL-BYM', 'Desa Selatan', 'Banyumatis'],
      ['WIL-SBW', 'Desa Selatan', 'Sabarwangi'],
      ['WIL-SJT', 'Desa Selatan', 'Sangkanjoyo Timur'],
      ['WIL-SJB', 'Desa Selatan', 'Sangkanjoyo Barat'],
      ['WIL-PDB', 'Desa Selatan', 'Podosari Barat'],
      ['WIL-PDT', 'Desa Selatan', 'Podosari Timur'],
      ['WIL-KTR', 'Desa Selatan', 'Kutorojo']
    ];
    defaults.forEach(function (row) { wilayahSheet.appendRow(row); });
  }

  let membersSheet = ss.getSheetByName(SHEET_MEMBERS);
  if (!membersSheet) {
    membersSheet = ss.insertSheet(SHEET_MEMBERS);
    membersSheet.appendRow(['Id', 'Nama', 'Gender', 'Desa', 'Wilayah', 'Jenjang', 'NoHp', 'Status', 'Photo', 'CreatedAt', 'UpdatedAt']);
  }

  let attSheet = ss.getSheetByName(SHEET_ATTENDANCE);
  if (!attSheet) {
    attSheet = ss.insertSheet(SHEET_ATTENDANCE);
    attSheet.appendRow(['RecordKey', 'Tanggal', 'MemberId', 'Nama', 'Desa', 'Wilayah', 'Status', 'Keterangan', 'Waktu', 'UpdatedAt']);
  }

  let journalSheet = ss.getSheetByName(SHEET_JOURNAL);
  if (!journalSheet) {
    journalSheet = ss.insertSheet(SHEET_JOURNAL);
    journalSheet.appendRow(['Id', 'Tanggal', 'Advisor', 'Surah', 'Ayah', 'Hadith', 'Page', 'Note', 'UpdatedAt']);
  }

  seedInitialMembers_(ss);
  return ss;
}

function getSettingsMap_(ss) {
  const sheet = ss.getSheetByName(SHEET_SETTINGS);
  const values = sheet.getDataRange().getValues();
  const map = {};
  for (let i = 1; i < values.length; i++) {
    const k = String(values[i][0] || '').trim();
    if (k) map[k] = String(values[i][1] || '');
  }
  return map;
}

function setSetting_(ss, key, value) {
  const sheet = ss.getSheetByName(SHEET_SETTINGS);
  const values = sheet.getDataRange().getValues();
  for (let i = 1; i < values.length; i++) {
    if (String(values[i][0]).trim() === key) {
      sheet.getRange(i + 1, 2).setValue(String(value));
      return;
    }
  }
  sheet.appendRow([key, String(value)]);
}

function verifyPin_(ss, pin) {
  const settings = getSettingsMap_(ss);
  const storedPin = String(settings.pin || '62687146').trim();
  return String(pin || '').trim() === storedPin;
}

function readTableObjects_(sheet, headers) {
  const values = sheet.getDataRange().getValues();
  const rows = [];
  for (let i = 1; i < values.length; i++) {
    const row = values[i];
    if (!row[0] && !row[1]) continue;
    const obj = {};
    for (let c = 0; c < headers.length; c++) {
      let val = row[c];
      if (val instanceof Date) {
        // Format Date cells nicely as YYYY-MM-DD if Google Sheets auto-parsed dates
        const yyyy = val.getFullYear();
        const mm = String(val.getMonth() + 1).padStart(2, '0');
        const dd = String(val.getDate()).padStart(2, '0');
        val = yyyy + '-' + mm + '-' + dd;
      }
      obj[headers[c]] = val !== undefined && val !== null ? String(val) : '';
    }
    rows.push(obj);
  }
  return rows;
}

function syncAllData_(ss) {
  const settings = getSettingsMap_(ss);
  const wilayah = readTableObjects_(ss.getSheetByName(SHEET_WILAYAH), ['id', 'desa', 'nama']);
  const members = readTableObjects_(ss.getSheetByName(SHEET_MEMBERS), [
    'id', 'nama', 'gender', 'desa', 'wilayah', 'sabuk', 'noHp', 'status', 'photo', 'createdAt', 'updatedAt'
  ]);
  const attendance = readTableObjects_(ss.getSheetByName(SHEET_ATTENDANCE), [
    'recordKey', 'tanggal', 'memberId', 'nama', 'desa', 'wilayah', 'status', 'keterangan', 'waktu', 'updatedAt'
  ]);
  const journal = readTableObjects_(ss.getSheetByName(SHEET_JOURNAL), [
    'id', 'tanggal', 'advisor', 'surah', 'ayah', 'hadith', 'page', 'note', 'updatedAt'
  ]);

  return {
    ok: true,
    serverTime: new Date().toISOString(),
    settings: {
      reportEmail: settings.reportEmail || '',
      orgTitle: settings.orgTitle || 'GENERUS DEXSEL'
    },
    wilayah: wilayah,
    members: members,
    attendance: attendance,
    journal: journal
  };
}

function doGet(e) {
  try {
    const ss = ensureSetup_();
    const params = (e && e.parameter) ? e.parameter : {};
    const action = params.action || 'ping';

    if (action === 'ping') {
      return jsonOutput_({
        ok: true,
        message: 'Server PERSINAS ASAD Pekalongan aktif',
        serverTime: new Date().toISOString()
      });
    }

    if (action === 'verifyPin') {
      const valid = verifyPin_(ss, params.pin);
      return jsonOutput_({ ok: valid, message: valid ? 'PIN valid' : 'PIN salah' });
    }

    if (action === 'syncAll') {
      if (!verifyPin_(ss, params.pin)) {
        return jsonOutput_({ ok: false, error: 'PIN salah' });
      }
      return jsonOutput_(syncAllData_(ss));
    }

    return jsonOutput_({ ok: false, error: 'Action tidak dikenal: ' + action });
  } catch (err) {
    return jsonOutput_({ ok: false, error: err.message });
  }
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(15000);
    const ss = ensureSetup_();
    const raw = (e && e.postData && e.postData.contents) ? e.postData.contents : '{}';
    const body = JSON.parse(raw);
    const action = body.action || '';
    const pin = body.pin || '';

    if (action === 'verifyPin') {
      const valid = verifyPin_(ss, pin);
      return jsonOutput_({ ok: valid, message: valid ? 'PIN valid' : 'PIN salah' });
    }

    if (!verifyPin_(ss, pin)) {
      return jsonOutput_({ ok: false, error: 'PIN salah atau akses ditolak' });
    }

    if (action === 'syncAll') {
      return jsonOutput_(syncAllData_(ss));
    }

    if (action === 'saveMember') {
      return jsonOutput_(saveMember_(ss, body.member));
    }

    if (action === 'deleteMember') {
      return jsonOutput_(deleteById_(ss.getSheetByName(SHEET_MEMBERS), body.id));
    }

    if (action === 'saveWilayah') {
      return jsonOutput_(saveWilayah_(ss, body.wilayah));
    }

    if (action === 'deleteWilayah') {
      return jsonOutput_(deleteById_(ss.getSheetByName(SHEET_WILAYAH), body.id));
    }

    if (action === 'recordAttendance') {
      return jsonOutput_(recordAttendanceBatch_(ss, body.records || [], !!body.forceUpdate));
    }

    if (action === 'saveJournal') {
      return jsonOutput_(saveJournal_(ss, body.journal));
    }

    if (action === 'deleteJournal') {
      return jsonOutput_(deleteById_(ss.getSheetByName(SHEET_JOURNAL), body.id));
    }

    if (action === 'updateSettings') {
      if (body.newPin && /^\d{8}$/.test(String(body.newPin))) {
        setSetting_(ss, 'pin', String(body.newPin));
      }
      if (body.reportEmail !== undefined) {
        setSetting_(ss, 'reportEmail', String(body.reportEmail || '').trim());
      }
      if (body.orgTitle !== undefined) {
        setSetting_(ss, 'orgTitle', String(body.orgTitle || 'GENERUS DEXSEL').trim());
      }
      setSetting_(ss, 'updatedAt', new Date().toISOString());
      return jsonOutput_({ ok: true, message: 'Pengaturan disimpan' });
    }

    if (action === 'sendReportEmail') {
      return jsonOutput_(sendReportEmail_(ss, body));
    }

    if (action === 'importAll') {
      return jsonOutput_(importAll_(ss, body.data || {}));
    }

    return jsonOutput_({ ok: false, error: 'Action POST tidak dikenal: ' + action });
  } catch (err) {
    return jsonOutput_({ ok: false, error: err.message });
  } finally {
    try { lock.releaseLock(); } catch (_) {}
  }
}

function saveMember_(ss, m) {
  if (!m || !m.id || !m.nama) {
    return { ok: false, error: 'Data anggota tidak lengkap' };
  }
  const sheet = ss.getSheetByName(SHEET_MEMBERS);
  const values = sheet.getDataRange().getValues();
  const now = new Date().toISOString();
  const safePhoto = String(m.photo || '').slice(0, 48000);
  const rowData = [
    String(m.id),
    String(m.nama),
    String(m.gender || 'Perlu konfirmasi'),
    String(m.desa || ''),
    String(m.wilayah || ''),
    String(m.sabuk || ''),
    String(m.noHp || ''),
    String(m.status || 'Aktif'),
    safePhoto,
    String(m.createdAt || now),
    now
  ];

  for (let i = 1; i < values.length; i++) {
    if (String(values[i][0]) === String(m.id)) {
      sheet.getRange(i + 1, 1, 1, rowData.length).setValues([rowData]);
      return { ok: true, updated: true, id: m.id };
    }
  }
  sheet.appendRow(rowData);
  return { ok: true, created: true, id: m.id };
}

function saveWilayah_(ss, w) {
  if (!w || !w.id || !w.desa || !w.nama) {
    return { ok: false, error: 'Data wilayah tidak lengkap' };
  }
  const sheet = ss.getSheetByName(SHEET_WILAYAH);
  const values = sheet.getDataRange().getValues();
  const rowData = [String(w.id), String(w.desa), String(w.nama)];
  for (let i = 1; i < values.length; i++) {
    if (String(values[i][0]) === String(w.id)) {
      sheet.getRange(i + 1, 1, 1, 3).setValues([rowData]);
      return { ok: true, updated: true };
    }
  }
  sheet.appendRow(rowData);
  return { ok: true, created: true };
}

function deleteById_(sheet, id) {
  const values = sheet.getDataRange().getValues();
  for (let i = values.length - 1; i >= 1; i--) {
    if (String(values[i][0]) === String(id)) {
      sheet.deleteRow(i + 1);
      return { ok: true, deleted: true };
    }
  }
  return { ok: true, deleted: false };
}

function recordAttendanceBatch_(ss, records, forceUpdate) {
  const sheet = ss.getSheetByName(SHEET_ATTENDANCE);
  const values = sheet.getDataRange().getValues();
  const existingRowMap = {};
  for (let i = 1; i < values.length; i++) {
    const key = String(values[i][0] || '').trim();
    if (key) existingRowMap[key] = i + 1;
  }

  const results = [];
  const now = new Date().toISOString();

  records.forEach(function (rec) {
    if (!rec || !rec.tanggal || !rec.memberId) return;
    const key = String(rec.recordKey || (rec.tanggal + '_' + rec.memberId));
    const existingRow = existingRowMap[key];

    if (existingRow && !forceUpdate) {
      results.push({
        recordKey: key,
        status: 'duplicate',
        existingStatus: String(values[existingRow - 1][6] || ''),
        existingTime: String(values[existingRow - 1][8] || '')
      });
      return;
    }

    const rowData = [
      key,
      "'" + String(rec.tanggal), // Prefix apostrophe so Sheets keeps YYYY-MM-DD as string
      String(rec.memberId),
      String(rec.nama || ''),
      String(rec.desa || ''),
      String(rec.wilayah || ''),
      String(rec.status || 'Hadir'),
      String(rec.keterangan || ''),
      String(rec.waktu || ''),
      now
    ];

    if (existingRow && forceUpdate) {
      sheet.getRange(existingRow, 1, 1, rowData.length).setValues([rowData]);
      results.push({ recordKey: key, status: 'updated' });
    } else {
      sheet.appendRow(rowData);
      existingRowMap[key] = sheet.getLastRow();
      results.push({ recordKey: key, status: 'created' });
    }
  });

  return { ok: true, results: results };
}

function saveJournal_(ss, j) {
  if (!j || !j.id || !j.tanggal) return { ok: false, error: 'Data jurnal tidak lengkap' };
  const sheet = ss.getSheetByName(SHEET_JOURNAL);
  const values = sheet.getDataRange().getValues();
  const rowData = [
    String(j.id), String(j.tanggal), String(j.advisor || ''), String(j.surah || ''),
    String(j.ayah || ''), String(j.hadith || ''), String(j.page || ''),
    String(j.note || ''), String(j.updatedAt || new Date().toISOString())
  ];
  for (let i = 1; i < values.length; i++) {
    if (String(values[i][0]) === String(j.id)) {
      sheet.getRange(i + 1, 1, 1, rowData.length).setValues([rowData]);
      return { ok: true, updated: true };
    }
  }
  sheet.appendRow(rowData);
  return { ok: true, created: true };
}

function sendReportEmail_(ss, body) {
  const settings = getSettingsMap_(ss);
  const to = String(body.to || settings.reportEmail || Session.getEffectiveUser().getEmail() || '').trim();
  if (!to) {
    return { ok: false, error: 'Alamat email tujuan belum diisi di Pengaturan' };
  }

  const subject = String(body.subject || 'Laporan Absensi PERSINAS ASAD Pekalongan');
  const textBody = String(body.textBody || '');
  const htmlBody = String(body.htmlBody || ('<pre>' + textBody + '</pre>'));

  MailApp.sendEmail({
    to: to,
    subject: subject,
    body: textBody,
    htmlBody: htmlBody
  });

  return { ok: true, sentTo: to };
}

function importAll_(ss, data) {
  if (Array.isArray(data.wilayah)) {
    const wSheet = ss.getSheetByName(SHEET_WILAYAH);
    wSheet.clearContents();
    wSheet.appendRow(['Id', 'Desa', 'NamaWilayah']);
    data.wilayah.forEach(function (w) {
      wSheet.appendRow([String(w.id), String(w.desa), String(w.nama)]);
    });
  }
  if (Array.isArray(data.members)) {
    const mSheet = ss.getSheetByName(SHEET_MEMBERS);
    mSheet.clearContents();
    mSheet.appendRow(['Id', 'Nama', 'Gender', 'Desa', 'Wilayah', 'Jenjang', 'NoHp', 'Status', 'Photo', 'CreatedAt', 'UpdatedAt']);
    data.members.forEach(function (m) {
      mSheet.appendRow([
        String(m.id), String(m.nama), String(m.gender || 'Perlu konfirmasi'), String(m.desa || ''), String(m.wilayah || ''),
        String(m.sabuk || ''), String(m.noHp || ''), String(m.status || 'Aktif'),
        String(m.photo || '').slice(0, 48000), String(m.createdAt || ''), String(m.updatedAt || '')
      ]);
    });
  }
  if (Array.isArray(data.journal)) {
    const jSheet = ss.getSheetByName(SHEET_JOURNAL);
    jSheet.clearContents();
    jSheet.appendRow(['Id', 'Tanggal', 'Advisor', 'Surah', 'Ayah', 'Hadith', 'Page', 'Note', 'UpdatedAt']);
    data.journal.forEach(function (j) {
      jSheet.appendRow([String(j.id), String(j.tanggal), String(j.advisor || ''), String(j.surah || ''),
        String(j.ayah || ''), String(j.hadith || ''), String(j.page || ''), String(j.note || ''), String(j.updatedAt || '')]);
    });
  }
  if (Array.isArray(data.attendance)) {
    const aSheet = ss.getSheetByName(SHEET_ATTENDANCE);
    aSheet.clearContents();
    aSheet.appendRow(['RecordKey', 'Tanggal', 'MemberId', 'Nama', 'Desa', 'Wilayah', 'Status', 'Keterangan', 'Waktu', 'UpdatedAt']);
    data.attendance.forEach(function (a) {
      aSheet.appendRow([
        String(a.recordKey), "'" + String(a.tanggal), String(a.memberId), String(a.nama || ''),
        String(a.desa || ''), String(a.wilayah || ''), String(a.status || 'Hadir'),
        String(a.keterangan || ''), String(a.waktu || ''), String(a.updatedAt || '')
      ]);
    });
  }
  return { ok: true, message: 'Data berhasil dipulihkan ke Google Sheets' };
}

/**
 * Opsional: Pasang pemicu (Trigger) harian jam 22:00 di Apps Script
 * agar otomatis mengirim rekap harian ke email setiap malam.
 */
function sendDailyAutoRecap() {
  const ss = ensureSetup_();
  const settings = getSettingsMap_(ss);
  const to = String(settings.reportEmail || '').trim();
  if (!to) return;

  const tz = Session.getScriptTimeZone() || 'Asia/Jakarta';
  const today = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd');
  const members = readTableObjects_(ss.getSheetByName(SHEET_MEMBERS), [
    'id', 'nama', 'gender', 'desa', 'wilayah', 'sabuk', 'noHp', 'status', 'photo', 'createdAt', 'updatedAt'
  ]).filter(function (m) { return m.status !== 'Non-Aktif'; });

  const attendance = readTableObjects_(ss.getSheetByName(SHEET_ATTENDANCE), [
    'recordKey', 'tanggal', 'memberId', 'nama', 'desa', 'wilayah', 'status', 'keterangan', 'waktu', 'updatedAt'
  ]).filter(function (a) { return a.tanggal === today; });

  const map = {};
  attendance.forEach(function (a) { map[a.memberId] = a; });

  let hadir = 0, izin = 0, sakit = 0, alpa = 0;
  members.forEach(function (m) {
    const rec = map[m.id];
    if (!rec) alpa++;
    else if (rec.status === 'Hadir') hadir++;
    else if (rec.status === 'Izin') izin++;
    else if (rec.status === 'Sakit') sakit++;
    else alpa++;
  });

  const total = members.length;
  const pct = total > 0 ? Math.round((hadir / total) * 100) : 0;
  const text = 'Rekap Harian PERSINAS ASAD Pekalongan (' + today + ')\n'
    + 'Total Peserta Aktif: ' + total + '\n'
    + 'Hadir: ' + hadir + ' (' + pct + '%)\n'
    + 'Izin: ' + izin + '\n'
    + 'Sakit: ' + sakit + '\n'
    + 'Alpa: ' + alpa;

  MailApp.sendEmail({
    to: to,
    subject: '[Rekap Harian] Absensi PERSINAS ASAD Pekalongan - ' + today,
    body: text
  });
}
