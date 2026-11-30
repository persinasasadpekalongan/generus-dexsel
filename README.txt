# ABSENSI PENGAJIAN MUDA MUDI DESA SELATAN PEKALONGAN

Paket awal PWA Generus Dexsel.

## Isi paket
- `index.html` — aplikasi web/PWA.
- `Code.gs` — backend Google Apps Script untuk Google Sheets dan Gmail.
- `manifest.json`, `sw.js` — konfigurasi PWA dan cache offline.
- `logo-dexsel.png`, `logo-wordmark.jpg`, `icon-192.png`, `icon-512.png`, `icon.svg` — identitas visual.

## Sebelum deploy
1. Buat Google Spreadsheet baru di akun Gmail pengelola.
2. Dari Spreadsheet pilih **Ekstensi > Apps Script**.
3. Ganti isi `Code.gs` dengan file `Code.gs` dari paket ini, lalu simpan.
4. Di Apps Script pilih **Deploy > New deployment > Web app**.
5. Pilih **Execute as: Me** dan **Who has access: Anyone**. Ini diperlukan karena frontend GitHub Pages harus dapat menghubungi Apps Script. Akses data tetap diperiksa menggunakan PIN di backend.
6. Deploy dan salin URL `/exec`.
7. Upload semua file paket ke repository GitHub Pages.
8. Buka aplikasi. Di portal PIN, pilih **Hubungkan URL Database Email (Apps Script)**, tempel URL `/exec`, simpan.
9. Masukkan PIN pengelola yang sudah ditetapkan di backend: 8 digit sesuai permintaan pemilik aplikasi.
10. Setelah masuk, buka Pengaturan untuk menguji koneksi dan sinkronisasi.

## Database
Saat pertama kali dipanggil, Apps Script membuat tab:
- Settings
- Wilayah
- Members
- Attendance
- Journal

Wilayah awal: Kandang Serang, Banyumatis, Sabarwangi, Sangkanjoyo Timur, Sangkanjoyo Barat, Podosari. Semua berada di Desa Selatan.

## Data anggota Excel
File Excel peserta belum disertakan dalam unggahan yang saya terima. Setelah file Excel dikirim, lakukan pemeriksaan kolom, normalisasi nama/wilayah, penentuan jenjang, dan deduplikasi sebelum impor. Jangan impor daftar simulasi ke database produksi.

## Catatan penggunaan
- Kamera QR memerlukan HTTPS dan izin kamera.
- Sinkronisasi Google Sheets dan pengiriman email memerlukan internet.
- PWA dapat menyimpan aset aplikasi untuk dibuka kembali, tetapi pencatatan offline baru tersinkron saat koneksi kembali; periksa indikator koneksi/antrean sebelum menutup aplikasi.
- PIN tidak disimpan ke localStorage browser. Login memerlukan koneksi ke Apps Script.
- Cetak PDF menggunakan dialog cetak browser (pilih Save as PDF).
- Data simulasi hanya untuk pengujian; jangan gunakan bersamaan dengan data anggota sebenarnya.


## Data awal peserta
Paket ini berisi 88 peserta awal di jenjang Usia Mandiri, tersebar di tujuh wilayah yang memiliki anggota. Kutorojo disiapkan sebagai wilayah kosong. Saat pertama kali Code.gs dijalankan pada spreadsheet kosong, data peserta dan 8 wilayah akan dibuat otomatis. Kolom Gender disertakan; data yang namanya ambigu ditandai 'Perlu konfirmasi' agar pengelola dapat memeriksanya.
