# HadirPro — Sistem Absensi & Kehadiran Karyawan (Google Apps Script)

**HadirPro** adalah Web App absensi karyawan modern (*dark-mode* dengan aksen *emerald/mint*) yang berjalan penuh di atas **Google Apps Script + Google Sheets + Google Drive**, responsif untuk HP maupun Desktop.

## Struktur File
- [setup.gs](file:///c:/APK%20with%20spreadsheet/Aplikasi%20Absensi%20Karyawan/setup.gs) — Inisialisasi 9 sheet database, formatting, folder Google Drive (`HadirPro_Storage`), dan data demo.
- [code.gs](file:///c:/APK%20with%20spreadsheet/Aplikasi%20Absensi%20Karyawan/code.gs) — Backend Web App (`doGet`, autentikasi PIN SHA-256, geofencing Haversine, anti-fake GPS, upload Drive, approval cuti/lembur, laporan & ekspor PDF).
- [index.html](file:///c:/APK%20with%20spreadsheet/Aplikasi%20Absensi%20Karyawan/index.html) — Antarmuka SPA lengkap.
- [css.html](file:///c:/APK%20with%20spreadsheet/Aplikasi%20Absensi%20Karyawan/css.html) — Stylesheet dark-mint responsif & print-ready.
- [js.html](file:///c:/APK%20with%20spreadsheet/Aplikasi%20Absensi%20Karyawan/js.html) — Logika frontend, kamera selfie, GPS, Chart.js, dan SheetJS `.xlsx`.
- [appsscript.json](file:///c:/APK%20with%20spreadsheet/Aplikasi%20Absensi%20Karyawan/appsscript.json) — Manifest timezone `Asia/Jakarta` dan runtime V8.

## Langkah Deploy ke Google Apps Script
1. **Buat Google Sheets baru** di Google Drive Anda (misal beri nama `Database HadirPro`).
2. Buka menu **Extensions > Apps Script**.
3. Di editor Apps Script, buat dan salin isi file berikut persis sesuai namanya:
   - `Code.gs` ← salin dari `code.gs`
   - `+ > Script` bernama `setup` (`setup.gs`) ← salin dari `setup.gs`
   - `+ > HTML` bernama `index` (`index.html`) ← salin dari `index.html`
   - `+ > HTML` bernama `css` (`css.html`) ← salin dari `css.html`
   - `+ > HTML` bernama `js` (`js.html`) ← salin dari `js.html`
   - *(Opsional)* Aktifkan **Project Settings > Show "appsscript.json" manifest file** dan salin isi `appsscript.json`.
4. **Jalankan Setup Database**:
   - Di toolbar editor Apps Script, pilih fungsi **`setupDatabase`** lalu klik **Run**.
   - Berikan izin (*Review permissions > Advanced > Go to ... (unsafe) > Allow*) untuk akses Google Sheets & Google Drive.
5. **Deploy sebagai Web App**:
   - Klik **Deploy > New deployment**.
   - Select type: **Web app**.
   - Execute as: **Me**.
   - Who has access: **Anyone** *(login tetap diamankan oleh NIK/Email + PIN karyawan di dalam aplikasi)*.
   - Klik **Deploy**, lalu buka URL Web App (`/exec`) langsung di browser HP atau Laptop.

## Akun Demo Awal (PIN: `123456`)
- **Admin / HRD**: `HP-001` (`natashiakhaleira@hadirpro.id`)
- **Karyawan**: `HP-003` (`aulia.rahma@hadirpro.id`)

> **Tips Uji GPS dari Rumah/Kantor**: Login sebagai Admin → masuk menu **Settings & Kantor** → Edit Cabang → klik **Ambil Koordinat Saya Sekarang** → Simpan.
