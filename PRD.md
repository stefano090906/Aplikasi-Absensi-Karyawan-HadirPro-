# PRD — HadirPro (Sistem Absensi & Kehadiran Karyawan)

## 1. Ringkasan Produk
**HadirPro** adalah aplikasi web sistem absensi dan manajemen kehadiran karyawan berbasis **Google Apps Script + Google Sheets + Google Drive**. Desain antarmuka mengadopsi gaya *dark-mode* modern dengan aksen *emerald/mint* (`#2EE59D`) yang terinspirasi dari layout Findez Digital Attendance: sidebar navigasi ramping, kartu profil & statistik karyawan, grid riwayat absensi berstatus, serta responsif penuh untuk ponsel (mobile-friendly) dan desktop.

## 2. Peran Pengguna (Role-Based Access)
1. **Admin / HRD**:
   - Akses penuh ke Dashboard Real-Time seluruh karyawan, Analitik & Rekap Payroll, Ekspor Excel (`.xlsx`) & PDF.
   - Mengelola Master Karyawan, Cabang Kantor (koordinat GPS & radius geofencing), Shift Kerja, Hari Libur Nasional.
   - Menyetujui/menolak pengajuan Cuti, Izin, Sakit, dan Lembur (otomatis memotong kuota cuti tahunan saat disetujui).
   - Melihat Audit Trail (log aktivitas) & mereset Device Binding karyawan.
2. **Karyawan**:
   - Melakukan Clock-In, Istirahat, dan Clock-Out dengan kamera selfie & validasi GPS geofencing.
   - Melihat profil pribadi, statistik kehadiran, kuota cuti, jadwal shift, dan riwayat absensi.
   - Mengajukan Cuti, Izin, Sakit (lampiran surat dokter ke Drive), serta Lembur, dan memantau status persetujuan.

## 3. Arsitektur Database (Google Sheets)
Spreadsheet aktif memiliki 9 sheet yang dibuat otomatis secara idempoten oleh `setupDatabase()`:
1. `Karyawan`: `id`, `nik`, `nama`, `email`, `telepon`, `jabatan`, `divisi`, `cabang_id`, `shift_id`, `status_kontrak`, `role`, `pin_hash`, `kuota_cuti`, `device_id`, `foto_url`, `status_aktif`, `created_at`
2. `Cabang`: `id`, `nama_cabang`, `alamat`, `latitude`, `longitude`, `radius_meter`, `status_aktif`
3. `Shift`: `id`, `nama_shift`, `jam_masuk`, `jam_pulang`, `toleransi_menit`, `istirahat_menit`, `lintas_hari`, `status_aktif`
4. `Hari_Libur`: `id`, `tanggal`, `nama_libur`, `keterangan`
5. `Absensi`: `id`, `karyawan_id`, `nik`, `nama`, `tanggal`, `shift_id`, `jam_masuk`, `jam_istirahat_mulai`, `jam_istirahat_selesai`, `jam_pulang`, `durasi_kerja_menit`, `menit_terlambat`, `menit_pulang_cepat`, `status`, `lat_masuk`, `lng_masuk`, `jarak_masuk_m`, `akurasi_masuk_m`, `foto_masuk_url`, `lat_pulang`, `lng_pulang`, `jarak_pulang_m`, `foto_pulang_url`, `device_id`, `flag_anomali`, `catatan`
6. `Pengajuan`: `id`, `karyawan_id`, `nik`, `nama`, `jenis`, `tanggal_mulai`, `tanggal_selesai`, `jumlah_hari`, `jam_lembur`, `alasan`, `lampiran_url`, `status`, `diproses_oleh`, `catatan_admin`, `created_at`, `updated_at`
7. `Notifikasi`: `id`, `karyawan_id`, `judul`, `pesan`, `tipe`, `dibaca`, `created_at`
8. `Audit_Log`: `id`, `timestamp`, `actor_id`, `actor_nama`, `aksi`, `modul`, `detail`, `device_info`
9. `Pengaturan`: `key`, `value`, `keterangan`

## 4. Penyimpanan Media (Google Drive)
Folder otomatis `HadirPro_Storage` dengan subfolder:
- `Selfie_Absensi`: menyimpan foto selfie Clock-In & Clock-Out.
- `Lampiran_Pengajuan`: menyimpan surat dokter / dokumen pendukung izin & cuti.

## 5. Keamanan & Anti-Kecurangan
- PIN di-hash menggunakan `SHA-256` + salt di server Apps Script (`Utilities.computeDigest`).
- Sesi login menggunakan token acak di `CacheService` (masa aktif 8 jam).
- **Geofencing Haversine**: menghitung jarak akurat antara koordinat GPS user dan cabang kantor.
- **Anti-Fake GPS Dasar**: validasi akurasi GPS (`accuracy <= max_accuracy`, tolak nilai `0` atau negatif yang tidak wajar), pengecekan anomali perpindahan mustahil (*impossible travel*), dan pencatatan flag anomali.
- **Device Binding**: mengikat perangkat pertama saat absen (dapat direset oleh Admin/HRD jika ganti HP).
- **Concurrency Lock**: `LockService.getScriptLock()` pada seluruh operasi tulis.

## 6. Struktur File
- `setup.gs` — Inisialisasi sheet, formatting, Drive folder, dan seed data demo.
- `code.gs` — Entry point Web App (`doGet`), helper, autentikasi, upload Drive, logika bisnis, ekspor PDF, dan audit log.
- `index.html` — Struktur SPA dark-mint responsif (login + sidebar + topbar + seluruh modul view).
- `css.html` — Stylesheet terpisah (design system dark-mint terinspirasi gambar referensi, mobile-friendly, print styles).
- `js.html` — Logika frontend, kamera selfie, geolocation, Chart.js analytics, SheetJS export Excel, dan panggilan `google.script.run`.
- `appsscript.json` — Manifest Apps Script (timezone `Asia/Jakarta`, V8 runtime).
- `README.md` — Panduan setup dan deployment lengkap.
