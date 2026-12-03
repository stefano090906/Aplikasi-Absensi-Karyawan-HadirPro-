/**
 * HadirPro — Setup Database & Google Drive Storage
 * Jalankan fungsi setupDatabase() satu kali dari Apps Script Editor
 * atau melalui menu "HadirPro > Setup Database" di Google Sheets.
 * Fungsi ini bersifat idempoten (aman dijalankan ulang tanpa menghapus data yang sudah ada).
 */

function onOpen() {
  try {
    SpreadsheetApp.getUi()
      .createMenu('HadirPro')
      .addItem('Setup / Perbarui Database', 'setupDatabase')
      .addItem('Inisialisasi Folder Drive', 'setupDriveFolders_')
      .addToUi();
  } catch (e) {
    // Abaikan jika dipanggil di luar konteks UI Spreadsheet
  }
}

function setupDatabase() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var tz = Session.getScriptTimeZone() || 'Asia/Jakarta';

  var schemas = [
    {
      name: 'Karyawan',
      headers: [
        'id', 'nik', 'nama', 'email', 'telepon', 'jabatan', 'divisi',
        'cabang_id', 'shift_id', 'status_kontrak', 'role', 'pin_hash',
        'kuota_cuti', 'device_id', 'foto_url', 'status_aktif', 'created_at'
      ],
      widths: [100, 95, 175, 200, 145, 160, 140, 100, 100, 120, 90, 220, 95, 180, 220, 95, 155]
    },
    {
      name: 'Cabang',
      headers: ['id', 'nama_cabang', 'alamat', 'latitude', 'longitude', 'radius_meter', 'status_aktif'],
      widths: [100, 180, 260, 120, 120, 110, 100]
    },
    {
      name: 'Shift',
      headers: [
        'id', 'nama_shift', 'jam_masuk', 'jam_pulang', 'toleransi_menit',
        'istirahat_menit', 'lintas_hari', 'status_aktif'
      ],
      widths: [100, 160, 100, 100, 120, 120, 100, 100]
    },
    {
      name: 'Hari_Libur',
      headers: ['id', 'tanggal', 'nama_libur', 'keterangan'],
      widths: [100, 120, 220, 260]
    },
    {
      name: 'Absensi',
      headers: [
        'id', 'karyawan_id', 'nik', 'nama', 'tanggal', 'shift_id',
        'jam_masuk', 'jam_istirahat_mulai', 'jam_istirahat_selesai', 'jam_pulang',
        'durasi_kerja_menit', 'menit_terlambat', 'menit_pulang_cepat', 'status',
        'lat_masuk', 'lng_masuk', 'jarak_masuk_m', 'akurasi_masuk_m', 'foto_masuk_url',
        'lat_pulang', 'lng_pulang', 'jarak_pulang_m', 'foto_pulang_url',
        'device_id', 'flag_anomali', 'catatan'
      ],
      widths: [
        115, 95, 90, 160, 110, 95,
        95, 130, 140, 95,
        125, 115, 130, 120,
        105, 105, 110, 115, 210,
        105, 105, 110, 210,
        160, 140, 200
      ]
    },
    {
      name: 'Pengajuan',
      headers: [
        'id', 'karyawan_id', 'nik', 'nama', 'jenis', 'tanggal_mulai',
        'tanggal_selesai', 'jumlah_hari', 'jam_lembur', 'alasan',
        'lampiran_url', 'status', 'diproses_oleh', 'catatan_admin',
        'created_at', 'updated_at'
      ],
      widths: [
        115, 95, 90, 160, 115, 115,
        115, 95, 100, 240,
        220, 105, 140, 200,
        155, 155
      ]
    },
    {
      name: 'Notifikasi',
      headers: ['id', 'karyawan_id', 'judul', 'pesan', 'tipe', 'dibaca', 'created_at'],
      widths: [115, 100, 180, 320, 100, 85, 155]
    },
    {
      name: 'Audit_Log',
      headers: ['id', 'timestamp', 'actor_id', 'actor_nama', 'aksi', 'modul', 'detail', 'device_info'],
      widths: [115, 160, 100, 155, 140, 120, 300, 180]
    },
    {
      name: 'Pengaturan',
      headers: ['key', 'value', 'keterangan'],
      widths: [200, 280, 360]
    }
  ];

  schemas.forEach(function (schema) {
    setupEnsureSheet_(ss, schema);
  });

  // Hapus sheet default "Sheet1" jika kosong dan sheet lain sudah dibuat
  var sheet1 = ss.getSheetByName('Sheet1');
  if (sheet1 && ss.getSheets().length > 1 && sheet1.getLastRow() === 0) {
    ss.deleteSheet(sheet1);
  }

  // Siapkan folder Google Drive
  var folders = setupDriveFolders_();

  // Seed data awal hanya jika sheet masih kosong (baris <= 1)
  setupSeedData_(ss, tz, folders);

  SpreadsheetApp.flush();
  return {
    success: true,
    message: 'Database HadirPro berhasil disiapkan.',
    spreadsheetUrl: ss.getUrl(),
    folders: folders
  };
}

function setupEnsureSheet_(ss, schema) {
  var sheet = ss.getSheetByName(schema.name);
  if (!sheet) {
    sheet = ss.insertSheet(schema.name);
  }

  if (sheet.getLastRow() === 0) {
    sheet.getRange(1, 1, 1, schema.headers.length).setValues([schema.headers]);
  }

  // Format header konsisten
  var headerRange = sheet.getRange(1, 1, 1, schema.headers.length);
  headerRange
    .setBackground('#111827')
    .setFontColor('#34D399')
    .setFontWeight('bold')
    .setFontSize(10)
    .setVerticalAlignment('middle')
    .setHorizontalAlignment('left');
  sheet.setRowHeight(1, 34);
  sheet.setFrozenRows(1);

  for (var i = 0; i < schema.widths.length; i++) {
    sheet.setColumnWidth(i + 1, schema.widths[i]);
  }

  // Pastikan format teks pada kolom jam/tanggal/telepon agar tidak auto-konversi aneh
  if (schema.name === 'Karyawan') {
    sheet.getRange('B:B').setNumberFormat('@');
    sheet.getRange('E:E').setNumberFormat('@');
  } else if (schema.name === 'Shift') {
    sheet.getRange('C:D').setNumberFormat('@');
  } else if (schema.name === 'Absensi') {
    sheet.getRange('E:E').setNumberFormat('@');
    sheet.getRange('G:J').setNumberFormat('@');
  } else if (schema.name === 'Hari_Libur') {
    sheet.getRange('B:B').setNumberFormat('@');
  } else if (schema.name === 'Pengajuan') {
    sheet.getRange('F:G').setNumberFormat('@');
  }
}

function setupDriveFolders_() {
  var rootName = 'HadirPro_Storage';
  var rootFolder = setupGetOrCreateFolder_(DriveApp.getRootFolder(), rootName);
  var selfieFolder = setupGetOrCreateFolder_(rootFolder, 'Selfie_Absensi');
  var lampiranFolder = setupGetOrCreateFolder_(rootFolder, 'Lampiran_Pengajuan');

  var props = PropertiesService.getScriptProperties();
  props.setProperty('DRIVE_ROOT_ID', rootFolder.getId());
  props.setProperty('DRIVE_SELFIE_ID', selfieFolder.getId());
  props.setProperty('DRIVE_LAMPIRAN_ID', lampiranFolder.getId());

  return {
    rootId: rootFolder.getId(),
    selfieId: selfieFolder.getId(),
    lampiranId: lampiranFolder.getId()
  };
}

function setupGetOrCreateFolder_(parent, name) {
  var it = parent.getFoldersByName(name);
  if (it.hasNext()) {
    return it.next();
  }
  return parent.createFolder(name);
}

function setupHashPinFallback_(pin) {
  if (typeof hashPin_ === 'function') {
    return hashPin_(pin);
  }
  var raw = Utilities.computeDigest(
    Utilities.DigestAlgorithm.SHA_256,
    'HADIRPRO_SALT_2026::' + String(pin).trim()
  );
  return raw.map(function (b) {
    var v = (b < 0 ? b + 256 : b).toString(16);
    return v.length === 1 ? '0' + v : v;
  }).join('');
}

function setupSeedData_(ss, tz, folders) {
  var now = new Date();
  var nowStr = Utilities.formatDate(now, tz, 'yyyy-MM-dd HH:mm:ss');
  var defaultPinHash = setupHashPinFallback_('123456');

  // 1. Pengaturan
  var shPengaturan = ss.getSheetByName('Pengaturan');
  if (shPengaturan.getLastRow() <= 1) {
    var settingsRows = [
      ['app_name', 'HadirPro', 'Nama aplikasi yang tampil di header'],
      ['company_name', 'PT HadirPro Digital Nusantara', 'Nama perusahaan pada laporan PDF/Excel'],
      ['enforce_geofence', 'true', 'Wajibkan validasi radius GPS saat Clock-In/Out'],
      ['enforce_selfie', 'true', 'Wajibkan foto selfie kamera saat Clock-In/Out'],
      ['enforce_device_binding', 'false', 'Batasi 1 perangkat per karyawan (dapat diaktifkan Admin)'],
      ['max_gps_accuracy_m', '150', 'Batas akurasi GPS maksimal (meter) untuk anti-fake GPS dasar'],
      ['reminder_masuk', '07:45', 'Jam pengingat absen masuk harian'],
      ['reminder_pulang', '17:00', 'Jam pengingat absen pulang harian'],
      ['drive_selfie_folder_id', folders.selfieId, 'ID Folder Drive untuk foto selfie absensi'],
      ['drive_lampiran_folder_id', folders.lampiranId, 'ID Folder Drive untuk lampiran izin/sakit']
    ];
    shPengaturan.getRange(2, 1, settingsRows.length, 3).setValues(settingsRows);
  }

  // 2. Cabang
  var shCabang = ss.getSheetByName('Cabang');
  if (shCabang.getLastRow() <= 1) {
    var cabangRows = [
      ['CAB-01', 'Kantor Pusat Jakarta', 'Jl. Jend. Sudirman Kav. 52-53, Jakarta Selatan', -6.2246, 106.8096, 150, 'Aktif'],
      ['CAB-02', 'Cabang Bandung', 'Jl. Asia Afrika No. 65, Bandung', -6.9218, 107.6071, 200, 'Aktif'],
      ['CAB-03', 'Cabang Surabaya', 'Jl. Tunjungan No. 101, Surabaya', -7.2625, 112.7383, 200, 'Aktif']
    ];
    shCabang.getRange(2, 1, cabangRows.length, 7).setValues(cabangRows);
  }

  // 3. Shift
  var shShift = ss.getSheetByName('Shift');
  if (shShift.getLastRow() <= 1) {
    var shiftRows = [
      ['SHF-REG', 'Reguler (Office)', '08:30', '17:00', 15, 60, 'FALSE', 'Aktif'],
      ['SHF-PAGI', 'Shift Pagi', '07:00', '15:00', 10, 45, 'FALSE', 'Aktif'],
      ['SHF-SIANG', 'Shift Siang', '14:00', '22:00', 10, 45, 'FALSE', 'Aktif'],
      ['SHF-MALAM', 'Shift Malam', '22:00', '06:00', 15, 45, 'TRUE', 'Aktif']
    ];
    shShift.getRange(2, 1, shiftRows.length, 8).setValues(shiftRows);
  }

  // 4. Hari Libur Nasional
  var shLibur = ss.getSheetByName('Hari_Libur');
  if (shLibur.getLastRow() <= 1) {
    var liburRows = [
      ['LIB-01', '2026-01-01', 'Tahun Baru Masehi 2026', 'Libur Nasional'],
      ['LIB-02', '2026-03-20', 'Hari Raya Idul Fitri 1447 H', 'Libur Nasional'],
      ['LIB-03', '2026-05-01', 'Hari Buruh Internasional', 'Libur Nasional'],
      ['LIB-04', '2026-08-17', 'Hari Kemerdekaan RI ke-81', 'Libur Nasional'],
      ['LIB-05', '2026-12-25', 'Hari Raya Natal', 'Libur Nasional']
    ];
    shLibur.getRange(2, 1, liburRows.length, 4).setValues(liburRows);
  }

  // 5. Karyawan (default PIN semua akun demo: 123456)
  var shKaryawan = ss.getSheetByName('Karyawan');
  if (shKaryawan.getLastRow() <= 1) {
    var karyawanRows = [
      ['EMP-001', 'HP-001', 'Natashia Khaleira', 'natashiakhaleira@hadirpro.id', '(+62) 812 3456-7890', 'Head of UX Design', 'Design & Product', 'CAB-01', 'SHF-REG', 'Tetap', 'Admin', defaultPinHash, 12, '', '', 'Aktif', nowStr],
      ['EMP-002', 'HP-002', 'Rizky Pratama', 'rizky.pratama@hadirpro.id', '(+62) 813 2211-4455', 'HR & People Ops', 'Human Resources', 'CAB-01', 'SHF-REG', 'Tetap', 'Admin', defaultPinHash, 12, '', '', 'Aktif', nowStr],
      ['EMP-003', 'HP-003', 'Aulia Rahmawati', 'aulia.rahma@hadirpro.id', '(+62) 815 9876-5432', 'Frontend Engineer', 'Engineering', 'CAB-01', 'SHF-REG', 'Tetap', 'Karyawan', defaultPinHash, 10, '', '', 'Aktif', nowStr],
      ['EMP-004', 'HP-004', 'Dimas Saputra', 'dimas.saputra@hadirpro.id', '(+62) 817 4433-8899', 'Backend Engineer', 'Engineering', 'CAB-01', 'SHF-PAGI', 'Kontrak', 'Karyawan', defaultPinHash, 12, '', '', 'Aktif', nowStr],
      ['EMP-005', 'HP-005', 'Siti Nurhaliza', 'siti.nurhaliza@hadirpro.id', '(+62) 819 6677-1122', 'Finance Specialist', 'Finance', 'CAB-02', 'SHF-REG', 'Tetap', 'Karyawan', defaultPinHash, 11, '', '', 'Aktif', nowStr],
      ['EMP-006', 'HP-006', 'Budi Santoso', 'budi.santoso@hadirpro.id', '(+62) 821 5544-3322', 'Operations Lead', 'Operations', 'CAB-03', 'SHF-SIANG', 'Kontrak', 'Karyawan', defaultPinHash, 9, '', '', 'Aktif', nowStr]
    ];
    shKaryawan.getRange(2, 1, karyawanRows.length, 17).setValues(karyawanRows);
  }

  // 6. Absensi demo (beberapa hari terakhir agar analitik & riwayat langsung terisi)
  var shAbsensi = ss.getSheetByName('Absensi');
  if (shAbsensi.getLastRow() <= 1) {
    var absensiRows = [];
    var sampleEmps = [
      { id: 'EMP-001', nik: 'HP-001', nama: 'Natashia Khaleira', shift: 'SHF-REG' },
      { id: 'EMP-002', nik: 'HP-002', nama: 'Rizky Pratama', shift: 'SHF-REG' },
      { id: 'EMP-003', nik: 'HP-003', nama: 'Aulia Rahmawati', shift: 'SHF-REG' },
      { id: 'EMP-004', nik: 'HP-004', nama: 'Dimas Saputra', shift: 'SHF-PAGI' },
      { id: 'EMP-005', nik: 'HP-005', nama: 'Siti Nurhaliza', shift: 'SHF-REG' }
    ];
    var counter = 1;
    for (var d = 6; d >= 1; d--) {
      var dt = new Date(now.getTime() - d * 24 * 60 * 60 * 1000);
      var dayOfWeek = dt.getDay();
      if (dayOfWeek === 0 || dayOfWeek === 6) continue;
      var dateStr = Utilities.formatDate(dt, tz, 'yyyy-MM-dd');

      sampleEmps.forEach(function (emp, idx) {
        var isLate = (d + idx) % 4 === 0;
        var jamMasuk = emp.shift === 'SHF-PAGI' ? (isLate ? '07:22' : '06:54') : (isLate ? '08:52' : '08:25');
        var jamPulang = emp.shift === 'SHF-PAGI' ? '15:08' : '17:12';
        var lateMins = isLate ? 22 : 0;
        var status = isLate ? 'Terlambat' : 'Hadir Tepat Waktu';
        absensiRows.push([
          'ABS-' + String(counter++).padStart(4, '0'),
          emp.id, emp.nik, emp.nama, dateStr, emp.shift,
          jamMasuk, '12:00', '13:00', jamPulang,
          465, lateMins, 0, status,
          -6.2246, 106.8096, 28, 15, '',
          -6.2246, 106.8096, 32, '',
          'DEMO-DEVICE-' + emp.id, 'Normal', ''
        ]);
      });
    }

    // Tambahkan 3 absensi hari ini agar Dashboard Real-Time langsung terlihat hidup
    var todayStr = Utilities.formatDate(now, tz, 'yyyy-MM-dd');
    absensiRows.push([
      'ABS-' + String(counter++).padStart(4, '0'),
      'EMP-002', 'HP-002', 'Rizky Pratama', todayStr, 'SHF-REG',
      '08:21', '', '', '',
      0, 0, 0, 'Hadir Tepat Waktu',
      -6.2246, 106.8096, 22, 12, '',
      '', '', '', '',
      'DEMO-DEVICE-EMP-002', 'Normal', 'Absen masuk pagi'
    ]);
    absensiRows.push([
      'ABS-' + String(counter++).padStart(4, '0'),
      'EMP-003', 'HP-003', 'Aulia Rahmawati', todayStr, 'SHF-REG',
      '08:54', '', '', '',
      0, 24, 0, 'Terlambat',
      -6.2248, 106.8098, 45, 18, '',
      '', '', '', '',
      'DEMO-DEVICE-EMP-003', 'Normal', 'Macet di jalan'
    ]);

    if (absensiRows.length > 0) {
      shAbsensi.getRange(2, 1, absensiRows.length, 26).setValues(absensiRows);
    }
  }

  // 7. Pengajuan demo
  var shPengajuan = ss.getSheetByName('Pengajuan');
  if (shPengajuan.getLastRow() <= 1) {
    var tomorrowStr = Utilities.formatDate(new Date(now.getTime() + 86400000), tz, 'yyyy-MM-dd');
    var next2Str = Utilities.formatDate(new Date(now.getTime() + 2 * 86400000), tz, 'yyyy-MM-dd');
    var todayDateStr = Utilities.formatDate(now, tz, 'yyyy-MM-dd');

    var pengajuanRows = [
      ['REQ-001', 'EMP-004', 'HP-004', 'Dimas Saputra', 'Cuti Tahunan', tomorrowStr, next2Str, 2, 0, 'Keperluan acara keluarga di luar kota', '', 'Pending', '', '', nowStr, nowStr],
      ['REQ-002', 'EMP-005', 'HP-005', 'Siti Nurhaliza', 'Lembur', todayDateStr, todayDateStr, 0, 3, 'Closing laporan keuangan bulanan', '', 'Pending', '', '', nowStr, nowStr],
      ['REQ-003', 'EMP-006', 'HP-006', 'Budi Santoso', 'Sakit', todayDateStr, todayDateStr, 1, 0, 'Demam tinggi, istirahat sesuai anjuran dokter', '', 'Disetujui', 'Natashia Khaleira', 'Semoga lekas sembuh', nowStr, nowStr]
    ];
    shPengajuan.getRange(2, 1, pengajuanRows.length, 16).setValues(pengajuanRows);
  }

  // 8. Notifikasi demo
  var shNotif = ss.getSheetByName('Notifikasi');
  if (shNotif.getLastRow() <= 1) {
    var notifRows = [
      ['NTF-001', 'ALL', 'Selamat Datang di HadirPro', 'Sistem absensi digital siap digunakan. Jangan lupa aktifkan GPS sebelum Clock-In.', 'info', 'FALSE', nowStr],
      ['NTF-002', 'ADMIN', '2 Pengajuan Menunggu Persetujuan', 'Terdapat pengajuan Cuti Tahunan (Dimas Saputra) dan Lembur (Siti Nurhaliza).', 'warning', 'FALSE', nowStr],
      ['NTF-003', 'EMP-006', 'Pengajuan Sakit Disetujui', 'Pengajuan sakit Anda untuk hari ini telah disetujui oleh Natashia Khaleira.', 'success', 'FALSE', nowStr]
    ];
    shNotif.getRange(2, 1, notifRows.length, 7).setValues(notifRows);
  }

  // 9. Audit Log awal
  var shAudit = ss.getSheetByName('Audit_Log');
  if (shAudit.getLastRow() <= 1) {
    shAudit.getRange(2, 1, 1, 8).setValues([
      ['LOG-0001', nowStr, 'SYSTEM', 'HadirPro Setup', 'SETUP_DATABASE', 'System', 'Inisialisasi database Google Sheets & Folder Drive selesai.', 'Apps Script']
    ]);
  }
}
