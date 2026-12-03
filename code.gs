/**
 * HadirPro — Backend Controller (Google Apps Script)
 * Mengelola autentikasi, absensi GPS + selfie, shift, cuti/izin/lembur,
 * master data, notifikasi, analitik payroll, ekspor PDF, dan audit trail.
 */

var APP_SALT = 'HADIRPRO_SALT_2026::';
var SESSION_TTL_SEC = 21600; // 6 jam

function doGet(e) {
  ensureInitialized_();
  var template = HtmlService.createTemplateFromFile('index');
  return template
    .evaluate()
    .setTitle('HadirPro — Sistem Absensi & Kehadiran Karyawan')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1, maximum-scale=1, user-scalable=no')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function include(filename) {
  return HtmlService.createHtmlOutputFromFile(filename).getContent();
}

function ensureInitialized_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss.getSheetByName('Karyawan') || !ss.getSheetByName('Absensi')) {
    setupDatabase();
  }
}

/* ============================================================================
 * HELPER UTILITIES
 * ========================================================================== */

function getTz_() {
  return Session.getScriptTimeZone() || 'Asia/Jakarta';
}

function nowStr_() {
  return Utilities.formatDate(new Date(), getTz_(), 'yyyy-MM-dd HH:mm:ss');
}

function todayStr_() {
  return Utilities.formatDate(new Date(), getTz_(), 'yyyy-MM-dd');
}

function currentTimeStr_() {
  return Utilities.formatDate(new Date(), getTz_(), 'HH:mm');
}

function hashPin_(pin) {
  var raw = Utilities.computeDigest(
    Utilities.DigestAlgorithm.SHA_256,
    APP_SALT + String(pin || '').trim()
  );
  return raw.map(function (b) {
    var v = (b < 0 ? b + 256 : b).toString(16);
    return v.length === 1 ? '0' + v : v;
  }).join('');
}

function sanitizeCell_(val, headerName) {
  if (val === null || val === undefined) return '';
  if (val instanceof Date) {
    var tz = getTz_();
    var h = String(headerName || '').toLowerCase();
    if (h.indexOf('jam_') === 0) {
      return Utilities.formatDate(val, tz, 'HH:mm');
    }
    if (h === 'tanggal' || h === 'tanggal_mulai' || h === 'tanggal_selesai') {
      return Utilities.formatDate(val, tz, 'yyyy-MM-dd');
    }
    return Utilities.formatDate(val, tz, 'yyyy-MM-dd HH:mm:ss');
  }
  return val;
}

function sheetToObjects_(sheetName) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName(sheetName);
  if (!sheet || sheet.getLastRow() <= 1) return [];
  var values = sheet.getDataRange().getValues();
  var headers = values[0].map(function (h) { return String(h).trim(); });
  var rows = [];
  for (var r = 1; r < values.length; r++) {
    var rowObj = { _rowIndex: r + 1 };
    var hasValue = false;
    for (var c = 0; c < headers.length; c++) {
      var v = sanitizeCell_(values[r][c], headers[c]);
      if (v !== '' && v !== null) hasValue = true;
      rowObj[headers[c]] = v;
    }
    if (hasValue) rows.push(rowObj);
  }
  return rows;
}

function appendRowByObject_(sheetName, obj) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName(sheetName);
  var headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
  var row = headers.map(function (h) {
    var key = String(h).trim();
    return obj.hasOwnProperty(key) ? obj[key] : '';
  });
  sheet.appendRow(row);
}

function updateRowById_(sheetName, idValue, updates) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName(sheetName);
  if (!sheet || sheet.getLastRow() <= 1) return false;
  var values = sheet.getDataRange().getValues();
  var headers = values[0].map(function (h) { return String(h).trim(); });
  var idCol = headers.indexOf('id');
  if (idCol === -1) return false;

  for (var r = 1; r < values.length; r++) {
    if (String(values[r][idCol]) === String(idValue)) {
      for (var key in updates) {
        if (updates.hasOwnProperty(key)) {
          var colIdx = headers.indexOf(key);
          if (colIdx !== -1) {
            sheet.getRange(r + 1, colIdx + 1).setValue(updates[key]);
          }
        }
      }
      return true;
    }
  }
  return false;
}

function deleteRowById_(sheetName, idValue) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName(sheetName);
  if (!sheet || sheet.getLastRow() <= 1) return false;
  var values = sheet.getDataRange().getValues();
  var headers = values[0].map(function (h) { return String(h).trim(); });
  var idCol = headers.indexOf('id');
  if (idCol === -1) return false;
  for (var r = 1; r < values.length; r++) {
    if (String(values[r][idCol]) === String(idValue)) {
      sheet.deleteRow(r + 1);
      return true;
    }
  }
  return false;
}

function getSettingsMap_() {
  var rows = sheetToObjects_('Pengaturan');
  var map = {};
  rows.forEach(function (r) {
    map[String(r.key)] = String(r.value);
  });
  return map;
}

function nextId_(prefix, sheetName) {
  var rows = sheetToObjects_(sheetName);
  var maxNum = 0;
  rows.forEach(function (r) {
    var m = String(r.id || '').match(/(\d+)$/);
    if (m) {
      var n = parseInt(m[1], 10);
      if (n > maxNum) maxNum = n;
    }
  });
  return prefix + '-' + String(maxNum + 1).padStart(4, '0');
}

function logAudit_(actorId, actorName, aksi, modul, detail, deviceInfo) {
  try {
    appendRowByObject_('Audit_Log', {
      id: nextId_('LOG', 'Audit_Log'),
      timestamp: nowStr_(),
      actor_id: actorId || 'SYSTEM',
      actor_nama: actorName || 'System',
      aksi: aksi,
      modul: modul,
      detail: detail,
      device_info: deviceInfo || '-'
    });
  } catch (e) {
    // Jangan gagalkan operasi utama jika audit log gagal
  }
}

function createNotification_(targetKaryawanId, judul, pesan, tipe) {
  try {
    appendRowByObject_('Notifikasi', {
      id: nextId_('NTF', 'Notifikasi'),
      karyawan_id: targetKaryawanId,
      judul: judul,
      pesan: pesan,
      tipe: tipe || 'info',
      dibaca: 'FALSE',
      created_at: nowStr_()
    });
  } catch (e) {}
}

function haversineMeters_(lat1, lon1, lat2, lon2) {
  var R = 6371000;
  var toRad = Math.PI / 180;
  var dLat = (lat2 - lat1) * toRad;
  var dLon = (lon2 - lon1) * toRad;
  var a =
    Math.sin(dLat / 2) * Math.sin(dLat / 2) +
    Math.cos(lat1 * toRad) * Math.cos(lat2 * toRad) *
    Math.sin(dLon / 2) * Math.sin(dLon / 2);
  var c = 2 * Math.atan2(Math.sqrt(a), Math.sqrt(1 - a));
  return Math.round(R * c);
}

function timeToMinutes_(hhmm) {
  var parts = String(hhmm || '00:00').split(':');
  var h = parseInt(parts[0], 10) || 0;
  var m = parseInt(parts[1], 10) || 0;
  return h * 60 + m;
}

function saveBase64ToDrive_(base64Data, fileName, folderSettingKey, fallbackFolderName) {
  if (!base64Data) return '';
  var match = String(base64Data).match(/^data:([^;]+);base64,(.+)$/);
  var mimeType = match ? match[1] : 'image/jpeg';
  var rawBase64 = match ? match[2] : String(base64Data);
  var bytes = Utilities.base64Decode(rawBase64);
  var blob = Utilities.newBlob(bytes, mimeType, fileName);

  var folder = null;
  var settings = getSettingsMap_();
  var folderId = settings[folderSettingKey];
  if (folderId) {
    try {
      folder = DriveApp.getFolderById(folderId);
    } catch (e) {
      folder = null;
    }
  }
  if (!folder) {
    var folders = setupDriveFolders_();
    var targetId = folderSettingKey === 'drive_lampiran_folder_id' ? folders.lampiranId : folders.selfieId;
    folder = DriveApp.getFolderById(targetId);
  }

  var file = folder.createFile(blob);
  try {
    file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  } catch (e) {
    // Tetap kembalikan link file meskipun domain membatasi sharing publik
  }
  return 'https://drive.google.com/uc?export=view&id=' + file.getId();
}

/* ============================================================================
 * AUTHENTICATION & SESSION
 * ========================================================================== */

function requireSession_(token) {
  if (!token) throw new Error('Sesi berakhir. Silakan login kembali.');
  var cache = CacheService.getScriptCache();
  var raw = cache.get('SESSION_' + token);
  if (!raw) throw new Error('Sesi tidak valid atau telah kedaluwarsa. Silakan login kembali.');
  var sessionUser = JSON.parse(raw);

  var employees = sheetToObjects_('Karyawan');
  var fresh = null;
  for (var i = 0; i < employees.length; i++) {
    if (employees[i].id === sessionUser.id) {
      fresh = employees[i];
      break;
    }
  }
  if (!fresh || String(fresh.status_aktif).toLowerCase() !== 'aktif') {
    throw new Error('Akun karyawan tidak aktif.');
  }
  delete fresh.pin_hash;
  return fresh;
}

function requireAdmin_(token) {
  var user = requireSession_(token);
  if (String(user.role).toLowerCase() !== 'admin') {
    throw new Error('Akses ditolak. Fitur ini khusus Admin/HRD.');
  }
  return user;
}

function loginUser(identifier, pin, deviceId, deviceInfo) {
  ensureInitialized_();
  var idInput = String(identifier || '').trim().toLowerCase();
  var pinInput = String(pin || '').trim();
  if (!idInput || !pinInput) {
    return { success: false, message: 'NIK/Email dan PIN wajib diisi.' };
  }

  var employees = sheetToObjects_('Karyawan');
  var matched = null;
  for (var i = 0; i < employees.length; i++) {
    var e = employees[i];
    if (
      String(e.nik).trim().toLowerCase() === idInput ||
      String(e.email).trim().toLowerCase() === idInput
    ) {
      matched = e;
      break;
    }
  }

  if (!matched) {
    return { success: false, message: 'Akun tidak ditemukan. Periksa NIK atau Email Anda.' };
  }
  if (String(matched.status_aktif).toLowerCase() !== 'aktif') {
    return { success: false, message: 'Akun karyawan berstatus Nonaktif.' };
  }
  if (matched.pin_hash !== hashPin_(pinInput)) {
    logAudit_(matched.id, matched.nama, 'LOGIN_GAGAL', 'Auth', 'Percobaan login dengan PIN salah', deviceInfo);
    return { success: false, message: 'PIN yang Anda masukkan salah.' };
  }

  var settings = getSettingsMap_();
  if (settings.enforce_device_binding === 'true') {
    if (matched.device_id && deviceId && String(matched.device_id) !== String(deviceId)) {
      logAudit_(matched.id, matched.nama, 'DEVICE_BLOCKED', 'Security', 'Login ditolak dari perangkat berbeda: ' + deviceId, deviceInfo);
      return {
        success: false,
        message: 'Perangkat tidak sesuai dengan Device Binding terdaftar. Hubungi Admin/HRD untuk reset perangkat.'
      };
    }
    if (!matched.device_id && deviceId) {
      updateRowById_('Karyawan', matched.id, { device_id: deviceId });
      matched.device_id = deviceId;
    }
  }

  var token = Utilities.getUuid();
  var payload = {
    id: matched.id,
    nik: matched.nik,
    nama: matched.nama,
    role: matched.role
  };
  CacheService.getScriptCache().put('SESSION_' + token, JSON.stringify(payload), SESSION_TTL_SEC);
  logAudit_(matched.id, matched.nama, 'LOGIN', 'Auth', 'Login berhasil ke sistem HadirPro', deviceInfo);

  delete matched.pin_hash;
  return { success: true, token: token, user: matched };
}

function logoutUser(token, deviceInfo) {
  if (token) {
    try {
      var user = requireSession_(token);
      logAudit_(user.id, user.nama, 'LOGOUT', 'Auth', 'Logout dari sistem', deviceInfo);
    } catch (e) {}
    CacheService.getScriptCache().remove('SESSION_' + token);
  }
  return { success: true };
}

function changeMyPin(token, oldPin, newPin) {
  var user = requireSession_(token);
  if (!newPin || String(newPin).trim().length < 4) {
    throw new Error('PIN baru minimal 4 digit.');
  }
  var employees = sheetToObjects_('Karyawan');
  var full = employees.filter(function (e) { return e.id === user.id; })[0];
  if (!full || full.pin_hash !== hashPin_(oldPin)) {
    throw new Error('PIN lama tidak sesuai.');
  }
  updateRowById_('Karyawan', user.id, { pin_hash: hashPin_(newPin) });
  logAudit_(user.id, user.nama, 'GANTI_PIN', 'Security', 'Karyawan mengubah PIN akun', 'WebApp');
  return { success: true, message: 'PIN berhasil diperbarui.' };
}

/* ============================================================================
 * BOOTSTRAP & REALTIME DASHBOARD
 * ========================================================================== */

function getAppBootstrap(token) {
  var user = requireSession_(token);
  var isAdmin = String(user.role).toLowerCase() === 'admin';
  var today = todayStr_();

  var branches = sheetToObjects_('Cabang');
  var shifts = sheetToObjects_('Shift');
  var holidays = sheetToObjects_('Hari_Libur');
  var settings = getSettingsMap_();
  var allEmployees = sheetToObjects_('Karyawan').map(function (e) {
    delete e.pin_hash;
    return e;
  });
  var allAttendance = sheetToObjects_('Absensi');
  var allRequests = sheetToObjects_('Pengajuan');
  var allNotifications = sheetToObjects_('Notifikasi');

  // Statistik pribadi karyawan
  var myAttendance = allAttendance
    .filter(function (a) { return a.karyawan_id === user.id; })
    .sort(function (a, b) { return String(b.tanggal).localeCompare(String(a.tanggal)); });

  var userStats = computeEmployeeStats_(myAttendance, user);
  var todayRecord = myAttendance.filter(function (a) { return a.tanggal === today; })[0] || null;
  var todayHoliday = holidays.filter(function (h) { return h.tanggal === today; })[0] || null;

  // Real-time monitoring hari ini (normalisasi string tanggal & id agar tahan spasi/format)
  var todayAbsensi = allAttendance.filter(function (a) {
    return String(a.tanggal || '').trim().slice(0, 10) === today;
  });
  var todayApprovedLeave = allRequests.filter(function (r) {
    var tMulai = String(r.tanggal_mulai || '').trim().slice(0, 10);
    var tSelesai = String(r.tanggal_selesai || '').trim().slice(0, 10);
    return (
      r.status === 'Disetujui' &&
      r.jenis !== 'Lembur' &&
      tMulai <= today &&
      tSelesai >= today
    );
  });

  var activeEmployees = allEmployees.filter(function (e) {
    return String(e.status_aktif).toLowerCase() === 'aktif';
  });

  var realtimeList = activeEmployees.map(function (emp) {
    var empId = String(emp.id || '').trim();
    var empNik = String(emp.nik || '').trim().toLowerCase();
    var rec = todayAbsensi.filter(function (a) {
      return String(a.karyawan_id || '').trim() === empId ||
             (empNik && String(a.nik || '').trim().toLowerCase() === empNik);
    })[0];
    var leave = todayApprovedLeave.filter(function (r) {
      return String(r.karyawan_id || '').trim() === empId;
    })[0];
    var branch = branches.filter(function (b) { return String(b.id || '').trim() === String(emp.cabang_id || '').trim(); })[0];
    var shift = shifts.filter(function (s) { return String(s.id || '').trim() === String(emp.shift_id || '').trim(); })[0];

    var liveStatus = 'Belum Absen';
    if (rec) {
      liveStatus = rec.status || 'Hadir';
    } else if (leave) {
      liveStatus = leave.jenis;
    } else if (todayHoliday) {
      liveStatus = 'Hari Libur';
    }

    return {
      karyawan_id: emp.id,
      nik: emp.nik,
      nama: emp.nama,
      jabatan: emp.jabatan,
      divisi: emp.divisi,
      cabang: branch ? branch.nama_cabang : '-',
      shift: shift ? shift.nama_shift + ' (' + shift.jam_masuk + '-' + shift.jam_pulang + ')' : '-',
      jam_masuk: rec ? rec.jam_masuk : '-',
      jam_pulang: rec ? rec.jam_pulang : '-',
      status: liveStatus,
      menit_terlambat: rec ? Number(rec.menit_terlambat || 0) : 0,
      jarak_masuk_m: rec ? rec.jarak_masuk_m : '',
      flag_anomali: rec ? rec.flag_anomali : ''
    };
  });

  var summary = {
    total_karyawan: activeEmployees.length,
    hadir_tepat: realtimeList.filter(function (x) { return x.status === 'Hadir Tepat Waktu'; }).length,
    terlambat: realtimeList.filter(function (x) { return x.status.indexOf('Terlambat') !== -1; }).length,
    pulang_cepat: realtimeList.filter(function (x) { return x.status === 'Pulang Cepat'; }).length,
    izin_cuti_sakit: realtimeList.filter(function (x) {
      return x.status === 'Izin' || x.status === 'Sakit' || x.status === 'Cuti Tahunan';
    }).length,
    belum_absen: realtimeList.filter(function (x) { return x.status === 'Belum Absen'; }).length,
    pending_approval: allRequests.filter(function (r) { return r.status === 'Pending'; }).length
  };

  // Filter notifikasi sesuai role
  var myNotifications = allNotifications
    .filter(function (n) {
      return (
        n.karyawan_id === 'ALL' ||
        n.karyawan_id === user.id ||
        (isAdmin && n.karyawan_id === 'ADMIN')
      );
    })
    .sort(function (a, b) { return String(b.created_at).localeCompare(String(a.created_at)); })
    .slice(0, 40);

  // Untuk karyawan biasa, batasi data sensitif rekan kerja
  var visibleEmployees = isAdmin
    ? allEmployees
    : allEmployees.map(function (e) {
        return {
          id: e.id,
          nik: e.nik,
          nama: e.nama,
          email: e.email,
          telepon: e.telepon,
          jabatan: e.jabatan,
          divisi: e.divisi,
          cabang_id: e.cabang_id,
          shift_id: e.shift_id,
          status_kontrak: e.status_kontrak,
          role: e.role,
          kuota_cuti: e.id === user.id ? e.kuota_cuti : '-',
          foto_url: e.foto_url,
          status_aktif: e.status_aktif
        };
      });

  var visibleRequests = (isAdmin
    ? allRequests
    : allRequests.filter(function (r) { return r.karyawan_id === user.id; })
  ).sort(function (a, b) { return String(b.created_at).localeCompare(String(a.created_at)); });

  var visibleAttendance = (isAdmin ? allAttendance : myAttendance)
    .sort(function (a, b) { return String(b.tanggal).localeCompare(String(a.tanggal)); })
    .slice(0, 350);

  var auditLogs = isAdmin
    ? sheetToObjects_('Audit_Log')
        .sort(function (a, b) { return String(b.timestamp).localeCompare(String(a.timestamp)); })
        .slice(0, 150)
    : [];

  return {
    success: true,
    today: today,
    serverTime: currentTimeStr_(),
    user: user,
    userStats: userStats,
    todayRecord: todayRecord,
    todayHoliday: todayHoliday,
    branches: branches,
    shifts: shifts,
    holidays: holidays.sort(function (a, b) { return String(a.tanggal).localeCompare(String(b.tanggal)); }),
    settings: settings,
    realtimeSummary: summary,
    realtimeList: realtimeList,
    employees: visibleEmployees,
    myAttendance: myAttendance.slice(0, 90),
    allAttendance: visibleAttendance,
    requests: visibleRequests,
    notifications: myNotifications,
    auditLogs: auditLogs
  };
}

function computeEmployeeStats_(attendanceList, user) {
  var total = attendanceList.length;
  var inMinsSum = 0;
  var inCount = 0;
  var outMinsSum = 0;
  var outCount = 0;
  var totalWorkMins = 0;
  var totalLateMins = 0;

  attendanceList.forEach(function (a) {
    if (a.jam_masuk) {
      inMinsSum += timeToMinutes_(a.jam_masuk);
      inCount++;
    }
    if (a.jam_pulang) {
      outMinsSum += timeToMinutes_(a.jam_pulang);
      outCount++;
    }
    totalWorkMins += Number(a.durasi_kerja_menit || 0);
    totalLateMins += Number(a.menit_terlambat || 0);
  });

  function fmtAvg(sum, count) {
    if (!count) return '--:--';
    var avg = Math.round(sum / count);
    var hh = Math.floor(avg / 60);
    var mm = avg % 60;
    return String(hh).padStart(2, '0') + ':' + String(mm).padStart(2, '0');
  }

  return {
    totalAttendance: total,
    avgCheckIn: fmtAvg(inMinsSum, inCount),
    avgCheckOut: fmtAvg(outMinsSum, outCount),
    totalWorkHours: Math.round((totalWorkMins / 60) * 10) / 10,
    totalLateMinutes: totalLateMins,
    kuotaCuti: Number(user.kuota_cuti || 0)
  };
}

function getEmployeeDetail(token, targetEmployeeId) {
  var user = requireSession_(token);
  var isAdmin = String(user.role).toLowerCase() === 'admin';
  if (!isAdmin && user.id !== targetEmployeeId) {
    throw new Error('Akses ditolak untuk melihat detail karyawan lain.');
  }
  var employees = sheetToObjects_('Karyawan');
  var target = employees.filter(function (e) { return e.id === targetEmployeeId; })[0];
  if (!target) throw new Error('Karyawan tidak ditemukan.');
  delete target.pin_hash;

  var attendance = sheetToObjects_('Absensi')
    .filter(function (a) { return a.karyawan_id === targetEmployeeId; })
    .sort(function (a, b) { return String(b.tanggal).localeCompare(String(a.tanggal)); });

  return {
    success: true,
    employee: target,
    stats: computeEmployeeStats_(attendance, target),
    history: attendance.slice(0, 60)
  };
}

/* ============================================================================
 * ABSENSI HARIAN (CLOCK-IN, ISTIRAHAT, CLOCK-OUT + GEOFENCE + SELFIE + ANTI-FAKE)
 * ========================================================================== */

function submitAttendance(token, payload) {
  var lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    var user = requireSession_(token);
    var settings = getSettingsMap_();
    var action = payload.action; // 'clock_in' | 'break_start' | 'break_end' | 'clock_out'
    var today = todayStr_();
    var nowTime = currentTimeStr_();

    // Validasi Device Binding
    var deviceId = String(payload.deviceId || '').trim();
    if (settings.enforce_device_binding === 'true') {
      if (user.device_id && deviceId && user.device_id !== deviceId) {
        logAudit_(user.id, user.nama, 'DEVICE_MISMATCH', 'Absensi', 'Absensi ditolak: device berbeda (' + deviceId + ')', payload.deviceInfo);
        throw new Error('Perangkat tidak cocok dengan Device Binding terdaftar. Hubungi Admin/HRD.');
      }
      if (!user.device_id && deviceId) {
        updateRowById_('Karyawan', user.id, { device_id: deviceId });
      }
    }

    var branches = sheetToObjects_('Cabang');
    var shifts = sheetToObjects_('Shift');
    var branch = branches.filter(function (b) { return b.id === user.cabang_id; })[0] || branches[0];
    var shift = shifts.filter(function (s) { return s.id === user.shift_id; })[0] || shifts[0];

    var allAbsensi = sheetToObjects_('Absensi');
    var todayRec = allAbsensi.filter(function (a) {
      return a.karyawan_id === user.id && a.tanggal === today;
    })[0];

    // Validasi GPS & Anti-Fake GPS untuk clock_in dan clock_out
    var lat = payload.lat !== undefined && payload.lat !== null && payload.lat !== '' ? Number(payload.lat) : null;
    var lng = payload.lng !== undefined && payload.lng !== null && payload.lng !== '' ? Number(payload.lng) : null;
    var accuracy = payload.accuracy !== undefined && payload.accuracy !== null && payload.accuracy !== '' ? Number(payload.accuracy) : null;
    var distanceMeters = null;
    var anomalyFlags = [];

    if (action === 'clock_in' || action === 'clock_out') {
      if (lat === null || lng === null || isNaN(lat) || isNaN(lng)) {
        if (settings.enforce_geofence === 'true') {
          throw new Error('Lokasi GPS wajib aktif untuk melakukan absensi.');
        }
      } else {
        if (accuracy !== null && (accuracy <= 0 || accuracy === 0)) {
          anomalyFlags.push('Indikasi Fake GPS (Akurasi 0m)');
        }
        var maxAcc = Number(settings.max_gps_accuracy_m || 150);
        if (accuracy !== null && accuracy > maxAcc) {
          anomalyFlags.push('Akurasi GPS rendah (' + Math.round(accuracy) + 'm)');
          if (settings.enforce_geofence === 'true') {
            throw new Error('Sinyal GPS terlalu lemah (akurasi ' + Math.round(accuracy) + 'm, maksimal ' + maxAcc + 'm). Pindah ke area terbuka.');
          }
        }
        if (branch) {
          distanceMeters = haversineMeters_(lat, lng, Number(branch.latitude), Number(branch.longitude));
          var allowedRadius = Number(branch.radius_meter || 150);
          if (settings.enforce_geofence === 'true' && distanceMeters > allowedRadius) {
            logAudit_(user.id, user.nama, 'GEOFENCE_DITOLAK', 'Absensi', 'Jarak ' + distanceMeters + 'm melebihi radius ' + allowedRadius + 'm di ' + branch.nama_cabang, payload.deviceInfo);
            throw new Error('Di luar radius kantor! Jarak Anda ' + distanceMeters + 'm dari ' + branch.nama_cabang + ' (batas ' + allowedRadius + 'm).');
          }
        }
      }
    }

    if (action === 'clock_in') {
      if (todayRec) {
        throw new Error('Anda sudah melakukan Clock-In hari ini pada pukul ' + todayRec.jam_masuk + '.');
      }
      var selfieUrlIn = '';
      if (payload.selfieBase64) {
        selfieUrlIn = saveBase64ToDrive_(
          payload.selfieBase64,
          'IN_' + user.nik + '_' + today + '_' + nowTime.replace(':', '') + '.jpg',
          'drive_selfie_folder_id',
          'Selfie_Absensi'
        );
      } else if (settings.enforce_selfie === 'true') {
        throw new Error('Foto selfie kamera wajib diambil saat Clock-In.');
      }

      var nowMins = timeToMinutes_(nowTime);
      var shiftInMins = timeToMinutes_(shift ? shift.jam_masuk : '08:30');
      var tolMins = Number(shift ? shift.toleransi_menit : 15);
      var lateMins = nowMins > (shiftInMins + tolMins) ? (nowMins - shiftInMins) : 0;
      var statusIn = lateMins > 0 ? 'Terlambat' : 'Hadir Tepat Waktu';

      var newId = nextId_('ABS', 'Absensi');
      appendRowByObject_('Absensi', {
        id: newId,
        karyawan_id: user.id,
        nik: user.nik,
        nama: user.nama,
        tanggal: today,
        shift_id: shift ? shift.id : 'SHF-REG',
        jam_masuk: nowTime,
        jam_istirahat_mulai: '',
        jam_istirahat_selesai: '',
        jam_pulang: '',
        durasi_kerja_menit: 0,
        menit_terlambat: lateMins,
        menit_pulang_cepat: 0,
        status: statusIn,
        lat_masuk: lat !== null ? lat : '',
        lng_masuk: lng !== null ? lng : '',
        jarak_masuk_m: distanceMeters !== null ? distanceMeters : '',
        akurasi_masuk_m: accuracy !== null ? Math.round(accuracy) : '',
        foto_masuk_url: selfieUrlIn,
        lat_pulang: '',
        lng_pulang: '',
        jarak_pulang_m: '',
        foto_pulang_url: '',
        device_id: deviceId,
        flag_anomali: anomalyFlags.length ? anomalyFlags.join('; ') : 'Normal',
        catatan: payload.catatan || ''
      });

      logAudit_(user.id, user.nama, 'CLOCK_IN', 'Absensi', 'Clock-In pukul ' + nowTime + ' (' + statusIn + '), jarak ' + (distanceMeters !== null ? distanceMeters + 'm' : '-'), payload.deviceInfo);
      return {
        success: true,
        message: 'Clock-In berhasil pada ' + nowTime + ' — Status: ' + statusIn
      };
    }

    if (!todayRec) {
      throw new Error('Anda belum melakukan Clock-In hari ini.');
    }

    if (action === 'break_start') {
      if (todayRec.jam_istirahat_mulai) throw new Error('Anda sudah memulai istirahat pada ' + todayRec.jam_istirahat_mulai + '.');
      if (todayRec.jam_pulang) throw new Error('Anda sudah melakukan Clock-Out hari ini.');
      updateRowById_('Absensi', todayRec.id, { jam_istirahat_mulai: nowTime });
      logAudit_(user.id, user.nama, 'BREAK_START', 'Absensi', 'Mulai istirahat pukul ' + nowTime, payload.deviceInfo);
      return { success: true, message: 'Istirahat dimulai pada ' + nowTime + '.' };
    }

    if (action === 'break_end') {
      if (!todayRec.jam_istirahat_mulai) throw new Error('Anda belum memulai istirahat.');
      if (todayRec.jam_istirahat_selesai) throw new Error('Istirahat sudah selesai pada ' + todayRec.jam_istirahat_selesai + '.');
      updateRowById_('Absensi', todayRec.id, { jam_istirahat_selesai: nowTime });
      logAudit_(user.id, user.nama, 'BREAK_END', 'Absensi', 'Selesai istirahat pukul ' + nowTime, payload.deviceInfo);
      return { success: true, message: 'Istirahat selesai pada ' + nowTime + '. Selamat bekerja kembali!' };
    }

    if (action === 'clock_out') {
      if (todayRec.jam_pulang) throw new Error('Anda sudah Clock-Out hari ini pada ' + todayRec.jam_pulang + '.');

      var selfieUrlOut = '';
      if (payload.selfieBase64) {
        selfieUrlOut = saveBase64ToDrive_(
          payload.selfieBase64,
          'OUT_' + user.nik + '_' + today + '_' + nowTime.replace(':', '') + '.jpg',
          'drive_selfie_folder_id',
          'Selfie_Absensi'
        );
      } else if (settings.enforce_selfie === 'true') {
        throw new Error('Foto selfie kamera wajib diambil saat Clock-Out.');
      }

      // Cek perpindahan lokasi mustahil antara masuk dan pulang
      if (todayRec.lat_masuk !== '' && todayRec.lng_masuk !== '' && lat !== null && lng !== null) {
        var deltaM = haversineMeters_(Number(todayRec.lat_masuk), Number(todayRec.lng_masuk), lat, lng);
        var elapsedM = Math.max(1, timeToMinutes_(nowTime) - timeToMinutes_(todayRec.jam_masuk));
        if (deltaM > 50000 && elapsedM < 30) {
          anomalyFlags.push('Anomali Perpindahan Lokasi (' + Math.round(deltaM / 1000) + 'km/' + elapsedM + 'm)');
        }
      }

      var inMins = timeToMinutes_(todayRec.jam_masuk);
      var outMins = timeToMinutes_(nowTime);
      if (outMins < inMins) outMins += 1440; // lintas hari

      var breakDur = 0;
      if (todayRec.jam_istirahat_mulai && todayRec.jam_istirahat_selesai) {
        breakDur = Math.max(0, timeToMinutes_(todayRec.jam_istirahat_selesai) - timeToMinutes_(todayRec.jam_istirahat_mulai));
      } else if (outMins - inMins > 300) {
        breakDur = Number(shift ? shift.istirahat_menit : 60);
      }
      var workDur = Math.max(0, (outMins - inMins) - breakDur);

      var shiftOutMins = timeToMinutes_(shift ? shift.jam_pulang : '17:00');
      if (shift && String(shift.lintas_hari).toUpperCase() === 'TRUE' && shiftOutMins < timeToMinutes_(shift.jam_masuk)) {
        shiftOutMins += 1440;
      }
      var earlyMins = outMins < shiftOutMins ? (shiftOutMins - outMins) : 0;

      var finalStatus = todayRec.status || 'Hadir Tepat Waktu';
      if (earlyMins > 0) {
        finalStatus = finalStatus === 'Terlambat' ? 'Terlambat & Pulang Cepat' : 'Pulang Cepat';
      }

      var existingFlag = todayRec.flag_anomali && todayRec.flag_anomali !== 'Normal' ? [todayRec.flag_anomali] : [];
      var mergedFlags = existingFlag.concat(anomalyFlags);
      var finalFlag = mergedFlags.length ? mergedFlags.join('; ') : 'Normal';

      var mergedNote = todayRec.catatan || '';
      if (payload.catatan) {
        mergedNote = mergedNote ? mergedNote + ' | Pulang: ' + payload.catatan : payload.catatan;
      }

      updateRowById_('Absensi', todayRec.id, {
        jam_pulang: nowTime,
        durasi_kerja_menit: workDur,
        menit_pulang_cepat: earlyMins,
        status: finalStatus,
        lat_pulang: lat !== null ? lat : '',
        lng_pulang: lng !== null ? lng : '',
        jarak_pulang_m: distanceMeters !== null ? distanceMeters : '',
        foto_pulang_url: selfieUrlOut,
        flag_anomali: finalFlag,
        catatan: mergedNote
      });

      logAudit_(user.id, user.nama, 'CLOCK_OUT', 'Absensi', 'Clock-Out pukul ' + nowTime + ' (' + finalStatus + '), durasi ' + workDur + ' menit', payload.deviceInfo);
      return {
        success: true,
        message: 'Clock-Out berhasil pada ' + nowTime + ' — Durasi kerja: ' + Math.floor(workDur / 60) + 'j ' + (workDur % 60) + 'm.'
      };
    }

    throw new Error('Aksi absensi tidak dikenal.');
  } finally {
    lock.releaseLock();
  }
}

/* ============================================================================
 * PENGAJUAN IZIN, SAKIT, CUTI & LEMBUR
 * ========================================================================== */

function submitRequest(token, payload) {
  var lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    var user = requireSession_(token);
    var jenis = String(payload.jenis || '').trim();
    var tglMulai = String(payload.tanggal_mulai || '').trim();
    var tglSelesai = String(payload.tanggal_selesai || tglMulai).trim();
    var alasan = String(payload.alasan || '').trim();
    var jamLembur = Number(payload.jam_lembur || 0);

    if (!jenis || !tglMulai || !alasan) {
      throw new Error('Jenis pengajuan, tanggal, dan alasan wajib diisi.');
    }
    if (tglSelesai < tglMulai) {
      throw new Error('Tanggal selesai tidak boleh lebih awal dari tanggal mulai.');
    }

    var d1 = new Date(tglMulai + 'T00:00:00');
    var d2 = new Date(tglSelesai + 'T00:00:00');
    var jumlahHari = jenis === 'Lembur' ? 0 : Math.round((d2 - d1) / 86400000) + 1;

    if (jenis === 'Cuti Tahunan' && jumlahHari > Number(user.kuota_cuti || 0)) {
      throw new Error('Sisa kuota cuti Anda (' + user.kuota_cuti + ' hari) tidak mencukupi untuk ' + jumlahHari + ' hari.');
    }
    if (jenis === 'Lembur' && jamLembur <= 0) {
      throw new Error('Jumlah jam lembur harus lebih dari 0.');
    }

    var lampiranUrl = '';
    if (payload.lampiranBase64) {
      var extName = String(payload.lampiranName || 'lampiran.jpg').replace(/[^a-zA-Z0-9._-]/g, '_');
      lampiranUrl = saveBase64ToDrive_(
        payload.lampiranBase64,
        'REQ_' + user.nik + '_' + tglMulai + '_' + extName,
        'drive_lampiran_folder_id',
        'Lampiran_Pengajuan'
      );
    }

    var reqId = nextId_('REQ', 'Pengajuan');
    var now = nowStr_();
    appendRowByObject_('Pengajuan', {
      id: reqId,
      karyawan_id: user.id,
      nik: user.nik,
      nama: user.nama,
      jenis: jenis,
      tanggal_mulai: tglMulai,
      tanggal_selesai: tglSelesai,
      jumlah_hari: jumlahHari,
      jam_lembur: jamLembur,
      alasan: alasan,
      lampiran_url: lampiranUrl,
      status: 'Pending',
      diproses_oleh: '',
      catatan_admin: '',
      created_at: now,
      updated_at: now
    });

    createNotification_(
      'ADMIN',
      'Pengajuan Baru: ' + jenis,
      user.nama + ' (' + user.nik + ') mengajukan ' + jenis + ' mulai ' + tglMulai + '.',
      'warning'
    );
    logAudit_(user.id, user.nama, 'AJUKAN_' + jenis.toUpperCase().replace(/\s+/g, '_'), 'Pengajuan', 'Pengajuan ' + reqId + ': ' + alasan, payload.deviceInfo);

    return { success: true, message: 'Pengajuan ' + jenis + ' berhasil dikirim dan menunggu persetujuan Admin/HRD.' };
  } finally {
    lock.releaseLock();
  }
}

function processRequest(token, requestId, decision, catatanAdmin) {
  var lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    var admin = requireAdmin_(token);
    if (decision !== 'Disetujui' && decision !== 'Ditolak') {
      throw new Error('Keputusan tidak valid.');
    }
    var reqs = sheetToObjects_('Pengajuan');
    var req = reqs.filter(function (r) { return r.id === requestId; })[0];
    if (!req) throw new Error('Data pengajuan tidak ditemukan.');
    if (req.status !== 'Pending') throw new Error('Pengajuan ini sudah diproses sebelumnya.');

    if (decision === 'Disetujui' && req.jenis === 'Cuti Tahunan') {
      var employees = sheetToObjects_('Karyawan');
      var emp = employees.filter(function (e) { return e.id === req.karyawan_id; })[0];
      if (!emp) throw new Error('Data karyawan pemohon tidak ditemukan.');
      var sisa = Number(emp.kuota_cuti || 0) - Number(req.jumlah_hari || 0);
      if (sisa < 0) throw new Error('Kuota cuti karyawan tidak mencukupi (tersisa ' + emp.kuota_cuti + ' hari).');
      updateRowById_('Karyawan', emp.id, { kuota_cuti: sisa });
    }

    updateRowById_('Pengajuan', requestId, {
      status: decision,
      diproses_oleh: admin.nama,
      catatan_admin: catatanAdmin || '',
      updated_at: nowStr_()
    });

    createNotification_(
      req.karyawan_id,
      'Pengajuan ' + req.jenis + ' ' + decision,
      'Pengajuan ' + req.jenis + ' (' + req.tanggal_mulai + ') telah ' + decision.toLowerCase() + ' oleh ' + admin.nama + (catatanAdmin ? '. Catatan: ' + catatanAdmin : '.'),
      decision === 'Disetujui' ? 'success' : 'danger'
    );
    logAudit_(admin.id, admin.nama, 'APPROVAL_' + decision.toUpperCase(), 'Pengajuan', req.id + ' (' + req.nama + ' - ' + req.jenis + ') -> ' + decision, 'WebApp');

    return { success: true, message: 'Pengajuan ' + req.id + ' berhasil ' + decision.toLowerCase() + '.' };
  } finally {
    lock.releaseLock();
  }
}

/* ============================================================================
 * MASTER DATA: KARYAWAN, CABANG, SHIFT, HARI LIBUR, PENGATURAN
 * ========================================================================== */

function saveEmployee(token, emp) {
  var lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    var admin = requireAdmin_(token);
    if (!emp.nik || !emp.nama || !emp.email) {
      throw new Error('NIK, Nama, dan Email wajib diisi.');
    }
    var employees = sheetToObjects_('Karyawan');
    var dup = employees.filter(function (e) {
      return e.id !== emp.id && (
        String(e.nik).toLowerCase() === String(emp.nik).trim().toLowerCase() ||
        String(e.email).toLowerCase() === String(emp.email).trim().toLowerCase()
      );
    })[0];
    if (dup) throw new Error('NIK atau Email sudah digunakan oleh karyawan lain (' + dup.nama + ').');

    if (emp.id) {
      var updates = {
        nik: String(emp.nik).trim(),
        nama: String(emp.nama).trim(),
        email: String(emp.email).trim(),
        telepon: String(emp.telepon || '').trim(),
        jabatan: String(emp.jabatan || '').trim(),
        divisi: String(emp.divisi || '').trim(),
        cabang_id: emp.cabang_id || 'CAB-01',
        shift_id: emp.shift_id || 'SHF-REG',
        status_kontrak: emp.status_kontrak || 'Tetap',
        role: emp.role || 'Karyawan',
        kuota_cuti: Number(emp.kuota_cuti !== undefined ? emp.kuota_cuti : 12),
        status_aktif: emp.status_aktif || 'Aktif'
      };
      if (emp.pin && String(emp.pin).trim().length >= 4) {
        updates.pin_hash = hashPin_(emp.pin);
      }
      updateRowById_('Karyawan', emp.id, updates);
      logAudit_(admin.id, admin.nama, 'UPDATE_KARYAWAN', 'Master Karyawan', 'Memperbarui profil ' + emp.nama + ' (' + emp.nik + ')', 'WebApp');
      return { success: true, message: 'Data karyawan ' + emp.nama + ' berhasil diperbarui.' };
    } else {
      var pinVal = emp.pin && String(emp.pin).trim().length >= 4 ? emp.pin : '123456';
      var newId = nextId_('EMP', 'Karyawan');
      appendRowByObject_('Karyawan', {
        id: newId,
        nik: String(emp.nik).trim(),
        nama: String(emp.nama).trim(),
        email: String(emp.email).trim(),
        telepon: String(emp.telepon || '').trim(),
        jabatan: String(emp.jabatan || '').trim(),
        divisi: String(emp.divisi || '').trim(),
        cabang_id: emp.cabang_id || 'CAB-01',
        shift_id: emp.shift_id || 'SHF-REG',
        status_kontrak: emp.status_kontrak || 'Tetap',
        role: emp.role || 'Karyawan',
        pin_hash: hashPin_(pinVal),
        kuota_cuti: Number(emp.kuota_cuti !== undefined ? emp.kuota_cuti : 12),
        device_id: '',
        foto_url: '',
        status_aktif: emp.status_aktif || 'Aktif',
        created_at: nowStr_()
      });
      logAudit_(admin.id, admin.nama, 'TAMBAH_KARYAWAN', 'Master Karyawan', 'Menambah karyawan baru ' + emp.nama + ' (' + emp.nik + ')', 'WebApp');
      return { success: true, message: 'Karyawan ' + emp.nama + ' berhasil ditambahkan (PIN awal: ' + pinVal + ').' };
    }
  } finally {
    lock.releaseLock();
  }
}

function resetEmployeeDevice(token, empId) {
  var admin = requireAdmin_(token);
  updateRowById_('Karyawan', empId, { device_id: '' });
  logAudit_(admin.id, admin.nama, 'RESET_DEVICE', 'Security', 'Reset Device Binding untuk karyawan ID ' + empId, 'WebApp');
  return { success: true, message: 'Device binding karyawan berhasil direset.' };
}

function saveBranch(token, branch) {
  var admin = requireAdmin_(token);
  if (!branch.nama_cabang || branch.latitude === '' || branch.longitude === '') {
    throw new Error('Nama cabang, latitude, dan longitude wajib diisi.');
  }
  if (branch.id) {
    updateRowById_('Cabang', branch.id, {
      nama_cabang: branch.nama_cabang,
      alamat: branch.alamat || '',
      latitude: Number(branch.latitude),
      longitude: Number(branch.longitude),
      radius_meter: Number(branch.radius_meter || 150),
      status_aktif: branch.status_aktif || 'Aktif'
    });
    logAudit_(admin.id, admin.nama, 'UPDATE_CABANG', 'Cabang', 'Memperbarui cabang ' + branch.nama_cabang, 'WebApp');
    return { success: true, message: 'Cabang ' + branch.nama_cabang + ' diperbarui.' };
  } else {
    var newId = nextId_('CAB', 'Cabang');
    appendRowByObject_('Cabang', {
      id: newId,
      nama_cabang: branch.nama_cabang,
      alamat: branch.alamat || '',
      latitude: Number(branch.latitude),
      longitude: Number(branch.longitude),
      radius_meter: Number(branch.radius_meter || 150),
      status_aktif: branch.status_aktif || 'Aktif'
    });
    logAudit_(admin.id, admin.nama, 'TAMBAH_CABANG', 'Cabang', 'Menambah cabang ' + branch.nama_cabang, 'WebApp');
    return { success: true, message: 'Cabang baru berhasil ditambahkan.' };
  }
}

function deleteBranch(token, branchId) {
  var admin = requireAdmin_(token);
  deleteRowById_('Cabang', branchId);
  logAudit_(admin.id, admin.nama, 'HAPUS_CABANG', 'Cabang', 'Menghapus cabang ' + branchId, 'WebApp');
  return { success: true, message: 'Cabang berhasil dihapus.' };
}

function saveShift(token, shift) {
  var admin = requireAdmin_(token);
  if (!shift.nama_shift || !shift.jam_masuk || !shift.jam_pulang) {
    throw new Error('Nama shift, jam masuk, dan jam pulang wajib diisi.');
  }
  if (shift.id) {
    updateRowById_('Shift', shift.id, {
      nama_shift: shift.nama_shift,
      jam_masuk: shift.jam_masuk,
      jam_pulang: shift.jam_pulang,
      toleransi_menit: Number(shift.toleransi_menit || 15),
      istirahat_menit: Number(shift.istirahat_menit || 60),
      lintas_hari: shift.lintas_hari ? 'TRUE' : 'FALSE',
      status_aktif: shift.status_aktif || 'Aktif'
    });
    logAudit_(admin.id, admin.nama, 'UPDATE_SHIFT', 'Jadwal & Shift', 'Memperbarui shift ' + shift.nama_shift, 'WebApp');
    return { success: true, message: 'Shift ' + shift.nama_shift + ' diperbarui.' };
  } else {
    var newId = nextId_('SHF', 'Shift');
    appendRowByObject_('Shift', {
      id: newId,
      nama_shift: shift.nama_shift,
      jam_masuk: shift.jam_masuk,
      jam_pulang: shift.jam_pulang,
      toleransi_menit: Number(shift.toleransi_menit || 15),
      istirahat_menit: Number(shift.istirahat_menit || 60),
      lintas_hari: shift.lintas_hari ? 'TRUE' : 'FALSE',
      status_aktif: 'Aktif'
    });
    logAudit_(admin.id, admin.nama, 'TAMBAH_SHIFT', 'Jadwal & Shift', 'Menambah shift ' + shift.nama_shift, 'WebApp');
    return { success: true, message: 'Shift baru berhasil ditambahkan.' };
  }
}

function assignBulkShift(token, targetType, targetValue, shiftId) {
  var admin = requireAdmin_(token);
  var employees = sheetToObjects_('Karyawan');
  var count = 0;
  employees.forEach(function (e) {
    if (
      (targetType === 'divisi' && e.divisi === targetValue) ||
      (targetType === 'cabang' && e.cabang_id === targetValue) ||
      (targetType === 'karyawan' && e.id === targetValue)
    ) {
      updateRowById_('Karyawan', e.id, { shift_id: shiftId });
      count++;
    }
  });
  logAudit_(admin.id, admin.nama, 'ASSIGN_SHIFT', 'Jadwal & Shift', 'Menugaskan shift ' + shiftId + ' ke ' + count + ' karyawan (' + targetType + ': ' + targetValue + ')', 'WebApp');
  return { success: true, message: 'Shift berhasil diterapkan ke ' + count + ' karyawan.' };
}

function saveHoliday(token, holiday) {
  var admin = requireAdmin_(token);
  if (!holiday.tanggal || !holiday.nama_libur) {
    throw new Error('Tanggal dan nama hari libur wajib diisi.');
  }
  var newId = nextId_('LIB', 'Hari_Libur');
  appendRowByObject_('Hari_Libur', {
    id: newId,
    tanggal: holiday.tanggal,
    nama_libur: holiday.nama_libur,
    keterangan: holiday.keterangan || 'Libur Nasional'
  });
  logAudit_(admin.id, admin.nama, 'TAMBAH_LIBUR', 'Jadwal & Shift', 'Menambah hari libur ' + holiday.tanggal + ' - ' + holiday.nama_libur, 'WebApp');
  return { success: true, message: 'Hari libur berhasil ditambahkan.' };
}

function deleteHoliday(token, holidayId) {
  var admin = requireAdmin_(token);
  deleteRowById_('Hari_Libur', holidayId);
  logAudit_(admin.id, admin.nama, 'HAPUS_LIBUR', 'Jadwal & Shift', 'Menghapus hari libur ' + holidayId, 'WebApp');
  return { success: true, message: 'Hari libur berhasil dihapus.' };
}

function saveSettings(token, updates) {
  var admin = requireAdmin_(token);
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName('Pengaturan');
  var values = sheet.getDataRange().getValues();
  for (var key in updates) {
    if (!updates.hasOwnProperty(key)) continue;
    var found = false;
    for (var r = 1; r < values.length; r++) {
      if (String(values[r][0]) === key) {
        sheet.getRange(r + 1, 2).setValue(String(updates[key]));
        found = true;
        break;
      }
    }
    if (!found) {
      sheet.appendRow([key, String(updates[key]), 'Pengaturan aplikasi']);
    }
  }
  logAudit_(admin.id, admin.nama, 'UPDATE_SETTINGS', 'Pengaturan', 'Memperbarui konfigurasi sistem & keamanan', 'WebApp');
  return { success: true, message: 'Pengaturan sistem berhasil disimpan.' };
}

function markNotificationsRead(token) {
  var user = requireSession_(token);
  var isAdmin = String(user.role).toLowerCase() === 'admin';
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName('Notifikasi');
  if (!sheet || sheet.getLastRow() <= 1) return { success: true };
  var values = sheet.getDataRange().getValues();
  for (var r = 1; r < values.length; r++) {
    var target = String(values[r][1]);
    if (target === user.id || (isAdmin && target === 'ADMIN')) {
      sheet.getRange(r + 1, 6).setValue('TRUE');
    }
  }
  return { success: true };
}

/* ============================================================================
 * ANALITIK, REKAPITULASI BULANAN & EKSPOR PDF
 * ========================================================================== */

function getMonthlyReport(token, monthStr, divisiFilter) {
  var user = requireSession_(token);
  var isAdmin = String(user.role).toLowerCase() === 'admin';
  var month = monthStr || todayStr_().slice(0, 7);

  var employees = sheetToObjects_('Karyawan').filter(function (e) {
    if (String(e.status_aktif).toLowerCase() !== 'aktif') return false;
    if (!isAdmin && e.id !== user.id) return false;
    if (divisiFilter && divisiFilter !== 'ALL' && e.divisi !== divisiFilter) return false;
    return true;
  });

  var attendance = sheetToObjects_('Absensi').filter(function (a) {
    return String(a.tanggal).indexOf(month) === 0;
  });
  var requests = sheetToObjects_('Pengajuan').filter(function (r) {
    return r.status === 'Disetujui' && (
      String(r.tanggal_mulai).indexOf(month) === 0 ||
      String(r.tanggal_selesai).indexOf(month) === 0
    );
  });

  // Hitung hari kerja berjalan pada bulan tsb (Senin-Jumat s/d akhir bulan atau hari ini)
  var parts = month.split('-');
  var yr = parseInt(parts[0], 10);
  var mo = parseInt(parts[1], 10) - 1;
  var daysInMonth = new Date(yr, mo + 1, 0).getDate();
  var workingDays = 0;
  var holidaysMap = {};
  sheetToObjects_('Hari_Libur').forEach(function (h) { holidaysMap[h.tanggal] = true; });
  for (var d = 1; d <= daysInMonth; d++) {
    var dt = new Date(yr, mo, d);
    var dow = dt.getDay();
    var ds = month + '-' + String(d).padStart(2, '0');
    if (dow !== 0 && dow !== 6 && !holidaysMap[ds]) workingDays++;
  }
  if (workingDays === 0) workingDays = 22;

  var rows = employees.map(function (emp) {
    var empAbs = attendance.filter(function (a) { return a.karyawan_id === emp.id; });
    var empReq = requests.filter(function (r) { return r.karyawan_id === emp.id; });

    var hadirTepat = 0;
    var terlambatCount = 0;
    var totalLateMins = 0;
    var pulangCepatCount = 0;
    var totalWorkMins = 0;

    empAbs.forEach(function (a) {
      if (a.status === 'Hadir Tepat Waktu') hadirTepat++;
      if (String(a.status).indexOf('Terlambat') !== -1) terlambatCount++;
      if (String(a.status).indexOf('Pulang Cepat') !== -1) pulangCepatCount++;
      totalLateMins += Number(a.menit_terlambat || 0);
      totalWorkMins += Number(a.durasi_kerja_menit || 0);
    });

    var izinCutiHari = 0;
    var lemburJam = 0;
    empReq.forEach(function (r) {
      if (r.jenis === 'Lembur') lemburJam += Number(r.jam_lembur || 0);
      else izinCutiHari += Number(r.jumlah_hari || 0);
    });

    var totalHadir = empAbs.length;
    var pct = Math.min(100, Math.round(((totalHadir + izinCutiHari) / workingDays) * 100));

    return {
      karyawan_id: emp.id,
      nik: emp.nik,
      nama: emp.nama,
      jabatan: emp.jabatan,
      divisi: emp.divisi,
      hari_kerja: workingDays,
      total_hadir: totalHadir,
      hadir_tepat: hadirTepat,
      terlambat_kali: terlambatCount,
      total_menit_terlambat: totalLateMins,
      pulang_cepat_kali: pulangCepatCount,
      izin_sakit_cuti_hari: izinCutiHari,
      total_jam_kerja: Math.round((totalWorkMins / 60) * 10) / 10,
      total_jam_lembur: Math.round(lemburJam * 10) / 10,
      persentase_kehadiran: pct
    };
  });

  // Breakdown harian untuk grafik tren
  var dailyMap = {};
  attendance.forEach(function (a) {
    if (!dailyMap[a.tanggal]) {
      dailyMap[a.tanggal] = { tanggal: a.tanggal, tepat: 0, terlambat: 0, pulang_cepat: 0 };
    }
    if (a.status === 'Hadir Tepat Waktu') dailyMap[a.tanggal].tepat++;
    else if (String(a.status).indexOf('Terlambat') !== -1) dailyMap[a.tanggal].terlambat++;
    else dailyMap[a.tanggal].pulang_cepat++;
  });
  var dailyTrend = Object.keys(dailyMap).sort().map(function (k) { return dailyMap[k]; });

  // Breakdown per divisi untuk grafik analitik
  var divMap = {};
  rows.forEach(function (r) {
    if (!divMap[r.divisi]) divMap[r.divisi] = { divisi: r.divisi, sumPct: 0, count: 0, totalLembur: 0 };
    divMap[r.divisi].sumPct += r.persentase_kehadiran;
    divMap[r.divisi].count++;
    divMap[r.divisi].totalLembur += r.total_jam_lembur;
  });
  var divisionSummary = Object.keys(divMap).map(function (k) {
    return {
      divisi: k,
      avg_kehadiran: Math.round(divMap[k].sumPct / divMap[k].count),
      total_lembur: divMap[k].totalLembur
    };
  });

  return {
    success: true,
    month: month,
    workingDays: workingDays,
    rows: rows,
    dailyTrend: dailyTrend,
    divisionSummary: divisionSummary
  };
}

function exportMonthlyReportPdf(token, monthStr, divisiFilter) {
  var user = requireSession_(token);
  var report = getMonthlyReport(token, monthStr, divisiFilter);
  var settings = getSettingsMap_();
  var company = settings.company_name || 'PT HadirPro Digital Nusantara';

  var trs = report.rows.map(function (r, idx) {
    return (
      '<tr>' +
      '<td>' + (idx + 1) + '</td>' +
      '<td>' + r.nik + '</td>' +
      '<td><strong>' + r.nama + '</strong><br><span style="color:#6b7280;font-size:10px">' + r.jabatan + '</span></td>' +
      '<td>' + r.divisi + '</td>' +
      '<td style="text-align:center">' + r.total_hadir + ' / ' + r.hari_kerja + '</td>' +
      '<td style="text-align:center">' + r.hadir_tepat + '</td>' +
      '<td style="text-align:center">' + r.terlambat_kali + 'x (' + r.total_menit_terlambat + 'm)</td>' +
      '<td style="text-align:center">' + r.izin_sakit_cuti_hari + ' hr</td>' +
      '<td style="text-align:center">' + r.total_jam_kerja + ' j</td>' +
      '<td style="text-align:center">' + r.total_jam_lembur + ' j</td>' +
      '<td style="text-align:center"><strong>' + r.persentase_kehadiran + '%</strong></td>' +
      '</tr>'
    );
  }).join('');

  var html =
    '<!DOCTYPE html><html><head><meta charset="utf-8"><style>' +
    'body{font-family:Arial,Helvetica,sans-serif;font-size:11px;color:#111827;padding:20px;}' +
    '.hdr{border-bottom:2px solid #10b981;padding-bottom:10px;margin-bottom:14px;}' +
    'h1{margin:0;font-size:18px;color:#065f46;}' +
    '.meta{color:#4b5563;font-size:11px;margin-top:4px;}' +
    'table{width:100%;border-collapse:collapse;margin-top:10px;}' +
    'th{background:#111827;color:#34d399;padding:7px 6px;text-align:left;font-size:10px;border:1px solid #1f2937;}' +
    'td{padding:6px;border:1px solid #d1d5db;vertical-align:top;}' +
    'tr:nth-child(even){background:#f9fafb;}' +
    '.foot{margin-top:18px;font-size:10px;color:#6b7280;text-align:right;}' +
    '</style></head><body>' +
    '<div class="hdr"><div><h1>' + company + ' — Rekap Absensi & Payroll</h1>' +
    '<div class="meta">Periode: <strong>' + report.month + '</strong> | Divisi: <strong>' + (divisiFilter || 'Semua') + '</strong> | Dicetak oleh: ' + user.nama + ' (' + nowStr_() + ')</div></div></div>' +
    '<table><thead><tr>' +
    '<th>No</th><th>NIK</th><th>Karyawan</th><th>Divisi</th><th>Hadir</th><th>Tepat</th><th>Terlambat</th><th>Izin/Cuti</th><th>Jam Kerja</th><th>Lembur</th><th>% Hadir</th>' +
    '</tr></thead><tbody>' + (trs || '<tr><td colspan="11" style="text-align:center">Tidak ada data pada periode ini.</td></tr>') + '</tbody></table>' +
    '<div class="foot">Dokumen ini dihasilkan otomatis oleh sistem HadirPro.</div></body></html>';

  var pdfBlob = Utilities.newBlob(html, 'text/html', 'report.html').getAs('application/pdf');
  var base64 = Utilities.base64Encode(pdfBlob.getBytes());
  var filename = 'Rekap_Absensi_HadirPro_' + report.month + '.pdf';
  logAudit_(user.id, user.nama, 'EXPORT_PDF', 'Laporan', 'Ekspor PDF periode ' + report.month, 'WebApp');

  return {
    success: true,
    filename: filename,
    mimeType: 'application/pdf',
    base64: base64
  };
}
