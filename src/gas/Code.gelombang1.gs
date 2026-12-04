/**
 * ============================================================================
 * SISTEM ADMINISTRASI SEKOLAH - SMP NURUL ABROR AL-ROBBANIYIN
 * Google Apps Script Backend (Code.gs) - Tahap 1 + Integrasi Presensi Guru
 * ============================================================================
 * Fitur Tahap 1:
 * 1. Setup otomatis & penataan aman DATABASE 03-12-2026 -> sheet "Siswa" rapi
 * 2. Login Akun Google (Session.getActiveUser) + cadangan Email & PIN aman
 * 3. Kontrol Peran: Admin/TU, Kepala Sekolah, Guru, Operator Kesiswaan
 * 4. CRUD Generik berbasis nama judul kolom, LockService, & Log_Aktivitas
 * 5. Manajemen Siswa, Impor Excel/CSV, Absensi Harian Kelas, Rekap Bulanan
 * 6. Kompatibel penuh dengan Presensi Guru (Presensi_Guru_dengan_Mapel_SMP_NAA 02)
 *
 * Cara Deploy Web App:
 * - Klik Terapkan (Deploy) > Deployment baru > Aplikasi Web
 * - Jalankan sebagai: Saya (Me) [atau User accessing jika 100% Google Workspace]
 * - Yang memiliki akses: Siapa saja yang memiliki Akun Google / Siapa saja (Anyone)
 * - Saat update kode: Kelola Deployment > Edit > Versi Baru (agar URL tetap sama)
 * ============================================================================
 */

var SHEET_NAMES_TAHAP_1 = {
  LEGACY_SISWA: 'DATABASE 03-12-2026',
  SISWA: 'Siswa',
  PENGGUNA: 'Pengguna',
  GURU_STAF: 'Guru_Staf',
  KELAS: 'Kelas',
  TAHUN_AJARAN: 'Tahun_Ajaran',
  ABSENSI_SISWA: 'Absensi_Siswa',
  ABSENSI_GURU: 'Absensi_Guru',
  LOG_AKTIVITAS: 'Log_Aktivitas'
};

var ROLES_ADMIN = {
  ADMIN: 'Admin/TU',
  KEPSEK: 'Kepala Sekolah',
  GURU: 'Guru',
  KESISWAAN: 'Operator Kesiswaan'
};

var HEADERS_TAHAP_1 = {
  Pengguna: [
    'ID_Pengguna', 'Email_Google', 'Nama_Lengkap', 'Peran',
    'Kelas_Diampu', 'Mapel_Diampu', 'Status_Aktif', 'Terakhir_Login'
  ],
  Siswa: [
    'NO_Induk', 'NISN', 'Nama_Lengkap', 'JK', 'Tempat_Lahir', 'Tanggal_Lahir',
    'Kelas_Saat_Ini', 'Status_Siswa', 'Tahun_Masuk', 'Nama_Wali', 'Kontak_Wali',
    'Alamat_Ringkas', 'Divisi', 'NIK', 'NO_KK', 'Nama_Ayah', 'Nama_Ibu',
    'Asal_Sekolah', 'Tanggal_Mutasi', 'Sekolah_Tujuan', 'Tahun_Lulus',
    'URL_Foto', 'Diperbarui_Pada'
  ],
  Guru_Staf: [
    'ID_Guru', 'Kode_Guru', 'Nama_Lengkap', 'Jabatan', 'Peran_Presensi',
    'Mapel_Utama', 'No_HP', 'Email_Google', 'Status_Aktif'
  ],
  Kelas: [
    'ID_Kelas', 'Nama_Kelas', 'Tingkat', 'Kategori_Rombel',
    'Wali_Kelas', 'Kapasitas', 'Tahun_Ajaran', 'Status_Aktif'
  ],
  Tahun_Ajaran: [
    'ID_TA', 'Tahun_Ajaran', 'Semester', 'Tanggal_Mulai', 'Tanggal_Selesai', 'Status'
  ],
  Absensi_Siswa: [
    'ID_Absensi', 'Tanggal', 'Bulan', 'Tahun_Ajaran', 'Semester', 'Kelas',
    'NO_Induk', 'Nama_Siswa', 'Status_Kehadiran', 'Keterangan',
    'Dicatat_Oleh', 'Diperbarui_Pada'
  ],
  Absensi_Guru: [
    'ID', 'Timestamp', 'Tanggal', 'Hari', 'Nama', 'Jabatan',
    'Mapel_Diampu', 'Jam_Datang', 'Status', 'Keterangan'
  ],
  Log_Aktivitas: [
    'ID_Log', 'Waktu', 'Email_Pengguna', 'Nama_Pengguna', 'Peran',
    'Aksi', 'Target_Sheet', 'ID_Data', 'Ringkasan_Perubahan'
  ]
};

/**
 * ============================================================================
 * 1. ENTRY POINT WEB APP (doGet & doPost)
 * - doGet: Tetap melayani JSON Presensi Guru yang sudah berjalan (TIDAK mengekspos data siswa)
 * - doPost (action: portal_*): API aman bertoken untuk Web Statis GitHub / React
 * ============================================================================
 */
function doGet(e) {
  var params = (e && e.parameter) ? e.parameter : {};
  var action = params.action ? String(params.action).trim() : '';

  if (action === 'ping') {
    return createJsonResponse({
      status: 'success',
      app: 'Sistem Administrasi SMP Nurul Abror Al-Robbaniyin',
      mode: 'github-static-hybrid'
    });
  }

  var ss = SpreadsheetApp.getActiveSpreadsheet();
  ensureSheets(ss);

  if (action === 'master') {
    return createJsonResponse({ status: 'success', master: getMasterData(ss) });
  } else if (action === 'logs') {
    return createJsonResponse({ status: 'success', logs: getLogData(ss) });
  } else if (action === 'getLogsByDate') {
    var targetDate = params.tanggal ? String(params.tanggal) : '';
    var allLogs = getLogData(ss);
    if (targetDate) {
      allLogs = allLogs.filter(function(l) { return l.tanggal === targetDate; });
    }
    return createJsonResponse({ status: 'success', logs: allLogs });
  } else if (action === 'cuti') {
    return createJsonResponse({ status: 'success', cuti: getCutiData(ss) });
  } else if (action === 'sp') {
    return createJsonResponse({ status: 'success', sp: getSpData(ss) });
  } else if (action === 'kegiatan') {
    return createJsonResponse({
      status: 'success',
      kegiatanPanitia: getKegiatanPanitiaData(ss),
      kegiatanJadwal: getKegiatanJadwalData(ss),
      kegiatanLogs: getKegiatanLogsData(ss)
    });
  } else if (action === 'getJadwal') {
    var jResult = getJadwalData(ss);
    return createJsonResponse({
      status: 'success',
      rows: jResult.rows,
      jadwal: jResult.rows,
      jadwalAktif: jResult.jadwalAktif,
      terms: jResult.terms
    });
  } else if (action === 'previewWaReminder') {
    var remPreview = buildWaReminder0830Data(ss, '');
    return createJsonResponse({
      status: 'success',
      waGatewayStatus: getWaGatewayStatus(ss),
      reminder: remPreview
    });
  } else {
    var jAll = getJadwalData(ss);
    return createJsonResponse({
      status: 'success',
      master: getMasterData(ss),
      logs: getLogData(ss),
      cuti: getCutiData(ss),
      sp: getSpData(ss),
      kegiatanPanitia: getKegiatanPanitiaData(ss),
      kegiatanJadwal: getKegiatanJadwalData(ss),
      kegiatanLogs: getKegiatanLogsData(ss),
      settings: getSettingsData(ss),
      waGatewayStatus: getWaGatewayStatus(ss),
      jadwal: jAll.rows,
      jadwalAktif: jAll.jadwalAktif,
      terms: jAll.terms
    });
  }
}

/**
 * Jalankan fungsi ini SEKALI di editor Apps Script (tombol Run/Jalankan).
 * Aman dijalankan berulang kali: TIDAK menghapus data lama di DATABASE 03-12-2026
 * maupun Presensi_Guru_dengan_Mapel_SMP_NAA 02.
 */
function setupTahap1() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) {
    throw new Error('Spreadsheet aktif tidak ditemukan. Buka Apps Script melalui Google Sheets: Ekstensi > Apps Script.');
  }
  return setupTahap1Internal_(ss, true);
}

function setupTahap1Internal_(ss, allowEditorUnlock) {
  var lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    ensureTahap1Sheets_(ss);
    seedDefaultTahunAjaran_(ss);
    seedInitialAdminUser_(ss);
    syncGuruStafFromMaster_(ss);

    var cache = CacheService.getScriptCache();
    var unlockActive = Boolean(allowEditorUnlock && cache.get('EDITOR_SETUP_UNLOCK'));
    if (unlockActive) {
      // Satu kali pakai: langsung hapus tanda buka kunci agar Setup otomatis terkunci kembali
      cache.remove('EDITOR_SETUP_UNLOCK');
    }

    var migrasiHasil = migrasiRapikanSiswaInternal_(ss, unlockActive);
    var cleanupHasil = bersihkanKelasNonAktifDiSheets_(ss);
    seedKelasFromStudents_(ss);

    var actorEmail = getGoogleUserEmailSafe_() || getEffectiveEmailSafe_() || 'setup-manual';
    var ringkasanSetup = migrasiHasil.locked
      ? 'Setup dikunci untuk sheet Siswa (sudah ada ' + migrasiHasil.total + ' baris, tidak ditimpa).' +
        ((cleanupHasil.fixedSiswa > 0 || cleanupHasil.removedFakeClasses > 0)
          ? ' Perbaikan non-kelas: ' + cleanupHasil.fixedSiswa + ' siswa, ' + cleanupHasil.removedFakeClasses + ' kelas palsu dihapus.'
          : '')
      : (unlockActive ? '[DARI BUKA KUNCI EDITOR] ' : '') +
        'Penataan siswa: ' + migrasiHasil.inserted + ' baru ditambahkan, ' + migrasiHasil.skippedExisting + ' sudah ada (tidak ditimpa).';

    writeActivityLog_(ss, {
      email: actorEmail,
      nama: 'Setup Sistem',
      peran: ROLES_ADMIN.ADMIN,
      aksi: 'SETUP_TAHAP_1',
      targetSheet: 'Semua Sheet Tahap 1',
      idData: 'SETUP-1',
      ringkasan: ringkasanSetup
    });

    Logger.log('=== SETUP TAHAP 1 SELESAI ===');
    Logger.log(ringkasanSetup);
    return {
      status: 'success',
      message: migrasiHasil.locked
        ? 'Setup selesai: sheet Siswa sudah berisi ' + migrasiHasil.total + ' data (dikunci dari penimpaan DATABASE lama).' +
          ((cleanupHasil.fixedSiswa > 0 || cleanupHasil.removedFakeClasses > 0)
            ? ' Dirapikan: ' + cleanupHasil.fixedSiswa + ' status non-kelas & ' + cleanupHasil.removedFakeClasses + ' nama kelas bukan kelas aktif dihapus.'
            : '')
        : 'Setup Tahap 1 selesai. ' + migrasiHasil.inserted + ' siswa baru ditambahkan; total ' + migrasiHasil.total + ' data siswa rapi tersedia di sheet Siswa.',
      migrasi: migrasiHasil,
      cleanup: cleanupHasil
    };
  } finally {
    lock.releaseLock();
  }
}

/**
 * KHUSUS ADMIN & HANYA LEWAT EDITOR APPS SCRIPT (tidak ada jalur dari web/doPost):
 * Jalankan fungsi ini jika Admin sengaja ingin membuka kunci Setup 1x (berlaku 10 menit)
 * untuk menyusul menambahkan NO_Induk baru dari DATABASE 03-12-2026 tanpa menimpa data yang sudah ada.
 */
function bukaKunciSetupDariEditor() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) throw new Error('Spreadsheet aktif tidak ditemukan.');
  ensureTahap1Sheets_(ss);

  var activeEmail = getGoogleUserEmailSafe_();
  if (activeEmail) {
    var u = findUserByEmail_(ss, activeEmail);
    if (u && u.peran !== ROLES_ADMIN.ADMIN) {
      throw new Error('Ditolak: hanya Admin/TU yang boleh membuka kunci Setup.');
    }
  }

  CacheService.getScriptCache().put('EDITOR_SETUP_UNLOCK', '1', 600); // 10 menit, 1x pakai
  var actor = activeEmail || getEffectiveEmailSafe_() || 'admin-editor';
  writeActivityLog_(ss, {
    email: actor,
    nama: 'Admin Editor Apps Script',
    peran: ROLES_ADMIN.ADMIN,
    aksi: 'BUKA_KUNCI_SETUP',
    targetSheet: SHEET_NAMES_TAHAP_1.SISWA,
    idData: 'SETUP-UNLOCK',
    ringkasan: 'Admin membuka kunci Setup 1x via editor Apps Script (berlaku 10 menit, hanya menambah siswa yang belum ada).'
  });
  Logger.log('Kunci Setup dibuka untuk 1x pemakaian (berlaku 10 menit). Silakan jalankan setupTahap1() sekarang.');
  return { status: 'unlocked', expiresInSeconds: 600 };
}

function kunciKembaliSetupDariEditor() {
  CacheService.getScriptCache().remove('EDITOR_SETUP_UNLOCK');
  Logger.log('Kunci Setup dipastikan terkunci kembali.');
  return { status: 'locked' };
}

function perbaikiKelasNonAktif() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) {
    throw new Error('Spreadsheet aktif tidak ditemukan. Buka Apps Script melalui Google Sheets: Ekstensi > Apps Script.');
  }
  ensureTahap1Sheets_(ss);
  var res = bersihkanKelasNonAktifDiSheets_(ss);
  seedKelasFromStudents_(ss);
  Logger.log('Perbaikan kelas non-aktif selesai: ' + JSON.stringify(res));
  return res;
}

/**
 * Alias kompatibel untuk setupDanCekDatabase lama
 */
function setupDanCekDatabase() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) {
    throw new Error('Spreadsheet aktif tidak ditemukan. Buka Apps Script melalui Google Sheet: Ekstensi > Apps Script.');
  }
  ensureSheets(ss);
  var setupRes = setupTahap1();
  var cutiList = getCutiData(ss);
  var spList = getSpData(ss);
  var logList = getLogData(ss);
  return {
    spreadsheet: ss.getName(),
    logsCount: logList.length,
    cutiCount: cutiList.length,
    spCount: spList.length,
    tahap1: setupRes
  };
}

/**
 * ============================================================================
 * 2. AUTENTIKASI AKUN GOOGLE & KONTROL PERAN
 * ============================================================================
 */
function getGoogleUserEmailSafe_() {
  try {
    var active = Session.getActiveUser().getEmail();
    return active ? String(active).trim().toLowerCase() : '';
  } catch (e) {
    return '';
  }
}

function getEffectiveEmailSafe_() {
  try {
    var eff = Session.getEffectiveUser().getEmail();
    return eff ? String(eff).trim().toLowerCase() : '';
  } catch (e) {
    return '';
  }
}

function findUserByEmail_(ss, email) {
  if (!email) return null;
  var sh = ss.getSheetByName(SHEET_NAMES_TAHAP_1.PENGGUNA);
  if (!sh || sh.getLastRow() <= 1) return null;
  var table = readTableAsObjects_(sh);
  var target = String(email).trim().toLowerCase();
  for (var i = 0; i < table.rows.length; i++) {
    var row = table.rows[i];
    if (String(row.Email_Google || '').trim().toLowerCase() === target) {
      return {
        id: String(row.ID_Pengguna || ''),
        email: target,
        nama: String(row.Nama_Lengkap || target),
        peran: String(row.Peran || ROLES_ADMIN.GURU),
        kelasDiampu: String(row.Kelas_Diampu || '').trim(),
        mapelDiampu: String(row.Mapel_Diampu || '').trim(),
        statusAktif: String(row.Status_Aktif || 'Aktif').trim()
      };
    }
  }
  return null;
}

function resolvePortalToken_(ss, sessionToken) {
  ensureTahap1Sheets_(ss);
  var cleanToken = String(sessionToken || '').trim();
  if (!cleanToken) {
    throw new Error('AUTH_REQUIRED: Sesi login tidak ditemukan. Silakan masuk dengan Email dan PIN.');
  }
  var cache = CacheService.getScriptCache();
  var cached = cache.get('SESS_' + cleanToken);
  if (!cached) {
    throw new Error('AUTH_REQUIRED: Sesi berakhir (6 jam). Silakan masuk kembali.');
  }
  try {
    var parsed = JSON.parse(cached);
    var freshUser = findUserByEmail_(ss, parsed.email);
    if (!freshUser) {
      throw new Error('Akun pengguna tidak ditemukan di sheet Pengguna.');
    }
    if (freshUser.statusAktif.toLowerCase() !== 'aktif') {
      throw new Error('Akun Anda sedang dinonaktifkan oleh Admin/TU.');
    }
    return freshUser;
  } catch (err) {
    if (err && err.message) throw err;
    throw new Error('AUTH_REQUIRED: Token sesi tidak valid. Silakan masuk kembali.');
  }
}

function resolveAuthSession_(ss, sessionToken) {
  ensureTahap1Sheets_(ss);
  if (sessionToken) {
    return resolvePortalToken_(ss, sessionToken);
  }
  var googleEmail = getGoogleUserEmailSafe_();
  if (googleEmail) {
    var userFromGoogle = findUserByEmail_(ss, googleEmail);
    if (!userFromGoogle) {
      throw new Error('Akun Google "' + googleEmail + '" belum terdaftar di sheet Pengguna. Hubungi Admin/TU.');
    }
    if (userFromGoogle.statusAktif.toLowerCase() !== 'aktif') {
      throw new Error('Akun Anda sedang dinonaktifkan oleh Admin/TU.');
    }
    return userFromGoogle;
  }
  throw new Error('AUTH_REQUIRED: Sesi berakhir atau akun belum masuk. Silakan login terlebih dahulu.');
}

function requireRole_(user, allowedRoles) {
  if (!user || !user.peran) {
    throw new Error('Akses ditolak: identitas pengguna tidak valid.');
  }
  if (allowedRoles.indexOf(user.peran) === -1) {
    throw new Error('Akses ditolak: peran "' + user.peran + '" tidak memiliki izin untuk aksi ini.');
  }
}

function getAllowedClassesForUser_(user) {
  if (!user) return [];
  // Hanya peran non-Guru (Admin/TU, Operator Kesiswaan, Kepala Sekolah) yang boleh mengakses SEMUA kelas
  if (user.peran !== ROLES_ADMIN.GURU) return null;
  var raw = String(user.kelasDiampu || '').trim();
  // Untuk Guru: kosong, '-', '*', atau 'SEMUA' diperlakukan sebagai daftar kosong [] (tanpa akses kelas)
  if (!raw || raw === '-' || raw.toUpperCase() === 'SEMUA' || raw === '*') {
    return [];
  }
  return raw.split(/[;,|]+/).map(function(c) {
    return normalizeActiveClassName_(c) || c.trim().toUpperCase();
  }).filter(function(c) {
    return isActiveClassName_(c);
  });
}

function apiGetSessionInfo(sessionToken) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  ensureTahap1Sheets_(ss);
  var googleEmail = getGoogleUserEmailSafe_();

  if (googleEmail) {
    var u = findUserByEmail_(ss, googleEmail);
    if (!u) {
      return {
        authenticated: false,
        needsRegistration: true,
        googleEmail: googleEmail,
        message: 'Email Google Anda (' + googleEmail + ') belum terdaftar di sheet Pengguna. Hubungi Admin/TU untuk mendaftarkan peran Anda.'
      };
    }
    if (u.statusAktif.toLowerCase() !== 'aktif') {
      return {
        authenticated: false,
        needsRegistration: true,
        googleEmail: googleEmail,
        message: 'Akun (' + googleEmail + ') berstatus Nonaktif.'
      };
    }
    updateLastLogin_(ss, u.email);
    return {
      authenticated: true,
      authMethod: 'google_session',
      sessionToken: '',
      user: u
    };
  }

  if (sessionToken) {
    try {
      var u2 = resolveAuthSession_(ss, sessionToken);
      return {
        authenticated: true,
        authMethod: 'pin_session',
        sessionToken: sessionToken,
        user: u2
      };
    } catch (e) {}
  }

  return {
    authenticated: false,
    needsLogin: true,
    googleEmail: '',
    message: 'Silakan masuk menggunakan Email terdaftar dan PIN Akses Sekolah.'
  };
}

function clearLoginLockForEmail_(cache, targetEmail) {
  var clean = String(targetEmail || '').trim().toLowerCase();
  if (!clean) return;
  cache.remove('PORTAL_PIN_LOCK_' + clean);
  cache.remove('PORTAL_PIN_FAIL_' + clean);
  cache.remove('PORTAL_PIN_LOCKLOG_' + clean);
}

function writeThrottledFailLog_(ss, cache, entry) {
  var globalKey = 'PORTAL_GLOBAL_FAIL_LOG_CNT';
  var cnt = parseInt(cache.get(globalKey) || '0', 10);
  if (cnt >= 16) {
    return; // Sudah dibatasi dalam jendela 5 menit agar Log_Aktivitas tidak kebanjiran
  }
  if (cnt === 15) {
    cache.put(globalKey, '16', 300);
    writeActivityLog_(ss, {
      email: '-',
      nama: 'Proteksi Log',
      peran: '-',
      aksi: 'LOGIN_GAGAL_TERBATAS',
      targetSheet: SHEET_NAMES_TAHAP_1.PENGGUNA,
      idData: 'THROTTLE',
      ringkasan: 'Pencatatan LOGIN_GAGAL dijeda maks 5 menit (>15 kegagalan beruntun) agar log tidak penuh.'
    });
    return;
  }
  cache.put(globalKey, String(cnt + 1), 300);
  writeActivityLog_(ss, entry);
}

function apiLoginWithEmailPin(email, pin) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  ensureTahap1Sheets_(ss);

  var cleanEmail = String(email || '').trim().toLowerCase();
  var cleanPin = String(pin || '').trim();
  if (!cleanEmail || !cleanPin) {
    throw new Error('Email dan PIN wajib diisi.');
  }

  var props = PropertiesService.getScriptProperties();
  var pinAdmin = String(props.getProperty('PIN_ADMIN') || '').trim();
  var pinKurikulum = String(props.getProperty('PIN_KURIKULUM') || '').trim();
  var pinPortal = String(props.getProperty('PIN_PORTAL') || '').trim();
  if (!pinAdmin && !pinKurikulum && !pinPortal) {
    throw new Error('PIN belum diatur di Script Properties (PIN_ADMIN / PIN_PORTAL). Hubungi Admin untuk mengaturnya di Apps Script.');
  }

  var cache = CacheService.getScriptCache();
  var lockKey = 'PORTAL_PIN_LOCK_' + cleanEmail;
  var failKey = 'PORTAL_PIN_FAIL_' + cleanEmail;
  var lockLogKey = 'PORTAL_PIN_LOCKLOG_' + cleanEmail;

  if (cache.get(lockKey)) {
    // Saat status sudah terkunci 15 menit, catat maksimal 1x saja agar tidak membanjiri Log_Aktivitas
    if (!cache.get(lockLogKey)) {
      cache.put(lockLogKey, '1', 900);
      writeThrottledFailLog_(ss, cache, {
        email: cleanEmail,
        nama: '-',
        peran: '-',
        aksi: 'LOGIN_GAGAL',
        targetSheet: SHEET_NAMES_TAHAP_1.PENGGUNA,
        idData: '-',
        ringkasan: 'Percobaan masuk ditolak (akun sedang terkunci 15 menit)'
      });
    }
    throw new Error('Terlalu banyak percobaan masuk gagal (5 kali). Coba lagi setelah 15 menit.');
  }

  var user = findUserByEmail_(ss, cleanEmail);
  var validPin = false;
  if (user && user.statusAktif.toLowerCase() === 'aktif') {
    if (user.peran === ROLES_ADMIN.ADMIN && pinAdmin && cleanPin === pinAdmin) {
      validPin = true;
    } else if (user.peran === ROLES_ADMIN.KEPSEK && ((pinAdmin && cleanPin === pinAdmin) || (pinPortal && cleanPin === pinPortal))) {
      validPin = true;
    } else if ((user.peran === ROLES_ADMIN.GURU || user.peran === ROLES_ADMIN.KESISWAAN) &&
      ((pinPortal && cleanPin === pinPortal) || (pinKurikulum && cleanPin === pinKurikulum) || (pinAdmin && cleanPin === pinAdmin))) {
      validPin = true;
    }
  }

  if (!user || user.statusAktif.toLowerCase() !== 'aktif' || !validPin) {
    var fails = parseInt(cache.get(failKey) || '0', 10) + 1;
    var reasonLog = !user
      ? 'Email tidak terdaftar'
      : (user.statusAktif.toLowerCase() !== 'aktif' ? 'Akun nonaktif' : 'PIN salah');

    if (fails >= 5) {
      cache.put(lockKey, 'LOCKED', 900); // 15 menit
      cache.put(lockLogKey, '1', 900);
      cache.remove(failKey);
      writeThrottledFailLog_(ss, cache, {
        email: cleanEmail,
        nama: user ? user.nama : '-',
        peran: user ? user.peran : '-',
        aksi: 'LOGIN_TERKUNCI',
        targetSheet: SHEET_NAMES_TAHAP_1.PENGGUNA,
        idData: user ? user.id : '-',
        ringkasan: 'Terkunci 15 menit setelah 5x gagal login (' + reasonLog + ')'
      });
      throw new Error('Terlalu banyak percobaan masuk gagal (5 kali). Coba lagi setelah 15 menit.');
    }

    cache.put(failKey, String(fails), 900);
    writeThrottledFailLog_(ss, cache, {
      email: cleanEmail,
      nama: user ? user.nama : '-',
      peran: user ? user.peran : '-',
      aksi: 'LOGIN_GAGAL',
      targetSheet: SHEET_NAMES_TAHAP_1.PENGGUNA,
      idData: user ? user.id : '-',
      ringkasan: 'Gagal masuk ke-' + fails + ' (' + reasonLog + ')'
    });
    throw new Error('Email atau PIN tidak cocok. Silakan periksa kembali.');
  }

  clearLoginLockForEmail_(cache, cleanEmail);
  var token = Utilities.getUuid();
  cache.put('SESS_' + token, JSON.stringify({ email: user.email, peran: user.peran }), 21600); // 6 jam
  updateLastLogin_(ss, user.email);

  writeActivityLog_(ss, {
    email: user.email,
    nama: user.nama,
    peran: user.peran,
    aksi: 'LOGIN',
    targetSheet: SHEET_NAMES_TAHAP_1.PENGGUNA,
    idData: user.id,
    ringkasan: 'Masuk ke portal administrasi sekolah'
  });

  return {
    authenticated: true,
    authMethod: 'pin_session',
    sessionToken: token,
    user: user
  };
}

function apiUnlockUserLogin(sessionToken, targetEmail) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var adminUser = resolveAuthSession_(ss, sessionToken);
  requireRole_(adminUser, [ROLES_ADMIN.ADMIN]);

  var cleanTarget = String(targetEmail || '').trim().toLowerCase();
  if (!cleanTarget) {
    throw new Error('Email pengguna yang akan dibuka kuncinya wajib diisi.');
  }
  clearLoginLockForEmail_(CacheService.getScriptCache(), cleanTarget);

  writeActivityLog_(ss, {
    email: adminUser.email,
    nama: adminUser.nama,
    peran: adminUser.peran,
    aksi: 'BUKA_KUNCI_LOGIN',
    targetSheet: SHEET_NAMES_TAHAP_1.PENGGUNA,
    idData: cleanTarget,
    ringkasan: 'Admin membuka kunci login untuk akun ' + cleanTarget
  });

  return {
    status: 'success',
    email: cleanTarget,
    message: 'Kunci login sementara untuk ' + cleanTarget + ' berhasil dibuka.'
  };
}

function bukaKunciAkunDariEditor(targetEmail) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) throw new Error('Spreadsheet aktif tidak ditemukan.');
  ensureTahap1Sheets_(ss);
  var cleanTarget = String(targetEmail || '').trim().toLowerCase();
  if (!cleanTarget) throw new Error('Masukkan alamat email pada parameter fungsi.');
  clearLoginLockForEmail_(CacheService.getScriptCache(), cleanTarget);
  var actor = getGoogleUserEmailSafe_() || getEffectiveEmailSafe_() || 'admin-editor';
  writeActivityLog_(ss, {
    email: actor,
    nama: 'Admin Editor Apps Script',
    peran: ROLES_ADMIN.ADMIN,
    aksi: 'BUKA_KUNCI_LOGIN',
    targetSheet: SHEET_NAMES_TAHAP_1.PENGGUNA,
    idData: cleanTarget,
    ringkasan: 'Admin membuka kunci login via editor Apps Script untuk ' + cleanTarget
  });
  Logger.log('Kunci login dibuka untuk: ' + cleanTarget);
  return { status: 'unlocked', email: cleanTarget };
}

function updateLastLogin_(ss, email) {
  try {
    var sh = ss.getSheetByName(SHEET_NAMES_TAHAP_1.PENGGUNA);
    if (!sh || sh.getLastRow() <= 1) return;
    var map = getHeaderMap_(sh);
    var colEmail = map['email_google'];
    var colLast = map['terakhir_login'];
    if (colEmail === undefined || colLast === undefined) return;
    var vals = sh.getDataRange().getValues();
    var target = String(email).trim().toLowerCase();
    var nowStr = Utilities.formatDate(new Date(), getSchoolTimeZone(ss), 'yyyy-MM-dd HH:mm:ss');
    for (var i = 1; i < vals.length; i++) {
      if (String(vals[i][colEmail] || '').trim().toLowerCase() === target) {
        sh.getRange(i + 1, colLast + 1).setValue("'" + nowStr);
        break;
      }
    }
  } catch (e) {}
}

/**
 * ============================================================================
 * 3. FUNGSI CRUD GENERIK BERBASIS NAMA JUDUL KOLOM + LOCKSERVICE + LOG
 * ============================================================================
 */
function getHeaderMap_(sheet) {
  var lastCol = Math.max(sheet.getLastColumn(), 1);
  var headers = sheet.getRange(1, 1, 1, lastCol).getDisplayValues()[0];
  var map = {};
  for (var c = 0; c < headers.length; c++) {
    var norm = String(headers[c] || '').trim().toLowerCase().replace(/[\s\-]+/g, '_');
    if (norm) map[norm] = c;
  }
  return map;
}

function readTableAsObjects_(sheet) {
  if (!sheet || sheet.getLastRow() <= 1) return { headers: [], rows: [] };
  var displayVals = sheet.getDataRange().getDisplayValues();
  var headers = displayVals[0].map(function(h) { return String(h || '').trim(); });
  var rows = [];
  for (var r = 1; r < displayVals.length; r++) {
    var rowArr = displayVals[r];
    var hasAny = false;
    var obj = { _rowNumber: r + 1 };
    for (var c = 0; c < headers.length; c++) {
      var key = headers[c];
      if (!key) continue;
      var val = rowArr[c] !== undefined ? String(rowArr[c]).replace(/^'/, '').trim() : '';
      if (val !== '') hasAny = true;
      obj[key] = val;
    }
    if (hasAny) rows.push(obj);
  }
  return { headers: headers, rows: rows };
}

function crudList_(ss, sheetName) {
  var sh = ss.getSheetByName(sheetName);
  if (!sh) return [];
  return readTableAsObjects_(sh).rows;
}

function crudUpsertByKey_(ss, sheetName, keyColumn, dataObj, user, actionLabel) {
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(30000);
  } catch (e) {
    throw new Error('Server sedang sibuk menyimpan data lain. Silakan coba beberapa detik lagi.');
  }

  try {
    var sh = ss.getSheetByName(sheetName);
    if (!sh) throw new Error('Sheet "' + sheetName + '" tidak ditemukan. Jalankan setupTahap1() terlebih dahulu.');

    var headers = sh.getRange(1, 1, 1, Math.max(sh.getLastColumn(), 1)).getDisplayValues()[0];
    var keyIdx = headers.indexOf(keyColumn);
    if (keyIdx === -1) throw new Error('Kolom kunci "' + keyColumn + '" tidak ditemukan di sheet "' + sheetName + '".');

    var keyValue = String(dataObj[keyColumn] || '').trim();
    if (!keyValue) throw new Error('Kolom wajib "' + keyColumn + '" tidak boleh kosong.');

    var allVals = sh.getDataRange().getDisplayValues();
    var targetRow = -1;
    var existingRow = null;
    for (var r = 1; r < allVals.length; r++) {
      if (String(allVals[r][keyIdx] || '').replace(/^'/, '').trim().toLowerCase() === keyValue.toLowerCase()) {
        targetRow = r + 1;
        existingRow = allVals[r];
        break;
      }
    }

    var rowToWrite = [];
    for (var c = 0; c < headers.length; c++) {
      var colName = String(headers[c] || '').trim();
      var val = dataObj.hasOwnProperty(colName)
        ? dataObj[colName]
        : (existingRow ? String(existingRow[c] || '').replace(/^'/, '') : '');
      val = (val === undefined || val === null) ? '' : String(val).trim();

      // Cegah Spreadsheet mengubah angka panjang (NIK, NO_KK, NISN, No_HP, NO_Induk) atau tanggal menjadi format rusak
      if (val && (/^(NO_Induk|NISN|NIK|NO_KK|Kontak_Wali|No_HP|Tanggal_Lahir|Tanggal_Mutasi|Tanggal|Tahun_Ajaran|Tanggal_Mulai|Tanggal_Selesai)$/i.test(colName) || /^0\d+/.test(val))) {
        val = "'" + val.replace(/^'/, '');
      }
      rowToWrite.push(val);
    }

    var mode = 'TAMBAH';
    if (targetRow > 0) {
      sh.getRange(targetRow, 1, 1, headers.length).setValues([rowToWrite]);
      mode = 'UBAH';
    } else {
      sh.appendRow(rowToWrite);
    }

    writeActivityLog_(ss, {
      email: user.email,
      nama: user.nama,
      peran: user.peran,
      aksi: actionLabel || (mode + '_' + sheetName.toUpperCase()),
      targetSheet: sheetName,
      idData: keyValue,
      ringkasan: mode + ' data pada ' + sheetName + ' (' + keyColumn + '=' + keyValue + ')'
    });

    return { status: 'success', mode: mode, id: keyValue };
  } finally {
    lock.releaseLock();
  }
}

function writeActivityLog_(ss, entry) {
  try {
    var sh = ss.getSheetByName(SHEET_NAMES_TAHAP_1.LOG_AKTIVITAS);
    if (!sh) return;
    var tz = getSchoolTimeZone(ss);
    var nowStr = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd HH:mm:ss');
    var logId = 'LOG-' + Date.now() + '-' + Math.floor(Math.random() * 1000);
    sh.appendRow([
      logId,
      "'" + nowStr,
      String(entry.email || '-'),
      String(entry.nama || '-'),
      String(entry.peran || '-'),
      String(entry.aksi || '-'),
      String(entry.targetSheet || '-'),
      "'" + String(entry.idData || '-'),
      String(entry.ringkasan || '-')
    ]);
  } catch (e) {}
}

/**
 * ============================================================================
 * 4. SETUP OTOMATIS & PENATAAN AMAN DATABASE 03-12-2026 -> SHEET SISWA
 * ============================================================================
 */
function ensureTahap1Sheets_(ss) {
  if (!ss) ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheetOrder = [
    SHEET_NAMES_TAHAP_1.PENGGUNA,
    SHEET_NAMES_TAHAP_1.SISWA,
    SHEET_NAMES_TAHAP_1.GURU_STAF,
    SHEET_NAMES_TAHAP_1.KELAS,
    SHEET_NAMES_TAHAP_1.TAHUN_AJARAN,
    SHEET_NAMES_TAHAP_1.ABSENSI_SISWA,
    SHEET_NAMES_TAHAP_1.ABSENSI_GURU,
    SHEET_NAMES_TAHAP_1.LOG_AKTIVITAS
  ];

  for (var i = 0; i < sheetOrder.length; i++) {
    var name = sheetOrder[i];
    var sh = ss.getSheetByName(name);
    var headers = HEADERS_TAHAP_1[name];
    if (!sh) {
      sh = ss.insertSheet(name);
      sh.appendRow(headers);
      styleHeaderRow_(sh, headers.length);
    } else if (sh.getLastRow() === 0) {
      sh.appendRow(headers);
      styleHeaderRow_(sh, headers.length);
    }
  }
}

function styleHeaderRow_(sheet, colCount) {
  try {
    sheet.setFrozenRows(1);
    var range = sheet.getRange(1, 1, 1, colCount);
    range.setBackground('#166534');
    range.setFontColor('#FFFFFF');
    range.setFontWeight('bold');
  } catch (e) {}
}

function seedDefaultTahunAjaran_(ss) {
  var sh = ss.getSheetByName(SHEET_NAMES_TAHAP_1.TAHUN_AJARAN);
  if (!sh || sh.getLastRow() > 1) return;
  var cfg = getSettingsData(ss) || {};
  var ta = String(cfg.jadwalTahunAjaran || '2026/2027').trim();
  var sem = String(cfg.jadwalSemester || 'Ganjil').trim();
  sh.appendRow([
    'TA-2026-1',
    "'" + ta,
    sem,
    "'2026-07-13",
    "'2026-12-19",
    'Aktif'
  ]);
}

function seedInitialAdminUser_(ss) {
  var sh = ss.getSheetByName(SHEET_NAMES_TAHAP_1.PENGGUNA);
  if (!sh || sh.getLastRow() > 1) return;
  var email = getGoogleUserEmailSafe_() || getEffectiveEmailSafe_() || 'admin@smpnurulabror.sch.id';
  var nowStr = Utilities.formatDate(new Date(), getSchoolTimeZone(ss), 'yyyy-MM-dd HH:mm:ss');
  sh.appendRow([
    'USR-001',
    email,
    'Administrator TU',
    ROLES_ADMIN.ADMIN,
    'SEMUA',
    '-',
    'Aktif',
    "'" + nowStr
  ]);
}

var DEFAULT_MASTER_GURU_NAA_ = [
  [1, 'Ahmad Erfan, S.Pd', 'Kepala Sekolah', '-', '-', '-', '-', '-', '-', '2', 'Staf'],
  [2, 'Halik, S.Pd', 'OPS', '-', 'Akhlak (7A, 7B)', '-', '-', '-', '-', '17', 'Guru & Staf'],
  [3, 'Syaiful Anam, S.Pd', 'Kurikulum', 'Matematika (7Unggulan, 8Unggulan)', 'Matematika (8A, 8B, 9D)', 'Matematika (7A, 8A, 8B)', 'Matematika (9A, 9B, 9C)', 'Matematika (7B, 9D)', 'Matematika (9A, 9B, 9C)', '12', 'Guru & Staf'],
  [4, 'Habibudin, S.Pd', 'Kesiswaan 1', 'Prakarya (8A, 8B, 9D)', '-', 'Prakarya (7A, 7B)', 'Bahasa Indonesia (7B); Prakarya (9B)', 'Bahasa Indonesia (7A); Prakarya (9A, 9C)', 'Bahasa Indonesia (7A, 7B)', '13', 'Guru & Staf'],
  [5, 'Sugiyanto', 'Sarpras', '-', '-', '-', '-', '-', '-', '', 'Staf'],
  [6, 'Hariyanto, S.Pd', 'Humas 1', 'Bahasa Inggris (7Unggulan, 8Unggulan)', 'Bahasa Inggris (9B, 9C, 9D)', 'Bahasa Inggris (9A, 9B, 9C)', 'Bahasa Inggris (8A, 8B, 9D)', 'Bahasa Inggris (8B, 9A)', 'Bahasa Inggris (7A, 7B, 8A)', '6', 'Guru & Staf'],
  [7, 'Ridwan Rohman', 'Guru BK', 'IPA (7Unggulan, 8Unggulan)', 'IPA (9A, 9B)', 'IPA (8A, 8B)', 'IPA (8A, 8B, 9D)', 'IPA (9A, 9C)', 'IPA (9B, 9C, 9D)', '11', 'Guru & Staf'],
  [8, 'Sulaiman, S.Pd', 'Bendahara 1', '-', '-', '-', 'IPS (8B)', 'IPS (8A, 9B)', 'IPS (9A, 9C, 9D)', '4', 'Guru & Staf'],
  [9, 'Muhtadi, M.Pd', 'Bendahara 2', 'PKN (8A, 9A, 9D)', '-', '-', 'PKN (9B, 9C)', '-', 'PKN (7A, 7B, 8B)', '8', 'Guru & Staf'],
  [10, 'Muhammad Mustafa Wibisono', 'TU', '-', '-', '-', '-', '-', '-', '', 'Staf'],
  [11, 'Basrawi, S.Pd', 'Staff TU', 'Bahasa Indonesia (7Unggulan, 8Unggulan)', 'Bahasa Indonesia (8B, 9A, 9C)', 'Bahasa Indonesia (9B, 9C, 9D)', 'Bahasa Indonesia (9A, 9D)', 'Bahasa Indonesia (8A, 9B)', 'Bahasa Indonesia (8A, 8B)', '9', 'Guru & Staf'],
  [12, 'Siti Afifah, S.Pd', 'Staff TU', '-', '-', '-', '-', '-', '-', '', 'Staf'],
  [13, 'Fariqoh Ahmad, S.Pd', 'Kesiswaan 2', 'Tarikh (9G, 9H)', '-', 'Tarikh (9E, 9F)', 'Tarikh (7C, 7D, 8C)', 'Fiqih (9E, 9F)', 'Fiqih (9G, 9H); Tarikh (8D)', '26', 'Guru & Staf'],
  [14, 'Hossaimah, S.Pd', 'Humas 2', 'Bahasa Indonesia (7C, 7D, 8D)', '-', 'Bahasa Indonesia (7C, 7D, 8C)', 'Bahasa Indonesia (8D); IPA (7C, 7D)', 'Bahasa Indonesia (8C); IPA (7C, 7D)', '-', '32', 'Guru & Staf'],
  [15, 'Dian Ariantini, S.Pd', 'Guru BK', '-', '-', 'IPS (9E, 9F, 9H)', 'IPS (8D, 9G)', '-', 'IPS (7C, 7D, 8C)', '21', 'Guru & Staf'],
  [16, 'Drs. H. Imam Bustomi, M.Pd', 'Guru Mata Pelajaran', 'IPA (7A, 7B)', 'Matematika (9E, 9F, 9H)', 'Matematika (9F, 9G, 9H)', 'Matematika (9E, 9G)', 'IPA (7A, 7B)', '-', '3', 'Guru'],
  [17, 'Ahmad Zaini, S.Pd.I, M.Pd', 'Guru Mata Pelajaran', 'Tauhid (9A, 9B, 9C)', 'Fiqih (7B, 8A); Tauhid (9D)', 'Fiqih (7A, 7B, 8B)', '-', 'Fiqih (7A, 8A, 8B)', '-', '5', 'Guru'],
  [18, 'Saiful Amir, S.Pd', 'Guru Mata Pelajaran', 'Fiqih (9B, 9C); Tarikh (9A)', 'Fiqih (9B); Tarikh (7A, 8A)', 'Fiqih (9A, 9C, 9D)', 'Tarikh (7A, 7B, 9C)', 'Tarikh (7B, 8B, 9D)', 'Fiqih (9A, 9D); Tarikh (9B)', '7', 'Guru'],
  [19, 'Ust. Mukarrom', 'Guru Mata Pelajaran', 'Akhlak (9B); Tauhid (8A, 8B)', 'Akhlak (8B, 9A, 9C)', 'Akhlak (8A, 9D)', '-', '-', 'Tauhid (8A, 8B)', '10', 'Guru'],
  [20, 'Ainur Rofiqi, S.Pd', 'Guru Mata Pelajaran', 'Tauhid (7A, 7B)', 'Tauhid (7A, 7B)', '-', '-', '-', '-', '14', 'Guru'],
  [21, 'Ahmad Zakki, S.Kom', 'Guru Mata Pelajaran', 'TIK (8B, 9C, 9D)', '-', 'TIK (7B, 9A, 9B)', 'TIK (7A, 8A, 9A)', 'TIK (9B, 9C, 9D)', '-', '15', 'Guru'],
  [22, 'Dr. Hirtsul Arifin, S.Kom, M.Pd', 'Guru Mata Pelajaran', 'IPS (7A, 7B)', '-', '-', 'IPS (7A, 7B)', '-', '-', '16', 'Guru'],
  [23, 'HJ. Rupiyati, S.Pd', 'Guru Mata Pelajaran', 'PKN (8C, 8D, 9E)', 'PKN (9F, 9G); Prakarya (9E)', 'Prakarya (7C, 7D)', 'PKN (9H); Prakarya (8C, 9F)', 'Prakarya (8D, 9G, 9H)', '-', '18', 'Guru'],
  [24, 'Surotul Faizah, S.Pd.I', 'Guru Mata Pelajaran', 'Fiqih (7C, 7D, 8C)', '-', '-', '-', '-', 'Fiqih (8C, 8D)', '20', 'Guru'],
  [25, 'Wiwin Dwi Mustika, S.Pd', 'Guru Mata Pelajaran', 'TIK (9F, 9G)', '-', 'TIK (7C, 7D, 8D)', 'TIK (8C, 8D, 9E)', 'TIK (8C, 9E, 9G)', 'TIK (9F, 9H)', '23', 'Guru'],
  [26, 'Ulfah Al-Aluf, S.Pd.I', 'Guru Mata Pelajaran', 'IPA (8C, 8D, 9G)', 'IPA (8C, 8D, 9F)', 'IPA (9E, 9G, 9H)', 'IPA (9E, 9F, 9H)', '-', '-', '24', 'Guru'],
  [27, 'Nila Husniyah, S.Pd', 'Guru Mata Pelajaran', 'Akhlak (9E, 9F, 9H)', 'Tauhid (9E, 9G, 9H)', '-', '-', 'Tauhid (9F, 9G, 9H)', 'Akhlak (9G); Tauhid (9E, 9F)', '27', 'Guru'],
  [28, "Syarifatun Nisa', S.Mat", 'Guru Mata Pelajaran', 'Matematika (7C)', 'Matematika (7D, 8C, 8D)', 'Matematika (8C, 8D)', '-', '-', 'Matematika (7C, 7D)', '28', 'Guru'],
  [29, 'Fatimah Citra Handayani', 'Guru Mata Pelajaran', 'Bahasa Indonesia (9E, 9F, 9H)', 'Bahasa Indonesia (9G, 9H)', '-', '-', '-', 'Bahasa Indonesia (9E, 9F, 9G)', '29', 'Guru'],
  [30, 'Dra. HJ. Qurrotul Faizah, M.Pd.I', 'Guru Mata Pelajaran', '-', 'PKN (7C, 7D)', '-', '-', '-', '-', '19', 'Guru'],
  [31, 'Anisatut Toyyibah', 'Guru Mata Pelajaran', 'Akhlak (7D)', 'Akhlak (7C, 8C, 8D)', '-', '-', '-', '-', '22', 'Guru'],
  [32, 'Riska Ayu Susanti, S.Pd', 'Guru Mata Pelajaran', '-', 'Bahasa Inggris (7C, 7D)', '-', '-', 'Bahasa Inggris (7C, 7D)', '-', '31', 'Guru'],
  [33, 'Ismil Asiffin, S.Pd', 'Guru Mata Pelajaran', '-', '-', 'Bahasa Inggris (8C, 8D, 9G)', 'Bahasa Inggris (9F, 9G, 9H)', 'Bahasa Inggris (9E, 9F, 9H)', 'Bahasa Inggris (8C, 8D, 9E)', '30', 'Guru'],
  [34, 'Nurul Qomariah, S.Pd', 'Guru Mata Pelajaran', '-', '-', '-', 'Tauhid (7C, 7D)', 'Tauhid (8C, 8D)', 'Tauhid (7C, 7D)', '25', 'Guru'],
  [35, 'Abdullah, S.Pd', 'Penjaga Sekolah', '-', '-', '-', '-', '-', '-', '', 'Staf']
];

function ensureMasterGuruSeedIfEmpty_(ss) {
  var masterSheet = findLegacyMasterSheet_(ss);
  if (!masterSheet) {
    masterSheet = ss.insertSheet('Master_Guru_Staf');
  }
  if (masterSheet.getLastRow() === 0) {
    masterSheet.appendRow([
      'No', 'Nama (Guru dan Staf)', 'Jabatan Struktural',
      'Mapel Diampu - Sabtu', 'Mapel Diampu - Ahad', 'Mapel Diampu - Senin',
      'Mapel Diampu - Selasa', 'Mapel Diampu - Rabu', 'Mapel Diampu - Kamis',
      'Kode Guru', 'Peran Presensi'
    ]);
  }
  if (masterSheet.getLastRow() <= 1 && DEFAULT_MASTER_GURU_NAA_.length > 0) {
    masterSheet.getRange(2, 1, DEFAULT_MASTER_GURU_NAA_.length, 11).setValues(DEFAULT_MASTER_GURU_NAA_);
  }
}

function syncGuruStafFromMaster_(ss) {
  var guruSheet = ss.getSheetByName(SHEET_NAMES_TAHAP_1.GURU_STAF);
  if (!guruSheet || guruSheet.getLastRow() > 1) return;
  ensureMasterGuruSeedIfEmpty_(ss);
  var master = getMasterData(ss);
  if (!master || master.length === 0) return;

  var rows = [];
  for (var i = 0; i < master.length; i++) {
    var m = master[i];
    var mapels = [m.mapelSabtu, m.mapelAhad, m.mapelSenin, m.mapelSelasa, m.mapelRabu, m.mapelKamis]
      .filter(function(x) { return x && x !== '-'; });
    var uniqMapel = [];
    for (var j = 0; j < mapels.length; j++) {
      if (uniqMapel.indexOf(mapels[j]) === -1) uniqMapel.push(mapels[j]);
    }
    var derivedPeran = m.peran;
    if (!derivedPeran) {
      if (uniqMapel.length === 0) {
        derivedPeran = 'Staf';
      } else if (/guru mata pelajaran/i.test(String(m.jabatan || ''))) {
        derivedPeran = 'Guru';
      } else {
        derivedPeran = 'Guru & Staf';
      }
    }
    rows.push([
      'GRU-' + String(i + 1).padStart(3, '0'),
      m.kodeGuru !== '' ? String(m.kodeGuru) : '',
      m.nama,
      m.jabatan || '-',
      derivedPeran,
      uniqMapel.join(', ') || '-',
      '',
      '',
      'Aktif'
    ]);
  }
  if (rows.length > 0) {
    guruSheet.getRange(2, 1, rows.length, 9).setValues(rows);
  }
}

function normalizeStudentDate_(raw) {
  if (!raw) return '';
  var s = String(raw).trim();
  if (!s || s === '-' || s === '0') return '';
  // Jika sudah YYYY-MM-DD
  var m1 = s.match(/^(\d{4})[\/\-](\d{1,2})[\/\-](\d{1,2})/);
  if (m1) return m1[1] + '-' + String(m1[2]).padStart(2, '0') + '-' + String(m1[3]).padStart(2, '0');
  // Jika DD-MM-YYYY atau DD/MM/YYYY
  var m2 = s.match(/^(\d{1,2})[\/\-](\d{1,2})[\/\-](\d{4})/);
  if (m2) return m2[3] + '-' + String(m2[2]).padStart(2, '0') + '-' + String(m2[1]).padStart(2, '0');
  // Nama bulan Indonesia: "12 Mei 2012"
  var bulanMap = {
    januari: '01', jan: '01', februari: '02', feb: '02', pebruari: '02',
    maret: '03', mar: '03', april: '04', apr: '04', mei: '05',
    juni: '06', jun: '06', juli: '07', jul: '07', agustus: '08', agu: '08', ags: '08',
    september: '09', sep: '09', oktober: '10', okt: '10', november: '11', nov: '11',
    desember: '12', des: '12'
  };
  var m3 = s.toLowerCase().match(/^(\d{1,2})\s+([a-z]+)\s+(\d{4})/);
  if (m3 && bulanMap[m3[2]]) {
    return m3[3] + '-' + bulanMap[m3[2]] + '-' + String(m3[1]).padStart(2, '0');
  }
  return s;
}

function normalizeJk_(raw) {
  var s = String(raw || '').trim().toUpperCase();
  if (s === 'L' || s === 'LAKI-LAKI' || s === 'LK' || s === 'PUTRA' || s === 'PA') return 'L';
  if (s === 'P' || s === 'PEREMPUAN' || s === 'PR' || s === 'PUTRI' || s === 'PI') return 'P';
  return s;
}

function deriveTahunMasuk_(tglDaftar, noInduk, tahunLulus) {
  var normDaftar = normalizeStudentDate_(tglDaftar);
  if (/^\d{4}/.test(normDaftar)) return normDaftar.slice(0, 4);
  var mYear = String(tglDaftar || '').match(/\b(20\d{2})\b/);
  if (mYear) return mYear[1];
  var tl = String(tahunLulus || '').match(/\b(20\d{2})\b/);
  if (tl) return String(parseInt(tl[1], 10) - 3);
  return '';
}

function isActiveClassName_(rawVal) {
  var s = String(rawVal || '').trim().toUpperCase();
  if (!s) return false;
  // Kelas aktif SMP wajib diawali angka tingkat (7, 8, atau 9) diikuti huruf/rombel, misal 7A..9H atau 7UNGGULAN
  return /^[789][\s\-]*[A-Z][A-Z0-9\s\-]*$/.test(s);
}

function normalizeActiveClassName_(rawVal) {
  var s = String(rawVal || '').trim().toUpperCase();
  if (!isActiveClassName_(s)) return '';
  return s.replace(/^([789])[\s\-]+/, '$1').replace(/\s+/g, '');
}

function toTitleCaseStatus_(rawText) {
  return String(rawText || '').trim().toLowerCase().replace(/\s+/g, ' ').replace(/\b\w/g, function(ch) {
    return ch.toUpperCase();
  });
}

function resolveClassAndStatus_(rawKelas, rawTujuan, rawLulus, explicitStatus) {
  var kTrim = String(rawKelas || '').trim();
  var kUpper = kTrim.toUpperCase();
  var tujuan = String(rawTujuan || '').trim();
  var lulus = String(rawLulus || '').trim();
  var stExplicit = String(explicitStatus || '').trim();

  var hasTujuan = Boolean(tujuan && tujuan !== '-' && tujuan !== '0');
  var hasLulus = Boolean(lulus && lulus !== '-' && lulus !== '0');

  // 1. Jika diawali angka kelas aktif (7A..9H / 7UNGGULAN..8UNGGULAN)
  if (isActiveClassName_(kUpper)) {
    var normKelas = normalizeActiveClassName_(kUpper);
    if (stExplicit && stExplicit.toLowerCase() !== 'aktif') {
      return { kelas: '', status: toTitleCaseStatus_(stExplicit) };
    }
    if (hasLulus) {
      return { kelas: '', status: 'Lulus' };
    }
    if (hasTujuan) {
      return { kelas: '', status: 'Mutasi' };
    }
    return { kelas: normKelas, status: 'Aktif' };
  }

  // 2. Selain kelas yang diawali angka -> BUKAN kelas aktif & Status_Siswa non-aktif sesuai isinya
  if (/^(BERHENTI|KELUAR|DO|DROP\s*OUT)$/i.test(kUpper)) {
    return { kelas: '', status: 'Berhenti' };
  }
  if (/^(MUTASI|PINDAH)$/i.test(kUpper) || hasTujuan) {
    return { kelas: '', status: 'Mutasi' };
  }
  if (/^(LULUS|ALUMNI)$/i.test(kUpper) || hasLulus) {
    return { kelas: '', status: 'Lulus' };
  }
  if (kUpper && kUpper !== '-' && kUpper !== '0') {
    // Contoh: MENINGGAL -> Meninggal, TIDAK NAIK -> Tidak Naik, TIDAK NAIK KELAS -> Tidak Naik Kelas
    return { kelas: '', status: toTitleCaseStatus_(kUpper) };
  }
  if (stExplicit && stExplicit.toLowerCase() !== 'aktif') {
    return { kelas: '', status: toTitleCaseStatus_(stExplicit) };
  }
  return { kelas: '', status: 'Nonaktif' };
}

function bersihkanKelasNonAktifDiSheets_(ss) {
  var fixedSiswa = 0;
  var removedFakeClasses = 0;

  var siswaSheet = ss.getSheetByName(SHEET_NAMES_TAHAP_1.SISWA);
  if (siswaSheet && siswaSheet.getLastRow() > 1) {
    var map = getHeaderMap_(siswaSheet);
    var colKelas = map['kelas_saat_ini'];
    var colStatus = map['status_siswa'];
    var colTujuan = map['sekolah_tujuan'];
    var colLulus = map['tahun_lulus'];
    if (colKelas !== undefined && colStatus !== undefined) {
      var vals = siswaSheet.getDataRange().getDisplayValues();
      var kelasColVals = [];
      var statusColVals = [];
      for (var r = 1; r < vals.length; r++) {
        var row = vals[r];
        var curKelas = String(row[colKelas] || '').replace(/^'/, '').trim();
        var curStatus = String(row[colStatus] || '').replace(/^'/, '').trim();
        var curTujuan = colTujuan !== undefined ? String(row[colTujuan] || '').trim() : '';
        var curLulus = colLulus !== undefined ? String(row[colLulus] || '').trim() : '';

        var nextKelas = curKelas;
        var nextStatus = curStatus || 'Nonaktif';

        if (curKelas && !isActiveClassName_(curKelas)) {
          // Nilai bukan kelas aktif (misal MENINGGAL, TIDAK NAIK, BERHENTI, dll.) -> kosongkan kelas & sesuaikan statusnya
          var resolved = resolveClassAndStatus_(curKelas, curTujuan, curLulus, '');
          nextKelas = '';
          nextStatus = resolved.status;
        } else if (!curKelas && curStatus.toLowerCase() === 'aktif') {
          var resolvedEmpty = resolveClassAndStatus_('', curTujuan, curLulus, '');
          nextKelas = '';
          nextStatus = resolvedEmpty.status;
        } else if (curKelas && isActiveClassName_(curKelas)) {
          nextKelas = normalizeActiveClassName_(curKelas);
        }

        if (nextKelas !== curKelas || nextStatus !== curStatus) {
          fixedSiswa++;
        }
        kelasColVals.push([nextKelas]);
        statusColVals.push([nextStatus]);
      }

      if (fixedSiswa > 0) {
        siswaSheet.getRange(2, colKelas + 1, kelasColVals.length, 1).setValues(kelasColVals);
        siswaSheet.getRange(2, colStatus + 1, statusColVals.length, 1).setValues(statusColVals);
      }
    }
  }

  var kelasSheet = ss.getSheetByName(SHEET_NAMES_TAHAP_1.KELAS);
  if (kelasSheet && kelasSheet.getLastRow() > 1) {
    var kMap = getHeaderMap_(kelasSheet);
    var colNamaKelas = kMap['nama_kelas'];
    if (colNamaKelas !== undefined) {
      var kVals = kelasSheet.getDataRange().getDisplayValues();
      for (var kr = kVals.length - 1; kr >= 1; kr--) {
        var namaKls = String(kVals[kr][colNamaKelas] || '').trim();
        if (!isActiveClassName_(namaKls)) {
          kelasSheet.deleteRow(kr + 1);
          removedFakeClasses++;
        }
      }
    }
  }

  if (fixedSiswa > 0 || removedFakeClasses > 0) {
    writeActivityLog_(ss, {
      email: getGoogleUserEmailSafe_() || getEffectiveEmailSafe_() || 'sistem',
      nama: 'Pembersihan Kelas Non-Aktif',
      peran: ROLES_ADMIN.ADMIN,
      aksi: 'RAPIKAN_KELAS_NONAKTIF',
      targetSheet: 'Siswa & Kelas',
      idData: 'CLEANUP-KELAS',
      ringkasan: 'Merapikan ' + fixedSiswa + ' baris siswa non-kelas (Meninggal/Tidak Naik/dll) & menghapus ' + removedFakeClasses + ' kelas bukan aktif.'
    });
  }

  return { fixedSiswa: fixedSiswa, removedFakeClasses: removedFakeClasses };
}

function migrasiRapikanSiswaInternal_(ss, allowAppendMissing) {
  var legacySheet = findSheetFlexible(ss, [SHEET_NAMES_TAHAP_1.LEGACY_SISWA, 'DATABASE', 'Data Siswa'], ['database 03']);
  var siswaSheet = ss.getSheetByName(SHEET_NAMES_TAHAP_1.SISWA);
  var existingCount = Math.max(siswaSheet ? siswaSheet.getLastRow() - 1 : 0, 0);
  // Kunci penimpaan: jika sheet Siswa sudah terisi data, tetap terkunci kecuali Admin sengaja membuka 1x lewat editor
  if (siswaSheet && siswaSheet.getLastRow() > 1 && !allowAppendMissing) {
    return {
      locked: true,
      inserted: 0,
      updated: 0,
      skipped: existingCount,
      skippedExisting: existingCount,
      total: existingCount
    };
  }
  if (!legacySheet || !siswaSheet || legacySheet.getLastRow() <= 1) {
    return {
      locked: false,
      inserted: 0,
      updated: 0,
      skipped: 0,
      skippedExisting: 0,
      total: existingCount
    };
  }

  var rawVals = legacySheet.getDataRange().getDisplayValues();
  // Cari baris header (yang memuat "Nama Lengkap" atau "NO Induk")
  var headerRowIdx = -1;
  for (var r = 0; r < Math.min(rawVals.length, 15); r++) {
    var rowJoined = rawVals[r].join('|').toLowerCase();
    if (rowJoined.indexOf('nama lengkap') > -1 || rowJoined.indexOf('no induk') > -1) {
      headerRowIdx = r;
      break;
    }
  }
  if (headerRowIdx === -1) headerRowIdx = 0;

  var headerNorm = rawVals[headerRowIdx].map(function(h) {
    return String(h || '').trim().toLowerCase().replace(/\s+/g, ' ');
  });
  function col(nameList) {
    for (var i = 0; i < nameList.length; i++) {
      var idx = headerNorm.indexOf(nameList[i].toLowerCase());
      if (idx > -1) return idx;
    }
    return -1;
  }

  var idxNoInduk = col(['no induk', 'no_induk', 'nis']);
  var idxNisn = col(['nisn']);
  var idxNama = col(['nama lengkap', 'nama_lengkap', 'nama']);
  var idxTempat = col(['tempat lahir', 'tempat_lahir']);
  var idxTglLahir = col(['tanggal lahir', 'tanggal_lahir']);
  var idxNik = col(['nik']);
  var idxKk = col(['no kk', 'no_kk']);
  var idxJk = col(['jk', 'jenis kelamin']);
  var idxAlamat = col(['alamat']);
  var idxDesa = col(['desa']);
  var idxKec = col(['kecamatan']);
  var idxKab = col(['kabupaten']);
  var idxProv = col(['provinsi']);
  var idxTglDaftar = col(['tanggal mendaftar', 'tanggal_mendaftar']);
  var idxNamaAyah = col(['nama ayah', 'nama_ayah']);
  var idxNamaIbu = col(['nama ibu', 'nama_ibu']);
  var idxHp = col(['no hp', 'no_hp', 'kontak wali']);
  var idxAsalSek = col(['asal sekolah', 'sekolah asal']);
  var idxKelasNow = col(['kelas saat ini', 'kelas_saat_ini']);
  var idxTglMutasi = col(['tanggal mutasi', 'tanggal_mutasi']);
  var idxSekTujuan = col(['sekolah tujuan', 'sekolah_tujuan']);
  var idxTahunLulus = col(['tahun lulus', 'tahun_lulus']);
  var idxDivisi = col(['divisi']);
  var idxFoto = col(['url foto ini linknya', 'url foto', 'url_foto']);

  var existingSiswa = readTableAsObjects_(siswaSheet);
  var existMap = {};
  for (var e = 0; e < existingSiswa.rows.length; e++) {
    var k = String(existingSiswa.rows[e].NO_Induk || '').trim().toLowerCase();
    if (k) existMap[k] = existingSiswa.rows[e]._rowNumber;
  }

  var nowStr = Utilities.formatDate(new Date(), getSchoolTimeZone(ss), 'yyyy-MM-dd HH:mm:ss');
  var toAppend = [];
  var pendingAppendIdx = {};
  var skippedExisting = 0;
  var skipped = 0;

  for (var i = headerRowIdx + 1; i < rawVals.length; i++) {
    var row = rawVals[i];
    var nama = idxNama > -1 ? String(row[idxNama] || '').trim() : '';
    var noInduk = idxNoInduk > -1 ? String(row[idxNoInduk] || '').trim() : '';
    // Lewati baris kosong atau baris tabel rekap samping
    if (!nama || !noInduk || /^(nama|jumlah|putra|putri|kelas)$/i.test(nama)) {
      skipped++;
      continue;
    }
    if (noInduk === '-' || noInduk === '0') {
      noInduk = 'AUTO-' + (i + 1);
    }

    var rawKelas = idxKelasNow > -1 ? String(row[idxKelasNow] || '').trim().toUpperCase() : '';
    var rawMutasi = idxTglMutasi > -1 ? normalizeStudentDate_(row[idxTglMutasi]) : '';
    var rawTujuan = idxSekTujuan > -1 ? String(row[idxSekTujuan] || '').trim() : '';
    var rawLulus = idxTahunLulus > -1 ? String(row[idxTahunLulus] || '').trim() : '';

    var resolved = resolveClassAndStatus_(rawKelas, rawTujuan, rawLulus, '');
    var statusSiswa = resolved.status;
    var cleanKelas = resolved.kelas;

    var namaAyah = idxNamaAyah > -1 ? String(row[idxNamaAyah] || '').trim() : '';
    var namaIbu = idxNamaIbu > -1 ? String(row[idxNamaIbu] || '').trim() : '';
    var namaWali = namaAyah || namaIbu || '-';

    var alamatParts = [];
    if (idxAlamat > -1 && row[idxAlamat]) alamatParts.push(String(row[idxAlamat]).trim());
    if (idxDesa > -1 && row[idxDesa]) alamatParts.push('Ds. ' + String(row[idxDesa]).trim());
    if (idxKec > -1 && row[idxKec]) alamatParts.push('Kec. ' + String(row[idxKec]).trim());
    if (idxKab > -1 && row[idxKab]) alamatParts.push(String(row[idxKab]).trim());

    var rawFoto = idxFoto > -1 ? String(row[idxFoto] || '').trim() : '';
    if (/^ini linknya$/i.test(rawFoto)) rawFoto = '';

    var cleanRow = [
      "'" + noInduk,
      idxNisn > -1 && row[idxNisn] ? ("'" + String(row[idxNisn]).trim()) : '',
      nama,
      normalizeJk_(idxJk > -1 ? row[idxJk] : ''),
      idxTempat > -1 ? String(row[idxTempat] || '').trim() : '',
      "'" + normalizeStudentDate_(idxTglLahir > -1 ? row[idxTglLahir] : ''),
      cleanKelas,
      statusSiswa,
      "'" + deriveTahunMasuk_(idxTglDaftar > -1 ? row[idxTglDaftar] : '', noInduk, rawLulus),
      namaWali,
      idxHp > -1 && row[idxHp] ? ("'" + String(row[idxHp]).trim()) : '',
      alamatParts.join(', '),
      idxDivisi > -1 ? String(row[idxDivisi] || '').trim() : '',
      idxNik > -1 && row[idxNik] ? ("'" + String(row[idxNik]).trim()) : '',
      idxKk > -1 && row[idxKk] ? ("'" + String(row[idxKk]).trim()) : '',
      namaAyah,
      namaIbu,
      idxAsalSek > -1 ? String(row[idxAsalSek] || '').trim() : '',
      rawMutasi ? ("'" + rawMutasi) : '',
      rawTujuan,
      rawLulus,
      rawFoto,
      "'" + nowStr
    ];

    var noKey = noInduk.toLowerCase();
    var existRowNum = existMap[noKey];
    if (existRowNum && existRowNum >= 2) {
      // Jangan pernah menimpa baris Siswa yang sudah ada
      skippedExisting++;
      continue;
    } else if (pendingAppendIdx[noKey] !== undefined) {
      var prevNama = String(toAppend[pendingAppendIdx[noKey]][2] || '').trim().toLowerCase();
      if (prevNama === nama.toLowerCase()) {
        skippedExisting++;
      } else {
        var uniqueNoInduk = noInduk + '-R' + (i + 1);
        cleanRow[0] = "'" + uniqueNoInduk;
        pendingAppendIdx[uniqueNoInduk.toLowerCase()] = toAppend.length;
        toAppend.push(cleanRow);
      }
    } else {
      pendingAppendIdx[noKey] = toAppend.length;
      toAppend.push(cleanRow);
    }
  }

  if (toAppend.length > 0) {
    var startRow = Math.max(siswaSheet.getLastRow(), 1) + 1;
    siswaSheet.getRange(startRow, 1, toAppend.length, HEADERS_TAHAP_1.Siswa.length).setValues(toAppend);
  }

  return {
    locked: false,
    inserted: toAppend.length,
    updated: 0,
    skippedExisting: skippedExisting,
    skipped: skipped,
    total: Math.max(siswaSheet.getLastRow() - 1, 0)
  };
}

function seedKelasFromStudents_(ss) {
  var kelasSheet = ss.getSheetByName(SHEET_NAMES_TAHAP_1.KELAS);
  if (!kelasSheet) return;
  var existRows = readTableAsObjects_(kelasSheet).rows;
  var existNames = {};
  for (var i = 0; i < existRows.length; i++) {
    existNames[String(existRows[i].Nama_Kelas || '').trim().toUpperCase()] = true;
  }

  var knownClasses = [
    '7A', '7B', '7C', '7D', '7UNGGULAN',
    '8A', '8B', '8C', '8D', '8E', '8UNGGULAN',
    '9A', '9B', '9C', '9D', '9E', '9F', '9G', '9H'
  ];

  var siswaList = crudList_(ss, SHEET_NAMES_TAHAP_1.SISWA);
  for (var s = 0; s < siswaList.length; s++) {
    var rawK = String(siswaList[s].Kelas_Saat_Ini || '').trim().toUpperCase();
    var k = normalizeActiveClassName_(rawK);
    if (k && String(siswaList[s].Status_Siswa || '').toLowerCase() === 'aktif' && knownClasses.indexOf(k) === -1) {
      knownClasses.push(k);
    }
  }

  var cfg = getSettingsData(ss) || {};
  var ta = String(cfg.jadwalTahunAjaran || '2026/2027').trim();
  var toAdd = [];
  for (var c = 0; c < knownClasses.length; c++) {
    var cls = knownClasses[c];
    if (existNames[cls]) continue;
    var tingkatMatch = cls.match(/^(\d)/);
    var tingkat = tingkatMatch ? tingkatMatch[1] : '-';
    var kategori = cls.indexOf('UNGGULAN') > -1 ? 'Unggulan' : 'Reguler';
    toAdd.push([
      'KLS-' + cls,
      cls,
      tingkat,
      kategori,
      '-',
      45,
      "'" + ta,
      'Aktif'
    ]);
  }
  if (toAdd.length > 0) {
    var startRow = Math.max(kelasSheet.getLastRow(), 1) + 1;
    kelasSheet.getRange(startRow, 1, toAdd.length, 8).setValues(toAdd);
  }
}

/**
 * ============================================================================
 * 5. API PORTAL TAHAP 1 (Dipanggil lewat google.script.run dari Index.html)
 * ============================================================================
 */
function apiRunSetupAndNormalize(sessionToken) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var user = resolveAuthSession_(ss, sessionToken);
  requireRole_(user, [ROLES_ADMIN.ADMIN]);
  // Dari tombol web: allowEditorUnlock selalu false, tidak pernah bisa membuka kunci migrasi
  return setupTahap1Internal_(ss, false);
}

function apiGetDashboard(sessionToken) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var user = resolveAuthSession_(ss, sessionToken);
  var allowedClasses = getAllowedClassesForUser_(user);
  var hasNoClassAccess = (allowedClasses !== null && allowedClasses.length === 0);

  var allSiswa = hasNoClassAccess ? [] : crudList_(ss, SHEET_NAMES_TAHAP_1.SISWA);
  var scopedSiswa = (allowedClasses !== null)
    ? allSiswa.filter(function(s) {
        return allowedClasses.indexOf(String(s.Kelas_Saat_Ini || '').toUpperCase()) !== -1;
      })
    : allSiswa;

  var siswaAktif = scopedSiswa.filter(function(s) {
    return String(s.Status_Siswa || '').toLowerCase() === 'aktif';
  });

  var kelasList = hasNoClassAccess
    ? []
    : crudList_(ss, SHEET_NAMES_TAHAP_1.KELAS).filter(function(k) {
        if (String(k.Status_Aktif || '').toLowerCase() !== 'aktif') return false;
        if (!isActiveClassName_(k.Nama_Kelas)) return false;
        if (allowedClasses !== null && allowedClasses.indexOf(String(k.Nama_Kelas || '').toUpperCase()) === -1) return false;
        return true;
      });

  var taList = crudList_(ss, SHEET_NAMES_TAHAP_1.TAHUN_AJARAN);
  var taAktif = taList.filter(function(t) { return String(t.Status || '').toLowerCase() === 'aktif'; })[0] || taList[0] || null;

  var tz = getSchoolTimeZone(ss);
  var todayISO = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd');
  var absensiToday = hasNoClassAccess
    ? []
    : crudList_(ss, SHEET_NAMES_TAHAP_1.ABSENSI_SISWA).filter(function(a) {
        if (a.Tanggal !== todayISO) return false;
        if (allowedClasses !== null && allowedClasses.indexOf(String(a.Kelas || '').toUpperCase()) === -1) return false;
        return true;
      });

  var putra = siswaAktif.filter(function(s) { return s.JK === 'L'; }).length;
  var putri = siswaAktif.filter(function(s) { return s.JK === 'P'; }).length;

  return {
    user: user,
    tahunAjaranAktif: taAktif,
    todayISO: todayISO,
    stats: {
      totalSiswaAktif: siswaAktif.length,
      totalPutra: putra,
      totalPutri: putri,
      totalNonAktif: scopedSiswa.length - siswaAktif.length,
      totalKelas: kelasList.length,
      absensiHariIniTercatat: absensiToday.length
    },
    kelasList: kelasList.map(function(k) { return k.Nama_Kelas; })
  };
}

function getWaliKelasMap_(ss) {
  var map = {};
  var kelasRows = crudList_(ss, SHEET_NAMES_TAHAP_1.KELAS);
  for (var i = 0; i < kelasRows.length; i++) {
    var namaKelas = String(kelasRows[i].Nama_Kelas || '').trim().toUpperCase();
    var wali = String(kelasRows[i].Wali_Kelas || '').trim();
    if (!namaKelas || !wali || wali === '-') continue;
    map[namaKelas] = wali.toLowerCase();
  }
  return map;
}

function isWaliKelasOf_(user, kelasSiswa, waliKelasMap) {
  if (!user || !kelasSiswa || !waliKelasMap) return false;
  var assignedWali = waliKelasMap[String(kelasSiswa || '').trim().toUpperCase()];
  if (!assignedWali) return false;
  var uEmail = String(user.email || '').trim().toLowerCase();
  // Pencocokan wajib memakai Email Google (menghindari kesalahan nama guru yang mirip)
  return Boolean(uEmail && assignedWali === uEmail);
}

function apiGetStudents(sessionToken, filters) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var user = resolveAuthSession_(ss, sessionToken);
  var allowedClasses = getAllowedClassesForUser_(user);
  var isFullStudentAccess = (user.peran === ROLES_ADMIN.ADMIN || user.peran === ROLES_ADMIN.KESISWAAN);
  if (allowedClasses !== null && allowedClasses.length === 0) {
    return { students: [], total: 0, canEdit: isFullStudentAccess };
  }
  var isGuru = user.peran === ROLES_ADMIN.GURU;
  var waliKelasMap = isFullStudentAccess ? null : getWaliKelasMap_(ss);

  var q = String((filters && filters.query) || '').trim().toLowerCase();
  var kelasFilter = String((filters && filters.kelas) || '').trim().toUpperCase();
  var statusFilter = String((filters && filters.status) || 'Aktif').trim();

  var list = crudList_(ss, SHEET_NAMES_TAHAP_1.SISWA);
  var filtered = [];

  for (var i = 0; i < list.length; i++) {
    var s = list[i];
    var sKelas = String(s.Kelas_Saat_Ini || '').trim().toUpperCase();
    var sStatus = String(s.Status_Siswa || 'Aktif').trim();

    if (allowedClasses !== null && allowedClasses.indexOf(sKelas) === -1) continue;
    if (statusFilter === 'Non-Aktif') {
      if (sStatus.toLowerCase() === 'aktif') continue;
    } else if (statusFilter && statusFilter !== 'Semua' && sStatus.toLowerCase() !== statusFilter.toLowerCase()) {
      continue;
    }
    if (kelasFilter && kelasFilter !== 'SEMUA' && sKelas !== kelasFilter) continue;

    if (q) {
      var hay = (s.Nama_Lengkap + ' ' + s.NO_Induk + ' ' + s.NISN + ' ' + s.Nama_Wali).toLowerCase();
      if (hay.indexOf(q) === -1) continue;
    }

    // Kontak_Wali hanya diberikan ke Admin/TU, Operator Kesiswaan, atau wali kelas kelas ybs
    var allowKontakWali = isFullStudentAccess || isWaliKelasOf_(user, sKelas, waliKelasMap);

    if (isGuru) {
      filtered.push({
        NO_Induk: s.NO_Induk,
        NISN: s.NISN,
        Nama_Lengkap: s.Nama_Lengkap,
        JK: s.JK,
        Tempat_Lahir: s.Tempat_Lahir,
        Tanggal_Lahir: s.Tanggal_Lahir,
        Kelas_Saat_Ini: s.Kelas_Saat_Ini,
        Status_Siswa: s.Status_Siswa,
        Tahun_Masuk: s.Tahun_Masuk,
        Nama_Wali: s.Nama_Wali,
        Kontak_Wali: allowKontakWali ? s.Kontak_Wali : '',
        Divisi: s.Divisi
      });
    } else if (isFullStudentAccess) {
      filtered.push(s);
    } else {
      // Misal Kepala Sekolah: data profil lengkap, tetapi Kontak_Wali tetap disaring sesuai aturan
      var copyObj = {};
      for (var prop in s) {
        if (s.hasOwnProperty(prop)) copyObj[prop] = s[prop];
      }
      if (!allowKontakWali) copyObj.Kontak_Wali = '';
      filtered.push(copyObj);
    }
  }

  filtered.sort(function(a, b) {
    return String(a.Nama_Lengkap || '').localeCompare(String(b.Nama_Lengkap || ''));
  });

  return { students: filtered, total: filtered.length, canEdit: isFullStudentAccess };
}

function apiSaveStudent(sessionToken, payload) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var user = resolveAuthSession_(ss, sessionToken);
  requireRole_(user, [ROLES_ADMIN.ADMIN, ROLES_ADMIN.KESISWAAN]);

  if (!payload || !String(payload.NO_Induk || '').trim() || !String(payload.Nama_Lengkap || '').trim()) {
    throw new Error('NO Induk dan Nama Lengkap wajib diisi.');
  }

  var resolvedSave = resolveClassAndStatus_(
    payload.Kelas_Saat_Ini,
    payload.Sekolah_Tujuan || '',
    payload.Tahun_Lulus || '',
    payload.Status_Siswa || ''
  );

  var nowStr = Utilities.formatDate(new Date(), getSchoolTimeZone(ss), 'yyyy-MM-dd HH:mm:ss');
  var cleanData = {
    NO_Induk: String(payload.NO_Induk).trim(),
    NISN: String(payload.NISN || '').trim(),
    Nama_Lengkap: String(payload.Nama_Lengkap).trim(),
    JK: normalizeJk_(payload.JK),
    Tempat_Lahir: String(payload.Tempat_Lahir || '').trim(),
    Tanggal_Lahir: normalizeStudentDate_(payload.Tanggal_Lahir),
    Kelas_Saat_Ini: resolvedSave.kelas,
    Status_Siswa: resolvedSave.status,
    Tahun_Masuk: String(payload.Tahun_Masuk || '').trim(),
    Nama_Wali: String(payload.Nama_Wali || '').trim(),
    Kontak_Wali: String(payload.Kontak_Wali || '').trim(),
    Alamat_Ringkas: String(payload.Alamat_Ringkas || '').trim(),
    Divisi: String(payload.Divisi || '').trim(),
    NIK: String(payload.NIK || '').trim(),
    NO_KK: String(payload.NO_KK || '').trim(),
    Asal_Sekolah: String(payload.Asal_Sekolah || '').trim(),
    Diperbarui_Pada: nowStr
  };

  return crudUpsertByKey_(ss, SHEET_NAMES_TAHAP_1.SISWA, 'NO_Induk', cleanData, user, 'SIMPAN_SISWA');
}

function apiToggleStudentStatus(sessionToken, noInduk, newStatus) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var user = resolveAuthSession_(ss, sessionToken);
  requireRole_(user, [ROLES_ADMIN.ADMIN, ROLES_ADMIN.KESISWAAN]);

  var validStatuses = ['Aktif', 'Berhenti', 'Mutasi', 'Lulus', 'Meninggal', 'Tidak Naik', 'Tidak Naik Kelas', 'Nonaktif'];
  if (validStatuses.indexOf(newStatus) === -1) {
    throw new Error('Status siswa tidak valid.');
  }

  var targetNo = String(noInduk || '').trim();
  var existingList = crudList_(ss, SHEET_NAMES_TAHAP_1.SISWA);
  var found = existingList.some(function(s) {
    return String(s.NO_Induk || '').trim().toLowerCase() === targetNo.toLowerCase();
  });
  if (!found) {
    throw new Error('Siswa dengan NO Induk "' + targetNo + '" tidak ditemukan.');
  }

  var nowStr = Utilities.formatDate(new Date(), getSchoolTimeZone(ss), 'yyyy-MM-dd HH:mm:ss');
  return crudUpsertByKey_(ss, SHEET_NAMES_TAHAP_1.SISWA, 'NO_Induk', {
    NO_Induk: targetNo,
    Status_Siswa: newStatus,
    Diperbarui_Pada: nowStr
  }, user, 'UBAH_STATUS_SISWA');
}

function apiImportStudents(sessionToken, rows) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var user = resolveAuthSession_(ss, sessionToken);
  requireRole_(user, [ROLES_ADMIN.ADMIN, ROLES_ADMIN.KESISWAAN]);

  if (!Array.isArray(rows) || rows.length === 0) {
    throw new Error('Data impor kosong.');
  }

  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(30000);
  } catch (e) {
    throw new Error('Server sedang sibuk memproses penyimpanan lain.');
  }

  try {
    var sh = ss.getSheetByName(SHEET_NAMES_TAHAP_1.SISWA);
    var existing = readTableAsObjects_(sh);
    var existMap = {};
    for (var i = 0; i < existing.rows.length; i++) {
      var k = String(existing.rows[i].NO_Induk || '').trim().toLowerCase();
      if (k) existMap[k] = existing.rows[i]._rowNumber;
    }

    var nowStr = Utilities.formatDate(new Date(), getSchoolTimeZone(ss), 'yyyy-MM-dd HH:mm:ss');
    var inserted = 0;
    var updated = 0;
    var skipped = 0;
    var toAppend = [];
    var pendingImpIdx = {};

    for (var r = 0; r < rows.length; r++) {
      var item = rows[r] || {};
      var noInduk = String(item.NO_Induk || item['NO Induk'] || item.no_induk || '').trim();
      var nama = String(item.Nama_Lengkap || item['Nama Lengkap'] || item.nama || '').trim();
      if (!noInduk || !nama) {
        skipped++;
        continue;
      }

      var rawKelas = String(item.Kelas_Saat_Ini || item['KELAS SAAT INI'] || item.kelas || '').trim().toUpperCase();
      var rawTujuanImp = String(item.Sekolah_Tujuan || item['SEKOLAH TUJUAN'] || '').trim();
      var rawLulusImp = String(item.Tahun_Lulus || item['TAHUN LULUS'] || '').trim();
      var explicitImpStatus = String(item.Status_Siswa || item.status || '').trim();
      var resolvedImp = resolveClassAndStatus_(rawKelas, rawTujuanImp, rawLulusImp, explicitImpStatus);

      var rowArr = [
        "'" + noInduk,
        item.NISN || item.nisn ? ("'" + String(item.NISN || item.nisn).trim()) : '',
        nama,
        normalizeJk_(item.JK || item.jk || ''),
        String(item.Tempat_Lahir || item['Tempat Lahir'] || '').trim(),
        "'" + normalizeStudentDate_(item.Tanggal_Lahir || item['Tanggal Lahir'] || ''),
        resolvedImp.kelas,
        resolvedImp.status,
        "'" + String(item.Tahun_Masuk || item['Tahun Masuk'] || '').trim(),
        String(item.Nama_Wali || item['Nama Ayah'] || item['Nama Wali'] || '-').trim(),
        (item.Kontak_Wali || item['No HP']) ? ("'" + String(item.Kontak_Wali || item['No HP']).trim()) : '',
        String(item.Alamat_Ringkas || item.Alamat || '').trim(),
        String(item.Divisi || item.DIVISI || '').trim(),
        item.NIK ? ("'" + String(item.NIK).trim()) : '',
        (item.NO_KK || item['NO KK']) ? ("'" + String(item.NO_KK || item['NO KK']).trim()) : '',
        String(item.Nama_Ayah || item['Nama Ayah'] || '').trim(),
        String(item.Nama_Ibu || item['Nama Ibu'] || '').trim(),
        String(item.Asal_Sekolah || item['Asal Sekolah'] || '').trim(),
        item.Tanggal_Mutasi ? ("'" + normalizeStudentDate_(item.Tanggal_Mutasi)) : '',
        String(item.Sekolah_Tujuan || item['SEKOLAH TUJUAN'] || '').trim(),
        String(item.Tahun_Lulus || item['TAHUN LULUS'] || '').trim(),
        String(item.URL_Foto || '').trim(),
        "'" + nowStr
      ];

      var impKey = noInduk.toLowerCase();
      var rowNum = existMap[impKey];
      if (rowNum && rowNum >= 2) {
        sh.getRange(rowNum, 1, 1, HEADERS_TAHAP_1.Siswa.length).setValues([rowArr]);
        updated++;
      } else if (pendingImpIdx[impKey] !== undefined) {
        toAppend[pendingImpIdx[impKey]] = rowArr;
        updated++;
      } else {
        pendingImpIdx[impKey] = toAppend.length;
        toAppend.push(rowArr);
        inserted++;
      }
    }

    if (toAppend.length > 0) {
      var startR = Math.max(sh.getLastRow(), 1) + 1;
      sh.getRange(startR, 1, toAppend.length, HEADERS_TAHAP_1.Siswa.length).setValues(toAppend);
    }

    seedKelasFromStudents_(ss);
    writeActivityLog_(ss, {
      email: user.email,
      nama: user.nama,
      peran: user.peran,
      aksi: 'IMPOR_SISWA',
      targetSheet: SHEET_NAMES_TAHAP_1.SISWA,
      idData: 'BATCH-' + rows.length,
      ringkasan: 'Impor siswa: ' + inserted + ' baru, ' + updated + ' diperbarui, ' + skipped + ' dilewati.'
    });

    return { status: 'success', inserted: inserted, updated: updated, skipped: skipped };
  } finally {
    lock.releaseLock();
  }
}

function apiGetDailyAttendance(sessionToken, kelas, tanggal) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var user = resolveAuthSession_(ss, sessionToken);
  var allowedClasses = getAllowedClassesForUser_(user);

  var cleanKelas = String(kelas || '').trim().toUpperCase();
  var cleanTgl = normalizeStudentDate_(tanggal);
  if (allowedClasses !== null && allowedClasses.length === 0) {
    throw new Error('Akun Guru Anda belum memiliki akses kelas aktif pada Kelas_Diampu. Hubungi Admin/TU.');
  }
  if (!cleanKelas || !cleanTgl) {
    throw new Error('Kelas dan Tanggal wajib dipilih.');
  }
  if (allowedClasses !== null && allowedClasses.indexOf(cleanKelas) === -1) {
    throw new Error('Anda tidak memiliki akses untuk kelas ' + cleanKelas + '.');
  }

  var students = crudList_(ss, SHEET_NAMES_TAHAP_1.SISWA).filter(function(s) {
    return String(s.Status_Siswa || '').toLowerCase() === 'aktif' &&
      String(s.Kelas_Saat_Ini || '').trim().toUpperCase() === cleanKelas;
  });

  students.sort(function(a, b) {
    return String(a.Nama_Lengkap || '').localeCompare(String(b.Nama_Lengkap || ''));
  });

  var absensiRows = crudList_(ss, SHEET_NAMES_TAHAP_1.ABSENSI_SISWA).filter(function(a) {
    return a.Tanggal === cleanTgl && String(a.Kelas || '').toUpperCase() === cleanKelas;
  });

  var absMap = {};
  for (var i = 0; i < absensiRows.length; i++) {
    absMap[String(absensiRows[i].NO_Induk || '').trim().toLowerCase()] = absensiRows[i];
  }

  var merged = students.map(function(s) {
    var ex = absMap[String(s.NO_Induk || '').trim().toLowerCase()];
    return {
      NO_Induk: s.NO_Induk,
      Nama_Siswa: s.Nama_Lengkap,
      JK: s.JK,
      Status_Kehadiran: ex ? ex.Status_Kehadiran : 'Hadir',
      Keterangan: ex ? ex.Keterangan : '',
      sudahTersimpan: Boolean(ex)
    };
  });

  return {
    kelas: cleanKelas,
    tanggal: cleanTgl,
    sudahDiabsen: absensiRows.length > 0,
    canSave: user.peran !== ROLES_ADMIN.KEPSEK,
    rows: merged
  };
}

function apiSaveDailyAttendance(sessionToken, kelas, tanggal, entries) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var user = resolveAuthSession_(ss, sessionToken);
  requireRole_(user, [ROLES_ADMIN.ADMIN, ROLES_ADMIN.GURU, ROLES_ADMIN.KESISWAAN]);

  var cleanKelas = String(kelas || '').trim().toUpperCase();
  var cleanTgl = normalizeStudentDate_(tanggal);
  var allowedClasses = getAllowedClassesForUser_(user);
  if (allowedClasses !== null && allowedClasses.length === 0) {
    throw new Error('Akses ditolak: akun Guru Anda belum memiliki akses kelas aktif pada Kelas_Diampu.');
  }
  if (allowedClasses !== null && allowedClasses.indexOf(cleanKelas) === -1) {
    throw new Error('Akses ditolak untuk menyimpan absensi kelas ' + cleanKelas + '.');
  }
  if (!cleanKelas || !cleanTgl || !Array.isArray(entries) || entries.length === 0) {
    throw new Error('Data absensi kelas tidak lengkap.');
  }

  var validStatuses = ['Hadir', 'Sakit', 'Izin', 'Izin Pondok', 'Alpa'];
  var bulan = cleanTgl.slice(0, 7);
  var taList = crudList_(ss, SHEET_NAMES_TAHAP_1.TAHUN_AJARAN);
  var taAktif = taList.filter(function(t) { return String(t.Status || '').toLowerCase() === 'aktif'; })[0] || {};
  var tahunAjaran = String(taAktif.Tahun_Ajaran || '2026/2027');
  var semester = String(taAktif.Semester || 'Ganjil');
  var nowStr = Utilities.formatDate(new Date(), getSchoolTimeZone(ss), 'yyyy-MM-dd HH:mm:ss');

  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(30000);
  } catch (e) {
    throw new Error('Server sedang sibuk menyimpan absensi lain. Coba lagi sebentar.');
  }

  try {
    var sh = ss.getSheetByName(SHEET_NAMES_TAHAP_1.ABSENSI_SISWA);
    var existing = readTableAsObjects_(sh);
    var existMap = {};
    for (var i = 0; i < existing.rows.length; i++) {
      var r = existing.rows[i];
      var key = r.Tanggal + '|' + String(r.NO_Induk || '').trim().toLowerCase();
      existMap[key] = r._rowNumber;
    }

    var toAppend = [];
    var pendingAttIdx = {};
    var updated = 0;

    for (var e = 0; e < entries.length; e++) {
      var item = entries[e];
      var noInduk = String(item.NO_Induk || '').trim();
      var namaSiswa = String(item.Nama_Siswa || '').trim();
      if (!noInduk || !namaSiswa) continue;

      var status = validStatuses.indexOf(item.Status_Kehadiran) > -1 ? item.Status_Kehadiran : 'Hadir';
      var idAbs = 'ABS-' + cleanTgl.replace(/-/g, '') + '-' + noInduk;
      var rowVals = [
        idAbs,
        "'" + cleanTgl,
        "'" + bulan,
        "'" + tahunAjaran,
        semester,
        cleanKelas,
        "'" + noInduk,
        namaSiswa,
        status,
        String(item.Keterangan || '').trim(),
        user.nama + ' (' + user.peran + ')',
        "'" + nowStr
      ];

      var k = cleanTgl + '|' + noInduk.toLowerCase();
      if (existMap[k] && existMap[k] >= 2) {
        sh.getRange(existMap[k], 1, 1, 12).setValues([rowVals]);
        updated++;
      } else if (pendingAttIdx[k] !== undefined) {
        toAppend[pendingAttIdx[k]] = rowVals;
      } else {
        pendingAttIdx[k] = toAppend.length;
        toAppend.push(rowVals);
      }
    }

    if (toAppend.length > 0) {
      var startR = Math.max(sh.getLastRow(), 1) + 1;
      sh.getRange(startR, 1, toAppend.length, 12).setValues(toAppend);
    }

    writeActivityLog_(ss, {
      email: user.email,
      nama: user.nama,
      peran: user.peran,
      aksi: 'SIMPAN_ABSENSI_KELAS',
      targetSheet: SHEET_NAMES_TAHAP_1.ABSENSI_SISWA,
      idData: cleanTgl + '_' + cleanKelas,
      ringkasan: 'Absensi ' + cleanKelas + ' tgl ' + cleanTgl + ': ' + toAppend.length + ' baru, ' + updated + ' diperbarui.'
    });

    return { status: 'success', inserted: toAppend.length, updated: updated };
  } finally {
    lock.releaseLock();
  }
}

function apiGetMonthlyRecap(sessionToken, kelas, bulan) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var user = resolveAuthSession_(ss, sessionToken);
  var allowedClasses = getAllowedClassesForUser_(user);

  var cleanKelas = String(kelas || '').trim().toUpperCase();
  var cleanBulan = String(bulan || '').trim();
  if (allowedClasses !== null && allowedClasses.length === 0) {
    throw new Error('Akun Guru Anda belum memiliki akses kelas aktif pada Kelas_Diampu. Hubungi Admin/TU.');
  }
  if (!cleanKelas || !/^\d{4}-\d{2}$/.test(cleanBulan)) {
    throw new Error('Kelas dan Bulan (YYYY-MM) wajib dipilih.');
  }
  if (cleanKelas !== 'SEMUA' && allowedClasses !== null && allowedClasses.indexOf(cleanKelas) === -1) {
    throw new Error('Akses ditolak untuk melihat rekap kelas ' + cleanKelas + '.');
  }

  var students = crudList_(ss, SHEET_NAMES_TAHAP_1.SISWA).filter(function(s) {
    if (String(s.Status_Siswa || '').toLowerCase() !== 'aktif') return false;
    var sk = String(s.Kelas_Saat_Ini || '').trim().toUpperCase();
    if (cleanKelas !== 'SEMUA' && sk !== cleanKelas) return false;
    if (allowedClasses !== null && allowedClasses.indexOf(sk) === -1) return false;
    return true;
  });

  var absensi = crudList_(ss, SHEET_NAMES_TAHAP_1.ABSENSI_SISWA).filter(function(a) {
    if (String(a.Bulan || '') !== cleanBulan) return false;
    var ak = String(a.Kelas || '').trim().toUpperCase();
    if (cleanKelas !== 'SEMUA' && ak !== cleanKelas) return false;
    if (allowedClasses !== null && allowedClasses.indexOf(ak) === -1) return false;
    return true;
  });

  var counter = {};
  for (var i = 0; i < absensi.length; i++) {
    var rec = absensi[i];
    var ni = String(rec.NO_Induk || '').trim().toLowerCase();
    if (!counter[ni]) {
      counter[ni] = { H: 0, S: 0, I: 0, IP: 0, A: 0 };
    }
    var st = String(rec.Status_Kehadiran || '');
    if (st === 'Hadir') counter[ni].H++;
    else if (st === 'Sakit') counter[ni].S++;
    else if (st === 'Izin') counter[ni].I++;
    else if (st === 'Izin Pondok') counter[ni].IP++;
    else if (st === 'Alpa') counter[ni].A++;
  }

  var rows = students.map(function(s) {
    var c = counter[String(s.NO_Induk || '').trim().toLowerCase()] || { H: 0, S: 0, I: 0, IP: 0, A: 0 };
    var total = c.H + c.S + c.I + c.IP + c.A;
    var pct = total > 0 ? Math.round((c.H / total) * 100) : 0;
    return {
      NO_Induk: s.NO_Induk,
      Nama_Lengkap: s.Nama_Lengkap,
      Kelas: s.Kelas_Saat_Ini,
      JK: s.JK,
      H: c.H,
      S: c.S,
      I: c.I,
      IP: c.IP,
      A: c.A,
      Total: total,
      Persentase: pct
    };
  });

  rows.sort(function(a, b) {
    if (a.Kelas !== b.Kelas) return String(a.Kelas).localeCompare(String(b.Kelas));
    return String(a.Nama_Lengkap).localeCompare(String(b.Nama_Lengkap));
  });

  return { kelas: cleanKelas, bulan: cleanBulan, rows: rows };
}

function apiGetTeacherAttendance(sessionToken, tanggalTarget) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var user = resolveAuthSession_(ss, sessionToken);
  requireRole_(user, [ROLES_ADMIN.ADMIN, ROLES_ADMIN.KEPSEK]);

  var logs = getLogData(ss);
  var filterDate = tanggalTarget ? normalizeStudentDate_(tanggalTarget) : '';
  if (filterDate) {
    logs = logs.filter(function(l) { return l.tanggal === filterDate; });
  } else {
    logs = logs.slice(-200).reverse();
  }
  return { logs: logs };
}

function apiGetGuruDirectory(sessionToken) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  resolveAuthSession_(ss, sessionToken);
  syncGuruStafFromMaster_(ss);
  var rows = crudList_(ss, SHEET_NAMES_TAHAP_1.GURU_STAF);
  return { rows: rows };
}

function apiGetUsers(sessionToken) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var user = resolveAuthSession_(ss, sessionToken);
  requireRole_(user, [ROLES_ADMIN.ADMIN, ROLES_ADMIN.KEPSEK]);
  return { users: crudList_(ss, SHEET_NAMES_TAHAP_1.PENGGUNA), canEdit: user.peran === ROLES_ADMIN.ADMIN };
}

function apiSaveUser(sessionToken, payload) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var user = resolveAuthSession_(ss, sessionToken);
  requireRole_(user, [ROLES_ADMIN.ADMIN]);

  if (!payload || !payload.Email_Google || !payload.Nama_Lengkap || !payload.Peran) {
    throw new Error('Email Google, Nama Lengkap, dan Peran wajib diisi.');
  }
  var id = String(payload.ID_Pengguna || ('USR-' + Date.now())).trim();
  var peranClean = String(payload.Peran).trim();
  var kelasDiampuClean = String(payload.Kelas_Diampu || '').trim().toUpperCase();
  // Hanya peran non-Guru yang boleh memakai SEMUA
  if (peranClean === ROLES_ADMIN.GURU && (kelasDiampuClean === 'SEMUA' || kelasDiampuClean === '*')) {
    throw new Error('Untuk peran Guru tidak diperbolehkan memakai SEMUA. Sebutkan daftar kelas (misal: 7A, 7B) atau kosongkan.');
  }
  if (!kelasDiampuClean && peranClean !== ROLES_ADMIN.GURU) {
    kelasDiampuClean = 'SEMUA';
  }
  return crudUpsertByKey_(ss, SHEET_NAMES_TAHAP_1.PENGGUNA, 'Email_Google', {
    ID_Pengguna: id,
    Email_Google: String(payload.Email_Google).trim().toLowerCase(),
    Nama_Lengkap: String(payload.Nama_Lengkap).trim(),
    Peran: peranClean,
    Kelas_Diampu: kelasDiampuClean,
    Mapel_Diampu: String(payload.Mapel_Diampu || '-').trim(),
    Status_Aktif: String(payload.Status_Aktif || 'Aktif').trim()
  }, user, 'KELOLA_PENGGUNA');
}

function apiGetActivityLogs(sessionToken, limitCount) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var user = resolveAuthSession_(ss, sessionToken);
  requireRole_(user, [ROLES_ADMIN.ADMIN, ROLES_ADMIN.KEPSEK]);
  var logs = crudList_(ss, SHEET_NAMES_TAHAP_1.LOG_AKTIVITAS);
  var limit = Math.min(Math.max(parseInt(limitCount || 100, 10), 10), 300);
  return { logs: logs.slice(-limit).reverse() };
}

/**
 * ============================================================================
 * 5B. ROUTER API PORTAL WEB STATIS GITHUB (doPost action: portal_*)
 * Seluruh data siswa, absensi, dan pengguna hanya bisa diakses dengan token valid
 * ============================================================================
 */
function handlePortalPost_(ss, action, payload) {
  try {
    var token = payload.sessionToken || '';

    if (action === 'portal_ping') {
      ensureTahap1Sheets_(ss);
      var legacySiswa = findSheetFlexible(ss, [SHEET_NAMES_TAHAP_1.LEGACY_SISWA, 'DATABASE', 'Data Siswa'], ['database 03']);
      var siswaSh = ss.getSheetByName(SHEET_NAMES_TAHAP_1.SISWA);
      return createJsonResponse({
        status: 'success',
        message: 'Terhubung ke Google Apps Script SMP Nurul Abror Al-Robbaniyin.',
        spreadsheetName: ss.getName(),
        hasLegacySiswa: Boolean(legacySiswa),
        siswaRowCount: siswaSh ? Math.max(siswaSh.getLastRow() - 1, 0) : 0
      });
    }

    if (action === 'portal_login') {
      var loginRes = apiLoginWithEmailPin(payload.email, payload.pin);
      return createJsonResponse({
        status: 'success',
        sessionToken: loginRes.sessionToken,
        user: loginRes.user
      });
    }

    if (action === 'portal_logout') {
      var cleanTok = String(token || '').trim();
      if (cleanTok) {
        var sessCache = CacheService.getScriptCache();
        var sessRaw = sessCache.get('SESS_' + cleanTok);
        sessCache.remove('SESS_' + cleanTok);
        if (sessRaw) {
          try {
            var sessObj = JSON.parse(sessRaw);
            var uOut = findUserByEmail_(ss, sessObj.email);
            writeActivityLog_(ss, {
              email: sessObj.email || '-',
              nama: uOut ? uOut.nama : '-',
              peran: (uOut && uOut.peran) || sessObj.peran || '-',
              aksi: 'LOGOUT',
              targetSheet: SHEET_NAMES_TAHAP_1.PENGGUNA,
              idData: uOut ? uOut.id : '-',
              ringkasan: 'Keluar dari sesi portal administrasi sekolah'
            });
          } catch (logErr) {}
        }
      }
      return createJsonResponse({ status: 'success', message: 'Berhasil keluar dari sesi.' });
    }

    if (action === 'portal_check_session') {
      var uCheck = resolvePortalToken_(ss, token);
      return createJsonResponse({ status: 'success', authenticated: true, user: uCheck });
    }

    if (action === 'portal_run_setup') {
      resolvePortalToken_(ss, token);
      var setupOut = apiRunSetupAndNormalize(token);
      return createJsonResponse({ status: 'success', data: setupOut });
    }

    if (action === 'portal_dashboard') {
      return createJsonResponse({ status: 'success', data: apiGetDashboard(token) });
    }

    if (action === 'portal_get_students') {
      return createJsonResponse({ status: 'success', data: apiGetStudents(token, payload.filters || {}) });
    }

    if (action === 'portal_save_student') {
      return createJsonResponse({ status: 'success', data: apiSaveStudent(token, payload.data || {}) });
    }

    if (action === 'portal_toggle_student_status') {
      return createJsonResponse({
        status: 'success',
        data: apiToggleStudentStatus(token, payload.noInduk, payload.newStatus)
      });
    }

    if (action === 'portal_import_students') {
      return createJsonResponse({
        status: 'success',
        data: apiImportStudents(token, payload.rows || [])
      });
    }

    if (action === 'portal_get_daily_attendance') {
      return createJsonResponse({
        status: 'success',
        data: apiGetDailyAttendance(token, payload.kelas, payload.tanggal)
      });
    }

    if (action === 'portal_save_daily_attendance') {
      return createJsonResponse({
        status: 'success',
        data: apiSaveDailyAttendance(token, payload.kelas, payload.tanggal, payload.entries || [])
      });
    }

    if (action === 'portal_get_monthly_recap') {
      return createJsonResponse({
        status: 'success',
        data: apiGetMonthlyRecap(token, payload.kelas, payload.bulan)
      });
    }

    if (action === 'portal_get_teacher_attendance') {
      return createJsonResponse({
        status: 'success',
        data: apiGetTeacherAttendance(token, payload.tanggal || '')
      });
    }

    if (action === 'portal_get_guru_directory') {
      return createJsonResponse({
        status: 'success',
        data: apiGetGuruDirectory(token)
      });
    }

    if (action === 'portal_get_users') {
      return createJsonResponse({ status: 'success', data: apiGetUsers(token) });
    }

    if (action === 'portal_save_user') {
      return createJsonResponse({ status: 'success', data: apiSaveUser(token, payload.data || {}) });
    }

    if (action === 'portal_unlock_user') {
      return createJsonResponse({ status: 'success', data: apiUnlockUserLogin(token, payload.email) });
    }

    if (action === 'portal_get_activity_logs') {
      return createJsonResponse({
        status: 'success',
        data: apiGetActivityLogs(token, payload.limit || 100)
      });
    }

    return createJsonResponse({ status: 'error', message: 'Aksi portal tidak dikenali: ' + action });
  } catch (err) {
    return createJsonResponse({
      status: 'error',
      message: (err && err.message) ? err.message : String(err)
    });
  }
}

/**
 * ============================================================================
 * 6. BAGIAN PRESENSI GURU LAMA (Ditingkatkan dengan LockService & Proteksi Tab)
 * ============================================================================
 */
function doPost(e) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    ensureSheets(ss);

    var contents = (e && e.postData && e.postData.contents) ? e.postData.contents : '{}';
    var payload = JSON.parse(contents);
    var action = String(payload.action || '').trim();

    if (action.indexOf('portal_') === 0) {
      return handlePortalPost_(ss, action, payload);
    }

    if (action === 'addLog') {
      var data = payload.data;
      if (!data || !data.nama || !data.tanggal) {
        return createJsonResponse({ status: 'error', message: 'Field Nama dan Tanggal wajib diisi.' });
      }
      var addLock = LockService.getScriptLock();
      try {
        addLock.waitLock(30000);
      } catch (lockErr) {
        return createJsonResponse({ status: 'error', message: 'Server sedang sibuk memproses presensi lain. Coba beberapa saat lagi.' });
      }
      try {
        var logSheet = findLegacyLogSheet_(ss);
        if (!logSheet) {
          logSheet = ss.insertSheet('Log_Presensi');
        }
        ensureLogHeaders(logSheet);

        var rows = logSheet.getDataRange().getValues();
        var keyMap = {};
        for (var i = 1; i < rows.length; i++) {
          var rNama = String(rows[i][4] || '').trim().toLowerCase();
          var rTanggal = formatDate(rows[i][2]).trim();
          if (rNama && rTanggal) {
            keyMap[rNama + '_' + rTanggal] = i + 1;
          }
        }

        var itemKey = String(data.nama).trim().toLowerCase() + '_' + String(data.tanggal).trim();
        var nextId = data.id || ('ID-' + Date.now());
        var bStaf = data.batasStaf ? ("'" + String(data.batasStaf).replace(/^'/, '')) : '';
        var bMengajar = data.batasMengajar ? ("'" + String(data.batasMengajar).replace(/^'/, '')) : '';
        var rowData = [
          nextId,
          data.timestamp || new Date().toISOString(),
          data.tanggal,
          data.hari,
          data.nama,
          data.jabatan || '-',
          data.mapelHariIni || '-',
          data.jamDatang || '-',
          data.status || 'Tepat Waktu',
          data.keterangan || '',
          data.peran || '',
          bStaf,
          data.statusStaf || '',
          bMengajar,
          data.statusMengajar || ''
        ];

        if (keyMap[itemKey]) {
          logSheet.getRange(keyMap[itemKey], 1, 1, 15).setValues([rowData]);
          return createJsonResponse({ status: 'success', message: 'Data presensi berhasil diperbarui di Google Sheets.', id: nextId });
        } else {
          logSheet.appendRow(rowData);
          return createJsonResponse({ status: 'success', message: 'Data presensi berhasil disimpan ke Google Sheets.', id: nextId });
        }
      } finally {
        addLock.releaseLock();
      }

    } else if (action === 'batchUpsert') {
      var logs = payload.logs || payload.data || [];
      if (!Array.isArray(logs) || logs.length === 0) {
        return createJsonResponse({ status: 'error', message: 'Tidak ada data presensi yang dikirim.' });
      }
      var batchLock = LockService.getScriptLock();
      try {
        batchLock.waitLock(30000);
      } catch (lockErr) {
        return createJsonResponse({ status: 'error', message: 'Server sedang sibuk memproses presensi lain. Coba beberapa saat lagi.' });
      }
      try {
        var logSheet = findLegacyLogSheet_(ss);
        if (!logSheet) logSheet = ss.insertSheet('Log_Presensi');
        ensureLogHeaders(logSheet);

        var rows = logSheet.getDataRange().getValues();
        var keyMap = {};
        var lastContentRow = 1;
        for (var i = 1; i < rows.length; i++) {
          var rowHasContent = false;
          for (var c = 0; c < rows[i].length; c++) {
            if (rows[i][c] !== '' && rows[i][c] !== null && rows[i][c] !== undefined) {
              rowHasContent = true;
              break;
            }
          }
          if (rowHasContent) lastContentRow = i + 1;
          var rNama = String(rows[i][4] || '').trim().toLowerCase();
          var rTanggal = formatDate(rows[i][2]).trim();
          if (rNama && rTanggal) keyMap[rNama + '_' + rTanggal] = i + 1;
        }

        var updatedCount = 0;
        var insertedCount = 0;
        var appendBatch = [];
        var pendingBatchIdx = {};

        for (var k = 0; k < logs.length; k++) {
          var item = logs[k];
          if (!item.nama || !item.tanggal) continue;
          var itemKey = String(item.nama).trim().toLowerCase() + '_' + String(item.tanggal).trim();
          var nextId = item.id || ('ID-' + Date.now() + '-' + k);
          var timestamp = item.timestamp || new Date().toISOString();
          var bStaf = item.batasStaf ? ("'" + String(item.batasStaf).replace(/^'/, '')) : '';
          var bMengajar = item.batasMengajar ? ("'" + String(item.batasMengajar).replace(/^'/, '')) : '';
          var rowData = [
            nextId, timestamp, item.tanggal, item.hari, item.nama,
            item.jabatan || '-', item.mapelHariIni || '-', item.jamDatang || '-',
            item.status || 'Tepat Waktu', item.keterangan || '', item.peran || '',
            bStaf, item.statusStaf || '', bMengajar, item.statusMengajar || ''
          ];

          if (keyMap[itemKey]) {
            logSheet.getRange(keyMap[itemKey], 1, 1, 15).setValues([rowData]);
            updatedCount++;
          } else if (pendingBatchIdx[itemKey] !== undefined) {
            appendBatch[pendingBatchIdx[itemKey]] = rowData;
          } else {
            pendingBatchIdx[itemKey] = appendBatch.length;
            appendBatch.push(rowData);
            insertedCount++;
          }
        }

        if (appendBatch.length > 0) {
          var startAppendRow = Math.max(lastContentRow, 1) + 1;
          logSheet.getRange(startAppendRow, 1, appendBatch.length, 15).setValues(appendBatch);
        }

        return createJsonResponse({
          status: 'success',
          message: 'Batch presensi berhasil diproses: ' + insertedCount + ' data baru, ' + updatedCount + ' data diperbarui.',
          inserted: insertedCount,
          updated: updatedCount,
          total: insertedCount + updatedCount
        });
      } finally {
        batchLock.releaseLock();
      }

    } else if (action === 'batchAutoAlpa') {
      var autoLogs = payload.logs || payload.data || [];
      if (!Array.isArray(autoLogs) || autoLogs.length === 0) {
        return createJsonResponse({ status: 'success', inserted: 0, skipped: 0, message: 'Tidak ada kandidat auto-alpa.' });
      }
      var autoLock = LockService.getScriptLock();
      try {
        autoLock.waitLock(30000);
      } catch (lockErr) {
        return createJsonResponse({ status: 'error', message: 'Server sedang sibuk. Coba beberapa saat lagi.' });
      }
      try {
        var autoLogSheet = findLegacyLogSheet_(ss);
        if (!autoLogSheet) autoLogSheet = ss.insertSheet('Log_Presensi');
        ensureLogHeaders(autoLogSheet);

        var existAutoRows = autoLogSheet.getDataRange().getValues();
        var existKeyMap = {};
        var lastAutoContentRow = 1;
        for (var ai = 1; ai < existAutoRows.length; ai++) {
          var rowAny = false;
          for (var ac = 0; ac < existAutoRows[ai].length; ac++) {
            if (existAutoRows[ai][ac] !== '' && existAutoRows[ai][ac] !== null && existAutoRows[ai][ac] !== undefined) {
              rowAny = true;
              break;
            }
          }
          if (rowAny) lastAutoContentRow = ai + 1;
          var aNama = String(existAutoRows[ai][4] || '').trim().toLowerCase();
          var aTgl = formatDate(existAutoRows[ai][2]).trim();
          if (aNama && aTgl) existKeyMap[aNama + '_' + aTgl] = true;
        }

        var batchCfg = getSettingsData(ss) || {};
        var activeCutiList = getCutiData(ss).filter(function(c) {
          return !c.statusPengajuan || c.statusPengajuan === 'Aktif';
        });

        var toAppendAuto = [];
        var skippedAuto = 0;
        for (var al = 0; al < autoLogs.length; al++) {
          var alItem = autoLogs[al];
          if (!alItem || !alItem.nama || !alItem.tanggal) continue;
          var alNamaNorm = String(alItem.nama).trim().toLowerCase();
          var alTglStr = formatDate(alItem.tanggal).trim();
          if (isHolidayDateGs(alTglStr, batchCfg)) { skippedAuto++; continue; }
          var alKey = alNamaNorm + '_' + alTglStr;
          if (existKeyMap[alKey]) { skippedAuto++; continue; }
          var hasCutiOnDate = activeCutiList.some(function(c) {
            return String(c.nama || '').trim().toLowerCase() === alNamaNorm &&
              c.tanggalMulai && alTglStr >= c.tanggalMulai && alTglStr <= (c.tanggalSelesai || c.tanggalMulai);
          });
          if (hasCutiOnDate) { skippedAuto++; continue; }

          existKeyMap[alKey] = true;
          var alBStaf = alItem.batasStaf ? ("'" + String(alItem.batasStaf).replace(/^'/, '')) : '';
          var alBMengajar = alItem.batasMengajar ? ("'" + String(alItem.batasMengajar).replace(/^'/, '')) : '';
          toAppendAuto.push([
            alItem.id || ('AUTO-ALPA-' + alTglStr + '-' + al),
            alItem.timestamp || new Date().toISOString(),
            alTglStr,
            alItem.hari || '',
            String(alItem.nama).trim(),
            alItem.jabatan || '-',
            alItem.mapelHariIni || '-',
            alItem.jamDatang || '-',
            alItem.status || 'Alpa',
            alItem.keterangan || '[Otomatis Sistem: Tidak Hadir]',
            alItem.peran || '',
            alBStaf,
            alItem.statusStaf || 'Alpa',
            alBMengajar,
            alItem.statusMengajar || '-'
          ]);
        }

        if (toAppendAuto.length > 0) {
          var startAutoRow = Math.max(lastAutoContentRow, 1) + 1;
          autoLogSheet.getRange(startAutoRow, 1, toAppendAuto.length, 15).setValues(toAppendAuto);
        }

        return createJsonResponse({
          status: 'success',
          inserted: toAppendAuto.length,
          skipped: skippedAuto,
          message: 'Auto-Alpa selesai: ' + toAppendAuto.length + ' Tidak Hadir dicatat, ' + skippedAuto + ' sudah ada/cuti.'
        });
      } finally {
        autoLock.releaseLock();
      }

    } else if (action === 'deleteLog') {
      var delLogLock = LockService.getScriptLock();
      try {
        delLogLock.waitLock(30000);
      } catch (lockErr) {
        return createJsonResponse({ status: 'error', message: 'Server sedang sibuk. Coba beberapa saat lagi.' });
      }
      try {
        var logId = payload.id;
        var logSheet = findLegacyLogSheet_(ss);
        if (logSheet) {
          var rows = logSheet.getDataRange().getValues();
          for (var i = 1; i < rows.length; i++) {
            if (String(rows[i][0]) === String(logId)) {
              logSheet.deleteRow(i + 1);
              return createJsonResponse({ status: 'success', message: 'Data berhasil dihapus dari Google Sheets.' });
            }
          }
        }
        return createJsonResponse({ status: 'error', message: 'ID Log tidak ditemukan.' });
      } finally {
        delLogLock.releaseLock();
      }

    } else if (action === 'seedMaster') {
      var seedRole = null;
      try { seedRole = checkPin(payload.pin); } catch (err) {
        return createJsonResponse({ status: 'error', message: err.message || String(err) });
      }
      if (payload.pin !== undefined && seedRole !== 'admin' && seedRole !== 'kurikulum') {
        return createJsonResponse({ status: 'error', message: 'Akses ditolak: PIN admin diperlukan.' });
      }
      var seedLock = LockService.getScriptLock();
      try {
        seedLock.waitLock(30000);
      } catch (lockErr) {
        return createJsonResponse({ status: 'error', message: 'Server sedang sibuk. Coba beberapa saat lagi.' });
      }
      try {
        var masterSheet = findLegacyMasterSheet_(ss);
        if (!masterSheet) masterSheet = ss.insertSheet('Master_Guru_Staf');
        var masterData = payload.masterData || [];
        var rowsToSeed = [[
          'No', 'Nama (Guru dan Staf)', 'Jabatan Struktural',
          'Mapel Diampu - Sabtu', 'Mapel Diampu - Ahad', 'Mapel Diampu - Senin',
          'Mapel Diampu - Selasa', 'Mapel Diampu - Rabu', 'Mapel Diampu - Kamis',
          'Kode Guru', 'Peran Presensi'
        ]];
        for (var j = 0; j < masterData.length; j++) {
          var m = masterData[j];
          rowsToSeed.push([
            m.no, m.nama, m.jabatan,
            m.mapelSabtu, m.mapelAhad, m.mapelSenin,
            m.mapelSelasa, m.mapelRabu, m.mapelKamis,
            (m.kodeGuru !== undefined && m.kodeGuru !== null) ? m.kodeGuru : '',
            (m.peran !== undefined && m.peran !== null) ? m.peran : ''
          ]);
        }
        masterSheet.clearContents();
        masterSheet.getRange(1, 1, rowsToSeed.length, 11).setValues(rowsToSeed);
        return createJsonResponse({ status: 'success', message: 'Master data berhasil diperbarui di Google Sheets.' });
      } finally {
        seedLock.releaseLock();
      }

    } else if (action === 'verifyPin') {
      try {
        var role = checkPin(payload.pin);
        if (!role) return createJsonResponse({ status: 'error', message: 'PIN tidak sesuai! Silakan coba lagi.' });
        return createJsonResponse({ status: 'success', role: role });
      } catch (err) {
        return createJsonResponse({ status: 'error', message: err.message || String(err) });
      }

    } else if (action === 'saveJadwal') {
      var authRole = null;
      try { authRole = checkPin(payload.pin); } catch (err) {
        return createJsonResponse({ status: 'error', message: err.message || String(err) });
      }
      if (authRole !== 'admin' && authRole !== 'kurikulum') {
        return createJsonResponse({ status: 'error', message: 'Akses ditolak: PIN tidak valid untuk menyimpan jadwal.' });
      }
      var rows = payload.rows;
      var tahunAjaran = String(payload.tahunAjaran || '2026/2027').trim();
      var semester = String(payload.semester || 'Ganjil').trim();
      var catatan = String(payload.catatan || '').trim();
      if (!Array.isArray(rows) || rows.length === 0) {
        return createJsonResponse({ status: 'error', message: 'Data baris jadwal kosong.' });
      }

      var validDays = ['Sabtu', 'Ahad', 'Senin', 'Selasa', 'Rabu', 'Kamis'];
      var validSessions = ['Jam I-II', 'Jam III-IV', 'Jam V-VI'];
      var errors = [];
      var classSlotMap = {};
      var teacherSlotMap = {};

      for (var i = 0; i < rows.length; i++) {
        var r = rows[i];
        var rowNum = i + 1;
        var hari = String(r.hari || '').trim();
        var sesi = String(r.sesi || '').trim();
        var kelas = String(r.kelas || '').trim();
        var rawKode = r.kodeGuru;
        var kodeGuru = parseInt(String(rawKode || ''), 10);
        var namaGuru = String(r.namaGuru || '').trim();
        var mapel = String(r.namaMapel || r.kodeMapel || r.mapel || r.mataPelajaran || '').trim();

        if (!hari || !sesi || !kelas || (rawKode === undefined || rawKode === null || rawKode === '') || !namaGuru || !mapel) {
          errors.push('Baris ' + rowNum + ': Field wajib tidak lengkap.');
        }
        if (isNaN(kodeGuru) || kodeGuru <= 0) {
          errors.push('Baris ' + rowNum + ': Kode Guru harus angka bulat positif.');
        }
        if (validDays.indexOf(hari) === -1) {
          errors.push('Baris ' + rowNum + ': Hari "' + hari + '" tidak valid.');
        }
        if (validSessions.indexOf(sesi) === -1) {
          errors.push('Baris ' + rowNum + ': Sesi "' + sesi + '" tidak valid.');
        }
        var classKey = hari.toLowerCase() + '|' + sesi.toLowerCase() + '|' + kelas.toLowerCase();
        if (classSlotMap[classKey]) {
          errors.push('Baris ' + rowNum + ': Duplikat slot Kelas ' + kelas + ' (' + hari + ' ' + sesi + ').');
        } else {
          classSlotMap[classKey] = rowNum;
        }
        if (!isNaN(kodeGuru) && kodeGuru > 0 && hari && sesi) {
          var teacherKey = hari.toLowerCase() + '|' + sesi.toLowerCase() + '|' + kodeGuru;
          if (teacherSlotMap[teacherKey]) {
            errors.push('Baris ' + rowNum + ': Guru [' + kodeGuru + '] bentrok kelas pada ' + hari + ' (' + sesi + ').');
          } else {
            teacherSlotMap[teacherKey] = { kelas: kelas, rowNum: rowNum };
          }
        }
      }

      if (errors.length > 0) {
        return createJsonResponse({ status: 'error', message: 'Validasi jadwal gagal.', errors: errors });
      }

      var lock = LockService.getScriptLock();
      try { lock.waitLock(30000); } catch (lockErr) {
        return createJsonResponse({ status: 'error', message: 'Server sedang sibuk. Coba beberapa saat lagi.' });
      }
      try {
        var jadwalSheet = findSheetFlexible(ss, ['Jadwal_Pelajaran', 'Jadwal Pelajaran', 'Jadwal'], ['jadwal']);
        if (!jadwalSheet) jadwalSheet = ss.insertSheet('Jadwal_Pelajaran');

        var headerCols = ['tahun_ajaran', 'semester', 'hari', 'sesi', 'jam_mulai', 'jam_selesai', 'kelas', 'kode_guru', 'nama_guru', 'kode_mapel', 'nama_mapel'];
        var oldValues = jadwalSheet.getDataRange().getValues();
        var matchingOldRows = [];
        var otherTermRows = [];

        if (oldValues.length > 1) {
          var hRow = oldValues[0].map(function(h) { return String(h).toLowerCase().trim().replace(/[\s\-]+/g, '_'); });
          var cTahun = hRow.findIndex(function(h) { return h.indexOf('tahun') > -1; });
          var cSem = hRow.findIndex(function(h) { return h.indexOf('semester') > -1; });
          if (cTahun === -1) cTahun = 0;
          if (cSem === -1) cSem = 1;

          for (var r = 1; r < oldValues.length; r++) {
            var rowVals = oldValues[r];
            var isAllEmpty = rowVals.every(function(v) { return !v || String(v).trim() === ''; });
            if (isAllEmpty) continue;
            var rTahun = String(rowVals[cTahun] || '').trim();
            var rSem = String(rowVals[cSem] || '').trim();
            if (rTahun.toLowerCase() === tahunAjaran.toLowerCase() && rSem.toLowerCase() === semester.toLowerCase()) {
              matchingOldRows.push(rowVals);
            } else {
              otherTermRows.push(rowVals);
            }
          }
        }

        if (matchingOldRows.length > 0) {
          var riwayatSheet = findSheetFlexible(ss, ['Jadwal_Riwayat'], ['riwayat']);
          if (!riwayatSheet) riwayatSheet = ss.insertSheet('Jadwal_Riwayat');
          if (riwayatSheet.getLastRow() === 0) {
            riwayatSheet.appendRow(['tahun_ajaran', 'semester', 'hari', 'sesi', 'jam_mulai', 'jam_selesai', 'kelas', 'kode_guru', 'nama_guru', 'kode_mapel', 'nama_mapel', 'diarsipkan_pada', 'oleh']);
          }
          var archiveStamp = Utilities.formatDate(new Date(), getSchoolTimeZone(ss), 'yyyy-MM-dd HH:mm:ss');
          var archiveRows = matchingOldRows.map(function(oldR) {
            var row11 = [];
            for (var colIdx = 0; colIdx < 11; colIdx++) row11.push(oldR[colIdx] !== undefined ? oldR[colIdx] : '');
            row11.push(archiveStamp, authRole);
            return row11;
          });
          riwayatSheet.getRange(riwayatSheet.getLastRow() + 1, 1, archiveRows.length, 13).setValues(archiveRows);
        }

        var newFormattedRows = rows.map(function(item) {
          var jMulai = String(item.jamMulai || '').trim();
          var jSelesai = String(item.jamSelesai || '').trim();
          if ((!jMulai || !jSelesai) && item.jam) {
            var p = String(item.jam).split('-');
            if (p.length === 2) {
              if (!jMulai) jMulai = p[0].trim().replace('.', ':');
              if (!jSelesai) jSelesai = p[1].trim().replace('.', ':');
            }
          }
          if (!jMulai || !jSelesai) {
            var sLabel = String(item.sesi || '').toLowerCase();
            if (sLabel.indexOf('i-ii') > -1) { jMulai = '07:30'; jSelesai = '08:30'; }
            else if (sLabel.indexOf('iii-iv') > -1) { jMulai = '08:30'; jSelesai = '09:30'; }
            else if (sLabel.indexOf('v-vi') > -1) { jMulai = '10:00'; jSelesai = '11:00'; }
          }
          var mapelName = String(item.namaMapel || item.mapel || item.mataPelajaran || item.kodeMapel || '-').trim();
          var mapelCode = String(item.kodeMapel || item.mapel || item.namaMapel || '-').trim();
          return [
            "'" + tahunAjaran, semester, String(item.hari || '').trim(), String(item.sesi || '').trim(),
            "'" + jMulai, "'" + jSelesai, String(item.kelas || '').trim(),
            parseInt(item.kodeGuru, 10), String(item.namaGuru || '').trim(), mapelCode, mapelName
          ];
        });

        var allRowsToWrite = [headerCols];
        for (var o = 0; o < otherTermRows.length; o++) {
          var oRow11 = [];
          for (var cI = 0; cI < 11; cI++) oRow11.push(otherTermRows[o][cI] !== undefined ? otherTermRows[o][cI] : '');
          allRowsToWrite.push(oRow11);
        }
        for (var n = 0; n < newFormattedRows.length; n++) allRowsToWrite.push(newFormattedRows[n]);

        jadwalSheet.clearContents();
        jadwalSheet.getRange(1, 1, allRowsToWrite.length, 11).setValues(allRowsToWrite);

        var logJadwalSheet = findSheetFlexible(ss, ['Jadwal_Log'], ['jadwal_log', 'log_jadwal']);
        if (!logJadwalSheet) logJadwalSheet = ss.insertSheet('Jadwal_Log');
        if (logJadwalSheet.getLastRow() === 0) logJadwalSheet.appendRow(['waktu', 'peran', 'tahun_ajaran', 'semester', 'jumlah_baris', 'catatan']);
        logJadwalSheet.appendRow([Utilities.formatDate(new Date(), getSchoolTimeZone(ss), 'yyyy-MM-dd HH:mm:ss'), authRole, "'" + tahunAjaran, semester, rows.length, catatan || '-']);

        return createJsonResponse({ status: 'success', message: 'Jadwal Pelajaran berhasil disimpan (' + rows.length + ' baris).', count: rows.length });
      } finally {
        lock.releaseLock();
      }

    } else if (action === 'getJadwal') {
      var jResult = getJadwalData(ss);
      return createJsonResponse({ status: 'success', rows: jResult.rows, jadwal: jResult.rows, jadwalAktif: jResult.jadwalAktif, terms: jResult.terms });

    } else if (action === 'setJadwalAktif') {
      var authRole2 = null;
      try { authRole2 = checkPin(payload.pin); } catch (err) {
        return createJsonResponse({ status: 'error', message: err.message || String(err) });
      }
      if (authRole2 !== 'admin' && authRole2 !== 'kurikulum') {
        return createJsonResponse({ status: 'error', message: 'Akses ditolak: PIN tidak valid untuk mengatur term aktif.' });
      }
      var thn = String(payload.tahunAjaran || '').trim();
      var sem = String(payload.semester || '').trim();
      if (!thn || !sem) return createJsonResponse({ status: 'error', message: 'Tahun Ajaran dan Semester wajib diisi.' });

      var setLock = LockService.getScriptLock();
      try { setLock.waitLock(30000); } catch (lockErr) {
        return createJsonResponse({ status: 'error', message: 'Server sedang sibuk. Coba beberapa saat lagi.' });
      }
      try {
        var settingsSheet = findSheetFlexible(ss, ['Pengaturan_Aplikasi', 'Pengaturan Aplikasi', 'Pengaturan', 'Settings'], ['pengaturan', 'setting']);
        if (!settingsSheet) { settingsSheet = ss.insertSheet('Pengaturan_Aplikasi'); settingsSheet.appendRow(['Key', 'Value']); }
        var sRows = settingsSheet.getDataRange().getValues();
        var foundThn = false;
        var foundSem = false;
        for (var sr = 1; sr < sRows.length; sr++) {
          var k = String(sRows[sr][0] || '').trim();
          if (k === 'jadwalTahunAjaran') { settingsSheet.getRange(sr + 1, 2).setValue("'" + thn); foundThn = true; }
          else if (k === 'jadwalSemester') { settingsSheet.getRange(sr + 1, 2).setValue("'" + sem); foundSem = true; }
        }
        if (!foundThn) settingsSheet.appendRow(['jadwalTahunAjaran', "'" + thn]);
        if (!foundSem) settingsSheet.appendRow(['jadwalSemester', "'" + sem]);
        return createJsonResponse({ status: 'success', message: 'Term aktif jadwal diatur ke ' + thn + ' ' + sem + '.', jadwalAktif: { tahunAjaran: thn, semester: sem } });
      } finally {
        setLock.releaseLock();
      }

    } else if (action === 'saveSettings') {
      var cfgLock = LockService.getScriptLock();
      try { cfgLock.waitLock(30000); } catch (lockErr) {
        return createJsonResponse({ status: 'error', message: 'Server sedang sibuk. Coba beberapa saat lagi.' });
      }
      try {
        var newSettings = payload.settings || payload.data || {};
        var settingsSheet2 = findSheetFlexible(ss, ['Pengaturan_Aplikasi', 'Pengaturan Aplikasi', 'Pengaturan', 'Settings'], ['pengaturan', 'setting']);
        if (!settingsSheet2) settingsSheet2 = ss.insertSheet('Pengaturan_Aplikasi');
        var rowsToSave = [['Key', 'Value']];
        var keys = Object.keys(newSettings);
        for (var s = 0; s < keys.length; s++) {
          var key = keys[s];
          if (key !== 'webAppUrl' && key !== 'adminPin') {
            var rawVal = newSettings[key];
            if (rawVal === undefined || rawVal === null) continue;
            var val = (typeof rawVal === 'object') ? JSON.stringify(rawVal) : String(rawVal);
            if (key === 'jamMasukThreshold' || key === 'schoolLatitude' || key === 'schoolLongitude') {
              rowsToSave.push([key, "'" + val]);
            } else {
              rowsToSave.push([key, val]);
            }
          }
        }
        settingsSheet2.clearContents();
        settingsSheet2.getRange(1, 1, rowsToSave.length, 2).setValues(rowsToSave);
        return createJsonResponse({ status: 'success', message: 'Pengaturan berhasil disimpan di Google Sheets.' });
      } finally {
        cfgLock.releaseLock();
      }

    } else if (action === 'saveCuti') {
      var cData = payload.data || payload;
      if (!cData || !cData.nama || !cData.tanggalMulai || !cData.tanggalSelesai) {
        return createJsonResponse({ status: 'error', message: 'Field Nama, Tanggal Mulai, dan Tanggal Selesai cuti wajib diisi.' });
      }
      var cutiLock = LockService.getScriptLock();
      try { cutiLock.waitLock(30000); } catch (lockErr) {
        return createJsonResponse({ status: 'error', message: 'Server sedang sibuk. Coba beberapa saat lagi.' });
      }
      try {
        var cutiSheet = ensureCutiSheet(ss);
        var cutiId = String(cData.id || ('CUTI-REC-' + Date.now())).trim();
        var rowVals = [
          cutiId,
          String(cData.waktuPengajuan || Utilities.formatDate(new Date(), getSchoolTimeZone(ss), 'yyyy-MM-dd HH:mm:ss')),
          String(cData.nama).trim(), String(cData.jabatan || '-').trim(), String(cData.peran || '-').trim(),
          String(cData.jenisCuti || 'Cuti').trim(), "'" + String(cData.tanggalMulai).trim(), "'" + String(cData.tanggalSelesai).trim(),
          Number(cData.jumlahHariEfektif) || 1, String(cData.cakupan || 'wajib_hadir').trim(),
          String(cData.guruPengganti || '-').trim() || '-', String(cData.nomorSurat || '-').trim() || '-',
          String(cData.catatan || '-').trim() || '-', String(cData.statusPengajuan || 'Aktif').trim()
        ];
        var existingRows = cutiSheet.getDataRange().getValues();
        var targetCutiRow = -1;
        for (var ci = 1; ci < existingRows.length; ci++) {
          if (String(existingRows[ci][0] || '').trim() === cutiId) { targetCutiRow = ci + 1; break; }
        }
        if (targetCutiRow > -1) cutiSheet.getRange(targetCutiRow, 1, 1, 14).setValues([rowVals]);
        else cutiSheet.appendRow(rowVals);
        return createJsonResponse({ status: 'success', message: 'Data pengajuan cuti berhasil disimpan ke Data_Cuti.', id: cutiId });
      } finally { cutiLock.releaseLock(); }

    } else if (action === 'deleteCuti') {
      var delId = String(payload.id || '').trim();
      var alsoDeleteLogs = payload.alsoDeleteLogs === true;
      var delNama = String(payload.nama || '').trim().toLowerCase();
      var delStart = String(payload.tanggalMulai || '').trim();
      var delEnd = String(payload.tanggalSelesai || '').trim();
      var delLock = LockService.getScriptLock();
      try { delLock.waitLock(30000); } catch (lockErr) {
        return createJsonResponse({ status: 'error', message: 'Server sedang sibuk. Coba beberapa saat lagi.' });
      }
      try {
        var cutiSheetDel = findSheetFlexible(ss, ['Data_Cuti', 'Data Cuti'], ['cuti']);
        var deletedCutiRows = 0;
        if (cutiSheetDel && delId) {
          var cRows = cutiSheetDel.getDataRange().getValues();
          for (var cr = cRows.length - 1; cr >= 1; cr--) {
            if (String(cRows[cr][0] || '').trim() === delId) { cutiSheetDel.deleteRow(cr + 1); deletedCutiRows++; }
          }
        }
        var deletedLogRows = 0;
        if (alsoDeleteLogs && delNama && delStart && delEnd) {
          var logSheetDel = findLegacyLogSheet_(ss);
          if (logSheetDel) {
            var lRows = logSheetDel.getDataRange().getValues();
            for (var lr = lRows.length - 1; lr >= 1; lr--) {
              var lNama = String(lRows[lr][4] || '').trim().toLowerCase();
              var lTgl = formatDate(lRows[lr][2]).trim();
              var lSt = String(lRows[lr][8] || '').trim().toLowerCase();
              if (lNama === delNama && lSt === 'cuti' && lTgl >= delStart && lTgl <= delEnd) {
                logSheetDel.deleteRow(lr + 1); deletedLogRows++;
              }
            }
          }
        }
        return createJsonResponse({ status: 'success', message: 'Data cuti dihapus.', deletedCutiRows: deletedCutiRows, deletedLogRows: deletedLogRows });
      } finally { delLock.releaseLock(); }

    } else if (action === 'batchSaveCuti') {
      var records = payload.records || payload.data || [];
      if (!Array.isArray(records) || records.length === 0) return createJsonResponse({ status: 'error', message: 'Tidak ada data cuti.' });
      var bCutiLock = LockService.getScriptLock();
      try { bCutiLock.waitLock(30000); } catch (lockErr) {
        return createJsonResponse({ status: 'error', message: 'Server sedang sibuk.' });
      }
      try {
        var bCutiSheet = ensureCutiSheet(ss);
        var existCuti = bCutiSheet.getDataRange().getValues();
        var existIdMap = {};
        var existSigMap = {};
        for (var ei = 1; ei < existCuti.length; ei++) {
          var eId = String(existCuti[ei][0] || '').trim();
          var eNama = String(existCuti[ei][2] || '').trim().toLowerCase();
          var eMulai = formatDate(existCuti[ei][6]).trim();
          var eSelesai = formatDate(existCuti[ei][7]).trim();
          if (eId) existIdMap[eId] = ei + 1;
          if (eNama && eMulai) existSigMap[eNama + '|' + eMulai + '|' + eSelesai] = ei + 1;
        }
        var bAppend = [];
        var pendingCutiIdx = {};
        var bUpdated = 0;
        for (var bi = 0; bi < records.length; bi++) {
          var rec = records[bi];
          if (!rec || !rec.nama || !rec.tanggalMulai) continue;
          var rId = String(rec.id || ('CUTI-REC-' + Date.now() + '-' + bi)).trim();
          var rMulai = String(rec.tanggalMulai).trim();
          var rSelesai = String(rec.tanggalSelesai || rMulai).trim();
          var rSig = String(rec.nama).trim().toLowerCase() + '|' + rMulai + '|' + rSelesai;
          var rowArr = [
            rId, String(rec.waktuPengajuan || Utilities.formatDate(new Date(), getSchoolTimeZone(ss), 'yyyy-MM-dd HH:mm:ss')),
            String(rec.nama).trim(), String(rec.jabatan || '-').trim(), String(rec.peran || '-').trim(),
            String(rec.jenisCuti || 'Cuti').trim(), "'" + rMulai, "'" + rSelesai, Number(rec.jumlahHariEfektif) || 1,
            String(rec.cakupan || 'wajib_hadir').trim(), String(rec.guruPengganti || '-').trim() || '-',
            String(rec.nomorSurat || '-').trim() || '-', String(rec.catatan || '-').trim() || '-',
            String(rec.statusPengajuan || 'Aktif').trim()
          ];
          var targetR = existIdMap[rId] || existSigMap[rSig] || -1;
          var pendingIdx = pendingCutiIdx[rId] !== undefined ? pendingCutiIdx[rId] : pendingCutiIdx[rSig];
          if (targetR >= 2) { bCutiSheet.getRange(targetR, 1, 1, 14).setValues([rowArr]); bUpdated++; }
          else if (pendingIdx !== undefined) { bAppend[pendingIdx] = rowArr; }
          else {
            pendingCutiIdx[rId] = bAppend.length;
            pendingCutiIdx[rSig] = bAppend.length;
            bAppend.push(rowArr);
          }
        }
        if (bAppend.length > 0) bCutiSheet.getRange(Math.max(bCutiSheet.getLastRow(), 1) + 1, 1, bAppend.length, 14).setValues(bAppend);
        return createJsonResponse({ status: 'success', message: 'Sinkronisasi Data_Cuti selesai.', inserted: bAppend.length, updated: bUpdated });
      } finally { bCutiLock.releaseLock(); }

    } else if (action === 'revokeCuti') {
      var revId = String(payload.id || '').trim();
      var revNama = String(payload.nama || '').trim().toLowerCase();
      var revEffectiveDate = String(payload.effectiveDate || '').trim();
      var revOldEnd = String(payload.oldTanggalSelesai || '').trim();
      var revNewEnd = String(payload.newTanggalSelesai || '').trim();
      var revNewDays = payload.newJumlahHariEfektif !== undefined ? Number(payload.newJumlahHariEfektif) : null;
      var revStatus = String(payload.statusPengajuan || 'Dicabut').trim();
      var revCatatan = payload.catatan !== undefined ? String(payload.catatan) : null;
      if (!revNama || !revEffectiveDate) return createJsonResponse({ status: 'error', message: 'Field nama dan effectiveDate wajib diisi.' });
      var revLock = LockService.getScriptLock();
      try { revLock.waitLock(30000); } catch (lockErr) {
        return createJsonResponse({ status: 'error', message: 'Server sedang sibuk.' });
      }
      try {
        var cutiSheetRev = ensureCutiSheet(ss);
        var revRows = cutiSheetRev.getDataRange().getValues();
        var updatedCutiRows = 0;
        for (var ri = 1; ri < revRows.length; ri++) {
          var rowId = String(revRows[ri][0] || '').trim();
          var rowNama = String(revRows[ri][2] || '').trim().toLowerCase();
          var rowMulai = formatDate(revRows[ri][6]).trim();
          var rowSelesai = formatDate(revRows[ri][7]).trim();
          if ((revId && rowId === revId) || (!revId && rowNama === revNama && (!revOldEnd || rowSelesai === revOldEnd || (revEffectiveDate >= rowMulai && revEffectiveDate <= rowSelesai)))) {
            if (revNewEnd) cutiSheetRev.getRange(ri + 1, 8).setValue("'" + revNewEnd);
            if (revNewDays !== null && !isNaN(revNewDays)) cutiSheetRev.getRange(ri + 1, 9).setValue(revNewDays);
            if (revCatatan !== null) cutiSheetRev.getRange(ri + 1, 13).setValue(revCatatan || '-');
            cutiSheetRev.getRange(ri + 1, 14).setValue(revStatus);
            updatedCutiRows++;
            break;
          }
        }
        var logSheetRev = findLegacyLogSheet_(ss);
        var deletedRevLogs = 0;
        if (logSheetRev) {
          var lRevRows = logSheetRev.getDataRange().getValues();
          for (var lri = lRevRows.length - 1; lri >= 1; lri--) {
            var lRevNama = String(lRevRows[lri][4] || '').trim().toLowerCase();
            var lRevTgl = formatDate(lRevRows[lri][2]).trim();
            var lRevSt = String(lRevRows[lri][8] || '').trim().toLowerCase();
            if (lRevNama === revNama && lRevSt === 'cuti' && lRevTgl >= revEffectiveDate && (!revOldEnd || lRevTgl <= revOldEnd)) {
              logSheetRev.deleteRow(lri + 1); deletedRevLogs++;
            }
          }
        }
        return createJsonResponse({ status: 'success', message: 'Cuti dicabut.', updatedCutiRows: updatedCutiRows, deletedLogRows: deletedRevLogs });
      } finally { revLock.releaseLock(); }

    } else if (action === 'saveSp') {
      var sData = payload.data || payload;
      if (!sData || !sData.nama || !sData.nomorSurat) return createJsonResponse({ status: 'error', message: 'Field Nama dan Nomor Surat wajib diisi.' });
      var spLock = LockService.getScriptLock();
      try { spLock.waitLock(30000); } catch (lockErr) {
        return createJsonResponse({ status: 'error', message: 'Server sedang sibuk.' });
      }
      try {
        var spSheet = ensureSpSheet(ss);
        var spId = String(sData.id || ('SP-REC-' + Date.now())).trim();
        var spRows = spSheet.getDataRange().getValues();
        if (spSheet.getLastColumn() < 28 && spSheet.getLastRow() >= 1) spSheet.getRange(1, 28).setValue('Rincian Pelanggaran');
        var spRowVals = [
          spId, String(sData.waktuDibuat || Utilities.formatDate(new Date(), getSchoolTimeZone(ss), 'yyyy-MM-dd HH:mm:ss')),
          "'" + String(sData.nomorSurat).trim(), "'" + String(sData.tanggalSurat || '').trim(),
          String(sData.tahap || 'Teguran / Pembinaan I').trim(), String(sData.jenisDokumen || 'berita_acara_pembinaan').trim(),
          String(sData.penerbit || 'Waka Kurikulum').trim(), Number(sData.urutanKe) || 1, String(sData.nama).trim(),
          "'" + String(sData.nipNty || '-').trim(), String(sData.jabatan || '-').trim(), String(sData.mataPelajaran || '-').trim(),
          String(sData.lokasiPertemuan || 'Ruang Kurikulum SMP Nurul Abror Al-Robbaniyin').trim(), String(sData.alasanUtama || '-').trim(),
          sData.tanggalRapatAbsen ? ("'" + String(sData.tanggalRapatAbsen).trim()) : '', String(sData.periodeBulan || '-').trim(),
          String(sData.persentaseKehadiran || '-').trim(), String(sData.pelanggaranLainnya || '-').trim(), String(sData.catatanKlarifikasi || '-').trim(),
          sData.disertaiPemanggilan === true || String(sData.disertaiPemanggilan) === 'true' ? 'YA' : 'TIDAK',
          sData.tanggalPemanggilan ? ("'" + String(sData.tanggalPemanggilan).trim()) : '', sData.jamPemanggilan ? ("'" + String(sData.jamPemanggilan).trim()) : '',
          String(sData.tempatPemanggilan || '-').trim(), String(sData.riwayatTerkait || '-').trim(), String(sData.namaPenandatangan || '-').trim(),
          "'" + String(sData.nipPenandatangan || '-').trim(), String(sData.statusTindakLanjut || 'Diterbitkan').trim(), String(sData.rincianPelanggaran || '-').trim()
        ];
        var targetSpRow = -1;
        for (var si = 1; si < spRows.length; si++) {
          if (String(spRows[si][0] || '').trim() === spId) { targetSpRow = si + 1; break; }
        }
        if (targetSpRow > -1) spSheet.getRange(targetSpRow, 1, 1, 28).setValues([spRowVals]);
        else spSheet.appendRow(spRowVals);
        return createJsonResponse({ status: 'success', message: 'Data SP tersimpan.', id: spId });
      } finally { spLock.releaseLock(); }

    } else if (action === 'deleteSp') {
      var delSpId = String(payload.id || '').trim();
      if (!delSpId) return createJsonResponse({ status: 'error', message: 'ID surat wajib diisi.' });
      var delSpLock = LockService.getScriptLock();
      try { delSpLock.waitLock(30000); } catch (lockErr) {
        return createJsonResponse({ status: 'error', message: 'Server sedang sibuk.' });
      }
      try {
        var spSheetDel = findSheetFlexible(ss, ['Data_SP', 'Data SP'], ['data_sp', 'surat_peringatan']);
        var deletedSpRows = 0;
        if (spSheetDel) {
          var sRows = spSheetDel.getDataRange().getValues();
          for (var sr = sRows.length - 1; sr >= 1; sr--) {
            if (String(sRows[sr][0] || '').trim() === delSpId) { spSheetDel.deleteRow(sr + 1); deletedSpRows++; }
          }
        }
        return createJsonResponse({ status: 'success', message: 'Catatan SP dihapus.', deletedSpRows: deletedSpRows });
      } finally { delSpLock.releaseLock(); }

    } else if (action === 'saveKegiatanPanitia') {
      var panLock = LockService.getScriptLock();
      try { panLock.waitLock(30000); } catch (lockErr) { return createJsonResponse({ status: 'error', message: 'Server sibuk.' }); }
      try {
        var panItems = Array.isArray(payload.records) ? payload.records : (Array.isArray(payload.data) ? payload.data : []);
        var panSheet = ensureKegiatanPanitiaSheet(ss);
        var rowsPan = [['ID', 'Jabatan_Panitia', 'Nama', 'Uraian_Tugas', 'Jam_Hadir_Khusus', 'Aktif']];
        for (var idx = 0; idx < panItems.length; idx++) {
          var p = panItems[idx];
          rowsPan.push([
            String(p.id || ('PAN-' + (idx + 1))), String(p.jabatanPanitia || 'Anggota').trim(),
            String(p.nama || '').trim(), String(p.uraianTugas || '-').trim(),
            p.jamHadirKhusus ? ("'" + String(p.jamHadirKhusus).trim()) : '', p.aktif === false ? 'false' : 'true'
          ]);
        }
        panSheet.clearContents();
        panSheet.getRange(1, 1, rowsPan.length, 6).setValues(rowsPan);
        return createJsonResponse({ status: 'success', message: 'Susunan Panitia Kegiatan disimpan (' + panItems.length + ').' });
      } finally { panLock.releaseLock(); }

    } else if (action === 'saveKegiatanJadwal') {
      var kjLock = LockService.getScriptLock();
      try { kjLock.waitLock(30000); } catch (lockErr) { return createJsonResponse({ status: 'error', message: 'Server sibuk.' }); }
      try {
        var kjItems = Array.isArray(payload.records) ? payload.records : (Array.isArray(payload.data) ? payload.data : []);
        var kjSheet = ensureKegiatanJadwalSheet(ss);
        var rowsKj = [['ID', 'Tanggal', 'Hari', 'Jam_Ke', 'Ruang', 'Mata_Pelajaran', 'Nama_Pengawas', 'Waktu_Mulai', 'Waktu_Selesai', 'Jam_Hadir_Khusus']];
        for (var idx2 = 0; idx2 < kjItems.length; idx2++) {
          var s2 = kjItems[idx2];
          rowsKj.push([
            String(s2.id || ('KEG-J-' + (idx2 + 1))), "'" + String(s2.tanggal || '').trim(), String(s2.hari || '').trim(),
            Number(s2.jamKe) || 1, String(s2.ruang || '-').trim(), String(s2.mataPelajaran || '-').trim(),
            String(s2.namaPengawas || '').trim(), "'" + String(s2.waktuMulai || '07:30').trim(),
            "'" + String(s2.waktuSelesai || '09:00').trim(), s2.jamHadirKhusus ? ("'" + String(s2.jamHadirKhusus).trim()) : ''
          ]);
        }
        kjSheet.clearContents();
        kjSheet.getRange(1, 1, rowsKj.length, 10).setValues(rowsKj);
        return createJsonResponse({ status: 'success', message: 'Jadwal Pengawas Kegiatan disimpan (' + kjItems.length + ').' });
      } finally { kjLock.releaseLock(); }

    } else if (action === 'saveKegiatanLog') {
      var klData = payload.data || payload;
      if (!klData || !klData.nama || !klData.tanggal) return createJsonResponse({ status: 'error', message: 'Nama dan Tanggal wajib diisi.' });
      var klLock = LockService.getScriptLock();
      try { klLock.waitLock(30000); } catch (lockErr) { return createJsonResponse({ status: 'error', message: 'Server sibuk.' }); }
      try {
        var klSheet = ensureKegiatanLogSheet(ss);
        var klId = String(klData.id || ('KEG-LOG-' + Date.now()));
        var klRow = [
          klId, String(klData.timestamp || Utilities.formatDate(new Date(), getSchoolTimeZone(ss), 'yyyy-MM-dd HH:mm:ss')),
          String(klData.kegiatanId || 'ASAS').trim(), String(klData.namaKegiatan || 'Kegiatan Sekolah').trim(),
          "'" + String(klData.tanggal).trim(), String(klData.hari || '').trim(), String(klData.nama).trim(),
          String(klData.peranKegiatan || 'Pengawas').trim(), String(klData.detailTugas || '-').trim(),
          klData.jamDatang && klData.jamDatang !== '-' ? ("'" + String(klData.jamDatang).trim()) : '-',
          klData.batasHadir ? ("'" + String(klData.batasHadir).trim()) : '', String(klData.status || 'Tepat Waktu').trim(),
          String(klData.keterangan || '').trim(), String(klData.metodePresensi || 'Manual').trim(),
          String(klData.koordinatLokasi || '').trim(), String(klData.penggantiUntuk || '').trim()
        ];
        var klExisting = klSheet.getDataRange().getValues();
        var klKey = normalizeKegiatanKeyGs(klData.nama) + '_' + String(klData.tanggal).trim();
        var klTargetRow = -1;
        for (var ki = 1; ki < klExisting.length; ki++) {
          var exKey = normalizeKegiatanKeyGs(klExisting[ki][6]) + '_' + formatDate(klExisting[ki][4]);
          if (String(klExisting[ki][0] || '').trim() === klId || exKey === klKey) { klTargetRow = ki + 1; break; }
        }
        if (klTargetRow > 0) klSheet.getRange(klTargetRow, 1, 1, 16).setValues([klRow]);
        else klSheet.appendRow(klRow);
        return createJsonResponse({ status: 'success', message: 'Presensi kegiatan tersimpan.', id: klId });
      } finally { klLock.releaseLock(); }

    } else if (action === 'batchSaveKegiatanLogs') {
      var klList = Array.isArray(payload.logs) ? payload.logs : (Array.isArray(payload.data) ? payload.data : []);
      var klAutoOnly = payload.autoAlpaOnly === true;
      if (klList.length === 0) return createJsonResponse({ status: 'success', inserted: 0, updated: 0, message: 'Tidak ada data.' });
      var klBatchLock = LockService.getScriptLock();
      try { klBatchLock.waitLock(30000); } catch (lockErr) { return createJsonResponse({ status: 'error', message: 'Server sibuk.' }); }
      try {
        var klBSheet = ensureKegiatanLogSheet(ss);
        var klBRows = klBSheet.getDataRange().getValues();
        var klMap = {};
        for (var kbi = 1; kbi < klBRows.length; kbi++) {
          var kKey = normalizeKegiatanKeyGs(klBRows[kbi][6]) + '_' + formatDate(klBRows[kbi][4]);
          if (kKey !== '_') klMap[kKey] = kbi + 1;
        }
        var klIns = 0, klUpd = 0, klAppend = [], pendingKlIdx = {};
        for (var kbj = 0; kbj < klList.length; kbj++) {
          var it = klList[kbj];
          if (!it || !it.nama || !it.tanggal) continue;
          var itKey = normalizeKegiatanKeyGs(it.nama) + '_' + String(it.tanggal).trim();
          var itRow = [
            String(it.id || ('KEG-LOG-' + Date.now() + '-' + kbj)),
            String(it.timestamp || Utilities.formatDate(new Date(), getSchoolTimeZone(ss), 'yyyy-MM-dd HH:mm:ss')),
            String(it.kegiatanId || 'ASAS').trim(), String(it.namaKegiatan || 'Kegiatan Sekolah').trim(),
            "'" + String(it.tanggal).trim(), String(it.hari || '').trim(), String(it.nama).trim(),
            String(it.peranKegiatan || 'Pengawas').trim(), String(it.detailTugas || '-').trim(),
            it.jamDatang && it.jamDatang !== '-' ? ("'" + String(it.jamDatang).trim()) : '-',
            it.batasHadir ? ("'" + String(it.batasHadir).trim()) : '', String(it.status || 'Tepat Waktu').trim(),
            String(it.keterangan || '').trim(), String(it.metodePresensi || 'Manual').trim(),
            String(it.koordinatLokasi || '').trim(), String(it.penggantiUntuk || '').trim()
          ];
          if (klMap[itKey] && klMap[itKey] >= 2) {
            if (!klAutoOnly) { klBSheet.getRange(klMap[itKey], 1, 1, 16).setValues([itRow]); klUpd++; }
          } else if (pendingKlIdx[itKey] !== undefined) {
            if (!klAutoOnly) { klAppend[pendingKlIdx[itKey]] = itRow; }
          } else {
            pendingKlIdx[itKey] = klAppend.length;
            klAppend.push(itRow);
            klIns++;
          }
        }
        if (klAppend.length > 0) klBSheet.getRange(Math.max(klBSheet.getLastRow(), 1) + 1, 1, klAppend.length, 16).setValues(klAppend);
        return createJsonResponse({ status: 'success', inserted: klIns, updated: klUpd, message: 'Presensi kegiatan tersimpan.' });
      } finally { klBatchLock.releaseLock(); }

    } else if (action === 'deleteKegiatanLog') {
      var delKlId = String(payload.id || '').trim();
      var klDelLock = LockService.getScriptLock();
      try { klDelLock.waitLock(30000); } catch (lockErr) { return createJsonResponse({ status: 'error', message: 'Server sibuk.' }); }
      try {
        var klDelSheet = ensureKegiatanLogSheet(ss);
        var dRows = klDelSheet.getDataRange().getValues();
        var dCount = 0;
        for (var dr = dRows.length - 1; dr >= 1; dr--) {
          if (String(dRows[dr][0] || '').trim() === delKlId) { klDelSheet.deleteRow(dr + 1); dCount++; }
        }
        return createJsonResponse({ status: 'success', deleted: dCount, message: 'Log kegiatan dihapus.' });
      } finally { klDelLock.releaseLock(); }

    } else if (action === 'sendWaReminder') {
      var remRes = kirimPengingatWaBelumAbsenSekarang(
        payload.forceSend === true,
        payload.customMessage ? String(payload.customMessage) : '',
        payload.appPublicUrl ? String(payload.appPublicUrl) : ''
      );
      return createJsonResponse(remRes);
    }

    return createJsonResponse({ status: 'error', message: 'Aksi tidak dikenali.' });
  } catch (error) {
    return createJsonResponse({ status: 'error', message: error.toString() });
  }
}

/**
 * Pencari sheet aman: tidak pernah salah ambil tab Tahap 1 (Siswa/Absensi_Siswa/DATABASE)
 */
function findSheetFlexible(ss, targetNames, keywords, excludedNames) {
  if (!ss) ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) return null;
  var excluded = (excludedNames || [
    'database 03-12-2026', 'siswa', 'pengguna', 'kelas', 'tahun_ajaran',
    'absensi_siswa', 'absensi_guru', 'guru_staf', 'log_aktivitas'
  ]).map(function(x) { return x.toLowerCase(); });

  for (var i = 0; i < targetNames.length; i++) {
    var sh = ss.getSheetByName(targetNames[i]);
    if (sh) return sh;
  }
  var sheets = ss.getSheets();
  for (var s = 0; s < sheets.length; s++) {
    var name = sheets[s].getName().toLowerCase();
    if (excluded.indexOf(name) > -1) continue;
    for (var k = 0; k < keywords.length; k++) {
      if (name.indexOf(keywords[k].toLowerCase()) > -1) {
        return sheets[s];
      }
    }
  }
  return null;
}

function findLegacyMasterSheet_(ss) {
  return findSheetFlexible(ss, ['Master_Guru_Staf', 'Master Guru Staf', 'Master', 'Guru', 'Staf', 'Data Guru'], ['master', 'guru', 'staf']);
}

function findLegacyLogSheet_(ss) {
  return findSheetFlexible(ss, ['Presensi_Guru_dengan_Mapel_SMP_NAA 02', 'Log_Presensi', 'Log Presensi', 'Data_Presensi', 'Presensi', 'Log'], ['log_presensi', 'log presensi', 'data_presensi', 'presensi']);
}

function pasangTriggerAutoAlpaOtomatis() {
  var triggers = ScriptApp.getProjectTriggers();
  for (var i = 0; i < triggers.length; i++) {
    if (triggers[i].getHandlerFunction() === 'prosesAutoAlpaHarian') ScriptApp.deleteTrigger(triggers[i]);
  }
  ScriptApp.newTrigger('prosesAutoAlpaHarian').timeBased().everyMinutes(15).create();
}

function pasangTriggerPengingatWa0830() {
  var triggers = ScriptApp.getProjectTriggers();
  for (var i = 0; i < triggers.length; i++) {
    if (triggers[i].getHandlerFunction() === 'cekDanKirimPengingatWa0830') ScriptApp.deleteTrigger(triggers[i]);
  }
  ScriptApp.newTrigger('cekDanKirimPengingatWa0830').timeBased().everyMinutes(15).create();
}

function parseTimeMinutesGs(str) {
  if (!str) return null;
  var m = String(str).match(/(\d{1,2})[:.](\d{2})/);
  if (!m) return null;
  var h = parseInt(m[1], 10);
  var min = parseInt(m[2], 10);
  if (isNaN(h) || isNaN(min) || h < 0 || h > 23 || min < 0 || min > 59) return null;
  return h * 60 + min;
}

function formatMinutesGs(mins) {
  var h = Math.floor(mins / 60);
  var m = mins % 60;
  return String(h).padStart(2, '0') + ':' + String(m).padStart(2, '0');
}

function getSchoolTimeZone(ss) {
  var rawTz = ss ? String(ss.getSpreadsheetTimeZone() || '').trim() : '';
  if (!rawTz || rawTz === 'GMT' || rawTz === 'UTC' || rawTz.indexOf('America/') === 0 || rawTz.indexOf('US/') === 0 || rawTz.indexOf('Europe/') === 0) {
    return 'Asia/Jakarta';
  }
  return rawTz;
}

function getHariFromIsoGs(isoDate) {
  var parts = String(isoDate || '').trim().split('-');
  if (parts.length !== 3) return '';
  var d = new Date(Date.UTC(parseInt(parts[0], 10), parseInt(parts[1], 10) - 1, parseInt(parts[2], 10)));
  var dayNames = ['Ahad', 'Senin', 'Selasa', 'Rabu', 'Kamis', 'Jumat', 'Sabtu'];
  return dayNames[d.getUTCDay()] || '';
}

function getJakartaNowParts(ss) {
  var tz = getSchoolTimeZone(ss);
  var now = new Date();
  var todayISO = Utilities.formatDate(now, tz, 'yyyy-MM-dd');
  var isoDay = parseInt(Utilities.formatDate(now, tz, 'u'), 10);
  var isoDayMap = { 1: 'Senin', 2: 'Selasa', 3: 'Rabu', 4: 'Kamis', 5: 'Jumat', 6: 'Sabtu', 7: 'Ahad' };
  var hariIni = isoDayMap[isoDay] || getHariFromIsoGs(todayISO);
  var hh = parseInt(Utilities.formatDate(now, tz, 'HH'), 10) || 0;
  var mm = parseInt(Utilities.formatDate(now, tz, 'mm'), 10) || 0;
  return { tz: tz, now: now, todayISO: todayISO, hariIni: hariIni, nowMins: hh * 60 + mm };
}

function parseHolidayListGs(raw) {
  if (!raw) return [];
  if (Array.isArray(raw)) return raw.map(function(d) { return String(d || '').trim(); }).filter(function(d) { return /^\d{4}-\d{2}-\d{2}$/.test(d); });
  var str = String(raw || '').trim();
  if (!str) return [];
  var items = [];
  if (str.charAt(0) === '[') {
    try { var parsed = JSON.parse(str); if (Array.isArray(parsed)) items = parsed; } catch (e) { items = str.split(/[\s,;]+/); }
  } else {
    items = str.split(/[\s,;]+/);
  }
  return items.map(function(d) { return String(d || '').trim(); }).filter(function(d) { return /^\d{4}-\d{2}-\d{2}$/.test(d); });
}

function isHolidayDateGs(isoDate, cfg) {
  var clean = String(isoDate || '').trim();
  if (!clean) return false;
  if (getHariFromIsoGs(clean) === 'Jumat') return true;
  return parseHolidayListGs(cfg ? cfg.hariLibur : '').indexOf(clean) > -1;
}

function prosesAutoAlpaHarian() {
  var autoLock = LockService.getScriptLock();
  try {
    autoLock.waitLock(25000);
  } catch (e) {
    return 0;
  }
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    if (!ss) return 0;
    ensureSheets(ss);

    var cfg = getSettingsData(ss) || {};
    if (String(cfg.autoAlpaEnabled || 'true').toLowerCase() === 'false') return 0;

    var nowParts = getJakartaNowParts(ss);
    var todayISO = nowParts.todayISO;
    var hariIni = nowParts.hariIni;
    if (hariIni === 'Jumat' || isHolidayDateGs(todayISO, cfg)) return 0;

    var startDate = String(cfg.autoAlpaMulaiTanggal || todayISO).trim();
    if (startDate && todayISO < startDate) return 0;

    var graceMenit = parseInt(String(cfg.autoAlpaGraceMenit || '90'), 10);
    if (isNaN(graceMenit) || graceMenit < 15) graceMenit = 90;
    var threshold = String(cfg.jamMasukThreshold || '07:25').trim() || '07:25';
    var toleransiGuru = parseInt(String(cfg.guruToleransiMenit || '0'), 10) || 0;
    var guruTanpaJadwalWajib = String(cfg.guruTanpaJadwalWajibHadir || 'false').toLowerCase() === 'true';
    var cutoffMode = String(cfg.autoAlpaCutoffMode || 'setelah_jam_masuk').trim();
    var batasAkhirJam = String(cfg.autoAlpaBatasAkhirJam || '09:00').trim();
    var overrides = {};
    if (cfg.attendanceRuleOverrides) { try { overrides = JSON.parse(cfg.attendanceRuleOverrides); } catch (e) {} }

    var nowMins = nowParts.nowMins;
    var masterList = getMasterData(ss);
    var cutiList = getCutiData(ss).filter(function(c) { return !c.statusPengajuan || c.statusPengajuan === 'Aktif'; });

    var kCfg = parseKegiatanConfigGs(cfg);
    var isKegiatanToday = isKegiatanActiveOnDateGs(todayISO, kCfg, cfg);
    var kegiatanAlpaAdded = 0;
    if (isKegiatanToday) {
      var kGrace = parseInt(String(kCfg.graceMenitAutoAlpa || graceMenit || 90), 10) || 90;
      var kDuties = getDailyKegiatanDutiesGs(ss, todayISO, kCfg, masterList);
      var kLogs = getKegiatanLogsData(ss);
      var kExistMap = {};
      for (var kli = 0; kli < kLogs.length; kli++) {
        if (kLogs[kli].tanggal === todayISO && kLogs[kli].nama) kExistMap[normalizeKegiatanKeyGs(kLogs[kli].nama)] = true;
      }
      var kAppend = [];
      for (var kdi = 0; kdi < kDuties.length; kdi++) {
        var kd = kDuties[kdi];
        if (kExistMap[kd.personKey]) continue;
        var kOnCuti = cutiList.some(function(c) {
          return normalizeKegiatanKeyGs(c.nama) === kd.personKey && c.tanggalMulai && todayISO >= c.tanggalMulai && todayISO <= (c.tanggalSelesai || c.tanggalMulai);
        });
        if (kOnCuti) continue;
        var kBatasMins = parseTimeMinutesGs(kd.batasHadir) || 440;
        var kDeadMins = kBatasMins + kGrace;
        if (nowMins <= kDeadMins) continue;
        var kDeadStr = formatMinutesGs(kDeadMins);
        var kSlug = kd.personKey.replace(/[^a-z0-9]+/g, '-').replace(/^-|-$/g, '').slice(0, 28);
        kAppend.push([
          'KEG-ALPA-' + todayISO + '-' + kSlug, todayISO + ' ' + kDeadStr + ':00',
          String(kCfg.id || 'ASAS'), String(kCfg.namaKegiatan || 'Kegiatan Sekolah'),
          "'" + todayISO, hariIni, kd.nama, kd.peranKegiatan, kd.detailTugas, '-', "'" + kd.batasHadir, 'Alpa',
          '[Otomatis Kegiatan] Tidak mengisi presensi ' + (kCfg.namaKegiatan || 'Kegiatan') + ' hingga ' + kDeadStr + ' WIB.',
          'Manual', '', ''
        ]);
      }
      if (kAppend.length > 0) {
        var klSheetAuto = ensureKegiatanLogSheet(ss);
        klSheetAuto.getRange(Math.max(klSheetAuto.getLastRow(), 1) + 1, 1, kAppend.length, 16).setValues(kAppend);
        kegiatanAlpaAdded = kAppend.length;
      }
      if (String(kCfg.modeRegulerSelamaKegiatan || 'ganti_jadwal_kegiatan') === 'ganti_jadwal_kegiatan') return kegiatanAlpaAdded;
    }

    var logs = getLogData(ss);
    var jRes = getJadwalData(ss);
    var jadwalRows = jRes.rows || [];
    var activeTahun = jRes.jadwalAktif ? jRes.jadwalAktif.tahunAjaran : '';
    var activeSem = jRes.jadwalAktif ? jRes.jadwalAktif.semester : '';

    var existMap = {};
    for (var li = 0; li < logs.length; li++) {
      if (logs[li].tanggal === todayISO && logs[li].nama) existMap[String(logs[li].nama).trim().toLowerCase()] = true;
    }

    var toAppend = [];
    for (var mi = 0; mi < masterList.length; mi++) {
      var m = masterList[mi];
      var nama = String(m.nama || '').trim();
      if (!nama) continue;
      var norm = nama.toLowerCase();
      if (existMap[norm]) continue;

      var onCuti = cutiList.some(function(c) {
        return String(c.nama || '').trim().toLowerCase() === norm && c.tanggalMulai && todayISO >= c.tanggalMulai && todayISO <= (c.tanggalSelesai || c.tanggalMulai);
      });
      if (onCuti) continue;

      var jabLower = String(m.jabatan || '').toLowerCase();
      var isBk = jabLower.indexOf('bk') > -1 || jabLower.indexOf('bimbingan') > -1 || jabLower.indexOf('konseling') > -1;
      var kodeGuru = m.kodeGuru ? parseInt(String(m.kodeGuru), 10) : 0;

      var todaySlots = jadwalRows.filter(function(s) {
        if (activeTahun && s.tahunAjaran && s.tahunAjaran !== activeTahun) return false;
        if (activeSem && s.semester && s.semester !== activeSem) return false;
        if (String(s.hari || '').toLowerCase() !== hariIni.toLowerCase()) return false;
        if (kodeGuru > 0 && s.kodeGuru === kodeGuru) return true;
        return String(s.namaGuru || '').trim().toLowerCase() === norm;
      });
      var hasSlotAnyDay = jadwalRows.some(function(s) {
        if (activeTahun && s.tahunAjaran && s.tahunAjaran !== activeTahun) return false;
        if (activeSem && s.semester && s.semester !== activeSem) return false;
        if (kodeGuru > 0 && s.kodeGuru === kodeGuru) return true;
        return String(s.namaGuru || '').trim().toLowerCase() === norm;
      });

      var rawPeran = String(m.peran || '').trim();
      var ruleMode = overrides[norm] || '';
      if (!ruleMode) {
        if (rawPeran === 'Guru') ruleMode = 'sesuai_jadwal';
        else if (rawPeran === 'Staf' || rawPeran === 'Guru BK') ruleMode = 'wajib_harian';
        else if (rawPeran === 'Guru+Staf' || rawPeran === 'Guru BK+Mengajar') ruleMode = 'ganda';
        else if (isBk) ruleMode = hasSlotAnyDay ? 'ganda' : 'wajib_harian';
        else if (hasSlotAnyDay) ruleMode = /kepala sekolah|waka|kurikulum|kesiswaan|sarpras|humas|tu|tata usaha|ops|operator|keuangan|bendahara/i.test(jabLower) ? 'ganda' : 'sesuai_jadwal';
        else {
          var isStrukNoSlot = /kepala sekolah|wakil kepala|wakasek|waka|kurikulum|kesiswaan|sarpras|humas|tata usaha|subag|staf|staff|operator|keuangan|bendahara|satpam|keamanan|penjaga|kebersihan|teknisi|perpustakaan|pustakawan|\btu\b|\bops\b/i.test(jabLower);
          ruleMode = (!isStrukNoSlot && /guru|wali kelas|pengajar|mapel/i.test(jabLower)) ? 'sesuai_jadwal' : 'wajib_harian';
        }
      }

      var hasTeachingToday = todaySlots.length > 0;
      if (isKegiatanToday && String(kCfg.modeRegulerSelamaKegiatan || '') === 'paralel_staf_tetap' && ruleMode !== 'wajib_harian') continue;
      if (!((ruleMode === 'wajib_harian' || ruleMode === 'ganda') ? true : (hasTeachingToday || guruTanpaJadwalWajib))) continue;

      var firstSlotStart = null;
      for (var si = 0; si < todaySlots.length; si++) {
        var jm = parseTimeMinutesGs(todaySlots[si].jamMulai);
        if (jm !== null && (firstSlotStart === null || jm < firstSlotStart)) firstSlotStart = jm;
      }

      var entryMins = parseTimeMinutesGs(threshold) || 445;
      if (ruleMode === 'sesuai_jadwal' && firstSlotStart !== null) entryMins = Math.max(0, firstSlotStart - toleransiGuru);
      else if (ruleMode === 'ganda' && firstSlotStart !== null) entryMins = Math.min(entryMins, Math.max(0, firstSlotStart - toleransiGuru));

      var deadlineMins = entryMins + graceMenit;
      if (cutoffMode === 'batas_akhir_tetap' && batasAkhirJam) {
        var fMins = parseTimeMinutesGs(batasAkhirJam);
        if (fMins !== null) deadlineMins = ruleMode === 'sesuai_jadwal' ? Math.max(fMins, entryMins + graceMenit) : Math.max(fMins, entryMins + 30);
      }
      if (nowMins <= deadlineMins) continue;

      var alpaStatus = ruleMode === 'sesuai_jadwal' ? 'Alpa (Jadwal Mengajar)' : (isBk ? 'Alpa (Wajib Hadir Guru BK)' : 'Alpa (Wajib Hadir Staf)');
      var deadlineStr = formatMinutesGs(deadlineMins);
      var entryStr = formatMinutesGs(entryMins);
      var slug = norm.replace(/[^a-z0-9]+/g, '-').replace(/^-|-$/g, '').slice(0, 32);

      toAppend.push([
        'AUTO-ALPA-' + todayISO + '-' + slug, todayISO + ' ' + deadlineStr + ':00', todayISO, hariIni, nama, m.jabatan || '-',
        hasTeachingToday ? todaySlots.map(function(s) { return s.sesi + ': ' + s.namaMapel + ' (' + s.kelas + ')'; }).join(', ') : (isBk ? 'Tugas Bimbingan & Konseling (Guru BK)' : 'Tugas Kantor / Operasional Sekolah'),
        '-', alpaStatus,
        '[Otomatis Sistem: Tidak Hadir] Tidak mengisi presensi hingga batas maksimal ' + deadlineStr + ' WIB (+' + graceMenit + ' mnt dari ' + entryStr + ' WIB).',
        rawPeran || (isBk ? (hasSlotAnyDay ? 'Guru BK+Mengajar' : 'Guru BK') : (ruleMode === 'sesuai_jadwal' ? 'Guru' : (ruleMode === 'ganda' ? 'Guru+Staf' : 'Staf'))),
        (ruleMode === 'wajib_harian' || ruleMode === 'ganda') ? ("'" + threshold) : '',
        (ruleMode === 'wajib_harian' || ruleMode === 'ganda') ? 'Alpa' : '-',
        hasTeachingToday ? ("'" + formatMinutesGs(Math.max(0, (firstSlotStart || 450) - toleransiGuru))) : '',
        hasTeachingToday ? 'Alpa' : '-'
      ]);
    }

    if (toAppend.length > 0) {
      var logSheet = findLegacyLogSheet_(ss);
      if (logSheet) {
        ensureLogHeaders(logSheet);
        logSheet.getRange(Math.max(logSheet.getLastRow(), 1) + 1, 1, toAppend.length, 15).setValues(toAppend);
      }
    }
    return toAppend.length;
  } finally {
    autoLock.releaseLock();
  }
}

function getWaGatewayStatus(ss) {
  if (!ss) ss = SpreadsheetApp.getActiveSpreadsheet();
  var props = PropertiesService.getScriptProperties();
  var cfg = (ss ? getSettingsData(ss) : null) || {};
  var provider = String(props.getProperty('WA_GATEWAY_PROVIDER') || cfg.waGatewayProvider || 'fonnte').trim().toLowerCase();
  var gatewayUrl = String(props.getProperty('WA_GATEWAY_URL') || cfg.waGatewayUrl || '').trim();
  var token = String(props.getProperty('WA_GATEWAY_TOKEN') || '').trim();
  var groupId = String(props.getProperty('WA_GROUP_ID') || cfg.waGroupId || '').trim();
  var lastSentDate = String(props.getProperty('LAST_WA_REMINDER_DATE') || '').trim();
  var lastStatus = String(props.getProperty('LAST_WA_REMINDER_STATUS') || '').trim();
  var effectiveUrl = gatewayUrl || (provider === 'fonnte' ? 'https://api.fonnte.com/send' : '');
  var hasAuth = provider === 'webhook' ? Boolean(effectiveUrl) : Boolean(token && effectiveUrl && groupId);
  return { configured: hasAuth, provider: provider, hasToken: Boolean(token), hasGroupId: Boolean(groupId), hasGatewayUrl: Boolean(effectiveUrl), lastSentDate: lastSentDate, lastStatus: lastStatus };
}

function buildWaReminder0830Data(ss, customAppUrl) {
  if (!ss) ss = SpreadsheetApp.getActiveSpreadsheet();
  ensureSheets(ss);
  var cfg = getSettingsData(ss) || {};
  var nowParts = getJakartaNowParts(ss);
  var todayISO = nowParts.todayISO;
  var hariIni = nowParts.hariIni;
  var reminderJam = String(cfg.waReminderJam || '08:30').trim() || '08:30';
  var reminderMins = parseTimeMinutesGs(reminderJam) || 510;

  if (hariIni === 'Jumat' || isHolidayDateGs(todayISO, cfg)) {
    return { isHoliday: true, tanggal: todayISO, hari: hariIni, reminderJam: reminderJam, totalBelumAbsen: 0, segeraAlpaList: [], jadwalSiangList: [], penggantiList: [], messageText: 'Hari libur sekolah. Tidak ada pengingat presensi.' };
  }

  var graceMenit = parseInt(String(cfg.autoAlpaGraceMenit || '90'), 10);
  if (isNaN(graceMenit) || graceMenit < 15) graceMenit = 90;
  var threshold = String(cfg.jamMasukThreshold || '07:25').trim() || '07:25';
  var toleransiGuru = parseInt(String(cfg.guruToleransiMenit || '0'), 10) || 0;
  var guruTanpaJadwalWajib = String(cfg.guruTanpaJadwalWajibHadir || 'false').toLowerCase() === 'true';
  var cutoffMode = String(cfg.autoAlpaCutoffMode || 'setelah_jam_masuk').trim();
  var batasAkhirJam = String(cfg.autoAlpaBatasAkhirJam || '09:00').trim();
  var overrides = {};
  if (cfg.attendanceRuleOverrides) { try { overrides = JSON.parse(cfg.attendanceRuleOverrides); } catch (e) {} }

  var masterList = getMasterData(ss);
  var cutiList = getCutiData(ss).filter(function(c) { return !c.statusPengajuan || c.statusPengajuan === 'Aktif'; });
  var logs = getLogData(ss);
  var jRes = getJadwalData(ss);
  var jadwalRows = jRes.rows || [];
  var activeTahun = jRes.jadwalAktif ? jRes.jadwalAktif.tahunAjaran : '';
  var activeSem = jRes.jadwalAktif ? jRes.jadwalAktif.semester : '';

  var existMap = {};
  for (var li = 0; li < logs.length; li++) {
    if (logs[li].tanggal === todayISO && logs[li].nama) existMap[String(logs[li].nama).trim().toLowerCase()] = true;
  }

  var segeraAlpaList = [];
  var jadwalSiangList = [];
  for (var mi = 0; mi < masterList.length; mi++) {
    var m = masterList[mi];
    var nama = String(m.nama || '').trim();
    if (!nama) continue;
    var norm = nama.toLowerCase();
    if (existMap[norm]) continue;
    var onCuti = cutiList.some(function(c) {
      return String(c.nama || '').trim().toLowerCase() === norm && c.tanggalMulai && todayISO >= c.tanggalMulai && todayISO <= (c.tanggalSelesai || c.tanggalMulai);
    });
    if (onCuti) continue;
    var jabLower = String(m.jabatan || '').toLowerCase();
    var isBk = jabLower.indexOf('bk') > -1;
    var kodeGuru = m.kodeGuru ? parseInt(String(m.kodeGuru), 10) : 0;
    var todaySlots = jadwalRows.filter(function(s) {
      if (activeTahun && s.tahunAjaran && s.tahunAjaran !== activeTahun) return false;
      if (activeSem && s.semester && s.semester !== activeSem) return false;
      if (String(s.hari || '').toLowerCase() !== hariIni.toLowerCase()) return false;
      return (kodeGuru > 0 && s.kodeGuru === kodeGuru) || String(s.namaGuru || '').trim().toLowerCase() === norm;
    });
    var hasTeachingToday = todaySlots.length > 0;
    var rawPeran = String(m.peran || '').trim();
    var ruleMode = overrides[norm] || (rawPeran === 'Guru' ? 'sesuai_jadwal' : 'wajib_harian');
    if (ruleMode === 'sesuai_jadwal' && !hasTeachingToday && !guruTanpaJadwalWajib) continue;

    var firstSlotStart = null;
    for (var si = 0; si < todaySlots.length; si++) {
      var jm = parseTimeMinutesGs(todaySlots[si].jamMulai);
      if (jm !== null && (firstSlotStart === null || jm < firstSlotStart)) firstSlotStart = jm;
    }
    var entryMins = parseTimeMinutesGs(threshold) || 445;
    if (ruleMode === 'sesuai_jadwal' && firstSlotStart !== null) entryMins = Math.max(0, firstSlotStart - toleransiGuru);
    var deadlineMins = entryMins + graceMenit;
    if (cutoffMode === 'batas_akhir_tetap' && batasAkhirJam) {
      var fMins = parseTimeMinutesGs(batasAkhirJam);
      if (fMins !== null) deadlineMins = Math.max(fMins, entryMins + 30);
    }
    var objItem = {
      nama: nama,
      peran: rawPeran || 'Guru/Staf',
      hasTeachingToday: hasTeachingToday,
      ringkasanJadwal: hasTeachingToday ? todaySlots.map(function(s) { return s.sesi + ': ' + s.namaMapel; }).join(', ') : 'Wajib Hadir Harian',
      jamMasukSeharusnya: formatMinutesGs(entryMins),
      deadlineTime: formatMinutesGs(deadlineMins)
    };
    if (entryMins <= reminderMins) segeraAlpaList.push(objItem);
    else jadwalSiangList.push(objItem);
  }

  var totalBelum = segeraAlpaList.length + jadwalSiangList.length;
  var props = PropertiesService.getScriptProperties();
  var appUrl = String(customAppUrl || props.getProperty('APP_PUBLIC_URL') || cfg.waAppPublicUrl || '').trim();
  var lines = ["Assalamu'alaikum Wr. Wb.", '*PENGINGAT PRESENSI GURU & STAF (PKL. ' + reminderJam + ' WIB)*', 'SMP Nurul Abror Al-Robbaniyin', 'Hari/Tgl: ' + hariIni + ', ' + todayISO, ''];
  if (totalBelum === 0) {
    lines.push('Alhamdulillah, seluruh guru & staf wajib hadir hari ini sudah tercatat presensi.');
  } else {
    for (var u = 0; u < segeraAlpaList.length; u++) {
      lines.push((u + 1) + '. *' + segeraAlpaList[u].nama + '* (Batas Auto: *' + segeraAlpaList[u].deadlineTime + ' WIB*)');
    }
    if (appUrl) lines.push('Link Presensi: ' + appUrl);
  }
  return { isHoliday: false, tanggal: todayISO, hari: hariIni, reminderJam: reminderJam, reminderMins: reminderMins, totalBelumAbsen: totalBelum, segeraAlpaList: segeraAlpaList, jadwalSiangList: jadwalSiangList, penggantiList: [], messageText: lines.join('\n') };
}

function sendWaViaGateway(ss, messageText, meta) {
  var props = PropertiesService.getScriptProperties();
  var cfg = (ss ? getSettingsData(ss) : null) || {};
  var provider = String(props.getProperty('WA_GATEWAY_PROVIDER') || cfg.waGatewayProvider || 'fonnte').trim().toLowerCase();
  var gatewayUrl = String(props.getProperty('WA_GATEWAY_URL') || cfg.waGatewayUrl || '').trim() || (provider === 'fonnte' ? 'https://api.fonnte.com/send' : '');
  var token = String(props.getProperty('WA_GATEWAY_TOKEN') || '').trim();
  var groupId = String(props.getProperty('WA_GROUP_ID') || cfg.waGroupId || '').trim();
  if (!gatewayUrl || (provider !== 'webhook' && (!token || !groupId))) {
    return { status: 'error', sent: false, message: 'Konfigurasi WA Gateway belum lengkap di Script Properties.' };
  }
  var options = { method: 'post', muteHttpExceptions: true };
  if (provider === 'fonnte') {
    options.headers = { Authorization: token };
    options.payload = { target: groupId, message: messageText };
  } else {
    if (token) options.headers = { Authorization: 'Bearer ' + token };
    options.contentType = 'application/json';
    options.payload = JSON.stringify({ groupId: groupId, message: messageText });
  }
  try {
    var response = UrlFetchApp.fetch(gatewayUrl, options);
    var code = response.getResponseCode();
    var ok = code >= 200 && code < 300;
    return { status: ok ? 'success' : 'error', sent: ok, httpCode: code, message: ok ? 'Pengingat WA terkirim.' : ('HTTP ' + code) };
  } catch (err) {
    return { status: 'error', sent: false, message: err.message || String(err) };
  }
}

function kirimPengingatWaBelumAbsenSekarang(forceSend, customMessage, customAppUrl) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) return { status: 'error', sent: false, message: 'Spreadsheet tidak ditemukan.' };
  var data = buildWaReminder0830Data(ss, customAppUrl);
  if (data.isHoliday && !forceSend) return { status: 'success', sent: false, totalBelumAbsen: 0, message: data.messageText, preview: data.messageText };
  if (data.totalBelumAbsen === 0 && !forceSend) return { status: 'success', sent: false, totalBelumAbsen: 0, message: 'Semua guru/staf sudah presensi.', preview: data.messageText };
  var msgToSend = (customMessage && String(customMessage).trim()) ? String(customMessage).trim() : data.messageText;
  var gwRes = sendWaViaGateway(ss, msgToSend, data);
  if (gwRes.sent) {
    var props = PropertiesService.getScriptProperties();
    props.setProperty('LAST_WA_REMINDER_DATE', data.tanggal);
    props.setProperty('LAST_WA_REMINDER_STATUS', 'Terkirim pada ' + Utilities.formatDate(new Date(), getSchoolTimeZone(ss), 'HH:mm:ss'));
  }
  return { status: gwRes.status, sent: gwRes.sent, totalBelumAbsen: data.totalBelumAbsen, message: gwRes.message, preview: msgToSend };
}

function cekDanKirimPengingatWa0830() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) return 0;
  ensureSheets(ss);
  var cfg = getSettingsData(ss) || {};
  if (String(cfg.waReminderEnabled || 'true').toLowerCase() === 'false') return 0;
  var nowParts = getJakartaNowParts(ss);
  if (nowParts.hariIni === 'Jumat' || isHolidayDateGs(nowParts.todayISO, cfg)) return 0;
  var props = PropertiesService.getScriptProperties();
  if (props.getProperty('LAST_WA_REMINDER_DATE') === nowParts.todayISO) return 0;
  var targetMins = parseTimeMinutesGs(String(cfg.waReminderJam || '08:30')) || 510;
  if (nowParts.nowMins < targetMins || nowParts.nowMins > targetMins + 75) return 0;
  if (!getWaGatewayStatus(ss).configured) return 0;
  var res = kirimPengingatWaBelumAbsenSekarang(false, '', '');
  return res.sent ? 1 : 0;
}

function ensureSheets(ss) {
  if (!ss) ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) return;
  var masterSheet = findLegacyMasterSheet_(ss);
  if (!masterSheet) {
    masterSheet = ss.insertSheet('Master_Guru_Staf');
    masterSheet.appendRow(['No', 'Nama (Guru dan Staf)', 'Jabatan Struktural', 'Mapel Diampu - Sabtu', 'Mapel Diampu - Ahad', 'Mapel Diampu - Senin', 'Mapel Diampu - Selasa', 'Mapel Diampu - Rabu', 'Mapel Diampu - Kamis', 'Kode Guru', 'Peran Presensi']);
  }
  var logSheet = findLegacyLogSheet_(ss);
  if (!logSheet) {
    logSheet = ss.insertSheet('Log_Presensi');
    logSheet.appendRow(['ID', 'Timestamp', 'Tanggal', 'Hari', 'Nama', 'Jabatan', 'Mapel Diampu Hari Ini', 'Jam Datang', 'Status', 'Keterangan', 'Peran', 'Batas Staf', 'Status Staf', 'Batas Mengajar', 'Status Mengajar']);
  } else {
    ensureLogHeaders(logSheet);
  }
  if (!findSheetFlexible(ss, ['Jadwal_Pelajaran', 'Jadwal Pelajaran', 'Jadwal'], ['jadwal'])) {
    var jSh = ss.insertSheet('Jadwal_Pelajaran');
    jSh.appendRow(['tahun_ajaran', 'semester', 'hari', 'sesi', 'jam_mulai', 'jam_selesai', 'kelas', 'kode_guru', 'nama_guru', 'kode_mapel', 'nama_mapel']);
  }
  if (!findSheetFlexible(ss, ['Pengaturan_Aplikasi', 'Pengaturan Aplikasi', 'Pengaturan', 'Settings'], ['pengaturan', 'setting'])) {
    var pSh = ss.insertSheet('Pengaturan_Aplikasi');
    pSh.appendRow(['Key', 'Value']);
  }
  ensureCutiSheet(ss);
  ensureSpSheet(ss);
  ensureKegiatanPanitiaSheet(ss);
  ensureKegiatanJadwalSheet(ss);
  ensureKegiatanLogSheet(ss);
}

function ensureKegiatanPanitiaSheet(ss) {
  var sh = findSheetFlexible(ss, ['Kegiatan_Panitia', 'Kegiatan Panitia'], ['kegiatan_panitia']);
  if (!sh) { sh = ss.insertSheet('Kegiatan_Panitia'); sh.appendRow(['ID', 'Jabatan_Panitia', 'Nama', 'Uraian_Tugas', 'Jam_Hadir_Khusus', 'Aktif']); }
  return sh;
}

function ensureKegiatanJadwalSheet(ss) {
  var sh = findSheetFlexible(ss, ['Kegiatan_Jadwal', 'Kegiatan Jadwal'], ['kegiatan_jadwal']);
  if (!sh) { sh = ss.insertSheet('Kegiatan_Jadwal'); sh.appendRow(['ID', 'Tanggal', 'Hari', 'Jam_Ke', 'Ruang', 'Mata_Pelajaran', 'Nama_Pengawas', 'Waktu_Mulai', 'Waktu_Selesai', 'Jam_Hadir_Khusus']); }
  return sh;
}

function ensureKegiatanLogSheet(ss) {
  var sh = findSheetFlexible(ss, ['Log_Presensi_Kegiatan', 'Log Presensi Kegiatan'], ['log_presensi_kegiatan', 'presensi_kegiatan']);
  if (!sh) {
    sh = ss.insertSheet('Log_Presensi_Kegiatan');
    sh.appendRow(['ID', 'Timestamp', 'ID_Kegiatan', 'Nama_Kegiatan', 'Tanggal', 'Hari', 'Nama', 'Peran_Kegiatan', 'Detail_Tugas', 'Jam_Datang', 'Batas_Hadir', 'Status', 'Keterangan', 'Metode_Presensi', 'Koordinat_Lokasi', 'Pengganti_Untuk']);
  }
  return sh;
}

function normalizeKegiatanKeyGs(name) {
  return String(name || '').toLowerCase()
    .replace(/,\s*(?:s\.[a-z.]+|m\.[a-z.]+|a\.md(?:\.[a-z]+)?|drs?\.?|ph\.?d|lc\.?|se|sh|ss|ba|mm|md\.?)\b.*/gi, '')
    .replace(/\bkepala\s+sekolah\b/g, ' ')
    .replace(/\b(?:al|ust|ustadz|ustadzah|ibu|bapak|bpk|h|hj|drs|dra)\b/g, ' ')
    .replace(/[^a-z0-9 ]+/g, ' ').replace(/\s+/g, ' ').trim();
}

function parseKegiatanConfigGs(cfg) {
  if (!cfg || !cfg.kegiatanConfig) return null;
  if (typeof cfg.kegiatanConfig === 'object') return cfg.kegiatanConfig;
  try { return JSON.parse(String(cfg.kegiatanConfig)); } catch (e) { return null; }
}

function isKegiatanActiveOnDateGs(isoDate, kCfg, cfg) {
  if (!kCfg || !kCfg.aktif || !isoDate || isHolidayDateGs(isoDate, cfg)) return false;
  var m = String(kCfg.tanggalMulai || '').trim();
  var s = String(kCfg.tanggalSelesai || '').trim();
  return Boolean(m && s && isoDate >= m && isoDate <= s);
}

function getKegiatanPanitiaData(ss) {
  var sh = findSheetFlexible(ss, ['Kegiatan_Panitia', 'Kegiatan Panitia'], ['kegiatan_panitia']);
  if (!sh || sh.getLastRow() <= 1) return [];
  var rows = sh.getDataRange().getDisplayValues();
  var out = [];
  for (var i = 1; i < rows.length; i++) {
    var nama = String(rows[i][2] || '').trim();
    if (!nama) continue;
    out.push({ id: String(rows[i][0] || ('PAN-' + i)).trim(), jabatanPanitia: String(rows[i][1] || 'Anggota').trim(), nama: nama, uraianTugas: String(rows[i][3] || '-').trim(), jamHadirKhusus: String(rows[i][4] || '').replace(/^'/, '').trim(), aktif: String(rows[i][5] || 'true').toLowerCase() !== 'false' });
  }
  return out;
}

function getKegiatanJadwalData(ss) {
  var sh = findSheetFlexible(ss, ['Kegiatan_Jadwal', 'Kegiatan Jadwal'], ['kegiatan_jadwal']);
  if (!sh || sh.getLastRow() <= 1) return [];
  var rows = sh.getDataRange().getDisplayValues();
  var rawRows = sh.getDataRange().getValues();
  var out = [];
  for (var i = 1; i < rows.length; i++) {
    var namaP = String(rows[i][6] || '').trim();
    if (!namaP) continue;
    var tgl = formatDate(rawRows[i][1] || rows[i][1]);
    out.push({ id: String(rows[i][0] || ('KEG-J-' + i)).trim(), tanggal: tgl, hari: String(rows[i][2] || getHariFromIsoGs(tgl)).trim(), jamKe: parseInt(String(rows[i][3] || '1'), 10) || 1, ruang: String(rows[i][4] || '-').trim(), mataPelajaran: String(rows[i][5] || '-').trim(), namaPengawas: namaP, waktuMulai: formatTime(rawRows[i][7] || rows[i][7]), waktuSelesai: formatTime(rawRows[i][8] || rows[i][8]), jamHadirKhusus: String(rows[i][9] || '').replace(/^'/, '').trim() });
  }
  return out;
}

function getKegiatanLogsData(ss) {
  var sh = findSheetFlexible(ss, ['Log_Presensi_Kegiatan', 'Log Presensi Kegiatan'], ['log_presensi_kegiatan', 'presensi_kegiatan']);
  if (!sh || sh.getLastRow() <= 1) return [];
  var rows = sh.getDataRange().getDisplayValues();
  var rawRows = sh.getDataRange().getValues();
  var out = [];
  for (var i = 1; i < rows.length; i++) {
    var nama = String(rows[i][6] || '').trim();
    if (!nama) continue;
    out.push({ id: String(rows[i][0] || ('KEG-LOG-' + i)).trim(), timestamp: String(rows[i][1] || '').trim(), kegiatanId: String(rows[i][2] || 'ASAS').trim(), namaKegiatan: String(rows[i][3] || 'Kegiatan Sekolah').trim(), tanggal: formatDate(rawRows[i][4] || rows[i][4]), hari: String(rows[i][5] || '').trim(), nama: nama, peranKegiatan: String(rows[i][7] || 'Pengawas').trim(), detailTugas: String(rows[i][8] || '-').trim(), jamDatang: formatTime(rawRows[i][9] || rows[i][9]), batasHadir: formatTime(rawRows[i][10] || rows[i][10]), status: String(rows[i][11] || 'Tepat Waktu').trim(), keterangan: String(rows[i][12] || '').trim(), metodePresensi: String(rows[i][13] || 'Manual').trim(), koordinatLokasi: String(rows[i][14] || '').trim(), penggantiUntuk: String(rows[i][15] || '').trim() });
  }
  return out;
}

function getDailyKegiatanDutiesGs(ss, isoDate, kCfg, masterList) {
  var panList = getKegiatanPanitiaData(ss);
  var jadList = getKegiatanJadwalData(ss);
  var defPanJam = String(kCfg.jamHadirPanitia || '07:00').trim() || '07:00';
  var defPengJam = String(kCfg.jamHadirPengawas || '07:20').trim() || '07:20';
  var masterMap = {};
  for (var m = 0; m < (masterList || []).length; m++) {
    if (masterList[m].nama) masterMap[normalizeKegiatanKeyGs(masterList[m].nama)] = masterList[m].nama;
  }
  var dutyMap = {}, keys = [];
  function ensureEntry(rawName) {
    var k = normalizeKegiatanKeyGs(rawName);
    if (!dutyMap[k]) { dutyMap[k] = { personKey: k, nama: masterMap[k] || String(rawName || '').trim(), pan: null, slots: [] }; keys.push(k); }
    return dutyMap[k];
  }
  for (var pi = 0; pi < panList.length; pi++) if (panList[pi].aktif) ensureEntry(panList[pi].nama).pan = panList[pi];
  for (var ji = 0; ji < jadList.length; ji++) if (jadList[ji].tanggal === isoDate) ensureEntry(jadList[ji].namaPengawas).slots.push(jadList[ji]);
  var result = [];
  for (var ki = 0; ki < keys.length; ki++) {
    var d = dutyMap[keys[ki]];
    var hasPan = Boolean(d.pan), hasPeng = d.slots.length > 0;
    if (!hasPan && !hasPeng) continue;
    var details = [];
    if (hasPan) details.push('Panitia: ' + d.pan.jabatanPanitia);
    if (hasPeng) details.push('Pengawas ' + d.slots.map(function(sl) { return 'Jam ' + sl.jamKe + ' ' + sl.ruang; }).join(' • '));
    var panMins = hasPan ? (parseTimeMinutesGs(d.pan.jamHadirKhusus || defPanJam) || 420) : null;
    var pengMins = hasPeng ? (parseTimeMinutesGs(defPengJam) || 440) : null;
    var minBatas = (panMins !== null && pengMins !== null) ? Math.min(panMins, pengMins) : (panMins !== null ? panMins : pengMins);
    result.push({ personKey: d.personKey, nama: d.nama, peranKegiatan: (hasPan && hasPeng) ? 'Panitia & Pengawas' : (hasPan ? 'Panitia' : 'Pengawas'), detailTugas: details.join(' | '), batasHadir: formatMinutesGs(minBatas || 440) });
  }
  return result;
}

function ensureSpSheet(ss) {
  var spSheet = findSheetFlexible(ss, ['Data_SP', 'Data SP'], ['data_sp', 'surat_peringatan']);
  if (!spSheet) {
    spSheet = ss.insertSheet('Data_SP');
    spSheet.appendRow(['ID Surat', 'Waktu Dibuat', 'Nomor Surat', 'Tanggal Surat', 'Tahap', 'Jenis Dokumen', 'Penerbit', 'Urutan Ke', 'Nama', 'NIP / NTY', 'Jabatan', 'Mata Pelajaran', 'Lokasi Pertemuan', 'Alasan Utama', 'Tanggal Rapat Absen', 'Periode Bulan', 'Persentase Kehadiran', 'Pelanggaran Lainnya', 'Catatan Klarifikasi', 'Disertai Pemanggilan', 'Tanggal Pemanggilan', 'Jam Pemanggilan', 'Tempat Pemanggilan', 'Riwayat Terkait', 'Penandatangan', 'NIP Penandatangan', 'Status Tindak Lanjut', 'Rincian Pelanggaran']);
  }
  return spSheet;
}

function ensureCutiSheet(ss) {
  var cutiSheet = findSheetFlexible(ss, ['Data_Cuti', 'Data Cuti'], ['cuti']);
  if (!cutiSheet) {
    cutiSheet = ss.insertSheet('Data_Cuti');
    cutiSheet.appendRow(['ID Cuti', 'Waktu Pengajuan', 'Nama', 'Jabatan', 'Peran', 'Jenis Cuti', 'Tanggal Mulai', 'Tanggal Selesai', 'Jumlah Hari Efektif', 'Cakupan', 'Guru Pengganti', 'Nomor Surat', 'Catatan', 'Status Pengajuan']);
  }
  return cutiSheet;
}

function ensureStatusDropdownValidation(sheet, statusCol) {
  if (!sheet) return;
  var col = statusCol || 9;
  var defaultStatuses = ['Tepat Waktu', 'Terlambat', 'Izin', 'Sakit', 'Cuti', 'Dinas Luar', 'Alpa', 'Alpa (Jadwal Mengajar)', 'Alpa (Wajib Hadir Staf)', 'Alpa (Wajib Hadir Guru BK)'];
  var maxDataRow = Math.max(sheet.getMaxRows(), 500);
  var existingRule = sheet.getRange(2, col, 1, 1).getDataValidation();
  if (!existingRule) {
    var newRule = SpreadsheetApp.newDataValidation().requireValueInList(defaultStatuses, true).setAllowInvalid(true).build();
    sheet.getRange(2, col, maxDataRow - 1, 1).setDataValidation(newRule);
  }
}

function ensureLogHeaders(sheet) {
  if (!sheet) return;
  if (sheet.getLastRow() === 0) {
    sheet.appendRow(['ID', 'Timestamp', 'Tanggal', 'Hari', 'Nama', 'Jabatan', 'Mapel Diampu Hari Ini', 'Jam Datang', 'Status', 'Keterangan', 'Peran', 'Batas Staf', 'Status Staf', 'Batas Mengajar', 'Status Mengajar']);
    ensureStatusDropdownValidation(sheet, 9);
    return;
  }
  var numColsToCheck = Math.max(sheet.getLastColumn(), 15);
  var headerValues = sheet.getRange(1, 1, 1, numColsToCheck).getDisplayValues()[0];
  var newHeaders = ['Peran', 'Batas Staf', 'Status Staf', 'Batas Mengajar', 'Status Mengajar'];
  for (var c = 0; c < 5; c++) {
    var colIdx = 10 + c;
    if (!headerValues[colIdx] || String(headerValues[colIdx]).trim() === '') sheet.getRange(1, colIdx + 1).setValue(newHeaders[c]);
  }
  ensureStatusDropdownValidation(sheet, 9);
}

function checkPin(pin) {
  var props = PropertiesService.getScriptProperties();
  var pinAdmin = props.getProperty('PIN_ADMIN');
  var pinKurikulum = props.getProperty('PIN_KURIKULUM');
  if (!pinAdmin && !pinKurikulum) throw new Error('PIN server belum diatur di Script Properties');

  var cache = CacheService.getScriptCache();
  if (cache.get('PIN_LOCKOUT_UNTIL')) throw new Error('Terlalu banyak percobaan PIN salah (5 kali). Ditolak 10 menit.');
  var inputPin = (pin !== undefined && pin !== null) ? String(pin).trim() : '';
  if (!inputPin) return null;
  if (pinAdmin && inputPin === String(pinAdmin).trim()) { cache.remove('PIN_FAIL_COUNT'); return 'admin'; }
  if (pinKurikulum && inputPin === String(pinKurikulum).trim()) { cache.remove('PIN_FAIL_COUNT'); return 'kurikulum'; }
  var fails = parseInt(cache.get('PIN_FAIL_COUNT') || '0', 10) + 1;
  if (fails >= 5) { cache.put('PIN_LOCKOUT_UNTIL', 'LOCKED', 600); cache.remove('PIN_FAIL_COUNT'); throw new Error('Terlalu banyak percobaan PIN salah (5 kali).'); }
  cache.put('PIN_FAIL_COUNT', String(fails), 600);
  return null;
}

function getSettingsData(ss) {
  if (!ss) ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) return null;
  var sheet = findSheetFlexible(ss, ['Pengaturan_Aplikasi', 'Pengaturan Aplikasi', 'Pengaturan', 'Settings'], ['pengaturan', 'setting']);
  if (!sheet || sheet.getLastRow() <= 1) return null;
  var rows = sheet.getDataRange().getValues();
  var tz = getSchoolTimeZone(ss);
  var obj = {};
  for (var i = 1; i < rows.length; i++) {
    var k = String(rows[i][0] || '').trim();
    var v = rows[i][1];
    v = (v instanceof Date) ? Utilities.formatDate(v, tz, 'HH:mm') : String(v || '').trim();
    if (k && k !== 'adminPin' && k !== 'PIN_ADMIN' && k !== 'PIN_KURIKULUM' && k !== 'PIN_PORTAL') obj[k] = v;
  }
  return obj;
}

function getMasterData(ss) {
  if (!ss) ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) return [];
  var sheet = findLegacyMasterSheet_(ss);
  if (!sheet || sheet.getLastRow() <= 1) return [];
  var displayRows = sheet.getDataRange().getDisplayValues();
  var headerRow = displayRows[0].map(function(h) { return String(h).toLowerCase().trim(); });
  var colNo = headerRow.findIndex(function(h) { return h === 'no'; });
  var colNama = headerRow.findIndex(function(h) { return h.indexOf('nama') > -1; });
  var colJabatan = headerRow.findIndex(function(h) { return h.indexOf('jabatan') > -1; });
  var colSabtu = headerRow.findIndex(function(h) { return h.indexOf('sabtu') > -1; });
  var colAhad = headerRow.findIndex(function(h) { return h.indexOf('ahad') > -1 || h.indexOf('minggu') > -1; });
  var colSenin = headerRow.findIndex(function(h) { return h.indexOf('senin') > -1; });
  var colSelasa = headerRow.findIndex(function(h) { return h.indexOf('selasa') > -1; });
  var colRabu = headerRow.findIndex(function(h) { return h.indexOf('rabu') > -1; });
  var colKamis = headerRow.findIndex(function(h) { return h.indexOf('kamis') > -1; });
  var colKodeGuru = headerRow.findIndex(function(h) { return h.indexOf('kode guru') > -1; });
  var colPeran = headerRow.findIndex(function(h) { return h.indexOf('peran') > -1; });
  if (colNo === -1) colNo = 0;
  if (colNama === -1) colNama = 1;
  if (colJabatan === -1) colJabatan = 2;
  if (colSabtu === -1) colSabtu = 3;
  if (colAhad === -1) colAhad = 4;
  if (colSenin === -1) colSenin = 5;
  if (colSelasa === -1) colSelasa = 6;
  if (colRabu === -1) colRabu = 7;
  if (colKamis === -1) colKamis = 8;

  var result = [];
  for (var i = 1; i < displayRows.length; i++) {
    var r = displayRows[i];
    var namaVal = r[colNama] !== undefined ? String(r[colNama]).trim() : '';
    if (namaVal && namaVal.toLowerCase() !== 'nama' && namaVal.toLowerCase() !== 'nama (guru dan staf)') {
      var rawKodeGuru = colKodeGuru > -1 && r[colKodeGuru] !== undefined ? String(r[colKodeGuru]).trim() : '';
      var numKodeGuru = rawKodeGuru ? parseInt(rawKodeGuru, 10) : '';
      if (typeof numKodeGuru === 'number' && isNaN(numKodeGuru)) numKodeGuru = '';
      result.push({
        no: r[colNo] || i,
        nama: namaVal,
        jabatan: String(r[colJabatan] || '-'),
        kodeGuru: numKodeGuru,
        peran: colPeran > -1 ? String(r[colPeran] || '').trim() : '',
        mapelSabtu: String(r[colSabtu] || '-'),
        mapelAhad: String(r[colAhad] || '-'),
        mapelSenin: String(r[colSenin] || '-'),
        mapelSelasa: String(r[colSelasa] || '-'),
        mapelRabu: String(r[colRabu] || '-'),
        mapelKamis: String(r[colKamis] || '-')
      });
    }
  }
  return result;
}

function getJadwalData(ss) {
  if (!ss) ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) return { rows: [], jadwalAktif: null, terms: [] };
  var sheet = findSheetFlexible(ss, ['Jadwal_Pelajaran', 'Jadwal Pelajaran', 'Jadwal'], ['jadwal']);
  var settings = getSettingsData(ss) || {};
  var activeYear = settings.jadwalTahunAjaran ? String(settings.jadwalTahunAjaran).trim() : '';
  var activeSem = settings.jadwalSemester ? String(settings.jadwalSemester).trim() : '';
  if (!sheet || sheet.getLastRow() <= 1) {
    return { rows: [], jadwalAktif: activeYear && activeSem ? { tahunAjaran: activeYear, semester: activeSem } : null, terms: [] };
  }
  var displayRows = sheet.getDataRange().getDisplayValues();
  var headerRow = displayRows[0].map(function(h) { return String(h).toLowerCase().trim().replace(/[\s\-]+/g, '_'); });
  var colTahun = headerRow.findIndex(function(h) { return h.indexOf('tahun') > -1; });
  var colSemester = headerRow.findIndex(function(h) { return h.indexOf('semester') > -1; });
  var colHari = headerRow.findIndex(function(h) { return h.indexOf('hari') > -1; });
  var colSesi = headerRow.findIndex(function(h) { return h.indexOf('sesi') > -1; });
  var colJamMulai = headerRow.findIndex(function(h) { return h.indexOf('jam_mulai') > -1 || h.indexOf('mulai') > -1; });
  var colJamSelesai = headerRow.findIndex(function(h) { return h.indexOf('jam_selesai') > -1 || h.indexOf('selesai') > -1; });
  var colKelas = headerRow.findIndex(function(h) { return h.indexOf('kelas') > -1; });
  var colKodeGuru = headerRow.findIndex(function(h) { return h.indexOf('kode_guru') > -1 || h.indexOf('kodeguru') > -1; });
  var colNamaGuru = headerRow.findIndex(function(h) { return h.indexOf('nama_guru') > -1 || h.indexOf('guru') > -1; });
  var colKodeMapel = headerRow.findIndex(function(h) { return h.indexOf('kode_mapel') > -1; });
  var colNamaMapel = headerRow.findIndex(function(h) { return h.indexOf('nama_mapel') > -1 || h.indexOf('mapel') > -1; });

  var rows = [], termMap = {}, terms = [];
  for (var i = 1; i < displayRows.length; i++) {
    var r = displayRows[i];
    if (r.every(function(v) { return !v || String(v).trim() === ''; })) continue;
    var parsedKode = colKodeGuru > -1 && r[colKodeGuru] ? (parseInt(String(r[colKodeGuru]), 10) || 0) : 0;
    var rTahun = colTahun > -1 ? String(r[colTahun] || '').trim() : '';
    var rSem = colSemester > -1 ? String(r[colSemester] || '').trim() : '';
    var jMulai = colJamMulai > -1 ? String(r[colJamMulai] || '').trim() : '';
    var jSelesai = colJamSelesai > -1 ? String(r[colJamSelesai] || '').trim() : '';
    if (rTahun && rSem && !termMap[rTahun.toLowerCase() + '|' + rSem.toLowerCase()]) {
      termMap[rTahun.toLowerCase() + '|' + rSem.toLowerCase()] = true;
      terms.push({ tahunAjaran: rTahun, semester: rSem });
    }
    rows.push({
      tahunAjaran: rTahun, semester: rSem,
      hari: colHari > -1 ? String(r[colHari] || '').trim() : '',
      sesi: colSesi > -1 ? String(r[colSesi] || '').trim() : '',
      jamMulai: jMulai, jamSelesai: jSelesai,
      jam: (jMulai && jSelesai) ? (jMulai + ' - ' + jSelesai) : '',
      kelas: colKelas > -1 ? String(r[colKelas] || '').trim() : '',
      kodeGuru: parsedKode,
      namaGuru: colNamaGuru > -1 ? String(r[colNamaGuru] || '').trim() : '',
      kodeMapel: (colKodeMapel > -1 ? String(r[colKodeMapel] || '').trim() : '') || '-',
      namaMapel: (colNamaMapel > -1 ? String(r[colNamaMapel] || '').trim() : '') || '-'
    });
  }
  return { rows: rows, jadwalAktif: (activeYear && activeSem) ? { tahunAjaran: activeYear, semester: activeSem } : (terms[0] || null), terms: terms };
}

function getCutiData(ss) {
  var sheet = ensureCutiSheet(ss);
  if (!sheet || sheet.getLastRow() <= 1) return [];
  var rows = sheet.getDataRange().getValues();
  var displayRows = sheet.getDataRange().getDisplayValues();
  var result = [];
  for (var i = 1; i < rows.length; i++) {
    var d = displayRows[i] || [], r = rows[i];
    var namaVal = String(d[2] || r[2] || '').trim();
    if (!namaVal) continue;
    var tglMulai = d[6] ? formatDate(d[6]) : formatDate(r[6]);
    result.push({
      id: String(d[0] || r[0] || ('CUTI-' + i)).trim(),
      waktuPengajuan: String(d[1] || r[1] || '').trim(),
      nama: namaVal, jabatan: String(d[3] || r[3] || '-').trim(), peran: String(d[4] || r[4] || '-').trim(),
      jenisCuti: String(d[5] || r[5] || 'Cuti').trim(), tanggalMulai: tglMulai,
      tanggalSelesai: (d[7] ? formatDate(d[7]) : formatDate(r[7])) || tglMulai,
      jumlahHariEfektif: parseInt(String(d[8] || r[8] || '1'), 10) || 1,
      cakupan: String(d[9] || r[9] || 'wajib_hadir').trim(),
      guruPengganti: String(d[10] || r[10] || '').trim(), nomorSurat: String(d[11] || r[11] || '').trim(),
      catatan: String(d[12] || r[12] || '').trim(), statusPengajuan: String(d[13] || r[13] || 'Aktif').trim()
    });
  }
  return result;
}

function getSpData(ss) {
  var sheet = ensureSpSheet(ss);
  if (!sheet || sheet.getLastRow() <= 1) return [];
  var rows = sheet.getDataRange().getValues();
  var displayRows = sheet.getDataRange().getDisplayValues();
  var result = [];
  for (var i = 1; i < rows.length; i++) {
    var d = displayRows[i] || [], r = rows[i];
    var namaVal = String(d[8] || r[8] || '').trim();
    if (!namaVal) continue;
    var rawPem = String(d[19] || r[19] || '').trim().toUpperCase();
    result.push({
      id: String(d[0] || r[0] || ('SP-' + i)).trim(),
      waktuDibuat: String(d[1] || r[1] || '').trim(),
      nomorSurat: String(d[2] || r[2] || '').replace(/^'/, '').trim(),
      tanggalSurat: d[3] ? formatDate(d[3]) : formatDate(r[3]),
      tahap: String(d[4] || r[4] || 'Teguran / Pembinaan I').trim(),
      jenisDokumen: String(d[5] || r[5] || 'berita_acara_pembinaan').trim(),
      penerbit: String(d[6] || r[6] || 'Waka Kurikulum').trim(),
      urutanKe: parseInt(String(d[7] || r[7] || '1'), 10) || 1,
      nama: namaVal,
      nipNty: String(d[9] || r[9] || '-').replace(/^'/, '').trim(),
      jabatan: String(d[10] || r[10] || '-').trim(),
      mataPelajaran: String(d[11] || r[11] || '-').trim(),
      lokasiPertemuan: String(d[12] || r[12] || '').trim(),
      alasanUtama: String(d[13] || r[13] || '').trim(),
      tanggalRapatAbsen: d[14] ? formatDate(d[14]) : formatDate(r[14]),
      periodeBulan: String(d[15] || r[15] || '').trim(),
      persentaseKehadiran: String(d[16] || r[16] || '').trim(),
      pelanggaranLainnya: String(d[17] || r[17] || '').trim(),
      catatanKlarifikasi: String(d[18] || r[18] || '').trim(),
      disertaiPemanggilan: rawPem === 'YA' || rawPem === 'TRUE',
      tanggalPemanggilan: d[20] ? formatDate(d[20]) : formatDate(r[20]),
      jamPemanggilan: String(d[21] || r[21] || '').replace(/^'/, '').trim(),
      tempatPemanggilan: String(d[22] || r[22] || '').trim(),
      riwayatTerkait: String(d[23] || r[23] || '').trim(),
      namaPenandatangan: String(d[24] || r[24] || '').trim(),
      nipPenandatangan: String(d[25] || r[25] || '').replace(/^'/, '').trim(),
      statusTindakLanjut: String(d[26] || r[26] || 'Diterbitkan').trim(),
      rincianPelanggaran: String(d[27] || r[27] || '').trim()
    });
  }
  return result;
}

function getLogData(ss) {
  if (!ss) ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) return [];
  var sheet = findLegacyLogSheet_(ss);
  if (!sheet || sheet.getLastRow() <= 1) return [];
  ensureLogHeaders(sheet);

  var rows = sheet.getDataRange().getValues();
  var displayRows = sheet.getDataRange().getDisplayValues();
  var headerRow = rows[0].map(function(h) { return String(h).toLowerCase().trim(); });
  var colNama = headerRow.findIndex(function(h) { return h === 'nama' || h.indexOf('nama') > -1; });
  var colTanggal = headerRow.findIndex(function(h) { return h === 'tanggal' || h.indexOf('tgl') > -1 || h.indexOf('tanggal') > -1; });
  var colJam = headerRow.findIndex(function(h) { return h.indexOf('jam') > -1 && h.indexOf('time') === -1; });
  var colStatus = headerRow.findIndex(function(h) { return h === 'status' || h.indexOf('status') > -1; });
  var colJabatan = headerRow.findIndex(function(h) { return h.indexOf('jabatan') > -1; });
  var colMapel = headerRow.findIndex(function(h) { return h.indexOf('mapel') > -1; });
  var colHari = headerRow.findIndex(function(h) { return h === 'hari'; });
  var colId = headerRow.findIndex(function(h) { return h === 'id'; });
  var colTimestamp = headerRow.findIndex(function(h) { return h.indexOf('time') > -1 || h.indexOf('timestamp') > -1; });
  var colKet = headerRow.findIndex(function(h) { return h.indexOf('keterangan') > -1 || h.indexOf('ket') > -1; });

  if (colId === -1) colId = 0;
  if (colTimestamp === -1) colTimestamp = 1;
  if (colTanggal === -1) colTanggal = 2;
  if (colHari === -1) colHari = 3;
  if (colNama === -1) colNama = 4;
  if (colJabatan === -1) colJabatan = 5;
  if (colMapel === -1) colMapel = 6;
  if (colJam === -1) colJam = 7;
  if (colStatus === -1) colStatus = 8;
  if (colKet === -1) colKet = 9;

  var result = [];
  for (var i = 1; i < rows.length; i++) {
    var r = rows[i], d = displayRows[i] || [];
    var namaVal = String(d[colNama] !== undefined ? d[colNama] : (r[colNama] || '')).trim();
    var tglVal = d[colTanggal] ? formatDate(d[colTanggal]) : formatDate(r[colTanggal]);
    var jamVal = formatTime(d[colJam] !== undefined && d[colJam] !== '' ? d[colJam] : r[colJam]);
    if (namaVal || tglVal) {
      result.push({
        id: String(d[colId] || r[colId] || ('LOG-' + i)),
        timestamp: String(d[colTimestamp] || r[colTimestamp] || ''),
        tanggal: tglVal,
        hari: String(d[colHari] || r[colHari] || ''),
        nama: namaVal,
        jabatan: String(d[colJabatan] || r[colJabatan] || '-'),
        mapelHariIni: String(d[colMapel] || r[colMapel] || '-'),
        jamDatang: jamVal,
        status: String(d[colStatus] || r[colStatus] || 'Tepat Waktu'),
        keterangan: String(d[colKet] || r[colKet] || '')
      });
    }
  }
  return result;
}

function formatTime(val) {
  if (!val) return '-';
  if (val instanceof Date) return Utilities.formatDate(val, getSchoolTimeZone(SpreadsheetApp.getActiveSpreadsheet()), 'HH:mm');
  var str = String(val).trim();
  if (!str || str === '-') return '-';
  var m = str.match(/(\d{1,2}):(\d{2})/);
  return m ? (String(m[1]).padStart(2, '0') + ':' + String(m[2]).padStart(2, '0')) : str;
}

function formatDate(val) {
  if (!val) return '';
  if (val instanceof Date) return Utilities.formatDate(val, getSchoolTimeZone(SpreadsheetApp.getActiveSpreadsheet()), 'yyyy-MM-dd');
  var str = String(val).trim();
  if (str.indexOf('T') > -1) str = str.split('T')[0];
  var isoMatch = str.match(/^(\d{4})[/-](\d{1,2})[/-](\d{1,2})/);
  if (isoMatch) return isoMatch[1] + '-' + String(isoMatch[2]).padStart(2, '0') + '-' + String(isoMatch[3]).padStart(2, '0');
  var dmyMatch = str.match(/^(\d{1,2})[/-](\d{1,2})[/-](\d{4})/);
  if (dmyMatch) return dmyMatch[3] + '-' + String(dmyMatch[2]).padStart(2, '0') + '-' + String(dmyMatch[1]).padStart(2, '0');
  return str;
}

function createJsonResponse(data) {
  return ContentService.createTextOutput(JSON.stringify(data)).setMimeType(ContentService.MimeType.JSON);
}
