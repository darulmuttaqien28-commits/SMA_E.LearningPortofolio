/**
 * English Portfolio Backend - Kelas 11 & Multi-Jenjang
 * Deploy sebagai Web App: Execute as "Me", Who has access: "Anyone"
 */

const CONFIG = {
  SPREADSHEET_ID: '', // Kosongkan jika script terikat (bound) langsung ke Google Sheets
  AUDIO_FOLDER_ID: '', // Opsional: isi ID Folder Google Drive untuk menyimpan rekaman speaking siswa
  SESSION_HOURS: 12,
  DEFAULT_TARGET: {
    target_rata_rata: 80,
    target_penyelesaian_pct: 90,
    minimal_tugas_wajib: 10
  }
};

const REKAP_HEADERS = [
  'nis',
  'nama_lengkap',
  'kelas_id',
  'nama_kelas',
  'tugas_selesai',
  'total_tugas_aktif',
  'persen_selesai',
  'rata_rata_nilai',
  'jumlah_terlambat',
  'status_target',
  'pesan_peringatan',
  'updated_at'
];

function getSpreadsheet() {
  if (CONFIG.SPREADSHEET_ID) {
    return SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID);
  }
  const active = SpreadsheetApp.getActiveSpreadsheet();
  if (!active) {
    throw new Error('Spreadsheet tidak ditemukan. Isi CONFIG.SPREADSHEET_ID atau bind script ke Spreadsheet.');
  }
  return active;
}

function ensureSheets(ss) {
  const schemas = {
    USERS: ['nis', 'nama_lengkap', 'kelas_id', 'nama_kelas', 'jenjang_bank', 'role', 'pin_hash', 'salt', 'wajib_ganti_pin', 'status_akun'],
    CLASSES: ['kelas_id', 'nama_kelas', 'jenjang_bank', 'target_rata_rata', 'target_penyelesaian_pct', 'minimal_tugas_wajib'],
    SESSIONS: ['token', 'nis', 'role', 'kelas_id', 'created_at', 'expires_at', 'active'],
    ASSIGNMENTS: ['assignment_id', 'tugas_id', 'kelas_id', 'bulan', 'materi', 'judul_tugas', 'tipe_tugas', 'mode_akses', 'bank_file', 'aktif', 'deadline'],
    QUESTION_KEYS: ['tugas_id', 'soal_id', 'jenis', 'kunci_jawaban', 'bobot'],
    SUBMISSIONS: ['hasil_id', 'nis', 'tugas_id', 'assignment_id', 'kelas_id', 'status_pengerjaan', 'nilai_otomatis', 'nilai_rubrik', 'nilai_akhir', 'catatan_guru', 'terlambat', 'submitted_at', 'graded_at'],
    SUBMISSION_ITEMS: ['hasil_id', 'soal_id', 'jenis', 'jawaban_siswa', 'skor_item', 'diperiksa_oleh'],
    REKAP_SISWA: REKAP_HEADERS
  };

  Object.keys(schemas).forEach((name) => {
    let sheet = ss.getSheetByName(name);
    if (!sheet) {
      sheet = ss.insertSheet(name);
      sheet.appendRow(schemas[name]);
    } else if (sheet.getLastRow() === 0) {
      sheet.appendRow(schemas[name]);
    }
  });
}

function doGet(e) {
  try {
    const ss = getSpreadsheet();
    ensureSheets(ss);

    const params = (e && e.parameter) || {};
    const action = String(params.action || '').trim();
    const token = String(params.token || '').trim();

    if (action === 'session') {
      const check = verifySession(ss, token);
      if (!check.ok) return jsonResponse({ ok: false, error: check.error });
      return jsonResponse({ ok: true, session: check.session });
    }

    if (action === 'get_student_dashboard') {
      const check = verifySession(ss, token);
      if (!check.ok) return jsonResponse({ ok: false, error: check.error });
      return jsonResponse(buildStudentDashboard(ss, check.session));
    }

    if (action === 'get_admin_dashboard') {
      const check = verifySession(ss, token);
      if (!check.ok) return jsonResponse({ ok: false, error: check.error });
      const role = String(check.session.role || '').toUpperCase();
      if (role !== 'TEACHER' && role !== 'ADMIN') {
        return jsonResponse({ ok: false, error: 'Akses ditolak. Bukan akun TEACHER atau ADMIN.' });
      }
      const kelasId = String(params.kelas_id || 'ALL').trim();
      return jsonResponse(buildAdminDashboard(ss, kelasId));
    }

    return jsonResponse({ ok: false, error: 'Aksi GET tidak dikenali.' });
  } catch (err) {
    return jsonResponse({ ok: false, error: err.message || 'Kesalahan server.' });
  }
}

function doPost(e) {
  try {
    const ss = getSpreadsheet();
    ensureSheets(ss);

    const rawBody = e && e.postData && e.postData.contents ? e.postData.contents : '{}';
    const body = JSON.parse(rawBody);
    const action = String(body.action || '').trim();

    if (action === 'login') {
      return jsonResponse(handleLogin(ss, body));
    }

    if (action === 'logout') {
      return jsonResponse(handleLogout(ss, body.token));
    }

    if (action === 'change_pin') {
      const check = verifySession(ss, body.token);
      if (!check.ok) return jsonResponse({ ok: false, error: check.error });
      return jsonResponse(handleChangePin(ss, check.session, body.pin, body.newPin));
    }

    if (action === 'submit_task') {
      const check = verifySession(ss, body.token);
      if (!check.ok) return jsonResponse({ ok: false, error: check.error });
      return jsonResponse(handleSubmitTask(ss, check.session, body));
    }

    if (action === 'grade_rubric') {
      const check = verifySession(ss, body.token);
      if (!check.ok) return jsonResponse({ ok: false, error: check.error });
      const role = String(check.session.role || '').toUpperCase();
      if (role !== 'TEACHER' && role !== 'ADMIN') {
        return jsonResponse({ ok: false, error: 'Hanya TEACHER atau ADMIN yang dapat menilai rubrik.' });
      }
      return jsonResponse(handleGradeRubric(ss, body));
    }

    if (action === 'recalculate_rekap') {
      const check = verifySession(ss, body.token);
      if (!check.ok) return jsonResponse({ ok: false, error: check.error });
      const role = String(check.session.role || '').toUpperCase();
      if (role !== 'TEACHER' && role !== 'ADMIN') {
        return jsonResponse({ ok: false, error: 'Hanya TEACHER atau ADMIN yang dapat menghitung ulang rekap.' });
      }
      recalculateRekap(ss, String(body.kelas_id || 'ALL'));
      return jsonResponse({ ok: true, message: 'Rekap portofolio berhasil diperbarui.' });
    }

    if (action === 'generate_pin_hash') {
      const check = verifySession(ss, body.token);
      if (!check.ok) return jsonResponse({ ok: false, error: check.error });
      const role = String(check.session.role || '').toUpperCase();
      if (role !== 'TEACHER' && role !== 'ADMIN') {
        return jsonResponse({ ok: false, error: 'Akses ditolak.' });
      }
      const pin = String(body.pin || '').trim();
      if (pin.length < 4) return jsonResponse({ ok: false, error: 'PIN minimal 4 karakter.' });
      const salt = Utilities.getUuid().slice(0, 8);
      const pinHash = hashPin(pin, salt);
      return jsonResponse({ ok: true, pin_hash: pinHash, salt: salt });
    }

    return jsonResponse({ ok: false, error: 'Aksi POST tidak dikenali.' });
  } catch (err) {
    return jsonResponse({ ok: false, error: err.message || 'Kesalahan server.' });
  }
}

/* ==================== AUTH & SESSION ==================== */

function handleLogin(ss, body) {
  const nis = String(body.nis || '').trim();
  const pin = String(body.pin || '').trim();
  if (!nis || !pin) {
    return { ok: false, error: 'NIS dan PIN wajib diisi.' };
  }

  const users = readSheetAsObjects(ss.getSheetByName('USERS'));
  const user = users.find((u) => String(u.nis).trim() === nis);

  if (!user) {
    return { ok: false, error: 'NIS tidak terdaftar.' };
  }
  if (String(user.status_akun || 'ACTIVE').toUpperCase() === 'LOCKED') {
    return { ok: false, error: 'Akun terkunci. Hubungi guru Bahasa Inggris Anda.' };
  }

  const salt = String(user.salt || '').trim();
  const storedHash = String(user.pin_hash || '').trim();
  const computedHash = salt ? hashPin(pin, salt) : sha256Hex(pin);

  // Fallback jika storedHash berupa sha256 tanpa salt atau plain text awal saat migrasi
  const validPin =
    (storedHash && computedHash === storedHash) ||
    (storedHash && sha256Hex(pin) === storedHash) ||
    (!storedHash && pin === String(user.pin || ''));

  if (!validPin) {
    return { ok: false, error: 'NIS atau PIN tidak sesuai.' };
  }

  const kelasInfo = getClassInfo(ss, user.kelas_id, user.nama_kelas, user.jenjang_bank);
  const now = new Date();
  const expiresAt = new Date(now.getTime() + CONFIG.SESSION_HOURS * 3600 * 1000);
  const token = Utilities.getUuid();

  ss.getSheetByName('SESSIONS').appendRow([
    token,
    nis,
    String(user.role || 'STUDENT').toUpperCase(),
    kelasInfo.kelas_id,
    now.toISOString(),
    expiresAt.toISOString(),
    'TRUE'
  ]);

  const sessionObj = buildSessionObject(user, kelasInfo, token, expiresAt.toISOString());
  return {
    ok: true,
    session: sessionObj,
    target: kelasInfo.target
  };
}

function handleLogout(ss, token) {
  if (!token) return { ok: true };
  const sheet = ss.getSheetByName('SESSIONS');
  const data = sheet.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    if (String(data[i][0]) === String(token)) {
      sheet.getRange(i + 1, 7).setValue('FALSE');
    }
  }
  return { ok: true };
}

function handleChangePin(ss, session, oldPin, newPin) {
  const pOld = String(oldPin || '').trim();
  const pNew = String(newPin || '').trim();
  if (pNew.length < 4) {
    return { ok: false, error: 'PIN baru minimal 4 karakter.' };
  }

  const sheet = ss.getSheetByName('USERS');
  const rows = sheet.getDataRange().getValues();
  const headers = rows[0].map((h) => String(h).trim());
  const nisIdx = headers.indexOf('nis');
  const hashIdx = headers.indexOf('pin_hash');
  const saltIdx = headers.indexOf('salt');
  const forceIdx = headers.indexOf('wajib_ganti_pin');

  for (let i = 1; i < rows.length; i++) {
    if (String(rows[i][nisIdx]).trim() === String(session.nis).trim()) {
      const salt = String(rows[i][saltIdx] || '').trim();
      const storedHash = String(rows[i][hashIdx] || '').trim();
      const oldMatches =
        (salt && hashPin(pOld, salt) === storedHash) ||
        (storedHash && sha256Hex(pOld) === storedHash);

      if (!oldMatches) {
        return { ok: false, error: 'PIN lama tidak sesuai.' };
      }

      const newSalt = salt || Utilities.getUuid().slice(0, 8);
      const newHash = hashPin(pNew, newSalt);

      if (saltIdx >= 0) sheet.getRange(i + 1, saltIdx + 1).setValue(newSalt);
      if (hashIdx >= 0) sheet.getRange(i + 1, hashIdx + 1).setValue(newHash);
      if (forceIdx >= 0) sheet.getRange(i + 1, forceIdx + 1).setValue('FALSE');

      const updatedSession = Object.assign({}, session, { wajib_ganti_pin: false });
      return { ok: true, session: updatedSession, message: 'PIN berhasil diperbarui.' };
    }
  }

  return { ok: false, error: 'Akun tidak ditemukan.' };
}

function verifySession(ss, token) {
  if (!token) return { ok: false, error: 'Token sesi tidak ada.' };
  const sessions = readSheetAsObjects(ss.getSheetByName('SESSIONS'));
  const found = sessions.find((s) => String(s.token) === String(token) && String(s.active).toUpperCase() === 'TRUE');
  if (!found) return { ok: false, error: 'Sesi tidak valid atau sudah keluar.' };

  const exp = new Date(found.expires_at);
  if (isNaN(exp.getTime()) || exp.getTime() < Date.now()) {
    return { ok: false, error: 'Sesi sudah kedaluwarsa.' };
  }

  const users = readSheetAsObjects(ss.getSheetByName('USERS'));
  const user = users.find((u) => String(u.nis).trim() === String(found.nis).trim());
  if (!user) return { ok: false, error: 'Pengguna tidak ditemukan.' };

  const kelasInfo = getClassInfo(ss, user.kelas_id, user.nama_kelas, user.jenjang_bank);
  return {
    ok: true,
    session: buildSessionObject(user, kelasInfo, token, found.expires_at)
  };
}

function buildSessionObject(user, kelasInfo, token, expiresAt) {
  const wajibGanti = ['TRUE', '1', 'YES', 'YA'].includes(String(user.wajib_ganti_pin || '').toUpperCase());
  return {
    token: token,
    nis: String(user.nis),
    nama_lengkap: String(user.nama_lengkap || ''),
    role: String(user.role || 'STUDENT').toUpperCase(),
    kelas_id: kelasInfo.kelas_id,
    nama_kelas: kelasInfo.nama_kelas,
    jenjang_bank: kelasInfo.jenjang_bank,
    wajib_ganti_pin: wajibGanti,
    expires_at: expiresAt
  };
}

function getClassInfo(ss, rawKelasId, rawNamaKelas, rawJenjang) {
  const kelasId = String(rawKelasId || 'XI-1').trim();
  const classes = readSheetAsObjects(ss.getSheetByName('CLASSES'));
  const found = classes.find((c) => String(c.kelas_id).trim() === kelasId);

  const namaKelas = String((found && found.nama_kelas) || rawNamaKelas || kelasId).trim();
  const jenjangBank = inferJenjangBank((found && found.jenjang_bank) || rawJenjang || kelasId);

  const target = {
    target_rata_rata: Number((found && found.target_rata_rata) || CONFIG.DEFAULT_TARGET.target_rata_rata),
    target_penyelesaian_pct: Number((found && found.target_penyelesaian_pct) || CONFIG.DEFAULT_TARGET.target_penyelesaian_pct),
    minimal_tugas_wajib: Number((found && found.minimal_tugas_wajib) || CONFIG.DEFAULT_TARGET.minimal_tugas_wajib)
  };

  return { kelas_id: kelasId, nama_kelas: namaKelas, jenjang_bank: jenjangBank, target: target };
}

function inferJenjangBank(val) {
  const s = String(val || '').toUpperCase();
  if (s.includes('BANK_11') || s.includes('XI') || s.includes('11')) return 'BANK_11';
  if (s.includes('BANK_12') || s.includes('XII') || s.includes('12')) return 'BANK_12';
  if (s.includes('BANK_10') || s.includes('X') || s.includes('10')) return 'BANK_10';
  if (s.includes('BANK_9') || s.includes('IX') || s.includes('9')) return 'BANK_9';
  if (s.includes('BANK_8') || s.includes('VIII') || s.includes('8')) return 'BANK_8';
  return 'BANK_7';
}

function resolveBankFile(jenjangBank) {
  const map = {
    BANK_7: 'bank_kelas7.html',
    BANK_8: 'bank_kelas8.html',
    BANK_9: 'bank_kelas9.html',
    BANK_10: 'bank_kelas10.html',
    BANK_11: 'bank_kelas11.html',
    BANK_12: 'bank_kelas12.html'
  };
  return map[String(jenjangBank || '').toUpperCase()] || 'bank_kelas11.html';
}

/* ==================== STUDENT DASHBOARD & SUBMIT ==================== */

function buildStudentDashboard(ss, session) {
  const kelasInfo = getClassInfo(ss, session.kelas_id, session.nama_kelas, session.jenjang_bank);
  const assignments = readSheetAsObjects(ss.getSheetByName('ASSIGNMENTS')).filter((a) => {
    const aktif = !['FALSE', '0', 'NO', 'TIDAK'].includes(String(a.aktif || 'TRUE').toUpperCase());
    const matchKelas = !a.kelas_id || String(a.kelas_id).trim() === 'ALL' || String(a.kelas_id).trim() === kelasInfo.kelas_id;
    return aktif && matchKelas;
  });

  const submissions = readSheetAsObjects(ss.getSheetByName('SUBMISSIONS')).filter(
    (s) => String(s.nis).trim() === String(session.nis).trim()
  );

  const subByTugas = {};
  submissions.forEach((s) => {
    subByTugas[String(s.tugas_id).trim()] = s;
  });

  const defaultBankFile = resolveBankFile(kelasInfo.jenjang_bank);

  const tasks = assignments.map((a) => {
    const tId = String(a.tugas_id || '').trim();
    const sub = subByTugas[tId];
    let statusPengerjaan = 'TERSEDIA';
    let nilaiAkhir = null;
    let catatanGuru = '';

    if (sub) {
      statusPengerjaan = String(sub.status_pengerjaan || 'SELESAI').toUpperCase();
      if (sub.nilai_akhir !== '' && sub.nilai_akhir !== null && !isNaN(Number(sub.nilai_akhir))) {
        nilaiAkhir = Number(sub.nilai_akhir);
      }
      catatanGuru = String(sub.catatan_guru || '');
    }

    return {
      assignment_id: String(a.assignment_id || tId),
      tugas_id: tId,
      bank_file: String(a.bank_file || defaultBankFile),
      bulan: String(a.bulan || ''),
      materi: String(a.materi || 'Portofolio Bahasa Inggris'),
      judul_tugas: String(a.judul_tugas || tId),
      tipe_tugas: String(a.tipe_tugas || 'AUTO_GRADED'),
      mode_akses: String(a.mode_akses || 'WAJIB'),
      status_pengerjaan: statusPengerjaan,
      nilai_akhir: nilaiAkhir,
      catatan_guru: catatanGuru
    };
  });

  const completedSubs = submissions.filter(
    (s) => String(s.status_pengerjaan).toUpperCase() === 'SELESAI' && s.nilai_akhir !== '' && !isNaN(Number(s.nilai_akhir))
  );
  const totalActive = tasks.length || kelasInfo.target.minimal_tugas_wajib;
  const doneCount = completedSubs.length;
  const avgScore =
    doneCount > 0
      ? Math.round((completedSubs.reduce((acc, s) => acc + Number(s.nilai_akhir), 0) / doneCount) * 10) / 10
      : 0;
  const pctDone = totalActive > 0 ? Math.min(100, Math.round((doneCount / totalActive) * 100)) : 0;

  return {
    ok: true,
    target: kelasInfo.target,
    summary: {
      tugas_selesai: doneCount,
      total_tugas_aktif: totalActive,
      minimal_tugas_wajib: kelasInfo.target.minimal_tugas_wajib,
      persen_penyelesaian: pctDone,
      rata_rata_nilai: avgScore
    },
    tasks: tasks
  };
}

function handleSubmitTask(ss, session, body) {
  const tugasId = String(body.tugas_id || '').trim();
  const assignmentId = String(body.assignment_id || tugasId).trim();
  const answers = Array.isArray(body.answers) ? body.answers : [];

  if (!tugasId) {
    return { ok: false, error: 'tugas_id wajib dikirim.' };
  }

  const assignments = readSheetAsObjects(ss.getSheetByName('ASSIGNMENTS'));
  const assignment = assignments.find(
    (a) => String(a.tugas_id).trim() === tugasId || String(a.assignment_id).trim() === assignmentId
  );

  const tipeTugas = String((assignment && assignment.tipe_tugas) || 'AUTO_GRADED').toUpperCase();
  const keys = readSheetAsObjects(ss.getSheetByName('QUESTION_KEYS')).filter(
    (k) => String(k.tugas_id).trim() === tugasId
  );
  const keyMap = {};
  keys.forEach((k) => {
    keyMap[String(k.soal_id).trim()] = k;
  });

  const hasilId = 'HSL-' + session.nis + '-' + tugasId + '-' + Utilities.getUuid().slice(0, 6);
  const nowIso = new Date().toISOString();

  let totalWeight = 0;
  let earnedWeight = 0;
  let hasRubricOrAudio = false;

  const itemsSheet = ss.getSheetByName('SUBMISSION_ITEMS');

  answers.forEach((ans) => {
    const soalId = String(ans.soal_id || '').trim();
    const jenis = String(ans.jenis || '').trim();
    let jawabanStr = String(ans.jawaban || '');

    if (jenis === 'speaking' && jawabanStr.startsWith('data:audio')) {
      hasRubricOrAudio = true;
      jawabanStr = saveAudioToDriveIfConfigured(ss, session.nis, tugasId, soalId, jawabanStr);
    } else if (jenis === 'writing' || jenis === 'speaking') {
      hasRubricOrAudio = true;
    }

    let skorItem = '';
    let diperiksaOleh = 'MENUNGGU_GURU';

    if (keyMap[soalId] && (jenis === 'mcq' || jenis === 'short_text')) {
      const k = keyMap[soalId];
      const bobot = Number(k.bobot) || 1;
      totalWeight += bobot;
      const isCorrect = normalizeAnswer(jawabanStr) === normalizeAnswer(k.kunci_jawaban);
      const itemScore = isCorrect ? bobot : 0;
      earnedWeight += itemScore;
      skorItem = Math.round((itemScore / bobot) * 100);
      diperiksaOleh = 'AUTO';
    }

    itemsSheet.appendRow([hasilId, soalId, jenis, jawabanStr, skorItem, diperiksaOleh]);
  });

  const autoScore = totalWeight > 0 ? Math.round((earnedWeight / totalWeight) * 1000) / 10 : null;
  const isRubricTask = tipeTugas.includes('RUBRIC') || hasRubricOrAudio || autoScore === null;

  const statusPengerjaan = isRubricTask ? 'MENUNGGU_GURU' : 'SELESAI';
  const nilaiAkhir = isRubricTask ? '' : autoScore;
  const gradedAt = isRubricTask ? '' : nowIso;

  let isLate = 'FALSE';
  if (assignment && assignment.deadline) {
    const dl = new Date(assignment.deadline);
    if (!isNaN(dl.getTime()) && Date.now() > dl.getTime()) {
      isLate = 'TRUE';
    }
  }

  ss.getSheetByName('SUBMISSIONS').appendRow([
    hasilId,
    session.nis,
    tugasId,
    assignmentId,
    session.kelas_id,
    statusPengerjaan,
    autoScore !== null ? autoScore : '',
    '',
    nilaiAkhir,
    '',
    isLate,
    nowIso,
    gradedAt
  ]);

  recalculateRekap(ss, session.kelas_id);

  return {
    ok: true,
    hasil_id: hasilId,
    status_pengerjaan: statusPengerjaan,
    nilai_akhir: nilaiAkhir,
    message: isRubricTask
      ? 'Jawaban terkirim dan menunggu penilaian rubrik dari guru.'
      : 'Jawaban terkirim dan dinilai otomatis.'
  };
}

function saveAudioToDriveIfConfigured(ss, nis, tugasId, soalId, dataUrl) {
  try {
    if (!CONFIG.AUDIO_FOLDER_ID) {
      return '[Audio Speaking Terkirim - Atur AUDIO_FOLDER_ID untuk simpan ke Drive]';
    }
    const match = dataUrl.match(/^data:(audio\/[^;]+);base64,(.+)$/);
    if (!match) return '[Format audio tidak dikenali]';
    const mimeType = match[1];
    const base64Data = match[2];
    const bytes = Utilities.base64Decode(base64Data);
    const ext = mimeType.includes('mp4') || mimeType.includes('m4a') ? 'm4a' : mimeType.includes('mpeg') ? 'mp3' : 'webm';
    const fileName = `${nis}_${tugasId}_${soalId}_${Date.now()}.${ext}`;
    const folder = DriveApp.getFolderById(CONFIG.AUDIO_FOLDER_ID);
    const blob = Utilities.newBlob(bytes, mimeType, fileName);
    const file = folder.createFile(blob);
    file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
    return file.getUrl();
  } catch (err) {
    return '[Audio diterima, gagal unggah ke Drive: ' + err.message + ']';
  }
}

/* ==================== ADMIN DASHBOARD, RUBRIC & REKAP ==================== */

function buildAdminDashboard(ss, kelasIdFilter) {
  const users = readSheetAsObjects(ss.getSheetByName('USERS')).filter(
    (u) => String(u.role || 'STUDENT').toUpperCase() === 'STUDENT'
  );
  const classes = readSheetAsObjects(ss.getSheetByName('CLASSES'));
  const submissions = readSheetAsObjects(ss.getSheetByName('SUBMISSIONS'));
  const items = readSheetAsObjects(ss.getSheetByName('SUBMISSION_ITEMS'));
  const assignments = readSheetAsObjects(ss.getSheetByName('ASSIGNMENTS'));
  const rekapRows = readSheetAsObjects(ss.getSheetByName('REKAP_SISWA'));

  const userMap = {};
  users.forEach((u) => {
    userMap[String(u.nis).trim()] = u;
  });

  const assignMap = {};
  assignments.forEach((a) => {
    assignMap[String(a.tugas_id).trim()] = a;
  });

  const itemsByHasil = {};
  items.forEach((it) => {
    const hId = String(it.hasil_id).trim();
    if (!itemsByHasil[hId]) itemsByHasil[hId] = [];
    itemsByHasil[hId].push({
      soal_id: String(it.soal_id || ''),
      jenis: String(it.jenis || ''),
      jawaban_siswa: String(it.jawaban_siswa || ''),
      skor_item: it.skor_item,
      diperiksa_oleh: String(it.diperiksa_oleh || '')
    });
  });

  const filteredRekap = rekapRows.filter((r) => {
    if (!kelasIdFilter || kelasIdFilter === 'ALL') return true;
    return String(r.kelas_id).trim() === String(kelasIdFilter).trim();
  });

  const filteredSubs = submissions
    .filter((s) => {
      if (!kelasIdFilter || kelasIdFilter === 'ALL') return true;
      return String(s.kelas_id).trim() === String(kelasIdFilter).trim();
    })
    .sort((a, b) => String(b.submitted_at || '').localeCompare(String(a.submitted_at || '')))
    .map((s) => {
      const u = userMap[String(s.nis).trim()] || {};
      const a = assignMap[String(s.tugas_id).trim()] || {};
      const hId = String(s.hasil_id).trim();
      return {
        hasil_id: hId,
        nis: String(s.nis || ''),
        nama_lengkap: String(u.nama_lengkap || s.nis || ''),
        nama_kelas: String(u.nama_kelas || s.kelas_id || ''),
        tugas_id: String(s.tugas_id || ''),
        judul_tugas: String(a.judul_tugas || s.tugas_id || ''),
        status_pengerjaan: String(s.status_pengerjaan || ''),
        nilai_akhir: s.nilai_akhir !== '' && s.nilai_akhir !== null && !isNaN(Number(s.nilai_akhir)) ? Number(s.nilai_akhir) : null,
        catatan_guru: String(s.catatan_guru || ''),
        items: itemsByHasil[hId] || []
      };
    });

  const totalSiswa = filteredRekap.length;
  const targetTercapai = filteredRekap.filter((r) => String(r.status_target).toUpperCase() === 'TERCAPAI').length;
  const perluPerhatian = Math.max(0, totalSiswa - targetTercapai);
  const menungguRubrik = filteredSubs.filter((s) => String(s.status_pengerjaan).toUpperCase() === 'MENUNGGU_GURU').length;

  const avgScores = filteredRekap
    .map((r) => Number(r.rata_rata_nilai))
    .filter((n) => !isNaN(n) && n > 0);
  const rataKelas =
    avgScores.length > 0 ? Math.round((avgScores.reduce((a, b) => a + b, 0) / avgScores.length) * 10) / 10 : 0;

  return {
    ok: true,
    classes: classes.map((c) => ({
      kelas_id: String(c.kelas_id),
      nama_kelas: String(c.nama_kelas || c.kelas_id)
    })),
    kpi: {
      total_siswa: totalSiswa,
      target_tercapai: targetTercapai,
      perlu_perhatian: perluPerhatian,
      menunggu_rubrik: menungguRubrik,
      rata_rata_kelas: rataKelas
    },
    students: filteredRekap,
    submissions: filteredSubs
  };
}

function handleGradeRubric(ss, body) {
  const hasilId = String(body.hasil_id || '').trim();
  const rubricScores = Array.isArray(body.rubricScores) ? body.rubricScores : [];
  const catatanGuru = String(body.catatanGuru || '').trim();

  if (!hasilId) {
    return { ok: false, error: 'hasil_id wajib dikirim.' };
  }

  const totalRubric = rubricScores.reduce((sum, item) => sum + (Number(item.skor) || 0), 0);
  const clampedScore = Math.min(100, Math.max(0, Math.round(totalRubric * 10) / 10));

  const sheet = ss.getSheetByName('SUBMISSIONS');
  const rows = sheet.getDataRange().getValues();
  const headers = rows[0].map((h) => String(h).trim());

  const idIdx = headers.indexOf('hasil_id');
  const statusIdx = headers.indexOf('status_pengerjaan');
  const autoIdx = headers.indexOf('nilai_otomatis');
  const rubricIdx = headers.indexOf('nilai_rubrik');
  const finalIdx = headers.indexOf('nilai_akhir');
  const noteIdx = headers.indexOf('catatan_guru');
  const gradedIdx = headers.indexOf('graded_at');
  const kelasIdx = headers.indexOf('kelas_id');

  for (let i = 1; i < rows.length; i++) {
    if (String(rows[i][idIdx]).trim() === hasilId) {
      const autoVal = Number(rows[i][autoIdx]);
      const finalScore = !isNaN(autoVal) && rows[i][autoIdx] !== ''
        ? Math.round(((autoVal + clampedScore) / 2) * 10) / 10
        : clampedScore;

      if (statusIdx >= 0) sheet.getRange(i + 1, statusIdx + 1).setValue('SELESAI');
      if (rubricIdx >= 0) sheet.getRange(i + 1, rubricIdx + 1).setValue(clampedScore);
      if (finalIdx >= 0) sheet.getRange(i + 1, finalIdx + 1).setValue(finalScore);
      if (noteIdx >= 0) sheet.getRange(i + 1, noteIdx + 1).setValue(catatanGuru);
      if (gradedIdx >= 0) sheet.getRange(i + 1, gradedIdx + 1).setValue(new Date().toISOString());

      const kelasId = kelasIdx >= 0 ? String(rows[i][kelasIdx]) : 'ALL';
      recalculateRekap(ss, kelasId);

      return { ok: true, nilai_akhir: finalScore, message: 'Nilai rubrik tersimpan dan rekap diperbarui.' };
    }
  }

  return { ok: false, error: 'Kiriman dengan hasil_id tersebut tidak ditemukan.' };
}

function recalculateRekap(ss, kelasIdFilter) {
  const users = readSheetAsObjects(ss.getSheetByName('USERS')).filter(
    (u) => String(u.role || 'STUDENT').toUpperCase() === 'STUDENT'
  );
  const assignments = readSheetAsObjects(ss.getSheetByName('ASSIGNMENTS')).filter(
    (a) => !['FALSE', '0', 'NO', 'TIDAK'].includes(String(a.aktif || 'TRUE').toUpperCase())
  );
  const submissions = readSheetAsObjects(ss.getSheetByName('SUBMISSIONS'));
  const rekapSheet = ss.getSheetByName('REKAP_SISWA');

  const existingRows = rekapSheet.getDataRange().getValues();
  const headers = existingRows.length > 0 && existingRows[0].length > 0
    ? existingRows[0].map((h) => String(h).trim())
    : REKAP_HEADERS;
  const keptRows = [headers];

  for (let i = 1; i < existingRows.length; i++) {
    const rowKelas = String(existingRows[i][2] || '').trim();
    if (kelasIdFilter && kelasIdFilter !== 'ALL' && rowKelas !== String(kelasIdFilter).trim()) {
      keptRows.push(existingRows[i]);
    }
  }

  const targetStudents = users.filter((u) => {
    if (!kelasIdFilter || kelasIdFilter === 'ALL') return true;
    return String(u.kelas_id).trim() === String(kelasIdFilter).trim();
  });

  const nowStr = new Date().toISOString();

  targetStudents.forEach((u) => {
    const nis = String(u.nis).trim();
    const kelasInfo = getClassInfo(ss, u.kelas_id, u.nama_kelas, u.jenjang_bank);
    const classAssigns = assignments.filter(
      (a) => !a.kelas_id || String(a.kelas_id).trim() === 'ALL' || String(a.kelas_id).trim() === kelasInfo.kelas_id
    );
    const totalActive = classAssigns.length || kelasInfo.target.minimal_tugas_wajib;

    const studentSubs = submissions.filter((s) => String(s.nis).trim() === nis);
    const latestByTugas = {};
    studentSubs.forEach((s) => {
      latestByTugas[String(s.tugas_id).trim()] = s;
    });

    const latestSubs = Object.keys(latestByTugas).map((k) => latestByTugas[k]);
    const doneSubs = latestSubs.filter(
      (s) => String(s.status_pengerjaan).toUpperCase() === 'SELESAI' && s.nilai_akhir !== '' && !isNaN(Number(s.nilai_akhir))
    );

    const tugasSelesai = doneSubs.length;
    const persenSelesai = totalActive > 0 ? Math.min(100, Math.round((tugasSelesai / totalActive) * 100)) : 0;
    const rataRata =
      tugasSelesai > 0
        ? Math.round((doneSubs.reduce((acc, s) => acc + Number(s.nilai_akhir), 0) / tugasSelesai) * 10) / 10
        : 0;
    const jumlahTerlambat = latestSubs.filter((s) => ['TRUE', '1', 'YA'].includes(String(s.terlambat || '').toUpperCase())).length;

    const targetAvg = kelasInfo.target.target_rata_rata;
    const minReq = kelasInfo.target.minimal_tugas_wajib;
    const tercapai = rataRata >= targetAvg && tugasSelesai >= minReq;
    const statusTarget = tercapai ? 'TERCAPAI' : 'PERLU_PERHATIAN';

    let pesan = 'Target portofolio tercapai.';
    if (!tercapai) {
      const reasons = [];
      if (tugasSelesai < minReq) reasons.push(`kurang ${minReq - tugasSelesai} tugas wajib`);
      if (rataRata < targetAvg) reasons.push(`rata-rata ${rataRata} < ${targetAvg}`);
      pesan = 'Perlu perhatian: ' + reasons.join(' dan ');
    }

    keptRows.push([
      nis,
      String(u.nama_lengkap || ''),
      kelasInfo.kelas_id,
      kelasInfo.nama_kelas,
      tugasSelesai,
      totalActive,
      persenSelesai,
      rataRata,
      jumlahTerlambat,
      statusTarget,
      pesan,
      nowStr
    ]);
  });

  rekapSheet.clearContents();
  rekapSheet.getRange(1, 1, keptRows.length, headers.length).setValues(keptRows);
}

/* ==================== HELPERS ==================== */

function hashPin(pin, salt) {
  return sha256Hex(String(salt) + ':' + String(pin));
}

function sha256Hex(input) {
  const bytes = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, String(input), Utilities.Charset.UTF_8);
  return bytes
    .map((b) => {
      const v = b < 0 ? b + 256 : b;
      return ('0' + v.toString(16)).slice(-2);
    })
    .join('');
}

function normalizeAnswer(val) {
  return String(val || '')
    .trim()
    .toLowerCase()
    .replace(/\s+/g, ' ');
}

function readSheetAsObjects(sheet) {
  if (!sheet || sheet.getLastRow() < 2) return [];
  const values = sheet.getDataRange().getValues();
  const headers = values[0].map((h) => String(h).trim());
  const out = [];
  for (let i = 1; i < values.length; i++) {
    const obj = {};
    let hasValue = false;
    headers.forEach((h, idx) => {
      obj[h] = values[i][idx];
      if (values[i][idx] !== '' && values[i][idx] !== null) hasValue = true;
    });
    if (hasValue) out.push(obj);
  }
  return out;
}

function jsonResponse(payload) {
  return ContentService.createTextOutput(JSON.stringify(payload)).setMimeType(ContentService.MimeType.JSON);
}
