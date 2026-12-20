/**
 * Modul absensi siswa.
 * Sheet ATTENDANCE dibuat otomatis saat fungsi absensi pertama kali dipanggil.
 * Tanggal disimpan sebagai teks YYYY-MM-DD agar tidak bergeser karena zona waktu.
 */
const ATTENDANCE_SHEET_NAME = 'ATTENDANCE';
const ATTENDANCE_HEADERS = [
  'attendance_id', 'tanggal', 'kelas', 'student_id', 'nis_nisn',
  'nama', 'status', 'recorded_by', 'created_at', 'updated_at',
  'check_in_at', 'check_out_at', 'check_in_by', 'check_out_by',
  'check_in_photo_id', 'check_out_photo_id'
];
const ATTENDANCE_CHANGE_SHEET = 'ATTENDANCE_CHANGE_LOG';
const ATTENDANCE_CHANGE_HEADERS = [
  'change_id', 'attendance_id', 'tanggal', 'kelas', 'student_id',
  'event_type', 'old_value', 'new_value', 'reason',
  'actor_username', 'actor_name', 'created_at'
];
const ATTENDANCE_STATUSES = ['HADIR', 'SAKIT', 'IZIN', 'ALPA'];

function attendanceSheet_() {
  const ss = getDb_();
  let sh = ss.getSheetByName(ATTENDANCE_SHEET_NAME);
  if (!sh) {
    sh = ss.insertSheet(ATTENDANCE_SHEET_NAME);
    sh.getRange(1, 1, 1, ATTENDANCE_HEADERS.length).setValues([ATTENDANCE_HEADERS]);
    sh.setFrozenRows(1);
  } else {
    const currentWidth = Math.max(sh.getLastColumn(), 1);
    const headers = sh.getRange(1, 1, 1, Math.min(currentWidth, 10)).getValues()[0];
    const legacyHeaders = ATTENDANCE_HEADERS.slice(0, 10);
    if (headers.join('|') !== legacyHeaders.join('|')) {
      throw new Error('10 kolom awal sheet ATTENDANCE tidak sesuai. Jangan mengubah header secara manual.');
    }
    if (currentWidth < ATTENDANCE_HEADERS.length) {
      sh.getRange(1, currentWidth + 1, 1, ATTENDANCE_HEADERS.length - currentWidth)
        .setValues([ATTENDANCE_HEADERS.slice(currentWidth)]);
    } else {
      const fullHeaders = sh.getRange(1, 1, 1, ATTENDANCE_HEADERS.length).getValues()[0];
      if (fullHeaders.join('|') !== ATTENDANCE_HEADERS.join('|')) {
        throw new Error('Kolom tambahan sheet ATTENDANCE tidak sesuai. Jangan mengubah header secara manual.');
      }
    }
  }
  return sh;
}

function attendanceChangeSheet_() {
  const ss = getDb_();
  let sh = ss.getSheetByName(ATTENDANCE_CHANGE_SHEET);
  if (!sh) {
    sh = ss.insertSheet(ATTENDANCE_CHANGE_SHEET);
    sh.getRange(1, 1, 1, ATTENDANCE_CHANGE_HEADERS.length).setValues([ATTENDANCE_CHANGE_HEADERS]);
    sh.setFrozenRows(1);
  } else {
    const headers = sh.getRange(1, 1, 1, ATTENDANCE_CHANGE_HEADERS.length).getValues()[0];
    if (headers.join('|') !== ATTENDANCE_CHANGE_HEADERS.join('|')) {
      throw new Error('Header sheet riwayat koreksi absensi tidak sesuai.');
    }
  }
  return sh;
}

function attendanceRows_() {
  const sh = attendanceSheet_();
  const values = sh.getDataRange().getValues();
  if (values.length < 2) return [];
  const timeZone = getDb_().getSpreadsheetTimeZone() || Session.getScriptTimeZone();
  return values.slice(1).map((r, i) => {
    const rawDate = r[1];
    const tanggal = rawDate instanceof Date
      ? Utilities.formatDate(rawDate, timeZone, 'yyyy-MM-dd')
      : String(rawDate || '').trim();
    return {
      row: i + 2,
      attendance_id: String(r[0] || '').trim(),
      tanggal: tanggal,
      kelas: String(r[2] || '').trim(),
      student_id: String(r[3] || '').trim(),
      nis_nisn: String(r[4] || '').trim(),
      nama: String(r[5] || '').trim(),
      status: String(r[6] || '').trim().toUpperCase(),
      recorded_by: String(r[7] || '').trim(),
      created_at: r[8],
      updated_at: r[9],
      check_in_at: r[10] || '',
      check_out_at: r[11] || '',
      check_in_by: String(r[12] || '').trim(),
      check_out_by: String(r[13] || '').trim(),
      check_in_photo_id: String(r[14] || '').trim(),
      check_out_photo_id: String(r[15] || '').trim()
    };
  }).filter(x => x.attendance_id);
}

function validateAttendanceDate_(value) {
  const date = String(value || '').trim();
  if (!/^\d{4}-\d{2}-\d{2}$/.test(date)) {
    throw new Error('Tanggal harus diisi dengan format YYYY-MM-DD.');
  }
  const parts = date.split('-').map(Number);
  const check = new Date(Date.UTC(parts[0], parts[1] - 1, parts[2]));
  if (check.getUTCFullYear() !== parts[0] ||
      check.getUTCMonth() !== parts[1] - 1 ||
      check.getUTCDate() !== parts[2]) {
    throw new Error('Tanggal tidak valid.');
  }
  return date;
}

function assertAttendanceClassAccess_(authUser, kelas) {
  const allowed = teacherAllowedClasses_(authUser);
  if (allowed && !allowed.includes(kelas)) {
    throw new Error('Anda tidak memiliki akses untuk mengabsen kelas ' + kelas + '.');
  }
}

function getAttendanceData(token, dateValue, classValue) {
  const auth = requireRole_(token, ['ADMIN', 'GURU']);
  const tanggal = validateAttendanceDate_(dateValue);
  const kelas = String(classValue || '').trim();
  if (!kelas) throw new Error('Silakan pilih kelas.');
  assertAttendanceClassAccess_(auth, kelas);

  const students = studentRows_()
    .filter(s => s.status === 'AKTIF' && s.kelas === kelas)
    .sort((a, b) => a.nama.localeCompare(b.nama, 'id'));

  const existing = attendanceRows_().filter(a => a.tanggal === tanggal && a.kelas === kelas);
  const byStudent = {};
  existing.forEach(a => { byStudent[a.student_id] = a; });

  return {
    ok: true,
    tanggal: tanggal,
    kelas: kelas,
    students: students.map(s => ({
      student_id: s.student_id,
      nis_nisn: s.nis_nisn,
      nama: s.nama,
      status: byStudent[s.student_id] ? byStudent[s.student_id].status : '',
      attendance_id: byStudent[s.student_id] ? byStudent[s.student_id].attendance_id : '',
      check_in_at: byStudent[s.student_id] ? getAttendanceTimeText_(byStudent[s.student_id].check_in_at) : '',
      check_out_at: byStudent[s.student_id] ? getAttendanceTimeText_(byStudent[s.student_id].check_out_at) : '',
      has_check_in_photo: !!(byStudent[s.student_id] && byStudent[s.student_id].check_in_photo_id),
      has_check_out_photo: !!(byStudent[s.student_id] && byStudent[s.student_id].check_out_photo_id)
    })),
    savedCount: existing.length
  };
}

function saveAttendance(token, dateValue, classValue, records) {
  const auth = requireRole_(token, ['ADMIN', 'GURU']);
  const tanggal = validateAttendanceDate_(dateValue);
  const kelas = String(classValue || '').trim();
  if (!kelas) throw new Error('Silakan pilih kelas.');
  assertAttendanceClassAccess_(auth, kelas);
  if (!Array.isArray(records) || records.length === 0) {
    throw new Error('Tidak ada data absensi untuk disimpan.');
  }

  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const activeStudents = studentRows_().filter(s => s.status === 'AKTIF' && s.kelas === kelas);
    const studentMap = {};
    activeStudents.forEach(s => { studentMap[s.student_id] = s; });

    const seen = {};
    const normalized = records.map(r => {
      const id = String((r && r.student_id) || '').trim();
      const status = String((r && r.status) || '').trim().toUpperCase();
      if (!studentMap[id]) throw new Error('Ditemukan siswa yang tidak terdaftar aktif di kelas ' + kelas + '. Muat ulang daftar siswa.');
      if (!ATTENDANCE_STATUSES.includes(status)) throw new Error('Status absensi tidak valid untuk salah satu siswa.');
      if (seen[id]) throw new Error('Data siswa ganda ditemukan dalam pengiriman absensi.');
      seen[id] = true;
      return { student: studentMap[id], status: status };
    });

    if (normalized.length !== activeStudents.length) {
      throw new Error('Jumlah data absensi belum lengkap. Pastikan semua siswa di kelas sudah diberi status.');
    }

    const sh = attendanceSheet_();
    const existingRows = attendanceRows_();
    const index = {};
    existingRows.forEach(a => {
      if (a.tanggal === tanggal && a.kelas === kelas) index[a.student_id] = a;
    });

    const now = new Date();
    const newRows = [];
    normalized.forEach(item => {
      const s = item.student;
      const old = index[s.student_id];
      if (old) {
        sh.getRange(old.row, 5, 1, 6).setValues([[
          s.nis_nisn, s.nama, item.status, auth.username, old.created_at || now, now
        ]]);
      } else {
        newRows.push([
          Utilities.getUuid(), tanggal, kelas, s.student_id, s.nis_nisn,
          s.nama, item.status, auth.username, now, now,
          '', '', '', '', '', ''
        ]);
      }
    });
    if (newRows.length) {
      sh.getRange(sh.getLastRow() + 1, 1, newRows.length, ATTENDANCE_HEADERS.length).setValues(newRows);
    }

    return {
      ok: true,
      message: 'Absensi kelas ' + kelas + ' tanggal ' + tanggal + ' berhasil disimpan.',
      saved: normalized.length
    };
  } finally {
    lock.releaseLock();
  }
}


/**
 * Mencatat absen masuk atau keluar. Waktu selalu berasal dari server.
 * Satu kali untuk setiap jenis per siswa per tanggal; pengulangan ditolak.
 */
function recordAttendanceEvent(token, dateValue, classValue, studentId, eventType) {
  requireRole_(token, ['ADMIN', 'GURU']);
  throw new Error('Foto wajib diambil terlebih dahulu. Gunakan tombol Absen Masuk atau Absen Keluar pada aplikasi agar foto dan waktu tercatat bersamaan.');
}
function recordAttendanceEventWithPhoto(token, dateValue, classValue, studentId, eventType, dataUrl) {
  const auth = requireRole_(token, ['ADMIN', 'GURU']);
  const tanggal = validateAttendanceDate_(dateValue);
  const kelas = String(classValue || '').trim();
  const id = String(studentId || '').trim();
  const type = String(eventType || '').trim().toUpperCase();
  if (!kelas || !id) throw new Error('Kelas atau identitas siswa tidak valid.');
  if (!['IN', 'OUT'].includes(type)) throw new Error('Jenis absensi harus IN atau OUT.');
  assertAttendanceClassAccess_(auth, kelas);

  const match = String(dataUrl || '').match(/^data:(image\/(?:jpeg|png|webp));base64,([A-Za-z0-9+/=]+)$/);
  if (!match) throw new Error('Foto wajib diambil sebelum absensi dapat dicatat.');
  const mimeType = match[1];
  const encoded = match[2];
  if (encoded.length > 7 * 1024 * 1024) throw new Error('Ukuran foto terlalu besar. Ambil foto dengan resolusi lebih rendah.');

  const tz = getDb_().getSpreadsheetTimeZone() || Session.getScriptTimeZone();
  const now = new Date();
  const serverDate = Utilities.formatDate(now, tz, 'yyyy-MM-dd');
  if (tanggal !== serverDate) throw new Error('Absen masuk/keluar hanya dapat digunakan untuk tanggal hari ini menurut waktu server.');

  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  let createdFile = null;
  try {
    const student = studentRows_().find(s => s.student_id === id && s.status === 'AKTIF' && s.kelas === kelas);
    if (!student) throw new Error('Siswa aktif tidak ditemukan pada kelas tersebut.');

    const sh = attendanceSheet_();
    let row = attendanceRows_().find(a => a.tanggal === tanggal && a.student_id === id);
    if (row && row.kelas !== kelas) throw new Error('Data kelas siswa tidak sesuai dengan catatan absensi.');
    if (row && row.status && row.status !== 'HADIR') {
      throw new Error('Siswa tercatat berstatus ' + row.status + '. Ubah status menjadi HADIR terlebih dahulu.');
    }
    if (type === 'IN' && row && row.check_in_at) throw new Error('Absen masuk siswa ini sudah tercatat hari ini.');
    if (type === 'OUT' && (!row || !row.check_in_at)) throw new Error('Absen keluar belum dapat dicatat sebelum absen masuk.');
    if (type === 'OUT' && row.check_out_at) throw new Error('Absen keluar siswa ini sudah tercatat hari ini.');
    const photoColumn = type === 'IN' ? 15 : 16;
    if (row && (type === 'IN' ? row.check_in_photo_id : row.check_out_photo_id)) {
      throw new Error('Foto untuk peristiwa ini sudah tersimpan.');
    }

    const bytes = Utilities.base64Decode(encoded);
    const blob = Utilities.newBlob(bytes, mimeType,
      'Bukti_' + tanggal + '_' + kelas + '_' + student.student_id + '_' + type + '.jpg');
    createdFile = attendancePhotoFolder_().createFile(blob);
    createdFile.setSharing(DriveApp.Access.PRIVATE, DriveApp.Permission.NONE);

    if (!row) {
      const newRow = [
        Utilities.getUuid(), tanggal, kelas, student.student_id, student.nis_nisn,
        student.nama, 'HADIR', auth.username, now, now,
        type === 'IN' ? now : '', type === 'OUT' ? now : '',
        type === 'IN' ? auth.username : '', type === 'OUT' ? auth.username : '',
        type === 'IN' ? createdFile.getId() : '', type === 'OUT' ? createdFile.getId() : ''
      ];
      sh.appendRow(newRow);
    } else {
      const values = [
        type === 'IN' ? now : row.check_in_at,
        type === 'OUT' ? now : row.check_out_at,
        type === 'IN' ? auth.username : row.check_in_by,
        type === 'OUT' ? auth.username : row.check_out_by,
        type === 'IN' ? createdFile.getId() : row.check_in_photo_id,
        type === 'OUT' ? createdFile.getId() : row.check_out_photo_id
      ];
      sh.getRange(row.row, 11, 1, 6).setValues([values]);
      sh.getRange(row.row, 7).setValue('HADIR');
      sh.getRange(row.row, 8).setValue(auth.username);
      sh.getRange(row.row, 10).setValue(now);
    }

    return {
      ok: true,
      eventType: type,
      timestamp: now.toISOString(),
      message: type === 'IN'
        ? 'Foto tersimpan dan absen masuk berhasil dicatat.'
        : 'Foto tersimpan dan absen keluar berhasil dicatat.'
    };
  } catch (err) {
    if (createdFile) {
      try { createdFile.setTrashed(true); } catch (cleanupError) {}
    }
    throw err;
  } finally {
    lock.releaseLock();
  }
}

/**
 * Koreksi waktu masuk/keluar dengan alasan wajib.
 * Catatan sebelumnya disalin ke ATTENDANCE_CHANGE_LOG dan tidak ditimpa jejaknya.
 */
function correctAttendanceTime(token, attendanceId, eventType, newTime, reason) {
  const auth = requireRole_(token, ['ADMIN', 'GURU']);
  const id = String(attendanceId || '').trim();
  const type = String(eventType || '').trim().toUpperCase();
  const timeText = String(newTime || '').trim();
  const note = String(reason || '').trim();
  if (!id) throw new Error('Identitas catatan absensi tidak valid.');
  if (!['IN', 'OUT'].includes(type)) throw new Error('Jenis waktu tidak valid.');
  if (!/^([01]\d|2[0-3]):[0-5]\d$/.test(timeText)) throw new Error('Waktu harus menggunakan format HH:MM.');
  if (note.length < 5 || note.length > 500) throw new Error('Alasan koreksi wajib diisi (5-500 karakter).');

  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const sh = attendanceSheet_();
    const row = attendanceRows_().find(a => a.attendance_id === id);
    if (!row) throw new Error('Catatan absensi tidak ditemukan.');
    assertAttendanceClassAccess_(auth, row.kelas);
    const col = type === 'IN' ? 11 : 12;
    if (type === 'OUT' && !row.check_in_at) throw new Error('Absen keluar tidak dapat dikoreksi sebelum absen masuk.');
    const oldValue = row[type === 'IN' ? 'check_in_at' : 'check_out_at'];
    if (!oldValue) throw new Error('Waktu absensi belum tercatat sehingga tidak dapat dikoreksi.');
    const tz = getDb_().getSpreadsheetTimeZone() || Session.getScriptTimeZone();
    const corrected = Utilities.parseDate(row.tanggal + ' ' + timeText, tz, 'yyyy-MM-dd HH:mm');
    if (!(corrected instanceof Date) || isNaN(corrected.getTime())) throw new Error('Waktu koreksi tidak valid.');
    const otherValue = type === 'IN' ? row.check_out_at : row.check_in_at;
    if (otherValue) {
      const otherDate = otherValue instanceof Date ? otherValue : new Date(otherValue);
      if (type === 'IN' && corrected.getTime() >= otherDate.getTime()) {
        throw new Error('Waktu masuk harus lebih awal daripada waktu keluar.');
      }
      if (type === 'OUT' && corrected.getTime() <= otherDate.getTime()) {
        throw new Error('Waktu keluar harus lebih akhir daripada waktu masuk.');
      }
    }

    const log = attendanceChangeSheet_();
    const oldIso = oldValue instanceof Date ? oldValue.toISOString() : String(oldValue);
    log.appendRow([
      Utilities.getUuid(), row.attendance_id, row.tanggal, row.kelas, row.student_id,
      type === 'IN' ? 'CORRECT_IN' : 'CORRECT_OUT', oldIso, corrected.toISOString(),
      note, auth.username, auth.name, new Date()
    ]);
    sh.getRange(row.row, col).setValue(corrected);
    sh.getRange(row.row, 10).setValue(new Date());
    return {ok:true, message:'Waktu absensi berhasil dikoreksi dan riwayat perubahan tersimpan.'};
  } finally {
    lock.releaseLock();
  }
}

function getAttendanceTimeText_(value) {
  if (!value) return '';
  const date = value instanceof Date ? value : new Date(value);
  if (isNaN(date.getTime())) return '';
  const tz = getDb_().getSpreadsheetTimeZone() || Session.getScriptTimeZone();
  return Utilities.formatDate(date, tz, 'HH:mm:ss');
}

/**
 * Menghapus catatan absensi untuk satu tanggal dan satu kelas.
 * Hanya ADMIN yang boleh menjalankan operasi ini.
 */
function resetAttendance(token, dateValue, classValue) {
  const auth = requireRole_(token, ['ADMIN']);
  const tanggal = validateAttendanceDate_(dateValue);
  const kelas = String(classValue || '').trim();
  if (!kelas) throw new Error('Silakan pilih kelas yang akan direset.');

  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const sh = attendanceSheet_();
    const matches = attendanceRows_()
      .filter(a => a.tanggal === tanggal && a.kelas === kelas)
      .map(a => a.row)
      .sort((a, b) => b - a);

    matches.forEach(rowNumber => sh.deleteRow(rowNumber));

    return {
      ok: true,
      deleted: matches.length,
      tanggal: tanggal,
      kelas: kelas,
      message: matches.length
        ? matches.length + ' catatan absensi kelas ' + kelas + ' tanggal ' + tanggal + ' berhasil dihapus.'
        : 'Tidak ditemukan catatan absensi untuk kelas ' + kelas + ' tanggal ' + tanggal + '.'
    };
  } finally {
    lock.releaseLock();
  }
}

function getAttendanceSummary(token, dateValue) {
  const auth = requireRole_(token, ['ADMIN', 'GURU']);
  const tanggal = validateAttendanceDate_(dateValue);
  const allowed = teacherAllowedClasses_(auth);
  let rows = attendanceRows_().filter(a => a.tanggal === tanggal);
  if (allowed) rows = rows.filter(a => allowed.includes(a.kelas));
  const summary = { HADIR: 0, SAKIT: 0, IZIN: 0, ALPA: 0, total: rows.length };
  rows.forEach(a => {
    if (Object.prototype.hasOwnProperty.call(summary, a.status) && a.status !== 'total') {
      summary[a.status]++;
    }
  });
  return { ok: true, tanggal: tanggal, summary: summary };
}

/**
 * Menampilkan riwayat koreksi waktu absensi.
 * Hanya ADMIN yang dapat melihat seluruh riwayat.
 */
function listAttendanceCorrections(token) {
  requireRole_(token, ['ADMIN']);
  const sh = attendanceChangeSheet_();
  const values = sh.getDataRange().getValues();
  if (values.length < 2) return {ok:true, corrections:[]};

  const tz = getDb_().getSpreadsheetTimeZone() || Session.getScriptTimeZone();
  const attendanceById = {};
  attendanceRows_().forEach(a => { attendanceById[a.attendance_id] = a; });

  const corrections = values.slice(1).map(r => {
    const oldDate = r[6] instanceof Date ? r[6] : new Date(r[6]);
    const newDate = r[7] instanceof Date ? r[7] : new Date(r[7]);
    const createdDate = r[11] instanceof Date ? r[11] : new Date(r[11]);
    const attendance = attendanceById[String(r[1] || '').trim()];
    return {
      change_id: String(r[0] || ''),
      tanggal: String(r[2] || ''),
      kelas: String(r[3] || ''),
      student_id: String(r[4] || ''),
      nama: attendance ? attendance.nama : '(data siswa tidak tersedia)',
      event_type: String(r[5] || ''),
      old_time: isNaN(oldDate.getTime()) ? String(r[6] || '') : Utilities.formatDate(oldDate, tz, 'HH:mm:ss'),
      new_time: isNaN(newDate.getTime()) ? String(r[7] || '') : Utilities.formatDate(newDate, tz, 'HH:mm:ss'),
      reason: String(r[8] || ''),
      actor_username: String(r[9] || ''),
      actor_name: String(r[10] || ''),
      corrected_at: isNaN(createdDate.getTime()) ? '' : Utilities.formatDate(createdDate, tz, 'dd-MM-yyyy HH:mm:ss')
    };
  }).reverse().slice(0, 500);

  return {ok:true, corrections:corrections};
}



/**
 * Menyimpan foto bukti untuk peristiwa masuk/keluar yang sudah tercatat.
 * File tetap privat di folder Drive yang ditentukan melalui Script Properties.
 */
function attendancePhotoFolder_() {
  const folderId = PropertiesService.getScriptProperties().getProperty('ATTENDANCE_PHOTO_FOLDER_ID');
  if (!folderId) throw new Error('Folder foto belum dikonfigurasi. Atur properti skrip ATTENDANCE_PHOTO_FOLDER_ID.');
  try {
    return DriveApp.getFolderById(folderId);
  } catch (err) {
    const detail = err && err.message ? err.message : String(err);
    throw new Error('Gagal membuka folder foto. Detail Google Drive: ' + detail);
  }
}

function saveAttendanceEventPhoto(token, attendanceId, eventType, dataUrl) {
  const auth = requireRole_(token, ['ADMIN', 'GURU']);
  const id = String(attendanceId || '').trim();
  const type = String(eventType || '').trim().toUpperCase();
  if (!id || !['IN', 'OUT'].includes(type)) throw new Error('Identitas absensi atau jenis foto tidak valid.');
  const match = String(dataUrl || '').match(/^data:(image\/(?:jpeg|png|webp));base64,([A-Za-z0-9+/=]+)$/);
  if (!match) throw new Error('Foto harus berformat JPG, PNG, atau WebP.');
  const mimeType = match[1];
  const encoded = match[2];
  if (encoded.length > 7 * 1024 * 1024) throw new Error('Ukuran foto terlalu besar. Gunakan foto maksimal sekitar 5 MB.');

  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  let createdFile = null;
  try {
    const sh = attendanceSheet_();
    const row = attendanceRows_().find(a => a.attendance_id === id);
    if (!row) throw new Error('Catatan absensi tidak ditemukan.');
    assertAttendanceClassAccess_(auth, row.kelas);
    const timeValue = type === 'IN' ? row.check_in_at : row.check_out_at;
    if (!timeValue) throw new Error('Catat waktu absen ' + (type === 'IN' ? 'masuk' : 'keluar') + ' terlebih dahulu.');
    const photoColumn = type === 'IN' ? 15 : 16;
    if (sh.getRange(row.row, photoColumn).getValue()) {
      throw new Error('Foto untuk peristiwa ini sudah tersimpan. Hubungi ADMIN jika perlu menggantinya.');
    }

    const bytes = Utilities.base64Decode(encoded);
    const blob = Utilities.newBlob(bytes, mimeType,
      'Bukti_' + row.tanggal + '_' + row.kelas + '_' + row.student_id + '_' + type + '.jpg');
    const folder = attendancePhotoFolder_();
    createdFile = folder.createFile(blob);
    createdFile.setSharing(DriveApp.Access.PRIVATE, DriveApp.Permission.NONE);
    sh.getRange(row.row, photoColumn).setValue(createdFile.getId());
    sh.getRange(row.row, 10).setValue(new Date());
    return {ok:true, message:'Foto bukti berhasil disimpan di folder Drive terbatas.'};
  } catch (err) {
    if (createdFile) {
      try { createdFile.setTrashed(true); } catch (cleanupError) {}
    }
    throw err;
  } finally {
    lock.releaseLock();
  }
}

/**
 * Daftar foto bukti untuk panel Folder Foto Absensi.
 * GURU hanya menerima foto dari kelas yang ditugaskan; ADMIN dapat melihat semua.
 * Filter opsional: year, month, date, className, student.
 */
function listAttendancePhotos(token, filters) {
  const auth = requireRole_(token, ['ADMIN', 'GURU']);
  const f = filters && typeof filters === 'object' ? filters : {};
  const year = String(f.year || '').trim();
  const month = String(f.month || '').trim();
  const date = String(f.date || '').trim();
  const className = String(f.className || '').trim();
  const studentQuery = String(f.student || '').trim().toLocaleLowerCase('id');
  if (year && !/^\\d{4}$/.test(year)) throw new Error('Filter tahun tidak valid.');
  if (month && !/^(0[1-9]|1[0-2])$/.test(month)) throw new Error('Filter bulan tidak valid.');
  if (date) validateAttendanceDate_(date);

  const allowed = teacherAllowedClasses_(auth);
  if (allowed && className && !allowed.includes(className)) {
    throw new Error('Anda tidak memiliki akses ke folder foto kelas ' + className + '.');
  }

  const results = [];
  attendanceRows_().forEach(row => {
    if (allowed && !allowed.includes(row.kelas)) return;
    if (className && row.kelas !== className) return;
    if (date && row.tanggal !== date) return;
    if (year && row.tanggal.slice(0, 4) !== year) return;
    if (month && row.tanggal.slice(5, 7) !== month) return;
    if (studentQuery) {
      const haystack = (row.nama + ' ' + row.nis_nisn).toLocaleLowerCase('id');
      if (!haystack.includes(studentQuery)) return;
    }
    if (row.check_in_photo_id) {
      results.push({
        attendance_id: row.attendance_id, tanggal: row.tanggal, kelas: row.kelas,
        student_id: row.student_id, nama: row.nama, nis_nisn: row.nis_nisn,
        event_type: 'IN', waktu: getAttendanceTimeText_(row.check_in_at)
      });
    }
    if (row.check_out_photo_id) {
      results.push({
        attendance_id: row.attendance_id, tanggal: row.tanggal, kelas: row.kelas,
        student_id: row.student_id, nama: row.nama, nis_nisn: row.nis_nisn,
        event_type: 'OUT', waktu: getAttendanceTimeText_(row.check_out_at)
      });
    }
  });

  results.sort((a, b) => (b.tanggal + ' ' + b.waktu).localeCompare(a.tanggal + ' ' + a.waktu));
  return {ok:true, photos:results.slice(0, 500), total:results.length};
}


/** Memuat thumbnail galeri secara terbatas dan tetap memeriksa hak akses kelas di server. */
function getAttendancePhotoThumbnails(token, requests) {
  const auth = requireRole_(token, ['ADMIN', 'GURU']);
  if (!Array.isArray(requests)) throw new Error('Permintaan thumbnail tidak valid.');
  if (requests.length > 24) throw new Error('Maksimal 24 thumbnail dapat dimuat sekaligus.');

  const rowsById = {};
  attendanceRows_().forEach(row => { rowsById[row.attendance_id] = row; });
  const output = [];

  requests.forEach(item => {
    const id = String(item && item.attendance_id || '').trim();
    const type = String(item && item.event_type || '').trim().toUpperCase();
    if (!id || !['IN', 'OUT'].includes(type)) return;
    const row = rowsById[id];
    if (!row) return;
    assertAttendanceClassAccess_(auth, row.kelas);

    const fileId = type === 'IN' ? row.check_in_photo_id : row.check_out_photo_id;
    if (!fileId) return;
    try {
      const blob = DriveApp.getFileById(fileId).getBlob();
      const mimeType = blob.getContentType();
      if (!['image/jpeg', 'image/png', 'image/webp'].includes(mimeType)) return;
      const bytes = blob.getBytes();
      if (bytes.length > 5 * 1024 * 1024) return;
      output.push({
        attendance_id: id,
        event_type: type,
        dataUrl: 'data:' + mimeType + ';base64,' + Utilities.base64Encode(bytes)
      });
    } catch (err) {
      // Foto yang sudah dihapus atau tidak dapat diakses dilewati.
    }
  });
  return {ok:true, thumbnails:output};
}

function getAttendanceEventPhoto(token, attendanceId, eventType) {
  const auth = requireRole_(token, ['ADMIN', 'GURU']);
  const id = String(attendanceId || '').trim();
  const type = String(eventType || '').trim().toUpperCase();
  if (!id || !['IN', 'OUT'].includes(type)) throw new Error('Identitas absensi atau jenis foto tidak valid.');
  const row = attendanceRows_().find(a => a.attendance_id === id);
  if (!row) throw new Error('Catatan absensi tidak ditemukan.');
  assertAttendanceClassAccess_(auth, row.kelas);
  const fileId = type === 'IN' ? row.check_in_photo_id : row.check_out_photo_id;
  if (!fileId) throw new Error('Foto bukti belum tersedia.');
  const file = DriveApp.getFileById(fileId);
  const blob = file.getBlob();
  const mimeType = blob.getContentType();
  if (!['image/jpeg', 'image/png', 'image/webp'].includes(mimeType)) {
    throw new Error('Jenis berkas foto tidak didukung.');
  }
  const bytes = blob.getBytes();
  if (bytes.length > 5 * 1024 * 1024) throw new Error('Foto terlalu besar untuk ditampilkan. Hubungi ADMIN.');
  return {ok:true, dataUrl:'data:' + mimeType + ';base64,' + Utilities.base64Encode(bytes)};
}

/** Penghapusan foto bukti dibatasi untuk ADMIN; catatan dan waktu absensi tetap utuh. */
function deleteAttendanceEventPhoto(token, attendanceId, eventType) {
  requireRole_(token, ['ADMIN']);
  const id = String(attendanceId || '').trim();
  const type = String(eventType || '').trim().toUpperCase();
  if (!id || !['IN', 'OUT'].includes(type)) throw new Error('Identitas absensi atau jenis foto tidak valid.');
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const sh = attendanceSheet_();
    const row = attendanceRows_().find(a => a.attendance_id === id);
    if (!row) throw new Error('Catatan absensi tidak ditemukan.');
    const photoColumn = type === 'IN' ? 15 : 16;
    const fileId = type === 'IN' ? row.check_in_photo_id : row.check_out_photo_id;
    if (!fileId) throw new Error('Foto bukti tidak ditemukan atau sudah dihapus.');
    DriveApp.getFileById(fileId).setTrashed(true);
    sh.getRange(row.row, photoColumn).clearContent();
    sh.getRange(row.row, 10).setValue(new Date());
    return {ok:true, message:'Foto bukti dihapus. Catatan dan waktu absensi tetap tersimpan.'};
  } finally {
    lock.releaseLock();
  }
}
