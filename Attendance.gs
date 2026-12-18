/**
 * Modul absensi siswa.
 * Sheet ATTENDANCE dibuat otomatis saat fungsi absensi pertama kali dipanggil.
 * Tanggal disimpan sebagai teks YYYY-MM-DD agar tidak bergeser karena zona waktu.
 */
const ATTENDANCE_SHEET_NAME = 'ATTENDANCE';
const ATTENDANCE_HEADERS = [
  'attendance_id', 'tanggal', 'kelas', 'student_id', 'nis_nisn',
  'nama', 'status', 'recorded_by', 'created_at', 'updated_at'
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
    const headers = sh.getRange(1, 1, 1, ATTENDANCE_HEADERS.length).getValues()[0];
    if (headers.join('|') !== ATTENDANCE_HEADERS.join('|')) {
      throw new Error('Header sheet ATTENDANCE tidak sesuai. Jangan mengubah header secara manual.');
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
      updated_at: r[9]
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
      status: byStudent[s.student_id] ? byStudent[s.student_id].status : ''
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
          s.nama, item.status, auth.username, now, now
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
