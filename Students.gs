/**
 * Modul data siswa.
 * Sheet dibuat otomatis tanpa mengubah sheet autentikasi yang sudah ada.
 */
const STUDENT_SHEET_NAME = 'STUDENTS';
const STUDENT_HEADERS = [
  'student_id', 'nis_nisn', 'nama', 'kelas',
  'jenis_kelamin', 'status', 'created_at', 'updated_at'
];
const STUDENT_TRASH_SHEET = 'STUDENT_TRASH';
const STUDENT_TRASH_HEADERS = ['student_id','deleted_at','previous_status','deleted_by','deleted_by_name'];

function studentSheet_() {
  const ss = getDb_();
  let sh = ss.getSheetByName(STUDENT_SHEET_NAME);
  if (!sh) {
    sh = ss.insertSheet(STUDENT_SHEET_NAME);
    sh.getRange(1, 1, 1, STUDENT_HEADERS.length).setValues([STUDENT_HEADERS]);
    sh.setFrozenRows(1);
  } else {
    const headers = sh.getRange(1, 1, 1, STUDENT_HEADERS.length).getValues()[0];
    if (headers.join('|') !== STUDENT_HEADERS.join('|')) {
      throw new Error('Header sheet STUDENTS tidak sesuai. Jangan mengubah header secara manual.');
    }
  }
  return sh;
}

// Kunci pembanding NIS/NISN: angka dibandingkan tanpa nol di depan
// agar data lama seperti "101" cocok dengan Excel "00101".
function canonicalNisKey_(value) {
  const s = String(value == null ? '' : value).trim().toLowerCase();
  if (/^\d+$/.test(s)) return s.replace(/^0+(?=\d)/, '');
  return s;
}

function studentTrashSheet_() {
  const ss = getDb_();
  let sh = ss.getSheetByName(STUDENT_TRASH_SHEET);
  if (!sh) {
    sh = ss.insertSheet(STUDENT_TRASH_SHEET);
    sh.getRange(1, 1, 1, STUDENT_TRASH_HEADERS.length).setValues([STUDENT_TRASH_HEADERS]);
    sh.setFrozenRows(1);
  } else {
    const headers = sh.getRange(1, 1, 1, STUDENT_TRASH_HEADERS.length).getValues()[0];
    if (headers.join('|') !== STUDENT_TRASH_HEADERS.join('|')) {
      throw new Error('Header sheet STUDENT_TRASH tidak sesuai. Jangan mengubah header secara manual.');
    }
  }
  return sh;
}

function studentTrashRows_() {
  const sh = studentTrashSheet_();
  const values = sh.getDataRange().getValues();
  if (values.length < 2) return [];
  return values.slice(1).map((r,i) => ({
    row:i+2, student_id:String(r[0] || ''), deleted_at:r[1],
    previous_status:String(r[2] || 'AKTIF'),
    deleted_by:String(r[3] || ''), deleted_by_name:String(r[4] || '')
  })).filter(x => x.student_id);
}

function studentRows_() {
  const sh = studentSheet_();
  const values = sh.getDataRange().getValues();
  if (values.length < 2) return [];
  return values.slice(1).map((r, i) => ({
    row: i + 2,
    student_id: String(r[0] || ''),
    nis_nisn: String(r[1] || ''),
    nama: String(r[2] || ''),
    kelas: String(r[3] || ''),
    jenis_kelamin: String(r[4] || ''),
    status: String(r[5] || ''),
    created_at: r[6],
    updated_at: r[7]
  })).filter(s => s.student_id);
}

function teacherAllowedClasses_(authUser) {
  if (authUser.role === 'ADMIN' || authUser.classes === '*') return null;
  return String(authUser.classes || '')
    .split(/[,;\n]/).map(x => x.trim()).filter(Boolean);
}

function listStudents(token, filters) {
  const auth = requireRole_(token, ['ADMIN', 'GURU']);
  const allowed = teacherAllowedClasses_(auth);
  const f = filters || {};
  const kelas = String(f.kelas || '').trim();
  const q = String(f.q || '').trim().toLowerCase();
  let rows = studentRows_().filter(s => s.status !== 'DIHAPUS');
  // Admin dapat melihat siswa aktif dan nonaktif; guru hanya melihat siswa aktif.
  if (auth.role !== 'ADMIN') rows = rows.filter(s => s.status === 'AKTIF');
  if (allowed && allowed.length) rows = rows.filter(s => allowed.includes(s.kelas));
  if (allowed && !allowed.length) rows = [];
  if (kelas) rows = rows.filter(s => s.kelas === kelas);
  if (q) rows = rows.filter(s =>
    s.nama.toLowerCase().includes(q) || s.nis_nisn.toLowerCase().includes(q)
  );
  return { ok: true, students: rows.map(s => ({
    student_id: s.student_id,
    nis_nisn: s.nis_nisn,
    nama: s.nama,
    kelas: s.kelas,
    jenis_kelamin: s.jenis_kelamin,
    status: s.status
  })) };
}

function saveStudent(token, input) {
  const actor = requireRole_(token, ['ADMIN']);
  const d = input || {};
  const id = String(d.student_id || '').trim();
  const nis = String(d.nis_nisn || '').trim();
  const nama = String(d.nama || '').trim();
  const kelas = String(d.kelas || '').trim();
  const gender = String(d.jenis_kelamin || '').trim().toUpperCase();

  if (!nis || nis.length > 30) throw new Error('NIS/NISN wajib diisi (maksimal 30 karakter).');
  if (!nama || nama.length > 100) throw new Error('Nama siswa wajib diisi (maksimal 100 karakter).');
  if (!kelas || kelas.length > 30) throw new Error('Kelas wajib diisi (maksimal 30 karakter).');
  if (!['L', 'P'].includes(gender)) throw new Error('Jenis kelamin harus L atau P.');

  const sh = studentSheet_();
  const rows = studentRows_();
  const duplicate = rows.find(s => canonicalNisKey_(s.nis_nisn) === canonicalNisKey_(nis) && s.student_id !== id);
  if (duplicate) throw new Error('NIS/NISN sudah digunakan oleh siswa lain.');

  const now = new Date();
  if (id) {
    const existing = rows.find(s => s.student_id === id);
    if (!existing) throw new Error('Data siswa tidak ditemukan.');
    sh.getRange(existing.row, 2, 1, 7).setValues([[
      nis, nama, kelas, gender, existing.status || 'AKTIF', existing.created_at || now, now
    ]]);
    logAudit_(actor, 'UPDATE_STUDENT', 'SISWA', id, nis, 'Memperbarui data siswa: ' + nama + ' (' + kelas + ').');
    return { ok: true, message: 'Data siswa berhasil diperbarui.' };
  }

  const newStudentId = Utilities.getUuid();
  sh.appendRow([newStudentId, nis, nama, kelas, gender, 'AKTIF', now, now]);
  logAudit_(actor, 'CREATE_STUDENT', 'SISWA', newStudentId, nis, 'Menambahkan siswa: ' + nama + ' (' + kelas + ').');
  return { ok: true, message: 'Siswa berhasil ditambahkan.' };
}

function setStudentStatus(token, studentId, status) {
  const actor = requireRole_(token, ['ADMIN']);
  const next = String(status || '').toUpperCase();
  if (!['AKTIF', 'NONAKTIF'].includes(next)) throw new Error('Status siswa tidak valid.');
  const rows = studentRows_();
  const s = rows.find(x => x.student_id === String(studentId));
  if (!s || s.status === 'DIHAPUS') throw new Error('Data siswa tidak ditemukan atau berada di Sampah Siswa.');
  const sh = studentSheet_();
  sh.getRange(s.row, 6).setValue(next);
  sh.getRange(s.row, 8).setValue(new Date());
  logAudit_(actor, next === 'AKTIF' ? 'ACTIVATE_STUDENT' : 'DEACTIVATE_STUDENT', 'SISWA', s.student_id, s.nis_nisn, 'Mengubah status siswa ' + s.nama + ' (' + s.kelas + ') menjadi ' + next + '.');
  return { ok: true, message: 'Status siswa berhasil diperbarui.' };
}


/**
 * Memindahkan siswa ke Sampah Siswa tanpa menghapus data maupun riwayat absensi.
 * Hanya ADMIN yang dapat menjalankan operasi ini.
 */
function deleteStudent(token, studentId) {
  const actor = requireRole_(token, ['ADMIN']);
  const id = String(studentId || '').trim();
  if (!id) throw new Error('Identitas siswa tidak valid.');
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const student = studentRows_().find(x => x.student_id === id);
    if (!student || student.status === 'DIHAPUS') throw new Error('Data siswa tidak ditemukan atau sudah berada di Sampah Siswa.');
    const trash = studentTrashRows_();
    if (trash.some(x => x.student_id === id)) throw new Error('Data siswa sudah tercatat di Sampah Siswa.');
    studentTrashSheet_().appendRow([id, new Date(), student.status || 'AKTIF', actor.user_id || '', actor.name || actor.username || '']);
    studentSheet_().getRange(student.row, 6).setValue('DIHAPUS');
    studentSheet_().getRange(student.row, 8).setValue(new Date());
    logAudit_(actor, 'MOVE_STUDENT_TO_TRASH', 'SISWA', id, student.nis_nisn, 'Memindahkan siswa ' + student.nama + ' (' + student.kelas + ') ke Sampah Siswa. Riwayat absensi dipertahankan.');
    return {ok:true, message:'Siswa ' + student.nama + ' dipindahkan ke Sampah Siswa. Riwayat absensinya tetap tersimpan.'};
  } finally {
    lock.releaseLock();
  }
}

function listDeletedStudents(token) {
  requireRole_(token, ['ADMIN']);
  const trash = studentTrashRows_();
  const byId = new Map(trash.map(x => [x.student_id,x]));
  const rows = studentRows_().filter(x => x.status === 'DIHAPUS' && byId.has(x.student_id));
  return {ok:true, students:rows.map(s => {
    const t = byId.get(s.student_id);
    const deletedAt = t.deleted_at instanceof Date
      ? t.deleted_at.toISOString()
      : String(t.deleted_at || '');
    return {student_id:s.student_id,nis_nisn:s.nis_nisn,nama:s.nama,kelas:s.kelas,
      jenis_kelamin:s.jenis_kelamin,deleted_at:deletedAt,previous_status:t.previous_status};
  })};
}

function restoreStudent(token, studentId) {
  const actor = requireRole_(token, ['ADMIN']);
  const id = String(studentId || '').trim();
  if (!id) throw new Error('Identitas siswa tidak valid.');
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const student = studentRows_().find(x => x.student_id === id && x.status === 'DIHAPUS');
    const trash = studentTrashRows_().find(x => x.student_id === id);
    if (!student || !trash) throw new Error('Data siswa tidak ditemukan di Sampah Siswa.');
    const restoredStatus = ['AKTIF','NONAKTIF'].includes(trash.previous_status) ? trash.previous_status : 'AKTIF';
    studentSheet_().getRange(student.row, 6).setValue(restoredStatus);
    studentSheet_().getRange(student.row, 8).setValue(new Date());
    studentTrashSheet_().deleteRow(trash.row);
    logAudit_(actor, 'RESTORE_STUDENT', 'SISWA', id, student.nis_nisn, 'Memulihkan siswa ' + student.nama + ' (' + student.kelas + ') dengan status ' + restoredStatus + '. Riwayat absensi tetap tersedia.');
    return {ok:true,message:'Siswa ' + student.nama + ' berhasil dipulihkan dengan status ' + restoredStatus + '. Riwayat absensi tetap tersedia.'};
  } finally {
    lock.releaseLock();
  }
}


/**
 * Menghapus permanen identitas siswa dari STUDENTS dan STUDENT_TRASH.
 * Catatan ATTENDANCE sengaja TIDAK dihapus agar rekap historis tetap tersedia.
 * Hanya ADMIN yang dapat menjalankan operasi ini.
 */
function permanentlyDeleteStudent(token, studentId, confirmationName) {
  const actor = requireRole_(token, ['ADMIN']);
  const id = String(studentId || '').trim();
  const confirmedName = String(confirmationName || '').trim();
  if (!id || !confirmedName) throw new Error('Konfirmasi penghapusan tidak lengkap.');

  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const student = studentRows_().find(x => x.student_id === id && x.status === 'DIHAPUS');
    const trash = studentTrashRows_().find(x => x.student_id === id);
    if (!student || !trash) throw new Error('Siswa tidak ditemukan di Sampah Siswa.');
    if (confirmedName !== student.nama) throw new Error('Nama yang diketik tidak sesuai. Penghapusan dibatalkan.');

    // Simpan jumlah catatan sebelum menghapus identitas, tanpa mengubah sheet ATTENDANCE.
    const attendanceCount = attendanceRows_().filter(a => a.student_id === id).length;
    studentSheet_().deleteRow(student.row);
    studentTrashSheet_().deleteRow(trash.row);

    logAudit_(actor, 'PERMANENT_DELETE_STUDENT', 'SISWA', id, student.nis_nisn,
      'Menghapus permanen identitas siswa ' + student.nama + ' (' + student.kelas +
      ') dari Data Siswa dan Sampah Siswa. ' + attendanceCount +
      ' catatan absensi historis tetap dipertahankan di sheet ATTENDANCE.');

    return {
      ok: true,
      attendance_kept: attendanceCount,
      message: 'Identitas siswa ' + student.nama +
        ' berhasil dihapus permanen. ' + attendanceCount +
        ' catatan absensi historis tetap dipertahankan.'
    };
  } finally {
    lock.releaseLock();
  }
}

function listStudentClasses(token) {
  const auth = requireRole_(token, ['ADMIN', 'GURU']);
  const allowed = teacherAllowedClasses_(auth);
  let classes = [...new Set(studentRows_().filter(s => s.status === 'AKTIF').map(s => s.kelas).filter(Boolean))].sort();
  if (allowed) classes = classes.filter(c => allowed.includes(c));
  return { ok: true, classes: classes };
}


/**
 * Impor massal siswa dari Excel yang sudah dibaca di browser.
 * NIS/NISN yang sudah ada (aktif maupun nonaktif) dilewati, tidak ditimpa.
 */
function importStudents(token, inputRows) {
  const actor = requireRole_(token, ['ADMIN']);
  if (!Array.isArray(inputRows) || !inputRows.length) {
    throw new Error('Tidak ada baris data untuk diimpor.');
  }
  if (inputRows.length > 500) {
    throw new Error('Maksimal 500 siswa untuk satu kali impor. Bagi file menjadi beberapa bagian.');
  }

  const sh = studentSheet_();
  const existing = studentRows_();
  const known = new Set(existing.map(s => canonicalNisKey_(s.nis_nisn)));
  const accepted = [];
  const errors = [];
  let skipped = 0;

  inputRows.forEach((raw, index) => {
    const line = index + 2;
    const d = raw || {};
    const nis = String(d.nis_nisn == null ? '' : d.nis_nisn).trim();
    const nama = String(d.nama == null ? '' : d.nama).trim();
    const kelas = String(d.kelas == null ? '' : d.kelas).trim();
    const gender = String(d.jenis_kelamin == null ? '' : d.jenis_kelamin).trim().toUpperCase();

    let problem = '';
    if (!nis || nis.length > 30) problem = 'NIS/NISN kosong atau lebih dari 30 karakter';
    else if (!nama || nama.length > 100) problem = 'Nama kosong atau lebih dari 100 karakter';
    else if (!kelas || kelas.length > 30) problem = 'Kelas kosong atau lebih dari 30 karakter';
    else if (!['L','P'].includes(gender)) problem = 'Jenis kelamin harus L atau P';

    const key = canonicalNisKey_(nis);
    if (!problem && known.has(key)) {
      skipped++;
      return;
    }
    if (problem) {
      errors.push({baris:line, nis_nisn:nis, alasan:problem});
      return;
    }

    known.add(key);
    const now = new Date();
    accepted.push([Utilities.getUuid(), nis, nama, kelas, gender, 'AKTIF', now, now]);
  });

  if (accepted.length) {
    const startRow = sh.getLastRow() + 1;
    sh.getRange(startRow, 1, accepted.length, STUDENT_HEADERS.length).setValues(accepted);
    logAudit_(actor, 'IMPORT_STUDENTS', 'SISWA', '', '', 'Impor siswa: ' + accepted.length + ' ditambahkan, ' + skipped + ' duplikat dilewati, ' + errors.length + ' baris tidak valid.');
  }

  return {
    ok:true,
    inserted:accepted.length,
    skipped:skipped,
    invalid:errors.length,
    errors:errors.slice(0,30),
    message:accepted.length + ' siswa berhasil diimpor; ' + skipped + ' duplikat dilewati; ' + errors.length + ' baris tidak valid.'
  };
}


/**
 * Menyediakan data pencadangan siswa untuk ADMIN.
 * Mencakup seluruh status siswa dan metadata Sampah Siswa.
 * Tidak mengubah atau menghapus data apa pun.
 */
function exportStudentBackup(token) {
  const actor = requireRole_(token, ['ADMIN']);
  const toIso = value => value instanceof Date ? value.toISOString() : String(value == null ? '' : value);
  const students = studentRows_().map(s => ({
    student_id:s.student_id,
    nis_nisn:s.nis_nisn,
    nama:s.nama,
    kelas:s.kelas,
    jenis_kelamin:s.jenis_kelamin,
    status:s.status,
    created_at:toIso(s.created_at),
    updated_at:toIso(s.updated_at)
  }));
  const trash = studentTrashRows_().map(t => ({
    student_id:t.student_id,
    deleted_at:toIso(t.deleted_at),
    previous_status:t.previous_status,
    deleted_by:t.deleted_by,
    deleted_by_name:t.deleted_by_name
  }));
  logAudit_(actor, 'EXPORT_STUDENT_BACKUP', 'SISWA', '', '', 'Mengekspor pencadangan data siswa: ' + students.length + ' data siswa dan ' + trash.length + ' metadata sampah siswa. Data asli tidak diubah.');
  return {
    ok:true,
    exported_at:new Date().toISOString(),
    students:students,
    trash:trash
  };
}
