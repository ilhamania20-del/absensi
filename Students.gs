/**
 * Modul data siswa.
 * Sheet dibuat otomatis tanpa mengubah sheet autentikasi yang sudah ada.
 */
const STUDENT_SHEET_NAME = 'STUDENTS';
const STUDENT_BASE_HEADERS = [
  'student_id', 'nis_nisn', 'nama', 'kelas',
  'jenis_kelamin', 'status', 'created_at', 'updated_at'
];
const STUDENT_HEADERS = STUDENT_BASE_HEADERS.concat(['profile_photo_id', 'wa_ortu']);
const STUDENT_PROFILE_FOLDER_PROPERTY = 'STUDENT_PROFILE_PHOTO_FOLDER_ID';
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
    const baseHeaders = sh.getRange(1, 1, 1, STUDENT_BASE_HEADERS.length).getValues()[0];
    if (baseHeaders.join('|') !== STUDENT_BASE_HEADERS.join('|')) {
      throw new Error('Header utama sheet STUDENTS tidak sesuai. Jangan mengubah header secara manual.');
    }
    const extraHeaders = sh.getRange(1, STUDENT_BASE_HEADERS.length + 1, 1, 2).getValues()[0];
    if (extraHeaders[0] && extraHeaders[0] !== 'profile_photo_id') {
      throw new Error('Kolom foto profil siswa tidak sesuai. Periksa sheet STUDENTS.');
    }
    if (extraHeaders[1] && extraHeaders[1] !== 'wa_ortu') {
      throw new Error('Kolom WhatsApp orang tua tidak sesuai. Periksa sheet STUDENTS.');
    }
    sh.getRange(1, STUDENT_BASE_HEADERS.length + 1, 1, 2)
      .setValues([['profile_photo_id', 'wa_ortu']]);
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
    updated_at: r[7],
    profile_photo_id: String(r[8] || ''),
    wa_ortu: String(r[9] || '')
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
    status: s.status,
    wa_ortu: s.wa_ortu,
    has_profile_photo: !!s.profile_photo_id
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
  const waOrtu = normalizeParentWhatsapp_(d.wa_ortu || '');

  if (!nis || nis.length > 30) throw new Error('NIS/NISN wajib diisi (maksimal 30 karakter).');
  if (!nama || nama.length > 100) throw new Error('Nama siswa wajib diisi (maksimal 100 karakter).');
  if (!kelas || kelas.length > 30) throw new Error('Kelas wajib diisi (maksimal 30 karakter).');
  if (!['L', 'P'].includes(gender)) throw new Error('Jenis kelamin harus L atau P.');
  if (d.wa_ortu && !waOrtu) throw new Error('Nomor WhatsApp orang tua tidak valid. Gunakan kode negara, misalnya 62812xxxxxxx.');

  const sh = studentSheet_();
  const rows = studentRows_();
  const duplicate = rows.find(s => canonicalNisKey_(s.nis_nisn) === canonicalNisKey_(nis) && s.student_id !== id);
  if (duplicate) throw new Error('NIS/NISN sudah digunakan oleh siswa lain.');

  const now = new Date();
  if (id) {
    const existing = rows.find(s => s.student_id === id);
    if (!existing) throw new Error('Data siswa tidak ditemukan.');
    let photoId = existing.profile_photo_id || '';
    if (d.profile_photo_data_url) {
      const newPhotoId = saveStudentProfilePhoto_(d.profile_photo_data_url, nis, nama);
      if (photoId && photoId !== newPhotoId) trashStudentProfilePhoto_(photoId);
      photoId = newPhotoId;
    }
    sh.getRange(existing.row, 2, 1, 7).setValues([[
      nis, nama, kelas, gender, existing.status || 'AKTIF', existing.created_at || now, now
    ]]);
    sh.getRange(existing.row, 9, 1, 2).setValues([[photoId, waOrtu]]);
    logAudit_(actor, 'UPDATE_STUDENT', 'SISWA', id, nis, 'Memperbarui data siswa: ' + nama + ' (' + kelas + '), termasuk kontak orang tua/foto profil bila diubah.');
    return { ok: true, message: 'Data siswa berhasil diperbarui.' };
  }

  const newStudentId = Utilities.getUuid();
  const photoId = d.profile_photo_data_url
    ? saveStudentProfilePhoto_(d.profile_photo_data_url, nis, nama)
    : '';
  sh.appendRow([newStudentId, nis, nama, kelas, gender, 'AKTIF', now, now, photoId, waOrtu]);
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
    const waOrtu = normalizeParentWhatsapp_(d.wa_ortu || '');
    if (d.wa_ortu && !waOrtu) {
      errors.push({baris:line, nis_nisn:nis, alasan:'Nomor WhatsApp orang tua tidak valid'});
      return;
    }
    accepted.push([Utilities.getUuid(), nis, nama, kelas, gender, 'AKTIF', now, now, '', waOrtu]);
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
    wa_ortu:s.wa_ortu,
    profile_photo_id:s.profile_photo_id,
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


/**
 * Folder foto profil siswa dibuat otomatis dan tetap privat di Google Drive.
 * ID folder disimpan di Script Properties; jangan membagikan folder secara publik.
 */
function studentProfilePhotoFolder_() {
  const props = PropertiesService.getScriptProperties();
  const savedId = props.getProperty(STUDENT_PROFILE_FOLDER_PROPERTY);
  if (savedId) {
    try {
      return DriveApp.getFolderById(savedId);
    } catch (err) {
      throw new Error('Folder Foto Profil Siswa tidak dapat diakses. Periksa Script Properties.');
    }
  }
  const folder = DriveApp.createFolder('FOTO PROFIL SISWA');
  folder.setDescription('Foto profil siswa untuk verifikasi identitas pada aplikasi ABSENSI SISWA. Akses dibatasi.');
  props.setProperty(STUDENT_PROFILE_FOLDER_PROPERTY, folder.getId());
  return folder;
}

function normalizeParentWhatsapp_(value) {
  const raw = String(value == null ? '' : value).trim();
  if (!raw) return '';
  const digits = raw.replace(/[\s()+.-]/g, '');
  if (!/^\d{8,15}$/.test(digits)) return '';
  if (digits.startsWith('0')) return '62' + digits.slice(1);
  return digits;
}

function saveStudentProfilePhoto_(dataUrl, nis, nama) {
  const value = String(dataUrl || '');
  const match = value.match(/^data:image\/(jpeg|jpg|png|webp);base64,([A-Za-z0-9+/=]+)$/i);
  if (!match) throw new Error('Foto profil harus berupa JPG, PNG, atau WebP.');
  const bytes = Utilities.base64Decode(match[2]);
  if (!bytes.length || bytes.length > 3 * 1024 * 1024) {
    throw new Error('Ukuran foto profil maksimal 3 MB setelah dikompres.');
  }
  const subtype = match[1].toLowerCase();
  const mime = subtype === 'jpg' ? 'image/jpeg' : 'image/' + subtype;
  const safeNis = String(nis || '').replace(/[^a-zA-Z0-9_-]/g, '_').slice(0,30);
  const blob = Utilities.newBlob(bytes, mime, 'Profil_' + safeNis);
  const file = studentProfilePhotoFolder_().createFile(blob);
  file.setDescription('Foto profil siswa: ' + String(nama || '').slice(0,100) + '. File privat untuk aplikasi absensi.');
  return file.getId();
}

function trashStudentProfilePhoto_(fileId) {
  if (!fileId) return;
  try {
    DriveApp.getFileById(String(fileId)).setTrashed(true);
  } catch (err) {
    console.warn('Foto profil lama tidak dapat dipindahkan ke Sampah Drive: ' + err.message);
  }
}

/** Foto profil hanya dapat dibaca ADMIN pada tahap pengelolaan data siswa. */
function getStudentProfilePhoto(token, studentId) {
  requireRole_(token, ['ADMIN']);
  const id = String(studentId || '').trim();
  const student = studentRows_().find(s => s.student_id === id && s.status !== 'DIHAPUS');
  if (!student || !student.profile_photo_id) throw new Error('Foto profil siswa belum tersedia.');
  const file = DriveApp.getFileById(student.profile_photo_id);
  const blob = file.getBlob();
  const mime = blob.getContentType();
  if (!/^image\/(jpeg|png|webp)$/i.test(mime)) throw new Error('Format foto profil tidak didukung.');
  const encoded = Utilities.base64Encode(blob.getBytes());
  return {ok:true, dataUrl:'data:' + mime + ';base64,' + encoded};
}


/**
 * Mengosongkan seluruh data siswa dan riwayat absensi lama.
 * Mempertahankan USERS, SESSIONS, LOGIN_LOG, AUDIT_LOG, serta pengaturan.
 * Memindahkan seluruh foto bukti/profil ke Sampah Google Drive.
 */
function permanentlyResetLegacyStudentAttendance(token, confirmation) {
  const actor = requireRole_(token, ['ADMIN']);
  if (String(confirmation || '') !== 'HAPUS DATA LAMA') {
    throw new Error('Konfirmasi tidak cocok. Penghapusan dibatalkan.');
  }
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const targets = [
      {name:STUDENT_SHEET_NAME, sheet:studentSheet_()},
      {name:STUDENT_TRASH_SHEET, sheet:studentTrashSheet_()},
      {name:ATTENDANCE_SHEET_NAME, sheet:attendanceSheet_()},
      {name:ATTENDANCE_CHANGE_SHEET, sheet:attendanceChangeSheet_()}
    ];
    const counts = {};
    targets.forEach(item => {
      const lastRow = item.sheet.getLastRow();
      counts[item.name] = Math.max(0, lastRow - 1);
      if (lastRow > 1) {
        item.sheet.getRange(2, 1, lastRow - 1, item.sheet.getMaxColumns()).clearContent();
      }
    });

    const photoCounts = {attendance:0, profile:0};
    const props = PropertiesService.getScriptProperties();
    [
      {key:'ATTENDANCE_PHOTO_FOLDER_ID', type:'attendance'},
      {key:STUDENT_PROFILE_FOLDER_PROPERTY, type:'profile'}
    ].forEach(item => {
      const folderId = props.getProperty(item.key);
      if (!folderId) return;
      const folder = DriveApp.getFolderById(folderId);
      const files = folder.getFiles();
      while (files.hasNext()) {
        const file = files.next();
        if (!file.isTrashed()) {
          file.setTrashed(true);
          photoCounts[item.type]++;
        }
      }
    });

    logAudit_(actor, 'RESET_LEGACY_STUDENT_ATTENDANCE', 'DATABASE', '', '',
      'Pengosongan permanen data siswa, sampah siswa, riwayat absensi, log koreksi absensi, foto bukti, dan foto profil. Akun pengguna, sesi, riwayat login, Audit Log, serta pengaturan dipertahankan.');
    return {
      ok:true, sheets:counts, photos:photoCounts,
      message:'Data siswa dan riwayat absensi lama berhasil dikosongkan. Akun pengguna, sesi, riwayat login, Audit Log, dan pengaturan tetap dipertahankan.'
    };
  } finally {
    lock.releaseLock();
  }
}
