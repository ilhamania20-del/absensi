/**
 * Pemulihan backup identitas siswa.
 * Hanya menambahkan identitas yang belum ada; tidak pernah menimpa siswa
 * yang sudah tersimpan dan tidak mengubah sheet ATTENDANCE.
 */
function normalizeBackupDate_(value) {
  if (!value) return new Date();
  const d = value instanceof Date ? value : new Date(String(value));
  return isNaN(d.getTime()) ? new Date() : d;
}

function validateStudentBackup_(backup) {
  if (!backup || !Array.isArray(backup.students) || !Array.isArray(backup.trash)) {
    throw new Error('Struktur file backup tidak sesuai. Pastikan memakai file Backup Data Siswa dari aplikasi.');
  }
  if (!backup.students.length) throw new Error('Backup tidak berisi data siswa.');
  if (backup.students.length > 5000) throw new Error('Maksimal 5.000 data siswa dalam satu proses pemulihan.');
  const trashById = new Map();
  backup.trash.forEach(t => {
    const id = String(t.student_id || '').trim();
    if (id) trashById.set(id, t);
  });
  const seenIds = new Set();
  const seenNis = new Set();
  const existing = studentRows_();
  const existingIds = new Set(existing.map(s => s.student_id));
  const existingNis = new Map(existing.map(s => [canonicalNisKey_(s.nis_nisn), s]));
  const rows = [];
  const errors = [];
  let alreadyExists = 0;
  let conflicts = 0;

  backup.students.forEach((raw, index) => {
    const line = index + 2;
    const s = raw || {};
    const id = String(s.student_id || '').trim();
    const nis = String(s.nis_nisn == null ? '' : s.nis_nisn).trim();
    const nama = String(s.nama || '').trim();
    const kelas = String(s.kelas || '').trim();
    const gender = String(s.jenis_kelamin || '').trim().toUpperCase();
    const status = String(s.status || 'AKTIF').trim().toUpperCase();
    let reason = '';

    if (!id) reason = 'ID siswa kosong';
    else if (!nis || nis.length > 30) reason = 'NIS/NISN kosong atau tidak valid';
    else if (!nama || nama.length > 100) reason = 'Nama kosong atau tidak valid';
    else if (!kelas || kelas.length > 30) reason = 'Kelas kosong atau tidak valid';
    else if (!['L','P'].includes(gender)) reason = 'Jenis kelamin harus L atau P';
    else if (!['AKTIF','NONAKTIF','DIHAPUS'].includes(status)) reason = 'Status siswa tidak dikenal';
    else if (status === 'DIHAPUS' && !trashById.has(id)) reason = 'Metadata Sampah Siswa tidak ditemukan';
    else if (seenIds.has(id)) reason = 'ID siswa ganda di dalam file backup';
    else if (seenNis.has(canonicalNisKey_(nis))) reason = 'NIS/NISN ganda di dalam file backup';

    if (reason) {
      errors.push({baris:line, nis_nisn:nis, nama:nama, alasan:reason});
      return;
    }
    seenIds.add(id);
    const nisKey = canonicalNisKey_(nis);
    seenNis.add(nisKey);

    if (existingIds.has(id)) {
      alreadyExists++;
      return;
    }
    if (existingNis.has(nisKey)) {
      conflicts++;
      errors.push({baris:line, nis_nisn:nis, nama:nama, alasan:'NIS/NISN sudah dipakai siswa lain di database; data tidak dipulihkan'});
      return;
    }
    const t = trashById.get(id) || {};
    rows.push({
      student_id:id, nis_nisn:nis, nama:nama, kelas:kelas,
      jenis_kelamin:gender, status:status,
      created_at:s.created_at, updated_at:s.updated_at,
      trash: status === 'DIHAPUS' ? {
        deleted_at:t.deleted_at || new Date().toISOString(),
        previous_status:['AKTIF','NONAKTIF'].includes(String(t.previous_status || '').toUpperCase()) ? String(t.previous_status).toUpperCase() : 'AKTIF',
        deleted_by:String(t.deleted_by || ''),
        deleted_by_name:String(t.deleted_by_name || '')
      } : null
    });
  });

  return {rows:rows, errors:errors, already_exists:alreadyExists, conflicts:conflicts};
}

function previewStudentBackupRestore(token, backup) {
  requireRole_(token, ['ADMIN']);
  const result = validateStudentBackup_(backup);
  return {
    ok:true,
    total:(backup.students || []).length,
    eligible:result.rows.length,
    already_exists:result.already_exists,
    conflicts:result.conflicts,
    invalid:result.errors.length,
    candidates:result.rows.map(s => ({
      student_id:s.student_id, nis_nisn:s.nis_nisn, nama:s.nama,
      kelas:s.kelas, status:s.status
    })),
    errors:result.errors.slice(0,100),
    message:result.rows.length + ' data siap dipulihkan; ' + result.already_exists +
      ' sudah ada; ' + result.conflicts + ' konflik NIS/NISN; ' + result.errors.length + ' data tidak valid.'
  };
}

function restoreStudentBackup(token, backup, selectedIds) {
  const actor = requireRole_(token, ['ADMIN']);
  if (!Array.isArray(selectedIds) || !selectedIds.length) throw new Error('Pilih minimal satu siswa untuk dipulihkan.');
  if (selectedIds.length > 5000) throw new Error('Jumlah pilihan melebihi batas pemulihan.');
  const selected = new Set(selectedIds.map(x => String(x || '').trim()).filter(Boolean));
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const checked = validateStudentBackup_(backup);
    const chosen = checked.rows.filter(s => selected.has(s.student_id));
    if (chosen.length !== selected.size) {
      throw new Error('Sebagian data yang dipilih sudah ada, tidak valid, atau mengalami konflik. Muat ulang pratinjau sebelum mencoba lagi.');
    }
    const studentSheet = studentSheet_();
    const trashSheet = studentTrashSheet_();
    const now = new Date();
    const studentValues = chosen.map(s => [
      s.student_id, s.nis_nisn, s.nama, s.kelas, s.jenis_kelamin, s.status,
      normalizeBackupDate_(s.created_at), normalizeBackupDate_(s.updated_at),
      '', normalizeParentWhatsapp_(s.wa_ortu || '')
    ]);
    if (studentValues.length) {
      studentSheet.getRange(studentSheet.getLastRow()+1, 1, studentValues.length, STUDENT_HEADERS.length).setValues(studentValues);
    }
    const trashValues = chosen.filter(s => s.status === 'DIHAPUS').map(s => [
      s.student_id, normalizeBackupDate_(s.trash.deleted_at), s.trash.previous_status,
      s.trash.deleted_by, s.trash.deleted_by_name
    ]);
    if (trashValues.length) {
      trashSheet.getRange(trashSheet.getLastRow()+1, 1, trashValues.length, STUDENT_TRASH_HEADERS.length).setValues(trashValues);
    }
    logAudit_(actor, 'RESTORE_STUDENT_BACKUP', 'SISWA', '', '',
      'Pemulihan backup: ' + chosen.length + ' identitas siswa ditambahkan, termasuk ' +
      trashValues.length + ' data berstatus DIHAPUS. Data yang sudah ada tidak ditimpa; riwayat absensi tidak diubah.');
    return {
      ok:true, restored:chosen.length, trash_restored:trashValues.length,
      message:chosen.length + ' identitas siswa berhasil dipulihkan. ' +
        trashValues.length + ' data tetap berstatus DIHAPUS. Data yang sudah ada dan riwayat absensi tidak diubah.'
    };
  } finally {
    lock.releaseLock();
  }
}
