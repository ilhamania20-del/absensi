/**
 * Jadwal Mengajar — fondasi data terpisah dari tabel ATTENDANCE lama.
 * Semua operasi hanya untuk ADMIN. Data jadwal disimpan di sheet LESSON_SCHEDULES.
 */
const LESSON_SCHEDULE_HEADERS = [
  'schedule_id','user_id','username','teacher_name','kelas','mata_pelajaran',
  'hari','jam_mulai','jam_selesai','status','created_at','updated_at'
];

function lessonScheduleSheet_() {
  const ss = getDb_();
  let sh = ss.getSheetByName('LESSON_SCHEDULES');
  if (!sh) {
    sh = ss.insertSheet('LESSON_SCHEDULES');
    sh.getRange(1, 1, 1, LESSON_SCHEDULE_HEADERS.length).setValues([LESSON_SCHEDULE_HEADERS]);
    sh.setFrozenRows(1);
    return sh;
  }
  const current = sh.getRange(1, 1, 1, LESSON_SCHEDULE_HEADERS.length).getValues()[0];
  if (current.join('|') !== LESSON_SCHEDULE_HEADERS.join('|')) {
    throw new Error('Header sheet LESSON_SCHEDULES tidak sesuai. Jangan mengubah header secara manual.');
  }
  return sh;
}

function lessonScheduleRows_() {
  const sh = lessonScheduleSheet_();
  const values = sh.getDataRange().getValues();
  if (values.length < 2) return [];
  return values.slice(1).map((r, i) => ({
    row: i + 2,
    schedule_id: String(r[0] || ''),
    user_id: String(r[1] || ''),
    username: String(r[2] || ''),
    teacher_name: String(r[3] || ''),
    kelas: String(r[4] || ''),
    mata_pelajaran: String(r[5] || ''),
    hari: String(r[6] || ''),
    jam_mulai: String(r[7] || ''),
    jam_selesai: String(r[8] || ''),
    status: String(r[9] || ''),
    created_at: r[10],
    updated_at: r[11]
  })).filter(x => x.schedule_id);
}

function listTeachingScheduleTeachers(token) {
  requireRole_(token, ['ADMIN']);
  return {
    ok: true,
    teachers: rowsAsObjects_('USERS')
      .filter(u => String(u.role) === 'GURU' && String(u.status) === 'AKTIF')
      .map(u => ({
        id: String(u.user_id),
        username: String(u.username),
        name: String(u.nama_lengkap),
        classes: String(u.kelas_akses || '')
      }))
  };
}

function listTeachingSchedules(token) {
  requireRole_(token, ['ADMIN']);
  lessonScheduleSheet_();
  const schedules = lessonScheduleRows_().map(s => ({
    id: s.schedule_id,
    userId: s.user_id,
    username: s.username,
    teacherName: s.teacher_name,
    className: s.kelas,
    subject: s.mata_pelajaran,
    day: s.hari,
    startTime: s.jam_mulai,
    endTime: s.jam_selesai,
    status: s.status
  }));
  return {ok:true, schedules:schedules};
}

/**
 * Membuat atau memperbarui jadwal. Konflik waktu pada guru atau kelas yang sama
 * di hari yang sama ditolak. Waktu berformat HH:mm dan jam selesai harus setelah mulai.
 */
function saveTeachingSchedule(token, input, scheduleId) {
  const actor = requireRole_(token, ['ADMIN']);
  const data = input || {};
  const id = String(scheduleId || data.schedule_id || '').trim();
  const teacherId = String(data.user_id || '').trim();
  const kelas = String(data.kelas || '').trim();
  const subject = String(data.mata_pelajaran || '').trim();
  const day = String(data.hari || '').trim();
  const start = String(data.jam_mulai || '').trim();
  const end = String(data.jam_selesai || '').trim();

  if (!teacherId || !kelas || !subject) throw new Error('Guru, kelas, dan mata pelajaran wajib diisi.');
  if (subject.length > 100) throw new Error('Nama mata pelajaran maksimal 100 karakter.');
  const validDays = ['Senin','Selasa','Rabu','Kamis','Jumat','Sabtu','Minggu'];
  if (!validDays.includes(day)) throw new Error('Hari mengajar tidak valid.');
  if (!/^([01]\\d|2[0-3]):[0-5]\\d$/.test(start) || !/^([01]\\d|2[0-3]):[0-5]\\d$/.test(end)) {
    throw new Error('Jam harus menggunakan format HH:MM, contoh 07:15.');
  }
  const toMinutes = t => Number(t.slice(0,2)) * 60 + Number(t.slice(3,5));
  if (toMinutes(end) <= toMinutes(start)) throw new Error('Jam keluar harus lebih akhir daripada jam masuk.');

  const teacher = rowsAsObjects_('USERS').find(u =>
    String(u.user_id) === teacherId && String(u.role) === 'GURU' && String(u.status) === 'AKTIF');
  if (!teacher) throw new Error('Akun guru aktif tidak ditemukan.');
  const allowedClasses = String(teacher.kelas_akses || '').split(',').map(x => x.trim()).filter(Boolean);
  if (!allowedClasses.includes('*') && !allowedClasses.includes(kelas)) {
    throw new Error('Kelas tersebut belum termasuk dalam kelas akses guru. Perbarui kelas akses akun guru terlebih dahulu.');
  }

  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const sh = lessonScheduleSheet_();
    const rows = lessonScheduleRows_();
    const existing = id ? rows.find(x => x.schedule_id === id) : null;
    if (id && !existing) throw new Error('Jadwal yang akan diperbarui tidak ditemukan.');

    const startMin = toMinutes(start);
    const endMin = toMinutes(end);
    const conflict = rows.find(x => {
      if (x.status !== 'AKTIF' || x.hari !== day || x.schedule_id === id) return false;
      const xStart = toMinutes(x.jam_mulai);
      const xEnd = toMinutes(x.jam_selesai);
      const overlaps = startMin < xEnd && endMin > xStart;
      return overlaps && (x.user_id === teacherId || x.kelas === kelas);
    });
    if (conflict) {
      const reason = conflict.user_id === teacherId
        ? 'Guru tersebut sudah memiliki jadwal yang bertabrakan.'
        : 'Kelas tersebut sudah memiliki jadwal lain pada waktu yang bertabrakan.';
      throw new Error(reason + ' Periksa jadwal ' + conflict.hari + ' ' + conflict.jam_mulai + '-' + conflict.jam_selesai + '.');
    }

    const now = new Date();
    const values = [
      id || Utilities.getUuid(), teacherId, String(teacher.username),
      String(teacher.nama_lengkap), kelas, subject, day, start, end,
      'AKTIF', existing ? existing.created_at : now, now
    ];
    if (existing) {
      sh.getRange(existing.row, 1, 1, LESSON_SCHEDULE_HEADERS.length).setValues([values]);
    } else {
      sh.appendRow(values);
    }
    logAudit_(actor, existing ? 'UPDATE_TEACHING_SCHEDULE' : 'CREATE_TEACHING_SCHEDULE',
      'LESSON_SCHEDULE', values[0], String(teacher.username),
      (existing ? 'Memperbarui' : 'Membuat') + ' jadwal ' + subject + ' kelas ' + kelas +
      ' hari ' + day + ' pukul ' + start + '-' + end + '.');
    return {ok:true, id:values[0], message:existing ? 'Jadwal mengajar berhasil diperbarui.' : 'Jadwal mengajar berhasil ditambahkan.'};
  } finally {
    lock.releaseLock();
  }
}

function setTeachingScheduleStatus(token, scheduleId, status) {
  const actor = requireRole_(token, ['ADMIN']);
  const id = String(scheduleId || '').trim();
  const nextStatus = String(status || '').trim().toUpperCase();
  if (!id) throw new Error('Identitas jadwal tidak valid.');
  if (!['AKTIF','NONAKTIF'].includes(nextStatus)) throw new Error('Status jadwal tidak valid.');
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const sh = lessonScheduleSheet_();
    const row = lessonScheduleRows_().find(x => x.schedule_id === id);
    if (!row) throw new Error('Jadwal mengajar tidak ditemukan.');
    sh.getRange(row.row, 10).setValue(nextStatus);
    sh.getRange(row.row, 12).setValue(new Date());
    logAudit_(actor, nextStatus === 'AKTIF' ? 'ACTIVATE_TEACHING_SCHEDULE' : 'DEACTIVATE_TEACHING_SCHEDULE',
      'LESSON_SCHEDULE', id, row.username, 'Mengubah status jadwal menjadi ' + nextStatus + '.');
    return {ok:true, message:'Status jadwal berhasil diperbarui.'};
  } finally {
    lock.releaseLock();
  }
}
