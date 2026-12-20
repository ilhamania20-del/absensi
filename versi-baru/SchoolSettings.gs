/**
 * Pengaturan sekolah dan jadwal guru piket.
 * Sheet baru hanya dibuat saat ADMIN pertama kali membuka/menyimpan fitur ini.
 * Sheet lama (USERS, SESSIONS, LOGIN_LOG, AUDIT_LOG) tidak diubah.
 */

const SCHOOL_SETTINGS_HEADERS = ['setting_key', 'setting_value', 'updated_at', 'updated_by'];
const DUTY_ROSTER_HEADERS = ['roster_id', 'weekday', 'user_id', 'teacher_name', 'status', 'created_at', 'updated_at'];
const SCHOOL_SETTING_DEFAULTS = {
  school_entry_time: '07:00',
  school_exit_time: '14:00',
  late_tolerance_minutes: '0'
};
const DUTY_WEEKDAYS = ['MONDAY', 'TUESDAY', 'WEDNESDAY', 'THURSDAY', 'FRIDAY'];
const DUTY_WEEKDAY_LABELS = {
  MONDAY: 'Senin',
  TUESDAY: 'Selasa',
  WEDNESDAY: 'Rabu',
  THURSDAY: 'Kamis',
  FRIDAY: 'Jumat'
};

function schoolSettingsSheet_() {
  return getOrCreateFeatureSheet_('SCHOOL_SETTINGS', SCHOOL_SETTINGS_HEADERS);
}

function dutyRosterSheet_() {
  return getOrCreateFeatureSheet_('DUTY_ROSTER', DUTY_ROSTER_HEADERS);
}

/** Hanya membuat sheet fitur baru; tidak mengubah sheet yang sudah ada. */
function getOrCreateFeatureSheet_(name, headers) {
  const db = getDb_();
  let sh = db.getSheetByName(name);
  if (!sh) {
    sh = db.insertSheet(name);
    sh.getRange(1, 1, 1, headers.length).setValues([headers]);
    sh.setFrozenRows(1);
    sh.getRange(1, 1, 1, headers.length).setFontWeight('bold');
    return sh;
  }
  if (sh.getLastColumn() < headers.length) {
    throw new Error('Struktur sheet ' + name + ' tidak sesuai. Tidak ada perubahan yang dilakukan.');
  }
  const actual = sh.getRange(1, 1, 1, headers.length).getDisplayValues()[0];
  if (actual.join('|') !== headers.join('|')) {
    throw new Error('Header sheet ' + name + ' tidak cocok. Hentikan proses; jangan ubah header secara manual.');
  }
  return sh;
}

function schoolSettingRows_() {
  const sh = schoolSettingsSheet_();
  const values = sh.getDataRange().getValues();
  if (values.length < 2) return [];
  return values.slice(1).map((r, i) => ({
    row: i + 2,
    key: String(r[0] || ''),
    value: String(r[1] === undefined ? '' : r[1]),
    updatedAt: r[2],
    updatedBy: String(r[3] || '')
  })).filter(x => x.key);
}

function getSchoolSettings(token) {
  const actor = requireRole_(token, ['ADMIN']);
  const saved = {};
  schoolSettingRows_().forEach(item => saved[item.key] = item.value);
  return {
    ok: true,
    settings: {
      school_entry_time: saved.school_entry_time || SCHOOL_SETTING_DEFAULTS.school_entry_time,
      school_exit_time: saved.school_exit_time || SCHOOL_SETTING_DEFAULTS.school_exit_time,
      late_tolerance_minutes: saved.late_tolerance_minutes || SCHOOL_SETTING_DEFAULTS.late_tolerance_minutes
    },
    isConfigured: Object.keys(saved).some(k => Object.prototype.hasOwnProperty.call(SCHOOL_SETTING_DEFAULTS, k))
  };
}

function saveSchoolSettings(token, input) {
  const actor = requireRole_(token, ['ADMIN']);
  const data = input || {};
  const entry = String(data.school_entry_time || '').trim();
  const exit = String(data.school_exit_time || '').trim();
  const toleranceText = String(data.late_tolerance_minutes === undefined ? '' : data.late_tolerance_minutes).trim();
  if (!/^([01]\d|2[0-3]):[0-5]\d$/.test(entry)) throw new Error('Jam masuk harus menggunakan format HH:MM.');
  if (!/^([01]\d|2[0-3]):[0-5]\d$/.test(exit)) throw new Error('Jam pulang harus menggunakan format HH:MM.');
  if (entry === exit) throw new Error('Jam masuk dan jam pulang tidak boleh sama.');
  if (!/^\d{1,3}$/.test(toleranceText) || Number(toleranceText) > 180) {
    throw new Error('Toleransi keterlambatan harus berupa angka 0 sampai 180 menit.');
  }

  const values = {
    school_entry_time: entry,
    school_exit_time: exit,
    late_tolerance_minutes: String(Number(toleranceText))
  };
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const sh = schoolSettingsSheet_();
    const rows = schoolSettingRows_();
    const byKey = {};
    rows.forEach(r => byKey[r.key] = r.row);
    const now = new Date();
    Object.keys(values).forEach(key => {
      const row = [key, values[key], now, actor.username];
      if (byKey[key]) sh.getRange(byKey[key], 1, 1, SCHOOL_SETTINGS_HEADERS.length).setValues([row]);
      else sh.appendRow(row);
    });
  } finally {
    lock.releaseLock();
  }
  logAudit_(actor, 'UPDATE_SCHOOL_SETTINGS', 'SCHOOL_SETTINGS', 'SCHOOL', '', 'Memperbarui jam masuk, jam pulang, dan toleransi keterlambatan.');
  return {ok:true, message:'Pengaturan sekolah berhasil disimpan.', settings:values};
}

function listDutyRoster(token) {
  const actor = requireRole_(token, ['ADMIN']);
  const teachers = rowsAsObjects_('USERS').filter(u =>
    String(u.role) === 'GURU' && String(u.status) === 'AKTIF'
  );
  const teacherById = {};
  teachers.forEach(u => teacherById[String(u.user_id)] = {
    id: String(u.user_id),
    username: String(u.username),
    name: String(u.nama_lengkap)
  });

  const sh = dutyRosterSheet_();
  const values = sh.getDataRange().getValues();
  const assignments = values.length < 2 ? [] : values.slice(1).map((r, i) => {
    const teacher = teacherById[String(r[2])] || null;
    return {
      id: String(r[0] || ''),
      weekday: String(r[1] || ''),
      weekdayLabel: DUTY_WEEKDAY_LABELS[String(r[1] || '')] || '',
      teacherId: String(r[2] || ''),
      teacherName: String(r[3] || (teacher ? teacher.name : '')),
      status: String(r[4] || ''),
      activeTeacher: !!teacher
    };
  }).filter(x => x.id && DUTY_WEEKDAYS.includes(x.weekday) && x.status === 'AKTIF')
    .sort((a,b) => DUTY_WEEKDAYS.indexOf(a.weekday) - DUTY_WEEKDAYS.indexOf(b.weekday) || a.teacherName.localeCompare(b.teacherName, 'id'));

  return {ok:true, weekdays:DUTY_WEEKDAYS.map(day => ({value:day,label:DUTY_WEEKDAY_LABELS[day]})), teachers:Object.keys(teacherById).map(id => teacherById[id]), assignments:assignments};
}

function saveDutyRoster(token, input) {
  const actor = requireRole_(token, ['ADMIN']);
  const data = input || {};
  const id = String(data.id || '').trim();
  const weekday = String(data.weekday || '').trim().toUpperCase();
  const teacherId = String(data.teacher_id || '').trim();
  if (!DUTY_WEEKDAYS.includes(weekday)) throw new Error('Hari piket harus Senin sampai Jumat.');
  if (!teacherId) throw new Error('Guru harus dipilih.');

  const teacher = rowsAsObjects_('USERS').find(u =>
    String(u.user_id) === teacherId && String(u.role) === 'GURU' && String(u.status) === 'AKTIF'
  );
  if (!teacher) throw new Error('Akun guru tidak ditemukan atau tidak aktif.');

  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  let rosterId = id;
  try {
    const sh = dutyRosterSheet_();
    const values = sh.getDataRange().getValues();
    let targetRow = -1;
    for (let i = 1; i < values.length; i++) {
      const rowId = String(values[i][0] || '');
      const rowDay = String(values[i][1] || '');
      const rowTeacher = String(values[i][2] || '');
      const rowStatus = String(values[i][4] || '');
      if (id && rowId === id) targetRow = i + 1;
      if (rowDay === weekday && rowTeacher === teacherId && rowStatus === 'AKTIF' && rowId !== id) {
        throw new Error('Guru tersebut sudah terdaftar pada hari itu.');
      }
    }
    const now = new Date();
    if (id) {
      if (targetRow < 2) throw new Error('Jadwal piket tidak ditemukan.');
      const createdAt = values[targetRow - 1][5] || now;
      sh.getRange(targetRow, 1, 1, DUTY_ROSTER_HEADERS.length).setValues([[
        id, weekday, teacherId, String(teacher.nama_lengkap), 'AKTIF', createdAt, now
      ]]);
    } else {
      rosterId = Utilities.getUuid();
      sh.appendRow([rosterId, weekday, teacherId, String(teacher.nama_lengkap), 'AKTIF', now, now]);
    }
  } finally {
    lock.releaseLock();
  }
  logAudit_(actor, id ? 'UPDATE_DUTY_ROSTER' : 'ADD_DUTY_ROSTER', 'DUTY_ROSTER', rosterId, String(teacher.username), 'Mengatur guru piket hari ' + DUTY_WEEKDAY_LABELS[weekday] + '.');
  return {ok:true, message:'Jadwal guru piket berhasil disimpan.'};
}

function deleteDutyRoster(token, rosterId) {
  const actor = requireRole_(token, ['ADMIN']);
  const id = String(rosterId || '').trim();
  if (!id) throw new Error('Identitas jadwal tidak valid.');
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  let removed = null;
  try {
    const sh = dutyRosterSheet_();
    const values = sh.getDataRange().getValues();
    for (let i = 1; i < values.length; i++) {
      if (String(values[i][0]) === id) {
        removed = {row:i + 1, day:String(values[i][1]), name:String(values[i][3]), username:String(values[i][2])};
        sh.deleteRow(i + 1);
        break;
      }
    }
  } finally {
    lock.releaseLock();
  }
  if (!removed) throw new Error('Jadwal piket tidak ditemukan.');
  logAudit_(actor, 'DELETE_DUTY_ROSTER', 'DUTY_ROSTER', id, removed.username, 'Menghapus jadwal guru piket hari ' + (DUTY_WEEKDAY_LABELS[removed.day] || removed.day) + ' (' + removed.name + ').');
  return {ok:true, message:'Jadwal guru piket berhasil dihapus.'};
}

/** Memeriksa apakah guru bertugas pada tanggal lokal Spreadsheet; ADMIN selalu diizinkan. */
function checkTeacherDuty(token, dateIso) {
  const auth = requireAuth_(token);
  const dateText = String(dateIso || '').trim();
  if (!/^\d{4}-\d{2}-\d{2}$/.test(dateText)) throw new Error('Tanggal tidak valid.');
  const parts = dateText.split('-').map(Number);
  const date = new Date(Date.UTC(parts[0], parts[1] - 1, parts[2], 12, 0, 0));
  if (date.getUTCFullYear() !== parts[0] || date.getUTCMonth() !== parts[1] - 1 || date.getUTCDate() !== parts[2]) {
    throw new Error('Tanggal tidak valid.');
  }
  if (auth.user.role === 'ADMIN') return {ok:true, allowed:true, reason:'ADMIN', date:dateText};
  if (auth.user.role !== 'GURU') return {ok:true, allowed:false, reason:'ROLE_NOT_ALLOWED', date:dateText};
  const weekdayIndex = date.getUTCDay();
  const weekday = ['SUNDAY','MONDAY','TUESDAY','WEDNESDAY','THURSDAY','FRIDAY','SATURDAY'][weekdayIndex];
  if (!DUTY_WEEKDAYS.includes(weekday)) return {ok:true, allowed:false, reason:'NOT_A_SCHOOL_DAY', date:dateText};
  const sh = dutyRosterSheet_();
  const values = sh.getDataRange().getValues();
  const assigned = values.slice(1).some(r =>
    String(r[1]) === weekday && String(r[2]) === auth.user.id && String(r[4]) === 'AKTIF'
  );
  return {ok:true, allowed:assigned, reason:assigned ? 'ON_DUTY' : 'NOT_ON_DUTY', date:dateText, weekday:weekday};
}
