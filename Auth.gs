const SESSION_HOURS = 4;
const PASSWORD_ITERATIONS = 60000;

function setupInitialAdmin_() {
  // Jalankan HANYA secara manual dari Apps Script Editor oleh pemilik project.
  // Fungsi berakhiran underscore tidak dapat dipanggil melalui google.script.run.
  const props = PropertiesService.getScriptProperties();
  if (props.getProperty('BOOTSTRAP_COMPLETE') === 'true') {
    throw new Error('Setup ADMIN pertama sudah pernah dilakukan.');
  }

  const ownerEmail = String(props.getProperty('OWNER_EMAIL') || '').trim().toLowerCase();
  const runnerEmail = String(Session.getEffectiveUser().getEmail() || '').trim().toLowerCase();
  if (!ownerEmail || !runnerEmail || ownerEmail !== runnerEmail) {
    throw new Error('Hanya pemilik aplikasi yang emailnya cocok dengan Script Property OWNER_EMAIL yang boleh menjalankan setup.');
  }

  const username = String(props.getProperty('BOOTSTRAP_USERNAME') || '').trim().toLowerCase();
  const password = String(props.getProperty('BOOTSTRAP_PASSWORD') || '');
  if (!/^[a-z0-9._-]{4,30}$/.test(username)) throw new Error('BOOTSTRAP_USERNAME harus 4-30 karakter: huruf kecil, angka, titik, garis bawah, atau tanda hubung.');
  if (password.length < 12) throw new Error('BOOTSTRAP_PASSWORD minimal 12 karakter.');

  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const ss = initializeDatabase_();
    const users = rowsAsObjects_('USERS');
    if (users.some(u => String(u.role) === 'ADMIN')) throw new Error('Akun ADMIN sudah ada. Setup dibatalkan.');
    const salt = Utilities.getUuid() + Utilities.getUuid();
    const hash = passwordHash_(password, salt);
    appendObject_('USERS', {
      user_id: Utilities.getUuid(),
      username: username,
      password_salt: salt,
      password_hash: hash,
      nama_lengkap: 'Administrator',
      role: 'ADMIN',
      kelas_akses: '*',
      status: 'AKTIF',
      created_at: new Date(),
      last_login: ''
    });
    props.setProperty('BOOTSTRAP_COMPLETE', 'true');
    props.deleteProperty('BOOTSTRAP_USERNAME');
    props.deleteProperty('BOOTSTRAP_PASSWORD');
    Logger.log('Setup selesai. Database: ' + ss.getUrl());
    return 'ADMIN pertama berhasil dibuat. Kredensial bootstrap telah dihapus dari Script Properties.';
  } finally {
    lock.releaseLock();
  }
}

function login(username, password) {
  const name = String(username || '').trim().toLowerCase();
  const pass = String(password || '');
  if (!name || !pass || name.length > 80 || pass.length > 256) {
    return { ok: false, message: 'Username atau password tidak valid.' };
  }

  const cache = CacheService.getScriptCache();
  const key = 'login_fail_' + digestHex_(name);
  const attempts = Number(cache.get(key) || 0);
  if (attempts >= 8) return { ok: false, message: 'Terlalu banyak percobaan. Coba lagi dalam beberapa menit.' };

  const user = rowsAsObjects_('USERS').find(u => String(u.username).toLowerCase() === name);
  if (!user || String(user.status) !== 'AKTIF') {
    cache.put(key, String(attempts + 1), 600);
    logLogin_(name, false, 'invalid_credentials_or_inactive');
    return { ok: false, message: 'Username atau password salah, atau akun tidak aktif.' };
  }

  const candidate = passwordHash_(pass, String(user.password_salt));
  if (!constantTimeEqual_(candidate, String(user.password_hash))) {
    cache.put(key, String(attempts + 1), 600);
    logLogin_(name, false, 'invalid_credentials');
    return { ok: false, message: 'Username atau password salah, atau akun tidak aktif.' };
  }

  cache.remove(key);
  const token = Utilities.getUuid() + '.' + Utilities.getUuid() + '.' + Utilities.getUuid();
  const now = new Date();
  const expires = new Date(now.getTime() + SESSION_HOURS * 60 * 60 * 1000);
  const userId = String(user.user_id);
  appendObject_('SESSIONS', {
    session_id: Utilities.getUuid(),
    user_id: userId,
    token_hash: digestHex_(token),
    created_at: now,
    expires_at: expires,
    revoked: false
  });
  updateUserLastLogin_(userId, now);
  logLogin_(name, true, 'success');
  if (String(user.role) === 'ADMIN') {
    logAudit_({id:userId, username:name, name:String(user.nama_lengkap)}, 'ADMIN_LOGIN', 'ADMIN', userId, name, 'Administrator berhasil login.');
  }
  return {
    ok: true,
    token: token,
    expiresAt: expires.toISOString(),
    user: { id: userId, username: name, name: String(user.nama_lengkap), role: String(user.role) }
  };
}

function logout(token) {
  const session = findSession_(token);
  if (session) {
    try {
      const actor = requireAuth_(token).user;
      if (actor.role === 'ADMIN') logAudit_(actor, 'ADMIN_LOGOUT', 'ADMIN', actor.id, actor.username, 'Administrator melakukan logout.');
    } catch (err) {
      console.error('Gagal mencatat logout ADMIN: ' + err.message);
    }
    const sh = sheet_('SESSIONS');
    sh.getRange(session.row, 6).setValue(true);
  }
  return { ok: true };
}

/** Mencatat setiap kali ADMIN membuka halaman Dashboard. */
function logAdminDashboardAccess(token) {
  const actor = requireRole_(token, ['ADMIN']);
  logAudit_(actor, 'OPEN_ADMIN_DASHBOARD', 'ADMIN', actor.id, actor.username, 'Administrator membuka Dashboard.');
  return {ok:true};
}

function getCurrentUser(token) {
  const auth = requireAuth_(token);
  return { ok: true, user: auth.user };
}

function createTeacher(token, input) {
  const actor = requireRole_(token, ['ADMIN']);
  const data = input || {};
  const username = String(data.username || '').trim().toLowerCase();
  const password = String(data.password || '');
  const fullName = String(data.nama_lengkap || '').trim();
  const classes = String(data.kelas_akses || '').trim();
  if (!classes) throw new Error('Kelas yang boleh diakses wajib diisi. Pisahkan beberapa kelas dengan koma.');
  if (!/^[a-z0-9._-]{4,30}$/.test(username)) throw new Error('Username harus 4-30 karakter dan hanya berisi huruf kecil, angka, titik, _ atau -.');
  if (password.length < 12) throw new Error('Password minimal 12 karakter.');
  if (!fullName || fullName.length > 100) throw new Error('Nama lengkap wajib diisi.');
  if (rowsAsObjects_('USERS').some(u => String(u.username).toLowerCase() === username)) throw new Error('Username sudah digunakan.');
  const salt = Utilities.getUuid() + Utilities.getUuid();
  const newUserId = Utilities.getUuid();
  appendObject_('USERS', {
    user_id: newUserId, username: username, password_salt: salt,
    password_hash: passwordHash_(password, salt), nama_lengkap: fullName,
    role: 'GURU', kelas_akses: classes, status: 'AKTIF',
    created_at: new Date(), last_login: ''
  });
  logAudit_(actor, 'CREATE_TEACHER', 'GURU', newUserId, username, 'Membuat akun guru; kelas akses: ' + classes);
  return { ok: true, message: 'Akun guru berhasil dibuat.' };
}

function setUserStatus(token, userId, status) {
  const actor = requireRole_(token, ['ADMIN']);
  if (!['AKTIF', 'NONAKTIF'].includes(String(status))) throw new Error('Status tidak valid.');
  const sh = sheet_('USERS');
  const values = sh.getDataRange().getValues();
  for (let i = 1; i < values.length; i++) {
    if (String(values[i][0]) === String(userId)) {
      if (String(values[i][5]) === 'ADMIN') throw new Error('Status ADMIN tidak dapat diubah melalui fitur ini.');
      sh.getRange(i + 1, 8).setValue(status);
      if (status === 'NONAKTIF') revokeUserSessions_(String(userId));
      logAudit_(actor, status === 'AKTIF' ? 'ACTIVATE_TEACHER' : 'DEACTIVATE_TEACHER', 'GURU', String(userId), String(values[i][1] || ''), 'Mengubah status akun menjadi ' + status);
      return { ok: true };
    }
  }
  throw new Error('Pengguna tidak ditemukan.');
}

function listUsers(token) {
  requireRole_(token, ['ADMIN']);
  const users = rowsAsObjects_('USERS');
  return {
    ok: true,
    users: users.map(u => ({
      id: String(u.user_id),
      username: String(u.username),
      name: String(u.nama_lengkap),
      role: String(u.role),
      classes: String(u.kelas_akses || ''),
      status: String(u.status),
      lastLogin: u.last_login ? new Date(u.last_login).toISOString() : ''
    }))
  };
}

/** Mengambil riwayat login untuk ADMIN. Maksimal 200 catatan terbaru. */
function listLoginActivity(token, filters) {
  requireRole_(token, ['ADMIN']);
  const f = filters || {};
  const query = String(f.username || '').trim().toLowerCase();
  const status = String(f.status || 'ALL').toUpperCase();
  if (!['ALL', 'SUCCESS', 'FAILED'].includes(status)) throw new Error('Filter status login tidak valid.');
  const logs = rowsAsObjects_('LOGIN_LOG');
  const items = logs.map(row => {
    const stamp = row.timestamp instanceof Date ? row.timestamp : new Date(row.timestamp);
    const success = row.success === true || String(row.success).toLowerCase() === 'true';
    return {
      timestamp: isNaN(stamp.getTime()) ? '' : stamp.toISOString(),
      username: String(row.username || ''),
      success: success,
      reason: String(row.reason || '')
    };
  }).filter(item => {
    if (!item.timestamp) return false;
    if (query && !item.username.toLowerCase().includes(query)) return false;
    if (status === 'SUCCESS' && !item.success) return false;
    if (status === 'FAILED' && item.success) return false;
    return true;
  }).sort((x, y) => new Date(y.timestamp).getTime() - new Date(x.timestamp).getTime()).slice(0, 200);
  return { ok: true, logs: items };
}


/** Riwayat tindakan ADMIN; hanya menampilkan 200 catatan terbaru. */
function listAuditActivity(token) {
  requireRole_(token, ['ADMIN']);
  const logs = rowsAsObjects_('AUDIT_LOG');
  const items = logs.map(row => {
    const stamp = row.timestamp instanceof Date ? row.timestamp : new Date(row.timestamp);
    return {
      timestamp: isNaN(stamp.getTime()) ? '' : stamp.toISOString(),
      actorUsername: String(row.actor_username || ''),
      actorName: String(row.actor_name || ''),
      action: String(row.action || ''),
      targetType: String(row.target_type || ''),
      targetId: String(row.target_id || ''),
      targetUsername: String(row.target_username || ''),
      details: String(row.details || '')
    };
  }).filter(item => item.timestamp)
    .sort((a,b) => new Date(b.timestamp).getTime() - new Date(a.timestamp).getTime())
    .slice(0, 200);
  return {ok:true, logs:items};
}

/** Menghapus catatan LOGIN_LOG sesuai filter. Hanya ADMIN; header sheet dipertahankan. */
function deleteLoginActivity(token, filters) {
  requireRole_(token, ['ADMIN']);
  const f = filters || {};
  const query = String(f.username || '').trim().toLowerCase();
  const status = String(f.status || 'ALL').toUpperCase();
  if (!['ALL', 'SUCCESS', 'FAILED'].includes(status)) throw new Error('Filter status login tidak valid.');
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const sh = sheet_('LOGIN_LOG');
    const values = sh.getDataRange().getValues();
    if (values.length <= 1) return {ok:true, deleted:0};
    const rowsToDelete = [];
    for (let i = 1; i < values.length; i++) {
      const username = String(values[i][1] || '').toLowerCase();
      const success = values[i][2] === true || String(values[i][2]).toLowerCase() === 'true';
      if (query && !username.includes(query)) continue;
      if (status === 'SUCCESS' && !success) continue;
      if (status === 'FAILED' && success) continue;
      rowsToDelete.push(i + 1);
    }
    for (let i = rowsToDelete.length - 1; i >= 0; i--) sh.deleteRow(rowsToDelete[i]);
    return {ok:true, deleted:rowsToDelete.length};
  } finally {
    lock.releaseLock();
  }
}

function requireAuth_(token) {
  if (!token || typeof token !== 'string' || token.length > 300) throw new Error('Sesi tidak valid. Silakan login kembali.');
  const hash = digestHex_(token);
  const sessions = rowsAsObjects_('SESSIONS');
  const session = sessions.find(s => String(s.token_hash) === hash && String(s.revoked) !== 'true');
  if (!session || new Date(session.expires_at).getTime() <= Date.now()) throw new Error('Sesi berakhir atau tidak valid. Silakan login kembali.');
  const user = rowsAsObjects_('USERS').find(u => String(u.user_id) === String(session.user_id) && String(u.status) === 'AKTIF');
  if (!user) throw new Error('Akun tidak aktif atau tidak ditemukan.');
  return { user: { id: String(user.user_id), username: String(user.username), name: String(user.nama_lengkap), role: String(user.role), classes: String(user.kelas_akses || '') }, session: session };
}

function requireRole_(token, allowedRoles) {
  const auth = requireAuth_(token);
  if (!allowedRoles.includes(auth.user.role)) throw new Error('Anda tidak memiliki hak akses untuk tindakan ini.');
  return auth.user;
}

function passwordHash_(password, salt) {
  // PBKDF2-HMAC-SHA256; byte array diproses di server Apps Script.
  const passwordBytes = Utilities.newBlob(String(password)).getBytes();
  const saltBytes = Utilities.newBlob(String(salt)).getBytes();
  const block = saltBytes.concat([0, 0, 0, 1]);
  let u = Utilities.computeHmacSha256Signature(block, passwordBytes);
  let t = u.slice();
  for (let i = 1; i < PASSWORD_ITERATIONS; i++) {
    u = Utilities.computeHmacSha256Signature(u, passwordBytes);
    for (let j = 0; j < t.length; j++) t[j] = (t[j] ^ u[j]);
  }
  return Utilities.base64Encode(t);
}

function digestHex_(value) {
  return Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, String(value), Utilities.Charset.UTF_8)
    .map(b => ('0' + ((b + 256) % 256).toString(16)).slice(-2)).join('');
}

function constantTimeEqual_(a, b) {
  if (a.length !== b.length) return false;
  let diff = 0;
  for (let i = 0; i < a.length; i++) diff |= a.charCodeAt(i) ^ b.charCodeAt(i);
  return diff === 0;
}

function findSession_(token) {
  if (!token) return null;
  const hash = digestHex_(token);
  const sh = sheet_('SESSIONS');
  const values = sh.getDataRange().getValues();
  for (let i = 1; i < values.length; i++) {
    if (String(values[i][2]) === hash) return { row: i + 1, values: values[i] };
  }
  return null;
}

function revokeUserSessions_(userId) {
  const sh = sheet_('SESSIONS');
  const values = sh.getDataRange().getValues();
  for (let i = 1; i < values.length; i++) {
    if (String(values[i][1]) === userId) sh.getRange(i + 1, 6).setValue(true);
  }
}

function updateUserLastLogin_(userId, date) {
  const sh = sheet_('USERS');
  const values = sh.getDataRange().getValues();
  for (let i = 1; i < values.length; i++) {
    if (String(values[i][0]) === userId) { sh.getRange(i + 1, 10).setValue(date); return; }
  }
}

function logLogin_(username, success, reason) {
  appendObject_('LOGIN_LOG', { timestamp: new Date(), username: username, success: success, reason: reason });
}

/** Mencatat tindakan penting ADMIN ke AUDIT_LOG tanpa menyimpan data rahasia. */
function logAudit_(actor, action, targetType, targetId, targetUsername, details) {
  try {
    appendObject_('AUDIT_LOG', {
      timestamp: new Date(),
      actor_user_id: String(actor && actor.id || ''),
      actor_username: String(actor && actor.username || ''),
      actor_name: String(actor && actor.name || ''),
      action: String(action || ''),
      target_type: String(targetType || ''),
      target_id: String(targetId || ''),
      target_username: String(targetUsername || ''),
      details: String(details || '')
    });
  } catch (err) {
    console.error('Gagal mencatat AUDIT_LOG: ' + err.message);
  }
}

/** Memperbarui identitas dan kelas akses akun GURU. ADMIN tidak dapat diubah di sini. */
function updateTeacher(token, userId, input) {
  const actor = requireRole_(token, ['ADMIN']);
  const id = String(userId || '').trim();
  const data = input || {};
  const name = String(data.nama_lengkap || '').trim();
  const username = String(data.username || '').trim().toLowerCase();
  const classes = String(data.kelas_akses || '').trim();
  if (!id) throw new Error('Identitas akun tidak valid.');
  if (!name || name.length > 100) throw new Error('Nama lengkap wajib diisi (maksimal 100 karakter).');
  if (!/^[a-z0-9._-]{4,30}$/.test(username)) throw new Error('Username harus 4-30 karakter dan hanya berisi huruf kecil, angka, titik, _ atau -.');
  if (!classes || classes.length > 300) throw new Error('Kelas akses wajib diisi (maksimal 300 karakter).');
  const sh = sheet_('USERS');
  const rows = rowsAsObjects_('USERS');
  const target = rows.find(u => String(u.user_id) === id);
  if (!target || String(target.role) !== 'GURU') throw new Error('Akun guru tidak ditemukan.');
  if (rows.some(u => String(u.user_id) !== id && String(u.username).toLowerCase() === username)) throw new Error('Username sudah digunakan akun lain.');
  const values = sh.getDataRange().getValues();
  const row = values.findIndex((r,i) => i > 0 && String(r[0]) === id) + 1;
  if (row < 2) throw new Error('Akun guru tidak ditemukan.');
  sh.getRange(row, 2).setValue(username);
  sh.getRange(row, 5).setValue(name);
  sh.getRange(row, 7).setValue(classes);
  logAudit_(actor, 'UPDATE_TEACHER', 'GURU', id, username, 'Memperbarui nama, username, atau kelas akses akun guru.');
  return {ok:true, message:'Data akun guru berhasil diperbarui.'};
}

/** Mengatur password baru dan mencabut seluruh sesi lama milik guru tersebut. */
function resetTeacherPassword(token, userId, newPassword) {
  const actor = requireRole_(token, ['ADMIN']);
  const id = String(userId || '').trim();
  const password = String(newPassword || '');
  if (!id) throw new Error('Identitas akun tidak valid.');
  if (password.length < 12 || password.length > 256) throw new Error('Password baru harus 12-256 karakter.');
  const sh = sheet_('USERS');
  const values = sh.getDataRange().getValues();
  let row = -1;
  for (let i = 1; i < values.length; i++) {
    if (String(values[i][0]) === id && String(values[i][5]) === 'GURU') { row = i + 1; break; }
  }
  if (row < 2) throw new Error('Akun guru tidak ditemukan.');
  const salt = Utilities.getUuid() + Utilities.getUuid();
  sh.getRange(row, 3).setValue(salt);
  sh.getRange(row, 4).setValue(passwordHash_(password, salt));
  revokeUserSessions_(id);
  logAudit_(actor, 'RESET_TEACHER_PASSWORD', 'GURU', id, String(values[row - 1][1] || ''), 'ADMIN mengatur ulang kata sandi; kata sandi tidak dicatat.');
  return {ok:true, message:'Password berhasil diatur ulang. Guru harus login kembali menggunakan password baru.'};
}


/** Menghapus sesi yang sudah dicabut atau kedaluwarsa. Sesi aktif yang masih berlaku dipertahankan. Hanya ADMIN. */
function deleteInactiveSessions(token) {
  const actor = requireRole_(token, ['ADMIN']);
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const sh = sheet_('SESSIONS');
    const values = sh.getDataRange().getValues();
    if (values.length <= 1) return {ok:true, deleted:0, message:'Tidak ada riwayat sesi yang perlu dibersihkan.'};

    const now = Date.now();
    const rowsToDelete = [];
    for (let i = 1; i < values.length; i++) {
      const revoked = values[i][5] === true || String(values[i][5]).toLowerCase() === 'true';
      const expiry = new Date(values[i][4]).getTime();
      const expired = Number.isFinite(expiry) && expiry <= now;
      if (revoked || expired) rowsToDelete.push(i + 1);
    }

    for (let i = rowsToDelete.length - 1; i >= 0; i--) {
      sh.deleteRow(rowsToDelete[i]);
    }

    if (rowsToDelete.length) {
      logAudit_(actor, 'DELETE_INACTIVE_SESSIONS', 'SESI', '', '', 'Menghapus ' + rowsToDelete.length + ' catatan sesi yang sudah dicabut atau kedaluwarsa.');
    }
    return {
      ok:true,
      deleted:rowsToDelete.length,
      message: rowsToDelete.length
        ? rowsToDelete.length + ' catatan sesi yang sudah berakhir berhasil dihapus. Sesi aktif tetap dipertahankan.'
        : 'Tidak ada sesi berakhir atau dicabut yang perlu dihapus.'
    };
  } finally {
    lock.releaseLock();
  }
}

/** Daftar sesi yang masih berlaku untuk pemantauan ADMIN. Token asli tidak pernah dikirim ke browser. */
function listActiveSessions(token) {
  requireRole_(token, ['ADMIN']);
  const users = rowsAsObjects_('USERS');
  const userMap = {};
  users.forEach(u => { userMap[String(u.user_id)] = u; });
  const now = Date.now();
  const sessions = rowsAsObjects_('SESSIONS');
  const items = sessions.map(s => {
    const user = userMap[String(s.user_id)];
    const created = s.created_at instanceof Date ? s.created_at : new Date(s.created_at);
    const expires = s.expires_at instanceof Date ? s.expires_at : new Date(s.expires_at);
    return {
      id: String(s.session_id || ''),
      userId: String(s.user_id || ''),
      username: user ? String(user.username || '') : '(akun tidak ditemukan)',
      name: user ? String(user.nama_lengkap || '') : '',
      role: user ? String(user.role || '') : '',
      status: user ? String(user.status || '') : '',
      createdAt: isNaN(created.getTime()) ? '' : created.toISOString(),
      expiresAt: isNaN(expires.getTime()) ? '' : expires.toISOString(),
      revoked: s.revoked === true || String(s.revoked).toLowerCase() === 'true'
    };
  }).filter(s => s.id && !s.revoked && s.expiresAt && new Date(s.expiresAt).getTime() > now && s.status === 'AKTIF')
    .sort((a,b) => new Date(b.createdAt).getTime() - new Date(a.createdAt).getTime());
  return {ok:true, sessions:items};
}

/** Mengakhiri satu sesi berdasarkan ID internal. Hanya ADMIN. */
function revokeLoginSession(token, sessionId) {
  const actor = requireRole_(token, ['ADMIN']);
  const id = String(sessionId || '').trim();
  if (!id) throw new Error('Identitas sesi tidak valid.');
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const sh = sheet_('SESSIONS');
    const values = sh.getDataRange().getValues();
    for (let i = 1; i < values.length; i++) {
      if (String(values[i][0]) === id) {
        if (values[i][5] === true || String(values[i][5]).toLowerCase() === 'true') {
          return {ok:true, message:'Sesi tersebut sudah berakhir.'};
        }
        sh.getRange(i + 1, 6).setValue(true);
        logAudit_(actor, 'REVOKE_LOGIN_SESSION', 'SESI', id, '', 'ADMIN mengakhiri satu sesi login.');
        return {ok:true, message:'Sesi berhasil diakhiri.'};
      }
    }
    throw new Error('Sesi tidak ditemukan.');
  } finally {
    lock.releaseLock();
  }
}

/** Mengakhiri seluruh sesi aktif milik satu akun GURU. */
function revokeAllTeacherSessions(token, userId) {
  const actor = requireRole_(token, ['ADMIN']);
  const id = String(userId || '').trim();
  const user = rowsAsObjects_('USERS').find(u => String(u.user_id) === id && String(u.role) === 'GURU');
  if (!user) throw new Error('Akun guru tidak ditemukan.');
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const sh = sheet_('SESSIONS');
    const values = sh.getDataRange().getValues();
    let count = 0;
    const now = Date.now();
    for (let i = 1; i < values.length; i++) {
      if (String(values[i][1]) !== id) continue;
      const expires = new Date(values[i][4]).getTime();
      const revoked = values[i][5] === true || String(values[i][5]).toLowerCase() === 'true';
      if (!revoked && expires > now) {
        sh.getRange(i + 1, 6).setValue(true);
        count++;
      }
    }
    if (count > 0) logAudit_(actor, 'REVOKE_ALL_TEACHER_SESSIONS', 'GURU', id, String(user.username || ''), 'ADMIN mengakhiri ' + count + ' sesi login.');
    return {ok:true, revoked:count, message:count + ' sesi berhasil diakhiri.'};
  } finally {
    lock.releaseLock();
  }
}


/** Menghapus permanen akun GURU tanpa menghapus riwayat login atau data sekolah. */
function deleteTeacher(token, userId) {
  const actor = requireRole_(token, ['ADMIN']);
  const id = String(userId || '').trim();
  if (!id) throw new Error('Identitas akun tidak valid.');
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const sh = sheet_('USERS');
    const values = sh.getDataRange().getValues();
    let row = -1;
    let username = '';
    for (let i = 1; i < values.length; i++) {
      if (String(values[i][0]) === id) {
        if (String(values[i][5]) !== 'GURU') {
          throw new Error('Hanya akun GURU yang dapat dihapus. Akun ADMIN dilindungi.');
        }
        row = i + 1;
        username = String(values[i][1] || '');
        break;
      }
    }
    if (row < 2) throw new Error('Akun guru tidak ditemukan atau sudah dihapus.');
    revokeUserSessions_(id);
    sh.deleteRow(row);
    logAudit_(actor, 'DELETE_TEACHER', 'GURU', id, username, 'Menghapus akun guru secara permanen. Riwayat login dan data siswa/absensi dipertahankan.');
    return {
      ok: true,
      message: 'Akun guru ' + username + ' berhasil dihapus. Riwayat login dan seluruh data siswa/absensi tetap dipertahankan.'
    };
  } finally {
    lock.releaseLock();
  }
}
