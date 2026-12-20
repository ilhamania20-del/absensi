/**
 * Skema inti harus sama dengan Spreadsheet aplikasi lama.
 * File ini sengaja tidak menyediakan fungsi pembuatan database otomatis.
 */
const DB_SHEETS = {
  USERS: ['user_id','username','password_salt','password_hash','nama_lengkap','role','kelas_akses','status','created_at','last_login'],
  SESSIONS: ['session_id','user_id','token_hash','created_at','expires_at','revoked'],
  LOGIN_LOG: ['timestamp','username','success','reason'],
  AUDIT_LOG: ['timestamp','actor_user_id','actor_username','actor_name','action','target_type','target_id','target_username','details']
};

function getDb_() {
  const id = String(PropertiesService.getScriptProperties().getProperty('SPREADSHEET_ID') || '').trim();
  if (!id) {
    throw new Error('Script Property SPREADSHEET_ID belum diatur. Demi keamanan, aplikasi baru tidak akan membuat Spreadsheet pengganti secara otomatis.');
  }
  try {
    return SpreadsheetApp.openById(id);
  } catch (err) {
    throw new Error('Spreadsheet lama tidak dapat dibuka. Periksa kembali SPREADSHEET_ID dan izin akses project baru.');
  }
}

function sheet_(name) {
  if (!Object.prototype.hasOwnProperty.call(DB_SHEETS, name)) {
    throw new Error('Nama sheet tidak diizinkan: ' + name);
  }
  const sh = getDb_().getSheetByName(name);
  if (!sh) throw new Error('Sheet ' + name + ' tidak ditemukan pada Spreadsheet lama.');
  return sh;
}

function assertSheetHeader_(sheetName) {
  const sh = sheet_(sheetName);
  const expected = DB_SHEETS[sheetName];
  if (sh.getLastColumn() < expected.length) {
    throw new Error('Struktur kolom sheet ' + sheetName + ' tidak lengkap.');
  }
  const actual = sh.getRange(1, 1, 1, expected.length).getDisplayValues()[0];
  if (actual.join('|') !== expected.join('|')) {
    throw new Error('Header sheet ' + sheetName + ' tidak cocok. Hentikan proses; jangan ubah header secara manual.');
  }
  return sh;
}

function rowsAsObjects_(sheetName) {
  const sh = assertSheetHeader_(sheetName);
  const values = sh.getDataRange().getValues();
  if (values.length < 2) return [];
  const headers = values[0];
  return values.slice(1).filter(row => row.some(value => value !== '')).map(row => {
    const item = {};
    headers.forEach((header, index) => item[header] = row[index]);
    return item;
  });
}

function appendObject_(sheetName, obj) {
  const sh = assertSheetHeader_(sheetName);
  const headers = DB_SHEETS[sheetName];
  sh.appendRow(headers.map(header => obj[header] === undefined ? '' : obj[header]));
}
