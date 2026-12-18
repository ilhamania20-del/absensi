const DB_SHEETS = {
  USERS: ['user_id','username','password_salt','password_hash','nama_lengkap','role','kelas_akses','status','created_at','last_login'],
  SESSIONS: ['session_id','user_id','token_hash','created_at','expires_at','revoked'],
  LOGIN_LOG: ['timestamp','username','success','reason'],
  AUDIT_LOG: ['timestamp','actor_user_id','actor_username','actor_name','action','target_type','target_id','target_username','details']
};

function getDb_() {
  const props = PropertiesService.getScriptProperties();
  let id = props.getProperty('SPREADSHEET_ID');
  if (!id) {
    const ss = SpreadsheetApp.create('ABSENSI SISWA - Database');
    id = ss.getId();
    props.setProperty('SPREADSHEET_ID', id);
  }
  return SpreadsheetApp.openById(id);
}

function initializeDatabase_() {
  const ss = getDb_();
  Object.keys(DB_SHEETS).forEach(name => {
    let sh = ss.getSheetByName(name);
    if (!sh) sh = ss.insertSheet(name);
    const headers = DB_SHEETS[name];
    if (sh.getLastRow() === 0) {
      sh.getRange(1, 1, 1, headers.length).setValues([headers]);
      sh.setFrozenRows(1);
    } else {
      const current = sh.getRange(1, 1, 1, headers.length).getValues()[0];
      if (current.join('|') !== headers.join('|')) {
        throw new Error('Header sheet ' + name + ' tidak sesuai. Jangan mengubah header secara manual.');
      }
    }
  });
  return ss;
}

function sheet_(name) {
  const sh = getDb_().getSheetByName(name);
  if (!sh) throw new Error('Database belum diinisialisasi. Jalankan initializeDatabase_ dari Apps Script Editor.');
  return sh;
}

function rowsAsObjects_(sheetName) {
  const sh = sheet_(sheetName);
  const values = sh.getDataRange().getValues();
  if (values.length < 2) return [];
  const headers = values[0];
  return values.slice(1).filter(row => row.some(v => v !== '')).map(row => {
    const obj = {};
    headers.forEach((h, i) => obj[h] = row[i]);
    return obj;
  });
}

function appendObject_(sheetName, obj) {
  const sh = sheet_(sheetName);
  const headers = DB_SHEETS[sheetName];
  sh.appendRow(headers.map(h => obj[h] === undefined ? '' : obj[h]));
}
