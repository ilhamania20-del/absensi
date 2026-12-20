function doGet() {
  return HtmlService.createTemplateFromFile('index')
    .evaluate()
    .setTitle('ABSENSI SISWA - SMA NEGERI 1 OGODEIDE')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

function include(filename) {
  return HtmlService.createHtmlOutputFromFile(filename).getContent();
}

function getAppConfig() {
  return {
    schoolName: 'SMA NEGERI 1 OGODEIDE',
    appName: 'ABSENSI SISWA',
    version: '2.0'
  };
}

/**
 * Pemeriksaan awal yang aman. Fungsi ini hanya membaca struktur database,
 * tidak membuat sheet, tidak mengubah header, dan tidak menghapus data.
 * Jalankan manual setelah Script Property SPREADSHEET_ID diisi.
 */
function checkDatabaseConnection() {
  const ss = getDb_();
  const required = Object.keys(DB_SHEETS);
  const report = required.map(name => {
    const sh = ss.getSheetByName(name);
    if (!sh) throw new Error('Sheet wajib tidak ditemukan: ' + name);
    const expected = DB_SHEETS[name];
    if (sh.getLastColumn() < expected.length) {
      throw new Error('Kolom pada sheet ' + name + ' tidak lengkap.');
    }
    const actual = sh.getRange(1, 1, 1, expected.length).getDisplayValues()[0];
    if (actual.join('|') !== expected.join('|')) {
      throw new Error('Header sheet ' + name + ' tidak sesuai. Tidak ada perubahan yang dilakukan.');
    }
    return { sheet: name, rows: Math.max(0, sh.getLastRow() - 1), status: 'OK' };
  });
  return {
    ok: true,
    spreadsheetName: ss.getName(),
    sheets: report,
    message: 'Koneksi dan struktur database lama berhasil diverifikasi. Tidak ada data yang diubah.'
  };
}
