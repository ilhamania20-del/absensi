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
    appName: 'ABSENSI SISWA'
  };
}
