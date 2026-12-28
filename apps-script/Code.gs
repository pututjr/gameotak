// Pencatat pemain Lab Otak. Tempel di Google Sheet: Ekstensi > Apps Script.
function doPost(e) {
  var d = JSON.parse(e.postData.contents);
  var lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sh = ss.getSheetByName('Log') || ss.insertSheet('Log');
    if (sh.getLastRow() === 0) {
      sh.appendRow(['Waktu', 'Nama', 'Kegiatan', 'Permainan', 'Level', 'Skor', 'Ketepatan (%)', 'Durasi (detik)']);
      sh.setFrozenRows(1);
    }
    // teks dari pemain tidak boleh dibaca sebagai rumus
    var aman = function (v) {
      var t = String(v == null ? '' : v).slice(0, 60);
      return /^[=+\-@]/.test(t) ? "'" + t : t;
    };
    sh.appendRow([new Date(), aman(d.nama), aman(d.kegiatan), aman(d.permainan), aman(d.level),
      aman(d.skor), aman(d.ketepatan), aman(d.durasi)]);
  } finally {
    lock.releaseLock();
  }
  return ContentService.createTextOutput('ok');
}
