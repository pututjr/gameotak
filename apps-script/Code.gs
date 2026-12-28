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

// Dibaca game: 5 total skor tertinggi per level (skor terbaik tiap permainan dijumlahkan per nama).
function doGet() {
  var sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Log');
  var rows = sh ? sh.getDataRange().getValues().slice(1) : [];
  var data = {};
  rows.forEach(function (r) {
    var nama = String(r[1]).replace(/^'/, ''), level = r[4], skor = Number(r[5]);
    if (r[2] !== 'Selesai' || !nama || !(skor > 0 && skor <= 4000)) return;
    var lv = data[level] || (data[level] = Object.create(null));
    var key = nama.toLowerCase();
    var p = lv[key] || (lv[key] = { nama: nama, best: {} });
    p.best[r[3]] = Math.max(p.best[r[3]] || 0, skor);
  });
  var hasil = {};
  Object.keys(data).forEach(function (level) {
    hasil[level] = Object.keys(data[level]).map(function (k) {
      var p = data[level][k];
      var total = Object.keys(p.best).reduce(function (a, g) { return a + p.best[g]; }, 0);
      return [p.nama, total];
    }).sort(function (a, b) { return b[1] - a[1]; }).slice(0, 5);
  });
  return ContentService.createTextOutput(JSON.stringify(hasil)).setMimeType(ContentService.MimeType.JSON);
}
