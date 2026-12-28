// Pencatat pemain Lab Otak. Tempel di Google Sheet: Ekstensi > Apps Script.
// teks dari pemain tidak boleh dibaca sebagai rumus
function aman(v) {
  var t = String(v == null ? '' : v).slice(0, 60);
  return /^[=+\-@]/.test(t) ? "'" + t : t;
}

function sidik(teks) {
  return 'h' + Utilities.base64Encode(Utilities.computeDigest(
    Utilities.DigestAlgorithm.SHA_256, teks, Utilities.Charset.UTF_8));
}

// Nama baru langsung didaftarkan. Nama lama hanya diterima dengan PIN yang sama.
// Lupa PIN? Hapus baris nama itu di tab "Pemain".
function cekPin(ss, nama, pin) {
  var key = String(nama || '').trim().replace(/\s+/g, ' ').toLowerCase().slice(0, 16);
  if (!key || !/^\d{4}$/.test(String(pin))) return { ok: false, pesan: 'Isi nama dan PIN 4 angka.' };
  var cache = CacheService.getScriptCache(), kunciSalah = 'salah:' + key;
  var salah = Number(cache.get(kunciSalah) || 0);
  if (salah >= 5) return { ok: false, pesan: 'Terlalu sering salah. Coba lagi 10 menit lagi.' };
  var sh = ss.getSheetByName('Pemain') || ss.insertSheet('Pemain');
  if (sh.getLastRow() === 0) {
    sh.appendRow(['Nama', 'Sidik PIN', 'Terdaftar']);
    sh.setFrozenRows(1);
  }
  var rows = sh.getDataRange().getValues();
  for (var i = 1; i < rows.length; i++) {
    if (String(rows[i][0]).replace(/^'/, '') === key) {
      if (rows[i][1] === sidik(key + ':' + pin)) return { ok: true };
      cache.put(kunciSalah, String(salah + 1), 600);
      return { ok: false, pesan: 'Nama ini sudah dipakai. PIN tidak cocok.' };
    }
  }
  sh.appendRow([aman(key), sidik(key + ':' + pin), new Date()]);
  return { ok: true };
}

function doPost(e) {
  var d = JSON.parse(e.postData.contents);
  var lock = LockService.getScriptLock();
  lock.waitLock(10000);
  var hasil;
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    hasil = cekPin(ss, d.nama, d.pin);
    if (hasil.ok && d.aksi !== 'cek') {
      var sh = ss.getSheetByName('Log') || ss.insertSheet('Log');
      if (sh.getLastRow() === 0) {
        sh.appendRow(['Waktu', 'Nama', 'Kegiatan', 'Permainan', 'Level', 'Skor', 'Ketepatan (%)', 'Durasi (detik)']);
        sh.setFrozenRows(1);
      }
      sh.appendRow([new Date(), aman(d.nama), aman(d.kegiatan), aman(d.permainan), aman(d.level),
        aman(d.skor), aman(d.ketepatan), aman(d.durasi)]);
    }
  } finally {
    lock.releaseLock();
  }
  return ContentService.createTextOutput(JSON.stringify(hasil)).setMimeType(ContentService.MimeType.JSON);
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
