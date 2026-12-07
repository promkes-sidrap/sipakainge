/**
 * CEK VAKSIN BELUM DIINPUT DI ASIK
 * ---------------------------------------------------------------
 * Sumber data (nama sheet harus persis):
 *   Imunisasi_YA  = data aplikasi SIPAKAINGE
 *   asik_bayi     = data kohort bayi (ASIK)
 *   asik_baduta   = data kohort baduta (ASIK)
 *
 * Hasil (dikosongkan lalu diisi ulang setiap kali dijalankan):
 *   hasil_belum_asik        = anak ditemukan di ASIK, tetapi ada vaksin yang belum diinput
 *   hasil_tidak_ditemukan   = anak di SIPAKAINGE yang tidak ditemukan di ASIK (cek manual)
 *
 * Cara pakai: Extensions > Apps Script > tempel kode ini > Simpan > muat ulang
 * Google Sheet > menu "Cek ASIK" > "Jalankan pengecekan".
 *
 * Kolom dicari berdasarkan NAMA HEADER (bukan urutan), jadi urutan kolom boleh berubah.
 * Header yang dipakai: Nama Anak, Tanggal Lahir Anak, Nama Orang Tua, Kelurahan atau Desa,
 * Pos Imunisasi BCG 1, dan "Tanggal Imunisasi <vaksin>" (HB0, BCG 1, POLIO 1-4, dst).
 * Khusus Heksavalen, header di ASIK adalah "Tanggal HEKSAVALEN 1/2/3" (tanpa kata "Imunisasi"),
 * sedangkan di sheet aplikasi "Tanggal Imunisasi HEKSAVALEN 1/2/3". Keduanya dikenali.
 */

// ===================== PENGATURAN =====================
var SHEET_APP    = 'Imunisasi_YA';
var SHEET_BAYI   = 'UPLOAD_ASIK';
var SHEET_BADUTA = 'UPLOAD_ASIK2';
var SHEET_HASIL  = 'hasil_belum_asik';
var SHEET_NF     = 'hasil_tidak_ditemukan';

// Urutan tanggal untuk tanggal yang tersimpan sebagai TEKS di sheet SIPAKAINGE
// (mis. "7/17/2026"). 'MDY' = bulan/hari/tahun, 'DMY' = hari/bulan/tahun.
var URUTAN_TEKS_APP = 'MDY';

// Batas kemiripan nama (0-1) bila nama tidak persis sama tetapi tanggal lahir sama.
var BATAS_NAMA_MIRIP = 0.85;

// Daftar vaksin: [akhiran header "Tanggal Imunisasi ...", kode singkat]
var VAKSIN = [
  ['HB0', 'HB0'], ['BCG 1', 'BCG'],
  ['POLIO 1', 'OPV1'], ['POLIO 2', 'OPV2'], ['POLIO 3', 'OPV3'], ['POLIO 4', 'OPV4'],
  ['DPT-Hb-Hib 1', 'DPT1'], ['DPT-Hb-Hib 2', 'DPT2'], ['DPT-Hb-Hib 3', 'DPT3'], ['DPT-Hb-Hib 4', 'DPT4'],
  ['HEKSAVALEN 1', 'HEXA1'], ['HEKSAVALEN 2', 'HEXA2'], ['HEKSAVALEN 3', 'HEXA3'],   // [DITAMBAHKAN]
  ['IPV 1', 'IPV1'], ['IPV 2', 'IPV2'],
  ['ROTA 1', 'ROTA1'], ['ROTA 2', 'ROTA2'], ['ROTA 3', 'ROTA3'],
  ['PCV 1', 'PCV1'], ['PCV 2', 'PCV2'], ['PCV 3', 'PCV3'],
  ['MR 1', 'MR1'], ['MR 2', 'MR2']
];

// ===================== MENU =====================
function menuCekAsik() {
  SpreadsheetApp.getUi()
    .createMenu('Cek ASIK')
    .addItem('Jalankan pengecekan', 'jalankanCekAsik')
    .addToUi();
}

// ===================== UTAMA =====================
function jalankanCekAsik() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var tz = ss.getSpreadsheetTimeZone();
  var hariIni = kunciTanggal(new Date(), tz);

  var shApp = ambilSheet_(ss, SHEET_APP);
  var shBayi = ambilSheet_(ss, SHEET_BAYI);
  var shBaduta = ambilSheet_(ss, SHEET_BADUTA);

  // ---- 1. Bangun data ASIK (gabungan bayi + baduta) ----
  var asik = {};          // "nk|kunciLahir" -> {tgl:{kode:kunci}, pos:"..."}
  var indexLahir = {};    // kunciLahir -> [nk, ...]
  [shBayi, shBaduta].forEach(function (sh) { muatAsik_(sh, tz, asik, indexLahir); });

  // ---- 2. Baca data aplikasi ----
  var dataApp = sh_values_(shApp);
  var h = petaHeader_(dataApp[0]);
  var cNama = wajib_(h, 'Nama Anak', SHEET_APP);
  var cLahir = wajib_(h, 'Tanggal Lahir Anak', SHEET_APP);
  var cDesa = h['Kelurahan atau Desa'];
  var cOrtu = h['Nama Orang Tua'];
  var cPos = h['Pos Imunisasi BCG 1'];
  var cRefApp = h['Vaksin_Belum_ASIK'];
  var kolVak = kolomVaksin_(h);

  var hasil = [], tidakKetemu = [];

  for (var i = 1; i < dataApp.length; i++) {
    var row = dataApp[i];
    var nama = String(row[cNama] || '').trim();
    if (!nama) continue;
    var lahir = parseTanggal_(row[cLahir], tz, URUTAN_TEKS_APP);
    if (!lahir) continue;
    var nk = kunciNama_(nama);

    var cocok = cariAnak_(nk, lahir, asik, indexLahir);   // {key, dob, tag} atau null
    var punya = cocok ? asik[cocok.key].tgl : {};
    var dobAsli = cocok ? cocok.dob : lahir;
    var preferTukar = cocok && cocok.tag.indexOf('tertukar') >= 0;

    var kurang = [], catatan = [];
    kolVak.forEach(function (v) {
      var raw = row[v.col];
      if (raw === '' || raw === null || raw === undefined) return;
      if (cocok && punya[v.kode]) return;                 // sudah ada di ASIK
      var p = parseTanggalDetail_(raw, tz, URUTAN_TEKS_APP);
      if (!p) return;
      var cand = [p.k];
      if (p.dariDate) {                                   // sel Date: mungkin hari/bulan tertukar
        var t = tukar_(p.k);
        if (t && t !== p.k) cand = preferTukar ? [t, p.k] : [p.k, t];
      }
      var valid = cand.filter(function (x) { return x >= dobAsli && x <= hariIni; });
      var pilih;
      if (valid.length) pilih = valid[0];
      else { pilih = cand[0]; catatan.push('tgl ' + v.kode + ' tidak wajar'); }
      kurang.push({ kode: v.kode, urut: v.urut, k: pilih });
    });
    if (!kurang.length) continue;

    kurang.sort(function (a, b) { return a.urut - b.urut; });
    var terbaru = Math.max.apply(null, kurang.map(function (x) { return x.k; }));
    var pos = '';
    if (cPos !== undefined && String(row[cPos] || '').trim()) pos = String(row[cPos]).trim();
    else if (cocok && asik[cocok.key].pos) pos = asik[cocok.key].pos;
    else if (cDesa !== undefined) pos = '(tidak ada pos) ' + String(row[cDesa] || '').trim();

    var item = {
      nama: nama, lahir: dobAsli, pos: pos,
      ortu: (cOrtu !== undefined) ? String(row[cOrtu] || '').trim() : '',
      vaksin: kurang.map(function (x) { return x.kode; }).join(', '),
      tgl: terbaru, catatan: catatan
    };
    if (cocok) {
      if (cocok.tag !== 'exact') item.catatan.unshift('Cocok via ' + cocok.tag);
      hasil.push(item);
    } else {
      var ref = (cRefApp !== undefined && row[cRefApp]) ? String(row[cRefApp]) : '-';
      item.catatan.unshift('Tidak ditemukan di ASIK. Kolom Vaksin_Belum_ASIK di aplikasi: ' + ref);
      if (lahir > hariIni) item.catatan.push('tgl lahir di aplikasi tidak wajar');
      tidakKetemu.push(item);
    }
  }

  // ---- 3. Tulis hasil (kosongkan dulu) ----
  var urut = function (a, b) {
    return a.pos < b.pos ? -1 : a.pos > b.pos ? 1 :
      a.nama.toLowerCase() < b.nama.toLowerCase() ? -1 : a.nama.toLowerCase() > b.nama.toLowerCase() ? 1 : 0;
  };
  hasil.sort(urut); tidakKetemu.sort(urut);
  tulis_(ss, SHEET_HASIL, hasil);
  tulis_(ss, SHEET_NF, tidakKetemu);

  var totalDosis = hasil.reduce(function (s, x) { return s + x.vaksin.split(', ').length; }, 0);
  var pesan = 'Selesai.\n' + hasil.length + ' anak (' + totalDosis + ' dosis) belum diinput di ASIK.\n' +
    tidakKetemu.length + ' anak tidak ditemukan di ASIK (lihat sheet ' + SHEET_NF + ').';
  ss.toast(pesan.replace(/\n/g, ' '), 'Cek ASIK', 10);
  try { SpreadsheetApp.getUi().alert(pesan); } catch (e) {}
}

// ===================== ASIK =====================
function muatAsik_(sh, tz, asik, indexLahir) {
  var d = sh_values_(sh);
  var h = petaHeader_(d[0]);
  var cNama = wajib_(h, 'Nama Anak', sh.getName());
  var cLahir = wajib_(h, 'Tanggal Lahir Anak', sh.getName());
  var kolVak = kolomVaksin_(h);
  var posCols = [];
  Object.keys(h).forEach(function (k) { if (k.indexOf('Pos Imunisasi') === 0) posCols.push(h[k]); });

  for (var i = 1; i < d.length; i++) {
    var row = d[i];
    var nama = String(row[cNama] || '').trim();
    if (!nama) continue;
    var lahir = parseTanggal_(row[cLahir], tz, 'YMD');
    if (!lahir) continue;
    var nk = kunciNama_(nama);
    var key = nk + '|' + lahir;
    if (!asik[key]) {
      asik[key] = { tgl: {}, pos: '' };
      (indexLahir[lahir] = indexLahir[lahir] || []).push(nk);
    }
    var rec = asik[key];
    kolVak.forEach(function (v) {
      var raw = row[v.col];
      if (raw === '' || raw === null || raw === undefined) return;
      var k = parseTanggal_(raw, tz, 'YMD');
      if (k) rec.tgl[v.kode] = k;
    });
    if (!rec.pos) {
      for (var j = 0; j < posCols.length; j++) {
        var p = String(row[posCols[j]] || '').trim();
        if (p && p.toUpperCase().indexOf('SISTEM') < 0) { rec.pos = p; break; }
      }
    }
  }
}

function cariAnak_(nk, lahir, asik, indexLahir) {
  if (asik[nk + '|' + lahir]) return { key: nk + '|' + lahir, dob: lahir, tag: 'exact' };
  var t = tukar_(lahir);
  if (t && asik[nk + '|' + t]) return { key: nk + '|' + t, dob: t, tag: 'tgl lahir tertukar' };
  var opsi = [[lahir, 'nama mirip'], [t, 'nama mirip + tgl lahir tertukar']];
  for (var i = 0; i < opsi.length; i++) {
    var dd = opsi[i][0];
    if (!dd || !indexLahir[dd]) continue;
    var best = null, bestSkor = 0;
    indexLahir[dd].forEach(function (n2) {
      var s = kemiripan_(nk, n2);
      if (s > bestSkor) { bestSkor = s; best = n2; }
    });
    if (best && bestSkor >= BATAS_NAMA_MIRIP) return { key: best + '|' + dd, dob: dd, tag: opsi[i][1] };
  }
  return null;
}

// ===================== OUTPUT =====================
function tulis_(ss, nama, data) {
  var sh = ss.getSheetByName(nama) || ss.insertSheet(nama);
  var f = sh.getFilter(); if (f) f.remove();
  sh.clear();                                   // kosongkan isi + format
  var header = ['No', 'Nama', 'Tanggal Lahir', 'Nama Orang Tua', 'Posyandu', 'Vaksin Belum ASIK', 'Tanggal Pemberian', 'Catatan'];
  sh.getRange(1, 1, 1, header.length).setValues([header])
    .setFontWeight('bold').setBackground('#1F4E78').setFontColor('#FFFFFF')
    .setHorizontalAlignment('center');
  if (data.length) {
    var out = data.map(function (x, i) {
      return [i + 1, x.nama, dariKunci_(x.lahir), x.ortu, x.pos, x.vaksin, dariKunci_(x.tgl), x.catatan.join('; ')];
    });
    sh.getRange(2, 1, out.length, header.length).setValues(out);
    sh.getRange(2, 3, out.length, 1).setNumberFormat('dd/mm/yyyy').setHorizontalAlignment('center');
    sh.getRange(2, 7, out.length, 1).setNumberFormat('dd/mm/yyyy').setHorizontalAlignment('center');
    sh.getRange(2, 6, out.length, 1).setWrap(true);
    sh.getRange(2, 8, out.length, 1).setWrap(true);
    sh.getRange(1, 1, out.length + 1, header.length).createFilter();
  }
  sh.setFrozenRows(1);
  var lebar = [40, 230, 100, 200, 190, 260, 120, 320];
  lebar.forEach(function (w, i) { sh.setColumnWidth(i + 1, w); });
}

// ===================== UTIL =====================
function ambilSheet_(ss, nama) {
  var sh = ss.getSheetByName(nama);
  if (!sh) throw new Error('Sheet "' + nama + '" tidak ditemukan. Periksa nama sheet.');
  return sh;
}
function sh_values_(sh) {
  var v = sh.getDataRange().getValues();
  if (v.length < 1) throw new Error('Sheet "' + sh.getName() + '" kosong.');
  return v;
}
function petaHeader_(baris) {
  var m = {};
  baris.forEach(function (x, i) { var k = String(x).trim(); if (k && m[k] === undefined) m[k] = i; });
  return m;
}
function wajib_(h, nama, sheet) {
  if (h[nama] === undefined) throw new Error('Header "' + nama + '" tidak ada di sheet "' + sheet + '".');
  return h[nama];
}
// [DIGANTI] Mencoba "Tanggal Imunisasi <vaksin>" lebih dulu; jika tidak ada, "Tanggal <vaksin>"
// (dipakai ASIK untuk Heksavalen). Vaksin lain tidak terpengaruh.
function kolomVaksin_(h) {
  var r = [];
  VAKSIN.forEach(function (v, i) {
    var c = h['Tanggal Imunisasi ' + v[0]];
    if (c === undefined) c = h['Tanggal ' + v[0]];
    if (c !== undefined) r.push({ col: c, kode: v[1], urut: i });
  });
  return r;
}

// Nama -> kunci: huruf kecil, tanpa tanda baca/spasi, nomor di awal/akhir nama dibuang
function kunciNama_(s) {
  s = String(s).toLowerCase().replace(/[^a-z0-9 ]/g, ' ').replace(/\s+/g, ' ').trim();
  s = s.replace(/^\d+\s+/, '').replace(/\s+\d+$/, '');
  return s.replace(/ /g, '');
}

// Tanggal -> angka yyyymmdd
function kunciTanggal(d, tz) {
  return parseInt(Utilities.formatDate(d, tz, 'yyyyMMdd'), 10);
}
// Tanggal dari sel Date. Zona waktu bisa berbeda antara spreadsheet dan proyek Apps Script,
// sehingga tanggal bisa bergeser 1 hari. Pilih zona waktu yang membuat jamnya tepat 00:00.
function kunciDariSel_(v, tz) {
  var kandidat = [tz, Session.getScriptTimeZone(), 'UTC'];
  for (var i = 0; i < kandidat.length; i++) {
    if (Utilities.formatDate(v, kandidat[i], 'HH:mm') === '00:00') return kunciTanggal(v, kandidat[i]);
  }
  return kunciTanggal(new Date(v.getTime() + 12 * 3600 * 1000), tz);   // cadangan: bulatkan ke tengah hari
}
function parseTanggal_(v, tz, urutan) {
  var p = parseTanggalDetail_(v, tz, urutan);
  return p ? p.k : null;
}
function parseTanggalDetail_(v, tz, urutan) {
  if (v instanceof Date) return isNaN(v.getTime()) ? null : { k: kunciDariSel_(v, tz), dariDate: true };
  if (typeof v !== 'string') return null;
  v = v.trim();
  var m = v.match(/^(\d{4})-(\d{2})-(\d{2})/);
  if (m) return { k: +m[1] * 10000 + +m[2] * 100 + +m[3], dariDate: false };
  m = v.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/);
  if (m) {
    var a = +m[1], b = +m[2], th = +m[3];
    var bulan = (urutan === 'DMY') ? b : a, hari = (urutan === 'DMY') ? a : b;
    return { k: th * 10000 + bulan * 100 + hari, dariDate: false };
  }
  return null;
}
// Tukar hari <-> bulan (hanya jika hari <= 12)
function tukar_(k) {
  var y = Math.floor(k / 10000), m = Math.floor(k / 100) % 100, d = k % 100;
  if (d > 12 || d === m) return null;
  return y * 10000 + d * 100 + m;
}
// Angka serial tanggal Google Sheets (hari sejak 30-12-1899). Tidak terpengaruh zona waktu.
function dariKunci_(k) {
  var y = Math.floor(k / 10000), m = Math.floor(k / 100) % 100, d = k % 100;
  return Math.round(Date.UTC(y, m - 1, d) / 86400000) + 25569;
}
// Kemiripan 0-1 berdasarkan jarak Levenshtein
function kemiripan_(a, b) {
  if (a === b) return 1;
  var n = a.length, m = b.length;
  if (!n || !m) return 0;
  var prev = [], cur = [], i, j;
  for (j = 0; j <= m; j++) prev[j] = j;
  for (i = 1; i <= n; i++) {
    cur[0] = i;
    for (j = 1; j <= m; j++) {
      cur[j] = Math.min(prev[j] + 1, cur[j - 1] + 1, prev[j - 1] + (a[i - 1] === b[j - 1] ? 0 : 1));
    }
    var t = prev; prev = cur; cur = t;
  }
  return 1 - prev[m] / Math.max(n, m);
}