/**
 * KHUSUS PENCARIAN DARI APLIKASI
 * Dipakai oleh HTML untuk mencari sasaran di:
 * UPLOAD_ASIK, UPLOAD_ASIK2, dan HB0
 */
function doGet(e) {
  try {
    const aksi = e.parameter.aksi || '';
    const callback = e.parameter.callback || '';

    if (aksi === 'CARI_ASIK_SASARAN') {
      const ss = SpreadsheetApp.openById('1Qk1gSCl1HtnkdwL-gp-oLj2gjNKlJSDVo2-8besr0hk');

      const hasil = cariSasaranDariASIK_(ss, {
        nama: e.parameter.nama || '',
        ortu: e.parameter.ortu || '',
        desa: e.parameter.desa || '',
        tanggalLahir: e.parameter.tanggalLahir || ''
      });

      return jsonp_({
        ok: true,
        total: hasil.length,
        hasil: hasil
      }, callback);
    }

    return jsonp_({
      ok: false,
      message: 'Aksi tidak dikenal'
    }, callback);

  } catch (err) {
    return jsonp_({
      ok: false,
      message: err.message
    }, e.parameter.callback || '');
  }
}


/**
 * [DITAMBAHKAN] Kolom yang harus tetap berupa TEKS di sheet.
 * NIK 16 digit akan dibulatkan Google Sheets jika dianggap angka
 * (7314070201800001 menjadi 7314070201800000).
 */
const KOLOM_TEKS_BACKUP_ = ['NIK_Ibu'];

/**
 * [DITAMBAHKAN] Kolom yang tidak boleh ditimpa dengan kosong oleh backup
 * jika di aplikasi nilainya masih kosong (isi yang sudah ada di sheet dipertahankan).
 * Lat_Rumah dan Lng_Rumah (koordinat rumah sasaran) dimasukkan agar titik di sheet tidak terhapus.
 */
const KOLOM_JANGAN_KOSONGKAN_ = ['NIK_Ibu', 'Lat_Rumah', 'Lng_Rumah'];


function prosesSheetBackup_(ss, namaSheet, dataSheet) {
  const sheet = getOrCreateSheet_(ss, namaSheet);
  const header = dataSheet.header;
  const keyName = dataSheet.key;
  const rows = dataSheet.rows || [];

  const preserveColumns = dataSheet.preserveColumns || [
    'Hash_Data',
    'Perlu_Sync_Firestore',
    'Terakhir_Sync_Firestore',
    'Sumber_Update'
  ];

  siapkanHeader_(sheet, header);

  const values = sheet.getDataRange().getValues();
  const existingHeader = values[0] || [];
  const keyIndex = existingHeader.indexOf(keyName);

  if (keyIndex === -1) {
    throw new Error('Kolom kunci tidak ditemukan: ' + keyName);
  }

  const mapRow = {};
  for (let i = 1; i < values.length; i++) {
    const key = values[i][keyIndex];
    if (key) mapRow[String(key)] = i + 1;
  }

  rows.forEach(obj => {
    const key = obj[keyName];
    if (!key) return;

    const rowTarget = mapRow[String(key)];

    if (rowTarget) {
      existingHeader.forEach((h, idx) => {
        if (preserveColumns.includes(h)) return;
        if (!Object.prototype.hasOwnProperty.call(obj, h)) return;

        // [DITAMBAHKAN] jangan menimpa isi sheet dengan kosong untuk kolom tertentu
        if (KOLOM_JANGAN_KOSONGKAN_.includes(h) && !String(obj[h] ?? '').trim()) return;

        // [DITAMBAHKAN] lewati sel yang isinya sudah sama (mempercepat backup dan menghemat waktu eksekusi)
        if (String(values[rowTarget - 1][idx] ?? '') === String(obj[h] ?? '')) return;

        const sel = sheet.getRange(rowTarget, idx + 1);
        // [DITAMBAHKAN] kolom teks diformat '@' sebelum ditulis
        if (KOLOM_TEKS_BACKUP_.includes(h)) sel.setNumberFormat('@');
        sel.setValue(obj[h] ?? '');
      });

    } else {
      const rowData = existingHeader.map(h => obj[h] ?? '');
      // [DIGANTI] sebelumnya: sheet.appendRow(rowData);
      tambahBarisBackup_(sheet, existingHeader, rowData);
    }
  });
}


/**
 * [DITAMBAHKAN] Pengganti sheet.appendRow(): sama-sama menambah baris di bawah data,
 * tetapi kolom teks diformat '@' dulu sebelum nilainya ditulis.
 */
function tambahBarisBackup_(sheet, header, rowData) {
  const baris = sheet.getLastRow() + 1;
  if (baris > sheet.getMaxRows()) sheet.insertRowsAfter(sheet.getMaxRows(), 1);

  header.forEach((h, i) => {
    if (KOLOM_TEKS_BACKUP_.includes(h)) sheet.getRange(baris, i + 1).setNumberFormat('@');
  });

  sheet.getRange(baris, 1, 1, header.length).setValues([rowData]);
}


/**
 * PENCARIAN SASARAN DARI 3 SHEET
 */
function cariSasaranDariASIK_(ss, filter) {
  const sumberSheet = ['UPLOAD_ASIK', 'UPLOAD_ASIK2', 'HB0'];
  const hasilMap = {};

  const fNama = bersihCari_(filter.nama);
  const fOrtu = bersihCari_(filter.ortu);
  const fDesa = bersihCari_(filter.desa);
  const fLahir = formatTanggalCari_(filter.tanggalLahir);

  sumberSheet.forEach(namaSheet => {
    const sheet = ss.getSheetByName(namaSheet);
    if (!sheet || sheet.getLastRow() < 2) return;

    const values = sheet.getDataRange().getValues();
    const headers = values[0].map(h => String(h || '').trim());

    for (let i = 1; i < values.length; i++) {
      const obj = buatObjDariRow_(headers, values[i]);

      const nama = ambilField_(obj, ['Nama Anak', 'Nama_Anak', 'NAMA', 'Nama']);
      const ortu = ambilField_(obj, ['Nama Orang Tua', 'Nama_Orang_Tua', 'ORTU', 'Nama Ortu']);
      const desa = ambilField_(obj, ['Kelurahan atau Desa', 'Kelurahan_atau_Desa', 'DESA', 'Desa']);
      const lahir = formatTanggalCari_(
        ambilField_(obj, ['Tanggal Lahir Anak', 'Tanggal_Lahir_Anak', 'TGL_LAHIR', 'Tanggal Lahir'])
      );

      if (fNama && !bersihCari_(nama).includes(fNama)) continue;
      if (fOrtu && !bersihCari_(ortu).includes(fOrtu)) continue;
      if (fDesa && !bersihCari_(desa).includes(fDesa)) continue;
      if (fLahir && lahir !== fLahir) continue;

      const idAsik = ambilField_(obj, ['ID_ASIK', 'ID']);
      const idHb0 = ambilField_(obj, ['ID_HB0']);
      const nik = ambilField_(obj, ['NIK Anak', 'NIK_Anak']);

      const key =
        idAsik ||
        nik ||
        idHb0 ||
        (bersihCari_(nama) + '|' + lahir + '|' + bersihCari_(ortu));

      if (!key) continue;

      const dataBaru = normalisasiHasilASIK_(obj, namaSheet);

      if (!hasilMap[key]) {
        hasilMap[key] = dataBaru;
      } else {
        hasilMap[key] = gabungHasilASIK_(hasilMap[key], dataBaru);
      }
    }
  });

  return Object.values(hasilMap).slice(0, 20);
}


function normalisasiHasilASIK_(obj, sumber) {
  return {
    SUMBER_ASIK: sumber,
    ID_ASIK: ambilField_(obj, ['ID_ASIK', 'ID']),
    ID_HB0: ambilField_(obj, ['ID_HB0']),
    NIK_Anak: ambilField_(obj, ['NIK Anak', 'NIK_Anak']),

    Nama_Anak: ambilField_(obj, ['Nama Anak', 'Nama_Anak', 'NAMA', 'Nama']),
    Nama_Orang_Tua: ambilField_(obj, ['Nama Orang Tua', 'Nama_Orang_Tua', 'ORTU', 'Nama Ortu']),
    Tanggal_Lahir_Anak: formatTanggalCari_(
      ambilField_(obj, ['Tanggal Lahir Anak', 'Tanggal_Lahir_Anak', 'TGL_LAHIR', 'Tanggal Lahir'])
    ),
    Jenis_Kelamin_Anak: ambilField_(obj, ['Jenis Kelamin Anak', 'Jenis_Kelamin_Anak', 'JK']),
    Kelurahan_atau_Desa: normalisasiDesaCari_(
      ambilField_(obj, ['Kelurahan atau Desa', 'Kelurahan_atau_Desa', 'DESA', 'Desa'])
    ),
    Pos_Imunisasi_BCG_1: ambilField_(obj, ['Pos Imunisasi BCG 1', 'Pos_Imunisasi_BCG_1', 'POSYANDU', 'Posyandu']),
    No__HP: ambilField_(obj, ['No. HP', 'No__HP', 'No_HP', 'NO_HP']),
    No_Buku: ambilField_(obj, ['No_Buku', 'No Buku', 'NO_BUKU']),

    RIWAYAT: buatRiwayatASIK_(obj)
  };
}


function gabungHasilASIK_(lama, baru) {
  Object.keys(baru).forEach(k => {
    if (k === 'RIWAYAT') return;
    if (!lama[k] && baru[k]) lama[k] = baru[k];
  });

  const riwayatMap = {};

  (lama.RIWAYAT || []).forEach(r => {
    riwayatMap[r.TANGGAL + '|' + r.VAKSIN] = r;
  });

  (baru.RIWAYAT || []).forEach(r => {
    riwayatMap[r.TANGGAL + '|' + r.VAKSIN] = r;
  });

  lama.RIWAYAT = Object.values(riwayatMap);

  const sumberLama = String(lama.SUMBER_ASIK || '');
  const sumberBaru = String(baru.SUMBER_ASIK || '');

  if (sumberBaru && !sumberLama.includes(sumberBaru)) {
    lama.SUMBER_ASIK = sumberLama
      ? sumberLama + ' + ' + sumberBaru
      : sumberBaru;
  }

  return lama;
}


function buatRiwayatASIK_(obj) {
  const map = {
    HB0: 'Tanggal Imunisasi HB0',
    BCG: 'Tanggal Imunisasi BCG 1',
    OPV1: 'Tanggal Imunisasi POLIO 1',
    OPV2: 'Tanggal Imunisasi POLIO 2',
    OPV3: 'Tanggal Imunisasi POLIO 3',
    OPV4: 'Tanggal Imunisasi POLIO 4',
    DPT1: 'Tanggal Imunisasi DPT-Hb-Hib 1',
    DPT2: 'Tanggal Imunisasi DPT-Hb-Hib 2',
    DPT3: 'Tanggal Imunisasi DPT-Hb-Hib 3',
    // [DITAMBAHKAN] Heksavalen: di sheet ASIK judulnya "Tanggal HEKSAVALEN n" (tanpa kata "Imunisasi")
    HEXA1: 'Tanggal HEKSAVALEN 1',
    HEXA2: 'Tanggal HEKSAVALEN 2',
    HEXA3: 'Tanggal HEKSAVALEN 3',
    IPV1: 'Tanggal Imunisasi IPV 1',
    IPV2: 'Tanggal Imunisasi IPV 2',
    ROTA1: 'Tanggal Imunisasi ROTA 1',
    ROTA2: 'Tanggal Imunisasi ROTA 2',
    ROTA3: 'Tanggal Imunisasi ROTA 3',
    PCV1: 'Tanggal Imunisasi PCV 1',
    PCV2: 'Tanggal Imunisasi PCV 2',
    MR1: 'Tanggal Imunisasi MR 1',
    PCV3: 'Tanggal Imunisasi PCV 3',
    DPT4: 'Tanggal Imunisasi DPT-Hb-Hib 4',
    MR2: 'Tanggal Imunisasi MR 2'
  };

  const out = [];

  Object.keys(map).forEach(vaksin => {
    const tgl = formatTanggalCari_(obj[map[vaksin]]);

    if (tgl) {
      out.push({
        TANGGAL: tgl,
        VAKSIN: vaksin
      });
    }
  });

  return out;
}


/**
 * HELPER UMUM
 */
function getOrCreateSheet_(ss, nama) {
  return ss.getSheetByName(nama) || ss.insertSheet(nama);
}


function siapkanHeader_(sheet, header) {
  if (sheet.getLastRow() === 0) {
    sheet.getRange(1, 1, 1, header.length).setValues([header]);
    sheet.setFrozenRows(1);
    sheet.getRange(1, 1, 1, header.length).setFontWeight('bold');
    return;
  }

  const existing = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];

  header.forEach(h => {
    if (!existing.includes(h)) {
      sheet.getRange(1, sheet.getLastColumn() + 1).setValue(h);
    }
  });
}


function buatObjDariRow_(headers, row) {
  const obj = {};

  headers.forEach((h, i) => {
    if (h) obj[h] = row[i];
  });

  return obj;
}


function ambilField_(obj, daftar) {
  for (const k of daftar) {
    if (
      obj[k] !== undefined &&
      obj[k] !== null &&
      String(obj[k]).trim() !== ''
    ) {
      return obj[k];
    }
  }

  return '';
}


function bersihCari_(v) {
  return String(v || '')
    .toLowerCase()
    .replace(/[^a-z0-9]/g, '');
}


function formatTanggalCari_(v) {
  if (!v) return '';

  if (v instanceof Date) {
    return Utilities.formatDate(v, Session.getScriptTimeZone(), 'yyyy-MM-dd');
  }

  const s = String(v).trim();
  if (!s) return '';

  if (/^\d{4}-\d{2}-\d{2}/.test(s)) {
    return s.slice(0, 10);
  }

  const m = s.match(/^(\d{1,2})[\/\-](\d{1,2})[\/\-](\d{4})$/);
  if (m) {
    return (
      m[3] +
      '-' +
      String(m[2]).padStart(2, '0') +
      '-' +
      String(m[1]).padStart(2, '0')
    );
  }

  return s;
}


function normalisasiDesaCari_(v) {
  const s = String(v || '').trim().toUpperCase();

  const map = {
    BATULAPPA: 'BATU LAPPA',
    'BATU LAPPA': 'BATU LAPPA',
    CIROE: 'CIRO-CIROE',
    CIROCIROE: 'CIRO-CIROE',
    'CIRO-CIROE': 'CIRO-CIROE'
  };

  return map[s] || s;
}


function json_(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}


function jsonp_(obj, callback) {
  const text = callback
    ? callback + '(' + JSON.stringify(obj) + ')'
    : JSON.stringify(obj);

  return ContentService
    .createTextOutput(text)
    .setMimeType(ContentService.MimeType.JAVASCRIPT);
}