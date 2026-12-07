/***********************
 * KONFIGURASI FIRESTORE
 ***********************/
const FIRESTORE_CONFIG = {
  project_id: "sipakainge-1fa81",
  client_email: "firebase-adminsdk-fbsvc@sipakainge-1fa81.iam.gserviceaccount.com"
};

// Warna kuning = belum sync
const WARNA_PENDING = "#fff2cc";

// Collection utama aplikasi
const COLLECTION_REGISTER = "Data_Register";


/***********************
 * MENU GOOGLE SHEET
 ***********************/
function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu("🚀 SIPAKAINGE Pro")
    .addItem("Sync Ringan", "syncRingan")
    .addItem("Sync Semua Data / Batch Awal", "syncBatchFirestore")
    .addItem("Isi APP_ID Kosong", "isiAppIdKosong")
    .addToUi();
    menuCekAsik();
}


/***********************
 * OTOMATIS SAAT CELL DIEDIT
 ***********************/
function onEdit(e) {
  const sheet = e.source.getActiveSheet();
  if (sheet.getName() !== "DATABASE") return;

  const row = e.range.getRow();
  if (row === 1) return;

  const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
  const col = e.range.getColumn();
  const header = headers[col - 1];

  if (!header) return;

  if (["SYNC_NOTE", "LAST_SYNC"].includes(header)) return;

  e.range.setBackground(WARNA_PENDING);

  const idxStatus = headers.indexOf("SYNC_STATUS");
  if (idxStatus >= 0) {
    const statusCell = sheet.getRange(row, idxStatus + 1);
    const status = String(statusCell.getValue() || "").trim();

    if (!status) {
      statusCell.setValue("UPDATE");
    }
  }
}


/***********************
 * SYNC RINGAN HARIAN
 ***********************/
function syncRingan() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("DATABASE");

  const lastRow = sheet.getLastRow();
  const lastCol = sheet.getLastColumn();

  const range = sheet.getRange(1, 1, lastRow, lastCol);
  const data = range.getValues();
  const backgrounds = range.getBackgrounds();

  const headers = data[0];

  const idxAppId = headers.indexOf("APP_ID");
  const idxStatus = headers.indexOf("SYNC_STATUS");
  const idxNote = headers.indexOf("SYNC_NOTE");
  const idxLastSync = headers.indexOf("LAST_SYNC");

  if (idxAppId === -1) throw new Error("Kolom APP_ID tidak ditemukan.");
  if (idxStatus === -1) throw new Error("Kolom SYNC_STATUS tidak ditemukan.");

  const token = getAccessToken();

  let berhasil = 0;
  let gagal = 0;

  for (let r = 1; r < data.length; r++) {
    let appId = String(data[r][idxAppId] || "").trim();
    const status = String(data[r][idxStatus] || "").trim().toUpperCase();

    if (!status) continue;

    try {
      if (!appId && status !== "HAPUS") {
        appId = buatAppIdBaru();
        sheet.getRange(r + 1, idxAppId + 1).setValue(appId);
        data[r][idxAppId] = appId;
      }

      if (status === "BARU") {
        const record = buatRecord(headers, data[r]);
        kirimSatuBaris(appId, record, token);

        bersihkanBarisSetelahSukses(sheet, r + 1, lastCol, idxStatus, idxNote, idxLastSync);
        berhasil++;
      }

      else if (status === "UPDATE") {
        let adaSync = false;

        for (let c = 0; c < headers.length; c++) {
          if (backgrounds[r][c] !== WARNA_PENDING) continue;

          const header = headers[c];
          if (!header) continue;

          if (["SYNC_STATUS", "SYNC_NOTE", "LAST_SYNC"].includes(header)) continue;

          let value = data[r][c];

          if (value instanceof Date) {
            value = Utilities.formatDate(value, Session.getScriptTimeZone(), "yyyy-MM-dd");
          }

          const fieldName = bersihkanNamaField(header);

          updateOneFieldFirestore(COLLECTION_REGISTER, appId, fieldName, value, token);

          sheet.getRange(r + 1, c + 1).setBackground(null);
          adaSync = true;
          berhasil++;
        }

        if (adaSync) {
          bersihkanStatusBaris(sheet, r + 1, idxStatus, idxNote, idxLastSync);
        }
      }

      else if (status === "HAPUS") {
        if (!appId) throw new Error("APP_ID kosong, tidak bisa hapus.");

        deleteFromFirestore(COLLECTION_REGISTER, appId, token);

        bersihkanBarisSetelahSukses(sheet, r + 1, lastCol, idxStatus, idxNote, idxLastSync);
        berhasil++;
      }

    } catch (err) {
      gagal++;

      if (idxNote >= 0) {
        sheet.getRange(r + 1, idxNote + 1).setValue(err.message);
      }
    }
  }

  SpreadsheetApp.getUi().alert(
    "Sync ringan selesai.\nBerhasil: " + berhasil + "\nGagal: " + gagal
  );
}


/***********************
 * SYNC SEMUA DATA / BATCH AWAL
 ***********************/
function syncBatchFirestore() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("DATABASE");
  const data = sheet.getDataRange().getValues();
  const headers = data[0];

  const idxAppId = headers.indexOf("APP_ID");
  if (idxAppId === -1) throw new Error("Kolom APP_ID tidak ditemukan.");

  const token = getAccessToken();
  const projectId = FIRESTORE_CONFIG.project_id;

  const BATCH_SIZE = 300;
  let writes = [];
  let total = 0;
  let dilewati = 0;

  for (let i = 1; i < data.length; i++) {
    const row = data[i];

    const adaIsi = row.some(v => String(v || "").trim() !== "");
    if (!adaIsi) {
      dilewati++;
      continue;
    }

    let appId = String(row[idxAppId] || "").trim();

    if (!appId) {
      appId = buatAppIdBaru();
      row[idxAppId] = appId;
      sheet.getRange(i + 1, idxAppId + 1).setValue(appId);
    }

    const record = buatRecord(headers, row);
    const fields = ubahRecordKeFields(record);

    writes.push({
      update: {
        name: `projects/${projectId}/databases/(default)/documents/${COLLECTION_REGISTER}/${appId}`,
        fields: fields
      }
    });

    if (writes.length >= BATCH_SIZE) {
      kirimBatchFirestore(writes, token);
      total += writes.length;
      writes = [];
    }
  }

  if (writes.length > 0) {
    kirimBatchFirestore(writes, token);
    total += writes.length;
  }

  SpreadsheetApp.getUi().alert(
    "Sync batch selesai.\nTotal write: " + total + "\nDilewati: " + dilewati
  );
}


/***********************
 * ISI APP_ID KOSONG
 ***********************/
function isiAppIdKosong() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("DATABASE");
  const data = sheet.getDataRange().getValues();
  const headers = data[0];

  const idxAppId = headers.indexOf("APP_ID");
  if (idxAppId === -1) throw new Error("Kolom APP_ID tidak ditemukan.");

  const appIdRange = sheet.getRange(2, idxAppId + 1, data.length - 1, 1);
  const appIdValues = appIdRange.getValues();

  let jumlah = 0;

  for (let i = 1; i < data.length; i++) {
    const row = data[i];

    const adaIsi = row.some(v => String(v || "").trim() !== "");
    if (!adaIsi) continue;

    if (!String(row[idxAppId] || "").trim()) {
      const appId = buatAppIdBaru();
      appIdValues[i - 1][0] = appId;
      jumlah++;
    }
  }

  appIdRange.setValues(appIdValues);

  SpreadsheetApp.getUi().alert("APP_ID kosong berhasil diisi: " + jumlah);
}


/***********************
 * MEMBUAT APP_ID OTOMATIS
 ***********************/
function buatAppIdBaru() {
  const props = PropertiesService.getScriptProperties();

  const today = Utilities.formatDate(
    new Date(),
    Session.getScriptTimeZone(),
    "yyyyMMdd"
  );

  const key = "APP_ID_COUNTER_" + today;
  const lastNumber = Number(props.getProperty(key) || 0);
  const nextNumber = lastNumber + 1;

  props.setProperty(key, String(nextNumber));

  return "APP-" + today + "-" + String(nextNumber).padStart(6, "0");
}


/***********************
 * KIRIM 1 BARIS PENUH
 ***********************/
function kirimSatuBaris(appId, record, token) {
  sendToFirestore(COLLECTION_REGISTER, appId, record, token);
}


/***********************
 * KIRIM DATA KE FIRESTORE
 ***********************/
function sendToFirestore(collection, docId, data, token) {
  const url =
    `https://firestore.googleapis.com/v1/projects/${FIRESTORE_CONFIG.project_id}` +
    `/databases/(default)/documents/${collection}/${docId}`;

  const fields = ubahRecordKeFields(data);

  const options = {
    method: "patch",
    contentType: "application/json",
    headers: {
      Authorization: "Bearer " + token
    },
    payload: JSON.stringify({
      fields: fields
    }),
    muteHttpExceptions: true
  };

  const response = UrlFetchApp.fetch(url, options);

  if (response.getResponseCode() >= 300) {
    throw new Error(response.getContentText());
  }
}


/***********************
 * UPDATE 1 FIELD SAJA
 ***********************/
function updateOneFieldFirestore(collection, docId, fieldName, value, token) {
  const url =
    `https://firestore.googleapis.com/v1/projects/${FIRESTORE_CONFIG.project_id}` +
    `/databases/(default)/documents/${collection}/${docId}` +
    `?updateMask.fieldPaths=${encodeURIComponent(fieldName)}`;

  const payload = {
    fields: {}
  };

  payload.fields[fieldName] = {
    stringValue: String(value || "")
  };

  const options = {
    method: "patch",
    contentType: "application/json",
    headers: {
      Authorization: "Bearer " + token
    },
    payload: JSON.stringify(payload),
    muteHttpExceptions: true
  };

  const response = UrlFetchApp.fetch(url, options);

  if (response.getResponseCode() >= 300) {
    throw new Error(response.getContentText());
  }
}


/***********************
 * HAPUS DATA FIRESTORE
 ***********************/
function deleteFromFirestore(collection, docId, token) {
  const url =
    `https://firestore.googleapis.com/v1/projects/${FIRESTORE_CONFIG.project_id}` +
    `/databases/(default)/documents/${collection}/${docId}`;

  const options = {
    method: "delete",
    headers: {
      Authorization: "Bearer " + token
    },
    muteHttpExceptions: true
  };

  const response = UrlFetchApp.fetch(url, options);

  if (response.getResponseCode() >= 300 && response.getResponseCode() !== 404) {
    throw new Error(response.getContentText());
  }
}


/***********************
 * KIRIM BATCH FIRESTORE
 ***********************/
function kirimBatchFirestore(writes, token) {
  const url =
    `https://firestore.googleapis.com/v1/projects/${FIRESTORE_CONFIG.project_id}` +
    `/databases/(default)/documents:batchWrite`;

  const options = {
    method: "post",
    contentType: "application/json",
    headers: {
      Authorization: "Bearer " + token
    },
    payload: JSON.stringify({
      writes: writes
    }),
    muteHttpExceptions: true
  };

  const response = UrlFetchApp.fetch(url, options);

  if (response.getResponseCode() >= 300) {
    throw new Error(response.getContentText());
  }
}


/***********************
 * BUAT RECORD DARI BARIS SHEET
 ***********************/
function buatRecord(headers, row) {
  const record = {};

  headers.forEach((header, index) => {
    if (!header) return;

    // Kolom sistem tidak perlu dikirim ke Firestore
    if (["SYNC_STATUS", "SYNC_NOTE", "LAST_SYNC"].includes(header)) return;

    let val = row[index];

    if (val instanceof Date) {
      val = Utilities.formatDate(val, Session.getScriptTimeZone(), "yyyy-MM-dd");
    }

    const cleanHeader = bersihkanNamaField(header);
    record[cleanHeader] = val;
  });

  return record;
}


/***********************
 * UBAH RECORD KE FORMAT FIRESTORE
 ***********************/
function ubahRecordKeFields(record) {
  const fields = {};

  for (let key in record) {
    fields[key] = {
      stringValue: String(record[key] || "")
    };
  }

  return fields;
}


/***********************
 * BERSIHKAN NAMA FIELD
 ***********************/
function bersihkanNamaField(header) {
  return header.toString().replace(/[\.\s]/g, "_");
}


/***********************
 * BERSIHKAN BARIS SETELAH SUKSES
 ***********************/
function bersihkanBarisSetelahSukses(sheet, rowNumber, lastCol, idxStatus, idxNote, idxLastSync) {
  sheet.getRange(rowNumber, 1, 1, lastCol).setBackground(null);
  bersihkanStatusBaris(sheet, rowNumber, idxStatus, idxNote, idxLastSync);
}


/***********************
 * BERSIHKAN STATUS SETELAH SUKSES
 ***********************/
function bersihkanStatusBaris(sheet, rowNumber, idxStatus, idxNote, idxLastSync) {
  if (idxStatus >= 0) {
    sheet.getRange(rowNumber, idxStatus + 1).setValue("");
  }

  if (idxNote >= 0) {
    sheet.getRange(rowNumber, idxNote + 1).setValue("");
  }

  if (idxLastSync >= 0) {
    sheet.getRange(rowNumber, idxLastSync + 1).setValue(new Date());
  }
}


/***********************
 * ACCESS TOKEN FIREBASE
 ***********************/
function getAccessToken() {
  const privateKey = PropertiesService
    .getScriptProperties()
    .getProperty("FIREBASE_PRIVATE_KEY");

  if (!privateKey) {
    throw new Error("Private key belum disimpan di Script Properties.");
  }

  const header = JSON.stringify({
    alg: "RS256",
    typ: "JWT"
  });

  const now = Math.floor(Date.now() / 1000);

  const claimSet = JSON.stringify({
    iss: FIRESTORE_CONFIG.client_email,
    scope: "https://www.googleapis.com/auth/datastore",
    aud: "https://oauth2.googleapis.com/token",
    exp: now + 3600,
    iat: now
  });

  const toSign =
    Utilities.base64EncodeWebSafe(header).replace(/=+$/, "") +
    "." +
    Utilities.base64EncodeWebSafe(claimSet).replace(/=+$/, "");

  const signature = Utilities.computeRsaSha256Signature(toSign, privateKey);

  const jwt =
    toSign +
    "." +
    Utilities.base64EncodeWebSafe(signature).replace(/=+$/, "");

  const response = UrlFetchApp.fetch(
    "https://oauth2.googleapis.com/token",
    {
      method: "post",
      contentType: "application/x-www-form-urlencoded",
      payload: {
        grant_type: "urn:ietf:params:oauth:grant-type:jwt-bearer",
        assertion: jwt
      },
      muteHttpExceptions: true
    }
  );

  const result = JSON.parse(response.getContentText());

  if (!result.access_token) {
    throw new Error("Gagal ambil access token: " + response.getContentText());
  }

  return result.access_token;
}