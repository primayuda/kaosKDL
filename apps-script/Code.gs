const SHEET_NAME = 'Orders';
const HEADERS = ['Timestamp', 'Order ID', 'Nama', 'WhatsApp', 'Email', 'Alamat',
                 'Kota', 'Provinsi', 'Kode Pos',
                 'Bahan', 'Desain', 'Ukuran', 'Jumlah', 'Catatan', 'Status'];
const BAHAN = ['Katun', 'Jersey'];
const SIZES = ['XS', 'S', 'M', 'L', 'XL', 'XXL', 'XXXL', 'XXXXL'];

/** Run once from the editor to create the Orders sheet with headers. */
function setup() {
  getSheet_();
}

function doGet() {
  return json_({ result: 'ok', message: 'Kaos order endpoint is running.' });
}

function doPost(e) {
  const p = (e && e.parameter) || {};

  // Honeypot filled in: pretend success so bots don't retry.
  if (p.website) return json_({ result: 'success', orderId: 'ORD-0' });

  const error = validate_(p);
  if (error) return json_({ result: 'error', error: error });

  const lock = LockService.getScriptLock();
  if (!lock.tryLock(10000)) {
    return json_({ result: 'error', error: 'Server sedang sibuk, silakan coba lagi.' });
  }

  try {
    const sheet = getSheet_();
    const now = new Date();
    const orderId = 'ORD-' + Utilities.formatDate(now, 'Asia/Jakarta', 'yyyyMMdd-HHmmss')
                    + '-' + Math.random().toString(36).slice(2, 5).toUpperCase();

    // Values keyed by the column header, so the order of columns in the sheet doesn't matter.
    const order = {
      'Timestamp': now,
      'Order ID': orderId,
      'Nama': text_(p.nama),
      'WhatsApp': "'" + String(p.whatsapp).trim(), // keep leading 0 / +62 as text
      'Email': text_(p.email),
      'Alamat': text_(p.alamat),
      'Kota': text_(p.kota),
      'Provinsi': text_(p.provinsi),
      'Kode Pos': "'" + String(p.kodepos).trim(), // keep as text
      'Bahan': p.bahan,
      'Desain': text_(p.desain),
      'Ukuran': p.size,
      'Jumlah': parseInt(p.jumlah, 10),
      'Catatan': text_(p.catatan),
      'Status': 'Baru'
    };

    const headerRow = sheet.getRange(1, 1, 1, Math.max(sheet.getLastColumn(), 1)).getValues()[0];
    const unknown = Object.keys(order).filter(h => headerRow.indexOf(h) === -1);
    if (unknown.length) {
      throw new Error('Kolom tidak ditemukan di sheet: ' + unknown.join(', '));
    }
    sheet.appendRow(headerRow.map(h => (h in order ? order[h] : '')));

    return json_({ result: 'success', orderId: orderId });
  } catch (err) {
    return json_({ result: 'error', error: err.message });
  } finally {
    lock.releaseLock();
  }
}

function validate_(p) {
  if (!p.nama || !String(p.nama).trim()) return 'Nama wajib diisi.';
  if (!/^(\+62|62|0)8[0-9]{7,12}$/.test(String(p.whatsapp || '').trim())) return 'No. WhatsApp tidak valid.';
  if (!p.alamat || !String(p.alamat).trim()) return 'Alamat (jalan) wajib diisi.';
  if (!p.kota || !String(p.kota).trim()) return 'Kota / Kabupaten wajib diisi.';
  if (!p.provinsi || !String(p.provinsi).trim()) return 'Provinsi wajib dipilih.';
  if (!/^[0-9]{5}$/.test(String(p.kodepos || '').trim())) return 'Kode pos harus 5 digit.';
  if (BAHAN.indexOf(p.bahan) === -1) return 'Bahan tidak valid.';
  if (!p.desain) return 'Desain wajib dipilih.';
  if (SIZES.indexOf(p.size) === -1) return 'Ukuran tidak valid.';
  const qty = parseInt(p.jumlah, 10);
  if (!(qty >= 1 && qty <= 100)) return 'Jumlah harus 1 - 100.';
  return null;
}

// Trim, cap length, and neutralise spreadsheet formula injection (=, +, -, @).
function text_(v) {
  const s = String(v || '').trim().slice(0, 500);
  return /^[=+\-@]/.test(s) ? "'" + s : s;
}

function getSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(SHEET_NAME);
  if (!sheet) sheet = ss.insertSheet(SHEET_NAME);
  if (sheet.getLastRow() === 0) {
    sheet.appendRow(HEADERS);
    sheet.getRange(1, 1, 1, HEADERS.length).setFontWeight('bold');
    sheet.setFrozenRows(1);
  }
  return sheet;
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}
