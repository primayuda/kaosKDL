const SHEET_NAME = 'Orders';
const HEADERS = ['Timestamp', 'Order ID', 'Nama', 'WhatsApp', 'Email', 'Alamat',
                 'Kota', 'Provinsi', 'Kode Pos',
                 'Bahan', 'Desain', 'Ukuran', 'Jumlah',
                 'Harga Satuan', 'Subtotal', 'Ongkir', 'Kode Unik', 'Total Bayar',
                 'Catatan', 'Status'];
// Money columns. Added automatically to an existing sheet if missing (appended after the last column).
const MONEY_HEADERS = ['Harga Satuan', 'Subtotal', 'Ongkir', 'Kode Unik', 'Total Bayar'];
// Allowed materials and designs. Keep in sync with `designs` in index.html (format: "<id>. <name>").
const DESIGNS = {
  Katun:  ['1. Putih', '2. Biru'],
  Jersey: ['1. Merah', '2. Biru', '3. Orange', '4. Biru Muda', '5. Hijau']
};
// Prices (Rupiah). Keep in sync with PRICES / ONGKIR_* in index.html. The server always recalculates,
// so the amounts in the sheet never depend on what the browser sends.
const PRICES = { Katun: 130000, Jersey: 150000 };
const ONGKIR_JAWA = 20000;       // flat per order
const ONGKIR_LUAR_JAWA = 30000;  // flat per order
const PROVINSI_JAWA = ['DKI Jakarta', 'Jawa Barat', 'Jawa Tengah', 'Daerah Istimewa Yogyakarta', 'Jawa Timur', 'Banten'];
// "Kode unik": a random discount of 1..KODE_UNIK_MAX rupiah subtracted from each order's total so every
// unpaid order has its own exact amount, which makes bank transfers easy to match. Total Bayar =
// Subtotal + Ongkir - Kode Unik. An order counts as unpaid while its Status is UNPAID_STATUS; once you
// change the Status (e.g. to "Lunas"), that amount can be handed out again.
const KODE_UNIK_MAX = 999;
const UNPAID_STATUS = 'Baru';
const SIZES = ['XS', 'S', 'M', 'L', 'XL', 'XXL', 'XXXL', 'XXXXL'];

// --- Order size limits ---
const MAX_ITEMS_PER_ORDER = 20;  // distinct lines (material + design + size) in one order
const MAX_QTY_PER_ITEM = 100;
const MAX_TOTAL_QTY = 300;       // all shirts in one order

// --- Abuse protection (tune to taste) ---
const DUPLICATE_WINDOW_SEC = 600;        // identical order from the same phone within 10 min is rejected
const MAX_ORDERS_PER_PHONE_PER_HOUR = 5; // per WhatsApp number
const MAX_ORDERS_PER_HOUR = 100;         // whole site, successful orders only
const TURNSTILE_VERIFY_URL = 'https://challenges.cloudflare.com/turnstile/v0/siteverify';
// The Turnstile SECRET key is NOT stored here (this repo is public).
// Add it in Apps Script: Project Settings > Script Properties > TURNSTILE_SECRET.

/**
 * Run from the editor to create the Orders sheet with headers, or to add any missing columns
 * (the price columns) to an existing sheet. Safe to run repeatedly.
 */
function setup() {
  const sheet = getSheet_();
  ensureMoneyColumns_(sheet);
  Logger.log('OK: sheet "' + SHEET_NAME + '" columns: ' + sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0].join(', '));
}

// Bump this when you change the script, so you can confirm a deployment is live: open the /exec URL.
const VERSION = '2026-12-28-kode-unik';

function doGet() {
  const secret = PropertiesService.getScriptProperties().getProperty('TURNSTILE_SECRET');
  return json_({ result: 'ok', message: 'Kaos order endpoint is running.', version: VERSION, captcha: !!secret });
}

/**
 * Run this from the Apps Script editor (select checkConfig > Run) after adding TURNSTILE_SECRET.
 * It also triggers Google's permission prompt for contacting Cloudflare. Read the result in the
 * Execution log. Sends a dummy token, so Cloudflare answers "invalid-input-response" when your
 * secret key is correct and "invalid-input-secret" when it is wrong.
 */
function checkConfig() {
  const secret = PropertiesService.getScriptProperties().getProperty('TURNSTILE_SECRET');
  if (!secret) {
    Logger.log('FAIL: Script property TURNSTILE_SECRET is not set (Project Settings > Script Properties).');
    return;
  }
  const res = UrlFetchApp.fetch(TURNSTILE_VERIFY_URL, {
    method: 'post',
    payload: { secret: secret, response: 'dummy-token-for-config-check' },
    muteHttpExceptions: true
  });
  const data = JSON.parse(res.getContentText());
  const codes = data['error-codes'] || [];
  if (codes.indexOf('invalid-input-secret') !== -1) {
    Logger.log('FAIL: Cloudflare rejected the secret key. Re-copy the SECRET key (not the site key).');
  } else if (codes.indexOf('invalid-input-response') !== -1) {
    Logger.log('OK: secret key is valid and Cloudflare is reachable. Version ' + VERSION);
  } else {
    Logger.log('UNEXPECTED response from Cloudflare: ' + res.getContentText());
  }
}

function doPost(e) {
  const p = (e && e.parameter) || {};

  // Honeypot filled in: pretend success so bots don't retry.
  if (p.website) return json_({ result: 'success', orderId: 'ORD-0' });

  const error = validateCustomer_(p);
  if (error) return json_({ result: 'error', error: error });

  const parsed = parseItems_(p);
  if (parsed.error) return json_({ result: 'error', error: parsed.error });
  const items = parsed.items;

  // Proves the request came from a real visitor on our page, not a script hitting the URL directly.
  const captchaError = verifyTurnstile_(p['cf-turnstile-response']);
  if (captchaError) return json_({ result: 'error', error: captchaError });

  const lock = LockService.getScriptLock();
  if (!lock.tryLock(10000)) {
    return json_({ result: 'error', error: 'Server sedang sibuk, silakan coba lagi.' });
  }

  try {
    // Duplicate / burst limits (checked under the lock so counters stay accurate).
    const limitError = limitError_(p, items);
    if (limitError) return json_({ result: 'error', error: limitError });

    const sheet = getSheet_();
    const now = new Date();
    const orderId = 'ORD-' + Utilities.formatDate(now, 'Asia/Jakarta', 'yyyyMMdd-HHmmss')
                    + '-' + Math.random().toString(36).slice(2, 5).toUpperCase();

    // One sheet row per item. All rows of an order share the Order ID, timestamp and customer details.
    // Values are keyed by column header, so the order of columns in the sheet doesn't matter.
    const customer = {
      'Timestamp': now,
      'Order ID': orderId,
      'Nama': text_(p.nama),
      'WhatsApp': "'" + String(p.whatsapp).trim(), // keep leading 0 / +62 as text
      'Email': text_(p.email),
      'Alamat': text_(p.alamat),
      'Kota': text_(p.kota),
      'Provinsi': text_(p.provinsi),
      'Kode Pos': "'" + String(p.kodepos).trim(), // keep as text
      'Catatan': text_(p.catatan),
      'Status': 'Baru'
    };

    ensureMoneyColumns_(sheet);
    const headerRow = sheet.getRange(1, 1, 1, Math.max(sheet.getLastColumn(), 1)).getValues()[0];
    const needed = Object.keys(customer).concat(['Bahan', 'Desain', 'Ukuran', 'Jumlah'], MONEY_HEADERS);
    const unknown = needed.filter(h => headerRow.indexOf(h) === -1);
    if (unknown.length) {
      throw new Error('Kolom tidak ditemukan di sheet: ' + unknown.join(', '));
    }

    // Shipping and the grand total are order-level, so they go on the first row only
    // (summing the "Total Bayar" column then never counts an order twice).
    const pricing = calcPricing_(items, p.provinsi);
    pricing.kodeUnik = pickKodeUnik_(sheet, headerRow, pricing.subtotal + pricing.ongkir);
    pricing.total = pricing.subtotal + pricing.ongkir - pricing.kodeUnik;
    items.forEach((item, i) => {
      const row = Object.assign({}, customer, {
        'Bahan': item.bahan, 'Desain': item.desain, 'Ukuran': item.size, 'Jumlah': item.jumlah,
        'Harga Satuan': PRICES[item.bahan], 'Subtotal': pricing.lines[i],
        'Ongkir': i === 0 ? pricing.ongkir : '', 'Kode Unik': i === 0 ? pricing.kodeUnik : '',
        'Total Bayar': i === 0 ? pricing.total : ''
      });
      sheet.appendRow(headerRow.map(h => (h in row ? row[h] : '')));
    });
    recordOrder_(p, items);

    const totalQty = items.reduce((sum, it) => sum + it.jumlah, 0);
    return json_({ result: 'success', orderId: orderId, items: items.length, total: totalQty,
                   subtotal: pricing.subtotal, ongkir: pricing.ongkir, kodeUnik: pricing.kodeUnik,
                   totalBayar: pricing.total });
  } catch (err) {
    return json_({ result: 'error', error: err.message });
  } finally {
    lock.releaseLock();
  }
}

/** Server-side price calculation. lines[i] is the subtotal of items[i]. */
function calcPricing_(items, provinsi) {
  const lines = items.map(it => PRICES[it.bahan] * it.jumlah);
  const subtotal = lines.reduce((sum, v) => sum + v, 0);
  const ongkir = PROVINSI_JAWA.indexOf(String(provinsi || '').trim()) !== -1 ? ONGKIR_JAWA : ONGKIR_LUAR_JAWA;
  return { lines: lines, subtotal: subtotal, ongkir: ongkir, total: subtotal + ongkir };
}

/**
 * Picks a random 1..KODE_UNIK_MAX discount so that (base - code) differs from the Total Bayar of every
 * order that is still unpaid. Called under the script lock, so two orders can't pick the same amount.
 */
function pickKodeUnik_(sheet, headerRow, base) {
  const taken = {};
  const lastRow = sheet.getLastRow();
  const totalCol = headerRow.indexOf('Total Bayar') + 1;
  const statusCol = headerRow.indexOf('Status') + 1;
  if (lastRow > 1 && totalCol) {
    const totals = sheet.getRange(2, totalCol, lastRow - 1, 1).getValues();
    const statuses = statusCol ? sheet.getRange(2, statusCol, lastRow - 1, 1).getValues() : null;
    totals.forEach((r, i) => {
      const amount = Number(r[0]);
      // Without a Status column we can't tell paid from unpaid, so treat every amount as taken.
      if (amount && (!statuses || String(statuses[i][0]).trim() === UNPAID_STATUS)) taken[amount] = true;
    });
  }
  let code = 1;
  for (let attempt = 0; attempt < 200; attempt++) {
    code = 1 + Math.floor(Math.random() * KODE_UNIK_MAX);
    if (!taken[base - code]) return code;
  }
  return code; // practically unreachable: 200 collisions in a row
}

/** Existing sheets from before prices were added: append the missing money columns to the header row. */
function ensureMoneyColumns_(sheet) {
  const lastCol = Math.max(sheet.getLastColumn(), 1);
  const header = sheet.getRange(1, 1, 1, lastCol).getValues()[0];
  MONEY_HEADERS.forEach(h => {
    if (header.indexOf(h) !== -1) return;
    const col = header.length + 1;
    sheet.getRange(1, col).setValue(h).setFontWeight('bold');
    sheet.getRange(2, col, Math.max(sheet.getMaxRows() - 1, 1), 1).setNumberFormat('#,##0');
    header.push(h);
  });
}

function validateCustomer_(p) {
  if (!p.nama || !String(p.nama).trim()) return 'Nama wajib diisi.';
  if (!/^(\+62|62|0)8[0-9]{7,12}$/.test(String(p.whatsapp || '').trim())) return 'No. WhatsApp tidak valid.';
  if (!p.alamat || !String(p.alamat).trim()) return 'Alamat (jalan) wajib diisi.';
  if (!p.kota || !String(p.kota).trim()) return 'Kota / Kabupaten wajib diisi.';
  if (!p.provinsi || !String(p.provinsi).trim()) return 'Provinsi wajib dipilih.';
  if (!/^[0-9]{5}$/.test(String(p.kodepos || '').trim())) return 'Kode pos harus 5 digit.';
  return null;
}

/**
 * Reads the order lines from p.items (a JSON array of {bahan, desain, size, jumlah}), validates every
 * line, and merges identical lines. Falls back to the old single-item fields (bahan/desain/size/jumlah)
 * so a page cached from before multi-item support still works.
 * Returns { items } or { error }.
 */
function parseItems_(p) {
  let raw;
  if (p.items) {
    try { raw = JSON.parse(p.items); } catch (err) { return { error: 'Data pesanan tidak valid.' }; }
  } else if (p.bahan) {
    raw = [{ bahan: p.bahan, desain: p.desain, size: p.size, jumlah: p.jumlah }];
  }
  if (!Array.isArray(raw) || raw.length === 0) return { error: 'Tambahkan minimal 1 kaos ke pesanan.' };
  if (raw.length > MAX_ITEMS_PER_ORDER) {
    return { error: 'Maksimal ' + MAX_ITEMS_PER_ORDER + ' jenis kaos dalam satu pesanan.' };
  }

  const merged = {};
  const items = [];
  let total = 0;
  for (let i = 0; i < raw.length; i++) {
    const r = raw[i] || {};
    const bahan = String(r.bahan || '');
    const desain = String(r.desain || '');
    const size = String(r.size || '');
    const qty = Number(r.jumlah);
    const label = 'Kaos #' + (i + 1) + ': ';

    if (!Object.prototype.hasOwnProperty.call(DESIGNS, bahan)) return { error: label + 'bahan tidak valid.' };
    if (DESIGNS[bahan].indexOf(desain) === -1) return { error: label + 'desain tidak valid.' };
    if (SIZES.indexOf(size) === -1) return { error: label + 'ukuran tidak valid.' };
    if (!Number.isInteger(qty) || qty < 1) return { error: label + 'jumlah tidak valid.' };

    const key = [bahan, desain, size].join('|');
    if (merged[key]) {
      merged[key].jumlah += qty;
    } else {
      merged[key] = { bahan: bahan, desain: desain, size: size, jumlah: qty };
      items.push(merged[key]);
    }
  }

  for (let i = 0; i < items.length; i++) {
    if (items[i].jumlah > MAX_QTY_PER_ITEM) {
      return { error: 'Jumlah per jenis kaos maksimal ' + MAX_QTY_PER_ITEM + '.' };
    }
    total += items[i].jumlah;
  }
  if (total > MAX_TOTAL_QTY) {
    return { error: 'Maksimal ' + MAX_TOTAL_QTY + ' kaos dalam satu pesanan. Untuk jumlah lebih banyak, hubungi admin.' };
  }
  return { items: items };
}

/** Cloudflare Turnstile server-side check. Returns an error message, or null when verified. */
function verifyTurnstile_(token) {
  const secret = PropertiesService.getScriptProperties().getProperty('TURNSTILE_SECRET');
  if (!secret) return 'Verifikasi keamanan belum dikonfigurasi di server (TURNSTILE_SECRET).';
  if (!token) return 'Verifikasi keamanan belum selesai. Muat ulang halaman lalu coba lagi.';
  try {
    const res = UrlFetchApp.fetch(TURNSTILE_VERIFY_URL, {
      method: 'post',
      payload: { secret: secret, response: String(token) },
      muteHttpExceptions: true
    });
    const data = JSON.parse(res.getContentText());
    return data.success ? null : 'Verifikasi keamanan gagal. Silakan coba lagi.';
  } catch (err) {
    return 'Verifikasi keamanan tidak dapat diproses. Silakan coba lagi.';
  }
}

// "+62 812-3456", "62812...", "0812..." all become "0812..." so one phone = one key.
function normalizePhone_(v) {
  const digits = String(v || '').replace(/\D/g, '');
  return digits.indexOf('62') === 0 ? '0' + digits.slice(2) : digits;
}

function hash_(s) {
  return Utilities.base64EncodeWebSafe(
    Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, s));
}

function hourBucket_() {
  return Utilities.formatDate(new Date(), 'Asia/Jakarta', 'yyyyMMddHH');
}

// Same phone + same set of items (in any order) = same signature.
function orderSignature_(p, items) {
  const lines = items.map(it => [it.bahan, it.desain, it.size, it.jumlah].join(':')).sort();
  return hash_(normalizePhone_(p.whatsapp) + '|' + lines.join(','));
}

/** Returns an error message if this order is a duplicate or over the rate limits, else null. */
function limitError_(p, items) {
  const cache = CacheService.getScriptCache();
  const hour = hourBucket_();
  const phone = normalizePhone_(p.whatsapp);

  if (cache.get('dup:' + orderSignature_(p, items))) {
    return 'Pesanan yang sama baru saja kami terima. Jika ingin memesan lagi, mohon tunggu beberapa menit.';
  }
  if (Number(cache.get('ph:' + phone + ':' + hour) || 0) >= MAX_ORDERS_PER_PHONE_PER_HOUR) {
    return 'Terlalu banyak pesanan dari nomor ini dalam satu jam. Silakan coba lagi nanti atau hubungi admin.';
  }
  if (Number(cache.get('all:' + hour) || 0) >= MAX_ORDERS_PER_HOUR) {
    return 'Pesanan sedang sangat ramai. Silakan coba lagi beberapa saat lagi atau hubungi admin.';
  }
  return null;
}

/** Called after a successful write: remember the order for duplicate and rate checks. */
function recordOrder_(p, items) {
  const cache = CacheService.getScriptCache();
  const hour = hourBucket_();
  const phoneKey = 'ph:' + normalizePhone_(p.whatsapp) + ':' + hour;
  const allKey = 'all:' + hour;

  cache.put('dup:' + orderSignature_(p, items), '1', DUPLICATE_WINDOW_SEC);
  cache.put(phoneKey, String(Number(cache.get(phoneKey) || 0) + 1), 3600);
  cache.put(allKey, String(Number(cache.get(allKey) || 0) + 1), 3600);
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
