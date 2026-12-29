const SHEET_NAME = 'Orders';
const HEADERS = ['Timestamp', 'Order ID', 'Batch', 'Nama', 'WhatsApp', 'Email', 'Alamat',
                 'Kota', 'Provinsi', 'Kode Pos',
                 'Bahan', 'Desain', 'Ukuran', 'Lengan', 'Jumlah',
                 'Harga Satuan', 'Subtotal', 'Ongkir', 'Kode Unik', 'Total Bayar',
                 'Catatan', 'Status', 'Status Email'];
// Columns added automatically to an existing sheet if missing (appended after the last column).
const MONEY_HEADERS = ['Harga Satuan', 'Subtotal', 'Ongkir', 'Kode Unik', 'Total Bayar'];
const AUTO_HEADERS = ['Lengan', 'Batch'].concat(MONEY_HEADERS, ['Status Email']);

// --- Batches ---
// Every order row gets a "Batch" label from the date the order was placed (Asia/Jakarta). An order belongs
// to the first batch whose lastOrderDate (inclusive, yyyy-MM-dd) is on or after that date. Orders after the
// last listed date get BATCH_AFTER_LAST. To open the next batch, add it to the list with its last order
// date (e.g. { name: 'Batch 2', lastOrderDate: '2027-02-28' }), set BATCH_AFTER_LAST to 'Batch 3', and
// deploy a New version. Keep the deadline text in index.html in sync.
const BATCHES = [{ name: 'Batch 1', lastOrderDate: '2027-01-11' }];
const BATCH_AFTER_LAST = 'Batch 2';

// --- Confirmation email (sent from the Google account that owns this script) ---
const EMAIL_FROM_NAME = 'Koperasi Delapan Lima (KDL)';
const MAX_EMAILS_PER_ADDRESS_PER_DAY = 3; // stops the form being used to flood someone else's inbox
const ADMIN_WA = '6281282195191';         // keep in sync with ADMIN_WA in index.html
const ADMIN_WA_DISPLAY = '0812-8219-5191';
const BANK_NAME = 'Bank Syariah Indonesia (BSI)';
const BANK_ACCOUNT = '7068110127';
const BANK_HOLDER = 'Koperasi Jasa Delapan Lima';
// Allowed materials and designs. Keep in sync with `designs` in index.html (format: "<id>. <name>").
const DESIGNS = {
  Katun:  ['1. Putih', '2. Biru'],
  Jersey: ['1. Merah', '2. Biru', '3. Orange', '4. Biru Muda', '5. Hijau']
};
// Prices (Rupiah). Keep in sync with PRICES / ONGKIR_* in index.html. The server always recalculates,
// so the amounts in the sheet never depend on what the browser sends.
const PRICES = { Katun: 130000, Jersey: 150000 };
// Sleeve option, per shirt. "Pendek" is the standard shirt; "Panjang" (tangan panjang) adds a surcharge.
// Keep in sync with LENGAN in index.html.
const LENGAN_SURCHARGE = { 'Pendek': 0, 'Panjang': 10000 };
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
const MAX_ITEMS_PER_ORDER = 20;  // distinct lines (material + design + size + sleeve) in one order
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
  ensureAutoColumns_(sheet);
  Logger.log('OK: sheet "' + SHEET_NAME + '" columns: ' + sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0].join(', '));
}

// Bump this when you change the script, so you can confirm a deployment is live: open the /exec URL.
const VERSION = '2026-12-28-batch';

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
      'Batch': batchName_(now),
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

    ensureAutoColumns_(sheet);
    const headerRow = sheet.getRange(1, 1, 1, Math.max(sheet.getLastColumn(), 1)).getValues()[0];
    const needed = Object.keys(customer).concat(['Bahan', 'Desain', 'Ukuran', 'Jumlah'], AUTO_HEADERS);
    const unknown = needed.filter(h => headerRow.indexOf(h) === -1);
    if (unknown.length) {
      throw new Error('Kolom tidak ditemukan di sheet: ' + unknown.join(', '));
    }

    // Shipping and the grand total are order-level, so they go on the first row only
    // (summing the "Total Bayar" column then never counts an order twice).
    const pricing = calcPricing_(items, p.provinsi);
    pricing.kodeUnik = pickKodeUnik_(sheet, headerRow, pricing.subtotal + pricing.ongkir);
    pricing.total = pricing.subtotal + pricing.ongkir - pricing.kodeUnik;
    const firstRow = sheet.getLastRow() + 1;
    items.forEach((item, i) => {
      const row = Object.assign({}, customer, {
        'Bahan': item.bahan, 'Desain': item.desain, 'Ukuran': item.size, 'Lengan': item.lengan, 'Jumlah': item.jumlah,
        'Harga Satuan': unitPrice_(item), 'Subtotal': pricing.lines[i],
        'Ongkir': i === 0 ? pricing.ongkir : '', 'Kode Unik': i === 0 ? pricing.kodeUnik : '',
        'Total Bayar': i === 0 ? pricing.total : ''
      });
      sheet.appendRow(headerRow.map(h => (h in row ? row[h] : '')));
    });
    recordOrder_(p, items);

    // Confirmation email (only if the customer filled in an email). Never fails the order.
    const emailStatus = sendConfirmationEmail_(p, orderId, items, pricing);
    try {
      sheet.getRange(firstRow, headerRow.indexOf('Status Email') + 1).setValue(emailStatus);
    } catch (err) { /* the order itself is already saved */ }

    const totalQty = items.reduce((sum, it) => sum + it.jumlah, 0);
    return json_({ result: 'success', orderId: orderId, items: items.length, total: totalQty,
                   subtotal: pricing.subtotal, ongkir: pricing.ongkir, kodeUnik: pricing.kodeUnik,
                   totalBayar: pricing.total, emailSent: emailStatus === 'Terkirim' });
  } catch (err) {
    return json_({ result: 'error', error: err.message });
  } finally {
    lock.releaseLock();
  }
}

/** Price of ONE shirt: material price plus the sleeve surcharge. */
function unitPrice_(it) {
  return PRICES[it.bahan] + LENGAN_SURCHARGE[it.lengan];
}

/** Server-side price calculation. lines[i] is the subtotal of items[i]. */
function calcPricing_(items, provinsi) {
  const lines = items.map(it => unitPrice_(it) * it.jumlah);
  const subtotal = lines.reduce((sum, v) => sum + v, 0);
  const ongkir = PROVINSI_JAWA.indexOf(String(provinsi || '').trim()) !== -1 ? ONGKIR_JAWA : ONGKIR_LUAR_JAWA;
  return { lines: lines, subtotal: subtotal, ongkir: ongkir, total: subtotal + ongkir };
}

// ---------- Confirmation email ----------

function rupiah_(n) {
  return 'Rp ' + String(Math.round(n)).replace(/\B(?=(\d{3})+(?!\d))/g, '.');
}

function esc_(v) {
  return String(v === undefined || v === null ? '' : v)
    .replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;').replace(/'/g, '&#39;');
}

// One line, no control characters (used for the subject and the WhatsApp text).
function oneLine_(v) {
  return String(v || '').replace(/[\u0000-\u001f\u007f]+/g, ' ').trim().slice(0, 100);
}

function waLink_(orderId, nama, total) {
  const msg = ['Halo admin KDL, saya sudah transfer untuk pesanan kaos Jalanjalan 8i5a!',
               'No. Order: ' + orderId,
               'Nama: ' + oneLine_(nama),
               'Jumlah transfer: ' + rupiah_(total),
               'Bukti transfer terlampir.'].join('\n');
  return 'https://wa.me/' + ADMIN_WA + '?text=' + encodeURIComponent(msg);
}

/** Builds { subject, text, html } for an order. All customer-supplied values are escaped in the HTML. */
function buildConfirmationEmail_(p, orderId, items, pricing) {
  const nama = oneLine_(p.nama);
  const area = PROVINSI_JAWA.indexOf(String(p.provinsi || '').trim()) !== -1 ? 'Pulau Jawa' : 'Luar Jawa';
  const lines = items.map((it, i) => ({
    label: it.bahan + ' · ' + it.desain + ' · Ukuran ' + it.size + ' · Tangan ' + it.lengan.toLowerCase(),
    calc: rupiah_(unitPrice_(it)) + ' x ' + it.jumlah + ' = ' + rupiah_(pricing.lines[i])
  }));
  const wa = waLink_(orderId, nama, pricing.total);
  const addr = [String(p.alamat || '').trim(), String(p.kota || '').trim(),
                String(p.provinsi || '').trim() + ' ' + String(p.kodepos || '').trim()];
  const subject = 'Pesanan kaos Jalanjalan 8i5a! - ' + orderId;

  const text = [
    'Halo ' + nama + ',',
    '',
    'Terima kasih! Pesanan kaos Jalanjalan 8i5a! Anda sudah kami terima.',
    'Nomor order: ' + orderId,
    '',
    'PESANAN'
  ].concat(
    lines.map(l => '- ' + l.label + ': ' + l.calc),
    [
      '',
      'RINCIAN PEMBAYARAN',
      'Subtotal: ' + rupiah_(pricing.subtotal),
      'Ongkos kirim (' + area + '): ' + rupiah_(pricing.ongkir),
      'Kode unik: -' + rupiah_(pricing.kodeUnik),
      'TOTAL YANG HARUS DITRANSFER: ' + rupiah_(pricing.total),
      '(Mohon transfer tepat sesuai jumlah ini agar pembayaran Anda mudah kami kenali.)',
      '',
      'TRANSFER KE',
      BANK_NAME,
      'No. Rekening: ' + BANK_ACCOUNT,
      'a.n. ' + BANK_HOLDER,
      '',
      'Setelah transfer, konfirmasi lewat WhatsApp admin dan lampirkan bukti transfer:',
      wa,
      '',
      'ALAMAT PENGIRIMAN',
      nama
    ],
    addr,
    [
      'WhatsApp: ' + String(p.whatsapp || '').trim(),
      '',
      'Pertanyaan? Hubungi admin KDL Sophy ' + ADMIN_WA_DISPLAY + ' (WhatsApp).',
      'Jika Anda tidak merasa memesan, abaikan email ini.',
      '',
      'Koperasi Delapan Lima'
    ]
  ).join('\n');

  const rowsHtml = lines.map(l =>
    '<tr><td style="padding:4px 12px 4px 0">' + esc_(l.label) + '</td><td style="padding:4px 0;text-align:right">' + esc_(l.calc) + '</td></tr>').join('');
  const html =
    '<div style="font-family:Arial,Helvetica,sans-serif;font-size:15px;color:#1f2937;max-width:560px">' +
    '<p>Halo <strong>' + esc_(nama) + '</strong>,</p>' +
    '<p>Terima kasih! Pesanan kaos <strong>Jalanjalan 8i5a!</strong> Anda sudah kami terima.<br>' +
    'Nomor order: <strong>' + esc_(orderId) + '</strong></p>' +
    '<h3 style="color:#5b21b6;margin:18px 0 6px">Pesanan</h3>' +
    '<table style="border-collapse:collapse;width:100%">' + rowsHtml + '</table>' +
    '<h3 style="color:#5b21b6;margin:18px 0 6px">Rincian pembayaran</h3>' +
    '<table style="border-collapse:collapse;width:100%">' +
    '<tr><td style="padding:4px 0">Subtotal</td><td style="text-align:right">' + esc_(rupiah_(pricing.subtotal)) + '</td></tr>' +
    '<tr><td style="padding:4px 0">Ongkos kirim (' + esc_(area) + ')</td><td style="text-align:right">' + esc_(rupiah_(pricing.ongkir)) + '</td></tr>' +
    '<tr><td style="padding:4px 0">Kode unik</td><td style="text-align:right">-' + esc_(rupiah_(pricing.kodeUnik)) + '</td></tr>' +
    '<tr><td style="padding:8px 0;border-top:2px solid #5b21b6;font-weight:bold">Total yang harus ditransfer</td>' +
    '<td style="padding:8px 0;border-top:2px solid #5b21b6;text-align:right;font-weight:bold;font-size:18px;color:#4c1d95">' + esc_(rupiah_(pricing.total)) + '</td></tr></table>' +
    '<p style="font-size:13px;color:#6b7280">Mohon transfer tepat sesuai jumlah ini agar pembayaran Anda mudah kami kenali.</p>' +
    '<div style="background:#f5f3ff;border-radius:8px;padding:12px 14px;margin:14px 0">' +
    '<strong>Transfer ke</strong><br>' + esc_(BANK_NAME) + '<br>No. Rekening: <strong style="font-size:17px">' + esc_(BANK_ACCOUNT) + '</strong><br>a.n. ' + esc_(BANK_HOLDER) + '</div>' +
    '<p><a href="' + esc_(wa) + '" style="display:inline-block;background:#16a34a;color:#fff;text-decoration:none;font-weight:bold;padding:12px 18px;border-radius:8px">Konfirmasi pembayaran via WhatsApp</a><br>' +
    '<span style="font-size:13px;color:#6b7280">Setelah transfer, klik tombol di atas dan lampirkan bukti transfer.</span></p>' +
    '<h3 style="color:#5b21b6;margin:18px 0 6px">Alamat pengiriman</h3>' +
    '<p style="margin:0">' + esc_(nama) + '<br>' + addr.map(esc_).join('<br>') + '<br>WhatsApp: ' + esc_(String(p.whatsapp || '').trim()) + '</p>' +
    '<p style="margin-top:18px">Pertanyaan? Hubungi admin KDL Sophy ' + esc_(ADMIN_WA_DISPLAY) + ' (WhatsApp).<br>' +
    '<span style="font-size:13px;color:#6b7280">Jika Anda tidak merasa memesan, abaikan email ini.</span></p>' +
    '<p>Koperasi Delapan Lima</p></div>';

  return { subject: subject, text: text, html: html };
}

/**
 * Sends the confirmation email when the customer gave an address.
 * Returns a status string for the "Status Email" column; never throws.
 */
function sendConfirmationEmail_(p, orderId, items, pricing) {
  const to = String(p.email || '').trim();
  if (!to) return 'Tidak ada email';
  try {
    const cache = CacheService.getScriptCache();
    const key = 'em:' + hash_(to.toLowerCase()) + ':' + Utilities.formatDate(new Date(), 'Asia/Jakarta', 'yyyyMMdd');
    if (Number(cache.get(key) || 0) >= MAX_EMAILS_PER_ADDRESS_PER_DAY) return 'Dilewati: batas email per hari untuk alamat ini';
    if (MailApp.getRemainingDailyQuota() < 1) return 'Dilewati: kuota email harian habis';

    const mail = buildConfirmationEmail_(p, orderId, items, pricing);
    cache.put(key, String(Number(cache.get(key) || 0) + 1), 86400);
    MailApp.sendEmail({ to: to, subject: mail.subject, body: mail.text, htmlBody: mail.html, name: EMAIL_FROM_NAME });
    return 'Terkirim';
  } catch (err) {
    return 'Gagal: ' + String((err && err.message) || err).slice(0, 120);
  }
}

/**
 * Run once from the Apps Script editor (select testEmail > Run). It asks for the permission to send
 * email, then sends a sample confirmation to the account that owns this script. Read the result in
 * the Execution log. After granting the permission, deploy a New version.
 */
function testEmail() {
  const to = Session.getEffectiveUser().getEmail();
  const items = [{ bahan: 'Jersey', desain: '2. Biru', size: 'L', lengan: 'Panjang', jumlah: 2 }, { bahan: 'Katun', desain: '1. Putih', size: 'M', lengan: 'Pendek', jumlah: 1 }];
  const pricing = calcPricing_(items, 'Jawa Barat');
  pricing.kodeUnik = 123;
  pricing.total = pricing.subtotal + pricing.ongkir - pricing.kodeUnik;
  const mail = buildConfirmationEmail_(
    { nama: 'Contoh Pemesan', whatsapp: '081234567890', alamat: 'Jl. Contoh No. 1', kota: 'Kota Bandung', provinsi: 'Jawa Barat', kodepos: '40115' },
    'ORD-TEST-000', items, pricing);
  MailApp.sendEmail({ to: to, subject: '[TES] ' + mail.subject, body: mail.text, htmlBody: mail.html, name: EMAIL_FROM_NAME });
  Logger.log('OK: sample confirmation sent to ' + to + '. Remaining daily email quota: ' + MailApp.getRemainingDailyQuota());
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

/** Existing sheets from before these columns existed: append the missing ones to the header row. */
function ensureAutoColumns_(sheet) {
  const lastCol = Math.max(sheet.getLastColumn(), 1);
  const header = sheet.getRange(1, 1, 1, lastCol).getValues()[0];
  AUTO_HEADERS.forEach(h => {
    if (header.indexOf(h) !== -1) return;
    const col = header.length + 1;
    sheet.getRange(1, col).setValue(h).setFontWeight('bold');
    if (MONEY_HEADERS.indexOf(h) !== -1) sheet.getRange(2, col, Math.max(sheet.getMaxRows() - 1, 1), 1).setNumberFormat('#,##0');
    header.push(h);
    if (h === 'Batch') backfillBatch_(sheet, header, col);
  });
}

/** Which batch an order placed at `date` belongs to (see BATCHES). */
function batchName_(date) {
  const day = Utilities.formatDate(date, 'Asia/Jakarta', 'yyyy-MM-dd');
  for (let i = 0; i < BATCHES.length; i++) {
    if (day <= BATCHES[i].lastOrderDate) return BATCHES[i].name;
  }
  return BATCH_AFTER_LAST;
}

/** When the Batch column is first created, label the orders already in the sheet by their timestamp. */
function backfillBatch_(sheet, header, col) {
  const lastRow = sheet.getLastRow();
  const tsCol = header.indexOf('Timestamp') + 1;
  const idCol = header.indexOf('Order ID') + 1;
  if (lastRow < 2 || !tsCol) return;
  const n = lastRow - 1;
  const stamps = sheet.getRange(2, tsCol, n, 1).getValues();
  const ids = idCol ? sheet.getRange(2, idCol, n, 1).getValues() : null;
  const labels = stamps.map((r, i) => {
    if (ids && !String(ids[i][0]).trim()) return ['']; // blank row, not an order
    const d = r[0] instanceof Date ? r[0] : new Date(r[0]);
    return [isNaN(d.getTime()) ? BATCHES[0].name : batchName_(d)];
  });
  sheet.getRange(2, col, n, 1).setValues(labels);
}

const EMAIL_RE = /^[^\s@<>",;]{1,64}@[^\s@<>",;]+\.[^\s@<>",;]{2,}$/;

function validateCustomer_(p) {
  if (!p.nama || !String(p.nama).trim()) return 'Nama wajib diisi.';
  if (!/^(\+62|62|0)8[0-9]{7,12}$/.test(String(p.whatsapp || '').trim())) return 'No. WhatsApp tidak valid.';
  if (p.email && !EMAIL_RE.test(String(p.email).trim())) return 'Format email tidak valid.';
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
    const lengan = r.lengan === undefined || r.lengan === '' ? 'Pendek' : String(r.lengan); // old pages send no sleeve
    const qty = Number(r.jumlah);
    const label = 'Kaos #' + (i + 1) + ': ';

    if (!Object.prototype.hasOwnProperty.call(DESIGNS, bahan)) return { error: label + 'bahan tidak valid.' };
    if (DESIGNS[bahan].indexOf(desain) === -1) return { error: label + 'desain tidak valid.' };
    if (SIZES.indexOf(size) === -1) return { error: label + 'ukuran tidak valid.' };
    if (!Object.prototype.hasOwnProperty.call(LENGAN_SURCHARGE, lengan)) return { error: label + 'model lengan tidak valid.' };
    if (!Number.isInteger(qty) || qty < 1) return { error: label + 'jumlah tidak valid.' };

    const key = [bahan, desain, size, lengan].join('|');
    if (merged[key]) {
      merged[key].jumlah += qty;
    } else {
      merged[key] = { bahan: bahan, desain: desain, size: size, lengan: lengan, jumlah: qty };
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
  const lines = items.map(it => [it.bahan, it.desain, it.size, it.lengan, it.jumlah].join(':')).sort();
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

// ---------- Rekap sheet (summary of orders) ----------

const REKAP_SHEET_NAME = 'Rekap';
const REKAP_ALL = 'Semua';

// What Ori (the shirt maker) is paid per shirt, in Rupiah, before shipping. Same price for every design.
const MAKER_PRICES = {
  Katun: { Pendek: 90000, Panjang: 100000 },
  Jersey: { Pendek: 100000, Panjang: 110000 },
};

function colLetter_(n) {
  let s = '';
  while (n > 0) {
    const m = (n - 1) % 26;
    s = String.fromCharCode(65 + m) + s;
    n = Math.floor((n - 1) / 26);
  }
  return s;
}

/** Orders from before the sleeve option existed were all short sleeve: fill the blank Lengan cells. */
function backfillLengan_(sheet) {
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return;
  const header = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
  const lc = header.indexOf('Lengan') + 1;
  const ic = header.indexOf('Order ID') + 1;
  if (!lc || !ic) return;
  const n = lastRow - 1;
  const ids = sheet.getRange(2, ic, n, 1).getValues();
  const vals = sheet.getRange(2, lc, n, 1).getValues();
  let changed = false;
  vals.forEach((v, i) => {
    if (String(ids[i][0]).trim() && !String(v[0]).trim()) { v[0] = 'Pendek'; changed = true; }
  });
  if (changed) sheet.getRange(2, lc, n, 1).setValues(vals);
}

/**
 * Creates (or rebuilds) the "Rekap" tab: how many shirts were ordered for every option (material, design,
 * sleeve) and size, with a Batch filter. Everything is live SUMIFS formulas over the Orders sheet, so it
 * updates by itself. Run it from the Apps Script editor; run it again after adding a design or a batch.
 * Don't type in the Rekap tab: it is rebuilt from scratch each time.
 */
function setupRekap() {
  const orders = getSheet_();
  ensureAutoColumns_(orders);
  backfillLengan_(orders);

  const header = orders.getRange(1, 1, 1, orders.getLastColumn()).getValues()[0];
  const rng = {};
  ['Batch', 'Bahan', 'Desain', 'Ukuran', 'Lengan', 'Jumlah', 'Ongkir'].forEach(h => {
    const i = header.indexOf(h);
    if (i < 0) throw new Error('Kolom "' + h + '" tidak ditemukan di sheet ' + SHEET_NAME);
    const c = colLetter_(i + 1);
    rng[h] = "'" + SHEET_NAME + "'!$" + c + ':$' + c;
  });

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(REKAP_SHEET_NAME);
  if (!sheet) sheet = ss.insertSheet(REKAP_SHEET_NAME);
  sheet.clear();
  sheet.getRange(1, 1, sheet.getMaxRows(), sheet.getMaxColumns()).clearDataValidations();

  // Every possible option, in a fixed order: material > design > sleeve.
  const options = [];
  Object.keys(DESIGNS).forEach(b => DESIGNS[b].forEach(d => Object.keys(LENGAN_SURCHARGE).forEach(l => options.push([b, d, l]))));

  const HEAD_ROW = 5;
  const first = HEAD_ROW + 1;
  const last = HEAD_ROW + options.length;
  const totalRow = last + 1;
  const sizeCol = k => 4 + k;                  // XS = column D
  const totalCol = 4 + SIZES.length;           // "Total" column
  const lastSizeL = colLetter_(sizeCol(SIZES.length - 1));
  const totalL = colLetter_(totalCol);

  // Filter + check
  const batchList = [REKAP_ALL];
  BATCHES.map(b => b.name).concat([BATCH_AFTER_LAST]).forEach(n => { if (batchList.indexOf(n) === -1) batchList.push(n); });
  sheet.getRange('A1').setValue('Rekap Pesanan Kaos Jalanjalan 8i5a!').setFontWeight('bold').setFontSize(14);
  sheet.getRange('A2').setValue('Batch').setFontWeight('bold');
  sheet.getRange('B2').setValue(REKAP_ALL).setBackground('#fef3c7').setFontWeight('bold')
    .setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(batchList, true).setAllowInvalid(false).build());
  sheet.getRange('C2').setValue('<- pilih batch');
  sheet.getRange('A3').setValue('Cek').setFontWeight('bold');
  sheet.getRange('B3').setFormula('=IF($B$2="' + REKAP_ALL + '",SUM(' + rng['Jumlah'] + '),SUMIFS(' + rng['Jumlah'] + ',' + rng['Batch'] + ',$B$2))');
  sheet.getRange('C3').setFormula('=IF(' + totalL + totalRow + '=B3,"✓ total sama dengan sheet ' + SHEET_NAME + ' (" & B3 & " kaos)",' +
    '"⚠ selisih " & (B3-' + totalL + totalRow + ') & " kaos: ada desain/ukuran yang belum ada di tabel. Jalankan setupRekap lagi.")');

  // Table
  sheet.getRange(HEAD_ROW, 1, 1, totalCol).setValues([['Bahan', 'Desain', 'Lengan'].concat(SIZES, ['Total'])])
    .setBackground('#5b21b6').setFontColor('#ffffff').setFontWeight('bold').setHorizontalAlignment('center');
  sheet.getRange(first, 1, options.length, 3).setValues(options);
  const formulas = options.map((o, i) => {
    const r = first + i;
    const row = SIZES.map((s, k) => {
      const c = colLetter_(sizeCol(k));
      const common = rng['Jumlah'] + ',' + rng['Bahan'] + ',$A' + r + ',' + rng['Desain'] + ',$B' + r + ',' +
                     rng['Lengan'] + ',$C' + r + ',' + rng['Ukuran'] + ',' + c + '$' + HEAD_ROW;
      return '=IF($B$2="' + REKAP_ALL + '",SUMIFS(' + common + '),SUMIFS(' + common + ',' + rng['Batch'] + ',$B$2))';
    });
    row.push('=SUM(D' + r + ':' + lastSizeL + r + ')');
    return row;
  });
  sheet.getRange(first, 4, options.length, SIZES.length + 1).setFormulas(formulas);

  // Totals row
  const totals = [];
  for (let c = 4; c <= totalCol; c++) {
    const L = colLetter_(c);
    totals.push('=SUM(' + L + first + ':' + L + last + ')');
  }
  sheet.getRange(totalRow, 1).setValue('Total');
  sheet.getRange(totalRow, 4, 1, totals.length).setFormulas([totals]);
  sheet.getRange(totalRow, 1, 1, totalCol).setFontWeight('bold').setBackground('#ede9fe');

  // Small summaries, read from the table so they follow the same filter
  let r = totalRow + 2;
  sheet.getRange(r, 1).setValue('Ringkasan').setFontWeight('bold');
  const summary = [];
  Object.keys(DESIGNS).forEach(b => summary.push([b, '=SUMIF($A$' + first + ':$A$' + last + ',"' + b + '",$' + totalL + '$' + first + ':$' + totalL + '$' + last + ')']));
  Object.keys(LENGAN_SURCHARGE).forEach(l => summary.push(['Tangan ' + l.toLowerCase(), '=SUMIF($C$' + first + ':$C$' + last + ',"' + l + '",$' + totalL + '$' + first + ':$' + totalL + '$' + last + ')']));
  summary.push(['Total kaos', '=' + totalL + totalRow]);
  sheet.getRange(r + 1, 1, summary.length, 1).setValues(summary.map(s => [s[0]]));
  sheet.getRange(r + 1, 4, summary.length, 1).setFormulas(summary.map(s => [s[1]]));
  sheet.getRange(r + summary.length, 1, 1, 4).setFontWeight('bold');

  // Payment to Ori: shirts per material and sleeve (taken from the table, so the Batch filter applies),
  // times her price, plus all shipping costs.
  const p = r + summary.length + 2;
  sheet.getRange(p, 1).setValue('Pembayaran ke Ori (Rp)').setFontWeight('bold');
  sheet.getRange(p + 1, 1, 1, 5).setValues([['Bahan', 'Lengan', 'Harga / pc', 'Jumlah pc', 'Subtotal']])
    .setBackground('#5b21b6').setFontColor('#ffffff').setFontWeight('bold').setHorizontalAlignment('center');
  const payOptions = [];
  Object.keys(MAKER_PRICES).forEach(b => Object.keys(LENGAN_SURCHARGE).forEach(l => payOptions.push([b, l, MAKER_PRICES[b][l]])));
  const payFirst = p + 2;
  const payLast = payFirst + payOptions.length - 1;
  const subRow = payLast + 1;
  const ongkirRow = payLast + 2;
  const grandRow = payLast + 3;
  sheet.getRange(payFirst, 1, payOptions.length, 3).setValues(payOptions);
  sheet.getRange(payFirst, 4, payOptions.length, 2).setFormulas(payOptions.map((_, i) => {
    const q = payFirst + i;
    return [
      '=SUMIFS($' + totalL + '$' + first + ':$' + totalL + '$' + last + ',$A$' + first + ':$A$' + last + ',$A' + q + ',$C$' + first + ':$C$' + last + ',$B' + q + ')',
      '=C' + q + '*D' + q,
    ];
  }));
  sheet.getRange(subRow, 1).setValue('Subtotal kaos');
  sheet.getRange(subRow, 4, 1, 2).setFormulas([['=SUM(D' + payFirst + ':D' + payLast + ')', '=SUM(E' + payFirst + ':E' + payLast + ')']]);
  sheet.getRange(ongkirRow, 1).setValue('Ongkos kirim (semua order)');
  sheet.getRange(ongkirRow, 5).setFormula('=IF($B$2="' + REKAP_ALL + '",SUM(' + rng['Ongkir'] + '),SUMIFS(' + rng['Ongkir'] + ',' + rng['Batch'] + ',$B$2))');
  sheet.getRange(grandRow, 1).setValue('Total dibayarkan ke Ori');
  sheet.getRange(grandRow, 5).setFormula('=E' + subRow + '+E' + ongkirRow);
  sheet.getRange(subRow, 1, 1, 5).setFontWeight('bold');
  sheet.getRange(grandRow, 1, 1, 5).setFontWeight('bold').setBackground('#ede9fe');
  sheet.getRange(payFirst, 3, grandRow - payFirst + 1, 3).setNumberFormat('#,##0').setHorizontalAlignment('right');
  sheet.getRange(payFirst, 4, payOptions.length + 1, 1).setHorizontalAlignment('center');

  // Looks
  sheet.getRange(first, 4, options.length + 1, SIZES.length + 1).setNumberFormat('0;-0;"-"').setHorizontalAlignment('center');
  sheet.getRange(r + 1, 4, summary.length, 1).setNumberFormat('0;-0;"-"').setHorizontalAlignment('center');
  sheet.getRange(first, totalCol, options.length, 1).setFontWeight('bold');
  sheet.setFrozenRows(HEAD_ROW);
  sheet.setColumnWidth(1, 120);
  sheet.setColumnWidth(2, 110);
  sheet.setColumnWidth(3, 110);
  Logger.log('OK: tab "' + REKAP_SHEET_NAME + '" rebuilt: ' + options.length + ' options x ' + SIZES.length + ' sizes.');
}

/**
 * Simple trigger (runs automatically when someone edits the sheet). When the Status of an order row is
 * changed in the Orders sheet, the other rows of the same order get the same Status, so it is enough to
 * edit one row. Never blocks the edit if something goes wrong.
 */
function onEdit(e) {
  let lock = null;
  try {
    const range = e && e.range;
    if (!range) return;
    const sheet = range.getSheet();
    if (sheet.getName() !== SHEET_NAME) return;
    const header = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
    const statusCol = header.indexOf('Status') + 1;
    const idCol = header.indexOf('Order ID') + 1;
    if (!statusCol || !idCol) return;
    if (range.getColumn() > statusCol || range.getLastColumn() < statusCol) return; // edit doesn't include Status
    const firstEdited = Math.max(range.getRow(), 2);
    const lastEdited = range.getLastRow();
    const lastRow = sheet.getLastRow();
    if (lastEdited < firstEdited || lastRow < 2) return;

    lock = LockService.getScriptLock();
    if (!lock.tryLock(5000)) return;

    const n = lastRow - 1;
    const ids = sheet.getRange(2, idCol, n, 1).getValues();
    const statuses = sheet.getRange(2, statusCol, n, 1).getValues();
    const wanted = {}; // order id -> status typed in the edited row(s)
    for (let row = firstEdited; row <= Math.min(lastEdited, lastRow); row++) {
      const id = String(ids[row - 2][0]).trim();
      if (id) wanted[id] = statuses[row - 2][0];
    }
    let changed = false;
    statuses.forEach((s, i) => {
      const id = String(ids[i][0]).trim();
      if (id && Object.prototype.hasOwnProperty.call(wanted, id) && s[0] !== wanted[id]) { s[0] = wanted[id]; changed = true; }
    });
    if (changed) sheet.getRange(2, statusCol, n, 1).setValues(statuses);
  } catch (err) {
    // never get in the way of a manual edit
  } finally {
    if (lock) { try { lock.releaseLock(); } catch (err2) { /* ignore */ } }
  }
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}
