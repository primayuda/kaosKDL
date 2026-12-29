# Order Kaos Jalanjalan BiSa!

Static order form (`index.html` + `images/`) that saves orders to a Google Sheet via Apps Script.

## 1. Google Sheet + Apps Script

1. Create a new Google Sheet (e.g. "Order Kaos KDL").
2. **Extensions > Apps Script**. Replace the contents of `Code.gs` with `apps-script/Code.gs`. Save.
3. In the function dropdown pick `setup` and click **Run**. Approve the permission prompt
   (Advanced > Go to project > Allow). This creates the `Orders` tab with headers.
4. **Deploy > New deployment** > type **Web app**:
   - Execute as: **Me**
   - Who has access: **Anyone**
5. Copy the Web app URL (ends with `/exec`).
6. Open the URL in a browser - you should see `{"result":"ok",...}`.

> When you change `Code.gs` later, use **Deploy > Manage deployments > Edit > Version: New version**
> so the same URL keeps working. "New deployment" creates a different URL.

## 1b. Spam protection (Cloudflare Turnstile + limits)

The script only accepts orders that carry a valid Turnstile token, so scripts hitting the URL directly are rejected.

1. Cloudflare dashboard > **Turnstile** > **Add widget**. Hostnames: `kdl.or.id` (add `localhost` while testing).
   Widget mode: Managed. Copy the **Site key** and **Secret key**.
2. Apps Script > **Project Settings** (gear) > **Script Properties** > add `TURNSTILE_SECRET` = your **secret key**.
   Never put the secret in the code or in git.
3. In `index.html`, the `data-sitekey` value of `<div class="cf-turnstile">` is set to the production site key
   (`0x4AAAAAAHELsmxlAB8qIeOA`). The site key is public. If you create a new widget, replace it here.
   Never put the secret key in the repo.
4. The script now calls an external service, so Google asks for a new permission. In the editor pick
   `checkConfig` and click **Run**, approve the permission, and read the **Execution log**: it should say
   `OK: secret key is valid ...`. Then **Deploy > Manage deployments > Edit > New version > Deploy**.
5. Verify the deployment: open the `/exec` URL. It should show `"version":"2026-12-27-turnstile","captcha":true`.
   An older deployment shows no `version`.

Limits (constants at the top of `Code.gs`):

| Setting | Default | Effect |
|---|---|---|
| `DUPLICATE_WINDOW_SEC` | 600 | Same phone + same material/design/size/quantity within 10 min is rejected |
| `MAX_ORDERS_PER_PHONE_PER_HOUR` | 5 | Orders per WhatsApp number per hour |
| `MAX_ORDERS_PER_HOUR` | 100 | Successful orders for the whole site per hour |

Rejected orders don't count toward the limits. Limits are kept in Apps Script's cache, so they reset if Google clears it.

## 1c. Multiple shirts per order

Customers build a basket: pick material, design, size and quantity, then **Tambah ke Pesanan**, and repeat
for other shirts. Adding the same shirt again just increases its quantity.

In the sheet, **each shirt is its own row** and all rows of one order share the same `Order ID`, timestamp and
customer details. To count shirts per design/size, filter or pivot on `Bahan`, `Desain`, `Ukuran` and sum `Jumlah`.
To see one customer's order, filter by `Order ID`.

### Prices and amount due

The page shows a subtotal per shirt, a basket subtotal, and (once the province is chosen) a **Total Pembayaran**
including shipping. The script recalculates everything itself, so the sheet never trusts amounts from the browser.

| Column | Where | Meaning |
|---|---|---|
| `Lengan` | every row | `Pendek` (standard) or `Panjang` (tangan panjang) |
| `Harga Satuan` | every row | Price of one shirt: Katun 130.000 / Jersey 150.000, **plus 10.000 for tangan panjang** |
| `Subtotal` | every row | `Harga Satuan` x `Jumlah` |
| `Ongkir` | **first row of the order only** | Flat shipping per order: 20.000 for Jakarta, Jawa Barat/Tengah/Timur, DI Yogyakarta, Banten; 30.000 for everything else |
| `Kode Unik` | **first row of the order only** | Random discount of Rp 1-999 (see below) |
| `Total Bayar` | **first row of the order only** | `Subtotal` + `Ongkir` - `Kode Unik`, i.e. the exact amount the customer must transfer |

`Ongkir`, `Kode Unik` and `Total Bayar` are only on the first row so that summing a column never counts them twice.
To match a bank transfer, filter `Total Bayar` for the amount.

### Batches

Every row has a `Batch` column (on every row of an order, so you can filter or pivot on it). The label comes from
the date the order was placed (Asia/Jakarta time): orders up to and including **11 January 2027** are `Batch 1`, and
later orders are `Batch 2` automatically, so nothing depends on remembering to redeploy at midnight.

The first time the script runs after this was added (`setup()` or the next order), existing orders in the sheet are
labelled from their `Timestamp`. Rows that already have a label are never changed.

To open the next batch, edit `BATCHES` and `BATCH_AFTER_LAST` at the top of `Code.gs`, for example:

```js
const BATCHES = [
  { name: 'Batch 1', lastOrderDate: '2027-01-11' },
  { name: 'Batch 2', lastOrderDate: '2027-02-28' }
];
const BATCH_AFTER_LAST = 'Batch 3';
```

then deploy a **New version**, and update the deadline text in `index.html`.

### Rekap tab (how many of each option and size)

Run **`setupRekap`** once from the Apps Script editor (select it > **Run**) to create a second tab named `Rekap`:
one row for every option (material, design, sleeve) and one column per size (XS to XXXXL), with row and column
totals and a small summary per material and per sleeve. Options nobody ordered show as `-`, which is handy for
the production order.

- Pick the **Batch** in cell `B2` (`Semua`, `Batch 1`, `Batch 2`). The tab is made of live formulas, so it updates
  by itself when orders arrive; nothing runs per order.
- The **Cek** line compares the table total with the total `Jumlah` in `Orders`. A tick means they match. A warning
  means `Orders` has an option that is not in the table (for example a design added later): run `setupRekap` again.
- `setupRekap` rebuilds the tab from scratch every time, so don't type in it. Run it again after adding a design
  in `DESIGNS` or a batch in `BATCHES`. It also fills `Lengan` with `Pendek` on orders placed before the sleeve
  option existed.
- Under the summary, **Pembayaran ke Ori** shows what to pay the shirt maker: shirts per material and sleeve times her
  price, plus the shipping costs of all orders (the same Batch filter applies). Her prices are in `MAKER_PRICES` in
  `Code.gs`; change them there and run `setupRekap` again.
- Test orders count until you delete their rows from `Orders`.

### Status follows the order

`Status` is on every row of an order. When you change it on **any** row in the `Orders` tab (also with a paste or
fill-down), the other rows of the same order get the same value automatically (`onEdit` in `Code.gs`, no setup
needed). It only reacts to edits made by hand in the sheet. A cleared Status is copied too.

### Kode unik (unique transfer amount)

Every order gets a random discount of Rp 1 to 999, so each unpaid order has its own exact amount. A bank statement
line of "Rp 169.877" then identifies the order immediately, even when many orders are for the same shirts.

- The code is chosen by the script (under the script lock), never by the browser, and is never equal to the amount of
  another **unpaid** order. An order is unpaid while its `Status` is `Baru` (`UNPAID_STATUS` in `Code.gs`).
  **Change the Status when you have received the payment** (for example to `Lunas`), so that amount can be reused.
- The page can't show the final amount before sending, because the code is picked at that moment. The payment
  summary says so; the success message then shows the exact amount, with copy buttons.
- Change the range with `KODE_UNIK_MAX` in `Code.gs`.

### Confirmation email

When the customer fills in the optional **Email** field, the script emails them the order summary: every shirt with
its price, subtotal, shipping, kode unik, the **exact amount to transfer**, the bank account, the delivery address, and
the same WhatsApp confirmation link as the button on the page. The result is written to the `Status Email` column of
the first row of the order: `Terkirim`, `Tidak ada email`, `Gagal: ...`, or `Dilewati: ...`. A failed email never
fails the order.

- It is sent **from the Google account that owns the script**, with the display name `EMAIL_FROM_NAME`. Customers can
  see that address and may reply to it, so use an account you are happy to expose; the email tells them to use
  WhatsApp for questions.
- **One-time permission:** open the script in the Apps Script editor, select `testEmail` and click **Run**. Accept the
  "send email" permission prompt. A sample confirmation is sent to the owner account; the Execution log shows the
  remaining daily quota. Then deploy a **New version**.
- Limits: Gmail accounts can send about 100 emails a day (Google Workspace about 1,500). When the quota is used up,
  orders are still saved and `Status Email` says why. Each address can receive at most
  `MAX_EMAILS_PER_ADDRESS_PER_DAY` (3) confirmations a day, so the form can't be used to flood someone's inbox.
- The address is validated by the script, and every customer-supplied value is HTML-escaped in the email.
- Bank details, admin WhatsApp and wording live at the top of `Code.gs` (`BANK_*`, `ADMIN_WA`, `EMAIL_FROM_NAME`).
  Keep `ADMIN_WA` in sync with `ADMIN_WA` in `index.html`.

### Payment confirmation

After sending, the success message has a green **Konfirmasi pembayaran via WhatsApp** button. It opens a chat with the
admin (`ADMIN_WA` in `index.html`) pre-filled with the order number, name and exact amount; the customer only attaches
the screenshot of the transfer. Existing sheets get the four columns appended
automatically on the next order. To change prices or shipping, edit `PRICES`, `ONGKIR_JAWA`, `ONGKIR_LUAR_JAWA` and
`PROVINSI_JAWA` in `Code.gs`, and `PRICES`, `ONGKIR_*` and `JAWA` in `index.html`.

**Tangan panjang:** each shirt line has a sleeve option (`Pendek` / `Panjang`). `Panjang` adds
`LENGAN_SURCHARGE.Panjang` (10.000) per shirt, in `Code.gs` and `LENGAN` in `index.html`. The same shirt with
different sleeves is a separate line. Pages cached from before this change send no sleeve and get the standard price.

Size limits (constants at the top of `Code.gs`; the page has matching `MAX_*` values in `index.html`):

| Setting | Default | Meaning |
|---|---|---|
| `MAX_ITEMS_PER_ORDER` | 20 | Different shirt lines in one order |
| `MAX_QTY_PER_ITEM` | 100 | Quantity of one line |
| `MAX_TOTAL_QTY` | 300 | All shirts in one order |

The script validates every line against the allowed materials, designs and sizes (`DESIGNS` in `Code.gs`).
If you add or rename a design, update both `designs` in `index.html` and `DESIGNS` in `Code.gs`.

After changing `Code.gs`, deploy a **new version** and check that the `/exec` URL shows
`"version":"2026-12-28-batch"`. The page and the script should be deployed together; a page cached from before
this change still works because the script accepts the old single-item fields.

## 2. Connect the form

In `index.html`, set:

```js
const SCRIPT_URL = 'https://script.google.com/macros/s/XXXX/exec';
```

## 3. Test locally

```sh
python3 -m http.server 8000
```

Open http://localhost:8000, submit a test order, and check the `Orders` sheet.

## 4. Publish at https://kdl.or.id/kaos

Upload `index.html`, `images/` and `data/` into a `kaos/` folder on the web server:

```
public_html/kaos/index.html
public_html/kaos/images/*.jpg
public_html/kaos/data/wilayah.js
public_html/kaos/data/kodepos.js
```

`data/wilayah.js` holds the province -> city/kabupaten lists (38 provinces, 514 entries). It is
generated from wilayah.id by `python3 tools/fetch_wilayah.py`; re-run that only if you want to refresh it.
`data/kodepos.js` holds the valid postal codes per city/kabupaten (96 KB, ~30 KB gzipped). The form uses it to
check that the postal code belongs to the selected city. It is generated by `python3 tools/build_kodepos.py` from
[mrayhanfadil/kodepos-id](https://github.com/mrayhanfadil/kodepos-id) (MIT, data from nomor.net).
`tools/` does not need to be uploaded.

Image paths are relative, so the page must load as `/kaos/` (with trailing slash). Most servers
redirect `/kaos` to `/kaos/` automatically for folders; if images break, add that redirect.

`image/` (the original flyers) does not need to be uploaded.
