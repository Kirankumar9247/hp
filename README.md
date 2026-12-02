# Milk Billing

A mobile-first, single-page milk billing app built with plain HTML, CSS and JavaScript. No backend, account, database or localStorage. **Your .xlsx workbook is the only persistent business-data storage.** The service worker caches app files and the CDN Excel library, never workbooks or orders.

## Run

- Quick use: open `index.html` in a modern browser while online, then select `Milk Billing - tested.xlsx` with **Open Latest Excel File**. Installation and offline caching do not work from `file://`.
- Recommended: upload all files to a GitHub repository and enable **Settings → Pages → Deploy from a branch**. Open the resulting HTTPS URL.
- Local preview: run `python -m http.server 8000` in this folder, then open `http://localhost:8000`. This serves static files only; it is not an application backend. Phone access via a computer's plain HTTP LAN address does not enable service workers; use HTTPS hosting for phone installation.

Keep `index.html`, `style.css`, `script.js`, `manifest.json`, `sw.js`, `icon-192.png`, `icon-512.png` and `Milk Billing - tested.xlsx` together. The additional manifest, service worker and icons enable the requested PWA. No build or package installation is needed.

## Install on a phone / use offline

1. Visit the hosted HTTPS app while online. Wait for **Ready offline** before disconnecting. This confirms the app and Excel library were cached.
2. Android Chrome: browser menu → **Install app** or **Add to Home screen**.
3. iPhone Safari: Share → **Add to Home Screen** → Add. Menu wording may vary by OS version.
4. Launch from the home screen. Keep your workbook downloaded locally in Files/Downloads so it is also available offline. Cloud-only files may not be accessible without a connection.

Offline use works after successful initial caching, without installing the app. Clearing browser/site data or OS cache eviction removes offline assets; visit online again to restore them. After changing app assets, increment the cache version in `sw.js`; close existing app tabs and reopen to activate the update.

## Daily workflow

1. The app opens the supplied `Milk Billing - tested.xlsx` when served online. On later visits, use **Open Latest Excel File** to select your latest downloaded copy so earlier dates are included. When opening `index.html` directly or working offline, select the file manually. The workbook must load before calculating or saving.
2. Edit prices, add brands or delete a brand after confirmation. Download after price-table changes to persist them. Deleting a brand does not change historical bills.
3. Paste the order, one brand and quantity per line. Tap **Calculate Bill**. Correct all red error messages before proceeding.
   Use **View Excel Sheet** to inspect the current bills and brand prices. The view includes edits that still need downloading; swipe sideways for more columns and use the row buttons for long sheets.
   In the sheet view, use **Edit bill** to load a saved entry into the order box, recalculate it and download the replacement. **Delete bill** removes one saved two-row entry after confirmation and downloads the revised workbook. Edits use current brand prices; always replace your old downloaded file with the new one.
4. Review the amounts and tap **Save Bill & Download Excel**. The date uses your device's local calendar date at save time.
5. If today's bill exists, choose **Replace**, **Add anyway** or **Cancel**. Replace updates the most recent block for today; earlier blocks remain intact.
6. **Download the updated Excel file and replace the old one.** Every export requests the filename `Milk Billing - tested.xlsx`. Browsers may add `(1)` or offer a file preview: use Save to Files/Downloads and replace or rename the file yourself. Use **Download Updated Excel** to retry a cancelled download without saving a duplicate bill.

Changes live only in memory until exported. Closing/reloading can lose them; mobile browsers do not reliably show exit warnings. A download request cannot prove that the file was saved. Keep the completed download before closing the app. The bundled workbook is a starter copy and does not update itself; on the next visit, reopen your latest downloaded copy. Browsers cannot write directly to the source file path on mobile.

## Input and calculations

Default prices in Rs per liter: J 68, H 61, T 60, HF 81, C 42, 10Rs. curd 40.

```text
J.     10.
H.     2.
T      2
HF     2
C.     5
10Rs. curd  5
```

The last number is the quantity; separate it from the brand with whitespace. Blank lines, extra spaces, tabs, case differences and stray dots are tolerated. Trailing commas/colons/semicolons/exclamation/question marks on brand names are ignored. Internal spaces and digits in names are preserved. Repeated brands are combined in first-appearance order. Quantities must be positive decimal numbers with up to six decimal places; use a decimal point, not a comma. Prices are non-negative with up to two decimal places. Duplicate names are checked using the same normalization as order matching.

Each brand's amount is rounded to the nearest paise, then amounts are summed. **The example above totals 26 liters and Rs 1,494.00 with the supplied prices**, not Rs 1,650.00: 680 + 122 + 120 + 162 + 210 + 200 = 1,494.

## Workbook layout

- There is **one sheet**, named `Milk Billing`. Bills start at column A. The `Brand` and `PricePerLiter` table sits to the right of the widest bill, with one empty column between them. It moves farther right if a later bill contains more brands.
- Each bill occupies exactly two rows, with no blank rows between bills. Header row: `Date`, the brands entered that day, `Total Liters`, `Total Amount`. Value row: `YYYY-MM-DD`, each brand's liters, total liters, total amount. Brand headers are bold on light green; the total amount is bold with two decimals.
- New bills append after the last bill. Replace substitutes exactly the selected two-row block, including when its brand count changes.
- Only a workbook with the single `Milk Billing` sheet is accepted. Use the supplied file or its latest downloaded copy. Imported bill rows must use this two-row structure and text dates; incompatible layouts are rejected without replacing the open workbook.
- Import accepts `.xlsx` files up to 10 MB. Use workbooks you trust. This app uses the requested [xlsx-js-style library](https://github.com/gitbrent/xlsx-js-style) at a pinned CDN version for styled exports.

## Checks

Run `node script.js --self-test` (Node required only for this check). It tests parsing, decimal and repeated quantities, invalid inputs, duplicate brands, default totals and the two-row output structure.

For a device smoke test: open the supplied workbook, paste the example, save it, reopen the download, edit a price and save again. Test Replace and Add anyway; verify earlier days remain unchanged. Reload offline after **Ready offline**, select the locally stored workbook and repeat. Check 360px and 430px widths plus desktop, and confirm a cancelled download can be retried.
