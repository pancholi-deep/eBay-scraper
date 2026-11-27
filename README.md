# eBay Store to Excel

Scrape the visible active listings from the three configured eBay.de stores and save them into **one Excel workbook with one worksheet per store**. The script uses your regular installed Chrome browser, captures the rendered store pages, and parses the saved HTML locally.

It does not bypass CAPTCHA or other access controls. If eBay displays a security challenge, complete it manually in the Chrome window.

## 1. Install dependencies

```bash
python3 -m venv .venv
source .venv/bin/activate
pip install -r requirements.txt
```

An installed Google Chrome or Chromium browser is required.

## 2. Scrape all three stores into one workbook

Run this command without any store URL arguments:

```bash
python ebay_store_to_excel.py --output ebay_all_stores.xlsx
```

The configured stores and worksheet names are:

1. `ETVGG` — etvggmbhersatzteilehausgerate
2. `K11` — k11ersatzteilshop
3. `Ersatzteilwelt24` — ersatzteilwelt24

For each store, Chrome opens and waits for you to press Enter in the terminal after the store page is visible (and any cookie/security prompts have been handled). It then visits the available listing pages, saves the HTML in a separate subfolder, and moves on to the next store. At the end it creates one workbook containing all three worksheets.

The script requests up to 240 listings per page and follows the store's next-page links until no next page is found. `--max-pages` is a safety limit per store (default 100); increase it if a store has more pages:

```bash
python ebay_store_to_excel.py --max-pages 200 --output ebay_all_stores.xlsx
```

## 3. Useful options

- `--max-pages 5` — limit pages per store (default 100).
- `--page-size 120` — request a smaller page size (default 240).
- `--html-dir captured_pages` — change the root folder for saved HTML.
- `--profile-dir ./my-ebay-chrome-profile` — change the dedicated Chrome profile root.
- `--chrome-path /path/to/google-chrome` — specify Chrome if it is not on PATH.
- `--output products.xlsx` — choose the workbook filename.

You can also pass one or more custom store URLs instead of using the three defaults:

```bash
python ebay_store_to_excel.py "https://www.ebay.de/str/k11ersatzteilshop" "https://www.ebay.de/str/ersatzteilwelt24" --output selected_stores.xlsx
```

## 4. Rebuild the workbook from captured HTML

Captured pages are retained in separate folders, for example `saved_ebay_pages/K11/`. If you need to rebuild the workbook without reopening Chrome, use:

```bash
python ebay_store_to_excel.py --parse-only --output ebay_all_stores.xlsx
```

For parse-only mode, the script expects one subfolder per configured store (`ETVGG`, `K11`, `Ersatzteilwelt24`) under `saved_ebay_pages/`.

## Workbook contents

Each worksheet contains image thumbnails when downloadable, product ID, title, price, condition (when displayed), product URL, image URL, and source HTML filename. If an image cannot be downloaded, its URL remains in the sheet. Generic eBay stock-placeholder images are skipped.

## Notes

- “All items” means all listing pages that eBay exposes through the store's pagination at scrape time. The safety limit is `--max-pages`; the script stops earlier when it cannot find a next-page link.
- eBay may change its page markup or pagination behavior. Check the page counts and product totals printed in the terminal.
- Respect eBay's terms and reasonable request rates. The script does not attempt to defeat security challenges.
