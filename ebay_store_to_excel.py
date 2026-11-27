#!/usr/bin/env python3
"""Capture eBay store pages in Chrome, parse saved HTML, and export Excel."""

import argparse
import io
import re
import shutil
import subprocess
import time
from pathlib import Path
from urllib.parse import parse_qsl, urlencode, urljoin, urlsplit, urlunsplit

import requests
from bs4 import BeautifulSoup
from openpyxl import Workbook
from openpyxl.drawing.image import Image as ExcelImage
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from PIL import Image as PILImage
from playwright.sync_api import TimeoutError as PlaywrightTimeoutError
from playwright.sync_api import sync_playwright


def make_page_url(store_url: str, page_number: int, page_size: int) -> str:
    parts = urlsplit(store_url)
    query = dict(parse_qsl(parts.query, keep_blank_values=True))
    query.update({"_pgn": str(page_number), "_ipg": str(page_size)})
    return urlunsplit((parts.scheme, parts.netloc, parts.path, urlencode(query), parts.fragment))


def find_chrome(explicit_path: str | None = None) -> str:
    if explicit_path:
        return explicit_path
    for name in ("google-chrome", "google-chrome-stable", "chrome", "chromium", "chromium-browser"):
        path = shutil.which(name)
        if path:
            return path
    raise SystemExit("Could not find Chrome/Chromium. Install Google Chrome or pass --chrome-path.")


def launch_chrome(chrome_path: str, profile_dir: Path, port: int, start_url: str) -> subprocess.Popen:
    profile_dir.mkdir(parents=True, exist_ok=True)
    command = [
        chrome_path,
        f"--remote-debugging-port={port}",
        f"--user-data-dir={profile_dir.resolve()}",
        "--no-first-run",
        "--no-default-browser-check",
        "--new-window",
        start_url,
    ]
    return subprocess.Popen(command, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)


def wait_for_chrome(playwright, port: int, timeout_seconds: int = 30):
    endpoint = f"http://127.0.0.1:{port}"
    deadline = time.time() + timeout_seconds
    last_error = None
    while time.time() < deadline:
        try:
            browser = playwright.chromium.connect_over_cdp(endpoint, timeout=3000)
            return browser
        except Exception as exc:  # Chrome may need a moment to start.
            last_error = exc
            time.sleep(0.5)
    raise RuntimeError(f"Could not connect to Chrome on port {port}: {last_error}")


def capture_pages(store_url: str, max_pages: int, page_size: int, html_dir: Path,
                  profile_dir: Path, chrome_path: str, port: int) -> list[Path]:
    html_dir.mkdir(parents=True, exist_ok=True)
    saved_files = []
    chrome_process = None

    with sync_playwright() as p:
        # Launch a normal installed Chrome with a dedicated persistent profile,
        # then attach through Chrome DevTools Protocol.
        first_url = make_page_url(store_url, 1, page_size)
        chrome_process = launch_chrome(chrome_path, profile_dir, port, first_url)
        browser = None
        try:
            browser = wait_for_chrome(p, port)
            context = browser.contexts[0]
            page = context.pages[0] if context.pages else context.new_page()
            page.set_default_timeout(20000)

            print("\nChrome has opened directly on the eBay store page.")
            print("If eBay asks you to accept cookies, sign in, or complete a security check, do that in the Chrome window.")
            input("When the store page is visible, press Enter here to start capturing pages... ")

            current_url = first_url
            for page_number in range(1, max_pages + 1):
                print(f"\nLoading listing page {page_number}/{max_pages}...")
                response = page.goto(current_url, wait_until="domcontentloaded", timeout=60000)
                try:
                    page.locator("li.s-item, .s-item__wrapper, .s-card, li.s-card, [data-testid*=item], .str-item-card").first.wait_for(timeout=12000)
                except PlaywrightTimeoutError:
                    pass

                # Always preserve the rendered page, even if our selectors do not
                # recognize the store's card layout. This makes selector debugging possible.
                page.wait_for_timeout(2500)
                body_text = page.locator("body").inner_text(timeout=10000) if page.locator("body").count() else ""
                lower_body = body_text.lower()
                if any(word in lower_body for word in ("captcha", "robot check", "security check", "verify you are")):
                    print("A browser security check appears to be present. Complete it in Chrome, then press Enter.")
                    input("Press Enter after the normal store page is visible... ")
                    page.wait_for_timeout(2500)

                # Scroll in increments so lazy-loaded product images have a chance to appear.
                page.evaluate("""async () => {
                    const step = Math.max(500, Math.floor(window.innerHeight * 0.8));
                    for (let y = 0; y < document.body.scrollHeight; y += step) {
                        window.scrollTo(0, y);
                        await new Promise(resolve => setTimeout(resolve, 180));
                    }
                    window.scrollTo(0, 0);
                }""")
                page.wait_for_timeout(700)

                html_file = html_dir / f"page_{page_number:03d}.html"
                html_file.write_text(page.content(), encoding="utf-8")
                saved_files.append(html_file)

                selectors = ["li.s-item", ".s-item__wrapper", ".s-card", "li.s-card",
                             "[data-testid*=item]", ".str-item-card", ".store-item-card"]
                counts = {selector: page.locator(selector).count() for selector in selectors}
                item_links = page.locator('a[href*="/itm/"]').count()
                detected = max(counts.values(), default=0)
                print(f"Saved {html_file}; candidate card counts: {counts}; product links: {item_links}.")
                if detected == 0:
                    debug_html = html_dir / "debug_page.html"
                    debug_png = html_dir / "debug_page.png"
                    debug_html.write_text(page.content(), encoding="utf-8")
                    try:
                        page.screenshot(path=str(debug_png), full_page=True)
                    except Exception:
                        pass
                    status = response.status if response else "unknown"
                    print(f"No known product-card markup found (HTTP status: {status}).")
                    print(f"Page title: {page.title()}")
                    print(f"Final URL: {page.url}")
                    print(f"Visible text preview: {body_text[:1200]!r}")
                    print(f"Diagnostic files saved: {debug_html} and {debug_png}")
                    print("Stopping so we can inspect the actual store-page markup rather than guess selectors.")
                    break

                # Stop at the end rather than repeatedly capturing the last page.
                if page_number >= max_pages:
                    break
                next_hrefs = page.locator(
                    'a[aria-label*="Next" i], a[aria-label*="Weiter" i], '
                    'a.pagination__next, a[rel="next"]'
                ).evaluate_all("els => els.filter(a => a.href).map(a => a.href)")
                if next_hrefs:
                    current_url = urljoin(page.url, next_hrefs[0])
                    continue

                # Fallback: choose the smallest page number greater than the
                # current one from visible pagination links.
                page_hrefs = page.locator('a[href*="_pgn="]').evaluate_all(
                    "els => els.filter(a => a.href).map(a => a.href)"
                )
                candidates = []
                for href in page_hrefs:
                    match = re.search(r"[?&]_pgn=(\d+)", href)
                    if match and int(match.group(1)) > page_number:
                        candidates.append((int(match.group(1)), href))
                if candidates:
                    current_url = urljoin(page.url, min(candidates)[1])
                else:
                    print("No next-page link found; assuming this is the last page.")
                    break

            return saved_files
        finally:
            if browser:
                try:
                    browser.close()
                except Exception:
                    pass
            if chrome_process and chrome_process.poll() is None:
                chrome_process.terminate()
                try:
                    chrome_process.wait(timeout=5)
                except subprocess.TimeoutExpired:
                    chrome_process.kill()


def clean_text(node) -> str:
    return " ".join(node.get_text(" ", strip=True).split()) if node else ""


def parse_saved_html(html_files: list[Path]) -> list[dict]:
    """Parse both eBay storefront cards and standard eBay search-result cards."""
    products = {}

    for html_file in html_files:
        soup = BeautifulSoup(html_file.read_text(encoding="utf-8", errors="ignore"), "html.parser")

        # K11 and other modern eBay storefronts use .str-item-card.
        # Standard eBay search pages use li.s-item / .s-item__wrapper.
        store_cards = soup.select(".str-item-card")
        search_cards = soup.select("li.s-item") or soup.select(".s-item__wrapper")
        cards = store_cards if store_cards else search_cards

        for card in cards:
            is_store_card = "str-item-card" in (card.get("class") or [])

            if is_store_card:
                title_node = (
                    card.select_one(".str-item-card__property-title")
                    or card.select_one(".str-card-title")
                    or card.select_one("h3")
                )
                price_node = (
                    card.select_one(".str-item-card__property-displayPrice")
                    or card.select_one(".str-item-card__property-block")
                )
                link_node = card.select_one("a.str-item-card__link") or card.select_one("a[href*='/itm/']")
                image_node = card.select_one('img[data-testid="str-img"]') or card.select_one("img")
                condition_node = (
                    card.select_one(".str-item-card__property-condition")
                    or card.select_one("[class*='condition']")
                )
                product_id = ""
                card_id = card.get("id", "")
                if card_id.startswith("ig-"):
                    product_id = card_id[3:]
            else:
                title_node = card.select_one(".s-item__title")
                price_node = card.select_one(".s-item__price")
                link_node = card.select_one("a.s-item__link") or card.select_one("a[href*='/itm/']")
                image_node = card.select_one("img.s-item__image-img") or card.select_one("img")
                condition_node = card.select_one(".SECONDARY_INFO")
                product_id = ""

            title = clean_text(title_node)
            if not title or title.lower() in {"shop on ebay", "new listing"}:
                continue

            product_url = ""
            if link_node:
                product_url = (link_node.get("href") or "").strip()
            if not product_url or "/itm/" not in product_url:
                continue

            # Remove tracking/query parameters from the product URL while retaining
            # the stable eBay item path.
            product_url = product_url.split("?")[0].split("#")[0]
            if not product_id:
                match = re.search(r"/itm/(?:[^/]+/)?(\d{9,15})", product_url)
                if match:
                    product_id = match.group(1)

            price = clean_text(price_node)
            condition = clean_text(condition_node)

            image_url = ""
            if image_node:
                # Prefer the picture's actual responsive source when available.
                picture = image_node.find_parent("picture")
                source_node = picture.select_one("source[srcset]") if picture else None
                srcset = (source_node.get("srcset", "") if source_node else "") or image_node.get("srcset", "")
                if srcset:
                    image_url = srcset.split(",")[-1].strip().split(" ")[0]
                if not image_url:
                    image_url = (
                        image_node.get("src")
                        or image_node.get("data-src")
                        or image_node.get("data-lazy-src")
                        or ""
                    )
                if image_url.startswith("//"):
                    image_url = "https:" + image_url

            # Ignore eBay's generic stock placeholder rather than embedding it as
            # the product image. Keep the URL blank if no actual photo is present.
            if "stockimage" in image_url.lower():
                image_url = ""

            products.setdefault(product_url, {
                "product_id": product_id,
                "title": title,
                "price": price,
                "condition": condition,
                "product_url": product_url,
                "image_url": image_url,
                "source_html": html_file.name,
            })

    return list(products.values())

def download_image(url: str, session: requests.Session):
    if not url or not url.startswith("http"):
        return None
    try:
        response = session.get(url, timeout=15)
        response.raise_for_status()
        image = PILImage.open(io.BytesIO(response.content)).convert("RGB")
        image.thumbnail((110, 85))
        output = io.BytesIO()
        image.save(output, format="PNG")
        output.seek(0)
        return output
    except Exception:
        return None


def add_products_sheet(workbook: Workbook, sheet_name: str, products: list[dict], session: requests.Session):
    sheet = workbook.create_sheet(title=sheet_name[:31])
    sheet.append(["Image", "Product ID", "Product title", "Price", "Condition", "Product URL", "Image URL", "Source HTML"])
    for cell in sheet[1]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="243B53")
        cell.alignment = Alignment(vertical="center")

    for row_number, item in enumerate(products, start=2):
        sheet.cell(row_number, 2, item.get("product_id", ""))
        sheet.cell(row_number, 3, item["title"])
        sheet.cell(row_number, 4, item["price"])
        sheet.cell(row_number, 5, item["condition"])
        sheet.cell(row_number, 6, item["product_url"])
        sheet.cell(row_number, 7, item["image_url"])
        sheet.cell(row_number, 8, item["source_html"])
        sheet.cell(row_number, 6).hyperlink = item["product_url"]
        sheet.cell(row_number, 6).style = "Hyperlink"
        image_data = download_image(item["image_url"], session)
        if image_data:
            picture = ExcelImage(image_data)
            picture.width, picture.height = 100, 78
            sheet.add_image(picture, f"A{row_number}")
            sheet.row_dimensions[row_number].height = 60
        if row_number % 25 == 0:
            print(f"[{sheet_name}] Prepared Excel rows: {row_number - 1}/{len(products)}")

    for col, width in {1: 16, 2: 18, 3: 58, 4: 18, 5: 20, 6: 58, 7: 58, 8: 22}.items():
        sheet.column_dimensions[get_column_letter(col)].width = width
    sheet.freeze_panes = "A2"
    sheet.auto_filter.ref = sheet.dimensions


def export_excel(store_products: list[tuple[str, list[dict]]], output_file: Path):
    workbook = Workbook()
    default_sheet = workbook.active
    workbook.remove(default_sheet)
    session = requests.Session()
    session.headers.update({"User-Agent": "Mozilla/5.0"})

    for sheet_name, products in store_products:
        add_products_sheet(workbook, sheet_name, products, session)

    output_file.parent.mkdir(parents=True, exist_ok=True)
    workbook.save(output_file)
    print(f"Excel file saved: {output_file.resolve()}")


DEFAULT_STORES = [
    ("ETVGG", "https://www.ebay.de/str/etvggmbhersatzteilehausgerate?_trksid=p3542580.m47492.l74602"),
    ("K11", "https://www.ebay.de/str/k11ersatzteilshop?_trksid=p3542580.m47492.l74602"),
    ("Ersatzteilwelt24", "https://www.ebay.de/str/ersatzteilwelt24?_trksid=p3542580.m47492.l74602"),
]


def safe_folder_name(name: str) -> str:
    return re.sub(r"[^A-Za-z0-9_-]+", "_", name).strip("_") or "store"


def main():
    parser = argparse.ArgumentParser(
        description="Capture all available listings from three eBay stores into one Excel workbook (one sheet per store)."
    )
    parser.add_argument("store_urls", nargs="*", help="Optional eBay store URLs. If omitted, the three configured stores are scraped.")
    parser.add_argument("--max-pages", type=int, default=100, help="Safety limit per store; scraping stops earlier when no next page exists (default: 100).")
    parser.add_argument("--page-size", type=int, default=240, help="Requested products per listing page (default: 240).")
    parser.add_argument("--output", default="ebay_all_stores.xlsx", help="Output Excel workbook filename.")
    parser.add_argument("--html-dir", default="saved_ebay_pages", help="Root folder for captured HTML pages.")
    parser.add_argument("--profile-dir", default=".chrome-ebay-profile", help="Dedicated Chrome profile folder.")
    parser.add_argument("--chrome-path", default=None, help="Optional path to Chrome executable.")
    parser.add_argument("--debug-port", type=int, default=9222, help="Local Chrome debugging port.")
    parser.add_argument("--parse-only", action="store_true", help="Parse existing HTML. For multiple stores, expects one subfolder per store name.")
    args = parser.parse_args()

    if args.max_pages < 1 or args.page_size < 1:
        parser.error("--max-pages and --page-size must be positive.")

    if args.store_urls:
        stores = [(f"Store{i}", url) for i, url in enumerate(args.store_urls, start=1)]
    else:
        stores = DEFAULT_STORES

    for name, url in stores:
        if not re.match(r"^https?://www\.ebay\.[^/]+/str/", url):
            parser.error(f"Invalid eBay store URL for {name}: {url}")

    root_html_dir = Path(args.html_dir)
    store_products = []
    for store_name, store_url in stores:
        store_html_dir = root_html_dir / safe_folder_name(store_name)
        print(f"\n{'=' * 72}\nStore: {store_name}\nURL: {store_url}\n{'=' * 72}")

        if args.parse_only:
            # Backward compatibility: for a single explicitly supplied URL, also
            # accept the old flat saved_ebay_pages/page_*.html layout.
            if len(stores) == 1 and not store_html_dir.exists():
                html_dir = root_html_dir
            else:
                html_dir = store_html_dir
            html_files = sorted(html_dir.glob("page_*.html"))
            print(f"Parse-only mode: found {len(html_files)} HTML pages in {html_dir.resolve()}.")
        else:
            html_files = capture_pages(
                store_url, args.max_pages, args.page_size, store_html_dir,
                Path(args.profile_dir) / safe_folder_name(store_name),
                find_chrome(args.chrome_path), args.debug_port
            )

        products = parse_saved_html(html_files)
        print(f"{store_name}: parsed {len(products)} unique products from {len(html_files)} pages.")
        if not products:
            print(f"WARNING: no products found for {store_name}; its worksheet will still be created.")
        store_products.append((store_name, products))

    if not any(products for _, products in store_products):
        raise SystemExit("No products were found in any store; no Excel workbook was created.")
    export_excel(store_products, Path(args.output))

if __name__ == "__main__":
    main()
