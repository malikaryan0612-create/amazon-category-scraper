import re
import time
import random
import logging
from dataclasses import dataclass
from typing import Optional, List

from playwright.sync_api import sync_playwright, Page, TimeoutError as PWTimeout
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment
from openpyxl.utils import get_column_letter

SEARCH_URL = (
    "https://www.amazon.com/s?i=computers-intl-ship&srs=16225007011"
    "&rh=n%3A16225007011&s=popularity-rank&fs=true&ref=lp_16225007011_sar"
)
PAGES_TO_SCRAPE = 4
OUTPUT_FILE = "amazon_results.xlsx"
HEADLESS = False          # Amazon is more likely to flag headless browsers
MIN_DELAY = 2.0           # polite delay range between page loads (seconds)
MAX_DELAY = 4.5
NAV_TIMEOUT_MS = 30000
MAX_ITEMS_PER_PAGE = None  # cap for testing, e.g. 10; None = no cap

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s  %(levelname)s  %(message)s",
    datefmt="%H:%M:%S",
)
log = logging.getLogger("amazon_scraper")

USER_AGENT = (
    "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
    "(KHTML, like Gecko) Chrome/124.0.0.0 Safari/537.36"
)

# Injected before any page script runs - removes the most common
# automation fingerprints that Amazon's bot detection checks for.
STEALTH_INIT_SCRIPT = """
Object.defineProperty(navigator, 'webdriver', { get: () => undefined });

Object.defineProperty(navigator, 'languages', { get: () => ['en-US', 'en'] });

Object.defineProperty(navigator, 'plugins', {
    get: () => [1, 2, 3, 4, 5].map(() => ({ name: 'Chrome PDF Plugin' }))
});

window.chrome = { runtime: {} };

const originalQuery = window.navigator.permissions.query;
window.navigator.permissions.query = (parameters) => (
    parameters.name === 'notifications'
        ? Promise.resolve({ state: Notification.permission })
        : originalQuery(parameters)
);

Object.defineProperty(navigator, 'hardwareConcurrency', { get: () => 8 });
Object.defineProperty(navigator, 'deviceMemory', { get: () => 8 });
"""


@dataclass
class Listing:
    title: Optional[str] = None
    price: Optional[str] = None
    price_note: Optional[str] = None   
    image_url: Optional[str] = None
    asin: Optional[str] = None
    product_url: Optional[str] = None
    error: Optional[str] = None


def polite_sleep():
    time.sleep(random.uniform(MIN_DELAY, MAX_DELAY))


def human_scroll(page: Page):
    """Scroll down gradually so lazy-loaded images resolve and the page
    behaves like a real user session rather than an instant full-page grab."""
    height = page.evaluate("document.body.scrollHeight")
    step = max(height // 8, 300)
    pos = 0
    while pos < height:
        pos += step
        page.evaluate(f"window.scrollTo(0, {pos})")
        page.wait_for_timeout(random.randint(150, 400))
    page.wait_for_timeout(400)


def is_captcha_page(page: Page) -> bool:
    content = page.content().lower()
    return (
        "enter the characters you see below" in content
        or "type the characters you see in this image" in content
        or "/errors/validatecaptcha" in page.url.lower()
    )


def build_page_url(page_num: int) -> str:
    sep = "&" if "?" in SEARCH_URL else "?"
    return f"{SEARCH_URL}{sep}page={page_num}"


def scrape_page(page: Page, page_num: int) -> List[Listing]:
    url = build_page_url(page_num)
    log.info("Loading page %d: %s", page_num, url)

    try:
        page.goto(url, timeout=NAV_TIMEOUT_MS, wait_until="domcontentloaded")
    except PWTimeout:
        log.warning("Timed out loading page %d", page_num)
        return []

    page.wait_for_timeout(random.randint(1000, 2000))

    if is_captcha_page(page):
        log.error(
            "Amazon served a CAPTCHA page for page %d. Stopping - solve it "
            "manually in the opened browser window, or slow down / use a "
            "proxy, then re-run.", page_num
        )
        return []

    try:
        page.wait_for_selector('div[data-component-type="s-search-result"]', timeout=10000)
    except PWTimeout:
        log.warning("No result items found on page %d (layout may have changed, "
                    "or page didn't load results)", page_num)
        return []

    human_scroll(page)

    cards = page.query_selector_all('div[data-component-type="s-search-result"]')
    log.info("Page %d: found %d result cards", page_num, len(cards))

    if MAX_ITEMS_PER_PAGE:
        cards = cards[:MAX_ITEMS_PER_PAGE]

    results = []
    for card in cards:
        listing = Listing()
        try:
            listing.asin = card.get_attribute("data-asin") or None
            if listing.asin:
                listing.product_url = f"https://www.amazon.com/dp/{listing.asin}"

            # ---- Title: h2's aria-label holds the full product name ----
            h2 = card.query_selector("h2")
            if h2:
                listing.title = h2.get_attribute("aria-label") or h2.text_content()
                if listing.title:
                    listing.title = listing.title.strip()

            # ---- Image ----
            img = card.query_selector("img.s-image")
            if img:
                listing.image_url = img.get_attribute("src")

            # ---- Price: primary offer first ----
            price_el = card.query_selector('div[data-cy="price-recipe"] span.a-offscreen')
            if price_el:
                listing.price = (price_el.text_content() or "").strip()

            # ---- Fallback: "No featured offers available" secondary price ----
            if not listing.price:
                secondary = card.query_selector('div[data-cy="secondary-offer-recipe"]')
                if secondary:
                    price_span = secondary.query_selector("span.a-color-base")
                    if price_span:
                        listing.price = (price_span.text_content() or "").strip()
                    note_span = secondary.query_selector("span.a-color-secondary")
                    if note_span:
                        listing.price_note = (note_span.text_content() or "").strip()

        except Exception as exc:  # noqa: BLE001 - keep scraping other cards
            listing.error = str(exc)
            log.warning("Error parsing a card on page %d: %s", page_num, exc)

        results.append(listing)

    return results


def build_excel(listings: List[Listing], filepath: str):
    wb = Workbook()
    ws = wb.active
    ws.title = "Amazon Computers"

    headers = ["Title", "Price", "Price Note", "Image URL", "ASIN", "Product URL", "Notes"]
    ws.append(headers)
    for col_idx, _ in enumerate(headers, start=1):
        cell = ws.cell(row=1, column=col_idx)
        cell.font = Font(bold=True)
        cell.alignment = Alignment(horizontal="center")

    for item in listings:
        ws.append([
            item.title, item.price, item.price_note,
            item.image_url, item.asin, item.product_url, item.error,
        ])

    widths = [55, 16, 25, 55, 14, 40, 25]
    for i, w in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(i)].width = w

    ws.freeze_panes = "A2"
    wb.save(filepath)
    log.info("Saved %d rows to %s", len(listings), filepath)


def main():
    all_results: List[Listing] = []

    with sync_playwright() as p:
        browser = p.chromium.launch(
            headless=HEADLESS,
            args=["--disable-blink-features=AutomationControlled"],
        )
        context = browser.new_context(
            user_agent=USER_AGENT,
            viewport={"width": 1366, "height": 850},
            locale="en-US",
        )
        context.add_init_script(STEALTH_INIT_SCRIPT)
        page = context.new_page()

        for page_num in range(1, PAGES_TO_SCRAPE + 1):
            page_results = scrape_page(page, page_num)
            if not page_results:
                log.warning("Page %d returned no results - stopping pagination here.", page_num)
                break
            all_results.extend(page_results)
            polite_sleep()

        context.close()
        browser.close()

    if not all_results:
        log.error("No listings were scraped. Nothing to save.")
        return

    build_excel(all_results, OUTPUT_FILE)
    ok = sum(1 for r in all_results if not r.error)
    log.info("Done. %d/%d listings scraped cleanly.", ok, len(all_results))


if __name__ == "__main__":
    main()