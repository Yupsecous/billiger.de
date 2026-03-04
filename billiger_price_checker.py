"""Billiger.de price checker — fetches lowest prices by EAN code."""

import logging
import os
import platform
import random
import re
import subprocess
import sys
import time
from datetime import datetime
from pathlib import Path
from typing import Dict, Optional, Tuple

import pandas as pd
import undetected_chromedriver as uc
from openpyxl import load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
from selenium.common.exceptions import TimeoutException
from selenium.webdriver.common.by import By
from selenium.webdriver.common.keys import Keys
from selenium.webdriver.support.ui import WebDriverWait

logging.basicConfig(level=logging.INFO, format="%(asctime)s - %(levelname)s - %(message)s")
logger = logging.getLogger(__name__)


class BilligerPriceChecker:
    """Checks billiger.de for the lowest product prices via undetected Chrome."""

    BASE_URL = "https://www.billiger.de"

    def __init__(
        self,
        headless: bool = False,
        delay_range: Tuple[float, float] = (1.0, 2.0),
    ):
        self.delay_range = delay_range
        self.headless = headless
        self.driver = None
        self.request_count = 0

    # -- Lifecycle ------------------------------------------------------------

    def _init_driver(self):
        """Start undetected Chrome and establish a session with billiger.de."""
        if self.driver is not None:
            return

        def _create_options():
            """Create and configure a new ChromeOptions object."""
            options = uc.ChromeOptions()
            options.add_argument("--window-size=1920,1080")
            options.add_argument("--lang=de-DE")
            options.add_argument("--disable-blink-features=AutomationControlled")
            options.add_argument("--disable-dev-shm-usage")
            options.add_argument("--no-sandbox")
            if self.headless:
                options.add_argument("--headless=new")
            return options

        # Detect Chrome version and binary on all platforms
        chrome_version = None
        chrome_binary = None
        system = platform.system()

        if system == "Darwin":
            chrome_paths = [
                "/Applications/Google Chrome.app/Contents/MacOS/Google Chrome",
                os.path.expanduser("~/Applications/Google Chrome.app/Contents/MacOS/Google Chrome"),
            ]
            for chrome_path in chrome_paths:
                if os.path.exists(chrome_path):
                    chrome_binary = chrome_path
                    break
            else:
                if getattr(sys, "frozen", False):
                    raise FileNotFoundError(
                        "Google Chrome not found. Please install it from:\n"
                        "https://www.google.com/chrome/"
                    )
        elif system == "Windows":
            win_paths = [
                os.path.join(os.environ.get("PROGRAMFILES", ""), "Google", "Chrome", "Application", "chrome.exe"),
                os.path.join(os.environ.get("PROGRAMFILES(X86)", ""), "Google", "Chrome", "Application", "chrome.exe"),
                os.path.join(os.environ.get("LOCALAPPDATA", ""), "Google", "Chrome", "Application", "chrome.exe"),
            ]
            for chrome_path in win_paths:
                if chrome_path and os.path.exists(chrome_path):
                    chrome_binary = chrome_path
                    break

        # Get Chrome major version from the binary
        if chrome_binary:
            logger.info(f"Found Chrome at: {chrome_binary}")
            try:
                if system == "Windows":
                    result = subprocess.run(
                        ["powershell", "-Command",
                         f"(Get-Item '{chrome_binary}').VersionInfo.FileVersion"],
                        capture_output=True, text=True, timeout=10,
                    )
                else:
                    result = subprocess.run(
                        [chrome_binary, "--version"],
                        capture_output=True, text=True, timeout=5,
                    )
                version_output = result.stdout.strip()
                match = re.search(r"(\d+)\.", version_output)
                if match:
                    chrome_version = int(match.group(1))
                    logger.info(f"Detected Chrome version: {chrome_version}")
            except Exception as e:
                logger.warning(f"Could not detect Chrome version: {e}")

        # Create initial options
        options = _create_options()
        if chrome_binary:
            options.binary_location = chrome_binary

        logger.info("Initializing Chrome WebDriver ...")

        try:
            self.driver = uc.Chrome(
                options=options,
                use_subprocess=True,
                **({"version_main": chrome_version} if chrome_version else {}),
            )
        except Exception as e:
            logger.error(f"Failed to initialize Chrome: {e}")
            logger.info("Retrying with new ChromeOptions...")
            new_options = _create_options()
            if chrome_binary:
                new_options.binary_location = chrome_binary
            self.driver = uc.Chrome(
                options=new_options,
                use_subprocess=True,
                **({"version_main": chrome_version} if chrome_version else {}),
            )

        self.driver.implicitly_wait(10)
        logger.info("Chrome WebDriver ready")

        logger.info("Establishing session with billiger.de ...")
        self.driver.get(self.BASE_URL)
        self._wait_for_cloudflare()
        self._dismiss_cookie_banner()

    def close(self):
        """Shut down the browser."""
        if self.driver:
            try:
                self.driver.quit()
            except Exception:
                pass
            self.driver = None
            logger.info("WebDriver closed")

    # -- Public API -----------------------------------------------------------

    def get_price(self, ean: str) -> Dict:
        """Return the lowest billiger / eBay price for *ean*.

        Accepts both 13-digit EAN and 12-digit UPC codes.  A 12-digit UPC is
        automatically converted to EAN-13 by prepending '0'.
        """
        self._init_driver()
        ean = str(ean).strip()

        # UPC (12 digits) → EAN-13: just prepend '0'
        if len(ean) == 12 and ean.isdigit():
            converted = "0" + ean
            logger.info(f"Converted UPC {ean} → EAN {converted}")
            ean = converted

        logger.info(f"Searching EAN: {ean}")
        return self._search(ean) or self._empty_result()

    # -- Private helpers ------------------------------------------------------

    def _wait_for_cloudflare(self, timeout: int = 30):
        """Wait for Cloudflare Turnstile challenge to resolve.

        Polls the page every 2 seconds for up to *timeout* seconds.
        Returns True once the real site is loaded, False on timeout.
        """
        deadline = time.time() + timeout
        while time.time() < deadline:
            try:
                WebDriverWait(self.driver, 5).until(
                    lambda d: d.execute_script("return document.readyState") == "complete"
                )
            except TimeoutException:
                pass

            if not self._is_cloudflare():
                logger.info("Session established — Cloudflare passed")
                return True

            logger.info("Cloudflare challenge active — waiting for it to resolve ...")
            time.sleep(2)

        logger.warning("Cloudflare challenge did not resolve within %d s", timeout)
        return False

    def _dismiss_cookie_banner(self):
        """Click away the cookie-consent / CMP overlay if present."""
        try:
            # Try common CMP accept buttons
            for selector in (
                "#cmpwrapper iframe",       # CMP in iframe
                "[id*='cookie'] button",
                "button[class*='accept']",
                "button[class*='consent']",
                "[class*='cmp'] button",
            ):
                frames = self.driver.find_elements(By.CSS_SELECTOR, selector)
                if frames and selector.endswith("iframe"):
                    # Switch into CMP iframe and click accept
                    self.driver.switch_to.frame(frames[0])
                    for btn_sel in (
                        "button[class*='accept']",
                        "button[title*='Accept']",
                        "button[title*='Akzeptieren']",
                        "a[class*='accept']",
                        "#cmpbntyestxt",
                        ".cmpboxbtn",
                    ):
                        btns = self.driver.find_elements(By.CSS_SELECTOR, btn_sel)
                        for btn in btns:
                            if btn.is_displayed():
                                btn.click()
                                logger.info("Dismissed cookie banner (iframe)")
                                self.driver.switch_to.default_content()
                                time.sleep(0.5)
                                return
                    self.driver.switch_to.default_content()
                    continue
                for el in frames:
                    if el.is_displayed():
                        el.click()
                        logger.info("Dismissed cookie banner")
                        time.sleep(0.5)
                        return

            # Fallback: use JS to remove the CMP wrapper entirely
            self.driver.execute_script(
                "var el = document.getElementById('cmpwrapper');"
                "if(el) el.remove();"
                "document.querySelectorAll('.cmpwrapper').forEach(e => e.remove());"
            )
        except Exception as exc:
            logger.debug(f"Cookie banner dismiss: {exc}")

    def _human_delay(self):
        """Sleep a random interval with occasional longer pauses."""
        if self.request_count and self.request_count % 100 == 0:
            logger.info(f"Short pause after {self.request_count} requests")
            time.sleep(random.uniform(1.5, 3))
        if self.request_count and self.request_count % 500 == 0:
            logger.info(f"Longer pause after {self.request_count} requests")
            time.sleep(random.uniform(4, 8))
        time.sleep(random.uniform(*self.delay_range))
        self.request_count += 1

    def _find_search_box(self):
        """Locate the visible search input on the current page."""
        for sel in (
            'input[name="searchstring"]',
            'input[type="search"]',
            'input[placeholder*="uche"]',
            'input[id*="search"]',
            'input[class*="search"]',
        ):
            try:
                for el in self.driver.find_elements(By.CSS_SELECTOR, sel):
                    if el.is_displayed() and el.is_enabled():
                        return el
            except Exception:
                continue
        return None

    def _type_human(self, element, text: str):
        """Send keystrokes with small random delays."""
        element.send_keys(text)
        time.sleep(random.uniform(0.05, 0.1))

    def _is_cloudflare(self) -> bool:
        """Return True if the current page shows a Cloudflare challenge."""
        try:
            title = self.driver.title or ""
            src = self.driver.page_source
        except Exception:
            return False
        # The title is the most reliable indicator — "Nur einen Moment"
        # appears ONLY on the challenge page, not on real billiger pages.
        title_markers = (
            "Nur einen Moment",
            "Just a moment",
        )
        if any(m in title for m in title_markers):
            return True
        # Body-level markers that only appear on the challenge page itself
        body_markers = (
            "Checking your browser",
            "\u00dcberpr\u00fcfung Ihres Browsers",
            "Sicherheits\u00fcberpr\u00fcfung wird durchgef\u00fchrt",
        )
        return any(m in src for m in body_markers)

    # -- Search ---------------------------------------------------------------

    def _search(self, query: str) -> Optional[Dict]:
        """Submit *query* via the on-page search box and return results."""
        self._human_delay()
        try:
            search_box = self._find_search_box()

            if not search_box:
                logger.debug("Search box not found — navigating to homepage")
                self.driver.get(self.BASE_URL)
                self._wait_for_cloudflare()
                search_box = self._find_search_box()

            if not search_box:
                logger.warning("Search box unavailable")
                return None

            try:
                search_box.click()
            except Exception:
                # Cookie banner or overlay may be blocking — dismiss and retry
                self._dismiss_cookie_banner()
                time.sleep(0.5)
                search_box.click()
            self.driver.execute_script(
                "arguments[0].value = ''; "
                "arguments[0].dispatchEvent(new Event('input', { bubbles: true }));",
                search_box,
            )
            self._type_human(search_box, query)
            time.sleep(random.uniform(0.1, 0.2))

            search_box.send_keys(Keys.RETURN)
            logger.debug(f"Submitted search: {query}")

            url_before = self.driver.current_url
            try:
                WebDriverWait(self.driver, 15).until(
                    lambda d: (
                        d.current_url != url_before
                        or d.find_elements(By.CSS_SELECTOR, "[data-bde-product]")
                    )
                )
            except TimeoutException:
                logger.warning(f"Timeout waiting for results: {query}")

            time.sleep(random.uniform(0.3, 0.6))

            if self._is_cloudflare():
                logger.warning("Cloudflare challenge on results — waiting")
                self._wait_for_cloudflare()

            url = self.driver.current_url
            if "/noresult" in url:
                logger.info("No results page")
                return None

            src = self.driver.page_source.lower()
            if "keine produkte gefunden" in src or "leider keine" in src:
                logger.info("No products found")
                return None

            return self._extract_prices()

        except Exception as exc:
            logger.error(f"Search error: {exc}")
            return None

    # -- Result extraction ----------------------------------------------------

    def _extract_prices(self) -> Optional[Dict]:
        """Extract billiger and eBay prices from the current page.

        Works for both search-result pages and product-detail pages by using
        stable ``data-*`` attributes and CSS selectors instead of fragile XPaths.
        """
        result = self._empty_result()
        billiger_prices: list[float] = []
        ebay_prices: list[float] = []

        try:
            time.sleep(random.uniform(0.1, 0.2))

            # --- 1) Billiger "ab" price from item_view section ---------------
            # The aggregated lowest price on billiger.de appears as
            # "ab X,XX €" inside [data-puzzle-compoid="item_view"].
            for el in self.driver.find_elements(By.CSS_SELECTOR,
                    '[data-puzzle-compoid="item_view"] [data-price]'):
                text = el.text.strip()
                m = re.search(r"(\d+[.,]\d{2})", text)
                if m:
                    p = self._parse_price(m.group(1))
                    if p and p > 0:
                        billiger_prices.append(p)
                        logger.info(f"  Billiger (item_view): {p} EUR")

            # --- 2) Product cards (search results + eBay ads) ---------------
            cards = self.driver.find_elements(By.CSS_SELECTOR, "[data-bde-product]")
            for card in cards:
                price = self._extract_card_price(card)
                if price is None or price <= 0:
                    continue

                if self._card_is_ebay(card):
                    ebay_prices.append(price)
                    logger.info(f"  Card: eBay ad — {price} EUR")
                else:
                    billiger_prices.append(price)
                    logger.info(f"  Card: billiger — {price} EUR")

            # --- 3) Product detail page offer rows --------------------------
            if not billiger_prices and not ebay_prices:
                self._extract_offer_rows(billiger_prices, ebay_prices)

            # --- 4) Fallback: scan body text --------------------------------
            if not billiger_prices and not ebay_prices:
                self._extract_from_body_text(billiger_prices, ebay_prices)

            return self._pick_lowest(result, billiger_prices, ebay_prices)

        except Exception as exc:
            logger.error(f"Error extracting prices: {exc}")
            return None

    def _extract_card_price(self, card) -> Optional[float]:
        """Get the price from a product card element."""
        # Try data-price attribute first (most reliable)
        for el in card.find_elements(By.CSS_SELECTOR, "[data-price]"):
            text = el.text.strip()
            m = re.search(r"(\d+[.,]\d{2})", text)
            if m:
                return self._parse_price(m.group(1))
        # Fallback: any element with price-like text inside [data-bde-price]
        for el in card.find_elements(By.CSS_SELECTOR, "[data-bde-price]"):
            m = re.search(r"(\d+[.,]\d{2})", el.text)
            if m:
                return self._parse_price(m.group(1))
        return None

    def _card_is_ebay(self, card) -> bool:
        """Check if a card sits inside the eBay box section."""
        try:
            # Walk up to see if inside ebay_box component
            return self.driver.execute_script(
                "return arguments[0].closest('[data-puzzle-compoid=\"ebay_box\"]') !== null;",
                card,
            )
        except Exception:
            return False

    @staticmethod
    def _card_shop_name(card) -> str:
        """Return the lowercase shop name shown on a card, or ''."""
        try:
            imgs = card.find_elements(By.CSS_SELECTOR, "img[alt^='Shop']")
            if imgs:
                return (imgs[0].get_attribute("alt") or "").lower()
            # Also check for any ebay reference in the card HTML
            html = card.get_attribute("innerHTML") or ""
            if "ebay" in html.lower():
                return "ebay"
        except Exception:
            pass
        return ""

    def _extract_offer_rows(self, billiger: list, ebay: list):
        """Parse offer/shop rows on a product detail page."""
        for selector in (
            '[class*="offer"]',
            '[class*="shop"]',
            '[class*="merchant"]',
            'tr[class*="row"]',
            '[class*="price-list"] > div',
            '[class*="pricelist"] > div',
        ):
            try:
                offers = self.driver.find_elements(By.CSS_SELECTOR, selector)
                if not offers:
                    continue
                for offer in offers:
                    try:
                        txt = offer.text.lower()
                        html = offer.get_attribute("innerHTML").lower()
                        is_ebay = "ebay" in txt or "ebay" in html
                        if not is_ebay and "billiger" not in txt and "billiger" not in html:
                            continue
                        for pm in re.findall(r"(\d+[.,]\d{2})\s*\u20ac", offer.text):
                            p = self._parse_price(pm)
                            if p and 0 < p < 50_000:
                                (ebay if is_ebay else billiger).append(p)
                                break
                    except Exception:
                        continue
                if billiger or ebay:
                    break
            except Exception:
                continue

    def _extract_from_body_text(self, billiger: list, ebay: list):
        """Last-resort: scan visible page text for prices near shop names."""
        try:
            body_text = self.driver.find_element(By.TAG_NAME, "body").text
        except Exception:
            return
        excluded = {"monat", "mieten", "versand", "shipping", "lieferung"}
        lines = body_text.split("\n")
        for i, line in enumerate(lines):
            low = line.lower()
            if any(t in low for t in excluded):
                continue
            ctx = " ".join(lines[max(0, i - 1):i + 2]).lower()
            is_ebay = "ebay" in ctx
            is_billiger = "billiger" in ctx and not is_ebay
            if not is_ebay and not is_billiger:
                continue
            for pm in re.findall(r"(\d+[.,]\d{2})\s*\u20ac", line):
                p = self._parse_price(pm)
                if p and 0 < p < 50_000:
                    (ebay if is_ebay else billiger).append(p)

    # -- Utilities ------------------------------------------------------------

    @staticmethod
    def _empty_result() -> Dict:
        return {
            "billiger_price": None,
            "ebay_price": None,
            "source": None,
            "status": "NOT FOUND",
        }

    @staticmethod
    def _pick_lowest(result: Dict, billiger: list, ebay: list) -> Dict:
        if billiger:
            logger.info(f"  Lowest billiger: {min(billiger)} EUR ({len(billiger)} offers)")
        if ebay:
            logger.info(f"  Lowest eBay: {min(ebay)} EUR ({len(ebay)} offers)")
        if billiger or ebay:
            b = min(billiger) if billiger else float("inf")
            e = min(ebay) if ebay else float("inf")
            # Only populate the column with the lowest price
            if b <= e:
                result["billiger_price"] = b
                result["source"] = "billiger"
            else:
                result["ebay_price"] = e
                result["source"] = "ebay"
            result["status"] = "Found"
            best = min(b, e)
            logger.info(f"  → Best: {best} EUR from {result['source']}")
        return result

    @staticmethod
    def _parse_price(text: str) -> Optional[float]:
        """Convert a German-formatted price string to a float."""
        if not text:
            return None
        try:
            cleaned = re.sub(r"[\u20ac$\u00a3\s*ab]", "", str(text).strip())
            if "," in cleaned and "." in cleaned:
                cleaned = cleaned.replace(".", "").replace(",", ".")
            elif "," in cleaned:
                cleaned = cleaned.replace(",", ".")
            m = re.search(r"(\d+\.?\d*)", cleaned)
            return float(m.group(1)) if m else None
        except (ValueError, AttributeError):
            return None


# ---------------------------------------------------------------------------
# Excel processing
# ---------------------------------------------------------------------------

def process_excel_file(
    input_file: str,
    ean_column: str = None,
    start_row: int = 0,
    limit: int = 0,
    save_interval: int = 10,
    headless: bool = False,
) -> str:
    """Process an Excel file of EANs and write billiger.de prices back."""
    filepath = Path(input_file)
    if not filepath.exists():
        raise FileNotFoundError(f"File not found: {input_file}")

    logger.info(f"Reading {input_file}")
    df, detected_ean_col = read_excel_smart(input_file)
    if ean_column is None:
        ean_column = detected_ean_col
    total = len(df)
    logger.info(f"Total rows: {total}, EAN column: {ean_column}")

    for col in ("billiger", "eBay", "Timestamp", "Status"):
        if col not in df.columns:
            df[col] = None

    price_idx = next(
        (i for i, c in enumerate(df.columns) if "price" in c.lower()), None
    )
    if price_idx is not None:
        cols = [c for c in df.columns if c not in ("billiger", "eBay", "Timestamp", "Status")]
        for j, nc in enumerate(("billiger", "eBay", "Timestamp", "Status")):
            cols.insert(price_idx + 1 + j, nc)
        df = df[cols]

    end_row = min(start_row + limit, total) if limit > 0 else total
    logger.info(f"Processing rows {start_row + 1} to {end_row}")

    checker = BilligerPriceChecker(headless=headless, delay_range=(0.5, 1.0))
    found, processed = 0, 0

    try:
        for idx in range(start_row, end_row):
            ean = str(df.iloc[idx][ean_column]).strip() if pd.notna(df.iloc[idx][ean_column]) else ""

            if not ean or ean.lower() == "nan" or len(ean) < 8:
                df.at[idx, "Status"] = "Invalid EAN"
                df.at[idx, "Timestamp"] = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
                processed += 1
                continue

            current = df.at[idx, "Status"]
            if pd.notna(current) and current not in ("", "None"):
                continue

            logger.info(f"[{idx + 1}/{end_row}] EAN: {ean}")
            res = checker.get_price(ean)

            df.at[idx, "billiger"] = res.get("billiger_price")
            df.at[idx, "eBay"] = res.get("ebay_price")
            df.at[idx, "Status"] = res["status"]
            df.at[idx, "Timestamp"] = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
            processed += 1

            if res["status"] == "Found":
                found += 1
                price = res.get("billiger_price") or res.get("ebay_price")
                logger.info(f"  → {price} EUR ({res.get('source', '')})")
            else:
                logger.info("  → NOT FOUND")

            if processed % save_interval == 0:
                out = filepath.parent / f"{filepath.stem}_output{filepath.suffix}"
                _save_excel(df, str(out))
                logger.info(f"Progress saved ({found}/{processed} found)")

    except KeyboardInterrupt:
        logger.info("Interrupted — saving progress")
    finally:
        checker.close()

    out = filepath.parent / f"{filepath.stem}_output{filepath.suffix}"
    _save_excel(df, str(out))

    logger.info("=" * 50)
    logger.info(f"Done  |  processed: {processed}  |  found: {found}  |  missed: {processed - found}")
    logger.info(f"Output: {out}")
    logger.info("=" * 50)
    return str(out)


def _save_excel(df: pd.DataFrame, filepath: str):
    """Write *df* to an Excel file with professional formatting."""
    df.to_excel(filepath, index=False)
    try:
        wb = load_workbook(filepath)
        ws = wb.active
        headers = [c.value for c in ws[1]]

        col_idx = {}
        for name in ("billiger", "eBay", "Status", "Timestamp"):
            if name in headers:
                col_idx[name] = headers.index(name) + 1

        hdr_font = Font(bold=True, color="FFFFFF", size=11)
        hdr_fill = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
        for cell in ws[1]:
            cell.font = hdr_font
            cell.fill = hdr_fill
            cell.alignment = Alignment(horizontal="center", vertical="center")
        ws.row_dimensions[1].height = 25

        for name in ("billiger", "eBay"):
            if name in col_idx:
                ci = col_idx[name]
                for row in range(2, ws.max_row + 1):
                    cell = ws.cell(row=row, column=ci)
                    if cell.value and pd.notna(cell.value):
                        cell.number_format = '#,##0.00 "\u20ac"'
                        cell.alignment = Alignment(horizontal="right")

        if "Status" in col_idx:
            si = col_idx["Status"]
            for row in range(2, ws.max_row + 1):
                cell = ws.cell(row=row, column=si)
                cell.alignment = Alignment(horizontal="center")
                val = str(cell.value) if cell.value else ""
                if val == "Found":
                    cell.fill = PatternFill(start_color="C6EFCE", end_color="C6EFCE", fill_type="solid")
                    cell.font = Font(color="006100")
                elif "NOT FOUND" in val:
                    cell.fill = PatternFill(start_color="FFC7CE", end_color="FFC7CE", fill_type="solid")
                    cell.font = Font(color="9C0006")

        for col in ws.columns:
            letter = col[0].column_letter
            width = max((len(str(c.value or "")) for c in col), default=8) + 3
            ws.column_dimensions[letter].width = min(width, 50)

        ws.freeze_panes = "A2"
        ws.auto_filter.ref = ws.dimensions
        wb.save(filepath)
    except Exception as exc:
        logger.warning(f"Could not apply formatting: {exc}")

# EAN-like column keywords (lowercase)
_EAN_KEYWORDS = ("ean", "gtin", "upc", "barcode", "ean/upc", "jan", "isbn")


def _detect_header_row(filepath: str, max_scan: int = 20) -> int:
    """Return the 0-based row index that most likely contains column headers.

    Heuristic: read the first *max_scan* rows with no header, then pick the row
    whose cells contain the most non-empty, text-like values that do NOT look
    like pure numbers or dates.  Falls back to 0 if nothing stands out.
    """
    raw = pd.read_excel(filepath, header=None, dtype=str, nrows=max_scan)
    best_row, best_score = 0, -1

    for i in range(min(max_scan, len(raw))):
        row_vals = raw.iloc[i].dropna().astype(str)
        # Score = count of cells that look like text headers (not pure numbers)
        score = sum(
            1 for v in row_vals
            if v.strip() and not v.strip().replace(".", "").replace("-", "").isdigit()
        )
        if score > best_score:
            best_score = score
            best_row = i

    return best_row


def _find_ean_column(columns) -> Optional[str]:
    """Return the column name that looks like an EAN/UPC/barcode column, or None."""
    # Normalise: collapse whitespace / newlines for matching
    for col in columns:
        normalised = " ".join(str(col).lower().split())
        for kw in _EAN_KEYWORDS:
            if kw in normalised:
                return col
    return None


def read_excel_smart(filepath: str) -> Tuple[pd.DataFrame, str]:
    """Read any .xlsx and return (DataFrame, ean_column_name).

    Automatically detects the header row and the EAN column regardless of
    the file layout.
    """
    header_row = _detect_header_row(filepath)
    logger.info(f"Detected header at row {header_row + 1}")

    df = pd.read_excel(filepath, header=header_row, dtype=str)

    # Clean column names: collapse internal newlines / extra whitespace
    df.columns = [" ".join(str(c).split()) for c in df.columns]

    # Drop unnamed / empty columns
    to_drop = [c for c in df.columns if "unnamed" in c.lower() or c.strip() == ""]
    if to_drop:
        df.drop(columns=to_drop, inplace=True)

    ean_col = _find_ean_column(df.columns)
    if ean_col is None:
        ean_col = df.columns[0]
        logger.warning(f"No EAN/UPC column detected — falling back to first column: {ean_col}")
    else:
        logger.info(f"EAN column: {ean_col}")

    return df, ean_col




def main():
    import argparse

    parser = argparse.ArgumentParser(description="Fetch billiger.de prices by EAN")
    parser.add_argument("input_file", help="Excel file with EAN codes")
    parser.add_argument("--ean-column", help="Name of EAN column (auto-detected)")
    parser.add_argument("--start", type=int, default=0, help="Start row (0-indexed)")
    parser.add_argument("--limit", type=int, default=0, help="Max rows (0 = all)")
    parser.add_argument("--save-interval", type=int, default=10, help="Save every N rows")
    parser.add_argument("--headless", action="store_true", help="Headless mode")
    args = parser.parse_args()

    process_excel_file(
        input_file=args.input_file,
        ean_column=args.ean_column,
        start_row=args.start,
        limit=args.limit,
        save_interval=args.save_interval,
        headless=args.headless,
    )


if __name__ == "__main__":
    main()
