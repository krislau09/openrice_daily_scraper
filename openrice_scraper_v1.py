"""
OpenRice HK - New Restaurants Scraper (Cloud + Google Sheets Cache)
Only scrapes detail pages for brand-new POI IDs not yet in Google Sheets.
"""

import argparse
import json
import logging
import random
import re
import shutil
import subprocess
import sys
import tempfile
import time
from dataclasses import dataclass, asdict, field
from datetime import datetime, timezone
from pathlib import Path
from typing import Optional
from urllib.parse import urljoin

import pandas as pd
from bs4 import BeautifulSoup
from playwright.sync_api import sync_playwright, Page, BrowserContext, TimeoutError as PWTimeout
from playwright_stealth import Stealth

from gsheet_storage import read_sheet_df, write_sheet_df

BASE_URL = "https://www.openrice.com"
LISTING_URL = "https://www.openrice.com/en/hongkong/restaurants?conditionId=2005"

PRICE_RANGE_IDS = [1, 2, 3, 4, 5, 6]
MAIN_DISTRICTS = ["hong-kong-island", "kowloon", "new-territories", "outlying-islands"]

USER_AGENT = (
    "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
    "AppleWebKit/537.36 (KHTML, like Gecko) "
    "Chrome/131.0.0.0 Safari/537.36"
)
LISTING_DELAY = 2.5
DETAIL_DELAY = 1.5
NAV_TIMEOUT = 45_000

POI_ID_RE = re.compile(r"/r-[^/?#]*-r(\d+)")
POI_ID_CANONICAL_RE = re.compile(r"/r-[^/?#]*-r(\d+)/?$")
HK_PHONE_RE = re.compile(r"(?:\+?852[\s\-]?)?[2-9]\d{3}[\s\-]?\d{4}")

ALL_SCRAPED_TAB = "All_Scraped"
NEW_TODAY_TAB = "New_Today"

CSV_FIELDNAMES = [
    "poi_id", "name", "local_name", "address_en", "address_zh",
    "phone", "cuisine", "price_range", "branches",
    "latitude", "longitude", "url", "scraped_at", "previous_scraped_date"
]


@dataclass
class Restaurant:
    poi_id: str
    name: str
    local_name: str = ""
    address_en: str = ""
    address_zh: str = ""
    phone: str = ""
    cuisine: str = ""
    price_range: str = ""
    branches: str = ""
    latitude: str = ""
    longitude: str = ""
    url: str = ""
    scraped_at: str = field(default_factory=lambda: datetime.now(timezone.utc).strftime("%Y-%m-%d"))
    previous_scraped_date: str = ""


logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s [%(levelname)s] %(message)s",
    datefmt="%H:%M:%S",
)
log = logging.getLogger("openrice")


def normalize_poi_key(raw_id: str) -> str:
    """Extracts the core numeric POI ID (e.g., '1153883_HK_openrice' -> '1153883') for reliable matching."""
    s = str(raw_id or "").strip()
    if not s:
        return ""
    m = re.search(r"(\d+)", s)
    return m.group(1) if m else s.lower()


def get_chromium_executable() -> Optional[str]:
    """Finds system Chromium (from packages.txt on Streamlit Cloud) or Playwright's bundled Chromium."""
    for candidate in ["/usr/bin/chromium", "/usr/bin/chromium-browser", shutil.which("chromium")]:
        if candidate and Path(candidate).exists():
            log.info("Found system Chromium at: %s", candidate)
            return candidate
    try:
        with sync_playwright() as pw:
            exe = pw.chromium.executable_path
            if exe and Path(exe).exists():
                return exe
    except Exception:
        pass
    log.info("Installing Playwright Chromium browser...")
    subprocess.run([sys.executable, "-m", "playwright", "install", "chromium"], check=False)
    return None


def jittered_sleep(base: float) -> None:
    time.sleep(base * random.uniform(0.7, 1.3))


def split_address(raw_address: str) -> tuple[str, str]:
    """Splits a bilingual address into (english_address, chinese_address)."""
    if not raw_address:
        return "", ""
    raw_address = raw_address.strip()
    match = re.search(r"[\u4e00-\u9fff]", raw_address)
    if not match:
        return raw_address, ""
    cjk_start = match.start()
    if cjk_start == 0:
        return "", raw_address
    address_en = raw_address[:cjk_start].strip().rstrip(",").strip()
    address_zh = raw_address[cjk_start:].strip()
    return address_en, address_zh


def format_phone(raw_phone: Optional[str]) -> str:
    """Sanitizes phone input into +852XXXXXXXX or +85200000000."""
    if not raw_phone:
        return "+85200000000"
    digits = re.sub(r"\D", "", raw_phone)
    if len(digits) == 11 and digits.startswith("852"):
        digits = digits[3:]
    if len(digits) == 8:
        return f"+852{digits}"
    return "+85200000000"


def goto_and_wait_for_content(page: Page, url: str, *, marker_selector: str,
                              max_wait_seconds: int = 30) -> bool:
    log.info("Navigating to %s", url)
    try:
        page.goto(url, timeout=NAV_TIMEOUT, wait_until="domcontentloaded")
    except PWTimeout:
        log.warning("Initial goto timed out, will keep waiting")

    deadline = time.time() + max_wait_seconds
    while time.time() < deadline:
        try:
            count = page.locator(marker_selector).count()
            if count > 0:
                log.info("  -> content loaded (%d marker matches)", count)
                return True
        except Exception:
            pass
        body_text = ""
        try:
            body_text = page.locator("body").inner_text(timeout=2000)
        except Exception:
            pass
        if body_text.strip().startswith("Please wait"):
            log.info("  -> WAF challenge in progress, waiting...")
        time.sleep(1.5)
    log.error("Timed out waiting for content on %s", url)
    return False


HK_DISTRICTS = (
    "Tsim Sha Tsui", "Causeway Bay", "Central", "Wan Chai", "Mong Kok",
    "Kowloon City", "Sha Tin", "Tai Po", "Yuen Long", "Kennedy Town",
    "Sheung Wan", "North Point", "Quarry Bay", "Tai Koo", "Aberdeen",
    "Stanley", "Repulse Bay", "Discovery Bay", "Tung Chung", "Tseung Kwan O",
    "Tsuen Wan", "Diamond Hill", "Kwun Tong", "Sai Wan Ho", "Shau Kei Wan",
    "Sai Ying Pun", "Tin Hau", "Fortress Hill", "Admiralty", "Jordan",
    "Yau Ma Tei", "Prince Edward", "Sham Shui Po", "Lai Chi Kok",
    "Cheung Sha Wan", "Hung Hom", "To Kwa Wan", "Kowloon Bay", "Ngau Tau Kok",
    "Lam Tin", "Yau Tong", "Sai Kung", "Hang Hau", "Po Lam", "Ma On Shan",
    "Fo Tan", "Tai Wai", "Sheung Shui", "Fanling", "Tin Shui Wai", "Tuen Mun",
    "Kowloon", "Hong Kong Island", "New Territories", "Lantau", "Cheung Chau",
)


def _split_card_text(card_text: str, name: str) -> tuple[str, str, str]:
    parts = [p.strip() for p in card_text.split("|") if p.strip()]
    parts = [p for p in parts if p != name]
    address = cuisine = price_range = ""
    for p in parts:
        if not price_range and re.match(r"^\$[\d\-+ ,]+$", p):
            price_range = p
        elif any(d == p or p.endswith(d) for d in HK_DISTRICTS):
            continue
        elif not address and re.search(r"\d", p) and any(
            kw in p for kw in ("/F", "Street", "Road", "Avenue", "Lane", "Square",
                               "Building", "Plaza", "Tower", "Centre", "Center",
                               "Mall", "Bazaar", "Hotel", "Court")
        ):
            address = p
        elif not cuisine and "/" in p and "$" not in p and len(p) < 60:
            cuisine = p
    return address, cuisine, price_range


def parse_listing_html(html: str) -> list[dict]:
    soup = BeautifulSoup(html, "html.parser")
    results = []
    seen_ids = set()

    canonical_anchors = soup.select("a.poi-list-cell-desktop-right-link-overlay[href]")

    if not canonical_anchors:
        canonical_anchors = [
            a for a in soup.find_all("a", href=True)
            if POI_ID_CANONICAL_RE.search(a["href"])
        ]

    for a in canonical_anchors:
        href = a["href"]
        m = POI_ID_RE.search(href)
        if not m:
            continue
        poi_id = f"{m.group(1)}_HK_openrice"
        if poi_id in seen_ids:
            continue
        seen_ids.add(poi_id)

        card = a.find_parent(class_="poi-list-cell-desktop-right-top")
        if card is None:
            card = a
            for _ in range(8):
                if card.parent is None:
                    break
                card = card.parent
                txt = card.get_text(" | ", strip=True)
                if "$" in txt and len(txt) > 50:
                    break

        card_text = card.get_text(" | ", strip=True) if card else ""
        parts = [p.strip() for p in card_text.split("|") if p.strip()]
        name = parts[0] if parts else ""
        if not name:
            continue

        clean_path = re.sub(r"(/r-[^/?#]*-r\d+).*", r"\1", href)
        url = urljoin(BASE_URL, clean_path)

        address, cuisine, price_range = _split_card_text(card_text, name)
        results.append({
            "poi_id": poi_id,
            "name": name,
            "url": url,
            "address": address,
            "cuisine": cuisine,
            "price_range": price_range,
        })

    return results


def parse_detail_html(page: Page, html: str, target_poi_id: str = "") -> dict:
    soup = BeautifulSoup(html, "html.parser")
    out = {
        "phone": "",
        "address_detail": "",
        "price_range": "",
        "branches": "1",
        "local_name": "",
        "latitude": "",
        "longitude": "",
    }

    clean_id = target_poi_id.replace("_HK_openrice", "").strip()

    try:
        geo = page.evaluate(r"""(targetId) => {
            try {
                const s = window._saved_initial_state || window.__INITIAL_STATE__;
                if (!s) return null;

                const pd = s.services?.PoiDetailPage?.services?.poiDetail?.state?.data;
                if (pd && (!targetId || String(pd.poiId) === String(targetId))) {
                    if (pd.mapLatitude && pd.mapLongitude && Number(pd.mapLatitude) !== 0) {
                        return { lat: String(pd.mapLatitude), lng: String(pd.mapLongitude) };
                    }
                }

                const ps = s.services?.PoiCommonService?.state?.poiServices;
                if (ps && (!targetId || String(ps.poiId) === String(targetId))) {
                    if (ps.mapLatitude && ps.mapLongitude && Number(ps.mapLatitude) !== 0) {
                        return { lat: String(ps.mapLatitude), lng: String(ps.mapLongitude) };
                    }
                }

                if (targetId) {
                    let result = null;
                    function findTarget(obj) {
                        if (!obj || typeof obj !== 'object' || result) return;
                        if (String(obj.poiId) === String(targetId) && obj.mapLatitude && obj.mapLongitude) {
                            if (Number(obj.mapLatitude) !== 0) {
                                result = { lat: String(obj.mapLatitude), lng: String(obj.mapLongitude) };
                                return;
                            }
                        }
                        for (let k of Object.keys(obj)) {
                            if (k === 'poiSuggestions' || k === 'suggestedPois') continue;
                            findTarget(obj[k]);
                            if (result) return;
                        }
                    }
                    findTarget(s);
                    if (result) return result;
                }
            } catch (e) {}
            return null;
        }""", clean_id)

        if geo:
            out["latitude"] = geo.get("lat", "")
            out["longitude"] = geo.get("lng", "")
    except Exception as e:
        log.warning("Page evaluate geo failed: %s", e)

    if not out["latitude"] or not out["longitude"]:
        if clean_id:
            pattern = rf'"poiId"\s*:\s*{clean_id}(?:(?!district).)*?"mapLatitude"\s*:\s*([-\d.]+)\s*,\s*"mapLongitude"\s*:\s*([-\d.]+)'
            m = re.search(pattern, html, re.DOTALL)
            if m and float(m.group(1)) != 0:
                out["latitude"] = m.group(1)
                out["longitude"] = m.group(2)

    local_node = soup.select_one(
        "div.pdhs-en-section, [class*='pdhs-en-section'], [class*='pdhs-sub-name']"
    )
    if local_node:
        out["local_name"] = local_node.get_text(strip=True)

    price_node = soup.select_one(
        "a.pdhs-filter-tags-section-item[href*='priceRangeId'], a[href*='priceRangeId=']"
    )
    if price_node:
        out["price_range"] = price_node.get_text(strip=True)

    addr_node = soup.select_one(
        ".pdid-location-section-address, "
        "#pdid-location-section-address, "
        "[class*='pdid-location-section-address'], "
        "[data-testid*='pdid-location-section-address'], "
        "[class*='pdhs-address'], "
        "[itemprop='streetAddress']"
    )
    if addr_node:
        out["address_detail"] = addr_node.get_text(" ", strip=True)

    tel = soup.find("a", href=re.compile(r"^tel:"))
    if tel:
        out["phone"] = tel["href"].replace("tel:", "").strip()

    if not out["phone"]:
        header_area = soup.select_one(
            "[class*='pdhs-'], [class*='poi-detail-header'], [class*='header-info']"
        )
        if header_area:
            m = HK_PHONE_RE.search(header_area.get_text(" ", strip=True))
            if m:
                out["phone"] = m.group(0).strip()

    if not out["phone"]:
        for tag in soup.find_all("script", type="application/ld+json"):
            try:
                data = json.loads(tag.string or "")
                items = data if isinstance(data, list) else [data]
                for item in items:
                    if isinstance(item, dict) and item.get("telephone"):
                        out["phone"] = str(item["telephone"])
                        break
            except Exception:
                continue
            if out["phone"]:
                break

    if not out["phone"]:
        m = HK_PHONE_RE.search(soup.get_text(" ", strip=True))
        if m:
            out["phone"] = m.group(0).strip()

    branch_node = soup.select_one(
        "span.pdid-contact-section-branch-text, [class*='pdid-contact-section-branch-text']"
    )
    if branch_node:
        text = branch_node.get_text(strip=True)
        match = re.search(r"\((\d+)\)", text) or re.search(r"\d+", text)
        if match:
            out["branches"] = match.group(1) if match.lastindex else match.group(0)

    return out


_EXPECTED_COUNTS: dict[tuple[str, int], int] = {
    ("hong-kong-island", 1): 57,  ("kowloon", 1): 128,
    ("new-territories", 1): 89,   ("outlying-islands", 1): 4,
    ("hong-kong-island", 2): 97,  ("kowloon", 2): 177,
    ("new-territories", 2): 107,  ("outlying-islands", 2): 4,
    ("hong-kong-island", 3): 51,  ("kowloon", 3): 44,
    ("new-territories", 3): 30,   ("outlying-islands", 3): 4,
    ("hong-kong-island", 4): 38,  ("kowloon", 4): 15,
    ("new-territories", 4): 3,    ("outlying-islands", 4): 3,
    ("hong-kong-island", 5): 15,  ("kowloon", 5): 4,
    ("hong-kong-island", 6): 1,
}
_RETRY_FRACTION = 0.5
_RETRY_HARD_THRESHOLD = 20
MAX_QUERY_RETRIES = 3


def _single_scroll_pass(page: Page, url: str, max_scrolls: int, label: str) -> list[dict]:
    ok = goto_and_wait_for_content(
        page, url,
        marker_selector="a.poi-list-cell-desktop-right-link-overlay, a[href*='-r1'], a[href*='-r2']",
        max_wait_seconds=30,
    )
    if not ok:
        return []

    time.sleep(2)
    seen_ids: set[str] = set()
    last_card_count = 0
    stable_rounds = 0
    STABLE_ROUNDS_TO_STOP = 5
    SCROLL_WAIT = 3.0

    for scroll_idx in range(max_scrolls):
        try:
            page.evaluate("window.scrollTo(0, document.body.scrollHeight)")
        except Exception as e:
            log.warning("Scroll failed: %s", e)
            break

        time.sleep(SCROLL_WAIT)

        if stable_rounds >= 1:
            try:
                page.evaluate("window.scrollBy(0, -200)")
                time.sleep(0.3)
                page.evaluate("window.scrollTo(0, document.body.scrollHeight)")
                time.sleep(SCROLL_WAIT)
            except Exception:
                pass

        html = page.content()
        cards = parse_listing_html(html)
        new_in_batch = sum(1 for c in cards if c["poi_id"] not in seen_ids)
        for c in cards:
            seen_ids.add(c["poi_id"])

        log.info("  [%s] scroll %d: %d total (+%d new)",
                 label, scroll_idx + 1, len(cards), new_in_batch)

        if len(cards) == last_card_count:
            stable_rounds += 1
            if stable_rounds >= STABLE_ROUNDS_TO_STOP:
                log.info("  [%s] stable for %d rounds, stopping", label, STABLE_ROUNDS_TO_STOP)
                break
        else:
            stable_rounds = 0
            last_card_count = len(cards)

    html = page.content()
    cards = parse_listing_html(html)
    if not cards:
        log.warning("[%s] 0 cards parsed", label)
    return cards


def _scroll_and_collect(page: Page, url: str, max_scrolls: int, label: str,
                        district: str = "", price_id: int = 0) -> list[dict]:
    expected = _EXPECTED_COUNTS.get((district, price_id), 0)
    best_cards: list[dict] = []

    for attempt in range(1 + MAX_QUERY_RETRIES):
        if attempt > 0:
            prev = len(best_cards)
            log.info("  [%s] WAF suspected (%d results, expected ~%d) — retry %d/%d",
                     label, prev, expected, attempt, MAX_QUERY_RETRIES)
            try:
                page.goto(BASE_URL + "/en/hongkong/", timeout=NAV_TIMEOUT,
                          wait_until="domcontentloaded")
            except Exception:
                pass
            jittered_sleep(random.uniform(4, 8))

        cards = _single_scroll_pass(page, url, max_scrolls, label)
        if len(cards) > len(best_cards):
            best_cards = cards

        n = len(best_cards)
        if n == 0:
            break
        if expected and n >= expected * _RETRY_FRACTION:
            break
        if not expected and n > _RETRY_HARD_THRESHOLD:
            break
        if attempt < MAX_QUERY_RETRIES:
            log.info("  [%s] result %d still low, will retry", label, n)

    return best_cards


def _listing_url(district: str, price_range_id: int) -> str:
    return (f"{BASE_URL}/en/hongkong/restaurants/district/{district}"
            f"?sortBy=ORScoreDesc&conditionId=2005&priceRangeId={price_range_id}")


def scrape_listings(context: BrowserContext, max_pages: int) -> list[dict]:
    page = context.new_page()
    page.set_default_timeout(NAV_TIMEOUT)

    global_seen: set[str] = set()
    all_cards: list[dict] = []

    for price_id in PRICE_RANGE_IDS:
        band_seen: set[str] = set()
        band_cards: list[dict] = []

        for district in MAIN_DISTRICTS:
            label = f"price{price_id}/{district}"
            url = _listing_url(district, price_id)
            log.info("=== %s ===", label)
            cards = _scroll_and_collect(page, url, max_pages, label,
                                        district=district, price_id=price_id)
            for c in cards:
                if c["poi_id"] not in band_seen:
                    band_cards.append(c)
                    band_seen.add(c["poi_id"])

            log.info("  [%s] %d this query, %d unique in band so far",
                     label, len(cards), len(band_cards))
            jittered_sleep(LISTING_DELAY)

        new_global = 0
        for c in band_cards:
            if c["poi_id"] not in global_seen:
                all_cards.append(c)
                global_seen.add(c["poi_id"])
                new_global += 1
        log.info("Price band %d: %d unique in band, %d new globally (total: %d)",
                 price_id, len(band_cards), new_global, len(all_cards))

    page.close()
    log.info("Total unique restaurants across all price bands: %d", len(all_cards))
    return all_cards


def enrich_with_details(context: BrowserContext, cards: list[dict],
                        existing_keys: set[str]) -> list[Restaurant]:
    """Visits individual restaurant detail URLs ONLY for POI IDs not already in Google Sheets."""
    if not cards:
        log.info("0 new restaurants to scrape detail pages for. Skipping detail step.")
        return []

    page = context.new_page()
    page.set_default_timeout(NAV_TIMEOUT)
    restaurants: list[Restaurant] = []

    DETAIL_MARKER = "h1, .pdhs-name, [class*='pdhs-'], .pdhs-filter-tags-section-item, [class*='poi-name']"

    for i, card in enumerate(cards, 1):
        if normalize_poi_key(card["poi_id"]) in existing_keys:
            log.info("Skipping already-cached POI %s (%s)", card["poi_id"], card["name"])
            continue

        log.info("Detail %d/%d [NEW]: %s (%s)", i, len(cards), card["name"], card["url"])
        detail = {
            "phone": "",
            "address_detail": "",
            "price_range": "",
            "branches": "1",
            "local_name": "",
            "latitude": "",
            "longitude": "",
        }

        for attempt in range(2):
            try:
                ok = goto_and_wait_for_content(
                    page, card["url"],
                    marker_selector=DETAIL_MARKER,
                    max_wait_seconds=15,
                )
                if ok:
                    time.sleep(0.8)
                    detail = parse_detail_html(page, page.content(), card["poi_id"])
                else:
                    detail = parse_detail_html(page, page.content(), card["poi_id"])
                break
            except Exception as e:
                log.warning("  -> attempt %d error: %s", attempt + 1, e)
                try:
                    page.close()
                except Exception:
                    pass
                page = context.new_page()
                page.set_default_timeout(NAV_TIMEOUT)
                time.sleep(2)

        raw_address = detail.get("address_detail") or card.get("address", "")
        address_en, address_zh = split_address(raw_address)

        raw_phone = detail.get("phone")
        phone = format_phone(raw_phone)
        price_range = detail.get("price_range") or card.get("price_range", "")
        branches = detail.get("branches", "1")
        local_name = detail.get("local_name", "")
        latitude = detail.get("latitude", "")
        longitude = detail.get("longitude", "")

        restaurants.append(Restaurant(
            poi_id=card["poi_id"],
            name=card["name"],
            local_name=local_name,
            address_en=address_en,
            address_zh=address_zh,
            phone=phone,
            cuisine=card.get("cuisine", ""),
            price_range=price_range,
            branches=branches,
            latitude=latitude,
            longitude=longitude,
            url=card["url"],
        ))

        if i < len(cards):
            jittered_sleep(DETAIL_DELAY)

    page.close()
    return restaurants


def write_csv(df: pd.DataFrame, output_path: Path) -> None:
    output_path.parent.mkdir(parents=True, exist_ok=True)
    df.to_csv(output_path, index=False, encoding="utf-8")
    log.info("Wrote %d rows to %s", len(df), output_path)


def run(max_pages: int = 200, no_detail: bool = False, headed: bool = False,
        output_dir: str = "output") -> tuple[pd.DataFrame, pd.DataFrame]:
    chromium_exe = get_chromium_executable()

    # 1. Load existing historical cache from Google Sheets (fail-fast if connection fails)
    log.info("Loading historical scraped cache from Google Sheet (%s)...", ALL_SCRAPED_TAB)
    history_df = read_sheet_df(ALL_SCRAPED_TAB)
    if history_df.empty:
        history_df = pd.DataFrame(columns=CSV_FIELDNAMES)

    existing_keys: set[str] = set()
    if not history_df.empty:
        poi_col = next((c for c in history_df.columns if c.lower().strip() in ["poi_id", "id", "poi"]), None)
        if poi_col:
            for val in history_df[poi_col]:
                norm_k = normalize_poi_key(val)
                if norm_k:
                    existing_keys.add(norm_k)

    log.info("Loaded %d existing POI IDs from '%s' (these detail URLs will be skipped).",
             len(existing_keys), ALL_SCRAPED_TAB)

    with sync_playwright() as pw:
        launch_args = [
            "--disable-blink-features=AutomationControlled",
            "--no-sandbox",
            "--disable-setuid-sandbox",
            "--disable-dev-shm-usage",
            "--disable-gpu",
        ]

        browser = None
        candidates = [chromium_exe, None] if chromium_exe else [None]
        last_err = None
        for exe_path in candidates:
            try:
                kwargs = dict(headless=not headed, args=launch_args)
                if exe_path:
                    kwargs["executable_path"] = exe_path
                browser = pw.chromium.launch(**kwargs)
                log.info("Browser launched successfully (executable=%s)", exe_path or "playwright-bundled")
                break
            except Exception as e:
                last_err = e
                log.warning("Browser launch failed with executable=%s: %s", exe_path, e)

        if browser is None:
            raise RuntimeError(f"Could not launch Chromium on this server: {last_err}")

        context = browser.new_context(
            user_agent=USER_AGENT,
            viewport={"width": 1366, "height": 900},
            locale="en-US",
            timezone_id="Asia/Hong_Kong",
        )
        Stealth().use_sync(context)

        context.add_init_script("""
            window._saved_initial_state = null;
            let _captured = null;
            try {
                Object.defineProperty(window, '__INITIAL_STATE__', {
                    set(val) {
                        _captured = val;
                        window._saved_initial_state = val;
                    },
                    get() {
                        return _captured;
                    },
                    configurable: true
                });
            } catch(e) {}
        """)

        try:
            log.info("Scraping listing pages to discover new POI IDs...")
            all_cards = scrape_listings(context, max_pages)
            seen, unique_cards = set(), []
            for c in all_cards:
                if c["poi_id"] not in seen:
                    unique_cards.append(c)
                    seen.add(c["poi_id"])

            log.info("Collected %d unique restaurants from listings", len(unique_cards))
            if not unique_cards:
                test_page = context.new_page()
                try:
                    test_page.goto(LISTING_URL, timeout=30_000, wait_until="domcontentloaded")
                    time.sleep(3)
                    title = test_page.title()
                    snippet = test_page.locator("body").inner_text(timeout=3000)[:300].replace("\n", " ")
                except Exception as diag_err:
                    title, snippet = "N/A", str(diag_err)
                finally:
                    test_page.close()
                raise RuntimeError(
                    f"No restaurants found. OpenRice returned page title='{title}' | body='{snippet}'. "
                    "If this shows 'Please wait' or 'Access Denied', OpenRice is blocking Streamlit Cloud's IP."
                )

            # Filter ONLY brand-new restaurants not in existing_keys
            new_cards = [
                c for c in unique_cards
                if normalize_poi_key(c["poi_id"]) not in existing_keys
            ]
            skipped_count = len(unique_cards) - len(new_cards)
            log.info(
                "Cache filter summary: %d total listed | %d already in G-Sheet (SKIPPED) | %d brand-new to scrape",
                len(unique_cards), skipped_count, len(new_cards)
            )

            if no_detail:
                new_restaurants = []
                for c in new_cards:
                    en, zh = split_address(c.get("address", ""))
                    new_restaurants.append(Restaurant(
                        poi_id=c["poi_id"],
                        name=c["name"],
                        local_name="",
                        address_en=en,
                        address_zh=zh,
                        phone="+85200000000",
                        cuisine=c.get("cuisine", ""),
                        price_range=c.get("price_range", ""),
                        branches="1",
                        latitude="",
                        longitude="",
                        url=c["url"],
                    ))
            else:
                log.info("Fetching detail pages ONLY for %d brand-new restaurants...", len(new_cards))
                new_restaurants = enrich_with_details(context, new_cards, existing_keys)

            new_df = pd.DataFrame([asdict(r) for r in new_restaurants], columns=CSV_FIELDNAMES)

            # Merge new records into the master Google Sheet history
            if not new_df.empty:
                combined_df = pd.concat([history_df, new_df], ignore_index=True)
                combined_df["_norm_key"] = combined_df["poi_id"].apply(normalize_poi_key)
                combined_df = combined_df.drop_duplicates(subset=["_norm_key"], keep="first").drop(columns=["_norm_key"])
            else:
                combined_df = history_df.copy()

            # Sync both tabs to Google Sheets
            log.info("Syncing %d total records to '%s' and %d new records to '%s'...",
                     len(combined_df), ALL_SCRAPED_TAB, len(new_df), NEW_TODAY_TAB)
            write_sheet_df(ALL_SCRAPED_TAB, combined_df)
            write_sheet_df(NEW_TODAY_TAB, new_df)

            # Local temp backup
            today = datetime.now(timezone.utc).strftime("%Y-%m-%d")
            out_path = Path(tempfile.gettempdir()) / output_dir
            write_csv(combined_df, out_path / f"openrice_hk_{today}.csv")
            write_csv(new_df, out_path / f"openrice_hk_new_{today}.csv")

            return combined_df, new_df
        finally:
            try:
                context.close()
            except Exception:
                pass
            try:
                browser.close()
            except Exception:
                pass


def main() -> int:
    parser = argparse.ArgumentParser()
    parser.add_argument("--max-pages", type=int, default=200)
    parser.add_argument("--no-detail", action="store_true")
    parser.add_argument("--headed", action="store_true")
    parser.add_argument("--output", type=str, default="output")
    args = parser.parse_args()
    run(max_pages=args.max_pages, no_detail=args.no_detail,
        headed=args.headed, output_dir=args.output)
    return 0


if __name__ == "__main__":
    sys.exit(main())
