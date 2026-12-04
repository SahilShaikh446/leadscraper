"""Google Maps Selenium scraper for SmartEdge Business Solutions.

Designed for Python 3.8+ on Windows 7 (Chrome 109 / Supermium / Edge) and Windows 10/11.
Extracts City, Category, Business Name, Phone Number, Address, Review Count,
Website, Running Ads, Google Maps URL, Profile Active, and Status.
"""

from __future__ import annotations

import ctypes
import io
import json
import os
import random
import re
import ssl
import time
import urllib.request
import zipfile
from ctypes import wintypes
from dataclasses import dataclass
from pathlib import Path
from typing import Callable, Dict, List, Optional, Tuple
from urllib.parse import parse_qs, quote_plus, urlparse

from selenium import webdriver
from selenium.common.exceptions import (
    ElementClickInterceptedException,
    NoSuchElementException,
    SessionNotCreatedException,
    StaleElementReferenceException,
    TimeoutException,
    WebDriverException,
)
from selenium.webdriver.chrome.service import Service
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait


class CaptchaOrBlockError(RuntimeError):
    """Raised when Google Maps presents a CAPTCHA or unusual-traffic block."""


@dataclass
class ScraperConfig:
    default_max_results: int = 25
    min_delay_seconds: float = 1.8
    max_delay_seconds: float = 3.5
    scroll_pause_seconds: float = 2.0
    page_load_timeout_seconds: int = 30
    headless: bool = False
    custom_chrome_path: str = ""
    custom_chromedriver_path: str = ""


def _human_pause(min_sec: float, max_sec: float) -> None:
    time.sleep(random.uniform(min_sec, max(min_sec, max_sec)))


def _cleanup_profile_locks(profile_dir: Path) -> None:
    for lock_name in ("lockfile", "SingletonLock", "SingletonCookie", "SingletonSocket"):
        lock_path = profile_dir / lock_name
        try:
            if lock_path.exists():
                lock_path.unlink()
        except Exception:
            pass


def _find_browser_binary(custom_path: str = "") -> Optional[str]:
    candidates = [
        custom_path,
        r"C:\Program Files\Google\Chrome\Application\chrome.exe",
        r"C:\Program Files (x86)\Google\Chrome\Application\chrome.exe",
        r"C:\Program Files\Supermium\chrome.exe",
        r"C:\Program Files (x86)\Supermium\chrome.exe",
        r"C:\Program Files\Thorium\Application\thorium.exe",
        r"C:\Program Files (x86)\Thorium\Application\thorium.exe",
        os.path.expandvars(r"%LOCALAPPDATA%\Google\Chrome\Application\chrome.exe"),
        os.path.expandvars(r"%LOCALAPPDATA%\Supermium\chrome.exe"),
    ]
    for path in candidates:
        if path and os.path.isfile(path):
            return path
    return None


def _get_windows_file_version(binary_path: str) -> Optional[str]:
    """Read the PE FileVersion of a Windows executable without spawning subprocesses."""
    if os.name != "nt" or not binary_path or not os.path.isfile(binary_path):
        return None
    try:
        ver_dll = ctypes.windll.version
        size = ver_dll.GetFileVersionInfoSizeW(binary_path, None)
        if not size:
            return None
        buf = ctypes.create_string_buffer(size)
        if not ver_dll.GetFileVersionInfoW(binary_path, 0, size, buf):
            return None
        p_info = ctypes.c_void_p()
        length = wintypes.UINT()
        if not ver_dll.VerQueryValueW(buf, "\\", ctypes.byref(p_info), ctypes.byref(length)):
            return None

        class _VSFixedFileInfo(ctypes.Structure):
            _fields_ = [
                ("dwSignature", wintypes.DWORD),
                ("dwStrucVersion", wintypes.DWORD),
                ("dwFileVersionMS", wintypes.DWORD),
                ("dwFileVersionLS", wintypes.DWORD),
            ]

        ffi = ctypes.cast(p_info, ctypes.POINTER(_VSFixedFileInfo)).contents
        return (
            f"{ffi.dwFileVersionMS >> 16}."
            f"{ffi.dwFileVersionMS & 0xFFFF}."
            f"{ffi.dwFileVersionLS >> 16}."
            f"{ffi.dwFileVersionLS & 0xFFFF}"
        )
    except Exception:
        return None


def _parse_major_version(version_str: Optional[str]) -> Optional[int]:
    if not version_str:
        return None
    m = re.match(r"(\d+)\.", version_str.strip())
    return int(m.group(1)) if m else None


def _get_ssl_context() -> Optional[ssl.SSLContext]:
    try:
        import certifi  # type: ignore

        return ssl.create_default_context(cafile=certifi.where())
    except Exception:
        return None


def _download_matching_chromedriver(major_version: int, drivers_dir: Path) -> Optional[Path]:
    """Download and cache the exact Windows chromedriver.exe for a Chrome milestone."""
    drivers_dir.mkdir(parents=True, exist_ok=True)
    cached_exe = drivers_dir / f"chromedriver_{major_version}.exe"
    if cached_exe.is_file():
        return cached_exe

    ssl_ctx = _get_ssl_context()
    print(f"[INFO] Downloading matching ChromeDriver for Chrome {major_version}...")
    try:
        if major_version <= 114:
            release_url = f"https://chromedriver.storage.googleapis.com/LATEST_RELEASE_{major_version}"
            with urllib.request.urlopen(release_url, timeout=20, context=ssl_ctx) as resp:
                driver_ver = resp.read().decode("utf-8").strip()
            zip_url = f"https://chromedriver.storage.googleapis.com/{driver_ver}/chromedriver_win32.zip"
        else:
            cft_url = (
                "https://googlechromelabs.github.io/chrome-for-testing/"
                "latest-versions-per-milestone-with-downloads.json"
            )
            with urllib.request.urlopen(cft_url, timeout=25, context=ssl_ctx) as resp:
                data = json.loads(resp.read().decode("utf-8"))
            milestone = data.get("milestones", {}).get(str(major_version), {})
            downloads = milestone.get("downloads", {}).get("chromedriver", [])
            zip_url = ""
            for preferred_platform in ("win32", "win64"):
                for item in downloads:
                    if item.get("platform") == preferred_platform:
                        zip_url = item.get("url", "")
                        break
                if zip_url:
                    break
            if not zip_url:
                return None

        with urllib.request.urlopen(zip_url, timeout=60, context=ssl_ctx) as resp:
            zip_bytes = resp.read()

        with zipfile.ZipFile(io.BytesIO(zip_bytes)) as zf:
            exe_member = next(
                (name for name in zf.namelist() if name.lower().endswith("chromedriver.exe")),
                None,
            )
            if not exe_member:
                return None
            with zf.open(exe_member) as src, open(cached_exe, "wb") as dst:
                dst.write(src.read())

        print(f"[OK] Saved matching ChromeDriver: {cached_exe}")
        return cached_exe
    except Exception as exc:
        print(f"[WARN] Auto-download of ChromeDriver {major_version} failed: {exc}")
        return None


def create_driver(profile_dir: Path, config: ScraperConfig) -> webdriver.Chrome:
    """Launch Chrome / Supermium WebDriver with Windows 7-safe flags and auto-driver matching."""
    profile_dir.mkdir(parents=True, exist_ok=True)
    _cleanup_profile_locks(profile_dir)
    drivers_dir = profile_dir.parent / "drivers"

    options = webdriver.ChromeOptions()
    options.add_argument(f"--user-data-dir={profile_dir}")
    options.add_argument("--window-size=1366,900")
    options.add_argument("--lang=en-US")
    options.add_argument("--disable-notifications")
    options.add_argument("--no-sandbox")
    options.add_argument("--disable-dev-shm-usage")
    options.add_argument("--disable-gpu")
    options.add_argument("--ignore-certificate-errors")
    options.add_argument("--disable-blink-features=AutomationControlled")
    options.add_experimental_option("excludeSwitches", ["enable-automation"])
    options.add_experimental_option("useAutomationExtension", False)

    if config.headless:
        options.add_argument("--headless=new")

    binary = _find_browser_binary(config.custom_chrome_path)
    detected_major: Optional[int] = None
    if binary:
        options.binary_location = binary
        version_str = _get_windows_file_version(binary)
        detected_major = _parse_major_version(version_str)
        ver_label = f" (v{version_str})" if version_str else ""
        print(f"[INFO] Using browser binary: {binary}{ver_label}")

    driver_exe: Optional[Path] = None
    if config.custom_chromedriver_path and os.path.isfile(config.custom_chromedriver_path):
        driver_exe = Path(config.custom_chromedriver_path)
    elif detected_major is not None and detected_major <= 114:
        # Legacy Chrome (e.g. Chrome 109 on Windows 7) needs an explicit <=114 ChromeDriver
        driver_exe = _download_matching_chromedriver(detected_major, drivers_dir)

    if driver_exe:
        print(f"[INFO] Using ChromeDriver: {driver_exe}")
        driver = webdriver.Chrome(service=Service(executable_path=str(driver_exe)), options=options)
    else:
        try:
            driver = webdriver.Chrome(options=options)
        except SessionNotCreatedException as exc:
            # Recover automatically if Selenium picked a mismatched ChromeDriver (e.g. 114 vs 109)
            m = re.search(r"Current browser version is (\d+)\.", str(exc))
            fallback_major = int(m.group(1)) if m else detected_major
            if fallback_major is None:
                raise
            print(
                f"[WARN] ChromeDriver version mismatch detected for Chrome {fallback_major}. "
                "Fetching matching driver automatically..."
            )
            matched_exe = _download_matching_chromedriver(fallback_major, drivers_dir)
            if not matched_exe:
                raise
            _cleanup_profile_locks(profile_dir)
            driver = webdriver.Chrome(
                service=Service(executable_path=str(matched_exe)),
                options=options,
            )

    driver.set_page_load_timeout(config.page_load_timeout_seconds)

    try:
        driver.execute_cdp_cmd(
            "Page.addScriptToEvaluateOnNewDocument",
            {
                "source": (
                    "Object.defineProperty(navigator, 'webdriver', { get: () => undefined });"
                    "window.chrome = window.chrome || { runtime: {} };"
                )
            },
        )
    except Exception:
        pass

    return driver


def _clean_google_maps_url(raw_url: str) -> str:
    if not raw_url:
        return ""
    if "/maps/place/" in raw_url:
        return raw_url.split("?")[0].strip()
    return raw_url.strip()


def _unwrap_website_url(href: str) -> str:
    if not href:
        return ""
    href = href.strip()
    if "google.com/url?" in href:
        parsed = urlparse(href)
        q_vals = parse_qs(parsed.query).get("q")
        if q_vals:
            return q_vals[0].strip()
    return href


def _check_for_captcha_or_block(driver: webdriver.Chrome) -> None:
    current_url = (driver.current_url or "").lower()
    if "google.com/sorry" in current_url:
        raise CaptchaOrBlockError(
            "Google showed an unusual-traffic verification page (/sorry). "
            "Please solve it manually in the open browser or wait before retrying."
        )
    try:
        body_text = (driver.find_element(By.TAG_NAME, "body").text or "").lower()
        if "unusual traffic from your computer network" in body_text:
            raise CaptchaOrBlockError(
                "Google detected unusual traffic. Please solve the prompt manually or reduce scraping speed."
            )
    except NoSuchElementException:
        pass


def _dismiss_consent_if_present(driver: webdriver.Chrome) -> None:
    if "consent.google" not in (driver.current_url or "").lower():
        return
    for xpath in (
        "//button[contains(., 'Accept all')]",
        "//button[contains(., 'I agree')]",
        "//button[contains(., 'Reject all')]",
    ):
        buttons = driver.find_elements(By.XPATH, xpath)
        for btn in buttons:
            if btn.is_displayed():
                btn.click()
                time.sleep(2)
                return


def _is_card_sponsored(card_el) -> bool:
    """Detect whether a Google Maps feed card carries a Sponsored / Ad badge."""
    try:
        # Check exact short badge spans/divs inside the card
        badge_nodes = card_el.find_elements(By.XPATH, ".//span | .//div[@aria-label]")
        for node in badge_nodes:
            try:
                text = (node.text or "").strip().lower()
                aria = (node.get_attribute("aria-label") or "").strip().lower()
                if text in ("sponsored", "ad") or aria in ("sponsored", "ad"):
                    return True
            except StaleElementReferenceException:
                continue

        # Fallback: check link URL for ad click tracking
        links = card_el.find_elements(By.CSS_SELECTOR, "a[href]")
        for link in links:
            href = (link.get_attribute("href") or "").lower()
            if "/aclk" in href or "googleadservices.com" in href:
                return True
    except Exception:
        pass
    return False


def _collect_feed_candidates(
    driver: webdriver.Chrome,
    max_results: int,
    scroll_pause: float,
) -> List[Dict[str, object]]:
    """Scroll the Google Maps results feed and collect unique place cards."""
    feed = driver.find_element(By.CSS_SELECTOR, 'div[role="feed"]')
    candidates: List[Dict[str, object]] = []
    seen_hrefs = set()
    stale_scrolls = 0

    while len(candidates) < max_results and stale_scrolls < 4:
        cards = feed.find_elements(By.CSS_SELECTOR, "div.Nv2PK")
        added_this_round = 0

        for card in cards:
            try:
                link_els = card.find_elements(By.CSS_SELECTOR, "a.hfpxzc")
                if not link_els:
                    continue
                link_el = link_els[0]
                href = (link_el.get_attribute("href") or "").strip()
                title = (link_el.get_attribute("aria-label") or "").strip()
                if not href or href in seen_hrefs:
                    continue

                seen_hrefs.add(href)
                candidates.append(
                    {
                        "href": href,
                        "title": title,
                        "is_ad": _is_card_sponsored(card),
                    }
                )
                added_this_round += 1
                if len(candidates) >= max_results:
                    break
            except StaleElementReferenceException:
                continue

        if len(candidates) >= max_results:
            break

        # Check end-of-list indicator
        feed_text = (feed.text or "").lower()
        if "you've reached the end of the list" in feed_text:
            break

        if added_this_round == 0:
            stale_scrolls += 1
        else:
            stale_scrolls = 0

        driver.execute_script("arguments[0].scrollTop = arguments[0].scrollHeight;", feed)
        time.sleep(random.uniform(scroll_pause, scroll_pause + 1.0))

    return candidates


def _open_candidate_detail(
    driver: webdriver.Chrome,
    candidate: Dict[str, object],
    previous_heading: str,
    timeout: int = 12,
) -> bool:
    """Click the card in the feed (faster) or navigate directly to its URL."""
    target_href = str(candidate["href"])
    target_title = str(candidate["title"])

    clicked = False
    try:
        links = driver.find_elements(By.CSS_SELECTOR, 'div[role="feed"] a.hfpxzc')
        for link in links:
            if (link.get_attribute("href") or "").strip() == target_href:
                driver.execute_script(
                    "arguments[0].scrollIntoView({block:'center',inline:'nearest'});", link
                )
                time.sleep(0.2)
                try:
                    link.click()
                except ElementClickInterceptedException:
                    driver.execute_script("arguments[0].click();", link)
                clicked = True
                break
    except Exception:
        clicked = False

    if not clicked:
        driver.get(target_href)

    def _panel_loaded(drv):
        for selector in ("div[role='main'] h1.DUwDvf", "h1.DUwDvf", "div[role='main'] h1"):
            els = drv.find_elements(By.CSS_SELECTOR, selector)
            for el in els:
                txt = (el.text or "").strip()
                if txt and (
                    not clicked
                    or txt != previous_heading
                    or (target_title and txt.lower() == target_title.lower())
                ):
                    return True
        return False

    try:
        WebDriverWait(driver, timeout, poll_frequency=0.35).until(_panel_loaded)
        return True
    except TimeoutException:
        if clicked:
            # Fallback to direct navigation if clicking in feed timed out
            driver.get(target_href)
            try:
                WebDriverWait(driver, timeout, poll_frequency=0.35).until(
                    lambda d: len(d.find_elements(By.CSS_SELECTOR, "h1.DUwDvf, div[role='main'] h1")) > 0
                )
                return True
            except TimeoutException:
                return False
        return False


def _extract_text_first(root, selectors: List[str]) -> str:
    for selector in selectors:
        try:
            els = root.find_elements(By.CSS_SELECTOR, selector)
            for el in els:
                txt = (el.text or "").strip()
                if txt:
                    return txt
        except Exception:
            continue
    return ""


def _extract_review_count(main_el) -> int:
    # Prefer aria-label="123 reviews" or "1 review"
    try:
        review_els = main_el.find_elements(By.CSS_SELECTOR, 'span[aria-label*="review"]')
        for el in review_els:
            aria = el.get_attribute("aria-label") or ""
            m = re.search(r"([\d,]+)\s+review", aria, re.IGNORECASE)
            if m:
                return int(m.group(1).replace(",", ""))
    except Exception:
        pass

    # Fallback: parenthesized number inside rating header block (e.g. "4.8 (142)")
    try:
        header_block = _extract_text_first(main_el, ["div.F7nice"])
        m = re.search(r"\(([\d,]+)\)", header_block)
        if m:
            return int(m.group(1).replace(",", ""))
    except Exception:
        pass

    return 0


def _detect_profile_active(main_el) -> str:
    """Classify Google Business Profile status: Active, Unclaimed, or Closed."""
    try:
        panel_text = (main_el.text or "").lower()
    except Exception:
        panel_text = ""

    if "permanently closed" in panel_text:
        return "Permanently Closed"
    if "temporarily closed" in panel_text:
        return "Temporarily Closed"

    # Check for "Claim this business" link/button
    try:
        merchant_els = main_el.find_elements(
            By.CSS_SELECTOR, 'a[data-item-id="merchant"], button[data-item-id="merchant"]'
        )
        if merchant_els:
            return "Unclaimed"
        if "claim this business" in panel_text or "own this business?" in panel_text:
            return "Unclaimed"
    except Exception:
        pass

    return "Active"


def _extract_place_details(
    driver: webdriver.Chrome,
    city: str,
    category: str,
    is_ad: bool,
    fallback_url: str,
    fallback_title: str,
) -> Dict[str, object]:
    """Extract all SmartEdge lead fields from the currently open place detail panel."""
    try:
        main_el = driver.find_element(By.CSS_SELECTOR, 'div[role="main"]')
    except NoSuchElementException:
        main_el = driver.find_element(By.TAG_NAME, "body")

    business_name = _extract_text_first(main_el, ["h1.DUwDvf", "h1"]) or fallback_title

    # Phone Number
    phone = ""
    try:
        phone_btns = main_el.find_elements(By.CSS_SELECTOR, 'button[data-item-id^="phone:tel:"]')
        if phone_btns:
            item_id = phone_btns[0].get_attribute("data-item-id") or ""
            phone = item_id.replace("phone:tel:", "").strip()
            if not phone:
                phone = _extract_text_first(phone_btns[0], [".Io6YTe"])
            if not phone:
                aria = phone_btns[0].get_attribute("aria-label") or ""
                phone = aria.replace("Phone:", "").strip()
    except Exception:
        pass

    # Address
    address = ""
    try:
        addr_btns = main_el.find_elements(By.CSS_SELECTOR, 'button[data-item-id="address"]')
        if addr_btns:
            address = _extract_text_first(addr_btns[0], [".Io6YTe"])
            if not address:
                aria = addr_btns[0].get_attribute("aria-label") or ""
                address = aria.replace("Address:", "").strip()
    except Exception:
        pass

    # Website
    website = ""
    try:
        web_links = main_el.find_elements(By.CSS_SELECTOR, 'a[data-item-id="authority"]')
        if web_links:
            website = _unwrap_website_url(web_links[0].get_attribute("href") or "")
        else:
            web_btns = main_el.find_elements(By.CSS_SELECTOR, 'button[data-item-id="authority"]')
            if web_btns:
                website = _extract_text_first(web_btns[0], [".Io6YTe"])
    except Exception:
        pass

    review_count = _extract_review_count(main_el)
    profile_active = _detect_profile_active(main_el)

    current_url = driver.current_url or ""
    maps_url = (
        _clean_google_maps_url(current_url)
        if "/maps/place/" in current_url
        else _clean_google_maps_url(fallback_url)
    )

    return {
        "City": city,
        "Category": category,
        "Business Name": business_name,
        "Phone Number": phone,
        "Address": address,
        "Review Count": review_count,
        "Website": website,
        "Running Ads": "Yes" if is_ad else "No",
        "Google Maps URL": maps_url,
        "Profile Active": profile_active,
        "Status": "New",
    }


def scrape_city_category(
    driver: webdriver.Chrome,
    city: str,
    category: str,
    max_results: int,
    config: ScraperConfig,
    on_lead: Optional[Callable[[Dict[str, object]], None]] = None,
) -> List[Dict[str, object]]:
    """Search Google Maps for '<category> in <city>' and scrape matching businesses."""
    query = f"{category} in {city}".strip() if city and category else (category or city)
    search_url = f"https://www.google.com/maps/search/{quote_plus(query)}/?hl=en"
    print(f"\n[SEARCH] '{query}' (target max: {max_results})")

    driver.get(search_url)
    _human_pause(2.0, 3.2)
    _dismiss_consent_if_present(driver)
    _check_for_captcha_or_block(driver)

    # Wait for either the results feed OR a direct single-place panel
    try:
        WebDriverWait(driver, 20, poll_frequency=0.5).until(
            lambda d: (
                len(d.find_elements(By.CSS_SELECTOR, 'div[role="feed"]')) > 0
                or len(d.find_elements(By.CSS_SELECTOR, "h1.DUwDvf")) > 0
                or "can't find" in (d.find_element(By.TAG_NAME, "body").text or "").lower()
            )
        )
    except TimeoutException:
        _check_for_captcha_or_block(driver)
        print(f"[WARN] Timed out waiting for Google Maps results for '{query}'.")
        return []

    feeds = driver.find_elements(By.CSS_SELECTOR, 'div[role="feed"]')
    if not feeds:
        # Either 0 results or Google opened a single exact-match place page directly
        headings = driver.find_elements(By.CSS_SELECTOR, "h1.DUwDvf")
        if headings and (headings[0].text or "").strip():
            lead = _extract_place_details(
                driver=driver,
                city=city,
                category=category,
                is_ad=False,
                fallback_url=driver.current_url,
                fallback_title=(headings[0].text or "").strip(),
            )
            print(f"  [1/1] {lead['Business Name']} | Phone: {lead['Phone Number'] or '-'}")
            if on_lead:
                on_lead(lead)
            return [lead]
        print(f"[INFO] No results found for '{query}'.")
        return []

    candidates = _collect_feed_candidates(
        driver=driver,
        max_results=max_results,
        scroll_pause=config.scroll_pause_seconds,
    )
    print(f"[INFO] Found {len(candidates)} listing(s) in feed. Extracting details...")

    results: List[Dict[str, object]] = []
    previous_heading = ""

    for idx, cand in enumerate(candidates, start=1):
        _check_for_captcha_or_block(driver)
        loaded = _open_candidate_detail(driver, cand, previous_heading=previous_heading)
        if not loaded:
            print(f"  [{idx}/{len(candidates)}] Skipped (panel failed to load): {cand['title']}")
            continue

        _human_pause(config.min_delay_seconds, config.max_delay_seconds)
        lead = _extract_place_details(
            driver=driver,
            city=city,
            category=category,
            is_ad=bool(cand["is_ad"]),
            fallback_url=str(cand["href"]),
            fallback_title=str(cand["title"]),
        )
        previous_heading = str(lead["Business Name"])
        results.append(lead)
        if on_lead:
            on_lead(lead)
        print(
            f"  [{idx}/{len(candidates)}] {lead['Business Name']} | "
            f"Tel: {lead['Phone Number'] or '-'} | "
            f"Reviews: {lead['Review Count']} | "
            f"Ads: {lead['Running Ads']} | "
            f"Profile: {lead['Profile Active']}"
        )

    return results
