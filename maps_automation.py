"""
Automation Script for LogiNext QA Case Study
Author: Your Name
Role: QA Automation Candidate

Steps:
1. Open Google Maps
2. Click on Directions (via URL for stability)
3. Enter Starting Location (home)
4. Enter Destination (91 Springboard, Vikhroli)
5. Select first route / open details
6. Extract driving instructions into Excel
7. Take a screenshot

Notes:
- Uses stable Google Maps Directions URL parameters instead of brittle UI clicks
- Forces English UI (hl=en) to keep selectors/text stable
- Uses Selenium explicit waits and multiple fallback XPaths for resilience
- Pass --start and --dest via CLI, or edit constants below
"""

from __future__ import annotations

import argparse
import datetime
import sys
import time
import urllib.parse
from typing import Iterable, List, Optional
import re
import csv

from openpyxl import Workbook
from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.common.keys import Keys
from selenium.webdriver.chrome.options import Options as ChromeOptions
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from selenium.common.exceptions import TimeoutException, NoSuchElementException


# ---------------- CONFIG ----------------
DEFAULT_START_LOCATION = "Your Home Address Here"  # <- Replace or pass --start "<your address>"
DEFAULT_DESTINATION = "91 Springboard, Vikhroli, Mumbai"
EXCEL_FILE = "driving_instructions.xlsx"
CSV_FILE = "driving_instructions.csv"
SCREENSHOT_FILE = "maps_screenshot.png"
PAGE_LOAD_TIMEOUT_SECONDS = 45
ELEMENT_WAIT_SECONDS = 45
USE_MOBILE_EMULATION = False  # Keep desktop layout; change to True if you want mobile emulation
# ----------------------------------------


def build_directions_url(origin: str, destination: str) -> str:
    """Build a stable Google Maps Directions URL in English UI."""
    params = {
        "api": "1",
        "origin": origin,
        "destination": destination,
        "travelmode": "driving",
        "hl": "en",
    }
    return "https://www.google.com/maps/dir/?" + urllib.parse.urlencode(params, quote_via=urllib.parse.quote)


def setup_driver() -> webdriver.Chrome:
    options = ChromeOptions()
    options.add_argument("--start-maximized")
    options.add_argument("--lang=en-US")
    options.add_argument("--disable-gpu")
    options.add_argument("--disable-infobars")
    options.add_argument("--disable-notifications")
    options.add_argument("--no-sandbox")
    if USE_MOBILE_EMULATION:
        mobile_emulation = {"deviceName": "Pixel 5"}
        options.add_experimental_option("mobileEmulation", mobile_emulation)
    # Uncomment to run headless if desired
    # options.add_argument("--headless=new")
    driver = webdriver.Chrome(options=options)
    driver.set_page_load_timeout(PAGE_LOAD_TIMEOUT_SECONDS)
    return driver


def wait_for_any_xpath(driver: webdriver.Chrome, xpaths: Iterable[str], timeout: int = ELEMENT_WAIT_SECONDS):
    last_exc: Optional[Exception] = None
    end = time.time() + timeout
    while time.time() < end:
        for xp in xpaths:
            try:
                elem = driver.find_element(By.XPATH, xp)
                if elem:
                    return elem
            except Exception as exc:  # NoSuchElement or StaleElement
                last_exc = exc
        time.sleep(0.25)
    if last_exc:
        raise last_exc
    raise TimeoutException("Elements not found for any provided XPath")


def find_all_any_xpath(driver: webdriver.Chrome, xpaths: Iterable[str]) -> List:
    results = []
    for xp in xpaths:
        try:
            results.extend(driver.find_elements(By.XPATH, xp))
        except Exception:
            pass
    # De-duplicate by id if present
    seen = set()
    unique = []
    for el in results:
        try:
            el_id = el.id
        except Exception:
            el_id = id(el)
        if el_id in seen:
            continue
        seen.add(el_id)
        unique.append(el)
    return unique


def open_details_if_needed(driver: webdriver.Chrome) -> None:
    """Ensure the turn-by-turn steps panel is visible by clicking Details/Steps if present."""
    # Potential buttons or links to open steps
    candidates = [
        # Modern UI: button with span text "Details" or "Steps"
        "//button[.//span[normalize-space()='Details' or normalize-space()='Steps']]",
        # Sometimes it's a div with role button
        "//*[self::div or self::button][@role='button'][.//span[normalize-space()='Details' or normalize-space()='Steps']]",
        # Legacy card button
        "//div[contains(@class,'section-directions-trip')][1]//button[.//span[contains(.,'Details') or contains(.,'Steps')]]",
        # Aria label variants
        "//*[@aria-label='Steps' or contains(@aria-label,'Steps') or contains(@aria-label,'List of steps') or contains(@aria-label,'Details')]",
        # Tablist versions
        "//div[@role='tablist']//*[@role='tab' and (.//span[normalize-space()='Steps'] or contains(.,'Steps'))]",
        "//span[normalize-space()='Steps']/ancestor::*[@role='tab' or self::button]",
        # Simple text buttons
        "//button[normalize-space()='Steps']",
        "//button[contains(.,'Steps')]",
        "//button[normalize-space()='Details']",
        "//button[contains(.,'Details')]",
    ]
    try:
        btn = wait_for_any_xpath(driver, candidates, timeout=10)
        try:
            driver.execute_script("arguments[0].scrollIntoView({block: 'center'});", btn)
        except Exception:
            pass
        btn.click()
        # Small wait for panel to render
        WebDriverWait(driver, 10).until(
            EC.presence_of_element_located(
                (
                    By.XPATH,
                    "//div[contains(@class,'directions-mode-step') or contains(@class,'trip-details')]",
                )
            )
        )
    except Exception:
        # If not found, assume it's already open
        pass


def handle_consent_and_popups(driver: webdriver.Chrome) -> None:
    """Dismiss Google consent/cookie banners and in-page popups if present."""
    candidates = [
        # Common consent buttons
        "//button[@id='L2AGLb']",
        "//button[.//span[normalize-space()='I agree' or normalize-space()='I Agree']]",
        "//button[normalize-space()='I agree' or normalize-space()='I Agree']",
        "//button[.//span[contains(.,'Accept all') or contains(.,'Accept All')]]",
        "//button[contains(.,'Accept all') or contains(.,'Accept All')]",
        "//button[.//span[contains(.,'Reject all') or contains(.,'Reject All')]]",
        "//button[contains(.,'Reject all') or contains(.,'Reject All')]",
        "//button[.//span[normalize-space()='OK' or normalize-space()='Ok' or normalize-space()='Got it']]",
        "//button[normalize-space()='OK' or normalize-space()='Ok' or normalize-space()='Got it']",
        # Maps-specific consent within iframe sometimes
        "//form//button[@type='submit' and (contains(.,'I agree') or contains(.,'Accept all'))]",
    ]
    try:
        # Try within default content
        for _ in range(2):
            elems = find_all_any_xpath(driver, candidates)
            for el in elems:
                try:
                    if el.is_displayed() and el.is_enabled():
                        el.click()
                        time.sleep(0.4)
                except Exception:
                    continue
        # Try inside iframes that contain consent
        frames = driver.find_elements(By.TAG_NAME, "iframe")
        for idx, fr in enumerate(frames):
            try:
                src = fr.get_attribute("src") or ""
                title = fr.get_attribute("title") or ""
                if "consent" in src.lower() or "consent" in title.lower() or "privacy" in title.lower():
                    driver.switch_to.frame(fr)
                    inner_elems = find_all_any_xpath(driver, candidates)
                    for el in inner_elems:
                        try:
                            if el.is_displayed() and el.is_enabled():
                                el.click()
                                time.sleep(0.4)
                        except Exception:
                            continue
                    driver.switch_to.default_content()
            except Exception:
                try:
                    driver.switch_to.default_content()
                except Exception:
                    pass
        # Generic close buttons on dialogs
        close_candidates = [
            "//button[@aria-label='Close' or @aria-label='Dismiss']",
            "//div[@role='dialog']//button[.//span[normalize-space()='OK' or normalize-space()='Got it' or contains(.,'Close')]]",
            "//button[.//span[contains(.,'Got it')]]",
        ]
        for el in find_all_any_xpath(driver, close_candidates):
            try:
                if el.is_displayed() and el.is_enabled():
                    el.click()
            except Exception:
                continue
    except Exception:
        pass


def confirm_first_suggestion(input_el) -> None:
    """Hit down+enter to pick the first autocomplete suggestion for a search box."""
    try:
        input_el.send_keys(Keys.ARROW_DOWN)
        input_el.send_keys(Keys.RETURN)
    except Exception:
        try:
            input_el.send_keys(Keys.RETURN)
        except Exception:
            pass


def extract_step_texts(driver: webdriver.Chrome) -> List[str]:
    """Collect visible turn-by-turn instruction texts with multiple fallbacks."""
    # Try to open details first
    open_details_if_needed(driver)

    # Candidate XPaths for step items
    step_item_xpaths = [
        # Common legacy class
        "//div[contains(@class,'directions-mode-step')]",
        # Trip details list items
        "//div[contains(@class,'trip-details') and @role='region']//div[@role='listitem']",
        # Any list items under a steps/itinerary region
        "//div[@role='region' and .//span[contains(.,'Steps') or contains(.,'Details')]]//div[@role='listitem']",
        # Fallback: items within sidebar panel having text-like content
        "//div[@role='complementary']//div[@role='listitem']",
        # Modern steps list
        "//div[@role='region' and .//h2[contains(.,'Steps')]]//div[@role='listitem']",
        # Explicit role=list container
        "//div[@role='region']//div[@role='list']//div[@role='listitem']",
        # Items that look like instructions
        "//div[@role='listitem']//*[self::div or self::span][contains(@class,'instruction') or contains(@class,'step') or contains(@class,'directions')]",
    ]

    # Ensure at least one step element appears
    try:
        wait_for_any_xpath(driver, step_item_xpaths, timeout=ELEMENT_WAIT_SECONDS)
    except Exception:
        # One more attempt: sometimes route not selected; click the first route
        select_first_route(driver)
        wait_for_any_xpath(driver, step_item_xpaths, timeout=ELEMENT_WAIT_SECONDS)

    # Scroll container to load all steps (lazy-load)
    try:
        container_candidates = [
            "//div[contains(@class,'trip-details') and @role='region']",
            "//div[@role='complementary']//div[contains(@class,'pane') and @role='region']",
            "//div[@role='region' and (contains(@aria-label,'Steps') or contains(@aria-label,'Itinerary') or contains(@aria-label,'Directions'))]",
        ]
        try:
            container = wait_for_any_xpath(driver, container_candidates, timeout=5)
        except Exception:
            container = driver.find_element(By.XPATH, "//div[@role='region']")
        last_height = -1
        for _ in range(30):
            driver.execute_script("arguments[0].scrollTop = arguments[0].scrollHeight;", container)
            time.sleep(0.15)
            new_height = driver.execute_script("return arguments[0].scrollTop;", container)
            if new_height == last_height:
                break
            last_height = new_height
    except Exception:
        pass

    elements = find_all_any_xpath(driver, step_item_xpaths)
    texts: List[str] = []
    for el in elements:
        try:
            txt = el.text.strip()
            if txt:
                texts.append(txt)
        except Exception:
            continue

    # De-duplicate consecutive duplicates
    deduped: List[str] = []
    for t in texts:
        if not deduped or deduped[-1] != t:
            deduped.append(t)
    # Fallback: try to extract from the visible sidebar as plain text if steps list didn't parse
    if not deduped:
        try:
            sidebar_candidates = [
                "//div[@role='complementary']",
                "//div[contains(@class,'side-pane') or contains(@class,'pane')][@role='region']",
            ]
            sidebar = wait_for_any_xpath(driver, sidebar_candidates, timeout=5)
            raw = sidebar.text.splitlines()
            raw = [r.strip() for r in raw if r.strip()]
            # Heuristic: keep lines that include turn phrases or distances
            keywords = [
                'left', 'right', 'u-turn', 'continue', 'merge', 'exit', 'toward', 'keep', 'at the',
                'km', 'm ', 'min', 'destination will be', 'head', 'slight', 'ramp', 'roundabout',
            ]
            for line in raw:
                lower = line.lower()
                if any(k in lower for k in keywords) and len(line) > 8:
                    deduped.append(line)
        except Exception:
            pass
    # Last-resort JS: gather list-like items from likely steps containers, maintain order
    if not deduped:
        try:
            js = """
            function collectTexts(root) {
              const arr = [];
              const items = root.querySelectorAll('[role="listitem"], li, div');
              for (const el of items) {
                const t = (el.innerText || '').trim();
                if (t) arr.push(t);
              }
              return arr;
            }
            let candidates = [];
            const regionList = document.querySelectorAll('[role="region"]');
            for (const r of regionList) {
              if ((r.innerText||'').match(/Steps|Itinerary|Directions/i)) {
                candidates.push(r);
              }
            }
            if (candidates.length === 0) {
              const alt = document.querySelector('[aria-label*="Steps" i], [aria-label*="Itinerary" i], [aria-label*="Directions" i]');
              if (alt) candidates.push(alt);
            }
            let best = [];
            for (const c of candidates) {
              const texts = collectTexts(c);
              if (texts.length > best.length) best = texts;
            }
            return best;
            """
            texts = driver.execute_script(js) or []
            for ln in texts:
                low = ln.lower()
                if any(k in low for k in ['left','right','u-turn','continue','merge','exit','toward','keep','roundabout','ramp','destination','take','head','slight']) and len(ln) > 8:
                    deduped.append(ln)
        except Exception:
            pass
    return deduped


def select_first_route(driver: webdriver.Chrome) -> None:
    """Click the first route card if multiple routes are shown."""
    route_candidates = [
        # Legacy route card
        "(//div[contains(@class,'section-directions-trip')])[1]",
        # Modern listbox variant
        "(//div[@role='listbox']//div[@role='option'])[1]",
        # Radio options labelled as routes
        "(//div[@role='radiogroup']//div[@role='radio'])[1]",
        # Buttons with ETA text
        "(//div[@role='complementary']//button[.//span[contains(.,'min')]])[1]",
        # Generic: first card in sidebar
        "(//div[@role='complementary']//div[contains(@class,'card') or contains(@class,'trip')])[1]",
    ]
    try:
        route = wait_for_any_xpath(driver, route_candidates, timeout=10)
        try:
            driver.execute_script("arguments[0].scrollIntoView({block: 'center'});", route)
        except Exception:
            pass
        route.click()
        time.sleep(1.5)
    except Exception:
        # If not clickable, assume it's already selected
        pass


def open_print_directions_and_scrape(driver: webdriver.Chrome) -> List[str]:
    """Open the print-friendly directions page and scrape step list items.

    Returns list of instruction strings, or empty list if unavailable.
    """
    # Try to locate a Print control directly
    print_candidates = [
        "//button[@aria-label='Print']",
        "//button[.//span[normalize-space()='Print']]",
        "//span[normalize-space()='Print']/ancestor::*[@role='button' or self::button]",
        "//*[@role='button' and .//span[contains(.,'Print')]]",
    ]

    # If not found, attempt to open a 'More actions' menu first
    more_menu_candidates = [
        "//button[@aria-label='More actions' or contains(@aria-label,'More') or contains(@aria-label,'Menu')]",
        "//*[@role='button'][.//span[normalize-space()='More']]",
        "//button[.//span[contains(.,'More')]]",
    ]

    def try_click(xpath_list: List[str], timeout: int = 6) -> bool:
        try:
            el = wait_for_any_xpath(driver, xpath_list, timeout=timeout)
            try:
                driver.execute_script("arguments[0].scrollIntoView({block: 'center'});", el)
            except Exception:
                pass
            el.click()
            return True
        except Exception:
            return False

    # Ensure details/steps are open so the toolbar is available
    open_details_if_needed(driver)
    time.sleep(0.5)

    if not try_click(print_candidates, timeout=5):
        # Open the overflow menu and then click Print
        try_click(more_menu_candidates, timeout=5)
        time.sleep(0.5)
        if not try_click(print_candidates, timeout=5):
            return []

    # A new tab/window should open
    try:
        WebDriverWait(driver, 10).until(lambda d: len(d.window_handles) >= 2)
        driver.switch_to.window(driver.window_handles[-1])
    except Exception:
        # If no new window, stay in current
        pass

    # Try to switch the print page to "Text only" when available
    try:
        toggle_candidates = [
            "//label[.//span[normalize-space()='Text only'] or contains(.,'Text only')]",
            "//span[normalize-space()='Text only']/ancestor::label",
            "//input[@type='radio' and (contains(@value,'text') or contains(@aria-label,'Text'))]",
            "//button[.//span[normalize-space()='Text only']]",
        ]
        el = wait_for_any_xpath(driver, toggle_candidates, timeout=4)
        try:
            driver.execute_script("arguments[0].scrollIntoView({block: 'center'});", el)
        except Exception:
            pass
        el.click()
        time.sleep(0.5)
    except Exception:
        pass

    # Wait for any list of steps to appear on the print page
    list_selectors = [
        (By.XPATH, "//ol/li"),
        (By.XPATH, "//ul/li"),
        (By.XPATH, "//*[contains(@class,'directions') or contains(@class,'steps')]//li"),
    ]
    steps: List[str] = []
    try:
        found = False
        for by, xp in list_selectors:
            try:
                WebDriverWait(driver, 8).until(EC.presence_of_element_located((by, xp)))
                elems = driver.find_elements(by, xp)
                if elems:
                    found = True
                    for el in elems:
                        txt = (el.text or '').strip()
                        if txt:
                            steps.append(txt)
                    if steps:
                        break
            except Exception:
                continue
        if not found:
            # Fallback: get all text and split by newlines, filter for instruction-like lines
            body_text = driver.execute_script("return document.body ? document.body.innerText : '';") or ""
            lines = [ln.strip() for ln in str(body_text).split('\n') if ln.strip()]
            keywords = ['turn', 'head', 'continue', 'take', 'keep', 'merge', 'exit', 'toward', 'roundabout', 'ramp', 'destination', 'onto', 'via']
            for ln in lines:
                low = ln.lower()
                if any(k in low for k in keywords) and 8 < len(ln) < 220 and not ln.isdigit():
                    steps.append(ln)
        # Try once more to click a Details/Expand on the print page if items look too few
        if len(steps) < 3:
            try:
                details_candidates = [
                    "//button[.//span[normalize-space()='Details'] or contains(.,'Details')]",
                    "//a[normalize-space()='Details']",
                ]
                if try_click(details_candidates, timeout=3):
                    time.sleep(0.5)
                    for by, xp in list_selectors:
                        elems = driver.find_elements(by, xp)
                        for el in elems:
                            txt = (el.text or '').strip()
                            if txt and txt not in steps:
                                steps.append(txt)
            except Exception:
                pass
        # Filter out non-step items and keep instruction-like lines
        kw = [
            'turn', 'head', 'continue', 'take', 'keep', 'merge', 'exit', 'toward', 'roundabout',
            'ramp', 'destination', 'onto', 'via', 'at the', 'u-turn', 'slight', 'arrive'
        ]
        dist_re = re.compile(r"\b\d+(?:\.\d+)?\s?(?:km|m|mi|ft)\b", re.IGNORECASE)
        cleaned: List[str] = []
        for t in steps:
            low = t.lower()
            if low in ('saved', 'recents', 'get the app', 'mumbai'):
                continue
            if any(k in low for k in kw) or dist_re.search(t):
                cleaned.append(t)
        steps = cleaned
    finally:
        # Do not close the tab to allow manual inspection if needed; switch back
        try:
            driver.switch_to.window(driver.window_handles[0])
        except Exception:
            pass

    return steps


def save_instructions_to_excel(steps: List[str], excel_path: str) -> None:
    wb = Workbook()
    ws = wb.active
    ws.title = "Driving Instructions"
    ws.append(["Step No.", "Instruction"])
    for idx, step in enumerate(steps, start=1):
        ws.append([idx, step])
    try:
        wb.save(excel_path)
    except PermissionError:
        # If file is open/locked, write to a timestamped file instead
        ts = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")
        fallback = f"driving_instructions_{ts}.xlsx"
        wb.save(fallback)
        print(f"[i] '{excel_path}' was locked. Saved as '{fallback}' instead.")


def extract_directions(start_location: str, destination: str) -> None:
    driver = setup_driver()
    try:
        print("[1/6] Loading directions URL...")
        url = build_directions_url(start_location, destination)
        driver.get(url)
        handle_consent_and_popups(driver)

        # Wait for directions results to appear (route summary or ETA visible)
        try:
            print("[2/6] Waiting for route options...")
            WebDriverWait(driver, ELEMENT_WAIT_SECONDS).until(
                EC.any_of(
                    EC.presence_of_element_located((By.XPATH, "//div[contains(@class,'section-directions-trip')]")),
                    EC.presence_of_element_located((By.XPATH, "//div[@aria-label='Routes' or @aria-label='Route options' or contains(@aria-label,'Directions') or contains(@aria-label,'Itinerary')]")),
                    EC.presence_of_element_located((By.XPATH, "//div[contains(@class,'trip-details') or contains(@class,'directions')][@role='region']")),
                )
            )
        except TimeoutException:
            # As a fallback, try opening directions via the UI
            print("[2b] Fallback to UI-driven flow...")
            driver.get("https://maps.google.com/?hl=en")
            handle_consent_and_popups(driver)
            WebDriverWait(driver, ELEMENT_WAIT_SECONDS).until(
                EC.element_to_be_clickable((By.ID, "searchbox-directions"))
            ).click()

            # Enter start
            print("[3/6] Entering start address...")
            start_input = WebDriverWait(driver, ELEMENT_WAIT_SECONDS).until(
                EC.presence_of_element_located(
                    (
                        By.XPATH,
                        "//input[@aria-label='Choose starting point, or click on the map...' or @aria-label='Choose starting point' or @aria-label='Starting point']",
                    )
                )
            )
            start_input.clear()
            start_input.send_keys(start_location)
            time.sleep(0.5)
            confirm_first_suggestion(start_input)

            # Enter destination
            print("[4/6] Entering destination address...")
            dest_input = WebDriverWait(driver, ELEMENT_WAIT_SECONDS).until(
                EC.presence_of_element_located(
                    (
                        By.XPATH,
                        "//input[@aria-label='Choose destination, or click on the map...' or @aria-label='Choose destination' or @aria-label='Destination']",
                    )
                )
            )
            dest_input.clear()
            dest_input.send_keys(destination)
            time.sleep(0.5)
            confirm_first_suggestion(dest_input)

            # Allow results time to render
            print("[5/6] Waiting for results...")
            WebDriverWait(driver, ELEMENT_WAIT_SECONDS).until(
                EC.any_of(
                    EC.presence_of_element_located((By.XPATH, "//div[contains(@class,'section-directions-trip')]")),
                    EC.presence_of_element_located((By.XPATH, "//div[contains(@class,'trip-details') or contains(@class,'directions')][@role='region']")),
                )
            )

        # Ensure a route is selected and details are visible
        print("[6/6] Selecting first route and extracting steps...")
        select_first_route(driver)
        steps = extract_step_texts(driver)
        print(f"[info] Steps found: {len(steps)}")
        if not steps:
            print("[info] Trying print-friendly text directions fallback...")
            steps = open_print_directions_and_scrape(driver)
            print(f"[info] Print page steps found: {len(steps)}")
        # Ultimate fallback: use Share link to open text directions in a new tab and parse
        if len(steps) < 3:
            try:
                share_candidates = [
                    "//button[@aria-label='Share' or contains(@aria-label,'Share')]",
                    "//*[@role='button'][.//span[normalize-space()='Share']]",
                    "//button[.//span[contains(.,'Share')]]",
                ]
                def try_click(xpath_list: List[str], timeout: int = 6) -> bool:
                    try:
                        el = wait_for_any_xpath(driver, xpath_list, timeout=timeout)
                        el.click()
                        return True
                    except Exception:
                        return False
                if try_click(share_candidates, timeout=5):
                    time.sleep(0.5)
                    copy_link_candidates = [
                        "//button[.//span[normalize-space()='Copy link'] or contains(.,'Copy link')]",
                        "//span[normalize-space()='Copy link']/ancestor::button",
                        "//button[@data-tooltip*='Copy link']",
                    ]
                    if try_click(copy_link_candidates, timeout=5):
                        # Try to read clipboard link via JS Permissions (often blocked), so fallback: locate link element
                        link_candidates = [
                            "//a[contains(@href,'google.com') and (contains(@href,'dir') or contains(@href,'maps'))]",
                            "//input[@type='text' and contains(@value,'google.com/maps')]",
                        ]
                        link_text = None
                        for xp in link_candidates:
                            try:
                                el = driver.find_element(By.XPATH, xp)
                                link_text = el.get_attribute('href') or el.get_attribute('value')
                                if link_text:
                                    break
                            except Exception:
                                continue
                        if link_text:
                            driver.switch_to.new_window('tab')
                            driver.get(link_text)
                            time.sleep(2)
                            body_text = driver.execute_script("return document.body ? document.body.innerText : '';") or ""
                            lines = [ln.strip() for ln in str(body_text).split('\n') if ln.strip()]
                            keywords = ['turn', 'head', 'continue', 'take', 'keep', 'merge', 'exit', 'toward', 'roundabout', 'ramp', 'destination', 'onto', 'via']
                            for ln in lines:
                                low = ln.lower()
                                if any(k in low for k in keywords) and 8 < len(ln) < 220 and not ln.isdigit():
                                    steps.append(ln)
                            try:
                                driver.close()
                                driver.switch_to.window(driver.window_handles[0])
                            except Exception:
                                pass
            except Exception:
                pass

        save_instructions_to_excel(steps, EXCEL_FILE)
        print(f"Driving instructions saved in {EXCEL_FILE}")

        # Also write CSV with best-effort instructions
        csv_rows: List[str] = steps[:]
        if not csv_rows:
            try:
                body_text = driver.execute_script("return document.body ? document.body.innerText : '';") or ""
                lines = [ln.strip() for ln in str(body_text).split('\n') if ln.strip()]
                keywords = ['turn', 'head', 'continue', 'take', 'keep', 'merge', 'exit', 'toward', 'roundabout', 'ramp', 'destination']
                for ln in lines:
                    low = ln.lower()
                    if any(k in low for k in keywords) and 8 < len(ln) < 220 and not ln.isdigit():
                        csv_rows.append(ln)
            except Exception:
                pass
        try:
            with open(CSV_FILE, mode='w', newline='', encoding='utf-8') as f:
                writer = csv.writer(f)
                writer.writerow(["Step No.", "Instruction"])
                for idx, line in enumerate(csv_rows, start=1):
                    writer.writerow([idx, line])
            print(f"Driving instructions also saved as CSV in {CSV_FILE}")
        except PermissionError:
            ts = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")
            alt = f"driving_instructions_{ts}.csv"
            with open(alt, mode='w', newline='', encoding='utf-8') as f:
                writer = csv.writer(f)
                writer.writerow(["Step No.", "Instruction"])
                for idx, line in enumerate(csv_rows, start=1):
                    writer.writerow([idx, line])
            print(f"[i] '{CSV_FILE}' was locked. Saved as '{alt}' instead.")

        # If the Excel was empty (no steps) but CSV fallback has rows, mirror into Excel too
        if not steps and csv_rows:
            save_instructions_to_excel(csv_rows, EXCEL_FILE)
            print("Excel populated using fallback instructions.")

        # Screenshot of the current view
        driver.save_screenshot(SCREENSHOT_FILE)
        print(f"Screenshot saved as {SCREENSHOT_FILE}")

    finally:
        driver.quit()


def parse_args(argv: Optional[List[str]] = None) -> argparse.Namespace:
    parser = argparse.ArgumentParser(description="Automate Google Maps directions and export steps.")
    parser.add_argument("--start", dest="start", default=DEFAULT_START_LOCATION, help="Start location (origin address)")
    parser.add_argument("--dest", dest="dest", default=DEFAULT_DESTINATION, help="Destination address")
    return parser.parse_args(argv)


if __name__ == "__main__":
    args = parse_args()
    if not args.start or args.start == DEFAULT_START_LOCATION:
        print("[!] Please provide your actual start address via --start \"<address>\" or edit DEFAULT_START_LOCATION in maps_automation.py")
    extract_directions(args.start, args.dest)


