"""
Bloomingdales Filter Scraper - module form (FINAL)
Exposes: run(excel_path, logger=print, chrome_version=148) -> dict

Hub contract, identical to jcpenney.py / nordstrom.py / kohls.py: reads URLs
from Sheet1 column A, skips rows already marked "Done" in column B, writes one
sheet per URL (columns "Filter Bucket" / "Filter Attribute"), marks the row Done
after each successful save so re-uploading the downloaded file resumes.

Per-URL flow (Kohl's-style: fresh driver + homepage warm-up + cooldown, since
Bloomingdales sits behind Akamai Bot Manager):
1. Open the URL and wait for the page to load.
2. Click the FILTER button (id="filter").
3. In the slideout, scroll down and click "See more filters" to reveal every
   facet bucket, then scroll back up.
4. Walk every facet bucket, expand it, expand its in-panel "more" toggle until
   the full value list is revealed, scroll the panel so lazy rows mount, then
   pull the facet values.

THREE BUGS THIS FIXES, ALL SEEN IN THE WILD:

(a) ElementNotInteractableException killed the whole URL.
    Accordion headers can be in the DOM but not natively interactable (zero-size
    or mid-transition inside the slideout). The bedding page has these; the
    swimsuits page does not, which is why one URL passed and the next died. FIX:
    every click in this module is now JS-first (js_click), so Selenium's
    interactability check is never invoked and the exception cannot be raised.

(b) One bad bucket failed all the others.
    The per-bucket except only caught StaleElementReferenceException and
    IndexError. Anything else escaped the loop, propagated out, and run() marked
    the entire row failed, discarding every bucket already scraped. FIX: the
    per-bucket handler now catches Exception, logs a warning, and continues.

(c) Long facet lists were truncated.
    Bloomingdales hides most values of long facets (Brand, Color, Designer)
    behind an in-panel "more" toggle. Older code only clicked the slideout-level
    "See more filters", which reveals extra CATEGORIES, not extra values inside a
    category. FIX: expand_panel_values clicks the in-panel toggle until the full
    list is out, mirroring what the other four scrapers already do per panel.

The SIZE bucket is special. It does NOT render values directly; it holds a native
<select> ("Size Type", dynamic id) whose options are each their own sub-facet
(Plus Sizes, Bras, etc.). Selecting an option re-renders a tile grid of div.item
elements. So for SIZE we loop every option (skipping the "Select Size Range"
placeholder), select it, wait for the tiles to re-render, and scrape them. Each
range is recorded as "Size - <range name>" so ranges stay grouped while the
2-column output shape is preserved.
"""

import time
import re
import os
import shutil
from collections import OrderedDict
from typing import Callable

import undetected_chromedriver as uc
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Alignment
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from selenium.common.exceptions import (
    TimeoutException,
    NoSuchElementException,
    StaleElementReferenceException,
)

# ── CONFIG ────────────────────────────────────────────────────────────────────
HOME_URL = "https://www.bloomingdales.com/"
FILTER_BUTTON_ID = "filter"
STATUS_DONE = "Done"
COOLDOWN_SECONDS = 60

# The "Size Type" dropdown inside the SIZE facet bucket. Its element id is
# dynamic (v-1, v-10, ...), so locate it by a stable attribute.
SIZE_SELECT_CSS = "select[aria-label='Size Type'], select[name='dropdown']"
SIZE_PLACEHOLDER_VALUE = "Select Size Range"

# In-panel "reveal more values" control. "less" and "filters" are excluded so we
# never collapse a list back or re-click the slideout-level "See more filters".
PANEL_MORE_EXACT = {
    "more", "see more", "show more", "see all", "view all",
    "view more", "load more", "show all",
}
PANEL_MORE_PREFIX = (
    "see more", "show more", "view more", "load more", "see all", "view all",
)
PANEL_MORE_EXCLUDE = ("less", "filters")
PANEL_MORE_MAX_CLICKS = 30
# ─────────────────────────────────────────────────────────────────────────────


def js_click(driver, element) -> bool:
    """Click via JavaScript, always. This bypasses Selenium's interactability
    check entirely, so ElementNotInteractableException and
    ElementClickInterceptedException can never be raised. Returns True on
    success. Never raises."""
    try:
        driver.execute_script("arguments[0].scrollIntoView({block:'center'});", element)
        time.sleep(0.15)
    except Exception:
        pass
    try:
        driver.execute_script("arguments[0].click();", element)
        return True
    except Exception:
        return False


def make_driver(chrome_version: int = 148):
    """Plain uc.Chrome, no headless flag. chrome_version comes from the hub
    sidebar; set it to your installed Chrome major version
    (chrome://settings/help).

    Retries once after clearing uc's cached driver to dodge the Windows
    FileExistsError [WinError 183] rename bug, which fires when a previous
    chromedriver process still holds the cached executable."""

    def _make():
        options = uc.ChromeOptions()
        options.add_argument("--start-maximized")
        return uc.Chrome(options=options, version_main=chrome_version)

    try:
        return _make()
    except (FileExistsError, PermissionError):
        os.system("taskkill /f /im chromedriver.exe >nul 2>&1")
        os.system("taskkill /f /im undetected_chromedriver.exe >nul 2>&1")
        shutil.rmtree(
            os.path.expandvars(r"%APPDATA%\undetected_chromedriver"),
            ignore_errors=True,
        )
        return _make()


def warm_up(driver, logger: Callable = print):
    """Open the homepage, fixed sleep, then human-like scrolling before touching
    the target URL. Builds legitimate-looking cookies for Akamai."""
    logger("Opening Bloomingdales Homepage...")
    driver.get(HOME_URL)
    time.sleep(5)
    driver.execute_script("window.scrollTo(0, 500)")
    time.sleep(2)
    driver.execute_script("window.scrollTo(0, 1200)")
    time.sleep(2)
    driver.execute_script("window.scrollTo(0, 0)")
    time.sleep(2)
    logger(f"Cookies Loaded: {len(driver.get_cookies())}")


def open_page(driver, url: str, logger: Callable = print):
    """Step 1. Raising here leaves the row blank so it retries next run."""
    logger("Opening Target Page...")
    driver.get(url)
    time.sleep(10)
    logger(f"Page Title: {driver.title}")

    if "Access Denied" in (driver.title or ""):
        raise RuntimeError(
            "Blocked by Akamai (Access Denied page). Switch network "
            "(VPN/hotspot) and rerun to retry this row."
        )


def dismiss_popups(driver, logger: Callable = print):
    """Cookie banner / email modal can sit on top of the page and swallow
    clicks. Best-effort, never fatal."""
    selectors = [
        (By.ID, "onetrust-accept-btn-handler"),
        (By.CSS_SELECTOR, "button[aria-label='Close']"),
        (By.CSS_SELECTOR, "button.close-icon"),
        (By.CSS_SELECTOR, "[data-auto-id='closeIcon']"),
    ]
    for by, selector in selectors:
        try:
            elem = WebDriverWait(driver, 3).until(
                EC.presence_of_element_located((by, selector))
            )
            if js_click(driver, elem):
                logger(f"   -> Dismissed popup ({selector})")
                time.sleep(0.5)
        except TimeoutException:
            continue
        except Exception:
            continue


def click_filter_button(driver, logger: Callable = print, max_scroll_attempts: int = 6):
    """Step 2: scroll until the sticky filter bar renders, then open the facet
    slideout. JS-click, so interactability is never an issue."""
    dismiss_popups(driver, logger=logger)

    logger("-> Scrolling down to reveal the filter bar")
    filter_button = None
    for attempt in range(max_scroll_attempts):
        driver.execute_script("window.scrollBy(0, 600);")
        time.sleep(1)
        try:
            filter_button = WebDriverWait(driver, 5).until(
                EC.presence_of_element_located((By.ID, FILTER_BUTTON_ID))
            )
            break
        except TimeoutException:
            logger(f"   -> FILTER button not present yet (scroll attempt {attempt + 1})")
            continue

    if filter_button is None:
        raise RuntimeError("FILTER button (id='filter') never appeared after scrolling.")

    if not js_click(driver, filter_button):
        raise RuntimeError("FILTER button found but could not be clicked.")
    logger("-> FILTER button clicked, waiting for slideout")

    WebDriverWait(driver, 15).until(
        EC.presence_of_element_located((By.ID, "sort-and-filter"))
    )
    time.sleep(1)


def click_see_more_filters(driver, logger: Callable = print):
    """Step 3: inside the slideout, click See more filters to reveal any hidden
    filter CATEGORIES (buckets). Not all pages have this button."""
    try:
        slideout_body = WebDriverWait(driver, 10).until(
            EC.presence_of_element_located((By.ID, "sort-and-filter-slideout-body"))
        )
    except TimeoutException:
        logger("-> Slideout body not found, continuing")
        return

    logger("-> Scrolling slideout body down")
    try:
        driver.execute_script(
            "arguments[0].scrollTop = arguments[0].scrollHeight;", slideout_body
        )
    except Exception:
        pass
    time.sleep(1)

    try:
        see_more_button = WebDriverWait(driver, 10).until(
            EC.presence_of_element_located(
                (By.XPATH, "//button[contains(@class,'see-more-filters')]")
            )
        )
        if js_click(driver, see_more_button):
            logger("-> Clicked 'See more filters'")
            time.sleep(1.5)
    except TimeoutException:
        logger("-> 'See more filters' button not found, assuming all facets already visible")
    except Exception as e:
        logger(f"-> 'See more filters' click skipped: {type(e).__name__}")

    logger("-> Scrolling slideout body back to top")
    try:
        driver.execute_script("arguments[0].scrollTop = 0;", slideout_body)
    except Exception:
        pass
    time.sleep(1)


def best_text(driver, element) -> str:
    """Selenium's .text is empty for elements still hidden or mid CSS
    transition. Fall back to JS textContent."""
    try:
        t = (element.text or "").strip()
    except Exception:
        t = ""
    if t:
        return t
    try:
        return (driver.execute_script(
            "return (arguments[0].textContent || '').replace(/\\s+/g, ' ').trim();",
            element,
        ) or "").strip()
    except Exception:
        return ""


def _looks_like_more_toggle(label: str) -> bool:
    """True if a control's label is an in-panel 'reveal more values' toggle."""
    if not label:
        return False
    if any(bad in label for bad in PANEL_MORE_EXCLUDE):
        return False
    if label in PANEL_MORE_EXACT:
        return True
    return any(label.startswith(p) for p in PANEL_MORE_PREFIX)


def scroll_within_panel(driver, content, max_scrolls: int = 15) -> None:
    """Scroll a facet panel to its bottom repeatedly so lazy-rendered value rows
    mount, then return to the top. Best-effort, never fatal."""
    try:
        last_height = driver.execute_script("return arguments[0].scrollHeight", content)
        for _ in range(max_scrolls):
            driver.execute_script(
                "arguments[0].scrollTop = arguments[0].scrollHeight", content
            )
            time.sleep(0.25)
            new_height = driver.execute_script("return arguments[0].scrollHeight", content)
            if new_height == last_height:
                break
            last_height = new_height
        driver.execute_script("arguments[0].scrollTop = 0", content)
        time.sleep(0.15)
    except Exception:
        pass


def expand_panel_values(driver, content, bucket_name: str, logger: Callable = print) -> None:
    """Fix (c). Click the in-panel 'more' toggle until the full value list is
    revealed, scrolling between clicks to mount lazy rows. Scoped to `content`
    (the aria-controls panel) so it can never touch the slideout-level 'See more
    filters'. After clicking, 'more' becomes 'less', which is excluded, so the
    loop terminates naturally. Never raises."""
    clicks = 0
    for _ in range(PANEL_MORE_MAX_CLICKS):
        scroll_within_panel(driver, content)

        try:
            candidates = content.find_elements(
                By.XPATH, ".//button | .//a | .//*[@role='button']"
            )
        except Exception:
            break

        clicked = False
        for el in candidates:
            try:
                label = best_text(driver, el).lower()
                if not _looks_like_more_toggle(label):
                    continue
                if js_click(driver, el):
                    time.sleep(0.5)
                    clicks += 1
                    clicked = True
                    break
            except StaleElementReferenceException:
                continue
            except Exception:
                continue
        if not clicked:
            break

    scroll_within_panel(driver, content)
    if clicks:
        logger(f"   -> Expanded '{bucket_name}' value list ({clicks} 'more' click(s))")


def scrape_size_tiles(driver, content_id: str) -> list:
    """Read the currently rendered size tiles in the SIZE panel. Each tile is
    div.item with div.text (primary label) and optional div.sub-text (secondary).
    Value is "text/sub-text" (e.g. "00/XXS"); ranges without a sub-text keep just
    the text. Falls back to the item label attr, then the checkbox value."""
    values = []
    seen = set()
    try:
        content = driver.find_element(By.ID, content_id)
    except Exception:
        return values

    try:
        items = content.find_elements(By.CSS_SELECTOR, "div.item")
    except Exception:
        items = []

    for item in items:
        value = ""
        try:
            text_els = item.find_elements(By.CSS_SELECTOR, "div.text")
            sub_els = item.find_elements(By.CSS_SELECTOR, "div.sub-text")
            text = best_text(driver, text_els[0]) if text_els else ""
            sub = best_text(driver, sub_els[0]) if sub_els else ""

            if text and sub:
                value = f"{text}/{sub}"
            elif text:
                value = text
            else:
                value = (item.get_attribute("label") or "").strip()
                if not value:
                    value = best_text(driver, item)
        except StaleElementReferenceException:
            continue
        except Exception:
            continue

        if value and value not in seen:
            seen.add(value)
            values.append(value)

    if values:
        return values

    try:
        inputs = content.find_elements(By.CSS_SELECTOR, "input[name='size']")
    except Exception:
        inputs = []
    for inp in inputs:
        try:
            value = (inp.get_attribute("value") or "").strip()
        except Exception:
            continue
        if value and value not in seen:
            seen.add(value)
            values.append(value)

    return values


def scrape_size_bucket(driver, content_id: str, bucket_name: str,
                       logger: Callable = print) -> list:
    """Walk every option in the Size Type dropdown, select it, wait for the tile
    grid to re-render, scrape the tiles. Each range becomes "Size - <range>"."""
    rows = []

    def find_select():
        content = driver.find_element(By.ID, content_id)
        return content.find_element(By.CSS_SELECTOR, SIZE_SELECT_CSS)

    try:
        select_el = find_select()
    except Exception:
        logger("-> Size dropdown not found, falling back to visible tiles")
        for value in scrape_size_tiles(driver, content_id):
            rows.append({"Filter Bucket": bucket_name, "Filter Attribute": value})
        return rows

    option_values = []
    try:
        for opt in select_el.find_elements(By.TAG_NAME, "option"):
            val = (opt.get_attribute("value") or "").strip()
            if val and val != SIZE_PLACEHOLDER_VALUE:
                option_values.append(val)
    except Exception:
        pass

    logger(f"-> {bucket_name}: {len(option_values)} size ranges to walk")

    for val in option_values:
        range_bucket = f"{bucket_name} - {val}"
        try:
            select_el = find_select()
            driver.execute_script(
                "arguments[0].scrollIntoView({block: 'center'});", select_el
            )
            time.sleep(0.2)
            # Set the value and fire the events the Vue binding listens for.
            driver.execute_script(
                """
                const sel = arguments[0];
                const target = arguments[1];
                for (const opt of sel.options) {
                    if (opt.value === target) { opt.selected = true; break; }
                }
                sel.value = target;
                sel.dispatchEvent(new Event('input', {bubbles: true}));
                sel.dispatchEvent(new Event('change', {bubbles: true}));
                """,
                select_el, val,
            )
        except Exception:
            logger(f"-> {range_bucket}: dropdown went stale, skipped")
            continue

        value_list = []
        for _ in range(10):
            time.sleep(0.4)
            value_list = scrape_size_tiles(driver, content_id)
            if value_list:
                break

        if not value_list:
            rows.append({"Filter Bucket": range_bucket,
                         "Filter Attribute": "(no attributes found)"})
            logger(f"-> {range_bucket}: no attributes found")
            continue

        for value in value_list:
            rows.append({"Filter Bucket": range_bucket, "Filter Attribute": value})
        logger(f"-> {range_bucket}: {len(value_list)} values")

    return rows


def extract_bucket_values(driver, content) -> list:
    """Pull facet values from a normal (non-SIZE) panel. Candidate selectors are
    tried in order; the first that yields anything wins. De-duplicated in
    encounter order. Assumes expand_panel_values already ran."""
    candidate_selectors = [
        "span.valueLabelName",              # the common case
        "[class*='swatch'][title]",         # color swatches carry a title
        "[class*='swatch'][aria-label]",
        "label span",                       # generic checkbox label text
    ]

    for selector in candidate_selectors:
        try:
            elements = content.find_elements(By.CSS_SELECTOR, selector)
        except Exception:
            continue
        values = []
        seen = set()
        for el in elements:
            try:
                value = (
                    el.get_attribute("title")
                    or el.get_attribute("aria-label")
                    or best_text(driver, el)
                    or ""
                ).strip()
            except Exception:
                continue
            if value and value not in seen:
                seen.add(value)
                values.append(value)
        if values:
            return values

    values = []
    seen = set()
    try:
        inputs = content.find_elements(By.CSS_SELECTOR, "input[type='checkbox']")
    except Exception:
        inputs = []
    for inp in inputs:
        try:
            value = (
                inp.get_attribute("aria-label")
                or inp.get_attribute("value")
                or ""
            ).strip()
        except Exception:
            continue
        if value and value not in seen:
            seen.add(value)
            values.append(value)
    return values


def scrape_all_buckets(driver, logger: Callable = print, max_buckets: int = 40) -> list:
    """Step 4. This accordion keeps only one panel open at a time, so expand,
    fully reveal, read immediately, then move on.

    Every bucket is wrapped in its own try/except (fix (b)): a failure in one
    bucket is logged and skipped, and can never fail the URL or discard the
    buckets already scraped."""
    rows = []
    try:
        headers = driver.find_elements(
            By.CSS_SELECTOR, "a[id^='pv_id_'][id$='_header_action']"
        )
    except Exception:
        headers = []
    logger(f"-> Found {len(headers)} facet bucket headers")

    for i in range(min(len(headers), max_buckets)):
        bucket_name = f"(bucket {i})"
        try:
            headers = driver.find_elements(
                By.CSS_SELECTOR, "a[id^='pv_id_'][id$='_header_action']"
            )
            if i >= len(headers):
                break
            header = headers[i]
            bucket_name = best_text(driver, header) or f"(bucket {i})"

            # Fix (a): JS-click. Headers can be present but not natively
            # interactable, which raised ElementNotInteractableException and
            # killed the whole URL on the bedding page.
            if header.get_attribute("aria-expanded") != "true":
                js_click(driver, header)
                time.sleep(0.6)

            headers = driver.find_elements(
                By.CSS_SELECTOR, "a[id^='pv_id_'][id$='_header_action']"
            )
            if i >= len(headers):
                continue
            header = headers[i]

            content_id = header.get_attribute("aria-controls")
            if not content_id:
                logger(f"-> {bucket_name}: no content id, skipped")
                continue

            try:
                content = driver.find_element(By.ID, content_id)
            except NoSuchElementException:
                logger(f"-> {bucket_name}: panel not found, skipped")
                continue

            # SIZE bucket: dropdown-driven sub-facets. Detected by header text
            # because the Size Type dropdown mounts a moment after the panel
            # opens and its element id is dynamic.
            if bucket_name.strip().lower() == "size":
                try:
                    WebDriverWait(driver, 8).until(
                        EC.presence_of_element_located((By.CSS_SELECTOR, SIZE_SELECT_CSS))
                    )
                except TimeoutException:
                    logger("-> Size: Size Type dropdown never mounted")
                    rows.append({"Filter Bucket": bucket_name,
                                 "Filter Attribute": "(no attributes found)"})
                    continue
                rows.extend(
                    scrape_size_bucket(driver, content_id, bucket_name, logger=logger)
                )
                continue

            # Fix (c): reveal the full value list, then re-fetch the panel since
            # it re-renders as rows are added.
            expand_panel_values(driver, content, bucket_name, logger=logger)
            try:
                content = driver.find_element(By.ID, content_id)
            except Exception:
                pass

            values = extract_bucket_values(driver, content)
            if values:
                for value in values:
                    rows.append({"Filter Bucket": bucket_name, "Filter Attribute": value})
                logger(f"-> {bucket_name}: {len(values)} values")
                continue

            rows.append({"Filter Bucket": bucket_name,
                         "Filter Attribute": "(no attributes found)"})
            logger(f"-> {bucket_name}: no attributes found")

        except Exception as e:
            # Fix (b): isolate the failure to THIS bucket.
            logger(f"   [WARN] Bucket '{bucket_name}' failed, skipping: "
                   f"{type(e).__name__}: {e}")
            continue

    return rows


def rows_to_buckets(rows: list) -> "OrderedDict":
    """Collapse the flat row list into the ordered {bucket: [attributes]} shape
    write_sheet expects. "(no attributes found)" rows become empty lists so
    write_sheet re-emits the placeholder itself, matching the other modules."""
    buckets = OrderedDict()
    for r in rows:
        bucket = r["Filter Bucket"]
        attr = r["Filter Attribute"]
        buckets.setdefault(bucket, [])
        if attr and attr != "(no attributes found)":
            if attr not in buckets[bucket]:
                buckets[bucket].append(attr)
    return buckets


# ── Excel helpers (identical contract to jcpenney.py / nordstrom.py) ─────────

def sheet_name_for_url(url: str, index: int) -> str:
    path = url.rstrip("/").split("?")[0]
    slug = path.split("/")[-1]
    slug = re.sub(r'[\\/*?\[\]:]', '', slug)[:25]
    name = f"{index}_{slug}" if slug else f"URL_{index}"
    return name[:31]


def apply_header_style(ws, header_row: int = 1) -> None:
    fill = PatternFill("solid", start_color="1F4E79", end_color="1F4E79")
    font = Font(bold=True, color="FFFFFF", name="Arial", size=11)
    for cell in ws[header_row]:
        cell.fill = fill
        cell.font = font
        cell.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[header_row].height = 20


def ensure_status_header(ws_urls) -> None:
    if (ws_urls["B1"].value or "").strip().lower() != "status":
        ws_urls["B1"] = "Status"
    fill = PatternFill("solid", start_color="1F4E79", end_color="1F4E79")
    font = Font(bold=True, color="FFFFFF", name="Arial", size=11)
    ws_urls["B1"].fill = fill
    ws_urls["B1"].font = font
    ws_urls["B1"].alignment = Alignment(horizontal="center", vertical="center")
    ws_urls.column_dimensions["B"].width = 14


def is_done(status_value) -> bool:
    return str(status_value or "").strip().lower() == STATUS_DONE.lower()


def write_sheet(wb, sheet_name, filters, logger) -> None:
    if sheet_name in wb.sheetnames:
        del wb[sheet_name]
    ws = wb.create_sheet(title=sheet_name)
    ws["A1"] = "Filter Bucket"
    ws["B1"] = "Filter Attribute"
    apply_header_style(ws)

    row = 2
    for bucket, attrs in filters.items():
        if not attrs:
            ws.cell(row=row, column=1, value=bucket)
            ws.cell(row=row, column=2, value="(no attributes found)")
            row += 1
        else:
            for attr in attrs:
                ws.cell(row=row, column=1, value=bucket)
                ws.cell(row=row, column=2, value=attr)
                row += 1

    ws.column_dimensions["A"].width = 30
    ws.column_dimensions["B"].width = 40

    light_fill = PatternFill("solid", start_color="DCE6F1", end_color="DCE6F1")
    for r in range(2, row):
        if r % 2 == 0:
            for col in ("A", "B"):
                ws[f"{col}{r}"].fill = light_fill

    logger(f"  v Sheet '{sheet_name}' written, {row - 2} rows")


def safe_save(wb, path, logger) -> bool:
    try:
        wb.save(path)
        return True
    except PermissionError:
        logger(f"  [ERROR] Cannot save '{path}'. Is the file open in Excel?")
        return False
    except Exception as e:
        logger(f"  [ERROR] Save failed: {type(e).__name__}: {e}")
        return False


# ── Public entry point ─────────────────────────────────────────────────────

def run(excel_path: str, logger=print, chrome_version: int = 148) -> dict:
    wb = load_workbook(excel_path)
    if "Sheet1" not in wb.sheetnames:
        logger("[FATAL] No 'Sheet1' found in the workbook.")
        return {"success": 0, "failed": 0, "skipped": 0}

    ws_urls = wb["Sheet1"]
    ensure_status_header(ws_urls)

    all_rows = []
    for row_idx, row in enumerate(ws_urls.iter_rows(min_row=2, values_only=False), start=2):
        val = row[0].value
        if val and str(val).strip().startswith("http"):
            status = ws_urls.cell(row=row_idx, column=2).value
            all_rows.append((row_idx, str(val).strip(), status))

    if not all_rows:
        logger("No URLs found in Sheet1 column A. Exiting.")
        return {"success": 0, "failed": 0, "skipped": 0}

    pending = [(r, u) for r, u, s in all_rows if not is_done(s)]
    done_count = len(all_rows) - len(pending)

    logger(f"Total URLs in sheet: {len(all_rows)}")
    logger(f"Already done (skipping): {done_count}")
    logger(f"To process this run: {len(pending)}")
    logger(f"Cooldown between URLs: {COOLDOWN_SECONDS}s\n")

    if not pending:
        logger("Nothing to do. Clear 'Done' from Sheet1 col B to re-scrape a row.")
        safe_save(wb, excel_path, logger)
        return {"success": 0, "failed": 0, "skipped": done_count}

    success = 0
    failed = 0

    for i, (row_idx, url) in enumerate(pending):
        sheet_idx = row_idx - 1
        logger("\n" + "=" * 60)
        logger(f"[Row {row_idx}] {url}")
        logger("=" * 60)

        driver = None
        try:
            logger("Starting Chrome driver...")
            driver = make_driver(chrome_version=chrome_version)

            warm_up(driver, logger=logger)
            open_page(driver, url, logger=logger)
            click_filter_button(driver, logger=logger)
            click_see_more_filters(driver, logger=logger)
            scraped_rows = scrape_all_buckets(driver, logger=logger)
            filters = rows_to_buckets(scraped_rows)

            if not filters or all(not v for v in filters.values()):
                logger("  [WARN] No filters scraped. Row left blank for retry.\n")
                failed += 1
            else:
                total_attrs = sum(len(v) for v in filters.values())
                logger(f"\n  Summary: {len(filters)} buckets, {total_attrs} total attributes")

                sname = sheet_name_for_url(url, sheet_idx)
                write_sheet(wb, sname, filters, logger)
                ws_urls.cell(row=row_idx, column=2, value=STATUS_DONE)

                if safe_save(wb, excel_path, logger):
                    logger(f"  v Row {row_idx} marked Done and saved.")
                    success += 1
                else:
                    ws_urls.cell(row=row_idx, column=2, value=None)
                    failed += 1

        except Exception as e:
            logger(f"  [ERROR] {type(e).__name__}: {e}")
            logger(f"  Row {row_idx} left blank. Will retry on next run.")
            failed += 1

        finally:
            if driver is not None:
                try:
                    driver.quit()
                    logger("Chrome driver closed.")
                except Exception:
                    pass

        if i < len(pending) - 1:
            logger(f"\nWaiting {COOLDOWN_SECONDS}s before next URL...")
            time.sleep(COOLDOWN_SECONDS)

    safe_save(wb, excel_path, logger)
    logger("\n" + "=" * 60)
    logger(f"Run complete. Success: {success} | Failed: {failed} | Already done: {done_count}")
    logger("=" * 60)
    return {"success": success, "failed": failed, "skipped": done_count}