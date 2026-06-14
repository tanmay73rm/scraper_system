"""
Nordstrom Filter Scraper - module form
Exposes: run(excel_path, logger=print, chrome_version=148) -> dict
"""

import time
import re
import random

import undetected_chromedriver as uc
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Alignment
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from selenium.common.exceptions import (
    TimeoutException, NoSuchElementException,
    ElementClickInterceptedException, StaleElementReferenceException,
)

# ── CONFIG ────────────────────────────────────────────────────────────────────
WAIT_TIMEOUT         = 40
INITIAL_LOAD_PAUSE   = (6, 9)
OPEN_SITE_RETRIES    = 3
BLOCK_RETRY_PAUSE    = (10, 15)
EXPAND_PAUSE         = 1.0
EXPAND_MAX_RETRIES   = 3
FILTER_MODAL_PAUSE   = 3.0
PANEL_SCROLL_PAUSE   = 0.5
STATUS_DONE = "Done"

BLOCK_INDICATORS = [
    "siteclosed", "unusual activity", "automated traffic",
    "access denied", "pardon our interruption",
    "to continue, please verify",
]
# ─────────────────────────────────────────────────────────────────────────────


def make_driver(chrome_version: int = 148):
    options = uc.ChromeOptions()
    options.add_argument("--start-maximized")
    options.add_argument("--disable-blink-features=AutomationControlled")
    options.add_argument("--no-sandbox")
    options.add_argument("--disable-dev-shm-usage")
    options.add_argument("--disable-gpu")
    options.add_argument("--disable-infobars")
    options.add_argument("--disable-notifications")
    options.add_argument("--lang=en-US")
    return uc.Chrome(version_main=chrome_version, options=options)


def open_site_with_retry(driver, url, logger, retries=OPEN_SITE_RETRIES):
    for attempt in range(1, retries + 1):
        logger(f"  Attempt {attempt}/{retries} loading: {url}")
        try:
            driver.get(url)
        except Exception as e:
            logger(f"  [WARN] driver.get failed: {e}")
            time.sleep(random.uniform(*BLOCK_RETRY_PAUSE))
            continue

        time.sleep(random.uniform(*INITIAL_LOAD_PAUSE))

        try:
            current_url = (driver.current_url or "").lower()
            page_source = (driver.page_source or "").lower()
        except Exception:
            current_url, page_source = "", ""

        if any(ind in current_url or ind in page_source for ind in BLOCK_INDICATORS):
            logger(f"  [BLOCK] Detected on attempt {attempt}. Backing off.")
            time.sleep(random.uniform(*BLOCK_RETRY_PAUSE))
            continue

        logger("  v Page loaded without block")
        return True
    return False


def switch_to_us(driver, wait, logger):
    try:
        country_btn = wait.until(EC.presence_of_element_located(
            (By.XPATH, "//button[contains(.,'India') or contains(.,'United States')]")
        ))
    except TimeoutException:
        logger("  [INFO] Country selector not found. Continuing without switch.")
        return

    try:
        current_country = country_btn.text.strip()
        logger(f"  Current country: {current_country}")
    except Exception:
        current_country = ""

    if "United States" in current_country:
        logger("  v Already on United States")
        return

    try:
        logger("  Switching to United States...")
        driver.execute_script("arguments[0].click();", country_btn)
        time.sleep(3)
        us_option = wait.until(EC.element_to_be_clickable(
            (By.XPATH, "//*[contains(text(),'U.S. address')]")
        ))
        driver.execute_script("arguments[0].click();", us_option)
        time.sleep(2)
        save_btn = wait.until(EC.element_to_be_clickable(
            (By.XPATH, "//button[contains(.,'Save')]")
        ))
        driver.execute_script("arguments[0].click();", save_btn)
        time.sleep(4)
        logger("  v Switched to United States")
    except Exception as e:
        logger(f"  [WARN] Could not switch country: {e}")


def scroll_page(driver, pauses: int = 8) -> None:
    for _ in range(pauses):
        driver.execute_script("window.scrollBy(0, 500);")
        time.sleep(1.2)
    time.sleep(0.5)


def dismiss_overlays(driver) -> None:
    close_selectors = [
        "button[aria-label*='close' i]",
        "button[aria-label*='dismiss' i]",
        "button[aria-label*='no thanks' i]",
        "button[data-element*='close']",
        "[role='dialog'] button[aria-label*='close' i]",
    ]
    for sel in close_selectors:
        try:
            for btn in driver.find_elements(By.CSS_SELECTOR, sel):
                if btn.is_displayed():
                    try:
                        driver.execute_script("arguments[0].click();", btn)
                        time.sleep(0.4)
                    except Exception:
                        pass
        except Exception:
            pass


def open_filter_panel(driver, wait, logger) -> None:
    candidates = [
        "button[aria-label='Open filter options.']",
        "button[aria-label*='Open filter']",
        "button[aria-label*='filter option' i]",
    ]
    btn = None
    for sel in candidates:
        try:
            btn = WebDriverWait(driver, 6).until(
                EC.element_to_be_clickable((By.CSS_SELECTOR, sel))
            )
            if btn:
                break
        except TimeoutException:
            continue

    if not btn:
        try:
            btn = driver.find_element(
                By.XPATH,
                "//button[.//span[normalize-space(text())='Filter'] or normalize-space(text())='Filter']"
            )
        except NoSuchElementException:
            raise RuntimeError("Could not locate the Filter button on the page.")

    driver.execute_script("arguments[0].scrollIntoView({block:'center'});", btn)
    time.sleep(0.4)
    try:
        driver.execute_script("arguments[0].click();", btn)
    except Exception:
        btn.click()
    time.sleep(FILTER_MODAL_PAUSE)
    logger("  > Filter panel opened")


def scroll_within_panel(driver, panel, max_scrolls: int = 25) -> None:
    try:
        last_height = driver.execute_script("return arguments[0].scrollHeight", panel)
        for _ in range(max_scrolls):
            driver.execute_script("arguments[0].scrollTop = arguments[0].scrollHeight", panel)
            time.sleep(PANEL_SCROLL_PAUSE)
            new_height = driver.execute_script("return arguments[0].scrollHeight", panel)
            if new_height == last_height:
                break
            last_height = new_height
        driver.execute_script("arguments[0].scrollTop = 0", panel)
        time.sleep(0.2)
    except Exception:
        pass


def expand_button_verified(driver, btn, label, logger, max_tries=EXPAND_MAX_RETRIES) -> bool:
    for attempt in range(1, max_tries + 1):
        try:
            expanded = btn.get_attribute("aria-expanded")
        except StaleElementReferenceException:
            return False

        if expanded == "true":
            if attempt == 1:
                logger(f"    > Already open: [{label}]")
            else:
                logger(f"    > Expanded on attempt {attempt}: [{label}]")
            return True

        try:
            driver.execute_script("arguments[0].scrollIntoView({block:'center'});", btn)
            time.sleep(0.3)
            try:
                driver.execute_script("arguments[0].click();", btn)
            except ElementClickInterceptedException:
                try:
                    btn.click()
                except Exception:
                    pass
            time.sleep(EXPAND_PAUSE)
        except StaleElementReferenceException:
            return False
        except Exception as e:
            logger(f"    [WARN] Click attempt {attempt} failed for [{label}]: {e}")

    logger(f"    [FAIL] [{label}] never expanded after {max_tries} attempts")
    return False


def is_root_accordion(btn) -> bool:
    try:
        my_accordion = btn.find_element(
            By.XPATH, "./ancestor::div[contains(@id, '-accordion')][1]"
        )
    except NoSuchElementException:
        return True
    try:
        my_accordion.find_element(
            By.XPATH, "./ancestor::div[contains(@id, '-panel')][1]"
        )
        return False
    except NoSuchElementException:
        return True


def get_text_via_js(driver, element) -> str:
    try:
        return driver.execute_script(
            "return (arguments[0].textContent || arguments[0].innerText || '')"
            ".replace(/\\s+/g,' ').trim();",
            element
        ) or ""
    except Exception:
        return ""


def best_text(driver, element) -> str:
    try:
        t = element.text.strip()
    except StaleElementReferenceException:
        return ""
    except Exception:
        t = ""
    if t:
        return t
    return get_text_via_js(driver, element)


def _clean_attr_text(text: str) -> str:
    if not text:
        return ""
    text = re.sub(r'\s*\(\d+\)\s*', ' ', text).strip()
    text = re.sub(r'\s+', ' ', text)
    return text


def scrape_panel_attributes(driver, panel) -> list:
    attrs = []

    labels = panel.find_elements(By.CSS_SELECTOR, "label.TmdOV")
    for label in labels:
        text = _clean_attr_text(best_text(driver, label))
        if text:
            attrs.append(text)
    if attrs:
        return attrs

    for label in panel.find_elements(By.TAG_NAME, "label"):
        text = _clean_attr_text(best_text(driver, label))
        if text:
            attrs.append(text)
    if attrs:
        return attrs

    for cb in panel.find_elements(By.CSS_SELECTOR, "input[type='checkbox']"):
        try:
            cb_id = cb.get_attribute("id")
            if not cb_id:
                continue
            lbl = panel.find_element(By.CSS_SELECTOR, f"label[for='{cb_id}']")
            text = _clean_attr_text(best_text(driver, lbl))
            if text:
                attrs.append(text)
        except (NoSuchElementException, StaleElementReferenceException):
            continue
    if attrs:
        return attrs

    for el in panel.find_elements(By.XPATH, ".//*[normalize-space(text())]"):
        try:
            text = _clean_attr_text(best_text(driver, el))
            if not text or len(text) > 200 or text in attrs:
                continue
            tag = el.tag_name.lower()
            if tag in ("button", "h1", "h2", "h3", "h4", "h5", "h6"):
                continue
            attrs.append(text)
        except StaleElementReferenceException:
            continue
    return attrs


def scrape_filters(driver, wait, logger) -> dict:
    open_filter_panel(driver, wait, logger)

    try:
        wait.until(EC.presence_of_element_located(
            (By.CSS_SELECTOR, "button[id$='-heading']")
        ))
    except TimeoutException:
        logger("  [WARN] No accordion buttons found.")
        return {}

    all_buttons = driver.find_elements(By.CSS_SELECTOR, "button[id$='-heading']")
    bucket_info = []
    for btn in all_buttons:
        try:
            if not is_root_accordion(btn):
                continue
            btn_id = btn.get_attribute("id")
            if not btn_id:
                continue
            name = best_text(driver, btn)
            if not name:
                name = btn_id.replace("-heading", "").replace("-", " ").title()
            name = re.sub(r'\s*\(\d+\)\s*$', '', name).strip()
            bucket_info.append((btn_id, name))
        except StaleElementReferenceException:
            continue

    logger(f"  Found {len(bucket_info)} root bucket(s): {[n for _, n in bucket_info]}")
    result = {}

    for btn_id, bucket_name in bucket_info:
        logger(f"\n  -- [{bucket_name}] --")
        try:
            btn = driver.find_element(By.ID, btn_id)
        except NoSuchElementException:
            logger(f"    [WARN] Button {btn_id} disappeared. Skipping.")
            result[bucket_name] = []
            continue

        if not expand_button_verified(driver, btn, bucket_name, logger):
            logger(f"    [WARN] Could not expand [{bucket_name}]")
            result[bucket_name] = []
            continue

        panel_id = btn_id.replace("-heading", "-panel")
        try:
            panel = driver.find_element(By.ID, panel_id)
        except NoSuchElementException:
            logger(f"    [WARN] Panel {panel_id} not found")
            result[bucket_name] = []
            continue

        scroll_within_panel(driver, panel)

        nested = panel.find_elements(By.CSS_SELECTOR, "button[id$='-heading']")
        if nested:
            nested_names = []
            for nb in nested:
                try:
                    nb_id = nb.get_attribute("id")
                    nb_name = best_text(driver, nb) or nb_id
                    nested_names.append(nb_name)
                except StaleElementReferenceException:
                    continue
            logger(f"    Nested sub-accordions: {nested_names}")

            for nb in nested:
                try:
                    nb_id = nb.get_attribute("id")
                except StaleElementReferenceException:
                    continue
                if not nb_id:
                    continue
                try:
                    nb_fresh = driver.find_element(By.ID, nb_id)
                except NoSuchElementException:
                    continue
                nb_label = best_text(driver, nb_fresh) or nb_id
                expand_button_verified(driver, nb_fresh, f"sub: {nb_label}", logger)
                nested_panel_id = nb_id.replace("-heading", "-panel")
                try:
                    nested_panel = driver.find_element(By.ID, nested_panel_id)
                    scroll_within_panel(driver, nested_panel)
                except NoSuchElementException:
                    pass

        try:
            panel = driver.find_element(By.ID, panel_id)
        except NoSuchElementException:
            result[bucket_name] = []
            continue

        attrs = scrape_panel_attributes(driver, panel)
        seen = set()
        clean = []
        for a in attrs:
            if a and a not in seen:
                seen.add(a)
                clean.append(a)
        logger(f"    -> {len(clean)} value(s)")
        result[bucket_name] = clean
    return result


# ── Excel helpers ───────────────────────────────────────────────────────────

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
    logger(f"To process this run: {len(pending)}\n")

    if not pending:
        logger("Nothing to do. Clear 'Done' from Sheet1 col B to re-scrape a row.")
        safe_save(wb, excel_path, logger)
        return {"success": 0, "failed": 0, "skipped": done_count}

    driver = make_driver(chrome_version=chrome_version)
    wait = WebDriverWait(driver, WAIT_TIMEOUT)
    success, failed = 0, 0
    country_switched = False

    try:
        for row_idx, url in pending:
            sheet_idx = row_idx - 1
            logger(f"\n[Row {row_idx}] {url}")
            try:
                if not open_site_with_retry(driver, url, logger):
                    logger("  [BLOCKED] Could not load after retries. Use VPN/hotspot and rerun.\n")
                    failed += 1
                    continue

                if not country_switched:
                    switch_to_us(driver, wait, logger)
                    country_switched = True
                    time.sleep(2)

                dismiss_overlays(driver)
                scroll_page(driver)
                dismiss_overlays(driver)

                filters = scrape_filters(driver, wait, logger)
                if not filters:
                    logger("  [WARN] No filters scraped. Row left blank for retry.\n")
                    failed += 1
                    continue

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
                continue
    finally:
        try:
            driver.quit()
        except Exception:
            pass

    safe_save(wb, excel_path, logger)
    logger("\n" + "=" * 60)
    logger(f"Run complete. Success: {success} | Failed: {failed} | Already done: {done_count}")
    logger("=" * 60)
    return {"success": success, "failed": failed, "skipped": done_count}
