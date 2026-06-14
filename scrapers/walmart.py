"""
Walmart Filter Scraper - module form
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
WAIT_TIMEOUT          = 40
INITIAL_LOAD_PAUSE    = (4, 6)
OPEN_SITE_RETRIES     = 3
BLOCK_RETRY_PAUSE     = (10, 15)
BETWEEN_URL_PAUSE     = (5, 9)
SCROLL_PAUSE          = 0.6
EXPAND_PAUSE          = (0.4, 0.9)
SHOW_MORE_CLICKS      = 3
SIDEBAR_WAIT_SECONDS  = 60
STATUS_DONE = "Done"

BLOCK_TITLE_INDICATORS = [
    "robot or human", "access denied",
    "pardon our interruption", "blocked",
]
# ─────────────────────────────────────────────────────────────────────────────


def make_driver(chrome_version: int = 148):
    options = uc.ChromeOptions()
    options.add_argument("--start-maximized")
    options.add_argument("--window-size=1920,1080")
    options.add_argument("--disable-blink-features=AutomationControlled")
    options.add_argument("--no-sandbox")
    options.add_argument("--disable-dev-shm-usage")
    options.add_argument("--disable-notifications")
    options.add_argument("--lang=en-US")
    options.add_argument(
        "--user-agent=Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
        "AppleWebKit/537.36 (KHTML, like Gecko) "
        "Chrome/148.0.0.0 Safari/537.36"
    )
    driver = uc.Chrome(version_main=chrome_version, options=options)
    driver.set_page_load_timeout(60)
    return driver


def human_pause(lo: float = 0.6, hi: float = 1.4) -> None:
    time.sleep(random.uniform(lo, hi))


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
            WebDriverWait(driver, SIDEBAR_WAIT_SECONDS).until(
                EC.presence_of_element_located(
                    (By.CSS_SELECTOR, 'div[data-testid^="expand-section-"]')
                )
            )
            logger("  v Filter sidebar found, page is ready")
            return True
        except TimeoutException:
            try:
                title = (driver.title or "").strip()
            except Exception:
                title = ""
            looks_blocked = any(ind in title.lower() for ind in BLOCK_TITLE_INDICATORS)
            if looks_blocked:
                logger(f"  [BLOCK] Bot challenge detected (title: '{title}'). Backing off.")
            else:
                logger(f"  [WARN] Filter sidebar did not appear (title: '{title}').")
            time.sleep(random.uniform(*BLOCK_RETRY_PAUSE))
            continue
    return False


def dismiss_popups(driver) -> None:
    selectors = [
        'button[aria-label="Close dialog"]',
        'button[aria-label="close"]',
        'button[aria-label="Close"]',
        'button[aria-label*="dismiss" i]',
    ]
    for sel in selectors:
        try:
            for btn in driver.find_elements(By.CSS_SELECTOR, sel):
                if btn.is_displayed():
                    try:
                        driver.execute_script("arguments[0].click();", btn)
                        time.sleep(0.3)
                    except Exception:
                        pass
        except Exception:
            pass


def slow_scroll_page(driver, steps: int = 8) -> None:
    try:
        height = driver.execute_script("return document.body.scrollHeight")
        for i in range(1, steps + 1):
            driver.execute_script(f"window.scrollTo(0, {height * i / steps});")
            time.sleep(SCROLL_PAUSE)
        driver.execute_script("window.scrollTo(0, 0);")
        time.sleep(0.5)
    except Exception:
        pass


def safe_click(driver, element) -> bool:
    try:
        driver.execute_script(
            "arguments[0].scrollIntoView({block: 'center', behavior: 'instant'});",
            element,
        )
        time.sleep(0.25)
        element.click()
        return True
    except (ElementClickInterceptedException, StaleElementReferenceException):
        try:
            driver.execute_script("arguments[0].click();", element)
            return True
        except Exception:
            return False
    except Exception:
        return False


def expand_section(driver, section_header) -> None:
    try:
        btn = section_header.find_element(By.CSS_SELECTOR, "button[aria-expanded]")
        if btn.get_attribute("aria-expanded") == "false":
            safe_click(driver, btn)
            human_pause(*EXPAND_PAUSE)
    except NoSuchElementException:
        pass


def click_show_more(driver, section_root) -> None:
    for _ in range(SHOW_MORE_CLICKS):
        try:
            btn = section_root.find_element(
                By.CSS_SELECTOR, 'button[aria-label="Show More"]'
            )
            if btn.is_displayed():
                safe_click(driver, btn)
                human_pause(*EXPAND_PAUSE)
            else:
                break
        except NoSuchElementException:
            break


def extract_values_from_section(section_root) -> list:
    values, seen = [], set()

    for el in section_root.find_elements(By.CSS_SELECTOR, "[data-facet-option]"):
        facet = el.get_attribute("data-facet-option") or ""
        if "--" in facet:
            val = facet.split("--", 1)[1].strip()
            if val and val not in seen:
                seen.add(val)
                values.append(val)

    if not values:
        for badge in section_root.find_elements(
            By.CSS_SELECTOR, 'a[data-testid^="color-badge-"]'
        ):
            label = (badge.get_attribute("aria-label") or "").strip()
            if label and label not in seen:
                seen.add(label)
                values.append(label)

    if not values:
        for span in section_root.find_elements(
            By.CSS_SELECTOR, 'label span[aria-hidden="true"]'
        ):
            txt = (span.text or "").strip()
            if txt and txt not in seen:
                seen.add(txt)
                values.append(txt)
    return values


def get_section_name(section_header) -> str:
    testid = section_header.get_attribute("data-testid") or ""
    return testid.replace("expand-section-", "").strip()


def scrape_filters(driver, wait, logger) -> dict:
    headers = driver.find_elements(
        By.CSS_SELECTOR, 'div[data-testid^="expand-section-"]'
    )
    section_count = len(headers)
    logger(f"  Found {section_count} filter sections in the sidebar")
    result = {}

    for idx in range(section_count):
        try:
            headers = driver.find_elements(
                By.CSS_SELECTOR, 'div[data-testid^="expand-section-"]'
            )
            if idx >= len(headers):
                break
            header = headers[idx]
            name = get_section_name(header)
            if not name:
                continue

            logger(f"\n  -- [{idx + 1}/{section_count}] {name} --")

            section_root = header.find_element(
                By.XPATH,
                "./ancestor::section[contains(@class,'expand-collapse-section')][1]",
            )
            expand_section(driver, header)

            try:
                section_root = header.find_element(
                    By.XPATH,
                    "./ancestor::section[contains(@class,'expand-collapse-section')][1]",
                )
            except StaleElementReferenceException:
                headers = driver.find_elements(
                    By.CSS_SELECTOR, 'div[data-testid^="expand-section-"]'
                )
                if idx >= len(headers):
                    continue
                header = headers[idx]
                section_root = header.find_element(
                    By.XPATH,
                    "./ancestor::section[contains(@class,'expand-collapse-section')][1]",
                )

            click_show_more(driver, section_root)
            values = extract_values_from_section(section_root)
            logger(f"    -> {len(values)} value(s)")
            if values:
                logger(f"    Sample: {values[:5]}")
            result[name] = values

        except StaleElementReferenceException:
            logger(f"    [WARN] Stale element on index {idx}, skipping")
            continue
        except Exception as e:
            logger(f"    [ERROR] {type(e).__name__}: {e}")
            continue
    return result


# ── Excel helpers ───────────────────────────────────────────────────────────

def sheet_name_for_url(url: str, index: int) -> str:
    path = url.rstrip("/").split("?")[0]
    parts = [p for p in path.split("/") if p]
    slug = ""
    if parts:
        last = parts[-1]
        if re.fullmatch(r'[\d_]+', last) and len(parts) >= 2:
            slug = parts[-2]
        else:
            slug = last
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

    try:
        for i, (row_idx, url) in enumerate(pending):
            sheet_idx = row_idx - 1
            logger(f"\n[Row {row_idx}] {url}")
            try:
                if not open_site_with_retry(driver, url, logger):
                    logger("  [BLOCKED] Could not load after retries. Switch network (VPN/hotspot) and rerun.\n")
                    failed += 1
                    continue

                dismiss_popups(driver)
                slow_scroll_page(driver, steps=6)
                dismiss_popups(driver)

                filters = scrape_filters(driver, wait, logger)
                if not filters or all(not v for v in filters.values()):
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

                if i < len(pending) - 1:
                    pause = random.uniform(*BETWEEN_URL_PAUSE)
                    logger(f"  Waiting {pause:.1f}s before next URL...")
                    time.sleep(pause)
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
