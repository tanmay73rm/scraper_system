"""
Target Filter Scraper - module form
Exposes: run(excel_path, logger=print) -> dict
"""

import time
import re
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Alignment
from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.common.keys import Keys
from selenium.webdriver.chrome.service import Service
from selenium.webdriver.chrome.options import Options
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from selenium.common.exceptions import TimeoutException, NoSuchElementException
from webdriver_manager.chrome import ChromeDriverManager

# ── CONFIG ────────────────────────────────────────────────────────────────────
WAIT_TIMEOUT       = 30
INITIAL_LOAD_PAUSE = 8
SCROLL_PAUSE       = 1.0
EXPAND_PAUSE       = 2.0
FILTER_MODAL_PAUSE = 3.0
BACK_PAUSE         = 2.0
STATUS_DONE = "Done"

SKIP_VALUES = {"include out of stock"}
# ─────────────────────────────────────────────────────────────────────────────


def make_driver(headless: bool = False) -> webdriver.Chrome:
    opts = Options()
    opts.add_argument("--start-maximized")
    opts.add_argument("--disable-blink-features=AutomationControlled")
    opts.add_argument("--disable-notifications")
    if headless:
        opts.add_argument("--headless=new")
    return webdriver.Chrome(
        service=Service(ChromeDriverManager().install()), options=opts
    )


def dismiss_overlays(driver) -> None:
    close_selectors = [
        "button[aria-label*='close' i]",
        "button[aria-label*='dismiss' i]",
        "button[aria-label*='no thanks' i]",
        "button[data-test*='close']",
    ]
    for sel in close_selectors:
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


def open_filter_modal(driver, wait, logger) -> None:
    filter_btn = wait.until(EC.presence_of_element_located(
        (By.XPATH, "//button[contains(.,'Filter')]")
    ))
    driver.execute_script("arguments[0].click();", filter_btn)
    time.sleep(FILTER_MODAL_PAUSE)
    logger("  > Filter modal opened")


def get_filter_names(driver) -> list:
    names = []
    headings = driver.find_elements(
        By.XPATH, "//div[contains(@class,'styles_body')]//h3"
    )
    for h in headings:
        try:
            txt = h.text.strip()
            if txt and txt not in names:
                names.append(txt)
        except Exception:
            continue
    return names


def open_filter(driver, wait, filter_name: str) -> None:
    xpath = f"//h3[normalize-space()='{filter_name}']/ancestor::button[1]"
    btn = wait.until(EC.element_to_be_clickable((By.XPATH, xpath)))
    driver.execute_script("arguments[0].click();", btn)
    time.sleep(EXPAND_PAUSE)


def scroll_filter_panel(driver, max_scrolls: int = 30) -> None:
    try:
        panel = driver.find_element(By.XPATH, "//div[contains(@class,'styles_body')]")
        last_height = 0
        for _ in range(max_scrolls):
            driver.execute_script("arguments[0].scrollTop = arguments[0].scrollHeight;", panel)
            time.sleep(SCROLL_PAUSE)
            new_height = driver.execute_script("return arguments[0].scrollHeight;", panel)
            if new_height == last_height:
                break
            last_height = new_height
        driver.execute_script("arguments[0].scrollTop = 0;", panel)
        time.sleep(0.3)
    except Exception:
        pass


def get_filter_values(driver) -> list:
    scroll_filter_panel(driver)
    values, seen = [], set()

    normal_values = driver.find_elements(
        By.XPATH, "//label//span[contains(@class,'styles_labelValue')]"
    )
    for elem in normal_values:
        try:
            txt = elem.text.strip()
        except Exception:
            continue
        if txt and txt.lower() not in SKIP_VALUES and txt not in seen:
            seen.add(txt)
            values.append(txt)

    category_values = driver.find_elements(
        By.XPATH, "//div[contains(@class,'styles_facetModalSelection')]"
    )
    for elem in category_values:
        try:
            txt = elem.text.strip()
        except Exception:
            continue
        txt = re.sub(r'\s*\(\d+\)\s*$', '', txt).strip()
        if txt and txt.lower() not in SKIP_VALUES and txt not in seen:
            seen.add(txt)
            values.append(txt)

    return values


def go_back(driver, wait) -> None:
    back_btn = wait.until(EC.element_to_be_clickable(
        (By.XPATH, "//button[contains(@data-test,'previous')]")
    ))
    driver.execute_script("arguments[0].click();", back_btn)
    time.sleep(BACK_PAUSE)


def try_recover_to_filter_list(driver) -> None:
    try:
        driver.find_element(By.TAG_NAME, "body").send_keys(Keys.ESCAPE)
        time.sleep(1)
    except Exception:
        pass


def scrape_filters(driver, wait, logger) -> dict:
    open_filter_modal(driver, wait, logger)
    filter_names = get_filter_names(driver)
    logger(f"  Filters found ({len(filter_names)}): {filter_names}")

    result = {}
    for filter_name in filter_names:
        logger(f"\n  -- [{filter_name}] --")
        try:
            open_filter(driver, wait, filter_name)
            values = get_filter_values(driver)
            logger(f"    -> {len(values)} value(s)")
            if values:
                logger(f"    Sample: {values[:5]}")
            result[filter_name] = values
            try:
                go_back(driver, wait)
            except Exception as e:
                logger(f"    [WARN] go_back failed: {e}")
                try_recover_to_filter_list(driver)
        except Exception as e:
            logger(f"    [ERROR] {filter_name}: {type(e).__name__}: {e}")
            result[filter_name] = []
            try:
                go_back(driver, wait)
            except Exception:
                try_recover_to_filter_list(driver)
    return result


# ── Excel helpers ───────────────────────────────────────────────────────────

def sheet_name_for_url(url: str, index: int) -> str:
    path = url.rstrip("/").split("?")[0]
    parts = [p for p in path.split("/") if p]
    slug = ""
    if "c" in parts:
        c_idx = parts.index("c")
        if c_idx + 1 < len(parts) and parts[c_idx + 1] != "-":
            slug = parts[c_idx + 1]
    if not slug:
        slug = parts[-1] if parts else ""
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

def run(excel_path: str, logger=print, headless: bool = False) -> dict:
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
        logger("Nothing to do. All URLs already marked Done.")
        safe_save(wb, excel_path, logger)
        return {"success": 0, "failed": 0, "skipped": done_count}

    driver = make_driver(headless=headless)
    wait = WebDriverWait(driver, WAIT_TIMEOUT)
    success, failed = 0, 0

    try:
        for row_idx, url in pending:
            sheet_idx = row_idx - 1
            logger(f"\n[Row {row_idx}] Opening: {url}")
            try:
                driver.get(url)
                time.sleep(INITIAL_LOAD_PAUSE)
                dismiss_overlays(driver)

                filters = scrape_filters(driver, wait, logger)
                if not filters or all(not v for v in filters.values()):
                    logger("  [WARN] No filters scraped. Row left blank for retry.")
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