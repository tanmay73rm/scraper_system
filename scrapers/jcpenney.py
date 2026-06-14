"""
JCPenney Filter Scraper - module form
Exposes: run(excel_path, logger=print) -> dict
"""

import time
import re
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Alignment
from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.chrome.service import Service
from selenium.webdriver.chrome.options import Options
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from selenium.common.exceptions import TimeoutException, NoSuchElementException
from webdriver_manager.chrome import ChromeDriverManager

# ── CONFIG ────────────────────────────────────────────────────────────────────
WAIT_TIMEOUT = 15
SCROLL_PAUSE = 1.5
EXPAND_PAUSE = 0.8
SHOW_MORE_PAUSE = 0.6
STATUS_DONE = "Done"
# ─────────────────────────────────────────────────────────────────────────────


def make_driver(headless: bool = False) -> webdriver.Chrome:
    opts = Options()
    opts.add_argument("--start-maximized")
    opts.add_argument("--disable-notifications")
    if headless:
        opts.add_argument("--headless=new")
    return webdriver.Chrome(
        service=Service(ChromeDriverManager().install()), options=opts
    )


def scroll_page(driver, pauses: int = 5) -> None:
    for _ in range(pauses):
        driver.execute_script("window.scrollBy(0, 600);")
        time.sleep(SCROLL_PAUSE)
    driver.execute_script("window.scrollTo(0, 0);")
    time.sleep(0.5)


def click_see_more_in_panel(driver, panel, bucket_name, logger) -> None:
    SEE_MORE_TEXTS = ["see more", "show more", "see all", "view more", "load more"]
    attempt = 0
    while True:
        attempt += 1
        found = False

        candidates = panel.find_elements(By.XPATH, ".//button | .//a | .//span")
        for el in candidates:
            try:
                label = el.text.strip().lower()
                if any(label == t or label.startswith(t) for t in SEE_MORE_TEXTS):
                    if not el.is_displayed():
                        continue
                    driver.execute_script("arguments[0].scrollIntoView({block:'center'});", el)
                    time.sleep(0.3)
                    driver.execute_script("arguments[0].click();", el)
                    time.sleep(SHOW_MORE_PAUSE)
                    logger(f"    -> Clicked '{el.text.strip()}' in [{bucket_name}] (attempt {attempt})")
                    found = True
                    break
            except Exception:
                continue

        if not found:
            for el in panel.find_elements(By.XPATH, ".//*[@aria-label]"):
                try:
                    aria = (el.get_attribute("aria-label") or "").strip().lower()
                    if any(t in aria for t in SEE_MORE_TEXTS):
                        if not el.is_displayed():
                            continue
                        driver.execute_script("arguments[0].scrollIntoView({block:'center'});", el)
                        time.sleep(0.3)
                        driver.execute_script("arguments[0].click();", el)
                        time.sleep(SHOW_MORE_PAUSE)
                        logger(f"    -> Clicked aria-label='{aria}' in [{bucket_name}] (attempt {attempt})")
                        found = True
                        break
                except Exception:
                    continue

        if not found or attempt > 20:
            break


def expand_all_filters(driver, wait, logger) -> None:
    try:
        wait.until(EC.presence_of_element_located(
            (By.CSS_SELECTOR, "button[id^='filterpanel-accordion-button']")
        ))
    except TimeoutException:
        logger("  [WARN] Filter accordion buttons not found, page may have changed.")
        return

    buttons = driver.find_elements(
        By.CSS_SELECTOR, "button[id^='filterpanel-accordion-button']"
    )

    for btn in buttons:
        try:
            raw_label = re.sub(r'\s*\(\d+\)\s*$', '', btn.text.strip()).strip()
            bucket_label = raw_label or "Unknown"
        except Exception:
            bucket_label = "Unknown"

        try:
            expanded = btn.get_attribute("aria-expanded")
            if expanded != "true":
                driver.execute_script("arguments[0].scrollIntoView({block:'center'});", btn)
                time.sleep(0.3)
                driver.execute_script("arguments[0].click();", btn)
                time.sleep(EXPAND_PAUSE)
                logger(f"  > Expanded: [{bucket_label}]")
            else:
                logger(f"  > Already open: [{bucket_label}]")
        except Exception:
            continue

        btn_id = btn.get_attribute("id") or ""
        panel_id = btn_id.replace("button", "panel")
        try:
            panel = driver.find_element(By.ID, panel_id)
        except NoSuchElementException:
            panels = driver.find_elements(By.CSS_SELECTOR, "div[id^='filterpanel-accordion-panel']")
            btn_index = buttons.index(btn)
            panel = panels[btn_index] if btn_index < len(panels) else None

        if panel:
            click_see_more_in_panel(driver, panel, bucket_label, logger)


def scrape_filters(driver, wait, logger) -> dict:
    expand_all_filters(driver, wait, logger)

    panels = driver.find_elements(By.CSS_SELECTOR, "div[id^='filterpanel-accordion-panel']")
    buttons = driver.find_elements(By.CSS_SELECTOR, "button[id^='filterpanel-accordion-button']")
    result = {}

    for idx, panel in enumerate(panels):
        bucket_name = "Unknown"
        if idx < len(buttons):
            raw = buttons[idx].text.strip()
            bucket_name = re.sub(r'\s*\(\d+\)\s*$', '', raw).strip()
            if not bucket_name:
                try:
                    bucket_name = buttons[idx].find_element(By.CSS_SELECTOR, "span").text.strip()
                except Exception:
                    pass

        attrs = []

        labels = panel.find_elements(By.CSS_SELECTOR, "label")
        for label in labels:
            spans = label.find_elements(By.TAG_NAME, "span")
            for span in spans:
                text = span.text.strip()
                if text and not re.fullmatch(r'\(\d+\)', text):
                    clean = re.sub(r'\s*\(\d+\)\s*$', '', text).strip()
                    if clean:
                        attrs.append(clean)
                    break

        if not attrs:
            checkboxes = panel.find_elements(By.CSS_SELECTOR, "input[type='checkbox']")
            for cb in checkboxes:
                cb_id = cb.get_attribute("id")
                try:
                    lbl = panel.find_element(By.CSS_SELECTOR, f"label[for='{cb_id}']")
                    text = re.sub(r'\s*\(\d+\)\s*', '', lbl.text).strip()
                    if text:
                        attrs.append(text)
                except Exception:
                    pass

        if not attrs:
            for el in panel.find_elements(By.XPATH, ".//*[normalize-space(text())]"):
                text = el.text.strip()
                text = re.sub(r'\s*\(\d+\)\s*', '', text).strip()
                if text and text not in attrs and len(text) < 80:
                    tag = el.tag_name.lower()
                    if tag not in ("button", "h1", "h2", "h3", "h4", "h5"):
                        attrs.append(text)

        if bucket_name not in result:
            result[bucket_name] = []
        result[bucket_name].extend(attrs)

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

def run(excel_path: str, logger=print, headless: bool = False) -> dict:
    """Run the JCPenney scraper against the URLs in Sheet1 of excel_path."""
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
            logger(f"[Row {row_idx}] Opening: {url}")
            try:
                driver.get(url)
                time.sleep(3)
                scroll_page(driver)
                filters = scrape_filters(driver, wait, logger)

                if not filters:
                    logger("  [WARN] No filters scraped. Row left blank for retry.")
                    failed += 1
                    continue

                logger(f"  Buckets found: {list(filters.keys())}")
                sname = sheet_name_for_url(url, sheet_idx)
                write_sheet(wb, sname, filters, logger)
                ws_urls.cell(row=row_idx, column=2, value=STATUS_DONE)

                if safe_save(wb, excel_path, logger):
                    logger(f"  v Row {row_idx} marked Done and saved.\n")
                    success += 1
                else:
                    ws_urls.cell(row=row_idx, column=2, value=None)
                    failed += 1

            except Exception as e:
                logger(f"  [ERROR] {type(e).__name__}: {e}")
                logger(f"  Row {row_idx} left blank. Will retry on next run.\n")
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
