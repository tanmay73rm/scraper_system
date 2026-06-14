"""
Kohl's Filter Scraper - module form
Exposes: run(excel_path, logger=print, chrome_version=148) -> dict
"""

import time
import re

import undetected_chromedriver as uc
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Alignment
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC

# ── CONFIG ────────────────────────────────────────────────────────────────────
HOME_URL = "https://www.kohls.com/"
STATUS_DONE = "Done"
SHOW_MORE_MAX_CLICKS = 30
COOLDOWN_SECONDS = 60
SECTION_NAME_POLL_SECONDS = 5
VALUE_POLL_SECONDS = 3
# ─────────────────────────────────────────────────────────────────────────────


EXTRACT_VALUES_JS = r"""
function isVisible(el) {
    if (!el) return false;
    var rect = el.getBoundingClientRect();
    if (rect.width === 0 || rect.height === 0) return false;
    var style = window.getComputedStyle(el);
    if (style.display === 'none') return false;
    if (style.visibility === 'hidden') return false;
    if (parseFloat(style.opacity || '1') === 0) return false;
    var p = el.parentElement;
    while (p && p !== document.body) {
        var ps = window.getComputedStyle(p);
        if (ps.display === 'none') return false;
        if (ps.visibility === 'hidden') return false;
        if (p.clientHeight === 0 && ps.overflow === 'hidden') return false;
        if (p.clientHeight === 0 && ps.overflowY === 'hidden') return false;
        p = p.parentElement;
    }
    return true;
}

var parent = arguments[0];
var results = [];
var seen = {};
function add(t) {
    t = (t || '').replace(/\s+/g, ' ').trim();
    if (t && !seen[t]) { seen[t] = true; results.push(t); }
}

parent.querySelectorAll('label').forEach(function(l) {
    if (isVisible(l)) add(l.innerText);
});
if (results.length > 0) return results;

parent.querySelectorAll("input[type='radio'], input[type='checkbox']").forEach(function(inp) {
    if (!isVisible(inp) && !(inp.parentElement && isVisible(inp.parentElement))) return;
    var t = '';
    if (inp.nextElementSibling && isVisible(inp.nextElementSibling)) {
        t = (inp.nextElementSibling.innerText || '').trim();
    }
    if (!t && inp.parentElement && isVisible(inp.parentElement)) {
        var pt = (inp.parentElement.innerText || '').trim();
        if (pt) t = pt.split('\n')[0].trim();
    }
    add(t);
});
if (results.length > 0) return results;

parent.querySelectorAll("[role='radio'], [role='option'], [role='checkbox']").forEach(function(el) {
    if (isVisible(el)) add(el.innerText);
});

return results;
"""


def make_driver(chrome_version: int = 148):
    options = uc.ChromeOptions()
    options.add_argument("--start-maximized")
    return uc.Chrome(version_main=chrome_version, options=options)


def warm_up(driver, logger):
    logger("Opening Kohl's Homepage...")
    driver.get(HOME_URL)
    time.sleep(5)
    driver.execute_script("window.scrollTo(0, 500)")
    time.sleep(2)
    driver.execute_script("window.scrollTo(0, 1200)")
    time.sleep(2)
    driver.execute_script("window.scrollTo(0, 0)")
    time.sleep(2)
    logger(f"Cookies Loaded: {len(driver.get_cookies())}")


def get_section_name(driver, section):
    try:
        raw = driver.execute_script(
            "return (arguments[0].textContent || '');", section
        ) or ""
    except Exception:
        try:
            raw = section.text or ""
        except Exception:
            return ""
    for line in raw.split("\n"):
        line = line.strip()
        if line:
            return line
    return ""


def poll_section_name(driver, section, max_seconds):
    deadline = time.time() + max_seconds
    name = ""
    while time.time() < deadline:
        name = get_section_name(driver, section)
        if name:
            return name
        time.sleep(0.4)
    return name


def extract_values(driver, parent):
    try:
        extracted = driver.execute_script(EXTRACT_VALUES_JS, parent) or []
    except Exception:
        return []
    out = []
    seen = set()
    for text in extracted:
        text = (text or "").strip()
        if text and text not in seen:
            seen.add(text)
            out.append(text)
    return out


def poll_values(driver, parent, max_seconds):
    deadline = time.time() + max_seconds
    values = []
    while time.time() < deadline:
        values = extract_values(driver, parent)
        if values:
            return values
        time.sleep(0.4)
    return values


def scrape_url(driver, wait, url, logger):
    logger("Opening Target Page...")
    driver.get(url)
    time.sleep(10)
    logger(f"Page Title: {driver.title}")

    logger("Opening Filters...")
    filter_btn = wait.until(EC.element_to_be_clickable(
        (By.CSS_SELECTOR, "button[aria-label='Show All Filters']")
    ))
    driver.execute_script("arguments[0].click();", filter_btn)
    time.sleep(3)

    filter_sections = driver.find_elements(
        By.XPATH, "//div[contains(@class,'font-semibold')]//button"
    )
    logger(f"Total Filters Found: {len(filter_sections)}")

    try:
        for sec in filter_sections:
            driver.execute_script("arguments[0].scrollIntoView({block:'center'});", sec)
            time.sleep(0.15)
        if filter_sections:
            driver.execute_script(
                "arguments[0].scrollIntoView({block:'start'});", filter_sections[0]
            )
            time.sleep(0.5)
    except Exception:
        pass

    result = {}

    for i in range(len(filter_sections)):
        try:
            filter_sections = driver.find_elements(
                By.XPATH, "//div[contains(@class,'font-semibold')]//button"
            )
            if i >= len(filter_sections):
                break
            section = filter_sections[i]

            try:
                driver.execute_script(
                    "arguments[0].scrollIntoView({block:'center'});", section
                )
            except Exception:
                pass

            time.sleep(0.5)

            filter_name = poll_section_name(driver, section, SECTION_NAME_POLL_SECONDS)

            if not filter_name:
                try:
                    snippet = driver.execute_script(
                        "return (arguments[0].outerHTML || '')"
                        ".replace(/\\s+/g, ' ').substring(0, 200);", section
                    ) or ""
                    logger(f"   [SKIP] Section {i}: {snippet}")
                except Exception:
                    logger(f"   [SKIP] Section {i} has no readable name")
                continue

            logger(f"\nProcessing Filter: {filter_name}")

            driver.execute_script("arguments[0].click();", section)
            time.sleep(2)

            try:
                parent = section.find_element(
                    By.XPATH, "./ancestor::div[contains(@class,'kds-text-md')]"
                )
            except Exception:
                logger("   [WARN] Could not find panel parent")
                result[filter_name] = []
                continue

            clicks = 0
            try:
                while clicks < SHOW_MORE_MAX_CLICKS:
                    show_more = parent.find_element(
                        By.XPATH, ".//button[contains(.,'Show More')]"
                    )
                    driver.execute_script("arguments[0].scrollIntoView({block:'center'});", show_more)
                    time.sleep(0.3)
                    driver.execute_script("arguments[0].click();", show_more)
                    time.sleep(1)
                    clicks += 1
            except Exception:
                pass

            if clicks:
                logger(f"   Show More clicked {clicks} time(s)")

            values = poll_values(driver, parent, VALUE_POLL_SECONDS)
            logger(f"Values Found: {len(values)}")
            for value in values:
                logger(f"   > {value}")

            if filter_name in result:
                existing_seen = set(result[filter_name])
                for v in values:
                    if v not in existing_seen:
                        result[filter_name].append(v)
                        existing_seen.add(v)
            else:
                result[filter_name] = values

            try:
                driver.execute_script("arguments[0].click();", section)
                time.sleep(1)
            except Exception:
                pass

        except Exception as e:
            logger(f"Error in {i}: {e}")
            continue

    return result


# ── Excel helpers ───────────────────────────────────────────────────────────

def sheet_name_for_url(url, index):
    path = url.rstrip("/").split("?")[0]
    parts = [p for p in path.split("/") if p]
    slug = parts[-1] if parts else ""
    if slug.lower().endswith(".jsp"):
        slug = slug[:-4]
    slug = re.sub(r'[\\/*?\[\]:]', '', slug)[:25]
    name = f"{index}_{slug}" if slug else f"URL_{index}"
    return name[:31]


def apply_header_style(ws, header_row=1):
    fill = PatternFill("solid", start_color="1F4E79", end_color="1F4E79")
    font = Font(bold=True, color="FFFFFF", name="Arial", size=11)
    for cell in ws[header_row]:
        cell.fill = fill
        cell.font = font
        cell.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[header_row].height = 20


def ensure_status_header(ws_urls):
    if (ws_urls["B1"].value or "").strip().lower() != "status":
        ws_urls["B1"] = "Status"
    fill = PatternFill("solid", start_color="1F4E79", end_color="1F4E79")
    font = Font(bold=True, color="FFFFFF", name="Arial", size=11)
    ws_urls["B1"].fill = fill
    ws_urls["B1"].font = font
    ws_urls["B1"].alignment = Alignment(horizontal="center", vertical="center")
    ws_urls.column_dimensions["B"].width = 14


def is_done(status_value):
    return str(status_value or "").strip().lower() == STATUS_DONE.lower()


def write_sheet(wb, sheet_name, filters, logger):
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


def safe_save(wb, path, logger):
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
            wait = WebDriverWait(driver, 30)

            warm_up(driver, logger)
            filters = scrape_url(driver, wait, url, logger)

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