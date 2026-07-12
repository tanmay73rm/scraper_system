"""
Filter Scraper Hub - Streamlit UI
---------------------------------
Pick a brand, upload an Excel file with URLs in Sheet1 column A,
run the matching scraper, watch live logs, download the result.

To launch from PyCharm: open the project, then in the terminal run:
    streamlit run app.py
"""

import sys
import asyncio
import logging

# Silence the harmless Windows asyncio "ConnectionResetError 10054" noise
# that appears when Streamlit/Chrome connections close abruptly.
if sys.platform == "win32":
    logging.getLogger("asyncio").setLevel(logging.CRITICAL)

    _orig_handler = asyncio.events.Handle._run
    def _quiet_run(self):
        try:
            return _orig_handler(self)
        except ConnectionResetError:
            pass

import os
import shutil
import tempfile
import datetime
import streamlit as st

from scrapers import jcpenney, nordstrom, target, walmart, kohls, bloomingdales

# ── Page config ──────────────────────────────────────────────────────────────
st.set_page_config(
    page_title="Filter Scraper Hub",
    page_icon="🕸",
    layout="wide",
)

# ── Brand registry ───────────────────────────────────────────────────────────
# Each brand maps to:
#   "module": the scraper module exposing run(excel_path, logger, ...)
#   "needs_uc": True if it needs undetected-chromedriver (and Chrome version)
#   "notes": short user-facing note shown after selection
BRANDS = {
    "JCPenney": {
        "module": jcpenney,
        "needs_uc": False,
        "notes": "Uses standard ChromeDriver. Works headless if you want.",
    },
    "Target": {
        "module": target,
        "needs_uc": False,
        "notes": "Drill-in modal pattern. Standard ChromeDriver.",
    },
    "Nordstrom": {
        "module": nordstrom,
        "needs_uc": True,
        "notes": "Uses undetected-chromedriver. Switches India to US on first URL.",
    },
    "Walmart": {
        "module": walmart,
        "needs_uc": True,
        "notes": "PerimeterX-protected. Solve any 'Press & Hold' challenge manually on the first URL.",
    },
    "Kohl's": {
        "module": kohls,
        "needs_uc": True,
        "notes": "Fresh Chrome driver per URL with homepage warm-up. 60-second cooldown between URLs.",
    },
    "Bloomingdale's": {
        "module": bloomingdales,
        "needs_uc": True,
        "notes": "Akamai-protected. Fresh Chrome driver per URL with homepage warm-up. 60-second cooldown between URLs.",
    },
}

# ── Session state ────────────────────────────────────────────────────────────
if "logs" not in st.session_state:
    st.session_state.logs = []
if "result_path" not in st.session_state:
    st.session_state.result_path = None
if "result_filename" not in st.session_state:
    st.session_state.result_filename = None
if "summary" not in st.session_state:
    st.session_state.summary = None
if "is_running" not in st.session_state:
    st.session_state.is_running = False

# ── Header ───────────────────────────────────────────────────────────────────
st.title("🕸  Filter Scraper Hub")
st.caption("Unified runner for JCPenney, Target, Nordstrom, and Walmart filter scrapers")

# ── Sidebar: brand selection + options ───────────────────────────────────────
with st.sidebar:
    st.header("Configuration")

    brand = st.selectbox(
        "Select brand",
        options=list(BRANDS.keys()),
        index=0,
        help="Only the scraper for this brand will run.",
    )

    cfg = BRANDS[brand]
    st.info(cfg["notes"])

    chrome_version = None
    if cfg["needs_uc"]:
        chrome_version = st.number_input(
            "Chrome major version",
            min_value=100,
            max_value=200,
            value=148,
            step=1,
            help="Match the major version of Chrome installed on your machine.",
        )

    headless = False
    if not cfg["needs_uc"]:
        headless = st.checkbox(
            "Run headless (no visible browser)",
            value=False,
            help="Faster but you can't watch what's happening. Disable for the first run.",
        )

    st.divider()
    st.caption(
        "Excel format: Sheet1, column A = URLs (one per row, starting row 2). "
        "Column B will be auto-filled with 'Done' for completed rows."
    )

# ── Main area: file upload + run button ──────────────────────────────────────
col_upload, col_action = st.columns([3, 1])

with col_upload:
    uploaded = st.file_uploader(
        f"Upload your {brand} input Excel file",
        type=["xlsx"],
        accept_multiple_files=False,
        help="The file will be processed in-place; you'll download the final version below.",
        disabled=st.session_state.is_running,
    )

with col_action:
    st.write("")
    st.write("")
    run_clicked = st.button(
        "▶  Start Scraping",
        type="primary",
        use_container_width=True,
        disabled=(uploaded is None) or st.session_state.is_running,
    )

# Helper to persist uploaded file to a stable temp path
def save_upload_to_temp(upload, brand_name: str) -> str:
    timestamp = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")
    tmp_dir = os.path.join(tempfile.gettempdir(), "scraper_hub")
    os.makedirs(tmp_dir, exist_ok=True)
    safe_brand = brand_name.lower()
    safe_name = upload.name.replace(" ", "_")
    out_path = os.path.join(tmp_dir, f"{safe_brand}_{timestamp}_{safe_name}")
    with open(out_path, "wb") as f:
        f.write(upload.getbuffer())
    return out_path

# ── Run pipeline ─────────────────────────────────────────────────────────────
if run_clicked and uploaded is not None:
    # Reset state for a fresh run
    st.session_state.logs = []
    st.session_state.result_path = None
    st.session_state.result_filename = None
    st.session_state.summary = None
    st.session_state.is_running = True

    excel_path = save_upload_to_temp(uploaded, brand)
    st.session_state.result_path = excel_path
    st.session_state.result_filename = os.path.basename(excel_path)

    log_box = st.empty()
    log_buffer = []

    def logger(msg: str) -> None:
        # Append, then refresh the placeholder. Streamlit pushes the update
        # to the browser immediately even mid-execution.
        log_buffer.append(str(msg))
        # Keep last 400 lines to avoid a giant DOM
        log_box.code("\n".join(log_buffer[-400:]), language="text")

    logger(f"Selected brand: {brand}")
    logger(f"Input file saved to: {excel_path}")
    logger("Starting scraper...\n")

    try:
        module = cfg["module"]
        if cfg["needs_uc"]:
            summary = module.run(
                excel_path,
                logger=logger,
                chrome_version=int(chrome_version),
            )
        else:
            summary = module.run(
                excel_path,
                logger=logger,
                headless=bool(headless),
            )
        st.session_state.summary = summary
    except Exception as e:
        logger(f"\n[FATAL] {type(e).__name__}: {e}")
        st.session_state.summary = {"success": 0, "failed": 0, "skipped": 0, "error": str(e)}
    finally:
        # Persist the final log buffer to session state so it survives reruns
        st.session_state.logs = log_buffer
        st.session_state.is_running = False
        st.rerun()

# ── Persistent download (always show if a file exists) ──────────────────────
# This appears even if the run was stopped mid-batch, because the scraper
# saves after every successful URL. The file on disk always has the latest
# progress regardless of how/why the run ended.
if (
    st.session_state.result_path
    and os.path.exists(st.session_state.result_path)
    and not st.session_state.is_running
):
    st.divider()
    st.subheader("📥 Latest result file")
    st.warning(
        "**To resume an interrupted or partial run: upload the file you download "
        "from here, NOT the original.** The downloaded file has 'Done' written in "
        "column B for every completed row. The scraper skips those rows and only "
        "processes the remaining ones. If you re-upload the original file, every "
        "row will be scraped again from scratch."
    )
    with open(st.session_state.result_path, "rb") as f:
        file_bytes = f.read()
    st.download_button(
        label=f"⬇  Download {st.session_state.result_filename}",
        data=file_bytes,
        file_name=st.session_state.result_filename,
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        use_container_width=True,
        type="primary",
        key="download_result_persistent",
    )
    st.caption(f"File location on disk: `{st.session_state.result_path}`")

# ── Run summary (only after a run completes) ────────────────────────────────
if st.session_state.summary is not None and not st.session_state.is_running:
    s = st.session_state.summary
    st.subheader("Run summary")
    c1, c2, c3 = st.columns(3)
    c1.metric("Successful", s.get("success", 0))
    c2.metric("Failed / blank", s.get("failed", 0))
    c3.metric("Already done (skipped)", s.get("skipped", 0))

    if "error" in s:
        st.error(f"Fatal error: {s['error']}")
    if st.session_state.result_path and os.path.exists(st.session_state.result_path):
        with open(st.session_state.result_path, "rb") as f:
            file_bytes = f.read()
        st.download_button(
            label="⬇  Download result Excel",
            data=file_bytes,
            file_name=st.session_state.result_filename,
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            use_container_width=True,
        )
        st.caption(
            "The downloaded file already has 'Done' marked for completed rows. "
            "Upload it again later to resume any failed/blank rows without redoing the done ones."
        )

# ── Empty state ──────────────────────────────────────────────────────────────
if not st.session_state.logs and st.session_state.summary is None:
    st.info(
        f"Pick **{brand}** on the left, upload your input Excel, and click "
        "**Start Scraping**. Logs will appear here in real time."
    )
