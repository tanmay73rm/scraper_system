# Filter Scraper Hub

Unified Streamlit app that runs your JCPenney, Target, Nordstrom, and Walmart filter scrapers.

Pick a brand from the dropdown, upload an input Excel file, hit **Start Scraping**, watch live logs, and download the result.

## Project structure

```
scraper_system/
├── app.py                 <-- Streamlit UI (this is what you run)
├── requirements.txt
├── README.md
└── scrapers/
    ├── __init__.py
    ├── jcpenney.py
    ├── target.py
    ├── nordstrom.py
    └── walmart.py
```

## Input Excel format

Every scraper reads the same format:

- **Sheet name:** `Sheet1`
- **Column A** (from row 2): URLs, one per row
- **Column B:** Status (left blank initially; the scraper writes `Done` for completed URLs)

When you upload a file that already has some rows marked `Done`, those rows are skipped. This is the resume feature; partial progress is never lost.

## Setup in PyCharm (one-time)

### 1. Create the project folder
Create a new folder, e.g. `C:\Users\Admin\PycharmProjects\scraper_system`, and drop all the files above into it, preserving the `scrapers/` subfolder.

### 2. Open it in PyCharm
- `File` -> `Open` -> select the `scraper_system` folder

### 3. Create a virtual environment
- `File` -> `Settings` -> `Project: scraper_system` -> `Python Interpreter`
- Click the gear icon -> `Add` -> `Virtualenv Environment` -> `New`
- Base interpreter: Python 3.10 or newer
- Click OK and wait for PyCharm to create the venv

### 4. Install dependencies
Open the PyCharm terminal (bottom of the IDE, `View` -> `Tool Windows` -> `Terminal`) and run:

```bash
pip install -r requirements.txt
```

This installs Streamlit, Selenium, undetected-chromedriver, openpyxl, and webdriver-manager.

### 5. Verify Chrome version (important for Nordstrom and Walmart)
Open Chrome, go to `chrome://settings/help`, note the major version (e.g. `148.x.x.x` means major version `148`).

You'll set this in the sidebar of the Streamlit app when you pick Nordstrom or Walmart.

## How to run

In the PyCharm terminal (with the venv active):

```bash
streamlit run app.py
```

Streamlit will print a local URL (usually `http://localhost:8501`) and your default browser will open it automatically.

### Optional: make a PyCharm Run Configuration
This lets you launch the app with the green `Run` button instead of typing the command every time.

- `Run` -> `Edit Configurations` -> `+` -> `Python`
- **Name:** `Streamlit`
- **Module name** (not script path): `streamlit`
- **Parameters:** `run app.py`
- **Working directory:** the project folder
- **Python interpreter:** your project venv
- Click OK; now use the green play button in the toolbar.

## Using the app

1. **Sidebar -> Select brand** picks which scraper runs. Only that one runs.
2. **Sidebar -> Chrome major version** appears for Nordstrom and Walmart. Set this to your installed Chrome major version.
3. **Sidebar -> Run headless** appears for JCPenney and Target. Leave unchecked on first runs so you can watch the browser work.
4. **Main area -> Upload** your `.xlsx` file (URLs in Sheet1 column A).
5. Click **Start Scraping**. The browser opens, the scraper runs, live logs stream into the page.
6. When it finishes, the **Run summary** and **Download result Excel** button appear.
7. The downloaded file already has `Done` marked for successful rows. Upload it again later if any failed rows need a retry; the done ones will be skipped automatically.

## Per-brand notes

### JCPenney
- Uses standard ChromeDriver, auto-downloaded by `webdriver-manager`.
- Can run headless if you want.

### Target
- Same as JCPenney mechanically. The scraper drills into each filter modal one at a time.
- Initial page load is slow (Target renders heavily on the client). The script waits 8 seconds per URL before doing anything.

### Nordstrom
- Uses `undetected-chromedriver`. You **must** set Chrome major version in the sidebar.
- On the first URL, the script automatically switches the country from India to United States. Subsequent URLs reuse the same session.
- If the country selector flow changes on Nordstrom's side, the script logs `[WARN] Could not switch country` and continues; you might need to switch manually in the visible browser window.

### Walmart
- Hardest target. Uses `undetected-chromedriver` with a custom user agent.
- Walmart shows a PerimeterX **Press & Hold** challenge on bot-suspicious sessions. On the first URL, the script waits up to **60 seconds** for the filter sidebar to appear. If a challenge appears, switch to the visible Chrome window and complete it manually within that window. Once solved, the sidebar renders and the script proceeds normally.
- If you get blocked repeatedly, switch network (mobile hotspot, VPN, different Wi-Fi) and rerun. Already-done rows will be skipped, so only the remaining rows get retried.
- The script pauses 5 to 9 seconds between URLs to look less bot-like.

## Common issues

**`No module named 'scrapers'`** when running.  
Run `streamlit run app.py` from the **project root folder**, not from inside `scrapers/`.

**Chrome version mismatch** for Nordstrom or Walmart.  
You'll see a `session not created` error from `undetected-chromedriver`. Open `chrome://settings/help`, get the new major version, update the value in the sidebar, click Start Scraping again.

**`PermissionError: [Errno 13]` when saving Excel.**  
You have the input file open in Excel. Close it and click Start Scraping again. Resume kicks in automatically.

**Streamlit doesn't reflect log updates live.**  
Make sure you're on Streamlit 1.32 or newer (the `requirements.txt` pins this). Older versions buffer updates.

**Headless mode for Nordstrom/Walmart.**  
Don't enable it. These sites detect headless browsers very aggressively. Use the visible browser.

## Extending the system

To add a new brand (say, Macy's), drop `scrapers/macys.py` that exposes a `run(excel_path, logger=print, ...)` function and add an entry to the `BRANDS` dict at the top of `app.py`. That's it.
