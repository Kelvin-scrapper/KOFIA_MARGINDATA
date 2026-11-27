# checker.py — KOFIA_MARGINDATA
# Monitor: KOFIA_MARGINDATA — 신용공여 잔고 추이 (Trend of balance of credit extension)
#
# SOURCE URL:     http://freesis.kofia.or.kr/stat/FreeSIS.do
#                 ?parentDivId=MSIS10000000000000&serviceId=STATSCU0100000070
# TARGET SECTION: Cleopatra JS grid — div.cl-grid-row.cl-viewing (data rows only, newest first)
#                 Header row has only class cl-grid-row (no cl-viewing) — must be excluded
# NAVIGATION:     Load page only — grid auto-populates with last 3 months on load.
#                 No date-setting or search click needed.
#                 First cl-grid-row first cl-grid-cell = most recent available date.
# DATE SIGNAL:    First data row, column 0 — format YYYY/MM/DD → returned as YYYY-MM-DD
# BROWSER:        Playwright + system Chrome (same as scraper — JS-rendered app)
# LOCAL OUTPUT:   output/KOFIA_MARGINDATA_DATA_YYYYMMDD.xlsx
#                 col0_period: period in col 0, data rows start at index 2, ascending order
#
# Returns: YYYY-MM-DD

import glob
import os
from datetime import datetime
from typing import Optional


PAGE_URL = (
    "http://freesis.kofia.or.kr/stat/FreeSIS.do"
    "?parentDivId=MSIS10000000000000&serviceId=STATSCU0100000070"
)

_STEALTH = """
    Object.defineProperty(navigator, 'webdriver', {get: () => undefined});
    Object.defineProperty(navigator, 'plugins',   {get: () => [1, 2, 3, 4, 5]});
    Object.defineProperty(navigator, 'languages', {get: () => ['en-US', 'en']});
    window.chrome = {runtime: {}};
"""


# ── Local folder reader ───────────────────────────────────────────────────────

def get_local_info(output_dir: str) -> dict:
    """
    Read the local output folder and return:
      last_date  — most recent data period on disk (YYYY-MM-DD)
      last_run   — when the scraper last ran ('YYYY-MM-DD HH:MM')
      ran_today  — True if scraper ran today
      file_count — number of DATA xlsx files found
    """
    import pandas as pd

    result = {
        "last_date": None,
        "last_run": None,
        "ran_today": False,
        "file_count": 0,
    }

    files = glob.glob(os.path.join(output_dir, "*_DATA_*.xlsx"))
    if not files:
        return result

    result["file_count"] = len(files)
    latest_file = max(files, key=os.path.getmtime)
    mtime = datetime.fromtimestamp(os.path.getmtime(latest_file))
    result["last_run"] = mtime.strftime("%Y-%m-%d %H:%M")
    result["ran_today"] = mtime.date() == datetime.today().date()

    # col0_period: rows 0-1 are headers, row 2+ are data, col 0 = period, ascending
    df = pd.read_excel(latest_file, header=None, dtype=str)
    col0 = df.iloc[2:, 0].dropna()
    col0 = col0[col0.str.strip().isin(["", "N.A", "nan"]) == False]
    result["last_date"] = col0.iloc[-1].strip() if not col0.empty else None

    return result


# ── Website checker ───────────────────────────────────────────────────────────

def check() -> str:
    """
    Load the KOFIA page and read the most recent available date from the grid.

    The page auto-populates with the last 3 months of data on load — no date
    selection or search click needed. The grid renders newest-first so the
    first cl-grid-row first cl-grid-cell contains the latest date.

    Returns 'YYYY-MM-DD'.
    Raises RuntimeError if the grid cannot be read.
    """
    from playwright.sync_api import sync_playwright
    import time

    with sync_playwright() as pw:
        browser = pw.chromium.launch(
            channel="chrome",
            headless=True,
            args=["--disable-blink-features=AutomationControlled"],
        )
        ctx = browser.new_context(
            user_agent=(
                "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
                "AppleWebKit/537.36 (KHTML, like Gecko) "
                "Chrome/124.0.0.0 Safari/537.36"
            ),
            viewport={"width": 1920, "height": 1080},
        )
        ctx.add_init_script(_STEALTH)
        page = ctx.new_page()

        page.goto(PAGE_URL, wait_until="domcontentloaded", timeout=90_000)

        # Wait for the grid data rows to render
        page.wait_for_selector("div.cl-grid-row", state="visible", timeout=30_000)
        time.sleep(3)

        # Data rows have class cl-viewing; the header row does not.
        # Grid is newest-first so the first data row = most recent available date.
        # Each row's first cl-grid-cell contains the date in YYYY/MM/DD format.
        first_data_row = page.locator("div.cl-grid-row.cl-viewing").first
        first_cell = first_data_row.locator("div.cl-grid-cell").first
        date_text = first_cell.inner_text().strip()

        browser.close()

    if not date_text or "/" not in date_text:
        raise RuntimeError(
            f"[checker] Could not read date from grid — got: {repr(date_text)}"
        )

    # Convert YYYY/MM/DD → YYYY-MM-DD
    latest = date_text.replace("/", "-")
    return latest


# ── Standalone test ───────────────────────────────────────────────────────────

if __name__ == "__main__":
    import sys

    output_dir = os.path.join(os.path.dirname(__file__), "output")

    local = get_local_info(output_dir)
    print(f"Local  last_date : {local['last_date']}")
    print(f"Local  last_run  : {local['last_run']}")
    print(f"Local  ran_today : {local['ran_today']}")
    print(f"Local  files     : {local['file_count']}")

    print("\nChecking website...")
    try:
        website_latest = check()
        print(f"Website latest   : {website_latest}")

        if local["last_date"] and website_latest > local["last_date"]:
            print("\n>>> NEW DATA AVAILABLE <<<")
        elif local["last_date"] and website_latest == local["last_date"]:
            print("\n--- Up to date ---")
        else:
            print(f"\n[?] Local={local['last_date']}  Website={website_latest}")
    except RuntimeError as e:
        print(f"ERROR: {e}")
        sys.exit(1)
