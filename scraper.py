"""
KOFIA Margin Data Scraper
Dataset : 신용공여 잔고 추이 (Trend of balance of credit extension)
Source  : http://freesis.kofia.or.kr/stat/FreeSIS.do?parentDivId=MSIS10000000000000&serviceId=STATSCU0100000070
Usage   : from scraper import fetch_data; df = fetch_data()

The page is a JS-rendered app (Cleopatra framework).
Steps:
  1. Navigate to URL with Playwright + system Chrome
  2. Set start date to 1998/01/30, end date to yesterday
  3. Click search button to load all data
  4. Intercept the XHR POST payload + session cookies when Excel button is clicked
  5. Replay the POST using requests to get a clean binary xlsx
  6. Save to downloads/, return raw DataFrame (header=None)

Note: The Excel button triggers an XHR POST (not a browser download event).
      Playwright's response.body() corrupts binary data, so we capture the POST
      payload and cookies, then replay via requests for a clean binary response.
"""

from datetime import date, timedelta
import os
import requests
import pandas as pd

PAGE_URL = (
    "http://freesis.kofia.or.kr/stat/FreeSIS.do"
    "?parentDivId=MSIS10000000000000&serviceId=STATSCU0100000070"
)


def _type_date(page, locator, value: str) -> str:
    """Clear the input and type a date string using keyboard (Ctrl+A + type)."""
    import time
    locator.click()
    time.sleep(0.3)
    page.keyboard.press("Control+a")
    time.sleep(0.2)
    page.keyboard.type(value)
    time.sleep(0.2)
    page.keyboard.press("Tab")
    time.sleep(0.3)
    return locator.input_value()


def fetch_data(downloads_dir: str = "downloads") -> pd.DataFrame:
    """
    Fetch the full margin data history from KOFIA using Playwright + system Chrome.

    Returns a raw pd.DataFrame (header=None) matching the downloaded xlsx layout:
      Row 0 : title
      Row 1 : unit  (KRW millions)
      Row 2 : group headers  (신용거래융자, 신용거래대주, 청약자금 대출, 예탁증권담보융자)
      Row 3 : sub-headers    (전체, 유가증권, 코스닥, ...)
      Row 4+: data           (col 0 = date YYYY/MM/DD descending, cols 1-8 = values)
    """
    from playwright.sync_api import sync_playwright
    import time

    os.makedirs(downloads_dir, exist_ok=True)

    start_date = "1998/01/30"
    end_date = (date.today() - timedelta(days=1)).strftime("%Y/%m/%d")

    _STEALTH = """
        Object.defineProperty(navigator, 'webdriver', {get: () => undefined});
        Object.defineProperty(navigator, 'plugins',   {get: () => [1, 2, 3, 4, 5]});
        Object.defineProperty(navigator, 'languages', {get: () => ['en-US', 'en']});
        window.chrome = {runtime: {}};
    """

    captured = {}

    with sync_playwright() as pw:
        browser = pw.chromium.launch(
            channel="chrome",
            headless=True,
            args=["--disable-blink-features=AutomationControlled"],
        )
        ctx = browser.new_context(
            accept_downloads=True,
            user_agent=(
                "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
                "AppleWebKit/537.36 (KHTML, like Gecko) "
                "Chrome/124.0.0.0 Safari/537.36"
            ),
            viewport={"width": 1920, "height": 1080},
        )
        ctx.add_init_script(_STEALTH)
        page = ctx.new_page()

        # Intercept the XHR POST to the export endpoint
        def on_request(req):
            if "export" in req.url and req.method == "POST":
                captured["export_url"] = req.url
                captured["post_data"] = req.post_data
                print(
                    f"[scraper] Captured export POST ({len(req.post_data or ''):,} chars)"
                )

        page.on("request", on_request)

        print("[scraper] Navigating to KOFIA page...")
        page.goto(PAGE_URL, wait_until="domcontentloaded", timeout=90_000)
        page.wait_for_selector(
            "div.cl-dateinput input.cl-text", state="visible", timeout=30_000
        )
        time.sleep(3)

        date_inputs = page.locator("div.cl-dateinput input.cl-text")
        print(f"[scraper] Found {date_inputs.count()} date inputs")

        # Set start date (Korean label for search: 조회)
        v0 = _type_date(page, date_inputs.nth(0), start_date)
        print(f"[scraper] Start date set to: {v0}")

        # End date — verify; set only if different from desired value
        v1 = date_inputs.nth(1).input_value()
        if v1 != end_date:
            v1 = _type_date(page, date_inputs.nth(1), end_date)
        print(f"[scraper] End date: {v1}")

        # Click search button and wait for full data load
        page.locator("div.cl-button", has_text="\uc870\ud68c").first.click()
        print("[scraper] Clicked search, waiting for data to load...")
        time.sleep(8)

        # Debug screenshot
        page.screenshot(
            path=os.path.join(downloads_dir, "debug_01_after_search.png"),
            full_page=True,
        )

        # Click Excel button to trigger the XHR POST (captured by listener above)
        excel_btn = page.locator("div.cl-button.btn-success").first
        print(f"[scraper] Excel button visible: {excel_btn.is_visible()}")
        excel_btn.click()
        time.sleep(5)  # wait for the POST to be dispatched

        # Grab cookies from the browser context
        cookies = ctx.cookies()
        cookie_header = "; ".join(f'{c["name"]}={c["value"]}' for c in cookies)

        browser.close()

    if not captured.get("export_url"):
        raise RuntimeError("[scraper] Export POST was not captured — check page state.")

    # Replay the POST with requests to get a clean binary response
    print("[scraper] Replaying export POST via requests...")
    r = requests.post(
        captured["export_url"],
        data=captured["post_data"].encode("utf-8"),
        headers={
            "Content-Type": "application/json; charset=UTF-8",
            "Cookie": cookie_header,
            "User-Agent": (
                "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
                "AppleWebKit/537.36 (KHTML, like Gecko) "
                "Chrome/124.0.0.0 Safari/537.36"
            ),
            "X-Requested-With": "XMLHttpRequest",
            "Origin": "http://freesis.kofia.or.kr",
            "Referer": PAGE_URL,
        },
        timeout=60,
    )
    r.raise_for_status()
    print(f"[scraper] Response: {r.status_code}  size: {len(r.content):,} bytes")

    dest = os.path.join(downloads_dir, "kofia_margin_data.xlsx")
    with open(dest, "wb") as f:
        f.write(r.content)
    print(f"[scraper] Saved: {dest}")

    # Read back as raw DataFrame (no header parsing)
    df = pd.read_excel(dest, header=None)
    print(f"[scraper] Raw DataFrame shape: {df.shape}")
    return df


if __name__ == "__main__":
    df = fetch_data()
    print(df.iloc[:6, :].to_string())
