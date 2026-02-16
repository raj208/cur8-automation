import os
import asyncio
from pathlib import Path
from datetime import datetime
from urllib.parse import urlparse

import requests
from dotenv import load_dotenv
from playwright.async_api import async_playwright, TimeoutError as PWTimeout

URL = "https://transform.cur8.in/my/"

def guess_ext_from_url(u: str) -> str:
    path = urlparse(u).path.lower()
    for ext in [".csv", ".xlsx", ".xls", ".pdf"]:
        if path.endswith(ext):
            return ext
    return ""

def export_live_nudges_csv(export_dir: Path, date_str_ddmmyyyy: str) -> Path:
    """
    Exports live nudges CSV for a given date (dd-mm-yyyy).
    Saves with utf-8-sig encoding (important for Hindi), like your test.py. :contentReference[oaicite:1]{index=1}
    """
    base = os.getenv("NUDGES_API_BASE", "https://devreal.darwix.ai").rstrip("/")
    company_id = os.getenv("NUDGES_COMPANY_ID", "31")
    manager_id = os.getenv("NUDGES_MANAGER_ID", "4341")

    url = (
        f"{base}/api/live-nudges"
        f"?company_id={company_id}&manager_id={manager_id}"
        f"&from_date={date_str_ddmmyyyy}&to_date={date_str_ddmmyyyy}"
    )

    resp = requests.get(url, timeout=60)
    resp.raise_for_status()
    data = resp.json()

    # Create CSV with BOM for Hindi compatibility
    import pandas as pd
    df = pd.DataFrame(data)

    ts = datetime.now().strftime("%Y%m%d_%H%M%S")
    out_path = export_dir / f"nudges_{ts}__{date_str_ddmmyyyy}.csv"
    df.to_csv(out_path, index=False, encoding="utf-8-sig")

    return out_path

async def main():
    load_dotenv()

    user = os.environ["CUR8_USER"]
    pwd = os.environ["CUR8_PASS"]

    export_dir = Path(__file__).parent / "exports"
    export_dir.mkdir(exist_ok=True)

    ts = datetime.now().strftime("%Y%m%d_%H%M%S")

    # IMPORTANT: This is the “report date” for your 7:30 PM run (today).
    # It matches your test.py style dd-mm-yyyy.
    today_ddmmyyyy = datetime.today().strftime("%d-%m-%Y")

    # ---- Part A: Export Live Nudges (API) ----
    try:
        nudges_path = export_live_nudges_csv(export_dir, today_ddmmyyyy)
        print(f"✅ Live-nudges CSV saved: {nudges_path}")
    except Exception as e:
        print(f"❌ Live-nudges export failed: {e}")
        # keep going; Cur8 export might still succeed

    # ---- Part B: Export Cur8 leaderboard (Playwright) ----
    async with async_playwright() as p:
        browser = await p.chromium.launch(headless=True)
        context = await browser.new_context(accept_downloads=True)
        page = await context.new_page()

        await page.goto("https://transform.cur8.in/login/", wait_until="domcontentloaded")
        await page.fill('input[name="username"]', user)
        await page.fill('input[type="password"]', pwd)
        await page.click('button[type="submit"]')
        await page.wait_for_load_state("networkidle")

        await page.goto(URL, wait_until="networkidle")
        await page.wait_for_selector("table", timeout=30000)

        export_btn = page.locator("text=Export").first
        if await export_btn.count() == 0:
            raise RuntimeError("Export button not found (text=Export).")

        print("✅ Logged in and leaderboard loaded. Clicking Export...")

        # Try 1: download event
        try:
            async with page.expect_download(timeout=15000) as dl_info:
                await export_btn.click()
            download = await dl_info.value

            suggested = download.suggested_filename or f"cur8_export_{ts}"
            out_path = export_dir / f"cur8_export_{ts}__{suggested}"
            await download.save_as(str(out_path))

            print(f"✅ Cur8 export saved (download event): {out_path}")
            await context.close()
            await browser.close()
            return

        except PWTimeout:
            print("ℹ️ No direct download event. Checking popup/new-tab or navigation...")

        # Try 2: popup (new tab)
        try:
            async with page.expect_popup(timeout=15000) as pop_info:
                await export_btn.click()
            popup = await pop_info.value
            await popup.wait_for_load_state("domcontentloaded")
            popup_url = popup.url
            print(f"✅ Export opened popup: {popup_url}")

            ext = guess_ext_from_url(popup_url) or ".bin"
            resp = await context.request.get(popup_url)
            if not resp.ok:
                raise RuntimeError(f"Failed to fetch popup URL file. HTTP {resp.status}")

            data = await resp.body()
            out_path = export_dir / f"cur8_export_{ts}{ext}"
            out_path.write_bytes(data)

            print(f"✅ Cur8 export saved (popup fetch): {out_path}")
            await popup.close()
            await context.close()
            await browser.close()
            return

        except PWTimeout:
            print("ℹ️ No popup detected.")

        # Try 3: navigation in same tab
        try:
            async with page.expect_navigation(timeout=15000):
                await export_btn.click()
            await page.wait_for_load_state("domcontentloaded")
            new_url = page.url
            print(f"✅ Export caused navigation: {new_url}")

            ext = guess_ext_from_url(new_url) or ".bin"
            resp = await context.request.get(new_url)
            if not resp.ok:
                raise RuntimeError(f"Failed to fetch navigated file. HTTP {resp.status}")

            data = await resp.body()
            out_path = export_dir / f"cur8_export_{ts}{ext}"
            out_path.write_bytes(data)

            print(f"✅ Cur8 export saved (navigation fetch): {out_path}")
            await context.close()
            await browser.close()
            return

        except PWTimeout:
            print("ℹ️ No navigation detected either.")

        print("\n❌ Cur8 export click didn't produce download/popup/navigation we can capture.")
        await context.close()
        await browser.close()

if __name__ == "__main__":
    asyncio.run(main())
