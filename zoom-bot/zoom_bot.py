#!/usr/bin/env python3
"""
Zoom Meeting Auto-Joiner — Playwright Edition
=============================================
Correct full flow (mirrors exactly what a human does in incognito):

  1. Navigate to original zoom.us/j/MEETING_ID?pwd=... landing page
  2. Click "Join from Your Browser"  — Zoom generates the wpk token here
  3. Pre-join screen loads           — mic ON, video ON by default
  4. Click Mute  (mic off)
  5. Click Stop Video (camera off)
  6. Enter display name from Excel
  7. Click Join

Press Ctrl+C to close all browsers and exit.
"""

import re
import sys
import time
import logging
from datetime import datetime
from pathlib import Path

import pandas as pd
from openpyxl import load_workbook
from playwright.sync_api import sync_playwright, TimeoutError as PWTimeout

# ─────────────────────────── CONFIG ───────────────────────────
EXCEL_FILE     = "users.xlsx"
HEADLESS       = False
DELAY_SECONDS  = 5          # seconds between participants
JOIN_TIMEOUT   = 25_000     # ms per element
SCREENSHOT_DIR = "screenshots"
# ──────────────────────────────────────────────────────────────

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s  %(levelname)-7s  %(message)s",
    datefmt="%H:%M:%S",
    handlers=[
        logging.FileHandler("zoom_bot.log", encoding="utf-8"),
        logging.StreamHandler(sys.stdout),
    ],
)
log = logging.getLogger(__name__)
Path(SCREENSHOT_DIR).mkdir(exist_ok=True)


# ───────────────────── EXCEL HELPERS ─────────────────────────

def _status_col(ws):
    for cell in ws[1]:
        if cell.value and str(cell.value).strip().lower() == "status":
            return cell.column
    return None


def write_status(excel_row: int, status: str):
    wb = load_workbook(EXCEL_FILE)
    ws = wb.active
    col = _status_col(ws)
    if col:
        ws.cell(row=excel_row, column=col).value = status
    wb.save(EXCEL_FILE)


def save_screenshot(page, name: str):
    try:
        path = f"{SCREENSHOT_DIR}/{name}.png"
        page.screenshot(path=path, full_page=True)
        log.info(f"    📸 screenshot → {path}")
    except Exception:
        pass


def try_click(page, selectors: list, label: str, timeout: int = 5000) -> bool:
    for sel in selectors:
        try:
            btn = page.locator(sel).first
            if btn.is_visible(timeout=timeout):
                btn.click()
                log.info(f"    ✓ {label}")
                return True
        except Exception:
            continue
    log.warning(f"    ⚠ {label} — not found (may already be off)")
    return False


# ──────────────────── ZOOM JOIN FLOW ─────────────────────────

def join_as_user(playwright, identity: str, zoom_url: str):
    log.info(f"    URL → {zoom_url}")

    browser = playwright.chromium.launch(
        headless=HEADLESS,
        args=[
            "--use-fake-ui-for-media-stream",       # auto-allow mic/camera
            "--disable-features=ExternalProtocolDialog",  # suppress zoommtg:// dialog
            "--no-first-run",
            "--no-default-browser-check",
            "--disable-popup-blocking",
        ],
    )
    context = browser.new_context(
        permissions=["camera", "microphone"],
        # Use a real Chrome user-agent to avoid bot detection
        user_agent=(
            "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
            "AppleWebKit/537.36 (KHTML, like Gecko) "
            "Chrome/120.0.0.0 Safari/537.36"
        ),
    )
    page = context.new_page()

    try:
        # ── STEP 1  Land on the original j/ URL ──────────────
        log.info(f"    [1/5] Loading Zoom landing page …")
        page.goto(zoom_url, wait_until="domcontentloaded", timeout=JOIN_TIMEOUT)
        page.wait_for_timeout(3000)   # let the page fully render + protocol redirect settle
        save_screenshot(page, f"{identity.replace(' ','_')}_01_landing")

        # ── STEP 2  Click "Join from Your Browser" ────────────
        log.info(f"    [2/5] Clicking 'Join from Your Browser' …")
        clicked = try_click(page, [
            "a:has-text('Join from Your Browser')",
            "span:has-text('Join from Your Browser')",
            "a:has-text('join from your browser')",
            "a[href*='wc']:has-text('browser')",
            # sometimes it appears after clicking a "having trouble?" link
            "a:has-text('Having issues')",
        ], "Join from Your Browser", timeout=8000)

        if not clicked:
            # Last resort — look for any link containing 'browser' text
            all_links = page.locator("a").all()
            for link in all_links:
                try:
                    txt = link.inner_text()
                    if "browser" in txt.lower():
                        link.click()
                        clicked = True
                        log.info(f"    ✓ Found browser link via text scan: '{txt.strip()}'")
                        break
                except Exception:
                    continue

        if not clicked:
            save_screenshot(page, f"{identity.replace(' ','_')}_02_no_browser_link")
            return browser, "Failed — could not click 'Join from Your Browser' (see screenshots/)"

        # Wait for web client to load (gets the wpk token now)
        page.wait_for_timeout(3000)
        save_screenshot(page, f"{identity.replace(' ','_')}_03_prejoin")
        log.info(f"    [2/5] Pre-join screen loaded ✓")

        # ── STEP 3  Mute mic ──────────────────────────────────
        log.info(f"    [3/5] Muting mic …")
        try_click(page, [
            "button[aria-label='Mute']",
            "button[aria-label='Mute microphone']",
            "button[aria-label*='Mute' i]",
            "button:has-text('Mute')",
            ".preview-video__control-button",
        ], "Mic muted")

        # ── STEP 4  Stop video ────────────────────────────────
        log.info(f"    [4/5] Stopping video …")
        try_click(page, [
            "button[aria-label='Stop Video']",
            "button[aria-label='Stop my video']",
            "button[aria-label*='Stop Video' i]",
            "button:has-text('Stop Video')",
        ], "Video stopped")

        page.wait_for_timeout(500)

        # ── STEP 5  Enter name + Join ─────────────────────────
        log.info(f"    [5/5] Entering name '{identity}' and joining …")

        name_field = page.locator(
            "input#inputname, "
            "input[name='inputname'], "
            "input[placeholder*='name' i], "
            "input[aria-label*='name' i]"
        ).first
        name_field.wait_for(state="visible", timeout=JOIN_TIMEOUT)
        name_field.click()
        name_field.fill("")          # clear first
        name_field.fill(identity)    # fill() replaces content — no triple_click needed
        log.info(f"    [5/5] Name entered ✓")

        join_btn = page.locator(
            "button:has-text('Join'), "
            "button#joinBtn, "
            "button[aria-label*='join' i]"
        ).first
        join_btn.wait_for(state="visible", timeout=JOIN_TIMEOUT)
        join_btn.click()
        log.info(f"    [5/5] Clicked Join ✓")

        page.wait_for_timeout(2000)
        save_screenshot(page, f"{identity.replace(' ','_')}_05_joined")

        ts = datetime.now().strftime("%H:%M:%S")
        return browser, f"Joined — {ts}"

    except PWTimeout:
        save_screenshot(page, f"{identity.replace(' ','_')}_timeout")
        log.error(f"    ✗ Timeout — check screenshots/")
        return browser, "Failed — timeout (see screenshots/)"

    except Exception as e:
        log.error(f"    ✗ {e}")
        try:
            save_screenshot(page, f"{identity.replace(' ','_')}_error")
        except Exception:
            pass
        return browser, f"Failed — {str(e)[:100]}"


# ─────────────────────────── MAIN ────────────────────────────

def main():
    if not Path(EXCEL_FILE).exists():
        log.error(f"'{EXCEL_FILE}' not found.")
        sys.exit(1)

    log.info("=" * 62)
    log.info(f"  Zoom Bot (Playwright)  —  {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}")
    log.info("=" * 62)

    df = pd.read_excel(EXCEL_FILE, dtype=str)
    df.columns = df.columns.str.strip().str.lower()

    for col in ("identity", "zoom_url"):
        if col not in df.columns:
            log.error(f"Excel missing column: '{col}'")
            sys.exit(1)

    total = len(df)
    log.info(f"  Loaded {total} rows\n")

    open_browsers = []

    with sync_playwright() as pw:
        for idx, row in df.iterrows():
            excel_row = idx + 2
            identity  = str(row.get("identity", "")).strip()
            zoom_url  = str(row.get("zoom_url",  "")).strip()

            log.info(f"┌─ [{idx + 1}/{total}]  {identity}")

            if not zoom_url or zoom_url.lower() in ("nan", "none", ""):
                log.warning("│  ⚠ No zoom_url — skipping")
                write_status(excel_row, "Skipped — no URL")
                log.info("└─ done\n")
                continue

            browser, status = join_as_user(pw, identity, zoom_url)
            open_browsers.append(browser)
            write_status(excel_row, status)
            log.info(f"└─ Status → {status}\n")

            if idx < total - 1:
                log.info(f"   Waiting {DELAY_SECONDS}s before next participant …\n")
                time.sleep(DELAY_SECONDS)

        log.info("=" * 62)
        log.info(f"  Done — statuses written to {EXCEL_FILE}")
        log.info(f"  Screenshots → {SCREENSHOT_DIR}/")
        log.info("=" * 62)

        if open_browsers:
            log.info("\n  Browsers OPEN — participants in meeting.")
            log.info("  Press Ctrl+C to close all and exit.\n")
            try:
                while True:
                    time.sleep(5)
            except KeyboardInterrupt:
                log.info("\n  Closing all browsers …")
                for b in open_browsers:
                    try:
                        b.close()
                    except Exception:
                        pass
                log.info("  Done.")


if __name__ == "__main__":
    main()