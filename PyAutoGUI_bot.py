"""
daily_report_bot.py  (Windows only)
-----------------------------------
PyAutoGUI bot that:
  1. Opens Chrome and loads the Nifty 50 page on Yahoo Finance
  2. Copies the page text and extracts Open, Low, High, Close
  3. Opens the MASTER workbook in Excel (created on the first run) and
     APPENDS a new row - it never overwrites earlier days' data:
        Date & Time | Index | Open | High | Low | Close | Comment
  4. Saves the master (output/daily_report_master.xlsx) and also a dated copy
     (output/daily_report_YYYY-MM-DD.xlsx) to satisfy the filename requirement
  5. Takes a screenshot of the final sheet (output/daily_report_YYYY-MM-DD.png)

Setup:   pip install pyautogui pyperclip openpyxl
Run:     python daily_report_bot.py
Do NOT touch the mouse/keyboard while it runs.
Emergency stop: move the mouse into any screen corner (PyAutoGUI fail-safe).
"""

import os
import re
import time
from datetime import datetime

import pyautogui
import pyperclip
import pygetwindow as gw      # installed automatically with pyautogui
from openpyxl import load_workbook   # used ONLY to read how many rows exist

# ----------------------------------------------------------------------------
# Configuration
# ----------------------------------------------------------------------------
URL = "https://finance.yahoo.com/quote/%5ENSEI/"   # Nifty 50 (^NSEI)
INDEX_NAME = "Nifty 50"

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
OUTPUT_DIR = os.path.join(BASE_DIR, "output")
MASTER_NAME = "daily_report_master"
MASTER_PATH = os.path.join(OUTPUT_DIR, f"{MASTER_NAME}.xlsx")

HEADERS = ["Date & Time", "Index", "Open", "High", "Low", "Close", "Comment"]

PAGE_LOAD_TIMEOUT = 40      # seconds to wait for the page to contain data
APP_OPEN_TIMEOUT = 30       # seconds to wait for an app window to appear

pyautogui.PAUSE = 0.4       # small delay after every PyAutoGUI call
pyautogui.FAILSAFE = True


# ----------------------------------------------------------------------------
# Helpers
# ----------------------------------------------------------------------------
def log(msg: str) -> None:
    print(f"[{datetime.now():%H:%M:%S}] {msg}")


def open_app_via_search(app_name: str) -> None:
    """Open an application through the Windows Start menu search."""
    pyautogui.press("win")
    time.sleep(1.5)
    pyautogui.write(app_name, interval=0.08)
    time.sleep(1.5)
    pyautogui.press("enter")


def wait_for_window(title_part: str, timeout: int) -> bool:
    """Wait until a window with `title_part` in its title exists, then focus it."""
    end = time.time() + timeout
    while time.time() < end:
        wins = gw.getWindowsWithTitle(title_part)
        if wins:
            win = wins[0]
            try:
                if win.isMinimized:
                    win.restore()
                win.activate()
            except Exception:
                pass            # activate() sometimes throws spuriously
            time.sleep(1.5)
            return True
        time.sleep(1)
    return False


def to_number(text: str) -> str:
    """'24,123.45' -> '24123.45' (so Excel stores a real number)."""
    return text.replace(",", "").strip()


def go_to_cell(cell: str) -> None:
    """Jump to a cell using Excel's Go To dialog (Ctrl+G)."""
    pyautogui.hotkey("ctrl", "g")
    time.sleep(1)
    pyautogui.write(cell, interval=0.03)
    pyautogui.press("enter")
    time.sleep(0.5)


def next_empty_row(path: str) -> int:
    """Read the existing master (read-only) and return the first empty row."""
    wb = load_workbook(path, read_only=True)
    ws = wb.active
    last = 0
    for i, row in enumerate(ws.iter_rows(values_only=True), start=1):
        if any(cell not in (None, "") for cell in row):
            last = i
    wb.close()
    return last + 1


# ----------------------------------------------------------------------------
# Chrome -> copy page -> parse OHLC
# ----------------------------------------------------------------------------
def parse_ohlc(text: str):
    """Extract open, low, high, close from the copied Yahoo Finance page text."""
    num = r"([\d,]+(?:\.\d+)?)"

    open_m = re.search(rf"\bOpen\s*{num}", text)
    range_m = re.search(rf"Day.s Range\s*{num}\s*-\s*{num}", text)
    prev_m = re.search(rf"Previous Close\s*{num}", text)
    price_m = re.search(rf"Currency in INR\.?\s*{num}", text)

    if not (open_m and range_m):
        return None

    if price_m:
        close = price_m.group(1)
    elif prev_m:
        close = prev_m.group(1)          # fallback
    else:
        return None

    return {
        "open": to_number(open_m.group(1)),
        "low": to_number(range_m.group(1)),
        "high": to_number(range_m.group(2)),
        "close": to_number(close),
        "prev_close": to_number(prev_m.group(1)) if prev_m else None,
    }


def fetch_nifty_data() -> dict:
    log("Opening Chrome...")
    open_app_via_search("chrome")
    if not wait_for_window("Chrome", APP_OPEN_TIMEOUT):
        raise RuntimeError("Chrome window did not appear in time.")

    log(f"Loading {URL}")
    pyautogui.hotkey("ctrl", "l")            # focus address bar
    pyautogui.write(URL, interval=0.02)
    pyautogui.press("enter")
    time.sleep(5)                            # minimum initial wait

    # Poll: keep copying page text until it contains the data (handles slow loads)
    deadline = time.time() + PAGE_LOAD_TIMEOUT
    data = None
    w, h = pyautogui.size()
    while time.time() < deadline:
        pyperclip.copy("")                   # clear so we know the copy worked
        pyautogui.click(w // 2, h // 2)      # focus the page body
        pyautogui.hotkey("ctrl", "a")        # select all page text
        pyautogui.hotkey("ctrl", "c")        # copy
        time.sleep(1)
        data = parse_ohlc(pyperclip.paste())
        if data:
            break
        log("Data not on page yet, waiting...")
        time.sleep(3)

    if not data:
        raise RuntimeError("Could not find Open/High/Low/Close on the page.")

    log(f"Fetched: {data}")
    return data


# ----------------------------------------------------------------------------
# Excel -> append row -> save master -> save dated copy -> screenshot
# ----------------------------------------------------------------------------
def make_comment(data: dict) -> str:
    """Short automatic comment based on close vs previous close."""
    if not data["prev_close"]:
        return "Data fetched successfully"
    diff = float(data["close"]) - float(data["prev_close"])
    pct = diff / float(data["prev_close"]) * 100
    mood = "Bullish day" if diff > 0 else "Bearish day" if diff < 0 else "Flat day"
    return f"{mood}: {pct:+.2f}% vs previous close"


def type_row(values) -> None:
    """Type values across a row (Tab between cells, Enter to finish the row)."""
    for i, v in enumerate(values):
        pyautogui.write(str(v), interval=0.02)
        pyautogui.press("tab" if i < len(values) - 1 else "enter")


def autofit_columns() -> None:
    """Select all and auto-fit column widths (Alt, H, O, I)."""
    pyautogui.hotkey("ctrl", "a")
    for key in ("alt", "h", "o", "i"):
        pyautogui.press(key)


def save_as(path: str) -> None:
    """Save the current workbook to `path` using the classic Save As dialog (F12)."""
    pyautogui.press("f12")
    time.sleep(2.5)
    pyautogui.write(path, interval=0.01)
    pyautogui.press("enter")
    time.sleep(3)


def build_excel_report(data: dict, now: datetime, dated_path: str, png_path: str) -> None:
    os.makedirs(OUTPUT_DIR, exist_ok=True)

    row = [
        now.strftime("%Y-%m-%d %H:%M:%S"),   # generated at run time
        INDEX_NAME,
        data["open"],
        data["high"],
        data["low"],
        data["close"],
        make_comment(data),
    ]

    if os.path.exists(MASTER_PATH):
        # ---- Later days: open existing master and append below the last row ----
        target_row = next_empty_row(MASTER_PATH)
        log(f"Opening existing master; appending at row {target_row}")
        os.startfile(MASTER_PATH)            # opens in Excel (default app for .xlsx)
        if not wait_for_window(MASTER_NAME, APP_OPEN_TIMEOUT):
            raise RuntimeError("Master workbook did not open in time.")
        time.sleep(3)

        go_to_cell(f"A{target_row}")
        type_row(row)
        autofit_columns()
        go_to_cell(f"A{target_row}")
        pyautogui.hotkey("ctrl", "s")        # save master in place (append)
        time.sleep(2)
    else:
        # ---- First run: create master with headers + first row ----
        log("No master found; creating a new one")
        open_app_via_search("excel")
        if not wait_for_window("Excel", APP_OPEN_TIMEOUT):
            raise RuntimeError("Excel window did not appear in time.")
        time.sleep(4)                        # let the start screen finish loading
        pyautogui.hotkey("ctrl", "n")        # new blank workbook
        time.sleep(3)

        go_to_cell("A1")
        type_row(HEADERS)
        type_row(row)
        autofit_columns()
        go_to_cell("A2")
        save_as(MASTER_PATH)

    # ---- Dated copy (daily_report_YYYY-MM-DD.xlsx) of the updated master ----
    if os.path.exists(dated_path):
        os.remove(dated_path)                # re-run on same day: avoid overwrite prompt
    log(f"Saving dated copy {dated_path}")
    save_as(dated_path)

    log(f"Taking screenshot -> {png_path}")
    pyautogui.screenshot(png_path)


# ----------------------------------------------------------------------------
# Main
# ----------------------------------------------------------------------------
def main() -> None:
    now = datetime.now()
    date_str = now.strftime("%Y-%m-%d")      # YYYY-MM-DD
    dated_path = os.path.join(OUTPUT_DIR, f"daily_report_{date_str}.xlsx")
    png_path = os.path.join(OUTPUT_DIR, f"daily_report_{date_str}.png")

    log("Starting in 5 seconds - don't touch the mouse/keyboard. "
        "(Move mouse to a screen corner to abort.)")
    time.sleep(5)

    data = fetch_nifty_data()
    build_excel_report(data, now, dated_path, png_path)

    log("Done!")
    log(f"Master (appended daily) : {MASTER_PATH}")
    log(f"Dated copy              : {dated_path}")
    log(f"Screenshot              : {png_path}")


if __name__ == "__main__":
    main()