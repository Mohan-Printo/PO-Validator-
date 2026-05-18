"""
╔══════════════════════════════════════════════════════════════════╗
║           PRINTO PO VALIDATOR - Automated PO Checker            ║
║                                                                  ║
║  What this does:                                                 ║
║  1. Logs into vm.printo.in                                       ║
║  2. Reads all Open POs                                           ║
║  3. For each PO line item, looks it up in your Google Sheet      ║
║  4. Runs your exact calculation logic                            ║
║  5. Compares PO qty vs required qty                              ║
║  6. Saves a validation report as Excel                           ║
╚══════════════════════════════════════════════════════════════════╝

SETUP INSTRUCTIONS (one-time):
────────────────────────────────
1. Install dependencies:
      pip install selenium gspread google-auth pandas openpyxl

2. Download ChromeDriver matching your Chrome version:
      https://chromedriver.chromium.org/downloads
   Place chromedriver.exe in the same folder as this script.

3. Google Sheets API setup:
   a. Go to https://console.cloud.google.com
   b. Create a project → Enable "Google Sheets API" & "Google Drive API"
   c. Create a Service Account → Download JSON key
   d. Rename the JSON file to "credentials.json" and put it here
   e. Share your Google Sheet with the service account email

4. Fill in your credentials in the CONFIG section below.

5. Run:  python po_validator.py
"""

import gspread
from google.oauth2.service_account import Credentials
from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from selenium.webdriver.chrome.service import Service
import pandas as pd
import math
import time
import re
import os
import sys
import subprocess
from pathlib import Path
from datetime import datetime
from webdriver_manager.chrome import ChromeDriverManager
from selenium.webdriver.chrome.service import Service

# ─────────────────────────────────────────────────────────────
#  Where reports get saved: a "reports" folder next to this script
# ─────────────────────────────────────────────────────────────
SCRIPT_DIR  = Path(__file__).resolve().parent
REPORTS_DIR = SCRIPT_DIR / "reports"
REPORTS_DIR.mkdir(exist_ok=True)

# ─────────────────────────────────────────────────────────────
#  ★  CONFIG — Fill these in before running
# ─────────────────────────────────────────────────────────────
PO_BASE_URL    = "http://vm.printo.in"
PO_REPORT_URL  = "http://vm.printo.in/po_open_report.php"
PO_USERNAME    = "13111"        # e.g. "13111"
PO_PASSWORD    = "13111@123"

SHEET_ID       = "1us_jDF4htcD8FwU6vaDKyHHNCFVayFJeVNrPwn8MCx0"
SHEET_TAB      = "Reorder Wrkngs"           # tab with all calculations

CREDENTIALS_FILE = "credentials.json"       # Google service account key

HEADLESS_MODE  = False                      # True = no browser window

# ─────────────────────────────────────────────────────────────
#  COLUMN MAPPING  (0-based index: A=0, B=1, C=2 ...)
# ─────────────────────────────────────────────────────────────
COL_MATERIAL_DESC = 7    # H  — Material description
COL_CURRENT_STOCK = 8    # I  — Current stock in hand
COL_LEAD_TIME     = 17   # R  — Lead time (days)
COL_MOQ           = 18   # S  — Supplier MOQ
COL_ORD_FREQ      = 22   # W  — Order frequency (7/15/30/60)
COL_MAX_QTY       = 24   # Y  — Maximum order qty
COL_CONS_PER_DAY  = 31   # AF — Consumption per day
COL_PENDING_QTY   = 32   # AG — Pending qty already on PO
COL_REORDER_QTY   = 33   # AH — System reorder qty
COL_DAYS_STOCK_RM = 38   # AM — Days stock to remove (=AK-AL-R)

# ─────────────────────────────────────────────────────────────
#  HELPER: safe float converter
# ─────────────────────────────────────────────────────────────
def to_float(value, default=0.0):
    """Convert cell value to float safely."""
    try:
        cleaned = str(value).replace(",", "").strip()
        return float(cleaned) if cleaned not in ("", "-", "N/A") else default
    except (ValueError, TypeError):
        return default


# ═════════════════════════════════════════════════════════════
#  GOOGLE SHEETS
# ═════════════════════════════════════════════════════════════
def load_sheet_data():
    """Load all rows from the Reorder Wrkngs tab."""
    print("📊 Connecting to Google Sheets...")
    scope = [
        "https://spreadsheets.google.com/feeds",
        "https://www.googleapis.com/auth/drive",
    ]
    creds  = Credentials.from_service_account_file(CREDENTIALS_FILE, scopes=scope)
    client = gspread.authorize(creds)
    ws     = client.open_by_key(SHEET_ID).worksheet(SHEET_TAB)
    rows   = ws.get_all_values()
    print(f"   ✓ Loaded {len(rows)} rows from '{SHEET_TAB}'")
    return rows


def find_item_in_sheet(description: str, sheet_rows: list, header_rows: int = 1):
    """
    Find a material description in the sheet.
    Returns (row_index, row_data) or (None, None).
    """
    needle = description.lower().strip()
    for idx, row in enumerate(sheet_rows[header_rows:], start=header_rows):
        if len(row) > COL_MATERIAL_DESC:
            cell = row[COL_MATERIAL_DESC].lower().strip()
            if cell == needle:
                return idx, row
    return None, None


# ═════════════════════════════════════════════════════════════
#  VALIDATION LOGIC  (your exact calculation)
# ═════════════════════════════════════════════════════════════
def calculate_required_qty(row: list) -> dict:
    """
    Replicates the manual validation steps:

    1. Lead time stock  = lead_time × cons_per_day
    2. Effective stock  = current_stock − lead_time_stock
    3. If days_stock_rm is negative (already late):
           effective_stock -= abs(days_stock_rm) × cons_per_day
    4. Required to order = −effective_stock  (if negative, we're short)
    5. Round UP to next Order Frequency multiple
    6. Cap at Max qty
    7. Apply MOQ (use MOQ if calculated < MOQ)
    """
    current_stock  = to_float(row[COL_CURRENT_STOCK]  if len(row) > COL_CURRENT_STOCK  else 0)
    cons_per_day   = to_float(row[COL_CONS_PER_DAY]   if len(row) > COL_CONS_PER_DAY   else 0)
    lead_time      = to_float(row[COL_LEAD_TIME]       if len(row) > COL_LEAD_TIME       else 0)
    days_stock_rm  = to_float(row[COL_DAYS_STOCK_RM]   if len(row) > COL_DAYS_STOCK_RM   else 0)
    ord_freq       = to_float(row[COL_ORD_FREQ]        if len(row) > COL_ORD_FREQ        else 0)
    max_qty        = to_float(row[COL_MAX_QTY]         if len(row) > COL_MAX_QTY         else 0)
    moq            = to_float(row[COL_MOQ]             if len(row) > COL_MOQ             else 0)
    pending_qty    = to_float(row[COL_PENDING_QTY]     if len(row) > COL_PENDING_QTY     else 0)
    reorder_qty_sh = to_float(row[COL_REORDER_QTY]     if len(row) > COL_REORDER_QTY     else 0)

    notes = []

    # ── Step 1: stock consumed during lead time ──
    lead_time_consumption = lead_time * cons_per_day

    # ── Step 2: effective stock after lead time ──
    effective_stock = current_stock - lead_time_consumption

    # ── Step 3: adjust for days already late (AM column) ──
    if days_stock_rm < 0:
        late_days = abs(days_stock_rm)
        late_consumption = late_days * cons_per_day
        effective_stock -= late_consumption
        notes.append(f"Already {late_days:.0f} days late → −{late_consumption:.1f} extra consumed")

    # ── Step 4: required qty = shortfall ──
    required = -effective_stock   # positive = we're short, need to order

    if required <= 0:
        return {
            "required_qty"   : 0,
            "moq_applied"    : False,
            "max_applied"    : False,
            "reorder_qty_sh" : reorder_qty_sh,
            "pending_qty"    : pending_qty,
            "notes"          : "No order needed (sufficient stock)",
            "status"         : "✅ No order needed",
        }

    # ── Step 5: round UP to order frequency ──
    if ord_freq > 0:
        required = math.ceil(required / ord_freq) * ord_freq
        notes.append(f"Rounded to ord freq {ord_freq:.0f}")

    # ── Step 6: cap at Max ──
    max_applied = False
    if max_qty > 0 and required > max_qty:
        required = max_qty
        max_applied = True
        notes.append(f"Capped at Max {max_qty:.0f}")

    # ── Step 7: apply MOQ ──
    moq_applied = False
    if moq > 0 and required < moq:
        required = moq
        moq_applied = True
        notes.append(f"MOQ override → {moq:.0f}")

    return {
        "required_qty"   : required,
        "moq_applied"    : moq_applied,
        "max_applied"    : max_applied,
        "reorder_qty_sh" : reorder_qty_sh,
        "pending_qty"    : pending_qty,
        "notes"          : " | ".join(notes) if notes else "Standard calculation",
        "status"         : None,   # filled later after comparing with PO qty
    }


def compare_with_po(po_qty: float, calc: dict) -> str:
    """Return a status label comparing PO qty vs required qty."""
    req = calc["required_qty"]

    if calc["status"] == "✅ No order needed":
        return "✅ No order needed"

    if req == 0:
        return "✅ No order needed"

    diff_pct = abs(po_qty - req) / req * 100 if req else 0

    if diff_pct <= 2:                  # within 2% tolerance
        return "✅ Match"
    elif po_qty < req:
        short = req - po_qty
        return f"❌ SHORT by {short:.0f} (PO={po_qty:.0f}, Need={req:.0f})"
    else:
        excess = po_qty - req
        return f"⚠️ EXCESS by {excess:.0f} (PO={po_qty:.0f}, Need={req:.0f})"


# ═════════════════════════════════════════════════════════════
#  PO SYSTEM SCRAPER
# ═════════════════════════════════════════════════════════════
def create_driver() -> webdriver.Chrome:
    opts = webdriver.ChromeOptions()
    if HEADLESS_MODE:
        opts.add_argument("--headless")
        opts.add_argument("--no-sandbox")
        opts.add_argument("--disable-dev-shm-usage")
    opts.add_argument("--window-size=1400,900")
    service = Service(ChromeDriverManager().install())
    driver = webdriver.Chrome(service=service, options=opts)
    driver.implicitly_wait(10)
    return driver


def login(driver: webdriver.Chrome):
    """Log into the PO system."""
    print("🔑 Logging in...")
    driver.get(PO_BASE_URL)
    time.sleep(2)

    # Try common login field names — adjust if needed
    for name in ["username", "user", "login", "email"]:
        try:
            driver.find_element(By.NAME, name).send_keys(PO_USERNAME)
            break
        except Exception:
            continue

    for name in ["password", "pass", "pwd"]:
        try:
            driver.find_element(By.NAME, name).send_keys(PO_PASSWORD)
            break
        except Exception:
            continue

    # Submit
    try:
        driver.find_element(By.XPATH, "//input[@type='submit']").click()
    except Exception:
        driver.find_element(By.XPATH, "//button[@type='submit']").click()

    time.sleep(3)
    print("   ✓ Logged in")


def get_open_po_list(driver: webdriver.Chrome) -> list:
    """Return list of {po_num, vendor, po_value, url} for OPEN POs only.

    The report page has TWO tables stacked vertically:
        1. "Open purchase orders"   ← we want this one
        2. "Closed purchase orders" ← skip this one

    We restrict the scrape to rows that appear *before* the
    "Closed purchase orders" heading in document order.
    """
    driver.get(PO_REPORT_URL)
    time.sleep(2)

    po_list = []
    seen_pos = set()   # de-dupe in case the page repeats a row

    # ── Primary strategy ──────────────────────────────────────
    # Select only <tr> elements that have "Closed purchase orders"
    # as a following node. Rows inside the closed table have no
    # such following text, so they get excluded automatically.
    rows = driver.find_elements(
        By.XPATH,
        "//tr[following::*[contains(text(), 'Closed purchase orders')]]"
    )

    # ── Fallback strategy ─────────────────────────────────────
    # If the "Closed purchase orders" heading isn't on the page
    # (e.g. there are no closed POs today), fall back to scanning
    # only the FIRST table that contains PO/ rows.
    if not rows:
        print("   ℹ️  'Closed purchase orders' heading not found — using first PO table")
        for table in driver.find_elements(By.TAG_NAME, "table"):
            table_rows = table.find_elements(By.TAG_NAME, "tr")
            has_po = any(
                (r.find_elements(By.TAG_NAME, "td")
                 and r.find_elements(By.TAG_NAME, "td")[0].text.strip().startswith("PO/"))
                for r in table_rows
            )
            if has_po:
                rows = table_rows
                break

    skipped_closed = 0
    for row in rows:
        cells = row.find_elements(By.TAG_NAME, "td")
        if not cells:
            continue

        po_num = cells[0].text.strip()
        if not po_num.startswith("PO/"):
            continue

        # Extra safety: closed POs always have a non-empty "Date" cell (cells[1])
        # while open POs have an empty PO Date column. If we somehow picked up
        # a closed row, this guards against it.
        # (Comment out this block if your open POs actually have dates.)
        date_cell = cells[1].text.strip() if len(cells) > 1 else ""
        if date_cell:
            skipped_closed += 1
            continue

        view_links = row.find_elements(By.LINK_TEXT, "view PO")
        if not view_links:
            continue

        vendor = cells[2].text.strip() if len(cells) > 2 else ""
        po_val = cells[3].text.strip() if len(cells) > 3 else ""
        url    = view_links[0].get_attribute("href")

        # De-dupe (same PO can appear twice in the open list)
        dedup_key = (po_num, url)
        if dedup_key in seen_pos:
            continue
        seen_pos.add(dedup_key)

        po_list.append({
            "po_num" : po_num,
            "vendor" : vendor,
            "value"  : po_val,
            "url"    : url,
        })

    print(f"   ✓ Found {len(po_list)} open POs"
          + (f"  ({skipped_closed} closed-section rows skipped)" if skipped_closed else ""))
    return po_list


def extract_line_items(driver: webdriver.Chrome, po_url: str) -> list:
    """
    Open a PO page and extract all line items.
    Returns list of {description, qty, uom, unit_price, hsn}
    """
    driver.get(po_url)
    time.sleep(2)

    items = []
    tables = driver.find_elements(By.TAG_NAME, "table")

    for table in tables:
        rows = table.find_elements(By.TAG_NAME, "tr")
        for row in rows:
            cells = row.find_elements(By.TAG_NAME, "td")

            # Line item rows have a numeric Sr.no in the first cell
            if len(cells) < 6:
                continue
            sr = cells[0].text.strip()
            if not re.match(r"^\d+$", sr):
                continue

            description = cells[1].text.strip()
            hsn         = cells[2].text.strip() if len(cells) > 2 else ""
            qty_text    = cells[5].text.strip() if len(cells) > 5 else "0"
            uom         = cells[6].text.strip() if len(cells) > 6 else ""
            unit_price  = cells[7].text.strip() if len(cells) > 7 else ""

            qty = to_float(qty_text)

            items.append({
                "sr_no"       : sr,
                "description" : description,
                "hsn"         : hsn,
                "qty"         : qty,
                "uom"         : uom,
                "unit_price"  : unit_price,
            })

    # Also try to extract HJN / additional info from notes box
    notes_info = {}
    try:
        body_text = driver.find_element(By.TAG_NAME, "body").text
        if "HJN:" in body_text:
            hjn_block = body_text[body_text.find("HJN:"):][:400]
            hjn_match = re.search(r"HJN:\s*(\S+)", hjn_block)
            qty_match = re.search(r"Quantity:\s*([\d.]+)", hjn_block)
            size_match = re.search(r"Size:\s*(\S+)", hjn_block)
            if hjn_match:
                notes_info["hjn"]           = hjn_match.group(1)
            if qty_match:
                notes_info["notes_qty"]     = to_float(qty_match.group(1))
            if size_match:
                notes_info["notes_size"]    = size_match.group(1)
    except Exception:
        pass

    # Attach notes to first item if available
    if items and notes_info:
        items[0].update(notes_info)

    return items


# ═════════════════════════════════════════════════════════════
#  REPORT WRITER
# ═════════════════════════════════════════════════════════════
def save_report(results: list) -> str:
    df = pd.DataFrame(results)

    # Column order
    col_order = [
        "PO Number", "Vendor", "Item Description", "UOM",
        "PO Qty", "Required Qty", "Sheet Reorder Qty",
        "Pending Qty (Sheet)", "Status", "Notes"
    ]
    df = df[[c for c in col_order if c in df.columns]]

    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    filename  = f"PO_Validation_{timestamp}.xlsx"
    out_path  = str(REPORTS_DIR / filename)

    with pd.ExcelWriter(out_path, engine="openpyxl") as writer:
        df.to_excel(writer, index=False, sheet_name="Validation")

        ws = writer.sheets["Validation"]

        # Auto-width columns
        for col in ws.columns:
            max_len = max(len(str(cell.value or "")) for cell in col)
            ws.column_dimensions[col[0].column_letter].width = min(max_len + 4, 55)

        # Color-code the Status column
        from openpyxl.styles import PatternFill, Font
        green  = PatternFill("solid", fgColor="C6EFCE")
        red    = PatternFill("solid", fgColor="FFC7CE")
        yellow = PatternFill("solid", fgColor="FFEB9C")
        bold   = Font(bold=True)

        status_col = None
        for cell in ws[1]:
            if cell.value == "Status":
                status_col = cell.column
                break

        if status_col:
            for row in ws.iter_rows(min_row=2, min_col=status_col, max_col=status_col):
                for cell in row:
                    val = str(cell.value or "")
                    if val.startswith("✅"):
                        cell.fill = green
                    elif val.startswith("❌"):
                        cell.fill = red
                        cell.font = bold
                    elif val.startswith("⚠️"):
                        cell.fill = yellow

    print(f"\n💾 Report saved → {out_path}")

    # Auto-open the folder in Explorer / Finder so you can find it
    try:
        if sys.platform.startswith("win"):
            os.startfile(REPORTS_DIR)                       # Windows
        elif sys.platform == "darwin":
            subprocess.run(["open", str(REPORTS_DIR)])      # macOS
        else:
            subprocess.run(["xdg-open", str(REPORTS_DIR)])  # Linux
    except Exception as e:
        print(f"   (couldn't auto-open folder: {e})")

    return out_path


# ═════════════════════════════════════════════════════════════
#  MAIN
# ═════════════════════════════════════════════════════════════
def run():
    print("\n" + "═" * 60)
    print("  PRINTO PO VALIDATOR")
    print("═" * 60)

    # 1. Load sheet
    sheet_rows = load_sheet_data()

    # 2. Launch browser & login
    driver = create_driver()
    results = []

    try:
        login(driver)

        # 3. Get all open POs
        open_pos = get_open_po_list(driver)

        if not open_pos:
            print("⚠️  No open POs found.")
            return

        # 4. Process each PO
        for po in open_pos:
            print(f"\n{'─'*55}")
            print(f"📄 {po['po_num']}  |  {po['vendor']}")

            line_items = extract_line_items(driver, po["url"])

            if not line_items:
                print("   ⚠️  No line items found in this PO")
                results.append({
                    "PO Number"          : po["po_num"],
                    "Vendor"             : po["vendor"],
                    "Item Description"   : "—",
                    "UOM"                : "—",
                    "PO Qty"             : "—",
                    "Required Qty"       : "—",
                    "Sheet Reorder Qty"  : "—",
                    "Pending Qty (Sheet)": "—",
                    "Status"             : "⚠️ No line items extracted",
                    "Notes"              : "",
                })
                continue

            for item in line_items:
                desc   = item["description"]
                po_qty = item["qty"]

                # 5. Look up in sheet
                _, sheet_row = find_item_in_sheet(desc, sheet_rows)

                if sheet_row is None:
                    status = "⚠️ Not found in sheet"
                    result = {
                        "PO Number"          : po["po_num"],
                        "Vendor"             : po["vendor"],
                        "Item Description"   : desc,
                        "UOM"                : item.get("uom", ""),
                        "PO Qty"             : po_qty,
                        "Required Qty"       : "—",
                        "Sheet Reorder Qty"  : "—",
                        "Pending Qty (Sheet)": "—",
                        "Status"             : status,
                        "Notes"              : "Item description not matched in sheet",
                    }
                else:
                    # 6. Run calculation
                    calc   = calculate_required_qty(sheet_row)
                    status = compare_with_po(po_qty, calc)

                    result = {
                        "PO Number"          : po["po_num"],
                        "Vendor"             : po["vendor"],
                        "Item Description"   : desc,
                        "UOM"                : item.get("uom", ""),
                        "PO Qty"             : po_qty,
                        "Required Qty"       : calc["required_qty"],
                        "Sheet Reorder Qty"  : calc["reorder_qty_sh"],
                        "Pending Qty (Sheet)": calc["pending_qty"],
                        "Status"             : status,
                        "Notes"              : calc["notes"],
                    }

                print(f"   {'✓' if '✅' in status else '✗'} {desc[:45]:<45} "
                      f"PO:{po_qty:>8.0f}  |  {status}")

                results.append(result)

    finally:
        driver.quit()

    # 7. Save report
    report_path = save_report(results)

    # 8. Print summary
    df = pd.DataFrame(results)
    print("\n" + "═" * 60)
    print("  SUMMARY")
    print("═" * 60)
    for status_val in df["Status"].unique():
        count = len(df[df["Status"] == status_val])
        print(f"  {status_val:55} → {count} items")

    total   = len(df)
    matches = len(df[df["Status"].str.startswith("✅", na=False)])
    errors  = len(df[df["Status"].str.startswith("❌", na=False)])
    warn    = len(df[df["Status"].str.startswith("⚠️", na=False)])

    print(f"\n  Total items : {total}")
    print(f"  ✅ Match    : {matches}")
    print(f"  ❌ Issues   : {errors}")
    print(f"  ⚠️  Warnings : {warn}")
    print(f"\n  Report      : {report_path}")
    print("═" * 60 + "\n")


if __name__ == "__main__":
    run()
