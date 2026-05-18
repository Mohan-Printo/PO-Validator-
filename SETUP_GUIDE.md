# PO Validator — Setup Guide

## Step 1: Install Python libraries
Open Command Prompt and run:
```
pip install selenium gspread google-auth pandas openpyxl
```

## Step 2: Download ChromeDriver
1. Check your Chrome version: Chrome menu → Help → About Google Chrome
2. Download matching ChromeDriver: https://chromedriver.chromium.org/downloads
3. Place `chromedriver.exe` in the SAME folder as `po_validator.py`

## Step 3: Google Sheets API Setup
1. Go to: https://console.cloud.google.com
2. Create a new project (name it anything)
3. Click "APIs & Services" → "Enable APIs"
   - Enable: Google Sheets API
   - Enable: Google Drive API
4. Click "Credentials" → "Create Credentials" → "Service Account"
   - Name it anything, click Done
5. Click on the service account → "Keys" tab → "Add Key" → JSON
6. A JSON file downloads — rename it to: `credentials.json`
7. Place `credentials.json` in the SAME folder as `po_validator.py`
8. Open the JSON file, find the `client_email` value (looks like xxx@xxx.iam.gserviceaccount.com)
9. Share your Google Sheet with that email (Viewer access is enough)

## Step 4: Fill in your credentials in po_validator.py
Open `po_validator.py` and update these 4 lines:
```python
PO_USERNAME    = "YOUR_USERNAME_HERE"    ← your vm.printo.in username
PO_PASSWORD    = "YOUR_PASSWORD_HERE"    ← your vm.printo.in password
```

## Step 5: Run it
```
python po_validator.py
```
A browser will open, log in automatically, check all POs, and save:
`PO_Validation_YYYYMMDD_HHMMSS.xlsx`

---

## What the report shows:
| Column | Meaning |
|--------|---------|
| PO Number | The PO being validated |
| Vendor | Supplier name |
| Item Description | Line item from PO |
| PO Qty | Quantity in the PO |
| Required Qty | What your calculation says is needed |
| Sheet Reorder Qty | What column AH says |
| Status | ✅ Match / ❌ SHORT / ⚠️ EXCESS or Warning |
| Notes | Which rules were applied (MOQ, Max, Late days) |

## Status meanings:
- ✅ Match — PO qty is correct (within 2% tolerance)
- ✅ No order needed — Stock is sufficient
- ❌ SHORT by X — PO qty is less than required (raise or amend PO)
- ⚠️ EXCESS by X — PO qty is more than required
- ⚠️ Not found in sheet — Item description doesn't match exactly

## Troubleshooting:
- "Not found in sheet" — Item name in PO doesn't exactly match sheet. Check for typos/spaces.
- ChromeDriver error — Make sure ChromeDriver version matches your Chrome version.
- Login fails — Check username/password. Try HEADLESS_MODE = False to watch what happens.
