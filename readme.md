
╔══════════════════════════════════════════════════════════════════╗
║           PRINTO PO VALIDATOR - Automated PO Checker            ║
║                                                                  ║
║  What this does                                                 ║
║  1. Logs into vm.printo.in                                       ║
║  2. Reads all Open POs                                           ║
║  3. For each PO line item, looks it up in your Google Sheet      ║
║  4. Runs your exact calculation logic                            ║
║  5. Compares PO qty vs required qty                              ║
║  6. Saves a validation report as Excel                           ║
╚══════════════════════════════════════════════════════════════════╝

SETUP INSTRUCTIONS (one-time)
────────────────────────────────
1. Install dependencies
      pip install selenium gspread google-auth pandas openpyxl

2. Download ChromeDriver matching your Chrome version
      httpschromedriver.chromium.orgdownloads
   Place chromedriver.exe in the same folder as this script.

3. Google Sheets API setup
   a. Go to httpsconsole.cloud.google.com
   b. Create a project → Enable Google Sheets API & Google Drive API
   c. Create a Service Account → Download JSON key
   d. Rename the JSON file to credentials.json and put it here
   e. Share your Google Sheet with the service account email

4. Fill in your credentials in the CONFIG section below.

5. Run  python po_validator.py
