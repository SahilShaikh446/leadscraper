# SmartEdge Business Solutions — Google Maps Lead Scraper (Windows 7 + VS Code)

## 1. Windows 7 Requirements
- **Python**: **Python 3.8.10** (last official Python version for Windows 7; check **Add Python to PATH** during setup).
- **VS Code**: VS Code 1.70.3 (last version supporting Windows 7) with the Microsoft **Python** extension.
- **Browser**: **Google Chrome 109** or **Supermium** (recommended modern Chromium fork for Windows 7).

## 2. Quick Setup
1. Open the `gmaps_lead_bot` folder in **VS Code** (`File -> Open Folder...`).
2. Double-click `1_install_requirements.bat` (or run `pip install -r requirements.txt` in VS Code terminal).
   - This installs `openpyxl` and `selenium` and generates `smartedge_leads.xlsx`.

> **Tip for Chrome 109 / Supermium on Windows 7:**
> If Selenium cannot auto-download a matching `chromedriver.exe` on Windows 7, download `chromedriver` matching your browser version (e.g., `109.0.5414.74` for Chrome 109) and set `"custom_chromedriver_path"` in `config.json` (and `"custom_chrome_path"` if installed in a non-default folder).

## 3. How to Use `smartedge_leads.xlsx`
The workbook has two tabs:

1. **`Search_Queue`** (Input tab):
   - `City`: e.g. `Mumbai`, `Pune`, `Ahmedabad`
   - `Category`: e.g. `Dental Clinic`, `Packaging Manufacturer`, `Real Estate Agent`
   - `Max Results`: How many listings to extract for that row (leave blank to use `default_max_results` in `config.json`)
   - `Queue Status`: Set to `Pending` for rows you want the bot to scrape. The bot updates this to `Done` automatically.

2. **`Leads`** (Output tab — exact SmartEdge pitch columns):
   - `City`
   - `Category`
   - `Business Name`
   - `Phone Number`
   - `Address`
   - `Review Count`
   - `Website`
   - `Running Ads` (`Yes` if Google Maps showed a `Sponsored` / `Ad` badge, else `No`)
   - `Google Maps URL`
   - `Profile Active` (`Active`, `Unclaimed`, `Temporarily Closed`, or `Permanently Closed`)
   - `Status` (defaults to `New` for your outreach/pitching workflow)

## 4. Running in VS Code
- Open `gmaps_lead_bot` in VS Code and press **`F5`** (choose **Run SmartEdge GMaps Bot**), **or** run in VS Code terminal:
  ```bat
  python main.py
  ```
- Keep `smartedge_leads.xlsx` **closed** in Excel while the bot runs (if left open, the bot retries saving and still backs up every row to `leads_backup.csv`).
