# Dam Outflow Sync Tool

This Python script automates data syncing between a Google Sheet and an Excel file to calculate dam outflow values. It prompts for an Excel file path, fetches data from a Google Sheet, writes it to a macro-enabled Excel template, and uploads calculated outflow values back to the Google Sheet.

## Features
- Prompts for Excel file path with a predefined template.
- Fetches data from a Google Sheet via API.
- Writes data to Excel, using its macros to compute outflow values.
- Uploads outflow values back to the Google Sheet.
- Secures sensitive files with `.gitignore`.

## Prerequisites
- Python 3.8+.
- Excel with macro support.
- Google account for Sheets and Cloud Console access.
- Excel template with macros for dam outflow calculations. (Contact owner for template)

## Setup

### 1. Install Dependencies
```bash
pip install -r requirements.txt
```

### 2. Set Up Google Sheets API
1. Visit [Google Cloud Console](https://console.cloud.google.com/).
2. Create a project (e.g., "Dam Outflow Sync").
3. Enable **Google Sheets API** in "APIs & Services" > "Library."
4. Create a service account in "Credentials":
   - Select "Service Account," name it (e.g., "DamSyncService"), and create.
   - Download `credentials.json` from "Keys" tab (Add Key > JSON).
   - Place `credentials.json` in project root (excluded via `.gitignore`).
5. Share your Google Sheet with the service account’s email (e.g., `damsyncservice@yourproject.iam.gserviceaccount.com`) as "Editor."

### 3. Prepare the Excel Template
- Use a macro-enabled `.xlsm` Excel file. 
- Contact the project owner for the template’s structure if needed.

## Usage
1. Place `credentials.json` in the project root and prepare the Excel template.
2. Run:
   ```bash
   python sync_excel_gsheets.py
   ```
3. Enter the Excel file path when prompted.
4. The script fetches Google Sheet data, updates the Excel file, runs macros, and syncs outflow values back to the Google Sheet.

## Notes
- **Security**: `credentials.json` and `.xlsm` files are excluded via `.gitignore`.
- **Macros**: Enable macros in Excel (File > Options > Trust Center > Enable Macros).
- **Errors**: Check console for issues like invalid paths or API errors.
- **Time Zone**: Built for IST compatibility.

## License
MIT License (see `LICENSE` file).