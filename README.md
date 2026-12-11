# LedgerFlow

**Offline Windows Desktop Automation for Indian GST GSTR-1 PDF-to-Excel Compilation**

LedgerFlow extracts outward supply financial summary records (**B2B Table 4A** and **B2C Table 7**) and Page 1 taxpayer metadata from Indian GST **GSTR-1 PDF** returns and safely appends them into consolidated **Excel (`.xlsx`)** workbooks.

Built with Python 3.11, Tkinter (`ttk`), PyMuPDF (`fitz`), `openpyxl`, and `sqlite3`. Runs **100% offline** with no external network requests or cloud uploads.

---

## Key Features

1. **Deterministic PDF Extraction & Validation**
   - Extracts and validates the 15-character **GSTIN** from Page 1 using format rules, valid state codes, and Mod-36 checksum verification.
   - Layout-aware extraction of **Legal name**, **Financial year**, and **Tax period** from Page 1 with ambiguity and empty-field checks.
   - Accurately captures **Table 4A** (B2B Regular) `Total` row (`Description = "4A"`) and **Table 7** (B2C Others) `Total` row (`Description = "7"`), including across page boundaries.
   - Parses Indian comma-formatted currency (`5,36,224.87`, `21,848.26`, `0.00`) into two-decimal numeric Excel cells.
   - Rejects scanned/image-only PDFs, empty files, corrupted PDFs, and ambiguous tables with clear file-specific error messages.

2. **9-Column Canonical Excel Schema & Safe Appending**
   - Canonical column order:
     `GSTIN | Legal name | Financial year | Tax period | Description | Value | Integrated Tax | Central Tax | State/UT Tax`
   - Detects file locks before editing (e.g., if the workbook is open in Microsoft Excel).
   - **Auto-mapped Sheets**: Discovers headers via controlled alias matching without disturbing unrelated user columns.
   - **Empty Sheets**: Generates styled 9-column headers in Row 1 and writes from Row 2.
   - **Legacy 6-Column Migration**: Detects older 6-column sheets and offers non-destructive migration options (*Extend Right*, *Upgrade to Canonical*, or *Manual Column Mapping*).
   - **Backup + Atomic Replace**: Creates a timestamped backup before every edit, writes to a temporary file, reopens and verifies every written cell, and atomically replaces the target workbook.

3. **Persistent SQLite Duplicate Protection & Crash Recovery**
   - Fingerprints every PDF with **SHA-256** and records import history in `%LOCALAPPDATA%\GST_PDF_Excel\history.db`.
   - Blocks exact duplicate re-imports into the same workbook and flags duplicate files selected within the same batch.
   - Warns when importing a previously processed PDF into a different workbook.
   - Tracks in-flight batches to detect incomplete runs on startup.

---

## Quick Start (For End Users on Windows)

### Option 1: Download Prebuilt Release (No Python Required)
1. Go to the **[Releases](../../releases)** page of this repository.
2. Download the latest Windows installer (`LedgerFlow_Setup_v*.exe`) or portable archive (`LedgerFlow-Windows-Portable.zip`).
3. Run the installer (per-user install, no administrator privileges required) or extract the ZIP and double-click `LedgerFlow.exe`.

### Option 2: One-Click Launch from Source (`run.bat`)
1. Install **Python 3.11+** for Windows (check **"Add Python to PATH"** during installation).
2. Download this repository (Code → Download ZIP, or `git clone`).
3. Double-click **`run.bat`** in the project folder.  
   It automatically creates `.venv`, installs dependencies from `requirements.txt`, and launches LedgerFlow.

---

## Developer Setup (Manual)

### Prerequisites
- Windows 10 / Windows 11 (64-bit)
- Python 3.11 or higher (standard CPython with Tkinter)

### Setup & Run
```powershell
git clone https://github.com/<your-username>/LedgerFlow.git
cd LedgerFlow

python -m venv .venv
.\.venv\Scripts\Activate.ps1
pip install -r requirements.txt

python main.py
```

---

## User Guide

1. **Select Destination Excel Workbook**
   - Click **Browse Workbook...** and choose your `.xlsx` file, then select the target worksheet.
   - If the sheet uses the legacy 6-column format, LedgerFlow prompts you to migrate safely (*Extend Right*, *Upgrade to Canonical*, or *Manual Mapping*) after creating a backup.
2. **Select Source GSTR-1 PDFs**
   - Click **Select PDFs...** to add one or multiple `.pdf` return files.
3. **Extract & Validate**
   - Click **Extract & Validate PDFs**.
   - Review the 9-column preview table and status badges. Double-click any row to toggle its inclusion (`YES` / `NO`).
4. **Confirm and Append to Excel**
   - Click **Confirm and Append to Excel** and confirm the summary prompt.
   - LedgerFlow creates a timestamped backup, writes and verifies the new rows, and displays the backup location on completion.

---

## Running Automated Tests

```powershell
.\.venv\Scripts\pytest.exe -v
```

> **Note:** Real client PDF fixtures in `tests/fixtures/*.pdf` are excluded from version control via `.gitignore` for privacy. When absent, those fixture-specific tests skip automatically while all synthetic extraction, Excel schema/writer, GSTIN checksum, duplicate detection, recovery, and GUI tests run normally.

---

## Building the Windows Executable & Installer

### Build Standalone Executable (PyInstaller)
```powershell
.\.venv\Scripts\pyinstaller.exe --noconfirm GST_PDF_Excel.spec
```
Output is generated in `dist\LedgerFlow\LedgerFlow.exe`.

### Build Windows Installer (Inno Setup 6)
After running PyInstaller, compile `installer\GST_PDF_Excel.iss` with Inno Setup 6 (`iscc`):
```powershell
iscc installer\GST_PDF_Excel.iss
```
The installer is generated at `dist\installer\LedgerFlow_Setup_v1.1.0.exe`.

---

## Project Structure

```text
LedgerFlow/
├── main.py                      # Application entry point
├── run.bat                      # One-click Windows launcher
├── requirements.txt             # Python dependencies
├── GST_PDF_Excel.spec           # PyInstaller build specification
├── app/
│   ├── config.py                # Canonical columns, aliases, version
│   ├── models.py                # Dataclasses for records & results
│   ├── gui/                     # Tkinter windows, preview table, dialogs
│   ├── repositories/            # SQLite import history & pending transactions
│   ├── services/                # PDF extractor, GSTIN validator, Excel I/O, duplicates
│   └── utils/                   # Hashing, logging, Windows paths
├── assets/                      # Application icons
├── installer/                   # Inno Setup 6 script
└── tests/                       # Automated pytest suite
```

---

## Data Safety & Local Storage

- **SQLite History Database**: `%LOCALAPPDATA%\GST_PDF_Excel\history.db`
- **Application Logs**: `%LOCALAPPDATA%\GST_PDF_Excel\logs\app.log`
- **Workbook Backups**: `<workbook_name>_backup_YYYYMMDD_HHMMSS.xlsx` in the workbook's folder
- **Offline Privacy**: Zero telemetry or external connections.
