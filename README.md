# LA_Phone_service

> Small local desktop app for managing phone repair jobs, stock items and simple weekly reports.

## Contents
- `main.py` — application entry (Tkinter GUI)
- `app/` — application modules (`config.py`, `excel_service.py`, `report_service.py`, `ui.py`, `models.py`, `utils.py`)
- `data/` — runtime data folder (contains `master.xlsx`)

## Requirements
- Python 3.10+ on Windows
- Uses `tkinter` (bundled with Python on Windows) and `openpyxl` for Excel I/O.

Recommended build tools (only if you plan to create a Windows executable):
- `pyinstaller` and `pyinstaller-hooks-contrib`

## Setup (development/run from source)
1. Clone or copy the repository to the target machine.
2. Create and activate a virtual environment (PowerShell example):

```powershell
python -m venv venv
& .\venv\Scripts\Activate.ps1
```

3. Install required packages:

```powershell
pip install -r requirements.txt
# or at minimum:
pip install openpyxl
```

4. Run the app:

```powershell
python main.py
```

The app will create `data/master.xlsx` automatically if missing.

## Weekly Report (UI behavior)
- Open the "Weekly Report" tab.
- Optionally enter `Start Date` and `End Date` in `YYYY-MM-DD` format and click `Generate Weekly Summary`.
- The app writes a new sheet into `data/master.xlsx` named `WeeklyReport_<YYYYMMDD>_<YYYYMMDD>` containing the summary, detailed repairs and usage rows, and a `Total Combined Profit` row.
- The GUI shows only a compact summary (repairs count and items-used). Detailed numbers including separate repair/usage profit and combined profit are saved in the Excel sheet for admin review.

## Packaging as a Windows executable (PyInstaller)
1. Install PyInstaller in the same venv:

```powershell
pip install pyinstaller pyinstaller-hooks-contrib
```

2. Important: the app reads `data/` at runtime. When bundled, PyInstaller extracts files to a temporary folder — add the `data` folder to the bundle and make the app resilient to `sys._MEIPASS` (see next snippet).

3. Recommended PyInstaller commands (run from project root while venv is active):

-- For testing (one-dir):
```powershell
pyinstaller --noconfirm --onedir --windowed --name "PhoneRepair" --icon "assets\app.ico" --add-data "data;data" main.py
```

-- For single EXE (onefile):
```powershell
pyinstaller --noconfirm --onefile --windowed --name "PhoneRepair" --icon "assets\app.ico" --add-data "data;data" main.py
```

Notes:
- Build the EXE on Windows for Windows targets.
- `--add-data "data;data"` packages the `data/` folder so `master.xlsx` is available inside the bundle.
- `--windowed` suppresses the console for GUI apps.

## Config tweak for bundled app
If you plan to bundle with PyInstaller, update `app/config.py` so `DATA_DIR` points to the extracted bundle path at runtime:

```python
import sys
from pathlib import Path

if getattr(sys, 'frozen', False):
    BASE_DIR = Path(sys._MEIPASS)
else:
    BASE_DIR = Path(__file__).resolve().parent.parent

DATA_DIR = BASE_DIR / 'data'
MASTER_FILE = DATA_DIR / 'master.xlsx'
```