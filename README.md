# LA Service — Phone Repair Desktop App

Simple offline Windows application for small phone-repair shops. It manages inventory, records multi-item repairs, and saves weekly summaries in a single Excel workbook (`data/master.xlsx`).

---

## What you will receive

- A folder named `LA Service` containing:
  - `LA Service.exe` — the application executable
  - `data/master.xlsx` — the Excel file where the app stores all records

Use this package if the client does not want to install Python.

---

## System requirements

- Windows 10 or later
- No Python installation required when using the EXE package

---

## Recommended (non-technical client) — run the EXE

1. Copy the `LA Service` folder to a writable location on the laptop (for example, the Desktop or Documents). Do NOT put it in `C:\Program Files`.
2. Open the `LA Service` folder and double-click `LA Service.exe` to start the application.
3. On first run the app will read or create `LA Service/data/master.xlsx` and will store all future data there.
4. To pin the app to the taskbar: run the EXE, right-click its taskbar icon and choose "Pin to taskbar". If the taskbar shows an old icon, right-click that old icon and choose "Unpin from taskbar" first.

One-line PowerShell to copy a delivered package to Desktop and run it (replace the source path):

```powershell
New-Item -ItemType Directory -Path "$env:USERPROFILE\Desktop\LA Service" -Force
Copy-Item -Path "C:\Path\To\Delivered\LA Service\*" -Destination "$env:USERPROFILE\Desktop\LA Service" -Recurse -Force
Start-Process "$env:USERPROFILE\Desktop\LA Service\LA Service.exe"
```

---

## If the client will clone the repository (requires Python)

Prerequisites on the laptop:

- Windows 10 or later
- Python 3.10+ (available as `python` or `py`)
- Git (or download the ZIP from GitHub and extract)

Step-by-step (PowerShell):

1) Clone the repo (replace `<REPO_URL>`):

```powershell
git clone <REPO_URL>
cd Phone_repair_system
```

2) Create and activate a virtual environment, install dependencies, and run:

```powershell
python -m venv venv
& .\venv\Scripts\Activate.ps1
pip install -r requirements.txt
python main.py
```

One-line copy-paste (PowerShell) — clone, venv, install and run (replace `<REPO_URL>`):

```powershell
git clone <REPO_URL>; cd Phone_repair_system; python -m venv venv; & .\venv\Scripts\Activate.ps1; pip install -r requirements.txt; python main.py
```

Notes:

- Run PowerShell as a normal user (no admin required).
- If `python` is not recognized, try `py` (e.g. `py -3 -m venv venv`).

---

## Updating the app

- To update, close the app, replace `LA Service.exe` inside the same folder with a new build, and restart. The `data/master.xlsx` file will keep your existing records.

---

## Backups

- Periodically copy `LA Service/data/master.xlsx` to another folder or external drive as a backup.

---

