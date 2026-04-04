import sys
import shutil
import os
from pathlib import Path

# Application name used for external data folder
APP_NAME = "LA_Service"

# Determine a writable external data folder next to the exe (when frozen)
# or next to the project root when running from source.
if getattr(sys, "frozen", False):
	exe_dir = Path(sys.executable).resolve().parent
else:
	exe_dir = Path(__file__).resolve().parent.parent

DATA_DIR = exe_dir / "data"
DATA_DIR.mkdir(parents=True, exist_ok=True)

# Paths for files used by the app
STORE_FILE = DATA_DIR / "products.xlsx"
REPAIR_FILE = DATA_DIR / "repair.xlsx"
USAGE_FILE = DATA_DIR / "profit_record.xlsx"
MASTER_FILE = DATA_DIR / "master.xlsx"

# If the app was bundled and a bundled template exists, copy it into the
# external data folder on first run so the app has a writable master.xlsx.
if getattr(sys, "frozen", False):
	try:
		bundle_master = Path(sys._MEIPASS) / "data" / "master.xlsx"
		if bundle_master.exists() and not MASTER_FILE.exists():
			shutil.copy(bundle_master, MASTER_FILE)
	except Exception:
		pass

BG_COLOR = "#0f0f0f"
CARD_COLOR = "#161616"
TEXT_COLOR = "#ffffff"
ACCENT_YELLOW = "#facc15"
ACCENT_YELLOW_DARK = "#eab308"
BORDER_COLOR = "#2a2a2a"
TREE_BG = "#111111"
TREE_FIELD_BG = "#1a1a1a"