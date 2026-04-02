from pathlib import Path

BASE_DIR = Path(__file__).resolve().parent.parent
DATA_DIR = BASE_DIR / "data"

STORE_FILE = DATA_DIR / "products.xlsx"
REPAIR_FILE = DATA_DIR / "repair.xlsx"
USAGE_FILE = DATA_DIR / "profit_record.xlsx"
MASTER_FILE = DATA_DIR / "master.xlsx"

BG_COLOR = "#0f0f0f"
CARD_COLOR = "#161616"
TEXT_COLOR = "#ffffff"
ACCENT_YELLOW = "#facc15"
ACCENT_YELLOW_DARK = "#eab308"
BORDER_COLOR = "#2a2a2a"
TREE_BG = "#111111"
TREE_FIELD_BG = "#1a1a1a"