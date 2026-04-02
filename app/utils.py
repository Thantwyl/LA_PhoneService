from datetime import datetime


def today_str() -> str:
    return datetime.now().strftime("%Y-%m-%d")


def generate_id(prefix: str, current_max_row: int) -> str:
    return f"{prefix}{current_max_row:04d}"