"""Cross-platform configuration and Indian locale helpers."""

from __future__ import annotations

import json
import os
from dataclasses import asdict, dataclass
from pathlib import Path
from typing import Optional

from platformdirs import user_config_dir

APP_NAME = "MSMEBusinessTracker"
APP_AUTHOR = "MSMETracker"


def get_config_dir() -> Path:
    """Return platform-appropriate user configuration directory."""
    env_dir = os.environ.get("MSME_TRACKER_CONFIG_DIR")
    if env_dir:
        path = Path(env_dir)
    else:
        path = Path(user_config_dir(APP_NAME, APP_AUTHOR))
    path.mkdir(parents=True, exist_ok=True)
    return path


def get_config_file() -> Path:
    return get_config_dir() / "config.json"


def default_excel_path() -> Path:
    return Path.home() / "Documents" / "MSME_Master_Tracker.xlsx"


@dataclass
class AppConfig:
    excel_path: str = ""
    morning_check_time: str = "09:00"
    default_invoice_reminder_days: int = 15
    default_quote_reminder_days: int = 5
    default_payment_terms_days: int = 30
    last_check_timestamp: str = ""
    business_name: str = "My MSME Business"
    business_gstin: str = ""
    business_address: str = ""
    business_phone: str = ""
    business_email: str = ""

    def __post_init__(self) -> None:
        if not self.excel_path:
            self.excel_path = str(default_excel_path())

    @property
    def excel_file(self) -> Path:
        return Path(self.excel_path).expanduser()


def load_config(config_path: Optional[Path] = None) -> AppConfig:
    """Load configuration from JSON, returning defaults if missing/corrupt."""
    path = config_path or get_config_file()
    if not path.exists():
        cfg = AppConfig()
        save_config(cfg, path)
        return cfg
    try:
        data = json.loads(path.read_text(encoding="utf-8"))
        valid_fields = {f for f in AppConfig.__dataclass_fields__}
        filtered = {k: v for k, v in data.items() if k in valid_fields}
        return AppConfig(**filtered)
    except (json.JSONDecodeError, OSError, TypeError):
        return AppConfig()


def save_config(cfg: AppConfig, config_path: Optional[Path] = None) -> Path:
    """Persist configuration to JSON."""
    path = config_path or get_config_file()
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(json.dumps(asdict(cfg), indent=2), encoding="utf-8")
    return path


def format_inr(amount: float | int | None) -> str:
    """Format a numeric amount using the Indian numbering system (e.g., ₹1,25,000.00)."""
    if amount is None:
        amount = 0.0
    val = float(amount)
    negative = val < 0
    val = abs(val)
    whole_str, dec_str = f"{val:.2f}".split(".")
    if len(whole_str) > 3:
        last_three = whole_str[-3:]
        rest = whole_str[:-3]
        groups = []
        while len(rest) > 2:
            groups.append(rest[-2:])
            rest = rest[:-2]
        if rest:
            groups.append(rest)
        formatted_whole = ",".join(reversed(groups)) + "," + last_three
    else:
        formatted_whole = whole_str
    prefix = "-₹" if negative else "₹"
    return f"{prefix}{formatted_whole}.{dec_str}"
