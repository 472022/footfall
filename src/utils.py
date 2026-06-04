"""Utility helpers for the Footfall Report Generator."""

import os
import json
from pathlib import Path


def get_app_data_dir() -> Path:
    """Return platform-appropriate app data directory."""
    if os.name == "nt":                                    # Windows
        base = Path(os.environ.get("APPDATA", Path.home()))
    else:                                                  # macOS / Linux
        base = Path.home() / ".config"
    app_dir = base / "FootfallReportGenerator"
    app_dir.mkdir(parents=True, exist_ok=True)
    return app_dir


def load_config(config_path: Path) -> dict:
    """Load JSON config; return empty dict if missing or corrupt."""
    try:
        if config_path.exists():
            with open(config_path, "r", encoding="utf-8") as f:
                return json.load(f)
    except Exception:
        pass
    return {}


def save_config(config_path: Path, data: dict) -> None:
    """Persist config as JSON."""
    try:
        with open(config_path, "w", encoding="utf-8") as f:
            json.dump(data, f, indent=2)
    except Exception:
        pass
