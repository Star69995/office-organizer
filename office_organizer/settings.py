"""Tiny JSON settings file in %APPDATA%\\OfficeOrganizer."""

import json
import os
from pathlib import Path

DEFAULTS = {"updateMode": "auto"}  # auto = check + install in the background, manual = only on request
_VALID = {"updateMode": {"auto", "manual"}}


def data_dir() -> Path:
    base = os.environ.get("APPDATA") or str(Path.home())
    path = Path(base) / "OfficeOrganizer"
    path.mkdir(parents=True, exist_ok=True)
    return path


def load() -> dict:
    try:
        stored = json.loads((data_dir() / "settings.json").read_text(encoding="utf-8"))
    except (OSError, ValueError):
        stored = {}
    return {k: stored[k] if stored.get(k) in _VALID[k] else v for k, v in DEFAULTS.items()}


def save(settings: dict) -> None:
    (data_dir() / "settings.json").write_text(json.dumps(settings, indent=2), encoding="utf-8")
