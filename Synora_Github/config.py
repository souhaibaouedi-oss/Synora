from __future__ import annotations

import os
import sys
from pathlib import Path


def _application_root() -> Path:
    if getattr(sys, "frozen", False):
        return Path(sys.executable).resolve().parent
    return Path(__file__).resolve().parent


APP_ROOT = _application_root()


def _runtime_root() -> Path:
    override = os.environ.get("SYNORA_DATA_DIR")
    if override:
        return Path(override).expanduser().resolve()
    if getattr(sys, "frozen", False):
        local_app_data = os.environ.get("LOCALAPPDATA")
        if local_app_data:
            return Path(local_app_data) / "Synora"
    return APP_ROOT


RUNTIME_ROOT = _runtime_root()
DATA_DIR = RUNTIME_ROOT / "data"
CACHE_DIR = DATA_DIR / "cache"
TEMP_DIR = DATA_DIR / "temp"
LOG_DIR = DATA_DIR / "logs"
EXPORTS_DIR = RUNTIME_ROOT / "exports"


def resource_path(relative: str) -> Path:
    base = getattr(sys, "_MEIPASS", None)
    if base:
        return Path(base) / relative
    return APP_ROOT / relative


GNOME_FRONTEND_DIR = resource_path("frontend_gnome")
ASSETS_DIR = resource_path("assets")

for directory in (DATA_DIR, CACHE_DIR, TEMP_DIR, LOG_DIR, EXPORTS_DIR):
    directory.mkdir(parents=True, exist_ok=True)
