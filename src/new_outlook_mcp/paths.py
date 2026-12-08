"""Default locations. Every path can be overridden by an environment variable."""

from __future__ import annotations

import os
import sys
from pathlib import Path

APP_NAME = "new-outlook-mcp"


def _env_path(var: str, default: Path) -> Path:
    value = os.environ.get(var)
    return Path(value).expanduser() if value else default


def _discover_profile_dir() -> Path:
    """Locate the active Outlook profile directory.

    New Outlook names it 'Main Profile' on most installs, but some installs (the MacBook's
    16.109.x and the Mac mini's 16.115) use 'Main Identity'. Prefer an explicit env override;
    otherwise scan the Profiles folder for the subdirectory that actually holds HxStore.hxd, so
    sync and the watcher target the real store instead of a hardcoded name.
    """
    base = Path.home() / "Library/Group Containers/UBF8T346G9.Office/Outlook/Outlook 15 Profiles"
    for name in ("Main Profile", "Main Identity"):
        cand = base / name
        if (cand / "HxStore.hxd").is_file():
            return cand
    try:
        for cand in sorted(base.iterdir()):
            if cand.is_dir() and (cand / "HxStore.hxd").is_file():
                return cand
    except OSError:
        pass
    return base / "Main Profile"


def profile_dir() -> Path:
    """Outlook profile directory (holds Data/ and HxStore.hxd)."""
    return _env_path("OUTLOOK_PROFILE_DIR", _discover_profile_dir())


def legacy_data_dir() -> Path:
    """Legacy Outlook 'Data' folder (Outlook.sqlite, Messages/, Message Sources/ ...)."""
    return _env_path("OUTLOOK_LEGACY_DATA_DIR", profile_dir() / "Data")


def hxstore_path() -> Path:
    return _env_path("OUTLOOK_HXSTORE_PATH", profile_dir() / "HxStore.hxd")


def _local_appdata() -> Path:
    value = os.environ.get("LOCALAPPDATA")
    return Path(value) if value else Path.home() / "AppData" / "Local"


def owa_dir() -> Path:
    """New Outlook for Windows' data folder (holds EBWebView/<profile>/IndexedDB)."""
    return _env_path("OUTLOOK_OWA_DIR", _local_appdata() / "Microsoft" / "Olk")


def app_dir() -> Path:
    if sys.platform == "win32":
        default = _local_appdata() / APP_NAME
    else:
        default = Path.home() / "Library/Application Support" / APP_NAME
    return _env_path("NEW_OUTLOOK_HOME", default)


def db_path() -> Path:
    return _env_path("NEW_OUTLOOK_DB", app_dir() / "archive.db")


def snapshots_dir() -> Path:
    return app_dir() / "snapshots"


def log_dir() -> Path:
    if sys.platform == "win32":
        default = _local_appdata() / APP_NAME / "logs"
    else:
        default = Path.home() / "Library/Logs" / APP_NAME
    return _env_path("NEW_OUTLOOK_LOG_DIR", default)
