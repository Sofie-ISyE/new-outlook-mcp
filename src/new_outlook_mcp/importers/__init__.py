"""Importer registry."""

from __future__ import annotations

from pathlib import Path

from .. import paths
from .base import Importer, ImportStats
from .hxstore import HxStoreImporter
from .ics_feed import IcsFeedImporter
from .legacy import LegacyImporter
from .owa import OwaImporter

IMPORTERS: dict[str, type[Importer]] = {
    "legacy": LegacyImporter,
    "hxstore": HxStoreImporter,
    "ics": IcsFeedImporter,
    "owa": OwaImporter,
}


def platform_sources() -> list[str]:
    """Sources that can exist on this machine: Outlook for Mac's on macOS, New Outlook for Windows' on Windows."""
    import sys

    if sys.platform == "win32":
        return ["owa", "ics"]
    return ["legacy", "hxstore", "ics"]


def default_source_path(name: str) -> Path:
    if name == "legacy":
        return paths.legacy_data_dir()
    if name == "hxstore":
        return paths.hxstore_path()
    if name == "owa":
        return paths.owa_dir()
    if name == "ics":
        from ..config import config_path

        return config_path()
    raise KeyError(name)


def make_importer(name: str, source_path: Path | None = None, **options) -> Importer:
    cls = IMPORTERS[name]
    return cls(source_path or default_source_path(name), **options)


__all__ = ["IMPORTERS", "Importer", "ImportStats", "make_importer", "default_source_path", "platform_sources"]
