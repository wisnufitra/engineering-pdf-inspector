"""Resource and user-data path helpers (dev mode and PyInstaller aware)."""
from __future__ import annotations

import os
import sys
from pathlib import Path


def resource_path(relative: str) -> Path:
    """Absolute path to a bundled resource, in development or in a frozen exe."""
    base = getattr(sys, "_MEIPASS", None)
    if base is None:
        base = Path(__file__).resolve().parent.parent
    return Path(base) / relative


def user_data_dir() -> Path:
    """Per-user writable folder for settings (created on demand)."""
    root = os.environ.get("APPDATA") or os.path.join(Path.home(), ".config")
    path = Path(root) / "EngineeringDocumentInspector"
    path.mkdir(parents=True, exist_ok=True)
    return path
