"""Small JSON settings store (theme, recent files, last folders)."""
from __future__ import annotations

import json
import os
from pathlib import Path
from typing import Any, Dict, List

from .paths import user_data_dir

MAX_RECENT = 6


class Settings:
    def __init__(self, path: Path | None = None):
        self.path = path or (user_data_dir() / "settings.json")
        self.data: Dict[str, Any] = {"appearance": "Light", "recent": []}
        self.load()

    def load(self) -> None:
        try:
            loaded = json.loads(self.path.read_text(encoding="utf-8"))
            if isinstance(loaded, dict):
                self.data.update(loaded)
        except (OSError, ValueError):
            pass

    def save(self) -> None:
        try:
            self.path.write_text(json.dumps(self.data, indent=2), encoding="utf-8")
        except OSError:
            pass

    @property
    def appearance(self) -> str:
        value = self.data.get("appearance", "Light")
        return value if value in ("Light", "Dark", "System") else "Light"

    @appearance.setter
    def appearance(self, value: str) -> None:
        self.data["appearance"] = value
        self.save()

    @property
    def recent(self) -> List[str]:
        return [p for p in self.data.get("recent", []) if isinstance(p, str)]

    def add_recent(self, path: str) -> None:
        path = os.path.abspath(path)
        items = [p for p in self.recent if p != path]
        self.data["recent"] = ([path] + items)[:MAX_RECENT]
        self.save()

    def prune_recent(self) -> List[str]:
        self.data["recent"] = [p for p in self.recent if os.path.exists(p)]
        self.save()
        return self.recent
