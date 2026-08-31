"""Persistent user settings and the recent-files list."""
from __future__ import annotations

import os

from PySide6.QtCore import QSettings

ORG = "Papyra"
APP = "Papyra"
MAX_RECENT = 15


def store() -> QSettings:
    return QSettings(ORG, APP)


def get(key, default=None):
    v = store().value(key, default)
    if isinstance(default, bool):
        if isinstance(v, str):
            return v.lower() in ("1", "true", "yes")
        return bool(v)
    if isinstance(default, int) and v is not None:
        try:
            return int(v)
        except (TypeError, ValueError):
            return default
    return v


def put(key, value):
    store().setValue(key, value)


def recent_files() -> list[str]:
    s = store()
    files = s.value("recentFiles", []) or []
    if isinstance(files, str):
        files = [files]
    return [f for f in files if os.path.exists(f)]


def push_recent(path: str):
    if not path:
        return
    path = os.path.abspath(path)
    files = [f for f in recent_files() if os.path.normcase(f) != os.path.normcase(path)]
    files.insert(0, path)
    store().setValue("recentFiles", files[:MAX_RECENT])


def clear_recent():
    store().setValue("recentFiles", [])
