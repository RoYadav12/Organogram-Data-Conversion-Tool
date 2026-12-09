"""
Makes the two engine packages importable however the project was copied
(Codespaces, Streamlit Cloud, a flat GitHub upload ...):

  organogram/   the Separator engine   (pipeline.py, structure.py, config.py ...)
  departments/  the Department Mapper  (classifier.py, excel_io.py ...)

Import this module once, first thing, from every page:   import _bootstrap  # noqa: F401
"""
from __future__ import annotations

import sys
import types
from pathlib import Path

import streamlit as st

APP_DIR = Path(__file__).resolve().parent
if str(APP_DIR) not in sys.path:
    sys.path.insert(0, str(APP_DIR))

_SKIP = {".git", "node_modules", ".venv", "__pycache__"}


def _find_pkg_dir(base: Path, name: str, required: tuple[str, ...]) -> Path | None:
    """Folder holding the package modules: <name>/ (any letter case, nested one level) or the app folder itself (flat upload)."""
    def has(d: Path) -> bool:
        return all((d / f).exists() for f in required)

    try:
        subdirs = [d for d in base.iterdir() if d.is_dir() and d.name not in _SKIP]
    except OSError:
        subdirs = []
    for d in subdirs:
        if d.name.lower() == name and has(d):
            return d
    for d in subdirs:
        if has(d):
            return d
        try:
            nested = [x for x in d.iterdir() if x.is_dir() and x.name not in _SKIP]
        except OSError:
            nested = []
        for d2 in nested:
            if has(d2):
                return d2
    return base if has(base) else None


def _register(name: str, folder: Path) -> None:
    """Folder renamed, flat upload or missing __init__.py: register it under the package name."""
    if not (folder.name == name and (folder / "__init__.py").exists()):
        pkg = types.ModuleType(name)
        pkg.__path__ = [str(folder)]
        sys.modules[name] = pkg


_PACKAGES = {
    "organogram": ("pipeline.py", "structure.py", "config.py"),
    "departments": ("classifier.py", "excel_io.py"),
}
for _name, _required in _PACKAGES.items():
    _folder = _find_pkg_dir(APP_DIR, _name, _required)
    if _folder is None:
        listing = sorted(p.name + ("/" if p.is_dir() else "") for p in APP_DIR.iterdir() if not p.name.startswith("."))
        st.error(
            f"The `{_name}` files are missing, so the tool cannot start.\n\n"
            f"Looked in: `{APP_DIR}`\n\n"
            f"Files found there: `{', '.join(listing) or '(nothing)'}`\n\n"
            f"Fix: upload/commit the COMPLETE project - the `{_name}` folder (with {', '.join('`%s`' % f for f in _required)} ...), "
            "the `samples` folder and `requirements.txt` - next to `app.py`, then restart.")
        st.stop()
    _register(_name, _folder)
