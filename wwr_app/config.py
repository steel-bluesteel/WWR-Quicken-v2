"""
Path configuration for data folders.
Uses project root (parent of wwr_app package) for relative paths.
"""
from pathlib import Path
from typing import Union

# Project root: parent of wwr_app package
PROJECT_ROOT = Path(__file__).resolve().parent.parent

# Data folder names (relative to project root)
FOLDERS = {
    "template": "01 - Template",
    "quicken": "02 - Quicken Monthly Exports",
    "balances": "03 - Month-End Balances",
    "answer_key": "04 - Answer Key (Jenna Workpapers)",
    "mapping": "05 - Category Mapping",
}


def get_data_path(folder_key: str) -> Path:
    """Return path to a data folder."""
    return PROJECT_ROOT / FOLDERS.get(folder_key, folder_key)


def resolve_path(path: Union[str, Path]) -> Path:
    """Resolve path: if relative, treat as relative to project root."""
    p = Path(path)
    if not p.is_absolute():
        p = PROJECT_ROOT / p
    return p.expanduser().resolve()
