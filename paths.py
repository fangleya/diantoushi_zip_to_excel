"""Path resolution for both dev and PyInstaller one-file environments."""

import sys
from pathlib import Path


def base_dir() -> Path:
    """Root directory where bundled resources live.

    Dev:   project root (parent of this file)
    Frozen: sys._MEIPASS (temp dir PyInstaller extracts --add-data into)
    """
    if getattr(sys, "frozen", False):
        return Path(sys._MEIPASS)  # type: ignore[attr-defined]
    return Path(__file__).parent


def template_path() -> Path:
    return base_dir() / "evaluation_template.xlsx"


def icon_path() -> Path:
    return base_dir() / "resource" / "ico_app.ico"
