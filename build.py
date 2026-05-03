"""
Build script — PyArmor encrypt + PyInstaller one-file .exe.

Usage:
    python build.py          # full build (PyArmor + PyInstaller)
    python build.py --dev    # PyInstaller only, no encryption
"""

import shutil
import subprocess
import sys
from pathlib import Path

ROOT = Path(__file__).parent
DIST = ROOT / "dist"

APP_NAME = "买家秀评价转换工具"
ENTRY = "main.py"
ICON = "resource/ico_app.ico"

HIDDEN_IMPORTS = [
    # Project modules (PyArmor hides them from PyInstaller)
    "main_window", "processor", "paths",
    # PyArmor runtime
    "pyarmor_runtime_000000",
    # PySide6
    "PySide6", "PySide6.QtCore", "PySide6.QtGui", "PySide6.QtWidgets",
    # Data processing
    "openpyxl", "PIL", "PIL.Image",
    # XML parsing (openpyxl dependency, C-extension DLLs)
    "xml", "xml.etree", "xml.etree.ElementTree", "xml.parsers.expat",
    "pyexpat", "_elementtree",
    # Optional
    "rarfile",
]


def cleanup():
    for d in [DIST, ROOT / "build", ROOT / "__pycache__"]:
        shutil.rmtree(d, ignore_errors=True)


def build_pyinstaller(entry: str):
    """Run PyInstaller with explicit hidden imports."""
    template = ROOT / "evaluation_template.xlsx"
    icon = ROOT / ICON

    cmd = [
        sys.executable, "-m", "PyInstaller",
        "--onefile",
        "--noconsole",
        "--clean",
        "--noconfirm",
        f"--name={APP_NAME}",
        f"--icon={icon}",
        f"--distpath={DIST}",
        f"--workpath={ROOT / 'build'}",
        f"--specpath={ROOT / 'build'}",
        f"--add-data={template}{';'}.",
        f"--add-data={icon}{';'}resource",
    ]
    # pyexpat.pyd links to libexpat.dll — bundle it explicitly
    lib_bin = Path(sys.prefix) / "Library" / "bin"
    for dll in ("libexpat.dll",):
        p = lib_bin / dll
        if p.exists():
            cmd.append(f"--add-binary={p}{';'}.")
    for mod in HIDDEN_IMPORTS:
        cmd.append(f"--hidden-import={mod}")

    cmd.append(entry)
    print(f"\n[pyinstaller] {' '.join(cmd)}")
    subprocess.run(cmd, cwd=str(ROOT), check=True)


def build():
    dev = "--dev" in sys.argv
    cleanup()

    if dev:
        build_pyinstaller(ENTRY)
    else:
        # PyArmor encrypt then PyInstaller pack
        pyarmor = str(Path(sys.executable).parent / "Scripts" / "pyarmor.exe")
        obf_dir = ROOT / "dist_obf"
        shutil.rmtree(obf_dir, ignore_errors=True)

        subprocess.run([
            pyarmor, "gen",
            "--recursive",
            "--output", str(obf_dir),
            str(ROOT / ENTRY),
            str(ROOT / "main_window.py"),
            str(ROOT / "processor.py"),
            str(ROOT / "paths.py"),
        ], cwd=str(ROOT), check=True)

        build_pyinstaller(str(obf_dir / ENTRY))
        shutil.rmtree(obf_dir, ignore_errors=True)

    exe = DIST / f"{APP_NAME}.exe"
    if exe.exists():
        size_mb = exe.stat().st_size / (1024 * 1024)
        print(f"\n[build] OK → {exe} ({size_mb:.1f} MB)")
    else:
        print(f"\n[build] FAILED — exe not found at {exe}")
        sys.exit(1)


if __name__ == "__main__":
    build()
