#!/usr/bin/env python3
"""Пересборка автономного exe и zip одной командой.

Что делает:
1. создаёт .venv и ставит PyMuPDF, openpyxl, PyInstaller (если их нет);
2. собирает DetailizationSummary.exe через PyInstaller (onedir, без консоли);
3. копирует сборку в dist/DetailizationSummary и кладёт туда README.txt;
4. упаковывает папку в dist/DetailizationSummary.zip.

Запуск: python build_exe.py
"""

from __future__ import annotations

import os
import shutil
import subprocess
import sys
import zipfile
from pathlib import Path

PROJECT_DIR = Path(__file__).resolve().parent
VENV_DIR = PROJECT_DIR / ".venv"
REQUIREMENTS = PROJECT_DIR / "requirements.txt"
APP_FILE = PROJECT_DIR / "app.py"
README_FILE = PROJECT_DIR / "README.txt"
BUILD_DIR = PROJECT_DIR / "build"
WORK_DIR = BUILD_DIR / "_work"
OUT_DIR_BUILD = BUILD_DIR / "_out"

DIST_DIR = PROJECT_DIR / "dist"
APP_NAME = "DetailizationSummary"
PACKAGE_DIR = DIST_DIR / APP_NAME
ZIP_FILE = DIST_DIR / f"{APP_NAME}.zip"
REQUIRED_MODULES = ("pymupdf", "openpyxl", "PyInstaller")


def log(message: str) -> None:
    print(message, flush=True)


def fail(message: str) -> None:
    print(f"Ошибка: {message}", file=sys.stderr, flush=True)
    sys.exit(1)


def venv_python() -> Path:
    if os.name == "nt":
        return VENV_DIR / "Scripts" / "python.exe"
    return VENV_DIR / "bin" / "python"


def modules_ready(python_exe: str | Path) -> bool:
    code = "import " + ", ".join(REQUIRED_MODULES)
    try:
        result = subprocess.run([str(python_exe), "-c", code], capture_output=True, timeout=120)
    except (OSError, subprocess.SubprocessError):
        return False
    return result.returncode == 0


def ensure_environment() -> Path:
    """Возвращает Python, в котором есть все зависимости для сборки."""
    python_exe = venv_python()
    if not python_exe.is_file():
        log("Создаю локальное окружение .venv…")
        result = subprocess.run([sys.executable, "-m", "venv", str(VENV_DIR)])
        if result.returncode != 0 or not python_exe.is_file():
            fail("не удалось создать окружение .venv.")
    if modules_ready(python_exe):
        return python_exe

    log("Устанавливаю зависимости (PyMuPDF, openpyxl, PyInstaller)…")
    result = subprocess.run(
        [
            str(python_exe),
            "-m",
            "pip",
            "install",
            "--disable-pip-version-check",
            "-r",
            str(REQUIREMENTS),
            "PyInstaller>=6.0",
        ]
    )
    if result.returncode != 0 or not modules_ready(python_exe):
        fail("не удалось установить зависимости. Проверьте доступ в интернет.")
    return python_exe


def run_pyinstaller(python_exe: Path, script: Path, name: str, console: bool) -> None:
    command = [
        str(python_exe),
        "-m",
        "PyInstaller",
        "--noconfirm",
        "--clean",
        "--onedir",
        "--console" if console else "--windowed",
        "--name",
        name,
        "--distpath",
        str(OUT_DIR_BUILD),
        "--workpath",
        str(WORK_DIR),
        "--specpath",
        str(BUILD_DIR),
        str(script),
    ]
    result = subprocess.run(command, cwd=str(PROJECT_DIR))
    if result.returncode != 0:
        fail(f"PyInstaller завершился с ошибкой для {name}.")


def copy_to_dist() -> None:
    if PACKAGE_DIR.exists():
        shutil.rmtree(PACKAGE_DIR)
    source = OUT_DIR_BUILD / APP_NAME
    shutil.copytree(source, PACKAGE_DIR)
    if README_FILE.is_file():
        shutil.copy2(README_FILE, PACKAGE_DIR / "README.txt")


def make_zip() -> None:
    if ZIP_FILE.exists():
        ZIP_FILE.unlink()
    internal = PACKAGE_DIR / "_internal"
    with zipfile.ZipFile(ZIP_FILE, "w", zipfile.ZIP_DEFLATED) as archive:
        for path in sorted(PACKAGE_DIR.rglob("*")):
            if not path.is_file():
                continue
            relative = path.relative_to(PACKAGE_DIR).as_posix()
            archive.write(path, f"{APP_NAME}/{relative}")
    size_mb = round(ZIP_FILE.stat().st_size / 1048576, 1)
    log(f"Архив: {ZIP_FILE} ({size_mb} МБ, подпапка _internal: {internal.is_dir()})")


def main() -> int:
    if sys.version_info < (3, 10):
        fail(f"нужен Python 3.10 или новее, найден {sys.version.split()[0]}.")
    if not APP_FILE.is_file():
        fail("не найден app.py.")

    python_exe = ensure_environment()

    log("Собираю автономный exe…")
    run_pyinstaller(python_exe, APP_FILE, APP_NAME, console=False)

    log("Копирую сборку в dist…")
    copy_to_dist()
    make_zip()

    log(f"Готово: {PACKAGE_DIR / (APP_NAME + '.exe')}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
