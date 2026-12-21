#!/usr/bin/env python3
"""Запуск приложения «Итоговая стоимость филиалов» на Python.

Шаги:
1. проверяет Python и модуль tkinter;
2. создаёт локальное окружение .venv и ставит зависимости (один раз);
3. запускает app.py.

Запуск: python run.py
"""

from __future__ import annotations

import os
import subprocess
import sys
from pathlib import Path

PROJECT_DIR = Path(__file__).resolve().parent
VENV_DIR = PROJECT_DIR / ".venv"
REQUIREMENTS = PROJECT_DIR / "requirements.txt"
APP_FILE = PROJECT_DIR / "app.py"
REQUIRED_MODULES = ("pymupdf", "openpyxl")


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
        result = subprocess.run(
            [str(python_exe), "-c", code], capture_output=True, timeout=120
        )
    except (OSError, subprocess.SubprocessError):
        return False
    return result.returncode == 0


def create_venv() -> Path:
    log("Создаю локальное окружение .venv…")
    result = subprocess.run([sys.executable, "-m", "venv", str(VENV_DIR)])
    if result.returncode != 0 or not venv_python().is_file():
        fail("не удалось создать окружение .venv.")
    return venv_python()


def install_requirements(python_exe: Path) -> None:
    log("Устанавливаю зависимости (PyMuPDF, openpyxl)…")
    result = subprocess.run(
        [
            str(python_exe),
            "-m",
            "pip",
            "install",
            "--disable-pip-version-check",
            "-r",
            str(REQUIREMENTS),
        ]
    )
    if result.returncode != 0:
        fail("не удалось установить зависимости. Проверьте доступ в интернет.")


def main() -> int:
    if sys.version_info < (3, 10):
        fail(f"нужен Python 3.10 или новее, найден {sys.version.split()[0]}.")

    try:
        import tkinter  # noqa: F401
    except ImportError:
        fail("в Python нет модуля tkinter. Установите Python с сайта python.org.")

    python_exe = venv_python()

    if python_exe.is_file() and modules_ready(python_exe):
        log("Зависимости уже установлены.")
    elif python_exe.is_file():
        install_requirements(python_exe)
    else:
        try:
            python_exe = create_venv()
            install_requirements(python_exe)
        except SystemExit:
            if modules_ready(sys.executable):
                log("Использую системный Python.")
                python_exe = Path(sys.executable)
            else:
                raise

    log("Запускаю приложение…")
    try:
        result = subprocess.run([str(python_exe), str(APP_FILE)], cwd=str(PROJECT_DIR))
    except KeyboardInterrupt:
        log("Запуск прерван пользователем.")
        return 130
    return result.returncode


if __name__ == "__main__":
    sys.exit(main())
