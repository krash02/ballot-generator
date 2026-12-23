# -*- coding: utf-8 -*-
"""Пересборка исполняемого файла программы."""
import shutil
import subprocess
import sys
from pathlib import Path

HERE = Path(__file__).resolve().parent


def main() -> int:
    subprocess.run([sys.executable, "-m", "pip", "install", "-r", str(HERE / "requirements.txt")], check=True, cwd=str(HERE))
    cmd = [
        sys.executable, "-m", "PyInstaller",
        "--noconfirm", "--clean", "--onefile", "--windowed",
        "--name", "Создание бюллетеней",
        "--collect-data", "docx",
        "--hidden-import", "win32com",
        "--hidden-import", "pythoncom",
        "create_ballots.py",
    ]
    subprocess.run(cmd, check=True, cwd=str(HERE))
    built = HERE / "dist" / "Создание бюллетеней.exe"
    shutil.copy2(built, HERE / "Создание бюллетеней.exe")
    print("Сборка завершена: Создание бюллетеней.exe")
    return 0


if __name__ == "__main__":
    sys.exit(main())
