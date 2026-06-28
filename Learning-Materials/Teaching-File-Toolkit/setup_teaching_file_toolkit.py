"""教學檔案處理工具包安裝與驗證工具。

用法：
    python setup_teaching_file_toolkit.py verify
    python setup_teaching_file_toolkit.py install
    python setup_teaching_file_toolkit.py check-system
"""

from __future__ import annotations

import argparse
import importlib
import platform
import shutil
import subprocess
import sys
from pathlib import Path


PACKAGE_IMPORTS = {
    "python-docx": "docx",
    "docxcompose": "docxcompose",
    "openpyxl": "openpyxl",
    "xlsxwriter": "xlsxwriter",
    "pandas": "pandas",
    "python-pptx": "pptx",
    "pypdf": "pypdf",
    "PyMuPDF": "fitz",
    "pdfplumber": "pdfplumber",
    "pdf2image": "pdf2image",
    "reportlab": "reportlab",
    "fpdf2": "fpdf",
    "pillow": "PIL",
    "matplotlib": "matplotlib",
    "qrcode": "qrcode",
    "markitdown": "markitdown",
    "ocrmypdf": "ocrmypdf",
    "docx2pdf": "docx2pdf",
}

WINDOWS_PACKAGE_IMPORTS = {
    "pywin32": "win32com.client",
}

SYSTEM_DEPENDENCIES = {
    "Tesseract OCR": ["tesseract"],
    "Poppler": ["pdftoppm", "pdfinfo"],
    "ffmpeg": ["ffmpeg"],
}

WINDOWS_SYSTEM_DEPENDENCIES = {
    "Microsoft Word": ["winword"],
    "Microsoft PowerPoint": ["powerpnt"],
}


def requirements_path() -> Path:
    return Path(__file__).with_name("requirements.txt")


def install_core_packages() -> None:
    """安裝核心 pip 套件。"""
    command = [sys.executable, "-m", "pip", "install", "-r", str(requirements_path())]
    subprocess.check_call(command)


def validate_imports() -> dict[str, str]:
    """回傳無法 import 的套件與錯誤訊息；空 dict 代表全部成功。"""
    targets = dict(PACKAGE_IMPORTS)
    if platform.system() == "Windows":
        targets.update(WINDOWS_PACKAGE_IMPORTS)

    failures: dict[str, str] = {}
    for package_name, import_name in targets.items():
        try:
            importlib.import_module(import_name)
        except Exception as exc:  # noqa: BLE001 - 驗證工具需回報所有 import 失敗原因。
            failures[package_name] = f"{type(exc).__name__}: {exc}"
    return failures


def check_system_dependencies() -> dict[str, list[str]]:
    """檢查 PATH 上可找到的系統工具。"""
    dependencies = dict(SYSTEM_DEPENDENCIES)
    if platform.system() == "Windows":
        dependencies.update(WINDOWS_SYSTEM_DEPENDENCIES)

    found: dict[str, list[str]] = {}
    for dependency, commands in dependencies.items():
        found[dependency] = [command for command in commands if shutil.which(command)]
    return found


def print_import_report() -> int:
    failures = validate_imports()
    if not failures:
        print("全部核心 Python 套件匯入成功")
        return 0

    print("以下 Python 套件匯入失敗：")
    for package_name, reason in failures.items():
        print(f"- {package_name}: {reason}")
    return 1


def print_system_report() -> int:
    results = check_system_dependencies()
    missing = []
    for dependency, commands in results.items():
        if commands:
            print(f"{dependency}: 已找到 ({', '.join(commands)})")
        else:
            print(f"{dependency}: 未在 PATH 找到")
            missing.append(dependency)
    return 1 if missing else 0


def main() -> int:
    parser = argparse.ArgumentParser(description="教學檔案處理工具包安裝與驗證")
    parser.add_argument(
        "command",
        choices=["install", "verify", "check-system"],
        help="install 安裝核心套件；verify 驗證 import；check-system 檢查外部工具。",
    )
    args = parser.parse_args()

    if args.command == "install":
        install_core_packages()
        return print_import_report()
    if args.command == "verify":
        return print_import_report()
    if args.command == "check-system":
        return print_system_report()
    return 2


if __name__ == "__main__":
    raise SystemExit(main())
