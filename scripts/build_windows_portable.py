#!/usr/bin/env python3
"""Build a self-contained portable Windows ZIP bundle with embedded Python 3.12."""

from __future__ import annotations

import argparse
from pathlib import Path
import shutil
import subprocess
import sys
import tempfile
from urllib.request import urlretrieve
import zipfile


ROOT_DIR = Path(__file__).resolve().parents[1]
DEFAULT_PYTHON_VERSION = "3.12.10"
DEFAULT_BUNDLE_NAME = "EIS-Parser"
DEFAULT_ZIP_NAME = "EIS-Parser-Windows.zip"

INCLUDE_DIRS = (
    "web_app",
    "script_kontracts",
    "script_zakupki",
    "script_weekly_report",
    "templates",
    "certs",
)

INCLUDE_FILES = (
    "main.py",
    "requirements.txt",
)

EMPTY_RUNTIME_DIRS = (
    "input",
    "output",
    "runs",
)

EXCLUDED_DIR_NAMES = {
    "__pycache__",
    ".pytest_cache",
    ".mypy_cache",
}

EXCLUDED_FILE_SUFFIXES = {
    ".pyc",
    ".pyo",
}

EXCLUDED_FILE_NAMES = {
    ".DS_Store",
    "Thumbs.db",
}

LOCAL_LAUNCHER_BAT = (
    "@echo off\r\n"
    'pushd "%~dp0"\r\n'
    'if not exist "python\\python.exe" (\r\n'
    "    echo.\r\n"
    "    echo [ERROR] File python\\python.exe not found in: %CD%\r\n"
    "    echo Please EXTRACT the ZIP archive to a folder first - do not run from inside ZIP!\r\n"
    "    echo.\r\n"
    "    pause\r\n"
    "    popd\r\n"
    "    exit /b 1\r\n"
    ")\r\n"
    'set "PYTHONUTF8=1"\r\n'
    'set "PYTHONIOENCODING=utf-8"\r\n'
    '"python\\python.exe" -m web_app.server --host 127.0.0.1 --port 8000 --open\r\n'
    "if errorlevel 1 (\r\n"
    "    echo.\r\n"
    "    pause\r\n"
    ")\r\n"
    "popd\r\n"
)

LAN_LAUNCHER_BAT = (
    "@echo off\r\n"
    'pushd "%~dp0"\r\n'
    'if not exist "python\\python.exe" (\r\n'
    "    echo.\r\n"
    "    echo [ERROR] File python\\python.exe not found in: %CD%\r\n"
    "    echo Please EXTRACT the ZIP archive to a folder first - do not run from inside ZIP!\r\n"
    "    echo.\r\n"
    "    pause\r\n"
    "    popd\r\n"
    "    exit /b 1\r\n"
    ")\r\n"
    'set "PYTHONUTF8=1"\r\n'
    'set "PYTHONIOENCODING=utf-8"\r\n'
    '"python\\python.exe" -m web_app.server --host 0.0.0.0 --port 8000 --open\r\n'
    "if errorlevel 1 (\r\n"
    "    echo.\r\n"
    "    pause\r\n"
    ")\r\n"
    "popd\r\n"
)

README_TXT = (
    "\ufeff"
    "Парсер ЕИС — портативная версия для Windows (установка Python не требуется)\r\n"
    "==========================================================================\r\n"
    "\r\n"
    "Как запустить:\r\n"
    "1. Распакуйте этот архив в любую папку (например, на Рабочий стол или в Документы).\r\n"
    "   Важно: не запускайте файлы прямо изнутри открытого ZIP-архива!\r\n"
    "2. Откройте папку EIS-Parser и дважды нажмите на файл «Запуск.bat».\r\n"
    "3. Через пару секунд автоматически откроется сайт в браузере.\r\n"
    "4. Пока вы работаете с сайтом, не закрывайте чёрное консольное окно (его можно свернуть).\r\n"
    "5. Чтобы остановить программу, просто закройте чёрное окно.\r\n"
    "\r\n"
    "Дополнительно:\r\n"
    "- Если нужно открыть доступ коллегам по локальной сети с одного ПК,\r\n"
    "  запускайте «Запуск_для_сети.bat» (в консоли появится адрес http://192.168.x.x:8000).\r\n"
    "- Если случайно закрыли вкладку браузера — просто снова нажмите «Запуск.bat»,\r\n"
    "  сайт откроется повторно.\r\n"
)


def embed_python_url(version: str) -> str:
    return f"https://www.python.org/ftp/python/{version}/python-{version}-embed-amd64.zip"


def configure_pth_file(python_dir: Path) -> Path:
    """Enable site-packages and parent project root in Windows embeddable Python ._pth file."""
    pth_files = sorted(python_dir.glob("python*._pth"))
    if not pth_files:
        raise FileNotFoundError(f"Не найден файл python*._pth в {python_dir}")

    pth_path = pth_files[0]
    zip_entries = [p.name for p in sorted(python_dir.glob("python*.zip"))]
    lines = list(zip_entries) + [
        ".",
        "..",
        r"Lib\site-packages",
        "import site",
    ]
    pth_path.write_text("\r\n".join(lines) + "\r\n", encoding="ascii")
    return pth_path


def copy_project_tree(source_root: Path, bundle_dir: Path) -> None:
    """Copy application source, templates, and certs into bundle_dir."""
    for rel_dir in INCLUDE_DIRS:
        src_dir = source_root / rel_dir
        if not src_dir.is_dir():
            raise FileNotFoundError(f"Обязательная папка не найдена: {src_dir}")
        dst_dir = bundle_dir / rel_dir
        for item in src_dir.rglob("*"):
            rel = item.relative_to(src_dir)
            if any(part in EXCLUDED_DIR_NAMES for part in rel.parts):
                continue
            if item.name in EXCLUDED_FILE_NAMES or item.name.startswith("~$"):
                continue
            if item.is_file() and item.suffix.lower() in EXCLUDED_FILE_SUFFIXES:
                continue
            target = dst_dir / rel
            if item.is_dir():
                target.mkdir(parents=True, exist_ok=True)
            else:
                target.parent.mkdir(parents=True, exist_ok=True)
                shutil.copy2(item, target)

    for rel_file in INCLUDE_FILES:
        src_file = source_root / rel_file
        if not src_file.is_file():
            raise FileNotFoundError(f"Обязательный файл не найден: {src_file}")
        shutil.copy2(src_file, bundle_dir / rel_file)

    for runtime_dir in EMPTY_RUNTIME_DIRS:
        target_dir = bundle_dir / runtime_dir
        target_dir.mkdir(parents=True, exist_ok=True)
        (target_dir / ".gitkeep").write_text("", encoding="utf-8")


def write_launchers(bundle_dir: Path) -> None:
    (bundle_dir / "Start.bat").write_bytes(LOCAL_LAUNCHER_BAT.encode("ascii"))
    (bundle_dir / "Запуск.bat").write_bytes(LOCAL_LAUNCHER_BAT.encode("ascii"))
    (bundle_dir / "Запуск_для_сети.bat").write_bytes(LAN_LAUNCHER_BAT.encode("ascii"))
    (bundle_dir / "ИНСТРУКЦИЯ.txt").write_bytes(README_TXT.encode("utf-8"))


def install_requirements_to_target(
    requirements_path: Path,
    site_packages_dir: Path,
    python_version: str,
) -> None:
    """Install win_amd64 binary wheels from requirements.txt into embedded site-packages."""
    site_packages_dir.mkdir(parents=True, exist_ok=True)
    major_minor = ".".join(python_version.split(".")[:2])
    cmd = [
        sys.executable,
        "-m",
        "pip",
        "install",
        "--no-cache-dir",
        "--no-compile",
        "--upgrade",
        "--target",
        str(site_packages_dir),
        "--platform",
        "win_amd64",
        "--python-version",
        major_minor,
        "--implementation",
        "cp",
        "--only-binary=:all:",
        "-r",
        str(requirements_path),
    ]
    print(f"Installing Windows wheels ({major_minor} win_amd64) into {site_packages_dir}...")
    subprocess.run(cmd, check=True)

    # Trim pip metadata / __pycache__ to keep ZIP compact
    for cache_dir in list(site_packages_dir.rglob("__pycache__")):
        shutil.rmtree(cache_dir, ignore_errors=True)


def pack_zip(bundle_dir: Path, output_zip: Path) -> None:
    output_zip.parent.mkdir(parents=True, exist_ok=True)
    tmp_zip = output_zip.with_name(f".{output_zip.name}.tmp")
    if tmp_zip.exists():
        tmp_zip.unlink()

    base_parent = bundle_dir.parent
    try:
        with zipfile.ZipFile(tmp_zip, "w", compression=zipfile.ZIP_DEFLATED, compresslevel=6) as archive:
            for path in sorted(bundle_dir.rglob("*")):
                if path.is_dir():
                    continue
                arcname = path.relative_to(base_parent).as_posix()
                archive.write(path, arcname=arcname)

        with zipfile.ZipFile(tmp_zip, "r") as check_archive:
            corrupt_member = check_archive.testzip()
            if corrupt_member is not None:
                raise zipfile.BadZipFile(f"Повреждённый файл внутри архива: {corrupt_member}")

        tmp_zip.replace(output_zip)
    except Exception:
        if tmp_zip.exists():
            try:
                tmp_zip.unlink()
            except OSError:
                pass
        raise


def build_portable_zip(
    output_zip: Path,
    python_version: str = DEFAULT_PYTHON_VERSION,
    python_zip_path: Path | None = None,
    skip_pip: bool = False,
    source_root: Path = ROOT_DIR,
) -> Path:
    with tempfile.TemporaryDirectory(prefix="eis_portable_build_") as tmp:
        tmp_dir = Path(tmp)
        bundle_dir = tmp_dir / DEFAULT_BUNDLE_NAME
        python_dir = bundle_dir / "python"
        bundle_dir.mkdir(parents=True, exist_ok=True)
        python_dir.mkdir(parents=True, exist_ok=True)

        if python_zip_path is None:
            url = embed_python_url(python_version)
            downloaded = tmp_dir / f"python-{python_version}-embed-amd64.zip"
            print(f"Downloading {url}...")
            urlretrieve(url, downloaded)
            python_zip_path = downloaded

        with zipfile.ZipFile(python_zip_path, "r") as embed_zip:
            embed_zip.extractall(python_dir)

        configure_pth_file(python_dir)

        if not skip_pip:
            install_requirements_to_target(
                source_root / "requirements.txt",
                python_dir / "Lib" / "site-packages",
                python_version=python_version,
            )

        copy_project_tree(source_root, bundle_dir)
        write_launchers(bundle_dir)
        pack_zip(bundle_dir, output_zip)

    size_mb = output_zip.stat().st_size / (1024 * 1024)
    print(f"Built portable Windows bundle: {output_zip} ({size_mb:.1f} MB)")
    return output_zip


def parse_args(argv=None):
    parser = argparse.ArgumentParser(description="Сборка портативного ZIP-архива для Windows")
    parser.add_argument(
        "--output",
        default=str(ROOT_DIR / "dist" / DEFAULT_ZIP_NAME),
        help="путь к итоговому ZIP-файлу",
    )
    parser.add_argument(
        "--python-version",
        default=DEFAULT_PYTHON_VERSION,
        help=f"версия Windows Embeddable Python (по умолчанию {DEFAULT_PYTHON_VERSION})",
    )
    parser.add_argument(
        "--python-zip",
        default=None,
        help="путь к уже скачанному python-*-embed-amd64.zip (необязательно)",
    )
    return parser.parse_args(argv)


def main(argv=None):
    args = parse_args(argv)
    build_portable_zip(
        output_zip=Path(args.output).resolve(),
        python_version=args.python_version,
        python_zip_path=Path(args.python_zip).resolve() if args.python_zip else None,
    )


if __name__ == "__main__":
    main()
