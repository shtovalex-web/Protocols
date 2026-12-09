# -*- coding: utf-8 -*-
"""Скачать wheels для офлайн-сборки на Linux (x86_64, CPython 3.11).

  py -3 tools/download_linux_wheels.py
  py -3 tools/download_linux_wheels.py -o linux_port/vendor/wheels

Затем: python tools/pack_linux_build.py --zip
На Linux: ./install_deps.sh  (подхватит vendor/wheels без PyPI)
"""

from __future__ import annotations

import argparse
import shutil
import subprocess
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
DEFAULT_OUT = ROOT / "linux_port" / "vendor" / "wheels"

# Pure / any — ставятся с любой ОС; бинарные — только manylinux.
PURE_PACKAGES = (
    "openpyxl",
    "python-docx",
    "fpdf",
    "pymorphy3",
    "pymorphy3-dicts-ru",
    "pymorphy2",
    "pymorphy2-dicts-ru",
    "et-xmlfile",
    "typing_extensions",
    "setuptools",
    "packaging",
    "altgraph",
    "pefile",
    "pyinstaller-hooks-contrib",
    "dawg2-python",
    "dawg-python",
    "docopt",
    "pywin32-ctypes",
)

# Бинарники под Linux (не win_amd64!)
LINUX_BINARY_PACKAGES = (
    "lxml",
    "pyinstaller",
    "ruff",
)

# Qt onedir: только Essentials (Widgets) + shiboken6.
# Полный PySide6 тянет Addons (~160 МБ) — для ProtocolOOT не нужны.
# Платформа Qt: manylinux_2_28 (manylinux2014 у PySide6 нет).
LINUX_QT_PACKAGES = (
    "PySide6_Essentials",
    "shiboken6",
)
LINUX_QT_PLATFORM = "manylinux_2_28_x86_64"


def _run(cmd: list[str]) -> int:
    print(" ", " ".join(cmd))
    return subprocess.run(cmd, cwd=str(ROOT)).returncode


def _purge_non_linux(out: Path) -> int:
    removed = 0
    for path in list(out.iterdir()):
        name = path.name.lower()
        # Только теги платформы в имени колеса (не pywin32_ctypes и т.п.)
        if "-win_amd64" in name or name.endswith("-win32.whl") or "-win32-" in name or "-macosx" in name:
            path.unlink()
            removed += 1
    return removed


def download_wheels(out: Path, *, py_tag: str, platform: str) -> int:
    if out.exists():
        shutil.rmtree(out)
    out.mkdir(parents=True)

    # --no-deps: иначе pip тянет win_amd64 lxml/pywin32 как зависимости python-docx/docx2pdf
    rc1 = _run(
        [
            sys.executable,
            "-m",
            "pip",
            "download",
            "-d",
            str(out),
            "--no-deps",
            *PURE_PACKAGES,
        ]
    )
    rc2 = _run(
        [
            sys.executable,
            "-m",
            "pip",
            "download",
            "-d",
            str(out),
            "--python-version",
            py_tag,
            "--platform",
            platform,
            "--implementation",
            "cp",
            "--abi",
            f"cp{py_tag}",
            "--only-binary=:all:",
            *LINUX_BINARY_PACKAGES,
        ]
    )
    # Qt: отдельный platform (manylinux_2_28); --no-deps — без Addons
    qt_platform = LINUX_QT_PLATFORM
    rc3 = _run(
        [
            sys.executable,
            "-m",
            "pip",
            "download",
            "-d",
            str(out),
            "--python-version",
            py_tag,
            "--platform",
            qt_platform,
            "--implementation",
            "cp",
            "--abi",
            f"cp{py_tag}",
            "--only-binary=:all:",
            "--no-deps",
            *LINUX_QT_PACKAGES,
        ]
    )
    removed = _purge_non_linux(out)
    if removed:
        print(f"Удалено не-Linux колёс: {removed}")

    wheels = list(out.glob("*.whl")) + list(out.glob("*.tar.gz"))
    print(f"Файлов в {out}: {len(wheels)}")
    names = " ".join(p.name.lower() for p in wheels)
    missing = [
        n
        for n in (
            "pyinstaller",
            "openpyxl",
            "lxml",
            "python_docx",
            "pyside6_essentials",
            "shiboken6",
        )
        if n not in names
    ]
    if missing:
        print("Не хватает:", ", ".join(missing), file=sys.stderr)
        return 1
    return 0 if rc1 == 0 and rc2 == 0 and rc3 == 0 else 1


def main() -> int:
    parser = argparse.ArgumentParser(description="Скачать Linux wheels для ProtocolOOT")
    parser.add_argument("-o", "--output", type=Path, default=DEFAULT_OUT)
    parser.add_argument(
        "--python-version",
        default="311",
        help="Метка CPython без точки, напр. 311 (как на ALT/host)",
    )
    parser.add_argument(
        "--platform",
        default="manylinux2014_x86_64",
        help="Тег платформы pip",
    )
    args = parser.parse_args()
    return download_wheels(
        args.output.resolve(),
        py_tag=args.python_version,
        platform=args.platform,
    )


if __name__ == "__main__":
    raise SystemExit(main())
