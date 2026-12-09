# -*- coding: utf-8 -*-
"""Смена APP_PACKAGE_VERSION + каталог ui_pyside6/Формы/<новая_версия>/.

Примеры:
  py -3 tools/bump_qt_forms_version.py 0.3.0-mvp
  py -3 tools/bump_qt_forms_version.py 0.3.0-mvp --from 0.2.0-mvp
  py -3 tools/bump_qt_forms_version.py --ensure   # только создать Формы/<текущая>/
"""

from __future__ import annotations

import argparse
import re
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
INIT_PY = ROOT / "ui_pyside6" / "app" / "__init__.py"


def _read_version() -> str:
    text = INIT_PY.read_text(encoding="utf-8")
    m = re.search(
        r'^APP_PACKAGE_VERSION\s*=\s*["\']([^"\']+)["\']',
        text,
        re.M,
    )
    if not m:
        raise SystemExit(f"Не найден APP_PACKAGE_VERSION в {INIT_PY}")
    return m.group(1)


def _write_version(new_version: str) -> None:
    text = INIT_PY.read_text(encoding="utf-8")
    updated, n = re.subn(
        r'^(APP_PACKAGE_VERSION\s*=\s*)["\'][^"\']+["\']',
        rf'\1"{new_version}"',
        text,
        count=1,
        flags=re.M,
    )
    if n != 1:
        raise SystemExit("Не удалось заменить APP_PACKAGE_VERSION")
    INIT_PY.write_text(updated, encoding="utf-8")


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(
        description="Bump Qt package version and seed Формы/<version>/"
    )
    parser.add_argument(
        "version",
        nargs="?",
        help="Новая версия (например 0.3.0-mvp). Без аргумента — только --ensure.",
    )
    parser.add_argument(
        "--from",
        dest="source_version",
        default=None,
        help="Исходный подкаталог Формы/ для копирования",
    )
    parser.add_argument(
        "--ensure",
        action="store_true",
        help="Только создать Формы/<текущая или указанная>/ без правки __init__.py",
    )
    args = parser.parse_args(argv)

    sys.path.insert(0, str(ROOT))
    from ui_pyside6.app.services.forms_catalog import (  # noqa: WPS433
        ensure_bundled_forms_version,
        forms_root,
    )

    if args.ensure and not args.version:
        ver = _read_version()
        path = ensure_bundled_forms_version(ver, source_version=args.source_version)
        print(f"OK Формы/{ver} → {path}")
        return 0

    if not args.version:
        parser.error("Укажите version или --ensure")

    new_ver = args.version.strip()
    old_ver = _read_version()
    if not args.ensure:
        if new_ver == old_ver:
            print(f"Версия уже {new_ver}, создаю/проверяю каталог Формы…")
        else:
            _write_version(new_ver)
            print(f"APP_PACKAGE_VERSION: {old_ver} → {new_ver}")

    src = args.source_version or (old_ver if old_ver != new_ver else None)
    path = ensure_bundled_forms_version(
        new_ver,
        forms_root_path=forms_root(),
        source_version=src,
    )
    print(f"OK Формы/{new_ver} → {path}")
    print("Дальше: проверьте ODS/ODT в новом каталоге, затем verify_project.py")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
