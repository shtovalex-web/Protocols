# -*- coding: utf-8 -*-
"""Очистка персональных данных и рабочих БД из linux_port/app/ перед упаковкой/сборкой.

Не попадают в комплект: заполненный Data_base, before_edit, реестры, protocols.db, import/.
Data_base заменяется пустым шаблоном (только заголовки).
"""

from __future__ import annotations

import os
import stat
import sys
from pathlib import Path

from sync_util import rmtree_resilient

LINUX_PORT = Path(__file__).resolve().parent
PROJECT_ROOT = LINUX_PORT.parent
APP_DIR = LINUX_PORT / "app"


def _unlink_resilient(path: Path) -> None:
    """Удалить файл; на Windows снять read-only при PermissionError."""
    try:
        path.unlink()
    except PermissionError:
        os.chmod(path, stat.S_IWRITE)
        path.unlink()
    except FileNotFoundError:
        pass

# Разрешённые файлы в Формы/<версия>/ (остальное удаляется).
_FORMS_ALLOW = frozenset(
    {
        "Data_base.ods",
        "Data_base.xlsx",
        "Programs_base.ods",
        "Programs_base.xlsx",
        "Programs_base_OT.xlsx",
        "Programs_base_OT.ods",
        "default_protocol.odt",
        "default_protocol.docx",
        "default_protocol_tehnicheskiy.odt",
        "default_protocol_tehnicheskiy.docx",
        "Шаблон_Минтруд_XSD_УМН.xlsx",
        "Шаблон_Минтруд_XSD_УМН.ods",
        "README.md",
    }
)

_DROP_DIR_NAMES = frozenset(
    {
        "before_edit",
        "import",
        ".office_cache",
        "Protokol",
        "Mintrud",
        "__pycache__",
    }
)


def _ensure_project_paths() -> None:
    root_s, next_s = str(PROJECT_ROOT), str(PROJECT_ROOT / "ProtocolOHT_next")
    for p in (root_s, next_s):
        while p in sys.path:
            sys.path.remove(p)
    sys.path.insert(0, next_s)
    sys.path.insert(1, root_s)


def _write_empty_data_base(dest_xlsx: Path, dest_ods: Path | None = None) -> None:
    _ensure_project_paths()
    from employees_io import write_template_data_base_workbook

    dest_xlsx.parent.mkdir(parents=True, exist_ok=True)
    write_template_data_base_workbook(dest_xlsx)
    if dest_ods is None:
        return
    try:
        from bundle_integration import export_workbook_as_ods

        export_workbook_as_ods(dest_xlsx, dest_ods)
    except Exception:
        if dest_ods.is_file():
            try:
                dest_ods.unlink()
            except OSError:
                pass


def _should_drop_file(path: Path) -> bool:
    name = path.name
    low = name.lower()
    if name.startswith("~$"):
        return True
    if low.startswith("protocols.db"):
        return True
    if "реестр обученных" in low:
        return True
    return False


def sanitize_app_dir(app_dir: Path | None = None) -> list[str]:
    """Удалить ПДн/рабочие БД из app/; вернуть список действий."""
    app = Path(app_dir) if app_dir is not None else APP_DIR
    if not app.is_dir():
        return []
    actions: list[str] = []

    for drop in sorted(app.rglob("*"), key=lambda p: len(p.parts), reverse=True):
        if drop.is_dir() and drop.name in _DROP_DIR_NAMES:
            try:
                rmtree_resilient(drop)
                try:
                    actions.append(f"rmdir {drop.relative_to(app)}")
                except ValueError:
                    actions.append(f"rmdir {drop}")
            except OSError:
                pass

    for path in list(app.rglob("*")):
        if path.is_file() and _should_drop_file(path):
            try:
                rel = path.relative_to(app)
                _unlink_resilient(path)
                actions.append(f"rm {rel}")
            except OSError:
                pass

    forms_root = app / "ui_pyside6" / "Формы"
    if forms_root.is_dir():
        for version_dir in [p for p in forms_root.iterdir() if p.is_dir()]:
            for child in list(version_dir.iterdir()):
                if child.is_dir():
                    try:
                        rmtree_resilient(child)
                        actions.append(f"rmdir {child.relative_to(app)}")
                    except OSError:
                        pass
                    continue
                if child.name not in _FORMS_ALLOW:
                    try:
                        _unlink_resilient(child)
                        actions.append(f"rm {child.relative_to(app)}")
                    except OSError:
                        pass
            xlsx = version_dir / "Data_base.xlsx"
            ods = version_dir / "Data_base.ods"
            _write_empty_data_base(xlsx, ods)
            actions.append(f"empty Data_base → {version_dir.relative_to(app)}")

    bundle = app / "bundle"
    if bundle.is_dir() and (
        (bundle / "Data_base.xlsx").is_file() or (bundle / "Data_base.ods").is_file()
    ):
        _write_empty_data_base(bundle / "Data_base.xlsx", bundle / "Data_base.ods")
        actions.append("empty bundle/Data_base")

    for db_name in (
        "protocols.db",
        "protocols.db-journal",
        "protocols.db-wal",
        "protocols.db-shm",
    ):
        db = app / db_name
        if db.is_file():
            try:
                _unlink_resilient(db)
                actions.append(f"rm {db_name}")
            except OSError:
                pass

    return actions


def main() -> int:
    app = APP_DIR
    if len(sys.argv) > 1:
        app = Path(sys.argv[1])
    actions = sanitize_app_dir(app)
    print(f"sanitize_pdn: {app}")
    print(f"  действий: {len(actions)}")
    for line in actions[:50]:
        print(f"  - {line}")
    if len(actions) > 50:
        print(f"  … ещё {len(actions) - 50}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
