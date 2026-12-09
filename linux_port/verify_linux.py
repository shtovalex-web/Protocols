# -*- coding: utf-8 -*-
"""
Проверка Linux-копии (linux_port/app/).

  python linux_port/verify_linux.py              — ruff + импорты + запуск
  python linux_port/verify_linux.py --no-launch — только ruff и импорты

Канон 1.6+: Qt (main_qt.py / ui_pyside6). tk protocol_ui не требуется в комплекте.
"""

from __future__ import annotations

import subprocess
import sys
from pathlib import Path

LINUX_PORT = Path(__file__).resolve().parent
APP = LINUX_PORT / "app"
_NEXT = APP / "ProtocolOHT_next"


def run_ruff() -> None:
    from ruff_linux import run_ruff_on_app

    r = run_ruff_on_app(linux_port=LINUX_PORT, app_dir=APP, cwd=LINUX_PORT, capture=True)
    if r.returncode == 0:
        print("ruff check (app/): OK")
        return
    err = f"{r.stderr or ''}{r.stdout or ''}"
    if "No module named" in err and "ruff" in err:
        print("ruff не установлен — пропуск")
        return
    if r.stdout:
        print(r.stdout, end="")
    if r.stderr:
        print(r.stderr, end="", file=sys.stderr)
    raise SystemExit(r.returncode)


def smoke_imports() -> None:
    if not APP.is_dir():
        raise SystemExit(f"Нет каталога {APP} — выполните: python linux_port/prepare.py")

    for _p in (str(APP), str(_NEXT)):
        while _p in sys.path:
            sys.path.remove(_p)
    sys.path.insert(0, str(_NEXT))
    sys.path.insert(1, str(APP))

    import bundle_integration  # noqa: F401
    import commission_admin  # noqa: F401
    import employees_io  # noqa: F401
    import protocol_db  # noqa: F401
    from protocol_docx import build_filled_protocol_document  # noqa: F401
    from protocol_output import _libreoffice_executable, cyrillic_ttf_candidates  # noqa: F401

    qt_ok = False
    if (APP / "main_qt.py").is_file() and (APP / "ui_pyside6").is_dir():
        import PySide6  # noqa: F401
        from ui_pyside6.app.mvp_controller import ProtocolMvpController  # noqa: F401
        from ui_pyside6.app.services.forms_catalog import FormsCatalog  # noqa: F401

        qt_ok = True

    # tk protocol_ui тянет archive/ — в Linux-комплекте его нет; не требуем
    print("Импорты Linux-копии: OK")
    print(f"  Qt (main_qt/ui_pyside6): {'да' if qt_ok else 'нет'}")
    print(
        f"  LibreOffice в PATH: {_libreoffice_executable() or 'не найден (нормально на Windows)'}"
    )
    if not qt_ok and not (APP / "main.py").is_file():
        raise SystemExit("Нет ни main_qt.py/ui_pyside6, ни main.py в app/")


def launch_app() -> None:
    entry = APP / "main_qt.py"
    if not entry.is_file():
        entry = APP / "main.py"
    if not entry.is_file():
        raise SystemExit(f"Нет точки входа в {APP}")
    subprocess.run([sys.executable, str(entry)], cwd=str(APP), check=False)


def main() -> int:
    no_launch = "--no-launch" in sys.argv
    run_ruff()
    smoke_imports()
    if no_launch:
        print("verify_linux: OK (--no-launch)")
        return 0
    print(f"Запуск {(APP / 'main_qt.py').name if (APP / 'main_qt.py').is_file() else 'main.py'}...")
    launch_app()
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
