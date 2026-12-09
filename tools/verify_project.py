# -*- coding: utf-8 -*-
"""
Проверка после правок и запуск приложения.

  python tools/verify_project.py              — ruff + импорты + тесты + запуск main.py
  python tools/verify_project.py --no-launch — без окна (CI, быстрая проверка)
  python tools/verify_project.py --no-linux-sync — без обновления linux_port/app
  python tools/verify_project.py --no-tracking-update — не трогать ui_pyside6/docs/TRACKING.md

После успешного ruff/импортов/тестов статусы TRACKING.md обновляются по артефактам
(см. ui_pyside6/tracking_criteria.py). Устаревший алиас: --gui.

Рекомендуется: pip install ruff (см. requirements-build.txt).
"""

from __future__ import annotations

import os
import subprocess
import sys
from pathlib import Path


def _configure_stdio_utf8() -> None:
    """CI Windows (cp1252) иначе падает на кириллице в print (UnicodeEncodeError)."""
    for stream in (sys.stdout, sys.stderr):
        reconfigure = getattr(stream, "reconfigure", None)
        if callable(reconfigure):
            try:
                reconfigure(encoding="utf-8", errors="replace")
            except Exception:
                pass


def _ensure_ci_dev_deps() -> None:
    """На GitHub Actions поставить ruff/PySide6 из requirements-dev.txt при отсутствии."""
    if os.environ.get("GITHUB_ACTIONS", "").lower() != "true":
        return
    try:
        import PySide6  # noqa: F401
    except ImportError:
        req = ROOT / "requirements-dev.txt"
        if req.is_file():
            print("CI: pip install -r requirements-dev.txt …")
            subprocess.run(
                [sys.executable, "-m", "pip", "install", "-r", str(req)],
                cwd=ROOT,
                check=False,
            )


_configure_stdio_utf8()

ROOT = Path(__file__).resolve().parent.parent
_NEXT = ROOT / "ProtocolOHT_next"
_LINUX_PORT = ROOT / "linux_port"


def run_ruff() -> None:
    r = subprocess.run(
        [sys.executable, "-m", "ruff", "check", "."],
        cwd=ROOT,
        capture_output=True,
        text=True,
    )
    if r.returncode == 0:
        print("ruff check: OK")
        return
    err = f"{r.stderr or ''}{r.stdout or ''}"
    if "No module named" in err and "ruff" in err:
        print("ruff не установлен — пропуск (pip install ruff)")
        return
    if r.stdout:
        print(r.stdout, end="")
    if r.stderr:
        print(r.stderr, end="", file=sys.stderr)
    raise SystemExit(r.returncode)


def smoke_imports() -> None:
    """Те же пути, что в main.py — без создания окна tkinter."""
    for _p in (str(ROOT), str(_NEXT)):
        while _p in sys.path:
            sys.path.remove(_p)
    sys.path.insert(0, str(_NEXT))
    sys.path.insert(1, str(ROOT))

    import commission_admin  # noqa: F401
    import employees_io  # noqa: F401
    import protocol_db  # noqa: F401
    from protocol_docx import build_filled_protocol_document  # noqa: F401
    from protocol_ui import ProtocolApp  # noqa: F401

    print("Импорты (commission_admin, employees_io, protocol_db, protocol_docx, protocol_ui): OK")


def launch_app() -> None:
    subprocess.Popen(
        [sys.executable, str(ROOT / "main.py")],
        cwd=ROOT,
        close_fds=True,
    )
    print("Запущен отдельный процесс main.py — проверьте окно приложения.")


def run_unit_tests() -> None:
    r = subprocess.run(
        [sys.executable, "-m", "unittest", "discover", "-s", "tests", "-v"],
        cwd=ROOT,
    )
    if r.returncode != 0:
        raise SystemExit(r.returncode)
    print("unittest (tests/): OK")


def update_pyside6_tracking_after_verify() -> None:
    """Синхронизировать статусы миграции Qt с артефактами репозитория."""
    if str(ROOT) not in sys.path:
        sys.path.insert(0, str(ROOT))
    from ui_pyside6.tracking_update import update_tracking_after_verify  # noqa: PLC0415

    result = update_tracking_after_verify(ROOT)
    if result.skipped_reason:
        print(f"TRACKING: {result.skipped_reason}")
        return
    if not result.changed:
        print("TRACKING: статусы без изменений")
        return
    for item_id, (old, new) in sorted(result.updates.items()):
        print(f"TRACKING: {item_id} {old} → {new}")
    print(f"TRACKING: обновлён {result.path}")


def sync_linux_after_verify(*, pack: bool = True) -> None:
    """Обновить linux_port/app/ и комплект ProtocolOOT_linux_build/ при изменённых источниках."""
    sync_dir = ROOT / "tools"
    if str(sync_dir) not in sys.path:
        sys.path.insert(0, str(sync_dir))
    if str(_LINUX_PORT) not in sys.path:
        sys.path.insert(0, str(_LINUX_PORT))

    from sync_linux_local import (  # noqa: PLC0415
        _git_unstaged_and_staged_paths,
        needs_linux_sync,
        sync_linux_local,
    )

    paths = _git_unstaged_and_staged_paths()
    if not needs_linux_sync(paths):
        print("Linux sync: пропуск (источники приложения не менялись)")
        return
    if sync_linux_local(pack=pack, quiet=False) != 0:
        raise SystemExit(1)


def main() -> int:
    argv = list(sys.argv[1:])
    no_launch = False
    no_linux_sync = False
    linux_prepare_only = False
    no_tracking_update = False
    for flag in ("--no-launch", "-n"):
        while flag in argv:
            argv.remove(flag)
            no_launch = True
    for flag in ("--no-linux-sync",):
        while flag in argv:
            argv.remove(flag)
            no_linux_sync = True
    for flag in ("--linux-prepare-only",):
        while flag in argv:
            argv.remove(flag)
            linux_prepare_only = True
    for flag in ("--no-tracking-update",):
        while flag in argv:
            argv.remove(flag)
            no_tracking_update = True
    for legacy in ("--gui",):
        while legacy in argv:
            argv.remove(legacy)
    if argv:
        print("Неизвестные аргументы:", argv, file=sys.stderr)
        return 2

    if os.environ.get("GITHUB_ACTIONS", "").lower() == "true":
        # В Actions нет смысла синкать linux_port/ и писать TRACKING в рабочую копию job.
        no_linux_sync = True
        no_tracking_update = True
        _ensure_ci_dev_deps()

    run_ruff()
    smoke_imports()
    run_unit_tests()
    if not no_tracking_update:
        update_pyside6_tracking_after_verify()
    if not no_linux_sync:
        sync_linux_after_verify(pack=not linux_prepare_only)
    if not no_launch:
        launch_app()
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
