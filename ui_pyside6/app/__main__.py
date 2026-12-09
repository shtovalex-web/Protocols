# -*- coding: utf-8 -*-
"""Запуск Qt MVP: py -3 -m ui_pyside6.app / main_qt.py"""

from __future__ import annotations

import os
import sys
import traceback
from datetime import date
from pathlib import Path

from ui_pyside6.bootstrap_paths import setup_project_paths

setup_project_paths()


def _default_date_ru() -> str:
    today = date.today()
    return today.strftime("%d.%m.%Y")


def _prepare_qt_platform() -> None:
    """Тесты ставят QT_QPA_PLATFORM=offscreen — для GUI это нужно сбросить."""
    if os.environ.get("PROTOCOL_QT_OFFSCREEN", "").strip() in {"1", "true", "yes"}:
        os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")
        return
    plat = (os.environ.get("QT_QPA_PLATFORM") or "").strip().lower()
    if plat in {"offscreen", "minimal", "null"}:
        os.environ.pop("QT_QPA_PLATFORM", None)

    # PyInstaller onedir (Linux): плагины platforms/styles рядом с бинарником
    if getattr(sys, "frozen", False):
        exe_dir = Path(sys.executable).resolve().parent
        candidates = [
            exe_dir / "_internal" / "PySide6" / "plugins",
            exe_dir / "PySide6" / "plugins",
        ]
        meipass = getattr(sys, "_MEIPASS", None)
        if meipass:
            candidates.insert(0, Path(meipass) / "PySide6" / "plugins")
        for plugins in candidates:
            if (plugins / "platforms").is_dir():
                os.environ.setdefault("QT_PLUGIN_PATH", str(plugins))
                break


def _launch_error_log_path() -> Path:
    try:
        from app_paths import application_user_dir

        return application_user_dir() / "qt_launch_error.log"
    except Exception:
        root = Path(__file__).resolve().parents[2]
        return root / "qt_launch_error.log"


def _write_launch_error(exc: BaseException | None = None) -> Path:
    path = _launch_error_log_path()
    text = traceback.format_exc() if exc is None else (
        "".join(traceback.format_exception(type(exc), exc, exc.__traceback__))
    )
    try:
        path.write_text(text, encoding="utf-8")
    except OSError:
        pass
    return path


def _load_employees_safe(settings=None):
    from employees_io import EmployeeExcelError, remap_qt_bundled_forms_path
    from ui_pyside6.app.services.employees_service import EmployeesService
    from ui_pyside6.app.services.forms_catalog import FormsCatalog, FormsCatalogError

    try:
        override = ""
        if settings is not None:
            override = settings.get_employees_workbook_override()
        if override:
            path = remap_qt_bundled_forms_path(Path(override))
            return EmployeesService(path).load()
        catalog = FormsCatalog.for_user_workdir()
        svc = EmployeesService.from_forms_catalog(catalog)
        return svc.load()
    except (FormsCatalogError, EmployeeExcelError, OSError, FileNotFoundError):
        return []


def main() -> int:
    _prepare_qt_platform()
    print("ProtocolOOT — Qt MVP (вертикальный срез фазы 3)")
    try:
        from PySide6.QtWidgets import QApplication, QMessageBox

        from ui_pyside6.app.window_sizing import apply_high_dpi_rounding_policy

        apply_high_dpi_rounding_policy()
    except ImportError:
        print(
            "PySide6 не установлен. Для прототипа:\n"
            "  py -3 -m pip install PySide6\n"
            "Продакшен пока: py -3 main.py (tkinter)."
        )
        return 1

    try:
        from protocol_errors import append_error_journal, install_app_error_logging
        from ui_pyside6.app import APP_PACKAGE_VERSION
        from ui_pyside6.app.app_icon import apply_app_icon
        from ui_pyside6.app.mvp_controller import ProtocolMvpController
        from ui_pyside6.app.services.forms_catalog import FormsCatalog
        from ui_pyside6.app.services.journal_service import JournalService
        from ui_pyside6.app.services.protocol_build_service import ProtocolBuildService
        from ui_pyside6.app.services.settings_service import SettingsService
        from ui_pyside6.app.services.trained_registry_service import TrainedRegistryService
        from ui_pyside6.app.theme import apply_theme_for_scheme
        from ui_pyside6.app.windows.main_window import MainWindow

        # Журнал: необработанные исключения → protocol_errors_journal.txt (без tk)
        install_app_error_logging(hook_tk_messagebox=False)

        # Как в main.py (tk): схема SQLite до SettingsService (иначе будет только app_settings)
        from protocol_db import init_db
        from protocol_paths import ensure_user_output_dirs

        ensure_user_output_dirs()
        init_db()

        app = QApplication(sys.argv)
        settings = SettingsService()
        apply_theme_for_scheme(app, settings.get_ui_color_scheme())
        # Значок в заголовке и на панели задач — тот же icon.ico, что у .exe
        apply_app_icon(app)

        forms = FormsCatalog.for_user_workdir()
        employees = _load_employees_safe(settings)
        ctrl = ProtocolMvpController(
            employees=employees,
            build_service=ProtocolBuildService.from_forms_catalog(forms),
            journal_service=JournalService(),
            trained_registry_service=TrainedRegistryService(settings),
        )
        ctrl.set_date(_default_date_ru())
        ctrl.set_program_keys(["B"])

        win = MainWindow(controller=ctrl, settings_service=settings)
        win.setWindowTitle(f"ProtocolOOT — Qt {APP_PACKAGE_VERSION}")
        apply_app_icon(app, win)
        from ui_pyside6.app.window_sizing import apply_main_window_geometry

        # Повторно после появления screen() (на Linux иначе бывает «сжатое» окно)
        apply_main_window_geometry(win)
        win.show()
        win.raise_()
        win.activateWindow()
        return int(app.exec())
    except Exception as err:
        traceback.print_exc()
        log_path = _write_launch_error(err)
        tb_text = "".join(
            traceback.format_exception(type(err), err, err.__traceback__)
        )
        try:
            from protocol_errors import append_error_journal

            append_error_journal(
                "Ошибка запуска Qt",
                str(err),
                traceback_text=tb_text,
            )
        except Exception:
            pass
        print(f"Подробности: {log_path}")
        try:
            from PySide6.QtWidgets import QApplication, QMessageBox

            app = QApplication.instance() or QApplication(sys.argv)
            QMessageBox.critical(
                None,
                "ProtocolOOT — ошибка запуска",
                f"{err}\n\nЛог:\n{log_path}",
            )
        except Exception:
            pass
        return 1


if __name__ == "__main__":
    raise SystemExit(main())
