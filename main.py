# -*- coding: utf-8 -*-
"""Точка входа ProtocolOOT.

Оболочка выбирается так:
  PROTOCOL_UI=tk  — tkinter (архив archive/tk_ui, по умолчанию)
  PROTOCOL_UI=qt  — PySide6 (ui_pyside6)

Явно: ``запуск_tk.bat`` / ``запуск_qt.bat`` / ``main_qt.py``.
Возврат tk-файлов на live-пути: ``py -3 tools/tk_ui_archive.py restore``.
"""

from __future__ import annotations

import os
import sys
from pathlib import Path

_ROOT = Path(__file__).resolve().parent
_NEXT = _ROOT / "ProtocolOHT_next"
for _p in (str(_ROOT), str(_NEXT)):
    while _p in sys.path:
        sys.path.remove(_p)
sys.path.insert(0, str(_NEXT))
sys.path.insert(1, str(_ROOT))


def _ui_mode() -> str:
    raw = (os.environ.get("PROTOCOL_UI") or "tk").strip().lower()
    if raw in ("qt", "pyside", "pyside6"):
        return "qt"
    return "tk"


def main_qt() -> int:
    from ui_pyside6.app.__main__ import main as qt_main

    return int(qt_main() or 0)


def main_tk() -> None:
    from protocol_db import init_db
    from protocol_errors import append_error_journal, install_app_error_logging
    from protocol_paths import (
        ensure_frozen_default_workbooks,
        migrate_legacy_from_data_subfolder_to_exe,
    )
    from protocol_ui import ProtocolApp
    from startup_update import prepare_startup_updates

    if not prepare_startup_updates(sys.argv):
        return

    migrate_legacy_from_data_subfolder_to_exe()
    ensure_frozen_default_workbooks()
    install_app_error_logging()
    journal_removed = init_db()
    try:
        app = ProtocolApp(journal_duplicates_removed=journal_removed)
    except Exception as e:
        import traceback

        tb_text = traceback.format_exc()
        try:
            append_error_journal(
                "Критическая ошибка при запуске (ProtocolApp)",
                str(e),
                traceback_text=tb_text,
            )
        except Exception:
            pass
        try:
            import tkinter as tk
            from tkinter import messagebox

            root = tk.Tk()
            root.withdraw()
            messagebox.showerror(
                "Не удалось запустить программу",
                f"{type(e).__name__}: {e}\n\n"
                "Подробности — в файле protocol_errors_journal.txt рядом с программой "
                "(или в папке пользовательских данных при сборке .exe).",
                parent=root,
            )
            root.destroy()
        except Exception:
            traceback.print_exc()
        sys.exit(1)
    app.mainloop()


def main() -> int | None:
    if _ui_mode() == "qt":
        return main_qt()
    main_tk()
    return 0


if __name__ == "__main__":
    raise SystemExit(main() or 0)
