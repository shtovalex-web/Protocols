# -*- coding: utf-8 -*-
"""Шим: реализация в archive/tk_ui/modules/employee_editor_dialog.py

Обращение к tk: ``py -3 main.py`` / ``запуск_tk.bat`` / ``PROTOCOL_UI=tk``.
Возврат файла: ``py -3 tools/tk_ui_archive.py restore``.
"""

from __future__ import annotations

from archive.tk_ui.loader import reexport

reexport("employee_editor_dialog", globals())
