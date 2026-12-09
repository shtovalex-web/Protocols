# -*- coding: utf-8 -*-
"""Паритет списка сотрудников: группы по подразделениям со свёрткой."""

from __future__ import annotations

import os
import unittest

try:
    from _bootstrap import ROOT, setup_main_project_paths
except ImportError:
    from tests._bootstrap import ROOT, setup_main_project_paths

setup_main_project_paths()


class TestQtEmployeeGroups(unittest.TestCase):
    def test_employee_list_source_uses_subdivision_helpers(self) -> None:
        src = (
            ROOT / "ui_pyside6" / "app" / "widgets" / "employee_list.py"
        ).read_text(encoding="utf-8")
        self.assertIn("subdivision_group_key", src)
        self.assertIn("listbox_subdivision_header", src)
        self.assertIn("sort_employees_by_subdivision_then_fio", src)
        self.assertIn("_collapsed", src)

    def test_groups_headers_and_collapse(self) -> None:
        try:
            from PySide6.QtWidgets import QApplication
        except ImportError:
            self.skipTest("PySide6 не установлен")

        os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")
        from employees_io import EmployeeRecord
        from ui_pyside6.app.widgets.employee_list import EmployeeListPanel

        app = QApplication.instance() or QApplication([])
        panel = EmployeeListPanel()
        panel.set_employees(
            [
                EmployeeRecord(
                    fio="А А А", profession="Слесарь", subdivision="Цех 1"
                ),
                EmployeeRecord(
                    fio="Б Б Б", profession="Токарь", subdivision="Цех 1"
                ),
                EmployeeRecord(
                    fio="В В В", profession="Маляр", subdivision="Цех 2"
                ),
            ]
        )
        # 2 заголовка + 3 сотрудника
        self.assertEqual(panel.list_widget.count(), 5)
        self.assertEqual(panel.count(), 3)

        headers = [
            panel.list_widget.item(i)
            for i in range(panel.list_widget.count())
            if panel.is_header_item(panel.list_widget.item(i))
        ]
        self.assertEqual(len(headers), 2)
        self.assertTrue(headers[0].text().startswith("▾"))

        panel.toggle_subdivision_collapse(headers[0])
        # Цех 1 свёрнут: 2 заголовка + 1 сотрудник (Цех 2)
        self.assertEqual(panel.list_widget.count(), 3)
        self.assertEqual(panel.count(), 1)
        collapsed_texts = [
            panel.list_widget.item(i).text()
            for i in range(panel.list_widget.count())
            if panel.is_header_item(panel.list_widget.item(i))
        ]
        self.assertTrue(any(t.startswith("▸") for t in collapsed_texts))

        # клик по заголовку снова разворачивает
        collapsed_hdr = next(
            panel.list_widget.item(i)
            for i in range(panel.list_widget.count())
            if panel.is_header_item(panel.list_widget.item(i))
            and panel.list_widget.item(i).text().startswith("▸")
        )
        panel.toggle_subdivision_collapse(collapsed_hdr)
        self.assertEqual(panel.count(), 3)
        self.assertEqual(panel.list_widget.count(), 5)

        panel.deleteLater()
        self.assertIsNotNone(app)


if __name__ == "__main__":
    unittest.main()
