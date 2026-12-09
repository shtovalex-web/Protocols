# -*- coding: utf-8 -*-
"""Программа «Б» без листа B: название и ID с листа V (столбец B по 2464)."""

from __future__ import annotations

import tempfile
import unittest
from pathlib import Path

try:
    from _bootstrap import setup_main_project_paths
except ImportError:
    from tests._bootstrap import setup_main_project_paths

setup_main_project_paths()


class TestBProgramFromVSheet(unittest.TestCase):
    def test_cached_b_title_from_v_when_no_sheet_b(self) -> None:
        from excel_data_cache import (
            get_cached_b_program_title,
            get_cached_v_registry_rows,
            invalidate_program_catalog_cache_for_path,
        )
        from mintrud_export import _registry_title_and_id_from_v
        from openpyxl import Workbook

        with tempfile.TemporaryDirectory() as tmp:
            path = Path(tmp) / "Programs_base.xlsx"
            wb = Workbook()
            ws_v = wb.active
            ws_v.title = "V"
            ws_v.append(
                [
                    "ID программы в Гос. Реестре",
                    "Наименование По постановлению 2464",
                    "Наименование программ организации",
                    "Часы программы",
                ]
            )
            ws_v.append([1, "Оказание первой помощи пострадавшим", "", None])
            ws_v.append(
                [2, "Использование (применение) средств индивидуальной защиты", "", None]
            )
            ws_v.append(
                [
                    4,
                    "Безопасные методы и приемы выполнения работ при воздействии вредных факторов",
                    "Программа организации (Б)",
                    17,
                ]
            )
            ws_vp = wb.create_sheet("V_PROF")
            ws_vp.append(
                [
                    "Профессия",
                    "1 программа по ПП",
                    "2 программа по СИЗ",
                    "4 программа Б",
                    "6",
                ]
            )
            ws_vp.append(
                [
                    "Слесарь",
                    "Оказание первой помощи пострадавшим",
                    "Использование (применение) средств индивидуальной защиты",
                    "текст Б для слесаря",
                    None,
                ]
            )
            wb.save(path)
            wb.close()

            invalidate_program_catalog_cache_for_path(path)
            title = get_cached_b_program_title(path)
            self.assertIn("вредных", title)
            self.assertNotIn("для слесаря", title)  # не текст из V_PROF, а 2464 с V

            v_rows = get_cached_v_registry_rows(path)
            pname, gid = _registry_title_and_id_from_v(title, v_rows)
            self.assertEqual(gid, "4")
            self.assertTrue(pname)


if __name__ == "__main__":
    unittest.main()
