# -*- coding: utf-8 -*-
"""V_PROF форма OT: подразделение + программа А + матрица «Да»."""

from __future__ import annotations

import unittest
from pathlib import Path

try:
    from _bootstrap import ROOT, setup_main_project_paths
except ImportError:
    from tests._bootstrap import ROOT, setup_main_project_paths

setup_main_project_paths()

_OT = (
    ROOT
    / "ui_pyside6"
    / "Формы"
    / "0.2.0-mvp"
    / "Programs_base_OT.xlsx"
)


class TestVProfLayoutOt(unittest.TestCase):
    def test_detect_header_with_program_a_between_siz_and_b(self) -> None:
        from programs_v_prof import _detect_layout_from_header

        header = (
            "Функциональное подразделение",
            "Профессия",
            "1 программа по ПП",
            "2 программа по СИЗ",
            "3 программа А",
            "4 программа Б",
            "6",
            "7",
            "13",
        )
        layout = _detect_layout_from_header(header)
        self.assertEqual(layout.col_profession, 1)
        self.assertEqual(layout.col_pp, 2)
        self.assertEqual(layout.col_siz, 3)
        self.assertEqual(layout.col_a, 4)
        self.assertEqual(layout.col_b, 5)
        marker_cols = {c for c, _ in layout.v_marker_columns}
        self.assertNotIn(4, marker_cols)
        self.assertNotIn(5, marker_cols)
        self.assertIn(6, marker_cols)
        self.assertEqual(dict(layout.v_marker_columns).get(6), 6)

    def test_real_ot_workbook_layout_and_b_marker(self) -> None:
        if not _OT.is_file():
            self.skipTest("нет Programs_base_OT.xlsx")
        from excel_data_cache import (
            get_cached_b_program_title,
            invalidate_program_catalog_cache_for_path,
        )
        from programs_v_prof import (
            count_v_programs_for_row,
            get_v_prof_layout,
            similar_professions_in_v_prof,
            v_prof_layout_for_path,
        )
        from protocol_docx import _v_prof_select_best_row

        get_v_prof_layout.cache_clear()
        layout = v_prof_layout_for_path(_OT)
        self.assertEqual(layout.col_profession, 1)
        self.assertEqual(layout.col_a, 4)
        self.assertEqual(layout.col_b, 5)

        row = _v_prof_select_best_row(_OT, "Аккумуляторщик")
        self.assertIsNotNone(row)
        assert row is not None
        self.assertEqual(str(row[layout.col_profession]).strip(), "Аккумуляторщик")
        self.assertTrue(str(row[layout.col_pp] or "").strip())
        self.assertTrue(str(row[layout.col_b] or "").strip().lower() in {"да", "yes", "1", "+"})
        self.assertGreaterEqual(count_v_programs_for_row(row, layout), 1)

        cands = similar_professions_in_v_prof(_OT, "Ведущий юрисконсульт")
        self.assertTrue(any("юрисконсульт" in c.profession.lower() for c in cands))

        invalidate_program_catalog_cache_for_path(_OT)
        b_title = get_cached_b_program_title(_OT)
        self.assertIn("вредных", b_title.lower())
        self.assertNotIn("общие вопросы", b_title.lower())

        from excel_data_cache import get_cached_a_program_title

        a_title = get_cached_a_program_title(_OT)
        self.assertIn("общие вопросы", a_title.lower())


if __name__ == "__main__":
    unittest.main()
