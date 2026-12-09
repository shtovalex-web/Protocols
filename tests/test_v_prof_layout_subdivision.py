# -*- coding: utf-8 -*-
"""V_PROF: столбец «Функциональное подразделение» слева от профессии."""

from __future__ import annotations

import tempfile
import unittest
from pathlib import Path

try:
    from _bootstrap import ROOT, setup_main_project_paths
except ImportError:
    from tests._bootstrap import ROOT, setup_main_project_paths

setup_main_project_paths()


class TestVProfLayoutSubdivision(unittest.TestCase):
    def test_detect_layout_with_functional_subdivision_column(self) -> None:
        from programs_v_prof import _detect_layout_from_header

        header = (
            "Функциональное подразделение",
            "Профессия",
            "1 программа по ПП",
            "2 программа по СИЗ",
            "4 программа Б",
            "6",
            "7",
            "8",
        )
        layout = _detect_layout_from_header(header)
        self.assertEqual(layout.col_profession, 1)
        self.assertEqual(layout.col_pp, 2)
        self.assertEqual(layout.col_siz, 3)
        self.assertEqual(layout.col_b, 4)
        marker_cols = {c for c, _ in layout.v_marker_columns}
        self.assertNotIn(layout.col_b, marker_cols)
        self.assertNotIn(layout.col_pp, marker_cols)
        self.assertNotIn(layout.col_siz, marker_cols)
        self.assertIn(5, marker_cols)  # «6»
        self.assertEqual(dict(layout.v_marker_columns).get(5), 6)

    def test_legacy_layout_profession_still_column_a(self) -> None:
        from programs_v_prof import _detect_layout_from_header

        header = (
            "Профессия",
            "1 программа по ПП",
            "2 программа по СИЗ",
            "4 программа Б",
            "6",
            "7",
        )
        layout = _detect_layout_from_header(header)
        self.assertEqual(layout.col_profession, 0)
        self.assertEqual(layout.col_pp, 1)
        self.assertEqual(layout.col_siz, 2)
        self.assertEqual(layout.col_b, 3)

    def test_real_programs_xlsx_layout_and_profession_lookup(self) -> None:
        from openpyxl import load_workbook

        from programs_v_prof import (
            similar_professions_in_v_prof,
            v_prof_layout_for_path,
        )

        xlsx = (
            ROOT
            / "ui_pyside6"
            / "Формы"
            / "0.2.0-mvp"
            / "Programs_base.xlsx"
        )
        if not xlsx.is_file():
            self.skipTest("нет Programs_base.xlsx")
        layout = v_prof_layout_for_path(xlsx)
        self.assertEqual(layout.col_profession, 1, msg=f"layout={layout}")
        self.assertGreaterEqual(layout.col_b, 2)
        # профессия не должна браться из столбца подразделения
        wb = load_workbook(xlsx, read_only=True, data_only=True)
        try:
            ws = wb["V_PROF"]
            row2 = next(ws.iter_rows(min_row=2, max_row=2, values_only=True))
        finally:
            wb.close()
        self.assertNotEqual(
            str(row2[layout.col_profession] or "").strip(),
            str(row2[0] or "").strip(),
        )
        cands = similar_professions_in_v_prof(xlsx, "Ведущий юрисконсульт")
        self.assertTrue(
            any("юрисконсульт" in c.profession.lower() for c in cands),
            msg=f"candidates={[c.profession for c in cands[:5]]}",
        )


if __name__ == "__main__":
    unittest.main()
