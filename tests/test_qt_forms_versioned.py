# -*- coding: utf-8 -*-
"""Qt Формы: свой комплект на версию, без зависимости от Excel пользователя."""

from __future__ import annotations

import unittest
from pathlib import Path

try:
    from _bootstrap import ROOT, setup_main_project_paths
except ImportError:
    from tests._bootstrap import ROOT, setup_main_project_paths

setup_main_project_paths()


class TestQtFormsVersioned(unittest.TestCase):
    def test_package_version_has_forms_subdir(self) -> None:
        from ui_pyside6.app import APP_PACKAGE_VERSION
        from ui_pyside6.app.services.forms_catalog import bundled_forms_dir

        path = bundled_forms_dir()
        self.assertTrue(path.is_dir(), msg=str(path))
        self.assertEqual(path.name, APP_PACKAGE_VERSION)
        self.assertTrue((path / "Data_base.ods").is_file())
        self.assertTrue((path / "Programs_base.ods").is_file())
        self.assertTrue((path / "default_protocol.odt").is_file())

    def test_employees_programs_prefer_ods_when_dual(self) -> None:
        """Сотрудники — ODS при dual; программы — OT (если есть) или свежий Programs_base."""
        from ui_pyside6.app.services.forms_catalog import FormsCatalog

        cat = FormsCatalog()
        emp = cat.employees_workbook_raw()
        prog = cat.programs_workbook_raw()
        self.assertEqual(emp.suffix.lower(), ".ods")
        self.assertIn(prog.suffix.lower(), {".ods", ".xlsx"})
        self.assertTrue(
            prog.stem.lower() in {"programs_base", "programs_base_ot"},
            msg=prog.name,
        )
        # пользователь закинул Word/Excel рядом — оба формата допустимы
        self.assertTrue((emp.parent / "Data_base.xlsx").is_file())
        self.assertTrue((emp.parent / "Programs_base.xlsx").is_file())
        self.assertTrue((emp.parent / "default_protocol.docx").is_file())
        self.assertEqual(
            cat.protocol_template_raw().suffix.lower(),
            ".odt",
        )

    def test_ensure_workdir_copies_per_version(self) -> None:
        import tempfile
        from pathlib import Path

        from ui_pyside6.app import APP_PACKAGE_VERSION
        from ui_pyside6.app.services.forms_catalog import ensure_qt_forms_workdir

        with tempfile.TemporaryDirectory() as tmp:
            dest = ensure_qt_forms_workdir(user_root=Path(tmp))
            self.assertEqual(dest.name, APP_PACKAGE_VERSION)
            self.assertTrue((dest / "Data_base.ods").is_file())
            # повторный вызов не падает и не требует Excel
            dest2 = ensure_qt_forms_workdir(user_root=Path(tmp))
            self.assertEqual(dest, dest2)

    def test_settings_ui_accepts_ods_and_xlsx(self) -> None:
        src = (
            ROOT / "ui_pyside6" / "app" / "windows" / "settings_dialog.py"
        ).read_text(encoding="utf-8")
        self.assertIn("*.ods", src)
        self.assertIn("*.xlsx", src)
        self.assertIn("Загрузить из файла", src)

    def test_qt_data_sources_dual_ods_and_xlsx(self) -> None:
        """Импорт: ODS и XLSX (свежий по mtime); Минтруд — .xlsx."""
        from ui_pyside6.app.services import forms_catalog as fc
        from ui_pyside6.app.services.employees_service import EmployeesService
        from ui_pyside6.app.services.forms_catalog import FormsCatalog

        self.assertIn(".ods", fc._SPREADSHEET_EXTS)
        self.assertIn(".xlsx", fc._SPREADSHEET_EXTS)
        self.assertEqual(fc._SPREADSHEET_EXTS[0], ".ods")

        cat = FormsCatalog()
        emp = cat.employees_workbook_raw()
        prog = cat.programs_workbook_raw()
        self.assertIn(emp.suffix.lower(), {".ods", ".xlsx"})
        self.assertTrue(emp.name.lower().startswith("data_base."))
        self.assertIn(prog.suffix.lower(), {".ods", ".xlsx"})
        self.assertTrue(
            prog.stem.lower() in {"programs_base", "programs_base_ot"}
            or prog.name.lower().startswith("programs_base"),
            msg=prog.name,
        )
        rows = EmployeesService.from_forms_catalog(cat).load()
        self.assertGreater(len(rows), 0, msg="Data_base пуст или не читается")
        self.assertEqual(cat.mintrud_template_raw().suffix.lower(), ".xlsx")
        # после колонки «Функциональное подразделение» профессия не в столбце A
        from programs_v_prof import get_v_prof_layout, v_prof_layout_for_path

        get_v_prof_layout.cache_clear()
        layout = v_prof_layout_for_path(prog)
        self.assertEqual(layout.col_profession, 1)
        self.assertEqual(layout.col_pp, 2)
        if layout.col_a is not None:
            self.assertEqual(layout.col_a, 4)
            self.assertEqual(layout.col_b, 5)
        else:
            self.assertEqual(layout.col_b, 4)


if __name__ == "__main__":
    unittest.main()
