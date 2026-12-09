# -*- coding: utf-8 -*-
"""Очистка ПДн из linux_port/app перед упаковкой."""

from __future__ import annotations

import sys
import tempfile
import unittest
from pathlib import Path

try:
    from _bootstrap import ROOT, setup_main_project_paths
except ImportError:
    from tests._bootstrap import ROOT, setup_main_project_paths

setup_main_project_paths()
sys.path.insert(0, str(ROOT / "linux_port"))


class TestSanitizePdn(unittest.TestCase):
    def test_removes_registry_before_edit_and_empties_data_base(self) -> None:
        from openpyxl import Workbook, load_workbook
        from sanitize_pdn import sanitize_app_dir

        with tempfile.TemporaryDirectory() as tmp:
            app = Path(tmp) / "app"
            forms = app / "ui_pyside6" / "Формы" / "0.2.0-mvp"
            forms.mkdir(parents=True)
            before = forms / "before_edit"
            before.mkdir()
            import os
            import stat

            (before / "Data_base_before_edit.xlsx").write_bytes(b"PK\x03\x04fake")
            (forms / "Реестр обученных по охране труда лиц 05.2026.xlsx").write_bytes(
                b"PK\x03\x04reg"
            )
            (forms / "Programs_base.xlsx").write_bytes(b"PK\x03\x04prog")
            ui_import = app / "ui_pyside6" / "import" / "data"
            ui_import.mkdir(parents=True)
            locked = ui_import / "default_protocol.docx"
            locked.write_bytes(b"PK\x03\x04tpl")
            os.chmod(locked, stat.S_IREAD)
            (app / "import").mkdir()
            (app / "import" / "protocols.db").write_bytes(b"sqlite")
            (app / "protocols.db").write_bytes(b"sqlite-root")

            wb = Workbook()
            ws = wb.active
            ws.title = "rabotnik"
            ws.append(["№", "Таб", "ФИО", "Подр", "Должн", "СНИЛС"])
            ws.append([1, 1, "Иванов Иван Иванович", "Цех", "Слесарь", "000-000-000 00"])
            wb.save(forms / "Data_base.xlsx")
            wb.close()

            actions = sanitize_app_dir(app)
            self.assertTrue(actions)
            self.assertFalse(before.exists())
            self.assertFalse((app / "import").exists())
            self.assertFalse((app / "ui_pyside6" / "import").exists())
            self.assertFalse((app / "protocols.db").exists())
            self.assertFalse(
                (forms / "Реестр обученных по охране труда лиц 05.2026.xlsx").exists()
            )
            self.assertTrue((forms / "Programs_base.xlsx").is_file())
            self.assertTrue((forms / "Data_base.xlsx").is_file())

            wb2 = load_workbook(forms / "Data_base.xlsx", read_only=True, data_only=True)
            try:
                ws2 = wb2[wb2.sheetnames[0]]
                rows = list(ws2.iter_rows(min_row=2, max_row=5, values_only=True))
            finally:
                wb2.close()
            for row in rows:
                if not row:
                    continue
                joined = " ".join(str(c) for c in row if c is not None)
                self.assertNotIn("Иванов", joined)


if __name__ == "__main__":
    unittest.main()
