# -*- coding: utf-8 -*-
"""Qt: технический протокол (Tech_V) + смена геометрии главного окна."""

from __future__ import annotations

import ast
import tempfile
import unittest
from pathlib import Path

try:
    from _bootstrap import (
        ROOT,
        close_tracked_sqlite_connections,
        enable_sqlite_test_tracking,
        setup_main_project_paths,
    )
except ImportError:
    from tests._bootstrap import (
        ROOT,
        close_tracked_sqlite_connections,
        enable_sqlite_test_tracking,
        setup_main_project_paths,
    )

setup_main_project_paths()

from employees_io import EmployeeRecord, TechVProgramInfo  # noqa: E402


class TestTechnicalProtocolQt(unittest.TestCase):
    def setUp(self) -> None:
        enable_sqlite_test_tracking()
        self._tmp = tempfile.TemporaryDirectory()

    def tearDown(self) -> None:
        close_tracked_sqlite_connections()
        self._tmp.cleanup()

    def test_controller_has_technical_mode_api(self) -> None:
        from ui_pyside6.app.mvp_controller import ProtocolMvpController
        from ui_pyside6.app.services.protocol_build_service import ProtocolBuildService

        ctrl = ProtocolMvpController(
            employees=[EmployeeRecord(fio="Сидоров С.С.", profession="Инженер")],
            build_service=ProtocolBuildService.from_forms_catalog(),
        )
        self.assertFalse(ctrl.technical_protocol)
        ctrl.set_technical_protocol(True)
        self.assertTrue(ctrl.technical_protocol)
        ctrl.set_tech_programs(
            [
                TechVProgramInfo(
                    approver="Иванов И.И.",
                    program_name="Техника безопасности кранов",
                    approval_date_raw="01.01.2026",
                )
            ]
        )
        ctrl.select_tech_program(0)
        ctrl.select_employees(ctrl.employees)
        ctrl.set_protocol_no("3")
        ctrl.set_date("15.06.2026")
        req = ctrl._make_request()
        self.assertTrue(req.technical_protocol)
        self.assertEqual(req.program_keys, ["TECH"])
        self.assertEqual(req.tech_program_name, "Техника безопасности кранов")
        self.assertEqual(req.tech_approver, "Иванов И.И.")
        self.assertIsNone(req.trained_registry_path)
        self.assertEqual(req.registry_no, "")

    def test_rebuild_from_registry_blocked_in_technical_mode(self) -> None:
        from ui_pyside6.app.mvp_controller import ProtocolMvpController, ProtocolMvpError
        from ui_pyside6.app.services.protocol_build_service import ProtocolBuildService
        from ui_pyside6.app.services.settings_service import SettingsService
        from ui_pyside6.app.services.trained_registry_service import (
            TrainedRegistryService,
        )
        from protocol_db import init_protocols_db_file

        db = Path(self._tmp.name) / "p.db"
        init_protocols_db_file(db)
        xlsx = Path(self._tmp.name) / "r.xlsx"
        xlsx.write_bytes(b"PK")  # not a real registry; only path_status matters via usable
        settings = SettingsService(db)
        reg = TrainedRegistryService(settings)
        # empty path → rebuild fails for missing registry OR technical block
        ctrl = ProtocolMvpController(
            employees=[EmployeeRecord(fio="А А А")],
            build_service=ProtocolBuildService.from_forms_catalog(),
            trained_registry_service=reg,
        )
        ctrl.set_technical_protocol(True)
        ctrl.select_employees(ctrl.employees)
        ctrl.set_date("15.06.2026")
        ctrl.set_tech_programs(
            [TechVProgramInfo("Утв", "Программа Т", "01.02.2026")]
        )
        with self.assertRaises(ProtocolMvpError) as ctx:
            ctrl.rebuild_from_registry()
        self.assertIn("техническ", str(ctx.exception).lower())

    def test_odt_fills_tech_placeholders(self) -> None:
        from ui_pyside6.app.services.forms_catalog import FormsCatalog
        from ui_pyside6.app.services.protocol_odt import fill_protocol_odt

        template = FormsCatalog().protocol_template_raw(technical=True)
        self.assertEqual(template.suffix.lower(), ".odt")
        result = fill_protocol_odt(
            template,
            protocol_no="5",
            date_str="15.06.2026",
            table_persons=[EmployeeRecord(fio="Петров Пётр", profession="Мастер")],
            program_keys=["TECH"],
            program_titles=["Программа Т"],
            grade="удовлетворительно",
            tech_program_name="Программа технических знаний",
            tech_approver="Утвердил У.У.",
            tech_approval_date_raw="10.05.2026",
        )
        self.assertIn("Программа технических знаний", result.plain_text)
        self.assertIn("Утвердил У.У.", result.plain_text)

    def test_geometry_helper_expand_and_restore(self) -> None:
        from ui_pyside6.app.window_geometry import TechnicalGeometryState

        state = TechnicalGeometryState()
        self.assertFalse(state.active)
        restored = state.enter_technical(
            width=1100,
            height=720,
            splitter_sizes=[400, 700],
        )
        self.assertTrue(state.active)
        # Размер окна не меняем — только сплиттер (иначе окно «съезжает»)
        self.assertEqual(restored.height, 720)
        self.assertEqual(restored.width, 1100)
        self.assertLess(restored.splitter_sizes[0], 400)
        back = state.leave_technical(current_width=1200, current_height=900)
        self.assertFalse(state.active)
        self.assertEqual(back.width, 1100)
        self.assertEqual(back.height, 720)
        self.assertEqual(back.splitter_sizes, [400, 700])

    def test_main_window_source_has_technical_toggle(self) -> None:
        src = (ROOT / "ui_pyside6" / "app" / "windows" / "main_window.py").read_text(
            encoding="utf-8"
        )
        self.assertIn("Технич", src)
        self.assertIn("set_technical_protocol", src)
        self.assertIn("TechnicalGeometryState", src)

    def test_window_geometry_module_no_tkinter(self) -> None:
        path = ROOT / "ui_pyside6" / "app" / "window_geometry.py"
        self.assertTrue(path.is_file())
        tree = ast.parse(path.read_text(encoding="utf-8"))
        for node in ast.walk(tree):
            if isinstance(node, ast.Import):
                for alias in node.names:
                    self.assertFalse(alias.name.startswith("tkinter"))
            if isinstance(node, ast.ImportFrom) and node.module:
                self.assertFalse(node.module.startswith("tkinter"))


if __name__ == "__main__":
    unittest.main()
