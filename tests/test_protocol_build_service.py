# -*- coding: utf-8 -*-
"""ProtocolBuildService: сборка протокола и предпросмотр без tkinter."""

from __future__ import annotations

import ast
import tempfile
import unittest
import zipfile
from pathlib import Path

try:
    from _bootstrap import ROOT, setup_main_project_paths
except ImportError:
    from tests._bootstrap import ROOT, setup_main_project_paths

setup_main_project_paths()

from employees_io import EmployeeRecord  # noqa: E402
from protocol_docx import (  # noqa: E402
    format_protocol_number_for_template,
    is_word_protocol_template,
    protocol_template_path,
)


class TestProtocolBuildService(unittest.TestCase):
    def test_module_has_no_tkinter_import(self) -> None:
        src_path = (
            ROOT / "ui_pyside6" / "app" / "services" / "protocol_build_service.py"
        )
        src = src_path.read_text(encoding="utf-8")
        tree = ast.parse(src)
        for node in ast.walk(tree):
            if isinstance(node, ast.Import):
                for alias in node.names:
                    self.assertFalse(
                        alias.name == "tkinter" or alias.name.startswith("tkinter."),
                    )
            if isinstance(node, ast.ImportFrom) and node.module:
                self.assertFalse(
                    node.module == "tkinter" or node.module.startswith("tkinter."),
                )

    def test_build_preview_text_and_docx_bytes(self) -> None:
        from ui_pyside6.app.services.protocol_build_service import (
            ProtocolBuildRequest,
            ProtocolBuildService,
        )

        template = protocol_template_path()
        self.assertTrue(is_word_protocol_template(template))

        person = EmployeeRecord(
            fio="Иванов Иван Иванович",
            profession="Слесарь",
            subdivision="Цех 1",
        )
        protocol_no = "1"
        date_str = "15.06.2026"
        program_title = "Базовая программа обучения"

        svc = ProtocolBuildService()
        result = svc.build(
            ProtocolBuildRequest(
                template_path=template,
                protocol_no=protocol_no,
                date_str=date_str,
                theme=program_title,
                table_persons=[person],
                program_keys=["B"],
                program_titles=[program_title],
                grade="удовлетворительно",
            )
        )
        self.assertTrue(result.is_docx)
        self.assertIn("Иванов", result.plain_text)
        self.assertIsNotNone(result.docx_bytes)
        assert result.docx_bytes is not None
        self.assertGreater(len(result.docx_bytes), 5000)
        self.assertGreaterEqual(result.table_excess, 0)

        expected_no = format_protocol_number_for_template(protocol_no, date_str)
        with zipfile.ZipFile(__import__("io").BytesIO(result.docx_bytes)) as zf:
            xml = zf.read("word/document.xml").decode("utf-8")
            if expected_no:
                self.assertIn(expected_no, xml)
            self.assertIn("Иванов", xml)

    def test_build_to_path_writes_file(self) -> None:
        from ui_pyside6.app.services.protocol_build_service import (
            ProtocolBuildRequest,
            ProtocolBuildService,
        )

        template = protocol_template_path()
        person = EmployeeRecord(fio="Петров Пётр Петрович", profession="Электрик")
        with tempfile.TemporaryDirectory() as tmp:
            out = Path(tmp) / "out.docx"
            result = ProtocolBuildService().build_to_path(
                ProtocolBuildRequest(
                    template_path=template,
                    protocol_no="2",
                    date_str="16.06.2026",
                    theme="Тема",
                    table_persons=[person],
                    program_keys=["B"],
                    program_titles=["Программа Б"],
                ),
                out,
            )
            self.assertTrue(out.is_file())
            self.assertEqual(result.docx_path, out.resolve())
            self.assertGreater(out.stat().st_size, 5000)

    def test_missing_template_raises(self) -> None:
        from protocol_docx import ProtocolTemplateError
        from ui_pyside6.app.services.protocol_build_service import (
            ProtocolBuildRequest,
            ProtocolBuildService,
        )

        missing = Path("Z:/no/such/template_protocol.docx")
        with self.assertRaises((ProtocolTemplateError, FileNotFoundError, ValueError, OSError)):
            ProtocolBuildService().build(
                ProtocolBuildRequest(
                    template_path=missing,
                    protocol_no="1",
                    date_str="01.01.2026",
                    theme="x",
                    table_persons=[EmployeeRecord(fio="А А А")],
                    program_keys=["B"],
                    program_titles=["Б"],
                )
            )


if __name__ == "__main__":
    unittest.main()
