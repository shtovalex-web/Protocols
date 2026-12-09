# -*- coding: utf-8
"""Импорт protocol_output без загрузки fpdf при старте."""

from __future__ import annotations

import importlib
import sys
import unittest

from _bootstrap import setup_main_project_paths

setup_main_project_paths()


class TestProtocolOutputImport(unittest.TestCase):
    def tearDown(self) -> None:
        for name in list(sys.modules):
            if name == "protocol_output" or name.startswith("fpdf"):
                del sys.modules[name]

    def test_import_does_not_load_fpdf(self) -> None:
        for name in list(sys.modules):
            if name == "protocol_output" or name.startswith("fpdf"):
                del sys.modules[name]
        import protocol_output

        # Важно: ленивая загрузка через _ensure_fpdf, а не top-level import.
        self.assertIsNone(protocol_output._FPDF_TYPES)
        importlib.reload(protocol_output)
        self.assertIsNone(protocol_output._FPDF_TYPES)


if __name__ == "__main__":
    unittest.main()
