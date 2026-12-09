# -*- coding: utf-8 -*-
"""Правило миграции: сервисы Qt без import tkinter (прямо и транзитивно)."""

from __future__ import annotations

import ast
import importlib
import subprocess
import sys
import unittest
from pathlib import Path

try:
    from _bootstrap import ROOT, setup_main_project_paths
except ImportError:
    from tests._bootstrap import ROOT, setup_main_project_paths

setup_main_project_paths()

_SERVICES_DIR = ROOT / "ui_pyside6" / "app" / "services"


def _import_names(tree: ast.AST) -> list[str]:
    out: list[str] = []
    for node in ast.walk(tree):
        if isinstance(node, ast.Import):
            out.extend(a.name for a in node.names)
        elif isinstance(node, ast.ImportFrom) and node.module:
            out.append(node.module)
    return out


class TestQtServicesNoTkinter(unittest.TestCase):
    def test_services_ast_has_no_tkinter(self) -> None:
        offenders: list[str] = []
        for path in sorted(_SERVICES_DIR.rglob("*.py")):
            tree = ast.parse(path.read_text(encoding="utf-8"))
            for name in _import_names(tree):
                if name == "tkinter" or name.startswith("tkinter."):
                    offenders.append(f"{path.relative_to(ROOT)}: {name}")
        self.assertEqual(offenders, [], "сервисы не должны импортировать tkinter")

    def test_mvp_controller_ast_has_no_tkinter(self) -> None:
        path = ROOT / "ui_pyside6" / "app" / "mvp_controller.py"
        tree = ast.parse(path.read_text(encoding="utf-8"))
        for name in _import_names(tree):
            self.assertFalse(
                name == "tkinter" or name.startswith("tkinter."),
                f"mvp_controller: {name}",
            )

    def test_importing_services_does_not_load_tkinter(self) -> None:
        """Чистый процесс: import сервисов не должен подтянуть tkinter."""
        code = r"""
import sys
from ui_pyside6.bootstrap_paths import setup_project_paths
setup_project_paths()
assert not any(m == "tkinter" or m.startswith("tkinter.") for m in sys.modules)
from ui_pyside6.app.services import (
    EmployeesService,
    FormsCatalog,
    JournalService,
    MintrudService,
    ProtocolBuildService,
    SettingsService,
    TrainedRegistryService,
)
from ui_pyside6.app import mvp_controller  # noqa: F401
loaded = sorted(m for m in sys.modules if m == "tkinter" or m.startswith("tkinter."))
if loaded:
    raise SystemExit("tkinter loaded: " + ", ".join(loaded))
print("OK")
"""
        proc = subprocess.run(
            [sys.executable, "-c", code],
            cwd=str(ROOT),
            capture_output=True,
            text=True,
            encoding="utf-8",
            errors="replace",
        )
        self.assertEqual(
            proc.returncode,
            0,
            f"stdout={proc.stdout!r}\nstderr={proc.stderr!r}",
        )
        self.assertIn("OK", proc.stdout)

    def test_commission_admin_pure_api_no_tkinter(self) -> None:
        """Доменные функции commission_admin доступны без tkinter."""
        code = r"""
import sys
from ui_pyside6.bootstrap_paths import setup_project_paths
setup_project_paths()
from commission_admin import (
    COMMISSION_KIND_OT,
    load_commission_protocol_context_from_db,
    load_mintrud_employer_from_db,
)
loaded = sorted(m for m in sys.modules if m == "tkinter" or m.startswith("tkinter."))
if loaded:
    raise SystemExit("tkinter loaded: " + ", ".join(loaded))
print("OK", COMMISSION_KIND_OT)
"""
        proc = subprocess.run(
            [sys.executable, "-c", code],
            cwd=str(ROOT),
            capture_output=True,
            text=True,
            encoding="utf-8",
            errors="replace",
        )
        self.assertEqual(
            proc.returncode,
            0,
            f"stdout={proc.stdout!r}\nstderr={proc.stderr!r}",
        )


if __name__ == "__main__":
    unittest.main()
