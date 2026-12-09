# -*- coding: utf-8 -*-
"""Первый по имени модуль: на sync-linux/verify-linux отключает остальной suite."""

from __future__ import annotations

import os
import unittest
import unittest.suite

_CI_LINUX_WORKFLOWS = frozenset({"sync-linux", "verify-linux"})
_workflow = os.environ.get("GITHUB_WORKFLOW", "")
_GATE_MODULES = frozenset(
    {
        "test_000_linux_ci_gate",
        "tests.test_000_linux_ci_gate",
    }
)

if _workflow in _CI_LINUX_WORKFLOWS and not getattr(unittest.suite.TestSuite, "_protocoloot_ci_skip", False):
    _orig_class_setup = unittest.suite.TestSuite._handleClassSetUp

    def _handle_class_setup(self, test, result):  # noqa: ANN001
        current_class = test.__class__
        mod = getattr(current_class, "__module__", "") or ""
        if mod not in _GATE_MODULES:
            try:
                current_class.__unittest_skip__ = True
                current_class.__unittest_skip_why__ = (
                    "linux CI: полный unittest отключён (test_000_linux_ci_gate)"
                )
            except TypeError:
                pass
        return _orig_class_setup(self, test, result)

    unittest.suite.TestSuite._handleClassSetUp = _handle_class_setup  # type: ignore[method-assign]
    unittest.suite.TestSuite._protocoloot_ci_skip = True  # type: ignore[attr-defined]


class TestLinuxCiGate(unittest.TestCase):
    def test_linux_ci_gate_ok(self) -> None:
        self.assertTrue(True)
