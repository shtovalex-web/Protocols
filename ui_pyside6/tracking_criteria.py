# -*- coding: utf-8 -*-
"""Критерии готовности пунктов TRACKING.md (проверка по файлам репозитория)."""

from __future__ import annotations

from dataclasses import dataclass
from pathlib import Path
from typing import Callable


CheckFn = Callable[[Path], bool]


@dataclass(frozen=True)
class TrackingCriterion:
    """Правило для одного ID из TRACKING."""

    item_id: str
    # Статус при выполнении всех проверок.
    pass_status: str = "done"
    # Статус, если проверки не прошли (для пунктов миграции можно понижать).
    fail_status: str = "todo"
    # Не понижать, если сейчас done/polish (типично для продукта P*).
    only_promote: bool = False
    checks: tuple[CheckFn, ...] = ()


def _exists(rel: str) -> CheckFn:
    def _check(root: Path) -> bool:
        return (root / rel).is_file() or (root / rel).is_dir()

    return _check


def _file_contains(rel: str, needle: str) -> CheckFn:
    def _check(root: Path) -> bool:
        path = root / rel
        if not path.is_file():
            return False
        try:
            text = path.read_text(encoding="utf-8")
        except OSError:
            return False
        return needle in text

    return _check


def _glob_any(pattern: str) -> CheckFn:
    def _check(root: Path) -> bool:
        return any(root.glob(pattern))

    return _check


# Критерии, которые можно проверить автоматически после реализации + verify.
CRITERIA: tuple[TrackingCriterion, ...] = (
    TrackingCriterion(
        "Q00",
        fail_status="todo",
        checks=(
            _exists("ui_pyside6/docs/FEATURE_MAP_1.5.5.md"),
            _exists("ui_pyside6/docs/MIGRATION_PLAN.md"),
            _exists("ui_pyside6/docs/TRACKING.md"),
        ),
    ),
    TrackingCriterion(
        "Q01",
        fail_status="todo",
        checks=(
            _exists("ui_pyside6/app/__main__.py"),
            _file_contains("ui_pyside6/app/__main__.py", "QApplication"),
            _exists("ui_pyside6/app/windows/main_window.py"),
            _file_contains(
                "ui_pyside6/app/windows/main_window.py",
                "class MainWindow",
            ),
            _file_contains("ui_pyside6/app/windows/main_window.py", "Вид"),
        ),
    ),
    TrackingCriterion(
        "Q02",
        fail_status="todo",
        # Первый сервис фазы 1; остальные (journal/mintrud/…) — отдельные строки в MIGRATION_PLAN.
        checks=(
            _exists("ui_pyside6/app/services/employees_service.py"),
            _file_contains(
                "ui_pyside6/app/services/employees_service.py",
                "class EmployeesService",
            ),
        ),
    ),
    TrackingCriterion(
        "Q03",
        fail_status="todo",
        checks=(_glob_any("ui_pyside6/app/styles/*.qss"),),
    ),
    TrackingCriterion(
        "Q04",
        fail_status="qt",
        checks=(
            _exists("ui_pyside6/app/windows/main_window.py"),
            _file_contains("ui_pyside6/app/windows/main_window.py", "class "),
        ),
    ),
    TrackingCriterion(
        "Q14",
        fail_status="todo",
        checks=(
            _exists("build_windows_exe_qt.py"),
            _file_contains("build_windows_exe_qt.py", "PySide6.QtWidgets"),
            _file_contains("build_windows_exe_qt.py", "plugins/platforms"),
            _exists("protocol_oot_qt.spec"),
        ),
    ),
    TrackingCriterion(
        "Q15",
        fail_status="todo",
        checks=(_exists("main_qt.py"),),
    ),
    TrackingCriterion(
        "P21",
        fail_status="todo",
        only_promote=True,
        checks=(
            _glob_any("tests/test_*e2e*.py"),
            # запасной маркер GUI
        ),
    ),
    TrackingCriterion(
        "P22",
        fail_status="todo",
        only_promote=True,
        checks=(_exists("docs/help.md"),),
    ),
)


def evaluate_criterion(root: Path, criterion: TrackingCriterion) -> bool:
    """True, если все проверки критерия прошли."""
    if not criterion.checks:
        return False
    return all(check(root) for check in criterion.checks)


def desired_status(root: Path, criterion: TrackingCriterion, current: str) -> str:
    """Новый статус с учётом only_promote и blocked."""
    cur = (current or "").strip().lower()
    if cur == "blocked":
        return cur
    ok = evaluate_criterion(root, criterion)
    if ok:
        return criterion.pass_status
    if criterion.only_promote:
        return cur
    if cur in {"done", "polish"} and not ok:
        return criterion.fail_status
    if cur in {"todo", "qt"} and not ok:
        return cur if cur else criterion.fail_status
    return criterion.fail_status
