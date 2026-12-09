# -*- coding: utf-8 -*-
"""Обновление статусов в ui_pyside6/docs/TRACKING.md по критериям артефактов.

Вызывать только после успешной проверки (verified=True), например из verify_project.
"""

from __future__ import annotations

import re
from dataclasses import dataclass, field
from datetime import date
from pathlib import Path

from ui_pyside6.tracking_criteria import CRITERIA, desired_status

_STATUS_CELL_RE = re.compile(
    r"^\|\s*(?P<id>[PQ]\d+)\s*\|(?P<mid>.*?)\|\s*(?P<status>[a-zA-Z_]+)\s*\|(?P<rest>.*)$"
)
_JOURNAL_HEADER = "## D. Журнал правок трекинга"


@dataclass
class TrackingUpdateResult:
    """Итог прохода автообновления."""

    changed: bool
    updates: dict[str, tuple[str, str]] = field(default_factory=dict)
    path: Path | None = None
    skipped_reason: str = ""


def default_tracking_path(root: Path) -> Path:
    return root / "ui_pyside6" / "docs" / "TRACKING.md"


def parse_status_map(text: str) -> dict[str, str]:
    """ID → статус из markdown-таблиц TRACKING."""
    out: dict[str, str] = {}
    for line in text.splitlines():
        m = _STATUS_CELL_RE.match(line.strip())
        if not m:
            continue
        out[m.group("id")] = m.group("status").strip().lower()
    return out


def _replace_status_in_line(line: str, new_status: str) -> str | None:
    m = _STATUS_CELL_RE.match(line.strip())
    if not m:
        return None
    # Сохраняем исходные пробелы в mid/rest по возможности — пересобираем просто.
    mid = m.group("mid")
    rest = m.group("rest")
    item_id = m.group("id")
    return f"| {item_id} |{mid}| {new_status} |{rest}"


def _append_journal(text: str, summary: str) -> str:
    today = date.today().isoformat()
    row = f"| {today} | {summary} |"
    if _JOURNAL_HEADER not in text:
        return (
            text.rstrip()
            + f"\n\n{_JOURNAL_HEADER}\n\n"
            + "| Дата | Что изменили |\n|------|----------------|\n"
            + f"{row}\n"
        )
    lines = text.splitlines(keepends=True)
    out: list[str] = []
    i = 0
    while i < len(lines):
        line = lines[i]
        out.append(line)
        if line.startswith(_JOURNAL_HEADER):
            i += 1
            while i < len(lines) and not lines[i].strip().startswith("|"):
                out.append(lines[i])
                i += 1
            if i < len(lines):
                out.append(lines[i])  # | Дата | ...
                i += 1
            if i < len(lines) and lines[i].strip().startswith("|---"):
                out.append(lines[i])
                i += 1
                out.append(row + "\n")
                out.extend(lines[i:])
                return "".join(out)
            out.append(row + "\n")
            out.extend(lines[i:])
            return "".join(out)
        i += 1
    return "".join(out) + row + "\n"


def apply_tracking_update(
    root: Path,
    *,
    tracking_path: Path | None = None,
    verified: bool = False,
    dry_run: bool = False,
) -> TrackingUpdateResult:
    """Обновить TRACKING.md. Повышение статусов только при verified=True."""
    path = tracking_path or default_tracking_path(root)
    if not path.is_file():
        return TrackingUpdateResult(
            changed=False,
            path=path,
            skipped_reason=f"нет файла: {path}",
        )
    if not verified:
        return TrackingUpdateResult(
            changed=False,
            path=path,
            skipped_reason="пропуск: нужна успешная проверка (verified=True)",
        )

    text = path.read_text(encoding="utf-8")
    current = parse_status_map(text)
    updates: dict[str, tuple[str, str]] = {}

    for criterion in CRITERIA:
        cur = current.get(criterion.item_id)
        if cur is None:
            continue
        new = desired_status(root, criterion, cur)
        if new != cur:
            updates[criterion.item_id] = (cur, new)

    if not updates:
        return TrackingUpdateResult(changed=False, path=path)

    new_lines: list[str] = []
    for line in text.splitlines(keepends=True):
        raw = line.rstrip("\r\n")
        ending = line[len(raw) :]
        m = _STATUS_CELL_RE.match(raw.strip())
        if m and m.group("id") in updates:
            _old, new_st = updates[m.group("id")]
            replaced = _replace_status_in_line(raw, new_st)
            if replaced is not None:
                new_lines.append(replaced + ending)
                continue
        new_lines.append(line)

    new_text = "".join(new_lines)
    parts = [f"{iid}: {a}→{b}" for iid, (a, b) in sorted(updates.items())]
    summary = "автообновление после проверки: " + ", ".join(parts)
    new_text = _append_journal(new_text, summary)

    if not dry_run:
        path.write_text(new_text, encoding="utf-8", newline="\n")

    return TrackingUpdateResult(changed=True, updates=updates, path=path)


def update_tracking_after_verify(root: Path) -> TrackingUpdateResult:
    """Точка входа для verify_project / CLI."""
    return apply_tracking_update(root, verified=True)
