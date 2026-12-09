# -*- coding: utf-8 -*-
"""Чекбоксы программ обучения А / Б / ПП / СИЗ / В."""

from __future__ import annotations

from PySide6.QtCore import Signal
from PySide6.QtWidgets import QCheckBox, QHBoxLayout, QWidget

from protocol_docx import (
    PROTOCOL_PROGRAM_CHECKBOX_SHORT,
    PROTOCOL_PROGRAM_DEFS,
    PROTOCOL_PROGRAM_UI_LABELS,
)


class ProgramChecksPanel(QWidget):
    """Минимальный набор программ для MVP."""

    changed = Signal()

    def __init__(self, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        layout = QHBoxLayout(self)
        layout.setContentsMargins(0, 0, 0, 0)
        layout.setSpacing(12)
        self._boxes: dict[str, QCheckBox] = {}
        for key, _sheet, _fb in PROTOCOL_PROGRAM_DEFS:
            label = PROTOCOL_PROGRAM_CHECKBOX_SHORT.get(key, key)
            box = QCheckBox(label)
            tip = PROTOCOL_PROGRAM_UI_LABELS.get(key, "").strip()
            if tip:
                box.setToolTip(tip)
            box.toggled.connect(lambda _checked: self.changed.emit())
            self._boxes[key] = box
            layout.addWidget(box)
        layout.addStretch(1)

    def selected_keys(self) -> list[str]:
        return [k for k, box in self._boxes.items() if box.isChecked()]

    def set_selected_keys(self, keys: list[str]) -> None:
        wanted = set(keys)
        for key, box in self._boxes.items():
            box.setChecked(key in wanted)

    def set_ot_programs_enabled(self, enabled: bool) -> None:
        """Выключить чекбоксы ОТ при техническом протоколе."""
        for box in self._boxes.values():
            box.setEnabled(enabled)
            if not enabled:
                box.setChecked(False)
