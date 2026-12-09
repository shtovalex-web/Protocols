# -*- coding: utf-8 -*-
"""Поиск похожих профессий по листу V_PROF (как в tk 1.5.5)."""

from __future__ import annotations

from pathlib import Path

from PySide6.QtCore import Qt, Signal
from PySide6.QtWidgets import (
    QHBoxLayout,
    QLabel,
    QListWidget,
    QListWidgetItem,
    QPushButton,
    QVBoxLayout,
    QWidget,
)

from programs_v_prof import (
    similar_professions_in_v_prof,
    v_prof_search_prefix_display,
)
from ui_pyside6.app.widgets.buttons import style_button


class ProfessionSuggestPanel(QWidget):
    """Список «Похожие профессии» + кнопка «Подставить»."""

    profession_chosen = Signal(str)

    def __init__(self, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        root = QVBoxLayout(self)
        root.setContentsMargins(0, 0, 0, 0)
        root.setSpacing(4)
        self.hint_label = QLabel("")
        self.hint_label.setObjectName("hintLabel")
        self.hint_label.setWordWrap(True)
        root.addWidget(self.hint_label)
        root.addWidget(QLabel("Похожие профессии:"))
        self.list_widget = QListWidget()
        self.list_widget.setMinimumHeight(72)
        self.list_widget.setMaximumHeight(140)
        self.list_widget.itemDoubleClicked.connect(self._on_activate)
        root.addWidget(self.list_widget)
        row = QHBoxLayout()
        row.addStretch(1)
        self.btn_apply = QPushButton("Подставить")
        style_button(self.btn_apply, "primary")
        self.btn_apply.setToolTip(
            "Подставить выбранную профессию из V_PROF в поле должности"
        )
        self.btn_apply.clicked.connect(self._on_apply_clicked)
        row.addWidget(self.btn_apply)
        root.addLayout(row)
        self._candidates: list[str] = []
        self.hide()

    def clear(self) -> None:
        self._candidates.clear()
        self.list_widget.clear()
        self.hint_label.clear()
        self.hide()

    def refresh_from_query(self, programs_path: Path | None, query: str) -> None:
        """Обновить список по тексту должности и пути Programs_base."""
        q = (query or "").strip()
        if not q or programs_path is None or not Path(programs_path).is_file():
            self.clear()
            return
        path = Path(programs_path)
        try:
            found = similar_professions_in_v_prof(path, q, limit=8)
        except OSError:
            self.clear()
            return
        self._candidates = [c.profession for c in found if (c.profession or "").strip()]
        self.list_widget.clear()
        if not self._candidates:
            prefix = v_prof_search_prefix_display(q)
            self.hint_label.setText(
                f"В V_PROF нет похожих на «{q}»"
                + (f" (поиск: {prefix})" if prefix else "")
            )
            self.show()
            return
        prefix = v_prof_search_prefix_display(q)
        self.hint_label.setText(
            f"Сопоставление с V_PROF"
            + (f" · префикс «{prefix}»" if prefix else "")
        )
        for name in self._candidates:
            self.list_widget.addItem(QListWidgetItem(name))
        self.show()

    def _selected_profession(self) -> str:
        item = self.list_widget.currentItem()
        if item is None:
            return ""
        return item.text().strip()

    def _on_activate(self, item: QListWidgetItem) -> None:
        text = item.text().strip()
        if text:
            self.profession_chosen.emit(text)

    def _on_apply_clicked(self) -> None:
        text = self._selected_profession()
        if text:
            self.profession_chosen.emit(text)
        elif self._candidates:
            self.profession_chosen.emit(self._candidates[0])
