# -*- coding: utf-8 -*-
"""Список сотрудников с фильтром и группами по подразделениям (как tk 1.5.5)."""

from __future__ import annotations

from PySide6.QtCore import Qt, Signal
from PySide6.QtWidgets import (
    QHBoxLayout,
    QLabel,
    QLineEdit,
    QListWidget,
    QListWidgetItem,
    QVBoxLayout,
    QWidget,
)

from employees_io import (
    EmployeeRecord,
    listbox_label_for_employee,
    listbox_subdivision_header,
    sort_employees_by_subdivision_then_fio,
    subdivision_group_key,
)

# UserRole: EmployeeRecord; +1: "header"|"employee"; +2: subdivision key
_ROLE_EMP = int(Qt.ItemDataRole.UserRole)
_ROLE_KIND = _ROLE_EMP + 1
_ROLE_SUB_KEY = _ROLE_EMP + 2


def employee_list_label(emp: EmployeeRecord) -> str:
    """Подпись строки списка (без группировки) — для совместимости."""
    return listbox_label_for_employee(emp, grouped_by_subdivision=False)


class EmployeeListPanel(QWidget):
    """Фильтр + QListWidget с заголовками подразделений (свёртка по клику)."""

    selection_changed = Signal()
    filter_changed = Signal(str)

    def __init__(self, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self._employees: list[EmployeeRecord] = []
        self._collapsed: set[str] = set()

        root = QVBoxLayout(self)
        root.setContentsMargins(0, 0, 0, 0)
        root.setSpacing(8)

        row = QHBoxLayout()
        row.addWidget(QLabel("Поиск:"))
        self.filter_edit = QLineEdit()
        self.filter_edit.setPlaceholderText("ФИО, должность, подразделение…")
        self.filter_edit.setToolTip(
            "Фильтр по ФИО, должности, подразделению. Ctrl+F — фокус в это поле."
        )
        self.filter_edit.textChanged.connect(self._on_filter)
        row.addWidget(self.filter_edit, stretch=1)
        root.addLayout(row)

        self.list_widget = QListWidget()
        self.list_widget.setSelectionMode(QListWidget.SelectionMode.ExtendedSelection)
        self.list_widget.setToolTip(
            "Сотрудники по подразделениям: щёлкните «▾ название (N)» — "
            "свернуть/развернуть группу. Ctrl/Shift — несколько строк."
        )
        self.list_widget.itemSelectionChanged.connect(self.selection_changed.emit)
        self.list_widget.itemClicked.connect(self._on_item_clicked)
        root.addWidget(self.list_widget, stretch=1)
        self._compact = False

        self.count_label = QLabel("0")
        self.count_label.setObjectName("hintLabel")
        root.addWidget(self.count_label)

    def set_employees(self, employees: list[EmployeeRecord]) -> None:
        self._employees = list(employees)
        sort_employees_by_subdivision_then_fio(self._employees)
        self.refresh()

    def filter_text(self) -> str:
        return self.filter_edit.text()

    def set_filter_text(self, text: str) -> None:
        self.filter_edit.setText(text)

    def _on_filter(self, text: str) -> None:
        self.filter_changed.emit(text)
        self.refresh()

    def is_header_item(self, item: QListWidgetItem | None) -> bool:
        if item is None:
            return False
        return item.data(_ROLE_KIND) == "header"

    def toggle_subdivision_collapse(self, item: QListWidgetItem | None) -> None:
        """Свернуть/развернуть группу по заголовку (для UI и тестов)."""
        if not self.is_header_item(item):
            return
        assert item is not None
        key = str(item.data(_ROLE_SUB_KEY) or "")
        if not key:
            return
        if key in self._collapsed:
            self._collapsed.discard(key)
        else:
            self._collapsed.add(key)
        self.refresh()

    def _on_item_clicked(self, item: QListWidgetItem) -> None:
        if self.is_header_item(item):
            self.toggle_subdivision_collapse(item)

    def _filtered_employees(self) -> list[EmployeeRecord]:
        needle = " ".join(self.filter_edit.text().casefold().split())
        out: list[EmployeeRecord] = []
        for emp in self._employees:
            hay = " ".join(
                [
                    emp.fio or "",
                    emp.profession or "",
                    emp.subdivision or "",
                    emp.profession2 or "",
                ]
            ).casefold()
            if needle and needle not in hay:
                continue
            out.append(emp)
        return out

    def refresh(self) -> None:
        prev = self.selected_employees()
        prev_keys = {(e.fio, e.profession, e.subdivision, e.profession2) for e in prev}

        filtered = self._filtered_employees()
        groups: dict[str, list[EmployeeRecord]] = {}
        group_order: list[str] = []
        for emp in filtered:
            key = subdivision_group_key(emp.subdivision)
            if key not in groups:
                groups[key] = []
                group_order.append(key)
            groups[key].append(emp)

        self.list_widget.blockSignals(True)
        self.list_widget.clear()
        shown = 0
        for sub_key in group_order:
            members = groups[sub_key]
            sub_display = (members[0].subdivision or "").strip()
            collapsed = sub_key in self._collapsed
            header = QListWidgetItem(
                listbox_subdivision_header(
                    sub_display, len(members), collapsed=collapsed
                )
            )
            header.setData(_ROLE_KIND, "header")
            header.setData(_ROLE_SUB_KEY, sub_key)
            header.setFlags(
                Qt.ItemFlag.ItemIsEnabled
            )  # не selectable — только клик
            self.list_widget.addItem(header)
            if collapsed:
                continue
            for emp in members:
                item = QListWidgetItem(
                    listbox_label_for_employee(emp, grouped_by_subdivision=True)
                )
                item.setData(_ROLE_EMP, emp)
                item.setData(_ROLE_KIND, "employee")
                self.list_widget.addItem(item)
                shown += 1
                key = (emp.fio, emp.profession, emp.subdivision, emp.profession2)
                if key in prev_keys:
                    item.setSelected(True)
        self.list_widget.blockSignals(False)

        total = len(self._employees)
        self.count_label.setText(f"Показано: {shown} из {total}")
        self.selection_changed.emit()

    def selected_employees(self) -> list[EmployeeRecord]:
        result: list[EmployeeRecord] = []
        for item in self.list_widget.selectedItems():
            if self.is_header_item(item):
                continue
            emp = item.data(_ROLE_EMP)
            if isinstance(emp, EmployeeRecord):
                result.append(emp)
        return result

    def count(self) -> int:
        """Число видимых строк сотрудников (без заголовков групп)."""
        n = 0
        for i in range(self.list_widget.count()):
            item = self.list_widget.item(i)
            if item is not None and not self.is_header_item(item):
                n += 1
        return n

    def set_compact(self, compact: bool) -> None:
        """Сжать список (тех. протокол) или вернуть обычную высоту."""
        self._compact = bool(compact)
        if self._compact:
            self.list_widget.setMaximumHeight(220)
        else:
            self.list_widget.setMaximumHeight(16777215)
