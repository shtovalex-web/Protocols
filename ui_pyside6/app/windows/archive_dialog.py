# -*- coding: utf-8 -*-
"""Окно архива сотрудников (восстановление записей)."""

from __future__ import annotations

from PySide6.QtCore import Qt
from PySide6.QtWidgets import (
    QPushButton,
    QDialog,
    QDialogButtonBox,
    QHBoxLayout,
    QLabel,
    QListWidget,
    QListWidgetItem,
    QMessageBox,
    QVBoxLayout,
    QWidget,
)

from employees_io import EmployeeExcelError
from ui_pyside6.app.services.employees_service import EmployeesService
from ui_pyside6.app.services.forms_catalog import FormsCatalog, FormsCatalogError
from ui_pyside6.app.widgets.buttons import style_button, style_dialog_buttons


class ArchiveDialog(QDialog):
    """Список архива + восстановление выбранных."""

    def __init__(
        self,
        *,
        employees_service: EmployeesService | None = None,
        parent: QWidget | None = None,
    ) -> None:
        super().__init__(parent)
        self.setWindowTitle("Архив сотрудников")
        self.resize(560, 420)
        try:
            self._svc = employees_service or EmployeesService.from_forms_catalog(
                FormsCatalog()
            )
        except (FormsCatalogError, OSError):
            self._svc = None
        self._build()
        self.reload()

    def _build(self) -> None:
        root = QVBoxLayout(self)
        root.addWidget(QLabel("Записи на листе архива:"))
        self.list_widget = QListWidget()
        self.list_widget.setSelectionMode(QListWidget.SelectionMode.ExtendedSelection)
        root.addWidget(self.list_widget, stretch=1)
        row = QHBoxLayout()
        btn_reload = QPushButton("Обновить")

        style_button(btn_reload)
        btn_reload.clicked.connect(self.reload)
        btn_restore = QPushButton("Восстановить выбранных")

        style_button(btn_restore, "primary")
        btn_restore.clicked.connect(self._restore)
        row.addWidget(btn_reload)
        row.addWidget(btn_restore)
        row.addStretch(1)
        root.addLayout(row)
        buttons = QDialogButtonBox(QDialogButtonBox.StandardButton.Close)
        style_dialog_buttons(buttons)
        buttons.rejected.connect(self.reject)
        buttons.accepted.connect(self.accept)
        root.addWidget(buttons)

    def reload(self) -> None:
        self.list_widget.clear()
        if self._svc is None:
            self.list_widget.addItem("Книга сотрудников недоступна.")
            return
        try:
            entries = self._svc.list_archived()
        except (EmployeeExcelError, OSError) as err:
            self.list_widget.addItem(str(err))
            return
        for entry in entries:
            emp = entry.record
            label = f"{emp.fio} · {emp.profession} · {emp.subdivision}".strip(" ·")
            item = QListWidgetItem(label or "—")
            item.setData(int(Qt.ItemDataRole.UserRole), entry)
            self.list_widget.addItem(item)

    def _restore(self) -> None:
        if self._svc is None:
            QMessageBox.warning(self, "Архив", "Книга сотрудников недоступна.")
            return
        entries = [
            item.data(int(Qt.ItemDataRole.UserRole))
            for item in self.list_widget.selectedItems()
        ]
        entries = [e for e in entries if e is not None]
        if not entries:
            QMessageBox.information(self, "Архив", "Выберите записи.")
            return
        try:
            n = self._svc.restore_entries(entries)
        except (EmployeeExcelError, OSError) as err:
            QMessageBox.warning(self, "Архив", str(err))
            return
        QMessageBox.information(self, "Архив", f"Восстановлено: {n}.")
        self.reload()
