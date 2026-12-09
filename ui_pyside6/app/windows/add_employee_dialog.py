# -*- coding: utf-8 -*-
"""Диалог «Добавить сотрудника» (паритет с tk EmployeeFormDialog)."""

from __future__ import annotations

from PySide6.QtWidgets import (
    QDialog,
    QDialogButtonBox,
    QFormLayout,
    QLineEdit,
    QMessageBox,
    QVBoxLayout,
    QWidget,
)

from employees_io import EmployeeRecord
from ui_pyside6.app.widgets.buttons import style_dialog_buttons


class AddEmployeeDialog(QDialog):
    """ФИО + должность / подразделение / совмещение / СНИЛС."""

    def __init__(self, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self.setWindowTitle("Добавить сотрудника")
        self.resize(460, 280)
        self._record: EmployeeRecord | None = None
        root = QVBoxLayout(self)
        form = QFormLayout()
        self.fio = QLineEdit()
        self.profession = QLineEdit()
        self.subdivision = QLineEdit()
        self.profession2 = QLineEdit()
        self.snils = QLineEdit()
        self.snils.setPlaceholderText("XXX-XXX-XXX XX")
        form.addRow("ФИО", self.fio)
        form.addRow("Должность", self.profession)
        form.addRow("Подразделение", self.subdivision)
        form.addRow("Совмещение", self.profession2)
        form.addRow("СНИЛС", self.snils)
        root.addLayout(form)
        buttons = QDialogButtonBox(
            QDialogButtonBox.StandardButton.Save | QDialogButtonBox.StandardButton.Cancel
        )
        style_dialog_buttons(buttons)
        buttons.accepted.connect(self._accept)
        buttons.rejected.connect(self.reject)
        root.addWidget(buttons)

    def _accept(self) -> None:
        fio = self.fio.text().strip()
        if not fio:
            QMessageBox.warning(self, "Сотрудник", "Укажите ФИО.")
            return
        self._record = EmployeeRecord(
            fio=fio,
            profession=self.profession.text().strip(),
            subdivision=self.subdivision.text().strip(),
            profession2=self.profession2.text().strip(),
            snils=self.snils.text().strip(),
        )
        self.accept()

    def record(self) -> EmployeeRecord | None:
        return self._record
