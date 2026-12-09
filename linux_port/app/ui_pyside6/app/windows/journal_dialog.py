# -*- coding: utf-8 -*-
"""Окно журнала протоколов Qt."""

from __future__ import annotations

from pathlib import Path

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

from protocol_paths import protocols_output_dir
from ui_pyside6.app.mvp_controller import ProtocolMvpController, ProtocolMvpError
from ui_pyside6.app.services.journal_service import JournalService
from ui_pyside6.app.widgets.buttons import style_button, style_dialog_buttons


class JournalDialog(QDialog):
    """Список журнала: обновить / удалить / подставить номера из реестра скопом."""

    def __init__(
        self,
        *,
        journal_service: JournalService,
        protocol_kind: str | None = None,
        controller: ProtocolMvpController | None = None,
        parent: QWidget | None = None,
    ) -> None:
        super().__init__(parent)
        self._journal = journal_service
        self._kind = protocol_kind
        self._ctrl = controller
        if protocol_kind == journal_service.KIND_TECH:
            title = "Журнал протоколов (технические)"
        elif protocol_kind == journal_service.KIND_OT:
            title = "Журнал протоколов (охрана труда)"
        else:
            title = "Журнал протоколов"
        self.setWindowTitle(title)
        self.resize(720, 520)
        self.setMinimumSize(640, 440)
        self._build()
        self.reload()

    def _build(self) -> None:
        root = QVBoxLayout(self)
        root.addWidget(
            QLabel(
                "Записи журнала. Выберите строки и «Из реестра скопом…» — "
                "подставятся номера из файла реестра, протоколы сохранятся в Protokol/."
            )
        )
        self.list_widget = QListWidget()
        self.list_widget.setSelectionMode(QListWidget.SelectionMode.ExtendedSelection)
        root.addWidget(self.list_widget, stretch=1)

        row = QHBoxLayout()
        btn_reload = QPushButton("Обновить")
        style_button(btn_reload)
        btn_reload.clicked.connect(self.reload)
        btn_delete = QPushButton("Удалить выбранные")
        style_button(btn_delete, "danger")
        btn_delete.clicked.connect(self._delete_selected)
        btn_reg = QPushButton("Из реестра скопом…")
        style_button(btn_reg, "primary")
        btn_reg.setToolTip(
            "По выбранным записям: № и дата из журнала, номера из файла реестра, "
            "сохранение ODT в Protokol/ и обновление журнала"
        )
        btn_reg.clicked.connect(self._rebuild_from_registry_bulk)
        if self._ctrl is None or self._kind == JournalService.KIND_TECH:
            btn_reg.setEnabled(False)
        row.addWidget(btn_reload)
        row.addWidget(btn_delete)
        row.addWidget(btn_reg)
        row.addStretch(1)
        root.addLayout(row)

        buttons = QDialogButtonBox(QDialogButtonBox.StandardButton.Close)
        style_dialog_buttons(buttons)
        buttons.rejected.connect(self.reject)
        buttons.accepted.connect(self.accept)
        root.addWidget(buttons)

    def reload(self) -> None:
        self.list_widget.clear()
        rows = self._journal.list_display(self._kind)
        for row in rows:
            line = self._journal.format_list_line(row)
            item = QListWidgetItem(line)
            item.setData(int(Qt.ItemDataRole.UserRole), int(row["id"]))
            self.list_widget.addItem(item)

    def row_count(self) -> int:
        return self.list_widget.count()

    def _selected_ids(self) -> list[int]:
        return [
            int(item.data(int(Qt.ItemDataRole.UserRole)))
            for item in self.list_widget.selectedItems()
        ]

    def _delete_selected(self) -> None:
        ids = self._selected_ids()
        if not ids:
            QMessageBox.information(self, "Журнал", "Выберите запись в списке.")
            return
        answer = QMessageBox.question(
            self,
            "Журнал",
            f"Удалить записей: {len(ids)}?",
        )
        if answer != QMessageBox.StandardButton.Yes:
            return
        deleted = self._journal.delete_by_ids(ids)
        QMessageBox.information(self, "Журнал", f"Удалено записей: {deleted}.")
        self.reload()

    def _rebuild_from_registry_bulk(self) -> None:
        if self._ctrl is None:
            QMessageBox.information(self, "Журнал", "Контроллер не подключён.")
            return
        ids = self._selected_ids()
        if not ids:
            QMessageBox.information(
                self,
                "Журнал",
                "Выберите одну или несколько записей журнала (ОТ).",
            )
            return
        out = protocols_output_dir()
        answer = QMessageBox.question(
            self,
            "Из реестра скопом",
            f"Записей: {len(ids)}.\n\n"
            "Для каждой: номер и дата из журнала, подстановка номеров из файла "
            "реестра, сохранение ODT в папку:\n"
            f"{out}\n\n"
            "Продолжить?",
        )
        if answer != QMessageBox.StandardButton.Yes:
            return
        try:
            result = self._ctrl.rebuild_journal_ids_from_registry(
                ids,
                out_dir=out,
            )
        except (ProtocolMvpError, OSError, ValueError) as err:
            QMessageBox.critical(self, "Из реестра скопом", str(err))
            return
        errors = [it for it in result.items if it.error]
        msg = (
            f"Готово: {result.ok_count} из {len(result.items)}.\n"
            f"Папка протоколов:\n{result.folder}"
        )
        if errors:
            msg += "\n\nОшибки:\n" + "\n".join(
                f"• {it.fio}: {it.error}" for it in errors[:10]
            )
        QMessageBox.information(self, "Из реестра скопом", msg)
        self.reload()
