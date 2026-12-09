# -*- coding: utf-8 -*-
"""Окно реквизитов Минтруда + выгрузка из журнала."""

from __future__ import annotations

from pathlib import Path

from PySide6.QtCore import Qt
from PySide6.QtWidgets import (
    QPushButton,
    QDialog,
    QDialogButtonBox,
    QFileDialog,
    QFormLayout,
    QHBoxLayout,
    QLabel,
    QLineEdit,
    QListWidget,
    QListWidgetItem,
    QMessageBox,
    QVBoxLayout,
    QWidget,
)

from mintrud_export import default_mintrud_export_filename
from protocol_paths import mintrud_export_output_dir
from ui_pyside6.app.services.forms_catalog import FormsCatalog, FormsCatalogError
from ui_pyside6.app.services.journal_service import JournalService
from ui_pyside6.app.services.mintrud_service import MintrudService, MintrudServiceError
from ui_pyside6.app.services.settings_service import SettingsService
from ui_pyside6.app.services.trained_registry_service import TrainedRegistryService
from ui_pyside6.app.widgets.buttons import style_button, style_dialog_buttons


class MintrudDialog(QDialog):
    """Реквизиты работодателя и выгрузка выбранных записей журнала."""

    def __init__(
        self,
        *,
        db_path: Path | str | None = None,
        parent: QWidget | None = None,
    ) -> None:
        super().__init__(parent)
        self._settings = SettingsService(db_path)
        self._registry = TrainedRegistryService(self._settings)
        self._journal = JournalService(db_path)
        self._mintrud = MintrudService.from_forms_catalog(db_path=db_path)
        self.setWindowTitle("Минтруд")
        self.resize(720, 600)
        self.setMinimumSize(640, 520)
        self._build()
        self._load()

    def _build(self) -> None:
        root = QVBoxLayout(self)
        form = QFormLayout()
        self.inn_employer = QLineEdit()
        self.employer_name = QLineEdit()
        self.inn_org2 = QLineEdit()
        self.org2_name = QLineEdit()
        self.registry_path = QLineEdit()
        form.addRow("ИНН работодателя", self.inn_employer)
        form.addRow("Наименование", self.employer_name)
        form.addRow("ИНН орг. 2", self.inn_org2)
        form.addRow("Наименование орг. 2", self.org2_name)
        reg_row = QHBoxLayout()
        reg_row.addWidget(self.registry_path, stretch=1)
        browse = QPushButton("Реестр…")

        style_button(browse)
        browse.setToolTip("Выбрать выгрузку «Реестр обученных» (.xlsx) с портала Минтруда")
        browse.clicked.connect(self._browse_registry)
        reg_row.addWidget(browse)
        clear_reg = QPushButton("Очистить")

        style_button(clear_reg)
        clear_reg.setToolTip("Убрать путь к файлу реестра")
        clear_reg.clicked.connect(self._clear_registry)
        reg_row.addWidget(clear_reg)
        form.addRow("Файл реестра", reg_row)
        self.registry_status = QLabel()
        self.registry_status.setWordWrap(True)
        form.addRow("", self.registry_status)
        root.addLayout(form)

        root.addWidget(QLabel("Записи журнала для выгрузки:"))
        self.list_widget = QListWidget()
        self.list_widget.setSelectionMode(QListWidget.SelectionMode.ExtendedSelection)
        root.addWidget(self.list_widget, stretch=1)

        actions = QHBoxLayout()
        btn_reload = QPushButton("Обновить список")

        style_button(btn_reload)
        btn_reload.clicked.connect(self._reload_journal)
        btn_export = QPushButton("Выгрузить шаблон…")

        style_button(btn_export, "primary")
        btn_export.clicked.connect(self._export)
        actions.addWidget(btn_reload)
        actions.addWidget(btn_export)
        actions.addStretch(1)
        root.addLayout(actions)

        buttons = QDialogButtonBox(
            QDialogButtonBox.StandardButton.Save | QDialogButtonBox.StandardButton.Close
        )
        style_dialog_buttons(buttons)
        buttons.accepted.connect(self._save)
        buttons.rejected.connect(self.reject)
        root.addWidget(buttons)

    def _browse_registry(self) -> None:
        path, _ = QFileDialog.getOpenFileName(
            self,
            "Реестр обученных",
            "",
            "Excel (*.xlsx);;Все файлы (*.*)",
        )
        if path:
            self.registry_path.setText(path)
            self._refresh_registry_status()

    def _clear_registry(self) -> None:
        self.registry_path.clear()
        self._refresh_registry_status()

    def _refresh_registry_status(self) -> None:
        from mintrud_trained_registry import (
            check_trained_registry_file_access,
            trained_registry_status_user_message,
        )

        raw = self.registry_path.text().strip()
        status = check_trained_registry_file_access(raw)
        self.registry_status.setText(
            trained_registry_status_user_message(status, raw)
        )

    def _load(self) -> None:
        data = self._settings.get_mintrud_employer()
        self.inn_employer.setText(data["inn_employer"])
        self.employer_name.setText(data["employer_name"])
        self.inn_org2.setText(data["inn_org2"])
        self.org2_name.setText(data["org2_name"])
        self.registry_path.setText(data["registry_path"])
        self.registry_status.setText(self._registry.status_message())
        self._reload_journal()

    def _reload_journal(self) -> None:
        self.list_widget.clear()
        for row in self._journal.list_display():
            item = QListWidgetItem(self._journal.format_list_line(row))
            item.setData(int(Qt.ItemDataRole.UserRole), int(row["id"]))
            self.list_widget.addItem(item)

    def _save(self) -> None:
        self._settings.set_mintrud_employer(
            inn_employer=self.inn_employer.text(),
            employer_name=self.employer_name.text(),
            inn_org2=self.inn_org2.text(),
            org2_name=self.org2_name.text(),
            registry_path=self.registry_path.text(),
        )
        idx = self._registry.load_index()
        status = self._registry.status_message()
        self.registry_status.setText(status)
        if self.registry_path.text().strip() and idx is None:
            QMessageBox.warning(
                self,
                "Минтруд",
                "Реквизиты сохранены, но файл реестра не разобран.\n"
                "На первом листе нужны колонки «Номер в реестре» и ФИО.",
            )
            return
        QMessageBox.information(self, "Минтруд", "Реквизиты сохранены в базе.")

    def _export(self) -> None:
        ids = [
            int(item.data(int(Qt.ItemDataRole.UserRole)))
            for item in self.list_widget.selectedItems()
        ]
        if not ids:
            QMessageBox.information(self, "Минтруд", "Выберите записи журнала.")
            return
        suggested = str(
            mintrud_export_output_dir() / default_mintrud_export_filename()
        )
        path_str, _ = QFileDialog.getSaveFileName(
            self,
            "Сохранить шаблон Минтруда",
            suggested,
            "Excel (*.xlsx)",
        )
        if not path_str:
            return
        emp_path, prog_path = self._workbook_paths_for_export()
        try:
            result = self._mintrud.export_selected(
                Path(path_str),
                ids,
                inn_employer=self.inn_employer.text(),
                employer_name=self.employer_name.text(),
                inn_org2=self.inn_org2.text(),
                org2_name=self.org2_name.text(),
                # СНИЛС — Data_base; ID программы — лист V Programs_base
                employees_excel_path=emp_path,
                programs_excel_path=prog_path,
            )
        except (MintrudServiceError, OSError, ValueError) as err:
            QMessageBox.warning(self, "Минтруд", str(err))
            return
        QMessageBox.information(
            self,
            "Минтруд",
            f"Готово.\nExcel: {result.xlsx_path}\nXML: {result.xml_path}",
        )

    def _workbook_paths_for_export(self) -> tuple[Path | None, Path | None]:
        """Пути Data_base (СНИЛС) и Programs_base (лист V → ID программы)."""
        emp_raw = self._settings.get_employees_workbook_override()
        prog_raw = self._settings.get_programs_workbook_override()
        emp_path: Path | None = Path(emp_raw) if emp_raw else None
        prog_path: Path | None = Path(prog_raw) if prog_raw else None
        try:
            catalog = FormsCatalog()
            if emp_path is None:
                emp_path = catalog.employees_workbook_raw()
            if prog_path is None:
                prog_path = catalog.programs_workbook_raw()
        except FormsCatalogError:
            pass
        return emp_path, prog_path
