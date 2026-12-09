# -*- coding: utf-8 -*-
"""Окно «Настройки и данные» — паритет вкладок с tk 1.5.5."""

from __future__ import annotations

import os
import sys
from collections.abc import Callable
from pathlib import Path

from PySide6.QtWidgets import (
    QCheckBox,
    QComboBox,
    QDialog,
    QDialogButtonBox,
    QFileDialog,
    QFormLayout,
    QHBoxLayout,
    QLabel,
    QLineEdit,
    QMessageBox,
    QTabWidget,
    QVBoxLayout,
    QWidget,
)

from app_paths import application_exe_dir
from docx_template_protection import (
    protect_standard_protocol_templates,
    unprotect_standard_protocol_templates,
)
from employees_io import (
    PROGRAMS_EXCEL_FILENAME,
    EmployeeExcelError,
    copy_program_sheets_from_workbook,
)
from ui_pyside6.app.services.forms_catalog import FormsCatalog, FormsCatalogError
from ui_pyside6.app.services.settings_service import SettingsService
from ui_pyside6.app.services.trained_registry_service import TrainedRegistryService
from ui_pyside6.app.theme import SCHEME_CHOICES as _SCHEME_CHOICES
from ui_pyside6.app.widgets.buttons import make_button, style_dialog_buttons
from ui_pyside6.app.widgets.section import make_section
from ui_pyside6.app.windows.text_help_dialog import TextHelpDialog


class SettingsDialog(QDialog):
    """Вкладки «Файлы данных / Шаблоны / Прочее» как в tk ProtocolOOT 1.5.5."""

    def __init__(
        self,
        *,
        settings_service: SettingsService,
        parent: QWidget | None = None,
        on_reload_employees: Callable[[], None] | None = None,
        on_add_employee: Callable[[], None] | None = None,
        on_open_archive: Callable[[], None] | None = None,
        on_open_journal_ot: Callable[[], None] | None = None,
        on_open_journal_tech: Callable[[], None] | None = None,
        on_clear_journals: Callable[[], None] | None = None,
        on_apply_scheme: Callable[[str], None] | None = None,
        initial_registry_no: str = "",
        initial_extra_theme: str = "",
    ) -> None:
        super().__init__(parent)
        self._settings = settings_service
        self._registry = TrainedRegistryService(settings_service)
        self._on_reload_employees = on_reload_employees
        self._on_add_employee = on_add_employee
        self._on_open_archive = on_open_archive
        self._on_open_journal_ot = on_open_journal_ot
        self._on_open_journal_tech = on_open_journal_tech
        self._on_clear_journals = on_clear_journals
        self._on_apply_scheme = on_apply_scheme
        self._initial_registry_no = initial_registry_no
        self._initial_extra_theme = initial_extra_theme
        self.setWindowTitle("Настройки и данные")
        self.resize(720, 560)
        self.setMinimumSize(640, 480)
        self._build()
        self._load()

    def _build(self) -> None:
        root = QVBoxLayout(self)
        tabs = QTabWidget()
        root.addWidget(tabs)

        # === Файлы данных ===
        data = QWidget()
        data_layout = QVBoxLayout(data)
        emp_box, emp_layout = make_section("Файл данных (сотрудники)")
        emp_btns = QHBoxLayout()
        btn_reload = make_button("Загрузить из файла")
        btn_reload.setToolTip(
            "Перечитать сотрудников из комплекта Qt (Формы/<версия>/): "
            ".ods или .xlsx"
        )
        btn_reload.clicked.connect(self._reload_employees)
        emp_btns.addWidget(btn_reload)
        btn_pick_emp = make_button("Файл сотрудников…")
        btn_pick_emp.setToolTip("Data_base.ods или Data_base.xlsx")
        btn_pick_emp.clicked.connect(self._pick_employees)
        emp_btns.addWidget(btn_pick_emp)
        btn_export_emp = make_button("Выгрузить базу сотрудников…")
        btn_export_emp.setToolTip(
            "Скопировать текущую базу рядом с программой (Data_base.xlsx) "
            "и в forms_qt/<версия>/; путь в настройках — у исполняемого файла"
        )
        btn_export_emp.clicked.connect(self._export_employees_workbook)
        emp_btns.addWidget(btn_export_emp)
        btn_add = make_button("Добавить сотрудника…")
        btn_add.clicked.connect(self._add_employee)
        emp_btns.addWidget(btn_add)
        btn_archive = make_button("Архив сотрудников…")
        btn_archive.clicked.connect(self._open_archive)
        emp_btns.addWidget(btn_archive)
        emp_btns.addStretch(1)
        emp_layout.addLayout(emp_btns)
        self.lbl_employees = QLabel()
        self.lbl_employees.setObjectName("hintLabel")
        self.lbl_employees.setWordWrap(True)
        emp_layout.addWidget(self.lbl_employees)
        data_layout.addWidget(emp_box)

        prog_box, prog_layout = make_section("Справочник программ обучения")
        prog_btns = QHBoxLayout()
        btn_pick_prog = make_button("Файл программ…")
        btn_pick_prog.setToolTip("Programs_base.ods или Programs_base.xlsx")
        btn_pick_prog.clicked.connect(self._pick_programs)
        prog_btns.addWidget(btn_pick_prog)
        btn_export_prog = make_button("Выгрузить справочник программ…")
        btn_export_prog.setToolTip(
            "Скопировать Programs_base рядом с программой и в forms_qt/<версия>/"
        )
        btn_export_prog.clicked.connect(self._export_programs_workbook)
        prog_btns.addWidget(btn_export_prog)
        btn_export = make_button("Вынести листы из Data_base…")
        btn_export.setToolTip(
            "Из объединённого Excel/ODS — в отдельный справочник программ "
            "(служебная операция; канон Qt — Programs_base.ods)"
        )
        btn_export.clicked.connect(self._export_program_sheets)
        prog_btns.addWidget(btn_export)
        prog_btns.addStretch(1)
        prog_layout.addLayout(prog_btns)
        self.lbl_programs = QLabel()
        self.lbl_programs.setObjectName("hintLabel")
        self.lbl_programs.setWordWrap(True)
        prog_layout.addWidget(self.lbl_programs)
        data_layout.addWidget(prog_box)
        data_layout.addStretch(1)
        tabs.addTab(data, "Файлы данных")

        # === Шаблоны ===
        tpl = QWidget()
        tpl_layout = QVBoxLayout(tpl)
        tpl_layout.setContentsMargins(4, 8, 4, 4)
        tpl_box, tpl_inner = make_section("Шаблон протокола", top_spacer_px=16)
        tr = QHBoxLayout()
        tr.setSpacing(8)
        btn_pick_tpl = make_button("Выбрать шаблон")
        btn_pick_tpl.setToolTip("Свой бланк .odt вместо комплекта Формы/<версия>/")
        btn_pick_tpl.clicked.connect(self._pick_ot_template)
        tr.addWidget(btn_pick_tpl)
        btn_vars = make_button("Переменные шаблона")
        btn_vars.clicked.connect(self._show_template_variables)
        tr.addWidget(btn_vars)
        self.protect_check = QCheckBox("Защита .docx-шаблонов")
        self.protect_check.setToolTip(
            "Только для легаси .docx в папке программы. Комплект Qt — .odt в Формы/."
        )
        tr.addWidget(self.protect_check)
        tr.addStretch(1)
        tpl_inner.addLayout(tr)
        self.lbl_ot_template = QLabel()
        self.lbl_ot_template.setObjectName("hintLabel")
        self.lbl_ot_template.setWordWrap(True)
        tpl_inner.addWidget(self.lbl_ot_template)
        prot = QHBoxLayout()
        btn_prot = make_button("Включить защиту шаблонов…")
        btn_prot.clicked.connect(self._protect_templates)
        prot.addWidget(btn_prot)
        btn_unprot = make_button("Снять защиту (для правки)…")
        btn_unprot.clicked.connect(self._unprotect_templates)
        prot.addWidget(btn_unprot)
        btn_folder = make_button("Папка шаблона…")
        btn_folder.clicked.connect(self._open_template_folder)
        prot.addWidget(btn_folder)
        prot.addStretch(1)
        tpl_inner.addLayout(prot)
        tech = QHBoxLayout()
        btn_tech = make_button("Шаблон тех. протокола…")
        btn_tech.setToolTip(
            "Свой тех. бланк (.odt предпочтительно). Пустой/битый путь → "
            "default_protocol_tehnicheskiy.odt из Формы/<версия>/"
        )
        btn_tech.clicked.connect(self._browse_tech)
        tech.addWidget(btn_tech)
        btn_clear_tech = make_button("Сброс тех. шаблона")
        btn_clear_tech.clicked.connect(self._clear_tech)
        tech.addWidget(btn_clear_tech)
        tech.addStretch(1)
        tpl_inner.addLayout(tech)
        self.lbl_tech_template = QLabel()
        self.lbl_tech_template.setObjectName("hintLabel")
        self.lbl_tech_template.setWordWrap(True)
        tpl_inner.addWidget(self.lbl_tech_template)
        self.tech_path_edit = QLineEdit()
        self.tech_path_edit.setVisible(False)
        tpl_inner.addWidget(self.tech_path_edit)
        tpl_layout.addWidget(tpl_box)
        tpl_layout.addStretch(1)
        tabs.addTab(tpl, "Шаблоны")

        # === Прочее ===
        more = QWidget()
        more_layout = QVBoxLayout(more)

        reg_box, reg_layout = make_section(
            "Реестр обученных (выгрузка с сайта Минтруда)"
        )
        reg_btns = QHBoxLayout()
        btn_reg = make_button("Выбрать файл…")
        btn_reg.clicked.connect(self._browse_registry)
        reg_btns.addWidget(btn_reg)
        btn_reg_clear = make_button("Сбросить")
        btn_reg_clear.clicked.connect(self._clear_registry)
        reg_btns.addWidget(btn_reg_clear)
        reg_btns.addStretch(1)
        reg_layout.addLayout(reg_btns)
        self.registry_edit = QLineEdit()
        self.registry_edit.setVisible(False)
        reg_layout.addWidget(self.registry_edit)
        self.lbl_registry = QLabel()
        self.lbl_registry.setObjectName("hintLabel")
        self.lbl_registry.setWordWrap(True)
        reg_layout.addWidget(self.lbl_registry)
        more_layout.addWidget(reg_box)

        fill_box, fill_outer = make_section("Дополнительно при заполнении")
        fill_form = QFormLayout()
        self.registry_no_edit = QLineEdit()
        self.registry_no_edit.setPlaceholderText(
            "Регистрационный номер (вручную, если нет в файле реестра)"
        )
        fill_form.addRow("Регистрационный номер", self.registry_no_edit)
        self.extra_theme_edit = QLineEdit()
        fill_form.addRow("Доп. тема / строка для .txt", self.extra_theme_edit)
        fill_outer.addLayout(fill_form)
        more_layout.addWidget(fill_box)

        ui_box, ui_outer = make_section("Оформление интерфейса")
        ui_form = QFormLayout()
        self.scheme_combo = QComboBox()
        for sid, label in _SCHEME_CHOICES:
            self.scheme_combo.addItem(label, sid)
        ui_form.addRow("Цветовая схема", self.scheme_combo)
        apply_row = QHBoxLayout()
        btn_apply_scheme = make_button("Применить схему", role="primary")
        btn_apply_scheme.clicked.connect(self._apply_scheme_now)
        apply_row.addWidget(btn_apply_scheme)
        apply_row.addStretch(1)
        ui_form.addRow(apply_row)
        hint_ui = QLabel(
            "Тот же выбор — меню «Вид» → «Цветовая схема». "
            "Каждая схема меняет цвета окон, кнопок и полей."
        )
        hint_ui.setObjectName("hintLabel")
        hint_ui.setWordWrap(True)
        ui_form.addRow(hint_ui)
        ui_outer.addLayout(ui_form)
        more_layout.addWidget(ui_box)

        journal_box, j_outer = make_section("Журналы протоколов")
        j_layout = QHBoxLayout()
        btn_j_ot = make_button("Журнал (охрана труда)…")
        btn_j_ot.clicked.connect(self._open_journal_ot)
        j_layout.addWidget(btn_j_ot)
        btn_j_tech = make_button("Журнал (тех. протоколы)…")
        btn_j_tech.clicked.connect(self._open_journal_tech)
        j_layout.addWidget(btn_j_tech)
        btn_j_clear = make_button("Очистить все журналы…", role="danger")
        btn_j_clear.clicked.connect(self._clear_journals)
        j_layout.addWidget(btn_j_clear)
        j_layout.addStretch(1)
        j_outer.addLayout(j_layout)
        more_layout.addWidget(journal_box)
        more_layout.addStretch(1)
        tabs.addTab(more, "Прочее")

        buttons = QDialogButtonBox(
            QDialogButtonBox.StandardButton.Save | QDialogButtonBox.StandardButton.Cancel
        )
        style_dialog_buttons(buttons)
        buttons.accepted.connect(self._save)
        buttons.rejected.connect(self.reject)
        root.addWidget(buttons)

    # === Пути / подписи ===

    def _default_employees_path(self) -> Path | None:
        try:
            return FormsCatalog().employees_workbook_raw()
        except (FormsCatalogError, OSError, FileNotFoundError):
            return None

    def _default_programs_path(self) -> Path | None:
        try:
            return FormsCatalog().programs_workbook_raw()
        except (FormsCatalogError, OSError, FileNotFoundError):
            return None

    def _default_ot_template(self) -> Path | None:
        try:
            return FormsCatalog().protocol_template_raw(technical=False)
        except (FormsCatalogError, OSError, FileNotFoundError):
            return None

    def _resolved_employees(self) -> Path | None:
        raw = self._settings.get_employees_workbook_override()
        if raw:
            return Path(raw)
        return self._default_employees_path()

    def _resolved_programs(self) -> Path | None:
        raw = self._settings.get_programs_workbook_override()
        if raw:
            return Path(raw)
        return self._default_programs_path()

    def _resolved_ot_template(self) -> Path | None:
        raw = self._settings.get_protocol_template_ot_override()
        if raw:
            return Path(raw)
        return self._default_ot_template()

    def _refresh_path_labels(self) -> None:
        emp = self._resolved_employees()
        if emp is None:
            self.lbl_employees.setText("Файл сотрудников не найден (каталог «Формы»).")
        else:
            from ui_pyside6.app import APP_PACKAGE_VERSION

            src = (
                "выбранный файл"
                if self._settings.get_employees_workbook_override()
                else f"комплект Qt {APP_PACKAGE_VERSION}"
            )
            self.lbl_employees.setText(f"{src}: {emp}")

        prog = self._resolved_programs()
        if prog is None:
            self.lbl_programs.setText("Файл программ не найден (Формы/<версия>/).")
        else:
            from ui_pyside6.app import APP_PACKAGE_VERSION

            src = (
                "выбранный файл"
                if self._settings.get_programs_workbook_override()
                else f"комплект Qt {APP_PACKAGE_VERSION}"
            )
            self.lbl_programs.setText(f"{src}: {prog}")

        ot = self._resolved_ot_template()
        if ot is None:
            self.lbl_ot_template.setText("Шаблон ОТ не найден.")
        else:
            from ui_pyside6.app import APP_PACKAGE_VERSION

            src = (
                "выбранный файл"
                if self._settings.get_protocol_template_ot_override()
                else f"комплект Qt {APP_PACKAGE_VERSION}"
            )
            self.lbl_ot_template.setText(f"Шаблон ОТ / общий ({src}): {ot}")

        tech = self.tech_path_edit.text().strip()
        if tech:
            self.lbl_tech_template.setText(f"Тех. шаблон: {tech}")
        else:
            try:
                p = FormsCatalog().protocol_template_raw(technical=True)
                self.lbl_tech_template.setText(f"Тех. шаблон (по умолчанию): {p}")
            except (FormsCatalogError, OSError, FileNotFoundError):
                self.lbl_tech_template.setText("Тех. шаблон: не задан.")

    # === Действия: файлы ===

    def _pick_employees(self) -> None:
        path, _ = QFileDialog.getOpenFileName(
            self,
            "Файл с базой сотрудников (комплект Qt)",
            "",
            "Таблицы (*.ods *.xlsx);;OpenDocument (*.ods);;Excel (*.xlsx);;Все файлы (*.*)",
        )
        if not path:
            return
        self._settings.set_employees_workbook_override(path)
        self._refresh_path_labels()
        self._reload_employees()

    def _export_employees_workbook(self) -> None:
        """Выгрузить текущую базу рядом с exe и копию в forms_qt."""
        from ui_pyside6.app.services.user_workbooks import export_employees_workbook

        src = self._resolved_employees()
        if src is None or not src.is_file():
            QMessageBox.warning(
                self,
                "Выгрузка базы сотрудников",
                "Сначала укажите существующий файл сотрудников.",
            )
            return
        try:
            result = export_employees_workbook(src)
        except (OSError, FileNotFoundError, EmployeeExcelError) as err:
            QMessageBox.critical(self, "Выгрузка базы сотрудников", str(err))
            return
        self._settings.set_employees_workbook_override(str(result.beside_exe))
        self._refresh_path_labels()
        if self._on_reload_employees is not None:
            self._on_reload_employees()
        qt_line = (
            f"\nКопия forms_qt:\n{result.forms_qt_copy}"
            if result.forms_qt_copy is not None
            else "\n(копия в forms_qt не создана)"
        )
        QMessageBox.information(
            self,
            "Выгрузка базы сотрудников",
            f"Источник:\n{result.source}\n\n"
            f"Рабочий файл у программы:\n{result.beside_exe}"
            f"{qt_line}\n\n"
            "Ссылка в настройках указывает на файл рядом с исполняемым.",
        )

    def _pick_programs(self) -> None:
        path, _ = QFileDialog.getOpenFileName(
            self,
            "Файл справочника программ (V, V_PROF, …)",
            "",
            "Таблицы (*.ods *.xlsx);;OpenDocument (*.ods);;Excel (*.xlsx);;Все файлы (*.*)",
        )
        if not path:
            return
        self._settings.set_programs_workbook_override(path)
        self._refresh_path_labels()

    def _export_programs_workbook(self) -> None:
        from ui_pyside6.app.services.user_workbooks import export_programs_workbook

        src = self._resolved_programs()
        if src is None or not src.is_file():
            QMessageBox.warning(
                self,
                "Выгрузка программ",
                "Сначала укажите существующий файл Programs_base.",
            )
            return
        try:
            result = export_programs_workbook(src)
        except (OSError, FileNotFoundError) as err:
            QMessageBox.critical(self, "Выгрузка программ", str(err))
            return
        self._settings.set_programs_workbook_override(str(result.beside_exe))
        self._refresh_path_labels()
        qt_line = (
            f"\nКопия forms_qt:\n{result.forms_qt_copy}"
            if result.forms_qt_copy is not None
            else ""
        )
        QMessageBox.information(
            self,
            "Выгрузка программ",
            f"Рабочий файл у программы:\n{result.beside_exe}{qt_line}",
        )

    def _export_program_sheets(self) -> None:
        src, _ = QFileDialog.getOpenFileName(
            self,
            "Исходный объединённый Excel (с листами программ)",
            "",
            "Excel (*.xlsx);;Все файлы (*.*)",
        )
        if not src:
            return
        dst, _ = QFileDialog.getSaveFileName(
            self,
            "Сохранить справочник программ как",
            PROGRAMS_EXCEL_FILENAME,
            "Excel (*.xlsx);;Все файлы (*.*)",
        )
        if not dst:
            return
        try:
            copy_program_sheets_from_workbook(Path(src), Path(dst))
        except EmployeeExcelError as err:
            QMessageBox.critical(self, "Листы программ", str(err))
            return
        QMessageBox.information(
            self,
            "Готово",
            f"Создан файл программ:\n{dst}\n\n"
            "При необходимости укажите его кнопкой «Файл программ…».",
        )

    def _reload_employees(self) -> None:
        if self._on_reload_employees is None:
            QMessageBox.information(
                self,
                "Сотрудники",
                "Перезагрузка списка доступна из главного окна.",
            )
            return
        self._on_reload_employees()
        QMessageBox.information(self, "Сотрудники", "Список сотрудников обновлён.")

    def _add_employee(self) -> None:
        if self._on_add_employee is None:
            QMessageBox.information(
                self, "Сотрудники", "Добавление доступно из главного окна."
            )
            return
        self._on_add_employee()
        self._refresh_path_labels()

    def _open_archive(self) -> None:
        if self._on_open_archive is not None:
            self._on_open_archive()
        else:
            QMessageBox.information(
                self, "Архив", "Откройте «Администрирование» → «Архив сотрудников…»."
            )

    # === Шаблоны ===

    def _pick_ot_template(self) -> None:
        path, _ = QFileDialog.getOpenFileName(
            self,
            "Выберите шаблон протокола",
            "",
            "ODT / Word / текст (*.odt *.docx *.txt);;Все файлы (*.*)",
        )
        if not path:
            return
        self._settings.set_protocol_template_ot_override(path)
        self._refresh_path_labels()

    def _show_template_variables(self) -> None:
        try:
            from protocol_docx import PROTOCOL_TEMPLATE_VARIABLES_DOC
        except ImportError:
            QMessageBox.warning(self, "Переменные", "Справка недоступна.")
            return
        TextHelpDialog(
            title="Переменные шаблона",
            body=PROTOCOL_TEMPLATE_VARIABLES_DOC,
            parent=self,
        ).exec()

    def _protect_templates(self) -> None:
        self.protect_check.setChecked(True)
        self._settings.set_protect_bundle_templates(True)
        try:
            done = protect_standard_protocol_templates(application_exe_dir())
        except OSError as err:
            QMessageBox.critical(self, "Защита шаблонов", str(err))
            return
        if not done:
            QMessageBox.information(
                self,
                "Защита шаблонов",
                "Стандартные шаблоны (default_protocol*) не найдены в папке программы.",
            )
            return
        QMessageBox.information(
            self,
            "Защита шаблонов",
            "Включена защита «только чтение» для стандартных шаблонов:\n\n"
            + "\n".join(done[:6])
            + ("\n…" if len(done) > 6 else ""),
        )

    def _unprotect_templates(self) -> None:
        active = self._resolved_ot_template()
        msg = "Снять защиту со стандартных шаблонов в папке программы?"
        if active is not None:
            msg += f"\n\nДля формирования используется:\n{active}"
        if (
            QMessageBox.question(self, "Снятие защиты", msg)
            != QMessageBox.StandardButton.Yes
        ):
            return
        extra: list[Path] = []
        if active is not None:
            extra.append(active)
        tech = self.tech_path_edit.text().strip()
        if tech:
            extra.append(Path(tech))
        try:
            ok, err = unprotect_standard_protocol_templates(
                application_exe_dir(),
                extra_paths=extra or None,
            )
        except OSError as exc:
            QMessageBox.critical(self, "Защита шаблонов", str(exc))
            return
        if not ok and not err:
            QMessageBox.information(
                self,
                "Защита шаблонов",
                "Стандартные шаблоны не найдены в папке программы.",
            )
            return
        lines: list[str] = []
        if ok:
            lines.append("Защита снята:\n" + "\n".join(ok))
        if err:
            lines.append(
                "Не удалось (закройте файл и нажмите снова):\n" + "\n".join(err)
            )
        QMessageBox.information(self, "Защита шаблонов", "\n\n".join(lines))

    def _open_template_folder(self) -> None:
        folder: Path | None = None
        ot = self._resolved_ot_template()
        if ot is not None:
            folder = ot.parent
        else:
            try:
                folder = FormsCatalog().forms_dir
            except OSError:
                folder = None
        if folder is None or not folder.is_dir():
            QMessageBox.critical(
                self, "Шаблон протокола", f"Папка не найдена:\n{folder}"
            )
            return
        try:
            if sys.platform == "win32":
                os.startfile(folder)  # noqa: S606
            else:
                import subprocess

                subprocess.run(["xdg-open", str(folder)], check=False)
        except OSError as err:
            QMessageBox.critical(self, "Шаблон протокола", str(err))

    def _browse_tech(self) -> None:
        path, _ = QFileDialog.getOpenFileName(
            self,
            "Технический шаблон",
            "",
            "ODT / Word (*.odt *.docx);;Все файлы (*.*)",
        )
        if path:
            self.tech_path_edit.setText(path)
            self._refresh_path_labels()

    def _clear_tech(self) -> None:
        self.tech_path_edit.clear()
        self._refresh_path_labels()

    # === Прочее ===

    def _browse_registry(self) -> None:
        path, _ = QFileDialog.getOpenFileName(
            self,
            "Выгрузка реестра обученных (Excel)",
            "",
            "Excel (*.xlsx);;Все файлы (*.*)",
        )
        if path:
            self.registry_edit.setText(path)
            self._registry.set_path(path)
            self._refresh_registry_hint()

    def _clear_registry(self) -> None:
        self.registry_edit.clear()
        self._registry.set_path("")
        self._refresh_registry_hint()

    def _refresh_registry_hint(self) -> None:
        from mintrud_trained_registry import (
            check_trained_registry_file_access,
            trained_registry_status_user_message,
        )

        raw = self.registry_edit.text().strip()
        if not raw:
            self.lbl_registry.setText(
                "Файл не выбран — в протокол идут только номера из поля вручную."
            )
            return
        status = check_trained_registry_file_access(raw)
        self.lbl_registry.setText(trained_registry_status_user_message(status, raw))

    def _apply_scheme_now(self) -> None:
        sid = str(self.scheme_combo.currentData() or "nordic")
        self._settings.set_ui_color_scheme(sid)
        if self._on_apply_scheme is not None:
            self._on_apply_scheme(sid)

    def _open_journal_ot(self) -> None:
        if self._on_open_journal_ot is not None:
            self._on_open_journal_ot()
        else:
            QMessageBox.information(self, "Журнал", "Журнал не подключён.")

    def _open_journal_tech(self) -> None:
        if self._on_open_journal_tech is not None:
            self._on_open_journal_tech()
        else:
            QMessageBox.information(self, "Журнал", "Журнал не подключён.")

    def _clear_journals(self) -> None:
        if self._on_clear_journals is None:
            QMessageBox.information(self, "Журналы", "Очистка недоступна.")
            return
        if (
            QMessageBox.question(
                self,
                "Очистка журналов",
                "Удалить все записи обоих журналов протоколов "
                "(охрана труда и тех. протоколы)?\n\nДействие нельзя отменить.",
            )
            != QMessageBox.StandardButton.Yes
        ):
            return
        self._on_clear_journals()

    def _load(self) -> None:
        cur = self._settings.get_ui_color_scheme()
        idx = self.scheme_combo.findData(cur)
        self.scheme_combo.setCurrentIndex(idx if idx >= 0 else 0)
        self.protect_check.setChecked(self._settings.get_protect_bundle_templates())
        self.tech_path_edit.setText(self._settings.get_tech_protocol_template_path())
        self.registry_edit.setText(self._registry.get_path_raw())
        self.registry_no_edit.setText(self._initial_registry_no)
        self.extra_theme_edit.setText(self._initial_extra_theme)
        self._refresh_registry_hint()
        self._refresh_path_labels()

    def _save(self) -> None:
        sid = str(self.scheme_combo.currentData() or "nordic")
        self._settings.set_ui_color_scheme(sid)
        self._settings.set_protect_bundle_templates(self.protect_check.isChecked())
        self._settings.set_tech_protocol_template_path(self.tech_path_edit.text())
        self._registry.set_path(self.registry_edit.text())
        if self.protect_check.isChecked():
            try:
                protect_standard_protocol_templates(application_exe_dir())
            except OSError:
                pass
        self.accept()

    def scheme_id(self) -> str:
        return str(self.scheme_combo.currentData() or "nordic")

    def manual_registry_no(self) -> str:
        return self.registry_no_edit.text().strip()

    def extra_theme(self) -> str:
        return self.extra_theme_edit.text().strip()
