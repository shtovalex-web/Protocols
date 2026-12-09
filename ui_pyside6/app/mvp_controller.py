# -*- coding: utf-8 -*-
"""Контроллер вертикального среза MVP (без tk / без Qt).

Сценарий: фильтр → выбор → программы → предпросмотр → ODT / PDF → журнал.
"""

from __future__ import annotations

import json
import tempfile
from collections.abc import Callable
from dataclasses import dataclass, field
from pathlib import Path

from bundle_integration import (
    BundleOfficeConvertError,
    export_odt_as_docx,
    export_odt_as_pdf,
)
from employees_io import (
    EmployeeRecord,
    TechVProgramInfo,
    format_fio_filename_surname_initials,
    load_all_tech_v_programs_from_excel,
)
from protocol_docx import (
    PROTOCOL_PROGRAM_DEFS,
    default_protocol_save_filename,
    format_protocol_number_for_template,
    protocol_sequence_start_int,
)
from protocol_paths import (
    load_last_protocol_no,
    protocols_output_dir,
    save_last_protocol_no,
)

from .services.journal_service import JournalService
from .services.protocol_build_service import (
    ProtocolBuildRequest,
    ProtocolBuildResult,
    ProtocolBuildService,
)
from .services.trained_registry_service import TrainedRegistryService
from v_prof_combinations_core import (
    VProfCombinationConfig,
    selection_signature,
)

# Как в tk 1.5.5 (protocol_ui.GRADE_OPTIONS / CHECK_TYPE_OPTIONS).
GRADE_OPTIONS: tuple[str, ...] = ("удовлетворительно", "неудовлетворительно")
_DEFAULT_GRADE = GRADE_OPTIONS[0]
CHECK_TYPE_OPTIONS: tuple[str, ...] = ("плановая", "внеплановая")
_DEFAULT_CHECK_TYPE = CHECK_TYPE_OPTIONS[0]


class ProtocolMvpError(ValueError):
    """Ошибка сценария MVP (нет выбора, программ и т.п.)."""


@dataclass
class BatchItemResult:
    """Итог одного файла в партии «по одному»."""

    fio: str
    protocol_no: str
    odt_path: Path | None = None
    pdf_path: Path | None = None
    journal_id: int | None = None
    error: str | None = None


@dataclass
class BatchResult:
    """Итог партии в папку."""

    folder: Path
    items: list[BatchItemResult] = field(default_factory=list)

    @property
    def ok_count(self) -> int:
        return sum(1 for it in self.items if it.error is None and it.odt_path is not None)


def _norm_filter(text: str) -> str:
    return " ".join((text or "").casefold().split())


def _employee_haystack(emp: EmployeeRecord) -> str:
    parts = [
        emp.fio or "",
        emp.profession or "",
        emp.subdivision or "",
        emp.profession2 or "",
    ]
    return " ".join(parts).casefold()


class ProtocolMvpController:
    """Состояние и действия главного сценария формирования протокола."""

    def __init__(
        self,
        *,
        employees: list[EmployeeRecord] | None = None,
        build_service: ProtocolBuildService | None = None,
        journal_service: JournalService | None = None,
        trained_registry_service: TrainedRegistryService | None = None,
    ) -> None:
        self._employees: list[EmployeeRecord] = list(employees or [])
        self._filter = ""
        self._selected: list[EmployeeRecord] = []
        saved_no = load_last_protocol_no().strip()
        self._protocol_no = saved_no if saved_no else "1"
        self._date_str = ""
        self._program_keys: list[str] = []
        self._grade = _DEFAULT_GRADE
        self._check_type = _DEFAULT_CHECK_TYPE
        self._venue = ""
        self._approver = ""
        self._chair_fio = ""
        self._members_fio = ""
        self._face_sheet_profession = ""
        self._v_prof_combo_config: VProfCombinationConfig | None = None
        self._v_prof_combo_selection_sig: str | None = None
        self._technical_protocol = False
        self._tech_programs: list[TechVProgramInfo] = []
        self._tech_program_index = 0
        self._tech_template_override: Path | None = None
        self._ot_template_override: Path | None = None
        self._programs_workbook: Path | None = None
        self._manual_registry_no = ""
        self._extra_theme = ""
        self._last_preview = ""
        self._last_build: ProtocolBuildResult | None = None
        self._last_odt_path: Path | None = None
        self._last_pdf_path: Path | None = None
        self._last_journal_id: int | None = None
        self.build_service = build_service or ProtocolBuildService.from_forms_catalog()
        self.journal_service = journal_service
        self.trained_registry_service = trained_registry_service

    # === Данные ===

    @property
    def employees(self) -> list[EmployeeRecord]:
        return list(self._employees)

    def set_employees(self, employees: list[EmployeeRecord]) -> None:
        self._employees = list(employees)
        self._selected = [e for e in self._selected if e in self._employees]

    def set_filter(self, text: str) -> None:
        self._filter = text or ""

    def clear_filter(self) -> None:
        self._filter = ""

    @property
    def filter_text(self) -> str:
        return self._filter

    def filtered_employees(self) -> list[EmployeeRecord]:
        needle = _norm_filter(self._filter)
        if not needle:
            return list(self._employees)
        return [e for e in self._employees if needle in _employee_haystack(e)]

    def select_employees(self, employees: list[EmployeeRecord]) -> None:
        self._selected = list(employees)

    @property
    def selected_employees(self) -> list[EmployeeRecord]:
        return list(self._selected)

    def set_protocol_no(self, value: str) -> None:
        self._protocol_no = (value or "").strip() or "1"

    def persist_protocol_no(self) -> None:
        """Сохранить номер в last_protocol_no.json (как в tk)."""
        save_last_protocol_no(self._protocol_no)

    def set_date(self, value: str) -> None:
        self._date_str = (value or "").strip()

    def set_program_keys(self, keys: list[str]) -> None:
        allowed = {k for k, _, _ in PROTOCOL_PROGRAM_DEFS}
        self._program_keys = [k for k in keys if k in allowed]

    def set_grade(self, value: str) -> None:
        raw = (value or "").strip()
        if raw in GRADE_OPTIONS:
            self._grade = raw
        elif not raw:
            self._grade = _DEFAULT_GRADE
        else:
            self._grade = raw

    def set_check_type(self, value: str) -> None:
        raw = (value or "").strip()
        if raw in CHECK_TYPE_OPTIONS:
            self._check_type = raw
        elif not raw:
            self._check_type = _DEFAULT_CHECK_TYPE
        else:
            # неизвестное значение — сохраняем как есть (на случай расширений)
            self._check_type = raw

    @property
    def check_type(self) -> str:
        return self._check_type or _DEFAULT_CHECK_TYPE

    def set_commission_fields(
        self,
        *,
        venue: str = "",
        approver: str = "",
        chair_fio: str = "",
        members_fio: str = "",
    ) -> None:
        """Плейсхолдеры места проверки, приказа и подписей комиссии."""
        self._venue = (venue or "").strip()
        self._approver = (approver or "").strip()
        self._chair_fio = (chair_fio or "").strip()
        self._members_fio = (members_fio or "").strip()

    def set_manual_registry_no(self, value: str) -> None:
        """Ручной рег. номер, если в файле реестра нет записи (как в tk)."""
        self._manual_registry_no = (value or "").strip()

    @property
    def manual_registry_no(self) -> str:
        return self._manual_registry_no

    def set_extra_theme(self, value: str) -> None:
        """Доп. тема / строка для текстового шаблона (как в tk)."""
        self._extra_theme = (value or "").strip()

    @property
    def extra_theme(self) -> str:
        return self._extra_theme

    def set_face_sheet_profession(self, value: str) -> None:
        """Должность с лицевой части / подстановка из V_PROF (как в tk)."""
        self._face_sheet_profession = (value or "").strip()

    @property
    def face_sheet_profession(self) -> str:
        return self._face_sheet_profession

    def set_v_prof_combination_config(
        self, config: VProfCombinationConfig | None
    ) -> None:
        self._v_prof_combo_config = config

    def clear_v_prof_combination_config(self) -> None:
        self._v_prof_combo_config = None
        self._v_prof_combo_selection_sig = None

    def remember_v_prof_selection_signature(
        self, persons: list[EmployeeRecord]
    ) -> None:
        self._v_prof_combo_selection_sig = selection_signature(persons)

    def v_prof_selection_signature_matches(
        self, persons: list[EmployeeRecord]
    ) -> bool:
        return self._v_prof_combo_selection_sig == selection_signature(persons)

    @property
    def v_prof_combination_config(self) -> VProfCombinationConfig | None:
        return self._v_prof_combo_config

    def _v_prof_combo_kwargs(self) -> dict:
        cfg = self._v_prof_combo_config
        if cfg is None:
            return {
                "v_prof_enabled_norm_keys": None,
                "v_prof_enabled_by_fio": None,
                "v_prof_main_by_fio": None,
            }
        return {
            "v_prof_enabled_norm_keys": cfg.global_enabled_norm_keys(),
            "v_prof_enabled_by_fio": cfg.enabled_by_fio,
            "v_prof_main_by_fio": cfg.main_by_fio,
        }

    def _effective_face_sheet_profession(self) -> str | None:
        fs = (self._face_sheet_profession or "").strip()
        if fs:
            return fs
        if self._selected:
            return (self._selected[0].profession or "").strip() or None
        return None

    def set_ot_template_override(self, path: Path | str | None) -> None:
        raw = (str(path) if path is not None else "").strip()
        self._ot_template_override = Path(raw) if raw else None

    def set_programs_workbook(self, path: Path | str | None) -> None:
        raw = (str(path) if path is not None else "").strip()
        self._programs_workbook = Path(raw) if raw else None

    @property
    def programs_workbook(self) -> Path | None:
        return self._programs_workbook

    @property
    def technical_protocol(self) -> bool:
        return self._technical_protocol

    def set_technical_protocol(self, enabled: bool) -> None:
        """Включить режим технического протокола (лист Tech_V, шаблон tehnicheskiy)."""
        self._technical_protocol = bool(enabled)
        if self._technical_protocol:
            self._program_keys = ["TECH"]
        elif self._program_keys == ["TECH"]:
            self._program_keys = []

    def set_tech_programs(self, programs: list[TechVProgramInfo]) -> None:
        self._tech_programs = list(programs)
        if self._tech_programs:
            self._tech_program_index = min(
                self._tech_program_index,
                len(self._tech_programs) - 1,
            )
        else:
            self._tech_program_index = 0

    def select_tech_program(self, index: int) -> None:
        if not self._tech_programs:
            self._tech_program_index = 0
            return
        self._tech_program_index = max(0, min(int(index), len(self._tech_programs) - 1))

    @property
    def tech_programs(self) -> list[TechVProgramInfo]:
        return list(self._tech_programs)

    @property
    def selected_tech_program(self) -> TechVProgramInfo | None:
        if not self._tech_programs:
            return None
        idx = self._tech_program_index
        if idx < 0 or idx >= len(self._tech_programs):
            return self._tech_programs[0]
        return self._tech_programs[idx]

    def load_tech_programs_from_workbook(
        self, path: Path | str
    ) -> list[TechVProgramInfo]:
        """Прочитать все строки листа Tech_V из книги программ."""
        rows = load_all_tech_v_programs_from_excel(Path(path))
        self.set_tech_programs(rows)
        return rows

    def set_tech_template_override(self, path: Path | str | None) -> None:
        raw = str(path or "").strip()
        self._tech_template_override = Path(raw) if raw else None

    @property
    def protocol_no(self) -> str:
        return self._protocol_no

    @property
    def date_str(self) -> str:
        return self._date_str

    @property
    def program_keys(self) -> list[str]:
        return list(self._program_keys)

    @property
    def grade(self) -> str:
        return self._grade

    @property
    def last_preview_text(self) -> str:
        return self._last_preview

    @property
    def last_odt_path(self) -> Path | None:
        return self._last_odt_path

    @property
    def last_pdf_path(self) -> Path | None:
        return self._last_pdf_path

    @property
    def last_docx_path(self) -> Path | None:
        """Совместимость: путь последнего сохранённого файла протокола."""
        return self._last_odt_path

    @property
    def last_journal_id(self) -> int | None:
        return self._last_journal_id

    # === Этап: сборка ===

    def program_titles_for_keys(self, keys: list[str] | None = None) -> list[str]:
        """
        Названия программ для таблицы (как tk 1.5.5):
        B/PP/SIZ — с листов Excel; V — уникальные фрагменты V_PROF без повторов.
        """
        from excel_data_cache import (
            get_cached_b_program_title,
            get_cached_pp_table_title,
            get_cached_siz_table_title,
        )
        from protocol_docx import (
            format_v_program_table_block_title,
            v_program_ordered_unique_parts_global,
        )

        use = keys if keys is not None else self._program_keys
        fallback = {k: fb for k, _, fb in PROTOCOL_PROGRAM_DEFS}
        path = self._programs_workbook
        persons_raw = list(self._selected)
        titles: list[str] = []
        for key in use:
            fb = fallback.get(key, key)
            if path is None or not Path(path).is_file():
                titles.append(fb)
                continue
            try:
                if key == "A":
                    from excel_data_cache import get_cached_a_program_title

                    t = get_cached_a_program_title(Path(path)).strip()
                    titles.append(t if t else fb)
                elif key == "B":
                    t = get_cached_b_program_title(Path(path)).strip()
                    titles.append(t if t else fb)
                elif key == "PP":
                    t = get_cached_pp_table_title(Path(path)).strip()
                    titles.append(t if t else fb)
                elif key == "SIZ":
                    t = get_cached_siz_table_title(Path(path)).strip()
                    titles.append(t if t else fb)
                elif key == "V":
                    parts = v_program_ordered_unique_parts_global(
                        Path(path),
                        persons_raw,
                        face_sheet_profession=self._effective_face_sheet_profession(),
                        persons_row_source=persons_raw,
                        **self._v_prof_combo_kwargs(),
                    )
                    titles.append(format_v_program_table_block_title(parts, fb))
                else:
                    titles.append(fb)
            except (OSError, ValueError, KeyError):
                titles.append(fb)
        return titles

    def _require_ready_for_build(self) -> None:
        if not self._selected:
            raise ProtocolMvpError("Выберите хотя бы одного сотрудника.")
        if self._technical_protocol:
            if self.selected_tech_program is None:
                raise ProtocolMvpError(
                    "Включён технический протокол: выберите программу по листу Tech_V."
                )
        elif not self._program_keys:
            raise ProtocolMvpError("Отметьте хотя бы одну программу обучения.")
        if not self._date_str:
            raise ProtocolMvpError("Укажите дату протокола.")

    def _registry_for_request(
        self,
        *,
        persons: list[EmployeeRecord],
        protocol_no: str,
        titles: list[str],
    ) -> tuple[str, Path | None]:
        """Номера из реестра + путь, если файл доступен (не для тех. протокола)."""
        if self._technical_protocol:
            return "", None
        svc = self.trained_registry_service
        if svc is None:
            return "", None
        path = svc.usable_path()
        if path is None:
            return "", None
        numbers = svc.resolve_numbers_text(
            persons,
            protocol_no=protocol_no,
            date_str=self._date_str,
            program_titles=titles,
            program_keys=list(self._program_keys),
        )
        return numbers, path

    def _tech_fields(self) -> dict[str, str | bool]:
        if not self._technical_protocol:
            return {
                "technical_protocol": False,
                "tech_approver": "",
                "tech_program_name": "",
                "tech_approval_date_raw": "",
            }
        info = self.selected_tech_program
        assert info is not None
        return {
            "technical_protocol": True,
            "tech_approver": info.approver,
            "tech_program_name": info.program_name.strip(),
            "tech_approval_date_raw": info.approval_date_raw,
        }

    def _make_request(self) -> ProtocolBuildRequest:
        self._require_ready_for_build()
        tech = self._tech_fields()
        if self._technical_protocol:
            titles = [str(tech["tech_program_name"])]
            keys = ["TECH"]
            registry_no, reg_path = "", None
        else:
            titles = self.program_titles_for_keys()
            keys = list(self._program_keys)
            registry_no, reg_path = self._registry_for_request(
                persons=list(self._selected),
                protocol_no=self._protocol_no,
                titles=titles,
            )
            if not (registry_no or "").strip() and self._manual_registry_no:
                registry_no = self._manual_registry_no
        theme = "; ".join(titles) if titles else self._extra_theme
        if self._extra_theme and titles:
            theme = f"{theme}; {self._extra_theme}"
        tech_override = self._tech_template_override if self._technical_protocol else None
        ot_override = None if self._technical_protocol else self._ot_template_override
        from protocol_docx import _table_employees_dedupe_by_fio

        selected = list(self._selected)
        return ProtocolBuildRequest(
            protocol_no=self._protocol_no,
            date_str=self._date_str,
            theme=theme,
            table_persons=selected,
            program_keys=keys,
            program_titles=titles,
            excel_path=self._programs_workbook,
            grade=self._grade,
            check_type=self.check_type,
            registry_no=registry_no,
            trained_registry_path=reg_path,
            technical_protocol=bool(tech["technical_protocol"]),
            tech_approver=str(tech["tech_approver"]),
            tech_program_name=str(tech["tech_program_name"]),
            tech_approval_date_raw=str(tech["tech_approval_date_raw"]),
            technical_template_override=tech_override,
            user_template_override=ot_override,
            persons_b_row_source=selected,
            persons_v_raw=_table_employees_dedupe_by_fio(selected),
            face_sheet_profession=self._effective_face_sheet_profession(),
            venue_subdivision=self._venue,
            order_approver=self._approver,
            chair_fio=self._chair_fio,
            members_fio=self._members_fio,
            **self._v_prof_combo_kwargs(),
        )

    def build_preview(self) -> str:
        """Собрать протокол и вернуть текст предпросмотра."""
        result = self.build_service.build(self._make_request())
        self._last_build = result
        self._last_preview = result.plain_text
        return result.plain_text

    def rebuild_from_registry(self) -> str:
        """Пересобрать протокол, заново читая файл реестра Минтруда."""
        if self._technical_protocol:
            raise ProtocolMvpError(
                "Для протокола по техническим вопросам выгрузка реестра "
                "с портала не используется."
            )
        svc = self.trained_registry_service
        if svc is None:
            raise ProtocolMvpError("Сервис реестра не подключён.")
        if svc.usable_path() is None:
            raise ProtocolMvpError(
                "Сначала укажите доступный файл выгрузки реестра:\n"
                "меню «Минтруд» → «Реквизиты и выгрузка…»."
            )
        return self.build_preview()

    def rebuild_journal_ids_from_registry(
        self,
        journal_ids: list[int],
        *,
        out_dir: Path | str | None = None,
        progress: Callable[[int, int, str], None] | None = None,
    ) -> BatchResult:
        """
        Скопом: по записям журнала подставить номера из реестра, сохранить ODT
        и обновить журнал. № и дата берутся из записи — вручную вводить не нужно.
        """
        if self.journal_service is None:
            raise ProtocolMvpError("Журнал не подключён.")
        svc = self.trained_registry_service
        if svc is None:
            raise ProtocolMvpError("Сервис реестра не подключён.")
        if svc.usable_path() is None:
            raise ProtocolMvpError(
                "Сначала укажите доступный файл выгрузки реестра:\n"
                "меню «Минтруд» → «Файл реестра обученных»."
            )
        rows = self.journal_service.records_by_ids(list(journal_ids))
        if not rows:
            raise ProtocolMvpError("Нет выбранных записей журнала.")
        folder = Path(out_dir) if out_dir is not None else protocols_output_dir()
        folder.mkdir(parents=True, exist_ok=True)
        result = BatchResult(folder=folder.resolve())
        total = len(rows)
        # сохранить состояние формы
        snap = self._snapshot_form_state()
        try:
            for i, row in enumerate(rows):
                fio_label = (row.get("fio") or "").strip() or "—"
                if progress is not None:
                    progress(i + 1, total, fio_label)
                item = BatchItemResult(
                    fio=fio_label,
                    protocol_no=str(
                        protocol_sequence_start_int(
                            self._protocol_no_from_journal_row(row)
                        )
                    ),
                )
                try:
                    kind = (row.get("protocol_kind") or JournalService.KIND_OT).strip()
                    if kind == JournalService.KIND_TECH:
                        raise ProtocolMvpError(
                            "Тех. протоколы из реестра Минтруда не обновляются."
                        )
                    self._apply_journal_row_for_rebuild(row)
                    self.rebuild_from_registry()
                    person_suffix = ""
                    if len(self._selected) == 1:
                        person_suffix = format_fio_filename_surname_initials(
                            self._selected[0].fio
                        )
                    fname = default_protocol_save_filename(
                        self._protocol_no,
                        self._date_str,
                        ".odt",
                        person_suffix=person_suffix,
                    )
                    odt_path = folder / fname
                    self.save_odt(odt_path)
                    jid = self.save_journal()
                    item.odt_path = odt_path.resolve()
                    item.journal_id = jid
                    item.protocol_no = self._protocol_no
                except (ProtocolMvpError, OSError, ValueError) as err:
                    item.error = str(err)
                result.items.append(item)
        finally:
            self._restore_form_state(snap)
        return result

    @staticmethod
    def _protocol_no_from_journal_row(row: dict) -> str:
        from protocol_journal import export_meta_protocol_no

        raw = export_meta_protocol_no(row.get("export_meta_json"))
        if raw:
            return str(protocol_sequence_start_int(raw))
        return "1"

    def _snapshot_form_state(self) -> dict:
        return {
            "selected": list(self._selected),
            "protocol_no": self._protocol_no,
            "date_str": self._date_str,
            "program_keys": list(self._program_keys),
            "grade": self._grade,
            "check_type": self._check_type,
            "technical": self._technical_protocol,
            "face": self._face_sheet_profession,
            "manual_registry": self._manual_registry_no,
            "preview": self._last_preview,
            "build": self._last_build,
        }

    def _restore_form_state(self, snap: dict) -> None:
        self._selected = list(snap["selected"])
        self._protocol_no = snap["protocol_no"]
        self._date_str = snap["date_str"]
        self._program_keys = list(snap["program_keys"])
        self._grade = snap["grade"]
        self._check_type = snap["check_type"]
        self._technical_protocol = bool(snap["technical"])
        self._face_sheet_profession = snap["face"]
        self._manual_registry_no = snap["manual_registry"]
        self._last_preview = snap["preview"]
        self._last_build = snap["build"]

    def _apply_journal_row_for_rebuild(self, row: dict) -> None:
        """Выставить поля контроллера из записи журнала (ОТ)."""
        self._technical_protocol = False
        self._date_str = (row.get("date") or "").strip()
        self._protocol_no = self._protocol_no_from_journal_row(row)
        grade = (row.get("grade") or "").strip()
        if grade:
            self._grade = grade
        meta_raw = row.get("export_meta_json") or ""
        keys: list[str] = []
        persons: list[EmployeeRecord] = []
        face = ""
        try:
            meta = json.loads(meta_raw) if meta_raw else {}
        except (json.JSONDecodeError, TypeError):
            meta = {}
        if isinstance(meta, dict):
            pk = meta.get("program_keys")
            if isinstance(pk, list):
                keys = [str(k) for k in pk if str(k).strip()]
            face = str(meta.get("face_sheet_profession") or "").strip()
            for src_key in ("persons_row_source", "persons_raw"):
                raw_list = meta.get(src_key)
                if not isinstance(raw_list, list) or not raw_list:
                    continue
                for item in raw_list:
                    if not isinstance(item, dict):
                        continue
                    fio = (item.get("fio") or "").strip()
                    if not fio:
                        continue
                    persons.append(
                        EmployeeRecord(
                            fio=fio,
                            profession=(item.get("profession") or "").strip(),
                            subdivision=(item.get("subdivision") or "").strip(),
                            profession2=(item.get("profession2") or "").strip(),
                            snils=(item.get("snils") or "").strip(),
                        )
                    )
                if persons:
                    break
        if not persons:
            fio = (row.get("fio") or "").strip()
            if fio:
                # одна строка журнала могла содержать несколько ФИО через запятую
                from protocol_journal import person_fios_from_journal_row

                for f in person_fios_from_journal_row(row):
                    persons.append(EmployeeRecord(fio=f, profession=face))
        if not persons:
            raise ProtocolMvpError(
                f"В записи журнала id={row.get('id')} нет сотрудников."
            )
        if not keys:
            keys = ["B"]
        self.select_employees(persons)
        self.set_program_keys(keys)
        self._face_sheet_profession = face or (persons[0].profession or "")
        self._manual_registry_no = ""
        self._last_build = None
        self._last_preview = ""

    def save_odt(self, out_path: Path | str) -> Path:
        """Собрать (если нужно) и сохранить ODT."""
        out = Path(out_path)
        if out.suffix.lower() != ".odt":
            out = out.with_suffix(".odt")
        if self._last_build is None or not self._last_build.is_odt or self._last_build.odt_bytes is None:
            result = self.build_service.build_to_path(self._make_request(), out)
        else:
            out.parent.mkdir(parents=True, exist_ok=True)
            out.write_bytes(self._last_build.odt_bytes)
            result = self._last_build
        self._last_build = result
        self._last_preview = result.plain_text
        self._last_odt_path = out.resolve()
        return self._last_odt_path

    def _docx_template_for_direct_fill(self) -> Path | None:
        """Путь к .docx-шаблону для заполнения без Word/LibreOffice (python-docx)."""
        from protocol_docx import (
            PROTOCOL_TEMPLATE_FILENAME,
            PROTOCOL_TEMPLATE_TECH_FILENAME,
            is_word_protocol_template,
        )

        override = (
            self._tech_template_override
            if self._technical_protocol
            else self._ot_template_override
        )
        if override is not None:
            p = Path(override)
            if is_word_protocol_template(p):
                return p.resolve()
            sibling = p.with_suffix(".docx")
            if sibling.is_file():
                return sibling.resolve()

        forms = getattr(self.build_service, "_forms", None)
        if forms is not None:
            try:
                return forms.find_raw(
                    "default_protocol_tehnicheskiy"
                    if self._technical_protocol
                    else "default_protocol",
                    ".docx",
                )
            except (OSError, FileNotFoundError):
                pass

        try:
            current = self.build_service.resolve_template(
                technical_protocol=bool(self._technical_protocol),
                user_override=self._ot_template_override,
                technical_user_override=self._tech_template_override,
            )
        except (OSError, FileNotFoundError, ValueError):
            current = None
        if current is not None:
            if is_word_protocol_template(current):
                return current.resolve()
            sibling = current.with_suffix(".docx")
            if sibling.is_file():
                return sibling.resolve()

        name = (
            PROTOCOL_TEMPLATE_TECH_FILENAME
            if self._technical_protocol
            else PROTOCOL_TEMPLATE_FILENAME
        )
        from app_paths import application_bundle_dir, application_exe_dir

        for folder in (
            application_bundle_dir(),
            application_exe_dir(),
            application_exe_dir() / "data",
        ):
            candidate = folder / name
            if candidate.is_file():
                return candidate.resolve()
        return None

    def save_docx(self, out_path: Path | str) -> Path:
        """Сохранить DOCX: конвертация ODT через LO, иначе заполнение .docx-шаблона."""
        out = Path(out_path)
        if out.suffix.lower() != ".docx":
            out = out.with_suffix(".docx")
        out.parent.mkdir(parents=True, exist_ok=True)
        with tempfile.TemporaryDirectory(prefix="protocol_odt_") as tmp:
            odt_tmp = Path(tmp) / "protocol.odt"
            if (
                self._last_build is not None
                and self._last_build.is_odt
                and self._last_build.odt_bytes is not None
            ):
                odt_tmp.write_bytes(self._last_build.odt_bytes)
            else:
                self.save_odt(odt_tmp)
            try:
                docx_path = export_odt_as_docx(odt_tmp, out)
                return docx_path.resolve()
            except BundleOfficeConvertError as convert_err:
                docx_tpl = self._docx_template_for_direct_fill()
                if docx_tpl is None:
                    raise ProtocolMvpError(
                        "Не удалось сохранить DOCX.\n"
                        "Нет LibreOffice/AlterOffice для конвертации ODT, "
                        "и не найден шаблон default_protocol.docx "
                        "(положите его в «Формы» или рядом с программой).\n"
                        f"{convert_err}"
                    ) from convert_err
                request = self._make_request()
                request.template_path = docx_tpl
                result = self.build_service.build_to_path(request, out)
                self._last_build = result
                self._last_preview = result.plain_text
                return out.resolve()

    def save_protocol(self, out_path: Path | str) -> Path:
        """Сохранить протокол в ``.odt`` или ``.docx`` (по расширению пути)."""
        out = Path(out_path)
        suf = out.suffix.lower()
        if suf == ".docx":
            return self.save_docx(out)
        return self.save_odt(out)

    def save_pdf(self, out_path: Path | str) -> Path:
        """Собрать ODT и сконвертировать в PDF через AlterOffice/LibreOffice."""
        out = Path(out_path)
        if out.suffix.lower() != ".pdf":
            out = out.with_suffix(".pdf")
        out.parent.mkdir(parents=True, exist_ok=True)
        with tempfile.TemporaryDirectory(prefix="protocol_odt_") as tmp:
            odt_tmp = Path(tmp) / "protocol.odt"
            if (
                self._last_build is not None
                and self._last_build.is_odt
                and self._last_build.odt_bytes is not None
            ):
                odt_tmp.write_bytes(self._last_build.odt_bytes)
            else:
                self.save_odt(odt_tmp)
            try:
                pdf_path = export_odt_as_pdf(odt_tmp, out)
            except BundleOfficeConvertError as e:
                raise ProtocolMvpError(
                    "Не удалось сохранить PDF.\n"
                    "Нужен AlterOffice или LibreOffice.\n"
                    f"{e}"
                ) from e
        self._last_pdf_path = pdf_path.resolve()
        return self._last_pdf_path

    def save_journal(self) -> int:
        """Записать текущий протокол в журнал (нужен JournalService)."""
        if self.journal_service is None:
            raise ProtocolMvpError("Журнал не подключён.")
        if not self._last_preview:
            self.build_preview()
        assert self._last_preview
        if self._technical_protocol:
            titles = [str(self._tech_fields()["tech_program_name"])]
            keys = ["TECH"]
            kind = JournalService.KIND_TECH
        else:
            titles = self.program_titles_for_keys()
            keys = list(self._program_keys)
            kind = JournalService.KIND_OT
        formatted = format_protocol_number_for_template(
            self._protocol_no,
            self._date_str,
        )
        face = (self._face_sheet_profession or "").strip()
        if not face and self._selected:
            face = (self._selected[0].profession or "").strip() or None
        else:
            face = face or None
        v_kw = self._v_prof_combo_kwargs()
        meta = self.journal_service.build_export_meta(
            keys,
            titles,
            protocol_no_formatted=formatted,
            persons_raw=list(self._selected),
            persons_row_source=list(self._selected),
            face_sheet_profession=face,
            v_prof_enabled_by_fio=v_kw.get("v_prof_enabled_by_fio"),
            v_prof_main_by_fio=v_kw.get("v_prof_main_by_fio"),
        )
        fio = ", ".join(
            (p.fio or "").strip() for p in self._selected if (p.fio or "").strip()
        )
        topic = "; ".join(titles) if titles else ""
        jid = self.journal_service.save(
            fio=fio,
            topic=topic,
            date=self._date_str,
            grade=self._grade,
            content=self._last_preview,
            export_meta_json=meta,
            protocol_kind=kind,
        )
        self._last_journal_id = jid
        return jid

    # === Партия «по одному» ===

    def list_existing_batch_odt(
        self,
        out_dir: Path | str,
        *,
        persons: list[EmployeeRecord] | None = None,
    ) -> list[Path]:
        """Уже существующие ODT с именами, которые получит партия."""
        persons = list(persons if persons is not None else self._selected)
        base_no = protocol_sequence_start_int(self._protocol_no)
        found: list[Path] = []
        folder = Path(out_dir)
        for i, emp in enumerate(persons):
            fname = default_protocol_save_filename(
                str(base_no + i),
                self._date_str,
                ".odt",
                person_suffix=format_fio_filename_surname_initials(emp.fio),
            )
            path = folder / fname
            if path.is_file():
                found.append(path)
        return found

    def run_batch_to_folder(
        self,
        out_dir: Path | str,
        *,
        also_pdf: bool = False,
        allow_overwrite: bool = False,
        progress: Callable[[int, int, str], None] | None = None,
    ) -> BatchResult:
        """Сформировать по одному ODT (и опц. PDF) на каждого выбранного + журнал."""
        self._require_ready_for_build()

        folder = Path(out_dir)
        folder.mkdir(parents=True, exist_ok=True)
        existing = self.list_existing_batch_odt(folder)
        if existing and not allow_overwrite:
            raise ProtocolMvpError(
                f"В папке уже есть {len(existing)} одноимённых ODT.\n"
                "Смените номер/папку или подтвердите перезапись."
            )

        base_no = protocol_sequence_start_int(self._protocol_no)
        tech = self._tech_fields()
        if self._technical_protocol:
            titles = [str(tech["tech_program_name"])]
            keys = ["TECH"]
        else:
            titles = self.program_titles_for_keys()
            keys = list(self._program_keys)
        result = BatchResult(folder=folder.resolve())
        total = len(self._selected)
        last_preview = ""

        for i, emp in enumerate(self._selected):
            protocol_no = str(base_no + i)
            fio = (emp.fio or "").strip() or "—"
            if progress is not None:
                progress(i + 1, total, fio)
            item = BatchItemResult(fio=fio, protocol_no=protocol_no)
            try:
                fname = default_protocol_save_filename(
                    protocol_no,
                    self._date_str,
                    ".odt",
                    person_suffix=format_fio_filename_surname_initials(emp.fio),
                )
                odt_path = folder / fname
                if odt_path.is_file() and not allow_overwrite:
                    stem = odt_path.stem
                    for k in range(2, 50):
                        alt = folder / f"{stem}_{k}.odt"
                        if not alt.is_file():
                            odt_path = alt
                            break

                registry_no, reg_path = self._registry_for_request(
                    persons=[emp],
                    protocol_no=protocol_no,
                    titles=titles,
                )
                if (
                    not self._technical_protocol
                    and not (registry_no or "").strip()
                    and self._manual_registry_no
                ):
                    registry_no = self._manual_registry_no
                theme = "; ".join(titles) if titles else self._extra_theme
                if self._extra_theme and titles:
                    theme = f"{theme}; {self._extra_theme}"
                tech_override = (
                    self._tech_template_override if self._technical_protocol else None
                )
                ot_override = (
                    None if self._technical_protocol else self._ot_template_override
                )
                request = ProtocolBuildRequest(
                    protocol_no=protocol_no,
                    date_str=self._date_str,
                    theme=theme,
                    table_persons=[emp],
                    program_keys=keys,
                    program_titles=titles,
                    excel_path=self._programs_workbook,
                    grade=self._grade,
                    check_type=self.check_type,
                    registry_no=registry_no,
                    trained_registry_path=reg_path,
                    technical_protocol=bool(tech["technical_protocol"]),
                    tech_approver=str(tech["tech_approver"]),
                    tech_program_name=str(tech["tech_program_name"]),
                    tech_approval_date_raw=str(tech["tech_approval_date_raw"]),
                    technical_template_override=tech_override,
                    user_template_override=ot_override,
                    persons_b_row_source=[emp],
                    face_sheet_profession=emp.profession or None,
                    venue_subdivision=self._venue,
                    order_approver=self._approver,
                    chair_fio=self._chair_fio,
                    members_fio=self._members_fio,
                    **self._v_prof_combo_kwargs(),
                )
                built = self.build_service.build_to_path(request, odt_path)
                item.odt_path = odt_path.resolve()
                last_preview = built.plain_text
                self._last_build = built
                self._last_preview = built.plain_text
                self._last_odt_path = item.odt_path

                if also_pdf:
                    pdf_path = odt_path.with_suffix(".pdf")
                    try:
                        item.pdf_path = export_odt_as_pdf(odt_path, pdf_path)
                        self._last_pdf_path = item.pdf_path
                    except BundleOfficeConvertError as e:
                        item.error = f"ODT сохранён, PDF не создан: {e}"
                        result.items.append(item)
                        continue

                if self.journal_service is not None:
                    formatted = format_protocol_number_for_template(
                        protocol_no,
                        self._date_str,
                    )
                    meta = self.journal_service.build_export_meta(
                        list(self._program_keys),
                        titles,
                        protocol_no_formatted=formatted or protocol_no,
                        persons_raw=[emp],
                        persons_row_source=[emp],
                        face_sheet_profession=emp.profession or None,
                    )
                    item.journal_id = self.journal_service.save(
                        fio=fio,
                        topic="; ".join(titles) if titles else "",
                        date=self._date_str,
                        grade=self._grade,
                        content=built.plain_text,
                        export_meta_json=meta,
                    )
                    self._last_journal_id = item.journal_id
            except Exception as e:
                item.error = str(e)
            result.items.append(item)

        if last_preview:
            self._last_preview = last_preview
        # Обновить «текущий» номер на следующий после партии
        self._protocol_no = str(base_no + total)
        self.persist_protocol_no()
        return result
