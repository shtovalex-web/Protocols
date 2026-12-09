# -*- coding: utf-8 -*-
"""Сервис сборки протокола: предпросмотр и файл без UI.

Канонический формат Qt-стека — **ODT** (AlterOffice / LibreOffice).
Конвертация ODT→DOCX не используется. Ветка DOCX оставлена только если
явно передан уже готовый ``.docx`` шаблон (легаси / тесты tk).
"""

from __future__ import annotations

from dataclasses import dataclass, field
from io import BytesIO
from pathlib import Path

from docx import Document
from employees_io import EmployeeRecord
from protocol_docx import (
    ProtocolTemplateError,
    build_filled_protocol_document,
    document_to_plain_text,
    is_word_protocol_template,
    protocol_template_path,
    resolve_protocol_template_path,
)
from protocol_output import build_protocol_text

from .forms_catalog import FormsCatalog
from .protocol_odt import ProtocolOdtError, fill_protocol_odt


@dataclass
class ProtocolBuildRequest:
    """Параметры формирования одного протокола."""

    protocol_no: str
    date_str: str
    theme: str = ""
    table_persons: list[EmployeeRecord] = field(default_factory=list)
    program_titles: list[str] | None = None
    program_keys: list[str] | None = None
    excel_path: Path | None = None
    persons_v_raw: list[EmployeeRecord] | None = None
    persons_b_row_source: list[EmployeeRecord] | None = None
    grade: str = ""
    registry_no: str = ""
    check_type: str = "плановая"
    trained_registry_path: Path | None = None
    technical_protocol: bool = False
    tech_approver: str = ""
    tech_program_name: str = ""
    tech_approval_date_raw: str = ""
    face_sheet_profession: str | None = None
    v_prof_enabled_norm_keys: frozenset[str] | None = None
    v_prof_enabled_by_fio: dict[str, frozenset[str]] | None = None
    v_prof_main_by_fio: dict[str, str] | None = None
    template_path: Path | None = None
    user_template_override: Path | None = None
    technical_template_override: Path | None = None
    venue_subdivision: str = ""
    order_approver: str = ""
    chair_fio: str = ""
    members_fio: str = ""


@dataclass(frozen=True)
class ProtocolBuildResult:
    """Результат сборки: текст предпросмотра и/или файл протокола."""

    plain_text: str
    is_odt: bool = False
    is_docx: bool = False
    table_excess: int = 0
    odt_bytes: bytes | None = None
    docx_bytes: bytes | None = None
    odt_path: Path | None = None
    docx_path: Path | None = None

    @property
    def document_bytes(self) -> bytes | None:
        """Байты файла протокола (ODT предпочтительно)."""
        if self.odt_bytes is not None:
            return self.odt_bytes
        return self.docx_bytes

    @property
    def document_path(self) -> Path | None:
        if self.odt_path is not None:
            return self.odt_path
        return self.docx_path


class ProtocolBuildService:
    """Сборка заполненного протокола для предпросмотра и сохранения."""

    def __init__(
        self,
        *,
        default_template: Path | None = None,
        forms: FormsCatalog | None = None,
    ) -> None:
        self._forms = forms
        if default_template is not None:
            self._default_template = Path(default_template)
        elif forms is not None:
            self._default_template = forms.protocol_template_raw(technical=False)
        else:
            self._default_template = None

    @classmethod
    def from_forms_catalog(cls, catalog: FormsCatalog | None = None) -> ProtocolBuildService:
        """Шаблоны из ``ui_pyside6/Формы`` (.odt, без Word)."""
        return cls(forms=catalog or FormsCatalog())

    def resolve_template(
        self,
        *,
        technical_protocol: bool = False,
        user_override: Path | None = None,
        technical_user_override: Path | None = None,
    ) -> Path:
        """Выбрать путь к шаблону (как в UI: ОТ / тех. / override)."""
        if self._default_template is not None and not technical_protocol and user_override is None:
            return Path(self._default_template)
        return resolve_protocol_template_path(
            technical_protocol=technical_protocol,
            user_override=user_override,
            technical_user_override=technical_user_override,
        )

    @staticmethod
    def _usable_template(path: Path | str | None) -> Path | None:
        if path is None:
            return None
        p = Path(path)
        return p if p.is_file() else None

    def _template_for_request(self, request: ProtocolBuildRequest) -> Path:
        if request.template_path is not None:
            explicit = self._usable_template(request.template_path)
            if explicit is not None:
                return explicit
            raise ProtocolTemplateError(
                f"Шаблон протокола не найден: {Path(request.template_path)}"
            )
        if request.technical_protocol:
            ov = self._usable_template(request.technical_template_override)
            if ov is not None:
                return ov
            if self._forms is not None:
                return self._forms.protocol_template_raw(technical=True)
            return self.resolve_template(
                technical_protocol=True,
                technical_user_override=None,
            )
        ov = self._usable_template(request.user_template_override)
        if ov is not None:
            return ov
        if self._forms is not None:
            return self._forms.protocol_template_raw(technical=False)
        return self.resolve_template(
            technical_protocol=False,
            user_override=None,
            technical_user_override=None,
        )

    @staticmethod
    def _ensure_template_file(template: Path) -> Path:
        path = Path(template)
        if not path.is_file():
            raise ProtocolTemplateError(f"Шаблон протокола не найден: {path}")
        return path

    @staticmethod
    def _document_to_bytes(doc: Document) -> bytes:
        buf = BytesIO()
        doc.save(buf)
        return buf.getvalue()

    # === Этап 1: сборка в память ===

    def build(self, request: ProtocolBuildRequest) -> ProtocolBuildResult:
        """Собрать протокол: plain text + ODT (канон) или DOCX (легаси)."""
        template = self._ensure_template_file(self._template_for_request(request))
        suffix = template.suffix.lower()
        if suffix == ".odt":
            return self._build_odt(template, request)
        if is_word_protocol_template(template):
            return self._build_docx(template, request)
        return self._build_text_form(template, request)

    def _build_odt(
        self,
        template: Path,
        request: ProtocolBuildRequest,
    ) -> ProtocolBuildResult:
        # === Этап 2a: заполнение ODT (без soffice / Word) ===
        try:
            filled = fill_protocol_odt(
                template,
                protocol_no=request.protocol_no,
                date_str=request.date_str,
                table_persons=list(request.table_persons),
                program_keys=list(request.program_keys or []),
                program_titles=list(request.program_titles or []),
                grade=request.grade,
                registry_no=request.registry_no,
                venue_subdivision=request.venue_subdivision,
                order_approver=request.order_approver,
                chair_fio=request.chair_fio,
                members_fio=request.members_fio,
                check_type=request.check_type,
                tech_program_name=request.tech_program_name,
                tech_approver=request.tech_approver,
                tech_approval_date_raw=request.tech_approval_date_raw,
                technical_protocol=bool(request.technical_protocol),
                face_sheet_profession=request.face_sheet_profession,
                v_prof_enabled_norm_keys=request.v_prof_enabled_norm_keys,
                v_prof_enabled_by_fio=request.v_prof_enabled_by_fio,
                v_prof_main_by_fio=request.v_prof_main_by_fio,
                excel_path=request.excel_path,
                persons_b_row_source=list(request.persons_b_row_source)
                if request.persons_b_row_source is not None
                else None,
                persons_v_raw=list(request.persons_v_raw)
                if request.persons_v_raw is not None
                else None,
                trained_registry_path=request.trained_registry_path,
            )
        except ProtocolOdtError as e:
            raise ProtocolTemplateError(str(e)) from e
        return ProtocolBuildResult(
            plain_text=filled.plain_text,
            is_odt=True,
            is_docx=False,
            table_excess=0,
            odt_bytes=filled.odt_bytes,
        )

    def _build_docx(
        self,
        template: Path,
        request: ProtocolBuildRequest,
    ) -> ProtocolBuildResult:
        # === Этап 2b: легаси Word-шаблон (только если путь уже .docx) ===
        doc, table_excess = build_filled_protocol_document(
            template,
            protocol_no=request.protocol_no,
            date_str=request.date_str,
            theme=request.theme,
            table_persons=list(request.table_persons),
            program_titles=request.program_titles,
            program_keys=request.program_keys,
            excel_path=request.excel_path,
            persons_v_raw=request.persons_v_raw,
            persons_b_row_source=request.persons_b_row_source,
            grade=request.grade,
            registry_no=request.registry_no,
            check_type=request.check_type,
            trained_registry_path=request.trained_registry_path,
            technical_protocol=request.technical_protocol,
            tech_approver=request.tech_approver,
            tech_program_name=request.tech_program_name,
            tech_approval_date_raw=request.tech_approval_date_raw,
            face_sheet_profession=request.face_sheet_profession,
            v_prof_enabled_norm_keys=request.v_prof_enabled_norm_keys,
            v_prof_enabled_by_fio=request.v_prof_enabled_by_fio,
            v_prof_main_by_fio=request.v_prof_main_by_fio,
        )
        plain = document_to_plain_text(doc)
        return ProtocolBuildResult(
            plain_text=plain,
            is_odt=False,
            is_docx=True,
            table_excess=table_excess,
            docx_bytes=self._document_to_bytes(doc),
        )

    def _build_text_form(
        self,
        template: Path,
        request: ProtocolBuildRequest,
    ) -> ProtocolBuildResult:
        titles = request.program_titles or []
        theme = "; ".join(titles) if titles else request.theme
        plain = build_protocol_text(
            theme,
            request.date_str,
            protocol_no=request.protocol_no,
            template_path=template,
        )
        return ProtocolBuildResult(
            plain_text=plain,
            is_odt=False,
            is_docx=False,
            table_excess=0,
        )

    # === Этап 3: запись на диск ===

    def build_to_path(
        self,
        request: ProtocolBuildRequest,
        out_path: Path | str,
    ) -> ProtocolBuildResult:
        """Собрать и сохранить протокол (.odt / .docx / .txt) по пути."""
        out = Path(out_path)
        result = self.build(request)
        out.parent.mkdir(parents=True, exist_ok=True)
        if result.is_odt:
            if result.odt_bytes is None:
                raise ProtocolTemplateError("Нет данных ODT для записи.")
            out.write_bytes(result.odt_bytes)
            return ProtocolBuildResult(
                plain_text=result.plain_text,
                is_odt=True,
                is_docx=False,
                table_excess=result.table_excess,
                odt_bytes=result.odt_bytes,
                odt_path=out.resolve(),
            )
        if result.is_docx:
            if result.docx_bytes is None:
                raise ProtocolTemplateError("Нет данных DOCX для записи.")
            out.write_bytes(result.docx_bytes)
            return ProtocolBuildResult(
                plain_text=result.plain_text,
                is_odt=False,
                is_docx=True,
                table_excess=result.table_excess,
                docx_bytes=result.docx_bytes,
                docx_path=out.resolve(),
            )
        out.write_text(result.plain_text, encoding="utf-8")
        return ProtocolBuildResult(
            plain_text=result.plain_text,
            is_odt=False,
            is_docx=False,
            table_excess=result.table_excess,
            odt_path=out.resolve(),
        )

    def default_ot_template(self) -> Path:
        """Шаблон ОТ из комплекта (для тестов и UI по умолчанию)."""
        if self._default_template is not None:
            return Path(self._default_template)
        return protocol_template_path()
