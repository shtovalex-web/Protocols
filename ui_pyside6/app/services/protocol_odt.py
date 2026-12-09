# -*- coding: utf-8 -*-
"""Заполнение шаблона протокола ``.odt`` без Word и без конвертации в DOCX.

Работает с ZIP/XML ODF напрямую (stdlib). Результат открывается в AlterOffice /
LibreOffice.

Слой 1: разворот строк таблицы результатов (колонки № / ФИО / должность /
подразделение / результат / тип проверки).
"""

from __future__ import annotations

import io
import re
import zipfile
from dataclasses import dataclass
from pathlib import Path
from xml.sax.saxutils import escape

from employees_io import EmployeeRecord
from protocol_docx import format_protocol_number_for_template
from v_program_registry_match import norm_profession_key

_PLACEHOLDER_VENUE = "{{ПОДРАЗДЕЛЕНИЕ_ПРОВЕРКИ}}"
_PLACEHOLDER_APPROVER = "{{УТВЕРДИЛ_ПРИКАЗ}}"
_PLACEHOLDER_CHAIR = "{{ПРЕДСЕДАТЕЛЬ_ФИО}}"
_PLACEHOLDER_MEMBER = "{{ЧЛЕНЫ_КОМИССИИ_ФИО}}"
_TECH_MARKERS: tuple[tuple[str, str], ...] = (
    ("{{ТЕХ_ПРОГРАММА}}", "program"),
    ("{{TECH_PROGRAM}}", "program"),
    ("{{ТЕХ_УТВЕРДИЛ}}", "approver"),
    ("{{TECH_APPROVER}}", "approver"),
    ("{{ТЕХ_ДАТА_УТВЕРЖДЕНИЯ}}", "date"),
    ("{{TECH_APPROVAL_DATE}}", "date"),
)
_TECH_PROGRAM_LITERAL = "Наименование программы обучения"

_TABLE_ROW_RE = re.compile(r"<table:table-row\b.*?</table:table-row>", re.DOTALL)
_TABLE_CELL_RE = re.compile(
    r"<table:table-cell\b[^>]*>.*?</table:table-cell>", re.DOTALL
)
_TABLE_RE = re.compile(r"<table:table\b[\s\S]*?</table:table>")
_NUM_MAJOR_RE = re.compile(r"^(\d+)(?:\.\d+)?$")
_P_STYLE_RE = re.compile(r'text:style-name="([^"]+)"')
_SPAN_STYLE_RE = re.compile(r'<text:span\b[^>]*text:style-name="([^"]+)"')

# Единый стиль строк таблицы / пунктов программ (шаблонные P9/T3 часто отсутствуют)
_ODT_CELL_P = "ProtocolOdtCellP"
_ODT_CELL_T = "ProtocolOdtCellT"
# Члены комиссии в шапке: 2 столбца (таб ≈ 3.3" как в DOCX 1.5.5)
_ODT_COMM_MEMBERS_P = "ProtocolOdtCommMembers"
_ODT_COMM_TAB_CM = "8.4cm"
_ODT_UNIFORM_STYLES = (
    f'<style:style style:name="{_ODT_CELL_P}" style:family="paragraph">'
    f'<style:paragraph-properties fo:text-align="start"/>'
    f'<style:text-properties style:font-name="Times New Roman" fo:font-size="11pt" '
    f'style:font-size-asian="11pt" style:font-size-complex="11pt"/></style:style>'
    f'<style:style style:name="{_ODT_CELL_T}" style:family="text">'
    f'<style:text-properties style:font-name="Times New Roman" fo:font-size="11pt" '
    f'style:font-size-asian="11pt" style:font-size-complex="11pt" fo:font-weight="normal"/>'
    f"</style:style>"
    f'<style:style style:name="{_ODT_COMM_MEMBERS_P}" style:family="paragraph">'
    f'<style:paragraph-properties fo:text-align="start">'
    f"<style:tab-stops>"
    f'<style:tab-stop style:type="left" style:position="{_ODT_COMM_TAB_CM}"/>'
    f"</style:tab-stops>"
    f"</style:paragraph-properties>"
    f'<style:text-properties style:font-name="Times New Roman" fo:font-size="11pt" '
    f'style:font-size-asian="11pt" style:font-size-complex="11pt"/>'
    f"</style:style>"
)


def _ensure_uniform_odt_styles(content: str) -> str:
    """Добавить единые стили ячеек/пунктов и колонок комиссии, если их ещё нет."""
    if f'style:name="{_ODT_COMM_MEMBERS_P}"' in content and (
        f'style:name="{_ODT_CELL_P}"' in content
    ):
        return content
    marker = "</office:automatic-styles>"
    if marker not in content:
        return content
    # Дописать недостающие (на случай частичного набора)
    chunk = ""
    if f'style:name="{_ODT_CELL_P}"' not in content:
        chunk += _ODT_UNIFORM_STYLES
    elif f'style:name="{_ODT_COMM_MEMBERS_P}"' not in content:
        chunk += (
            f'<style:style style:name="{_ODT_COMM_MEMBERS_P}" style:family="paragraph">'
            f'<style:paragraph-properties fo:text-align="start">'
            f"<style:tab-stops>"
            f'<style:tab-stop style:type="left" style:position="{_ODT_COMM_TAB_CM}"/>'
            f"</style:tab-stops>"
            f"</style:paragraph-properties>"
            f'<style:text-properties style:font-name="Times New Roman" fo:font-size="11pt" '
            f'style:font-size-asian="11pt" style:font-size-complex="11pt"/>'
            f"</style:style>"
        )
    if not chunk:
        return content
    return content.replace(marker, chunk + marker, 1)


def _build_commission_members_header_paragraph(
    prefix: str,
    members_text: str,
) -> str:
    """
    Абзац «членов …» + список в два столбца (табуляция с фиксированной позицией).
    """
    from commission_admin import parse_commission_members_two_column_text

    rows = parse_commission_members_two_column_text(members_text)
    parts: list[str] = []
    pref = (prefix or "").strip()
    if pref:
        parts.append(
            f'<text:span text:style-name="{_ODT_CELL_T}">{_xml_escape(pref)}</text:span>'
        )
    for left, right in rows:
        if parts:
            parts.append("<text:line-break/>")
        left_s = (left or "").strip()
        right_s = (right or "").strip()
        if left_s:
            parts.append(
                f'<text:span text:style-name="{_ODT_CELL_T}">'
                f"{_xml_escape(left_s)}</text:span>"
            )
        if right_s:
            if left_s:
                parts.append("<text:tab/>")
            parts.append(
                f'<text:span text:style-name="{_ODT_CELL_T}">'
                f"{_xml_escape(right_s)}</text:span>"
            )
    inner = "".join(parts)
    return (
        f'<text:p text:style-name="{_ODT_COMM_MEMBERS_P}">{inner}</text:p>'
    )


@dataclass(frozen=True)
class ProtocolOdtResult:
    """Заполненный ODT и текст для предпросмотра."""

    odt_bytes: bytes
    plain_text: str


class ProtocolOdtError(ValueError):
    """Ошибка чтения/заполнения ODT-шаблона."""


def _xml_escape(text: str) -> str:
    return escape(text or "", {"'": "&apos;", '"': "&quot;"})


def _plain_from_content_xml(content_xml: str) -> str:
    text = re.sub(r"<text:tab[^/]*/>", "\t", content_xml)
    text = re.sub(r"<text:line-break[^/]*/>", "\n", text)
    text = re.sub(r"</text:p>", "\n", text)
    text = re.sub(r"<[^>]+>", "", text)
    text = (
        text.replace("&lt;", "<")
        .replace("&gt;", ">")
        .replace("&amp;", "&")
        .replace("&quot;", '"')
        .replace("&apos;", "'")
    )
    lines = [ln.strip() for ln in text.splitlines()]
    return "\n".join(ln for ln in lines if ln)


def _cell_plain_text(cell_xml: str) -> str:
    text = re.sub(r"<text:line-break[^/]*/>", "\n", cell_xml)
    text = re.sub(r"<[^>]+>", "", text)
    text = (
        text.replace("&lt;", "<")
        .replace("&gt;", ">")
        .replace("&amp;", "&")
        .replace("&quot;", '"')
        .replace("&apos;", "'")
    )
    return re.sub(r"\s+", " ", text).strip()


def _replace_literal(content: str, old: str, new: str) -> str:
    if old not in content:
        return content
    return content.replace(old, _xml_escape(new))


def _apply_date(content: str, date_str: str) -> str:
    raw = (date_str or "").strip()
    if not raw:
        return content
    patterned = re.sub(
        r"«__»\s*_{2,}\s*20__\s*г\.",
        _xml_escape(raw),
        content,
        count=1,
    )
    if patterned != content:
        return patterned
    return content.replace("«__» ______ 20__ г.", _xml_escape(raw), 1)


def _apply_protocol_number(content: str, protocol_no: str, date_str: str) -> str:
    formatted = format_protocol_number_for_template(protocol_no, date_str)
    if not formatted:
        return content
    escaped = _xml_escape(formatted)
    if "ПРОТОКОЛ №" in content:
        return content.replace("ПРОТОКОЛ №", f"ПРОТОКОЛ № {escaped}", 1)
    return content


def _capitalize_check_type(check_type: str) -> str:
    chk = (check_type or "плановая").strip() or "плановая"
    if chk:
        return chk[:1].upper() + chk[1:]
    return chk


def _profession_for_employee(
    emp: EmployeeRecord,
    *,
    face_sheet_profession: str | None,
    v_prof_main_by_fio: dict[str, str] | None,
    single_person: bool,
) -> str:
    if v_prof_main_by_fio:
        key = norm_profession_key(emp.fio or "")
        main = (v_prof_main_by_fio.get(key) or "").strip()
        if main:
            return main
    if single_person and (face_sheet_profession or "").strip():
        return (face_sheet_profession or "").strip()
    p2 = (emp.profession2 or "").strip()
    p1 = (emp.profession or "").strip()
    if p2:
        return f"{p1}; {p2}" if p1 else p2
    return p1


def _paragraph_styles_from_cell(cell_xml: str) -> tuple[str, str]:
    """Стили text:p / text:span из ячейки-шаблона (или запасные)."""
    p_style = "P2"
    span_style = "T4"
    m = _P_STYLE_RE.search(cell_xml)
    if m:
        p_style = m.group(1)
    m2 = _SPAN_STYLE_RE.search(cell_xml)
    if m2:
        span_style = m2.group(1)
    return p_style, span_style


def _cell_with_text(open_tag: str, text: str, *, p_style: str, span_style: str) -> str:
    """Собрать ячейку; многострочный текст — через text:line-break."""
    lines = (text or "").split("\n")
    parts: list[str] = []
    for i, line in enumerate(lines):
        if i:
            parts.append("<text:line-break/>")
        parts.append(
            f'<text:span text:style-name="{span_style}">{_xml_escape(line)}</text:span>'
        )
    inner = "".join(parts)
    return (
        f"{open_tag}<text:p text:style-name=\"{p_style}\">{inner}"
        f'<text:span text:style-name="{span_style}"/></text:p></table:table-cell>'
    )


def _fill_data_row(
    template_row: str,
    *,
    number: str,
    fio: str,
    profession: str,
    subdivision: str,
    result_text: str,
    check_type: str,
) -> str:
    """Заполнить 7 ячеек строки данных (подпись — пустая).

    Единый шрифт/кегль для всех ячеек; столбец 5 (результат) — выравнивание влево
    через ProtocolOdtCellP.
    """
    cells = list(_TABLE_CELL_RE.finditer(template_row))
    if len(cells) < 2:
        return template_row
    values = [
        number,
        fio,
        profession,
        subdivision,
        result_text,
        check_type,
        "",
    ]
    pieces: list[str] = []
    pos = 0
    for i, m in enumerate(cells):
        pieces.append(template_row[pos : m.start()])
        open_m = re.match(r"<table:table-cell\b[^>]*>", m.group(0))
        open_tag = open_m.group(0) if open_m else "<table:table-cell>"
        if i < 7:
            pieces.append(
                _cell_with_text(
                    open_tag,
                    values[i],
                    p_style=_ODT_CELL_P,
                    span_style=_ODT_CELL_T,
                )
            )
        else:
            pieces.append(m.group(0))
        pos = m.end()
    pieces.append(template_row[pos:])
    return "".join(pieces)


def _is_fio_marker_row(row_xml: str) -> bool:
    for cell in _TABLE_CELL_RE.finditer(row_xml):
        if _cell_plain_text(cell.group(0)) == "ФИО":
            return True
    return False


def _major_from_marker_row(row_xml: str) -> str:
    cells = list(_TABLE_CELL_RE.finditer(row_xml))
    if not cells:
        return "1"
    raw = _cell_plain_text(cells[0].group(0))
    m = _NUM_MAJOR_RE.match(raw)
    if m:
        return m.group(1)
    return "1"


def _results_table_header_match(table_xml: str) -> bool:
    plain = re.sub(r"\s+", " ", re.sub(r"<[^>]+>", " ", table_xml))
    has_fio = "Фамилия" in plain or ">ФИО<" in table_xml or "ФИО" in plain
    has_result = "Результат проверки" in plain
    return has_fio and has_result


def _expand_fio_rows_in_table(
    table_xml: str,
    *,
    persons: list[EmployeeRecord],
    grade: str,
    registry_no: str,
    check_type: str,
    face_sheet_profession: str | None,
    v_prof_main_by_fio: dict[str, str] | None,
) -> str:
    from .trained_registry_service import format_grade_with_registry

    if not persons:
        return table_xml
    result_text = format_grade_with_registry(grade, registry_no)
    chk = _capitalize_check_type(check_type)
    single = len(persons) == 1

    # Идём с конца, чтобы индексы не плыли
    matches = list(_TABLE_ROW_RE.finditer(table_xml))
    parts: list[str] = []
    cursor = 0
    # Собираем слева направо, но подставляем развёртку для маркеров
    for m in matches:
        parts.append(table_xml[cursor : m.start()])
        row = m.group(0)
        if not _is_fio_marker_row(row):
            parts.append(row)
            cursor = m.end()
            continue
        major = _major_from_marker_row(row)
        expanded: list[str] = []
        for j, emp in enumerate(persons):
            prof = _profession_for_employee(
                emp,
                face_sheet_profession=face_sheet_profession,
                v_prof_main_by_fio=v_prof_main_by_fio,
                single_person=single,
            )
            expanded.append(
                _fill_data_row(
                    row,
                    number=f"{major}.{j + 1}",
                    fio=(emp.fio or "").strip(),
                    profession=prof,
                    subdivision=(emp.subdivision or "").strip(),
                    result_text=result_text,
                    check_type=chk,
                )
            )
        parts.append("".join(expanded))
        cursor = m.end()
    parts.append(table_xml[cursor:])
    return "".join(parts)


def _apply_results_tables(
    content: str,
    *,
    table_persons: list[EmployeeRecord],
    grade: str = "",
    registry_no: str = "",
    check_type: str = "плановая",
    face_sheet_profession: str | None = None,
    v_prof_main_by_fio: dict[str, str] | None = None,
) -> str:
    """Клонировать строки-маркеры «ФИО» в таблицах результатов."""
    if not table_persons:
        return content

    def _sub(match: re.Match[str]) -> str:
        table_xml = match.group(0)
        if not _results_table_header_match(table_xml):
            return table_xml
        return _expand_fio_rows_in_table(
            table_xml,
            persons=table_persons,
            grade=grade,
            registry_no=registry_no,
            check_type=check_type,
            face_sheet_profession=face_sheet_profession,
            v_prof_main_by_fio=v_prof_main_by_fio,
        )

    return _TABLE_RE.sub(_sub, content)


def _apply_tech_markers(
    content: str,
    *,
    tech_program_name: str,
    tech_approver: str,
    tech_approval_date_raw: str,
) -> str:
    """Плейсхолдеры Tech_V и литерал «Наименование программы обучения»."""
    values = {
        "program": (tech_program_name or "").strip(),
        "approver": (tech_approver or "").strip(),
        "date": (tech_approval_date_raw or "").strip(),
    }
    text = content
    for marker, key in _TECH_MARKERS:
        text = _replace_literal(text, marker, values[key])
    prog = values["program"]
    if prog and _TECH_PROGRAM_LITERAL in text:
        text = text.replace(_TECH_PROGRAM_LITERAL, _xml_escape(prog), 1)
    return text


# === Слой 2–3: якоря «по программе» и блоки программ в таблице ===

# Не захватывать самозакрытые <text:p …/> — иначе «съедают» следующий абзац до </text:p>
_TEXT_P_RE = re.compile(r"<text:p\b[^>]*?(?<!/)>.*?</text:p>", re.DOTALL)


def _is_anchor_paragraph_program_table(text: str) -> bool:
    """Как в protocol_docx: абзац перед списком программ / таблицей."""
    t = text.replace("\xa0", " ").lower()
    return (
        "провела" in t
        and "проверку" in t
        and "программе" in t
        and "охраны труда" in t
    )


def _program_key_from_header_plain(plain: str) -> str | None:
    p = (plain or "").replace("\xa0", " ").lower()
    if "первой помощи" in p:
        return "PP"
    if "индивидуальной защиты" in p or "«сиз»" in p or " сиз" in p:
        return "SIZ"
    if "«б»" in p or "«b»" in p:
        return "B"
    if "«в»" in p or "земляных" in p or "газоопасных" in p or "огневых" in p:
        return "V"
    return None


def _is_program_section_header_row(row_xml: str) -> bool:
    if "number-columns-spanned" not in row_xml:
        return False
    plain = re.sub(r"\s+", " ", re.sub(r"<[^>]+>", " ", row_xml))
    return "Программа" in plain


def _titles_by_program_key(
    program_keys: list[str],
    program_titles: list[str],
) -> dict[str, str]:
    out: dict[str, str] = {}
    for i, key in enumerate(program_keys):
        k = (key or "").strip().upper()
        if not k or k == "TECH":
            continue
        title = ""
        if i < len(program_titles):
            title = (program_titles[i] or "").strip()
        if title:
            out[k] = title
    return out


def _resolve_program_fg_lines(
    *,
    excel_path: Path | None,
    program_keys: list[str],
    program_titles: list[str],
    persons: list[EmployeeRecord],
    face_sheet_profession: str | None,
    v_prof_enabled_norm_keys: frozenset[str] | None,
    v_prof_enabled_by_fio: dict[str, frozenset[str]] | None,
    v_prof_main_by_fio: dict[str, str] | None,
    persons_row_source: list[EmployeeRecord] | None = None,
) -> list[str]:
    """
    Строки после «по программе(ам):»:
    Б — все профессии (основная + совмещение); ПП/СИЗ — только основная; В — уникальные фрагменты.

    persons — обычно разворот expand_persons_block_b_rows; persons_row_source — исходный выбор.
    face_sheet не должен отсекать совмещаемые должности для «Б» (баг: после expand profession2
    уже в отдельных строках, а face_sheet оставлял только лицевую).
    """
    keys = [k for k in program_keys if (k or "").strip().upper() not in {"", "TECH"}]
    path = Path(excel_path) if excel_path else None
    row_source = list(persons_row_source) if persons_row_source is not None else list(persons)
    if path is not None and path.is_file() and keys and persons:
        try:
            from protocol_docx import (
                _v_prof_anchor_line_from_row,
                _v_prof_select_best_row,
                build_fg_lines_for_selected_programs,
                professions_for_v_prof_matrix_lookup,
            )
            from programs_v_prof import v_prof_layout_for_path

            # Без face_sheet: иначе совмещения из развёрнутых строк «Б» отбрасываются
            all_profs = professions_for_v_prof_matrix_lookup(
                persons,
                face_sheet_profession=None,
                persons_row_source=row_source,
                v_prof_enabled_norm_keys=v_prof_enabled_norm_keys,
                v_prof_enabled_by_fio=v_prof_enabled_by_fio,
                v_prof_main_by_fio=v_prof_main_by_fio,
            )
            main_profs = _main_professions_for_fg(
                row_source,
                face_sheet_profession=face_sheet_profession,
                v_prof_main_by_fio=v_prof_main_by_fio,
            )
            layout = v_prof_layout_for_path(path)
            row_cache: dict[str, object] = {}

            def row_for(pr: str):
                if pr not in row_cache:
                    row_cache[pr] = _v_prof_select_best_row(path, pr)
                return row_cache[pr]

            col_for = {
                "B": layout.col_b_one_based,
                "PP": layout.col_pp_one_based,
                "SIZ": layout.col_siz_one_based,
            }
            if layout.col_a_one_based is not None:
                col_for["A"] = layout.col_a_one_based
            from programs_v_prof import _is_yes_marker

            title_cache: dict[str, str] = {}

            def title_for_key(pk: str) -> str:
                if pk in title_cache:
                    return title_cache[pk]
                title = ""
                try:
                    from excel_data_cache import (
                        get_cached_a_program_title,
                        get_cached_b_program_title,
                        get_cached_pp_table_title,
                        get_cached_siz_table_title,
                    )

                    if pk == "A":
                        title = get_cached_a_program_title(path)
                    elif pk == "B":
                        title = get_cached_b_program_title(path)
                    elif pk == "PP":
                        title = get_cached_pp_table_title(path)
                    elif pk == "SIZ":
                        title = get_cached_siz_table_title(path)
                except (OSError, ValueError, ImportError, KeyError, AttributeError):
                    title = ""
                title_cache[pk] = (title or "").strip()
                return title_cache[pk]

            def line_for(pr: str, pk: str) -> str:
                row = row_for(pr)
                if not row:
                    return ""
                if pk == "V":
                    return ""
                col = col_for.get(pk)
                if col is None:
                    return ""
                raw = _v_prof_anchor_line_from_row(row, col) or ""
                if not raw:
                    return ""
                core = raw.lstrip("-").strip()
                if _is_yes_marker(core):
                    title = title_for_key(pk)
                    return ("- " + title) if title else ""
                return raw

            lines = _fg_lines_b_all_pp_siz_main(
                program_keys=keys,
                all_professions=all_profs,
                main_professions=main_profs or all_profs[:1],
                line_for=line_for,
            )
            # «В» — один раз через общий хелпер (дедуп фрагментов)
            if "V" in {k.upper() for k in keys}:
                v_lines = build_fg_lines_for_selected_programs(
                    path,
                    ["V"],
                    row_source,
                    face_sheet_profession=face_sheet_profession,
                    persons_row_source=row_source,
                    v_prof_enabled_norm_keys=v_prof_enabled_norm_keys,
                    v_prof_enabled_by_fio=v_prof_enabled_by_fio,
                    v_prof_main_by_fio=v_prof_main_by_fio,
                )
                # дедуп по нормализованному тексту
                from v_program_registry_match import norm_profession_key as _nk

                seen: set[str] = set()
                for ln in v_lines:
                    k = _nk(ln)
                    if k in seen:
                        continue
                    seen.add(k)
                    lines.append(ln)
            if lines:
                return list(lines)
        except (OSError, ValueError, ImportError, KeyError, AttributeError):
            pass
    out: list[str] = []
    for t in program_titles:
        s = (t or "").strip()
        if s:
            out.append(s if re.match(r"^[-–—]", s) else f"- {s}")
    return out


def _apply_program_fg_lines_after_anchor(content: str, lines: list[str]) -> str:
    """Вставить пункты списка сразу после якорного абзаца (единый стиль, без дублей шаблона)."""
    if not lines:
        return content
    content = _ensure_uniform_odt_styles(content)
    for m in _TEXT_P_RE.finditer(content):
        plain = _cell_plain_text(m.group(0))
        if not _is_anchor_paragraph_program_table(plain):
            continue
        # Убрать уже стоящие после якоря пункты «- …» (иначе задваивание с шаблоном)
        tail = content[m.end() :]
        cut = 0
        for pm in _TEXT_P_RE.finditer(tail):
            if pm.start() > cut:
                gap = tail[cut : pm.start()]
                if gap.strip():
                    break
            pplain = _cell_plain_text(pm.group(0)).strip()
            if not pplain:
                cut = pm.end()
                continue
            if re.match(r"^[-–—]", pplain):
                cut = pm.end()
                continue
            break
        bullets: list[str] = []
        for line in lines:
            text = line.strip()
            if not text:
                continue
            if not re.match(r"^[-–—]", text):
                text = f"- {text}"
            bullets.append(
                f'<text:p text:style-name="{_ODT_CELL_P}">'
                f'<text:span text:style-name="{_ODT_CELL_T}">'
                f"{_xml_escape(text)}</text:span></text:p>"
            )
        if not bullets:
            return content
        return content[: m.end()] + "".join(bullets) + tail[cut:]
    return content


def _retitle_program_header_row(row_xml: str, new_title: str) -> str:
    """Заменить текст в ячейке с number-columns-spanned на new_title."""
    if not (new_title or "").strip():
        return row_xml
    parts: list[str] = []
    pos = 0
    replaced = False
    for m in _TABLE_CELL_RE.finditer(row_xml):
        parts.append(row_xml[pos : m.start()])
        cell = m.group(0)
        if (not replaced) and "number-columns-spanned" in cell:
            open_m = re.match(r"<table:table-cell\b[^>]*>", cell)
            open_tag = open_m.group(0) if open_m else "<table:table-cell>"
            p_style, span_style = _paragraph_styles_from_cell(cell)
            parts.append(
                _cell_with_text(
                    open_tag,
                    new_title.strip(),
                    p_style=p_style,
                    span_style=span_style,
                )
            )
            replaced = True
        else:
            parts.append(cell)
        pos = m.end()
    parts.append(row_xml[pos:])
    return "".join(parts)


def _filter_program_blocks_in_results_table(
    table_xml: str,
    *,
    program_keys: list[str],
    titles_by_key: dict[str, str],
) -> str:
    """Оставить только блоки выбранных программ; перенумеровать 1..N; обновить заголовки."""
    selected = {
        (k or "").strip().upper()
        for k in program_keys
        if (k or "").strip() and (k or "").strip().upper() != "TECH"
    }
    if not selected:
        return table_xml

    header_end = table_xml.find("</table:table-header-rows>")
    if header_end < 0:
        body_start = 0
        prefix = ""
    else:
        body_start = header_end + len("</table:table-header-rows>")
        prefix = table_xml[:body_start]
    suffix_m = re.search(r"</table:table>\s*$", table_xml)
    if not suffix_m:
        return table_xml
    body = table_xml[body_start : suffix_m.start()]
    suffix = table_xml[suffix_m.start() :]

    rows = list(_TABLE_ROW_RE.finditer(body))
    if not rows:
        return table_xml

    # Разбить body на блоки: [header_row + data_rows...]
    blocks: list[tuple[str | None, list[str]]] = []
    current_key: str | None = None
    current_rows: list[str] = []
    for m in rows:
        row = m.group(0)
        if _is_program_section_header_row(row):
            if current_rows:
                blocks.append((current_key, current_rows))
            plain = re.sub(r"\s+", " ", re.sub(r"<[^>]+>", " ", row))
            current_key = _program_key_from_header_plain(plain)
            current_rows = [row]
        else:
            if not current_rows:
                # строки до первого заголовка программы — сохраняем как «служебный» блок
                blocks.append((None, [row]))
            else:
                current_rows.append(row)
    if current_rows:
        blocks.append((current_key, current_rows))

    kept: list[str] = []
    major = 0
    for key, brow_list in blocks:
        if key is None:
            kept.extend(brow_list)
            continue
        if key not in selected:
            continue
        major += 1
        header = brow_list[0]
        rest = brow_list[1:]
        # номер в первой ячейке заголовка
        cells = list(_TABLE_CELL_RE.finditer(header))
        if cells:
            open_m = re.match(r"<table:table-cell\b[^>]*>", cells[0].group(0))
            open_tag = open_m.group(0) if open_m else "<table:table-cell>"
            p_style, span_style = _paragraph_styles_from_cell(cells[0].group(0))
            num_cell = _cell_with_text(
                open_tag, str(major), p_style=p_style, span_style=span_style
            )
            header = header[: cells[0].start()] + num_cell + header[cells[0].end() :]
        title = titles_by_key.get(key, "")
        if title:
            header = _retitle_program_header_row(header, title)
        # маркеры данных  major.1 — до разворота строк
        new_rest: list[str] = []
        for r in rest:
            if _is_fio_marker_row(r):
                cells_r = list(_TABLE_CELL_RE.finditer(r))
                if cells_r:
                    open_m = re.match(r"<table:table-cell\b[^>]*>", cells_r[0].group(0))
                    open_tag = open_m.group(0) if open_m else "<table:table-cell>"
                    p_style, span_style = _paragraph_styles_from_cell(cells_r[0].group(0))
                    num_cell = _cell_with_text(
                        open_tag,
                        f"{major}.1",
                        p_style=p_style,
                        span_style=span_style,
                    )
                    r = r[: cells_r[0].start()] + num_cell + r[cells_r[0].end() :]
            new_rest.append(r)
        kept.append(header)
        kept.extend(new_rest)

    return prefix + "".join(kept) + suffix


def _apply_program_blocks_filter(
    content: str,
    *,
    program_keys: list[str],
    program_titles: list[str],
) -> str:
    titles = _titles_by_program_key(program_keys, program_titles)

    def _sub(match: re.Match[str]) -> str:
        table_xml = match.group(0)
        if not _results_table_header_match(table_xml):
            return table_xml
        return _filter_program_blocks_in_results_table(
            table_xml,
            program_keys=program_keys,
            titles_by_key=titles,
        )

    return _TABLE_RE.sub(_sub, content)


def _xml_text_with_breaks(text: str) -> str:
    """Экранированный текст: \\n → line-break, \\t → tab (колонки членов в шапке)."""
    lines = (text or "").split("\n")
    parts: list[str] = []
    for i, line in enumerate(lines):
        if i:
            parts.append("<text:line-break/>")
        segs = line.split("\t")
        for j, seg in enumerate(segs):
            if j:
                parts.append("<text:tab/>")
            parts.append(_xml_escape(seg))
    return "".join(parts)


def _replace_placeholder_multiline(content: str, old: str, new: str) -> str:
    if old not in content:
        return content
    return content.replace(old, _xml_text_with_breaks(new))


def _fill_program_header_row(template_row: str, *, number: str, title: str) -> str:
    """Заголовок блока программы: № в 1-й ячейке, название (+часы) в остальных."""
    cells = list(_TABLE_CELL_RE.finditer(template_row))
    if not cells:
        return template_row
    parts: list[str] = []
    pos = 0
    for i, m in enumerate(cells):
        parts.append(template_row[pos : m.start()])
        open_m = re.match(r"<table:table-cell\b[^>]*>", m.group(0))
        open_tag = open_m.group(0) if open_m else "<table:table-cell>"
        p_style, span_style = _paragraph_styles_from_cell(m.group(0))
        value = number if i == 0 else title
        parts.append(
            _cell_with_text(open_tag, value, p_style=p_style, span_style=span_style)
        )
        pos = m.end()
    parts.append(template_row[pos:])
    return "".join(parts)


def _rebuild_odt_results_table(
    table_xml: str,
    *,
    program_keys: list[str],
    program_titles: list[str],
    b_rows: list[EmployeeRecord],
    merged_rows: list[EmployeeRecord],
    grade: str,
    registry_no: str,
    check_type: str,
    excel_path: Path | None,
    face_sheet_profession: str | None,
    persons_row_source: list[EmployeeRecord] | None,
    v_prof_enabled_norm_keys: frozenset[str] | None,
    v_prof_enabled_by_fio: dict[str, frozenset[str]] | None,
    v_prof_main_by_fio: dict[str, str] | None,
    trained_registry_path: Path | None,
    protocol_no: str,
    date_str: str,
) -> str:
    """
    Пересборка таблицы результатов как в protocol_docx._rebuild_protocol_result_table:
    Б — все должности; ПП/СИЗ/В — по ФИО; часы; оценка+№; для В — подзаголовок на человека.
    """
    from excel_data_cache import get_cached_v_registry_rows, get_training_hours_for_program_key
    from mintrud_trained_registry import (
        filter_candidates_for_program_block,
        load_trained_registry_index,
    )
    from protocol_docx import (
        _format_n_registry_lines,
        _format_v_result_cell,
        _profession_cell_primary_only,
        _protocol_block_title_with_hours,
        _protocol_program_fallback_title,
        _rebuild_registry_rows_for_program,
        _v_person_training_hours_sum,
        employee_for_program_registry_lookup,
        employee_with_face_sheet_profession,
        format_protocol_number_for_template,
        format_v_program_table_block_title,
        v_fragment_labels_and_hints,
        v_program_merged_parts_for_raw_employee,
    )

    if not program_titles or not merged_rows:
        return table_xml

    header_end = table_xml.find("</table:table-header-rows>")
    if header_end < 0:
        # без явного header-rows — первые две строки как шапка
        rows_all = list(_TABLE_ROW_RE.finditer(table_xml))
        if len(rows_all) < 4:
            return table_xml
        body_start = rows_all[2].start()
        prefix = table_xml[:body_start]
        suffix_m = re.search(r"</table:table>\s*$", table_xml)
        if not suffix_m:
            return table_xml
        body = table_xml[body_start : suffix_m.start()]
        suffix = table_xml[suffix_m.start() :]
    else:
        body_start = header_end + len("</table:table-header-rows>")
        prefix = table_xml[:body_start]
        suffix_m = re.search(r"</table:table>\s*$", table_xml)
        if not suffix_m:
            return table_xml
        body = table_xml[body_start : suffix_m.start()]
        suffix = table_xml[suffix_m.start() :]

    body_rows = [m.group(0) for m in _TABLE_ROW_RE.finditer(body)]
    prog_tpl = next((r for r in body_rows if _is_program_section_header_row(r)), None)
    emp_tpl = next((r for r in body_rows if _is_fio_marker_row(r)), None)
    if prog_tpl is None or emp_tpl is None:
        return table_xml

    keys = (
        program_keys
        if program_keys and len(program_keys) == len(program_titles)
        else [""] * len(program_titles)
    )
    chk = _capitalize_check_type(check_type)
    v_path = excel_path if excel_path is not None and excel_path.is_file() else None
    idx = None
    if trained_registry_path is not None and Path(trained_registry_path).is_file():
        try:
            idx = load_trained_registry_index(Path(trained_registry_path))
        except (OSError, ValueError):
            idx = None
    protocol_queries: list[str] = []
    raw_pn = (protocol_no or "").strip()
    if raw_pn:
        protocol_queries.append(raw_pn)
    ds_reg = (date_str or "").strip()
    if ds_reg:
        fmt_pn = format_protocol_number_for_template(raw_pn, ds_reg)
        if fmt_pn and fmt_pn not in protocol_queries:
            protocol_queries.append(fmt_pn)

    v_reg_rows_cached: list = (
        get_cached_v_registry_rows(v_path) if v_path is not None else []
    )

    out_rows: list[str] = []
    for pi, (pkey, title) in enumerate(zip(keys, program_titles), start=1):
        pk = (pkey or "").strip().upper()
        is_v = pk == "V" and v_path is not None
        is_b = pk == "B"
        block_rows = b_rows if is_b else merged_rows
        n_block = len(block_rows)
        if n_block == 0:
            continue

        if is_v:
            v_fb = _protocol_program_fallback_title("V")
            for j in range(n_block):
                p = block_rows[j]
                p_lookup = employee_with_face_sheet_profession(
                    p,
                    face_sheet_profession=face_sheet_profession,
                    v_prof_main_by_fio=v_prof_main_by_fio,
                )
                v_parts = v_program_merged_parts_for_raw_employee(
                    v_path,
                    p,
                    face_sheet_profession=face_sheet_profession,
                    persons_row_source=persons_row_source,
                    v_prof_enabled_norm_keys=v_prof_enabled_norm_keys,
                    v_prof_enabled_by_fio=v_prof_enabled_by_fio,
                    v_prof_main_by_fio=v_prof_main_by_fio,
                )
                _, v_hints = v_fragment_labels_and_hints(v_parts)
                sub_title = format_v_program_table_block_title(v_parts, v_fb)
                h_person = _v_person_training_hours_sum(v_parts, v_reg_rows_cached)
                block_title = _protocol_block_title_with_hours(
                    sub_title, h_person, multiline=True
                )
                out_rows.append(
                    _fill_program_header_row(
                        prog_tpl,
                        number=str(pi) if j == 0 else "",
                        title=block_title,
                    )
                )
                v_file: list[str] | None = None
                if idx is not None:
                    cand_all = idx.candidates_for_employee(
                        p_lookup,
                        protocol_queries,
                        apply_profession_filter_for_registry=False,
                    )
                    cand_v = filter_candidates_for_program_block(cand_all, v_hints)
                    v_file = idx.registry_numbers_for_hints(
                        cand_v,
                        v_hints,
                        emp=p_lookup,
                        require_profession_for_registry=False,
                    )
                result_text = _format_v_result_cell(
                    grade, registry_no, v_parts, v_file_tokens=v_file
                )
                out_rows.append(
                    _fill_data_row(
                        emp_tpl,
                        number=f"{pi}.{j + 1}",
                        fio=(p.fio or "").strip(),
                        profession=_profession_cell_primary_only(
                            p,
                            face_sheet_profession=face_sheet_profession,
                            v_prof_main_by_fio=v_prof_main_by_fio,
                        ),
                        subdivision=(p.subdivision or "").strip(),
                        result_text=result_text,
                        check_type=chk,
                    )
                )
            continue

        block_h = None if pk == "B" else get_training_hours_for_program_key(v_path, pk)
        title_with_h = _protocol_block_title_with_hours(title, block_h, multiline=False)
        out_rows.append(
            _fill_program_header_row(prog_tpl, number=str(pi), title=title_with_h)
        )
        for j in range(n_block):
            p = block_rows[j]
            if pk == "TECH":
                result_text = _format_n_registry_lines(
                    grade, registry_no, 1, file_line_tokens=None
                )
            else:
                n_reg = _rebuild_registry_rows_for_program(pkey or "", p)
                n_file: list[str] | None = None
                if idx is not None:
                    registry_strict_prof = (pkey or "").strip().upper() == "B"
                    p_lookup = employee_for_program_registry_lookup(
                        p,
                        program_key=pkey or "",
                        face_sheet_profession=face_sheet_profession,
                        v_prof_main_by_fio=v_prof_main_by_fio,
                    )
                    cand_all = idx.candidates_for_employee(
                        p_lookup,
                        protocol_queries,
                        apply_profession_filter_for_registry=registry_strict_prof,
                    )
                    cand_blk = filter_candidates_for_program_block(cand_all, [title])
                    hints = [title] * n_reg
                    n_file = idx.registry_numbers_for_hints(
                        cand_blk,
                        hints,
                        emp=p_lookup,
                        require_profession_for_registry=registry_strict_prof,
                    )
                result_text = _format_n_registry_lines(
                    grade, registry_no, n_reg, file_line_tokens=n_file
                )
            out_rows.append(
                _fill_data_row(
                    emp_tpl,
                    number=f"{pi}.{j + 1}",
                    fio=(p.fio or "").strip(),
                    profession=_profession_cell_primary_only(p),
                    subdivision=(p.subdivision or "").strip(),
                    result_text=result_text,
                    check_type=chk,
                )
            )

    return prefix + "".join(out_rows) + suffix


def _apply_results_table_rebuild(
    content: str,
    **kwargs: object,
) -> str:
    def _sub(match: re.Match[str]) -> str:
        table_xml = match.group(0)
        if not _results_table_header_match(table_xml):
            return table_xml
        return _rebuild_odt_results_table(table_xml, **kwargs)  # type: ignore[arg-type]

    return _TABLE_RE.sub(_sub, content)


def _rebuild_odt_technical_results_table(
    table_xml: str,
    *,
    persons: list[EmployeeRecord],
    grade: str,
    registry_no: str,
    check_type: str,
) -> str:
    """
    Техпротокол: как protocol_docx._rebuild_technical_protocol_result_table —
    без строки «Программа…» в таблице; п/п = 1, 2, 3…; одна должность на строку.
    """
    from protocol_docx import _format_n_registry_lines, _profession_cell_primary_only

    persons_sorted = sorted(
        list(persons),
        key=lambda p: (p.fio or "").strip().casefold(),
    )
    if not persons_sorted:
        return table_xml

    header_end = table_xml.find("</table:table-header-rows>")
    if header_end < 0:
        rows_all = list(_TABLE_ROW_RE.finditer(table_xml))
        if len(rows_all) < 3:
            return table_xml
        body_start = rows_all[2].start()
        prefix = table_xml[:body_start]
        suffix_m = re.search(r"</table:table>\s*$", table_xml)
        if not suffix_m:
            return table_xml
        body = table_xml[body_start : suffix_m.start()]
        suffix = table_xml[suffix_m.start() :]
    else:
        body_start = header_end + len("</table:table-header-rows>")
        prefix = table_xml[:body_start]
        suffix_m = re.search(r"</table:table>\s*$", table_xml)
        if not suffix_m:
            return table_xml
        body = table_xml[body_start : suffix_m.start()]
        suffix = table_xml[suffix_m.start() :]

    body_rows = [m.group(0) for m in _TABLE_ROW_RE.finditer(body)]
    emp_tpl = next((r for r in body_rows if _is_fio_marker_row(r)), None)
    if emp_tpl is None:
        return table_xml

    chk = _capitalize_check_type(check_type)
    out_rows: list[str] = []
    for j, p in enumerate(persons_sorted, start=1):
        result_text = _format_n_registry_lines(
            grade, registry_no, 1, file_line_tokens=None
        )
        out_rows.append(
            _fill_data_row(
                emp_tpl,
                number=str(j),
                fio=(p.fio or "").strip(),
                profession=_profession_cell_primary_only(p),
                subdivision=(p.subdivision or "").strip(),
                result_text=result_text,
                check_type=chk,
            )
        )
    return prefix + "".join(out_rows) + suffix


def _apply_technical_results_table_rebuild(
    content: str,
    *,
    persons: list[EmployeeRecord],
    grade: str,
    registry_no: str,
    check_type: str,
) -> str:
    """Пересобрать таблицу результатов технического протокола."""

    def _sub(match: re.Match[str]) -> str:
        table_xml = match.group(0)
        if not _results_table_header_match(table_xml):
            return table_xml
        return _rebuild_odt_technical_results_table(
            table_xml,
            persons=persons,
            grade=grade,
            registry_no=registry_no,
            check_type=check_type,
        )

    return _TABLE_RE.sub(_sub, content)


def _fg_lines_b_all_pp_siz_main(
    *,
    program_keys: list[str],
    all_professions: list[str],
    main_professions: list[str],
    line_for,
) -> list[str]:
    """
    Якоря после «по программе(ам):» как в ТЗ:
    Б — для всех выбранных профессий; ПП и СИЗ — только для основной.
    Одинаковый текст программы (Б/ПП/СИЗ) — один раз.
    """
    lines: list[str] = []
    seen: set[str] = set()
    for pkey in program_keys:
        pk = (pkey or "").strip().upper()
        if pk in {"", "TECH"}:
            continue
        if pk == "B":
            profs = all_professions
        elif pk in {"A", "PP", "SIZ"}:
            profs = main_professions
        else:
            continue
        for pr in profs:
            s = (line_for(pr, pk) or "").strip()
            if not s:
                continue
            key = norm_profession_key(s)
            if key in seen:
                continue
            seen.add(key)
            lines.append(s)
    return lines


def _main_professions_for_fg(
    persons: list[EmployeeRecord],
    *,
    face_sheet_profession: str | None,
    v_prof_main_by_fio: dict[str, str] | None,
) -> list[str]:
    from protocol_docx import face_sheet_profession_for_employee
    from v_program_registry_match import norm_profession_key as _nk

    out: list[str] = []
    seen: set[str] = set()
    for emp in persons:
        pr = face_sheet_profession_for_employee(
            emp,
            face_sheet_profession=face_sheet_profession,
            v_prof_main_by_fio=v_prof_main_by_fio,
        )
        t = (pr or "").strip()
        if not t:
            continue
        k = _nk(t)
        if k in seen:
            continue
        seen.add(k)
        out.append(t)
    if not out and (face_sheet_profession or "").strip():
        out.append((face_sheet_profession or "").strip())
    return out


def _fill_member_fio_rows_in_table(table_xml: str, fio_list: list[str]) -> str:
    """
    Таблица подписей членов: одна ячейка-маркер → по одному ФИО на строку
    (без дубля полного списка в соседней колонке).
    """
    if _PLACEHOLDER_MEMBER not in table_xml:
        return table_xml
    rows = list(_TABLE_ROW_RE.finditer(table_xml))
    tpl_i = None
    for i, m in enumerate(rows):
        if _PLACEHOLDER_MEMBER in m.group(0):
            tpl_i = i
            break
    if tpl_i is None:
        return table_xml
    tpl = rows[tpl_i].group(0)
    if not fio_list:
        cleared = tpl.replace(_PLACEHOLDER_MEMBER, "")
        return table_xml[: rows[tpl_i].start()] + cleared + table_xml[rows[tpl_i].end() :]

    built: list[str] = []
    for fio in fio_list:
        built.append(tpl.replace(_PLACEHOLDER_MEMBER, _xml_escape(fio)))
    return (
        table_xml[: rows[tpl_i].start()]
        + "".join(built)
        + table_xml[rows[tpl_i].end() :]
    )


def _format_fio_profession_as_is(fio: str, profession: str = "") -> str:
    """ФИО и должность как в БД (именительный), без склонения/правок должности."""
    f = (fio or "").strip()
    p = (profession or "").strip()
    if f and p:
        return f"{f}, {p}"
    return f or p


def _apply_commission_odt(
    content: str,
    *,
    venue_subdivision: str,
    order_approver: str,
    chair_fio: str,
    members_fio: str,
    commission_kind: str | None = None,
) -> str:
    """
    Шапка: подразделение проверки, утвердивший приказ, дата/№,
    председатель и члены — только именительный падеж (ФИО и должность как в БД,
    без pymorphy / правок должностей).
    Подписи: номинатив ФИО; члены — по одному на строку без дублей колонок.
    commission_kind — ОТ или TECH (как в блоке «Приказ и комиссия»).
    """
    from commission_admin import (
        COMMISSION_KIND_OT,
        COMMISSION_KIND_TECH,
        _format_commission_members_two_columns,
        apply_commission_insertions_to_line,
        build_commission_template_payload,
        load_commission_state_from_db,
    )
    from protocol_docx import _format_date_protocol_line

    kind = (commission_kind or COMMISSION_KIND_OT).strip().lower()
    if kind not in {COMMISSION_KIND_OT, COMMISSION_KIND_TECH}:
        kind = COMMISSION_KIND_OT

    try:
        payload = build_commission_template_payload(
            _format_date_protocol_line, kind=kind
        )
    except (OSError, ImportError, ValueError):
        payload = {
            "date_words": "",
            "order_no": "",
            "chair": "",
            "members": "",
            "venue_subdivision": venue_subdivision,
            "order_approver": order_approver,
        }

    # UI-аргументы имеют приоритет, если заданы; иначе — блок комиссии из БД
    venue = (venue_subdivision or "").strip() or (
        payload.get("venue_subdivision") or ""
    ).strip()
    approver = (order_approver or "").strip() or (
        payload.get("order_approver") or ""
    ).strip()
    # Техпротокол: если в TECH пусто — подставить ОТ (часто заполняют только ОТ)
    if kind == COMMISSION_KIND_TECH and (not venue or not approver):
        try:
            ot_payload = build_commission_template_payload(
                _format_date_protocol_line, kind=COMMISSION_KIND_OT
            )
            if not venue:
                venue = (ot_payload.get("venue_subdivision") or "").strip()
            if not approver:
                approver = (ot_payload.get("order_approver") or "").strip()
        except (OSError, ImportError, ValueError):
            pass

    # Номинатив: подписи (только ФИО) и шапка (ФИО + должность как в БД)
    chair_nom = (chair_fio or "").strip()
    member_fios: list[str] = []
    if (members_fio or "").strip():
        member_fios = [
            ln.strip() for ln in (members_fio or "").splitlines() if ln.strip()
        ]
    chair_header = ""
    member_header_parts: list[str] = []
    try:
        _on, _od, chair_rec, member_recs = load_commission_state_from_db(kind)
        if chair_rec is not None:
            if not chair_nom:
                chair_nom = (chair_rec.fio or "").strip()
            chair_header = _format_fio_profession_as_is(
                chair_rec.fio or "", chair_rec.profession or ""
            )
        if member_recs:
            if not member_fios:
                member_fios = [
                    (m.fio or "").strip()
                    for m in member_recs
                    if (m.fio or "").strip()
                ]
            member_header_parts = [
                _format_fio_profession_as_is(m.fio or "", m.profession or "")
                for m in member_recs
                if (m.fio or "").strip()
            ]
    except (OSError, ImportError, ValueError):
        pass
    if not chair_header:
        chair_header = chair_nom
    if not member_header_parts and member_fios:
        member_header_parts = list(member_fios)
    members_header = _format_commission_members_two_columns(member_header_parts)

    text = content
    # Подразделение может быть многострочным — как в форме комиссии
    text = _replace_placeholder_multiline(text, _PLACEHOLDER_VENUE, venue)
    text = _replace_placeholder_multiline(text, _PLACEHOLDER_APPROVER, approver)

    # 1) Сначала таблицы подписей (номинатив ФИО), пока маркеры на месте
    def _sig_table(m: re.Match[str]) -> str:
        tbl = m.group(0)
        if _PLACEHOLDER_CHAIR in tbl:
            tbl = tbl.replace(_PLACEHOLDER_CHAIR, _xml_escape(chair_nom))
        if _PLACEHOLDER_MEMBER in tbl:
            tbl = _fill_member_fio_rows_in_table(tbl, member_fios)
        return tbl

    text = _TABLE_RE.sub(_sig_table, text)

    # 2) Оставшиеся маркеры в шапке — тоже именительный
    text = _replace_placeholder_multiline(text, _PLACEHOLDER_CHAIR, chair_header)
    text = _replace_placeholder_multiline(text, _PLACEHOLDER_MEMBER, members_header)

    # 3) После «председателя»/«членов» — именительный; члены — 2 колонки;
    #    в приказе — дата и №.
    from commission_admin import commission_members_anchor_prefix

    def _commission_header_para(m: re.Match[str]) -> str:
        para = m.group(0)
        open_m = re.match(r"<text:p\b[^>]*?(?<!/)>", para)
        if open_m is None:
            return para
        plain = _cell_plain_text(para)
        lo = plain.lower()
        # Члены — отдельная вёрстка по столбцам (не «каша» из табов без позиции)
        if members_header and ("членов" in lo) and ("председател" not in lo):
            prefix = commission_members_anchor_prefix(plain)
            return _build_commission_members_header_paragraph(prefix, members_header)
        new_plain = apply_commission_insertions_to_line(
            plain,
            date_words=payload.get("date_words") or "",
            order_no=payload.get("order_no") or "",
            chair_gen=chair_header,
            members_gen="",  # члены уже собраны выше отдельным абзацем
        )
        if new_plain == plain:
            return para
        open_tag = open_m.group(0)
        span_m = _SPAN_STYLE_RE.search(para)
        span_style = span_m.group(1) if span_m else _ODT_CELL_T
        inner = (
            f'<text:span text:style-name="{span_style}">'
            f"{_xml_text_with_breaks(new_plain)}</text:span>"
        )
        return f"{open_tag}{inner}</text:p>"

    text = _ensure_uniform_odt_styles(text)
    text = _TEXT_P_RE.sub(_commission_header_para, text)

    for key in ("{{ПРЕДСЕДАТЕЛЬ}}", "{{ЧЛЕНЫ_КОМИССИИ}}", "{{CHAIR}}", "{{MEMBERS}}"):
        text = text.replace(key, "")
    return text


def fill_protocol_odt(
    template_path: Path | str,
    *,
    protocol_no: str,
    date_str: str,
    table_persons: list[EmployeeRecord] | None = None,
    program_keys: list[str] | None = None,
    program_titles: list[str] | None = None,
    grade: str = "",
    registry_no: str = "",
    venue_subdivision: str = "",
    order_approver: str = "",
    chair_fio: str = "",
    members_fio: str = "",
    check_type: str = "плановая",
    tech_program_name: str = "",
    tech_approver: str = "",
    tech_approval_date_raw: str = "",
    technical_protocol: bool = False,
    face_sheet_profession: str | None = None,
    v_prof_enabled_norm_keys: frozenset[str] | None = None,
    v_prof_enabled_by_fio: dict[str, frozenset[str]] | None = None,
    v_prof_main_by_fio: dict[str, str] | None = None,
    excel_path: Path | str | None = None,
    persons_b_row_source: list[EmployeeRecord] | None = None,
    persons_v_raw: list[EmployeeRecord] | None = None,
    trained_registry_path: Path | str | None = None,
) -> ProtocolOdtResult:
    """Прочитать ODT-шаблон, подставить поля, вернуть bytes + plain text."""
    path = Path(template_path)
    if not path.is_file():
        raise ProtocolOdtError(f"Шаблон ODT не найден: {path}")
    if path.suffix.lower() != ".odt":
        raise ProtocolOdtError(f"Ожидался файл .odt, получено: {path.name}")

    persons = list(table_persons or [])
    keys = list(program_keys or [])
    titles = list(program_titles or [])
    excel = Path(excel_path) if excel_path else None
    if excel is None or not excel.is_file():
        try:
            from .forms_catalog import FormsCatalog

            excel = FormsCatalog().programs_workbook_for_openpyxl()
        except (OSError, ValueError, ImportError):
            excel = None

    # Списки строк таблицы: Б — разворот должностей; ПП/СИЗ/В — по ФИО (как 1.5.5)
    from protocol_docx import (
        _table_employees_dedupe_by_fio,
        expand_persons_block_b_rows,
    )

    b_source = list(persons_b_row_source) if persons_b_row_source is not None else persons
    b_rows = expand_persons_block_b_rows(b_source)
    if persons_v_raw is not None:
        merged_rows = list(persons_v_raw)
    else:
        merged_rows = _table_employees_dedupe_by_fio(persons)
    if not merged_rows:
        merged_rows = list(persons)
    reg_path = Path(trained_registry_path) if trained_registry_path else None

    try:
        raw = path.read_bytes()
    except OSError as e:
        raise ProtocolOdtError(f"Не удалось прочитать шаблон ODT:\n{e}") from e

    out_buf = io.BytesIO()
    content_xml: str | None = None
    try:
        with zipfile.ZipFile(io.BytesIO(raw), "r") as zin:
            with zipfile.ZipFile(out_buf, "w", compression=zipfile.ZIP_DEFLATED) as zout:
                for info in zin.infolist():
                    data = zin.read(info.filename)
                    if info.filename == "content.xml":
                        text = data.decode("utf-8")
                        text = _ensure_uniform_odt_styles(text)
                        from commission_admin import (
                            COMMISSION_KIND_OT,
                            COMMISSION_KIND_TECH,
                        )

                        text = _apply_commission_odt(
                            text,
                            venue_subdivision=venue_subdivision,
                            order_approver=order_approver,
                            chair_fio=chair_fio,
                            members_fio=members_fio,
                            commission_kind=(
                                COMMISSION_KIND_TECH
                                if technical_protocol
                                else COMMISSION_KIND_OT
                            ),
                        )
                        text = _apply_tech_markers(
                            text,
                            tech_program_name=tech_program_name,
                            tech_approver=tech_approver,
                            tech_approval_date_raw=tech_approval_date_raw,
                        )
                        text = _apply_date(text, date_str)
                        text = _apply_protocol_number(text, protocol_no, date_str)
                        fg_persons = b_rows if b_rows else persons
                        fg_lines = _resolve_program_fg_lines(
                            excel_path=excel,
                            program_keys=keys,
                            program_titles=titles,
                            persons=fg_persons,
                            persons_row_source=b_source,
                            face_sheet_profession=face_sheet_profession,
                            v_prof_enabled_norm_keys=v_prof_enabled_norm_keys,
                            v_prof_enabled_by_fio=v_prof_enabled_by_fio,
                            v_prof_main_by_fio=v_prof_main_by_fio,
                        )
                        text = _apply_program_fg_lines_after_anchor(text, fg_lines)
                        if technical_protocol and (merged_rows or persons):
                            # Как DOCX tech: строки работников без блока «Программа…»
                            text = _apply_technical_results_table_rebuild(
                                text,
                                persons=merged_rows or persons,
                                grade=grade,
                                registry_no=registry_no,
                                check_type=check_type,
                            )
                        elif titles:
                            text = _apply_results_table_rebuild(
                                text,
                                program_keys=keys,
                                program_titles=titles,
                                b_rows=b_rows if b_rows else merged_rows,
                                merged_rows=merged_rows,
                                grade=grade,
                                registry_no=registry_no,
                                check_type=check_type,
                                excel_path=excel,
                                face_sheet_profession=face_sheet_profession,
                                persons_row_source=b_source,
                                v_prof_enabled_norm_keys=v_prof_enabled_norm_keys,
                                v_prof_enabled_by_fio=v_prof_enabled_by_fio,
                                v_prof_main_by_fio=v_prof_main_by_fio,
                                trained_registry_path=reg_path,
                                protocol_no=protocol_no,
                                date_str=date_str,
                            )
                        elif persons:
                            text = _apply_results_tables(
                                text,
                                table_persons=persons,
                                grade=grade,
                                registry_no=registry_no,
                                check_type=check_type,
                                face_sheet_profession=face_sheet_profession,
                                v_prof_main_by_fio=v_prof_main_by_fio,
                            )
                        content_xml = text
                        data = text.encode("utf-8")
                    if info.filename == "mimetype":
                        zout.writestr(info, data, compress_type=zipfile.ZIP_STORED)
                    else:
                        zout.writestr(info, data)
    except zipfile.BadZipFile as e:
        raise ProtocolOdtError(f"Файл не является корректным ODT: {path}") from e

    if content_xml is None:
        raise ProtocolOdtError(f"В ODT нет content.xml: {path}")

    return ProtocolOdtResult(
        odt_bytes=out_buf.getvalue(),
        plain_text=_plain_from_content_xml(content_xml),
    )
