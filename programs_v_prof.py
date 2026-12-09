# -*- coding: utf-8 -*-
"""
Лист V_PROF в Programs_base.xlsx: поддержка старого и нового формата.

Старый: A — профессия; далее ПП/СИЗ/«Б» и столбцы «В».
Матрица: профессия; ПП, СИЗ, «Б»; столбцы с номерами 6,7,… — «Да».
OT: после СИЗ может быть «3 программа А», затем «4 программа Б».
С участками: слева функциональное подразделение, далее профессия и матрица.
Шапка протокола «В» — лист V столбец C; таблица и Минтруд «В» — лист V столбец B.
"""

from __future__ import annotations

import re
from dataclasses import dataclass
from functools import lru_cache
from pathlib import Path
from typing import Any, Literal

from v_program_registry_match import (
    header_title_for_v_program_id,
    norm_profession_key,
    table_text_for_v_prof_fragment,
    table_text_for_v_program_id,
)

V_PROF_SHEET_NAME = "V_PROF"

_YES_MARKERS = frozenset(
    {
        "да",
        "yes",
        "y",
        "1",
        "+",
        "x",
        "х",
        "true",
        "истина",
    }
)


@dataclass(frozen=True)
class VProfLayout:
    format: Literal["legacy", "matrix"]
    col_profession: int  # 0-based
    col_b: int
    col_pp: int
    col_siz: int
    v_marker_columns: tuple[tuple[int, int], ...]  # (0-based col, program_id)
    last_col: int
    col_a: int | None = None  # «3 программа А», если есть в шапке

    @property
    def col_b_one_based(self) -> int:
        return self.col_b + 1

    @property
    def col_a_one_based(self) -> int | None:
        return None if self.col_a is None else self.col_a + 1

    @property
    def col_pp_one_based(self) -> int:
        return self.col_pp + 1

    @property
    def col_siz_one_based(self) -> int:
        return self.col_siz + 1


@dataclass(frozen=True)
class VProfProfessionCandidate:
    """Строка V_PROF (столбец A) с оценкой близости к введённой должности."""

    profession: str
    score: int
    v_program_count: int


@dataclass(frozen=True)
class VProfProfessionMatch:
    """Результат сопоставления введённой должности со строкой V_PROF."""

    profession_input: str
    profession_matched: str
    score: int  # 0..3 как в _select_best_row_by_profession_col_a
    v_program_count: int
    layout_format: str


def _normalize_header(value: object) -> str:
    if value is None:
        return ""
    s = str(value).strip().lower().replace("ё", "е")
    return re.sub(r"\s+", " ", s)


def _parse_program_id_from_header(header: str) -> int | None:
    if not header:
        return None
    m = re.match(r"^(\d+)\b", header)
    if m:
        return int(m.group(1))
    if header.isdigit():
        return int(header)
    return None


def _is_yes_marker(value: object) -> bool:
    if value is None:
        return False
    s = str(value).strip().lower().replace("ё", "е")
    if not s:
        return False
    if s in _YES_MARKERS:
        return True
    return s in ("✓", "v", "√")


def _detect_profession_column(header: tuple[Any, ...]) -> int:
    """Индекс столбца профессии (0-based); учитывает колонку «функциональное подразделение» слева."""
    for j, cell in enumerate(header):
        hn = _normalize_header(cell)
        if not hn:
            continue
        if "професс" in hn or hn in {"должность", "должности"}:
            return j
    return 0


def _is_header_program_a(hn: str) -> bool:
    """Заголовок столбца программы «А» (не путать с ID вроде «6»)."""
    if not hn:
        return False
    if hn in {"а", "a"}:
        return True
    if "программа а" in hn or hn.endswith(" а"):
        return True
    return bool(re.search(r"программ.*\bа\b", hn))


def _is_header_program_b(hn: str) -> bool:
    """Заголовок столбца программы «Б»."""
    if not hn:
        return False
    if hn in {"б", "b"}:
        return True
    if "программа б" in hn or hn.endswith(" б"):
        return True
    return bool(re.search(r"(^|\s)б(\s|$)|программ.*\bб\b", hn))


def _detect_layout_from_header(header: tuple[Any, ...]) -> VProfLayout:
    cols = len(header)
    col_profession = _detect_profession_column(header)
    # по умолчанию сразу справа от профессии: ПП, СИЗ, Б
    col_pp = col_profession + 1
    col_siz = col_profession + 2
    col_a: int | None = None
    col_b = col_profession + 3
    fmt: Literal["legacy", "matrix"] = "legacy"
    v_markers: list[tuple[int, int]] = []

    h_after_1 = (
        _normalize_header(header[col_profession + 1])
        if cols > col_profession + 1
        else ""
    )
    h_after_2 = (
        _normalize_header(header[col_profession + 2])
        if cols > col_profession + 2
        else ""
    )

    if ("пп" in h_after_1 or "первой помощ" in h_after_1) and (
        "сиз" in h_after_2 or ("средств" in h_after_2 and "защит" in h_after_2)
    ):
        fmt = "matrix"
        col_pp, col_siz = col_profession + 1, col_profession + 2
        # OT: «3 программа А» между СИЗ и «Б» — не принимать А за Б
        col_b = col_profession + 3
        for j in range(col_profession + 3, cols):
            hn = _normalize_header(header[j])
            if not hn:
                continue
            if _is_header_program_a(hn):
                col_a = j
                continue
            if _is_header_program_b(hn):
                col_b = j
                break
            # дошли до столбцов «В» (6, 7, …) без явного «Б»
            if _parse_program_id_from_header(hn) is not None:
                break
    elif _is_header_program_b(h_after_1):
        fmt = "legacy"
        col_b, col_pp, col_siz = (
            col_profession + 1,
            col_profession + 2,
            col_profession + 3,
        )
    else:
        for j in range(col_profession + 1, cols):
            hn = _normalize_header(header[j])
            if not hn:
                continue
            if ("пп" in hn and "программ" in hn) or (
                "пп" in hn and "первой помощ" in hn
            ):
                col_pp = j
            elif "сиз" in hn and (
                "программ" in hn or ("средств" in hn and "защит" in hn)
            ):
                col_siz = j
            elif _is_header_program_a(hn):
                col_a = j
            elif _is_header_program_b(hn):
                col_b = j

    reserved = {col_profession, col_b, col_pp, col_siz}
    if col_a is not None:
        reserved.add(col_a)
    scan_from = max(col_profession + 1, 0)
    for j in range(scan_from, cols):
        if j in reserved:
            continue
        pid = _parse_program_id_from_header(_normalize_header(header[j]))
        if pid is not None:
            v_markers.append((j, pid))
            fmt = "matrix"

    if not v_markers and cols > col_profession + 4:
        fmt = "legacy"
        start_v = (col_a + 1) if col_a is not None else (col_b + 1)
        for j in range(max(start_v, col_profession + 4), cols):
            if j in reserved:
                continue
            v_markers.append((j, j - col_profession - 3))

    last_col = max((c for c, _ in v_markers), default=cols - 1)
    last_col = max(last_col, col_b, col_pp, col_siz, col_profession)
    if col_a is not None:
        last_col = max(last_col, col_a)

    return VProfLayout(
        format=fmt,
        col_profession=col_profession,
        col_b=col_b,
        col_pp=col_pp,
        col_siz=col_siz,
        v_marker_columns=tuple(v_markers),
        last_col=last_col,
        col_a=col_a,
    )


def _read_header_row(path: Path) -> tuple[Any, ...]:
    from openpyxl import load_workbook
    from bundle_integration import resolve_openpyxl_workbook_path

    wb = load_workbook(resolve_openpyxl_workbook_path(path), read_only=True, data_only=True)
    try:
        names = {n.lower(): n for n in wb.sheetnames}
        sn = names.get(V_PROF_SHEET_NAME.lower())
        if not sn:
            return tuple()
        ws = wb[sn]
        row = next(ws.iter_rows(min_row=1, max_row=1, values_only=True), None)
        return tuple(row) if row else tuple()
    finally:
        wb.close()


@lru_cache(maxsize=8)
def get_v_prof_layout(path_str: str, mtime_ns: int) -> VProfLayout:
    """Кэш разметки V_PROF по пути и mtime файла."""
    _ = mtime_ns
    header = _read_header_row(Path(path_str))
    if not header:
        return VProfLayout(
            format="legacy",
            col_profession=0,
            col_b=1,
            col_pp=2,
            col_siz=3,
            v_marker_columns=tuple((j, j - 3) for j in range(4, 22)),
            last_col=21,
        )
    return _detect_layout_from_header(header)


def v_prof_layout_for_path(path: Path) -> VProfLayout:
    p = path.resolve()
    mtime = p.stat().st_mtime_ns if p.is_file() else 0
    return get_v_prof_layout(str(p), mtime)


def v_prof_row_program_header_titles(
    row: tuple[Any, ...],
    layout: VProfLayout,
    v_registry_rows: list[tuple[str, str, str, float | None]],
) -> list[str]:
    """Шапка протокола / FG: «В» — столбец C листа V (матрица «Да» + ID в шапке V_PROF)."""
    if layout.format == "legacy":
        from v_program_registry_match import match_v_registry_fragment

        out: list[str] = []
        for idx, _ in layout.v_marker_columns:
            if idx >= len(row):
                break
            cell = row[idx]
            if cell is None:
                continue
            t = str(cell).strip()
            if t and not _is_yes_marker(t):
                m = match_v_registry_fragment(t, v_registry_rows)
                if m and (m[0] or "").strip():
                    out.append((m[0] or "").strip())
                else:
                    out.append(t)
        return out

    titles: list[str] = []
    for col_idx, prog_id in layout.v_marker_columns:
        if col_idx >= len(row):
            continue
        if not _is_yes_marker(row[col_idx]):
            continue
        title = header_title_for_v_program_id(prog_id, v_registry_rows)
        titles.append(title if title else str(prog_id))
    return titles


def v_prof_row_program_table_fragments(
    row: tuple[Any, ...],
    layout: VProfLayout,
    v_registry_rows: list[tuple[str, str, str, float | None]],
) -> list[str]:
    """Таблица протокола / Минтруд «В»: столбец B листа V (матрица «Да» + ID в шапке V_PROF)."""
    if layout.format == "legacy":
        out: list[str] = []
        for idx, _ in layout.v_marker_columns:
            if idx >= len(row):
                break
            cell = row[idx]
            if cell is None:
                continue
            t = str(cell).strip()
            if t and not _is_yes_marker(t):
                out.append(table_text_for_v_prof_fragment(t, v_registry_rows))
        return out

    fragments: list[str] = []
    for col_idx, prog_id in layout.v_marker_columns:
        if col_idx >= len(row):
            continue
        if not _is_yes_marker(row[col_idx]):
            continue
        text = table_text_for_v_program_id(prog_id, v_registry_rows)
        fragments.append(text if text else str(prog_id))
    return fragments


def v_prof_row_program_titles(
    row: tuple[Any, ...],
    layout: VProfLayout,
    v_registry_rows: list[tuple[str, str, str, float | None]],
) -> list[str]:
    """Совместимость: заголовки для шапки (столбец C листа V)."""
    return v_prof_row_program_header_titles(row, layout, v_registry_rows)


def count_v_programs_for_row(
    row: tuple[Any, ...] | None, layout: VProfLayout
) -> int:
    if not row:
        return 0
    if layout.format == "legacy":
        n = 0
        for idx, _ in layout.v_marker_columns:
            if idx < len(row) and row[idx] is not None and str(row[idx]).strip():
                if not _is_yes_marker(row[idx]):
                    n += 1
        return n
    return sum(
        1
        for idx, _ in layout.v_marker_columns
        if idx < len(row) and _is_yes_marker(row[idx])
    )


_V_PROF_SKIP_HEADERS = frozenset(
    {
        "профессия",
        "должность",
        "специальность",
        "фио",
        "п/п",
        "наименование",
    }
)


def v_prof_search_prefix_keys(profession: str) -> tuple[str, ...]:
    """Первое и первые два слова должности (нормализованные) для быстрого отбора в V_PROF."""
    target = norm_profession_key(profession)
    if not target:
        return ()
    words = target.split()
    if not words:
        return ()
    keys: list[str] = [words[0]]
    if len(words) >= 2:
        keys.append(f"{words[0]} {words[1]}")
    return tuple(keys)


def v_prof_search_prefix_display(profession: str) -> str:
    """Текст для подсказки в интерфейсе: по какому началу фразы ищутся варианты."""
    keys = v_prof_search_prefix_keys(profession)
    if not keys:
        return ""
    if len(keys) == 1:
        return f"«{keys[0]}»"
    return f"«{keys[0]}» / «{keys[1]}»"


def _v_prof_row_matches_prefix(prof: str, prefix_keys: tuple[str, ...]) -> bool:
    """Строка V_PROF подходит, если начинается с 1–2 первых слов введённой должности (или наоборот)."""
    key = norm_profession_key(prof)
    if not key or not prefix_keys:
        return False
    for px in prefix_keys:
        if key.startswith(px) or px.startswith(key):
            return True
    return False


def _v_prof_row_matches_loose(prof: str, profession: str) -> bool:
    """
    Расширенное совпадение: подстрока или общее слово (≥4 букв), напр. «стропальщик» ↔ «стропальщик трмз».
    """
    key = norm_profession_key(prof)
    target = norm_profession_key(profession)
    if not key or not target:
        return False
    if key == target or target in key or key in target:
        return True
    for w in target.split():
        if len(w) >= 4 and w in key:
            return True
    for w in key.split():
        if len(w) >= 4 and w in target:
            return True
    return False


@lru_cache(maxsize=8)
def _load_v_prof_profession_rows(
    path_str: str, mtime_ns: int
) -> tuple[tuple[str, tuple[Any, ...]], ...]:
    """Все строки V_PROF: (профессия по layout.col_profession, полная строка)."""
    _ = mtime_ns
    from openpyxl import load_workbook
    from bundle_integration import resolve_openpyxl_workbook_path

    path = Path(path_str)
    layout = v_prof_layout_for_path(path)
    max_col = max(layout.last_col + 1, layout.col_profession + 1)
    wb = load_workbook(resolve_openpyxl_workbook_path(path), read_only=True, data_only=True)
    try:
        names = {n.lower(): n for n in wb.sheetnames}
        sn = names.get(V_PROF_SHEET_NAME.lower())
        if not sn:
            return tuple()
        ws = wb[sn]
        out: list[tuple[str, tuple[Any, ...]]] = []
        for row in ws.iter_rows(
            min_row=1,
            max_row=min(ws.max_row or 500, 2000),
            min_col=1,
            max_col=max_col,
            values_only=True,
        ):
            if not row or layout.col_profession >= len(row):
                continue
            raw_prof = row[layout.col_profession]
            if raw_prof is None:
                continue
            prof = str(raw_prof).strip()
            if not prof:
                continue
            key = norm_profession_key(prof)
            if not key or key in _V_PROF_SKIP_HEADERS:
                continue
            out.append((prof, tuple(row)))
        return tuple(out)
    finally:
        wb.close()


def similar_professions_in_v_prof(
    path: Path,
    profession: str,
    *,
    limit: int = 5,
    min_score: int = 1,
) -> list[VProfProfessionCandidate]:
    """
    Похожие профессии из столбца A листа V_PROF для выпадающего списка.
    Сначала отбор только по началу фразы (1–2 первых слова), без перебора всего листа.
    """
    pr = (profession or "").strip()
    if not pr or not path.is_file():
        return []
    p = path.resolve()
    mtime = p.stat().st_mtime_ns
    rows = _load_v_prof_profession_rows(str(p), mtime)
    if not rows:
        return []
    layout = v_prof_layout_for_path(p)
    target = norm_profession_key(pr)
    prefix_keys = v_prof_search_prefix_keys(pr)
    pool: list[tuple[str, tuple[Any, ...]]] = []
    for prof, row in rows:
        key = norm_profession_key(prof)
        if key == target:
            pool.append((prof, row))
            continue
        if prefix_keys and _v_prof_row_matches_prefix(prof, prefix_keys):
            pool.append((prof, row))
    if not pool:
        for prof, row in rows:
            if _v_prof_row_matches_loose(prof, pr):
                pool.append((prof, row))
    if not pool:
        return []

    scored: list[VProfProfessionCandidate] = []
    seen: set[str] = set()
    for prof, row in pool:
        key = norm_profession_key(prof)
        if key in seen:
            continue
        score = 0
        if key == target:
            score = 3
        elif target in key or key in target:
            score = 2
        elif prefix_keys and _v_prof_row_matches_prefix(prof, prefix_keys):
            score = 1
        elif _v_prof_row_matches_loose(prof, pr):
            score = 1
        if score < min_score:
            continue
        seen.add(key)
        scored.append(
            VProfProfessionCandidate(
                profession=prof,
                score=score,
                v_program_count=count_v_programs_for_row(row, layout),
            )
        )
    scored.sort(
        key=lambda c: (-c.score, -c.v_program_count, c.profession.lower())
    )
    return scored[: max(1, limit)]


def v_prof_candidates_for_profession_list(
    path: Path,
    professions: list[str],
    *,
    limit_per: int = 4,
    total_limit: int = 12,
) -> list[VProfProfessionCandidate]:
    """Варианты V_PROF по нескольким должностям (совмещения из списка сотрудников)."""
    merged: list[VProfProfessionCandidate] = []
    seen: set[str] = set()
    for pr in professions:
        t = (pr or "").strip()
        if not t:
            continue
        for c in similar_professions_in_v_prof(path, t, limit=limit_per):
            k = norm_profession_key(c.profession)
            if k in seen:
                continue
            seen.add(k)
            merged.append(c)
    merged.sort(
        key=lambda c: (-c.score, -c.v_program_count, c.profession.lower())
    )
    return merged[: max(1, total_limit)]


def match_profession_in_v_prof(
    path: Path, profession: str, *, select_row_fn
) -> VProfProfessionMatch | None:
    """Сопоставление должности (лицевая часть / rabotnik) с колонкой «Профессия» листа V_PROF."""
    pr = (profession or "").strip()
    if not pr or not path.is_file():
        return None
    layout = v_prof_layout_for_path(path)
    row = select_row_fn(path, pr)
    if not row or layout.col_profession >= len(row):
        return None
    raw = row[layout.col_profession]
    if raw is None or not str(raw).strip():
        return None
    matched = str(raw).strip()
    target = norm_profession_key(pr)
    matched_n = norm_profession_key(matched)
    score = 0
    if matched_n == target:
        score = 3
    elif target in matched_n or matched_n in target:
        score = 2
    else:
        score = 1
    return VProfProfessionMatch(
        profession_input=pr,
        profession_matched=matched,
        score=score,
        v_program_count=count_v_programs_for_row(row, layout),
        layout_format=layout.format,
    )
