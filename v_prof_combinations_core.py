# -*- coding: utf-8 -*-
"""Логика совмещений должностей для программ «В» (без UI).

Используется tk-диалогом и Qt ``VProfCombinationsDialog``.
"""

from __future__ import annotations

from dataclasses import dataclass, field

from employees_io import EmployeeRecord
from v_program_registry_match import norm_profession_key


@dataclass
class VProfCombinationConfig:
    """Настройки совмещений: отдельно по каждому ФИО."""

    main_by_fio: dict[str, str] = field(default_factory=dict)
    enabled_by_fio: dict[str, frozenset[str]] = field(default_factory=dict)

    def global_enabled_norm_keys(self) -> frozenset[str]:
        """Объединение отмеченных должностей (для шапки протокола)."""
        out: set[str] = set()
        for keys in self.enabled_by_fio.values():
            out.update(keys)
        return frozenset(out)


def professions_ordered_from_records(records: list[EmployeeRecord]) -> list[str]:
    """Уникальные должности из записей (основная и совмещаемая), порядок первого появления."""
    out: list[str] = []
    seen: set[str] = set()
    for rec in records:
        for pr in (rec.profession, rec.profession2):
            t = (pr or "").strip()
            if not t:
                continue
            k = norm_profession_key(t)
            if k in seen:
                continue
            seen.add(k)
            out.append(t)
    return out


def professions_by_fio(
    records: list[EmployeeRecord],
) -> list[tuple[str, str, list[str]]]:
    """
    Группы по ФИО: (ключ, отображаемое ФИО, список уникальных должностей).
    Порядок — как в records.
    """
    order: list[str] = []
    buckets: dict[str, list[str]] = {}
    display: dict[str, str] = {}
    for rec in records:
        fio = (rec.fio or "").strip()
        key = norm_profession_key(fio) or f"__empty_{len(order)}__"
        if key not in buckets:
            buckets[key] = []
            order.append(key)
            display[key] = fio or "(без ФИО)"
        profs = professions_ordered_from_records([rec])
        for p in profs:
            pk = norm_profession_key(p)
            if not any(norm_profession_key(x) == pk for x in buckets[key]):
                buckets[key].append(p)
    return [(k, display[k], buckets[k]) for k in order]


def needs_combinations_dialog(records: list[EmployeeRecord]) -> bool:
    """Нужен выбор совмещений, если у кого-то больше одной должности в выборе."""
    for _key, _fio, profs in professions_by_fio(records):
        if len(profs) > 1:
            return True
    return False


def expand_records_with_fio_professions(
    selected: list[EmployeeRecord],
    all_employees: list[EmployeeRecord],
) -> list[EmployeeRecord]:
    """
    Дополнить выбор всеми должностями того же ФИО из полного списка.

    После «Добавить» с совмещением в списке две строки; пользователь часто
    отмечает одну — для диалога основной/совмещаемой нужны обе.
    """
    if not selected:
        return []
    selected_keys = {
        norm_profession_key((rec.fio or "").strip()) for rec in selected
    }
    selected_keys.discard("")

    out: list[EmployeeRecord] = list(selected)
    seen_ids = {id(rec) for rec in selected}
    known_prof: dict[str, set[str]] = {}
    for rec in selected:
        key = norm_profession_key((rec.fio or "").strip())
        if not key:
            continue
        known_prof.setdefault(key, set()).update(
            norm_profession_key(p) for p in professions_ordered_from_records([rec])
        )

    for rec in all_employees:
        key = norm_profession_key((rec.fio or "").strip())
        if not key or key not in selected_keys:
            continue
        new_keys = {
            norm_profession_key(p) for p in professions_ordered_from_records([rec])
        }
        already = known_prof.setdefault(key, set())
        if not new_keys - already:
            continue
        if id(rec) in seen_ids:
            already.update(new_keys)
            continue
        out.append(rec)
        seen_ids.add(id(rec))
        already.update(new_keys)
    return out


def selection_signature(records: list[EmployeeRecord]) -> str:
    parts: list[str] = []
    for key, _fio, profs in professions_by_fio(records):
        parts.append(f"{key}:{','.join(norm_profession_key(p) for p in profs)}")
    return "|".join(parts)


def validate_combination_choice(
    *,
    main_by_fio: dict[str, str],
    enabled_by_fio: dict[str, frozenset[str]],
    groups: list[tuple[str, str, list[str]]],
) -> str | None:
    """Текст ошибки или None, если выбор корректен."""
    for fio_key, _fio, _profs in groups:
        enabled_keys = enabled_by_fio.get(fio_key) or frozenset()
        if not enabled_keys:
            return (
                "У каждого сотрудника отметьте хотя бы одну должность "
                "для программ «В»."
            )
        main = (main_by_fio.get(fio_key) or "").strip()
        if not main or norm_profession_key(main) not in enabled_keys:
            return (
                "Для каждого сотрудника выберите основную должность "
                "среди отмеченных."
            )
    return None
