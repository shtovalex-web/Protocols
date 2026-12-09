# -*- coding: utf-8 -*-
"""Реестр Минтруда → программа «Б» при совмещаемой профессии.

В 1.5.5 подстановка шла через employee_with_face_sheet_profession: должность
лицевой части подменяла совмещение, и № для второй строки «Б» не находился
(или дублировался номер основной).
"""

from __future__ import annotations

import unittest
from pathlib import Path

from tests._bootstrap import setup_main_project_paths

setup_main_project_paths()

from employees_io import EmployeeRecord
from mintrud_trained_registry import (
    TrainedRegistryIndex,
    TrainedRegistryRow,
    _build_registry_lookup_indexes,
)
from protocol_docx import (
    employee_for_program_registry_lookup,
    employee_with_face_sheet_profession,
    expand_persons_block_b_rows,
)


def _index(rows: list[TrainedRegistryRow]) -> TrainedRegistryIndex:
    by_s, by_f = _build_registry_lookup_indexes(rows)
    return TrainedRegistryIndex(
        rows=rows,
        source_path=Path("."),
        _by_snils=by_s,
        _by_fio=by_f,
    )


def _lookup_b_numbers(
    emp_row: EmployeeRecord,
    idx: TrainedRegistryIndex,
    *,
    title: str,
    protocol: str,
    face_sheet: str,
) -> list[str]:
    """Как в _rebuild_protocol_result_table для pk==B."""
    p_lookup = employee_for_program_registry_lookup(
        emp_row,
        program_key="B",
        face_sheet_profession=face_sheet,
    )
    cand = idx.candidates_for_employee(
        p_lookup,
        [protocol],
        apply_profession_filter_for_registry=True,
    )
    return idx.registry_numbers_for_hints(
        cand,
        [title],
        emp=p_lookup,
        require_profession_for_registry=True,
    )


class TestProtocolBRegistryDualProfession(unittest.TestCase):
    def setUp(self) -> None:
        self.emp = EmployeeRecord(
            fio="Иванов Иван Иванович",
            profession="Токарь",
            profession2="Фрезеровщик",
            subdivision="Цех",
            snils="",
        )
        self.title = "Обучение по охране труда"
        self.protocol = "15"
        self.face = "Токарь"

    def test_expand_gives_one_row_per_profession(self) -> None:
        rows = expand_persons_block_b_rows([self.emp])
        self.assertEqual([r.profession for r in rows], ["Токарь", "Фрезеровщик"])
        self.assertTrue(all(not (r.profession2 or "").strip() for r in rows))

    def test_b_lookup_keeps_row_profession_not_face_sheet(self) -> None:
        rows = expand_persons_block_b_rows([self.emp])
        second = rows[1]
        looked = employee_for_program_registry_lookup(
            second,
            program_key="B",
            face_sheet_profession=self.face,
        )
        self.assertEqual(looked.profession, "Фрезеровщик")
        buggy = employee_with_face_sheet_profession(
            second, face_sheet_profession=self.face
        )
        self.assertEqual(buggy.profession, "Токарь")

    def test_both_b_rows_get_own_registry_numbers(self) -> None:
        rows = expand_persons_block_b_rows([self.emp])
        idx = _index(
            [
                TrainedRegistryRow(
                    fio=self.emp.fio,
                    snils_digits="",
                    protocol=self.protocol,
                    program=self.title,
                    registry_num="111",
                    doc_date="",
                    position="Токарь",
                ),
                TrainedRegistryRow(
                    fio=self.emp.fio,
                    snils_digits="",
                    protocol=self.protocol,
                    program=self.title,
                    registry_num="222",
                    doc_date="",
                    position="Фрезеровщик",
                ),
            ]
        )
        nums = [
            _lookup_b_numbers(
                r,
                idx,
                title=self.title,
                protocol=self.protocol,
                face_sheet=self.face,
            )
            for r in rows
        ]
        self.assertEqual(nums, [["111"], ["222"]])

    def test_combined_profession_number_when_main_absent_in_registry(self) -> None:
        """Как в жалобе: номер есть только на совмещение — он должен попасть в «Б»."""
        rows = expand_persons_block_b_rows([self.emp])
        idx = _index(
            [
                TrainedRegistryRow(
                    fio=self.emp.fio,
                    snils_digits="",
                    protocol=self.protocol,
                    program=self.title,
                    registry_num="222",
                    doc_date="",
                    position="Фрезеровщик",
                ),
            ]
        )
        nums = [
            _lookup_b_numbers(
                r,
                idx,
                title=self.title,
                protocol=self.protocol,
                face_sheet=self.face,
            )
            for r in rows
        ]
        self.assertEqual(nums[0], [""])
        self.assertEqual(nums[1], ["222"])


if __name__ == "__main__":
    unittest.main()
