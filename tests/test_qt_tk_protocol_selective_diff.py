# -*- coding: utf-8 -*-
"""Приёмка: выборочный diff протокола ОТ/TECH — Qt ODT vs tk DOCX на одних данных.

Полный посимвольный diff шаблонов не требуется (разные форматы/вёрстка).
Сверяем ключевые маркеры plain_text: ФИО, дата, №, оценка, программы, TECH-поля.
"""

from __future__ import annotations

import re
import unittest
from pathlib import Path

try:
    from _bootstrap import ROOT, setup_main_project_paths
except ImportError:
    from tests._bootstrap import ROOT, setup_main_project_paths

setup_main_project_paths()

from employees_io import EmployeeRecord  # noqa: E402


def _norm_plain(text: str) -> str:
    """Схлопнуть пробелы/переносы для устойчивого поиска маркеров."""
    t = (text or "").replace("\u00a0", " ")
    t = re.sub(r"[ \t]+", " ", t)
    t = re.sub(r"\n{2,}", "\n", t)
    return t.strip()


_MONTH_RU = {
    1: "января",
    2: "февраля",
    3: "марта",
    4: "апреля",
    5: "мая",
    6: "июня",
    7: "июля",
    8: "августа",
    9: "сентября",
    10: "октября",
    11: "ноября",
    12: "декабря",
}


def _assert_markers(test: unittest.TestCase, label: str, plain: str, markers: list[str]) -> None:
    body = _norm_plain(plain)
    low = body.lower()
    missing = [m for m in markers if m and m.lower() not in low]
    test.assertFalse(
        missing,
        msg=f"{label}: нет маркеров {missing!r}\n--- fragment ---\n{body[:1200]}",
    )


def _assert_date_present(test: unittest.TestCase, label: str, plain: str, date_str: str) -> None:
    """Дата в DOCX часто «25» ноября 2026 г.; в ODT может остаться 25.11.2026."""
    body = _norm_plain(plain)
    low = body.lower()
    m = re.match(r"^(\d{1,2})\.(\d{1,2})\.(\d{4})$", (date_str or "").strip())
    test.assertIsNotNone(m, msg=f"ожидалась дата ДД.ММ.ГГГГ, получено {date_str!r}")
    assert m is not None
    day, month, year = int(m.group(1)), int(m.group(2)), int(m.group(3))
    dotted = f"{day:02d}.{month:02d}.{year}"
    month_name = _MONTH_RU[month]
    ok = dotted in body or (
        str(day) in body and month_name in low and str(year) in body
    )
    test.assertTrue(
        ok,
        msg=(
            f"{label}: нет даты {date_str} "
            f"(ни {dotted}, ни «{day}» {month_name} {year})\n{body[:400]}"
        ),
    )


def _assert_no_raw_placeholders(test: unittest.TestCase, label: str, plain: str) -> None:
    leftovers = re.findall(r"\{\{[A-Za-zА-Яа-я0-9_]+\}\}", plain or "")
    # TECH/ОТ плейсхолдеры не должны оставаться после заполнения
    critical = [
        p
        for p in leftovers
        if any(
            k in p.upper()
            for k in (
                "PROTOCOL",
                "DATE",
                "ФИО",
                "ПРОТОКОЛ",
                "ДАТА",
                "TECH_",
                "ТЕХ_",
                "GRADE",
                "ОЦЕНК",
            )
        )
    ]
    test.assertFalse(critical, msg=f"{label}: остались плейсхолдеры {critical!r}")


class TestQtTkProtocolSelectiveDiff(unittest.TestCase):
    @classmethod
    def setUpClass(cls) -> None:
        from ui_pyside6.app.services.forms_catalog import FormsCatalog

        cls.catalog = FormsCatalog()
        cls.excel = cls.catalog.programs_workbook_for_openpyxl()
        cls.bundle = ROOT / "bundle"
        cls.docx_ot = cls.bundle / "default_protocol.docx"
        cls.docx_tech = cls.bundle / "default_protocol_tehnicheskiy.docx"
        if not cls.docx_ot.is_file():
            raise unittest.SkipTest(f"нет tk-шаблона: {cls.docx_ot}")
        if not cls.docx_tech.is_file():
            raise unittest.SkipTest(f"нет tk tech-шаблона: {cls.docx_tech}")

    def _employee(self) -> EmployeeRecord:
        return EmployeeRecord(
            fio="Сверкин Сергей Сергеевич",
            profession="Слесарь",
            profession2="Электрик",
            subdivision="Цех №1",
        )

    def _build_tk_docx(
        self,
        *,
        template: Path,
        technical: bool,
        emp: EmployeeRecord,
        protocol_no: str,
        date_str: str,
        program_keys: list[str],
        program_titles: list[str],
        grade: str = "удовлетворительно",
        check_type: str = "плановая",
        tech_program_name: str = "",
        tech_approver: str = "",
        tech_approval_date_raw: str = "",
    ) -> str:
        from protocol_docx import (
            build_filled_protocol_document,
            document_to_plain_text,
        )

        doc, _excess = build_filled_protocol_document(
            template,
            protocol_no=protocol_no,
            date_str=date_str,
            theme="",
            table_persons=[emp],
            program_titles=program_titles,
            program_keys=program_keys,
            excel_path=self.excel,
            persons_b_row_source=[emp],
            grade=grade,
            check_type=check_type,
            technical_protocol=technical,
            tech_program_name=tech_program_name,
            tech_approver=tech_approver,
            tech_approval_date_raw=tech_approval_date_raw,
            face_sheet_profession=emp.profession,
        )
        return document_to_plain_text(doc)

    def _build_qt_odt(
        self,
        *,
        technical: bool,
        emp: EmployeeRecord,
        protocol_no: str,
        date_str: str,
        program_keys: list[str],
        program_titles: list[str],
        grade: str = "удовлетворительно",
        check_type: str = "плановая",
        tech_program_name: str = "",
        tech_approver: str = "",
        tech_approval_date_raw: str = "",
    ) -> str:
        from ui_pyside6.app.services.protocol_build_service import (
            ProtocolBuildRequest,
            ProtocolBuildService,
        )

        svc = ProtocolBuildService.from_forms_catalog(self.catalog)
        result = svc.build(
            ProtocolBuildRequest(
                protocol_no=protocol_no,
                date_str=date_str,
                table_persons=[emp],
                program_titles=program_titles,
                program_keys=program_keys,
                excel_path=self.excel,
                persons_b_row_source=[emp],
                grade=grade,
                check_type=check_type,
                technical_protocol=technical,
                tech_program_name=tech_program_name,
                tech_approver=tech_approver,
                tech_approval_date_raw=tech_approval_date_raw,
                face_sheet_profession=emp.profession,
            )
        )
        self.assertTrue(result.is_odt, msg="канон Qt — ODT")
        return result.plain_text

    def test_ot_selective_markers_match(self) -> None:
        emp = self._employee()
        protocol_no = "42"
        date_str = "25.11.2026"
        keys = ["B", "PP"]
        titles = [
            "Программа обучения по охране труда «Б» (выборочный diff)",
            "Программа первой помощи (выборочный diff)",
        ]
        tk_plain = self._build_tk_docx(
            template=self.docx_ot,
            technical=False,
            emp=emp,
            protocol_no=protocol_no,
            date_str=date_str,
            program_keys=keys,
            program_titles=titles,
        )
        qt_plain = self._build_qt_odt(
            technical=False,
            emp=emp,
            protocol_no=protocol_no,
            date_str=date_str,
            program_keys=keys,
            program_titles=titles,
        )
        markers = [
            "Сверкин",
            protocol_no,
            "Слесарь",
            "Электрик",  # блок «Б» — все профессии
            "удовлетворительно",
            "выборочный diff",
            "плановая",
        ]
        _assert_markers(self, "tk DOCX OT", tk_plain, markers)
        _assert_markers(self, "Qt ODT OT", qt_plain, markers)
        _assert_date_present(self, "tk DOCX OT", tk_plain, date_str)
        _assert_date_present(self, "Qt ODT OT", qt_plain, date_str)
        _assert_no_raw_placeholders(self, "tk DOCX OT", tk_plain)
        _assert_no_raw_placeholders(self, "Qt ODT OT", qt_plain)

    def test_tech_selective_markers_match(self) -> None:
        emp = self._employee()
        protocol_no = "7"
        date_str = "25.11.2026"
        tech_name = "Программа технических знаний DIFF-TECH"
        tech_approver = "Утверждаев У.У."
        tech_date = "10.05.2026"
        keys = ["TECH"]
        titles = [tech_name]
        tk_plain = self._build_tk_docx(
            template=self.docx_tech,
            technical=True,
            emp=emp,
            protocol_no=protocol_no,
            date_str=date_str,
            program_keys=keys,
            program_titles=titles,
            tech_program_name=tech_name,
            tech_approver=tech_approver,
            tech_approval_date_raw=tech_date,
        )
        qt_plain = self._build_qt_odt(
            technical=True,
            emp=emp,
            protocol_no=protocol_no,
            date_str=date_str,
            program_keys=keys,
            program_titles=titles,
            tech_program_name=tech_name,
            tech_approver=tech_approver,
            tech_approval_date_raw=tech_date,
        )
        markers = [
            "Сверкин",
            protocol_no,
            tech_name,
            "Утверждаев",
            "Слесарь",
        ]
        _assert_markers(self, "tk DOCX TECH", tk_plain, markers)
        _assert_markers(self, "Qt ODT TECH", qt_plain, markers)
        _assert_date_present(self, "tk DOCX TECH", tk_plain, date_str)
        _assert_date_present(self, "Qt ODT TECH", qt_plain, date_str)
        _assert_no_raw_placeholders(self, "tk DOCX TECH", tk_plain)
        _assert_no_raw_placeholders(self, "Qt ODT TECH", qt_plain)
        # маркер-шаблон строки таблицы не должен остаться
        self.assertNotRegex(
            _norm_plain(qt_plain),
            r"(?m)^\s*ФИО\s*$",
            msg="Qt TECH: в таблице остался маркер «ФИО»",
        )


if __name__ == "__main__":
    unittest.main()
