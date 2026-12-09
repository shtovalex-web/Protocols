# -*- coding: utf-8 -*-
"""Шапка комиссии, подписи без дублей, FG: Б — все профессии / ПП·СИЗ — основная."""

from __future__ import annotations

import unittest
from unittest import mock

try:
    from _bootstrap import setup_main_project_paths
except ImportError:
    from tests._bootstrap import setup_main_project_paths

setup_main_project_paths()

from employees_io import EmployeeRecord  # noqa: E402


class TestOdtCommissionAndFg(unittest.TestCase):
    def test_header_fills_order_and_commission_from_payload(self) -> None:
        from ui_pyside6.app.services.forms_catalog import FormsCatalog
        from ui_pyside6.app.services.protocol_odt import fill_protocol_odt

        template = FormsCatalog().protocol_template_raw(technical=False)
        emp = EmployeeRecord(fio="Работник Р.Р.", profession="Слесарь", subdivision="А")

        payload = {
            "date_words": "«01» января 2025 г.",
            "order_no": "15",
            # genitive в payload больше не используем для шапки ODT
            "chair": "Иванова А.А., председателя",
            "members": "Сидорова А.П.\tПетрова В.В.",
            "venue_subdivision": "Цех",
            "order_approver": "директор Иванов",
        }
        chair = EmployeeRecord(fio="Иванов А.А.", profession="Главный инженер")
        m1 = EmployeeRecord(fio="Сидоров А.П.", profession="Инженер")
        m2 = EmployeeRecord(fio="Петров В.В.", profession="Инженер")
        m3 = EmployeeRecord(fio="Черных Д.А.", profession="Инженер")
        with mock.patch(
            "commission_admin.build_commission_template_payload",
            return_value=payload,
        ), mock.patch(
            "commission_admin.load_commission_state_from_db",
            return_value=("15", "01.01.2025", chair, [m1, m2, m3]),
        ):
            result = fill_protocol_odt(
                template,
                protocol_no="1",
                date_str="25.11.2026",
                table_persons=[emp],
                program_keys=["B"],
                program_titles=["Программа обучения «Б»"],
                grade="удовлетворительно",
                chair_fio="",
                members_fio="",
            )
        plain = result.plain_text
        self.assertNotIn("{{ПРЕДСЕДАТЕЛЬ_ФИО}}", plain)
        self.assertNotIn("{{ЧЛЕНЫ_КОМИССИИ_ФИО}}", plain)
        self.assertNotIn("{{УТВЕРДИЛ_ПРИКАЗ}}", plain)
        self.assertIn("№", plain)
        self.assertIn("15", plain)
        # шапка — только именительный, должности как в БД (без склонения)
        self.assertRegex(
            plain.replace("\xa0", " "),
            r"председателя\s+Иванов А\.А\., Главный инженер",
            msg="в шапке — именительный ФИО и должность без склонения",
        )
        self.assertIn("Сидоров А.П., Инженер", plain)
        self.assertNotIn("Иванова А.А.", plain)
        self.assertNotIn("Сидорова А.П.", plain)

    def test_header_members_laid_out_in_two_columns(self) -> None:
        """Члены комиссии в шапке — два столбца с позицией табуляции (не хаотично)."""
        import zipfile
        from io import BytesIO

        from ui_pyside6.app.services.forms_catalog import FormsCatalog
        from ui_pyside6.app.services.protocol_odt import fill_protocol_odt

        template = FormsCatalog().protocol_template_raw(technical=False)
        emp = EmployeeRecord(fio="Работник Р.Р.", profession="Слесарь", subdivision="А")
        chair = EmployeeRecord(fio="Иванов А.А.", profession="ГИ")
        members = [
            EmployeeRecord(fio="Сидоров А.П.", profession="Инженер 1"),
            EmployeeRecord(fio="Петров В.В.", profession="Инженер 2"),
            EmployeeRecord(fio="Черных Д.А.", profession="Инженер 3"),
            EmployeeRecord(fio="Козлов К.К.", profession="Инженер 4"),
        ]
        with mock.patch(
            "commission_admin.load_commission_state_from_db",
            return_value=("1", "01.01.2025", chair, members),
        ), mock.patch(
            "commission_admin.build_commission_template_payload",
            return_value={
                "date_words": "«01» января 2025 г.",
                "order_no": "1",
                "chair": "",
                "members": "",
                "venue_subdivision": "",
                "order_approver": "утв",
            },
        ):
            result = fill_protocol_odt(
                template,
                protocol_no="2",
                date_str="25.11.2026",
                table_persons=[emp],
                program_keys=["B"],
                program_titles=["Программа «Б»"],
                grade="удовлетворительно",
            )
        with zipfile.ZipFile(BytesIO(result.odt_bytes)) as zf:
            xml = zf.read("content.xml").decode("utf-8")
        self.assertIn('style:name="ProtocolOdtCommMembers"', xml)
        self.assertIn('style:position="8.4cm"', xml)
        self.assertIn("<text:tab/>", xml)
        # две пары в двух столбцах: 1–2 и 3–4
        self.assertIn("Сидоров А.П., Инженер 1", xml)
        self.assertIn("Петров В.В., Инженер 2", xml)
        # первая половина списка — левый столбец, вторая — правый
        self.assertRegex(
            xml,
            r"Сидоров А\.П\., Инженер 1</text:span><text:tab/>"
            r'<text:span text:style-name="ProtocolOdtCellT">'
            r"Черных Д\.А\., Инженер 3",
        )
        self.assertRegex(
            xml,
            r"Петров В\.В\., Инженер 2</text:span><text:tab/>"
            r'<text:span text:style-name="ProtocolOdtCellT">'
            r"Козлов К\.К\., Инженер 4",
        )

    def test_member_signatures_not_duplicated_in_two_columns(self) -> None:
        from ui_pyside6.app.services.forms_catalog import FormsCatalog
        from ui_pyside6.app.services.protocol_odt import fill_protocol_odt

        template = FormsCatalog().protocol_template_raw(technical=False)
        emp = EmployeeRecord(fio="Работник Р.Р.", profession="Слесарь", subdivision="А")
        chair = EmployeeRecord(fio="Иванов А.А.", profession="ГИ")
        members = [
            EmployeeRecord(fio="Сидоров А.П.", profession="И1"),
            EmployeeRecord(fio="Петров В.В.", profession="И2"),
            EmployeeRecord(fio="Черных Д.А.", profession="И3"),
        ]
        with mock.patch(
            "commission_admin.load_commission_state_from_db",
            return_value=("1", "01.01.2025", chair, members),
        ), mock.patch(
            "commission_admin.build_commission_template_payload",
            return_value={
                "date_words": "«01» января 2025 г.",
                "order_no": "1",
                "chair": "Иванова А.А.",
                "members": "Сидорова\tПетрова\nЧерных",
                "venue_subdivision": "",
                "order_approver": "утв",
            },
        ):
            result = fill_protocol_odt(
                template,
                protocol_no="2",
                date_str="25.11.2026",
                table_persons=[emp],
                program_keys=["B"],
                program_titles=["Программа «Б»"],
                grade="удовлетворительно",
            )
        plain = result.plain_text
        # Шапка (с должностью) + одна подпись; не дубль в двух колонках подписей
        for name, prof in (
            ("Сидоров А.П.", "И1"),
            ("Петров В.В.", "И2"),
            ("Черных Д.А.", "И3"),
        ):
            self.assertEqual(
                plain.count(f"{name}, {prof}"),
                1,
                msg=f"в шапке ожидался именительный «{name}, {prof}»",
            )
            self.assertEqual(
                plain.count(name),
                2,
                msg=f"ожидались шапка+подпись для «{name}», было {plain.count(name)}",
            )

    def test_fg_b_all_professions_pp_siz_only_main(self) -> None:
        from ui_pyside6.app.services.protocol_odt import _fg_lines_b_all_pp_siz_main

        lines = _fg_lines_b_all_pp_siz_main(
            program_keys=["B", "PP", "SIZ"],
            all_professions=["Слесарь", "Электрик"],
            main_professions=["Слесарь"],
            line_for=lambda pr, key: f"{key}:{pr}",
        )
        self.assertEqual(
            lines,
            [
                "B:Слесарь",
                "B:Электрик",
                "PP:Слесарь",
                "SIZ:Слесарь",
            ],
        )
        # ПП/СИЗ не для совмещения
        self.assertNotIn("PP:Электрик", lines)
        self.assertNotIn("SIZ:Электрик", lines)

    def test_fg_dedupes_identical_program_text(self) -> None:
        """Одинаковый текст «Б»/ПП/СИЗ — один раз, даже для разных профессий."""
        from ui_pyside6.app.services.protocol_odt import _fg_lines_b_all_pp_siz_main

        lines = _fg_lines_b_all_pp_siz_main(
            program_keys=["B", "PP", "SIZ"],
            all_professions=["Электромонтер", "Сварщик", "Аккумуляторщик"],
            main_professions=["Электромонтер", "Сварщик", "Аккумуляторщик"],
            line_for=lambda pr, key: {
                "B": f"- Программа (Б) для {pr}",
                "PP": "- Оказание первой помощи пострадавшим",
                "SIZ": "- Использование (применение) средств индивидуальной защиты",
            }[key],
        )
        b_lines = [ln for ln in lines if "(Б)" in ln]
        self.assertEqual(len(b_lines), 3)  # разный «для …»
        self.assertEqual(
            lines.count("- Оказание первой помощи пострадавшим"),
            1,
        )
        self.assertEqual(
            lines.count(
                "- Использование (применение) средств индивидуальной защиты"
            ),
            1,
        )
        # точный дубль «Б»
        lines2 = _fg_lines_b_all_pp_siz_main(
            program_keys=["B"],
            all_professions=["А", "Б", "А"],
            main_professions=["А"],
            line_for=lambda pr, key: "- Одна и та же программа (Б)",
        )
        self.assertEqual(lines2, ["- Одна и та же программа (Б)"])

    def test_resolve_fg_keeps_b_for_expanded_combination(self) -> None:
        """После expand_persons_block_b_rows face_sheet не должен съедать совмещение для «Б»."""
        import tempfile
        from pathlib import Path

        from protocol_docx import expand_persons_block_b_rows
        from ui_pyside6.app.services.protocol_odt import _resolve_program_fg_lines

        main = "Аккумуляторщик"
        combo = "Бетонщик"
        emp = EmployeeRecord(
            fio="Работник Р.Р.",
            profession=main,
            profession2=combo,
            subdivision="А",
        )
        b_rows = expand_persons_block_b_rows([emp])
        self.assertEqual(len(b_rows), 2)

        with tempfile.NamedTemporaryFile(suffix=".xlsx", delete=False) as tmp:
            excel = Path(tmp.name)
        try:
            with mock.patch(
                "protocol_docx._v_prof_select_best_row",
                side_effect=lambda _path, pr: ("row", pr),
            ), mock.patch(
                "protocol_docx._v_prof_anchor_line_from_row",
                side_effect=lambda row, col: (
                    f"- B для {row[1]}"
                    if col == 2
                    else (f"- PP для {row[1]}" if col == 3 else f"- SIZ для {row[1]}")
                ),
            ), mock.patch(
                "programs_v_prof.v_prof_layout_for_path",
                return_value=mock.Mock(
                    col_a_one_based=None,
                    col_b_one_based=2,
                    col_pp_one_based=3,
                    col_siz_one_based=4,
                ),
            ):
                lines = _resolve_program_fg_lines(
                    excel_path=excel,
                    program_keys=["B", "PP"],
                    program_titles=["Б", "ПП"],
                    persons=b_rows,
                    persons_row_source=[emp],
                    face_sheet_profession=main,
                    v_prof_enabled_norm_keys=None,
                    v_prof_enabled_by_fio=None,
                    v_prof_main_by_fio=None,
                )
        finally:
            excel.unlink(missing_ok=True)

        b_lines = [ln for ln in lines if ln.startswith("- B для")]
        self.assertEqual(
            sorted(b_lines),
            sorted([f"- B для {main}", f"- B для {combo}"]),
            msg=f"ожидались «Б» для основной и совмещения, получили: {lines!r}",
        )
        pp_lines = [ln for ln in lines if ln.startswith("- PP для")]
        self.assertEqual(pp_lines, [f"- PP для {main}"])

    def test_venue_and_approver_from_args_when_payload_empty(self) -> None:
        """Подразделение проверки и утвердивший приказ подставляются в ODT."""
        from ui_pyside6.app.services.forms_catalog import FormsCatalog
        from ui_pyside6.app.services.protocol_odt import fill_protocol_odt

        template = FormsCatalog().protocol_template_raw(technical=False)
        emp = EmployeeRecord(fio="Работник Р.Р.", profession="Слесарь", subdivision="А")
        empty_payload = {
            "date_words": "",
            "order_no": "",
            "chair": "",
            "members": "",
            "venue_subdivision": "",
            "order_approver": "",
        }
        with mock.patch(
            "commission_admin.build_commission_template_payload",
            return_value=empty_payload,
        ), mock.patch(
            "commission_admin.load_commission_state_from_db",
            return_value=("", "", None, []),
        ):
            result = fill_protocol_odt(
                template,
                protocol_no="1",
                date_str="25.11.2026",
                table_persons=[emp],
                program_keys=["B"],
                program_titles=["Б"],
                grade="удовлетворительно",
                venue_subdivision="ЛПДС Конда",
                order_approver="Т.А. Слепнев",
                chair_fio="Иванов А.А.",
                members_fio="Сидоров А.П.",
            )
        plain = result.plain_text
        self.assertIn("ЛПДС Конда", plain)
        self.assertIn("Т.А. Слепнев", plain)
        self.assertNotIn("{{ПОДРАЗДЕЛЕНИЕ_ПРОВЕРКИ}}", plain)
        self.assertNotIn("{{УТВЕРДИЛ_ПРИКАЗ}}", plain)

    def test_tech_odt_uses_tech_commission_kind(self) -> None:
        """Техпротокол читает блок комиссии TECH (не только ОТ)."""
        from ui_pyside6.app.services.forms_catalog import FormsCatalog
        from ui_pyside6.app.services.protocol_odt import fill_protocol_odt

        template = FormsCatalog().protocol_template_raw(technical=True)
        emp = EmployeeRecord(fio="Работник Р.Р.", profession="Слесарь", subdivision="А")
        kinds: list[str] = []

        def _payload(_fmt, *, kind="ot"):
            kinds.append(kind)
            if kind == "tech":
                return {
                    "date_words": "«01» января 2025 г.",
                    "order_no": "7",
                    "chair": "Техпредседателя",
                    "members": "Техчлена",
                    "venue_subdivision": "Цех Тех",
                    "order_approver": "Тех Утвердил",
                }
            return {
                "date_words": "",
                "order_no": "",
                "chair": "",
                "members": "",
                "venue_subdivision": "ОТ-площадка",
                "order_approver": "ОТ-утвердил",
            }

        chair = EmployeeRecord(fio="Тех Председатель", profession="ГИ")
        with mock.patch(
            "commission_admin.build_commission_template_payload",
            side_effect=_payload,
        ), mock.patch(
            "commission_admin.load_commission_state_from_db",
            return_value=("7", "01.01.2025", chair, []),
        ):
            result = fill_protocol_odt(
                template,
                protocol_no="1",
                date_str="25.11.2026",
                table_persons=[emp],
                program_keys=["TECH"],
                program_titles=["Техпрограмма"],
                grade="удовлетворительно",
                technical_protocol=True,
                tech_program_name="Техпрограмма",
                tech_approver="Лист Tech_V",
                tech_approval_date_raw="02.02.2025",
            )
        self.assertIn("tech", kinds)
        plain = result.plain_text
        self.assertIn("Цех Тех", plain)
        self.assertIn("Тех Утвердил", plain)
        self.assertIn("Лист Tech_V", plain)

    def test_filled_odt_content_xml_is_well_formed(self) -> None:
        """Регрессия: самозакрытые <text:p/> не ломают абзац приказа (Word/LO)."""
        import zipfile
        from io import BytesIO
        from xml.etree import ElementTree as ET

        from ui_pyside6.app.services.forms_catalog import FormsCatalog
        from ui_pyside6.app.services.protocol_odt import fill_protocol_odt

        template = FormsCatalog().protocol_template_raw(technical=False)
        emp = EmployeeRecord(fio="Работник Р.Р.", profession="Слесарь", subdivision="А")
        payload = {
            "date_words": "«22» февраля 2026 г.",
            "order_no": "123",
            "chair": "Иванова А.А.",
            "members": "Сидорова А.П.",
            "venue_subdivision": "Цех",
            "order_approver": "директор",
        }
        chair = EmployeeRecord(fio="Иванов А.А.", profession="ГИ")
        members = [EmployeeRecord(fio="Сидоров А.П.", profession="И")]
        with mock.patch(
            "commission_admin.build_commission_template_payload",
            return_value=payload,
        ), mock.patch(
            "commission_admin.load_commission_state_from_db",
            return_value=("123", "22.02.2026", chair, members),
        ):
            result = fill_protocol_odt(
                template,
                protocol_no="1",
                date_str="25.11.2026",
                table_persons=[emp],
                program_keys=["B"],
                program_titles=["Программа «Б»"],
                grade="удовлетворительно",
                chair_fio="Иванов А.А.",
                members_fio="Сидоров А.П.",
            )
        with zipfile.ZipFile(BytesIO(result.odt_bytes)) as zf:
            xml = zf.read("content.xml")
        ET.fromstring(xml)  # ParseError → fail
        text = xml.decode("utf-8")
        self.assertIn("приказом", text.lower())
        self.assertNotIn("{{УТВЕРДИЛ_ПРИКАЗ}}", text)
        # абзац приказа должен остаться полноценным text:p, не orphan span
        self.assertRegex(
            text,
            r'<text:p\b[^>]*?(?<!/)>[\s\S]*?приказом[\s\S]*?</text:p>',
        )


if __name__ == "__main__":
    unittest.main()
