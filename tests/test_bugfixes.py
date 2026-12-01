import contextlib
import io
import os
import sys
import tempfile
import unittest
from datetime import date
from pathlib import Path
from unittest import mock
from zipfile import ZipFile

import requests
from docx import Document
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill


BASE_DIR = Path(__file__).resolve().parents[1]
if str(BASE_DIR) not in sys.path:
    sys.path.insert(0, str(BASE_DIR))
if str(BASE_DIR / "script_kontracts") not in sys.path:
    sys.path.insert(0, str(BASE_DIR / "script_kontracts"))

import main as unified_main
from clear_scripts import clear_all, clear_input
from clear_scripts.common import clear_directory, is_yes_confirmation
import document_search
import eis
import eis_client
import excel_tools
import execution_monthly
import fas_documents
import main_file_kontract
import public_sync
from docx_parser import contract as contract_parser
from docx_parser import delivery as delivery_parser
from script_zakupki import common as zakupki_common
from script_zakupki import eis_client as zakupki_eis
from script_zakupki import excel_writer as zakupki_excel
from script_zakupki import main_file_zakupki, word_parser


class UnifiedMainAndTemplateTests(unittest.TestCase):
    def test_resolve_mode_handles_case_declensions_and_shortcuts(self):
        for text in (
            "Контракты",
            "контракт",
            "контрактов",
            "контрактам",
            "КОНТРАКТАМИ",
            "контрактах",
            "контр",
            "к",
            "1",
        ):
            with self.subTest(text=text):
                self.assertEqual(unified_main.resolve_mode(text), "kontracts")

        for text in (
            "Закупки",
            "закупка",
            "закупок",
            "закупкам",
            "ЗАКУПКУ",
            "закупках",
            "закуп",
            "з",
            "2",
        ):
            with self.subTest(text=text):
                self.assertEqual(unified_main.resolve_mode(text), "zakupki")

        self.assertEqual(unified_main.resolve_mode("выход"), "exit")
        self.assertIsNone(unified_main.resolve_mode("непонятно"))

    def test_templates_exist_and_contain_zero_data_rows(self):
        import xml.etree.ElementTree as ET

        ns = {"m": "http://schemas.openxmlformats.org/spreadsheetml/2006/main"}
        for name, expected_sheets in (
            ("kontracts_template.xlsx", ["Журнал регистр", "исп_по_мес"]),
            ("zakupki_template.xlsx", ["2026 год", "2027 год", "2028 год", "2029 год"]),
        ):
            path = BASE_DIR / "templates" / name
            self.assertTrue(path.is_file(), f"Отсутствует шаблон {name}")
            wb = load_workbook(path)
            self.assertEqual(wb.sheetnames, expected_sheets)
            for ws in wb.worksheets:
                data_cells = sum(
                    1
                    for r in range(2, ws.max_row + 1)
                    for c in range(1, ws.max_column + 1)
                    if ws.cell(r, c).value not in (None, "")
                )
                self.assertEqual(data_cells, 0, f"Лист {ws.title} в {name} содержит данные")

            with ZipFile(path) as archive:
                styles_root = ET.fromstring(archive.read("xl/styles.xml"))
                csxf_count = len(list(styles_root.find("m:cellStyleXfs", ns)))
                bad_xfid = [
                    xf.attrib.get("xfId")
                    for xf in styles_root.findall(".//m:cellXfs/m:xf", ns)
                    if int(xf.attrib.get("xfId", 0)) >= csxf_count
                ]
                self.assertEqual(bad_xfid, [], f"Поврежденные xfId в {name}: {bad_xfid}")

    def test_find_input_excel_file_finds_single_xlsx_and_rejects_ambiguous(self):
        with tempfile.TemporaryDirectory() as directory:
            folder = Path(directory)
            with self.assertRaises(FileNotFoundError):
                public_sync.find_input_excel_file(folder)

            (folder / "~$locked.xlsx").touch()
            (folder / "._mac.xlsx").touch()
            target = folder / "Любое_Имя_Публикации.xlsx"
            target.touch()
            self.assertEqual(public_sync.find_input_excel_file(folder), target)

            (folder / "second.xlsx").touch()
            with self.assertRaises(ValueError):
                public_sync.find_input_excel_file(folder)

    def test_copy_selected_rows_sheet_keeps_only_selected_and_translates_formulas(self):
        src_wb = Workbook()
        src_ws = src_wb.active
        src_ws.title = "2026 год"
        src_ws["A1"] = "Бюджет"
        src_ws["AQ1"] = "I эт"
        src_ws["AR1"] = "II эт"
        src_ws["AP1"] = "Итого"
        src_ws["AY1"] = "Упак"
        src_ws["AZ1"] = "Целые"

        for row in range(2, 12):
            src_ws[f"A{row}"] = f"row-{row}"
            src_ws[f"AQ{row}"] = row * 10
            src_ws[f"AR{row}"] = row * 5
            src_ws[f"AP{row}"] = f"=SUM(AQ{row}:AR{row})"
            src_ws[f"AY{row}"] = row
            src_ws[f"AZ{row}"] = f"=_xlfn.CEILING.MATH(AY{row})"

        dst_wb = Workbook()
        dst_ws = public_sync.copy_selected_rows_sheet(
            src_ws,
            dst_wb,
            "2026 год",
            row_numbers=[5, 10],
            target_index=0,
        )

        self.assertEqual(dst_ws.max_row, 3)
        self.assertEqual(dst_ws["A2"].value, "row-5")
        self.assertEqual(dst_ws["AP2"].value, "=SUM(AQ2:AR2)")
        self.assertEqual(dst_ws["AZ2"].value, "=_xlfn.CEILING.MATH(AY2)")
        self.assertEqual(dst_ws["A3"].value, "row-10")
        self.assertEqual(dst_ws["AP3"].value, "=SUM(AQ3:AR3)")
        self.assertEqual(dst_ws["AZ3"].value, "=_xlfn.CEILING.MATH(AY3)")


class ZakupkiFixesTests(unittest.TestCase):
    def test_values_equal_does_not_convert_numbers_to_excel_dates(self):
        self.assertFalse(zakupki_common.values_equal(100.01, 100.99))
        self.assertTrue(zakupki_common.values_equal(100, "100"))
        self.assertTrue(zakupki_common.values_equal("1\u00a0234,50", 1234.5))
        self.assertTrue(zakupki_common.values_equal(46096, date(2026, 3, 15), is_date=True))
        self.assertTrue(zakupki_common.values_equal(date(2026, 3, 15), "15.03.2026"))

    def test_parse_dates_skips_invalid_calendar_dates(self):
        self.assertIsNone(zakupki_common.parse_date("31.04.2026"))
        self.assertEqual(
            zakupki_common.parse_date("31.04.2026 и 15.05.2026"),
            date(2026, 5, 15),
        )
        self.assertEqual(
            zakupki_common.parse_all_dates("31.04.2026 и 15.05.2026"),
            [date(2026, 5, 15)],
        )
        self.assertEqual(
            [item[0] for item in word_parser.parse_all_date_matches("31.04.2026 и 15.05.2026")],
            [date(2026, 5, 15)],
        )

    def test_formula_2027_ap_includes_stage_five(self):
        self.assertEqual(zakupki_excel.FORMULA_COLUMNS_2027["AP"], "=SUM(AQ{row}:AU{row})")

    def test_iter_docx_files_skips_macos_appledouble_and_temp_files(self):
        with tempfile.TemporaryDirectory() as directory:
            folder = Path(directory)
            (folder / "valid.docx").touch()
            (folder / "~$temp.docx").touch()
            (folder / "._hidden.docx").touch()

            found = [path.name for path in word_parser.iter_docx_files(folder)]
            self.assertEqual(found, ["valid.docx"])

    def test_run_main_creates_no_output_excel_when_all_files_fail(self):
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            input_dir = root / "input"
            output_dir = root / "output"
            input_dir.mkdir()
            output_dir.mkdir()

            doc = Document()
            doc.add_paragraph("Документ без номера извещения и ИКЗ")
            doc.save(input_dir / "broken.docx")

            with contextlib.redirect_stdout(io.StringIO()):
                saved = main_file_zakupki.run_main(
                    input_dir=input_dir,
                    output_dir=output_dir,
                    template_path=BASE_DIR / "templates" / "zakupki_template.xlsx",
                    write_enabled=True,
                )

            self.assertIsNone(saved)
            self.assertEqual(list(output_dir.glob("*.xlsx")), [])
            self.assertTrue((input_dir / "broken.docx").exists())

    def test_parse_args_has_no_check_flag(self):
        with mock.patch.object(sys, "argv", ["main_file_zakupki.py"]):
            args = main_file_zakupki.parse_args()
            self.assertFalse(hasattr(args, "check"))

        with mock.patch.object(sys, "argv", ["main_file_zakupki.py", "--check"]):
            with contextlib.redirect_stderr(io.StringIO()):
                with self.assertRaises(SystemExit):
                    main_file_zakupki.parse_args()


class KontractsExcelAndParserFixesTests(unittest.TestCase):
    def test_safe_formula_evaluation_replaces_eval(self):
        self.assertEqual(excel_tools.calculate_simple_formula("=100+25*2"), 150)
        self.assertEqual(excel_tools.calculate_simple_formula("=1\u202f000 + 500,5"), 1500.5)
        self.assertIsNone(excel_tools.calculate_simple_formula("=9**9**9"))
        self.assertIsNone(excel_tools.calculate_simple_formula("=__import__('os').system('echo 1')"))

    def test_to_compare_number_handles_nbsp_and_invalid_date_does_not_crash(self):
        self.assertEqual(excel_tools.to_compare_number("1\u00a0234,50"), 1234.5)
        self.assertEqual(
            excel_tools.normalize_excel_compare_value("31.04.2026", "Срок поставки по I этапу"),
            "31.04.2026",
        )

    def test_write_data_to_row_writes_composite_country_origin_field(self):
        wb = Workbook()
        ws = wb.active
        ws.title = "2026 год"
        ws["A1"] = "Страна происхождения"

        data = {"Производство готовой лекарственной формы": "Российская Федерация"}
        result = excel_tools.write_data_to_row(ws, data, row=2, apply_changes=True, sheet_name="2026 год")
        self.assertTrue(result.changed)
        self.assertEqual(ws["A2"].value, "Российская Федерация")

    def test_atomic_save_leaves_no_temp_files(self):
        with tempfile.TemporaryDirectory() as directory:
            target = Path(directory) / "book.xlsx"
            wb = Workbook()
            wb.active["A1"] = "OK"
            excel_tools.save_workbook_atomically(wb, target)

            self.assertTrue(target.exists())
            self.assertEqual(load_workbook(target).active["A1"].value, "OK")
            leftovers = [p for p in Path(directory).iterdir() if p.name.endswith(".tmp.xlsx")]
            self.assertEqual(leftovers, [])

    def test_copy_cells_across_workbooks_preserves_font_and_fill(self):
        src_wb = Workbook()
        src_ws = src_wb.active
        src_ws["A1"] = "Заголовок"
        src_ws["A1"].font = Font(bold=True, color="FF0000")
        src_ws["A1"].fill = PatternFill(fill_type="solid", fgColor="FFFF00")
        src_ws["A1"].number_format = "dd.mm.yyyy"

        dst_wb = Workbook()
        dst_ws = dst_wb.active
        public_sync.copy_cells(src_ws, dst_ws)

        self.assertEqual(dst_ws["A1"].value, "Заголовок")
        self.assertTrue(dst_ws["A1"].font.bold)
        self.assertEqual(dst_ws["A1"].fill.fgColor.rgb, "00FFFF00")
        self.assertEqual(dst_ws["A1"].number_format, "dd.mm.yyyy")

    def test_normalize_price_amount_handles_dot_thousands_separator(self):
        self.assertEqual(contract_parser.normalize_price_amount("1.234.567,89"), "1234567,89")
        self.assertEqual(contract_parser.normalize_price_amount("1 234 567,5"), "1234567,50")
        self.assertEqual(contract_parser.normalize_price_amount("1234.5"), "1234,50")

    def test_delivery_parser_footnotes_end_date_and_invalid_date(self):
        self.assertEqual(delivery_parser.parse_stage_quantity("977 2451"), 977245)
        self.assertEqual(
            delivery_parser.parse_stage_deadlines("по I этапу не ранее 01.03.2026 и не позднее 15.03.2026"),
            {"I": date(2026, 3, 15)},
        )
        self.assertIsNone(delivery_parser.parse_date("31.04.2026"))

    def test_execution_monthly_avoids_zero_division(self):
        rows_zero_qty = [{"Кол-во товара": 0, "Цена за ед. товара, руб.": 10}]
        data = {"Цена контракта": 1000, "Цена контракта ЕИС": 1005}
        execution_monthly.apply_eis_price_to_execution_rows(rows_zero_qty, 1005, 0, data)
        self.assertEqual(rows_zero_qty[0]["Кол-во товара"], 0)

    def test_document_search_recognizes_latin_n_in_contract(self):
        with tempfile.TemporaryDirectory() as directory:
            path = Path(directory) / "draft.docx"
            doc = Document()
            doc.add_paragraph("Контракт N 0873400003926000739-0001")
            doc.save(path)

            document_search.read_docx_text.cache_clear()
            self.assertTrue(document_search.is_contract_document(path))

    def test_kontracts_run_main_does_not_create_excel_when_nothing_processed(self):
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            input_dir = root / "input"
            output_dir = root / "output"
            input_dir.mkdir()
            output_dir.mkdir()

            # Build minimal valid source publication workbook with 1 notice but no Word docs.
            src_wb = load_workbook(BASE_DIR / "templates" / "zakupki_template.xlsx")
            ws = src_wb["2026 год"]
            ws["D2"] = "0873400003926000739"
            source_path = input_dir / "pub_2026.xlsx"
            src_wb.save(source_path)

            with contextlib.redirect_stdout(io.StringIO()):
                res = main_file_kontract.run_main(
                    input_dir=input_dir,
                    output_dir=output_dir,
                    template_path=BASE_DIR / "templates" / "kontracts_template.xlsx",
                    write_enabled=True,
                )

            self.assertIsNone(res.output_excel_path)
            self.assertEqual(list(output_dir.glob("*.xlsx")), [])
            self.assertTrue(source_path.exists())

    def test_kontracts_writes_partial_contract_when_country_missing(self):
        notice = "0873400003926000739"
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            input_dir = root / "input"
            output_dir = root / "output"
            input_dir.mkdir()
            output_dir.mkdir()

            src_wb = load_workbook(BASE_DIR / "templates" / "zakupki_template.xlsx")
            ws = src_wb["2026 год"]
            ws["D2"] = notice
            ws["V2"] = "Тестовый препарат"
            ws["P2"] = "ПП 123"
            ws["AH2"] = "05609020141892007244"
            src_wb.save(input_dir / "pub_2026.xlsx")

            (input_dir / f"{notice} ППИОП.docx").touch()
            (input_dir / f"{notice}-0001.docx").touch()

            fake_eis = {
                "eis": {
                    "URL страницы": "https://zakupki.gov.ru/card",
                    "Номер реестровой записи контракта": "1234567890123456789",
                    "Дата заключения контракта": "10.03.2026",
                    "Цена контракта": "100000,00",
                    "Дата окончания исполнения контракта": "31.12.2026",
                    "Номер контракта": "ГК-1",
                    "Поставщик": "ООО Тест",
                    "ИНН": "7700000000",
                }
            }
            fake_protocol = {
                "ppiop": {
                    "Дата итогового протокола": "05.03.2026",
                    "Кол-во допущенных заявок": "1",
                    "Цена по протоколу": "100000,00",
                }
            }
            fake_contract = {
                "technical_characteristics": {
                    "Торговое наименование": "ТестЛП",
                    "Номер регистрационного удостоверения лекарственного препарата": "ЛП-0001",
                    "Форма выпуска в соответствии с регистрационным удостоверением лекарственного препарата": "таблетки",
                    "Единица измерения": "штука",
                    "Количество единиц измерения Товара во вторичной (потребительской) упаковке": "10",
                },
                "delivery_terms": {
                    "Количество товара по I этапу": 100,
                    "Общее количество товара": 100,
                    "Срок поставки по I этапу": date(2026, 6, 1),
                    "Срок предоставления документов по I этапу": date(2026, 6, 15),
                },
                "funding_terms": {"Годы финансирования": ["2026"], "Коды КОСГУ": ["341"]},
                "contract_terms": {"Цена контракта": "100000,00"},
            }

            with mock.patch.object(main_file_kontract, "fetch_eis_data", return_value=fake_eis), \
                 mock.patch.object(main_file_kontract, "parse_document_pair", return_value=(fake_protocol, fake_contract)), \
                 contextlib.redirect_stdout(io.StringIO()):
                res = main_file_kontract.run_main(
                    input_dir=input_dir,
                    output_dir=output_dir,
                    template_path=BASE_DIR / "templates" / "kontracts_template.xlsx",
                    write_enabled=True,
                )

            self.assertIsNotNone(res.output_excel_path)
            self.assertTrue(res.output_excel_path.exists())
            out_wb = load_workbook(res.output_excel_path)
            self.assertEqual(out_wb["2026 год"].max_row, 2)
            self.assertEqual(out_wb["Журнал регистр"].max_row, 2)
            self.assertEqual(out_wb["исп_по_мес"].max_row, 2)
            self.assertTrue(any("Не найдены поля" in line for line in res.report_lines))

            # 1. Yellow fill only within table columns, no freeze_panes, bold children/adult totals.
            pub_ws = out_wb["2026 год"]
            self.assertIsNone(pub_ws.freeze_panes)
            self.assertEqual(pub_ws["A2"].fill.fill_type, "solid")
            self.assertEqual(pub_ws["A2"].fill.fgColor.rgb, "00FFFF00")
            for col in ("AU", "AV", "AW", "AX"):
                self.assertTrue(pub_ws[f"{col}2"].font.bold)

            # 2. Empty "Обеспечение исп. ГК Форма" filled with lowercase "нг" (BV on 2026).
            self.assertEqual(pub_ws["BV2"].value, "нг")

            # 3. Журнал регистр: B is real date with short date format dd.mm.yyyy, G is real number with #,##0.00, no blue fill.
            j_ws = out_wb["Журнал регистр"]
            self.assertEqual(j_ws["B2"].value.date(), date(2026, 3, 10))
            self.assertEqual(j_ws["B2"].number_format, "dd.mm.yyyy")
            self.assertEqual(j_ws["G2"].value, 100000)
            self.assertEqual(j_ws["G2"].number_format, "#,##0.00")
            self.assertIsNone(j_ws["A2"].fill.fill_type)
            self.assertIsNone(j_ws["J2"].value)

            # СМП on publication sheet must stay empty.
            self.assertIsNone(pub_ws["AL2"].value)

            # 4. исп_по_мес: font size 11 and formula =G2*H2 in column F.
            e_ws = out_wb["исп_по_мес"]
            self.assertEqual(e_ws["F2"].value, "=G2*H2")
            self.assertEqual(e_ws["F2"].font.size, 11)
            self.assertEqual(e_ws["G2"].value, 100)
            self.assertEqual(e_ws["H2"].value, 1000)
            self.assertEqual(e_ws["A2"].font.size, 11)

    def test_security_form_preserves_existing_value_and_fills_when_empty(self):
        wb = Workbook()
        ws = wb.active
        ws.title = "2027 год"
        ws["BZ1"] = "Обеспечение исп. ГК\nФорма"
        ws["BZ2"] = None
        ws["BZ3"] = "БГ"

        res_empty = excel_tools.fill_default_security_form(ws, row=2, apply_changes=True)
        res_filled = excel_tools.fill_default_security_form(ws, row=3, apply_changes=True)

        self.assertTrue(res_empty.changed)
        self.assertEqual(ws["BZ2"].value, "нг")
        self.assertFalse(res_filled.changed)
        self.assertEqual(ws["BZ3"].value, "БГ")

    def test_copy_selected_rows_highlights_only_table_columns(self):
        src_wb = Workbook()
        src_ws = src_wb.active
        src_ws["A1"] = "Колонка 1"
        src_ws["B1"] = "Колонка 2"
        src_ws["A2"] = "val1"
        src_ws["B2"] = "val2"
        src_ws["D2"] = "outside_table"

        dst_wb = Workbook()
        dst_ws = public_sync.copy_selected_rows_sheet(
            src_ws,
            dst_wb,
            "2026 год",
            row_numbers=[2],
            target_index=0,
            highlight_rows=True,
        )
        self.assertEqual(dst_ws["A2"].fill.fgColor.rgb, "00FFFF00")
        self.assertEqual(dst_ws["B2"].fill.fgColor.rgb, "00FFFF00")
        self.assertIsNone(dst_ws["D2"].fill.fill_type)

    def test_antidumping_measures_filled_only_when_reduction_over_25_percent(self):
        wb = Workbook()
        ws = wb.active
        ws.title = "2027 год"
        ws["W1"] = "НМЦК (руб.)"
        ws["AA1"] = "процентное снижение по протоколу"
        ws["AC1"] = "цена по протоколу"
        ws["BZ1"] = "Обеспечение исп. ГК\nФорма"
        ws["CD1"] = "Антидемпинговые меры\nФорма"
        ws["CE1"] = "Антидемпинговые меры\n%"
        ws["CF1"] = "Антидемпинговые меры\nСумма"

        # Row 2: 30% reduction (> 25%) -> fill CD and CE, leave CF untouched.
        ws["W2"] = 1000
        ws["AA2"] = "=((W2-AC2)/W2)*100"
        ws["AC2"] = 700
        ws["BZ2"] = "нг"
        res_over = excel_tools.fill_antidumping_measures(ws, {"Цена по протоколу": 700}, row=2, apply_changes=True)
        self.assertTrue(res_over.changed)
        self.assertEqual(ws["CD2"].value, "нг")
        self.assertEqual(ws["CE2"].value, 30)
        self.assertIsNone(ws["CF2"].value)

        # Row 3: 25% reduction (not > 25%) -> do not fill.
        ws["W3"] = 1000
        ws["AA3"] = "=((W3-AC3)/W3)*100"
        ws["AC3"] = 750
        ws["BZ3"] = "БГ"
        res_eq = excel_tools.fill_antidumping_measures(ws, {"Цена по протоколу": 750}, row=3, apply_changes=True)
        self.assertFalse(res_eq.changed)
        self.assertIsNone(ws["CD3"].value)
        self.assertIsNone(ws["CE3"].value)

    def test_strip_trade_name_prefix_handles_registered_trademark_symbol(self):
        self.assertEqual(
            contract_parser.strip_trade_name_prefix(
                "Энбрел®, [лиофилизат для приготовления раствора, 25 мг]",
                "Энбрел",
            ),
            "[лиофилизат для приготовления раствора, 25 мг]",
        )
        self.assertEqual(
            contract_parser.strip_trade_name_prefix(
                "Коагил-VII®, [лиофилизат, 2.4 мг]",
                "Коагил-VII®",
            ),
            "[лиофилизат, 2.4 мг]",
        )

    def test_normalize_drug_name_strips_leading_lekarstvennogo_preparata(self):
        self.assertEqual(
            word_parser.normalize_drug_name("лекарственного препарата Этанерцепт"),
            "Этанерцепт",
        )
        self.assertEqual(
            zakupki_eis.normalize_drug_name("Поставка лекарственного препарата для медицинского применения Инсулин"),
            "Инсулин",
        )

    def test_smp_removed_from_zakupki_formulas_and_cleared_in_kontracts(self):
        self.assertNotIn("AL", zakupki_excel.FORMULA_COLUMNS_2026)
        self.assertNotIn("AL", zakupki_excel.FORMULA_COLUMNS_2027)

        wb = Workbook()
        ws = wb.active
        ws["AL1"] = "СМП\n"
        ws["AL2"] = "=AF2-(AW2+AY2)"
        res = excel_tools.clear_smp_column(ws, row=2, apply_changes=True)
        self.assertTrue(res.changed)
        self.assertIsNone(ws["AL2"].value)

    def test_total_vs_children_adult_quantity_check_warns_on_mismatch(self):
        wb = Workbook()
        ws = wb.active
        ws.title = "2027 год"
        ws["AP1"] = "Общее количество"
        ws["AV1"] = "Итого кол-во 2027 дети"
        ws["AX1"] = "Итого кол-во 2027 взрослые"

        # Mismatch: 100 != 30 + 50
        ws["AV2"] = 30
        ws["AX2"] = 50
        warnings = excel_tools.check_total_vs_children_adult_quantities(
            ws, {"Общее количество товара": 100}, row=2, sheet_name="2027 год"
        )
        self.assertEqual(len(warnings), 1)
        self.assertIn("не сходится общее количество товара", warnings[0])

        # Exact match with formula =AP3: 100 == 0 + 100
        ws["AV3"] = 0
        ws["AX3"] = "=AP3"
        warnings_ok = excel_tools.check_total_vs_children_adult_quantities(
            ws, {"Общее количество товара": 100}, row=3, sheet_name="2027 год"
        )
        self.assertEqual(warnings_ok, [])


class EisAndFasFixesTests(unittest.TestCase):
    def test_eis_headers_do_not_advertise_brotli(self):
        accept_encoding = eis.DEFAULT_HEADERS.get("Accept-Encoding", "")
        self.assertNotIn("br", accept_encoding)

    def test_parse_eis_page_missing_date_conclusion_info_does_not_fail_whole_page(self):
        html = """
        <html><body>
          <a href="/epz/contract/contractCard/common-info.html?reestrNumber=123456">№ 123456</a>
          <span class="section__title">Дата заключения контракта</span>
          <span class="section__title">Номер контракта</span>
          <span class="section__info">ГК-42</span>
        </body></html>
        """
        fake_response = mock.Mock()
        fake_response.text = html
        fake_response.url = "https://zakupki.gov.ru/card"
        fake_response.raise_for_status.return_value = None

        fake_session = mock.Mock()
        fake_session.get.return_value = fake_response
        with mock.patch.object(eis, "get_eis_session", return_value=fake_session):
            result = eis.parse_eis_page("https://zakupki.gov.ru/card", raise_on_error=True)

        self.assertEqual(result["eis"]["Номер контракта"], "ГК-42")
        self.assertNotEqual(result["eis"]["Номер реестровой записи контракта"], "Ошибка обработки")

    def test_parse_eis_page_missing_all_info_returns_not_found(self):
        html = '<html><body><span class="section__title">Дата заключения контракта</span></body></html>'
        fake_response = mock.Mock()
        fake_response.text = html
        fake_response.url = "https://zakupki.gov.ru/card"
        fake_response.raise_for_status.return_value = None
        fake_session = mock.Mock()
        fake_session.get.return_value = fake_response

        with tempfile.TemporaryDirectory() as directory:
            old_cwd = os.getcwd()
            os.chdir(directory)
            try:
                with mock.patch.object(eis, "get_eis_session", return_value=fake_session):
                    result = eis.parse_eis_page("https://zakupki.gov.ru/card", path_json="bare.json")
                self.assertEqual(result["eis"]["Дата заключения контракта"], "Не найдено")
                self.assertTrue((Path(directory) / "bare.json").exists())
            finally:
                os.chdir(old_cwd)

    def test_fetch_eis_data_preserves_original_network_exception(self):
        fake_session = mock.Mock()
        fake_session.get.side_effect = requests.exceptions.Timeout("timed out")
        with mock.patch.object(
            eis,
            "find_contract_urls_by_notice_number",
            return_value=["https://zakupki.gov.ru/card"],
        ), mock.patch.object(
            eis,
            "get_eis_session",
            return_value=fake_session,
        ):
            with self.assertRaises(requests.exceptions.Timeout) as ctx:
                eis_client.fetch_eis_data("0873400003926000111", attempts=1)

        self.assertEqual(eis_client.format_eis_error(ctx.exception), "таймаут подключения к ЕИС")

    def test_fas_zip_skips_macos_junk_handles_corrupt_docx_and_matches_yo(self):
        with tempfile.TemporaryDirectory() as directory:
            zip_path = Path(directory) / "fas.zip"
            with ZipFile(zip_path, "w") as archive:
                archive.writestr("__MACOSX/._decision.docx", b"junk")
                archive.writestr("._decision.docx", b"junk")
                archive.writestr("~$decision.docx", b"junk")
                archive.writestr("decision.docx", b"not a valid docx")

            entries = list(fas_documents.iter_zip_documents(zip_path))
            self.assertEqual([name for name, _ in entries], ["decision.docx"])
            self.assertEqual(fas_documents.extract_docx_text(entries[0][1]), "")

        decision = fas_documents.FasDecision(
            source_name="fas.docx",
            notice_numbers=("0873400003926000111",),
            number="26/44/93/1",
            date="10.03.2026",
            text="ООО Фармлёг поставка препарата",
        )
        validation = fas_documents.validate_fas_decision(decision, {"Поставщик": 'ООО "Фармлег"'})
        self.assertIn("поставщик", validation.matched_markers)
        self.assertEqual(validation.warnings, ())

    def test_fas_and_contract_coexist_in_single_input_folder(self):
        notice = "0873400003926000739"
        with tempfile.TemporaryDirectory() as directory:
            folder = Path(directory)
            protocol = folder / f"{notice} ППИОП.docx"
            contract = folder / f"{notice}-0001.docx"
            fas_with_notice_in_name = folder / f"ФАС_{notice}.docx"
            fas_plain_name = folder / "456.docx"

            doc = Document()
            doc.add_paragraph(f"Протокол подведения итогов {notice}")
            doc.save(protocol)

            doc = Document()
            doc.add_paragraph(f"Государственный контракт № {notice}-0001")
            doc.save(contract)

            doc = Document()
            doc.add_paragraph("Федеральная антимонопольная служба")
            doc.add_paragraph(f"Решение по делу № 26/44/93/123 от 10.03.2026 Москва по извещению {notice}")
            doc.save(fas_with_notice_in_name)

            doc = Document()
            doc.add_paragraph("Федеральная антимонопольная служба")
            doc.add_paragraph(f"Дело № 26/44/93/124 11.03.2026 Москва извещение {notice}")
            doc.save(fas_plain_name)

            document_search.read_docx_text.cache_clear()
            fas_documents.build_fas_decision_index.cache_clear()

            self.assertEqual(document_search.find_document_pair(notice, folder), (protocol, contract))
            decision = fas_documents.get_fas_decision(notice, fas_dir=folder)
            self.assertIsNotNone(decision)
            self.assertIn(decision.number, ("26/44/93/123", "26/44/93/124"))


class ClearScriptsTests(unittest.TestCase):
    def test_yes_confirmation_is_case_insensitive(self):
        for value in ("YES", "yes", "YeS", "  yEs  "):
            self.assertTrue(is_yes_confirmation(value))
        for value in ("", "no", "y", "да"):
            self.assertFalse(is_yes_confirmation(value))

    def test_clear_directory_preserves_gitkeep_and_handles_symlinks(self):
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            target_dir = root / "work"
            external_dir = root / "external"
            target_dir.mkdir()
            external_dir.mkdir()
            (external_dir / "keep_me.txt").write_text("safe", encoding="utf-8")

            (target_dir / ".gitkeep").write_text("", encoding="utf-8")
            (target_dir / "doc.docx").write_text("x", encoding="utf-8")
            nested = target_dir / "sub"
            nested.mkdir()
            (nested / "nested.txt").write_text("y", encoding="utf-8")
            symlink = target_dir / "link_to_external"
            symlink.symlink_to(external_dir, target_is_directory=True)

            removed = clear_directory(target_dir)
            self.assertEqual(removed, 3)
            self.assertTrue((target_dir / ".gitkeep").exists())
            self.assertFalse((target_dir / "doc.docx").exists())
            self.assertFalse(nested.exists())
            self.assertFalse(symlink.exists())
            self.assertTrue((external_dir / "keep_me.txt").exists())

    def test_clear_all_input_output_with_case_insensitive_yes(self):
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            dirs = [root / name for name in ("input", "output")]
            for folder in dirs:
                folder.mkdir()
                (folder / ".gitkeep").write_text("", encoding="utf-8")
                (folder / "sample.txt").write_text("data", encoding="utf-8")

            with mock.patch.object(clear_all, "TARGET_DIRS", dirs), \
                 mock.patch.object(clear_all, "BASE_DIR", root), \
                 mock.patch("builtins.input", return_value="YeS"), \
                 contextlib.redirect_stdout(io.StringIO()):
                clear_all.main()

            for folder in dirs:
                self.assertTrue((folder / ".gitkeep").exists())
                self.assertFalse((folder / "sample.txt").exists())

            self.assertEqual([p.name for p in clear_input.TARGET_DIRS], ["input"])

    def test_output_directory_is_auto_cleared_on_each_run(self):
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            input_dir = root / "input"
            output_dir = root / "output"
            input_dir.mkdir()
            output_dir.mkdir()
            (output_dir / ".gitkeep").write_text("", encoding="utf-8")
            (output_dir / "old_result.xlsx").write_text("stale", encoding="utf-8")
            (output_dir / "old_result.txt").write_text("stale", encoding="utf-8")

            with contextlib.redirect_stdout(io.StringIO()):
                main_file_kontract.main(input_dir=input_dir, output_dir=output_dir)

            self.assertTrue((output_dir / ".gitkeep").exists())
            self.assertFalse((output_dir / "old_result.xlsx").exists())
            self.assertFalse((output_dir / "old_result.txt").exists())
            self.assertEqual(len(list(output_dir.glob("kontracts_*.txt"))), 1)


if __name__ == "__main__":
    unittest.main()
