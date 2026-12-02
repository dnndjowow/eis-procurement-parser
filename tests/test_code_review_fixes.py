from datetime import date
from pathlib import Path
import sys
import tempfile
import unittest
from unittest import mock

from docx import Document
from openpyxl import Workbook

ROOT_DIR = Path(__file__).resolve().parents[1]
KONTRACTS_DIR = ROOT_DIR / "script_kontracts"
if str(KONTRACTS_DIR) not in sys.path:
    sys.path.insert(0, str(KONTRACTS_DIR))

import document_search
from docx_parser import delivery as contract_delivery
import main_file_kontract
import mz543_report
from script_weekly_report import main_file_report
from script_zakupki import eis_client as zakupki_eis
from script_zakupki import excel_writer as zakupki_excel
from script_zakupki import main_file_zakupki


class FakeResponse:
    def __init__(self, status_code=200, text="", url=""):
        self.status_code = status_code
        self.text = text
        self.url = url
        self.encoding = "utf-8"

    def raise_for_status(self):
        return None


class CodeReviewRegressionTests(unittest.TestCase):
    # Issue 1: output directory guard across all 3 modes
    def test_output_cleanup_refuses_same_or_parent_of_input_and_preserves_files(self):
        with tempfile.TemporaryDirectory() as tmp_dir:
            root = Path(tmp_dir)
            nested_input = root / "nested_input"
            nested_input.mkdir()
            sentinel = nested_input / "important.docx"
            sentinel.write_text("keep", encoding="utf-8")

            for mode_main in (
                main_file_kontract.main,
                main_file_zakupki.main,
                main_file_report.main,
            ):
                with self.assertRaises(ValueError):
                    mode_main(input_dir=nested_input, output_dir=nested_input)
                with self.assertRaises(ValueError):
                    mode_main(input_dir=nested_input, output_dir=root)
                self.assertTrue(sentinel.exists(), f"{mode_main} deleted input file!")

    # Issue 2: undated stage is NOT duplicated across years in multi-year contract
    def test_multiyear_contract_does_not_duplicate_undated_stage(self):
        wb = Workbook()
        ws2026 = wb.active
        ws2026.title = "2026 год"
        ws2027 = wb.create_sheet("2027 год")

        targets = [
            main_file_kontract.NoticeTarget(sheet=ws2026, values_sheet=ws2026, row=2),
            main_file_kontract.NoticeTarget(sheet=ws2027, values_sheet=ws2027, row=2),
        ]
        data = {
            "Цена контракта": 300,
            "Общее количество товара": 30,
            "Количество товара по I этапу": 10,
            "Срок поставки по I этапу": date(2026, 6, 1),
            "Количество товара по II этапу": 10,
            "Срок поставки по II этапу": date(2027, 6, 1),
            "Количество товара по III этапу": 10,
            "Срок поставки по III этапу": "",
        }
        selected, warnings = main_file_kontract.select_publication_targets(data, targets)
        self.assertEqual(len(selected), 2)

        by_year = {target.sheet.title: year_data for target, year_data in selected}
        self.assertEqual(by_year["2026 год"]["Общее количество товара"], 10)
        self.assertEqual(by_year["2026 год"]["Цена контракта"], 100)
        self.assertEqual(by_year["2027 год"]["Общее количество товара"], 10)
        self.assertEqual(by_year["2027 год"]["Цена контракта"], 100)
        self.assertTrue(any("III этап" in w and "количество 10" in w and "100" in w for w in warnings), warnings)

    # Issue 3 & Issue 7 (part 2): contract delivery parser fractional qty, footnotes, stages VI-IX
    def test_contract_delivery_parser_quantities_footnotes_and_stage_six(self):
        self.assertEqual(contract_delivery.parse_stage_quantity("1,125"), 1.125)
        self.assertEqual(contract_delivery.parse_stage_quantity("0,125"), 0.125)
        self.assertEqual(contract_delivery.parse_stage_quantity("500 (сноска 1)"), 500)
        self.assertEqual(contract_delivery.parse_stage_quantity("1 000 (прил. 2)"), 1000)
        self.assertEqual(contract_delivery.parse_stage_quantity("977 2451"), 977245)
        self.assertEqual(contract_delivery.parse_stage_quantity("100 000 (50 000 уп.)"), 50000)

        self.assertEqual(contract_delivery.parse_stage("VI этап"), "VI")
        self.assertEqual(contract_delivery.parse_stage("шестой этап"), "VI")
        self.assertEqual(contract_delivery.parse_stage("IX этап"), "IX")

        doc = Document()
        table = doc.add_table(rows=3, cols=3)
        for i, h in enumerate(["Этап", "Срок поставки", "Количество"]):
            table.rows[0].cells[i].text = h
        for i, val in enumerate(["I этап", "01.03.2027", "1,125"]):
            table.rows[1].cells[i].text = val
        for i, val in enumerate(["VI этап", "01.10.2027", "500 (сноска 1)"]):
            table.rows[2].cells[i].text = val

        parsed = contract_delivery.parse_delivery_stage_table(doc)
        self.assertEqual(parsed["Количество товара по I этапу"], 1.125)
        self.assertEqual(parsed["Количество товара по VI этапу"], 500)
        self.assertEqual(parsed["Срок поставки по VI этапу"], date(2027, 10, 1))
        self.assertEqual(parsed["Общее количество товара"], 501.125)

    # Issue 4: 1 financing year + 2 delivery years must use W (not zero X)
    def test_single_financing_year_two_delivery_years_avoids_div_zero(self):
        wb = Workbook()
        ws2026 = wb.active
        ws2026.title = "2026 год"
        ws2027 = wb.create_sheet("2027 год")

        base = {
            "D": "0873400003926001234",
            "B": "2026-2027",
            "W": 300,
            "X": 0,
            "Y": 0,
            "Z": 0,
            "_financing_years": [2026],
            "_append_row": True,
        }
        d26 = dict(base, _sheet_year=2026)
        d27 = dict(base, _sheet_year=2027)

        r26 = zakupki_excel.write_purchase_row(ws2026, d26, apply_changes=True)
        r27 = zakupki_excel.write_purchase_row(ws2027, d27, apply_changes=True)

        self.assertEqual(ws2026[f"AA{r26.row}"].value, f"=((W{r26.row}-AC{r26.row})/W{r26.row})*100")
        self.assertEqual(ws2027[f"AA{r27.row}"].value, f"=((W{r27.row}-AC{r27.row})/W{r27.row})*100")
        self.assertEqual(main_file_zakupki.get_target_year_nmc_column(d26, 2026), "W")

    # Issue 5: EIS maintenance page (HTTP 200 without card data) must raise ValueError
    def test_fetch_purchase_data_rejects_maintenance_page(self):
        notice = "0873400003926001234"
        maintenance_html = "<html><body><h1>Технические работы</h1></body></html>"
        url = f"{zakupki_eis.BASE_URL}/epz/order/notice/ea20/view/common-info.html?regNumber={notice}"

        with mock.patch.object(
            zakupki_eis,
            "fetch_response",
            return_value=FakeResponse(status_code=200, text=maintenance_html, url=url),
        ):
            with self.assertRaisesRegex(ValueError, "без данных карточки закупки"):
                zakupki_eis.fetch_purchase_data(notice)

    # Issue 6 & Issue 7 (part 1): МЗ №543 uses manual date placeholder (no week warnings) & keeps stage columns aligned
    def test_mz543_uses_manual_date_placeholder_and_preserves_stage_column_positions(self):
        wb_pub = Workbook()
        pub = wb_pub.active
        pub["A1"] = mz543_report.NPA_HEADER
        pub["B1"] = mz543_report.MNN_HEADER
        pub["A2"] = "545"
        pub["B2"] = "Тестовый препарат"

        data_shifted = {
            "Номер контракта": "0873400003926001001-0001",
            "Дата заключения контракта": "15.11.2026",
            "Цена контракта": 100,
            "Срок поставки по II этапу": "01.06.2027",
            "Срок поставки по VI этапу": "01.10.2027",
        }
        entry_old = mz543_report.build_mz543_entry(pub, 2, data_shifted)
        entry_new = mz543_report.Mz543Entry(
            program_key="545",
            program_label="ПП РФ №545",
            contract_number="0873400003926001002-0001",
            contract_date=date(2026, 11, 25),
            price=200,
        )

        out_wb = Workbook()
        res = mz543_report.write_mz543_report(out_wb, [entry_old, entry_new])
        ws = out_wb[mz543_report.MZ543_SHEET_NAME]

        # Both contracts kept in table, placeholder dates in A1, no week warnings
        self.assertEqual(res.entries_count, 2)
        self.assertEqual(res.warnings, [])
        self.assertEqual(ws["A1"].value, mz543_report.MZ543_TITLE_PLACEHOLDER)

        # Stage I (col H) stays empty; Stage II lands in col I; Stage VI lands in col M!
        self.assertIsNone(ws["H3"].value)
        self.assertEqual(ws["I3"].value, date(2027, 6, 1))
        self.assertEqual(ws["M3"].value, date(2027, 10, 1))

    # Issue 8: filename-matched protocol without "протокол" in filename is reclassified by content
    def test_document_search_reclassifies_protocol_matched_by_notice_filename(self):
        notice = "0873400003926001999"
        with tempfile.TemporaryDirectory() as tmp_dir:
            folder = Path(tmp_dir)
            contract_path = folder / f"Контракт {notice}.docx"
            protocol_path = folder / f"Итоги {notice}.docx"

            doc_c = Document()
            doc_c.add_paragraph(f"Государственный контракт № {notice}-0001")
            doc_c.save(contract_path)

            doc_p = Document()
            doc_p.add_paragraph(f"Протокол подведения итогов определения поставщика {notice}")
            doc_p.save(protocol_path)

            document_search.read_docx_text.cache_clear()
            found_protocol, found_contract = document_search.find_document_pair(notice, folder)
            self.assertEqual(found_protocol, protocol_path)
            self.assertEqual(found_contract, contract_path)

    def test_contract_without_protocol_allowed_with_warn(self):
        notice = "0873400003926001888"
        with tempfile.TemporaryDirectory() as tmp_dir:
            folder = Path(tmp_dir)
            contract_path = folder / f"{notice}-0001.docx"
            doc_c = Document()
            doc_c.add_paragraph(f"Государственный контракт № {notice}-0001")
            doc_c.save(contract_path)

            document_search.read_docx_text.cache_clear()
            # Default strict mode still raises
            with self.assertRaisesRegex(ValueError, "нет протокола"):
                document_search.find_document_pair(notice, folder)

            # Pipeline mode allows missing protocol
            proto, contr = document_search.find_document_pair(
                notice,
                folder,
                allow_missing_protocol=True,
            )
            self.assertIsNone(proto)
            self.assertEqual(contr, contract_path)

            # End-to-end process_notice runs with WARN instead of document_error
            from script_kontracts.config import field_mappings_public

            wb = Workbook()
            pub = wb.active
            pub.title = "2027 год"
            headers = [
                "Основание для заключения Номер извещения/ распоряжение/ ст. № 44-ФЗ",
                "МНН закупаемого лекарственного препарата",
                "Нормативно-правовой акт, в рамках которого осуществляется централизованная закупка лекарственных препаратов",
            ]
            for _, col_or_header in field_mappings_public:
                if len(col_or_header) > 2 and col_or_header not in headers:
                    headers.append(col_or_header)
            for idx, h in enumerate(headers, start=1):
                pub.cell(1, idx, value=h)
            pub.cell(2, 1, value=notice)
            pub.cell(2, 2, value="Инсулин")
            pub.cell(2, 3, value="1416")

            journal = wb.create_sheet("Журнал регистр")
            for idx, (_, col_name) in enumerate(main_file_kontract.validate_journal_sheet.__globals__["JOURNAL_FIELD_MAPPINGS"], start=1):
                journal.cell(1, idx, value=col_name)

            exec_ws = wb.create_sheet("исп_по_мес")
            for field, col in main_file_kontract.validate_execution_sheet.__globals__["EXECUTION_COLUMN_MAP"].items():
                alias = main_file_kontract.validate_execution_sheet.__globals__["EXECUTION_FIELD_ALIASES"][field][0]
                exec_ws[f"{col}1"] = alias

            target = main_file_kontract.NoticeTarget(sheet=pub, values_sheet=pub, row=2)
            fake_eis = {
                "eis": {
                    "Номер контракта": f"{notice}-0001",
                    "Поставщик": "ООО Ромашка",
                    "Дата заключения контракта": "25.11.2026",
                    "Цена контракта": "100000",
                    "URL страницы": "https://zakupki.gov.ru/epz/contract/1",
                    "Номер реестровой записи контракта": "1234567890",
                }
            }
            fake_contract = {
                "technical_characteristics": {"Торговое наименование": "ТестПрепарат"},
                "delivery_terms": {
                    "Общее количество товара": 100,
                    "Количество товара по I этапу": 100,
                    "Срок поставки по I этапу": date(2027, 3, 1),
                },
                "funding_terms": {},
                "contract_terms": {"Цена контракта": 100000, "ИНН": "7707083893"},
            }

            with (
                mock.patch.object(main_file_kontract, "fetch_eis_data", return_value=fake_eis),
                mock.patch.object(
                    main_file_kontract,
                    "parse_document_pair",
                    return_value=({"ppiop": {}}, fake_contract),
                ) as parse_mock,
            ):
                res = main_file_kontract.process_notice(
                    notice,
                    [target],
                    journal,
                    files_dir=folder,
                    execution_sheet=exec_ws,
                    write_enabled=True,
                )

            parse_mock.assert_called_once_with(None, str(contract_path))
            self.assertEqual(res.status, "processed")
            self.assertTrue(any("без протокола" in w for w in res.warnings), res.warnings)
            self.assertTrue(any("без протокола" in line for line in res.missing_field_lines), res.missing_field_lines)
            # Protocol-only fields must not be duplicated into the "не найдены поля" warning
            missing_field_warnings = [w for w in res.warnings if w.startswith("не найдены поля")]
            for w in missing_field_warnings:
                self.assertNotIn("Дата итогового протокола", w)
                self.assertNotIn("Кол-во допущенных заявок", w)
                self.assertNotIn("Цена по протоколу", w)

    def test_specification_totals_extracted_and_overwrite_excel_formulas(self):
        from docx_parser.contract import ContractParser
        import excel_tools

        with tempfile.TemporaryDirectory() as tmp_dir:
            doc_path = Path(tmp_dir) / "spec_contract.docx"
            doc = Document()
            table = doc.add_table(rows=5, cols=5)
            h0 = [
                "№ п/п",
                "Цена за единицу измерения Товара, в том числе",
                "Количество в единицах измерения Товара",
                "Количество вторичных (потребительских) упаковок",
                "Количество вторичных (потребительских) упаковок",
            ]
            h1 = [
                "№ п/п",
                "итого, руб.",
                "Количество в единицах измерения Товара",
                "по потребности (на основании столбца 13)",
                "целых (на основании столбца 13)",
            ]
            h2 = ["1", "12", "13", "17", "18"]
            r3 = ["1", "7 209, 06724989775", "220 050,00", "25 825,05", "25 826"]
            r4 = ["ИТОГО:", "ИТОГО:", "220 050,00", "25 825,05", "25 826"]
            for r_idx, row_vals in enumerate((h0, h1, h2, r3, r4)):
                for c_idx, val in enumerate(row_vals):
                    table.rows[r_idx].cells[c_idx].text = val
            doc.save(doc_path)

            parsed = ContractParser(str(doc_path)).parse_specification_totals()
            self.assertAlmostEqual(parsed["Цена за ед. по ГК"], 7209.06724989775)
            self.assertEqual(parsed["Количество упаковок по потребности"], 25825.05)
            self.assertEqual(parsed["Количество целых упаковок"], 25826)

        # Verify Excel formula replacement on actual AN/AZ/BA columns (NOT overwritten by write_price_calculation_block!)
        # and date number_format reset on BA when source cell had dd.mm.yyyy
        wb = Workbook()
        ws = wb.active
        ws.title = "2027 год"
        ws["AN1"] = "Цена за ед. по ГК"
        ws["AZ1"] = "кол-во упаковок по потребности"
        ws["BA1"] = "кол-во целых упаковок"

        ws["AN2"] = "=AF2/AP2"
        ws["AZ2"] = "=AP2/BY2"
        ws["BA2"] = "=_xlfn.CEILING.MATH(AZ2)"
        ws["BA2"].number_format = "dd\\.mm\\.yyyy"

        # Row 2: Word values found -> formulas replaced, AN stays numeric, BA date format fixed to #,##0.00
        vals_wb = Workbook()
        vals_ws = vals_wb.active
        vals_ws["AN2"] = 7209.06724989775
        vals_ws["AZ2"] = 25825.05
        vals_ws["BA2"] = 25826

        excel_tools.write_data_to_row(ws, parsed, row=2, values_sheet=vals_ws, apply_changes=True)
        self.assertAlmostEqual(ws["AN2"].value, 7209.06724989775)
        self.assertEqual(ws["AZ2"].value, 25825.05)
        self.assertEqual(ws["BA2"].value, 25826)
        self.assertEqual(ws["BA2"].number_format, "#,##0.00")

        # Row 3: Word values NOT found -> formulas kept intact
        ws["AN3"] = "=AF3/AP3"
        ws["AZ3"] = "=AP3/BY3"
        ws["BA3"] = "=_xlfn.CEILING.MATH(AZ3)"
        excel_tools.write_data_to_row(ws, {}, row=3, apply_changes=True)
        self.assertEqual(ws["AN3"].value, "=AF3/AP3")
        self.assertEqual(ws["AZ3"].value, "=AP3/BY3")
        self.assertEqual(ws["BA3"].value, "=_xlfn.CEILING.MATH(AZ3)")

        # Multi-year contract keeps identical values across both years
        wb_my = Workbook()
        ws26 = wb_my.active
        ws26.title = "2026 год"
        ws27 = wb_my.create_sheet("2027 год")
        targets = [
            main_file_kontract.NoticeTarget(sheet=ws26, values_sheet=ws26, row=2),
            main_file_kontract.NoticeTarget(sheet=ws27, values_sheet=ws27, row=2),
        ]
        my_data = {
            "Цена контракта": 300,
            "Общее количество товара": 20,
            "Количество товара по I этапу": 10,
            "Срок поставки по I этапу": date(2026, 6, 1),
            "Количество товара по II этапу": 10,
            "Срок поставки по II этапу": date(2027, 6, 1),
            **parsed,
        }
        selected, _ = main_file_kontract.select_publication_targets(my_data, targets)
        for _, year_data in selected:
            self.assertAlmostEqual(year_data["Цена за ед. по ГК"], 7209.06724989775)
            self.assertEqual(year_data["Количество упаковок по потребности"], 25825.05)
            self.assertEqual(year_data["Количество целых упаковок"], 25826)

    def test_internal_check_warns_when_contract_price_differs_from_qty_times_unit_price(self):
        import data_checks

        # Exact match (including high-precision unit price) -> no warning
        ok_data = {
            "Цена контракта": 1586355248.34,
            "Общее количество товара": 220050,
            "Цена за ед. по ГК": 7209.06724989775,
        }
        self.assertEqual(data_checks.check_contract_price_matches_unit_price_total(ok_data), [])

        # Mismatch -> explicit WARN
        bad_data = {
            "Цена контракта": 100000.00,
            "Общее количество товара": 1000,
            "Цена за ед. по ГК": 95.50,
        }
        warnings = data_checks.check_contract_price_matches_unit_price_total(bad_data)
        self.assertEqual(len(warnings), 1)
        self.assertIn("не сходится цена контракта", warnings[0])
        self.assertIn("95500", warnings[0])


if __name__ == "__main__":
    unittest.main()
