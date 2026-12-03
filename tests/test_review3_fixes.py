import contextlib
from datetime import date
import io
import os
from pathlib import Path
import subprocess
import sys
import tempfile
import time
import unittest
from unittest import mock
import zipfile

from bs4 import BeautifulSoup
from docx import Document
from openpyxl import Workbook, load_workbook

ROOT_DIR = Path(__file__).resolve().parents[1]
KONTRACTS_DIR = ROOT_DIR / "script_kontracts"
if str(ROOT_DIR) not in sys.path:
    sys.path.insert(0, str(ROOT_DIR))
if str(KONTRACTS_DIR) not in sys.path:
    sys.path.insert(0, str(KONTRACTS_DIR))

import document_search
import eis as contract_eis
import eis_client as contract_eis_client
import excel_tools
import execution_monthly
import fas_documents
import journal_register
import main_file_kontract
import mz543_report
import public_sync
from docx_parser.contract import parse_contract, parse_spec_number
from docx_parser.delivery import parse_delivery_stage_table
from docx_parser.protocol import parse_protocol
from script_weekly_report import main_file_report, report_builder
from script_zakupki import common as zakupki_common
from script_zakupki import eis_client as zakupki_eis
from script_zakupki import main_file_zakupki
from script_zakupki import word_parser as zakupki_word
from scripts import build_windows_portable
from web_app import server as web_server


class Review3RegressionTests(unittest.TestCase):
    # ---- 1. Specification unit price 0.125 must not inflate to 125 ----
    def test_01_spec_unit_price_decimal_dot_matches_comma(self):
        self.assertEqual(parse_spec_number("0.125"), 0.125)
        self.assertEqual(parse_spec_number("0,125"), 0.125)
        self.assertEqual(parse_spec_number("1.234.567,89"), 1234567.89)
        self.assertEqual(parse_spec_number("1.234.567"), 1234567)

        with tempfile.TemporaryDirectory() as tmp:
            for label, val in (("dot", "0.125"), ("comma", "0,125")):
                path = Path(tmp) / f"spec_{label}.docx"
                doc = Document()
                tbl = doc.add_table(rows=6, cols=3)
                tbl.rows[0].cells[0].text = "№ п/п"
                tbl.rows[0].cells[1].text = "Наименование"
                tbl.rows[0].cells[2].text = "Цена за единицу измерения Товара, в том числе"
                tbl.rows[1].cells[2].text = "итого, руб."
                tbl.rows[2].cells[0].text, tbl.rows[2].cells[1].text, tbl.rows[2].cells[2].text = "1", "2", "3"
                tbl.rows[3].cells[0].text, tbl.rows[3].cells[1].text, tbl.rows[3].cells[2].text = "1", "Товар А", val
                tbl.rows[4].cells[0].text, tbl.rows[4].cells[1].text, tbl.rows[4].cells[2].text = "2", "Товар Б", val
                tbl.rows[5].cells[0].text, tbl.rows[5].cells[2].text = "Итого", val
                doc.save(path)
                parsed = parse_contract(str(path))
                self.assertAlmostEqual(parsed["contract_terms"]["Цена за ед. по ГК"], 0.125)

    # ---- 2. Total quantity must not be summed with children/adults breakdown ----
    def test_02_delivery_total_not_double_counted_with_breakdown(self):
        doc = Document()
        tbl = doc.add_table(rows=2, cols=5)
        headers = ["Этап", "Срок поставки", "Общее количество", "Количество (дети)", "Количество (взрослые)"]
        for idx, h in enumerate(headers):
            tbl.rows[0].cells[idx].text = h
        vals = ["I этап", "01.06.2027", "100", "40", "60"]
        for idx, v in enumerate(vals):
            tbl.rows[1].cells[idx].text = v

        res = parse_delivery_stage_table(doc)
        self.assertEqual(res["Количество товара по I этапу"], 100)
        self.assertEqual(res["Общее количество товара"], 100)
        self.assertNotIn("_delivery_warnings", res)

        # Mismatched breakdown produces explicit warning while preserving total
        tbl.rows[1].cells[4].text = "55"
        res_bad = parse_delivery_stage_table(doc)
        self.assertEqual(res_bad["Количество товара по I этапу"], 100)
        self.assertTrue(any("не равен сумме разбивки" in w for w in res_bad.get("_delivery_warnings", [])))

    # ---- 3. Duplicate stage rows accumulate quantities and warn on distinct dates ----
    def test_03_duplicate_stage_rows_accumulate_instead_of_overwriting(self):
        doc = Document()
        tbl = doc.add_table(rows=3, cols=3)
        for idx, h in enumerate(("Этап", "Срок поставки", "Количество")):
            tbl.rows[0].cells[idx].text = h
        tbl.rows[1].cells[0].text, tbl.rows[1].cells[1].text, tbl.rows[1].cells[2].text = "I этап", "01.06.2027", "40"
        tbl.rows[2].cells[0].text, tbl.rows[2].cells[1].text, tbl.rows[2].cells[2].text = "I этап", "01.06.2027", "60"

        res = parse_delivery_stage_table(doc)
        self.assertEqual(res["Количество товара по I этапу"], 100)
        self.assertEqual(res["Общее количество товара"], 100)
        self.assertEqual(res["Срок поставки по I этапу"], date(2027, 6, 1))

        # Distinct dates emit warning
        tbl.rows[2].cells[1].text = "15.06.2027"
        res_diff = parse_delivery_stage_table(doc)
        self.assertEqual(res_diff["Количество товара по I этапу"], 100)
        self.assertEqual(res_diff["Срок поставки по I этапу"], date(2027, 6, 15))
        self.assertTrue(any("разными сроками поставки" in w for w in res_diff.get("_delivery_warnings", [])))

    # ---- 4. Two contracts with same contract number "17" keep separate rows in исп_по_мес ----
    def test_04_same_contract_number_different_identities_do_not_overwrite(self):
        wb = Workbook()
        pub = wb.active
        pub.title = "2027 год"
        pub["A1"], pub["B1"], pub["C1"] = (
            "МНН закупаемого лекарственного препарата",
            "Нормативно-правовой акт, в рамках которого осуществляется централизованная закупка лекарственных препаратов",
            "Цена за ед. по ГК",
        )
        pub["A2"], pub["B2"], pub["C2"] = "Препарат А", "1416", 10
        pub["A3"], pub["B3"], pub["C3"] = "Препарат Б", "1416", 20

        exec_ws = wb.create_sheet("исп_по_мес")
        for field, col in execution_monthly.EXECUTION_COLUMN_MAP.items():
            exec_ws[f"{col}1"] = execution_monthly.EXECUTION_FIELD_ALIASES[field][0]

        c1 = {
            "Поставщик": "ООО Альфа",
            "Номер контракта": "17",
            "Номер реестровой записи контракта": "1111111111111111111",
            "Цена контракта": 100,
            "Общее количество товара": 10,
            "Количество товара по I этапу": 10,
            "Срок поставки по I этапу": date(2027, 5, 1),
        }
        c2 = {
            "Поставщик": "ООО Бета",
            "Номер контракта": "17",
            "Номер реестровой записи контракта": "2222222222222222222",
            "Цена контракта": 200,
            "Общее количество товара": 10,
            "Количество товара по I этапу": 10,
            "Срок поставки по I этапу": date(2027, 6, 1),
        }

        execution_monthly.write_execution_by_month(exec_ws, pub, 2, c1, notice_number="0873400003926000011")
        execution_monthly.write_execution_by_month(exec_ws, pub, 3, c2, notice_number="0873400003926000022")
        self.assertEqual([exec_ws["B2"].value, exec_ws["B3"].value], ["ООО Альфа", "ООО Бета"])

        # Re-processing each updates its own row without duplicating
        c1_updated = dict(c1, **{"Количество товара по I этапу": 12})
        execution_monthly.write_execution_by_month(exec_ws, pub, 2, c1_updated, notice_number="0873400003926000011")
        self.assertEqual(exec_ws.max_row, 3)
        self.assertEqual(exec_ws["G2"].value, 12)
        self.assertEqual(exec_ws["B3"].value, "ООО Бета")

    # ---- 5. EIS vs Word price diff >= 1% preserves contract quantity and warns ----
    def test_05_eis_price_diff_preserves_physical_quantity_and_warns(self):
        wb = Workbook()
        pub = wb.active
        pub.title = "2027 год"
        pub["A1"], pub["B1"] = "МНН закупаемого лекарственного препарата", "Цена за ед. по ГК"
        pub["A2"], pub["B2"] = "Препарат", 10

        data = {
            "Поставщик": "ООО Тест",
            "Номер контракта": "ГК-5",
            "Цена контракта": 100,
            "Цена контракта ЕИС": 200,
            "Общее количество товара": 10,
            "Количество товара по I этапу": 10,
            "Срок поставки по I этапу": date(2027, 6, 1),
        }
        rows = execution_monthly.build_execution_rows(pub, 2, data)
        self.assertEqual(rows[0]["Кол-во товара"], 10)
        warnings = execution_monthly.build_stage_amount_warnings(rows, data)
        self.assertTrue(any("200" in w and "100" in w for w in warnings), warnings)

    # ---- 6. Changing interior cell of SUM(AQ2:AT2) invalidates cached AN2=AF2/AP2 ----
    def test_06_formula_inputs_changed_expands_sum_ranges(self):
        wb = Workbook()
        pub = wb.active
        pub.title = "2027 год"
        pub["AF1"], pub["AN1"], pub["AP1"] = "Цена контракта", "Цена за ед. по ГК", "Общее количество"
        pub["AF2"] = 40
        pub["AQ2"], pub["AR2"], pub["AS2"], pub["AT2"] = 1, 5, 1, 1  # AR2 changed 1 -> 5, sum = 8
        pub["AP2"] = "=SUM(AQ2:AT2)"
        pub["AN2"] = "=AF2/AP2"

        wb_val = Workbook()
        pub_val = wb_val.active
        pub_val.title = "2027 год"
        pub_val["AF1"], pub_val["AN1"], pub_val["AP1"] = pub["AF1"].value, pub["AN1"].value, pub["AP1"].value
        pub_val["AF2"] = 40
        pub_val["AQ2"], pub_val["AR2"], pub_val["AS2"], pub_val["AT2"] = 1, 1, 1, 1  # old sum = 4
        pub_val["AP2"] = 4
        pub_val["AN2"] = 10  # stale cached price 40 / 4

        self.assertTrue(excel_tools.formula_inputs_changed(pub["AP2"], pub_val))
        self.assertTrue(excel_tools.formula_inputs_changed(pub["AN2"], pub_val))
        self.assertEqual(journal_register.get_public_value(pub, 2, "Цена за ед. по ГК", pub_val), 5)

    # ---- 7 & 8 & 15. Protocol: zero admitted, no bogus price, dot-thousands, labeled date ----
    def test_07_08_15_protocol_fixes(self):
        with tempfile.TemporaryDirectory() as tmp:
            # 7a: 1 rejected bid + "подана только одна заявка" -> admitted=0, price="-"
            p1 = Path(tmp) / "p_rejected.docx"
            doc1 = Document()
            doc1.add_paragraph("Подана только одна заявка. Признать закупку несостоявшейся.")
            tbl = doc1.add_table(rows=2, cols=3)
            tbl.rows[0].cells[0].text = "№"
            tbl.rows[0].cells[1].text = "Ценовое предложение"
            tbl.rows[0].cells[2].text = "Решение о соответствии"
            tbl.rows[1].cells[0].text = "1"
            tbl.rows[1].cells[1].text = "90 000,00"
            tbl.rows[1].cells[2].text = "Не соответствует требованиям"
            doc1.save(p1)
            r1 = parse_protocol(str(p1))["ppiop"]
            self.assertEqual(r1["Кол-во допущенных заявок"], "0")
            self.assertEqual(r1["Цена по протоколу"], "-")

            # 7b: document with only security deposit 25 000,00 -> price="-"
            p2 = Path(tmp) / "p_security.docx"
            doc2 = Document()
            doc2.add_paragraph("Размер обеспечения исполнения контракта: 25 000,00 руб.")
            doc2.save(p2)
            r2 = parse_protocol(str(p2))["ppiop"]
            self.assertEqual(r2["Цена по протоколу"], "-")

            # 8 & 15: dot-thousands price + publication date in first table vs labeled protocol date
            p3 = Path(tmp) / "p_dot_and_date.docx"
            doc3 = Document()
            t0 = doc3.add_table(rows=1, cols=2)
            t0.rows[0].cells[0].text = "Дата публикации извещения"
            t0.rows[0].cells[1].text = "01.07.2026"
            doc3.add_paragraph("Дата подведения итогов: 15.07.2026")
            doc3.add_paragraph("Ценовое предложение победителя: 1.234.567,89 рублей")
            doc3.save(p3)
            r3 = parse_protocol(str(p3))["ppiop"]
            self.assertEqual(r3["Дата итогового протокола"], "15.07.2026")
            self.assertEqual(r3["Цена по протоколу"], "1234567,89")

    # ---- 9 & 10 & 11. EIS: maintenance HTML error, no cell wipe, section scoping, multi-card matching ----
    def test_09_10_11_eis_card_fixes(self):
        # 9a: maintenance HTML HTTP 200 rejected by fetch_eis_data
        maint_html = "<html><body><h1>Технические работы</h1></body></html>"
        fake_resp = mock.Mock(text=maint_html, url="https://zakupki.gov.ru/card")
        fake_resp.raise_for_status.return_value = None
        fake_session = mock.Mock()
        fake_session.get.return_value = fake_resp
        with (
            mock.patch.object(contract_eis, "find_contract_urls_by_notice_number", return_value=["https://zakupki.gov.ru/card"]),
            mock.patch.object(contract_eis, "get_eis_session", return_value=fake_session),
        ):
            with self.assertRaises(RuntimeError):
                contract_eis_client.fetch_eis_data("0873400003926000111", attempts=1)

        # 9b: None field in data never wipes an existing filled cell in publication sheet
        wb = Workbook()
        ws = wb.active
        ws.title = "2027 год"
        ws["A1"] = "Поставщик"
        ws["A2"] = "ООО Старый Поставщик"
        excel_tools.write_data_to_row(ws, {"Поставщик": None}, row=2, apply_changes=True)
        self.assertEqual(ws["A2"].value, "ООО Старый Поставщик")

        # 10: empty section does NOT steal neighbor section's value
        neighbor_html = """
        <html><body>
          <section class="blockInfo__section">
            <span class="section__title">Дата заключения контракта</span>
          </section>
          <section class="blockInfo__section">
            <span class="section__title">Дата окончания исполнения контракта</span>
            <span class="section__info">30.12.2027</span>
          </section>
        </body></html>
        """
        fake_resp.text = neighbor_html
        with mock.patch.object(contract_eis, "get_eis_session", return_value=fake_session):
            parsed = contract_eis.parse_eis_page("https://zakupki.gov.ru/card")
        self.assertEqual(parsed["eis"]["Дата заключения контракта"], "Не найдено")
        self.assertEqual(parsed["eis"]["Дата окончания исполнения контракта"], "30.12.2027")

        # 11: multiple contract cards match by contract number or emit warning when ambiguous
        card_a = {"eis": {"Номер реестровой записи контракта": "111", "Номер контракта": "ГК-1"}}
        card_b = {"eis": {"Номер реестровой записи контракта": "222", "Номер контракта": "ГК-2"}}
        with (
            mock.patch.object(contract_eis, "find_contract_urls_by_notice_number", return_value=["url_a", "url_b"]),
            mock.patch.object(contract_eis, "parse_eis_page", side_effect=[dict(card_a), dict(card_b)]),
        ):
            matched = contract_eis.parse_eis_by_notice_number("0873400003926000111", expected_contract_number="ГК-2")
        self.assertEqual(matched["eis"]["Номер контракта"], "ГК-2")
        self.assertNotIn("_eis_warning", matched)

        with (
            mock.patch.object(contract_eis, "find_contract_urls_by_notice_number", return_value=["url_a", "url_b"]),
            mock.patch.object(contract_eis, "parse_eis_page", side_effect=[dict(card_a), dict(card_b)]),
        ):
            with self.assertRaises(ValueError) as ctx:
                contract_eis.parse_eis_by_notice_number("0873400003926000111")
        self.assertIn("несколько карточек", str(ctx.exception))

    # ---- 12. Six stages in 2027 keep total quantity 6 in AP formula and emit warning ----
    def test_12_six_stages_preserve_total_quantity_in_ap_formula(self):
        data = {
            "Количество товара по I этапу": 1, "Срок поставки по I этапу": date(2027, 2, 1),
            "Количество товара по II этапу": 1, "Срок поставки по II этапу": date(2027, 3, 1),
            "Количество товара по III этапу": 1, "Срок поставки по III этапу": date(2027, 4, 1),
            "Количество товара по IV этапу": 1, "Срок поставки по IV этапу": date(2027, 5, 1),
            "Количество товара по V этапу": 1, "Срок поставки по V этапу": date(2027, 6, 1),
            "Количество товара по VI этапу": 1, "Срок поставки по VI этапу": date(2027, 7, 1),
            "Общее количество товара": 6,
            "Цена контракта": 600,
        }
        year_data = main_file_kontract.build_year_publication_data(data, 2027)
        self.assertEqual(year_data["Общее количество товара"], 6)
        self.assertEqual(year_data["_stage_overflow_quantity"], 1)
        self.assertIn("_stage_overflow_warning", year_data)

        wb = Workbook()
        ws = wb.active
        ws.title = "2027 год"
        ws["AQ1"], ws["AR1"], ws["AS1"], ws["AT1"], ws["AU1"] = (
            "I этап\nкол-во", "II этап\nкол-во", "III этап\nкол-во", "IV этап\nкол-во", "V этап\nкол-во"
        )
        for col in ("AQ", "AR", "AS", "AT", "AU"):
            ws[f"{col}2"] = 1
        calc = excel_tools.build_price_calculation_values(ws, year_data, row=2)
        ws["AP2"] = calc["AP"]
        self.assertEqual(ws["AP2"].value, "=SUM(AQ2:AU2)+1")
        self.assertEqual(excel_tools.calculate_cell_formula(ws["AP2"]), 6)

    # ---- 13 & 29. Contract preamble mentioning protocol + CLI ZIP contract discovery ----
    def test_13_29_contract_preamble_and_zip_search(self):
        notice = "0873400003926000999"
        with tempfile.TemporaryDirectory() as tmp:
            folder = Path(tmp)
            contract_docx = folder / f"{notice}_contract.docx"
            doc = Document()
            doc.add_paragraph(
                f"Государственный контракт № 17 по извещению {notice}, "
                "заключен на основании протокола подведения итогов электронного аукциона."
            )
            doc.save(contract_docx)

            pair = document_search.find_document_pair(notice, folder, allow_missing_protocol=True)
            self.assertIsNotNone(pair)
            self.assertIsNone(pair[0])
            self.assertEqual(pair[1], contract_docx)

            # Item 29: same contract inside a .zip archive is also found by CLI document_search
            zip_dir = Path(tmp) / "zip_input"
            zip_dir.mkdir()
            with zipfile.ZipFile(zip_dir / "bundle.zip", "w") as zf:
                zf.write(contract_docx, arcname=f"{notice}_contract.docx")
            pair_zip = document_search.find_document_pair(notice, zip_dir, allow_missing_protocol=True)
            self.assertIsNotNone(pair_zip)
            self.assertIsNone(pair_zip[0])
            self.assertEqual(pair_zip[1].name, f"{notice}_contract.docx")

    # ---- 14. Regional FAS decision date must not pick later execution deadline ----
    def test_14_fas_regional_decision_date_ignores_deadline(self):
        text = (
            "Управление ФАС по Республике Татарстан\n"
            "РЕШЕНИЕ по делу № 26/44/93/123 от 01.03.2026 г. Казань\n"
            "Предписать заказчику исполнить предписание в срок до 10.04.2026."
        )
        self.assertEqual(fas_documents.extract_decision_date(text), "01.03.2026")

    # ---- 16. Cross-sheet formulas referencing missing sheet replaced with cached values ----
    def test_16_external_sheet_formula_replaced_with_cached_value(self):
        src_wb = Workbook()
        src_ws = src_wb.active
        src_ws.title = "2027 год"
        src_ws["A1"], src_ws["B1"] = "Кол-во", "Сумма"
        src_ws["A3"], src_ws["B3"] = 5, "=A3*'Справочник'!$A$1"

        val_wb = Workbook()
        val_ws = val_wb.active
        val_ws.title = "2027 год"
        val_ws["A1"], val_ws["B1"] = "Кол-во", "Сумма"
        val_ws["A3"], val_ws["B3"] = 5, 250

        out_wb = Workbook()
        out_ws = public_sync.copy_selected_rows_sheet(
            src_ws, out_wb, "2027 год", [3], source_values_sheet=val_ws
        )
        self.assertEqual(out_ws["B2"].value, 250)

    # ---- 17. parse_financing aggregates all sources / reads total row ----
    def test_17_zakupki_parse_financing_uses_total_or_sums_rows(self):
        html_with_total = """
        <table>
          <tr><th>Источник</th><th>На 2026 год</th><th>На 2027 год</th><th>Всего</th></tr>
          <tr><td>Источник 1</td><td>60</td><td>40</td><td>100</td></tr>
          <tr><td>Источник 2</td><td>100</td><td>100</td><td>200</td></tr>
          <tr><td>Итого</td><td>160</td><td>140</td><td>300</td></tr>
        </table>
        """
        res = zakupki_eis.parse_financing(BeautifulSoup(html_with_total, "html.parser"))
        self.assertEqual(res["X"], 160)
        self.assertEqual(res["Y"], 140)

        html_no_total = """
        <table>
          <tr><th>Источник</th><th>На 2026 год</th><th>На 2027 год</th><th>Всего</th></tr>
          <tr><td>Источник 1</td><td>60</td><td>40</td><td>100</td></tr>
          <tr><td>Источник 2</td><td>100</td><td>100</td><td>200</td></tr>
        </table>
        """
        res2 = zakupki_eis.parse_financing(BeautifulSoup(html_no_total, "html.parser"))
        self.assertEqual(res2["X"], 160)
        self.assertEqual(res2["Y"], 140)

    # ---- 18. Multi-price spec does not force first row price into AN ----
    def test_18_zakupki_multi_item_spec_prices_order_independent(self):
        def make_doc(prices):
            d = Document()
            t = d.add_table(rows=3 + len(prices), cols=2)
            t.rows[0].cells[0].text = "Наименование"
            t.rows[0].cells[1].text = "Цена за единицу измерения Товара, в том числе"
            t.rows[1].cells[1].text = "итого, руб."
            for idx, p in enumerate(prices, start=3):
                t.rows[idx].cells[0].text = f"Позиция {idx}"
                t.rows[idx].cells[1].text = str(p)
            return d

        self.assertIsNone(zakupki_word.parse_contract_unit_price(make_doc([10, 20])))
        self.assertIsNone(zakupki_word.parse_contract_unit_price(make_doc([20, 10])))
        self.assertEqual(zakupki_word.parse_contract_unit_price(make_doc([15, 15])), 15)

    # ---- 19. Stage VII recognized and preserves 2027 delivery year ----
    def test_19_zakupki_stage_vii_preserves_year(self):
        self.assertEqual(zakupki_word.parse_stage("VII этап"), "VII")
        self.assertEqual(zakupki_word.parse_stage("7 этап"), "VII")
        self.assertEqual(zakupki_word.parse_stage("седьмой этап"), "VII")

        doc = Document()
        t = doc.add_table(rows=3, cols=3)
        t.rows[0].cells[0].text, t.rows[0].cells[1].text, t.rows[0].cells[2].text = "Этап", "Срок поставки", "Количество"
        t.rows[1].cells[0].text, t.rows[1].cells[1].text, t.rows[1].cells[2].text = "I этап", "01.06.2026", "5"
        t.rows[2].cells[0].text, t.rows[2].cells[1].text, t.rows[2].cells[2].text = "VII этап", "01.06.2027", "10"

        stages, years = zakupki_word.parse_delivery_stages_with_years(zakupki_word.collect_document_tables(doc))
        self.assertEqual(years, [2026, 2027])
        self.assertEqual([s.stage for s in stages], ["I", "VII"])
        self.assertEqual(stages[1].quantity, 10)

    # ---- 20. ISO dates (2027-07-01) parsed in both parsers ----
    def test_20_iso_dates_parsed_in_both_parsers(self):
        self.assertEqual(zakupki_common.parse_all_dates("2027-07-01"), [date(2027, 7, 1)])
        doc = Document()
        t = doc.add_table(rows=2, cols=3)
        t.rows[0].cells[0].text, t.rows[0].cells[1].text, t.rows[0].cells[2].text = "Этап", "Срок поставки", "Количество"
        t.rows[1].cells[0].text, t.rows[1].cells[1].text, t.rows[1].cells[2].text = "I этап", "2027-07-01", "50"
        res = parse_delivery_stage_table(doc)
        self.assertEqual(res["Срок поставки по I этапу"], date(2027, 7, 1))

    # ---- 21 & 22. Act 1545 not matched as 545; 1512 туб + HIV KBK stays 1512 туб ----
    def test_21_22_npa_classification_and_kbk_conflict(self):
        self.assertIsNone(report_builder.classify_npa("1545"))
        self.assertEqual(report_builder.classify_npa("545 зк"), "545")
        self.assertEqual(mz543_report.classify_mz543_program("1545")[0], "other")
        self.assertEqual(mz543_report.classify_mz543_program("545")[0], "545")

        enriched = zakupki_eis.enrich_normative_act("1512 туб", kbk_values=("05609020141892005244",))
        self.assertEqual(enriched, "1512 туб")
        self.assertEqual(report_builder.classify_npa(enriched), "1512 туб")

    # ---- 23. Uncached formula counted even when row is filtered out ----
    def test_23_uncached_formula_counted_before_row_filter(self):
        wb_styles = Workbook()
        ws_styles = wb_styles.active
        ws_styles["A1"], ws_styles["B1"] = "ИКЗ", "№ Извещения"
        ws_styles["A2"], ws_styles["B2"] = "IKZ-1", "0873400003926000001"
        ws_styles["A3"] = "=SOME_UNCACHED_FORMULA()"  # only core field is uncached formula

        wb_vals = Workbook()
        ws_vals = wb_vals.active
        ws_vals["A1"], ws_vals["B1"] = "ИКЗ", "№ Извещения"
        ws_vals["A2"], ws_vals["B2"] = "IKZ-1", "0873400003926000001"
        ws_vals["A3"] = None

        rows, uncached = report_builder.extract_sheet_rows(ws_vals, ws_styles, [(1, 1), (2, 2)], [0, 1])
        self.assertEqual(len(rows), 1)
        self.assertEqual(uncached, 1)

    # ---- 24. output_dir inside input_dir rejected in all 3 entry points ----
    def test_24_output_inside_input_rejected_in_all_modes(self):
        with tempfile.TemporaryDirectory() as tmp:
            input_dir = Path(tmp) / "input"
            nested_out = input_dir / "archive"
            nested_out.mkdir(parents=True)
            precious = nested_out / "keep.docx"
            precious.write_bytes(b"important")

            for fn in (
                main_file_report.validate_output_directory,
                main_file_zakupki.validate_output_directory,
                main_file_kontract.validate_output_directory,
            ):
                with self.assertRaises(ValueError):
                    fn(input_dir, nested_out)

            self.assertTrue(precious.exists())

    # ---- 25 & 26 & 27 & 28. Web queue cleanup, cancel race, 503 retry, LAN bind ----
    def test_25_26_27_28_web_queue_and_ui_fixes(self):
        with tempfile.TemporaryDirectory() as tmp:
            manager = web_server.JobManager(runs_dir=tmp, start_worker=False)
            job1 = manager.create_job("zakupki", [("a.docx", b"abc")])
            old_ts = time.time() - 25 * 3600
            os.utime(job1.input_dir.parent, (old_ts, old_ts))

            # Creating a second job triggers cleanup_old_runs; queued job1's input_dir must survive!
            manager.create_job("zakupki", [("b.docx", b"def")])
            self.assertTrue(job1.input_dir.exists())

            # Item 26: cancel arriving while listing output files rolls back instead of setting done
            def cancel_during_glob_runner(mode, in_dir, out_dir):
                (Path(out_dir) / "out.xlsx").write_bytes(b"xlsx")
                return 0

            manager2 = web_server.JobManager(
                runs_dir=tmp, runner=cancel_during_glob_runner, start_worker=False
            )
            job2 = manager2.create_job("zakupki", [("c.docx", b"ghi")])
            real_glob = Path.glob

            def hooked_glob(path_self, pattern):
                if path_self == job2.output_dir and pattern == "*.xlsx":
                    manager2.cancel_job(job2.id)
                return real_glob(path_self, pattern)

            with mock.patch.object(Path, "glob", hooked_glob):
                manager2._execute_job(job2.id)

            res2 = manager2.get_job(job2.id)
            self.assertEqual(res2["status"], "cancelled")
            self.assertFalse(res2["has_excel"])

        # Item 27: app.js retries on HTTP 503 and handles 404 cleanly
        app_js = (ROOT_DIR / "web_app" / "static" / "app.js").read_text(encoding="utf-8")
        self.assertIn("resp.status === 404", app_js)
        self.assertIn("Временная ошибка сервера", app_js)

        # Item 28: LAN request (0.0.0.0) does not falsely reuse local-only (127.0.0.1) server
        local_health = {"status": "ok", "app": "eis-parser", "bind_host": "127.0.0.1"}
        fake_lan_httpd = mock.Mock()
        fake_lan_httpd.server_address = ("0.0.0.0", 8001)
        with (
            mock.patch.object(web_server, "_probe_our_server", return_value=local_health),
            mock.patch.object(web_server, "create_server", return_value=fake_lan_httpd) as create_mock,
        ):
            httpd, port, already = web_server.bind_server_with_fallback(host="0.0.0.0", port=8000)
        self.assertIs(httpd, fake_lan_httpd)
        self.assertEqual(port, 8001)
        self.assertFalse(already)
        create_mock.assert_called_once_with(host="0.0.0.0", port=8001, runs_dir=web_server.RUNS_DIR, runner=None)

    # ---- 30. CLI main.py returns non-zero exit code on total error ----
    def test_30_cli_exits_nonzero_on_total_error(self):
        with tempfile.TemporaryDirectory() as tmp:
            in_dir = Path(tmp) / "in"
            out_dir = Path(tmp) / "out"
            in_dir.mkdir()
            out_dir.mkdir()
            proc = subprocess.run(
                [sys.executable, str(ROOT_DIR / "main.py"), "закупки", "--input", str(in_dir), "--output", str(out_dir)],
                capture_output=True,
                text=True,
                cwd=str(ROOT_DIR),
            )
            self.assertNotEqual(proc.returncode, 0)

    # ---- 31 & 32. Atomic ZIP packing preserves previous archive; workflow has concurrency & tag sync ----
    def test_31_32_atomic_zip_and_workflow_guards(self):
        with tempfile.TemporaryDirectory() as tmp:
            tmp_path = Path(tmp)
            bundle = tmp_path / "EIS-Parser"
            bundle.mkdir()
            (bundle / "hello.txt").write_text("hi", encoding="utf-8")

            out_zip = tmp_path / "EIS-Parser-Windows.zip"
            out_zip.write_bytes(b"PREVIOUS_GOOD_ARCHIVE")

            with mock.patch.object(zipfile.ZipFile, "write", side_effect=OSError("disk full")):
                with self.assertRaises(OSError):
                    build_windows_portable.pack_zip(bundle, out_zip)

            self.assertEqual(out_zip.read_bytes(), b"PREVIOUS_GOOD_ARCHIVE")

        workflow = (ROOT_DIR / ".github" / "workflows" / "build-windows-portable.yml").read_text(encoding="utf-8")
        self.assertIn("concurrency:", workflow)
        self.assertIn("git tag -f $tag $env:GITHUB_SHA", workflow)
        self.assertIn("unittest discover", workflow)

    # ---- Follow-up re-review (12 remaining edge cases from проверка.md) ----

    def test_followup_02_generic_quantity_header_plus_breakdown_does_not_double_count(self):
        doc = Document()
        tbl = doc.add_table(rows=2, cols=5)
        headers = ["Этап", "Срок поставки", "Количество", "Количество (дети)", "Количество (взрослые)"]
        for idx, h in enumerate(headers):
            tbl.rows[0].cells[idx].text = h
        for idx, v in enumerate(("I этап", "01.06.2027", "100", "40", "60")):
            tbl.rows[1].cells[idx].text = v

        res = parse_delivery_stage_table(doc)
        self.assertEqual(res["Количество товара по I этапу"], 100)
        self.assertEqual(res["Общее количество товара"], 100)

    def test_followup_07_text_only_rejected_single_bid_returns_zero(self):
        with tempfile.TemporaryDirectory() as tmp:
            path = Path(tmp) / "p_text_rejected.docx"
            doc = Document()
            doc.add_paragraph("Только одна заявка не соответствует требованиям. Победитель не определён.")
            doc.save(path)
            parsed = parse_protocol(str(path))["ppiop"]
        self.assertEqual(parsed["Кол-во допущенных заявок"], "0")
        self.assertEqual(parsed["Цена по протоколу"], "-")

    def test_followup_11_process_notice_passes_identifiers_and_blocks_unresolved_conflict(self):
        notice = "0873400003926000777"
        with tempfile.TemporaryDirectory() as tmp:
            folder = Path(tmp)
            contract_path = folder / f"{notice}_contract.docx"
            doc = Document()
            doc.add_paragraph(f"Государственный контракт № 17 по извещению {notice}")
            doc.save(contract_path)

            pub_wb = load_workbook(ROOT_DIR / "templates" / "zakupki_template.xlsx")
            pub = pub_wb["2027 год"]
            col_mnn = excel_tools.resolve_column(pub, "МНН закупаемого лекарственного препарата")
            col_supplier = excel_tools.resolve_column(pub, "Поставщик")
            col_contract_num = excel_tools.resolve_column(pub, "№ Контракта")
            col_registry = excel_tools.resolve_column(pub, "Номер реестровой записи контракта")
            pub["D2"] = notice
            pub[f"{col_mnn}2"] = "Инсулин"
            pub[f"{col_supplier}2"] = ""
            pub[f"{col_contract_num}2"] = "17"
            pub[f"{col_registry}2"] = "22222"

            tpl_wb = load_workbook(ROOT_DIR / "templates" / "kontracts_template.xlsx")
            journal = tpl_wb["Журнал регистр"]
            exec_ws = tpl_wb["исп_по_мес"]

            target = main_file_kontract.NoticeTarget(sheet=pub, values_sheet=pub, row=2)
            card_a = {
                "eis": {
                    "Номер контракта": "18",
                    "Номер реестровой записи контракта": "11111",
                    "Поставщик": "Поставщик А",
                    "Дата заключения контракта": "10.01.2027",
                    "Цена контракта": "100",
                    "URL страницы": "https://zakupki.gov.ru/card?reestrNumber=11111",
                }
            }
            card_b = {
                "eis": {
                    "Номер контракта": "17",
                    "Номер реестровой записи контракта": "22222",
                    "Поставщик": "Поставщик Б",
                    "Дата заключения контракта": "12.01.2027",
                    "Цена контракта": "100",
                    "URL страницы": "https://zakupki.gov.ru/card?reestrNumber=22222",
                }
            }
            fake_contract = {
                "technical_characteristics": {"Торговое наименование": "Тест"},
                "delivery_terms": {
                    "Общее количество товара": 10,
                    "Количество товара по I этапу": 10,
                    "Срок поставки по I этапу": date(2027, 5, 1),
                },
                "funding_terms": {},
                "contract_terms": {"Цена контракта": 100},
            }

            with (
                mock.patch.object(
                    contract_eis,
                    "find_contract_urls_by_notice_number",
                    return_value=[card_a["eis"]["URL страницы"], card_b["eis"]["URL страницы"]],
                ),
                mock.patch.object(
                    contract_eis,
                    "parse_eis_page",
                    side_effect=lambda url, **kw: dict(card_b) if "22222" in url else dict(card_a),
                ),
                mock.patch.object(
                    main_file_kontract,
                    "parse_document_pair",
                    return_value=({"ppiop": {}}, fake_contract),
                ),
                contextlib.redirect_stdout(io.StringIO()),
            ):
                res = main_file_kontract.process_notice(
                    notice, [target], journal, files_dir=folder, execution_sheet=exec_ws, write_enabled=True
                )

            self.assertEqual(res.status, "processed")
            self.assertEqual(pub[f"{col_supplier}2"].value, "Поставщик Б")

            # Unresolved conflict (no matching identifiers) stops automatic merging
            pub[f"{col_supplier}2"] = ""
            pub[f"{col_contract_num}2"] = ""
            pub[f"{col_registry}2"] = ""
            doc_no_num = Document()
            doc_no_num.add_paragraph(f"Государственный контракт по извещению {notice}")
            doc_no_num.save(contract_path)
            document_search.read_docx_text.cache_clear()
            with (
                mock.patch.object(
                    contract_eis,
                    "find_contract_urls_by_notice_number",
                    return_value=[card_a["eis"]["URL страницы"], card_b["eis"]["URL страницы"]],
                ),
                mock.patch.object(
                    contract_eis,
                    "parse_eis_page",
                    side_effect=lambda url, **kw: dict(card_b) if "22222" in url else dict(card_a),
                ),
                mock.patch.object(
                    main_file_kontract,
                    "parse_document_pair",
                    return_value=({"ppiop": {}}, fake_contract),
                ),
                contextlib.redirect_stdout(io.StringIO()),
            ):
                res_conflict = main_file_kontract.process_notice(
                    notice, [target], journal, files_dir=folder, execution_sheet=exec_ws, write_enabled=True
                )
            self.assertEqual(res_conflict.status, "eis_error")
            self.assertEqual(pub[f"{col_supplier}2"].value, "")

    def test_followup_12_2026_template_5_and_6_stages_keep_full_total(self):
        tpl_wb = load_workbook(ROOT_DIR / "templates" / "zakupki_template.xlsx")
        ws26 = tpl_wb["2026 год"]

        for count in (5, 6):
            stage_keys = ("I этапу", "II этапу", "III этапу", "IV этапу", "V этапу", "VI этапу")[:count]
            data = {"Общее количество товара": count, "Цена контракта": count * 100}
            for idx, suffix in enumerate(stage_keys, start=1):
                data[f"Количество товара по {suffix}"] = 1
                data[f"Срок поставки по {suffix}"] = date(2026, idx + 1, 1)

            year_data = main_file_kontract.build_year_publication_data(data, 2026, sheet=ws26)
            self.assertEqual(year_data["_stage_overflow_quantity"], count - 4)
            for col in ("AQ", "AR", "AS", "AT"):
                ws26[f"{col}2"] = 1
            calc = excel_tools.build_price_calculation_values(ws26, year_data, row=2)
            ws26["AP2"] = calc["AP"]
            self.assertEqual(ws26["AP2"].value, f"=SUM(AQ2:AT2)+{count - 4}")
            self.assertEqual(excel_tools.calculate_cell_formula(ws26["AP2"]), count)

    def test_followup_16_external_sheet_copied_or_stale_cache_flagged(self):
        # Case A: 'Справочник' exists in source workbook -> copied and live formula preserved
        src_wb = Workbook()
        ws = src_wb.active
        ws.title = "2027 год"
        ws["A1"], ws["B1"] = "Кол-во", "Сумма"
        ws["A3"], ws["B3"] = 20, "=A3*'Справочник'!$A$1"
        ref_ws = src_wb.create_sheet("Справочник")
        ref_ws["A1"] = 12

        out_wb = Workbook()
        out_ws = public_sync.copy_selected_rows_sheet(ws, out_wb, "2027 год", [3])
        self.assertIn("Справочник", out_wb.sheetnames)
        self.assertEqual(out_ws["B2"].value, "=A2*'Справочник'!$A$1")
        self.assertEqual(out_wb["Справочник"]["A1"].value, 12)

        # Case B: external sheet missing + stale cache (A3 changed 10 -> 20, cache 120) -> NOT copied, flagged
        src_wb2 = Workbook()
        ws2 = src_wb2.active
        ws2.title = "2027 год"
        ws2["A1"], ws2["B1"] = "Кол-во", "Сумма"
        ws2["A3"], ws2["B3"] = 20, "=A3*'Справочник'!$A$1"

        val_wb2 = Workbook()
        val_ws2 = val_wb2.active
        val_ws2.title = "2027 год"
        val_ws2["A1"], val_ws2["B1"] = "Кол-во", "Сумма"
        val_ws2["A3"], val_ws2["B3"] = 10, 120

        out_wb2 = Workbook()
        warnings = []
        out_ws2 = public_sync.copy_selected_rows_sheet(
            ws2, out_wb2, "2027 год", [3], source_values_sheet=val_ws2, warnings=warnings
        )
        self.assertIsNone(out_ws2["B2"].value)
        self.assertIsNotNone(out_ws2["B2"].comment)
        self.assertTrue(any("устарел" in w for w in warnings), warnings)

    def test_followup_17_financing_per_source_subtotals_summed_when_no_grand_total(self):
        html = """
        <table>
          <tr><th>Источник</th><th>На 2026 год</th><th>На 2027 год</th><th>Всего</th></tr>
          <tr><td>Итого по источнику А</td><td>60</td><td>40</td><td>100</td></tr>
          <tr><td>Итого по источнику Б</td><td>100</td><td>100</td><td>200</td></tr>
        </table>
        """
        res = zakupki_eis.parse_financing(BeautifulSoup(html, "html.parser"))
        self.assertEqual(res["X"], 160)
        self.assertEqual(res["Y"], 140)

    def test_followup_18_two_spec_tables_with_different_prices_order_independent(self):
        def make_two_tables(p1, p2):
            doc = Document()
            for p in (p1, p2):
                t = doc.add_table(rows=4, cols=2)
                t.rows[0].cells[0].text = "Наименование"
                t.rows[0].cells[1].text = "Цена за единицу измерения Товара, в том числе"
                t.rows[1].cells[1].text = "итого, руб."
                t.rows[3].cells[0].text = "Товар"
                t.rows[3].cells[1].text = str(p)
            return doc

        self.assertIsNone(zakupki_word.parse_contract_unit_price(make_two_tables(10, 20)))
        self.assertIsNone(zakupki_word.parse_contract_unit_price(make_two_tables(20, 10)))
        self.assertEqual(zakupki_word.parse_contract_unit_price(make_two_tables(10, 10)), 10)

    def test_followup_22_npa_kbk_conflict_emits_visible_purchase_warning(self):
        word_data = zakupki_word.WordPurchaseData(
            path=Path("test.docx"),
            stages=[zakupki_word.DeliveryStage(stage="I", delivery_date=date(2027, 6, 1), quantity=10)],
            delivery_stage_years=[2027],
            delivery_stage_count=1,
        )
        data = {
            "_sheet_year": 2027,
            "_selected_stages": word_data.stages,
            "P": "1512 туб",
            "AH": "05609020141892005244",
        }
        warnings = main_file_zakupki.check_purchase_warnings(data, word_data)
        self.assertTrue(any("конфликт НПА" in w and "2005" in w for w in warnings), warnings)

    def test_followup_23_weekly_report_warning_includes_sheet_and_row_of_uncached_formula(self):
        with tempfile.TemporaryDirectory() as tmp:
            tmp_path = Path(tmp)
            input_dir = tmp_path / "input"
            output_dir = tmp_path / "output"
            input_dir.mkdir()
            output_dir.mkdir()

            tpl = load_workbook(ROOT_DIR / "templates" / "weekly_report_template.xlsx")
            src_wb = Workbook()
            ws = src_wb.active
            ws.title = "2026 год"
            headers = [tpl["2026"].cell(1, c).value for c in range(1, tpl["2026"].max_column + 1)]
            for idx, h in enumerate(headers, start=1):
                ws.cell(1, idx, value=h)
            ws.cell(2, 1, value="2026")
            ws.cell(2, 2, value="IKZ-OK")
            ws.cell(2, 3, value="0873400003926000001")
            ws.cell(2, 6, value="545")
            # Row 3: only IKZ cell is an uncached formula
            ws.cell(3, 2, value="=UNCACHED_IKZ()")
            src_wb.save(input_dir / "pub.xlsx")

            with contextlib.redirect_stdout(io.StringIO()):
                res = main_file_report.main(input_dir=input_dir, output_dir=output_dir, report_date=date(2026, 12, 3))

            self.assertEqual(res.uncached_formula_count, 1)
            self.assertTrue(
                any("2026 год" in w and "3" in w and "пропущена" in w for w in res.warnings),
                res.warnings,
            )

    def test_followup_25_second_manager_preserves_first_managers_25h_queued_job(self):
        with tempfile.TemporaryDirectory() as tmp:
            manager1 = web_server.JobManager(runs_dir=tmp, start_worker=False)
            job1 = manager1.create_job("zakupki", [("a.docx", b"abc")])
            old_ts = time.time() - 25 * 3600
            os.utime(job1.input_dir.parent, (old_ts, old_ts))

            # Second independent JobManager sharing the same runs/ directory starts and runs cleanup
            manager2 = web_server.JobManager(runs_dir=tmp, start_worker=False)
            manager2.cleanup_old_runs()

            self.assertTrue(job1.input_dir.exists())
            self.assertTrue((job1.input_dir / "a.docx").exists())

    def test_followup_29_cli_finds_contract_inside_nested_zip(self):
        notice = "0873400003926000888"
        with tempfile.TemporaryDirectory() as tmp:
            tmp_path = Path(tmp)
            docx_path = tmp_path / f"{notice}_contract.docx"
            doc = Document()
            doc.add_paragraph(f"Государственный контракт № 99 по извещению {notice}")
            doc.save(docx_path)

            inner_buf = io.BytesIO()
            with zipfile.ZipFile(inner_buf, "w") as inner_zip:
                inner_zip.write(docx_path, arcname=f"{notice}_contract.docx")

            zip_dir = tmp_path / "cli_input"
            zip_dir.mkdir()
            with zipfile.ZipFile(zip_dir / "bundle.zip", "w") as outer_zip:
                outer_zip.writestr("contract.zip", inner_buf.getvalue())

            pair = document_search.find_document_pair(notice, zip_dir, allow_missing_protocol=True)
            self.assertIsNotNone(pair)
            self.assertIsNone(pair[0])
            self.assertEqual(pair[1].name, f"{notice}_contract.docx")

    def test_followup_30_cli_distinguishes_full_partial_and_error_exit_codes(self):
        import main as root_main

        with tempfile.TemporaryDirectory() as tmp:
            excel_path = Path(tmp) / "ok.xlsx"
            excel_path.write_bytes(b"fake")

            full_ok = main_file_zakupki.ZakupkiRunResult(output_excel_path=excel_path, processed_count=2, errors_count=0)
            partial_ok = main_file_zakupki.ZakupkiRunResult(output_excel_path=excel_path, processed_count=1, errors_count=1)
            total_err = main_file_zakupki.ZakupkiRunResult(output_excel_path=None, processed_count=0, errors_count=2)

            self.assertEqual(root_main.get_cli_exit_code(full_ok), 0)
            self.assertEqual(root_main.get_cli_exit_code(partial_ok), 3)
            self.assertEqual(root_main.get_cli_exit_code(total_err), 1)
            self.assertEqual(root_main.get_cli_exit_code(None), 1)

            # Same for contracts RunMainResult
            c_ok = main_file_kontract.RunMainResult(output_excel_path=excel_path, errors_count=0)
            c_partial = main_file_kontract.RunMainResult(output_excel_path=excel_path, errors_count=1)
            c_err = main_file_kontract.RunMainResult(output_excel_path=None, errors_count=1)
            self.assertEqual(root_main.get_cli_exit_code(c_ok), 0)
            self.assertEqual(root_main.get_cli_exit_code(c_partial), 3)
            self.assertEqual(root_main.get_cli_exit_code(c_err), 1)

    # ---- Final 2 P1 checks from 44900f0 re-review ----

    def test_final_p1_single_eis_card_verifies_match_conflict_and_missing(self):
        card_18 = {
            "eis": {
                "Номер контракта": "18",
                "Номер реестровой записи контракта": "11111",
                "Поставщик": "ООО Чужой",
                "URL страницы": "https://zakupki.gov.ru/card?reestrNumber=11111",
            }
        }
        card_empty = {
            "eis": {
                "Номер контракта": None,
                "Номер реестровой записи контракта": "Не найдено",
                "Поставщик": "ООО Новый",
                "URL страницы": "https://zakupki.gov.ru/card",
            }
        }

        # 1. Explicit contradiction on single card -> raises ValueError
        with (
            mock.patch.object(contract_eis, "find_contract_urls_by_notice_number", return_value=["url_1"]),
            mock.patch.object(contract_eis, "parse_eis_page", return_value=dict(card_18)),
        ):
            with self.assertRaises(ValueError) as ctx:
                contract_eis.parse_eis_by_notice_number(
                    "0873400003926000111",
                    expected_contract_number="17",
                    expected_registry_number="22222",
                )
        self.assertIn("расходятся", str(ctx.exception))

        # 2. Exact match on single card -> succeeds
        with (
            mock.patch.object(contract_eis, "find_contract_urls_by_notice_number", return_value=["url_1"]),
            mock.patch.object(contract_eis, "parse_eis_page", return_value=dict(card_18)),
        ):
            ok = contract_eis.parse_eis_by_notice_number(
                "0873400003926000111",
                expected_contract_number="18",
                expected_registry_number="11111",
            )
        self.assertEqual(ok["eis"]["Номер контракта"], "18")

        # 3. Missing expected identifiers OR missing card identifiers -> succeeds
        with (
            mock.patch.object(contract_eis, "find_contract_urls_by_notice_number", return_value=["url_1"]),
            mock.patch.object(contract_eis, "parse_eis_page", return_value=dict(card_18)),
        ):
            ok_no_expected = contract_eis.parse_eis_by_notice_number("0873400003926000111")
        self.assertEqual(ok_no_expected["eis"]["Номер контракта"], "18")

        with (
            mock.patch.object(contract_eis, "find_contract_urls_by_notice_number", return_value=["url_1"]),
            mock.patch.object(contract_eis, "parse_eis_page", return_value=dict(card_empty)),
        ):
            ok_empty_card = contract_eis.parse_eis_by_notice_number(
                "0873400003926000111",
                expected_contract_number="17",
                expected_registry_number="22222",
            )
        self.assertEqual(ok_empty_card["eis"]["Поставщик"], "ООО Новый")

    def test_final_p1_cross_sheet_formula_preserves_lookup_sheet_row_after_filtering(self):
        with tempfile.TemporaryDirectory() as tmp:
            out_path = Path(tmp) / "filtered.xlsx"
            src_wb = Workbook()
            pub = src_wb.active
            pub.title = "2027 год"
            pub["A1"], pub["B1"] = "Кол-во", "Сумма"
            pub["A2"], pub["B2"] = 5, "=A2*'Тарифы'!B2"
            pub["A3"], pub["B3"] = 10, "=A3*'Тарифы'!B3"

            tariffs = src_wb.create_sheet("Тарифы")
            tariffs["A1"], tariffs["B1"] = "Код", "Тариф"
            tariffs["A2"], tariffs["B2"] = "T1", 7
            tariffs["A3"], tariffs["B3"] = "T2", 12

            out_wb = Workbook()
            out_ws = public_sync.copy_selected_rows_sheet(pub, out_wb, "2027 год", [3])
            out_wb.save(out_path)

            reloaded = load_workbook(out_path, data_only=False)
            self.assertEqual(reloaded["2027 год"]["A2"].value, 10)
            self.assertEqual(reloaded["2027 год"]["B2"].value, "=A2*'Тарифы'!B3")
            self.assertEqual(reloaded["Тарифы"]["B2"].value, 7)
            self.assertEqual(reloaded["Тарифы"]["B3"].value, 12)


if __name__ == "__main__":
    unittest.main()
