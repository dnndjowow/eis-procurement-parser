from datetime import date
from pathlib import Path
import tempfile
import unittest
from unittest import mock

from bs4 import BeautifulSoup
from docx import Document
from openpyxl import Workbook
import requests

from script_zakupki import common as zakupki_common
from script_zakupki import eis_client as zakupki_eis
from script_zakupki import excel_writer as zakupki_excel
from script_zakupki import main_file_zakupki, word_parser


class FakeResponse:
    def __init__(self, status_code=200, text="", url=""):
        self.status_code = status_code
        self.text = text
        self.url = url
        self.encoding = "utf-8"

    def raise_for_status(self):
        if self.status_code >= 400:
            raise requests.exceptions.HTTPError(
                f"HTTP {self.status_code}",
                response=self,
            )


class ZakupkiCommonTests(unittest.TestCase):
    def test_parse_all_dates_preserves_textual_order_for_mixed_formats(self):
        text = "не ранее 1 марта 2026 года и не позднее 15.03.2026, повторно 20 апреля 2026"
        self.assertEqual(
            zakupki_common.parse_all_dates(text),
            [date(2026, 3, 1), date(2026, 3, 15), date(2026, 4, 20)],
        )

    def test_parse_number_supports_dot_thousands_and_decimals(self):
        self.assertEqual(zakupki_common.parse_number("1.234.567,89"), 1234567.89)
        self.assertEqual(zakupki_common.parse_number("1.234,50"), 1234.5)
        self.assertEqual(zakupki_common.parse_number("1.234.567"), 1234567)
        self.assertEqual(zakupki_common.parse_number("1 234 567,89"), 1234567.89)
        self.assertEqual(zakupki_common.parse_number("0.125"), 0.125)
        self.assertEqual(zakupki_common.parse_number("0,125"), 0.125)


class ZakupkiEisClientTests(unittest.TestCase):
    def test_fetch_purchase_data_falls_back_from_ea20_to_zk20_and_uses_real_url(self):
        notice = "0873400003926001234"
        zk_url = f"{zakupki_eis.BASE_URL}/epz/order/notice/zk20/view/common-info.html?regNumber={notice}"
        html = """
        <html><body>
            <section>
                <span class="section__title">Наименование объекта закупки</span>
                <span class="section__info">Поставка лекарственного препарата Инсулин в рамках № 2505</span>
            </section>
            <section>
                <span class="section__title">Начальная (максимальная) цена контракта</span>
                <span class="section__info">1 200 000,00</span>
            </section>
        </body></html>
        """

        def fake_fetch(url, attempts=None):
            if "/ea20/" in url:
                FakeResponse(status_code=404, url=url).raise_for_status()
            return FakeResponse(status_code=200, text=html, url=zk_url)

        with mock.patch.object(zakupki_eis, "fetch_response", side_effect=fake_fetch):
            data = zakupki_eis.fetch_purchase_data(notice)

        self.assertEqual(data["D"], notice)
        self.assertEqual(data["R"], zk_url)
        self.assertEqual(data["V"], "Инсулин")
        self.assertEqual(data["P"], "2505 зк")
        self.assertEqual(data["W"], 1200000)

    def test_fetch_response_does_not_retry_on_404_but_retries_on_503(self):
        fake_session = mock.Mock()
        fake_session.get.return_value = FakeResponse(status_code=404, url="https://example.test/404")

        with (
            mock.patch.object(zakupki_eis, "get_eis_session", return_value=fake_session),
            mock.patch.object(zakupki_eis.time, "sleep") as sleep_mock,
        ):
            with self.assertRaises(requests.exceptions.HTTPError):
                zakupki_eis.fetch_response("https://example.test/404", attempts=3)

        self.assertEqual(fake_session.get.call_count, 1)
        sleep_mock.assert_not_called()

        fake_session.reset_mock()
        fake_session.get.side_effect = [
            FakeResponse(status_code=503, url="https://example.test/503"),
            FakeResponse(status_code=200, text="ok", url="https://example.test/503"),
        ]
        with (
            mock.patch.object(zakupki_eis, "get_eis_session", return_value=fake_session),
            mock.patch.object(zakupki_eis.time, "sleep") as sleep_mock,
        ):
            response = zakupki_eis.fetch_response("https://example.test/503", attempts=3)

        self.assertEqual(response.status_code, 200)
        self.assertEqual(fake_session.get.call_count, 2)
        sleep_mock.assert_called_once()

    def test_fetch_response_rate_limit_pauses_every_20_requests(self):
        fake_session = mock.Mock()
        fake_session.get.return_value = FakeResponse(status_code=200, text="ok", url="https://example.test/ok")
        zakupki_eis.reset_eis_rate_limit()

        with (
            mock.patch.object(zakupki_eis, "get_eis_session", return_value=fake_session),
            mock.patch.object(zakupki_eis.time, "sleep") as sleep_mock,
        ):
            for _ in range(41):
                zakupki_eis.fetch_response("https://example.test/ok", attempts=1)

        zakupki_eis.reset_eis_rate_limit()
        self.assertEqual(fake_session.get.call_count, 41)
        self.assertEqual(sleep_mock.call_args_list, [mock.call(3), mock.call(3)])

    def test_extract_notices_from_search_html_prefers_entry_blocks(self):
        html = """
        <html><body>
            <div class="sidebar-banner">Связанное извещение 0873400003926009999</div>
            <div class="search-registry-entry-block">
                <a href="/epz/order/notice/ea20/view/common-info.html?regNumber=0873400003926001111">Извещение</a>
            </div>
        </body></html>
        """
        self.assertEqual(
            zakupki_eis.extract_notices_from_search_html(html),
            ["0873400003926001111"],
        )

    def test_parse_normative_act_skips_44fz_and_preserves_valid_suffixes(self):
        self.assertEqual(
            zakupki_eis.parse_normative_act(
                "Поставка по № 44-ФЗ в рамках постановления Правительства РФ от 28.12.2021 № 2505 от 01.01.2022"
            ),
            "2505",
        )
        self.assertEqual(
            zakupki_eis.parse_normative_act("В рамках распоряжения № 3053-р от 12.10.2019"),
            "3053-р",
        )
        self.assertEqual(
            zakupki_eis.parse_normative_act("Закупка № 1012 туб в рамках программы"),
            "1012 туб",
        )
        self.assertEqual(
            zakupki_eis.parse_normative_act("Закупка № 1012 ВИЧ от 01.01.2025"),
            "1012 ВИЧ",
        )

    def test_enrich_normative_act_1512_tub_vich_and_zk(self):
        self.assertEqual(
            zakupki_eis.enrich_normative_act("1512", kbk_values=("05609010141892007244",), is_quotation=False),
            "1512 туб",
        )
        self.assertEqual(
            zakupki_eis.enrich_normative_act("1512", kbk_values=("05609010141892007244",), is_quotation=True),
            "1512 туб зк",
        )
        self.assertEqual(
            zakupki_eis.enrich_normative_act("1512", kbk_values=("05609020141892005244",), is_quotation=False),
            "1512 вич",
        )
        self.assertEqual(
            zakupki_eis.enrich_normative_act("1512", kbk_values=("05609020141892005244",), is_quotation=True),
            "1512 вич зк",
        )
        self.assertEqual(
            zakupki_eis.enrich_normative_act("2505", kbk_values=("05609010141892007244",), is_quotation=True),
            "2505 зк",
        )

    def test_parse_kbk_preserves_multiple_kbks_and_flags_unknown(self):
        html = """
        <table>
            <tr><th>КБК</th><th>На 2026 год</th></tr>
            <tr><td>05609010141892007244</td><td>100 000</td></tr>
            <tr><td>05609020141892034244</td><td>200 000</td></tr>
            <tr><td>05609020130592096244</td><td>50 000</td></tr>
            <tr><td>99999999999999999999</td><td>10 000</td></tr>
            <tr><td>Итого</td><td>360 000</td></tr>
        </table>
        """
        soup = BeautifulSoup(html, "html.parser")
        result = zakupki_eis.parse_kbk(soup)
        self.assertEqual(
            result["AH"],
            "05609010141892007244\n05609020141892034244\n99999999999999999999",
        )
        self.assertEqual(result["AI"], "05609020130592096244")
        self.assertEqual(result["_unknown_kbks"], ["99999999999999999999"])

    def test_parse_medicine_table_returns_only_okpd2(self):
        html = """
        <table>
            <tr><th>Код позиции</th><th>Цена за ед.</th></tr>
            <tr><td>21.20.10.239-000001</td><td>150,00</td></tr>
        </table>
        """
        soup = BeautifulSoup(html, "html.parser")
        result = zakupki_eis.parse_medicine_table(soup)
        self.assertEqual(result, {"AJ": "21.20.10.239"})


class ZakupkiWordParserTests(unittest.TestCase):
    def test_parse_stage_quantity_ignores_footnote_parentheses(self):
        self.assertEqual(word_parser.parse_stage_quantity("500 (сноска 1)"), 500)
        self.assertEqual(word_parser.parse_stage_quantity("1 000 (прил. 2)"), 1000)
        self.assertEqual(word_parser.parse_stage_quantity("2 500 (п. 3.1)"), 2500)
        self.assertEqual(word_parser.parse_stage_quantity("100 000 (50 000 уп.)"), 50000)
        self.assertEqual(word_parser.parse_stage_quantity("100 (50)"), 50)

    def test_strip_quantity_footnote_preserves_three_decimal_quantities(self):
        self.assertEqual(word_parser.strip_quantity_footnote("0,125"), "0,125")
        self.assertEqual(word_parser.strip_quantity_footnote("1.250"), "1.250")
        self.assertEqual(word_parser.strip_quantity_footnote("977 2451"), "977 245")
        self.assertEqual(word_parser.strip_quantity_footnote("12 345,671"), "12 345,67")

    def test_parse_purchase_word_extracts_stages_budget_and_deadlines_in_single_pass(self):
        with tempfile.TemporaryDirectory() as tmp_dir:
            doc_path = Path(tmp_dir) / "sample.docx"
            doc = Document()
            doc.add_paragraph(
                "Извещение 0873400003926001555 ИКЗ 261770777824677070100100120012120244"
            )
            doc.add_paragraph(
                "Поставка лекарственного препарата Адалимумаб в рамках программы"
            )
            doc.add_paragraph("9.1. Финансирование за счет средств бюджета 2026 и 2027 годов.")
            doc.add_paragraph(
                "9.4. Предоставление документов о приемке в ЕИС: "
                "по I этапу до 20.06.2026, по II этапу до 20.06.2027."
            )
            table = doc.add_table(rows=3, cols=4)
            headers = ["Этап", "Срок поставки", "Дети", "Взрослые"]
            for idx, text in enumerate(headers):
                table.rows[0].cells[idx].text = text
            row1 = ["I этап", "не позднее 01.06.2026", "100 (сноска 1)", "200"]
            for idx, text in enumerate(row1):
                table.rows[1].cells[idx].text = text
            row2 = ["II этап", "не позднее 01.06.2027", "0", "300"]
            for idx, text in enumerate(row2):
                table.rows[2].cells[idx].text = text
            doc.save(doc_path)

            parsed = word_parser.parse_purchase_word(doc_path)

        self.assertEqual(parsed.notice_number, "0873400003926001555")
        self.assertEqual(parsed.drug_name, "Адалимумаб")
        self.assertEqual(parsed.budget_years, [2026, 2027])
        self.assertEqual(parsed.delivery_stage_count, 2)
        self.assertEqual(parsed.delivery_stage_years, [2026, 2027])
        self.assertEqual(len(parsed.stages), 2)
        self.assertEqual(parsed.stages[0].children_quantity, 100)
        self.assertEqual(parsed.stages[0].adult_quantity, 200)
        self.assertEqual(parsed.document_deadlines["I"], date(2026, 6, 20))
        self.assertEqual(parsed.document_deadlines["II"], date(2027, 6, 20))


class ZakupkiPipelineAndExcelTests(unittest.TestCase):
    def test_warnings_report_overflow_undated_stages_and_unknown_kbk(self):
        stages = [
            word_parser.DeliveryStage(stage="I", delivery_date=date(2026, 3, 1), quantity=10),
            word_parser.DeliveryStage(stage="II", delivery_date=date(2026, 4, 1), quantity=10),
            word_parser.DeliveryStage(stage="III", delivery_date=date(2026, 5, 1), quantity=10),
            word_parser.DeliveryStage(stage="IV", delivery_date=date(2026, 6, 1), quantity=10),
            word_parser.DeliveryStage(stage="V", delivery_date=date(2026, 7, 1), quantity=10),
            word_parser.DeliveryStage(stage="VI", delivery_date=None, quantity=10),
        ]
        word_data = word_parser.WordPurchaseData(
            path=Path("test.docx"),
            stages=stages,
            delivery_stage_count=len(stages),
            delivery_stage_years=[2026],
        )
        data = {
            "A": "2026",
            "B": "2026",
            "AH": "99999999999999999999",
            "_unknown_kbks": ["99999999999999999999"],
            "_sheet_year": 2026,
        }
        main_file_zakupki.add_stage_data(data, word_data, 2026)
        warnings = main_file_zakupki.check_purchase_warnings(data, word_data)

        self.assertTrue(any("пропущены этапы: V" in w for w in warnings), warnings)
        self.assertTrue(any("по VI этапу не найден срок поставки" in w for w in warnings), warnings)
        self.assertTrue(any("неизвестный КБК" in w for w in warnings), warnings)

    def test_multiyear_nmc_column_and_10_percent_security_formula_preserved(self):
        wb = Workbook()
        sheet_2026 = wb.active
        sheet_2026.title = "2026 год"
        sheet_2026["AE1"] = "Цена контракта"  # deliberately without year in AE1

        sheet_2027 = wb.create_sheet("2027 год")
        sheet_2027["AE1"] = "Цена контракта"

        data_2026 = {
            "D": "0873400003926001234",
            "B": "2026-2027",
            "W": 1000000,
            "X": 400000,
            "Y": 600000,
            "BW": 5,
            "_financing_years": [2026, 2027],
            "_sheet_year": 2026,
            "_append_row": True,
        }
        data_2027 = {
            "D": "0873400003926001234",
            "B": "2026-2027",
            "W": 1000000,
            "X": 400000,
            "Y": 600000,
            "CA": 5,
            "_financing_years": [2026, 2027],
            "_sheet_year": 2027,
            "_append_row": True,
        }

        res_2026 = zakupki_excel.write_purchase_row(sheet_2026, data_2026, apply_changes=True)
        res_2027 = zakupki_excel.write_purchase_row(sheet_2027, data_2027, apply_changes=True)

        self.assertEqual(sheet_2026[f"AB{res_2026.row}"].value, f"=X{res_2026.row}-AC{res_2026.row}")
        self.assertEqual(sheet_2027[f"AB{res_2027.row}"].value, f"=Y{res_2027.row}-AC{res_2027.row}")
        # Explicitly preserved 10% formula per user instruction
        self.assertEqual(sheet_2026[f"BX{res_2026.row}"].value, f"=(W{res_2026.row}*10)/100")
        self.assertEqual(sheet_2027[f"CB{res_2027.row}"].value, f"=(W{res_2027.row}*10)/100")

    def test_explicit_zero_for_missing_children_or_adults_quantity(self):
        # Only children -> adults must be explicit 0
        word_children_only = word_parser.WordPurchaseData(
            path=Path("children.docx"),
            stages=[word_parser.DeliveryStage(stage="I", delivery_date=date(2027, 3, 1), children_quantity=150)],
        )
        data_children = {"_sheet_year": 2027}
        main_file_zakupki.add_stage_data(data_children, word_children_only, 2027)
        self.assertEqual(data_children["AV"], 150)
        self.assertEqual(data_children["AX"], 0)

        # Only adults -> children must be explicit 0
        word_adults_only = word_parser.WordPurchaseData(
            path=Path("adults.docx"),
            stages=[word_parser.DeliveryStage(stage="I", delivery_date=date(2027, 3, 1), adult_quantity=250)],
        )
        data_adults = {"_sheet_year": 2027}
        main_file_zakupki.add_stage_data(data_adults, word_adults_only, 2027)
        self.assertEqual(data_adults["AV"], 0)
        self.assertEqual(data_adults["AX"], 250)

        # Generic quantity with children KBK only -> adults must be explicit 0
        word_generic_child = word_parser.WordPurchaseData(
            path=Path("generic_child.docx"),
            stages=[word_parser.DeliveryStage(stage="I", delivery_date=date(2027, 3, 1), quantity=300)],
        )
        data_generic_child = {"_sheet_year": 2027, "AI": "05609020130592096244"}
        main_file_zakupki.add_stage_data(data_generic_child, word_generic_child, 2027)
        self.assertEqual(data_generic_child["AV"], "=AP{row}")
        self.assertEqual(data_generic_child["AX"], 0)

    def test_prepare_workbook_clears_freeze_panes_without_orphan_pane_selections(self):
        import xml.etree.ElementTree as ET
        import zipfile
        from openpyxl.worksheet.views import Selection

        wb = Workbook()
        ws = wb.active
        ws.title = "2027 год"
        ws.freeze_panes = "B2"
        ws.views.sheetView[0].selection = [
            Selection(pane="topRight", activeCell="B1", sqref="B1"),
            Selection(pane="bottomLeft", activeCell="A2", sqref="A2"),
        ]
        main_file_zakupki.prepare_workbook_for_recalculation(wb)

        with tempfile.TemporaryDirectory() as tmp_dir:
            out_path = Path(tmp_dir) / "clean.xlsx"
            zakupki_excel.save_workbook_atomically(wb, out_path)
            with zipfile.ZipFile(out_path) as zf:
                root = ET.fromstring(zf.read("xl/worksheets/sheet1.xml"))
            ns = {"s": "http://schemas.openxmlformats.org/spreadsheetml/2006/main"}
            for sv in root.findall(".//s:sheetView", ns):
                self.assertIsNone(sv.find("s:pane", ns))
                for sel in sv.findall("s:selection", ns):
                    self.assertNotIn("pane", sel.attrib)

    def test_run_main_fails_fast_when_template_missing(self):
        with tempfile.TemporaryDirectory() as tmp_dir:
            root = Path(tmp_dir)
            input_dir = root / "input"
            output_dir = root / "output"
            input_dir.mkdir()
            output_dir.mkdir()
            (input_dir / "sample.docx").write_text("dummy", encoding="utf-8")

            with mock.patch.object(main_file_zakupki, "parse_purchase_word") as parse_mock:
                saved = main_file_zakupki.run_main(
                    input_dir=input_dir,
                    output_dir=output_dir,
                    template_path=root / "missing_template.xlsx",
                )

            self.assertIsNone(saved)
            parse_mock.assert_not_called()


if __name__ == "__main__":
    unittest.main()
