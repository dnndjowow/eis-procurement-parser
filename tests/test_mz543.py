from datetime import date
from pathlib import Path
import sys
import tempfile
import unittest
import xml.etree.ElementTree as ET
import zipfile

from openpyxl import Workbook


ROOT_DIR = Path(__file__).resolve().parents[1]
KONTRACTS_DIR = ROOT_DIR / "script_kontracts"
if str(KONTRACTS_DIR) not in sys.path:
    sys.path.insert(0, str(KONTRACTS_DIR))

from excel_layout import MZ543_SHEET_NAME
from excel_tools import save_workbook_atomically
import mz543_report
from settings import FULL_CONTRACT_PRICE_FIELD


class Mz543ReportTests(unittest.TestCase):
    def test_classify_mz543_program_variants_and_zk(self):
        self.assertEqual(
            mz543_report.classify_mz543_program("545"),
            ("545", "ПП РФ №545", False),
        )
        self.assertEqual(
            mz543_report.classify_mz543_program("1416 зк"),
            ("1416", "ПП РФ №1416 ЗК", True),
        )
        self.assertEqual(
            mz543_report.classify_mz543_program(
                "1416",
                eis_url="https://zakupki.gov.ru/epz/order/notice/zk20/view/common-info.html?regNumber=1",
            ),
            ("1416", "ПП РФ №1416 ЗК", True),
        )
        self.assertEqual(
            mz543_report.classify_mz543_program("916"),
            ("916_1688", "ПП РФ №916", False),
        )
        self.assertEqual(
            mz543_report.classify_mz543_program("1688"),
            ("916_1688", "ПП РФ №1688", False),
        )
        self.assertEqual(
            mz543_report.classify_mz543_program("1512 вич"),
            ("1512_vich", "ПП РФ №1512 ВИЧ, гепатит В,С", False),
        )
        self.assertEqual(
            mz543_report.classify_mz543_program("1512 вич зк"),
            ("1512_vich", "ПП РФ №1512 ВИЧ, гепатит В,С ЗК", True),
        )
        self.assertEqual(
            mz543_report.classify_mz543_program("1512 туб"),
            ("1512_tub", "ПП РФ №1512 ТУБ", False),
        )
        self.assertEqual(
            mz543_report.classify_mz543_program("1512 туб зк"),
            ("1512_tub", "ПП РФ №1512 ТУБ ЗК", True),
        )
        self.assertEqual(
            mz543_report.classify_mz543_program("ФКУ"),
            ("fku", "ФКУ", False),
        )
        self.assertEqual(
            mz543_report.classify_mz543_program("9999"),
            ("other", "9999", False),
        )

    def test_resolve_reporting_week_friday_to_thursday(self):
        # Matches real examples:
        self.assertEqual(
            mz543_report.resolve_reporting_week([date(2026, 11, 24), date(2026, 11, 25)]),
            (date(2026, 11, 20), date(2026, 11, 26)),
        )
        self.assertEqual(
            mz543_report.resolve_reporting_week([date(2026, 11, 13), date(2026, 11, 19)]),
            (date(2026, 11, 13), date(2026, 11, 19)),
        )
        self.assertEqual(
            mz543_report.resolve_reporting_week([date(2026, 10, 30), date(2026, 11, 5)]),
            (date(2026, 10, 30), date(2026, 11, 5)),
        )
        # Fallback to today when no contract dates
        self.assertEqual(
            mz543_report.resolve_reporting_week([], today=date(2026, 11, 27)),
            (date(2026, 11, 27), date(2026, 12, 3)),
        )

    def test_build_entry_uses_full_contract_price_and_stage_dates(self):
        wb = Workbook()
        ws = wb.active
        ws.title = "2027 год"
        ws["A1"] = mz543_report.NPA_HEADER
        ws["B1"] = mz543_report.MNN_HEADER
        ws["C1"] = mz543_report.UNIT_HEADER
        ws["A2"] = "1416 зк"
        ws["B2"] = "Этанерцепт, раствор для подкожного введения, 25 мг/мл"
        ws["C2"] = "мг"

        data = {
            "Номер контракта": "0873400003926001019-0001",
            "Дата заключения контракта": "24.11.2026",
            "Единица измерения": "мг",
            "Общее количество товара": "24 400",
            "Цена контракта": "1 000 000,00",
            FULL_CONTRACT_PRICE_FIELD: "2 187 460,50",
            "Срок поставки по I этапу": "20.01.2027",
            "Срок поставки по II этапу": "15.06.2027",
        }
        entry = mz543_report.build_mz543_entry(ws, 2, data)
        self.assertEqual(entry.program_key, "1416")
        self.assertEqual(entry.program_label, "ПП РФ №1416 ЗК")
        self.assertTrue(entry.is_zk)
        self.assertEqual(entry.contract_number, "0873400003926001019-0001")
        self.assertEqual(entry.contract_date, date(2026, 11, 24))
        self.assertEqual(entry.mnn, "Этанерцепт, раствор для подкожного введения, 25 мг/мл")
        self.assertEqual(entry.unit, "мг")
        self.assertEqual(entry.quantity, 24400)
        self.assertEqual(entry.price, 2187460.5)
        self.assertEqual(entry.stage_dates, [date(2027, 1, 20), date(2027, 6, 15)])

    def test_write_mz543_report_layout_formulas_and_clean_xml(self):
        wb = Workbook()
        wb.active.title = "Журнал регистр"

        entries = [
            mz543_report.Mz543Entry(
                program_key="1416",
                program_label="ПП РФ №1416 ЗК",
                is_zk=True,
                contract_number="0873400003926001006-0001",
                contract_date=date(2026, 11, 23),
                mnn="Эптаког альфа, 1,2 мг",
                unit="мг",
                quantity=57.6,
                price=820088.64,
                stage_dates=[date(2027, 6, 1)],
            ),
            mz543_report.Mz543Entry(
                program_key="1416",
                program_label="ПП РФ №1416",
                is_zk=False,
                contract_number="0873400003926000906-0001",
                contract_date=date(2026, 11, 20),
                mnn="Антиингибиторный коагулянтный комплекс, 500 ЕД",
                unit="ЕД",
                quantity=409000,
                price=21296630,
                stage_dates=[date(2027, 3, 1), date(2027, 7, 1)],
            ),
            mz543_report.Mz543Entry(
                program_key="545",
                program_label="ПП РФ №545",
                is_zk=False,
                contract_number="0873400003926000925_358372",
                contract_date=date(2026, 11, 24),
                mnn="Одевиксибат, капсулы, 200 мкг",
                unit="штука",
                quantity=4440,
                price=35460015.6,
                stage_dates=[date(2027, 1, 11)],
            ),
        ]

        res = mz543_report.write_mz543_report(wb, entries)
        self.assertEqual(res.sheet_name, MZ543_SHEET_NAME)
        self.assertEqual(res.entries_count, 3)
        self.assertEqual((res.week_start, res.week_end), (date(2026, 11, 20), date(2026, 11, 26)))
        self.assertIn(MZ543_SHEET_NAME, wb.sheetnames)

        ws = wb[MZ543_SHEET_NAME]
        self.assertIn("с 20.11.2026 по 26.11.2026", ws["A1"].value)
        self.assertEqual(ws["H1"].value, "Срок поставки")
        self.assertEqual(ws["A2"].value, "Наименование программы")
        self.assertEqual(ws["P2"].value, "IX эт")

        # Section 545: row 3 data, row 4 ИТОГО
        self.assertEqual(ws["A3"].value, "ПП РФ №545")
        self.assertEqual(ws["G3"].value, 35460015.6)
        self.assertEqual(ws["A4"].value, "ИТОГО: ПП РФ 545")
        self.assertEqual(ws["G4"].value, "=SUM(G3:G3)")

        # Section 1416: regular (row 5) before ЗК (row 6), subtotal on row 7
        self.assertEqual(ws["A5"].value, "ПП РФ №1416")
        self.assertEqual(ws["A6"].value, "ПП РФ №1416 ЗК")
        self.assertEqual(ws["H5"].value, date(2027, 3, 1))
        self.assertEqual(ws["I5"].value, date(2027, 7, 1))
        self.assertEqual(ws["A7"].value, "ИТОГО: ПП РФ №1416")
        self.assertEqual(ws["G7"].value, "=SUM(G5:G6)")

        # Grand total at bottom sums all 6 section subtotals
        grand_row = ws.max_row
        self.assertEqual(ws[f"A{grand_row}"].value, "ИТОГО:")
        self.assertEqual(ws[f"G{grand_row}"].value, "=G4+G7+G9+G11+G13+G15")

        # Verify saved XML has clean styles & no orphan pane selections
        with tempfile.TemporaryDirectory() as tmp_dir:
            out_path = Path(tmp_dir) / "mz543_test.xlsx"
            save_workbook_atomically(wb, out_path)
            ns = {"s": "http://schemas.openxmlformats.org/spreadsheetml/2006/main"}
            with zipfile.ZipFile(out_path) as zf:
                styles_root = ET.fromstring(zf.read("xl/styles.xml"))
                n_style_xfs = len(styles_root.find("s:cellStyleXfs", ns))
                for xf in styles_root.find("s:cellXfs", ns):
                    if "xfId" in xf.attrib:
                        self.assertLess(int(xf.attrib["xfId"]), n_style_xfs)
                sheet_root = ET.fromstring(zf.read("xl/worksheets/sheet2.xml"))
                for sv in sheet_root.findall(".//s:sheetView", ns):
                    self.assertIsNone(sv.find("s:pane", ns))
                    for sel in sv.findall("s:selection", ns):
                        self.assertNotIn("pane", sel.attrib)


if __name__ == "__main__":
    unittest.main()
