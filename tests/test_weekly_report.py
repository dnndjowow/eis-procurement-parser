import contextlib
import io
import sys
import tempfile
import unittest
from datetime import date
from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.styles import PatternFill


BASE_DIR = Path(__file__).resolve().parents[1]
if str(BASE_DIR) not in sys.path:
    sys.path.insert(0, str(BASE_DIR))

import main as unified_main
from script_weekly_report import main_file_report, report_builder, settings as weekly_settings


EXPECTED_SHEETS_16_11 = [
    "2026",
    "1416",
    "1512 вич",
    "1512 туб",
    "545",
    "916 и 1688",
    "2027",
    "545 2027",
    "1416 2027",
    "916 и 1688 2027",
    "1512 туб 2027",
    "1512 вич 2027",
    "736 и 737 мед изд",
]


class WeeklyReportTests(unittest.TestCase):
    def test_template_matches_16_11_layout_and_has_zero_data(self):
        path = weekly_settings.WEEKLY_REPORT_TEMPLATE_PATH
        self.assertTrue(path.is_file())
        wb = load_workbook(path)
        self.assertEqual(wb.sheetnames, EXPECTED_SHEETS_16_11)
        for ws in wb.worksheets:
            data_cells = sum(
                1
                for r in range(2, ws.max_row + 1)
                for c in range(1, ws.max_column + 1)
                if ws.cell(r, c).value not in (None, "")
            )
            self.assertEqual(data_cells, 0, f"Шаблонный лист {ws.title} содержит данные")

    def test_main_resolve_mode_supports_weekly_report_variants(self):
        for text in (
            "Отчёт",
            "отчет",
            "отчёта",
            "Еженедельный",
            "еженедельного отчёта",
            "недельный",
            "о",
            "е",
            "3",
            "report",
            "weekly",
        ):
            with self.subTest(text=text):
                self.assertEqual(unified_main.resolve_mode(text), "weekly_report")

    def test_classify_npa_maps_all_known_variants(self):
        cases = {
            "545": "545",
            "545 ЗК": "545",
            "545 зк": "545",
            "1416": "1416",
            "1416 ЗК": "1416",
            "1416 зк": "1416",
            "1512 ВИЧ": "1512 вич",
            "1512 вич ЗК": "1512 вич",
            "1512 туб": "1512 туб",
            "1512 туб зк": "1512 туб",
            "916": "916 и 1688",
            "916 ЗК": "916 и 1688",
            "1688": "916 и 1688",
            "9999": None,
            "": None,
            None: None,
        }
        for raw, expected in cases.items():
            with self.subTest(raw=raw):
                self.assertEqual(report_builder.classify_npa(raw), expected)

    def test_end_to_end_weekly_report_generation(self):
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            input_dir = root / "input"
            output_dir = root / "output"
            input_dir.mkdir()
            output_dir.mkdir()
            (output_dir / ".gitkeep").write_text("", encoding="utf-8")
            (output_dir / "old_file.xlsx").write_text("stale", encoding="utf-8")

            # Build synthetic source Публикация based on template headers + extra internal cols + 2028 год.
            tpl = load_workbook(weekly_settings.WEEKLY_REPORT_TEMPLATE_PATH)
            src_wb = Workbook()
            src_wb.remove(src_wb.active)

            # 2026 год
            ws26 = src_wb.create_sheet("2026 год")
            headers26 = [tpl["2026"].cell(1, c).value for c in range(1, tpl["2026"].max_column + 1)]
            # Add an extra internal column at col 1 to verify header-based mapping works regardless of shift.
            ws26.cell(1, 1, value="Бюджет")
            for idx, h in enumerate(headers26, start=2):
                ws26.cell(1, idx, value=h)

            rows26 = [
                ("2026", "IKZ-1", "0873400003926000001", "1416", 1000.0, "исполнен"),
                ("2026", "IKZ-2", "0873400003926000002", "1512 ВИЧ ЗК", 2000.0, "не состоялся"),
                ("2026", "IKZ-3", "0873400003926000003", "1512 туб", 3000.0, "в стадии исполнения"),
                ("2026", "IKZ-4", "0873400003926000004", "545 ЗК", 4000.0, "исполнен"),
                ("2026", "IKZ-5", "0873400003926000005", "1688", 5000.0, "отменён"),
                ("2026", "IKZ-6", "0873400003926000006", "916", 6000.0, None),
            ]
            yellow = PatternFill(fill_type="solid", fgColor="FFFF00")
            for r_idx, (period, ikz, notice, npa, nmck, status) in enumerate(rows26, start=2):
                ws26.cell(r_idx, 1, value="2026")
                ws26.cell(r_idx, 2, value=period).fill = yellow
                ws26.cell(r_idx, 3, value=ikz)
                ws26.cell(r_idx, 4, value=notice)
                ws26.cell(r_idx, 7, value=npa)
                ws26.cell(r_idx, 14, value=nmck)
                ws26.cell(r_idx, len(headers26) + 1, value=status)

            # Add blank trailing row with only non-core zero (must be skipped).
            ws26.cell(20, 15, value=0)

            # 2027 год
            ws27 = src_wb.create_sheet("2027 год")
            headers27 = [tpl["2027"].cell(1, c).value for c in range(1, tpl["2027"].max_column + 1)]
            for idx, h in enumerate(headers27, start=1):
                ws27.cell(1, idx, value=h)
            ws27.cell(2, 1, value="2027")
            ws27.cell(2, 2, value="IKZ-27-1")
            ws27.cell(2, 3, value="0873400003926000101")
            ws27.cell(2, 6, value="545")
            ws27.cell(3, 1, value="2027")
            ws27.cell(3, 2, value="IKZ-27-2")
            ws27.cell(3, 3, value="0873400003926000102")
            ws27.cell(3, 6, value="916 зк")

            # 2028 год (must NOT appear in weekly report per spec)
            ws28 = src_wb.create_sheet("2028 год")
            ws28.cell(1, 1, value="Период поставок по годам")
            ws28.cell(2, 1, value="2028")

            # 736 и 737 мед изд (red fill must be preserved)
            ws_med = src_wb.create_sheet("736 и 737 мед изд")
            headers_med = [tpl["736 и 737 мед изд"].cell(1, c).value for c in range(1, tpl["736 и 737 мед изд"].max_column + 1)]
            for idx, h in enumerate(headers_med, start=1):
                ws_med.cell(1, idx, value=h)
            red = PatternFill(fill_type="solid", fgColor="FFFF0000")
            ws_med.cell(2, 1, value=2026).fill = red
            ws_med.cell(2, 3, value="0873400003926000501")
            ws_med.cell(2, 11, value="737")

            src_path = input_dir / "Публикация_тест.xlsx"
            src_wb.save(src_path)

            with contextlib.redirect_stdout(io.StringIO()):
                result = main_file_report.main(
                    input_dir=input_dir,
                    output_dir=output_dir,
                    report_date=date(2026, 11, 24),
                )

            expected_excel = output_dir / "на 24.11.2026.xlsx"
            expected_txt = output_dir / "на 24.11.2026.txt"
            self.assertEqual(result.output_excel_path, expected_excel)
            self.assertTrue(expected_excel.is_file())
            self.assertTrue(expected_txt.is_file())
            self.assertTrue((output_dir / ".gitkeep").exists())
            self.assertFalse((output_dir / "old_file.xlsx").exists())

            out_wb = load_workbook(expected_excel, data_only=False)
            self.assertEqual(out_wb.sheetnames, EXPECTED_SHEETS_16_11)
            self.assertNotIn("2028", out_wb.sheetnames)

            # Verify row counts (header + data rows)
            self.assertEqual(out_wb["2026"].max_row, 7)
            self.assertEqual(out_wb["1416"].max_row, 2)
            self.assertEqual(out_wb["1512 вич"].max_row, 2)
            self.assertEqual(out_wb["1512 туб"].max_row, 2)
            self.assertEqual(out_wb["545"].max_row, 2)
            self.assertEqual(out_wb["916 и 1688"].max_row, 3)
            self.assertEqual(out_wb["2027"].max_row, 3)
            self.assertEqual(out_wb["545 2027"].max_row, 2)
            self.assertEqual(out_wb["916 и 1688 2027"].max_row, 2)
            self.assertEqual(out_wb["1416 2027"].max_row, 1)
            self.assertEqual(out_wb["736 и 737 мед изд"].max_row, 2)

            # Verify auto_filter only on 2026 and 2027
            self.assertEqual(out_wb["2026"].auto_filter.ref, "A1:BD7")
            self.assertEqual(out_wb["2027"].auto_filter.ref, "A1:BH3")
            self.assertIsNone(out_wb["1416"].auto_filter.ref)

            # Verify fills cleared on 2026, preserved on 736 и 737 мед изд
            self.assertIsNone(out_wb["2026"]["A2"].fill.fill_type)
            self.assertEqual(out_wb["736 и 737 мед изд"]["A2"].fill.fill_type, "solid")

            # Verify zero formulas anywhere in the weekly report
            for ws in out_wb.worksheets:
                for r in range(2, ws.max_row + 1):
                    for c in range(1, ws.max_column + 1):
                        val = ws.cell(r, c).value
                        self.assertFalse(isinstance(val, str) and val.startswith("="))


if __name__ == "__main__":
    unittest.main()
