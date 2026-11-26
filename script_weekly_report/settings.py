from pathlib import Path


BASE_DIR = Path(__file__).resolve().parents[1]
INPUT_DIR = BASE_DIR / "input"
OUTPUT_DIR = BASE_DIR / "output"
TEMPLATES_DIR = BASE_DIR / "templates"

WEEKLY_REPORT_TEMPLATE_PATH = TEMPLATES_DIR / "weekly_report_template.xlsx"

YEAR_SECTIONS = [
    {
        "year": 2026,
        "source_sheet": "2026 год",
        "summary_sheet": "2026",
        "npa_sheets": {
            "1416": "1416",
            "1512 вич": "1512 вич",
            "1512 туб": "1512 туб",
            "545": "545",
            "916 и 1688": "916 и 1688",
        },
        "other_sheet": "Прочие",
    },
    {
        "year": 2027,
        "source_sheet": "2027 год",
        "summary_sheet": "2027",
        "npa_sheets": {
            "545": "545 2027",
            "1416": "1416 2027",
            "916 и 1688": "916 и 1688 2027",
            "1512 туб": "1512 туб 2027",
            "1512 вич": "1512 вич 2027",
        },
        "other_sheet": "Прочие 2027",
    },
]

MED_SHEET_NAME = "736 и 737 мед изд"
DEFAULT_DATA_ROW_HEIGHT = 30.0
