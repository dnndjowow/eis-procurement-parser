from pathlib import Path


BASE_DIR = Path(__file__).resolve().parents[1]
INPUT_DIR = BASE_DIR / "input"
OUTPUT_DIR = BASE_DIR / "output"
TEMPLATES_DIR = BASE_DIR / "templates"

ZAKUPKI_TEMPLATE_PATH = TEMPLATES_DIR / "zakupki_template.xlsx"
EXCEL_PATH = ZAKUPKI_TEMPLATE_PATH
ZAKUPKI_FILES_DIR = INPUT_DIR
REPORTS_DIR = OUTPUT_DIR
EIS_CA_BUNDLE = BASE_DIR / "certs" / "eis_cacert.pem"
TARGET_YEAR = 2026

DATE_FORMAT = "dd\\.mm\\.yyyy"

EIS_HEADERS = {
    "User-Agent": (
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
        "AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120.0.0.0 Safari/537.36"
    ),
    "Accept-Language": "ru-RU,ru;q=0.9,en-US;q=0.8,en;q=0.7",
}

EIS_RETRY_ATTEMPTS = 3
EIS_RETRY_DELAY_SECONDS = 2
EIS_RATE_LIMIT_REQUESTS = 20
EIS_RATE_LIMIT_PAUSE_SECONDS = 3
