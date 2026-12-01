from pathlib import Path


BASE_DIR = Path(__file__).resolve().parents[1]
INPUT_DIR = BASE_DIR / "input"
OUTPUT_DIR = BASE_DIR / "output"
TEMPLATES_DIR = BASE_DIR / "templates"

KONTRACTS_TEMPLATE_PATH = TEMPLATES_DIR / "kontracts_template.xlsx"
EXCEL_PATH = KONTRACTS_TEMPLATE_PATH
MAIN_PUBLICATION_EXCEL_PATH = INPUT_DIR
PUBLICATION_SYNC_LAST_COLUMN = "DH"
FILES_DIR = INPUT_DIR
FAS_DIR = INPUT_DIR
REPORTS_DIR = OUTPUT_DIR
EIS_CA_BUNDLE = BASE_DIR / "certs" / "eis_cacert.pem"

HEADER_ROW = 1
NOTICE_COLUMN = "Основание для заключения Номер извещения/ распоряжение/ ст. № 44-ФЗ"
NOTICE_NUMBER_PATTERN = r"\b087340000392[678]\d{6}\b"
DATE_CELL_FORMAT = "dd.mm.yyyy"
TARGET_BUDGET_YEAR = 2026
FULL_CONTRACT_PRICE_FIELD = "Полная цена контракта"
FULL_EIS_CONTRACT_PRICE_FIELD = "Полная цена контракта ЕИС"

EIS_RETRY_ATTEMPTS = 3
EIS_RETRY_DELAY_SECONDS = 2
EIS_RATE_LIMIT_REQUESTS = 20
EIS_RATE_LIMIT_PAUSE_SECONDS = 3
FAS_PRICE_THRESHOLD = 500_000_000

STAGE_NAMES = ["I", "II", "III", "IV", "V"]
STAGE_SUFFIXES = {
    "I": "I этапу",
    "II": "II этапу",
    "III": "III этапу",
    "IV": "IV этапу",
    "V": "V этапу",
}
ALL_STAGE_NAMES = ["I", "II", "III", "IV", "V", "VI", "VII", "VIII", "IX"]
ALL_STAGE_SUFFIXES = {stage: f"{stage} этапу" for stage in ALL_STAGE_NAMES}

COUNTRY_SUSPICIOUS_MARKERS = [
    "товар",
    "количество",
    "единица",
    "сертификат",
    "подтверждение",
    "итого",
]
