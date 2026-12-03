import re
from dataclasses import dataclass
from datetime import datetime
from difflib import SequenceMatcher
from functools import lru_cache
from io import BytesIO
from pathlib import Path
from zipfile import ZipFile

from docx import Document

from docx_parser.common import is_protocol_filename, normalize_text
from settings import FAS_DIR, NOTICE_NUMBER_PATTERN


FAS_APPROVAL_FIELD = "Согласование ФАС"
FAS_NOTIFICATION_FIELD = "Уведомление ФАС"


@dataclass(frozen=True)
class FasDecision:
    source_name: str
    notice_numbers: tuple[str, ...]
    number: str
    date: str
    text: str

    @property
    def value(self):
        return f"№ {self.number} от {self.date}"


@dataclass(frozen=True)
class FasValidation:
    matched_markers: tuple[str, ...]
    warnings: tuple[str, ...]


def get_fas_decision(notice_number, fas_dir=None):
    target_dir = str(Path(fas_dir or FAS_DIR))
    return build_fas_decision_index(target_dir).get(str(notice_number))


def get_fas_decision_value(notice_number, fas_dir=None):
    decision = get_fas_decision(notice_number, fas_dir=fas_dir)
    return decision.value if decision else None


@lru_cache(maxsize=8)
def build_fas_decision_index(fas_dir=None):
    decisions = {}

    for name, content in iter_fas_documents(fas_dir or FAS_DIR):
        decision = parse_fas_decision(name, content)
        if not decision:
            continue

        for notice_number in decision.notice_numbers:
            decisions[notice_number] = decision

    return decisions


def iter_fas_documents(fas_dir=FAS_DIR):
    fas_dir = Path(fas_dir)
    if not fas_dir.exists():
        return

    for path in sorted(fas_dir.iterdir()):
        if path.name.startswith("~$") or path.name.startswith("._"):
            continue

        if path.suffix.lower() == ".docx":
            if is_protocol_filename(path.name):
                continue
            yield path.name, path.read_bytes()
        elif path.suffix.lower() == ".zip":
            yield from iter_zip_documents(path)


def iter_zip_documents(path):
    with ZipFile(path) as archive:
        for name in archive.namelist():
            if name.endswith("/") or not name.lower().endswith(".docx"):
                continue
            parts = Path(name).parts
            basename = Path(name).name
            if "__MACOSX" in parts or basename.startswith("~$") or basename.startswith("._"):
                continue
            yield name, archive.read(name)


def is_fas_document_text(text):
    normalized = normalize_text(text).lower().replace("ё", "е")
    if not normalized:
        return False

    if extract_decision_number(text):
        return True

    has_fas_marker = (
        "федеральная антимонопольная служба" in normalized
        or "фас россии" in normalized
        or "уфас" in normalized
        or "антимонопольн" in normalized
    )
    return has_fas_marker and "решение" in normalized[:2000]


def parse_fas_decision(name, content):
    text = extract_docx_text(content)
    if not text or not is_fas_document_text(text):
        return None

    notice_numbers = tuple(sorted(set(re.findall(NOTICE_NUMBER_PATTERN, text))))
    decision_number = extract_decision_number(text)
    decision_date = extract_decision_date(text)

    if not notice_numbers or not decision_number or not decision_date:
        return None

    return FasDecision(name, notice_numbers, decision_number, decision_date, text)


def validate_fas_decision(decision, data):
    matched_markers = []
    warnings = []

    text = normalize_text(decision.text).lower().replace("ё", "е")
    text_digits = re.sub(r"\D", "", decision.text)
    text_words = set(re.findall(r"[а-яa-z0-9]{4,}", text, flags=re.IGNORECASE))

    inn = normalize_digits(data.get("ИНН"))
    if inn and len(inn) in (10, 12) and inn in text_digits:
        matched_markers.append("ИНН")

    supplier_tokens = significant_tokens(data.get("Поставщик"))
    if supplier_tokens and tokens_match_text(supplier_tokens, text, text_words):
        matched_markers.append("поставщик")

    product_tokens = []
    for field in (
        "МНН закупаемого лекарственного препарата",
        "Торговое наименование",
    ):
        product_tokens.extend(significant_tokens(data.get(field)))
    if product_tokens and tokens_match_text(product_tokens, text, text_words):
        matched_markers.append("препарат")

    price_variants = money_digit_variants(data.get("Цена контракта"))
    if price_variants and any(variant in text_digits for variant in price_variants):
        matched_markers.append("цена")

    has_check_data = bool(inn or supplier_tokens or product_tokens or price_variants)
    if has_check_data and not matched_markers:
        warnings.append(
            f"решение ФАС {decision.value} найдено по номеру извещения, "
            "но не подтвердилось по ИНН/поставщику/препарату/цене"
        )

    return FasValidation(tuple(matched_markers), tuple(warnings))


def normalize_digits(value):
    return re.sub(r"\D", "", str(value or ""))


def significant_tokens(value):
    text = normalize_text(value).lower().replace("ё", "е")
    text = re.sub(r"[\"'«»”“()]", " ", text)
    tokens = re.findall(r"[а-яa-z0-9]{4,}", text, flags=re.IGNORECASE)
    stop_words = {
        "общество",
        "ограниченной",
        "ответственностью",
        "акционерное",
        "компания",
        "закрытое",
        "открытое",
        "публичное",
        "товарищество",
        "группа",
        "препарат",
        "лекарственный",
        "лекарственного",
        "таблетки",
        "капсулы",
        "раствор",
        "покрытые",
        "оболочкой",
        "пленочной",
    }

    return [
        token
        for token in tokens
        if token not in stop_words and not token.isdigit()
    ]


def tokens_match_text(tokens, text, text_words):
    if not tokens:
        return False

    matched = 0
    for token in tokens:
        if token in text:
            matched += 1
            continue

        if any(SequenceMatcher(None, token, word).ratio() >= 0.88 for word in text_words):
            matched += 1

    required = 1 if len(tokens) <= 2 else 2
    return matched >= required


def money_digit_variants(value):
    text = normalize_text(value)
    if not text:
        return []

    match = re.search(r"(\d[\d\s\u202f]*)(?:[,.](\d{1,2}))?", text)
    if not match:
        return []

    rubles = normalize_digits(match.group(1))
    kopecks = normalize_digits(match.group(2) or "")
    if not rubles:
        return []

    variants = [rubles]
    if kopecks:
        variants.insert(0, rubles + kopecks[:2].ljust(2, "0"))

    return [variant for variant in variants if len(variant) >= 6]


def extract_docx_text(content):
    try:
        doc = Document(BytesIO(content))
    except Exception:
        return ""
    lines = []

    for paragraph in doc.paragraphs:
        text = normalize_text(paragraph.text)
        if text:
            lines.append(text)

    for table in doc.tables:
        for row in table.rows:
            text = " | ".join(normalize_text(cell.text) for cell in row.cells)
            if text.strip(" |"):
                lines.append(text)

    return "\n".join(lines)


def extract_decision_number(text):
    patterns = [
        r"дел[оу]\s*№\s*(\d+\s*/\s*\d+\s*/\s*\d+\s*/\s*\d+)",
        r"\b(26\s*/\s*44\s*/\s*93\s*/\s*\d+)\b",
    ]

    for pattern in patterns:
        match = re.search(pattern, text, flags=re.IGNORECASE)
        if match:
            return normalize_decision_number(match.group(1))

    return ""


def normalize_decision_number(value):
    parts = [part.strip() for part in value.split("/")]
    return "/".join(parts)


def extract_decision_date(text):
    # 1. Явная дата рядом с городом в шапке ("01.03.2026 Москва", "01.03.2026 г. Казань")
    header_city_match = re.search(
        r"\b(\d{2}\.\d{2}\.20\d{2})\s+(?:г\.\s*)?(?:Москва|[А-ЯЁ][а-яё-]{2,})\b",
        text[:800],
    )
    if header_city_match:
        return header_city_match.group(1)

    # 2. Явный реквизит решения ("Решение ... от 01.03.2026", "Дата принятия решения: 01.03.2026")
    labeled_patterns = (
        r"дата\s+(?:принятия|вынесения|изготовления)?\s*решения[^0-9\n]{0,30}(\d{2}\.\d{2}\.20\d{2})",
        r"решени[ея]\s+(?:по\s+делу[^.\n]{0,80}?)?от\s+[«\"]?(\d{2}\.\d{2}\.20\d{2})",
        r"резолютивн\w+\s+част\w+\s+решени\w+[^.\n]{0,60}?(\d{2}\.\d{2}\.20\d{2})",
    )
    for pattern in labeled_patterns:
        match = re.search(pattern, text, flags=re.IGNORECASE)
        if match:
            return match.group(1)

    # 3. Резерв: даты в шапке документа (первые 600 символов), исключая сроки исполнения ("до ...", "не позднее ...")
    header = text[:600]
    deadline_markers = ("в срок до", "не позднее", "исполнить", "срок исполнения")
    header_dates = []
    for match in re.finditer(r"\b(\d{2}\.\d{2}\.20\d{2})\b", header):
        before = header[max(0, match.start() - 40):match.start()].lower()
        if any(marker in before for marker in deadline_markers) or re.search(r"\bдо\s*$", before.strip()):
            continue
        try:
            header_dates.append(datetime.strptime(match.group(1), "%d.%m.%Y").date())
        except ValueError:
            continue

    if header_dates:
        return header_dates[0].strftime("%d.%m.%Y")

    # 4. Крайний резерв: самая ранняя дата документа (без сроков исполнения)
    fallback_dates = []
    for match in re.finditer(r"\b(\d{2}\.\d{2}\.20\d{2})\b", text):
        before = text[max(0, match.start() - 40):match.start()].lower()
        if any(marker in before for marker in deadline_markers) or re.search(r"\bдо\s*$", before.strip()):
            continue
        try:
            fallback_dates.append(datetime.strptime(match.group(1), "%d.%m.%Y").date())
        except ValueError:
            continue

    if not fallback_dates:
        return ""

    return min(fallback_dates).strftime("%d.%m.%Y")
