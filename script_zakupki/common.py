import re
from datetime import date, datetime

from openpyxl.utils.datetime import from_excel


MONTHS = {
    "января": 1,
    "февраля": 2,
    "марта": 3,
    "апреля": 4,
    "мая": 5,
    "июня": 6,
    "июля": 7,
    "августа": 8,
    "сентября": 9,
    "октября": 10,
    "ноября": 11,
    "декабря": 12,
}


def normalize_text(value):
    return " ".join(str(value or "").replace("\xa0", " ").replace("\u202f", " ").split())


def normalize_header(value):
    return normalize_text(value).lower()


def parse_number(value):
    text = normalize_text(value)
    if not text or text in {"-", "–"}:
        return None

    match = re.search(
        r"\d{1,3}(?:\.\d{3})+,\d+|\d{1,3}(?:\.\d{3}){2,}|\d[\d\s\u202f]*(?:[,.]\d+)?",
        text,
    )
    if not match:
        return None

    raw = match.group(0).replace(" ", "").replace("\u202f", "")
    if "," in raw and "." in raw:
        raw = raw.replace(".", "").replace(",", ".")
    elif raw.count(".") > 1:
        raw = raw.replace(".", "")
    else:
        raw = raw.replace(",", ".")

    number = float(raw)
    if number.is_integer():
        return int(number)

    return number


def _safe_date(year, month, day):
    try:
        return date(year, month, day)
    except ValueError:
        return None


def parse_date(value):
    text = normalize_text(value).lower()

    for match in re.finditer(r"(\d{2})\.(\d{2})\.(\d{4})", text):
        day, month, year = map(int, match.groups())
        parsed = _safe_date(year, month, day)
        if parsed is not None:
            return parsed

    for match in re.finditer(r"(\d{4})-(\d{2})-(\d{2})", text):
        year, month, day = map(int, match.groups())
        parsed = _safe_date(year, month, day)
        if parsed is not None:
            return parsed

    for match in re.finditer(
        r"[«\"]?(\d{1,2})[»\"]?\s+"
        r"(января|февраля|марта|апреля|мая|июня|июля|августа|сентября|октября|ноября|декабря)"
        r"\s+(\d{4})",
        text,
    ):
        day = int(match.group(1))
        month = MONTHS[match.group(2)]
        year = int(match.group(3))
        parsed = _safe_date(year, month, day)
        if parsed is not None:
            return parsed

    return None


def parse_all_dates(value):
    text = normalize_text(value).lower()
    dated_matches = []

    for match in re.finditer(r"(\d{2})\.(\d{2})\.(\d{4})", text):
        day, month, year = map(int, match.groups())
        parsed = _safe_date(year, month, day)
        if parsed is not None:
            dated_matches.append((match.start(), parsed))

    for match in re.finditer(r"(\d{4})-(\d{2})-(\d{2})", text):
        year, month, day = map(int, match.groups())
        parsed = _safe_date(year, month, day)
        if parsed is not None:
            dated_matches.append((match.start(), parsed))

    russian_date_pattern = (
        r"[«\"]?(\d{1,2})[»\"]?\s+"
        r"(января|февраля|марта|апреля|мая|июня|июля|августа|сентября|октября|ноября|декабря)"
        r"\s+(\d{4})"
    )
    for match in re.finditer(russian_date_pattern, text):
        day = int(match.group(1))
        month = MONTHS[match.group(2)]
        year = int(match.group(3))
        parsed = _safe_date(year, month, day)
        if parsed is not None:
            dated_matches.append((match.start(), parsed))

    dated_matches.sort(key=lambda item: item[0])
    return [parsed for _, parsed in dated_matches]


def normalize_compare_value(value, is_date=False):
    if value in (None, ""):
        return None
    if isinstance(value, datetime):
        return value.date()
    if isinstance(value, date):
        return value
    if isinstance(value, str):
        if is_date:
            parsed_date = parse_date(value)
            if parsed_date:
                return parsed_date
        return normalize_text(value)
    if is_date and isinstance(value, (int, float)) and not isinstance(value, bool):
        try:
            return from_excel(value).date()
        except Exception:
            return value
    return value


def _to_float_for_compare(value):
    if isinstance(value, bool):
        raise ValueError("bool is not numeric")
    if isinstance(value, (int, float)):
        return float(value)
    text = (
        str(value)
        .replace(" ", "")
        .replace("\u00a0", "")
        .replace("\u202f", "")
        .replace(",", ".")
    )
    return float(text)


def values_equal(old_value, new_value, is_date=False):
    compare_as_date = (
        is_date
        or isinstance(old_value, (date, datetime))
        or isinstance(new_value, (date, datetime))
    )
    old_value = normalize_compare_value(old_value, is_date=compare_as_date)
    new_value = normalize_compare_value(new_value, is_date=compare_as_date)

    if old_value is None and new_value is None:
        return True
    if old_value is None or new_value is None:
        return False
    if isinstance(old_value, date) or isinstance(new_value, date):
        return old_value == new_value

    try:
        return abs(_to_float_for_compare(old_value) - _to_float_for_compare(new_value)) < 0.01
    except (TypeError, ValueError):
        return str(old_value).strip() == str(new_value).strip()


def extract_notice_number(value):
    match = re.search(r"\b087\d{16}\b", str(value or ""))
    return match.group(0) if match else None


def extract_ikz(value):
    match = re.search(r"\b\d{36}\b", str(value or ""))
    return match.group(0) if match else None
