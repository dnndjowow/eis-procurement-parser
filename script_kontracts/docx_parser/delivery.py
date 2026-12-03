import re
from datetime import date
from typing import Dict, List, Optional, Union

from docx import Document

from .common import collect_document_lines, normalize_text


STAGE_FIELD_SUFFIXES = {
    "I": "I этапу",
    "II": "II этапу",
    "III": "III этапу",
    "IV": "IV этапу",
    "V": "V этапу",
    "VI": "VI этапу",
    "VII": "VII этапу",
    "VIII": "VIII этапу",
    "IX": "IX этапу",
}

STAGE_TOKEN_PATTERN = (
    r"viii|vii|vi|iv|ix|i{1,3}|v|[1-9]|"
    r"перв\w*|втор\w*|трет\w*|четвер\w*|пят\w*|шест\w*|седьм\w*|восьм\w*|девят\w*"
)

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


def parse_stage(value: str) -> Optional[str]:
    text = normalize_text(value).lower()
    exact_value = text.strip(" .)")
    standalone_stages = {
        "i": "I",
        "1": "I",
        "ii": "II",
        "2": "II",
        "iii": "III",
        "3": "III",
        "iv": "IV",
        "4": "IV",
        "v": "V",
        "5": "V",
        "vi": "VI",
        "6": "VI",
        "vii": "VII",
        "7": "VII",
        "viii": "VIII",
        "8": "VIII",
        "ix": "IX",
        "9": "IX",
    }
    if exact_value in standalone_stages:
        return standalone_stages[exact_value]

    match = re.search(
        rf'\b({STAGE_TOKEN_PATTERN})\s+этап',
        text,
    )
    if not match:
        return None

    token = match.group(1)
    if token in standalone_stages:
        return standalone_stages[token]

    russian_prefixes = [
        ("перв", "I"),
        ("втор", "II"),
        ("трет", "III"),
        ("четвер", "IV"),
        ("пят", "V"),
        ("шест", "VI"),
        ("седьм", "VII"),
        ("восьм", "VIII"),
        ("девят", "IX"),
    ]
    for prefix, stage in russian_prefixes:
        if token.startswith(prefix):
            return stage

    return None


def parse_number(value: str) -> Optional[Union[int, float]]:
    text = normalize_text(value)
    if not text or text in {"-", "–"}:
        return None

    match = re.search(r'\d[\d\s\u202f]*(?:[,.]\d+)?', text)
    if not match:
        return None

    text = match.group(0).replace(" ", "").replace("\u202f", "").replace(",", ".")
    number = float(text)
    if number.is_integer():
        return int(number)

    return number


PARENTHESIZED_FOOTNOTE_RE = re.compile(
    r"(?:сноск|прил\.?|приложен|пункт|\bп\.|табл\.?|примечан|\bст\.|№)",
    flags=re.IGNORECASE,
)
PARENTHESIZED_QUANTITY_RE = re.compile(
    r"^\d[\d\s\u202f.,]*(?:\s*[а-яa-z.]{1,12})?$",
    flags=re.IGNORECASE,
)


def strip_quantity_footnote(value: str) -> str:
    text = normalize_text(value)

    # В ряде шаблонов Word номер сноски приклеивается к числу:
    # "977 2451" означает "977 245" + сноска 1, а не 9 772 451.
    if re.fullmatch(r"\d{1,3}(?:\s\d{3})+\d", text):
        return text[:-1]

    # Для десятичных чисел отрезаем приклеенную сноску только если есть
    # пробельное разделение тысяч ("12 345,671" -> "12 345,67"), чтобы не
    # искажать валидные 3-значные дроби вроде "1,125" или "0,125".
    decimal_match = re.fullmatch(r"(\d{1,3}(?:\s\d{3})+[,.]\d{2})\d", text)
    if decimal_match:
        return decimal_match.group(1)

    return text


def parse_stage_quantity(value: str) -> Optional[Union[int, float]]:
    text = normalize_text(value)
    if not text or text in {"-", "–"}:
        return None

    parenthesized = re.findall(r"\(([^()]*)\)", text)
    for part in reversed(parenthesized):
        part_text = normalize_text(part)
        if not part_text or PARENTHESIZED_FOOTNOTE_RE.search(part_text):
            continue
        if not PARENTHESIZED_QUANTITY_RE.fullmatch(part_text):
            continue
        quantity = parse_number(part_text)
        if quantity is not None:
            return quantity

    return parse_number(strip_quantity_footnote(text))


def normalize_key(value: str) -> str:
    return re.sub(r"[^а-яa-z0-9]", "", normalize_text(value).lower().replace("ё", "е"))


def _safe_date(year: int, month: int, day: int) -> Optional[date]:
    try:
        return date(year, month, day)
    except ValueError:
        return None


def parse_date(value: str) -> Optional[date]:
    text = normalize_text(value).lower()

    for match in re.finditer(r'(\d{2})\.(\d{2})\.(\d{4})', text):
        day, month, year = map(int, match.groups())
        parsed = _safe_date(year, month, day)
        if parsed is not None:
            return parsed

    for match in re.finditer(r'(\d{4})-(\d{2})-(\d{2})', text):
        year, month, day = map(int, match.groups())
        parsed = _safe_date(year, month, day)
        if parsed is not None:
            return parsed

    for match in re.finditer(
        r'[«"]?(\d{1,2})[»"]?\s+'
        r'(января|февраля|марта|апреля|мая|июня|июля|августа|сентября|октября|ноября|декабря)'
        r'\s+(\d{4})',
        text,
    ):
        day = int(match.group(1))
        month = MONTHS[match.group(2)]
        year = int(match.group(3))
        parsed = _safe_date(year, month, day)
        if parsed is not None:
            return parsed

    return None


def parse_all_date_matches(value: str) -> List[tuple[date, int, int]]:
    text = normalize_text(value).lower()
    dates = []

    for match in re.finditer(r'(\d{2})\.(\d{2})\.(\d{4})', text):
        day, month, year = map(int, match.groups())
        parsed = _safe_date(year, month, day)
        if parsed is not None:
            dates.append((parsed, match.start(), match.end()))

    for match in re.finditer(r'(\d{4})-(\d{2})-(\d{2})', text):
        year, month, day = map(int, match.groups())
        parsed = _safe_date(year, month, day)
        if parsed is not None:
            dates.append((parsed, match.start(), match.end()))

    russian_date_pattern = (
        r'[«"]?(\d{1,2})[»"]?\s+'
        r'(января|февраля|марта|апреля|мая|июня|июля|августа|сентября|октября|ноября|декабря)'
        r'\s+(\d{4})'
    )
    for match in re.finditer(russian_date_pattern, text):
        day = int(match.group(1))
        month = MONTHS[match.group(2)]
        year = int(match.group(3))
        parsed = _safe_date(year, month, day)
        if parsed is not None:
            dates.append((parsed, match.start(), match.end()))

    return sorted(dates, key=lambda item: item[1])


def parse_all_dates(value: str) -> List[date]:
    dates = []

    for parsed_date, _, _ in parse_all_date_matches(value):
        dates.append(parsed_date)

    return dates


def extract_table_data(doc: Document) -> List[List[List[str]]]:
    tables = []

    for table in doc.tables:
        table_data = []
        for row in table.rows:
            row_data = [normalize_text(cell.text) for cell in row.cells]
            if any(row_data):
                table_data.append(row_data)
        if table_data:
            tables.append(table_data)

    return tables


def parse_delivery_stage_table(doc: Document) -> Dict[str, object]:
    result: Dict[str, object] = {}
    stage_quantities: Dict[str, list[int]] = {}
    stage_dates: Dict[str, list[date]] = {}
    delivery_warnings: list[str] = []

    for table_data in extract_table_data(doc):
        header_index = -1
        for row_index, row in enumerate(table_data):
            row_text = ' '.join(row).lower()
            if is_delivery_header_text(row_text):
                header_index = row_index
                break

        if header_index == -1:
            continue

        header_rows = table_data[header_index:header_index + 3]
        stage_col, delivery_date_col, total_qty_cols, breakdown_qty_cols = detect_delivery_column_groups(header_rows)
        if stage_col is None or delivery_date_col is None:
            continue

        for row in table_data[header_index + 1:]:
            if len(row) <= max(stage_col, delivery_date_col):
                continue

            stage = parse_stage(row[stage_col])
            if not stage:
                continue

            delivery_dates = parse_all_dates(row[delivery_date_col])
            if delivery_dates:
                stage_dates.setdefault(stage, []).append(delivery_dates[-1])

            row_qty, row_warn = extract_row_stage_quantity(
                row,
                stage,
                delivery_date_col,
                total_qty_cols,
                breakdown_qty_cols,
            )
            if row_warn and row_warn not in delivery_warnings:
                delivery_warnings.append(row_warn)
            if row_qty is not None:
                stage_quantities.setdefault(stage, []).append(row_qty)

    for stage, dates_list in stage_dates.items():
        unique_dates = sorted(set(dates_list))
        result[f"Срок поставки по {STAGE_FIELD_SUFFIXES[stage]}"] = unique_dates[-1]
        if len(unique_dates) > 1:
            formatted = ", ".join(d.strftime("%d.%m.%Y") for d in unique_dates)
            delivery_warnings.append(
                f"по {STAGE_FIELD_SUFFIXES[stage]} найдено несколько строк с разными сроками поставки ({formatted}); "
                f"взят позднейший {unique_dates[-1].strftime('%d.%m.%Y')}"
            )

    for stage, qty_list in stage_quantities.items():
        result[f"Количество товара по {STAGE_FIELD_SUFFIXES[stage]}"] = sum(qty_list)

    stage_quantity_fields = [
        f"Количество товара по {STAGE_FIELD_SUFFIXES[stage]}"
        for stage in STAGE_FIELD_SUFFIXES
    ]
    total_quantity = sum(
        result[field]
        for field in stage_quantity_fields
        if field in result
    )
    if total_quantity:
        result["Общее количество товара"] = total_quantity

    if delivery_warnings:
        result["_delivery_warnings"] = delivery_warnings

    return result


def extract_row_stage_quantity(row, stage, delivery_date_col, total_qty_cols, breakdown_qty_cols):
    total_vals = [
        q
        for q in (parse_stage_quantity(row[col]) for col in total_qty_cols if len(row) > col)
        if q is not None
    ]
    breakdown_vals = [
        q
        for q in (parse_stage_quantity(row[col]) for col in breakdown_qty_cols if len(row) > col)
        if q is not None
    ]

    if total_vals and breakdown_vals:
        total_sum = sum(total_vals)
        breakdown_sum = sum(breakdown_vals)
        warning = None
        if total_sum != breakdown_sum:
            warning = (
                f"по {STAGE_FIELD_SUFFIXES[stage]} общий объём ({total_sum}) "
                f"не равен сумме разбивки ({breakdown_sum})"
            )
        return total_sum, warning

    if total_vals:
        return sum(total_vals), None
    if breakdown_vals:
        return sum(breakdown_vals), None

    if not total_qty_cols and not breakdown_qty_cols:
        fallback_vals = [
            q
            for q in (parse_stage_quantity(cell) for cell in row[delivery_date_col + 1:])
            if q is not None
        ]
        if fallback_vals:
            return sum(fallback_vals), None

    return None, None


def is_delivery_header_text(row_text: str) -> bool:
    row_key = normalize_key(row_text)
    has_stage = "этап" in row_key
    has_delivery = "поставк" in row_key or "отгрузк" in row_key
    has_deadline = "срок" in row_key or "дат" in row_key or "период" in row_key
    return has_stage and has_delivery and has_deadline


def detect_delivery_column_groups(header_rows):
    header_width = max(len(row) for row in header_rows)
    stage_col = None
    delivery_date_col = None
    explicit_total_cols = []
    explicit_breakdown_cols = []
    generic_qty_cols = []

    for column_index in range(header_width):
        column_header = ' '.join(
            row[column_index].lower()
            for row in header_rows
            if len(row) > column_index
        )
        column_key = normalize_key(column_header)

        if stage_col is None and "этап" in column_key:
            stage_col = column_index
        if (
            delivery_date_col is None
            and ("срок" in column_key or "дат" in column_key or "период" in column_key)
            and ("поставк" in column_key or "отгрузк" in column_key)
        ):
            delivery_date_col = column_index

        if column_index in {stage_col, delivery_date_col}:
            continue

        is_breakdown = (
            "дет" in column_key
            or "взросл" in column_key
            or "ребен" in column_key
            or "получател" in column_key
        )
        is_explicit_total = (
            ("общее" in column_key or "итог" in column_key or "всего" in column_key)
            and not is_breakdown
        )
        is_quantity = (
            "количеств" in column_key
            or "поставляем" in column_key
            or "объем" in column_key
            or "общее" in column_key
            or is_breakdown
        )

        if is_explicit_total:
            explicit_total_cols.append(column_index)
        elif is_breakdown:
            explicit_breakdown_cols.append(column_index)
        elif is_quantity:
            generic_qty_cols.append(column_index)

    excluded = {stage_col, delivery_date_col}
    explicit_total_cols = [c for c in explicit_total_cols if c not in excluded]
    explicit_breakdown_cols = [c for c in explicit_breakdown_cols if c not in excluded]
    generic_qty_cols = [c for c in generic_qty_cols if c not in excluded]

    # Determine each column's role relative to the whole table header:
    # - Explicit total + explicit breakdown -> compare total vs breakdown
    # - Generic "Количество" + explicit breakdown ("дети"/"взрослые") -> generic col IS the total!
    # - Only generic quantity columns (no breakdown) -> treat as normal quantity columns
    if explicit_total_cols:
        total_qty_cols = explicit_total_cols
        breakdown_qty_cols = explicit_breakdown_cols or generic_qty_cols
    elif explicit_breakdown_cols and generic_qty_cols:
        total_qty_cols = generic_qty_cols
        breakdown_qty_cols = explicit_breakdown_cols
    elif explicit_breakdown_cols:
        total_qty_cols = []
        breakdown_qty_cols = explicit_breakdown_cols
    else:
        total_qty_cols = []
        breakdown_qty_cols = generic_qty_cols

    return stage_col, delivery_date_col, total_qty_cols, breakdown_qty_cols


def detect_delivery_columns(header_rows):
    stage_col, delivery_date_col, total_qty_cols, breakdown_qty_cols = detect_delivery_column_groups(header_rows)
    if total_qty_cols:
        return stage_col, delivery_date_col, total_qty_cols
    return stage_col, delivery_date_col, breakdown_qty_cols


def extract_clause_text(doc: Document, clause_number: str) -> str:
    lines = collect_document_lines(doc)
    clause_lines = []
    collecting = False
    clause_prefix = clause_number.rstrip(".")

    for line in lines:
        normalized_line = normalize_text(line)
        stripped_line = normalized_line.lstrip('«"')

        if not collecting:
            if stripped_line.startswith(clause_number):
                clause_lines.append(stripped_line)
                collecting = True
            continue

        clause_match = re.match(r'(\d+(?:\.\d+)+)\.', stripped_line)
        if clause_match:
            current_clause = clause_match.group(1)
            if current_clause != clause_prefix and not current_clause.startswith(f"{clause_prefix}."):
                break

        clause_lines.append(stripped_line)

    return " ".join(clause_lines)


def parse_document_deadlines(doc: Document) -> Dict[str, object]:
    result = {}
    clause = find_document_deadline_clause(doc)

    if not clause:
        return result

    stage_deadlines = parse_stage_deadlines(clause)
    if stage_deadlines:
        for stage, deadline in stage_deadlines.items():
            if stage in STAGE_FIELD_SUFFIXES:
                result[f"Срок предоставления документов по {STAGE_FIELD_SUFFIXES[stage]}"] = deadline
        return result

    dates = parse_all_dates(clause)
    if dates:
        result["Срок предоставления документов по I этапу"] = dates[-1]

    return result


def find_document_deadline_clause(doc: Document) -> str:
    for clause_number in ("9.4.", "9.3.", "9.5.", "10.1.", "10.2."):
        clause = extract_clause_text(doc, clause_number)
        if is_document_deadline_text(clause):
            return clause

    lines = collect_document_lines(doc)
    candidates = []
    for line in lines:
        line_lower = normalize_text(line).lower()
        if is_document_deadline_text(line_lower) and parse_all_dates(line_lower):
            candidates.append(line)

    return " ".join(candidates)


def is_document_deadline_text(text: str) -> bool:
    text = normalize_text(text).lower()
    if not text:
        return False

    has_document = "документ" in text or "еис" in text or "приемк" in text
    has_action = "предостав" in text or "размещ" in text or "формир" in text or "направ" in text
    return has_document and (has_action or bool(parse_all_dates(text)))


def parse_stage_deadlines(text: str) -> Dict[str, date]:
    deadlines = parse_date_before_stage_deadlines(text)
    stage_matches = list(re.finditer(
        rf'(?:по|для|за)?\s*({STAGE_TOKEN_PATTERN})\s+этап',
        text,
        flags=re.IGNORECASE
    ))

    for index, stage_match in enumerate(stage_matches):
        stage = parse_stage(stage_match.group(0))
        if not stage:
            continue
        if stage in deadlines:
            continue

        next_start = stage_matches[index + 1].start() if index + 1 < len(stage_matches) else len(text)
        after_segment = text[stage_match.end():next_start]
        dates = parse_all_dates(after_segment)
        if dates:
            deadlines[stage] = dates[-1]

    return deadlines


def parse_date_before_stage_deadlines(text: str) -> Dict[str, date]:
    deadlines = {}

    for parsed_date, _, date_end in parse_all_date_matches(text):
        tail = text[date_end:date_end + 100]
        match = re.match(
            rf'\s*(?:г\.)?\s*[-–—]\s*(?:по|для|за)?\s*({STAGE_TOKEN_PATTERN})\s+этап',
            normalize_text(tail).lower(),
            flags=re.IGNORECASE,
        )
        if not match:
            continue

        stage = parse_stage(match.group(0))
        if stage:
            deadlines[stage] = parsed_date

    return deadlines


def parse_delivery_terms(doc: Document) -> Dict[str, object]:
    result = {}
    result.update(parse_delivery_stage_table(doc))
    result.update(parse_document_deadlines(doc))
    return result
