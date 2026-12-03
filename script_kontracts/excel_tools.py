import ast
import operator
import os
import re
import tempfile
from dataclasses import dataclass
from datetime import date, datetime
from pathlib import Path

from openpyxl.utils import get_column_letter, range_boundaries
from openpyxl.utils.datetime import from_excel

try:
    from .config import field_mappings_public, optional_field_keys
except ImportError:
    try:
        from script_kontracts.config import field_mappings_public, optional_field_keys
    except ImportError:
        from config import field_mappings_public, optional_field_keys
from excel_layout import PUBLICATION_SHEET_NAME
from settings import (
    DATE_CELL_FORMAT,
    EXCEL_PATH,
    FULL_CONTRACT_PRICE_FIELD,
    FULL_EIS_CONTRACT_PRICE_FIELD,
    HEADER_ROW,
    NOTICE_COLUMN,
)


NUMERIC_PUBLIC_FIELDS = {
    "Цена контракта",
    "Цена контракта ЕИС",
    "Цена за ед. по ГК",
    "Количество упаковок по потребности",
    "Количество целых упаковок",
    "Цена по протоколу",
    "Доля ЛП отечественного производства, %",
    "Доля ЛП иностранного производства, %",
    "Общее количество товара",
    "Количество товара по I этапу",
    "Количество товара по II этапу",
    "Количество товара по III этапу",
    "Количество товара по IV этапу",
    "Количество товара по V этапу",
    "Количество единиц измерения Товара во вторичной (потребительской) упаковке",
}

FORMULA_OVERWRITE_PUBLIC_FIELDS = {
    "Цена контракта ЕИС",
    "Цена за ед. по ГК",
    "Количество упаковок по потребности",
    "Количество целых упаковок",
}


@dataclass
class CellChange:
    sheet_name: str
    cell: str
    field: str
    old_value: object
    new_value: object
    kind: str = "CHANGE"


@dataclass
class WriteResult:
    changed: bool
    changes: list[CellChange]
    warnings: list[str]


def extract_notice_number(value):
    if value is None:
        return None

    if isinstance(value, float) and value.is_integer():
        text = str(int(value))
    else:
        text = str(value).strip()

    match = re.search(r'\d{19}', text)
    if match:
        return match.group(0)

    digits = re.sub(r'\D', '', text)
    if len(digits) == 18:
        return digits.zfill(19)

    return None


def normalize_header(value):
    return ' '.join(str(value or '').replace('\n', ' ').split()).lower()


def build_header_column_map(sheet, header_row=HEADER_ROW):
    header_columns = {}

    for cell in sheet[header_row]:
        if cell.value not in (None, ''):
            header_columns[normalize_header(cell.value)] = get_column_letter(cell.column)

    return header_columns


def resolve_column(sheet, column_or_header, header_columns=None):
    column_or_header = str(column_or_header).strip()

    if re.fullmatch(r'[A-Z]{1,3}', column_or_header):
        return column_or_header

    if header_columns is None:
        header_columns = build_header_column_map(sheet)

    normalized_name = normalize_header(column_or_header)
    column = header_columns.get(normalized_name)

    if not column:
        raise ValueError(f'Колонка не найдена в Excel: {column_or_header}')

    return column


def resolve_public_column(sheet, field_key, column_or_header, header_columns=None):
    dynamic_column = resolve_dynamic_public_column(sheet, field_key)
    if dynamic_column:
        return dynamic_column

    return resolve_column(sheet, column_or_header, header_columns)


def resolve_dynamic_public_column(sheet, field_key):
    stage = extract_stage_from_field(field_key)
    if not stage:
        return None

    if field_key.startswith("Количество товара по "):
        return find_stage_header_column(sheet, stage, ("эт",))

    if field_key.startswith("Срок поставки по "):
        return find_stage_header_column(sheet, stage, ("срок", "поставк"))

    if field_key.startswith("Срок предоставления документов по "):
        return find_stage_header_column(sheet, stage, ("срок", "предостав", "документ"))

    return None


def extract_stage_from_field(field_key):
    match = re.search(r"\b(I{1,3}|IV|V)\s+этап", field_key, flags=re.IGNORECASE)
    if not match:
        return None

    return match.group(1).upper()


def find_stage_header_column(sheet, stage, required_parts):
    stage_pattern = re.compile(rf"(^|\s){re.escape(stage.lower())}\s+эт(?:ап)?(\s|$)")

    for cell in sheet[HEADER_ROW]:
        if cell.value in (None, ""):
            continue

        header = normalize_header(cell.value)
        if all(part in header for part in required_parts) and stage_pattern.search(header):
            return get_column_letter(cell.column)

    return None


def iter_notice_rows(sheet, notice_column=NOTICE_COLUMN, start_row=2):
    notice_column = resolve_column(sheet, notice_column)

    for row in range(start_row, sheet.max_row + 1):
        notice_number = extract_notice_number(sheet[f'{notice_column}{row}'].value)
        if notice_number:
            yield row, notice_number


def is_date_field(field_key):
    return field_key.startswith("Срок") or "Дата" in field_key


def normalize_excel_compare_value(value, field_key):
    if value is None:
        return None

    if isinstance(value, str):
        value = value.strip()
        if not value:
            return None

        if is_date_field(field_key):
            date_match = re.search(r'(\d{2})\.(\d{2})\.(\d{4})', value)
            if date_match:
                day, month, year = map(int, date_match.groups())
                try:
                    return date(year, month, day)
                except ValueError:
                    return value

            date_match = re.search(r'(\d{4})-(\d{2})-(\d{2})', value)
            if date_match:
                year, month, day = map(int, date_match.groups())
                try:
                    return date(year, month, day)
                except ValueError:
                    return value

        return value

    if isinstance(value, datetime):
        return value.date()

    if isinstance(value, date):
        return value

    if is_date_field(field_key) and isinstance(value, (int, float)):
        try:
            return from_excel(value).date()
        except Exception:
            return value

    return value


def values_are_equal(old_value, new_value, field_key):
    old_value = normalize_excel_compare_value(old_value, field_key)
    new_value = normalize_excel_compare_value(new_value, field_key)

    if old_value is None and new_value is None:
        return True
    if old_value is None or new_value is None:
        return False

    if isinstance(old_value, date) or isinstance(new_value, date):
        return old_value == new_value

    old_identifier = get_long_digit_identifier(old_value)
    new_identifier = get_long_digit_identifier(new_value)
    if old_identifier is not None or new_identifier is not None:
        return old_identifier == new_identifier

    try:
        return abs(to_compare_number(old_value) - to_compare_number(new_value)) < 0.01
    except (TypeError, ValueError):
        return str(old_value).strip() == str(new_value).strip()


def get_long_digit_identifier(value):
    if not isinstance(value, str):
        return None

    text = value.strip()
    if not re.fullmatch(r'[\d\s\r\n]+', text):
        return None

    digits = re.sub(r'\D', '', text)
    if len(digits) < 12:
        return None

    return digits


def to_compare_number(value):
    if isinstance(value, str):
        value = (
            value
            .replace(" ", "")
            .replace("\u00a0", "")
            .replace("\u202f", "")
            .replace(",", ".")
        )

    return float(value)


def get_number_value(data, field_key):
    value = data.get(field_key)
    if value in (None, ""):
        return None

    try:
        return to_compare_number(value)
    except (TypeError, ValueError):
        return None


def normalize_public_write_value(field_key, value):
    if field_key not in NUMERIC_PUBLIC_FIELDS or not isinstance(value, str):
        return value

    text = value.strip()
    if not text:
        return value

    normalized = (
        text
        .replace(" ", "")
        .replace("\u00a0", "")
        .replace("\u202f", "")
        .replace(",", ".")
    )
    if not re.fullmatch(r"[+-]?\d+(?:\.\d+)?", normalized):
        return value

    number = float(normalized)
    if number.is_integer():
        return int(number)

    return number


def is_multiyear_publication_data(data):
    years = set(re.findall(r"\b20\d{2}\b", str(data.get("Период поставок по годам") or "")))
    return len(years) > 1


def find_package_quantity_column(sheet):
    for cell in sheet[HEADER_ROW]:
        header = normalize_header(cell.value)
        if (
            "количество единиц измерения" in header
            and "вторичной упаковке" in header
        ):
            return get_column_letter(cell.column)

    return None


def parse_package_multiplier(value):
    normalized_value = normalize_public_write_value(
        "Количество единиц измерения Товара во вторичной (потребительской) упаковке",
        value,
    )
    if isinstance(normalized_value, (int, float)) and not isinstance(normalized_value, bool):
        return normalized_value

    text = str(value or "").strip()
    if not text:
        return None

    numbers = []
    for part in re.split(r"[;\n]+", text):
        part = re.sub(r"^\s*\d+\.\s+", "", part.strip())
        part = part.rstrip(".").strip()
        number = normalize_public_write_value(
            "Количество единиц измерения Товара во вторичной (потребительской) упаковке",
            part,
        )
        if not isinstance(number, (int, float)) or isinstance(number, bool):
            return None
        numbers.append(number)

    if numbers and all(abs(float(number) - float(numbers[0])) < 1e-9 for number in numbers):
        return numbers[0]

    return None


def format_formula_number(value):
    if isinstance(value, int):
        return str(value)

    return format(float(value), ".15g")


def build_price_calculation_values(sheet, data, row):
    stage_end = "AT"
    stage_v = data.get("Количество товара по V этапу")
    stage_v_column = find_stage_header_column(sheet, "V", ("эт",))
    overflow_qty = get_number_value(data, "_stage_overflow_quantity") or 0
    if stage_v not in (None, ""):
        if stage_v_column:
            stage_end = stage_v_column
        else:
            stage_v_num = get_number_value(data, "Количество товара по V этапу")
            if stage_v_num:
                overflow_qty += stage_v_num

    if overflow_qty > 0:
        ap_formula = f"=SUM(AQ{row}:{stage_end}{row})+{format_formula_number(overflow_qty)}"
    else:
        ap_formula = f"=SUM(AQ{row}:{stage_end}{row})"

    values = {
        "AP": ap_formula,
        "AM": f"=AG{row}/AP{row}",
    }
    if get_number_value(data, "Цена за ед. по ГК") is None:
        values["AN"] = f"=AF{row}/AP{row}"

    eis_price = get_number_value(data, "Цена контракта ЕИС")
    if eis_price is None:
        values["AF"] = f"=AE{row}"

    if is_multiyear_publication_data(data):
        full_price = get_number_value(data, FULL_EIS_CONTRACT_PRICE_FIELD)
        if full_price is None:
            full_price = get_number_value(data, FULL_CONTRACT_PRICE_FIELD)
        if full_price is not None:
            values["AG"] = normalize_public_write_value(
                "Цена контракта",
                str(full_price),
            )
    else:
        values["AG"] = f"=AF{row}"

    package_column = find_package_quantity_column(sheet)
    package_value = data.get(
        "Количество единиц измерения Товара во вторичной (потребительской) упаковке"
    )
    package_multiplier = parse_package_multiplier(package_value)
    if package_column and package_multiplier is not None:
        simple_package_value = normalize_public_write_value(
            "Количество единиц измерения Товара во вторичной (потребительской) упаковке",
            package_value,
        )
        if isinstance(simple_package_value, (int, float)) and not isinstance(simple_package_value, bool):
            values["AO"] = f"=AN{row}*{package_column}{row}"
        else:
            values["AO"] = f"=AN{row}*{format_formula_number(package_multiplier)}"

    return values


def write_price_calculation_block(sheet, data, row, apply_changes=True, sheet_name=None):
    changes = []
    warnings = []
    sheet_name = sheet_name or sheet.title
    calculation_values = build_price_calculation_values(sheet, data, row)

    for column, new_value in calculation_values.items():
        cell = sheet[f"{column}{row}"]
        if cell.value == new_value:
            continue

        changes.append(CellChange(
            sheet_name,
            cell.coordinate,
            f"Расчётная формула {column}",
            cell.value,
            new_value,
            kind="FORMULA",
        ))
        if apply_changes:
            cell.value = new_value

    if "AO" not in calculation_values:
        warnings.append(
            f"AO{row} Цена за упаковку: составное количество во вторичной упаковке "
            "не сводится к одному числу, исходное значение сохранено"
        )

    return WriteResult(changed=bool(changes), changes=changes, warnings=warnings)


def get_date_value(data, field_key):
    value = normalize_excel_compare_value(data.get(field_key), field_key)
    if isinstance(value, date):
        return value

    return None


def format_warn_value(value, field_key):
    value = normalize_excel_compare_value(value, field_key)

    if value is None:
        return "пусто"
    if isinstance(value, date):
        return value.strftime("%d.%m.%Y")

    return str(value)


def is_optional_date_field(field_key):
    return field_key in optional_field_keys and field_key.startswith("Срок")


def print_cell_change(notice_number, cell_address, field_key, old_value, new_value, prefix='CHANGE'):
    notice_prefix = f'{notice_number}: ' if notice_number else ''
    print(
        f'{prefix} {notice_prefix}{cell_address} {field_key}: '
        f'было {format_warn_value(old_value, field_key)}, '
        f'стало {format_warn_value(new_value, field_key)}'
    )


def should_print_cell_change(old_value, field_key):
    if field_key == "Цена контракта":
        try:
            if abs(to_compare_number(old_value)) < 0.01:
                return False
        except (TypeError, ValueError):
            pass

    return normalize_excel_compare_value(old_value, field_key) is not None


def get_compare_cell_value(cell, values_sheet=None):
    if isinstance(cell.value, str) and cell.value.startswith('='):
        if values_sheet is not None:
            cached_value = values_sheet[cell.coordinate].value
            if cached_value is not None:
                return cached_value

        return calculate_cell_formula(cell, values_sheet)

    return cell.value


CELL_REF_PATTERN = re.compile(r"(?<![A-Za-z0-9_!])\$?([A-Z]{1,3})\$?(\d+)(?![A-Za-z0-9_(:])")
CELL_RANGE_PATTERN = re.compile(
    r"(?<![A-Za-z0-9_!])\$?([A-Z]{1,3})\$?(\d+):\$?([A-Z]{1,3})\$?(\d+)(?![A-Za-z0-9_])"
)


def _iter_formula_dependency_coords(formula):
    seen_coords = set()

    for c1, r1, c2, r2 in CELL_RANGE_PATTERN.findall(formula):
        try:
            min_col, min_row, max_col, max_row = range_boundaries(f"{c1}{r1}:{c2}{r2}")
        except ValueError:
            continue
        # Guard against huge whole-column ranges
        if (max_row - min_row + 1) * (max_col - min_col + 1) > 1000:
            continue
        for row_idx in range(min_row, max_row + 1):
            for col_idx in range(min_col, max_col + 1):
                coord = f"{get_column_letter(col_idx)}{row_idx}"
                if coord not in seen_coords:
                    seen_coords.add(coord)
                    yield coord

    without_ranges = CELL_RANGE_PATTERN.sub(" ", formula)
    for col_letters, row_digits in CELL_REF_PATTERN.findall(without_ranges):
        coord = f"{col_letters}{row_digits}"
        if coord not in seen_coords:
            seen_coords.add(coord)
            yield coord


def _cell_values_differ(live_value, cached_value):
    if live_value == cached_value:
        return False
    if live_value in (None, "") and cached_value in (None, ""):
        return False
    try:
        return abs(to_compare_number(live_value) - to_compare_number(cached_value)) > 1e-9
    except (TypeError, ValueError):
        return str(live_value).strip() != str(cached_value).strip()


def formula_inputs_changed(cell, values_sheet=None, seen=None):
    if values_sheet is None:
        return False
    formula = cell.value
    if not isinstance(formula, str) or not formula.startswith("="):
        return False

    if seen is None:
        seen = set()
    if cell.coordinate in seen:
        return False
    seen.add(cell.coordinate)

    sheet = cell.parent
    for coord in _iter_formula_dependency_coords(formula):
        ref_cell = sheet[coord]
        if isinstance(ref_cell.value, str) and ref_cell.value.startswith("="):
            if formula_inputs_changed(ref_cell, values_sheet, seen):
                return True
        else:
            cached_val = values_sheet[coord].value
            if _cell_values_differ(ref_cell.value, cached_val):
                return True

    return False


def calculate_cell_formula(cell, values_sheet=None, seen=None):
    if seen is None:
        seen = set()

    if cell.coordinate in seen:
        return None

    seen.add(cell.coordinate)
    formula = cell.value
    if not isinstance(formula, str) or not formula.startswith("="):
        return None

    sum_value = calculate_sum_formula(formula, cell.parent, values_sheet, seen)
    if sum_value is not None:
        return sum_value

    # Support composite formulas containing SUM(...) like =SUM(AQ2:AU2)+1
    sum_expr = re.sub(
        r"SUM\(([A-Z]{1,3}\d+:[A-Z]{1,3}\d+)\)",
        lambda m: _replace_sum_subexpr(m.group(1), cell.parent, values_sheet, seen),
        formula,
        flags=re.IGNORECASE,
    )
    if sum_expr != formula and "__MISSING__" not in sum_expr:
        ref_value = calculate_cell_ref_formula(sum_expr, cell.parent, values_sheet, seen)
        if ref_value is not None:
            return ref_value
        simple_val = calculate_simple_formula(sum_expr)
        if simple_val is not None:
            return simple_val

    ref_value = calculate_cell_ref_formula(formula, cell.parent, values_sheet, seen)
    if ref_value is not None:
        return ref_value

    return calculate_simple_formula(formula)


def _replace_sum_subexpr(cell_range, sheet, values_sheet, seen):
    val = calculate_sum_formula(f"=SUM({cell_range})", sheet, values_sheet, seen)
    if val is None:
        return "__MISSING__"
    return repr(float(val))


def calculate_cell_ref_formula(formula, sheet, values_sheet=None, seen=None):
    if not CELL_REF_PATTERN.search(formula):
        return None

    expression = formula.lstrip("=")
    # Support simple arithmetic expressions with cell references (no function calls/sheet refs)
    if "!" in expression or re.search(r"[A-Za-z_]+\s*\(", expression):
        return None

    missing_ref = False

    def replace_ref(match):
        nonlocal missing_ref
        coord = f"{match.group(1)}{match.group(2)}"
        ref_cell = sheet[coord]
        value = get_formula_reference_value(ref_cell, values_sheet, set(seen or ()))
        if value in (None, ""):
            missing_ref = True
            return "0"
        try:
            return repr(float(to_compare_number(value)))
        except (TypeError, ValueError):
            missing_ref = True
            return "0"

    substituted = CELL_REF_PATTERN.sub(replace_ref, expression)
    if missing_ref:
        return None

    return calculate_simple_formula("=" + substituted)


def calculate_sum_formula(formula, sheet, values_sheet=None, seen=None):
    match = re.fullmatch(r'=\s*SUM\(([A-Z]{1,3}\d+):([A-Z]{1,3}\d+)\)\s*', formula, flags=re.IGNORECASE)
    if not match:
        return None

    start_cell, end_cell = match.groups()
    min_col, min_row, max_col, max_row = range_boundaries(f'{start_cell}:{end_cell}')
    total = 0
    found_value = False

    for row in range(min_row, max_row + 1):
        for column in range(min_col, max_col + 1):
            cell = sheet.cell(row, column)
            value = get_formula_reference_value(cell, values_sheet, seen)
            if value in (None, ''):
                continue

            try:
                total += to_compare_number(value)
                found_value = True
            except (TypeError, ValueError):
                continue

    if not found_value:
        return None

    if float(total).is_integer():
        return int(total)

    return total


def get_formula_reference_value(cell, values_sheet=None, seen=None):
    if isinstance(cell.value, str) and cell.value.startswith('='):
        if values_sheet is not None and not formula_inputs_changed(cell, values_sheet):
            cached_value = values_sheet[cell.coordinate].value
            if cached_value is not None:
                return cached_value
        return calculate_cell_formula(cell, values_sheet, seen)

    return cell.value


BINARY_OPERATORS = {
    ast.Add: operator.add,
    ast.Sub: operator.sub,
    ast.Mult: operator.mul,
    ast.Div: operator.truediv,
}

UNARY_OPERATORS = {
    ast.UAdd: operator.pos,
    ast.USub: operator.neg,
}


def _eval_arithmetic_node(node):
    if isinstance(node, ast.Expression):
        return _eval_arithmetic_node(node.body)

    if isinstance(node, ast.Constant):
        if isinstance(node.value, (int, float)) and not isinstance(node.value, bool):
            return node.value
        raise ValueError("Неподдерживаемая константа")

    if isinstance(node, ast.UnaryOp) and type(node.op) in UNARY_OPERATORS:
        return UNARY_OPERATORS[type(node.op)](_eval_arithmetic_node(node.operand))

    if isinstance(node, ast.BinOp) and type(node.op) in BINARY_OPERATORS:
        left = _eval_arithmetic_node(node.left)
        right = _eval_arithmetic_node(node.right)
        return BINARY_OPERATORS[type(node.op)](left, right)

    raise ValueError("Неподдерживаемая операция в формуле")


def calculate_simple_formula(formula):
    expression = (
        formula.lstrip('=')
        .replace('\u00a0', '')
        .replace('\u202f', '')
        .replace(',', '.')
    )
    if not re.fullmatch(r'[\d\s.+\-*/()]+', expression):
        return None

    try:
        parsed = ast.parse(expression, mode='eval')
        return _eval_arithmetic_node(parsed)
    except Exception:
        return None


def resolve_data_field_value(data, field_key):
    if field_key in data:
        return True, data[field_key]

    if '/' in field_key:
        parts = [part.strip() for part in field_key.split('/') if part.strip()]
        for part in reversed(parts):
            if part in data and data[part] not in (None, ''):
                return True, data[part]
        for part in reversed(parts):
            if part in data:
                return True, data[part]

    return False, None


def find_header_column_by_parts(sheet, required_parts, excluded_parts=()):
    for cell in sheet[HEADER_ROW]:
        header = normalize_header(cell.value)
        if not header:
            continue
        if all(part in header for part in required_parts) and not any(part in header for part in excluded_parts):
            return get_column_letter(cell.column)

    return None


def find_security_form_column(sheet):
    return find_header_column_by_parts(sheet, ("обеспечение", "форма"), excluded_parts=("антидемпинг",))


def fill_default_security_form(sheet, row, values_sheet=None, apply_changes=True, sheet_name=PUBLICATION_SHEET_NAME):
    column = find_security_form_column(sheet)
    if not column:
        return WriteResult(changed=False, changes=[], warnings=[])

    cell = sheet[f"{column}{row}"]
    existing = get_compare_cell_value(cell, values_sheet)
    if existing not in (None, "") and str(existing).strip():
        return WriteResult(changed=False, changes=[], warnings=[])

    change = CellChange(
        sheet_name,
        cell.coordinate,
        "Обеспечение исп. ГК Форма",
        existing,
        "нг",
    )
    if apply_changes:
        cell.value = "нг"

    return WriteResult(changed=True, changes=[change], warnings=[])


def calculate_protocol_reduction_percent(sheet, data, row, values_sheet=None):
    reduction_col = find_header_column_by_parts(sheet, ("процентное", "снижение", "протокол")) or "AA"
    base_col = "W"
    reduction_formula = sheet[f"{reduction_col}{row}"].value
    if isinstance(reduction_formula, str) and reduction_formula.startswith("="):
        match = re.search(r"\(\(([A-Z]{1,3})\d+-", reduction_formula)
        if match:
            base_col = match.group(1)

    nmck_raw = get_compare_cell_value(sheet[f"{base_col}{row}"], values_sheet)
    nmck = get_number_value({"nmck": nmck_raw}, "nmck")
    if (nmck is None or nmck <= 0) and base_col != "W":
        nmck_raw = get_compare_cell_value(sheet[f"W{row}"], values_sheet)
        nmck = get_number_value({"nmck": nmck_raw}, "nmck")

    protocol_price = get_number_value(data, "Цена по протоколу")
    if protocol_price is None:
        protocol_col = find_header_column_by_parts(sheet, ("цена", "протокол")) or "AC"
        protocol_raw = get_compare_cell_value(sheet[f"{protocol_col}{row}"], values_sheet)
        protocol_price = get_number_value({"p": protocol_raw}, "p")

    if nmck is None or nmck <= 0 or protocol_price is None:
        return None

    return ((nmck - protocol_price) / nmck) * 100


def fill_antidumping_measures(sheet, data, row, values_sheet=None, apply_changes=True, sheet_name=PUBLICATION_SHEET_NAME):
    reduction_pct = calculate_protocol_reduction_percent(sheet, data, row, values_sheet)
    if reduction_pct is None or reduction_pct <= 25:
        return WriteResult(changed=False, changes=[], warnings=[])

    security_col = find_security_form_column(sheet)
    antidumping_form_col = find_header_column_by_parts(sheet, ("антидемпинг", "форма"))
    antidumping_pct_col = find_header_column_by_parts(sheet, ("антидемпинг", "%"))

    changes = []
    changed = False

    if antidumping_form_col and security_col:
        security_value = get_compare_cell_value(sheet[f"{security_col}{row}"], values_sheet)
        if security_value not in (None, "") and str(security_value).strip():
            form_cell = sheet[f"{antidumping_form_col}{row}"]
            old_form = get_compare_cell_value(form_cell, values_sheet)
            if not values_are_equal(old_form, security_value, "Антидемпинговые меры Форма"):
                changes.append(CellChange(
                    sheet_name,
                    form_cell.coordinate,
                    "Антидемпинговые меры Форма",
                    old_form,
                    security_value,
                ))
                if apply_changes:
                    form_cell.value = security_value
                changed = True

    if antidumping_pct_col:
        pct_value = round(reduction_pct, 2)
        if float(pct_value).is_integer():
            pct_value = int(pct_value)
        pct_cell = sheet[f"{antidumping_pct_col}{row}"]
        old_pct = get_compare_cell_value(pct_cell, values_sheet)
        if not values_are_equal(old_pct, pct_value, "Антидемпинговые меры %"):
            changes.append(CellChange(
                sheet_name,
                pct_cell.coordinate,
                "Антидемпинговые меры %",
                old_pct,
                pct_value,
            ))
            if apply_changes:
                pct_cell.value = pct_value
                pct_cell.number_format = "#,##0.00"
            changed = True

    return WriteResult(changed=changed, changes=changes, warnings=[])


def find_exact_header_column(sheet, expected_header):
    expected_norm = normalize_header(expected_header)
    for cell in sheet[HEADER_ROW]:
        if normalize_header(cell.value) == expected_norm:
            return get_column_letter(cell.column)
    return None


def clear_smp_column(sheet, row, apply_changes=True, sheet_name=PUBLICATION_SHEET_NAME):
    smp_col = find_exact_header_column(sheet, "СМП")
    if not smp_col:
        return WriteResult(changed=False, changes=[], warnings=[])

    cell = sheet[f"{smp_col}{row}"]
    if cell.value in (None, ""):
        return WriteResult(changed=False, changes=[], warnings=[])

    change = CellChange(sheet_name, cell.coordinate, "СМП", cell.value, None)
    if apply_changes:
        cell.value = None
    return WriteResult(changed=True, changes=[change], warnings=[])


def _format_qty_for_warning(value):
    if float(value).is_integer():
        return str(int(value))
    return f"{float(value):.2f}".replace(".", ",")


def _evaluate_total_breakdown_cell(sheet, col, row, total_qty, values_sheet=None):
    cell = sheet[f"{col}{row}"]
    raw = cell.value
    if isinstance(raw, str) and raw.startswith("="):
        if re.fullmatch(rf"=\s*AP{row}\s*", raw, flags=re.IGNORECASE):
            return total_qty
        calculated = calculate_cell_formula(cell, values_sheet)
        if calculated is not None:
            return get_number_value({"v": calculated}, "v")

    val = get_compare_cell_value(cell, values_sheet)
    return get_number_value({"v": val}, "v")


def check_total_vs_children_adult_quantities(sheet, data, row, values_sheet=None, sheet_name=PUBLICATION_SHEET_NAME):
    children_col = find_header_column_by_parts(sheet, ("итого", "кол-во", "дети"))
    adults_col = find_header_column_by_parts(sheet, ("итого", "кол-во", "взросл"))
    if not children_col and not adults_col:
        return []

    total_qty = get_number_value(data, "Общее количество товара")
    if total_qty is None:
        total_raw = get_compare_cell_value(sheet[f"AP{row}"], values_sheet)
        total_qty = get_number_value({"v": total_raw}, "v")
    if total_qty is None:
        return []

    children_qty = (
        _evaluate_total_breakdown_cell(sheet, children_col, row, total_qty, values_sheet)
        if children_col
        else None
    )
    adults_qty = (
        _evaluate_total_breakdown_cell(sheet, adults_col, row, total_qty, values_sheet)
        if adults_col
        else None
    )
    if children_qty is None and adults_qty is None:
        return []

    children_num = children_qty or 0
    adults_num = adults_qty or 0
    if abs(total_qty - (children_num + adults_num)) > 0.01:
        return [
            f"{sheet_name}: не сходится общее количество товара "
            f"({_format_qty_for_warning(total_qty)}) с суммой детей "
            f"({_format_qty_for_warning(children_num)}) и взрослых "
            f"({_format_qty_for_warning(adults_num)})"
        ]

    return []


def write_data_to_row(
    sheet,
    data,
    row,
    notice_number=None,
    values_sheet=None,
    apply_changes=True,
    sheet_name=PUBLICATION_SHEET_NAME,
):
    header_columns = build_header_column_map(sheet)
    changed = False
    changes = []
    warnings = []

    for field_key, column_or_header in field_mappings_public:
        found_in_data, raw_new_value = resolve_data_field_value(data, field_key)
        if found_in_data:
            try:
                column = resolve_public_column(sheet, field_key, column_or_header, header_columns)
            except ValueError as error:
                if field_key in optional_field_keys:
                    if raw_new_value in (None, ""):
                        continue
                    warnings.append(str(error))
                    continue
                raise
            cell = sheet[f'{column}{row}']
            if field_key == "Общее количество товара" and isinstance(cell.value, str) and cell.value.startswith('='):
                continue

            old_value = get_compare_cell_value(cell, values_sheet)
            new_value = normalize_public_write_value(field_key, raw_new_value)
            # Never erase an already populated cell when a source field is missing (None).
            if new_value is None and old_value not in (None, ""):
                continue
            needs_numeric_type_fix = (
                field_key in NUMERIC_PUBLIC_FIELDS
                and isinstance(new_value, (int, float))
                and not isinstance(new_value, bool)
                and cell.data_type not in {"n", "f"}
            )

            has_formula = isinstance(cell.value, str) and cell.value.startswith('=')
            overwrite_formula = (
                field_key in FORMULA_OVERWRITE_PUBLIC_FIELDS
                and new_value not in (None, "")
            )
            if has_formula and not overwrite_formula:
                continue

            must_replace_formula = has_formula and overwrite_formula

            if field_key in optional_field_keys:
                if (
                    values_are_equal(old_value, new_value, field_key)
                    and not needs_numeric_type_fix
                    and not must_replace_formula
                ):
                    if is_optional_date_field(field_key):
                        if cell.number_format != DATE_CELL_FORMAT:
                            changes.append(CellChange(
                                sheet_name,
                                cell.coordinate,
                                f'{field_key} (формат)',
                                cell.number_format,
                                DATE_CELL_FORMAT,
                                kind='FORMAT',
                            ))
                            if apply_changes:
                                cell.number_format = DATE_CELL_FORMAT
                            changed = True
                    continue

                changes.append(CellChange(sheet_name, cell.coordinate, field_key, old_value, new_value, kind='WARN'))
            elif (
                values_are_equal(old_value, new_value, field_key)
                and not needs_numeric_type_fix
                and not must_replace_formula
            ):
                continue
            else:
                changes.append(CellChange(sheet_name, cell.coordinate, field_key, old_value, new_value))

            if apply_changes:
                sheet[f'{column}{row}'] = new_value
                if (
                    field_key in NUMERIC_PUBLIC_FIELDS
                    and isinstance(new_value, (int, float))
                    and not isinstance(new_value, bool)
                ):
                    current_fmt = str(sheet[f'{column}{row}'].number_format or "").lower()
                    if any(token in current_fmt for token in ("yy", "dd", "mm")):
                        sheet[f'{column}{row}'].number_format = "#,##0.00"
            changed = True
            if apply_changes and is_optional_date_field(field_key):
                sheet[f'{column}{row}'].number_format = DATE_CELL_FORMAT

    security_result = fill_default_security_form(
        sheet,
        row,
        values_sheet=values_sheet,
        apply_changes=apply_changes,
        sheet_name=sheet_name,
    )
    changed = changed or security_result.changed
    changes.extend(security_result.changes)
    warnings.extend(security_result.warnings)

    antidumping_result = fill_antidumping_measures(
        sheet,
        data,
        row,
        values_sheet=values_sheet,
        apply_changes=apply_changes,
        sheet_name=sheet_name,
    )
    changed = changed or antidumping_result.changed
    changes.extend(antidumping_result.changes)
    warnings.extend(antidumping_result.warnings)

    smp_result = clear_smp_column(
        sheet,
        row,
        apply_changes=apply_changes,
        sheet_name=sheet_name,
    )
    changed = changed or smp_result.changed
    changes.extend(smp_result.changes)

    price_result = write_price_calculation_block(
        sheet,
        data,
        row,
        apply_changes=apply_changes,
        sheet_name=sheet_name,
    )
    changed = changed or price_result.changed
    changes.extend(price_result.changes)
    warnings.extend(price_result.warnings)

    warnings.extend(
        check_total_vs_children_adult_quantities(
            sheet,
            data,
            row,
            values_sheet=values_sheet,
            sheet_name=sheet_name,
        )
    )

    return WriteResult(changed=changed, changes=changes, warnings=warnings)


def get_excel_lock_path(workbook_path=EXCEL_PATH):
    workbook_path = Path(workbook_path)
    return workbook_path.with_name(f'~${workbook_path.name}')


def ensure_excel_is_closed(workbook_path=EXCEL_PATH):
    lock_path = get_excel_lock_path(workbook_path)
    if lock_path.exists():
        raise RuntimeError(f'закрой Excel-файл перед запуском: найден {lock_path.name}')


def save_workbook_atomically(workbook, workbook_path):
    target_path = Path(workbook_path)
    target_path.parent.mkdir(parents=True, exist_ok=True)
    fd, temp_name = tempfile.mkstemp(
        dir=str(target_path.parent),
        prefix=f'.{target_path.stem}_',
        suffix='.tmp.xlsx',
    )
    os.close(fd)
    temp_path = Path(temp_name)
    try:
        workbook.save(temp_path)
        os.replace(temp_path, target_path)
    except Exception:
        temp_path.unlink(missing_ok=True)
        raise
