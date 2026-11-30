from dataclasses import dataclass, field
from datetime import date, datetime, timedelta
import re

from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.views import Selection

from excel_layout import MZ543_SHEET_NAME
from excel_tools import get_date_value, get_number_value, normalize_header
from journal_register import get_public_value
from settings import (
    DATE_CELL_FORMAT,
    FULL_CONTRACT_PRICE_FIELD,
    FULL_EIS_CONTRACT_PRICE_FIELD,
)


NPA_HEADER = (
    "Нормативно-правовой акт, в рамках которого осуществляется "
    "централизованная закупка лекарственных препаратов"
)
MNN_HEADER = "МНН закупаемого лекарственного препарата"
UNIT_HEADER = "единица измерения"

STAGE_ROMAN_NAMES = ("I", "II", "III", "IV", "V", "VI", "VII", "VIII", "IX")
STAGE_COLUMN_HEADERS = (
    "I этап",
    "II этап",
    "III эт",
    "IV эт",
    "V эт",
    "VI эт",
    "VII эт",
    "VIII эт",
    "IX эт",
)
MAIN_COLUMN_HEADERS = (
    "Наименование программы",
    "Номер контракта",
    "Дата контракта",
    "МНН",
    "Единицы измерения",
    "Количество общее",
    "Цена контракта",
)
ALL_COLUMN_HEADERS = MAIN_COLUMN_HEADERS + STAGE_COLUMN_HEADERS

MZ543_SECTIONS = (
    {
        "key": "545",
        "default_label": "ПП РФ №545",
        "total_label": "ИТОГО: ПП РФ 545",
    },
    {
        "key": "1416",
        "default_label": "ПП РФ №1416",
        "total_label": "ИТОГО: ПП РФ №1416",
    },
    {
        "key": "916_1688",
        "default_label": "ПП РФ №916",
        "total_label": "ИТОГО: ПП РФ №1688 и 916",
    },
    {
        "key": "1512_vich",
        "default_label": "ПП РФ №1512 ВИЧ, гепатит В,С",
        "total_label": "ИТОГО: ПП РФ №1512 ВИЧ, гепатит В,С",
    },
    {
        "key": "1512_tub",
        "default_label": "ПП РФ №1512 ТУБ",
        "total_label": "ИТОГО: ПП РФ №1512 ТУБ",
    },
    {
        "key": "fku",
        "default_label": "ФКУ",
        "total_label": "Обеспечение ФКУ",
    },
)

OTHER_SECTION = {
    "key": "other",
    "default_label": "Прочие",
    "total_label": "ИТОГО: Прочие",
}

COLUMN_WIDTHS = {
    "A": 27.0,
    "B": 30.0,
    "C": 13.0,
    "D": 50.0,
    "E": 12.0,
    "F": 18.0,
    "G": 19.0,
    "H": 13.0,
    "I": 13.0,
    "J": 13.0,
    "K": 13.0,
    "L": 13.0,
    "M": 13.0,
    "N": 13.0,
    "O": 13.0,
    "P": 13.0,
}

NUMBER_FORMAT_AMOUNT = "#,##0.00"

FONT_REGULAR = Font(name="Times New Roman", size=10, bold=False, color="000000")
FONT_BOLD = Font(name="Times New Roman", size=10, bold=True, color="000000")

FILL_NONE = PatternFill(fill_type=None)
FILL_STAGE_HEADER = PatternFill(fill_type="solid", fgColor="E2EFDA")
FILL_SUBTOTAL = PatternFill(fill_type="solid", fgColor="D9E1F2")
FILL_GRAND_TOTAL = PatternFill(fill_type="solid", fgColor="FFF2CC")

THIN_SIDE = Side(style="thin", color="000000")
MEDIUM_SIDE = Side(style="medium", color="000000")

BORDER_THIN = Border(left=THIN_SIDE, right=THIN_SIDE, top=THIN_SIDE, bottom=THIN_SIDE)
ALIGN_CENTER = Alignment(horizontal="center", vertical="center", wrap_text=True)
ALIGN_LEFT = Alignment(horizontal="left", vertical="center", wrap_text=True)


@dataclass
class Mz543Entry:
    program_key: str
    program_label: str
    is_zk: bool = False
    contract_number: object = None
    contract_date: object = None
    mnn: object = None
    unit: object = None
    quantity: object = None
    price: object = None
    stage_dates: list[object] = field(default_factory=list)
    warnings: list[str] = field(default_factory=list)


@dataclass
class Mz543ReportResult:
    sheet_name: str
    entries_count: int
    week_start: date
    week_end: date
    warnings: list[str] = field(default_factory=list)


def classify_mz543_program(npa_value, eis_url=None):
    raw_text = " ".join(str(npa_value or "").split())
    text = normalize_header(raw_text).replace("ё", "е")
    is_zk = bool(re.search(r"(?:^|[^а-яa-z0-9])зк(?:$|[^а-яa-z0-9])", text)) or (
        "/notice/zk" in str(eis_url or "").lower()
    )
    suffix = " ЗК" if is_zk else ""

    if "545" in text:
        return "545", f"ПП РФ №545{suffix}", is_zk
    if "1416" in text:
        return "1416", f"ПП РФ №1416{suffix}", is_zk
    if "1688" in text:
        return "916_1688", f"ПП РФ №1688{suffix}", is_zk
    if "916" in text:
        return "916_1688", f"ПП РФ №916{suffix}", is_zk
    if "1512" in text and "вич" in text:
        return "1512_vich", f"ПП РФ №1512 ВИЧ, гепатит В,С{suffix}", is_zk
    if "1512" in text and "туб" in text:
        return "1512_tub", f"ПП РФ №1512 ТУБ{suffix}", is_zk
    if "фку" in text:
        return "fku", "ФКУ", is_zk

    fallback_label = raw_text or "Прочие"
    return "other", fallback_label, is_zk


def resolve_reporting_week(contract_dates=None, today=None):
    valid_dates = []
    for item in contract_dates or []:
        if isinstance(item, datetime):
            valid_dates.append(item.date())
        elif isinstance(item, date):
            valid_dates.append(item)

    reference_date = max(valid_dates) if valid_dates else (today or date.today())
    # Reporting week runs Friday (weekday=4) through Thursday (weekday=3).
    days_since_friday = (reference_date.weekday() - 4) % 7
    week_start = reference_date - timedelta(days=days_since_friday)
    week_end = week_start + timedelta(days=6)
    return week_start, week_end


def _safe_get_public_value(public_sheet, row, header, public_values_sheet=None):
    try:
        return get_public_value(public_sheet, row, header, public_values_sheet)
    except ValueError:
        return None


def _normalize_excel_number(value):
    if value is None:
        return None
    if isinstance(value, float) and value.is_integer():
        return int(value)
    return value


def _extract_quantity(public_sheet, row, data, public_values_sheet=None):
    total_qty = get_number_value(data, "Общее количество товара")
    if total_qty is not None:
        return _normalize_excel_number(total_qty)

    stage_quantities = []
    for stage in STAGE_ROMAN_NAMES:
        value = get_number_value(data, f"Количество товара по {stage} этапу")
        if value is not None:
            stage_quantities.append(value)
    if stage_quantities:
        return _normalize_excel_number(round(sum(stage_quantities), 4))

    public_qty = _safe_get_public_value(public_sheet, row, "AP", public_values_sheet)
    parsed_public = get_number_value({"qty": public_qty}, "qty")
    if parsed_public is not None:
        return _normalize_excel_number(parsed_public)

    return None


def _extract_full_price(data):
    for key in (
        FULL_CONTRACT_PRICE_FIELD,
        "Цена контракта",
        FULL_EIS_CONTRACT_PRICE_FIELD,
        "Цена контракта ЕИС",
    ):
        raw = data.get(key)
        if raw in (None, ""):
            continue
        parsed = get_number_value({key: raw}, key)
        if parsed is not None:
            return _normalize_excel_number(parsed)
    return None


def _extract_stage_dates(data):
    stage_dates = []
    for stage in STAGE_ROMAN_NAMES:
        field_name = f"Срок поставки по {stage} этапу"
        raw = data.get(field_name)
        if raw in (None, ""):
            continue
        parsed = get_date_value({field_name: raw}, field_name)
        stage_dates.append(parsed if parsed is not None else raw)
    return stage_dates[: len(STAGE_COLUMN_HEADERS)]


def build_mz543_entry(public_sheet, row, data, public_values_sheet=None):
    warnings = []
    npa_value = _safe_get_public_value(public_sheet, row, NPA_HEADER, public_values_sheet)
    program_key, program_label, is_zk = classify_mz543_program(
        npa_value,
        eis_url=data.get("URL страницы"),
    )
    if program_key == "other":
        warnings.append(
            f"{MZ543_SHEET_NAME}: неизвестная программа/НПА «{npa_value or 'пусто'}» "
            "(отнесено в раздел «Прочие»)"
        )

    raw_date = data.get("Дата заключения контракта")
    parsed_date = get_date_value({"Дата заключения контракта": raw_date}, "Дата заключения контракта")
    contract_date = parsed_date if parsed_date is not None else raw_date

    mnn = _safe_get_public_value(public_sheet, row, MNN_HEADER, public_values_sheet)
    if mnn in (None, ""):
        mnn = data.get("МНН")

    unit = data.get("Единица измерения")
    if unit in (None, ""):
        unit = _safe_get_public_value(public_sheet, row, UNIT_HEADER, public_values_sheet)

    return Mz543Entry(
        program_key=program_key,
        program_label=program_label,
        is_zk=is_zk,
        contract_number=data.get("Номер контракта"),
        contract_date=contract_date,
        mnn=mnn,
        unit=unit,
        quantity=_extract_quantity(public_sheet, row, data, public_values_sheet),
        price=_extract_full_price(data),
        stage_dates=_extract_stage_dates(data),
        warnings=warnings,
    )


def _apply_header_borders(sheet):
    total_cols = len(ALL_COLUMN_HEADERS)
    # Row 1: A1:G1 no borders (title), H1:P1 thin borders
    for col in range(8, total_cols + 1):
        sheet.cell(1, col).border = BORDER_THIN

    # Row 2: A2:G2 medium top/outer left, thin inner; H2:P2 thin borders + green fill
    for col in range(1, total_cols + 1):
        cell = sheet.cell(2, col)
        if col <= 7:
            left = MEDIUM_SIDE if col == 1 else THIN_SIDE
            cell.border = Border(left=left, right=THIN_SIDE, top=MEDIUM_SIDE, bottom=THIN_SIDE)
            cell.fill = FILL_NONE
        else:
            cell.border = BORDER_THIN
            cell.fill = FILL_STAGE_HEADER


def _style_data_row(sheet, row_index):
    total_cols = len(ALL_COLUMN_HEADERS)
    for col in range(1, total_cols + 1):
        cell = sheet.cell(row_index, col)
        cell.font = FONT_REGULAR
        cell.fill = FILL_NONE
        cell.border = BORDER_THIN
        cell.alignment = ALIGN_LEFT if col == 4 else ALIGN_CENTER

        if col == 3 or col >= 8:
            cell.number_format = DATE_CELL_FORMAT
        elif col in (6, 7):
            cell.number_format = NUMBER_FORMAT_AMOUNT
        elif col == 2:
            cell.number_format = "@"


def _style_subtotal_row(sheet, row_index, is_grand_total=False):
    total_cols = len(ALL_COLUMN_HEADERS)
    fill = FILL_GRAND_TOTAL if is_grand_total else FILL_SUBTOTAL
    for col in range(1, total_cols + 1):
        cell = sheet.cell(row_index, col)
        cell.font = FONT_BOLD if col <= 7 else FONT_REGULAR
        cell.fill = fill
        cell.alignment = ALIGN_CENTER
        if is_grand_total and col <= 7:
            left = MEDIUM_SIDE if col == 1 else THIN_SIDE
            cell.border = Border(left=left, right=THIN_SIDE, top=MEDIUM_SIDE, bottom=MEDIUM_SIDE)
        else:
            cell.border = BORDER_THIN

        if col in (6, 7):
            cell.number_format = NUMBER_FORMAT_AMOUNT
        elif col == 3 or col >= 8:
            cell.number_format = DATE_CELL_FORMAT


def write_mz543_report(workbook, entries, today=None, sheet_name=MZ543_SHEET_NAME):
    if sheet_name in workbook.sheetnames:
        target_index = workbook.sheetnames.index(sheet_name)
        del workbook[sheet_name]
        sheet = workbook.create_sheet(title=sheet_name, index=target_index)
    else:
        sheet = workbook.create_sheet(title=sheet_name)

    week_start, week_end = resolve_reporting_week(
        contract_dates=[entry.contract_date for entry in entries],
        today=today,
    )

    # Row 1: merged titles
    sheet.merge_cells("A1:G1")
    sheet.merge_cells("H1:P1")
    title_cell = sheet["A1"]
    title_cell.value = (
        "Еженедельный отчет по количеству заключенных государственных контрактов "
        f"с {week_start.strftime('%d.%m.%Y')} по {week_end.strftime('%d.%m.%Y')}"
    )
    title_cell.font = FONT_REGULAR
    title_cell.alignment = ALIGN_CENTER

    delivery_header_cell = sheet["H1"]
    delivery_header_cell.value = "Срок поставки"
    delivery_header_cell.font = FONT_BOLD
    delivery_header_cell.alignment = ALIGN_CENTER
    sheet.row_dimensions[1].height = 21

    # Row 2: column headers
    for col, header in enumerate(ALL_COLUMN_HEADERS, start=1):
        cell = sheet.cell(2, col, value=header)
        cell.font = FONT_REGULAR
        cell.alignment = ALIGN_CENTER
    sheet.row_dimensions[2].height = 31
    _apply_header_borders(sheet)

    # Group entries by section key, placing regular contracts before ЗК within each section
    grouped = {}
    warnings = []
    for entry in entries:
        grouped.setdefault(entry.program_key, []).append(entry)
        warnings.extend(entry.warnings)

    sections_to_render = list(MZ543_SECTIONS)
    if grouped.get("other"):
        # Insert "Прочие" right before "ФКУ" so no contract is ever silently dropped
        sections_to_render.insert(len(sections_to_render) - 1, OTHER_SECTION)

    current_row = 3
    subtotal_rows = []

    for section in sections_to_render:
        section_entries = grouped.get(section["key"], [])
        section_entries = sorted(section_entries, key=lambda item: (1 if item.is_zk else 0))

        start_row = current_row
        if section_entries:
            for entry in section_entries:
                sheet.cell(current_row, 1, value=entry.program_label)
                if entry.contract_number not in (None, ""):
                    sheet.cell(current_row, 2, value=str(entry.contract_number))
                if entry.contract_date not in (None, ""):
                    sheet.cell(current_row, 3, value=entry.contract_date)
                if entry.mnn not in (None, ""):
                    sheet.cell(current_row, 4, value=entry.mnn)
                if entry.unit not in (None, ""):
                    sheet.cell(current_row, 5, value=entry.unit)
                if entry.quantity not in (None, ""):
                    sheet.cell(current_row, 6, value=entry.quantity)
                if entry.price not in (None, ""):
                    sheet.cell(current_row, 7, value=entry.price)
                for stage_offset, stage_date in enumerate(entry.stage_dates):
                    if stage_date not in (None, ""):
                        sheet.cell(current_row, 8 + stage_offset, value=stage_date)
                _style_data_row(sheet, current_row)
                sheet.row_dimensions[current_row].height = 32
                current_row += 1
        else:
            # Keep 1 clean placeholder row per empty program section so structure & formulas stay intact
            sheet.cell(current_row, 1, value=section["default_label"])
            _style_data_row(sheet, current_row)
            sheet.row_dimensions[current_row].height = 18
            current_row += 1

        end_row = current_row - 1
        sheet.cell(current_row, 1, value=section["total_label"])
        sheet.cell(current_row, 7, value=f"=SUM(G{start_row}:G{end_row})")
        _style_subtotal_row(sheet, current_row, is_grand_total=False)
        sheet.row_dimensions[current_row].height = 18
        subtotal_rows.append(current_row)
        current_row += 1

    # Grand total row
    sheet.cell(current_row, 1, value="ИТОГО:")
    sheet.cell(current_row, 7, value="=" + "+".join(f"G{row_idx}" for row_idx in subtotal_rows))
    _style_subtotal_row(sheet, current_row, is_grand_total=True)
    sheet.row_dimensions[current_row].height = 20

    # Column widths & clean sheet view (gridlines enabled, no freeze panes / no orphan pane selections)
    for col_letter, width in COLUMN_WIDTHS.items():
        sheet.column_dimensions[col_letter].width = width

    sheet.freeze_panes = None
    for sheet_view in sheet.views.sheetView:
        sheet_view.showGridLines = True
        sheet_view.pane = None
        sheet_view.selection = [Selection(activeCell="A1", sqref="A1")]

    return Mz543ReportResult(
        sheet_name=sheet_name,
        entries_count=len(entries),
        week_start=week_start,
        week_end=week_end,
        warnings=warnings,
    )
