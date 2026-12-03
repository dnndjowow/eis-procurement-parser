import copy
from dataclasses import dataclass, field
from pathlib import Path
import re

from openpyxl import load_workbook
from openpyxl.comments import Comment
from openpyxl.formula.tokenizer import Token, Tokenizer, TokenizerError
from openpyxl.formula.translate import Translator
from openpyxl.styles import PatternFill
from openpyxl.utils import column_index_from_string, get_column_letter
from openpyxl.worksheet.filters import AutoFilter

from excel_tools import (
    ensure_excel_is_closed,
    extract_notice_number,
    formula_inputs_changed,
    save_workbook_atomically,
)
from excel_layout import (
    PUBLICATION_SHEET_NAME,
    get_publication_sheets,
    is_publication_year_sheet,
)
from settings import (
    EXCEL_PATH,
    INPUT_DIR,
    MAIN_PUBLICATION_EXCEL_PATH,
    PUBLICATION_SYNC_LAST_COLUMN,
)


NOTICE_COLUMN_INDEX = 4
HEADER_ROW = 1
CHANGED_ROW_FILL = PatternFill(fill_type="solid", fgColor="FFFF00")


@dataclass
class PublicationImportResult:
    errors: list[str] = field(default_factory=list)
    copied_rows: int = 0
    copied_columns: int = 0


@dataclass
class PublicationFilterResult:
    errors: list[str] = field(default_factory=list)
    notice_count: int = 0
    filled_rows: int = 0


def find_input_excel_file(input_dir=INPUT_DIR):
    input_dir = Path(input_dir)
    if not input_dir.exists():
        raise FileNotFoundError(f"не найдена папка входных файлов: {input_dir}")

    excel_files = sorted(
        path
        for path in input_dir.glob("*.xlsx")
        if not path.name.startswith("~$") and not path.name.startswith("._")
    )
    if not excel_files:
        raise FileNotFoundError(
            f"в папке {input_dir.name}/ не найден Excel-файл публикации (.xlsx)"
        )
    if len(excel_files) > 1:
        names = ", ".join(path.name for path in excel_files)
        raise ValueError(
            f"в папке {input_dir.name}/ найдено несколько Excel-файлов ({names}); "
            "оставь один файл публикации"
        )

    return excel_files[0]


def _range_sheet_name(token):
    if token.type == Token.OPERAND and token.subtype == Token.RANGE and "!" in token.value:
        name, _, _ = token.value.rpartition("!")
        return name[1:-1].replace("''", "'") if name.startswith("'") and name.endswith("'") else name
    return None


def translate_row_formula(formula, column_letter, source_row, target_row, sheet_name=None):
    if not isinstance(formula, str) or not formula.startswith("=") or source_row == target_row:
        return formula

    try:
        translator = Translator(formula, origin=f"{column_letter}{source_row}")
        if sheet_name is None:
            return translator.translate_formula(f"{column_letter}{target_row}")
        # Only the publication row moves. Lookup sheets retain their original coordinates.
        parts = ["="]
        for token in translator.get_tokens():
            referenced_sheet = _range_sheet_name(token)
            value = token.value
            if token.subtype == Token.RANGE and (
                referenced_sheet is None or referenced_sheet.casefold() == sheet_name.casefold()
            ):
                value = Translator.translate_range(value, target_row - source_row, 0)
            parts.append(value)
        return "".join(parts)
    except Exception:
        return formula


def copy_cell_attributes(source_cell, target_cell):
    if source_cell.number_format:
        target_cell.number_format = source_cell.number_format
    if source_cell.font:
        target_cell.font = copy.copy(source_cell.font)
    if source_cell.fill:
        target_cell.fill = copy.copy(source_cell.fill)
    if source_cell.border:
        target_cell.border = copy.copy(source_cell.border)
    if source_cell.alignment:
        target_cell.alignment = copy.copy(source_cell.alignment)
    if source_cell.protection:
        target_cell.protection = copy.copy(source_cell.protection)
    target_cell.hyperlink = copy.copy(source_cell.hyperlink)
    target_cell.comment = copy.copy(source_cell.comment)


def find_last_header_column(sheet, header_row=HEADER_ROW):
    last_col = 1
    for col_index in range(1, sheet.max_column + 1):
        if sheet.cell(header_row, col_index).value not in (None, ""):
            last_col = col_index
    return last_col


def find_children_adult_total_columns(sheet, header_row=HEADER_ROW):
    bold_columns = set()
    for col_index in range(1, sheet.max_column + 1):
        header = " ".join(str(sheet.cell(header_row, col_index).value or "").replace("\n", " ").split()).lower()
        if "итого" in header and ("дети" in header or "взросл" in header):
            bold_columns.add(col_index)
    return bold_columns


def _extract_referenced_sheet_names(formula):
    try:
        tokens = Tokenizer(formula).items
    except TokenizerError:
        return []
    return list(dict.fromkeys(name for token in tokens if (name := _range_sheet_name(token))))


def _formula_references_missing_sheet(formula, available_sheets):
    return any(name not in available_sheets for name in _extract_referenced_sheet_names(formula))


def copy_selected_rows_sheet(
    source_sheet,
    target_workbook,
    target_sheet_name,
    row_numbers,
    target_index=None,
    last_column=None,
    highlight_rows=False,
    source_values_sheet=None,
    warnings=None,
):
    if target_sheet_name in target_workbook.sheetnames:
        if target_index is None:
            target_index = target_workbook.sheetnames.index(target_sheet_name)
        del target_workbook[target_sheet_name]
    elif target_index is None:
        target_index = len(target_workbook.sheetnames)

    target_sheet = target_workbook.create_sheet(target_sheet_name, target_index)
    target_sheet.sheet_state = source_sheet.sheet_state
    copy_sheet_properties(source_sheet, target_sheet)
    clear_sheet_freeze_panes(target_sheet)

    for key, source_dimension in source_sheet.column_dimensions.items():
        target_dimension = target_sheet.column_dimensions[key]
        copy_dimension_attrs(
            source_dimension,
            target_dimension,
            ("width", "hidden", "outlineLevel", "collapsed", "bestFit"),
        )

    selected_rows = [HEADER_ROW] + sorted({int(row) for row in row_numbers if int(row) > HEADER_ROW})
    max_col = source_sheet.max_column
    last_table_col = find_last_header_column(source_sheet, HEADER_ROW)
    bold_total_columns = find_children_adult_total_columns(source_sheet, HEADER_ROW)

    # Copy any external dependency sheets (e.g. 'Справочник') referenced by formulas in selected rows
    # when those sheets exist in the source workbook so formulas recalculate accurately in the output file.
    source_workbook = getattr(source_sheet, "parent", None)
    available_sheets = set(target_workbook.sheetnames) | {target_sheet_name}
    if source_workbook is not None:
        needed_external_sheets = []
        for source_row in selected_rows:
            if source_row <= HEADER_ROW:
                continue
            for col_index in range(1, max_col + 1):
                raw_val = source_sheet.cell(source_row, col_index).value
                if isinstance(raw_val, str) and raw_val.startswith("="):
                    for ref_sheet in _extract_referenced_sheet_names(raw_val):
                        if (
                            ref_sheet not in available_sheets
                            and ref_sheet in source_workbook.sheetnames
                            and ref_sheet not in needed_external_sheets
                        ):
                            needed_external_sheets.append(ref_sheet)
        for ext_name in needed_external_sheets:
            copy_sheet_between_workbooks(source_workbook[ext_name], target_workbook, ext_name)
            available_sheets.add(ext_name)

    for target_row, source_row in enumerate(selected_rows, start=1):
        if source_row in source_sheet.row_dimensions:
            copy_dimension_attrs(
                source_sheet.row_dimensions[source_row],
                target_sheet.row_dimensions[target_row],
                ("height", "outlineLevel", "collapsed"),
            )
        target_sheet.row_dimensions[target_row].hidden = False

        for col_index in range(1, max_col + 1):
            source_cell = source_sheet.cell(source_row, col_index)
            value = source_cell.value
            unresolved_external_note = None
            if source_row > HEADER_ROW and isinstance(value, str) and value.startswith("="):
                if _formula_references_missing_sheet(value, available_sheets):
                    cached_val = (
                        source_values_sheet.cell(source_row, col_index).value
                        if source_values_sheet is not None
                        else None
                    )
                    is_stale = (
                        source_values_sheet is not None
                        and formula_inputs_changed(source_cell, source_values_sheet)
                    )
                    if cached_val is not None and not is_stale:
                        value = cached_val
                    else:
                        reason = "кэш устарел после изменения строки" if is_stale else "нет кэша формулы"
                        unresolved_external_note = (
                            f"Внимание: исходная формула ({value}) ссылалась на отсутствующий лист "
                            f"({reason}); проверьте значение вручную"
                        )
                        value = None
                        if warnings is not None:
                            warnings.append(
                                f"{target_sheet_name}!{get_column_letter(col_index)}{target_row}: "
                                f"{unresolved_external_note}"
                            )
                else:
                    value = translate_row_formula(
                        value,
                        get_column_letter(col_index),
                        source_row,
                        target_row,
                        sheet_name=source_sheet.title,
                    )

            target_cell = target_sheet.cell(row=target_row, column=col_index, value=value)
            copy_cell_attributes(source_cell, target_cell)
            if unresolved_external_note is not None:
                target_cell.comment = Comment(unresolved_external_note, "EIS Parser")
            if highlight_rows and target_row > HEADER_ROW and col_index <= last_table_col:
                target_cell.fill = copy.copy(CHANGED_ROW_FILL)
            if target_row > HEADER_ROW and col_index in bold_total_columns and target_cell.font:
                font = copy.copy(target_cell.font)
                font.bold = True
                target_cell.font = font

    last_row = len(selected_rows)
    effective_last_col = last_column or get_column_letter(max(last_table_col, 1))
    target_sheet.auto_filter = AutoFilter(ref=f"A1:{effective_last_col}{last_row}")
    return target_sheet


def copy_main_publication_to_shapka(
    source_path=MAIN_PUBLICATION_EXCEL_PATH,
    target_path=EXCEL_PATH,
    target_sheet_name=PUBLICATION_SHEET_NAME,
):
    source_path = Path(source_path)
    target_path = Path(target_path)
    result = PublicationImportResult()

    try:
        ensure_excel_is_closed(source_path)
        ensure_excel_is_closed(target_path)
    except RuntimeError as e:
        result.errors.append(str(e))
        return result

    if not source_path.exists():
        result.errors.append(f"не найден файл основной таблицы: {source_path}")
        return result
    if not target_path.exists():
        result.errors.append(f"не найден файл Shapka_New: {target_path}")
        return result

    source_wb = load_workbook(source_path)
    target_wb = load_workbook(target_path)

    source_sheets = [
        sheet
        for sheet in source_wb.worksheets
        if is_publication_year_sheet(sheet.title)
    ]
    if not source_sheets:
        result.errors.append(f"не найдены годовые листы публикации в {source_path.name}")
        return result

    remove_target_publication_sheets(target_wb, target_sheet_name)
    for index, source_sheet in enumerate(source_sheets):
        copy_sheet_between_workbooks(source_sheet, target_wb, source_sheet.title, target_index=index)

    save_workbook_atomically(target_wb, target_path)

    result.copied_rows = sum(sheet.max_row for sheet in source_sheets)
    result.copied_columns = max(sheet.max_column for sheet in source_sheets)
    return result


def remove_target_publication_sheets(target_workbook, old_publication_sheet_name):
    for sheet_name in list(target_workbook.sheetnames):
        if sheet_name == old_publication_sheet_name or is_publication_year_sheet(sheet_name):
            del target_workbook[sheet_name]


def copy_sheet_between_workbooks(source_sheet, target_workbook, target_sheet_name, target_index=None):
    if target_sheet_name in target_workbook.sheetnames:
        if target_index is None:
            target_index = target_workbook.sheetnames.index(target_sheet_name)
        del target_workbook[target_sheet_name]
    elif target_index is None:
        target_index = len(target_workbook.sheetnames)

    target_sheet = target_workbook.create_sheet(target_sheet_name, target_index)
    target_sheet.sheet_state = source_sheet.sheet_state

    copy_sheet_properties(source_sheet, target_sheet)
    copy_dimensions(source_sheet, target_sheet)
    copy_cells(source_sheet, target_sheet)
    copy_merged_cells(source_sheet, target_sheet)


def clear_sheet_freeze_panes(sheet):
    from openpyxl.worksheet.views import Selection

    sheet.freeze_panes = None
    for sheet_view in sheet.views.sheetView:
        sheet_view.pane = None
        sheet_view.selection = [Selection(activeCell="A1", sqref="A1")]


def copy_sheet_properties(source_sheet, target_sheet):
    target_sheet.sheet_format = copy.copy(source_sheet.sheet_format)
    target_sheet.sheet_properties = copy.copy(source_sheet.sheet_properties)
    target_sheet.page_margins = copy.copy(source_sheet.page_margins)
    target_sheet.page_setup = copy.copy(source_sheet.page_setup)
    target_sheet.print_options = copy.copy(source_sheet.print_options)
    if hasattr(source_sheet, "header_footer") and hasattr(target_sheet, "header_footer"):
        target_sheet.header_footer = copy.copy(source_sheet.header_footer)
    target_sheet.freeze_panes = source_sheet.freeze_panes
    target_sheet.auto_filter = copy.copy(source_sheet.auto_filter)

    if source_sheet.sheet_view:
        copy_sheet_view(source_sheet, target_sheet)

    target_sheet.print_area = source_sheet.print_area
    target_sheet.sheet_properties.tabColor = source_sheet.sheet_properties.tabColor


def copy_sheet_view(source_sheet, target_sheet):
    for attr in (
        "showGridLines",
        "showRowColHeaders",
        "showZeros",
        "rightToLeft",
        "tabSelected",
        "zoomScale",
        "zoomScaleNormal",
        "view",
    ):
        try:
            setattr(target_sheet.sheet_view, attr, copy.copy(getattr(source_sheet.sheet_view, attr)))
        except AttributeError:
            continue


def copy_dimensions(source_sheet, target_sheet):
    for key, source_dimension in source_sheet.column_dimensions.items():
        target_dimension = target_sheet.column_dimensions[key]
        copy_dimension_attrs(
            source_dimension,
            target_dimension,
            ("width", "hidden", "outlineLevel", "collapsed", "bestFit", "style"),
        )

    for key, source_dimension in source_sheet.row_dimensions.items():
        target_dimension = target_sheet.row_dimensions[key]
        copy_dimension_attrs(
            source_dimension,
            target_dimension,
            ("height", "hidden", "outlineLevel", "collapsed", "style"),
        )


def copy_dimension_attrs(source_dimension, target_dimension, attrs):
    for attr in attrs:
        try:
            setattr(target_dimension, attr, copy.copy(getattr(source_dimension, attr)))
        except AttributeError:
            continue


def copy_cells(source_sheet, target_sheet):
    for row in source_sheet.iter_rows():
        for source_cell in row:
            target_cell = target_sheet.cell(
                row=source_cell.row,
                column=source_cell.column,
                value=source_cell.value,
            )

            if source_cell.number_format:
                target_cell.number_format = source_cell.number_format
            if source_cell.font:
                target_cell.font = copy.copy(source_cell.font)
            if source_cell.fill:
                target_cell.fill = copy.copy(source_cell.fill)
            if source_cell.border:
                target_cell.border = copy.copy(source_cell.border)
            if source_cell.alignment:
                target_cell.alignment = copy.copy(source_cell.alignment)
            if source_cell.protection:
                target_cell.protection = copy.copy(source_cell.protection)
            target_cell.hyperlink = copy.copy(source_cell.hyperlink)
            target_cell.comment = copy.copy(source_cell.comment)


def copy_merged_cells(source_sheet, target_sheet):
    for merged_range in source_sheet.merged_cells.ranges:
        target_sheet.merge_cells(str(merged_range))


def apply_publication_changed_filter(
    notice_numbers,
    workbook_path=EXCEL_PATH,
    sheet_name=PUBLICATION_SHEET_NAME,
    last_column=PUBLICATION_SYNC_LAST_COLUMN,
):
    result = PublicationFilterResult(notice_count=len(set(notice_numbers)))
    workbook_path = Path(workbook_path)

    try:
        ensure_excel_is_closed(workbook_path)
    except RuntimeError as e:
        result.errors.append(str(e))
        return result

    wb = load_workbook(workbook_path)
    publication_sheets = get_publication_sheets(wb)
    if not publication_sheets:
        result.errors.append(f"не найдены годовые листы публикации в {workbook_path.name}")
        return result

    notice_numbers = sorted(set(notice_numbers))

    for sheet in publication_sheets:
        last_row = max(sheet.max_row, find_last_notice_row(sheet))
        if notice_numbers:
            apply_changed_notice_filter(sheet, notice_numbers, last_column, last_row)
            apply_changed_notice_row_visibility(sheet, notice_numbers, last_row)
            result.filled_rows += apply_changed_row_fill(sheet, notice_numbers, last_column, last_row)
        else:
            sheet.auto_filter = AutoFilter(ref=f"A1:{last_column}{last_row}")
            reset_row_visibility(sheet, last_row)

    save_workbook_atomically(wb, workbook_path)
    return result


def find_last_notice_row(sheet):
    last_row = HEADER_ROW

    for row in range(2, sheet.max_row + 1):
        if extract_notice_number(sheet.cell(row, NOTICE_COLUMN_INDEX).value):
            last_row = row

    return last_row


def apply_changed_notice_filter(sheet, notice_numbers, last_column, last_row):
    sheet.auto_filter = AutoFilter(ref=f"A1:{last_column}{last_row}")
    sheet.auto_filter.add_filter_column(
        NOTICE_COLUMN_INDEX - 1,
        sorted(set(notice_numbers)),
    )


def apply_changed_notice_row_visibility(sheet, notice_numbers, last_row):
    notice_numbers = set(notice_numbers)
    sheet.row_dimensions[HEADER_ROW].hidden = False

    for row in range(HEADER_ROW + 1, last_row + 1):
        notice_number = extract_notice_number(sheet.cell(row, NOTICE_COLUMN_INDEX).value)
        sheet.row_dimensions[row].hidden = notice_number not in notice_numbers


def apply_changed_row_fill(sheet, notice_numbers, last_column, last_row):
    notice_numbers = set(notice_numbers)
    last_column_index = column_index_from_string(last_column)
    filled_rows = 0

    for row in range(HEADER_ROW + 1, last_row + 1):
        notice_number = extract_notice_number(sheet.cell(row, NOTICE_COLUMN_INDEX).value)
        if notice_number not in notice_numbers:
            continue

        filled_rows += 1
        for column in range(1, last_column_index + 1):
            sheet.cell(row, column).fill = CHANGED_ROW_FILL

    return filled_rows


def reset_row_visibility(sheet, last_row):
    for row in range(HEADER_ROW, last_row + 1):
        sheet.row_dimensions[row].hidden = False
