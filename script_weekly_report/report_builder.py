from copy import copy
from dataclasses import dataclass, field
from datetime import date
import os
from pathlib import Path
import re
import tempfile

from openpyxl import load_workbook
from openpyxl.styles import PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.filters import AutoFilter

from .settings import (
    DEFAULT_DATA_ROW_HEIGHT,
    INPUT_DIR,
    MED_SHEET_NAME,
    OUTPUT_DIR,
    WEEKLY_REPORT_TEMPLATE_PATH,
    YEAR_SECTIONS,
)


NO_FILL = PatternFill(fill_type=None)

CORE_HEADER_MARKERS = (
    "икз",
    "основание для заключения",
    "дата извещения",
    "нормативно-правовой акт",
    "мнн закупаемого",
    "нмцк",
    "поставщик",
    "№ контракта",
    "торговое наименование",
)


@dataclass
class WeeklyReportResult:
    output_excel_path: Path | None = None
    sheet_row_counts: dict[str, int] = field(default_factory=dict)
    warnings: list[str] = field(default_factory=list)
    uncached_formula_count: int = 0


def normalize_header(value):
    return " ".join(str(value or "").replace("\n", " ").split()).lower().replace("ё", "е")


def _has_act_number(text, number):
    return bool(re.search(rf"(?<!\d){re.escape(number)}(?!\d)", text))


def classify_npa(value):
    text = normalize_header(value)
    if not text:
        return None

    if _has_act_number(text, "1416"):
        return "1416"
    if _has_act_number(text, "1512"):
        has_vich = bool(re.search(r"\bвич\b", text))
        has_tub = bool(re.search(r"\bтуб\b", text))
        if has_vich and not has_tub:
            return "1512 вич"
        if has_tub and not has_vich:
            return "1512 туб"
        if has_vich:
            return "1512 вич"
    if _has_act_number(text, "545"):
        return "545"
    if _has_act_number(text, "916") or _has_act_number(text, "1688"):
        return "916 и 1688"

    return None


def find_source_publication_excel(input_dir=INPUT_DIR):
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


def find_source_sheet(workbook, expected_name):
    if expected_name in workbook.sheetnames:
        return workbook[expected_name]

    expected_norm = normalize_header(expected_name)
    for name in workbook.sheetnames:
        if normalize_header(name) == expected_norm:
            return workbook[name]

    return None


def build_column_mapping(source_sheet, template_sheet):
    source_headers = {}
    for col in range(1, source_sheet.max_column + 1):
        key = normalize_header(source_sheet.cell(1, col).value)
        if key and key not in source_headers:
            source_headers[key] = col

    mapping = []
    missing_headers = []
    for target_col in range(1, template_sheet.max_column + 1):
        raw_header = template_sheet.cell(1, target_col).value
        key = normalize_header(raw_header)
        source_col = source_headers.get(key)
        mapping.append((target_col, source_col))
        if source_col is None and raw_header not in (None, ""):
            missing_headers.append(str(raw_header).replace("\n", " "))

    return mapping, missing_headers


def find_core_column_indices(template_sheet):
    indices = []
    for col in range(1, template_sheet.max_column + 1):
        header = normalize_header(template_sheet.cell(1, col).value)
        if any(marker in header for marker in CORE_HEADER_MARKERS):
            indices.append(col)
    return indices


def find_npa_column_index(template_sheet):
    for col in range(1, template_sheet.max_column + 1):
        header = normalize_header(template_sheet.cell(1, col).value)
        if "нормативно-правовой акт" in header:
            return col
    return None


def is_meaningful_row(row_values, core_indices):
    check_indices = core_indices if core_indices else list(range(1, len(row_values) + 1))
    for col_index in check_indices:
        value = row_values[col_index - 1]
        if value is None:
            continue
        if isinstance(value, str) and not value.strip():
            continue
        return True
    return False


def capture_template_row_styles(sheet, template_row=2):
    styles = {}
    for col in range(1, sheet.max_column + 1):
        cell = sheet.cell(template_row, col)
        styles[col] = {
            "font": copy(cell.font) if cell.font else None,
            "fill": copy(cell.fill) if cell.fill else copy(NO_FILL),
            "border": copy(cell.border) if cell.border else None,
            "alignment": copy(cell.alignment) if cell.alignment else None,
            "number_format": cell.number_format,
            "protection": copy(cell.protection) if cell.protection else None,
        }
    return styles


def clear_sheet_below_header(sheet):
    if sheet.max_row > 1:
        sheet.delete_rows(2, sheet.max_row - 1)


def write_rows_to_sheet(
    target_sheet,
    rows,
    template_styles,
    preserve_fill=False,
    apply_autofilter=False,
):
    clear_sheet_below_header(target_sheet)

    for target_row_index, row_cells in enumerate(rows, start=2):
        target_sheet.row_dimensions[target_row_index].height = DEFAULT_DATA_ROW_HEIGHT
        for target_col, value, source_style_cell in row_cells:
            cell = target_sheet.cell(row=target_row_index, column=target_col, value=value)
            fallback = template_styles.get(target_col)

            if source_style_cell is not None:
                if source_style_cell.font:
                    cell.font = copy(source_style_cell.font)
                elif fallback and fallback["font"]:
                    cell.font = copy(fallback["font"])

                if preserve_fill and source_style_cell.fill and source_style_cell.fill.fill_type:
                    cell.fill = copy(source_style_cell.fill)
                else:
                    cell.fill = copy(NO_FILL)

                if source_style_cell.border and any(
                    side is not None and side.style
                    for side in (
                        source_style_cell.border.left,
                        source_style_cell.border.right,
                        source_style_cell.border.top,
                        source_style_cell.border.bottom,
                    )
                ):
                    cell.border = copy(source_style_cell.border)
                elif fallback and fallback["border"]:
                    cell.border = copy(fallback["border"])

                if source_style_cell.alignment:
                    cell.alignment = copy(source_style_cell.alignment)
                elif fallback and fallback["alignment"]:
                    cell.alignment = copy(fallback["alignment"])

                if source_style_cell.number_format and source_style_cell.number_format != "General":
                    cell.number_format = source_style_cell.number_format
                elif fallback and fallback["number_format"]:
                    cell.number_format = fallback["number_format"]

                if source_style_cell.hyperlink:
                    cell.hyperlink = copy(source_style_cell.hyperlink)
            elif fallback:
                if fallback["font"]:
                    cell.font = copy(fallback["font"])
                cell.fill = copy(NO_FILL)
                if fallback["border"]:
                    cell.border = copy(fallback["border"])
                if fallback["alignment"]:
                    cell.alignment = copy(fallback["alignment"])
                if fallback["number_format"]:
                    cell.number_format = fallback["number_format"]

    if apply_autofilter and rows:
        last_col = get_column_letter(target_sheet.max_column)
        last_row = len(rows) + 1
        target_sheet.auto_filter = AutoFilter(ref=f"A1:{last_col}{last_row}")
    else:
        target_sheet.auto_filter.ref = None


def clone_header_sheet(workbook, template_sheet, new_title, insert_index):
    new_sheet = workbook.create_sheet(title=new_title, index=insert_index)
    new_sheet.row_dimensions[1].height = template_sheet.row_dimensions[1].height
    for key, dim in template_sheet.column_dimensions.items():
        new_sheet.column_dimensions[key].width = dim.width

    for col in range(1, template_sheet.max_column + 1):
        src = template_sheet.cell(1, col)
        dst = new_sheet.cell(1, col, value=src.value)
        if src.font:
            dst.font = copy(src.font)
        if src.fill:
            dst.fill = copy(src.fill)
        if src.border:
            dst.border = copy(src.border)
        if src.alignment:
            dst.alignment = copy(src.alignment)
        if src.number_format:
            dst.number_format = src.number_format

    return new_sheet


def extract_sheet_rows(
    values_sheet,
    styles_sheet,
    mapping,
    core_indices,
    uncached_locations=None,
    sheet_name=None,
):
    extracted_rows = []
    uncached_formulas = 0

    source_cols = {source_col for _, source_col in mapping if source_col is not None}
    candidate_rows = sorted(
        {
            row_idx
            for (row_idx, col_idx), cell in values_sheet._cells.items()
            if row_idx >= 2 and col_idx in source_cols and cell.value not in (None, "")
        }
        | {
            row_idx
            for (row_idx, col_idx), cell in styles_sheet._cells.items()
            if row_idx >= 2 and col_idx in source_cols and cell.value not in (None, "")
        }
    )

    for row_index in candidate_rows:
        row_values = []
        row_cells = []
        row_uncached = 0

        for target_col, source_col in mapping:
            if source_col is None:
                row_values.append(None)
                row_cells.append((target_col, None, None))
                continue

            value_cell = values_sheet._cells.get((row_index, source_col))
            value = value_cell.value if value_cell is not None else None
            style_cell = styles_sheet._cells.get((row_index, source_col))
            raw_value = style_cell.value if style_cell is not None else None

            if isinstance(raw_value, str) and raw_value.startswith("=") and value is None:
                row_uncached += 1

            row_values.append(value)
            row_cells.append((target_col, value, style_cell))

        uncached_formulas += row_uncached
        meaningful = is_meaningful_row(row_values, core_indices)
        if row_uncached > 0 and uncached_locations is not None:
            effective_sheet = sheet_name or getattr(styles_sheet, "title", "") or "лист"
            uncached_locations.append((effective_sheet, row_index, not meaningful))

        if not meaningful:
            continue

        extracted_rows.append((row_index, row_values, row_cells))

    return extracted_rows, uncached_formulas


def save_workbook_atomically(workbook, workbook_path):
    target_path = Path(workbook_path)
    target_path.parent.mkdir(parents=True, exist_ok=True)
    fd, temp_name = tempfile.mkstemp(
        dir=str(target_path.parent),
        prefix=f".{target_path.stem}_",
        suffix=".tmp.xlsx",
    )
    os.close(fd)
    temp_path = Path(temp_name)
    try:
        workbook.save(temp_path)
        os.replace(temp_path, target_path)
    except Exception:
        temp_path.unlink(missing_ok=True)
        raise


def build_weekly_report(
    input_dir=INPUT_DIR,
    output_dir=OUTPUT_DIR,
    template_path=WEEKLY_REPORT_TEMPLATE_PATH,
    source_excel_path=None,
    output_excel_path=None,
    report_date=None,
):
    input_dir = Path(input_dir)
    output_dir = Path(output_dir)
    template_path = Path(template_path)
    result = WeeklyReportResult()

    if not template_path.exists():
        raise FileNotFoundError(f"не найден шаблон еженедельного отчета: {template_path}")

    if source_excel_path is None:
        source_excel_path = find_source_publication_excel(input_dir)
    else:
        source_excel_path = Path(source_excel_path)
        if not source_excel_path.exists():
            raise FileNotFoundError(f"не найден входной Excel-файл публикации: {source_excel_path}")

    values_wb = load_workbook(source_excel_path, data_only=True)
    styles_wb = load_workbook(source_excel_path, data_only=False)
    output_wb = load_workbook(template_path, data_only=False)

    total_written_rows = 0
    uncached_locations = []

    for section in YEAR_SECTIONS:
        source_name = section["source_sheet"]
        summary_name = section["summary_sheet"]
        values_ws = find_source_sheet(values_wb, source_name)
        styles_ws = find_source_sheet(styles_wb, source_name)

        if values_ws is None or styles_ws is None:
            result.warnings.append(f"во входной книге не найден лист «{source_name}»")
            continue

        summary_ws = output_wb[summary_name]
        template_styles = capture_template_row_styles(summary_ws, template_row=2)
        mapping, missing_headers = build_column_mapping(styles_ws, summary_ws)
        if missing_headers:
            result.warnings.append(
                f"лист «{source_name}»: не найдены колонки ({len(missing_headers)}): "
                f"{', '.join(missing_headers[:5])}"
            )

        core_indices = find_core_column_indices(summary_ws)
        npa_col_index = find_npa_column_index(summary_ws)
        extracted_rows, uncached = extract_sheet_rows(
            values_ws,
            styles_ws,
            mapping,
            core_indices,
            uncached_locations=uncached_locations,
            sheet_name=source_name,
        )
        result.uncached_formula_count += uncached

        all_row_cells = [row_cells for _, _, row_cells in extracted_rows]
        write_rows_to_sheet(
            summary_ws,
            all_row_cells,
            template_styles,
            preserve_fill=False,
            apply_autofilter=True,
        )
        result.sheet_row_counts[summary_name] = len(all_row_cells)
        total_written_rows += len(all_row_cells)

        grouped_rows = {key: [] for key in section["npa_sheets"]}
        other_rows = []

        for source_row_idx, row_values, row_cells in extracted_rows:
            npa_value = row_values[npa_col_index - 1] if npa_col_index else None
            npa_key = classify_npa(npa_value)
            if npa_key in grouped_rows:
                grouped_rows[npa_key].append(row_cells)
            else:
                other_rows.append(row_cells)
                result.warnings.append(
                    f"лист «{source_name}», строка {source_row_idx}: "
                    f"неизвестный НПА «{npa_value or 'пусто'}» (перенесено в «{section['other_sheet']}»)"
                )

        last_npa_sheet_name = None
        for npa_key, target_sheet_name in section["npa_sheets"].items():
            target_ws = output_wb[target_sheet_name]
            npa_styles = capture_template_row_styles(target_ws, template_row=2)
            rows_for_npa = grouped_rows[npa_key]
            write_rows_to_sheet(
                target_ws,
                rows_for_npa,
                npa_styles,
                preserve_fill=False,
                apply_autofilter=False,
            )
            result.sheet_row_counts[target_sheet_name] = len(rows_for_npa)
            last_npa_sheet_name = target_sheet_name

        if other_rows:
            insert_idx = (
                output_wb.sheetnames.index(last_npa_sheet_name) + 1
                if last_npa_sheet_name in output_wb.sheetnames
                else len(output_wb.sheetnames)
            )
            other_ws = clone_header_sheet(output_wb, summary_ws, section["other_sheet"], insert_idx)
            write_rows_to_sheet(
                other_ws,
                other_rows,
                template_styles,
                preserve_fill=False,
                apply_autofilter=False,
            )
            result.sheet_row_counts[section["other_sheet"]] = len(other_rows)

    med_values_ws = find_source_sheet(values_wb, MED_SHEET_NAME)
    med_styles_ws = find_source_sheet(styles_wb, MED_SHEET_NAME)
    if med_values_ws is not None and med_styles_ws is not None and MED_SHEET_NAME in output_wb.sheetnames:
        med_out_ws = output_wb[MED_SHEET_NAME]
        med_styles = capture_template_row_styles(med_out_ws, template_row=2)
        med_mapping, med_missing = build_column_mapping(med_styles_ws, med_out_ws)
        if med_missing:
            result.warnings.append(
                f"лист «{MED_SHEET_NAME}»: не найдены колонки ({len(med_missing)}): "
                f"{', '.join(med_missing[:5])}"
            )
        med_core_indices = find_core_column_indices(med_out_ws)
        med_extracted, med_uncached = extract_sheet_rows(
            med_values_ws,
            med_styles_ws,
            med_mapping,
            med_core_indices,
            uncached_locations=uncached_locations,
            sheet_name=MED_SHEET_NAME,
        )
        result.uncached_formula_count += med_uncached
        med_row_cells = [row_cells for _, _, row_cells in med_extracted]
        write_rows_to_sheet(
            med_out_ws,
            med_row_cells,
            med_styles,
            preserve_fill=True,
            apply_autofilter=False,
        )
        result.sheet_row_counts[MED_SHEET_NAME] = len(med_row_cells)
        total_written_rows += len(med_row_cells)
    else:
        result.warnings.append(f"во входной книге не найден лист «{MED_SHEET_NAME}»")
        if MED_SHEET_NAME in output_wb.sheetnames:
            clear_sheet_below_header(output_wb[MED_SHEET_NAME])
            result.sheet_row_counts[MED_SHEET_NAME] = 0

    if result.uncached_formula_count:
        location_parts = []
        if uncached_locations:
            by_sheet = {}
            for s_name, r_idx, dropped in uncached_locations:
                label = f"{r_idx} (строка пропущена)" if dropped else str(r_idx)
                by_sheet.setdefault(s_name, []).append(label)
            for s_name, row_labels in by_sheet.items():
                preview = ", ".join(row_labels[:10])
                if len(row_labels) > 10:
                    preview += f" и ещё {len(row_labels) - 10}"
                location_parts.append(f"лист «{s_name}», строки: {preview}")
        details_suffix = f" ({'; '.join(location_parts)})" if location_parts else ""
        result.warnings.append(
            f"найдено {result.uncached_formula_count} формул без сохраненного значения{details_suffix}; "
            "если в отчете есть пустые расчетные ячейки, открой и пересохрани исходную Публикацию в Excel"
        )

    if total_written_rows == 0:
        result.warnings.append("во входной книге не найдено данных для еженедельного отчета")
        return result

    if output_excel_path is None:
        today = report_date or date.today()
        output_dir.mkdir(parents=True, exist_ok=True)
        output_excel_path = output_dir / f"на {today.strftime('%d.%m.%Y')}.xlsx"
    else:
        output_excel_path = Path(output_excel_path)

    save_workbook_atomically(output_wb, output_excel_path)
    result.output_excel_path = output_excel_path
    return result
