import argparse
import re
import sys
from pathlib import Path

if __package__ in (None, ""):
    sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
    __package__ = "script_zakupki"

from .eis_client import fetch_purchase_data, find_notice_by_ikz
from .excel_writer import (
    clear_publication_data_rows,
    get_financing_years,
    get_year_sheet,
    get_year_sheets,
    is_multiyear_data,
    load_or_create_workbook,
    save_workbook_atomically,
    write_purchase_row,
)
from .logging_utils import TeeOutput, create_log_path, make_run_timestamp
from .settings import (
    BASE_DIR,
    INPUT_DIR,
    OUTPUT_DIR,
    TARGET_YEAR,
    ZAKUPKI_TEMPLATE_PATH,
)
from .word_parser import iter_docx_files, parse_purchase_word


STAGE_TO_COLUMNS_BY_YEAR = {
    2026: {
        "I": ("AQ", "BA", "BE"),
        "II": ("AR", "BB", "BG"),
        "III": ("AS", "BC", "BI"),
        "IV": ("AT", "BD", "BK"),
    },
    2027: {
        "I": ("AQ", "BB", "BG"),
        "II": ("AR", "BC", "BI"),
        "III": ("AS", "BD", "BK"),
        "IV": ("AT", "BE", "BM"),
        "V": ("AU", "BF", "BO"),
    },
}

TOTAL_COLUMNS_BY_YEAR = {
    2026: {"children": "AU", "adults": "AW"},
    2027: {"children": "AV", "adults": "AX"},
}

STAGE_OUTPUT_COLUMNS_BY_YEAR = {
    2026: [
        "AQ", "AR", "AS", "AT",
        "AU", "AW",
        "BA", "BB", "BC", "BD",
        "BE", "BG", "BI", "BK",
    ],
    2027: [
        "AQ", "AR", "AS", "AT", "AU",
        "AV", "AX",
        "BB", "BC", "BD", "BE", "BF",
        "BG", "BI", "BK", "BM", "BO",
    ],
}


BASE_COLUMN_SHIFT_BY_YEAR = {
    2027: {
        "BM": "BQ",
        "BN": "BR",
        "BO": "BS",
        "BP": "BT",
        "BQ": "BU",
        "BR": "BV",
        "BS": "BW",
        "BT": "BX",
        "BU": "BY",
        "BV": "BZ",
        "BW": "CA",
        "BX": "CB",
        "BY": "CC",
        "BZ": "CD",
        "CA": "CE",
        "CB": "CF",
        "CC": "CG",
        "CD": "CH",
        "CE": "CI",
        "CF": "CJ",
        "CG": "CK",
        "CH": "CL",
        "CI": "CM",
        "CJ": "CN",
        "CK": "CO",
        "CL": "CP",
        "CM": "CQ",
        "CN": "CR",
        "CO": "CS",
        "CP": "CT",
        "CQ": "CU",
        "CR": "CV",
        "CS": "CW",
        "CT": "CX",
        "CU": "CY",
        "CV": "CZ",
        "CW": "DA",
        "CX": "DB",
        "CY": "DE",
        "CZ": "DF",
        "DA": "DG",
        "DB": "DH",
        "DC": "DI",
        "DD": "DJ",
        "DE": "DK",
        "DF": "DL",
        "DG": "DM",
        "DH": "DN",
    },
}


def collect_word_files(files_dir, word_paths):
    if word_paths:
        return [Path(path) for path in word_paths]

    return iter_docx_files(files_dir)


def build_purchase_rows(word_data):
    notice_number = word_data.notice_number
    if not notice_number:
        if not word_data.ikz:
            raise ValueError("в Word не найден ни номер извещения, ни ИКЗ")
        notice_number = find_notice_by_ikz(word_data.ikz)

    base_data = fetch_purchase_data(notice_number)

    if word_data.ikz:
        base_data["C"] = word_data.ikz
    if word_data.drug_name:
        base_data["V"] = word_data.drug_name

    budget_years = resolve_budget_years(word_data, base_data)
    budget_value = format_year_period(budget_years)
    delivery_years = resolve_delivery_years(word_data, budget_years)
    delivery_period = format_year_period(delivery_years) or base_data.get("B")

    rows = []
    for delivery_year in delivery_years:
        data = dict(base_data)
        apply_base_column_shift(data, delivery_year)
        if budget_value:
            data["A"] = budget_value
        if delivery_period:
            data["B"] = delivery_period
        data["_sheet_year"] = delivery_year
        data["_budget_year"] = resolve_financing_year_for_row(budget_years, delivery_year)
        data["_budget_years"] = budget_years
        data["_delivery_years"] = delivery_years
        data["_append_row"] = True
        add_stage_data(data, word_data, delivery_year)
        add_word_values(data, word_data, delivery_year)
        rows.append(data)

    return rows


def apply_base_column_shift(data, delivery_year):
    column_map = BASE_COLUMN_SHIFT_BY_YEAR.get(delivery_year, {})
    source_values = {
        source_column: data[source_column]
        for source_column in column_map
        if source_column in data
    }

    for source_column in source_values:
        data.pop(source_column, None)

    for source_column, target_column in column_map.items():
        if source_column not in source_values:
            continue

        value = source_values[source_column]
        if value in (None, ""):
            continue
        if data.get(target_column) in (None, ""):
            data[target_column] = value


def resolve_budget_years(word_data, data):
    if word_data.budget_years:
        return sorted(set(word_data.budget_years))

    financing_years = get_financing_years(data)
    if financing_years:
        return sorted(set(financing_years))

    return [TARGET_YEAR]


def resolve_delivery_years(word_data, fallback_years):
    years = sorted({
        stage.delivery_date.year
        for stage in word_data.stages
        if stage.delivery_date
    })
    if years:
        return years

    if word_data.delivery_stage_years:
        return list(word_data.delivery_stage_years)

    return list(fallback_years) or [TARGET_YEAR]


def resolve_financing_year_for_row(budget_years, delivery_year):
    if delivery_year in budget_years:
        return delivery_year
    if budget_years:
        return budget_years[0]
    return delivery_year


def format_year_period(years):
    if not years:
        return None

    return "-".join(str(year) for year in sorted(set(years)))


def add_stage_data(data, word_data, delivery_year):
    children_total = 0
    adult_total = 0
    generic_total = 0
    has_children = False
    has_adults = False
    has_generic = False

    children_formula_parts = []
    adult_formula_parts = []

    stage_columns = get_stage_columns(delivery_year)
    total_columns = get_total_columns(delivery_year)
    children_total_column = total_columns["children"]
    adult_total_column = total_columns["adults"]

    data["_clear_columns"] = get_stage_output_columns(delivery_year)

    matching_stages = [
        stage
        for stage in word_data.stages
        if stage_matches_delivery_year(stage, delivery_year)
    ]
    target_year_stages = matching_stages[:len(stage_columns)]
    overflow_stages = matching_stages[len(stage_columns):]
    undated_stages = [stage for stage in word_data.stages if not stage.delivery_date]

    data["_selected_stages"] = target_year_stages
    if overflow_stages:
        data["_overflow_stages"] = overflow_stages
    if undated_stages:
        data["_undated_stages"] = undated_stages

    for index, stage_data in enumerate(target_year_stages):
        output_stage = list(stage_columns)[index]
        quantity_column, delivery_column, deadline_column = stage_columns[output_stage]

        if stage_data.total_quantity is not None:
            data[quantity_column] = make_stage_quantity_value(stage_data)
        if stage_data.delivery_date:
            data[delivery_column] = stage_data.delivery_date

        deadline = word_data.document_deadlines.get(stage_data.stage)
        if deadline:
            data[deadline_column] = deadline

        if stage_data.children_quantity is not None:
            children_total += stage_data.children_quantity
            has_children = True
            if stage_data.children_quantity:
                children_formula_parts.append(stage_data.children_quantity)
        if stage_data.adult_quantity is not None:
            adult_total += stage_data.adult_quantity
            has_adults = True
            if stage_data.adult_quantity:
                adult_formula_parts.append(stage_data.adult_quantity)
        if (
            stage_data.quantity is not None
            and stage_data.children_quantity is None
            and stage_data.adult_quantity is None
        ):
            generic_total += stage_data.quantity
            has_generic = True

    if has_children:
        data[children_total_column] = make_sum_value(children_formula_parts, fallback=children_total)
    elif has_adults:
        data[children_total_column] = 0

    if has_adults:
        data[adult_total_column] = make_sum_value(adult_formula_parts, fallback=adult_total)
    elif has_children:
        data[adult_total_column] = 0

    if has_generic and not has_children and not has_adults:
        if data.get("AI") and not data.get("AH"):
            data[children_total_column] = "=AP{row}"
            data[adult_total_column] = 0
        elif data.get("AH") and not data.get("AI"):
            data[children_total_column] = 0
            data[adult_total_column] = "=AP{row}"


def add_word_values(data, word_data, delivery_year):
    manual_formula_columns = []

    if word_data.package_quantity is not None:
        package_column = get_package_quantity_column(delivery_year)
        data[package_column] = word_data.package_quantity
        manual_formula_columns.append(package_column)

    if is_multiyear_purchase(data) and word_data.contract_unit_price is not None:
        data["AN"] = word_data.contract_unit_price
        manual_formula_columns.append("AN")

    if manual_formula_columns:
        data["_manual_formula_columns"] = manual_formula_columns


def get_package_quantity_column(delivery_year):
    if delivery_year == 2027:
        return "AZ"

    return "AY"


def get_stage_columns(delivery_year):
    return STAGE_TO_COLUMNS_BY_YEAR.get(delivery_year, STAGE_TO_COLUMNS_BY_YEAR[2026])


def get_total_columns(delivery_year):
    return TOTAL_COLUMNS_BY_YEAR.get(delivery_year, TOTAL_COLUMNS_BY_YEAR[2026])


def get_stage_output_columns(delivery_year):
    return STAGE_OUTPUT_COLUMNS_BY_YEAR.get(delivery_year, STAGE_OUTPUT_COLUMNS_BY_YEAR[2026])


def stage_matches_delivery_year(stage_data, delivery_year):
    if stage_data.delivery_date:
        return stage_data.delivery_date.year == delivery_year

    return False


def make_stage_quantity_value(stage_data):
    if stage_data.children_quantity is None and stage_data.adult_quantity is None:
        return stage_data.total_quantity

    parts = [
        value
        for value in (stage_data.children_quantity, stage_data.adult_quantity)
        if value
    ]
    return make_sum_value(parts, fallback=stage_data.total_quantity)


def make_sum_value(parts, fallback=0):
    if not parts:
        return fallback
    if len(parts) == 1:
        return parts[0]
    return "=" + "+".join(format_formula_number(part) for part in parts)


def format_formula_number(value):
    if isinstance(value, float) and value.is_integer():
        return str(int(value))
    return str(value).replace(",", ".")


from dataclasses import dataclass


@dataclass
class ZakupkiRunResult:
    output_excel_path: Path | None = None
    processed_count: int = 0
    errors_count: int = 0
    warnings_count: int = 0

    @property
    def status(self):
        if self.output_excel_path is None:
            return "error"
        if self.errors_count > 0:
            return "partial"
        return "ok"


def run_main(
    input_dir=INPUT_DIR,
    output_dir=OUTPUT_DIR,
    template_path=ZAKUPKI_TEMPLATE_PATH,
    output_excel_path=None,
    word_paths=None,
    write_enabled=True,
    timestamp=None,
    summary_out=None,
):
    input_dir = Path(input_dir)
    output_dir = Path(output_dir)
    template_path = Path(template_path)

    if not template_path.exists():
        print(f"ERR: не найден шаблон закупок: {template_path}")
        if summary_out is not None:
            summary_out.update({"output_excel_path": None, "processed": 0, "errors": 1, "warnings": 0})
        return None

    word_files = collect_word_files(input_dir, word_paths)
    if not word_files:
        print(f"ERR: Word-файлы закупок не найдены: {input_dir}")
        if summary_out is not None:
            summary_out.update({"output_excel_path": None, "processed": 0, "errors": 1, "warnings": 0})
        return None

    print(f"Входная папка: {input_dir}")
    print(f"Word-файлов: {len(word_files)}")

    processed = 0
    changed = 0
    errors = 0
    warnings_count = 0
    problem_report_lines = []
    prepared_items = []

    for word_file in word_files:
        try:
            word_data = parse_purchase_word(word_file)
            data_rows = build_purchase_rows(word_data)
        except Exception as error:
            errors += 1
            problem_report_lines.append(f"{word_file.name}:")
            problem_report_lines.append(f"    - ERR: {error}")
            print(f"ERR {word_file.name}: {error}")
            continue

        processed += 1
        prepared_items.append((word_file, word_data, data_rows))

    saved_excel_path = None
    if prepared_items:
        workbook = load_or_create_workbook(template_path)
        year_sheets = get_year_sheets(workbook)
        clear_year_sheets(year_sheets)
        written_sheet_names = set()

        for word_file, word_data, data_rows in prepared_items:
            for data in data_rows:
                sheet_year = data.get("_sheet_year")
                sheet = get_year_sheet(workbook, sheet_year)
                if sheet is None:
                    warnings_count += 1
                    identifier = data.get("D", word_file.name)
                    warning = f"нет листа для года поставки {sheet_year}"
                    problem_report_lines.append(f"{identifier}:")
                    problem_report_lines.append(f"    - WARN: {warning}")
                    print(f"WARN {identifier}: {warning}")
                    continue

                item_warnings = check_purchase_warnings(data, word_data)
                if item_warnings:
                    identifier = data.get("D", word_file.name)
                    problem_report_lines.append(f"{identifier}:")
                    for warning in item_warnings:
                        warnings_count += 1
                        problem_report_lines.append(f"    - WARN: {warning}")
                        print(f"WARN {identifier}: {warning}")

                result = write_purchase_row(sheet, data, apply_changes=True)
                if result.changed:
                    changed += 1
                    written_sheet_names.add(sheet.title)
                    action = "записано" if write_enabled else "будет записано"
                else:
                    action = "без изменений"

                print(
                    f"OK  {data['D']}: лист {sheet.title}, строка {result.row}; "
                    f"бюджет {data.get('A')}; период {data.get('B')}; "
                    f"Word {word_file.name}; ячеек {len(result.changes)}; {action}"
                )

        if written_sheet_names:
            for sheet_name in list(workbook.sheetnames):
                if sheet_name not in written_sheet_names:
                    del workbook[sheet_name]

        if changed and write_enabled:
            if output_excel_path is None:
                run_ts = timestamp or make_run_timestamp()
                output_dir.mkdir(parents=True, exist_ok=True)
                output_excel_path = output_dir / f"zakupki_{run_ts}.xlsx"
            else:
                output_excel_path = Path(output_excel_path)

            prepare_workbook_for_recalculation(workbook)
            save_workbook_atomically(workbook, output_excel_path)
            saved_excel_path = output_excel_path
            try:
                display_path = saved_excel_path.relative_to(BASE_DIR)
            except ValueError:
                display_path = saved_excel_path
            print(f"Готовый Excel сохранен: {display_path}")
    else:
        print("WARN: ни один файл не обработан успешно; Excel-файл в output не создан")

    print("")
    print("Итог:")
    print(f"Обработано Word-файлов: {processed}")
    print(f"Записано строк: {changed}")
    print(f"Предупреждений: {warnings_count}")
    print(f"Ошибок: {errors}")
    print("")
    print("Проблемные закупки:")
    if problem_report_lines:
        for line in problem_report_lines:
            print(line)
    else:
        print("Проблемных закупок нет")

    if summary_out is not None:
        summary_out.update(
            {
                "output_excel_path": saved_excel_path,
                "processed": processed,
                "errors": errors,
                "warnings": warnings_count,
            }
        )

    return saved_excel_path


def clear_year_sheets(year_sheets):
    return sum(clear_publication_data_rows(sheet) for sheet in year_sheets.values())


def check_purchase_warnings(data, word_data):
    warnings = []
    sheet_year = data.get("_sheet_year") or TARGET_YEAR
    budget_label = data.get("A") or data.get("_budget_year") or TARGET_YEAR
    financing_year = sheet_year
    selected_stages = data.get("_selected_stages", [])

    if not selected_stages:
        if not word_data.delivery_stage_count:
            warnings.append("в Word не найдены этапы поставки")
        else:
            years = ", ".join(str(year) for year in word_data.delivery_stage_years) or "год не определен"
            warnings.append(f"нет этапов поставки для листа {sheet_year} года; в Word найдены годы: {years}")

    for stage in selected_stages:
        if stage.total_quantity is None:
            warnings.append(f"по {stage.stage} этапу не найдено количество товара")
        if not stage.delivery_date:
            warnings.append(f"по {stage.stage} этапу не найден срок поставки")

    for stage in data.get("_undated_stages", []):
        warnings.append(f"по {stage.stage} этапу не найден срок поставки (этап не попал в лист {sheet_year} года)")

    overflow_stages = data.get("_overflow_stages", [])
    if overflow_stages:
        max_stages = len(get_stage_columns(sheet_year))
        skipped_labels = ", ".join(stage.stage for stage in overflow_stages)
        warnings.append(
            f"для листа {sheet_year} года найдено {len(selected_stages) + len(overflow_stages)} этапов, "
            f"но в шаблоне предусмотрено только {max_stages}; пропущены этапы: {skipped_labels}"
        )

    unknown_kbks = data.get("_unknown_kbks", [])
    if unknown_kbks:
        warnings.append(f"неизвестный КБК (отнесен к основному AH): {', '.join(unknown_kbks)}")

    npa_kbk_warning = data.get("_npa_kbk_warning")
    if not npa_kbk_warning and data.get("P"):
        from .eis_client import detect_normative_act_kbk_conflict

        npa_kbk_warning = detect_normative_act_kbk_conflict(
            data.get("P"),
            kbk_values=(data.get("AH"), data.get("AI")),
        )
    if npa_kbk_warning:
        warnings.append(npa_kbk_warning)

    if not data.get("AH") and not data.get("AI"):
        warnings.append(f"не найден КБК для бюджета {budget_label}")

    nmc_column = get_target_year_nmc_column(data, financing_year)
    if is_multiyear_purchase(data) and nmc_column != "W" and not data.get(nmc_column):
        warnings.append(f"многолетняя закупка: не найдена НМЦК {financing_year} года в колонке {nmc_column}")

    return warnings


def is_multiyear_purchase(data):
    return is_multiyear_data(data)


def get_target_year_nmc_column(data, target_year=None):
    target_year = target_year or TARGET_YEAR
    years = get_financing_years(data)
    if len(years) <= 1:
        return "W"

    year_columns = ["X", "Y", "Z"]
    if target_year in years:
        index = years.index(target_year)
        if index < len(year_columns):
            return year_columns[index]

    return "W"


def validate_output_directory(input_dir, output_dir, word_paths=None):
    output_resolved = Path(output_dir).resolve()
    protected_paths = [Path(input_dir).resolve()]
    for word_path in word_paths or []:
        protected_paths.append(Path(word_path).resolve())

    for protected in protected_paths:
        if (
            output_resolved == protected
            or output_resolved in protected.parents
            or protected in output_resolved.parents
        ):
            raise ValueError(
                f"выходная папка ({output_resolved}) пересекается со входной ({protected}); "
                "очистка отменена для сохранности исходных файлов"
            )


def clear_output_directory(output_dir):
    import shutil

    output_dir = Path(output_dir)
    output_dir.mkdir(parents=True, exist_ok=True)
    for path in output_dir.iterdir():
        if path.name == ".gitkeep":
            continue
        if path.is_symlink() or not path.is_dir():
            path.unlink()
        else:
            shutil.rmtree(path)


def main(
    input_dir=INPUT_DIR,
    output_dir=OUTPUT_DIR,
    template_path=ZAKUPKI_TEMPLATE_PATH,
    word_paths=None,
    write_enabled=True,
):
    validate_output_directory(input_dir, output_dir, word_paths=word_paths)
    clear_output_directory(output_dir)
    timestamp = make_run_timestamp()
    log_path = create_log_path(output_dir, prefix="zakupki", timestamp=timestamp)
    original_stdout = sys.stdout
    saved_excel_path = None
    summary = {"output_excel_path": None, "processed": 0, "errors": 0, "warnings": 0}

    with open(log_path, "w", encoding="utf-8") as log_file:
        sys.stdout = TeeOutput(original_stdout, log_file)
        try:
            saved_excel_path = run_main(
                input_dir=input_dir,
                output_dir=output_dir,
                template_path=template_path,
                word_paths=word_paths,
                write_enabled=write_enabled,
                timestamp=timestamp,
                summary_out=summary,
            )
            try:
                display_log_path = log_path.relative_to(BASE_DIR)
            except ValueError:
                display_log_path = log_path
            print(f"Отчет сохранен: {display_log_path}")
        finally:
            sys.stdout = original_stdout

    return ZakupkiRunResult(
        output_excel_path=saved_excel_path,
        processed_count=summary["processed"],
        errors_count=summary["errors"],
        warnings_count=summary["warnings"],
    )


def prepare_workbook_for_recalculation(workbook):
    from openpyxl.worksheet.views import Selection

    for sheet in workbook.worksheets:
        sheet.freeze_panes = None
        for sheet_view in sheet.views.sheetView:
            sheet_view.pane = None
            sheet_view.selection = [Selection(activeCell="A1", sqref="A1")]
    workbook.calculation.calcMode = "auto"
    workbook.calculation.fullCalcOnLoad = True
    workbook.calculation.forceFullCalc = True


def parse_args():
    parser = argparse.ArgumentParser(description="Парсер закупок")
    parser.add_argument(
        "--input",
        default=str(INPUT_DIR),
        help="папка со входными Word-файлами закупок",
    )
    parser.add_argument(
        "--output",
        default=str(OUTPUT_DIR),
        help="папка для сохранения готового Excel и отчета",
    )
    parser.add_argument(
        "--word",
        action="append",
        help="конкретный Word-файл закупки; можно указать несколько раз",
    )
    return parser.parse_args()


if __name__ == "__main__":
    args = parse_args()
    main(
        input_dir=Path(args.input),
        output_dir=Path(args.output),
        word_paths=args.word,
    )
