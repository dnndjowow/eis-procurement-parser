import argparse
import re
import sys
from dataclasses import dataclass, field
from datetime import date, datetime

from openpyxl.cell.cell import MergedCell
from openpyxl import load_workbook

from data_checks import (
    check_suspicious_data,
    count_excel_fields,
    get_missing_fields,
    validate_data,
)
from document_search import find_document_pair, read_docx_text
from eis_client import fetch_eis_data, format_eis_error
from excel_tools import (
    CellChange,
    ensure_excel_is_closed,
    find_stage_header_column,
    get_date_value,
    get_number_value,
    iter_notice_rows,
    resolve_column,
    save_workbook_atomically,
    values_are_equal,
    write_data_to_row,
)
from excel_layout import (
    JOURNAL_SHEET_NAME,
    find_execution_sheet,
    get_publication_sheets,
    validate_execution_sheet,
    validate_journal_sheet,
    validate_publication_sheet,
    validate_workbook_structure,
)
from execution_monthly import write_execution_by_month
from fas_documents import (
    FAS_APPROVAL_FIELD,
    FAS_NOTIFICATION_FIELD,
    build_fas_decision_index,
    get_fas_decision,
    validate_fas_decision,
)
from journal_register import write_journal_register
from logging_utils import TeeOutput, create_log_path, make_run_timestamp
from mz543_report import build_mz543_entry, write_mz543_report
from parser_docx import parse_document_pair
from public_sync import (
    copy_selected_rows_sheet,
    find_input_excel_file,
)
from settings import (
    ALL_STAGE_NAMES,
    ALL_STAGE_SUFFIXES,
    BASE_DIR,
    FAS_PRICE_THRESHOLD,
    FULL_CONTRACT_PRICE_FIELD,
    FULL_EIS_CONTRACT_PRICE_FIELD,
    HEADER_ROW,
    INPUT_DIR,
    KONTRACTS_TEMPLATE_PATH,
    OUTPUT_DIR,
    STAGE_NAMES,
    STAGE_SUFFIXES,
    TARGET_BUDGET_YEAR,
)


@dataclass
class ProcessResult:
    status: str
    warning_count: int = 0
    changes: list[CellChange] = field(default_factory=list)
    warnings: list[str] = field(default_factory=list)
    control_changes: list[CellChange] = field(default_factory=list)
    price_report_lines: list[str] = field(default_factory=list)
    fas_status: str = ""
    fas_report_lines: list[str] = field(default_factory=list)
    missing_field_lines: list[str] = field(default_factory=list)
    quantity_warning_lines: list[str] = field(default_factory=list)
    publication_changed: bool = False
    selected_rows: list[tuple[str, int]] = field(default_factory=list)
    mz543_entry: object = None


@dataclass
class RunMainResult:
    report_lines: list[str] = field(default_factory=list)
    changed_publication_notices: list[str] = field(default_factory=list)
    output_excel_path: object = None
    errors_count: int = 0

    @property
    def status(self):
        if self.output_excel_path is None:
            return "error"
        if self.errors_count > 0:
            return "partial"
        return "ok"


@dataclass
class FasApplyResult:
    status: str = ""
    warnings: list[str] = field(default_factory=list)
    report_lines: list[str] = field(default_factory=list)


@dataclass
class NoticeTarget:
    sheet: object
    values_sheet: object
    row: int


DOMESTIC_SHARE_FIELD = "Доля ЛП отечественного производства, %"
FOREIGN_SHARE_FIELD = "Доля ЛП иностранного производства, %"
CONTRACT_EXECUTION_STATUS_FIELD = "Статус исполнения Контракта"
CONTRACT_EXECUTION_STATUS_VALUE = "в стадии исполнения"


def merge_data(eis_data, protocol_data, contract_data):
    result = {}
    result.update(contract_data.get("technical_characteristics", {}))
    result.update(contract_data.get("delivery_terms", {}))
    result.update(contract_data.get("funding_terms", {}))
    result.update(contract_data.get("contract_terms", {}))
    result.update(protocol_data.get("ppiop", {}))

    eis_fields = {
        key: (None if isinstance(val, str) and val.strip().casefold() == "не найдено" else val)
        for key, val in eis_data.get("eis", {}).items()
    }
    eis_contract_price = eis_fields.pop("Цена контракта", None)
    result.update(eis_fields)
    apply_eis_price_control(result, eis_contract_price)
    preserve_full_contract_price(result)
    apply_contract_year_metadata(result)
    apply_country_origin_shares(result)
    result[CONTRACT_EXECUTION_STATUS_FIELD] = CONTRACT_EXECUTION_STATUS_VALUE

    return result


def apply_contract_year_metadata(result):
    budget_years = normalize_years(result.get("Годы финансирования"))
    delivery_years = get_delivery_years(result)

    if not delivery_years:
        delivery_years = budget_years

    if budget_years:
        result["Бюджет"] = format_year_period(budget_years)
    elif delivery_years:
        result["Бюджет"] = format_year_period(delivery_years)
    else:
        result["Бюджет"] = str(TARGET_BUDGET_YEAR)

    if delivery_years:
        result["Период поставок по годам"] = format_year_period(delivery_years)


def normalize_years(value):
    if value in (None, ""):
        return []

    if isinstance(value, (list, tuple, set)):
        years = []
        for item in value:
            years.extend(normalize_years(item))
        return sorted(set(years))

    return sorted({int(year) for year in re.findall(r"\b20\d{2}\b", str(value))})


def get_delivery_years(data):
    years = sorted({
        stage["year"]
        for stage in collect_delivery_stages(data)
        if stage["year"] is not None
    })
    if years:
        return years

    return normalize_years(data.get("Период поставок по годам"))


def format_year_period(years):
    years = sorted(set(int(year) for year in years if year))
    if not years:
        return ""

    return "-".join(str(year) for year in years)


def preserve_full_contract_price(result):
    contract_price = result.get("Цена контракта")
    if is_numeric_price(contract_price):
        result[FULL_CONTRACT_PRICE_FIELD] = contract_price


def collect_delivery_stages(result):
    stages = []

    for stage in ALL_STAGE_NAMES:
        suffix = ALL_STAGE_SUFFIXES[stage]
        quantity_field = f"Количество товара по {suffix}"
        delivery_field = f"Срок поставки по {suffix}"
        document_field = f"Срок предоставления документов по {suffix}"
        quantity = get_number_value(result, quantity_field)
        delivery_date = get_date_value(result, delivery_field)
        document_date = get_date_value(result, document_field)

        if quantity is None and delivery_date is None and document_date is None:
            continue

        stage_year = None
        if delivery_date:
            stage_year = delivery_date.year
        elif document_date:
            stage_year = document_date.year

        stages.append({
            "stage": stage,
            "quantity": quantity,
            "quantity_field": quantity_field,
            "delivery_date": delivery_date,
            "document_date": document_date,
            "year": stage_year,
        })

    return stages


def normalize_number_for_excel(value):
    if isinstance(value, float) and value.is_integer():
        return int(value)

    return value


def apply_country_origin_shares(result):
    countries = extract_country_origin_items(
        result.get("Страна происхождения Товара")
        or result.get("Производство готовой лекарственной формы")
    )
    if not countries:
        return

    total = len(countries)
    domestic_count = sum(1 for country in countries if is_domestic_country(country))
    domestic_share = round(domestic_count * 100 / total)
    foreign_share = 100 - domestic_share

    result[DOMESTIC_SHARE_FIELD] = domestic_share
    result[FOREIGN_SHARE_FIELD] = foreign_share


def extract_country_origin_items(value):
    text = str(value or "").strip()
    if not text:
        return []

    text = text.replace("\r\n", "\n").replace("\r", "\n").replace("\n", ";")
    text = re.sub(r"\b\d+\.\s*", ";", text)

    countries = []
    seen = set()
    for part in re.split(r";+", text):
        country = part.strip(" .;")
        if not country:
            continue

        key = normalize_country_key(country)
        if not key or key in seen:
            continue

        seen.add(key)
        countries.append(country)

    return countries


def normalize_country_key(value):
    value = str(value or "").lower().replace("ё", "е")
    return re.sub(r"[^а-яa-z]", "", value)


def is_domestic_country(country):
    key = normalize_country_key(country)
    return "российскаяфедерация" in key or key == "россия"


def apply_eis_price_control(result, eis_contract_price):
    if not is_numeric_price(eis_contract_price):
        return

    result[FULL_EIS_CONTRACT_PRICE_FIELD] = eis_contract_price
    word_contract_price = result.get("Цена контракта")
    if not is_numeric_price(word_contract_price):
        result["Цена контракта ЕИС"] = eis_contract_price
        return

    if values_are_equal(word_contract_price, eis_contract_price, "Цена контракта"):
        result["Цена контракта ЕИС"] = ""
    else:
        result["Цена контракта ЕИС"] = eis_contract_price


def is_numeric_price(value):
    return get_number_value({"Цена контракта": value}, "Цена контракта") is not None


def apply_fas_data(data, notice_number, fas_dir=INPUT_DIR):
    price = get_number_value(data, "Цена контракта")
    if price is None or price <= FAS_PRICE_THRESHOLD:
        return FasApplyResult()

    admitted_applications = get_number_value(data, "Кол-во допущенных заявок")
    if admitted_applications is not None and admitted_applications > 1:
        message = (
            f'цена контракта больше {format_number_for_message(FAS_PRICE_THRESHOLD)}, '
            f'допущенных заявок {format_number_for_message(admitted_applications)}'
        )
        return FasApplyResult(
            status="ФАС не требуется",
            report_lines=[f'    - ФАС не требуется: {message}'],
        )

    decision = get_fas_decision(notice_number, fas_dir=fas_dir)
    if not decision:
        warning = (
            f'цена контракта больше {format_number_for_message(FAS_PRICE_THRESHOLD)}, '
            'но решение ФАС не найдено'
        )
        return FasApplyResult(
            status="ФАС не найден",
            warnings=[warning],
            report_lines=[f'    - ФАС не найден: {warning}'],
        )

    data[FAS_APPROVAL_FIELD] = decision.value
    data[FAS_NOTIFICATION_FIELD] = decision.value

    validation = validate_fas_decision(decision, data)
    markers = ', '.join(validation.matched_markers) if validation.matched_markers else 'только номер извещения'
    report_lines = [
        f'    - ФАС заполнен: {decision.value}; файл {decision.source_name}; проверка: {markers}'
    ]
    report_lines.extend(f'    - ФАС проверка: {warning}' for warning in validation.warnings)

    return FasApplyResult(
        status="ФАС заполнен",
        warnings=list(validation.warnings),
        report_lines=report_lines,
    )


def format_number_for_message(value):
    if isinstance(value, float) and value.is_integer():
        value = int(value)

    if isinstance(value, int):
        return f'{value:,}'.replace(',', ' ')

    return str(value)


def build_notice_targets(workbook, values_workbook):
    targets = {}
    for sheet in get_publication_sheets(workbook):
        values_sheet = values_workbook[sheet.title]
        for row, notice_number in iter_notice_rows(sheet):
            targets.setdefault(notice_number, []).append(NoticeTarget(
                sheet=sheet,
                values_sheet=values_sheet,
                row=row,
            ))

    return targets


def get_sheet_year(sheet):
    match = re.search(r"\b(20\d{2})\b", str(sheet.title))
    if match:
        return int(match.group(1))

    return None


def select_publication_targets(data, targets):
    warnings = []
    delivery_years = get_delivery_years(data)
    if not delivery_years:
        delivery_years = sorted({
            year
            for year in (get_sheet_year(target.sheet) for target in targets)
            if year is not None
        })

    if not delivery_years and targets:
        target = targets[0]
        return [(target, dict(data))], warnings

    stages = collect_delivery_stages(data)
    undated_stages = [stage for stage in stages if stage["year"] is None]
    include_undated = len(delivery_years) <= 1

    if undated_stages and not include_undated:
        original_total_quantity = sum(
            stage["quantity"] for stage in stages if stage["quantity"] is not None
        )
        undated_quantity = sum(
            stage["quantity"] for stage in undated_stages if stage["quantity"] is not None
        )
        stage_labels = ", ".join(f"{stage['stage']} этап" for stage in undated_stages)
        details = []
        if undated_quantity:
            details.append(f"количество {format_report_value(undated_quantity)}")
            contract_price = get_number_value(data, "Цена контракта")
            if contract_price is not None and original_total_quantity:
                undated_amount = round((contract_price / original_total_quantity) * undated_quantity, 2)
                details.append(f"сумма {format_report_value(undated_amount)} руб.")
        details_suffix = f" ({', '.join(details)})" if details else ""
        warnings.append(
            f"многолетний контракт: этап без даты не распределен по годовым листам: "
            f"{stage_labels}{details_suffix}"
        )

    selected = []
    for delivery_year in delivery_years:
        year_targets = [
            target
            for target in targets
            if get_sheet_year(target.sheet) == delivery_year
        ]
        if not year_targets:
            warnings.append(f"нет строки на листе {delivery_year} год")
            continue

        for target in year_targets:
            year_data = build_year_publication_data(
                data,
                delivery_year,
                include_undated=include_undated,
                sheet=target.sheet,
            )
            selected.append((target, year_data))

    return selected, warnings


def get_sheet_stage_capacity(sheet):
    """Return how many stage columns (from STAGE_NAMES) the specific publication sheet actually has."""
    if sheet is None:
        return len(STAGE_NAMES)

    found = [
        stage
        for stage in STAGE_NAMES
        if find_stage_header_column(sheet, stage, ("эт",)) is not None
    ]
    if found:
        return len(found)

    return len(STAGE_NAMES)


def build_year_publication_data(data, target_year, include_undated=True, sheet=None):
    year_data = dict(data)
    stages = collect_delivery_stages(data)
    if not stages:
        return year_data

    selected_stages = [
        stage
        for stage in stages
        if stage["year"] == target_year or (include_undated and stage["year"] is None)
    ]
    if not selected_stages:
        return year_data

    clear_stage_fields(year_data)

    original_total_quantity = sum(
        stage["quantity"]
        for stage in stages
        if stage["quantity"] is not None
    )
    target_total_quantity = sum(
        stage["quantity"]
        for stage in selected_stages
        if stage["quantity"] is not None
    )

    max_stages = get_sheet_stage_capacity(sheet)
    available_stage_names = STAGE_NAMES[:max_stages]

    for output_stage, source_stage in zip(available_stage_names, selected_stages):
        output_suffix = STAGE_SUFFIXES[output_stage]
        year_data[f"Количество товара по {output_suffix}"] = normalize_number_for_excel(
            source_stage["quantity"]
        )
        year_data[f"Срок поставки по {output_suffix}"] = source_stage["delivery_date"]
        year_data[f"Срок предоставления документов по {output_suffix}"] = source_stage["document_date"]

    if len(selected_stages) > max_stages:
        overflow_stages = selected_stages[max_stages:]
        overflow_quantity = sum(
            stage["quantity"]
            for stage in overflow_stages
            if stage["quantity"] is not None
        )
        if overflow_quantity:
            year_data["_stage_overflow_quantity"] = normalize_number_for_excel(overflow_quantity)
        overflow_details = ", ".join(
            f"{stage['stage']} этап: {normalize_number_for_excel(stage['quantity'])}"
            for stage in overflow_stages
        )
        year_data["_stage_overflow_warning"] = (
            f"для {target_year} год найдено {len(selected_stages)} этапов (в шаблоне помещается {max_stages}); "
            f"избыточные этапы ({overflow_details}) учтены в итоговой формуле AP — проверь разбивку вручную"
        )

    if target_total_quantity:
        year_data["Общее количество товара"] = normalize_number_for_excel(target_total_quantity)
        apply_year_price_scope(year_data, data, original_total_quantity, target_total_quantity)

    return year_data


def clear_stage_fields(data):
    for stage in STAGE_NAMES:
        suffix = STAGE_SUFFIXES[stage]
        data[f"Количество товара по {suffix}"] = ""
        data[f"Срок поставки по {suffix}"] = ""
        data[f"Срок предоставления документов по {suffix}"] = ""


def apply_year_price_scope(year_data, source_data, original_total_quantity, target_total_quantity):
    if not original_total_quantity or original_total_quantity == target_total_quantity:
        return

    for field_key in ("Цена контракта", "Цена контракта ЕИС"):
        price = get_number_value(source_data, field_key)
        if price is None:
            continue

        unit_price = price / original_total_quantity
        year_data[field_key] = normalize_number_for_excel(
            round(unit_price * target_total_quantity, 2)
        )


def _extract_expected_contract_identifiers(contract_file, targets):
    """Extract expected contract number and registry number from local Word contract and/or publication cells."""
    expected_contract_number = None
    expected_registry_number = None

    if contract_file is not None:
        text = read_docx_text(str(contract_file))[:1500]
        match = re.search(
            r"(?:государственн\w+\s+)?контракт\s*(?:№|N)\s*([0-9A-Za-zА-Яа-яЁё/_-]+)",
            text,
            flags=re.IGNORECASE,
        )
        if match:
            candidate = match.group(1).strip(" .,;:")
            if candidate and candidate.casefold() not in {"б/н", "без"}:
                expected_contract_number = candidate

    for target in targets or []:
        sheet = target.sheet
        values_sheet = target.values_sheet
        row = target.row
        if expected_contract_number is None:
            for header in ("№ Контракта", "Номер контракта"):
                try:
                    col = resolve_column(sheet, header)
                except ValueError:
                    continue
                val = sheet[f"{col}{row}"].value
                if val in (None, "") and values_sheet is not None:
                    val = values_sheet[f"{col}{row}"].value
                text_val = str(val or "").strip()
                if text_val and text_val.casefold() != "не найдено":
                    expected_contract_number = text_val
                    break

        if expected_registry_number is None:
            for header in ("Реестровый номер", "Номер реестровой записи контракта", "Реестровый номер контракта"):
                try:
                    col = resolve_column(sheet, header)
                except ValueError:
                    continue
                val = sheet[f"{col}{row}"].value
                if val in (None, "") and values_sheet is not None:
                    val = values_sheet[f"{col}{row}"].value
                digits = re.sub(r"\D", "", str(val or ""))
                if digits:
                    expected_registry_number = digits
                    break

    return expected_contract_number, expected_registry_number


def process_notice(
    notice_number,
    targets,
    journal_sheet,
    files_dir=INPUT_DIR,
    journal_values_sheet=None,
    execution_sheet=None,
    execution_values_sheet=None,
    write_enabled=True,
    on_before_write=None,
):
    try:
        document_pair = find_document_pair(
            notice_number,
            files_dir,
            allow_missing_protocol=True,
        )
    except ValueError as e:
        print(f'ERR {notice_number}: ошибка документов, {e}')
        return ProcessResult("document_error")

    if document_pair is None:
        return ProcessResult("skipped")

    protocol_file, contract_file = document_pair
    protocol_missing = protocol_file is None

    try:
        protocol_data, contract_data = parse_document_pair(
            str(protocol_file) if protocol_file is not None else None,
            str(contract_file),
        )
    except Exception as e:
        print(f'ERR {notice_number}: ошибка документов ({e})')
        return ProcessResult("document_error")

    expected_contract_number, expected_registry_number = _extract_expected_contract_identifiers(
        contract_file,
        targets,
    )

    try:
        fetch_kwargs = {}
        if expected_contract_number:
            fetch_kwargs["expected_contract_number"] = expected_contract_number
        if expected_registry_number:
            fetch_kwargs["expected_registry_number"] = expected_registry_number
        eis_data = fetch_eis_data(notice_number, **fetch_kwargs)
    except Exception as e:
        print(f'ERR {notice_number}: ошибка ЕИС, {format_eis_error(e)}')
        return ProcessResult("eis_error")

    data = merge_data(eis_data, protocol_data, contract_data)
    fas_result = apply_fas_data(data, notice_number, fas_dir=files_dir)
    filled_fields, total_fields = count_excel_fields(data)

    PROTOCOL_ONLY_FIELDS = {
        "Дата итогового протокола",
        "Кол-во допущенных заявок",
        "Цена по протоколу",
    }

    missing_fields_list = get_missing_fields(data)
    missing_warnings = []
    missing_field_lines = []
    if protocol_missing:
        proto_warn = 'протокол не найден — контракт обработан без протокола (проверь поля протокола вручную)'
        missing_warnings.append(proto_warn)
        missing_field_lines.append(f'    - WARN: {proto_warn}')
        print(f'WARN {notice_number}: {proto_warn}')
        missing_fields_list = [
            field for field in missing_fields_list if field not in PROTOCOL_ONLY_FIELDS
        ]
    if missing_fields_list:
        missing_text = ', '.join(missing_fields_list)
        missing_warnings.append(f'не найдены поля (заполнить вручную): {missing_text}')
        missing_field_lines.append(f'    - Не найдены поля (заполнить вручную): {missing_text}')
        print(
            f'WARN {notice_number}: не найдены поля ({filled_fields}/{total_fields}, '
            f'заполнить вручную): {missing_text}'
        )

    spec_warnings = []
    if data.get("_spec_unit_price_warning"):
        spec_warnings.append(data["_spec_unit_price_warning"])
    for extra_warn in data.get("_delivery_warnings", []):
        if extra_warn not in spec_warnings:
            spec_warnings.append(extra_warn)
    if eis_data.get("_eis_warning"):
        spec_warnings.append(eis_data["_eis_warning"])

    suspicious_warnings = missing_warnings + fas_result.warnings + spec_warnings + check_suspicious_data(data)
    for warning in fas_result.warnings + spec_warnings + check_suspicious_data(data):
        print(f'WARN {notice_number}: {warning}')

    publication_targets, target_warnings = select_publication_targets(data, targets)
    for _, year_data in publication_targets:
        overflow_warn = year_data.get("_stage_overflow_warning")
        if overflow_warn and overflow_warn not in target_warnings:
            target_warnings.append(overflow_warn)
    if not publication_targets:
        for warning in target_warnings:
            print(f'WARN {notice_number}: {warning}')
        print(f'ERR {notice_number}: не найден подходящий годовой лист публикации для записи')
        return ProcessResult(
            "validation_error",
            warning_count=len(suspicious_warnings) + len(target_warnings),
            warnings=suspicious_warnings + target_warnings,
        )

    if write_enabled and on_before_write is not None:
        on_before_write()

    publication_results = []
    for target, year_data in publication_targets:
        publication_results.append(write_data_to_row(
            target.sheet,
            year_data,
            target.row,
            notice_number,
            target.values_sheet,
            apply_changes=write_enabled,
            sheet_name=target.sheet.title,
        ))

    primary_target = publication_targets[0][0]
    journal_result = write_journal_register(
        public_sheet=primary_target.sheet,
        journal_sheet=journal_sheet,
        row=primary_target.row,
        data=data,
        notice_number=notice_number,
        journal_values_sheet=journal_values_sheet,
        public_values_sheet=primary_target.values_sheet,
        apply_changes=write_enabled,
    )
    execution_result = write_execution_by_month(
        execution_sheet=execution_sheet,
        public_sheet=primary_target.sheet,
        row=primary_target.row,
        data=data,
        public_values_sheet=primary_target.values_sheet,
        execution_values_sheet=execution_values_sheet,
        apply_changes=write_enabled,
        notice_number=notice_number,
    )

    publication_warnings = target_warnings[:]
    publication_changes = []
    publication_changed = False
    for publication_result in publication_results:
        publication_warnings.extend(publication_result.warnings)
        publication_changes.extend(publication_result.changes)
        publication_changed = publication_result.changed or publication_changed

    for warning in publication_warnings:
        print(f'WARN {notice_number}: {warning}')
    for warning in journal_result.warnings:
        print(f'WARN {notice_number}: {warning}')
    for warning in execution_result.warnings:
        print(f'WARN {notice_number}: {warning}')

    changed = publication_changed or journal_result.changed or execution_result.changed
    publication_status, journal_status, execution_status = format_sheet_statuses(
        publication_changed,
        journal_result.changed,
        execution_result.changed,
        write_enabled,
    )
    warnings = (
        suspicious_warnings
        + publication_warnings
        + journal_result.warnings
        + execution_result.warnings
    )
    changes = publication_changes + journal_result.changes + execution_result.changes
    control_changes = [
        change
        for change in publication_changes
        if is_delivery_control_change(change) and change.kind != 'FORMAT'
    ]
    price_report_lines = build_price_report_lines(data)
    for warning in suspicious_warnings:
        if 'не сходится цена контракта' in warning:
            price_report_lines.append(f'    - WARN: {warning}')
    quantity_warning_lines = [
        f'    - WARN: {warning}'
        for warning in publication_warnings
        if 'не сходится общее количество товара' in warning
    ]
    status_prefix = 'CHANGE' if control_changes or price_report_lines else 'OK'
    fas_status_suffix = f'; {fas_result.status}' if fas_result.status else ''

    selected_rows = [(target.sheet.title, target.row) for target, _ in publication_targets]
    mz543_entry = build_mz543_entry(
        public_sheet=primary_target.sheet,
        row=primary_target.row,
        data=data,
        public_values_sheet=primary_target.values_sheet,
    )
    for warning in mz543_entry.warnings:
        print(f'WARN {notice_number}: {warning}')
    warnings.extend(mz543_entry.warnings)

    found_docs_label = 'найдено 1/2 (без протокола)' if protocol_missing else 'найдено 2/2'

    if changed:
        print(
            f'{status_prefix}  {notice_number}: {found_docs_label}, данные Excel {filled_fields}/{total_fields}; '
            f'{publication_status}; {journal_status}; {execution_status}{fas_status_suffix}'
        )
        return ProcessResult(
            status="processed",
            warning_count=len(warnings),
            changes=changes,
            warnings=warnings,
            control_changes=control_changes,
            price_report_lines=price_report_lines,
            fas_status=fas_result.status,
            fas_report_lines=fas_result.report_lines,
            missing_field_lines=missing_field_lines,
            quantity_warning_lines=quantity_warning_lines,
            publication_changed=publication_changed,
            selected_rows=selected_rows,
            mz543_entry=mz543_entry,
        )

    print(
        f'{status_prefix}  {notice_number}: {found_docs_label}, данные Excel {filled_fields}/{total_fields}; '
        f'{publication_status}; {journal_status}; {execution_status}{fas_status_suffix}'
    )
    return ProcessResult(
        status="unchanged",
        warning_count=len(warnings),
        changes=changes,
        warnings=warnings,
        control_changes=control_changes,
        price_report_lines=price_report_lines,
        fas_status=fas_result.status,
        fas_report_lines=fas_result.report_lines,
        missing_field_lines=missing_field_lines,
        quantity_warning_lines=quantity_warning_lines,
        publication_changed=publication_changed,
        selected_rows=selected_rows,
        mz543_entry=mz543_entry,
    )


def format_sheet_statuses(publication_changed, journal_changed, execution_changed, write_enabled=True):
    if write_enabled:
        publication_status = 'Публикация изменено' if publication_changed else 'Публикация без изменений'
        journal_status = 'Журнал регистр внесено' if journal_changed else 'Журнал регистр без изменений'
        execution_status = 'Исп по мес внесено' if execution_changed else 'Исп по мес без изменений'
    else:
        publication_status = 'Публикация будет изменено' if publication_changed else 'Публикация без изменений'
        journal_status = 'Журнал регистр будет внесено' if journal_changed else 'Журнал регистр без изменений'
        execution_status = 'Исп по мес будет внесено' if execution_changed else 'Исп по мес без изменений'

    return publication_status, journal_status, execution_status


def clear_sheet_values_below_header(sheet):
    cleared_cells = 0

    for row in sheet.iter_rows(
        min_row=HEADER_ROW + 1,
        max_row=sheet.max_row,
        max_col=sheet.max_column,
    ):
        for cell in row:
            if isinstance(cell, MergedCell):
                continue
            if cell.value in (None, ""):
                continue

            cell.value = None
            cleared_cells += 1

    return cleared_cells


def clear_output_sheets(workbook, values_workbook):
    journal_sheet = workbook[JOURNAL_SHEET_NAME]
    journal_values_sheet = values_workbook[JOURNAL_SHEET_NAME]
    execution_sheet = find_execution_sheet(workbook)
    execution_values_sheet = find_execution_sheet(values_workbook)

    journal_cells = clear_sheet_values_below_header(journal_sheet)
    execution_cells = clear_sheet_values_below_header(execution_sheet)

    clear_sheet_values_below_header(journal_values_sheet)
    clear_sheet_values_below_header(execution_values_sheet)

    return journal_cells, execution_cells


def validate_input_and_template(source_wb, template_wb):
    errors = []
    publication_sheets = get_publication_sheets(source_wb)
    if not publication_sheets:
        errors.append("во входном Excel не найдены листы публикации по годам (например, '2026 год')")
    else:
        for sheet in publication_sheets:
            errors.extend(validate_publication_sheet(sheet, sheet.title))

    if JOURNAL_SHEET_NAME not in template_wb.sheetnames:
        errors.append(f"в шаблоне не найден лист {JOURNAL_SHEET_NAME}")
    else:
        errors.extend(validate_journal_sheet(template_wb[JOURNAL_SHEET_NAME]))

    try:
        execution_sheet = find_execution_sheet(template_wb)
    except KeyError as e:
        errors.append(str(e).strip("'"))
    else:
        errors.extend(validate_execution_sheet(execution_sheet))

    return errors


def run_main(
    input_dir=INPUT_DIR,
    output_dir=OUTPUT_DIR,
    template_path=KONTRACTS_TEMPLATE_PATH,
    source_excel_path=None,
    output_excel_path=None,
    write_enabled=True,
    timestamp=None,
):
    from pathlib import Path

    input_dir = Path(input_dir)
    output_dir = Path(output_dir)
    template_path = Path(template_path)

    read_docx_text.cache_clear()
    build_fas_decision_index.cache_clear()

    if not template_path.exists():
        print(f'ERR: не найден шаблон контрактов: {template_path}')
        return RunMainResult()

    if source_excel_path is None:
        try:
            source_excel_path = find_input_excel_file(input_dir)
        except (FileNotFoundError, ValueError) as e:
            print(f'ERR: {e}')
            return RunMainResult()
    else:
        source_excel_path = Path(source_excel_path)
        if not source_excel_path.exists():
            print(f'ERR: не найден входной Excel-файл: {source_excel_path}')
            return RunMainResult()

    print(f'Входная папка: {input_dir}')
    print(f'Входной Excel публикации: {source_excel_path.name}')

    source_wb = load_workbook(source_excel_path)
    source_values_wb = load_workbook(source_excel_path, data_only=True)
    output_wb = load_workbook(template_path)
    output_values_wb = load_workbook(template_path, data_only=True)

    structure_errors = validate_input_and_template(source_wb, output_wb)
    if structure_errors:
        print('ERR: структура Excel не подходит')
        for error in structure_errors:
            print(f'ERR: {error}')
        return RunMainResult()

    clear_output_sheets(output_wb, output_values_wb)

    journal_sheet = output_wb[JOURNAL_SHEET_NAME]
    journal_values_sheet = output_values_wb[JOURNAL_SHEET_NAME]
    execution_sheet = find_execution_sheet(output_wb)
    execution_values_sheet = find_execution_sheet(output_values_wb)
    notice_targets = build_notice_targets(source_wb, source_values_wb)

    processed = 0
    unchanged = 0
    skipped = 0
    eis_errors = 0
    document_errors = 0
    validation_errors = 0
    suspicious_warnings = 0
    report_lines = []
    changed_publication_notices = []
    included_rows_by_sheet = {}
    mz543_entries = []

    for notice_number, targets in sorted(
        notice_targets.items(),
        key=lambda item: (
            get_sheet_year(item[1][0].sheet) or 9999,
            item[1][0].row,
            item[0],
        ),
    ):
        try:
            result = process_notice(
                notice_number,
                targets,
                journal_sheet,
                input_dir,
                journal_values_sheet,
                execution_sheet,
                execution_values_sheet,
                write_enabled,
            )
            status = result.status
            suspicious_warnings += result.warning_count
            report_lines.extend(build_notice_report_lines(notice_number, result))
            if result.publication_changed:
                changed_publication_notices.append(notice_number)
            if status in ("processed", "unchanged"):
                for sheet_title, row_number in result.selected_rows:
                    included_rows_by_sheet.setdefault(sheet_title, set()).add(row_number)
                if result.mz543_entry is not None:
                    mz543_entries.append(result.mz543_entry)
        except Exception as e:
            validation_errors += 1
            print(f'ERR {notice_number}: непредвиденная ошибка ({e})')
            continue

        if status == "processed":
            processed += 1
        elif status == "unchanged":
            unchanged += 1
        elif status == "skipped":
            skipped += 1
        elif status == "eis_error":
            eis_errors += 1
        elif status == "document_error":
            document_errors += 1
        else:
            validation_errors += 1

    saved_excel_path = None
    total_ready = processed + unchanged
    if total_ready and write_enabled:
        sheet_insert_index = 0
        sync_warnings = []
        for source_sheet in get_publication_sheets(source_wb):
            rows_for_sheet = included_rows_by_sheet.get(source_sheet.title)
            if not rows_for_sheet:
                continue
            copy_selected_rows_sheet(
                source_sheet,
                output_wb,
                source_sheet.title,
                rows_for_sheet,
                target_index=sheet_insert_index,
                highlight_rows=True,
                source_values_sheet=(
                    source_values_wb[source_sheet.title]
                    if source_sheet.title in source_values_wb.sheetnames
                    else None
                ),
                warnings=sync_warnings,
            )
            sheet_insert_index += 1
        for sync_warn in sync_warnings:
            print(f'WARN: {sync_warn}')

        write_mz543_report(output_wb, mz543_entries)

        if output_excel_path is None:
            run_ts = timestamp or make_run_timestamp()
            output_dir.mkdir(parents=True, exist_ok=True)
            output_excel_path = output_dir / f'kontracts_{run_ts}.xlsx'
        else:
            output_excel_path = Path(output_excel_path)

        prepare_workbook_for_recalculation(output_wb)
        save_workbook_atomically(output_wb, output_excel_path)
        saved_excel_path = output_excel_path
        try:
            display_path = saved_excel_path.relative_to(BASE_DIR)
        except ValueError:
            display_path = saved_excel_path
        print(f'Готовый Excel сохранен: {display_path}')
    elif not total_ready:
        print('WARN: ни один контракт не обработан; Excel-файл в output не создан')

    print('')
    print('Итог:')
    print(f'Обработано контрактов: {total_ready}')
    print(f'Пропущено без документов: {skipped}')
    print(f'Ошибок ЕИС: {eis_errors}')
    print(f'Ошибок документов: {document_errors}')
    print(f'Ошибок проверки данных: {validation_errors}')
    print(f'Подозрительных предупреждений: {suspicious_warnings}')

    return RunMainResult(
        report_lines=report_lines,
        changed_publication_notices=changed_publication_notices,
        output_excel_path=saved_excel_path,
        errors_count=eis_errors + document_errors + validation_errors,
    )


def prepare_workbook_for_recalculation(workbook):
    workbook.calculation.calcMode = "auto"
    workbook.calculation.fullCalcOnLoad = True
    workbook.calculation.forceFullCalc = True


def build_notice_report_lines(notice_number, result):
    if (
        not result.control_changes
        and not result.price_report_lines
        and not result.fas_report_lines
        and not result.missing_field_lines
        and not result.quantity_warning_lines
    ):
        return []

    lines = [f'{notice_number}:']
    for change in result.control_changes:
        lines.append(format_change_line(change))
    lines.extend(result.price_report_lines)
    lines.extend(result.fas_report_lines)
    lines.extend(result.missing_field_lines)
    lines.extend(result.quantity_warning_lines)

    return lines


def build_price_report_lines(data):
    word_price = data.get("Цена контракта")
    eis_price = data.get("Цена контракта ЕИС")

    if not is_numeric_price(word_price) or not is_numeric_price(eis_price):
        return []

    return [
        '    - Изменение цены контракта: '
        f'Word/AE {format_report_value(word_price)}, '
        f'ЕИС/AF {format_report_value(eis_price)}'
    ]


def is_delivery_control_change(change):
    field = change.field.replace(' (формат)', '')
    return (
        field == 'Общее количество товара'
        or field.startswith('Количество товара по ')
        or field.startswith('Срок поставки по ')
        or field.startswith('Срок предоставления документов по ')
    )


def format_change_line(change):
    return (
        f'    - {change.sheet_name} {change.cell} {change.field}: '
        f'было {format_report_value(change.old_value)}, '
        f'стало {format_report_value(change.new_value)}'
    )


def format_report_value(value):
    if value in (None, ''):
        return 'пусто'
    if isinstance(value, datetime):
        return value.strftime('%d.%m.%Y')
    if isinstance(value, date):
        return value.strftime('%d.%m.%Y')
    if isinstance(value, (int, float)) and not isinstance(value, bool):
        if float(value).is_integer():
            return str(int(value))
        return f'{float(value):.2f}'.replace('.', ',')

    return str(value).replace('\r\n', '\n').replace('\r', '\n').replace('\n', ' / ')


def write_detailed_report(log_file, report_lines):
    log_file.write('\n\nОтчет изменений по контролю поставки, цене и ФАС:\n')
    if not report_lines:
        log_file.write('Изменений по контролируемым полям, цене и ФАС нет\n')
    else:
        for line in report_lines:
            log_file.write(f'{line}\n')
    log_file.flush()


def validate_output_directory(input_dir, output_dir, source_excel_path=None):
    from pathlib import Path

    output_resolved = Path(output_dir).resolve()
    protected_paths = [Path(input_dir).resolve()]
    if source_excel_path is not None:
        protected_paths.append(Path(source_excel_path).resolve())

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
    from pathlib import Path

    output_dir = Path(output_dir)
    output_dir.mkdir(parents=True, exist_ok=True)
    for path in output_dir.iterdir():
        if path.name == '.gitkeep':
            continue
        if path.is_symlink() or not path.is_dir():
            path.unlink()
        else:
            shutil.rmtree(path)


def main(
    input_dir=INPUT_DIR,
    output_dir=OUTPUT_DIR,
    template_path=KONTRACTS_TEMPLATE_PATH,
    source_excel_path=None,
    write_enabled=True,
):
    validate_output_directory(input_dir, output_dir, source_excel_path=source_excel_path)
    clear_output_directory(output_dir)
    timestamp = make_run_timestamp()
    log_path = create_log_path(output_dir, prefix='kontracts', timestamp=timestamp)
    original_stdout = sys.stdout
    run_result = RunMainResult()

    with open(log_path, 'w', encoding='utf-8') as log_file:
        sys.stdout = TeeOutput(original_stdout, log_file)
        try:
            run_result = run_main(
                input_dir=input_dir,
                output_dir=output_dir,
                template_path=template_path,
                source_excel_path=source_excel_path,
                write_enabled=write_enabled,
                timestamp=timestamp,
            )

            write_detailed_report(log_file, run_result.report_lines)
            try:
                display_log_path = log_path.relative_to(BASE_DIR)
            except ValueError:
                display_log_path = log_path
            print(f'Отчет сохранен: {display_log_path}')
        finally:
            sys.stdout = original_stdout

    return run_result


def parse_args():
    parser = argparse.ArgumentParser(description='Парсер контрактов и протоколов')
    parser.add_argument(
        '--input',
        default=str(INPUT_DIR),
        help='папка со входными Word и Excel файлами',
    )
    parser.add_argument(
        '--output',
        default=str(OUTPUT_DIR),
        help='папка для сохранения готового Excel и отчета',
    )
    return parser.parse_args()


if __name__ == "__main__":
    args = parse_args()
    main(input_dir=args.input, output_dir=args.output)
