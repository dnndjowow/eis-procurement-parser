import re
import time
from urllib.parse import urlencode

import requests
from bs4 import BeautifulSoup

from .common import normalize_text, parse_date, parse_number
from .settings import (
    EIS_CA_BUNDLE,
    EIS_HEADERS,
    EIS_RATE_LIMIT_PAUSE_SECONDS,
    EIS_RATE_LIMIT_REQUESTS,
    EIS_RETRY_ATTEMPTS,
    EIS_RETRY_DELAY_SECONDS,
)


BASE_URL = "https://zakupki.gov.ru"
NOTICE_URL_TYPES = ("ea20", "zk20", "ok20")
RETRYABLE_HTTP_STATUS_CODES = {429, 500, 502, 503, 504}
NORMATIVE_ACT_STOP_WORDS = {
    "от", "в", "на", "по", "для", "с", "и", "о", "об", "к", "из", "при", "за", "до",
    "год", "года", "г", "фз",
}

_EIS_SESSION = None
_EIS_REQUEST_COUNT = 0


def get_eis_session():
    global _EIS_SESSION
    if _EIS_SESSION is None:
        _EIS_SESSION = requests.Session()
    return _EIS_SESSION


def reset_eis_rate_limit():
    global _EIS_REQUEST_COUNT
    _EIS_REQUEST_COUNT = 0


def apply_eis_rate_limit():
    global _EIS_REQUEST_COUNT
    if (
        EIS_RATE_LIMIT_REQUESTS > 0
        and _EIS_REQUEST_COUNT > 0
        and _EIS_REQUEST_COUNT % EIS_RATE_LIMIT_REQUESTS == 0
    ):
        print(
            f"INFO ЕИС: выполнено {_EIS_REQUEST_COUNT} запросов, "
            f"пауза {EIS_RATE_LIMIT_PAUSE_SECONDS} сек..."
        )
        time.sleep(EIS_RATE_LIMIT_PAUSE_SECONDS)
    _EIS_REQUEST_COUNT += 1


ADULT_KBK_CODES = {
    "05609010141892007244",
    "05609020141892007244",
    "05609020141892034244",
    "05609020141892089244",
    "05609020141892005244",
}

CHILD_KBK_CODES = {
    "05609020130592096244",
    "05609020130592099244",
}


def find_notice_by_ikz(ikz):
    params = {"searchString": ikz}
    url = f"{BASE_URL}/epz/order/extendedsearch/results.html?{urlencode(params)}"
    response = fetch_response(url)
    response.encoding = "utf-8"

    notices = extract_notices_from_search_html(response.text)
    if not notices:
        raise ValueError(f"ЕИС: не найден номер извещения по ИКЗ {ikz}")
    if len(notices) > 1:
        raise ValueError(f"ЕИС: по ИКЗ {ikz} найдено несколько извещений: {', '.join(notices)}")

    return notices[0]


def extract_notices_from_search_html(html):
    soup = BeautifulSoup(html, "html.parser")
    notices = []

    entry_blocks = soup.select(".search-registry-entry-block")
    for block in entry_blocks:
        block_notices = []
        for link in block.find_all("a", href=True):
            href_match = re.search(r"regNumber=(087\d{16})", link["href"])
            if href_match:
                notice = href_match.group(1)
                if notice not in block_notices:
                    block_notices.append(notice)
        if not block_notices:
            for match in re.finditer(r"\b087\d{16}\b", block.get_text(" ")):
                notice = match.group(0)
                if notice not in block_notices:
                    block_notices.append(notice)
        for notice in block_notices:
            if notice not in notices:
                notices.append(notice)

    if notices or entry_blocks:
        return notices

    for match in re.finditer(r"\b087\d{16}\b", html):
        notice = match.group(0)
        if notice not in notices:
            notices.append(notice)

    return notices


CARD_REQUIRED_ANY_FIELDS = ("V", "W", "C", "E", "G", "H")


def fetch_purchase_data(notice_number):
    response = None
    last_error = None
    requested_url = None

    for notice_type in NOTICE_URL_TYPES:
        requested_url = f"{BASE_URL}/epz/order/notice/{notice_type}/view/common-info.html?regNumber={notice_number}"
        try:
            response = fetch_response(requested_url)
            break
        except requests.exceptions.HTTPError as error:
            last_error = error
            if error.response is not None and error.response.status_code == 404:
                continue
            raise

    if response is None:
        raise last_error

    response.encoding = "utf-8"
    common_soup = BeautifulSoup(response.text, "html.parser")
    parsed_info = parse_common_info(common_soup)

    if not any(parsed_info.get(field) not in (None, "") for field in CARD_REQUIRED_ANY_FIELDS):
        raise ValueError(
            f"ЕИС: получена страница без данных карточки закупки {notice_number} "
            "(возможны технические работы или блокировка)"
        )

    final_url = getattr(response, "url", None) or requested_url
    data = {}
    data["D"] = notice_number
    data["R"] = final_url
    data.update(parsed_info)
    if data.get("P"):
        conflict_warning = detect_normative_act_kbk_conflict(
            data["P"],
            kbk_values=(data.get("AH"), data.get("AI")),
        )
        if conflict_warning:
            data["_npa_kbk_warning"] = conflict_warning
        data["P"] = enrich_normative_act(
            data["P"],
            kbk_values=(data.get("AH"), data.get("AI")),
            is_quotation=is_quotation_request_url(final_url),
        )
    return data


def is_quotation_request_url(url):
    return "/notice/zk" in str(url or "").lower()


def detect_normative_act_kbk_conflict(act, kbk_values=()):
    """Return a diagnostic warning string if explicit 1512 subcategory conflicts with KBK code."""
    text = normalize_text(act)
    if not text or not re.match(r"^1512\b", text):
        return None

    has_tub = bool(re.search(r"\bтуб\b", text, flags=re.IGNORECASE))
    has_vich = bool(re.search(r"\bвич\b", text, flags=re.IGNORECASE))
    kbk_list = [str(v).strip() for v in kbk_values if v not in (None, "")]
    kbk_text = " ".join(kbk_list)

    if has_tub and not has_vich and "2005" in kbk_text and "2007" not in kbk_text:
        return (
            f"конфликт НПА «{text}» и КБК ({', '.join(kbk_list)}, код 2005 указывает на ВИЧ); "
            "сохранена исходная программа — проверь вручную"
        )
    if has_vich and not has_tub and "2007" in kbk_text and "2005" not in kbk_text:
        return (
            f"конфликт НПА «{text}» и КБК ({', '.join(kbk_list)}, код 2007 указывает на ТУБ); "
            "сохранена исходная программа — проверь вручную"
        )
    return None


def enrich_normative_act(act, kbk_values=(), is_quotation=False):
    text = normalize_text(act)
    if not text:
        return act

    if re.match(r"^1512\b", text):
        has_tub = bool(re.search(r"\bтуб\b", text, flags=re.IGNORECASE))
        has_vich = bool(re.search(r"\bвич\b", text, flags=re.IGNORECASE))
        kbk_text = " ".join(str(value or "") for value in kbk_values)
        if not has_tub and not has_vich:
            if "2007" in kbk_text:
                text = re.sub(r"^(1512)\b", r"\1 туб", text, count=1)
            elif "2005" in kbk_text:
                text = re.sub(r"^(1512)\b", r"\1 вич", text, count=1)

    if is_quotation and not re.search(r"(?:^|\s)зк$", text, flags=re.IGNORECASE):
        text = f"{text} зк"

    return text


def fetch_soup(url):
    response = fetch_response(url)
    response.encoding = "utf-8"
    return BeautifulSoup(response.text, "html.parser")


def is_retryable_eis_error(error):
    if isinstance(error, requests.exceptions.SSLError):
        return False
    if isinstance(error, (requests.exceptions.Timeout, requests.exceptions.ConnectionError)):
        return True
    if isinstance(error, requests.exceptions.HTTPError):
        response = error.response
        if response is not None:
            return response.status_code in RETRYABLE_HTTP_STATUS_CODES or response.status_code >= 500
    return False


def fetch_response(url, attempts=EIS_RETRY_ATTEMPTS):
    last_error = None
    session = get_eis_session()

    for attempt in range(1, attempts + 1):
        try:
            apply_eis_rate_limit()
            response = session.get(
                url,
                headers=EIS_HEADERS,
                timeout=30,
                verify=get_eis_verify(),
            )
            response.raise_for_status()
            return response
        except Exception as error:
            last_error = error
            if not is_retryable_eis_error(error):
                raise

        if attempt < attempts:
            print(f"WARN ЕИС: повтор {attempt}/{attempts} ({format_eis_error(last_error)})")
            time.sleep(EIS_RETRY_DELAY_SECONDS * attempt)

    raise last_error


def get_eis_verify():
    if EIS_CA_BUNDLE.exists():
        return str(EIS_CA_BUNDLE)

    return True


def format_eis_error(error):
    if isinstance(error, requests.exceptions.SSLError):
        return "ошибка SSL-сертификата ЕИС"
    if isinstance(error, requests.exceptions.Timeout):
        return "таймаут подключения"
    if isinstance(error, requests.exceptions.ConnectionError):
        return "ошибка подключения"
    if isinstance(error, requests.exceptions.HTTPError):
        response = error.response
        if response is not None:
            return f"HTTP {response.status_code}"
        return "HTTP-ошибка"

    return str(error)


def parse_common_info(soup):
    data = {}

    object_name = get_section_value(soup, "Наименование объекта закупки") or get_card_value(soup, "Объект закупки")
    data["V"] = parse_drug_from_object_name(object_name)
    data["P"] = parse_normative_act(object_name)
    data["E"] = parse_date(get_section_value(soup, "Дата и время начала срока подачи заявок"))
    data["G"] = parse_date(get_section_value(soup, "Дата и время окончания срока подачи заявок"))
    data["H"] = parse_date(get_section_value(soup, "Дата подведения итогов определения поставщика (подрядчика, исполнителя)"))
    data["W"] = parse_number(get_section_value(soup, "Начальная (максимальная) цена контракта"))
    data["C"] = normalize_text(get_section_value(soup, "Идентификационный код закупки (ИКЗ)"))
    data["AK"] = parse_date(get_section_value(soup, "Срок исполнения контракта"))
    data["BW"] = parse_security_percent(get_section_value(soup, "Размер обеспечения исполнения контракта"))
    data.update(parse_financing(soup))
    data.update(parse_kbk(soup))
    data.update(parse_medicine_table(soup))

    data["AE"] = 0
    data["CK"] = 0
    return {key: value for key, value in data.items() if value not in (None, "")}


def get_section_value(soup, label):
    label_normalized = normalize_text(label).lower()
    for title in soup.find_all("span", class_="section__title"):
        title_text = normalize_text(title.get_text(" ")).lower()
        if title_text == label_normalized:
            section = title.find_parent("section")
            if not section:
                continue
            info = section.find("span", class_="section__info")
            if info:
                return normalize_text(info.get_text(" "))
    return None


def get_card_value(soup, label):
    lines = [
        normalize_text(line)
        for line in soup.get_text("\n").splitlines()
        if normalize_text(line)
    ]
    for index, line in enumerate(lines):
        if line == label and index + 1 < len(lines):
            return lines[index + 1]
    return None


def parse_drug_from_object_name(value):
    text = normalize_text(value)
    if not text:
        return None

    match = re.search(
        r"Поставка иммунобиологического лекарственного препарата\s+для иммунопрофилактики\s+(.+?)\s+в рамках",
        text,
        flags=re.IGNORECASE,
    )
    if match:
        return normalize_drug_name(match.group(1))

    match = re.search(
        r"Поставка иммунобиологического лекарственного препарата\s+(.+?)\s+в рамках",
        text,
        flags=re.IGNORECASE,
    )
    if match:
        return normalize_drug_name(match.group(1))

    match = re.search(
        r"Поставка лекарственного препарата\s+(.+?)\s+в рамках",
        text,
        flags=re.IGNORECASE,
    )
    if match:
        return normalize_drug_name(match.group(1))

    return normalize_drug_name(text)


def normalize_drug_name(value):
    text = normalize_text(value).strip(" .")
    if not text:
        return None

    prefix_patterns = (
        r"^(?:на\s+)?поставк[ауи]\s+",
        r"^иммунобиологическ(?:ого|их)\s+",
        r"^лекарственн(?:ого|ых)\s+препарат(?:а|ов)\s+",
        r"^для\s+(?:иммунопрофилактики|медицинского\s+применения)\s+",
    )
    changed = True
    while changed and text:
        changed = False
        for pattern in prefix_patterns:
            updated = re.sub(pattern, "", text, count=1, flags=re.IGNORECASE).strip(" .")
            if updated != text:
                text = updated
                changed = True

    return text[:1].upper() + text[1:] if text else None


def parse_normative_act(value):
    text = normalize_text(value)
    if not text:
        return None

    act_pattern = r"№\s*([0-9]+)(?:(-[А-Яа-яA-Za-z]+)|\s+([А-Яа-яA-Za-z]+))?"
    for match in re.finditer(act_pattern, text):
        number, dash_suffix, space_suffix = match.groups()
        if number in {"44", "223"} and (
            (dash_suffix or "").lower() == "-фз"
            or (space_suffix or "").lower() == "фз"
        ):
            continue

        if dash_suffix:
            return normalize_text(f"{number}{dash_suffix}")
        if space_suffix and space_suffix.lower() not in NORMATIVE_ACT_STOP_WORDS and len(space_suffix) <= 5:
            return normalize_text(f"{number} {space_suffix}")
        return number

    return None


def parse_security_percent(value):
    match = re.search(r"\((\d+(?:[,.]\d+)?)\s*%\)", normalize_text(value))
    if not match:
        return None
    return parse_number(match.group(1))


def _is_financing_grand_total_row(cells):
    first_text = normalize_text(cells[0]).lower().rstrip(": ") if cells else ""
    return first_text in {
        "итого",
        "итог",
        "всего",
        "итого по закупке",
        "всего по закупке",
        "итого финансирование",
        "всего финансирование",
        "общий итог",
    }


def _is_financing_subtotal_row(cells):
    first_text = normalize_text(cells[0]).lower() if cells else ""
    if _is_financing_grand_total_row(cells):
        return False
    return (
        "промежуточн" in first_text
        or "в том числе" in first_text
        or "в т.ч." in first_text
        or first_text.startswith("итого по ")
        or first_text.startswith("всего по ")
    )


def parse_financing(soup):
    result = {"X": 0, "Y": 0, "Z": 0}
    table = find_financing_table(soup)
    if not table:
        return result

    rows = table.find_all("tr")
    if len(rows) < 2:
        return result

    headers = [normalize_text(cell.get_text(" ")) for cell in rows[0].find_all(["th", "td"])]
    year_columns = []
    for index, header in enumerate(headers):
        year_match = re.search(r"На\s+(\d{4})\s+год", header)
        if year_match:
            year_columns.append((index, int(year_match.group(1))))

    if not year_columns:
        return result

    data_rows = []
    for tr in rows[1:]:
        cells = [normalize_text(cell.get_text(" ")) for cell in tr.find_all(["th", "td"])]
        if any(cells):
            data_rows.append(cells)

    if not data_rows:
        return result

    # 1. Prefer an unambiguous grand-total row ("Итого"/"Всего") if present.
    # 2. Otherwise sum regular source rows (skipping per-source subtotals).
    # 3. If the table ONLY consists of per-source "Итого по источнику ..." rows, sum them all.
    grand_total_rows = [r for r in data_rows if _is_financing_grand_total_row(r)]
    yearly_totals = {year: 0 for _, year in year_columns}

    if grand_total_rows:
        chosen_row = grand_total_rows[-1]
        for col_idx, year in year_columns:
            if col_idx < len(chosen_row):
                amount = parse_number(chosen_row[col_idx]) or 0
                yearly_totals[year] = amount
    else:
        source_rows = [r for r in data_rows if not _is_financing_subtotal_row(r)]
        rows_to_sum = source_rows if source_rows else data_rows
        for row_cells in rows_to_sum:
            for col_idx, year in year_columns:
                if col_idx < len(row_cells):
                    amount = parse_number(row_cells[col_idx]) or 0
                    yearly_totals[year] = round(yearly_totals[year] + amount, 2)

    yearly_amounts = [
        (year, int(amount) if float(amount).is_integer() else amount)
        for _, year in year_columns
        for amount in (yearly_totals[year],)
        if amount
    ]

    if yearly_amounts:
        result["B"] = "-".join(str(year) for year, _ in yearly_amounts)
        result["_financing_years"] = [year for year, _ in yearly_amounts]

    if len(yearly_amounts) > 1:
        for column, (_, amount) in zip(["X", "Y", "Z"], yearly_amounts):
            result[column] = amount

    return result


def find_financing_table(soup):
    for table in soup.find_all("table"):
        text = normalize_text(table.get_text(" ")).lower()
        has_year_column = re.search(r"на\s+\d{4}\s+год", text)
        if has_year_column and "всего" in text:
            return table

    return None


def parse_kbk(soup):
    result = {}
    table = find_kbk_table(soup)
    if not table:
        return result

    grouped_kbks = {}
    unknown_kbks = []
    rows = table.find_all("tr")[1:]
    for row in rows:
        cells = [normalize_text(cell.get_text(" ")) for cell in row.find_all(["th", "td"])]
        if not cells or "Итого" in cells[0]:
            continue

        kbk = re.sub(r"\D", "", cells[0])
        if not kbk:
            continue

        target_column, is_known = classify_kbk(kbk)
        if not is_known and kbk not in unknown_kbks:
            unknown_kbks.append(kbk)
        if target_column:
            column_values = grouped_kbks.setdefault(target_column, [])
            if kbk not in column_values:
                column_values.append(kbk)

    for column, values in grouped_kbks.items():
        result[column] = "\n".join(values)

    if unknown_kbks:
        result["_unknown_kbks"] = unknown_kbks

    return result


def find_kbk_table(soup):
    for table in soup.find_all("table"):
        text = normalize_text(table.get_text(" ")).lower()
        if "кбк" in text and re.search(r"на\s+20\d{2}\s+год", text):
            return table

    return find_table_by_headers(soup, ["КБК"])


def classify_kbk(kbk):
    if kbk in CHILD_KBK_CODES:
        return "AI", True
    if kbk in ADULT_KBK_CODES:
        return "AH", True

    if "1305920" in kbk:
        return "AI", True

    return "AH", False


def parse_medicine_table(soup):
    result = {}
    variant_table = find_table_by_headers(soup, ["Код позиции", "Цена за ед."])
    if variant_table:
        text = normalize_text(variant_table.get_text(" "))
        okpd_match = re.search(r"\b\d{2}\.\d{2}\.\d{2}\.\d{3}\b", text)
        if okpd_match:
            result["AJ"] = okpd_match.group(0)

    return result


def find_table_by_headers(soup, required_headers):
    for table in soup.find_all("table"):
        text = normalize_text(table.get_text(" ")).lower()
        if all(header.lower() in text for header in required_headers):
            return table
    return None
