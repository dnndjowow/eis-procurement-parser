import requests
from bs4 import BeautifulSoup
import json
import re
import sys
import os
import time
from urllib.parse import urljoin

from settings import (
    EIS_CA_BUNDLE,
    EIS_RATE_LIMIT_PAUSE_SECONDS,
    EIS_RATE_LIMIT_REQUESTS,
)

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

DEFAULT_HEADERS = {
    'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120.0.0.0 Safari/537.36',
    'Accept': 'text/html,application/xhtml+xml,application/xml;q=0.9,image/webp,image/apng,*/*;q=0.8',
    'Accept-Language': 'ru-RU,ru;q=0.9,en-US;q=0.8,en;q=0.7',
    'Connection': 'keep-alive',
    'Referer': 'https://zakupki.gov.ru/',
    'Upgrade-Insecure-Requests': '1',
    'Sec-Fetch-Dest': 'document',
    'Sec-Fetch-Mode': 'navigate',
    'Sec-Fetch-Site': 'same-origin',
    'Sec-Fetch-User': '?1',
    'Cache-Control': 'max-age=0',
}


def get_eis_verify():
    if EIS_CA_BUNDLE.exists():
        return str(EIS_CA_BUNDLE)

    return True


# Функция для извлечения названия поставщика
def extract_supplier_name(text):
    """Извлекает название поставщика только из скобок, убирая кавычки"""
    if not text:
        return "Не найдено"
    
    matches = re.findall(r'\((.*?)\)', text)
    
    if matches:
        supplier_text = matches[-1]
        supplier_text = supplier_text.replace('"', '').replace("'", "").strip()
        
        if '/' in supplier_text:
            supplier_text = supplier_text.split('/')[0].strip()
        
        return supplier_text
    return "Не найдено"

# УЛУЧШЕННАЯ Функция для очистки цены
def clean_price(price_text):
    """Убирает пробелы и лишний текст из цены контракта"""
    if price_text == "Не найдено":
        return price_text
    
    # 1. Убираем текст "Загрузка..." и другие нечисловые фрагменты
    price_text = re.sub(r'Загрузка\.\.\.', '', price_text, flags=re.IGNORECASE)
    price_text = re.sub(r'\s+', ' ', price_text)  # Заменяем множественные пробелы на один
    
    # 2. Ищем числовую часть цены (с запятой в качестве десятичного разделителя)
    price_match = re.search(r'[\d\s]+\d[\d\s]*,\d+', price_text)
    
    if price_match:
        # Берем только числовую часть
        price_text = price_match.group(0)
    else:
        # Альтернативный поиск: любой формат с числами
        price_match = re.search(r'[\d\s,\.]+', price_text)
        if price_match:
            price_text = price_match.group(0)
    
    # 3. Убираем все пробелы и лишние символы
    cleaned_price = price_text.replace(' ', '').replace('\xa0', '').replace('\u202f', '').replace('\u2009', '')
    
    # 4. Убираем лишние символы в начале и конце
    cleaned_price = cleaned_price.strip()
    
    return cleaned_price

def find_contract_urls_by_notice_number(notice_number, headers=None):
    """
    Ищет контракты в ЕИС по номеру извещения/закупки и возвращает ссылки на карточки.
    Логика поиска перенесена из parser_eis.py.
    """
    if headers is None:
        headers = DEFAULT_HEADERS

    search_url = (
        'https://zakupki.gov.ru/epz/contract/search/results.html?searchString='
        + str(notice_number)
        + '&morphology=on&fz44=on&contractStageList_0=on&contractStageList_1=on'
        + '&contractStageList_2=on&contractStageList_3=on&contractStageList=0%2C1%2C2%2C3'
        + '&budgetLevelsIdNameHidden=%7B%7D&sortBy=UPDATE_DATE&pageNumber=1'
        + '&sortDirection=false&recordsPerPage=_10&showLotsInfoHidden=false'
    )

    apply_eis_rate_limit()
    response = get_eis_session().get(search_url, headers=headers, timeout=30, verify=get_eis_verify())
    response.raise_for_status()
    response.encoding = 'utf-8'

    soup = BeautifulSoup(response.text, 'html.parser')
    contract_blocks = soup.find_all('div', class_='search-registry-entry-block box-shadow-search-input')

    if not contract_blocks:
        raise ValueError('Не удалось найти контракт по номеру извещения')

    contract_urls = []
    for block in contract_blocks:
        link = block.find('a', href=True)
        if link:
            href = link['href']
            if href.startswith('http'):
                contract_urls.append(href)
            else:
                contract_urls.append('https://zakupki.gov.ru' + href)

    if not contract_urls:
        raise ValueError('Не удалось получить ссылку контракта из результатов поиска')

    return contract_urls

def _save_json_file(path_json, payload):
    if not path_json:
        return

    parent_dir = os.path.dirname(path_json)
    if parent_dir:
        os.makedirs(parent_dir, exist_ok=True)

    with open(path_json, 'w', encoding='utf-8') as f:
        json.dump(payload, f, ensure_ascii=False, indent=2)


def _find_section_info(title_tag):
    """Find the .section__info element belonging strictly to title_tag, never crossing to a neighbor section."""
    if title_tag is None:
        return None

    for sibling in title_tag.next_siblings:
        if not getattr(sibling, "name", None):
            continue
        classes = sibling.get("class") or []
        if "section__title" in classes:
            return None
        if "section__info" in classes:
            return sibling
        nested_title = sibling.find(class_="section__title")
        if nested_title is not None:
            return None
        nested_info = sibling.find(class_="section__info")
        if nested_info is not None:
            return nested_info

    parent = title_tag.parent
    if parent is not None and parent.name not in ("body", "html", "[document]"):
        titles_in_parent = parent.find_all(class_="section__title")
        if len(titles_in_parent) == 1:
            return parent.find("span", class_="section__info") or parent.find(class_="section__info")

    return None


def _normalize_compare_contract_num(value):
    return re.sub(r"[\s№#]+", "", str(value or "")).casefold()


def parse_eis_by_notice_number(
    notice_number,
    path_json=None,
    headers=None,
    raise_on_error=False,
    expected_contract_number=None,
    expected_registry_number=None,
):
    """
    Ищет карточку контракта по номеру извещения/закупки.
    При нескольких карточках сверяет номер контракта / реестровой записи и фиксирует предупреждение при неоднозначности.
    """
    contract_urls = find_contract_urls_by_notice_number(notice_number, headers=headers)
    if len(contract_urls) == 1:
        return parse_eis_page(
            contract_urls[0],
            path_json=path_json,
            headers=headers,
            raise_on_error=raise_on_error,
        )

    norm_expected_reg = re.sub(r"\D", "", str(expected_registry_number or ""))
    if norm_expected_reg:
        for url in contract_urls:
            if norm_expected_reg in url:
                return parse_eis_page(
                    url,
                    path_json=path_json,
                    headers=headers,
                    raise_on_error=raise_on_error,
                )

    norm_expected_num = _normalize_compare_contract_num(expected_contract_number)
    parsed_candidates = []
    matched_candidates = []
    for url in contract_urls:
        candidate = parse_eis_page(
            url,
            path_json=None,
            headers=headers,
            raise_on_error=raise_on_error,
        )
        parsed_candidates.append(candidate)
        eis_block = candidate.get("eis", {})
        cand_reg = re.sub(r"\D", "", str(eis_block.get("Номер реестровой записи контракта") or ""))
        cand_num = _normalize_compare_contract_num(eis_block.get("Номер контракта"))
        if norm_expected_reg and cand_reg == norm_expected_reg:
            matched_candidates.append(candidate)
        elif norm_expected_num and cand_num and cand_num == norm_expected_num:
            matched_candidates.append(candidate)

    if len(matched_candidates) == 1:
        chosen = matched_candidates[0]
        _save_json_file(path_json, chosen)
        return chosen

    chosen = parsed_candidates[0]
    registry_list = [
        str(c.get("eis", {}).get("Номер реестровой записи контракта") or c.get("eis", {}).get("URL страницы") or "")
        for c in parsed_candidates
    ]
    chosen["_eis_warning"] = (
        f"в ЕИС найдено несколько карточек контракта ({len(contract_urls)}: {', '.join(registry_list)}); "
        "не удалось однозначно сопоставить с договором, выбрана первая по дате обновления — проверь вручную"
    )
    _save_json_file(path_json, chosen)
    return chosen

# Основная функция для парсинга страницы
def parse_eis_page(url, path_json=None, headers=None, raise_on_error=False):
    """
    Парсит страницу контракта EIS и возвращает данные в виде словаря
    
    Args:
        url (str): URL страницы контракта
        path_json (str, optional): Путь для сохранения JSON. Если None, не сохраняет.
        headers (dict, optional): Заголовки HTTP-запроса
        raise_on_error (bool, optional): Пробрасывать исключения вместо возврата словаря ошибок
    
    Returns:
        dict: Словарь с данными контракта
    """
    # Заголовки по умолчанию
    if headers is None:
        headers = DEFAULT_HEADERS
    
    try:
        # Отправляем GET-запрос к сайту
        apply_eis_rate_limit()
        response = get_eis_session().get(url, headers=headers, timeout=30, verify=get_eis_verify())
        response.raise_for_status()
        
        response.encoding = 'utf-8'
        soup = BeautifulSoup(response.text, 'html.parser')
        page_url = response.url or url
        
        # 0. Номер реестровой записи контракта
        registry_number_value = "Не найдено"
        registry_link = soup.find('a', href=re.compile(r'/epz/contract/contractCard/common-info\.html\?reestrNumber='))
        
        if registry_link:
            page_url = urljoin('https://zakupki.gov.ru', registry_link.get('href', page_url))
            registry_text = registry_link.text.strip()
            # Убираем символ № и пробелы
            registry_number_value = registry_text.replace('№', '').replace(' ', '')
        else:
            # Альтернативный поиск через span с классом cardMainInfo_
            registry_span = soup.find('span', class_='cardMainInfo_')
            if registry_span:
                registry_link = registry_span.find('a')
                if registry_link:
                    registry_text = registry_link.text.strip()
                    registry_number_value = registry_text.replace('№', '').replace(' ', '')
                else:
                    registry_text = registry_span.text.strip()
                    registry_number_value = registry_text.replace('№', '').replace(' ', '')
        
        # 1. Дата заключения контракта
        date_conclusion = soup.find('span', class_='section__title', string='Дата заключения контракта')
        if not date_conclusion:
            date_conclusion = soup.find(lambda tag: tag.name == 'span' and 'Дата заключения контракта' in tag.text)

        date_conclusion_value = "Не найдено"
        if date_conclusion:
            date_conclusion_info = _find_section_info(date_conclusion)
            if date_conclusion_info:
                date_conclusion_value = date_conclusion_info.text.strip()

        # 2. Цена контракта
        price = soup.find('span', class_='section__title', string='Цена контракта')
        if not price:
            price = soup.find(lambda tag: tag.name == 'span' and 'Цена контракта' in tag.text)
        
        price_value = "Не найдено"
        if price:
            price_info = _find_section_info(price)
            if price_info:
                # Получаем текст и очищаем
                raw_price = price_info.text.strip()
                price_value = clean_price(raw_price)
                
        # 3. Дата окончания исполнения контракта
        date_end = soup.find('span', class_='section__title', string='Дата окончания исполнения контракта')
        if not date_end:
            date_end = soup.find(lambda tag: tag.name == 'span' and 'Дата окончания исполнения контракта' in tag.text)
        
        date_end_value = "Не найдено"
        if date_end:
            date_end_info = _find_section_info(date_end)
            if date_end_info:
                date_end_value = date_end_info.text.strip()

        # 4. Номер контракта
        contract_number = soup.find('span', class_='section__title', string='Номер контракта')
        if not contract_number:
            contract_number = soup.find(lambda tag: tag.name == 'span' and 'Номер контракта' in tag.text)
        
        contract_number_value = None
        if contract_number:
            contract_info = _find_section_info(contract_number)
            if contract_info:
                cleaned_contract_number = contract_info.text.strip()
                if cleaned_contract_number and cleaned_contract_number.casefold() != "не найдено":
                    contract_number_value = cleaned_contract_number

        # 5. Информация о поставщиках
        supplier_name = "Не найдено"
        inn_value = "Не найдено"
        
        supplier_header = soup.find('h2', class_='blockInfo__title', string='Информация о поставщиках')
        
        if not supplier_header:
            supplier_header = soup.find(lambda tag: tag.name == 'h2' and 'поставщиках' in tag.text)
        
        if supplier_header:
            table = supplier_header.find_next('table', class_='blockInfo__table')
            
            if not table:
                table = supplier_header.find_next('table')
            
            if table:
                first_row = None
                tbody = table.find('tbody', class_='tableBlock__body')
                if tbody:
                    first_row = tbody.find('tr', class_='tableBlock__row')
                else:
                    first_row = table.find('tr', class_='tableBlock__row')
                
                if first_row:
                    first_cell = first_row.find('td', class_='tableBlock__col_first')
                    if not first_cell:
                        first_cell = first_row.find('td')
                    
                    if first_cell:
                        all_text = first_cell.get_text(" ", strip=True)
                        
                        supplier_name = extract_supplier_name(all_text)
                        
                        if supplier_name == "Не найдено":
                            parts = re.split(r'ИНН:|КПП:', all_text)
                            if parts:
                                supplier_name = parts[0].strip()
                        
                        inn_match = re.search(r'ИНН:\s*(\d+)', all_text)
                        if inn_match:
                            inn_value = inn_match.group(1)

        # Создаем структуру данных
        eis_data = {
            "eis": {
                "URL страницы": page_url,
                "Номер реестровой записи контракта": registry_number_value,
                "Дата заключения контракта": date_conclusion_value,
                "Цена контракта": price_value,
                "Дата окончания исполнения контракта": date_end_value,
                "Номер контракта": contract_number_value,
                "Поставщик": supplier_name,
                "ИНН": inn_value
            }
        }
        
        # Сохраняем в файл, если указан путь
        _save_json_file(path_json, eis_data)
        
        return eis_data

    except requests.exceptions.RequestException as e:
        error_data = {
            "eis": {
                "URL страницы": url,
                "Номер реестровой записи контракта": "Ошибка подключения",
                "Дата заключения контракта": "Ошибка подключения",
                "Цена контракта": "Ошибка подключения",
                "Дата окончания исполнения контракта": "Ошибка подключения",
                "Номер контракта": "Ошибка подключения",
                "Поставщик": "Ошибка подключения",
                "ИНН": "Ошибка подключения"
            }
        }
        
        _save_json_file(path_json, error_data)
        if raise_on_error:
            raise
        
        print(f"Ошибка при подключении к сайту: {e}")
        return error_data
        
    except Exception as e:
        error_data = {
            "eis": {
                "URL страницы": url,
                "Номер реестровой записи контракта": "Ошибка обработки",
                "Дата заключения контракта": "Ошибка обработки",
                "Цена контракта": "Ошибка обработки",
                "Дата окончания исполнения контракта": "Ошибка обработки",
                "Номер контракта": "Ошибка обработки",
                "Поставщик": "Ошибка обработки",
                "ИНН": "Ошибка обработки"
            }
        }
        
        _save_json_file(path_json, error_data)
        if raise_on_error:
            raise
        
        print(f"Ошибка при обработке данных: {e}")
        import traceback
        traceback.print_exc()
        return error_data

# Если файл запускается напрямую (для тестирования)
if __name__ == "__main__":
    notice_number = "0873400003926000216"
    data = parse_eis_by_notice_number(notice_number)
    print(json.dumps(data, ensure_ascii=False, indent=2))
