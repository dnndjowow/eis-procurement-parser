import re
import unicodedata
from typing import List

from docx import Document


def is_protocol_filename(filename: str) -> bool:
    filename = unicodedata.normalize('NFC', str(filename)).casefold().replace('ё', 'е')
    filename = re.sub(r'[\s_-]+', ' ', filename)
    # A revised contract may mention a disagreement protocol in its filename.
    filename = re.sub(
        r'\bс учетом протокола(?: согласования)? разногласий\b',
        '',
        filename,
    )
    return 'ппиоп' in filename or 'протокол' in filename


def normalize_text(text: str) -> str:
    """Нормализует пробелы, переносы и неразрывные пробелы."""
    return ' '.join(str(text or '').replace('\xa0', ' ').split())


def clean_price_value(price_text: str) -> str:
    cleaned = normalize_text(price_text).replace(' ', '').replace('\u202f', '')
    if re.fullmatch(r'\d{1,3}(?:\.\d{3})+,\d{1,2}', cleaned):
        cleaned = cleaned.replace('.', '')
    return cleaned


def price_to_float(price_text: str) -> float:
    return float(clean_price_value(price_text).replace(',', '.'))


def collect_document_lines(doc: Document) -> List[str]:
    lines = []

    for paragraph in doc.paragraphs:
        text = normalize_text(paragraph.text)
        if text:
            lines.append(text)

    for table in doc.tables:
        for row in table.rows:
            row_text = ' | '.join(normalize_text(cell.text) for cell in row.cells)
            if row_text.strip(' |'):
                lines.append(row_text)

    return lines
