import atexit
import hashlib
import io
import re
import shutil
import tempfile
import zipfile
from functools import lru_cache
from pathlib import Path

from docx import Document

from docx_parser.common import collect_document_lines, is_protocol_filename, normalize_text
from fas_documents import is_fas_document_text
from settings import FILES_DIR

_EXTRACTED_ZIP_CACHE: dict[tuple[str, int, int], list[Path]] = {}
_TEMP_EXTRACT_ROOTS: list[Path] = []


def _cleanup_extracted_zips():
    for root in _TEMP_EXTRACT_ROOTS:
        shutil.rmtree(root, ignore_errors=True)
    _TEMP_EXTRACT_ROOTS.clear()
    _EXTRACTED_ZIP_CACHE.clear()


atexit.register(_cleanup_extracted_zips)


def _decode_zip_name(info: zipfile.ZipInfo) -> str:
    raw = info.filename
    if info.flag_bits & 0x800:
        return raw
    try:
        raw_bytes = raw.encode("cp437")
    except UnicodeEncodeError:
        return raw
    for encoding in ("utf-8", "cp866", "cp1251"):
        try:
            return raw_bytes.decode(encoding)
        except UnicodeDecodeError:
            continue
    return raw


MAX_ZIP_NESTING_DEPTH = 3


def _extract_docx_from_zip_bytes(
    zip_bytes: bytes,
    extract_root: Path,
    extracted: list[Path],
    depth: int = 0,
) -> None:
    if depth > MAX_ZIP_NESTING_DEPTH:
        return
    try:
        with zipfile.ZipFile(io.BytesIO(zip_bytes), "r") as archive:
            for info in archive.infolist():
                if info.is_dir():
                    continue
                decoded = _decode_zip_name(info).replace("\\", "/")
                parts = [p for p in decoded.split("/") if p]
                if not parts or any(p == "__MACOSX" for p in parts):
                    continue
                base_name = Path(parts[-1]).name
                if base_name.startswith("._") or base_name.startswith("~$"):
                    continue
                candidate_name = Path(base_name)
                if candidate_name.suffix.lower() == ".zip":
                    try:
                        nested_bytes = archive.read(info)
                    except Exception:
                        continue
                    _extract_docx_from_zip_bytes(nested_bytes, extract_root, extracted, depth=depth + 1)
                    continue
                if not is_docx_file(candidate_name):
                    continue
                target = extract_root / base_name
                if target.exists():
                    digest = hashlib.sha1(decoded.encode("utf-8", errors="replace")).hexdigest()[:6]
                    target = extract_root / f"{candidate_name.stem}_{digest}{candidate_name.suffix}"
                try:
                    target.write_bytes(archive.read(info))
                except Exception:
                    continue
                extracted.append(target)
    except Exception:
        return


def _iter_docx_files_including_zips(files_dir: Path) -> list[Path]:
    """Return top-level .docx files plus .docx files extracted from (possibly nested) .zip archives."""
    files_dir = Path(files_dir)
    if not files_dir.exists():
        return []

    docx_files = [path for path in sorted(files_dir.glob("*.docx")) if is_docx_file(path)]

    for zip_path in sorted(files_dir.glob("*.zip")):
        if zip_path.name.startswith("~$") or zip_path.name.startswith("._"):
            continue
        try:
            stat = zip_path.stat()
        except OSError:
            continue
        cache_key = (str(zip_path.resolve()), stat.st_mtime_ns, stat.st_size)
        cached = _EXTRACTED_ZIP_CACHE.get(cache_key)
        if cached is not None and all(p.exists() for p in cached):
            docx_files.extend(cached)
            continue

        extracted: list[Path] = []
        extract_root = Path(tempfile.mkdtemp(prefix="eis_cli_zip_"))
        _TEMP_EXTRACT_ROOTS.append(extract_root)
        try:
            _extract_docx_from_zip_bytes(zip_path.read_bytes(), extract_root, extracted, depth=0)
        except Exception:
            extracted = []

        _EXTRACTED_ZIP_CACHE[cache_key] = extracted
        docx_files.extend(extracted)

    return docx_files


def is_protocol_file(path):
    return is_protocol_filename(path.name)


def is_docx_file(path):
    return (
        path.suffix.lower() == '.docx'
        and not path.name.startswith('~$')
        and not path.name.startswith('._')
    )


@lru_cache(maxsize=512)
def read_docx_text(path_string):
    try:
        doc = Document(path_string)
    except Exception:
        return ""

    return "\n".join(collect_document_lines(doc))


def document_contains_notice(path, notice_number):
    text = read_docx_text(str(path))
    return notice_number in re.sub(r'\D', '', text)


def _first_match_pos(text: str, markers: tuple[str, ...]) -> int | None:
    positions = [text.find(marker) for marker in markers if marker in text]
    return min(positions) if positions else None


def _heading_document_kind(text_lower: str) -> str | None:
    """Return 'contract' or 'protocol' if the opening heading clearly identifies the document type."""
    heading = text_lower[:400]
    contract_pos = _first_match_pos(
        heading,
        (
            'государственный контракт',
            'проект государственного контракта',
            'контракт №',
            'контракт n',
        ),
    )
    protocol_pos = None
    if 'протокол' in heading and (
        'подведения итогов' in heading
        or 'рассмотрения заявок' in heading
        or 'запроса котировок' in heading
        or 'электронного аукциона' in heading
    ):
        protocol_pos = heading.find('протокол')

    if contract_pos is not None and protocol_pos is not None:
        return 'contract' if contract_pos <= protocol_pos else 'protocol'
    if contract_pos is not None:
        return 'contract'
    if protocol_pos is not None:
        return 'protocol'
    return None


def is_protocol_document(path):
    if is_protocol_file(path):
        return True

    text = normalize_text(read_docx_text(str(path))).lower()[:3000]
    heading_kind = _heading_document_kind(text)
    if heading_kind == 'protocol':
        return True
    if heading_kind == 'contract':
        return False
    return (
        'протокол' in text
        and (
            'подведения итогов' in text
            or 'рассмотрения заявок' in text
            or 'запроса котировок' in text
        )
    )


def is_fas_document(path):
    if is_protocol_file(path):
        return False

    return is_fas_document_text(read_docx_text(str(path)))


def is_contract_document(path):
    if is_protocol_file(path) or is_fas_document(path):
        return False

    text = normalize_text(read_docx_text(str(path))).lower()[:3000]
    heading_kind = _heading_document_kind(text)
    if heading_kind == 'protocol':
        return False
    if heading_kind == 'contract':
        return True
    return (
        'государственный контракт' in text
        or 'контракт №' in text
        or 'контракт n' in text
        or 'проект государственного контракта' in text
    )


def append_unique(paths, path):
    if path not in paths:
        paths.append(path)


def find_documents_by_content(notice_number, files_dir, known_files):
    content_files = []

    for path in _iter_docx_files_including_zips(Path(files_dir)):
        if path in known_files:
            continue
        if is_fas_document(path):
            continue
        if document_contains_notice(path, notice_number):
            content_files.append(path)

    return content_files


def find_document_files(notice_number, files_dir=FILES_DIR):
    files_dir = Path(files_dir)
    all_docx = _iter_docx_files_including_zips(files_dir)
    matched_files = [
        path
        for path in all_docx
        if notice_number in path.name and not is_fas_document(path)
    ]

    protocol_files = [path for path in matched_files if is_protocol_file(path)]
    contract_files = [path for path in matched_files if not is_protocol_file(path)]

    if len(protocol_files) != 1 or len(contract_files) != 1:
        rechecked_contracts = []
        for path in contract_files:
            if is_protocol_document(path):
                append_unique(protocol_files, path)
            else:
                rechecked_contracts.append(path)
        contract_files = rechecked_contracts

    if len(protocol_files) != 1 or len(contract_files) != 1:
        content_files = find_documents_by_content(notice_number, files_dir, set(matched_files))
        for path in content_files:
            append_unique(matched_files, path)
            if is_contract_document(path):
                append_unique(contract_files, path)
            elif is_protocol_document(path):
                append_unique(protocol_files, path)

    return matched_files, protocol_files, contract_files


def describe_document_problem(matched_files, protocol_files, contract_files):
    if not matched_files:
        return 'найдено 0/2, нет контракта и протокола'

    details = []
    if len(contract_files) == 0:
        details.append('нет контракта')
    elif len(contract_files) > 1:
        details.append(f'контрактов {len(contract_files)}')

    if len(protocol_files) == 0:
        details.append('нет протокола')
    elif len(protocol_files) > 1:
        details.append(f'протоколов {len(protocol_files)}')

    found_count = min(len(contract_files), 1) + min(len(protocol_files), 1)
    message = f'найдено {found_count}/2'

    if details:
        message += ', ' + ', '.join(details)

    if len(matched_files) > 2:
        message += f', всего файлов с номером: {len(matched_files)}'

    return message


def find_document_pair(notice_number, files_dir=FILES_DIR, allow_missing_protocol=False):
    matched_files, protocol_files, contract_files = find_document_files(notice_number, files_dir)

    if not matched_files:
        return None

    if allow_missing_protocol and len(contract_files) == 1 and len(protocol_files) == 0:
        return None, contract_files[0]

    if len(protocol_files) != 1 or len(contract_files) != 1:
        problem = describe_document_problem(matched_files, protocol_files, contract_files)
        file_names = ', '.join(path.name for path in matched_files)
        raise ValueError(f'{problem}; файлы: {file_names}')

    return protocol_files[0], contract_files[0]
