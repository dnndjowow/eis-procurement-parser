import argparse
from dataclasses import dataclass, field
from datetime import datetime
from email.parser import BytesParser
from email.policy import default as email_default_policy
from http import HTTPStatus
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
import io
import json
import mimetypes
import os
from pathlib import Path
import queue
import re
import shutil
import socket
import subprocess
import sys
import threading
import time
from urllib.parse import quote, unquote, urlparse
import uuid
import webbrowser
import zipfile


BASE_DIR = Path(__file__).resolve().parents[1]
CONTRACTS_DIR = BASE_DIR / "script_kontracts"
STATIC_DIR = Path(__file__).resolve().parent / "static"
RUNS_DIR = BASE_DIR / "runs"

if str(BASE_DIR) not in sys.path:
    sys.path.insert(0, str(BASE_DIR))
if str(CONTRACTS_DIR) not in sys.path:
    sys.path.insert(0, str(CONTRACTS_DIR))

from web_app.worker import run_mode_isolated


MODE_LABELS = {
    "kontracts": "Контракты",
    "zakupki": "Закупки",
    "weekly_report": "Еженедельный отчёт",
}

ALLOWED_EXTENSIONS = {".docx", ".xlsx", ".xls", ".zip"}
EXTRACTABLE_EXTENSIONS = {".docx", ".xlsx", ".xls"}
JOB_RETENTION_HOURS = 24
MAX_HISTORY_JOBS = 25
MAX_UPLOAD_BYTES = 250 * 1024 * 1024  # 250 MB per request
MAX_ZIP_EXTRACTED_BYTES = 500 * 1024 * 1024  # 500 MB extracted safety cap
MAX_ZIP_EXTRACTED_FILES = 1000
MAX_ZIP_NESTING_DEPTH = 2


@dataclass
class JobRecord:
    id: str
    mode: str
    mode_label: str
    status: str = "queued"  # queued | running | cancelling | cancelled | done | error
    created_at: str = ""
    started_at: str = ""
    finished_at: str = ""
    finished_ts: float | None = None
    input_dir: Path = field(default_factory=Path)
    output_dir: Path = field(default_factory=Path)
    input_files: list[str] = field(default_factory=list)
    logs: list[str] = field(default_factory=list)
    warnings: list[str] = field(default_factory=list)
    errors: list[str] = field(default_factory=list)
    excel_path: Path | None = None
    report_path: Path | None = None
    error_message: str = ""
    cancel_requested: bool = False

    def to_dict(self, include_logs=False, queue_position=0):
        payload = {
            "id": self.id,
            "mode": self.mode,
            "mode_label": self.mode_label,
            "status": self.status,
            "created_at": self.created_at,
            "started_at": self.started_at,
            "finished_at": self.finished_at,
            "input_files": list(self.input_files),
            "files_count": len(self.input_files),
            "warnings": list(self.warnings),
            "warnings_count": len(self.warnings),
            "errors": list(self.errors),
            "errors_count": len(self.errors),
            "has_excel": bool(self.excel_path and self.excel_path.is_file()),
            "excel_name": self.excel_path.name if self.excel_path else None,
            "has_report": bool(self.report_path and self.report_path.is_file()),
            "report_name": self.report_path.name if self.report_path else None,
            "error_message": self.error_message,
            "queue_position": queue_position,
            "log_lines_count": len(self.logs),
            "cancellable": self.status in ("queued", "running"),
        }
        if include_logs:
            payload["logs"] = list(self.logs)
        return payload


class LiveLogStream:
    def __init__(self, original_stream, on_line):
        self._original = original_stream
        self._on_line = on_line
        self._buffer = ""

    def write(self, text):
        if self._original is not None:
            try:
                self._original.write(text)
                self._original.flush()
            except Exception:
                pass
        self._buffer += text
        while "\n" in self._buffer:
            line, self._buffer = self._buffer.split("\n", 1)
            cleaned = line.rstrip("\r")
            if cleaned:
                self._on_line(cleaned)
        return len(text)

    def flush(self):
        if self._buffer.strip():
            self._on_line(self._buffer.rstrip("\r"))
            self._buffer = ""
        if self._original is not None:
            try:
                self._original.flush()
            except Exception:
                pass


def sanitize_filename(raw_name):
    name = str(raw_name or "").replace("\\", "/").split("/")[-1]
    name = name.replace("\x00", "").strip()
    name = re.sub(r'[<>:"|?*]+', "_", name)
    if not name or name in {".", ".."}:
        return "document.bin"
    return name


def decode_zip_member_name(zip_info):
    """Decode ZIP member filename handling UTF-8, CP866 (Windows Cyrillic), and CP1251."""
    raw_name = zip_info.filename
    if zip_info.flag_bits & 0x800:
        return raw_name
    try:
        raw_bytes = raw_name.encode("cp437")
    except UnicodeEncodeError:
        return raw_name

    for encoding in ("utf-8", "cp866", "cp1251"):
        try:
            return raw_bytes.decode(encoding)
        except UnicodeDecodeError:
            continue
    return raw_name


def _write_unique_file(target_dir, filename, payload):
    safe_name = sanitize_filename(filename)
    suffix = Path(safe_name).suffix.lower()
    target = target_dir / safe_name
    counter = 1
    while target.exists():
        stem = Path(safe_name).stem
        target = target_dir / f"{stem}_{counter}{suffix}"
        counter += 1
    target.write_bytes(payload)
    return target.name


def unpack_zip_bytes(
    zip_bytes,
    target_dir,
    archive_name="archive.zip",
    depth=0,
    stats=None,
):
    """Safely unpack .docx/.xlsx/.xls (and nested .zip) from an uploaded ZIP into target_dir."""
    if stats is None:
        stats = {"files": 0, "bytes": 0}

    extracted_names = []
    try:
        with zipfile.ZipFile(io.BytesIO(zip_bytes)) as archive:
            for info in archive.infolist():
                if info.is_dir():
                    continue
                decoded_path = decode_zip_member_name(info).replace("\\", "/")
                parts = [part for part in decoded_path.split("/") if part]
                if not parts:
                    continue
                if any(part == "__MACOSX" for part in parts):
                    continue
                base_name = parts[-1]
                if base_name.startswith("._") or base_name.startswith("~$") or base_name == ".DS_Store":
                    continue

                suffix = Path(base_name).suffix.lower()
                if suffix not in EXTRACTABLE_EXTENSIONS and suffix != ".zip":
                    continue

                if info.file_size > MAX_ZIP_EXTRACTED_BYTES:
                    raise ValueError(f"Файл «{base_name}» внутри архива «{archive_name}» слишком большой")

                payload = archive.read(info)
                stats["bytes"] += len(payload)
                if stats["bytes"] > MAX_ZIP_EXTRACTED_BYTES:
                    raise ValueError(
                        f"Превышен лимит распаковки архива «{archive_name}» (максимум 500 МБ)"
                    )

                if suffix == ".zip":
                    if depth < MAX_ZIP_NESTING_DEPTH:
                        extracted_names.extend(
                            unpack_zip_bytes(
                                payload,
                                target_dir,
                                archive_name=base_name,
                                depth=depth + 1,
                                stats=stats,
                            )
                        )
                    else:
                        stats["files"] += 1
                        if stats["files"] > MAX_ZIP_EXTRACTED_FILES:
                            raise ValueError("Слишком много файлов в архиве (максимум 1000)")
                        extracted_names.append(_write_unique_file(target_dir, base_name, payload))
                    continue

                stats["files"] += 1
                if stats["files"] > MAX_ZIP_EXTRACTED_FILES:
                    raise ValueError("Слишком много файлов в архиве (максимум 1000)")
                extracted_names.append(_write_unique_file(target_dir, base_name, payload))
    except zipfile.BadZipFile:
        raise ValueError(f"Поврежденный ZIP-архив: «{archive_name}»")

    return extracted_names


def parse_multipart_form_data(content_type, body_bytes):
    """Parse multipart/form-data using Python stdlib email parser (Python 3.12+ safe)."""
    header_block = f"Content-Type: {content_type}\r\nMIME-Version: 1.0\r\n\r\n".encode("utf-8")
    message = BytesParser(policy=email_default_policy).parsebytes(header_block + body_bytes)

    fields = {}
    files = []

    if not message.is_multipart():
        return fields, files

    for part in message.iter_parts():
        disposition = part.get_content_disposition()
        if disposition != "form-data":
            continue
        field_name = part.get_param("name", header="content-disposition")
        filename = part.get_filename()
        payload = part.get_payload(decode=True) or b""
        if filename is not None:
            files.append((field_name or "files", sanitize_filename(filename), payload))
        elif field_name:
            charset = part.get_content_charset() or "utf-8"
            fields[field_name] = payload.decode(charset, errors="replace")

    return fields, files


def _default_worker_cmd(mode, input_dir, output_dir):
    return [
        sys.executable,
        "-u",
        "-m",
        "web_app.worker",
        "--mode",
        mode,
        "--input",
        str(input_dir),
        "--output",
        str(output_dir),
    ]


ACTIVE_JOB_MARKER = ".active.json"


def _is_process_alive(pid):
    try:
        pid = int(pid)
    except (TypeError, ValueError):
        return False
    if pid <= 0:
        return False
    if os.name == "nt":
        try:
            import ctypes

            PROCESS_QUERY_LIMITED_INFORMATION = 0x1000
            handle = ctypes.windll.kernel32.OpenProcess(PROCESS_QUERY_LIMITED_INFORMATION, False, pid)
            if not handle:
                return False
            ctypes.windll.kernel32.CloseHandle(handle)
            return True
        except Exception:
            return True
    try:
        os.kill(pid, 0)
        return True
    except ProcessLookupError:
        return False
    except PermissionError:
        return True
    except OSError:
        return False


def _has_live_active_marker(run_dir: Path) -> bool:
    marker = run_dir / ACTIVE_JOB_MARKER
    if not marker.is_file():
        return False
    try:
        payload = json.loads(marker.read_text(encoding="utf-8"))
        return _is_process_alive(payload.get("pid"))
    except Exception:
        return True


def _write_active_marker(run_dir: Path, job_id: str) -> None:
    try:
        (run_dir / ACTIVE_JOB_MARKER).write_text(
            json.dumps({"pid": os.getpid(), "job_id": job_id}),
            encoding="utf-8",
        )
    except OSError:
        pass


def _remove_active_marker(run_dir: Path) -> None:
    try:
        (run_dir / ACTIVE_JOB_MARKER).unlink(missing_ok=True)
    except OSError:
        pass


class JobManager:
    def __init__(
        self,
        runs_dir=RUNS_DIR,
        runner=None,
        worker_cmd_builder=None,
        start_worker=True,
    ):
        self.runs_dir = Path(runs_dir)
        self.runs_dir.mkdir(parents=True, exist_ok=True)
        self._runner = runner
        self._worker_cmd_builder = worker_cmd_builder or _default_worker_cmd
        self._lock = threading.Lock()
        self._jobs: dict[str, JobRecord] = {}
        self._order: list[str] = []
        self._queue: queue.Queue[str | None] = queue.Queue()
        self._active_job_id: str | None = None
        self._active_process: subprocess.Popen | None = None
        self._stop_event = threading.Event()
        self._worker_thread: threading.Thread | None = None

        self.cleanup_old_runs()
        if start_worker:
            self._worker_thread = threading.Thread(
                target=self._worker_loop,
                name="eis-web-worker",
                daemon=True,
            )
            self._worker_thread.start()

    def stop(self):
        self._stop_event.set()
        with self._lock:
            proc = self._active_process
        if proc is not None and proc.poll() is None:
            try:
                proc.terminate()
            except OSError:
                pass
        self._queue.put(None)
        if self._worker_thread is not None:
            self._worker_thread.join(timeout=5)

    def cleanup_old_runs(self, max_age_hours=JOB_RETENTION_HOURS):
        cutoff = time.time() - max_age_hours * 3600
        if not self.runs_dir.exists():
            return

        active_statuses = {"queued", "running", "cancelling"}
        with self._lock:
            active_dirs = set()
            finished_ts_by_dir = {}
            for job in self._jobs.values():
                dir_name = job.input_dir.parent.name
                if job.status in active_statuses:
                    active_dirs.add(dir_name)
                elif job.finished_ts is not None:
                    finished_ts_by_dir[dir_name] = job.finished_ts

        for item in self.runs_dir.iterdir():
            if item.name == ".gitkeep" or not item.is_dir():
                continue
            if item.name in active_dirs:
                continue
            if _has_live_active_marker(item):
                continue
            try:
                ref_ts = finished_ts_by_dir.get(item.name)
                if ref_ts is None:
                    ref_ts = item.stat().st_mtime
                if ref_ts < cutoff:
                    shutil.rmtree(item, ignore_errors=True)
            except OSError:
                continue

    def create_job(self, mode, uploaded_files):
        if mode not in MODE_LABELS:
            raise ValueError(f"Неизвестный режим: {mode}")
        if not uploaded_files:
            raise ValueError("Не загружено ни одного файла")

        self.cleanup_old_runs()

        job_id = f"{datetime.now().strftime('%Y%m%d_%H%M%S')}_{uuid.uuid4().hex[:6]}"
        job_root = self.runs_dir / job_id
        input_dir = job_root / "input"
        output_dir = job_root / "output"
        input_dir.mkdir(parents=True, exist_ok=True)
        output_dir.mkdir(parents=True, exist_ok=True)
        _write_active_marker(job_root, job_id)

        saved_names = []
        zip_stats = {"files": 0, "bytes": 0}
        try:
            for raw_name, content in uploaded_files:
                safe_name = sanitize_filename(raw_name)
                suffix = Path(safe_name).suffix.lower()
                if suffix not in ALLOWED_EXTENSIONS:
                    raise ValueError(
                        f"Неподдерживаемый формат файла «{safe_name}». "
                        "Допустимы: .docx, .xlsx, .xls, .zip"
                    )

                if suffix == ".zip":
                    extracted = unpack_zip_bytes(
                        content,
                        input_dir,
                        archive_name=safe_name,
                        stats=zip_stats,
                    )
                    if not extracted:
                        raise ValueError(
                            f"В архиве «{safe_name}» не найдено поддерживаемых файлов (.docx, .xlsx)"
                        )
                    saved_names.extend(extracted)
                else:
                    saved_names.append(_write_unique_file(input_dir, safe_name, content))
        except Exception:
            shutil.rmtree(job_root, ignore_errors=True)
            raise

        job = JobRecord(
            id=job_id,
            mode=mode,
            mode_label=MODE_LABELS[mode],
            status="queued",
            created_at=datetime.now().strftime("%d.%m.%Y %H:%M:%S"),
            input_dir=input_dir,
            output_dir=output_dir,
            input_files=saved_names,
        )

        with self._lock:
            self._jobs[job_id] = job
            self._order.insert(0, job_id)
            self._prune_history_locked()

        self._queue.put(job_id)
        return job

    def _prune_history_locked(self):
        """Evict only finished jobs beyond MAX_HISTORY_JOBS; never drop active or queued jobs."""
        finished_statuses = ("done", "error", "cancelled")
        finished_count = 0
        kept_order = []
        for existing_id in self._order:
            existing_job = self._jobs.get(existing_id)
            if existing_job is None:
                continue
            if existing_job.status in finished_statuses:
                finished_count += 1
                if finished_count > MAX_HISTORY_JOBS:
                    self._jobs.pop(existing_id, None)
                    shutil.rmtree(existing_job.input_dir.parent, ignore_errors=True)
                    continue
            kept_order.append(existing_id)
        self._order = kept_order

    def cancel_job(self, job_id):
        """Cancel a queued or running job and roll back all generated files transactionally."""
        proc_to_terminate = None

        with self._lock:
            job = self._jobs.get(job_id)
            if not job:
                return None

            if job.status in ("done", "error", "cancelled"):
                return job.to_dict(include_logs=True)

            job.cancel_requested = True

            if job.status == "queued":
                job.status = "cancelled"
                job.finished_at = datetime.now().strftime("%d.%m.%Y %H:%M:%S")
                job.finished_ts = time.time()
                job.excel_path = None
                job.report_path = None
                job.logs.append("INFO: Задача отменена до запуска — временные файлы удалены (откат выполнен).")
                job_root = job.input_dir.parent
                self._prune_history_locked()
            else:
                job.status = "cancelling"
                job.logs.append("INFO: Запрошена отмена — останавливаем процесс и откатываем изменения...")
                proc_to_terminate = self._active_process if self._active_job_id == job_id else None
                job_root = None

        if job_root is not None:
            shutil.rmtree(job_root, ignore_errors=True)

        if proc_to_terminate is not None and proc_to_terminate.poll() is None:
            try:
                proc_to_terminate.terminate()
            except OSError:
                pass

            def _force_kill_if_stuck(proc):
                try:
                    proc.wait(timeout=3)
                except subprocess.TimeoutExpired:
                    try:
                        proc.kill()
                    except OSError:
                        pass

            threading.Thread(target=_force_kill_if_stuck, args=(proc_to_terminate,), daemon=True).start()

        return self.get_job(job_id, include_logs=True)

    def _rollback_job_artifacts(self, job):
        job_root = job.input_dir.parent
        shutil.rmtree(job_root, ignore_errors=True)
        with self._lock:
            job.excel_path = None
            job.report_path = None
            job.error_message = ""
            job.status = "cancelled"
            job.finished_at = datetime.now().strftime("%d.%m.%Y %H:%M:%S")
            job.finished_ts = time.time()
            self._prune_history_locked()
            job.logs.append("INFO: Обработка отменена. Все созданные временные файлы удалены (откат выполнен).")

    def list_jobs(self):
        with self._lock:
            result = []
            for job_id in self._order:
                job = self._jobs.get(job_id)
                if job:
                    result.append(job.to_dict(include_logs=False, queue_position=self._queue_pos_locked(job_id)))
            return result

    def get_job(self, job_id, include_logs=True):
        with self._lock:
            job = self._jobs.get(job_id)
            if not job:
                return None
            return job.to_dict(include_logs=include_logs, queue_position=self._queue_pos_locked(job_id))

    def get_download_path(self, job_id, kind):
        with self._lock:
            job = self._jobs.get(job_id)
            if not job or job.status == "cancelled":
                return None
            if kind == "excel":
                return job.excel_path if job.excel_path and job.excel_path.is_file() else None
            if kind == "report":
                return job.report_path if job.report_path and job.report_path.is_file() else None
            return None

    def _queue_pos_locked(self, job_id):
        job = self._jobs.get(job_id)
        if not job or job.status != "queued":
            return 0
        queued_ahead = sum(
            1
            for jid in reversed(self._order)
            if jid != job_id
            and self._jobs.get(jid) is not None
            and self._jobs[jid].status in ("running", "queued", "cancelling")
            and self._order.index(jid) > self._order.index(job_id)
        )
        return queued_ahead

    def _append_log(self, job, line):
        with self._lock:
            job.logs.append(line)
            stripped = line.strip()
            if stripped.startswith("WARN") or stripped.startswith("- WARN:"):
                if stripped not in job.warnings:
                    job.warnings.append(stripped)
            elif stripped.startswith("ERR") or stripped.startswith("- ERR:"):
                if stripped not in job.errors:
                    job.errors.append(stripped)

    def _execute_in_process(self, job):
        original_stdout = sys.stdout
        stream = LiveLogStream(original_stdout, lambda line: self._append_log(job, line))
        sys.stdout = stream
        try:
            self._runner(job.mode, job.input_dir, job.output_dir)
            stream.flush()
            return 0
        finally:
            sys.stdout = original_stdout

    def _execute_in_subprocess(self, job):
        cmd = self._worker_cmd_builder(job.mode, job.input_dir, job.output_dir)
        env = os.environ.copy()
        env["PYTHONUNBUFFERED"] = "1"
        env["PYTHONIOENCODING"] = "utf-8"
        env["PYTHONUTF8"] = "1"

        proc = subprocess.Popen(
            cmd,
            cwd=str(BASE_DIR),
            stdout=subprocess.PIPE,
            stderr=subprocess.STDOUT,
            text=True,
            encoding="utf-8",
            errors="replace",
            bufsize=1,
            env=env,
        )
        with self._lock:
            self._active_process = proc
            cancel_already_requested = job.cancel_requested

        if cancel_already_requested and proc.poll() is None:
            try:
                proc.terminate()
            except OSError:
                pass

        try:
            if proc.stdout is not None:
                for raw_line in proc.stdout:
                    cleaned = raw_line.rstrip("\r\n")
                    if cleaned:
                        self._append_log(job, cleaned)
            return proc.wait()
        finally:
            if proc.stdout is not None:
                try:
                    proc.stdout.close()
                except Exception:
                    pass
            with self._lock:
                if self._active_process is proc:
                    self._active_process = None

    def _execute_job(self, job_id):
        with self._lock:
            job = self._jobs.get(job_id)
            if not job or job.cancel_requested or job.status == "cancelled":
                return
            job.status = "running"
            job.started_at = datetime.now().strftime("%d.%m.%Y %H:%M:%S")
            self._active_job_id = job_id

        try:
            if self._runner is not None:
                exit_code = self._execute_in_process(job)
            else:
                exit_code = self._execute_in_subprocess(job)

            with self._lock:
                was_cancelled = job.cancel_requested

            if was_cancelled:
                self._rollback_job_artifacts(job)
                return

            excel_files = sorted(
                p for p in job.output_dir.glob("*.xlsx")
                if not p.name.startswith("~$")
            )
            txt_files = sorted(job.output_dir.glob("*.txt"))
            rollback_needed = False
            with self._lock:
                if job.cancel_requested:
                    rollback_needed = True
                else:
                    job.excel_path = excel_files[-1] if excel_files else None
                    job.report_path = txt_files[-1] if txt_files else None
                    job.finished_at = datetime.now().strftime("%d.%m.%Y %H:%M:%S")
                    job.finished_ts = time.time()
                    if exit_code != 0 or (job.excel_path is None and job.errors):
                        job.status = "error"
                        job.error_message = job.errors[0] if job.errors else f"Процесс завершился с кодом {exit_code}"
                    else:
                        job.status = "done"
                    self._prune_history_locked()
            if rollback_needed:
                self._rollback_job_artifacts(job)
                return
            _remove_active_marker(job.input_dir.parent)
        except Exception as exc:
            rollback_needed = False
            with self._lock:
                if job.cancel_requested:
                    rollback_needed = True
            if rollback_needed:
                self._rollback_job_artifacts(job)
                return
            self._append_log(job, f"ERR: {exc}")
            with self._lock:
                if job.cancel_requested:
                    rollback_needed = True
                else:
                    job.status = "error"
                    job.error_message = str(exc)
                    job.finished_at = datetime.now().strftime("%d.%m.%Y %H:%M:%S")
                    job.finished_ts = time.time()
                    self._prune_history_locked()
            if rollback_needed:
                self._rollback_job_artifacts(job)
                return
            _remove_active_marker(job.input_dir.parent)
        finally:
            with self._lock:
                if self._active_job_id == job_id:
                    self._active_job_id = None

    def _worker_loop(self):
        while not self._stop_event.is_set():
            try:
                job_id = self._queue.get(timeout=0.5)
            except queue.Empty:
                continue
            if job_id is None:
                break
            self._execute_job(job_id)


def build_handler(job_manager, static_dir=STATIC_DIR):
    static_dir = Path(static_dir)

    class WebAppHandler(BaseHTTPRequestHandler):
        def log_message(self, format, *args):
            pass

        def _send_json(self, payload, status=HTTPStatus.OK):
            data = json.dumps(payload, ensure_ascii=False).encode("utf-8")
            self.send_response(status)
            self.send_header("Content-Type", "application/json; charset=utf-8")
            self.send_header("Content-Length", str(len(data)))
            self.send_header("Cache-Control", "no-store")
            self.end_headers()
            self.wfile.write(data)

        def _send_file(self, path, as_attachment=False):
            if not path.is_file():
                self.send_error(HTTPStatus.NOT_FOUND, "File not found")
                return
            data = path.read_bytes()
            content_type, _ = mimetypes.guess_type(path.name)
            if not content_type:
                content_type = "application/octet-stream"
            if content_type.startswith("text/") or content_type in ("application/javascript",):
                content_type = f"{content_type}; charset=utf-8"

            self.send_response(HTTPStatus.OK)
            self.send_header("Content-Type", content_type)
            self.send_header("Content-Length", str(len(data)))
            if as_attachment:
                encoded = quote(path.name)
                ascii_fallback = re.sub(r"[^\x20-\x7E]", "_", path.name)
                self.send_header(
                    "Content-Disposition",
                    f'attachment; filename="{ascii_fallback}"; filename*=UTF-8\'\'{encoded}',
                )
            self.end_headers()
            self.wfile.write(data)

        def do_GET(self):
            parsed = urlparse(self.path)
            path = unquote(parsed.path)

            if path == "/" or path == "/index.html":
                return self._send_file(static_dir / "index.html")

            if path.startswith("/static/"):
                rel = path[len("/static/"):]
                candidate = (static_dir / rel).resolve()
                if static_dir.resolve() not in candidate.parents:
                    self.send_error(HTTPStatus.FORBIDDEN)
                    return
                return self._send_file(candidate)

            if path == "/api/health":
                bind_host = getattr(self.server, "bind_host", None) or self.server.server_address[0]
                return self._send_json(
                    {
                        "status": "ok",
                        "app": "eis-parser",
                        "host": get_local_ip(),
                        "bind_host": bind_host,
                    }
                )

            if path == "/api/jobs":
                return self._send_json({"jobs": job_manager.list_jobs()})

            match_download = re.fullmatch(r"/api/jobs/([A-Za-z0-9_-]+)/download/(excel|report)", path)
            if match_download:
                job_id, kind = match_download.groups()
                file_path = job_manager.get_download_path(job_id, kind)
                if not file_path:
                    return self._send_json({"error": "Файл не найден"}, status=HTTPStatus.NOT_FOUND)
                return self._send_file(file_path, as_attachment=True)

            match_job = re.fullmatch(r"/api/jobs/([A-Za-z0-9_-]+)", path)
            if match_job:
                job_data = job_manager.get_job(match_job.group(1), include_logs=True)
                if not job_data:
                    return self._send_json({"error": "Задача не найдена"}, status=HTTPStatus.NOT_FOUND)
                return self._send_json(job_data)

            self.send_error(HTTPStatus.NOT_FOUND)

        def do_POST(self):
            parsed = urlparse(self.path)
            path = unquote(parsed.path)

            match_cancel = re.fullmatch(r"/api/jobs/([A-Za-z0-9_-]+)/cancel", path)
            if match_cancel:
                job_id = match_cancel.group(1)
                job_data = job_manager.cancel_job(job_id)
                if not job_data:
                    return self._send_json({"error": "Задача не найдена"}, status=HTTPStatus.NOT_FOUND)
                return self._send_json(job_data, status=HTTPStatus.OK)

            if path != "/api/jobs":
                return self._send_json({"error": "Неизвестный endpoint"}, status=HTTPStatus.NOT_FOUND)

            content_type = self.headers.get("Content-Type", "")
            try:
                content_length = int(self.headers.get("Content-Length", "0"))
            except ValueError:
                return self._send_json({"error": "Некорректный Content-Length"}, status=HTTPStatus.BAD_REQUEST)

            if content_length <= 0:
                return self._send_json({"error": "Пустой запрос"}, status=HTTPStatus.BAD_REQUEST)
            if content_length > MAX_UPLOAD_BYTES:
                return self._send_json(
                    {"error": "Слишком большой объём файлов (максимум 250 МБ)"},
                    status=HTTPStatus.REQUEST_ENTITY_TOO_LARGE,
                )

            body = self.rfile.read(content_length)
            fields, files = parse_multipart_form_data(content_type, body)
            mode = (fields.get("mode") or "").strip()
            uploaded = [(filename, payload) for _, filename, payload in files]

            try:
                job = job_manager.create_job(mode, uploaded)
            except ValueError as exc:
                return self._send_json({"error": str(exc)}, status=HTTPStatus.BAD_REQUEST)

            return self._send_json(
                job_manager.get_job(job.id, include_logs=True),
                status=HTTPStatus.CREATED,
            )

    return WebAppHandler


def get_local_ip():
    try:
        with socket.socket(socket.AF_INET, socket.SOCK_DGRAM) as sock:
            sock.connect(("8.8.8.8", 80))
            return sock.getsockname()[0]
    except OSError:
        return "127.0.0.1"


class LocalThreadingHTTPServer(ThreadingHTTPServer):
    # On Windows SO_REUSEADDR allows two listeners on the same port; disable it there.
    allow_reuse_address = os.name != "nt"


def create_server(host="0.0.0.0", port=8000, runs_dir=RUNS_DIR, runner=None):
    job_manager = JobManager(runs_dir=runs_dir, runner=runner, start_worker=True)
    handler = build_handler(job_manager)
    httpd = LocalThreadingHTTPServer((host, port), handler)
    httpd.job_manager = job_manager
    httpd.bind_host = host
    return httpd


def parse_args(argv=None):
    parser = argparse.ArgumentParser(description="Локальный веб-сервер парсера ЕИС")
    parser.add_argument("--host", default="0.0.0.0", help="адрес привязки (по умолчанию 0.0.0.0)")
    parser.add_argument("--port", type=int, default=8000, help="порт сервера (по умолчанию 8000)")
    parser.add_argument(
        "--open",
        action="store_true",
        help="автоматически открыть сайт в браузере после запуска",
    )
    return parser.parse_args(argv)


def _is_loopback_host(host):
    return str(host or "").strip().lower() in ("127.0.0.1", "localhost", "::1")


def _probe_our_server(port, timeout=1.0):
    import http.client

    conn = None
    try:
        conn = http.client.HTTPConnection("127.0.0.1", port, timeout=timeout)
        conn.request("GET", "/api/health")
        resp = conn.getresponse()
        body = resp.read()
        if resp.status != 200:
            return None
        payload = json.loads(body.decode("utf-8", errors="replace"))
        if payload.get("status") == "ok" and payload.get("app") == "eis-parser":
            return payload
        return None
    except Exception:
        return None
    finally:
        if conn is not None:
            try:
                conn.close()
            except Exception:
                pass


def _is_our_server_running(port, timeout=1.0, required_host=None):
    payload = _probe_our_server(port, timeout=timeout)
    if payload is None:
        return False
    if required_host is not None and not _is_loopback_host(required_host):
        running_bind_host = payload.get("bind_host")
        if running_bind_host and _is_loopback_host(running_bind_host):
            return False
    return True


def bind_server_with_fallback(host="0.0.0.0", port=8000, runs_dir=RUNS_DIR, runner=None, max_tries=20):
    """Bind server on port; reuse existing app only if its bind scope satisfies host, else pick next free port."""
    if port > 0 and _is_our_server_running(port, required_host=host):
        return None, port, True

    # If a local-only instance of our app already occupies this port and caller wants LAN (0.0.0.0),
    # skip straight to the next free port so we don't collide or shadow the local listener.
    start_port = port
    if port > 0 and not _is_loopback_host(host):
        existing = _probe_our_server(port)
        if existing is not None and _is_loopback_host(existing.get("bind_host")):
            start_port = port + 1

    try:
        httpd = create_server(host=host, port=start_port, runs_dir=runs_dir, runner=runner)
        return httpd, httpd.server_address[1], False
    except OSError as first_exc:
        if port > 0 and _is_our_server_running(port, required_host=host):
            return None, port, True
        if port == 0:
            raise
        for candidate in range(start_port + 1, port + max_tries + 1):
            try:
                httpd = create_server(host=host, port=candidate, runs_dir=runs_dir, runner=runner)
                return httpd, httpd.server_address[1], False
            except OSError:
                continue
        raise first_exc


def main(argv=None):
    for stream in (sys.stdout, sys.stderr):
        if hasattr(stream, "reconfigure"):
            try:
                stream.reconfigure(encoding="utf-8", errors="replace")
            except Exception:
                pass

    args = parse_args(argv)
    httpd, bound_port, already_running = bind_server_with_fallback(host=args.host, port=args.port)
    local_url = f"http://127.0.0.1:{bound_port}"

    if already_running:
        print("=" * 60)
        print(f"Веб-сервис «Парсер ЕИС» уже запущен на {local_url}")
        print("Открываем его в браузере...")
        print("=" * 60)
        if args.open:
            webbrowser.open(local_url)
        return

    lan_ip = get_local_ip() if args.host not in ("127.0.0.1", "localhost") else "127.0.0.1"
    lan_url = f"http://{lan_ip}:{bound_port}"

    print("=" * 60)
    print("Локальный веб-сервис «Парсер ЕИС» запущен!")
    print(f"  На этом ПК:          {local_url}")
    if args.host not in ("127.0.0.1", "localhost") and lan_ip != "127.0.0.1":
        print(f"  Для коллег в сети:   {lan_url}")
    print("  Не закрывайте это окно, пока работаете с сайтом.")
    print("  Остановка сервера:   Ctrl + C или закройте окно")
    print("=" * 60)

    if args.open:
        threading.Timer(0.8, lambda: webbrowser.open(local_url)).start()

    try:
        httpd.serve_forever()
    except KeyboardInterrupt:
        print("\nОстановка сервера...")
    finally:
        httpd.job_manager.stop()
        httpd.server_close()


if __name__ == "__main__":
    main()
