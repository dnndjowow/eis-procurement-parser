import io
import os
from pathlib import Path
import sys
import tempfile
import time
import unittest
import zipfile

from web_app import server as web_server


class WebAppTests(unittest.TestCase):
    def test_sanitize_filename_preserves_cyrillic_and_blocks_traversal(self):
        self.assertEqual(
            web_server.sanitize_filename("0873400003926001019 ППИОП.docx"),
            "0873400003926001019 ППИОП.docx",
        )
        self.assertEqual(
            web_server.sanitize_filename("../../evil/Публикация_2026.xlsx"),
            "Публикация_2026.xlsx",
        )
        self.assertEqual(
            web_server.sanitize_filename("C:\\Users\\test\\file:1.docx"),
            "file_1.docx",
        )

    def test_parse_multipart_form_data_extracts_mode_and_cyrillic_files(self):
        boundary = "----WebKitFormBoundaryTest123"
        body = (
            f"--{boundary}\r\n"
            'Content-Disposition: form-data; name="mode"\r\n\r\n'
            "kontracts\r\n"
            f"--{boundary}\r\n"
            'Content-Disposition: form-data; name="files"; filename="Публикация_2026.xlsx"\r\n'
            "Content-Type: application/octet-stream\r\n\r\n"
            "EXCEL_BYTES\r\n"
            f"--{boundary}--\r\n"
        ).encode("utf-8")

        fields, files = web_server.parse_multipart_form_data(
            f"multipart/form-data; boundary={boundary}",
            body,
        )
        self.assertEqual(fields["mode"], "kontracts")
        self.assertEqual(len(files), 1)
        self.assertEqual(files[0][1], "Публикация_2026.xlsx")
        self.assertEqual(files[0][2], b"EXCEL_BYTES")

    def test_job_manager_executes_isolated_job_captures_logs_and_downloads(self):
        def fake_runner(mode, input_dir, output_dir):
            self.assertEqual(mode, "zakupki")
            self.assertTrue((input_dir / "закупка.docx").is_file())
            print("OK  0873400003926001001: записано")
            print("WARN 0873400003926001001: тестовое предупреждение")
            (output_dir / "zakupki_test.xlsx").write_bytes(b"PK_FAKE_XLSX")
            (output_dir / "zakupki_test.txt").write_text("report ok", encoding="utf-8")

        with tempfile.TemporaryDirectory() as tmp_dir:
            manager = web_server.JobManager(
                runs_dir=Path(tmp_dir),
                runner=fake_runner,
                start_worker=True,
            )
            try:
                job = manager.create_job("zakupki", [("закупка.docx", b"docx-content")])
                deadline = time.time() + 5
                while time.time() < deadline:
                    state = manager.get_job(job.id, include_logs=True)
                    if state["status"] in ("done", "error"):
                        break
                    time.sleep(0.05)

                state = manager.get_job(job.id, include_logs=True)
                self.assertEqual(state["status"], "done")
                self.assertTrue(state["has_excel"])
                self.assertTrue(state["has_report"])
                self.assertEqual(state["excel_name"], "zakupki_test.xlsx")
                self.assertEqual(state["warnings_count"], 1)
                self.assertEqual(state["errors_count"], 0)
                self.assertIn("OK  0873400003926001001: записано", state["logs"])

                excel_path = manager.get_download_path(job.id, "excel")
                report_path = manager.get_download_path(job.id, "report")
                self.assertIsNotNone(excel_path)
                self.assertIsNotNone(report_path)
                self.assertEqual(excel_path.read_bytes(), b"PK_FAKE_XLSX")
            finally:
                manager.stop()

    def test_job_manager_rejects_disallowed_extension_and_cleans_up(self):
        with tempfile.TemporaryDirectory() as tmp_dir:
            runs_dir = Path(tmp_dir)
            manager = web_server.JobManager(runs_dir=runs_dir, start_worker=False)
            with self.assertRaisesRegex(ValueError, "Неподдерживаемый формат"):
                manager.create_job("kontracts", [("virus.exe", b"MZ")])
            self.assertEqual(list(runs_dir.iterdir()), [])

    def test_cleanup_old_runs_removes_expired_directories(self):
        with tempfile.TemporaryDirectory() as tmp_dir:
            runs_dir = Path(tmp_dir)
            old_dir = runs_dir / "old_run"
            fresh_dir = runs_dir / "fresh_run"
            old_dir.mkdir()
            fresh_dir.mkdir()
            old_ts = time.time() - 48 * 3600
            os.utime(old_dir, (old_ts, old_ts))

            manager = web_server.JobManager(runs_dir=runs_dir, start_worker=False)
            manager.cleanup_old_runs(max_age_hours=24)

            self.assertFalse(old_dir.exists())
            self.assertTrue(fresh_dir.exists())

    def test_create_job_unpacks_single_zip_with_excel_docx_nested_zip_and_skips_junk(self):
        nested_buf = io.BytesIO()
        with zipfile.ZipFile(nested_buf, "w") as nested:
            nested.writestr("ФАС_решение.docx", b"FAS_DOCX")

        bundle_buf = io.BytesIO()
        with zipfile.ZipFile(bundle_buf, "w") as bundle:
            bundle.writestr("папка/Публикация_2026.xlsx", b"PUB_XLSX")
            bundle.writestr("папка/контракт_001.docx", b"CONTRACT_DOCX")
            bundle.writestr("__MACOSX/._контракт_001.docx", b"JUNK")
            bundle.writestr("~$temp.docx", b"LOCK")
            bundle.writestr("фас.zip", nested_buf.getvalue())

        with tempfile.TemporaryDirectory() as tmp_dir:
            manager = web_server.JobManager(runs_dir=Path(tmp_dir), start_worker=False)
            job = manager.create_job("kontracts", [("все_файлы.zip", bundle_buf.getvalue())])

            extracted_names = sorted(p.name for p in job.input_dir.iterdir())
            self.assertEqual(
                extracted_names,
                sorted(["Публикация_2026.xlsx", "контракт_001.docx", "ФАС_решение.docx"]),
            )
            self.assertEqual(len(job.input_files), 3)

    def test_create_job_supports_excel_plus_zip_and_rejects_corrupt_zip(self):
        contracts_buf = io.BytesIO()
        with zipfile.ZipFile(contracts_buf, "w") as zf:
            zf.writestr("0873400003926001019-0001.docx", b"DOC1")
            zf.writestr("0873400003926001019 ППИОП.docx", b"DOC2")

        with tempfile.TemporaryDirectory() as tmp_dir:
            runs_dir = Path(tmp_dir)
            manager = web_server.JobManager(runs_dir=runs_dir, start_worker=False)
            job = manager.create_job(
                "kontracts",
                [
                    ("Публикация.xlsx", b"PUB"),
                    ("контракты.zip", contracts_buf.getvalue()),
                ],
            )
            extracted_names = sorted(p.name for p in job.input_dir.iterdir())
            self.assertEqual(
                extracted_names,
                sorted([
                    "Публикация.xlsx",
                    "0873400003926001019-0001.docx",
                    "0873400003926001019 ППИОП.docx",
                ]),
            )

            with self.assertRaisesRegex(ValueError, "Поврежденный ZIP-архив"):
                manager.create_job("zakupki", [("broken.zip", b"not a zip")])

    def test_cancel_queued_job_rolls_back_immediately(self):
        with tempfile.TemporaryDirectory() as tmp_dir:
            runs_dir = Path(tmp_dir)
            manager = web_server.JobManager(runs_dir=runs_dir, start_worker=False)
            job = manager.create_job("zakupki", [("закупка.docx", b"DOC")])
            job_root = job.input_dir.parent
            self.assertTrue(job_root.exists())

            cancelled = manager.cancel_job(job.id)
            self.assertEqual(cancelled["status"], "cancelled")
            self.assertFalse(job_root.exists())
            self.assertIsNone(manager.get_download_path(job.id, "excel"))

    def test_cancel_running_subprocess_kills_worker_and_rolls_back_outputs(self):
        # Launch a tiny Python subprocess that writes a partial output file and sleeps
        script = (
            "import pathlib, sys, time; "
            "out = pathlib.Path(sys.argv[1]); "
            "(out / 'partial.xlsx').write_bytes(b'PARTIAL'); "
            "print('INFO: started', flush=True); "
            "time.sleep(30)"
        )

        def cmd_builder(mode, input_dir, output_dir):
            return [sys.executable, "-u", "-c", script, str(output_dir)]

        with tempfile.TemporaryDirectory() as tmp_dir:
            runs_dir = Path(tmp_dir)
            manager = web_server.JobManager(
                runs_dir=runs_dir,
                runner=None,
                worker_cmd_builder=cmd_builder,
                start_worker=True,
            )
            try:
                job = manager.create_job("zakupki", [("закупка.docx", b"DOC")])
                job_root = job.input_dir.parent

                # Wait until subprocess has started and written partial.xlsx
                deadline = time.time() + 5
                while time.time() < deadline:
                    state = manager.get_job(job.id, include_logs=True)
                    if state["status"] == "running" and (job.output_dir / "partial.xlsx").exists():
                        break
                    time.sleep(0.05)

                self.assertTrue((job.output_dir / "partial.xlsx").exists())
                manager.cancel_job(job.id)

                # Wait for rollback completion
                deadline = time.time() + 5
                while time.time() < deadline:
                    state = manager.get_job(job.id, include_logs=True)
                    if state["status"] == "cancelled":
                        break
                    time.sleep(0.05)

                state = manager.get_job(job.id, include_logs=True)
                self.assertEqual(state["status"], "cancelled")
                self.assertFalse(state["has_excel"])
                self.assertFalse(job_root.exists())
                self.assertIsNone(manager.get_download_path(job.id, "excel"))
            finally:
                manager.stop()


if __name__ == "__main__":
    unittest.main()
