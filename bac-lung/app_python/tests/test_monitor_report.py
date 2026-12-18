import os
import json
import queue
import subprocess
import sys
import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch

from vbdlis_auto import config, excel_io, tao_file_mau, validator
from vbdlis_auto.engine import DemoRunner, Engine, StepError
from vbdlis_auto.journal import RunJournal, diagnostic_text, tb_tail
from vbdlis_auto.state import StateStore


class MonitorReportTests(unittest.TestCase):
    def test_main_window_import_leaves_browser_dependencies_unloaded(self):
        cmd = "import sys, vbdlis_auto.ui; print([m for m in ('selenium', 'sider_captcha_solver') if m in sys.modules])"
        self.assertEqual(subprocess.check_output([sys.executable, "-c", cmd], text=True).strip(), "[]")

    def test_recovered_error_survives_in_export_with_exact_tb(self):
        class RetryOnce(DemoRunner):
            failed = False

            def do(self, h, stage, step, attempt):
                if not self.failed:
                    self.failed = True
                    raise StepError("K-TIMEOUT", "dialog-test")
                return super().do(h, stage, step, attempt)

        import openpyxl
        with tempfile.TemporaryDirectory() as folder, patch.dict(os.environ, VBDLIS_AUTO_HOME=folder):
            sample, _ = tao_file_mau.write_samples(folder)
            ds = excel_io.load(sample)
            validator.validate(ds, stage_c=False)
            ds.hoso = ds.hoso[:1]
            store = StateStore(ds.path)
            events = queue.Queue()
            settings = config.Settings(workers=1, stage_b=False, demo_loi_pct=0, demo_toc_do=0)
            engine = Engine(ds, settings, events, store, runner_cls=RetryOnce)
            self.assertEqual(engine.start(), 1)
            engine.threads[0].join(timeout=5)
            self.assertEqual(engine.counts["ok"], 1)
            self.assertTrue(any("dialog-test" in e[2] for e in events.queue if e[0] == "log"))
            report = excel_io.export(ds, str(Path(folder) / "report.xlsx"))
            book = openpyxl.load_workbook(report, read_only=True)
            try:
                rows = list(book["Nhật ký chạy"].values)
                error = next(r for r in rows if "dialog-test" in str(r[-1]))
                self.assertEqual((error[3], error[4], error[6]), (ds.hoso[0].tb, "A", 1))
                self.assertTrue(any(r[5] == error[5] and r[6] == 2 and r[7] == "✓" for r in rows))
            finally:
                book.close()

    def test_history_is_exact_and_resumes_after_partial_line(self):
        with tempfile.TemporaryDirectory() as folder, patch.dict(os.environ, VBDLIS_AUTO_HOME=folder):
            source = str(Path(folder) / "d.xlsx")
            journal = RunJournal(source)
            journal.write("⚠", "L1 TB 123: khác hồ sơ")
            journal.write("⚠", "L2 TB 12: đúng hồ sơ", "C", "Lưu kho", 2)
            journal.close()
            offset, lines = tb_tail(source, "12", 0)
            self.assertEqual(len(lines), 1)
            self.assertIn("đúng hồ sơ", lines[0])
            row = json.dumps(["12:00", "test", "1", "12", "A", "Bước", 1, "ℹ", "đã tiếp tục"])
            with open(journal.path, "a", encoding="utf-8") as f:
                f.write(row[:-3])
            self.assertEqual(tb_tail(source, "12", offset)[0], offset)
            with open(journal.path, "a", encoding="utf-8") as f:
                f.write(row[-3:] + "\n")
            end, lines = tb_tail(source, "12", offset)
            self.assertGreater(end, offset)
            self.assertEqual(len(lines), 1)
            self.assertIn("đã tiếp tục", lines[0])

    def test_technical_message_omits_secrets_and_url_query(self):
        msg = diagnostic_text("OTP=123456 https://example.test/task?access_token=abc password:hello")
        for text in ("123456", "abc", "hello"):
            self.assertNotIn(text, msg)
        self.assertIn("/task", msg)
