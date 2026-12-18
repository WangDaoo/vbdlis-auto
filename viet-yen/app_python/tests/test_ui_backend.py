"""Bổ sung backend cho giao diện mới: Engine(only=…), StateStore.resolve_marks, excel_io.export_issues.
Chạy: python -m unittest tests.test_ui_backend -v
"""
import os
import queue
import tempfile
import time
import unittest

HOME = tempfile.mkdtemp(prefix="vbdlis_uib_test_")
os.environ["VBDLIS_AUTO_HOME"] = HOME

from vbdlis_auto import config, excel_io, tao_file_mau, validator  # noqa: E402
from vbdlis_auto.engine import Engine  # noqa: E402
from vbdlis_auto.models import BLOCK, ST_CHUA, ST_CHUYENLD  # noqa: E402
from vbdlis_auto.state import StateStore  # noqa: E402

SAMPLES = os.path.join(HOME, "mau")
GOOD, BAD = tao_file_mau.write_samples(SAMPLES)


class Quiet:
    def __init__(self, n, settings, run_seed=0):
        pass

    def open(self):
        return "bgi.test"

    def begin_tb(self, h):
        pass

    def do(self, h, stage, step, attempt):
        pass

    def screenshot(self, path):
        return ""

    def close(self):
        pass


def load(path):
    ds = excel_io.load(path)
    validator.validate(ds, stage_c=False)
    return ds


class TestEngineOnly(unittest.TestCase):
    def setUp(self):
        self.ds = load(GOOD)
        self.store = StateStore(GOOD)
        self.store.forget()

    def test_only_limits_jobs(self):
        first = self.ds.hoso[0].tb
        s = config.Settings(workers=2)
        eng = Engine(self.ds, s, queue.Queue(), self.store, runner_cls=Quiet, only={first})
        self.assertEqual([h.tb for h in eng.eligible()], [first])

    def test_only_runs_and_leaves_others(self):
        first = self.ds.hoso[0].tb
        ev = queue.Queue()
        eng = Engine(self.ds, config.Settings(workers=2, dry_run=False), ev, self.store, runner_cls=Quiet,
                     only={first})
        self.assertEqual(eng.start(), 1)
        t0 = time.time()
        while time.time() - t0 < 20:
            try:
                e = ev.get(timeout=0.2)
            except queue.Empty:
                continue
            if e[0] == "done":
                break
        st = {h.tb: h.status for h in self.ds.hoso}
        self.assertEqual(st[first], ST_CHUYENLD)
        self.assertTrue(all(v == ST_CHUA for k, v in st.items() if k != first), st)

    def test_none_means_all(self):
        eng = Engine(self.ds, config.Settings(), queue.Queue(), self.store, runner_cls=Quiet)
        self.assertEqual(len(eng.eligible()), sum(1 for h in self.ds.hoso if not h.blocked))


class TestResolveMarks(unittest.TestCase):
    def setUp(self):
        self.store = StateStore(os.path.join(HOME, "x.xlsx"))
        self.store.forget()

    def test_resolve_clears_pending_and_keeps_history(self):
        self.store.mark("9101", "bam", "Thực thi → Lãnh đạo")
        self.assertEqual(self.store.pending_marks("9101"), ["Thực thi → Lãnh đạo"])
        gone = self.store.resolve_marks("9101", "đã kiểm tay")
        self.assertEqual(gone, ["Thực thi → Lãnh đạo"])
        self.assertEqual(self.store.pending_marks("9101"), [])
        rec = self.store.get("9101")
        self.assertEqual(rec["marks"], [])
        self.assertTrue(any(m.startswith("bam:Thực thi → Lãnh đạo@") for m in rec["marks_done"]))
        self.assertTrue(any(m.startswith("kiemtay:đã kiểm tay@") for m in rec["marks_done"]))

    def test_later_press_still_detected(self):
        self.store.mark("9101", "bam", "Kết ISO")
        self.store.resolve_marks("9101", "x")
        self.store.mark("9101", "bam", "Kết ISO")
        self.assertEqual(self.store.pending_marks("9101"), ["Kết ISO"])

    def test_persisted(self):
        self.store.mark("9102", "bam", "A")
        self.store.resolve_marks("9102", "x")
        again = StateStore(os.path.join(HOME, "x.xlsx"))
        self.assertEqual(again.pending_marks("9102"), [])


class TestExportIssues(unittest.TestCase):
    def test_writes_all_issues(self):
        import openpyxl
        ds = load(BAD)
        out = excel_io.export_issues(ds, os.path.join(HOME, "loi.xlsx"))
        ws = openpyxl.load_workbook(out).active
        rows = list(ws.iter_rows(values_only=True))
        self.assertEqual(rows[0], ("Mã", "Mức", "Số TB", "Hàng Excel", "Vị trí", "Nội dung"))
        self.assertEqual(len(rows) - 1, len(ds.all_issues()))
        self.assertEqual(sum(1 for r in rows[1:] if r[1] == "Lỗi cứng"), ds.count(BLOCK))
        # lỗi cứng xếp trước
        levels = [r[1] for r in rows[1:]]
        self.assertEqual(levels, sorted(levels, key=lambda x: {"Lỗi cứng": 0, "Cảnh báo": 1}.get(x, 2)))

    def test_default_name(self):
        p = excel_io.issues_path(r"D:\a\du_lieu.xlsx")
        self.assertTrue(os.path.basename(p).startswith("du_lieu_loi_") and p.endswith(".xlsx"))


if __name__ == "__main__":
    unittest.main()
