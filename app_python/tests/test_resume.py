"""Chạy lại sau lỗi ở Tiếp nhận SAU khi đã Lưu hồ sơ (VBDLIS đã cấp Số biên nhận): phải Chuyển tiếp/Thực thi
nốt, không Lưu lần nữa, không nhảy sang Nhập đơn khi hồ sơ còn ở Tiếp nhận (dữ liệu giả)."""
import os
import queue
import shutil
import tempfile
import unittest

from vbdlis_auto import config, engine as E, excel_io, tao_file_mau, validator
from vbdlis_auto.models import HoSo
from vbdlis_auto.state import StateStore

TB = "9103"


class _Fail(E.DemoRunner):
    fail_at = None

    def begin_tb(self, h):
        self.fault = None

    def do(self, h, stage, step, attempt):
        if _Fail.fail_at and h.tb == TB and step.startswith(_Fail.fail_at):
            raise E.StepError("W-CHONNGUOI", "giả lỗi")
        return super().do(h, stage, step, attempt)


class ResumeTest(unittest.TestCase):
    def setUp(self):
        self.home = tempfile.mkdtemp(prefix="vbdlis_resume_")
        self._old = os.environ.get("VBDLIS_AUTO_HOME")
        os.environ["VBDLIS_AUTO_HOME"] = self.home
        self.xlsx, _ = tao_file_mau.write_samples(os.path.join(self.home, "mau"))

    def tearDown(self):
        if self._old is None:
            os.environ.pop("VBDLIS_AUTO_HOME", None)
        else:
            os.environ["VBDLIS_AUTO_HOME"] = self._old
        shutil.rmtree(self.home, ignore_errors=True)

    def _run(self, ds, store):
        s = config.Settings()
        s.mode, s.dry_run, s.workers, s.stage_c, s.demo_toc_do, s.demo_loi_pct = "demo", False, 1, False, 0.0, 0
        ev = queue.Queue()
        E.Engine(ds, s, ev, store, runner_cls=_Fail).start()
        steps = []
        while True:
            k, n, d = ev.get(timeout=60)
            if k == "tb" and n == TB and d.get("step") and d["step"] not in steps:
                steps.append(d["step"])
            if k == "done":
                return steps

    def test_plan_steps_sau_luu(self):
        h = HoSo(tb="1", row=2, so_bien_nhan="749812026000001")
        self.assertEqual([s for s, _ in E.plan_steps(h, "A")], [E.STEP_DA_CO_SBN])
        self.assertEqual(E.plan_steps(h, "A", sau_luu=True),
                         [(E.STEP_MO_LAI_HS, None), ("Chuyển tiếp → Chuyên viên", None),
                          ("⚠ Thực thi → Chuyên viên", "M-THUCTHI")])
        h.so_bien_nhan = ""
        self.assertEqual(E.plan_steps(h, "A", sau_luu=True)[0][0], "Mở Tiếp nhận hồ sơ")

    def test_chay_lai_sau_luu_ho_so(self):
        ds = excel_io.load(self.xlsx)
        validator.validate(ds)
        store = StateStore(self.xlsx)
        store.forget()
        _Fail.fail_at = "Chuyển tiếp → Chuyên viên"
        self._run(ds, store)
        h = next(x for x in ds.hoso if x.tb == TB)
        self.assertTrue(h.so_bien_nhan)
        self.assertFalse(store.get(TB).get("done"))
        _Fail.fail_at = None
        ds2 = excel_io.load(self.xlsx)              # nạp lại Excel gốc (ô Số biên nhận trống)
        validator.validate(ds2)
        steps = self._run(ds2, store)
        a = [s.split(": ", 1)[1] for s in steps if s.startswith("Tiếp nhận: ")]
        self.assertEqual(a, [E.STEP_MO_LAI_HS, "Chuyển tiếp → Chuyên viên", "⚠ Thực thi → Chuyên viên"])
        self.assertTrue(any(s.startswith("Nhập đơn: ") for s in steps))
        self.assertEqual(store.get(TB).get("done"), E.ST_CHUYENLD)


if __name__ == "__main__":
    unittest.main()
