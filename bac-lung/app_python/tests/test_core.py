"""Kiểm thử lõi (không cần Chrome, không vào trang thật). Chạy: python -m unittest -v"""
import os
import queue
import shutil
import tempfile
import time
import unittest

HOME = tempfile.mkdtemp(prefix="vbdlis_test_")
os.environ["VBDLIS_AUTO_HOME"] = HOME

from vbdlis_auto import catalog, config, excel_io, parsing as P, tao_file_mau, validator  # noqa: E402
from vbdlis_auto.engine import Engine, StepError, plan_steps  # noqa: E402
from vbdlis_auto.models import (BLOCK, ST_CHAYTHU, ST_CHUA, ST_CHUYENLD, ST_KIEMTAY, ST_LOI,  # noqa: E402
                                ST_TIEPNHAN)
from vbdlis_auto.state import StateStore  # noqa: E402

SAMPLES = os.path.join(HOME, "mau")
GOOD, BAD = tao_file_mau.write_samples(SAMPLES)


def load(path=GOOD, stage_c=False):
    ds = excel_io.load(path)
    validator.validate(ds, stage_c=stage_c)
    return ds


class Scripted:
    """Runner giả: PLAN = {(tb, tiền tố bước): [mã lỗi lần 1, lần 2…]}."""
    PLAN: dict = {}
    OPEN_FAIL: dict = {}

    def __init__(self, n, settings, run_seed=0):
        self.n = n

    def open(self):
        code = self.OPEN_FAIL.get(self.n)
        if code:
            raise StepError(code, "mở luồng")
        return "bgi.test"

    def begin_tb(self, h):
        pass

    def do(self, h, stage, step, attempt):
        for (tb, prefix), codes in self.PLAN.items():
            if tb == h.tb and step.startswith(prefix) and attempt < len(codes) and codes[attempt]:
                raise StepError(codes[attempt], step)

    def screenshot(self, path):
        return ""

    def close(self):
        pass


def run(ds, store, plan=None, open_fail=None, timeout=20, runner_cls=None, **kw):
    runner_cls = runner_cls or Scripted
    s = config.Settings(workers=kw.pop("workers", 2), dry_run=kw.pop("dry_run", False), **kw)
    Scripted.PLAN, Scripted.OPEN_FAIL = plan or {}, open_fail or {}
    ev = queue.Queue()
    eng = Engine(ds, s, ev, store, runner_cls=runner_cls)
    eng.start()
    t0 = time.time()
    events = []
    while time.time() - t0 < timeout:
        try:
            e = ev.get(timeout=0.2)
        except queue.Empty:
            continue
        events.append(e)
        if e[0] == "done":
            return {h.tb: h for h in ds.hoso}, events
    raise AssertionError("engine không kết thúc")


class TestParsing(unittest.TestCase):
    def test_cccd_suy_ra(self):
        self.assertEqual(P.cccd_suy_ra("000090000001"), ("1990", "Nam"))
        self.assertEqual(P.cccd_suy_ra("000195000002"), ("1995", "Nữ"))

    def test_parse_chu(self):
        p, notes = P.parse_chu("Ông Nguyễn Văn Giả; 00090000001; 1990")
        self.assertEqual(p["ho_ten"], "NGUYỄN VĂN GIẢ")
        self.assertEqual(p["so_giay_to"], "000090000001")   # C04 thêm số 0 đầu
        self.assertIn("C04", [c for c, _ in notes])
        self.assertEqual(p["gioi_tinh"], "Nam")

    def test_parse_thua_variants(self):
        for s in ("12.345; 120", "12/345; 120", "tờ 12 thửa 345; 120"):
            t = P.parse_thua(s)
            self.assertEqual((t["so_to"], t["so_thua"]), ("12", "345"), s)

    def test_build_bien_nhan(self):
        thua = [{"so_to": "12", "so_thua": "345"}, {"so_to": "12", "so_thua": "346"}]
        # Bắc Lũng: không tự tạo Số biên nhận – hệ thống cấp khi Lưu hồ sơ ở Tiếp nhận
        self.assertEqual(P.build_bien_nhan("", thua), "")
        self.assertEqual(P.build_bien_nhan("749812026001234", thua), "749812026001234")


class TestValidator(unittest.TestCase):
    def test_good_sample_can_run(self):
        ds = load()
        self.assertEqual(len(ds.hoso), 4)
        self.assertEqual(ds.count(BLOCK), 0)
        self.assertEqual(validator.can_run(ds, False), (True, ""))
        h = ds.hoso[0]
        self.assertEqual(h.so_bien_nhan, "")                # để trống → lấy ở bước Lưu hồ sơ
        self.assertEqual(h.thua[0]["mdsd"], "ONT")          # Bắc Lũng: đất ở nông thôn giữ ONT

    def test_bad_sample_blocks(self):
        ds = load(BAD)
        codes = {i.code for i in ds.all_issues() if i.level == BLOCK}
        self.assertTrue({"T02", "C08", "C02", "T08"} <= codes, codes)
        ok, msg = validator.can_run(ds, False)
        self.assertFalse(ok)                       # cả 3 TB đều lỗi → không còn gì để chạy
        self.assertIn("đều sai/thiếu dữ liệu", msg)

    def test_stage_c_requires_files(self):
        ds = load(stage_c=True)
        self.assertIn("P01", {i.code for i in ds.all_issues()})

    def test_missing_column(self):
        p = os.path.join(SAMPLES, "thieu_cot.csv")
        with open(p, "w", encoding="utf-8-sig") as f:
            f.write("Số TB,Chủ sử dụng\n9101,NGUYỄN VĂN GIẢ\n")
        ds = load(p)
        self.assertIn("F03", {i.code for i in ds.file_issues})
        self.assertFalse(validator.can_run(ds, True)[0])


class TestCatalog(unittest.TestCase):
    def test_codes(self):
        for code in ("S-DANGXUAT", "K-CRASH", "K-TIMEOUT", "M-LUUHOSO", "W-THUA-TONTAI", "K-CHUAPORT"):
            self.assertIn(code, catalog.RUNTIME)
        self.assertEqual(catalog.action_of("K-TIMEOUT"), "retry")
        self.assertEqual(catalog.action_of("M-THUCTHI"), "lock_M")
        self.assertEqual(catalog.action_of("KHONG-CO"), "skip_tb")


class TestState(unittest.TestCase):
    def test_marks_and_no_personal_data(self):
        st = StateStore(os.path.join(SAMPLES, "x.xlsx"))
        st.forget()
        st.mark("9101", "bam", "M-LUUHOSO")
        self.assertEqual(st.pending_marks("9101"), ["M-LUUHOSO"])
        st.mark("9101", "xacnhan", "M-LUUHOSO")
        self.assertEqual(st.pending_marks("9101"), [])
        st.update("9101", status=ST_TIEPNHAN)
        with open(st.path, encoding="utf-8") as f:
            raw = f.read()
        self.assertNotIn("NGUYỄN", raw)
        self.assertEqual(StateStore(os.path.join(SAMPLES, "x.xlsx")).get("9101")["status"], ST_TIEPNHAN)


class TestEngine(unittest.TestCase):
    def setUp(self):
        self.ds = load()
        self.store = StateStore(GOOD)
        self.store.forget()

    def test_plan_has_locks(self):
        h = self.ds.hoso[2]
        a = plan_steps(h, "A")
        self.assertEqual(sum(1 for _, m in a if m), 2)
        self.assertEqual(len([s for s, _ in plan_steps(h, "B") if s.startswith("Thửa ")]), 2)

    def test_all_ok_two_workers(self):
        res, ev = run(self.ds, self.store)
        self.assertTrue(all(h.status == ST_CHUYENLD for h in res.values()))
        prog = [e for e in ev if e[0] == "progress"]
        self.assertEqual(prog[-1][2], {"done": 4, "total": 4})
        # chạy lại: không còn TB nào
        _, ev2 = run(self.ds, self.store)
        self.assertIn("Không có TB", ev2[-1][2].get("msg", ""))

    def test_dry_run_stops_before_lock(self):
        res, _ = run(self.ds, self.store, dry_run=True)
        self.assertTrue(all(h.status == ST_CHAYTHU for h in res.values()))
        self.assertEqual(self.store.pending_marks("9101"), [])

    def test_retry_then_ok(self):
        res, _ = run(self.ds, self.store, plan={("9101", "Điền người nộp"): ["K-TIMEOUT"]})
        self.assertEqual(res["9101"].status, ST_CHUYENLD)

    def test_retry_exhausted(self):
        res, _ = run(self.ds, self.store,
                     plan={("9101", "Điền người nộp"): ["K-TIMEOUT"] * (catalog.MAX_RETRY + 1)})
        self.assertEqual(res["9101"].status, ST_LOI)
        self.assertEqual(res["9102"].status, ST_CHUYENLD)

    def test_lock_after_irreversible_click(self):
        res, _ = run(self.ds, self.store, plan={("9102", "⚠ Lưu đơn"): ["K-TIMEOUT"] * 5})
        self.assertEqual(res["9102"].status, ST_KIEMTAY)
        self.assertTrue(self.store.pending_marks("9102"))
        self.assertEqual(self.store.get("9102").get("done"), ST_TIEPNHAN)   # A vẫn ghi nhận xong
        res2, _ = run(self.ds, self.store)                                  # chạy lại không đụng TB khóa
        self.assertEqual(res2["9102"].status, ST_KIEMTAY)

    def test_failure_keeps_stage_progress(self):
        res, _ = run(self.ds, self.store, plan={("9103", "Mở Nhập đơn"): ["W-MADON"]})
        self.assertEqual(res["9103"].status, ST_LOI)
        self.assertEqual(self.store.get("9103")["done"], ST_TIEPNHAN)
        res2, ev = run(self.ds, self.store)                                 # lần sau chỉ chạy B
        self.assertEqual(res2["9103"].status, ST_CHUYENLD)
        steps = [e[2]["step"] for e in ev if e[0] == "tb" and e[1] == "9103"]
        self.assertFalse(any(s.startswith("Mở Tiếp nhận") for s in steps), steps)

    def test_warn_continues(self):
        # mã «warn» chỉ ghi cảnh báo, TB làm tiếp tới Chuyển LĐ
        res, _ = run(self.ds, self.store, plan={("9103", "Thửa "): ["W-GTTT-TONTAI"]})
        self.assertEqual(res["9103"].status, ST_CHUYENLD)
        self.assertIn("W-GTTT-TONTAI", [i.code for i in res["9103"].issues])

    def test_thua_da_ton_tai_trong_nhap_don_tam_hoan_tb(self):
        # tiện ích 1.22.3: thửa đã tồn tại trong cửa sổ Nhập đơn → tạm hoãn cả TB, không Lưu đơn thiếu thửa
        self.assertEqual(catalog.action_of("W-TONTAI-MOITHUA"), "skip_tb")
        res, ev = run(self.ds, self.store, plan={("9103", "Thửa "): ["W-TONTAI-MOITHUA"]})
        self.assertEqual(res["9103"].status, ST_LOI)
        self.assertEqual(self.store.get("9103")["done"], ST_TIEPNHAN)
        steps = [e[2]["step"] for e in ev if e[0] == "tb" and e[1] == "9103"]
        self.assertFalse(any(s.startswith("⚠ Lưu đơn") for s in steps), steps)
        self.assertEqual(res["9102"].status, ST_CHUYENLD)

    def test_loi_an_toan_sau_khi_bam_khong_khoa(self):
        # trang báo chưa ký số, app đã đóng cửa sổ, trang không lưu (CHUA_LUU) → không khoá M, gỡ dấu «đã bấm»
        class Safe(Scripted):
            def do(self, h, stage, step, attempt):
                if h.tb == "9102" and step.startswith("⚠ Lưu đơn"):
                    raise StepError("W-KYSO", "chưa ký số – không lưu", safe=True)
        res, _ = run(self.ds, self.store, runner_cls=Safe)
        self.assertEqual(res["9102"].status, ST_LOI)
        self.assertEqual(self.store.pending_marks("9102"), [])
        done = self.store.get("9102").get("marks_done", [])
        self.assertTrue(any(m.startswith("boqua:⚠ Lưu đơn") for m in done), done)

    def test_worker_logout_requeues(self):
        res, _ = run(self.ds, self.store, open_fail={1: "S-DANGXUAT"})
        self.assertTrue(all(h.status == ST_CHUYENLD for h in res.values()))

    def test_chi_chay_luong_2(self):
        # L1 chưa đăng nhập nhưng không được chạy → chỉ L2 mở, làm hết TB
        res, ev = run(self.ds, self.store, open_fail={1: "S-DANGXUAT"}, workers=3, chi_luong="2")
        self.assertTrue(all(h.status == ST_CHUYENLD for h in res.values()))
        self.assertEqual({e[1] for e in ev if e[0] == "worker"}, {2})
        self.assertEqual({h.worker for h in res.values()}, {"L2"})

    def test_precheck_da_lam_thi_bo_qua_khong_danh_dau(self):
        class Pre(Scripted):
            steps = []

            def precheck(self, h, stage, step):
                return True                          # nút ⚠ nào cũng «đã làm trước đó»

            def do(self, h, stage, step, attempt):
                Pre.steps.append(step)

        res, _ = run(self.ds, self.store, runner_cls=Pre)
        self.assertTrue(all(h.status == ST_CHUYENLD for h in res.values()))
        self.assertFalse(any(s.startswith("⚠") for s in Pre.steps))
        self.assertFalse(any(self.store.pending_marks(tb) for tb in res))

    def test_loi_precheck_khong_khoa_M(self):
        class PreLoi(Scripted):
            def precheck(self, h, stage, step):
                raise StepError("W-TOAST-LOI", "chưa bấm gì")

        res, _ = run(self.ds, self.store, runner_cls=PreLoi)
        self.assertFalse(any(h.status == ST_KIEMTAY for h in res.values()))
        self.assertFalse(any(self.store.pending_marks(tb) for tb in res))
        self.assertFalse(any(e.startswith("M-") or "M-" in e for h in res.values() for e in h.errors))

    def test_parse_luong(self):
        self.assertEqual(config.parse_luong("", 3), ([1, 2, 3], ""))
        self.assertEqual(config.parse_luong("2", 3), ([2], ""))
        self.assertEqual(config.parse_luong(" 3, 1 ", 3), ([1, 3], ""))
        self.assertEqual(config.parse_luong("2-3;2", 4), ([2, 3], ""))
        self.assertTrue(config.parse_luong("5", 2)[1])
        self.assertTrue(config.parse_luong("x", 2)[1])
        self.assertTrue(config.parse_luong("0", 2)[1])

    def test_all_workers_fail_returns_queue(self):
        res, _ = run(self.ds, self.store, open_fail={1: "S-DANGXUAT", 2: "S-DANGXUAT"})
        self.assertTrue(all(h.status == ST_CHUA for h in res.values()), {k: h.status for k, h in res.items()})

    def test_only_valid_skips_blocked(self):
        ds = load(BAD)
        store = StateStore(BAD)
        store.forget()
        eng = Engine(ds, config.Settings(), queue.Queue(), store, runner_cls=Scripted)
        self.assertEqual(eng.eligible(), [h for h in ds.hoso if not h.blocked])

    def test_export(self):
        run(self.ds, self.store)
        out = excel_io.export(self.ds, os.path.join(SAMPLES, "kq.xlsx"))
        import openpyxl
        ws = openpyxl.load_workbook(out)["TB"]
        hdr = [c.value for c in ws[1]]
        self.assertIn("Trạng thái", hdr)
        self.assertEqual(ws.cell(row=2, column=hdr.index("Trạng thái") + 1).value, ST_CHUYENLD)


def tearDownModule():
    shutil.rmtree(HOME, ignore_errors=True)


if __name__ == "__main__":
    unittest.main()
