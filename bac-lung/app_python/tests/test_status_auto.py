"""Bỏ ô chọn giai đoạn: app tự xác định công đoạn theo trạng thái từng TB (như ô Trạng thái của tiện ích).

- Nhập đơn xong (chuyển Lãnh đạo) thì dừng ở ◐ trong cùng lượt chạy thật (CHO_LD), lượt sau mới làm 5 tác vụ.
- 5 tác vụ mà chưa thấy hồ sơ ở «Xử lý công việc» → W-CHOHOSO-LD, giữ ◐, không tính lỗi.
- ⏸ Tạm hoãn → không chạy.
- Ô «Hồ sơ đang chọn» / Đặt trạng thái chỉ đổi tiến độ app ghi (không bấm gì trên VBDLIS).
"""
import os
import queue
import shutil
import tempfile
import time
import types
import unittest
from unittest import mock

os.environ.setdefault("VBDLIS_AUTO_HOME", tempfile.mkdtemp(prefix="vbdlis_status_auto_"))

from vbdlis_auto import config, excel_io, tao_file_mau, validator  # noqa: E402
from vbdlis_auto.engine import Engine, StepError  # noqa: E402
from vbdlis_auto.models import ST_CHUA, ST_CHUYENLD, ST_KIEMTAY, ST_TIEPNHAN, ST_XONG  # noqa: E402
from vbdlis_auto.state import StateStore  # noqa: E402

# Thư mục riêng của module: VBDLIS_AUTO_HOME lúc import có thể là HOME của module khác
# (test_core / test_fix_engine đặt đè rồi xoá ở tearDownModule) → file mẫu mất trước khi ChoLanhDao chạy.
HOME = tempfile.mkdtemp(prefix="vbdlis_status_auto_home_")
SAMPLES = os.path.join(HOME, "mau_status_auto")
GOOD, _BAD = tao_file_mau.write_samples(SAMPLES)


def tearDownModule():
    shutil.rmtree(HOME, ignore_errors=True)


class _Fake:
    CHO_LD = True
    MODE = "ok"
    calls: list = []

    def __init__(self, n, settings, run_seed=0):
        self.n = n

    def open(self):
        return "bgi.test"

    def begin_tb(self, h):
        pass

    def do(self, h, stage, step, attempt):
        _Fake.calls.append((h.tb, stage, step))
        if self.MODE == "khongthay" and stage == "C":
            raise StepError("W-KHONGTHAYHS", f"không thấy hồ sơ {h.so_bien_nhan} trong Xử lý công việc")
        return None

    def screenshot(self, path):
        return ""

    def close(self):
        pass


class _FakeNoWait(_Fake):
    CHO_LD = False


def _engine(settings, prep=None, runner=_Fake):
    ds = excel_io.load(GOOD)
    validator.validate(ds, stage_c=False)
    store = StateStore(GOOD)
    store.forget()
    if prep:
        prep(ds, store)
    _Fake.calls = []
    ev = queue.Queue()
    return Engine(ds, settings, ev, store, runner_cls=runner), ds, store, ev


def _wait(eng, ev):
    eng.start()
    t0 = time.time()
    while time.time() - t0 < 20:
        try:
            e = ev.get(timeout=0.2)
        except queue.Empty:
            continue
        if e[0] == "done":
            return
    raise AssertionError("engine không kết thúc")


class ChoLanhDao(unittest.TestCase):
    def setUp(self):
        # trạng thái / nhật ký của lượt chạy cũng ghi vào HOME riêng, không lẫn với module khác
        self._old_home = os.environ.get("VBDLIS_AUTO_HOME")
        os.environ["VBDLIS_AUTO_HOME"] = HOME

    def tearDown(self):
        if self._old_home is None:
            os.environ.pop("VBDLIS_AUTO_HOME", None)
        else:
            os.environ["VBDLIS_AUTO_HOME"] = self._old_home

    def test_nhap_don_xong_thi_dung_o_cho_ld(self):
        eng, ds, store, ev = _engine(config.Settings(workers=1, stage_c=True, dry_run=False))
        run = [h for h in eng.eligible()]
        self.assertTrue(run)
        _wait(eng, ev)
        self.assertFalse([c for c in _Fake.calls if c[1] == "C"], "không được làm 5 tác vụ ngay sau khi chuyển LĐ")
        for h in run:
            self.assertTrue(any(c[0] == h.tb and c[1] == "B" for c in _Fake.calls))
            self.assertEqual(h.status, ST_CHUYENLD, h.tb)
            self.assertEqual(store.get(h.tb).get("done"), ST_CHUYENLD)
        self.assertEqual(eng.counts["fail"], 0)

    def test_khong_cho_ld_thi_lam_tiep_c(self):           # mô phỏng / runner không đặt CHO_LD: chạy liền A→B→C
        eng, ds, store, ev = _engine(config.Settings(workers=1, stage_c=True, dry_run=False), runner=_FakeNoWait)
        _wait(eng, ev)
        self.assertTrue([c for c in _Fake.calls if c[1] == "C"])

    def test_chua_thay_ho_so_o_xu_ly_cong_viec(self):
        def prep(ds, store):
            for i, h in enumerate(ds.hoso):
                h.so_bien_nhan = h.so_bien_nhan or f"74981202600{i:04d}"
                store.update(h.tb, done=ST_CHUYENLD, status=ST_CHUYENLD, so_bien_nhan=h.so_bien_nhan)
        _Fake.MODE = "khongthay"
        try:
            eng, ds, store, ev = _engine(config.Settings(workers=1, stage_c=True, dry_run=False), prep)
            run = eng.eligible()
            self.assertTrue(run)
            _wait(eng, ev)
        finally:
            _Fake.MODE = "ok"
        self.assertFalse([c for c in _Fake.calls if c[1] in ("A", "B")], "◐ không được Tiếp nhận / Nhập đơn lại")
        for h in run:
            self.assertEqual(h.status, ST_CHUYENLD, h.tb)
            self.assertIn("W-CHOHOSO-LD", [i.code for i in h.issues])
            self.assertFalse(store.pending_marks(h.tb))
        self.assertEqual(eng.counts["fail"], 0)
        self.assertEqual(eng.fails.get(1, 0), 0)

    def test_tam_hoan_khong_chay(self):
        def prep(ds, store):
            store.update(ds.hoso[0].tb, hoan=True)
        eng, ds, store, ev = _engine(config.Settings(workers=1, dry_run=False), prep)
        tbs = [h.tb for h in eng.eligible()]
        self.assertNotIn(ds.hoso[0].tb, tbs)
        self.assertTrue(tbs)


class StatusUi(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.mkdtemp(prefix="vbdlis_ui_status_")
        self._old_home = os.environ.get("VBDLIS_AUTO_HOME")
        os.environ["VBDLIS_AUTO_HOME"] = os.path.join(self.tmp, "home")
        self.excel = tao_file_mau.write_samples(os.path.join(self.tmp, "excel"))[0]
        from vbdlis_auto.ui import App
        self.app = App()
        self.app.withdraw()

    def tearDown(self):
        try:
            self.app.destroy()
        except Exception:
            pass
        if self._old_home is None:
            os.environ.pop("VBDLIS_AUTO_HOME", None)
        else:
            os.environ["VBDLIS_AUTO_HOME"] = self._old_home
        shutil.rmtree(self.tmp, ignore_errors=True)

    def test_khong_con_o_chon_giai_doan(self):
        app = self.app
        self.assertEqual(set(app.side_bv), {"dry_run", "hide_chrome"})
        app.settings.stage_a = app.settings.stage_b = False
        app.load_file(self.excel)
        self.assertTrue(app.settings.stage_a and app.settings.stage_b)   # tự xác định: luôn xét đủ A → B
        self.assertEqual(app.settings.stage_c, bool(app.settings.scan_dir))
        self.assertTrue(app.l_auto.cget("text"))

    def test_dat_trang_thai(self):
        from vbdlis_auto import ui
        app = self.app
        app.load_file(self.excel)
        tb = app.ds.hoso[0].tb
        app.tv.selection_set(tb)
        app.update()
        app._on_select()
        self.assertEqual(app.status_key(app._hoso(tb)), "chua")
        self.assertEqual(app.v_tb_status.get(), ui.G(dict(ui.STATUS_OPTS)["chua"]))
        # chọn trong ô (giá trị đã qua G() khi font thiếu ký hiệu) → vẫn nhận đúng
        with mock.patch.object(ui.messagebox, "askyesno", return_value=False) as ask:
            app.v_tb_status.set(ui.G(dict(ui.STATUS_OPTS)["xong"]))
            app._tb_status_picked()
            self.assertTrue(ask.called)
        self.assertEqual(app.v_tb_status.get(), ui.G(dict(ui.STATUS_OPTS)["chua"]))   # bấm Không → trả về như cũ
        with mock.patch.object(ui.messagebox, "askyesno", return_value=True) as ask:
            self.assertTrue(app.set_status([tb], "ld"))
            self.assertIn("ĐÃ", ask.call_args[0][1])
        rec = app.store.get(tb)
        self.assertEqual(rec.get("done"), ST_CHUYENLD)
        self.assertTrue(rec.get("danh_dau_b"))
        self.assertEqual(app.status_key(app._hoso(tb)), "ld")
        # hạ mức → cảnh báo TRÙNG, mặc định Không
        with mock.patch.object(ui.messagebox, "askyesno", return_value=True) as ask:
            self.assertTrue(app.set_status([tb], "tn"))
            self.assertIn("TRÙNG", ask.call_args[0][1])
            self.assertEqual(ask.call_args[1].get("default"), "no")
        self.assertEqual(app.store.get(tb).get("done"), ST_TIEPNHAN)
        # tạm hoãn → không chạy; đổi lại thì bỏ hoãn
        with mock.patch.object(ui.messagebox, "askyesno", return_value=True):
            self.assertTrue(app.set_status([tb], "hoan"))
        self.assertEqual(app.status_key(app._hoso(tb)), "hoan")
        self.assertEqual(ui.bucket(app._hoso(tb)), "hoan")
        self.assertEqual(ui.BUCKET_COLOR["hoan"], ui.GRAY)        # Chi tiết TB tạm hoãn không lỗi KeyError
        self.assertIn("hoan", ui.BUCKET_HINT)
        with mock.patch.object(ui.messagebox, "askyesno", return_value=True):
            self.assertTrue(app.set_status([tb], "xong"))
        self.assertEqual(app.store.get(tb).get("done"), ST_XONG)
        self.assertFalse(app.store.get(tb).get("hoan"))
        # bấm Không → không đổi gì
        with mock.patch.object(ui.messagebox, "askyesno", return_value=False):
            self.assertFalse(app.set_status([tb], "redo"))
        self.assertEqual(app.store.get(tb).get("done"), ST_XONG)
        with mock.patch.object(ui.messagebox, "askyesno", return_value=True) as ask:
            self.assertTrue(app.set_status([tb], "redo"))
            self.assertIn("TRÙNG", ask.call_args[0][1])
        self.assertEqual(app.store.get(tb).get("done"), "")
        self.assertEqual(app._hoso(tb).status, ST_CHUA)

    def test_xong_roi_tam_hoan_van_dong_nhat(self):
        """✓ Xong rồi đặt ⏸: bảng, ô đếm, chip lọc và ô «Hồ sơ đang chọn» cùng là Tạm hoãn; Chi tiết TB mở được."""
        from vbdlis_auto import ui
        app = self.app
        app.load_file(self.excel)
        tb = app.ds.hoso[0].tb
        with mock.patch.object(ui.messagebox, "askyesno", return_value=True):
            self.assertTrue(app.set_status([tb], "xong"))
            self.assertTrue(app.set_status([tb], "hoan"))
        h = app._hoso(tb)
        self.assertEqual(h.status, ST_XONG)
        self.assertEqual(app.status_key(h), "hoan")
        self.assertEqual(ui.bucket(h), "hoan")
        self.assertTrue(ui._chip_ok("hoan", h))
        self.assertFalse(ui._chip_ok("xong", h))
        self.assertIn(ui.G("⏸") + " 1", app.l_stat.cget("text"))   # ô đếm qua G() (font thiếu ký hiệu)
        app.tv.selection_set(tb)
        app.update()
        app._on_select()
        app._open_detail()
        app.update()

    def test_tick_nhieu_tb(self):
        from vbdlis_auto import ui
        app = self.app
        app.load_file(self.excel)
        tbs = [h.tb for h in app.ds.hoso[:2]]
        app.checked |= set(tbs)
        self.assertEqual(app._tbs_for_status(), tbs)
        with mock.patch.object(ui.messagebox, "askyesno", return_value=True):
            self.assertTrue(app.set_status(app._tbs_for_status(), "tn"))
        for tb in tbs:
            self.assertEqual(app.store.get(tb).get("done"), ST_TIEPNHAN)

    def test_da_kiem_5_tac_vu_van_la_cho_ld(self):
        """Kiểm tay ở 5 tác vụ: chưa Chuyển tiếp → Trả kết quả nên chỉ về ◐, không ghi ✓ Xong. Đã Thực thi → Trả kết
        quả mà chưa «Trả hồ sơ» cũng chỉ ◐ – lượt sau chỉ mở lại hồ sơ + Trả hồ sơ. Đã «Trả hồ sơ» mới ✓ Xong."""
        from vbdlis_auto import ui
        app = self.app
        app.load_file(self.excel)
        h = app.ds.hoso[0]
        app.store.update(h.tb, done=ST_CHUYENLD)
        # (1) treo ở tác vụ pháp lý
        app.store.mark(h.tb, "bam", "⚠ Cập nhật dữ liệu pháp lý")
        h.status = ST_KIEMTAY
        new, pend = app._resolve_target(h)
        self.assertEqual(new, ST_CHUYENLD)
        with mock.patch.object(ui.messagebox, "askyesno", return_value=True) as ask:
            app._mark_checked(h, new, pend)
            self.assertIn("tích tay", ask.call_args[0][1])
            # v44 không mở «Giấy tờ đính kèm» nữa → thông báo không được hứa mở tác vụ đó
            self.assertNotIn("Giấy tờ đính kèm", ask.call_args[0][1])
            self.assertIn("Lưu kho hồ sơ quét", ask.call_args[0][1])
        self.assertEqual(app.store.get(h.tb).get("done"), ST_CHUYENLD)
        self.assertEqual(h.status, ST_CHUYENLD)
        self.assertFalse(app.store.pending_marks(h.tb))
        # (2) Chuyển tiếp dừng vì Kết ISO chưa tích (không có mốc treo)
        h.status = ST_KIEMTAY
        h.step = "Chuyển tiếp → Trả kết quả"
        h.errors = ["M-KETISO – Kết ISO: trang chưa tự tích «Đã xử lý»"]
        new, pend = app._resolve_target(h)
        self.assertEqual(new, ST_CHUYENLD)
        self.assertIn("Kết ISO", pend)
        # (3) đã bấm Thực thi → Trả kết quả nhưng CHƯA «Trả hồ sơ» → vẫn ◐; ghi mốc xác nhận để lượt sau chỉ mở lại
        #     hồ sơ + Trả hồ sơ (Engine._sau_thuc_thi), không làm lại 5 tác vụ
        h.errors = []
        app.store.mark(h.tb, "bam", "⚠ Thực thi → Trả kết quả")
        new, pend = app._resolve_target(h)
        self.assertEqual(new, ST_CHUYENLD)
        with mock.patch.object(ui.messagebox, "askyesno", return_value=True) as ask:
            app._mark_checked(h, new, pend)
            self.assertIn("Trả hồ sơ", ask.call_args[0][1])
        self.assertEqual(h.status, ST_CHUYENLD)
        self.assertEqual(app.store.get(h.tb).get("done"), ST_CHUYENLD)
        self.assertFalse(app.store.pending_marks(h.tb))
        self.assertIn("⚠ Thực thi → Trả kết quả", app.store.mark_names(h.tb, "xacnhan"))
        self.assertTrue(Engine._sau_thuc_thi(types.SimpleNamespace(store=app.store), h))
        # (4) đã bấm «Trả hồ sơ» thì mới là ✓ Xong
        h.status = ST_KIEMTAY
        app.store.mark(h.tb, "bam", "⚠ Trả hồ sơ")
        self.assertEqual(app._resolve_target(h)[0], ST_XONG)
        # lỗi khác ở Chuyển tiếp → không tự đoán
        app.store.resolve_marks(h.tb, "thử")
        h.step = "Chuyển tiếp → Trả kết quả"
        h.errors = ["K-CHUAPORT – x"]
        self.assertEqual(app._resolve_target(h)[0], "")

    def test_da_kiem_thi_roi_khoi_loc_kiem_tay(self):
        """Đang lọc «⚠ Kiểm tay»: đánh dấu đã kiểm thì dòng rời bảng ngay, ô «Hiển thị x / y» đếm lại – trước đây
        _clear_kiemtay chỉ sửa giá trị dòng nên TB đã kiểm vẫn nằm dưới nút lọc «Kiểm tay»."""
        from vbdlis_auto import ui
        app = self.app
        app.load_file(self.excel)
        h = app.ds.hoso[0]
        app.store.update(h.tb, done=ST_CHUYENLD)
        app.store.mark(h.tb, "bam", "⚠ Cập nhật dữ liệu pháp lý")
        h.status = ST_KIEMTAY
        app._set_filter("kiemtay")
        self.assertTrue(app.tv.exists(h.tb))
        new, pend = app._resolve_target(h)
        self.assertEqual(new, ST_CHUYENLD)
        with mock.patch.object(ui.messagebox, "askyesno", return_value=True):
            app._mark_checked(h, new, pend)
        self.assertEqual(h.status, ST_CHUYENLD)
        self.assertFalse(app.tv.exists(h.tb))
        self.assertEqual(app.l_shown.cget("text"),
                         f"Hiển thị {len(app.tv.get_children())} / {len(app.ds.hoso)} dòng")


if __name__ == "__main__":
    unittest.main()
