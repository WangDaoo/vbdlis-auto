"""Giai đoạn C (5 tác vụ) theo tiện ích 1.22.3: Lưu lại Nhập đơn không Hoàn tất, pháp lý / ISO ghi chú rồi làm tiếp,
Chuyển tiếp tích nốt ô còn thiếu nhưng không tự tích Kết ISO, thiếu file không làm nhảy cầu dao."""
import os
import queue
import shutil
import tempfile
import time
import unittest

os.environ.setdefault("VBDLIS_AUTO_HOME", tempfile.mkdtemp(prefix="vbdlis_c_ext_"))

from vbdlis_auto import catalog, config, excel_io, np_lib, tao_file_mau, validator  # noqa: E402
from vbdlis_auto.engine import Engine, RealRunner, StepError  # noqa: E402
from vbdlis_auto.models import WARN, HoSo  # noqa: E402
from vbdlis_auto.state import StateStore  # noqa: E402


class _R(RealRunner):
    def __init__(self, replies=None):
        self.n, self.s, self.calls, self.args = 1, config.Settings(tk_chuyen_vien="cvtest01", tk_lanh_dao="ldtest01"), [], {}
        self.replies = replies or {}

    def _docs_giay_to(self, h):
        return [{"name": "ĐƠN ĐĂNG KÝ", "path": "a.pdf", "loai": "Đơn"},
                {"name": "GIẤY TỜ", "path": "b.pdf", "loai": "Giấy tờ"},
                {"name": "THÔNG BÁO THỬA 18_35", "path": "c.pdf", "loai": "TB"}]

    def _js(self, step, args=None, timeout=300):
        self.calls.append(step)
        self.args[step] = args
        return self.replies.get(step, {})


def _hs():
    h = HoSo(tb="1", row=2)
    h.so_bien_nhan = "749812026000123"
    h.thua = [{"so_thua": "35", "so_to": "18"}, {"so_thua": "82", "so_to": "18"}]
    return h


class RunnerC(unittest.TestCase):
    def test_luu_lai_nhap_don_khong_hoan_tat(self):
        r = _R()
        r.do(_hs(), "C", "⚠ Lưu lại Nhập đơn", 0)
        self.assertEqual(r.calls, ["B_openTask", "C_donTask"])
        self.assertNotIn("B_finishDK", r.calls)
        a = r.args["C_donTask"]
        self.assertEqual(a["soBN"], "749812026000123")
        self.assertEqual(a["parcels"], [{"thua": "35", "to": "18"}, {"thua": "82", "to": "18"}])
        self.assertEqual(a["dieuKienCapGiay"], config.Settings().dieu_kien_cap_giay)

    def test_luu_kho_co_giay_to(self):
        # video «Bước 4»: tích «Đã xử lý» rồi mới mở; «Chọn tập tin» theo tên giấy tờ, «Chỉnh sửa» Loại theo cài đặt
        r = _R()
        r.do(_hs(), "C", "⚠ Lưu kho hồ sơ quét", 0)
        self.assertEqual(r.calls, ["HT_openTask", "HT_luuKho"])
        self.assertEqual(r.args["HT_openTask"], {"code": "LuuKhoHoSoQuet", "tickFirst": True})
        a = r.args["HT_luuKho"]
        self.assertEqual(a["soBN"], "749812026000123")
        self.assertEqual([(d["name"], d["loai"], d["stem"]) for d in a["docs"]],
                         [("ĐƠN ĐĂNG KÝ", "Đơn", "a"), ("GIẤY TỜ", "Giấy tờ", "b"), ("THÔNG BÁO THỬA 18_35", "TB", "c")])
        self.assertIsNone(a["wasTicked"])            # không qua precheck → JS tự đọc ô «Đã xử lý»

    def test_luu_kho_nho_o_da_tich_truoc_khi_mo(self):
        # precheck đọc ô «Đã xử lý» TRƯỚC khi app tích → JS phân biệt «đã tích từ trước» với «app vừa tích»
        for ticked in (True, False):
            r = _R({"QT_ticked": {"found": True, "checked": ticked}})
            h = _hs()
            self.assertFalse(r.precheck(h, "C", "⚠ Lưu kho hồ sơ quét"))   # đã tích vẫn mở xem nội dung
            r.do(h, "C", "⚠ Lưu kho hồ sơ quét", 0)
            self.assertIs(r.args["HT_luuKho"]["wasTicked"], ticked)

    def test_giay_to_tich_truoc_roi_mo(self):
        # video «Bước 4»: tích «Đã xử lý» rồi mở; 3 dòng ĐƠN ĐĂNG KÝ / GIẤY TỜ / THÔNG BÁO THỬA, đều «gửi về một cửa»
        d = tempfile.mkdtemp(prefix="vbdlis_gt_")
        paths = []
        for n in ("ddk.pdf", "gt.pdf", "tb.pdf"):
            p = os.path.join(d, n)
            with open(p, "wb") as f:
                f.write(b"%PDF-1.4\n")
            paths.append(p)

        class _G(_R):
            def _docs_giay_to(self, h):
                return [dict(x, path=p) for x, p in zip(super()._docs_giay_to(h), paths)]
        r = _G()
        r.do(_hs(), "C", "⚠ Giấy tờ đính kèm", 0)
        self.assertEqual(r.calls, ["B_openTask", "B_giayTo"])
        self.assertEqual(r.args["B_openTask"], {"code": "GiayToDinhKem", "tickFirst": True})
        a = r.args["B_giayTo"]
        self.assertTrue(a["fresh"])                  # app tự mở cửa sổ → được coi «đã đủ» là xong
        self.assertEqual([(x["name"], x["fileName"], x["motCua"]) for x in a["docs"]],
                         [("ĐƠN ĐĂNG KÝ", "ddk.pdf", True), ("GIẤY TỜ", "gt.pdf", True),
                          ("THÔNG BÁO THỬA 18_35", "tb.pdf", True)])
        self.assertTrue(all(x["b64"] for x in a["docs"]))

    def test_luu_kho_khong_co_thua_la_loi(self):
        with self.assertRaises(StepError) as cm:
            _R({"HT_luuKho": {"noParcel": True}}).do(_hs(), "C", "⚠ Lưu kho hồ sơ quét", 0)
        self.assertEqual(cm.exception.code, "W-TOAST-LOI")

    def test_phap_ly_khong_the_cap_nhat_ghi_chu(self):
        r = _R({"HT_phapLy": {"nothing": True, "note": "Cập nhật dữ liệu pháp lý: … – làm tiếp"}})
        res = r.do(_hs(), "C", "⚠ Cập nhật dữ liệu pháp lý", 0)
        self.assertEqual(res["warn_code"], "W-PHAPLY")
        self.assertIn("làm tiếp", res["warn"])
        self.assertIsNone(_R({"HT_phapLy": {"ok": True}}).do(_hs(), "C", "⚠ Cập nhật dữ liệu pháp lý", 0))

    def test_ket_iso_chua_tu_tich_ghi_chu_khong_tu_tich(self):
        r = _R({"HT_ketISO": {"autoTick": False, "note": "⚠ chưa tự tích"}})
        res = r.do(_hs(), "C", "⚠ Kết ISO", 0)
        self.assertEqual(res["warn_code"], "W-KETISO-TICK")
        self.assertNotIn("B_ensureTicks", r.calls)
        self.assertIsNone(_R({"HT_ketISO": {"autoTick": True}}).do(_hs(), "C", "⚠ Kết ISO", 0))

    def test_chuyen_tiep_tich_not_o_thieu(self):
        r = _R({"HT_ticks": {"NhapDangKy": True, "CapNhatDuLieuPhapLy": True, "GiayToDinhKem": False,
                             "LuuKhoHoSoQuet": False, "KetISO": True}})
        r.do(_hs(), "C", "Chuyển tiếp → Trả kết quả", 0)
        self.assertEqual(r.calls, ["HT_ticks", "B_ensureTicks", "W_chuyenTiep"])
        self.assertEqual(r.args["B_ensureTicks"]["codes"], ["GiayToDinhKem", "LuuKhoHoSoQuet"])

    def test_chuyen_tiep_ket_iso_chua_tich_thi_dung(self):
        r = _R({"HT_ticks": {"NhapDangKy": True, "KetISO": False}})
        with self.assertRaises(StepError) as cm:
            r.do(_hs(), "C", "Chuyển tiếp → Trả kết quả", 0)
        self.assertEqual(cm.exception.code, "M-KETISO")
        self.assertNotIn("W_chuyenTiep", r.calls)
        self.assertEqual(catalog.action_of("M-KETISO"), "lock_M")

    def test_ma_moi_co_trong_danh_muc(self):
        for c in ("W-KETISO-TICK", "W-GHICHU", "W-PHAPLY"):
            self.assertIn(c, catalog.RUNTIME)


class JsC(unittest.TestCase):
    def test_js_theo_tien_ich(self):
        js = np_lib.JS
        for s in ("async C_donTask(", "async function clickSettle(", "180000", "#btnOpenFormChonFileHoSoQuet",
                  'select[name="loaiHoSoQuet"]', "tai lai danh sach tai khoan", "lien ket 3 khoi", "autoTick"):
            self.assertIn(s, js)
        # Lưu kho: bấm «Cập nhật» đúng 1 chỗ; đã có hồ sơ quét thì không thêm cái thứ hai
        k = js.index("async HT_luuKho(")
        lk = js[k:js.index("\n    async ", k + 20)]
        self.assertEqual(lk.count("click(cap)"), 1)
        self.assertIn("app không thêm hồ sơ quét thứ hai", lk)
        self.assertIn("ensureTicks(['LuuKhoHoSoQuet'], log)", lk)
        i = js.index("async C_donTask(")
        body = js[i:js.index("// ---------- Giấy tờ đính kèm ----------", i)]
        self.assertNotIn("btnLuuDangKyThongTinDangKyx", body)        # không bấm Hoàn tất
        j = js.index("async HT_ketISO(")
        iso = js[j:js.index("async HT_traHoSo(", j)]
        self.assertNotIn("ensureTicks(['KetISO']", iso)              # không tự tích Kết ISO

    def test_soat_doi_khang(self):
        js = np_lib.JS
        self.assertEqual(np_lib.VERSION, 44)
        self.assertIn('const VERSION = 44;', js)
        # chuyển bước: ô bước nhận phải là «(Tiếp theo)», không phải trả về / bước trước (như panel.js)
        i = js.index("const act = q('#cbbActivity', um);")
        self.assertIn(r"/\(tiep theo\)/.test(st) || /tra ve|\(truoc\)/.test(st)", js[i:i + 900])
        # pháp lý: hộp «không thể cập nhật» đi nhánh ghi chú kể cả khi không phải hộp lỗi
        self.assertIn('if (PL_HOAN.test(f)) return await plNothing(j);', js)
        self.assertNotIn('bad && PL_HOAN', js)
        self.assertIn('chưa đóng được cửa sổ', js)
        self.assertIn('trang đang hiện hộp', js)
        # Lưu kho: chờ Cập nhật theo số giấy tờ
        self.assertIn('Math.max(150000, 12000 * a.docs.length)', js)

    def test_luu_kho_cho_theo_so_giay_to(self):
        seen = {}

        class _T(_R):
            def _js(self, step, args=None, timeout=300):
                seen[step] = timeout
                return super()._js(step, args, timeout)
        _T().do(_hs(), "C", "⚠ Lưu kho hồ sơ quét", 0)
        self.assertEqual(seen["HT_luuKho"], 600 + 30 * 3)
        self.assertGreater(seen["HT_luuKho"] * 1000, 150000)


# ---------- engine: ghi chú → cảnh báo của TB; thiếu file không tính cầu dao ----------
# Thư mục riêng của module (như test_status_auto): VBDLIS_AUTO_HOME lúc import có thể là HOME
# của module khác – test_core / test_fix_engine xoá nó ở tearDownModule → mất file mẫu.
HOME = tempfile.mkdtemp(prefix="vbdlis_c_ext_home_")
SAMPLES = os.path.join(HOME, "mau_c_ext")
GOOD, _BAD = tao_file_mau.write_samples(SAMPLES)


def tearDownModule():
    shutil.rmtree(HOME, ignore_errors=True)


class _Fake:
    MODE = "warn"

    def __init__(self, n, settings, run_seed=0):
        self.n = n

    def open(self):
        return "bgi.test"

    def begin_tb(self, h):
        pass

    def do(self, h, stage, step, attempt):
        if self.MODE == "warn" and h.tb == "9101" and not getattr(h, "_warned", False):
            h._warned = True
            return {"note": "ghi chú thử", "warn": "ghi chú thử", "warn_code": "W-PHAPLY"}
        if self.MODE in ("W-THIEUFILE", "W-TOAST-LOI"):
            raise StepError(self.MODE, step)
        return None

    def screenshot(self, path):
        return ""

    def close(self):
        pass


def _run(mode, workers=1):
    ds = excel_io.load(GOOD)
    validator.validate(ds, stage_c=False)
    store = StateStore(GOOD)
    store.forget()
    _Fake.MODE = mode
    ev = queue.Queue()
    eng = Engine(ds, config.Settings(workers=workers), ev, store, runner_cls=_Fake)
    eng.start()
    t0 = time.time()
    while time.time() - t0 < 20:
        try:
            e = ev.get(timeout=0.2)
        except queue.Empty:
            continue
        if e[0] == "done":
            return eng, {h.tb: h for h in ds.hoso}
    raise AssertionError("engine không kết thúc")


class EngineC(unittest.TestCase):
    def setUp(self):
        self._old_home = os.environ.get("VBDLIS_AUTO_HOME")
        os.environ["VBDLIS_AUTO_HOME"] = HOME

    def tearDown(self):
        if self._old_home is None:
            os.environ.pop("VBDLIS_AUTO_HOME", None)
        else:
            os.environ["VBDLIS_AUTO_HOME"] = self._old_home

    def test_ghi_chu_thanh_canh_bao(self):
        eng, res = _run("warn", workers=2)
        iss = [i for i in res["9101"].issues if i.code == "W-PHAPLY"]
        self.assertTrue(iss and iss[0].level == WARN and iss[0].message == "ghi chú thử", res["9101"].issues)
        self.assertEqual(eng.counts["fail"], 0)

    def test_thieu_file_khong_nhay_cau_dao(self):
        eng, _ = _run("W-THIEUFILE")
        self.assertEqual(eng.fails.get(1), 0)
        self.assertEqual(eng.finished, eng.total)
        eng2, _ = _run("W-TOAST-LOI")
        self.assertEqual(eng2.fails.get(1), eng2.total)


if __name__ == "__main__":
    unittest.main()
