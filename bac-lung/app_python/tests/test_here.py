"""Chạy ở màn hình đang mở (như tiện ích): đọc màn hình, nhận TB, chỉ làm đúng bước / tác vụ đang mở (dữ liệu giả)."""
import os
import queue
import shutil
import tempfile
import unittest

from vbdlis_auto import config, engine as E, excel_io, sbn_match, tao_file_mau, validator
from vbdlis_auto.models import ST_CHUYENLD, ST_XONG, HoSo
from vbdlis_auto.state import StateStore

C5 = ["NhapDangKy", "CapNhatDuLieuPhapLy", "GiayToDinhKem", "LuuKhoHoSoQuet", "KetISO"]


def _sc(codes=C5, win="", sel=1, sbn="749812026000123", **kw):
    sc = {"qt": {"tasks": [{"code": c, "name": c, "checked": False} for c in codes], "settled": True},
          "win": win, "rowCount": 5, "selCount": sel,
          "row": {"soBN": sbn, "text": "", "data": {"chu": "NGUYỄN VĂN AN", "thua": "Thửa 35 tờ 18"}} if sel == 1 else None,
          "jc": None, "maDon": ""}
    sc.update(kw)
    return sc


def _ho_so(tb="1", sbn="", ten="Nguyễn Văn An", thua=(("18", "35"),)):
    h = HoSo(tb=tb, row=2, so_bien_nhan=sbn)
    h.chu = [{"ho_ten": ten}]
    h.thua = [{"so_to": a, "so_thua": b} for a, b in thua]
    return h


class PureTest(unittest.TestCase):
    def test_qt_variant(self):
        self.assertEqual(E.qt_variant(C5), "kq")
        self.assertEqual(E.qt_variant(["NhapDangKy", "GiayToDinhKem"]), "cv")
        self.assertEqual(E.qt_variant(["TiepNhan", "GiayToDinhKem"]), "tn")
        self.assertEqual(E.qt_variant(["KetISO", "TraHoSo"]), "tra")
        self.assertEqual(E.qt_variant(["KetISO"]), "la")
        self.assertEqual(E.qt_variant([]), "")

    def test_read_screen_ok(self):
        rs = E.read_screen(_sc(win="KetISO"))
        self.assertEqual((rs["stage"], rs["win"], rs["sbn"], rs["problem"]), ("C", "KetISO", "749812026000123", ""))

    def test_read_screen_loi(self):
        cases = [_sc(jc={"title": "Lỗi", "text": "x"}), dict(_sc(sel=0), qt=None), dict(_sc(sel=2), qt=None),
                 dict(_sc(win="KetISO"), qt=None), dict(_sc(), qt=None, jc={"title": "Hỏi", "text": "x"}),
                 dict(_sc(), qt={"tasks": [{"code": c} for c in C5], "settled": False}),
                 _sc(codes=["XyZ"]), _sc(win="khac"), _sc(sel=2), _sc(sel=0)]
        for sc in cases:
            self.assertTrue(E.read_screen(sc)["problem"], sc)
        # từ v44: Quy trình còn Kết ISO + Trả hồ sơ (sau Thực thi → Trả kết quả) = bước app làm («⚠ Trả hồ sơ»)
        rs = E.read_screen(_sc(codes=["KetISO", "TraHoSo"]))
        self.assertEqual((rs["variant"], rs["stage"], rs["problem"]), ("tra", "C", ""))

    def test_read_screen_trang_cap_nhat_ho_so(self):
        sc = _sc(codes=["TiepNhan"], sel=0, rowCount=0, pageSBN="749812026000777")
        rs = E.read_screen(sc)
        self.assertEqual((rs["stage"], rs["sbn"], rs["problem"]), ("A", "749812026000777", ""))
        sc["rowCount"] = 3                       # có danh sách mà không chọn dòng → không lấy số trên trang
        self.assertTrue(E.read_screen(sc)["problem"])

    def test_here_plan(self):
        h = _ho_so(sbn="1")
        self.assertEqual(E.here_plan(h, "C", "KetISO"), [(E.STEP_HERE, None), ("⚠ Kết ISO", "M-KETISO")])
        self.assertEqual(E.here_plan(h, "C"),
                         [(E.STEP_HERE, None), (E.STEP_DOICHIEU, None)] + E.plan_steps(h, "C")[1:])
        b = [s for s, _ in E.here_plan(h, "B", "NhapDangKy")]
        self.assertEqual(b[1], "Mở Nhập đơn đăng ký – kiểm Mã đơn")
        self.assertTrue(b[-1].startswith("⚠ Lưu đơn"))
        self.assertNotIn("Chuyển tiếp → Lãnh đạo", b)
        self.assertEqual(E.here_plan(h, "B"), [(E.STEP_HERE, None)] + E.plan_steps(h, "B")[1:])
        self.assertEqual([s for s, _ in E.here_plan(h, "A")],
                         [E.STEP_HERE, "Chuyển tiếp → Chuyên viên", "⚠ Thực thi → Chuyên viên"])
        for stage, win in (("B", "GiayToDinhKem"), ("A", "KetISO"), ("C", "TraHoSo"), ("X", "")):
            with self.assertRaises(ValueError):
                E.here_plan(h, stage, win)
        with self.assertRaises(ValueError):
            E.here_plan(_ho_so(), "A")

    def test_tb_for_row(self):
        hs = [_ho_so("1"), _ho_so("2", ten="Trần Thị Bình"), _ho_so("3", sbn="x")]
        row = {"soBN": "555", "text": "", "data": {"chu": "NGUYỄN VĂN AN", "thua": "Thửa 35 tờ 18"}}
        self.assertEqual(sbn_match.tb_for_row(hs, row, {"555": "3"})[0], "3")
        self.assertEqual(sbn_match.tb_for_row(hs, row, {"x": "3"})[0], "1")   # TB 3 đã có số khác
        hs.append(_ho_so("4"))                   # 2 TB cùng tên, cùng thửa → không đoán
        tb, note, scored = sbn_match.tb_for_row(hs, row, {"x": "3"})
        self.assertEqual(tb, "")
        self.assertEqual({t for _, t in scored}, {"1", "4"})


class _Real(E.RealRunner):
    def __init__(self, sc):
        self.n, self.s, self.sc, self.calls = 1, config.Settings(), sc, []

    def _js(self, step, args=None, timeout=300):
        self.calls.append(step)
        return self.sc if step == "SCR_detect" else {}


class RunnerTest(unittest.TestCase):
    def test_mo_tac_vu_dang_mo_chi_bo_1_lan(self):
        r = _Real(_sc(win="KetISO"))
        r.here = {"win": "KetISO"}
        h = _ho_so(sbn="749812026000123")
        r.do(h, "C", E.STEP_HERE, 0)
        r.do(h, "C", "⚠ Kết ISO", 0)
        self.assertEqual(r.calls, ["SCR_detect", "HT_ketISO"])
        r.do(h, "C", "⚠ Kết ISO", 1)            # lần 2 (thử lại) phải mở lại tác vụ
        self.assertEqual(r.calls[-2:], ["HT_openTask", "HT_ketISO"])

    def test_nhap_don_dang_mo_kiem_ma_don(self):
        r = _Real(_sc(codes=["NhapDangKy", "GiayToDinhKem"], win="NhapDangKy", maDon="999"))
        r.here = {"win": "NhapDangKy"}
        h = _ho_so(sbn="749812026000123")
        r.do(h, "B", E.STEP_HERE, 0)
        with self.assertRaises(E.StepError) as cm:
            r.do(h, "B", "Mở Nhập đơn đăng ký – kiểm Mã đơn", 0)
        self.assertEqual(cm.exception.code, "W-MADON")
        r.sc["maDon"] = "749812026000123"
        r.do(h, "B", E.STEP_HERE, 0)
        r.do(h, "B", "Mở Nhập đơn đăng ký – kiểm Mã đơn", 0)
        self.assertNotIn("B_openTask", r.calls)

    def test_man_hinh_doi_thi_dung(self):
        h = _ho_so(sbn="749812026000123")
        for sc, here in ((_sc(win="KetISO", sbn="749812026000999"), {"win": "KetISO"}),   # hồ sơ khác
                         (_sc(win=""), {"win": "KetISO"}),                                  # đã đóng cửa sổ
                         (_sc(codes=["NhapDangKy", "GiayToDinhKem"]), {"win": ""}),          # sang bước khác
                         (_sc(sel=2), {"win": ""})):
            r = _Real(sc)
            r.here = here
            with self.assertRaises(E.StepError) as cm:
                r.do(h, "C", E.STEP_HERE, 0)
            self.assertEqual(cm.exception.code, "W-MANHINH", sc)
            self.assertEqual(r.calls, ["SCR_detect"])


class _Rec(E.DemoRunner):
    seen: list = []

    def begin_tb(self, h):
        self.fault = None

    def do(self, h, stage, step, attempt):
        _Rec.seen.append((stage, step))
        return None


class EngineHereTest(unittest.TestCase):
    def setUp(self):
        self.home = tempfile.mkdtemp(prefix="vbdlis_here_")
        self._old = os.environ.get("VBDLIS_AUTO_HOME")
        os.environ["VBDLIS_AUTO_HOME"] = self.home
        self.xlsx, _ = tao_file_mau.write_samples(os.path.join(self.home, "mau"))
        self.ds = excel_io.load(self.xlsx)
        validator.validate(self.ds)
        self.store = StateStore(self.xlsx)
        self.store.forget()
        self.h = next(h for h in self.ds.hoso if not h.blocked and not h.so_bien_nhan)
        _Rec.seen = []

    def tearDown(self):
        if self._old is None:
            os.environ.pop("VBDLIS_AUTO_HOME", None)
        else:
            os.environ["VBDLIS_AUTO_HOME"] = self._old
        shutil.rmtree(self.home, ignore_errors=True)

    def _run(self, here, dry=False):
        s = config.Settings()
        s.mode, s.dry_run, s.workers, s.demo_toc_do, s.demo_loi_pct = "demo", dry, 3, 0.0, 0
        s.stage_a, s.stage_b, s.stage_c = True, True, False      # cài đặt giai đoạn không ảnh hưởng chạy ở màn hình
        ev = queue.Queue()
        eng = E.Engine(self.ds, s, ev, self.store, runner_cls=_Rec, here={"tb": self.h.tb, **here})
        self.assertEqual(eng.start(), 1)
        workers = set()
        while True:
            k, n, d = ev.get(timeout=60)
            if k == "worker" and d.get("tb"):
                workers.add(n)
            if k == "done":
                return workers

    def test_chi_lam_tac_vu_dang_mo(self):
        self.store.update(self.h.tb, done=ST_CHUYENLD)
        w = self._run({"n": 2, "stage": "C", "win": "KetISO", "sbn": "749812026000123"})
        self.assertEqual(w, {2})
        self.assertEqual(_Rec.seen, [("C", E.STEP_HERE), ("C", "⚠ Kết ISO")])
        self.assertEqual(self.store.get(self.h.tb).get("done"), ST_CHUYENLD)    # 1 tác vụ ≠ xong giai đoạn
        self.assertEqual(self.store.get(self.h.tb).get("so_bien_nhan"), "749812026000123")
        self.assertFalse(self.store.pending_marks(self.h.tb))                 # đã bấm và xác nhận

    def test_ca_giai_doan_bo_tim_ho_so(self):
        self.store.update(self.h.tb, done=ST_CHUYENLD)
        self._run({"n": 1, "stage": "C", "win": "", "sbn": "749812026000123"})
        steps = [s for _, s in _Rec.seen]
        self.assertEqual(steps[0], E.STEP_HERE)
        self.assertNotIn("Tìm hồ sơ thụ lý", steps)
        self.assertIn("⚠ Thực thi → Trả kết quả", steps)
        self.assertEqual(self.store.get(self.h.tb).get("done"), ST_XONG)

    def test_khong_xet_muc_da_xong(self):
        self.store.update(self.h.tb, done=ST_XONG)          # app ghi đã xong nhưng người dùng mở lại bước 2
        self._run({"n": 1, "stage": "B", "win": "NhapDangKy", "sbn": "749812026000123"})
        self.assertTrue(_Rec.seen and _Rec.seen[0] == ("B", E.STEP_HERE))
        self.assertEqual(self.store.get(self.h.tb).get("done"), ST_XONG)

    def test_chay_thu_dung_truoc_nut_dau(self):
        self.store.update(self.h.tb, done=ST_CHUYENLD)
        self._run({"n": 1, "stage": "C", "win": "LuuKhoHoSoQuet", "sbn": "749812026000123"}, dry=True)
        self.assertEqual(_Rec.seen, [("C", E.STEP_HERE)])


class ReviewFixTest(unittest.TestCase):
    def test_nhap_dang_ky_da_tich_khong_nhap_lai(self):
        h = _ho_so(sbn="1")
        self.assertEqual([s for s, _ in E.here_plan(h, "B", "", ["NhapDangKy"])],
                         [E.STEP_HERE, "Chuyển tiếp → Lãnh đạo", "⚠ Thực thi → Lãnh đạo"])
        with self.assertRaises(ValueError):
            E.here_plan(h, "B", "NhapDangKy", ["NhapDangKy"])

    def test_check_here_b_da_tich_thi_dung(self):
        sc = _sc(codes=["NhapDangKy", "GiayToDinhKem"])
        sc["qt"]["tasks"][0]["checked"] = True
        r = _Real(sc)
        r.here = {"win": "", "nd_ticked": False}
        with self.assertRaises(E.StepError) as cm:
            r.do(_ho_so(sbn="749812026000123"), "B", E.STEP_HERE, 0)
        self.assertEqual(cm.exception.code, "W-MANHINH")
        r.here = {"win": "", "nd_ticked": True}          # kế hoạch đã bỏ Nhập đơn → chỉ chuyển
        r.do(_ho_so(sbn="749812026000123"), "B", E.STEP_HERE, 0)

    def test_trang_khong_ho_ten_khong_nhan_tb_dang_chon(self):
        import types
        from vbdlis_auto import ui
        fake = types.SimpleNamespace(ds=types.SimpleNamespace(hoso=[_ho_so("1"), _ho_so("2", ten="Trần Thị Bình")]),
                                     store=None)
        rs = E.read_screen(_sc(codes=["TiepNhan"], sel=0, rowCount=0, pageSBN="749812026000777"))
        tb, why = ui.App._here_tb(fake, rs, ["2"])
        self.assertEqual(tb, "")
        self.assertTrue(why)
        fake.ds.hoso[1].so_bien_nhan = "749812026000777"   # số đã gắn TB 2 → nhận được
        self.assertEqual(ui.App._here_tb(fake, rs, ["2"]), ("2", ""))

    def test_doc_man_hinh_khong_bam_hop_trung(self):
        from vbdlis_auto import np_lib
        self.assertIn("const NODUP = step === 'SCR_detect' || step === 'CAP_after';", np_lib.JS)   # v45: + sau captcha
        self.assertEqual(np_lib.JS.count("if (!NODUP) { const d = await dupSoBN("), 2)
        self.assertIn("if (!NODUP && !/^TRÙNG:/", np_lib.JS)
        self.assertIn("if (t2 && JSON.stringify(t1) === JSON.stringify(t2))", np_lib.JS)


class _DsReal(E.RealRunner):
    """Giả trang: danh sách (ds) → bấm Xử lý hồ sơ → Quy trình 5 tác vụ (kq) → mở Nhập đăng ký."""

    def __init__(self, chu=None, tree=None, ticked=False, sbn="749812026000123"):
        self.n, self.s, self.calls = 1, config.Settings(), []
        self.sc = dict(_sc(sbn=sbn), qt=None)
        self.chu, self.tree, self.ticked = chu or {}, tree or {"problems": [], "count": 1}, ticked

    def _docs_giay_to(self, h):
        return []

    def _check_files(self, h):           # từ v44 kiểm file Lưu kho trước khi bấm «Xử lý hồ sơ» – ở đây coi như đủ
        return []

    def _js(self, step, args=None, timeout=300):
        self.calls.append(step)
        if step == "SCR_detect":
            return self.sc
        if step == "L_openWorkflow":
            self.sc = _sc(sbn=self.sc["row"]["soBN"])
            self.sc["qt"]["tasks"][0]["checked"] = self.ticked
        elif step == "B_openTask":
            self.sc = dict(self.sc, win="NhapDangKy", maDon=args["soBN"])
        elif step == "B_checkChu":
            return self.chu
        elif step == "B_checkTree":
            return self.tree
        elif step == "QT_ticked":
            return {"found": True, "checked": self.ticked}
        return {}


class DsTest(unittest.TestCase):
    def test_read_screen_chi_chon_dong(self):
        rs = E.read_screen(dict(_sc(), qt=None))
        self.assertEqual((rs["variant"], rs["stage"], rs["win"], rs["sbn"], rs["problem"]),
                         ("ds", "C", "", "749812026000123", ""))

    def test_bam_xu_ly_ho_so_roi_doi_chieu_khop(self):
        r = _DsReal()
        r.here = {"win": "", "nd_ticked": False, "ds": True}
        h = _ho_so(sbn="749812026000123")
        r.do(h, "C", E.STEP_HERE, 0)
        self.assertEqual(r.calls, ["SCR_detect", "L_openWorkflow", "SCR_detect"])
        res = r.do(h, "C", E.STEP_DOICHIEU, 0)
        self.assertIn("khớp", res["note"])
        self.assertIn("B_openTask", r.calls)
        # từ v44 không «Lưu lại Nhập đơn»: đối chiếu (chỉ xem) xong luôn đóng cửa sổ Nhập đăng ký
        self.assertEqual(r.calls[-1], "W_closeRemote")
        self.assertEqual(r.here["win"], "")
        n = len(r.calls)
        r.do(h, "C", "⚠ Cập nhật dữ liệu pháp lý", 0)     # tác vụ kế tiếp tự mở (không dùng cửa sổ Nhập đơn)
        self.assertEqual(r.calls[n:], ["HT_openTask", "HT_phapLy"])

    def test_doi_chieu_lech_thi_dung(self):
        h = _ho_so(sbn="749812026000123", thua=(("18", "35"), ("18", "82")))
        for chu, tree in (({}, {"problems": [], "count": 1}),
                          ({"problems": ["thiếu NGUYỄN VĂN AN (001)"]}, {"problems": [], "count": 2}),
                          ({}, {"problems": ["thiếu thửa 82 tờ 18"], "count": 2}),
                          ({}, {"problems": ["trùng thửa 35 tờ 18"], "count": 2})):
            r = _DsReal(chu=chu, tree=tree)
            r.here = {"win": "", "ds": True}
            r.do(h, "C", E.STEP_HERE, 0)
            with self.assertRaises(E.StepError) as cm:
                r.do(h, "C", E.STEP_DOICHIEU, 0)
            self.assertEqual(cm.exception.code, "W-DOICHIEU", (chu, tree))
            self.assertFalse([c for c in r.calls if c.startswith(("NB_", "HT_", "W_chuyen", "QT_"))])

    def test_doi_chieu_chi_canh_bao_dien_tich(self):
        r = _DsReal(tree={"problems": ["thửa 35 tờ 18: diện tích 100 ≠ 120"], "count": 1},
                    chu={"problems": ["NGUYỄN VĂN AN: năm sinh khác"], "nameWarn": []})
        r.here = {"win": "", "ds": True}
        h = _ho_so(sbn="749812026000123")
        r.do(h, "C", E.STEP_HERE, 0)
        res = r.do(h, "C", E.STEP_DOICHIEU, 0)
        self.assertIn("lưu ý", res["note"])

    def test_nhap_dang_ky_da_tich_thi_dong(self):
        r = _DsReal(ticked=True)
        r.here = {"win": "", "ds": True}
        h = _ho_so(sbn="749812026000123")
        r.do(h, "C", E.STEP_HERE, 0)
        r.do(h, "C", E.STEP_DOICHIEU, 0)
        self.assertEqual(r.calls[-1], "W_closeRemote")
        self.assertEqual(r.here["win"], "")

    def test_dong_khac_so_bien_nhan_thi_dung(self):
        r = _DsReal(sbn="749812026000999")
        r.here = {"win": "", "ds": True}
        with self.assertRaises(E.StepError) as cm:
            r.do(_ho_so(sbn="749812026000123"), "C", E.STEP_HERE, 0)
        self.assertEqual(cm.exception.code, "W-MANHINH")
        self.assertNotIn("L_openWorkflow", r.calls)

    def test_js_co_dong_cua_so(self):
        from vbdlis_auto import np_lib
        self.assertIn("async W_closeRemote(a, log)", np_lib.JS)
        self.assertIn(f"const VERSION = {np_lib.VERSION};", np_lib.JS)


if __name__ == "__main__":
    unittest.main()
