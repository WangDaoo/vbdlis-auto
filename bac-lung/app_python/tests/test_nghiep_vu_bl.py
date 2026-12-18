"""Nghiệp vụ Bắc Lũng từ v44 (= Việt Yên, Lưu kho nhiều Thông báo) – DESIGN §2–§4.

Tổ hợp giai đoạn (chỉ Tiếp nhận / chỉ Nhập đơn / chỉ Hoàn tất), A→B→C nhiều lượt không làm lại, Mô phỏng chạy hết,
Lưu kho hồ sơ quét + CAPTCHA qua _js thật (driver giả – không mở trang nào), chạy tiếp sau Thực thi, màn hình đang
mở «tra». Dữ liệu giả (DESIGN §0.3): NGUYỄN VĂN MẪU / [người A], CCCD 0000900000xx, SBN 7498120260xxxxx.
"""
import contextlib
import copy
import io
import os
import queue
import shutil
import tempfile
import time
import unicodedata
import unittest

from vbdlis_auto import catalog, config, np_lib, parsing
from vbdlis_auto.engine import (STEP_HERE, STEP_MO_LAI_TRA, STEP_THUCTHI_KQ, STEP_TRA, DemoRunner, Engine,
                                RealRunner, StepError, here_plan, plan_steps, qt_variant, read_screen, scan_docs)
from vbdlis_auto.models import ST_CHUA, ST_CHUYENLD, ST_KIEMTAY, ST_LOI, ST_TIEPNHAN, ST_XONG, Dataset, HoSo
from vbdlis_auto.state import StateStore

HOME = tempfile.mkdtemp(prefix="vbdlis_nv_bl_home_")
SRC = os.path.join(HOME, "nv_bl.xlsx")
BASE = "http://vbdlis.test/"
XLCV = BASE + "dc/Home/XuLyCongViec"
SBN = "749812026000101"
LK = "⚠ Lưu kho hồ sơ quét"
CAP_SAU = "CAPTCHA: sau khi bấm «Cập nhật» trang hiện CAPTCHA – giải rồi bấm Tiếp tục"
CAP_FILE = "CAPTCHA: trang hiện CAPTCHA khi chọn file"
CAP_HOI = 'CAPTCHA: trang đang hỏi "Xác thực" – bạn xác nhận / giải rồi bấm Tiếp tục'   # hộp mở sẵn trước lần gọi JS


def tearDownModule():
    shutil.rmtree(HOME, ignore_errors=True)


class _Drv:
    """Driver giả: trả kết quả theo kịch bản từng bước JS; ghi lại bước, args (bỏ __delay), timeout, url đã mở.
    Kịch bản: dict / chuỗi (= lỗi JS) / hàm (args, driver) / danh sách (lấy lần lượt, phần tử cuối dùng mãi)."""

    def __init__(self, script):
        self.script = {k: (list(v) if isinstance(v, list) else v) for k, v in script.items()}
        self.calls, self.timeouts, self.urls = [], [], []
        self.current_url = BASE + "dc/CapNhatHoSo?id=1"
        self.sess = None
        self._t = None

    def execute_script(self, js, *a):
        return np_lib.VERSION if "readyState" in js else None

    def set_script_timeout(self, t):
        self._t = t

    def execute_async_script(self, js, step, args):
        a = {k: v for k, v in dict(args).items() if k != "__delay"}
        self.calls.append((step, a))
        self.timeouts.append((step, self._t))
        r = self.script.get(step, {})
        if isinstance(r, list):
            r = r.pop(0) if len(r) > 1 else r[0]
        if callable(r):
            r = r(a, self)
        if isinstance(r, str):
            return {"ok": False, "error": r, "log": []}
        return {"ok": True, "data": copy.deepcopy(r), "log": []}

    def get(self, url):
        self.urls.append(url)

    def steps(self):
        return [s for s, _ in self.calls]

    def args(self, step):
        return [a for s, a in self.calls if s == step]


class _Sess:
    def __init__(self, drv, ai_ok=False):
        self.driver, self.cap, self.ai, self.ai_ok = drv, False, 0, ai_ok
        drv.sess = self

    def attach(self):
        pass

    def check_login(self):
        return True, "<tk-chuyen-vien>"

    def hide(self):
        pass

    def has_captcha(self):
        return self.cap

    def solve_captcha(self):
        self.ai += 1
        if self.ai_ok:
            self.cap = False
        return self.ai_ok

    def bring_to_front(self):
        pass

    def screenshot(self, path):
        return False

    def detach(self):
        pass


class _Real(RealRunner):
    """RealRunner thật (mọi bước, _js, _luu_kho…) trên driver giả – không gắn Chrome."""
    SCRIPT, AI_OK, INST = {}, False, []

    def __init__(self, n, settings, run_seed=0):
        self.n, self.s = n, settings
        self.sess = _Sess(_Drv(self.SCRIPT), ai_ok=self.AI_OK)
        _Real.INST.append(self)


class _Demo(DemoRunner):
    FAULT, STEPS = None, []

    def begin_tb(self, h):
        self.fault = self.FAULT

    def do(self, h, stage, step, attempt):
        _Demo.STEPS.append((stage, step))
        return super().do(h, stage, step, attempt)


def _s(stages="C", **kw):
    s = config.Settings(mode="real", dry_run=False, workers=1, base_url=BASE, tk_chuyen_vien="<tk-chuyen-vien>",
                        tk_lanh_dao="<tk-lanh-dao>", tre_thao_tac_ms=0, stage_a="A" in stages,
                        stage_b="B" in stages, stage_c="C" in stages)
    for k, v in kw.items():
        setattr(s, k, v)
    return s


def _sd(**kw):
    return _s("ABC", mode="demo", demo_loi_pct=0, demo_toc_do=0, **kw)


def _ho_so(tb="9101", sbn=SBN, thua=("35", "82"), tbt=True, tbxn=False, gt=True, chu2=False):
    d = tempfile.mkdtemp(prefix="hs_", dir=HOME)
    h = HoSo(tb=tb, row=2, so_bien_nhan=sbn)
    h.chu = [{"ho_ten": "NGUYỄN VĂN MẪU", "nam_sinh": "1970", "gioi_tinh": "Nam", "so_giay_to": "000090000001",
              "dia_chi": "Thôn Mẫu"}]
    if chu2:
        h.chu.append({"ho_ten": "[người A]", "nam_sinh": "1972", "gioi_tinh": "Nữ", "so_giay_to": "000090000002",
                      "dia_chi": "Thôn Mẫu"})
    h.thua = [{"so_to": "18", "so_thua": t, "dien_tich": "100", "mdsd": "LUC"} for t in thua]
    files = [("DDK", "DDK_signed.pdf", {})] + ([("GT", "GT_signed.pdf", {})] if gt else [])
    if tbt:
        files += [("TBT", f"TBT 18_{t}_signed.pdf", {"to": "18", "thua": t}) for t in thua]
    if tbxn:
        files.append(("TBXN", "TBXN_signed.pdf", {}))
    for kind, name, extra in files:
        p = os.path.join(d, name)
        with open(p, "wb") as f:
            f.write(b"%PDF-1.4\n")
        h.files.append({"kind": kind, "path": p, "signed": True, **extra})
    return h


def _codes(h):
    return [i.code for i in h.issues]


def _cho_tra(r):
    """Bộ chờ CAPTCHA giả của runner: ghi lại ngữ cảnh, trả True (= đã qua CAPTCHA)."""
    waits = []
    r._wait_captcha = lambda detail="": (waits.append(detail), True)[1]
    return waits


C_SCRIPT = {"L_search": {"found": True}, "QT_ticked": {"found": True, "checked": False},
            "HT_lkOpen": {"opened": True, "rows": 0},
            "HT_lkFile": lambda a, d: {"uploaded": True, "ten": a["ten"]},
            "HT_lkSave": {"saved": True}, "HT_ketISO": {"autoTick": True},
            "HT_ticks": {"NhapDangKy": False, "GiayToDinhKem": False, "CapNhatDuLieuPhapLy": True,
                         "LuuKhoHoSoQuet": True, "KetISO": True},
            "SCR_detect": {"win": ""}}
LK_SCRIPT = {"HT_lkOpen": {"opened": True, "rows": 0},
             "HT_lkFile": lambda a, d: {"uploaded": True, "ten": a["ten"]},
             "HT_lkSave": {"saved": True}}
AB_SCRIPT = {"A_readSBN": {"soBN": SBN},
             "B_soThuTu": lambda a, d: {"found": True, "value": "", "btn": True} if a.get("read") else {"value": "7"},
             "B_addCoOwner": lambda a, d: {"skipped": a["cccd"] == "000090000002"},   # chủ 2 đã có trong cây
             "L_search": {"found": True}}
A_STEPS = ["A_quyTrinhBL", "A_addThua", "A_checkThua", "A_taiSanAddr", "A_nguoiNopBL", "A_save", "A_readSBN",
           "A_openWorkflow", "B_ensureTicks", "W_chuyenTiep", "W_execute"]
B_STEPS_1 = ["L_search", "L_openWorkflow", "B_openTask", "B_soThuTu", "B_soThuTu", "B_donInfo", "B_addCoOwner",
             "B_saveCoOwner", "B_addParcel", "B_addParcel", "B_checkTree", "B_checkChu", "B_finishDK", "B_finishDK",
             "B_ensureTicks", "W_chuyenTiep", "W_execute"]
B_STEPS_2 = B_STEPS_1[:8] + ["B_addCoOwner"] + B_STEPS_1[8:]     # chủ 2 đã có trong cây → không lưu lại
C_STEPS = ["L_search", "L_openWorkflow", "QT_ticked", "HT_openTask", "HT_phapLy", "QT_ticked", "HT_openTask",
           "HT_lkOpen", "HT_lkFile", "HT_lkFile", "HT_lkFile", "HT_lkSave", "QT_ticked", "HT_openTask", "HT_ketISO",
           "HT_ticks", "B_ensureTicks", "W_chuyenTiep", "W_execute", "L_search", "L_openWorkflow", "HT_openTask",
           "HT_traHoSo"]
TRA_STEPS = ["L_search", "L_openWorkflow", "HT_openTask", "HT_traHoSo"]
SCR_TRA = {"qt": {"settled": True, "tasks": [{"code": "KetISO", "checked": True},
                                             {"code": "TraHoSo", "checked": False}]},
           "win": "", "selCount": 1, "row": {"soBN": SBN}, "rowCount": 1, "maDon": ""}
XN_ABC = ["⚠ Lưu hồ sơ", "⚠ Thực thi → Chuyên viên", "⚠ Lấy Số thứ tự hồ sơ", "⚠ Lưu đơn – Hoàn tất",
          "⚠ Thực thi → Lãnh đạo", "⚠ Cập nhật dữ liệu pháp lý", LK, "⚠ Kết ISO", STEP_THUCTHI_KQ, STEP_TRA]


class _Base(unittest.TestCase):
    def setUp(self):
        self._old_home = os.environ.get("VBDLIS_AUTO_HOME")
        os.environ["VBDLIS_AUTO_HOME"] = HOME
        self.store = StateStore(SRC)
        self.store.forget()
        _Real.SCRIPT, _Real.AI_OK, _Real.INST = {}, False, []
        _Demo.FAULT, _Demo.STEPS = None, []

    def tearDown(self):
        if self._old_home is None:
            os.environ.pop("VBDLIS_AUTO_HOME", None)
        else:
            os.environ["VBDLIS_AUTO_HOME"] = self._old_home

    def drv(self, i=-1):
        return _Real.INST[i].sess.driver

    def chay(self, hoso, s, runner_cls=None, here=None, stop_khi_cho=False):
        """Chạy Engine tới «done». stop_khi_cho: bấm Dừng ngay khi có luồng chờ người dùng giải CAPTCHA."""
        ds = Dataset(path=SRC, hoso=list(hoso))
        ev = queue.Queue()
        eng = Engine(ds, s, ev, self.store, runner_cls=runner_cls or _Real, here=here)
        eng.captcha_poll = 0.02
        logs, stopped = [], False
        with contextlib.redirect_stdout(io.StringIO()):      # «Vui lòng giải CAPTCHA» in ra console
            eng.start()
            t0 = time.time()
            while time.time() - t0 < 20:
                if stop_khi_cho and not stopped and eng.waiting_captcha():
                    eng.stop()
                    stopped = True
                try:
                    e = ev.get(timeout=0.05)
                except queue.Empty:
                    continue
                if e[0] == "log":
                    logs.append(e[2])
                elif e[0] == "done":
                    return eng, logs
        eng.stop()
        self.fail("engine không kết thúc")


class GiaiDoanTest(_Base):
    """Tổ hợp giai đoạn (DESIGN §2): chỉ B – TB chưa có SBN bỏ qua, không tạo hồ sơ; chỉ C – chỉ làm TB ◐."""

    def test_chi_tiep_nhan(self):
        _Real.SCRIPT = dict(AB_SCRIPT)
        h1 = _ho_so("9101", sbn="")
        h2 = _ho_so("9102", sbn="749812026000102")      # Excel đã có Số biên nhận → không tạo hồ sơ mới
        h3 = _ho_so("9103", sbn="")
        self.store.update("9103", done=ST_TIEPNHAN, so_bien_nhan="749812026000103")   # đã tiếp nhận → không chạy
        eng, _ = self.chay([h1, h2, h3], _s("A"))
        self.assertEqual(eng.total, 2)
        d = self.drv()
        self.assertEqual(d.steps(), A_STEPS)              # chỉ TB 9101 gọi trang
        self.assertEqual(d.urls, [BASE + "dc/TiepNhanHoSo"])
        self.assertEqual((h1.status, h2.status, h3.status), (ST_TIEPNHAN, ST_TIEPNHAN, ST_CHUA))
        self.assertEqual(self.store.get("9101").get("so_bien_nhan"), SBN)
        self.assertEqual(self.store.get("9102").get("done"), ST_TIEPNHAN)
        self.assertEqual(self.store.mark_names("9101", "xacnhan"), ["⚠ Lưu hồ sơ", "⚠ Thực thi → Chuyên viên"])
        self.assertEqual(eng.counts["ok"], 2)

    def test_chi_nhap_don(self):
        # chỉ B: TB chưa có Số biên nhận → bỏ qua với lý do rõ, KHÔNG tạo hồ sơ (không gọi trang); có số → làm đủ
        _Real.SCRIPT = dict(AB_SCRIPT)
        h1 = _ho_so("9101", sbn="")                       # chưa qua Tiếp nhận, chưa có số
        h2 = _ho_so("9102", sbn="")                       # ○ nhưng không có số (tiến độ cũ)
        h3 = _ho_so("9103", sbn="749812026000103")        # có số trong Excel nhưng chưa đặt Trạng thái
        h4 = _ho_so("9104", sbn="")                       # ○ + số app đọc sau Lưu hồ sơ
        h5 = _ho_so("9105", sbn="749812026000105")        # ◐ đã chuyển Lãnh đạo → không chạy lại
        self.store.update("9102", done=ST_TIEPNHAN)
        self.store.update("9104", done=ST_TIEPNHAN, so_bien_nhan="749812026000104")
        self.store.update("9105", done=ST_CHUYENLD)
        eng, logs = self.chay([h1, h2, h3, h4, h5], _s("B"))
        self.assertEqual(eng.total, 4)
        self.assertEqual(len(_Real.INST), 1)
        d = self.drv()
        self.assertEqual(d.steps(), B_STEPS_1)            # chỉ TB 9104
        self.assertEqual(d.urls, [XLCV])
        self.assertEqual(d.args("L_search"), [{"soBN": "749812026000104"}])
        self.assertEqual(d.args("W_chuyenTiep"), [{"username": "<tk-lanh-dao>", "expectActivity": "Lãnh đạo"}])
        self.assertEqual(d.args("B_ensureTicks"), [{"codes": ["NhapDangKy", "GiayToDinhKem"]}])
        self.assertEqual((h1.status, h2.status, h3.status, h4.status),
                         (ST_CHUA, ST_TIEPNHAN, ST_CHUA, ST_CHUYENLD))
        self.assertIn("W-SBN-THIEU", _codes(h1))
        self.assertIn("W-SBN-THIEU", _codes(h2))
        self.assertIn("W-THIEUBUOC", _codes(h3))
        self.assertTrue(any("TB 9101" in x and "không tạo hồ sơ mới" in x for x in logs), logs)
        self.assertEqual((eng.counts["ok"], eng.counts.get("skip", 0), eng.counts["fail"], eng.counts["lock"]),
                         (1, 3, 0, 0))
        self.assertEqual(self.store.get("9104").get("done"), ST_CHUYENLD)
        self.assertEqual(self.store.get("9101").get("done", ""), "")
        for tb in ("9101", "9102", "9103", "9104"):
            self.assertEqual(self.store.pending_marks(tb), [], tb)

    def test_chi_hoan_tat(self):
        _Real.SCRIPT = dict(C_SCRIPT)
        h1 = _ho_so("9101", sbn="")                       # chưa qua Tiếp nhận
        h2 = _ho_so("9102", sbn="")                       # ○ – chưa Nhập đơn
        h3 = _ho_so("9103", sbn="749812026000103")        # ◐ → 5 tác vụ + Trả hồ sơ
        h4 = _ho_so("9104", sbn="749812026000104")        # ✓ → không chạy lại
        self.store.update("9102", done=ST_TIEPNHAN)
        self.store.update("9103", done=ST_CHUYENLD)
        self.store.update("9104", done=ST_XONG)
        s = _s("C")
        eng, _ = self.chay([h1, h2, h3, h4], s)
        self.assertEqual(eng.total, 3)
        d = self.drv()
        self.assertEqual(d.steps(), C_STEPS)
        self.assertEqual([a["code"] for a in d.args("HT_openTask")],
                         ["CapNhatDuLieuPhapLy", "LuuKhoHoSoQuet", "KetISO", "TraHoSo"])
        self.assertEqual([a["waitCode"] for a in d.args("L_openWorkflow")], ["CapNhatDuLieuPhapLy", "TraHoSo"])
        self.assertEqual(d.args("W_chuyenTiep"), [{"username": "<tk-chuyen-vien>", "expectActivity": "Trả kết quả"}])
        self.assertEqual(d.args("B_ensureTicks"), [{"codes": ["NhapDangKy", "GiayToDinhKem"]}])
        # Lưu kho: Đơn đăng ký + Thông báo từng thửa (bản ký số), KHÔNG đẩy Giấy tờ
        self.assertEqual([(a["ten"], a["fileName"], a["loai"]) for a in d.args("HT_lkFile")],
                         [("Đơn đăng ký", "DDK_signed.pdf", s.loai_hsq_don),
                          ("TBT 18_35", "TBT 18_35_signed.pdf", s.loai_hsq_thong_bao),
                          ("TBT 18_82", "TBT 18_82_signed.pdf", s.loai_hsq_thong_bao)])
        self.assertEqual(dict(d.timeouts)["HT_traHoSo"], 360)
        self.assertEqual(d.urls, [XLCV, XLCV])
        self.assertEqual(self.store.mark_names("9103", "xacnhan"),
                         ["⚠ Cập nhật dữ liệu pháp lý", LK, "⚠ Kết ISO", STEP_THUCTHI_KQ, STEP_TRA])
        self.assertEqual((h1.status, h2.status, h3.status), (ST_CHUA, ST_TIEPNHAN, ST_XONG))
        self.assertIn("W-THIEUBUOC", _codes(h1))
        self.assertIn("W-THIEUBUOC", _codes(h2))
        self.assertEqual(self.store.get("9103").get("done"), ST_XONG)
        self.assertEqual((eng.counts["ok"], eng.counts.get("skip", 0)), (1, 2))

    def test_chi_hoan_tat_chua_co_so_bien_nhan(self):
        # ◐ mà không có Số biên nhận: dò «Xử lý công việc» (chỉ đọc) – không chắc → bỏ qua, không bấm gì
        _Real.SCRIPT = {"L_rows": {"rows": [], "total": 0}}
        h = _ho_so("9101", sbn="")
        self.store.update("9101", done=ST_CHUYENLD)
        eng, _ = self.chay([h], _s("C"))
        d = self.drv()
        self.assertEqual(d.steps(), ["L_rows"])
        self.assertEqual(d.urls, [XLCV])
        self.assertEqual(h.status, ST_CHUYENLD)
        self.assertIn("W-SBN-THIEU", _codes(h))
        self.assertEqual(eng.counts.get("skip", 0), 1)

    def test_a_b_c_ba_luot_khong_lam_lai(self):
        _Real.SCRIPT = {**C_SCRIPT, **AB_SCRIPT}
        s = _s("ABC")
        # lượt 1: Tiếp nhận + Nhập đơn → chuyển Lãnh đạo, dừng ở ◐ (chờ ký)
        h = _ho_so("9101", sbn="", chu2=True)
        eng, logs = self.chay([h], s)
        d = self.drv()
        self.assertEqual(d.steps(), A_STEPS + B_STEPS_2)
        self.assertEqual(h.status, ST_CHUYENLD)
        self.assertEqual(self.store.get("9101").get("so_bien_nhan"), SBN)
        self.assertEqual(d.urls, [BASE + "dc/TiepNhanHoSo", XLCV])
        self.assertEqual(d.args("B_ensureTicks"), [{"codes": ["TiepNhan"]}, {"codes": ["NhapDangKy", "GiayToDinhKem"]}])
        self.assertEqual(d.args("W_chuyenTiep"), [{"username": "<tk-chuyen-vien>", "expectActivity": "Chuyên viên"},
                                                  {"username": "<tk-lanh-dao>", "expectActivity": "Lãnh đạo"}])
        self.assertEqual(d.args("A_addThua"), [{"thua": "35", "to": "18", "dienTich": "100", "diaChi": "Thôn Mẫu"}])
        self.assertEqual(d.args("A_nguoiNopBL"),
                         [{"hoTen": "NGUYỄN VĂN MẪU", "giayChungMinh": "000090000001", "diaChi": "Thôn Mẫu"}])
        self.assertTrue(any("chờ ký, lượt chạy sau làm 5 tác vụ" in x for x in logs), logs)
        # lượt 2: không làm lại Tiếp nhận / Nhập đơn → chỉ 5 tác vụ + Trả hồ sơ (số biên nhận lấy từ tiến độ)
        h = _ho_so("9101", sbn="", chu2=True)
        self.chay([h], s)
        self.assertEqual(self.drv().steps(), C_STEPS)
        self.assertEqual(self.drv().args("L_search"), [{"soBN": SBN}, {"soBN": SBN}])
        self.assertEqual(h.status, ST_XONG)
        # lượt 3: đã xong → không chạy, không gắn Chrome
        eng, _ = self.chay([_ho_so("9101", sbn="", chu2=True)], s)
        self.assertEqual(eng.total, 0)
        self.assertEqual(len(_Real.INST), 2)

    def test_ket_iso_tay_roi_chay_lai(self):
        self.store.update("9101", done=ST_CHUYENLD)
        _Real.SCRIPT = dict(C_SCRIPT)
        s = _s("C", tu_ket_iso=False)
        h = _ho_so()
        eng, _ = self.chay([h], s)
        self.assertEqual(self.drv().steps(), C_STEPS[:13])   # dừng TRƯỚC khi mở Kết ISO
        self.assertEqual(h.status, ST_CHUYENLD)
        self.assertIn("W-KETISO-TAY", _codes(h))
        self.assertEqual(self.store.pending_marks("9101"), [])
        self.assertEqual(eng.counts.get("skip", 0), 1)
        self.assertEqual(self.store.mark_names("9101", "xacnhan"), ["⚠ Cập nhật dữ liệu pháp lý", LK])
        # người dùng Kết ISO tay → 3 ô «Đã xử lý» đã tích → lượt sau bỏ qua cả 3, chỉ Chuyển tiếp + Trả hồ sơ
        _Real.SCRIPT = {**C_SCRIPT, "QT_ticked": {"found": True, "checked": True}}
        h = _ho_so()
        eng, logs = self.chay([h], s)
        self.assertEqual(self.drv().steps(), ["L_search", "L_openWorkflow", "QT_ticked", "QT_ticked", "QT_ticked",
                                              "HT_ticks", "B_ensureTicks", "W_chuyenTiep", "W_execute"] + TRA_STEPS)
        self.assertEqual(h.status, ST_XONG)
        self.assertEqual(sum("đã làm trước đó – bỏ qua" in x for x in logs), 3)


class MoPhongTest(_Base):
    """Mô phỏng (DESIGN §4.5): chạy hết A→B→C tới ✓ Xong; lỗi giả theo bảng FAULTS."""

    def test_chay_het_a_b_c(self):
        h = _ho_so("9101", sbn="")
        eng, _ = self.chay([h], _sd(), runner_cls=DemoRunner)
        self.assertEqual(h.status, ST_XONG)
        self.assertEqual(h.so_bien_nhan, "749812026009101")
        self.assertEqual(self.store.get("9101").get("so_bien_nhan"), "749812026009101")
        self.assertEqual(self.store.mark_names("9101", "xacnhan"), XN_ABC)
        self.assertEqual(self.store.pending_marks("9101"), [])
        self.assertEqual(eng.counts["ok"], 1)

    def test_buoc_cuoi_la_tra_ho_so(self):
        h = _ho_so("9101", sbn="")
        self.chay([h], _sd(), runner_cls=_Demo)
        self.assertEqual(_Demo.STEPS[0], ("A", "Mở Tiếp nhận hồ sơ"))
        self.assertEqual(_Demo.STEPS[-1], ("C", STEP_TRA))
        self.assertEqual(h.status, ST_XONG)

    def test_k_timeout_luu_kho_thu_lai(self):
        _Demo.FAULT = ("K-TIMEOUT", "C", "⚠ Lưu kho")
        h = _ho_so("9101", sbn="")
        eng, logs = self.chay([h], _sd(), runner_cls=_Demo)
        self.assertEqual(h.status, ST_XONG)
        done = self.store.get("9101").get("marks_done") or []
        self.assertTrue(any(m.startswith(f"boqua:{LK}:K-TIMEOUT@") for m in done), done)
        self.assertTrue(any("K-TIMEOUT – thử lại lần 1" in x for x in logs), logs)
        self.assertEqual(self.store.pending_marks("9101"), [])
        self.assertEqual(eng.counts["lock"], 0)

    def test_thua_ton_tai_chi_canh_bao(self):
        _Demo.FAULT = ("W-THUA-TONTAI", "A", "Thêm thửa")
        h = _ho_so("9101", sbn="")
        self.chay([h], _sd(), runner_cls=_Demo)
        self.assertEqual(h.status, ST_XONG)
        self.assertEqual([(i.code, i.where) for i in h.issues if i.code == "W-THUA-TONTAI"],
                         [("W-THUA-TONTAI", "Thêm thửa 18.35")])

    def test_tra_ho_so_khoa_roi_chay_tiep(self):
        _Demo.FAULT = ("M-TRAHOSO", "C", "⚠ Trả hồ sơ")
        h = _ho_so("9101", sbn="")
        eng, _ = self.chay([h], _sd(), runner_cls=_Demo)
        self.assertEqual(h.status, ST_KIEMTAY)
        self.assertEqual(self.store.pending_marks("9101"), [STEP_TRA])
        self.assertEqual(eng.counts["lock"], 1)
        self.assertTrue(eng._sau_thuc_thi(h))
        self.assertEqual(self.store.get("9101").get("done"), ST_CHUYENLD)
        # người dùng kiểm trên VBDLIS: chưa trả → «Đã kiểm», chạy lại chỉ còn mở lại + Trả hồ sơ
        self.assertEqual(self.store.resolve_marks("9101", "đã kiểm"), [STEP_TRA])
        _Demo.FAULT, _Demo.STEPS = None, []
        h = _ho_so("9101", sbn="")
        eng, logs = self.chay([h], _sd(), runner_cls=_Demo)
        self.assertEqual(_Demo.STEPS, [("C", STEP_MO_LAI_TRA), ("C", STEP_TRA)])
        self.assertEqual(h.status, ST_XONG)
        self.assertTrue(any("chỉ còn Trả hồ sơ" in x for x in logs), logs)

    def test_ket_iso_tay_dung_truoc_khi_bam(self):
        h = _ho_so("9101", sbn="")
        eng, _ = self.chay([h], _sd(tu_ket_iso=False), runner_cls=_Demo)
        self.assertEqual(h.status, ST_CHUYENLD)
        self.assertIn("W-KETISO-TAY", _codes(h))
        self.assertEqual(self.store.pending_marks("9101"), [])
        self.assertEqual((eng.counts.get("skip", 0), eng.counts["lock"], eng.counts["fail"]), (1, 0, 0))

    def test_bang_loi_gia_khop_ke_hoach(self):
        # mỗi lỗi giả phải trúng 1 bước có thật trong kế hoạch; mã M- đúng mã khóa của bước đó
        h = HoSo(tb="1", row=2, chu=[{}], thua=[{"so_to": "18", "so_thua": "35"}])
        for code, stage, prefix in DemoRunner.FAULTS:
            self.assertIn(code, catalog.RUNTIME, code)
            steps = [(x, m) for x, m in plan_steps(h, stage) if x.startswith(prefix)]
            self.assertTrue(steps, f"{code}: không có bước «{prefix}» trong kế hoạch {stage}")
            if code.startswith("M-"):
                self.assertEqual({m for _, m in steps}, {code}, code)


class LuuKhoRunnerTest(_Base):
    """⚠ Lưu kho hồ sơ quét ở mức runner (DESIGN §4.1–4.3): HT_lkOpen → HT_lkFile từng file → HT_lkSave."""

    def runner(self, **script):
        _Real.SCRIPT = {**LK_SCRIPT, **script}
        return _Real(1, _s("C"))

    def test_don_va_thong_bao_tung_thua(self):
        r = self.runner()
        h = _ho_so()
        thu_muc = os.path.dirname(h.files[0]["path"])
        for name, extra in (("DDK.pdf", {"kind": "DDK"}), ("TBT 18_35.pdf", {"kind": "TBT", "to": "18", "thua": "35"})):
            p = os.path.join(thu_muc, name)                # bản chưa ký số cùng chỗ → không chọn
            with open(p, "wb") as f:
                f.write(b"%PDF-1.4\n")
            h.files.append({"path": p, "signed": False, **extra})
        out = r.do(h, "C", LK, 0)
        d = r.sess.driver
        s = r.s
        names = ["Đơn đăng ký", "TBT 18_35", "TBT 18_82"]
        self.assertEqual(d.steps(), ["HT_openTask", "HT_lkOpen", "HT_lkFile", "HT_lkFile", "HT_lkFile", "HT_lkSave"])
        self.assertEqual(d.args("HT_openTask"), [{"code": "LuuKhoHoSoQuet"}])
        self.assertEqual(d.args("HT_lkOpen"), [{"soBN": SBN, "names": names, "wasTicked": None}])
        self.assertEqual(d.args("HT_lkSave"), [{"names": names, "loaiOf": {"Đơn đăng ký": s.loai_hsq_don,
                                                                            "TBT 18_35": s.loai_hsq_thong_bao,
                                                                            "TBT 18_82": s.loai_hsq_thong_bao},
                                               "again": False}])
        self.assertEqual([a["fileName"] for a in d.args("HT_lkFile")],
                         ["DDK_signed.pdf", "TBT 18_35_signed.pdf", "TBT 18_82_signed.pdf"])
        self.assertEqual([a["moTa"] for a in d.args("HT_lkFile")], names)
        self.assertEqual({a["mime"] for a in d.args("HT_lkFile")}, {"application/pdf"})
        self.assertTrue(all(a["b64"] for a in d.args("HT_lkFile")))
        self.assertEqual(out, {"note": "Lưu kho: Đơn đăng ký + 2 Thông báo"})

    def test_tbxn_du_phong(self):
        r = self.runner()
        r._qt_was = {"LuuKhoHoSoQuet": False}             # ô «Đã xử lý» lúc precheck – chỉ để JS ghi log
        out = r.do(_ho_so(thua=("35",), tbt=False, tbxn=True), "C", LK, 0)
        d = r.sess.driver
        self.assertEqual(d.args("HT_lkOpen")[0]["names"], ["Đơn đăng ký", "Thông báo xác nhận kết quả đăng ký"])
        self.assertIs(d.args("HT_lkOpen")[0]["wasTicked"], False)
        self.assertEqual([a["fileName"] for a in d.args("HT_lkFile")], ["DDK_signed.pdf", "TBXN_signed.pdf"])
        self.assertEqual(out["note"], "Lưu kho: Đơn đăng ký + 1 Thông báo")

    def test_da_du_ho_so_quet(self):
        r = self.runner(HT_lkOpen={"already": True, "ticks": 1})
        out = r.do(_ho_so(), "C", LK, 0)
        self.assertEqual(out, {"note": "Lưu kho: đã đủ hồ sơ quét từ trước – chỉ tích «Đã xử lý»"})
        self.assertEqual(r.sess.driver.steps(), ["HT_openTask", "HT_lkOpen"])

    def test_thieu_thong_bao_mot_thua(self):
        r = self.runner()
        h = _ho_so()
        h.files = [f for f in h.files if f.get("thua") != "82"]
        with self.assertRaises(StepError) as cm:
            r.do(h, "C", LK, 0)
        self.assertEqual((cm.exception.code, cm.exception.safe), ("W-THIEUFILE", True))
        self.assertIn("18_82", cm.exception.detail)
        self.assertEqual(r.sess.driver.calls, [])          # thiếu file → không mở tác vụ

    def test_captcha_khi_day_file_cho_roi_day_tiep(self):
        r = self.runner(HT_lkFile=[CAP_FILE, LK_SCRIPT["HT_lkFile"]])
        waits = _cho_tra(r)
        out = r.do(_ho_so(), "C", LK, 0)
        d = r.sess.driver
        self.assertEqual([a["ten"] for a in d.args("HT_lkFile")],
                         ["Đơn đăng ký", "Đơn đăng ký", "TBT 18_35", "TBT 18_82"])
        self.assertEqual(waits, ["khi đẩy DDK"])
        self.assertEqual(d.steps()[-1], "HT_lkSave")
        self.assertEqual(out["note"], "Lưu kho: Đơn đăng ký + 2 Thông báo")
        self.assertIsNone(r._lk_resume)

    def test_captcha_khi_day_thong_bao_giua_chung(self):
        # CAPTCHA ở file thứ 2 (Thông báo thửa đầu): chờ xong thì đẩy LẠI đúng file đó rồi mới sang thửa sau
        r = self.runner(HT_lkFile=[LK_SCRIPT["HT_lkFile"], CAP_FILE, LK_SCRIPT["HT_lkFile"]])
        waits = _cho_tra(r)
        out = r.do(_ho_so(), "C", LK, 0)
        d = r.sess.driver
        self.assertEqual([a["ten"] for a in d.args("HT_lkFile")],
                         ["Đơn đăng ký", "TBT 18_35", "TBT 18_35", "TBT 18_82"])
        self.assertEqual(waits, ["khi đẩy TBT"])
        self.assertEqual(d.steps()[-1], "HT_lkSave")
        self.assertEqual(out["note"], "Lưu kho: Đơn đăng ký + 2 Thông báo")
        self.assertIsNone(r._lk_resume)

    def test_captcha_khi_day_file_dung(self):
        r = self.runner(HT_lkFile=[CAP_FILE, LK_SCRIPT["HT_lkFile"]])
        r._wait_captcha = lambda detail="": False           # người dùng bấm Dừng khi đang chờ
        h = _ho_so()
        with self.assertRaises(StepError) as cm:
            r.do(h, "C", LK, 0)
        self.assertEqual((cm.exception.code, cm.exception.safe), ("S-CAPTCHA", True))
        self.assertEqual(r._lk_resume, h.tb)
        self.assertNotIn("HT_lkSave", r.sess.driver.steps())

    def test_captcha_khi_day_file_khong_co_bo_cho(self):
        r = self.runner(HT_lkFile=[CAP_FILE, LK_SCRIPT["HT_lkFile"]])
        h = _ho_so()
        with self.assertRaises(StepError) as cm:
            r.do(h, "C", LK, 0)
        self.assertEqual((cm.exception.code, cm.exception.safe, cm.exception.detail), ("S-CAPTCHA", True, CAP_FILE))
        self.assertEqual(r._lk_resume, h.tb)

    def test_captcha_truoc_khi_cap_nhat(self):
        r = self.runner(HT_lkSave=[{"captcha": True}, {"saved": True}])
        waits = _cho_tra(r)
        out = r.do(_ho_so(), "C", LK, 0)
        self.assertEqual(r.sess.driver.steps().count("HT_lkSave"), 2)
        self.assertEqual(waits, ["Lưu kho: CAPTCHA trước khi Cập nhật"])
        self.assertEqual(out["note"], "Lưu kho: Đơn đăng ký + 2 Thông báo")
        # gọi lại sau captcha: again=True → JS kiểm trang đã báo «… thành công» chưa trước khi bấm
        self.assertEqual([a["again"] for a in r.sess.driver.args("HT_lkSave")], [False, True])

    def test_captcha_truoc_khi_cap_nhat_khong_cho(self):
        r = self.runner(HT_lkSave={"captcha": True})
        h = _ho_so()
        with self.assertRaises(StepError) as cm:
            r.do(h, "C", LK, 0)
        self.assertEqual((cm.exception.code, cm.exception.safe), ("S-CAPTCHA", True))
        self.assertEqual(r._lk_resume, h.tb)

    def test_captcha_sau_khi_bam_cap_nhat(self):
        r = self.runner(HT_lkSave=[CAP_SAU, {"saved": True, "late": True}])
        waits = _cho_tra(r)
        out = r.do(_ho_so(), "C", LK, 0)
        self.assertEqual(waits, ["Lưu kho: CAPTCHA sau khi bấm «Cập nhật»"])
        self.assertTrue(out["note"].endswith("(đã lưu trong lúc chờ CAPTCHA)"), out)
        self.assertIsNone(r._lk_resume)
        self.assertEqual([a["again"] for a in r.sess.driver.args("HT_lkSave")], [False, True])

    def test_captcha_sau_khi_bam_khong_cho_la_chua_an_toan(self):
        r = self.runner(HT_lkSave=CAP_SAU)
        h = _ho_so()
        with self.assertRaises(StepError) as cm:
            r.do(h, "C", LK, 0)
        self.assertEqual((cm.exception.code, cm.exception.safe), ("S-CAPTCHA", False))   # engine khoá M-LUUKHO
        self.assertEqual(r._lk_resume, h.tb)

    def test_da_bam_cap_nhat_thi_lan_goi_lai_van_la_sau_khi_bam(self):
        # lần 1 đã bấm «Cập nhật» rồi gặp CAPTCHA (chờ xong); lần gọi lại JS chỉ thấy hộp hỏi / ô CAPTCHA / lỗi «CHUA_LUU:»
        # của RIÊNG lần đó (JS không biết lần trước đã bấm) → Dừng / lỗi vẫn là SAU khi bấm → engine khoá M-LUUKHO
        sau = "Lưu kho: CAPTCHA sau khi bấm «Cập nhật»"
        for lan2, code, n_cho in ((CAP_HOI, "S-CAPTCHA", 2), ({"captcha": True}, "S-CAPTCHA", 2),
                                  ("CHUA_LUU: Lưu kho: trang báo lỗi khi kiểm hồ sơ quét", "W-TOAST-LOI", 1)):
            r = self.runner(HT_lkSave=[CAP_SAU, lan2])
            waits = []
            r._wait_captcha = lambda detail="", w=waits: (w.append(detail), len(w) == 1)[1]   # lần 1 qua, lần 2 Dừng
            h = _ho_so()
            with self.assertRaises(StepError) as cm:
                r.do(h, "C", LK, 0)
            self.assertEqual((cm.exception.code, cm.exception.safe), (code, False), lan2)
            self.assertEqual(waits, [sau] * n_cho, lan2)
            self.assertEqual(r.sess.driver.steps().count("HT_lkSave"), 2, lan2)
            self.assertEqual(r._lk_resume, h.tb, lan2)

    def test_loi_truoc_khi_bam_deu_an_toan(self):
        for err, code in (('CAPTCHA: trang đang hỏi "Xác thực" – bạn xác nhận / giải rồi bấm Tiếp tục', "S-CAPTCHA"),
                          ("CHUA_LUU: CAPTCHA: trang hiện CAPTCHA", "S-CAPTCHA"),
                          ("CHUA_LUU: Lưu kho: trang báo lỗi khi kiểm hồ sơ quét", "W-TOAST-LOI")):
            r = self.runner(HT_lkSave=err)
            with self.assertRaises(StepError) as cm:
                r.do(_ho_so(), "C", LK, 0)
            self.assertEqual((cm.exception.code, cm.exception.safe), (code, True), err)

    def test_mo_cua_so_loi_la_an_toan(self):
        r = self.runner(HT_lkOpen="Không thấy cửa sổ Hồ sơ quét")
        with self.assertRaises(StepError) as cm:
            r.do(_ho_so(), "C", LK, 0)
        self.assertEqual((cm.exception.code, cm.exception.safe), ("K-KHONGTHAY", True))

    def test_lam_tiep_tren_cua_so_dang_mo(self):
        h = _ho_so()
        r = self.runner(SCR_detect={"win": "LuuKhoHoSoQuet"})
        r._lk_resume = h.tb                                # lần trước dừng vì CAPTCHA, cửa sổ còn mở
        r.do(h, "C", LK, 0)
        self.assertEqual(r.sess.driver.steps(),
                         ["SCR_detect", "HT_lkOpen", "HT_lkFile", "HT_lkFile", "HT_lkFile", "HT_lkSave"])
        self.assertIsNone(r._lk_resume)
        self.assertIs(r.sess.driver.args("HT_lkSave")[0]["again"], True)
        r = self.runner(SCR_detect={"win": ""})            # cửa sổ đã đóng → mở lại tác vụ
        r._lk_resume = h.tb
        r.do(h, "C", LK, 0)
        self.assertEqual(r.sess.driver.steps()[:3], ["SCR_detect", "HT_openTask", "HT_lkOpen"])
        r = self.runner(SCR_detect={"win": "LuuKhoHoSoQuet"})
        r._lk_resume = "9999"                              # mốc của TB khác → không dùng
        r.do(h, "C", LK, 0)
        self.assertEqual(r.sess.driver.steps()[:2], ["HT_openTask", "HT_lkOpen"])


class LuuKhoEngineTest(_Base):
    """Lưu kho qua Engine: CAPTCHA (AI giải / người dùng bấm Dừng) trước và sau khi bấm «Cập nhật»."""

    def setUp(self):
        super().setUp()
        self.store.update("9101", done=ST_CHUYENLD)

    def test_ai_giai_captcha_khi_day_file(self):
        _Real.SCRIPT = {**C_SCRIPT, "HT_lkFile": [CAP_FILE, C_SCRIPT["HT_lkFile"]]}
        _Real.AI_OK = True
        h = _ho_so()
        eng, logs = self.chay([h], _s("C"))
        self.assertEqual(h.status, ST_XONG)
        self.assertEqual(_Real.INST[-1].sess.ai, 1)
        self.assertEqual(self.drv().steps().count("HT_lkFile"), 4)
        self.assertTrue(any("AI giải CAPTCHA xong" in x for x in logs), logs)

    def test_sau_captcha_kiem_trang_roi_lam_tiep(self):
        # AI kéo xong: hỏi trang đang ở đâu (CAP_after) – trang còn hộp «Tải tập tin thành công» → JS đóng, app ghi
        # nhật ký rồi đẩy lại đúng file đang dở (không mở lại tác vụ, không bấm «Cập nhật» hai lần)
        here = "Quy trình xử lý › Lưu kho hồ sơ quét › Hồ sơ quét: 1 dòng, 1 đã tải tập tin"
        _Real.SCRIPT = {**C_SCRIPT, "HT_lkFile": [CAP_FILE, C_SCRIPT["HT_lkFile"]],
                        "CAP_after": {"captcha": False, "here": {"text": here},
                                      "closed": [{"title": "Thông báo", "text": "Tải tập tin thành công"}]}}
        _Real.AI_OK = True
        h = _ho_so()
        eng, logs = self.chay([h], _s("C"))
        self.assertEqual(h.status, ST_XONG)
        st = self.drv().steps()
        k = st.index("HT_lkFile")
        self.assertEqual(st[k:k + 3], ["HT_lkFile", "CAP_after", "HT_lkFile"])
        self.assertEqual(st.count("CAP_after"), 1)
        self.assertEqual(st.count("HT_lkOpen"), 1)
        self.assertEqual(st.count("HT_lkSave"), 1)
        self.assertTrue(any("sau CAPTCHA đóng hộp «Thông báo – Tải tập tin thành công»" in x for x in logs), logs)
        self.assertTrue(any(f"sau CAPTCHA trang đang ở: {here}" in x for x in logs), logs)

    def test_sau_captcha_kiem_trang_loi_van_lam_tiep(self):
        _Real.SCRIPT = {**C_SCRIPT, "HT_lkFile": [CAP_FILE, C_SCRIPT["HT_lkFile"]],
                        "CAP_after": "Hết thời gian chờ trang"}
        _Real.AI_OK = True
        h = _ho_so()
        eng, logs = self.chay([h], _s("C"))
        self.assertEqual(h.status, ST_XONG)
        self.assertTrue(any("không kiểm được trang sau CAPTCHA" in x for x in logs), logs)

    def test_captcha_sau_khi_bam_phap_ly_thi_khoa_khong_bam_lai(self):
        # CAPTCHA hiện SAU khi đã bấm một nút ⚠ khác Lưu kho (JS không biết trang đã làm chưa → «CAPTCHA:» không có
        # CHUA_LUU): khoá M, KHÔNG chờ captcha rồi bấm lại (bấm lại nút ⚠ có thể làm 2 lần – vd. Lấy Số thứ tự cấp số mới)
        _Real.SCRIPT = {**C_SCRIPT, "HT_phapLy": lambda a, d: (setattr(d.sess, "cap", True),
                                                               "CAPTCHA: Hết thời gian chờ: HT_phapLy")[1]}
        _Real.AI_OK = True
        h = _ho_so()
        eng, _ = self.chay([h], _s("C"))
        self.assertEqual(h.status, ST_KIEMTAY)
        self.assertTrue(h.errors[-1].startswith("M-PHAPLY"), h.errors)
        self.assertEqual(self.drv().steps().count("HT_phapLy"), 1)
        self.assertEqual(self.store.pending_marks("9101"), ["⚠ Cập nhật dữ liệu pháp lý"])
        self.assertEqual(eng.counts["lock"], 1)

    def test_dung_khi_cho_captcha_truoc_khi_cap_nhat(self):
        _Real.SCRIPT = {**C_SCRIPT, "HT_lkSave": lambda a, d: (setattr(d.sess, "cap", True), {"captcha": True})[1]}
        h = _ho_so()
        eng, _ = self.chay([h], _s("C"), stop_khi_cho=True)
        self.assertEqual(h.status, ST_CHUYENLD)
        self.assertEqual(self.store.pending_marks("9101"), [])     # chưa bấm «Cập nhật» → không khoá
        self.assertEqual(_Real.INST[-1].sess.ai, 1)                 # AI thử 1 lần rồi chờ người dùng
        self.assertEqual(self.drv().steps().count("HT_lkSave"), 1)
        self.assertEqual(_Real.INST[-1]._lk_resume, "9101")
        self.assertEqual((eng.counts["lock"], eng.counts["fail"]), (0, 0))

    def test_dung_khi_cho_captcha_sau_khi_cap_nhat_thi_khoa(self):
        _Real.SCRIPT = {**C_SCRIPT, "HT_lkSave": lambda a, d: (setattr(d.sess, "cap", True), CAP_SAU)[1]}
        h = _ho_so()
        eng, _ = self.chay([h], _s("C"), stop_khi_cho=True)
        self.assertEqual(h.status, ST_KIEMTAY)
        self.assertEqual(self.store.pending_marks("9101"), [LK])
        self.assertEqual(eng.counts["lock"], 1)
        self.assertTrue(h.errors[-1].startswith("M-LUUKHO"), h.errors)

    def test_dung_khi_cho_lan_hai_sau_khi_cap_nhat_van_khoa(self):
        # lần 1: bấm «Cập nhật» rồi gặp CAPTCHA – AI giải; gọi lại: trang còn hộp hỏi (JS không ghi «sau khi bấm»),
        # AI không giải được, người dùng bấm Dừng → vẫn khoá M-LUUKHO (không coi là «chưa bấm»)
        def lan2(a, d):
            d.sess.ai_ok, d.sess.cap = False, True
            return CAP_HOI
        _Real.SCRIPT = {**C_SCRIPT, "HT_lkSave": [lambda a, d: (setattr(d.sess, "cap", True), CAP_SAU)[1], lan2]}
        _Real.AI_OK = True
        h = _ho_so()
        eng, _ = self.chay([h], _s("C"), stop_khi_cho=True)
        self.assertEqual(h.status, ST_KIEMTAY)
        self.assertEqual(self.store.pending_marks("9101"), [LK])
        self.assertEqual(eng.counts["lock"], 1)
        self.assertTrue(h.errors[-1].startswith("M-LUUKHO"), h.errors)
        self.assertEqual(self.drv().steps().count("HT_lkSave"), 2)
        self.assertEqual(_Real.INST[-1].sess.ai, 2)

    def test_ai_giai_captcha_sau_khi_cap_nhat(self):
        _Real.SCRIPT = {**C_SCRIPT, "HT_lkSave": [CAP_SAU, {"saved": True, "late": True}]}
        _Real.AI_OK = True
        h = _ho_so()
        eng, logs = self.chay([h], _s("C"))
        self.assertEqual(h.status, ST_XONG)
        self.assertTrue(any("(đã lưu trong lúc chờ CAPTCHA)" in x for x in logs), logs)
        self.assertEqual(self.store.pending_marks("9101"), [])

    def test_chua_co_thua_la_loi_khong_khoa(self):
        _Real.SCRIPT = {**C_SCRIPT, "HT_lkOpen": {"noParcel": True}}
        h = _ho_so()
        eng, _ = self.chay([h], _s("C"))
        self.assertEqual(h.status, ST_LOI)
        self.assertEqual(self.store.pending_marks("9101"), [])
        self.assertEqual(eng.counts["fail"], 1)
        self.assertNotIn("HT_lkFile", self.drv().steps())

    def test_file_mat_giua_chung_khong_khoa(self):
        # file Thông báo bị xoá sau khi «Tìm hồ sơ thụ lý» đã kiểm đủ → lỗi ở đầu bước «⚠ Lưu kho» (chưa mở tác vụ)
        h = _ho_so()
        tb82 = next(f["path"] for f in h.files if f.get("thua") == "82")
        _Real.SCRIPT = {**C_SCRIPT, "HT_phapLy": lambda a, d: (os.remove(tb82), {})[1]}
        eng, _ = self.chay([h], _s("C"))
        self.assertEqual(h.status, ST_LOI)
        self.assertTrue(h.errors[-1].startswith("W-THIEUFILE"), h.errors)
        self.assertEqual(self.store.pending_marks("9101"), [])     # không khoá M-LUUKHO
        self.assertEqual((eng.counts["lock"], eng.counts["fail"]), (0, 1))
        self.assertEqual(self.store.mark_names("9101", "xacnhan"), ["⚠ Cập nhật dữ liệu pháp lý"])
        self.assertNotIn("HT_lkOpen", self.drv().steps())


class SauThucThiTest(_Base):
    """Đã «⚠ Thực thi → Trả kết quả» lần trước mà chưa Trả hồ sơ → chỉ mở lại hồ sơ + Trả hồ sơ (DESIGN §2.4)."""

    def _da_thuc_thi(self):
        self.store.update("9101", done=ST_CHUYENLD, status=ST_LOI, so_bien_nhan=SBN)
        self.store.mark("9101", "bam", STEP_THUCTHI_KQ)
        self.store.mark("9101", "xacnhan", STEP_THUCTHI_KQ)

    def test_chi_con_tra_ho_so(self):
        self._da_thuc_thi()
        _Real.SCRIPT = dict(C_SCRIPT)
        h = _ho_so(sbn="")
        h.files = []                                       # không Lưu kho lại → không cần file
        eng, logs = self.chay([h], _s("C"))
        d = self.drv()
        self.assertEqual(d.steps(), TRA_STEPS)
        self.assertEqual(d.args("L_openWorkflow"), [{"soBN": SBN, "waitCode": "TraHoSo"}])
        self.assertEqual(d.args("HT_openTask"), [{"code": "TraHoSo"}])
        self.assertEqual(h.status, ST_XONG)
        self.assertTrue(any("chỉ còn Trả hồ sơ" in x for x in logs), logs)

    def test_moc_thuc_thi_cuoi_cung(self):
        self._da_thuc_thi()
        h = _ho_so(sbn="")
        eng = Engine(Dataset(path=SRC, hoso=[h]), _s("C"), queue.Queue(), self.store, runner_cls=_Real)
        self.assertTrue(eng._sau_thuc_thi(h))
        self.store.resolve_marks("9101", "đã kiểm")        # mốc đã chuyển vào lịch sử vẫn tính
        self.assertTrue(eng._sau_thuc_thi(h))
        self.store.mark("9101", "xacnhan", "⚠ Thực thi → Lãnh đạo")
        self.assertFalse(eng._sau_thuc_thi(h))

    def test_khong_thay_ho_so_de_tra(self):
        self._da_thuc_thi()
        _Real.SCRIPT = {**C_SCRIPT, "L_search": {"found": False}}
        h = _ho_so(sbn="")
        h.files = []
        eng, _ = self.chay([h], _s("C"))
        self.assertEqual(self.drv().steps(), ["L_search"])
        self.assertEqual(h.status, ST_CHUYENLD)
        self.assertIn("W-KHONGTHAYHS", _codes(h))
        self.assertEqual((eng.counts["fail"], eng.counts.get("skip", 0)), (0, 1))

    def test_chua_ve_xu_ly_cong_viec(self):
        self.store.update("9101", done=ST_CHUYENLD)
        _Real.SCRIPT = {**C_SCRIPT, "L_search": {"found": False}}
        h = _ho_so()
        eng, _ = self.chay([h], _s("C"))
        self.assertEqual(self.drv().steps(), ["L_search"])
        self.assertEqual(h.status, ST_CHUYENLD)
        self.assertIn("W-CHOHOSO-LD", _codes(h))
        self.assertEqual(eng.counts["fail"], 0)


class ManHinhTraTest(_Base):
    """Màn hình đang mở là Quy trình «tra» (còn Kết ISO + Trả hồ sơ) → chỉ «⚠ Trả hồ sơ»."""

    def test_ke_hoach(self):
        h = _ho_so()
        self.assertEqual(here_plan(h, "C", "", variant="tra"), [(STEP_HERE, None), (STEP_TRA, "M-TRAHOSO")])
        self.assertEqual(here_plan(h, "C", "TraHoSo", variant="tra"), [(STEP_HERE, None), (STEP_TRA, "M-TRAHOSO")])
        with self.assertRaises(ValueError):
            here_plan(h, "C", "KetISO", variant="tra")
        self.assertEqual(qt_variant(["KetISO", "TraHoSo"]), "tra")
        rs = read_screen(SCR_TRA)
        self.assertEqual((rs["stage"], rs["variant"], rs["problem"], rs["sbn"]), ("C", "tra", "", SBN))

    def test_tra_ho_so_o_man_hinh_dang_mo(self):
        _Real.SCRIPT = {"SCR_detect": SCR_TRA}
        h = _ho_so()
        h.files = []                                       # Trả hồ sơ không cần file
        here = {"n": 1, "tb": "9101", "stage": "C", "win": "", "sbn": SBN, "variant": "tra"}
        self.chay([h], _s("C"), here=here)
        self.assertEqual(self.drv().steps(), ["SCR_detect", "HT_openTask", "HT_traHoSo"])
        self.assertEqual(self.drv().args("HT_openTask"), [{"code": "TraHoSo"}])
        self.assertEqual(h.status, ST_XONG)
        self.assertEqual(self.store.mark_names("9101", "xacnhan"), [STEP_TRA])


class HelperTest(_Base):
    """Tiếp nhận (thửa đã tồn tại, người nộp), Số biên nhận, chọn file và tên dòng Lưu kho."""

    def test_thua_da_ton_tai_o_tiep_nhan_la_canh_bao(self):
        _Real.SCRIPT = {"A_addThua": {"dupParcel": True,
                                      "notice": {"title": "THÔNG BÁO", "text": "Thửa đất đã tồn tại"}}}
        r = _Real(1, _s("A"))
        out = r.do(_ho_so(sbn=""), "A", "Thêm thửa 18.35", 0)
        self.assertEqual(out["warn_code"], "W-THUA-TONTAI")
        self.assertIn("Thửa đất đã tồn tại", out["warn"])
        d = r.sess.driver
        self.assertEqual(d.steps(), ["A_addThua", "A_checkThua", "A_taiSanAddr"])
        self.assertEqual(d.args("A_checkThua"), [{"parcels": [{"thua": "35", "to": "18"}]}])
        self.assertEqual(catalog.action_of("W-THUA-TONTAI"), "warn")

    def test_nguoi_nop(self):
        r = _Real(1, _s("A"))
        h = _ho_so(sbn="", chu2=True)
        self.assertEqual(r._nguoi_nop(h),
                         {"hoTen": "NGUYỄN VĂN MẪU", "giayChungMinh": "000090000001", "diaChi": "Thôn Mẫu"})
        raw = unicodedata.normalize("NFD", " nguyễn  văn MẪU ")
        h.nguoi_nop = {"ho_ten": raw}                      # trùng họ tên chủ 1 (khác dạng Unicode / hoa thường)
        nn = r._nguoi_nop(h)
        self.assertEqual((nn["hoTen"], nn["giayChungMinh"], nn["diaChi"]), (raw.strip(), "000090000001", "Thôn Mẫu"))
        h.nguoi_nop = {"ho_ten": "[người A]"}
        self.assertEqual(r._nguoi_nop(h)["giayChungMinh"], "000090000002")
        h.nguoi_nop = {"ho_ten": "TRẦN THỊ MẪU"}
        self.assertEqual(r._nguoi_nop(h)["giayChungMinh"], "")

    def test_can_so_bien_nhan(self):
        r = _Real(1, _s("B"))
        with self.assertRaises(StepError) as cm:
            r._need_sbn(HoSo(tb="1", row=2))
        self.assertEqual((cm.exception.code, cm.exception.safe), ("W-SBN-THIEU", True))

    def test_chon_file(self):
        thua = [{"so_to": "18", "so_thua": "35"}, {"so_to": "18", "so_thua": "82"}]
        ddk = {"kind": "DDK", "path": "DDK_signed.pdf", "signed": True}
        ddk0 = {"kind": "DDK", "path": "DDK.pdf", "signed": False}
        gt = {"kind": "GT", "path": "GT.pdf", "signed": False}
        tb35 = {"kind": "TBT", "path": "TBT 18_35_signed.pdf", "signed": True, "to": "18", "thua": "35"}
        tb82 = {"kind": "TBT", "path": "TBT 18_82_signed.pdf", "signed": True, "to": "18", "thua": "82"}
        tbxn = {"kind": "TBXN", "path": "TBXN_signed.pdf", "signed": True}
        p = parsing.chon_file([ddk0, ddk, gt, tb35, tb82], thua)
        self.assertEqual((p["thieu"], p["ddk"]), ([], "DDK_signed.pdf"))
        self.assertEqual(parsing.chon_file([ddk, tb35, tb82], thua)["thieu"], [])     # Giấy tờ không bắt buộc
        p = parsing.chon_file([ddk, tbxn], thua)
        self.assertEqual((p["thieu"], p["tb"], p["tbxn"]), ([], {}, "TBXN_signed.pdf"))
        p = parsing.chon_file([ddk, tb35, tbxn], thua)
        self.assertEqual(len(p["thieu"]), 1)
        self.assertIn("Thông báo thửa 18_82", p["thieu"][0])
        p = parsing.chon_file([gt, tb35, tb82], thua)
        self.assertEqual(len(p["thieu"]), 1)
        self.assertIn("Đơn đăng ký", p["thieu"][0])

    def test_ten_dong_luu_kho(self):
        s = _s("C")
        h = HoSo(tb="1", row=2, thua=[{"so_to": "018", "so_thua": "035"}])
        h.files = [{"kind": "DDK", "path": "d.pdf", "signed": True}, {"kind": "GT", "path": "g.pdf", "signed": True},
                   {"kind": "TBT", "path": "t.pdf", "signed": True, "to": "018", "thua": "035"}]
        docs = scan_docs(h, s)
        self.assertEqual([(x["ten"], x["moTa"], x["loai"]) for x in docs],
                         [("Đơn đăng ký", "Đơn đăng ký", s.loai_hsq_don),
                          ("TBT 18_35", "TBT 18_35", s.loai_hsq_thong_bao)])


if __name__ == "__main__":
    unittest.main()
