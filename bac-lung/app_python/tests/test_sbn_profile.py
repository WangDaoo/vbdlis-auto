"""Dò Số biên nhận (ghép TB ↔ dòng hồ sơ VBDLIS), ghi số vào file, chép hồ sơ Chrome có sẵn,
TB đã qua 2 bước chỉ chạy bước 5 tác vụ (dữ liệu giả)."""
import json
import os
import queue
import shutil
import tempfile
import unittest
from unittest import mock

import openpyxl

from vbdlis_auto import config, engine as E, excel_io, sbn_match as M, validator
from vbdlis_auto.chrome import import_profile, list_chrome_profiles
from vbdlis_auto.models import ST_CHUYENLD, ST_XONG, HoSo
from vbdlis_auto.state import StateStore


def _h(tb, name, thua=(), nop=""):
    h = HoSo(tb=tb, row=2)
    h.chu = [{"ho_ten": name}]
    h.thua = [{"so_to": a, "so_thua": b} for a, b in thua]
    if nop:
        h.nguoi_nop = {"ho_ten": nop}
    return h


def _row(sbn, text, **data):
    return {"soBN": sbn, "state": "x", "stateTitle": "4. Chuyên viên", "text": text, "data": data}


class MatchTest(unittest.TestCase):
    def test_ten_duy_nhat(self):
        hs = [_h("1", "NGUYỄN VĂN GIẢ"), _h("2", "TRẦN THỊ GIẢ")]
        rows = [_row("749812026000001", "Nguyễn Văn Giả - Thôn A"), _row("749812026000002", "Ông Trần Thị Giả"),
                _row("749812026000003", "Lê Văn Khác")]
        r = {m.tb: m for m in M.match(hs, rows)}
        self.assertEqual((r["1"].result, r["1"].sbn), (M.SURE, "749812026000001"))
        self.assertEqual((r["2"].result, r["2"].sbn), (M.SURE, "749812026000002"))

    def test_khong_dinh_ten_dai_hon(self):
        hs = [_h("1", "NGUYỄN VĂN AN")]
        rows = [_row("749812026000001", "Nguyễn Văn Anh")]
        self.assertEqual(M.match(hs, rows)[0].result, M.NONE)

    def test_trung_ten_tach_bang_thua(self):
        hs = [_h("1", "DƯƠNG VĂN GIẢ", [("63", "348")]), _h("2", "DƯƠNG VĂN GIẢ", [("64", "520"), ("57", "12")])]
        rows = [_row("749812026000010", "Dương Văn Giả · thửa 520 tờ 64"),
                _row("749812026000011", "Dương Văn Giả · 348 (63)")]
        r = {m.tb: m for m in M.match(hs, rows)}
        self.assertEqual(r["1"].sbn, "749812026000011")
        self.assertEqual(r["2"].sbn, "749812026000010")
        self.assertTrue(all(m.result == M.SURE for m in r.values()))

    def test_dong_tranh_chap_khong_cho_tb_khac(self):
        """Dòng đang CLASH (2 TB cùng nhận) không được tự gán cho TB thứ ba sau khi loại trừ."""
        hs = [_h("1", "DƯƠNG VĂN GIẢ"), _h("2", "DƯƠNG VĂN GIẢ"), _h("3", "HOÀNG THỊ MẪU"),
              _h("4", "HOÀNG THỊ MẪU", [("1", "5")])]
        rows = [_row("749812026000020", "Dương Văn Giả · Hoàng Thị Mẫu"),
                _row("749812026000021", "Hoàng Thị Mẫu - thửa 5 tờ 1")]
        r = {m.tb: m for m in M.match(hs, rows)}
        self.assertEqual((r["4"].result, r["4"].sbn), (M.SURE, "749812026000021"))
        self.assertEqual({r["1"].result, r["2"].result}, {M.CLASH})
        self.assertNotEqual(r["3"].result, M.SURE)
        self.assertFalse(r["3"].sbn)

    def test_ten_mot_chu_khong_khop_dia_chi(self):
        hs = [_h("1", "AN")]
        rows = [_row("749812026000030", "Nguyễn Thị Mai", dia_chi="Thôn An")]
        self.assertEqual(M.match(hs, rows)[0].result, M.NONE)

    def test_nhieu_chu_khong_cong_diem(self):
        a = _h("1", "NGUYỄN VĂN GIẢ")
        b = _h("2", "NGUYỄN VĂN GIẢ")
        b.chu.append({"ho_ten": "LÊ THỊ PHỤ"})
        rows = [_row("749812026000040", "Nguyễn Văn Giả · Lê Thị Phụ")]
        r = {m.tb: m for m in M.match([a, b], rows)}
        self.assertEqual({r["1"].result, r["2"].result}, {M.CLASH})

    def test_trung_ten_khong_tach_duoc(self):
        hs = [_h("1", "DƯƠNG VĂN GIẢ"), _h("2", "DƯƠNG VĂN GIẢ")]
        rows = [_row("749812026000010", "Dương Văn Giả"), _row("749812026000011", "Dương Văn Giả")]
        self.assertTrue(all(m.result == M.MANY and not m.sbn for m in M.match(hs, rows)))

    def test_hai_tb_cung_mot_dong(self):
        hs = [_h("1", "DƯƠNG VĂN GIẢ"), _h("2", "DƯƠNG VĂN GIẢ")]
        rows = [_row("749812026000010", "Dương Văn Giả")]
        self.assertTrue(all(m.result == M.CLASH and not m.sbn for m in M.match(hs, rows)))

    def test_dong_da_thuoc_tb_khac(self):
        hs = [_h("1", "DƯƠNG VĂN GIẢ"), _h("2", "DƯƠNG VĂN GIẢ")]
        rows = [_row("749812026000010", "Dương Văn Giả"), _row("749812026000011", "Dương Văn Giả")]
        r = {m.tb: m for m in M.match(hs, rows, taken={"749812026000010": "1"})}
        self.assertEqual((r["2"].result, r["2"].sbn), (M.SURE, "749812026000011"))
        self.assertEqual((r["1"].result, r["1"].sbn), (M.SURE, "749812026000010"))

    def test_loai_tru_dan(self):
        """TB 1 chắc dòng A nhờ thửa → TB 2 (không có thửa khớp) còn lại dòng B."""
        hs = [_h("1", "LÊ GIẢ", [("18", "35")]), _h("2", "LÊ GIẢ")]
        rows = [_row("749812026000020", "Lê Giả", thua="18_35"), _row("749812026000021", "Lê Giả")]
        r = {m.tb: m for m in M.match(hs, rows)}
        self.assertEqual(r["1"].sbn, "749812026000020")
        self.assertEqual(r["2"].sbn, "749812026000021")

    def test_nguoi_nop(self):
        hs = [_h("1", "CHỦ GIẢ", nop="Người Nộp Giả")]
        rows = [_row("749812026000030", "x", nguoiNop="NGƯỜI NỘP GIẢ")]
        self.assertEqual(M.match(hs, rows)[0].sbn, "749812026000030")


class WriteSbnTest(unittest.TestCase):
    def setUp(self):
        self.home = tempfile.mkdtemp(prefix="vbdlis_sbn_")
        self._old = os.environ.get("VBDLIS_AUTO_HOME")
        os.environ["VBDLIS_AUTO_HOME"] = self.home
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.append(excel_io.LONG_TEMPLATE)
        col = {k: i for i, k in enumerate(excel_io.LONG_TEMPLATE)}

        def add(tb, dong, **kw):
            r = [None] * len(excel_io.LONG_TEMPLATE)
            r[col["TB"]], r[col["Dòng"]], r[col["Địa chỉ"]] = tb, dong, "Thôn Giả"
            for k, v in kw.items():
                r[col[k]] = v
            ws.append(r)
        add("9901", "Người nộp", **{"Họ tên": "A Giả"})
        add("9901", "Chủ 1", **{"Họ tên": "A Giả", "Năm sinh": 1990, "Giới tính": "Nam"})
        add("9901", "Thửa 1", **{"Số tờ": 1, "Số thửa": 2, "Diện tích": 10, "MĐSD": "LUC"})
        add("9902", "Người nộp", **{"Họ tên": "B Giả", "Số biên nhận": "749812026000099"})
        add("9902", "Chủ 1", **{"Họ tên": "B Giả", "Năm sinh": 1991, "Giới tính": "Nữ"})
        add("9902", "Thửa 1", **{"Số tờ": 1, "Số thửa": 3, "Diện tích": 10, "MĐSD": "LUC"})
        self.xlsx = os.path.join(self.home, "d.xlsx")
        wb.save(self.xlsx)

    def tearDown(self):
        if self._old is None:
            os.environ.pop("VBDLIS_AUTO_HOME", None)
        else:
            os.environ["VBDLIS_AUTO_HOME"] = self._old
        shutil.rmtree(self.home, ignore_errors=True)

    def test_ghi_o_trong_khong_de(self):
        n, bak = excel_io.write_sbn(self.xlsx, {"9901": "749812026000001", "9902": "749812026000002"})
        self.assertEqual(n, 1)
        self.assertTrue(os.path.isfile(bak))
        ds = validator.validate(excel_io.load(self.xlsx))
        got = {h.tb: h.so_bien_nhan for h in ds.hoso}
        self.assertEqual(got, {"9901": "749812026000001", "9902": "749812026000099"})

    def test_p11_bo_qua_tb_da_tiep_nhan(self):
        """v44: Tiếp nhận không đính kèm file → bật Tiếp nhận, chưa gán thư mục, TB chưa có số vẫn không bị chặn.
        Luật P11 cũ (cờ validator.KIEM_FILE_TIEP_NHAN): chặn P11 – trừ TB app ghi là đã qua Tiếp nhận."""
        ds = validator.validate(excel_io.load(self.xlsx), stage_a=True)
        self.assertFalse([h.tb for h in ds.hoso if h.blocked])
        with mock.patch.object(validator, "KIEM_FILE_TIEP_NHAN", True):
            ds = validator.validate(excel_io.load(self.xlsx), stage_a=True)
            self.assertEqual({h.tb: h.blocked for h in ds.hoso}, {"9901": True, "9902": False})
            ds = validator.validate(excel_io.load(self.xlsx), stage_a=True, da_tiep_nhan={"9901"})
            self.assertFalse([h.tb for h in ds.hoso if h.blocked])

    def test_chi_con_buoc_5(self):
        """TB đánh dấu đã xong 2 bước + chỉ bật giai đoạn C → engine chỉ chạy Hoàn tất, không Tiếp nhận/Nhập đơn."""
        excel_io.write_sbn(self.xlsx, {"9901": "749812026000001"})
        ds = excel_io.load(self.xlsx)
        validator.validate(ds)
        self.assertFalse([h.tb for h in ds.hoso if h.blocked])
        store = StateStore(self.xlsx)
        for h in ds.hoso:
            store.update(h.tb, done=ST_CHUYENLD, status=ST_CHUYENLD, danh_dau_b=True, danh_dau_b_truoc="")
            h.status = ST_CHUYENLD
        s = config.Settings()
        s.mode, s.dry_run, s.workers, s.demo_toc_do, s.demo_loi_pct = "demo", False, 1, 0.0, 0
        s.stage_a, s.stage_b, s.stage_c = False, False, True
        ev = queue.Queue()
        E.Engine(ds, s, ev, store).start()
        steps = set()
        while True:
            k, n, d = ev.get(timeout=60)
            if k == "tb" and d.get("step"):
                steps.add(d["step"].split(":", 1)[0])
            if k == "done":
                break
        self.assertTrue(steps)
        self.assertTrue(all(not x.startswith((E.STAGE_NAME["A"], E.STAGE_NAME["B"])) for x in steps), steps)
        self.assertEqual({store.get(h.tb).get("done") for h in ds.hoso}, {ST_XONG})


class ImportProfileTest(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.mkdtemp(prefix="vbdlis_imp_")
        self.ud = os.path.join(self.tmp, "User Data")
        src = os.path.join(self.ud, "Profile 21")
        os.makedirs(os.path.join(src, "Network"))
        os.makedirs(os.path.join(src, "Cache", "Cache_Data"))
        with open(os.path.join(self.ud, "Local State"), "w", encoding="utf-8") as f:
            json.dump({"os_crypt": {"encrypted_key": "GIA"}, "profile": {"info_cache": {
                "Profile 21": {"name": "VBDLIS 2", "user_name": ""}, "Default": {"name": "Người 1"}}}}, f)
        for rel, body in (("Preferences", json.dumps({"extensions": {"a": 1}, "x": 2})),
                          (os.path.join("Network", "Cookies"), "cookie-gia"), ("Login Data", "mat-khau"),
                          (os.path.join("Cache", "Cache_Data", "f"), "cache"), ("lockfile", "")):
            with open(os.path.join(src, rel), "w", encoding="utf-8") as f:
                f.write(body)
        self.s = config.Settings()
        self.s.profiles_dir = os.path.join(self.tmp, "profiles")

    def tearDown(self):
        shutil.rmtree(self.tmp, ignore_errors=True)

    def test_liet_ke(self):
        got = list_chrome_profiles(self.ud)
        self.assertIn(("Profile 21", "VBDLIS 2", ""), got)

    def test_chep(self):
        old = config.profile_dir(29, self.s)
        os.makedirs(old)
        ok, msg = import_profile(29, self.s, "Profile 21", user_data=self.ud)
        self.assertTrue(ok, msg)
        d = os.path.join(old, "Default")
        self.assertTrue(os.path.isfile(os.path.join(d, "Network", "Cookies")))
        self.assertFalse(os.path.exists(os.path.join(d, "Login Data")))
        self.assertFalse(os.path.exists(os.path.join(d, "Cache")))
        self.assertFalse(os.path.exists(os.path.join(d, "lockfile")))
        with open(os.path.join(old, "Local State"), encoding="utf-8") as f:
            self.assertEqual(json.load(f), {"os_crypt": {"encrypted_key": "GIA"}})
        with open(os.path.join(d, "Preferences"), encoding="utf-8") as f:
            self.assertNotIn("extensions", json.load(f))
        self.assertTrue(any(x.startswith("w29.bak-") for x in os.listdir(os.path.dirname(old))))
        with open(os.path.join(self.ud, "Profile 21", "Login Data"), encoding="utf-8") as f:
            self.assertEqual(f.read(), "mat-khau")          # bản gốc không đổi

    def test_tu_choi_duong_dan_la(self):
        for bad in ("", "..", os.path.join("a", "b"), "Khong Co"):
            ok, _ = import_profile(29, self.s, bad, user_data=self.ud)
            self.assertFalse(ok, bad)



class JudgeLoginTest(unittest.TestCase):
    """Tên tài khoản ở đầu trang không bắt buộc có tiền tố bgi."""

    def test_ten_khong_bgi(self):
        from vbdlis_auto.config import judge_login
        self.assertEqual(judge_login(["cvtest01"], ""), (True, "cvtest01"))
        self.assertEqual(judge_login(["CvTest01"], "cvtest01"), (True, "cvtest01"))
        self.assertEqual(judge_login(["bgi.abc"], "bgi.abc"), (True, "bgi.abc"))

    def test_sai_tai_khoan(self):
        from vbdlis_auto.config import judge_login
        ok, msg = judge_login(["cvtest01"], "chuyenvien")
        self.assertFalse(ok)
        self.assertTrue(msg.startswith("W-TAIKHOAN"))

    def test_nhieu_ten(self):
        from vbdlis_auto.config import judge_login
        self.assertEqual(judge_login(["home1", "cvtest01"], "cvtest01"), (True, "cvtest01"))
        self.assertTrue(judge_login(["home1", "cvtest01"], "")[1].startswith("S-DANGXUAT"))
        self.assertTrue(judge_login(["home1", "x_2"], "cvtest01")[1].startswith("W-TAIKHOAN"))
        self.assertTrue(judge_login([], "")[1].startswith("S-DANGXUAT"))


if __name__ == "__main__":
    unittest.main()
