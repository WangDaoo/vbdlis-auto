"""Thư mục TB kiểu 03/12/2026 của Bắc Lũng – dữ liệu giả (TB 92xx, «Thôn Mẫu», NGUYỄN VĂN MẪU, CCCD 000090000001).

Mỗi hồ sơ một Thông báo gộp mọi thửa. Thư mục ký số «<thư mục đợt>\\<Thôn> <dd.mm>\\TB <số>\\» có
«KH 2959.07498.<tờ>.<thửa>[-<tờ>.<thửa>…].DDK.pdf» (nguyên đơn) và «….TBXN.pdf» (Thông báo đã ký, đóng dấu). Tên quá
200 ký tự (tính cả «.pdf») thì chia thành k bản giống hệt nhau, mỗi bản mang một đoạn thửa liên tiếp. Cùng số TB còn có
«TB WORD - …\\TB <số>» (.docx) và «TB PDF - …\\TB <số>» (chỉ TBXN). Đợt trước («DDK.pdf» + «TBT <tờ>_<thửa>.pdf») vẫn
chạy như cũ.

Không mở Chrome, không mở trang thật. Chạy: python -X utf8 -m unittest tests.test_kh_0312 -v
"""
import os
import shutil
import tempfile
import types
import unittest
from unittest import mock

from vbdlis_auto import config, engine, scan_dir, tao_file_mau, ui, validator
from vbdlis_auto import parsing as P
from vbdlis_auto.models import BLOCK, WARN, Dataset, HoSo

KH = "KH 2959.07498."
PDF = b"%PDF-1.4\n%mau\n"
THON = "Thôn Mẫu 03.12"
WORD = "TB WORD - CÓ CHỮ KÝ (TB 9201-9203)"
PDFD = "TB PDF - CÓ CHỮ KÝ VÀ DẤU (TB 9201-9203)"


def _touch(path, data=PDF):
    os.makedirs(os.path.dirname(path), exist_ok=True)
    with open(path, "wb") as f:
        f.write(data)
    return path


def _ten(thua, kind, ma=KH, duoi=".pdf"):
    return ma + "-".join(f"{to}.{th}" for to, th in thua) + f".{kind}{duoi}"


def _hoso(tb, thua):
    """thua: [(tờ, thửa), …] – chủ giả, chưa có Số biên nhận (VBDLIS cấp lúc Tiếp nhận)."""
    return HoSo(tb=tb, row=2, so_bien_nhan="", so_bien_nhan_raw="", dia_chi="Thôn Mẫu, xã Bắc Lũng",
                chu=[{"ho_ten": "NGUYỄN VĂN MẪU", "so_giay_to": "000090000001", "loai_giay_to": "CCCD",
                      "nam_sinh": "1990", "gioi_tinh": "Nam", "dia_chi": "Thôn Mẫu, xã Bắc Lũng"}],
                thua=[{"so_to": to, "so_thua": th, "dien_tich": "100", "dien_tich_raw": "100", "mdsd": "ONT", "thoi_han": "Lâu dài",
                       "nguon_goc": "Công nhận"} for to, th in thua])


def _check(*hs):
    validator.validate(Dataset(path="gia.xlsx", hoso=list(hs)), stage_c=True)
    return hs[0]


def _p(h, level=None):
    """Mã vấn đề file (P…) của hồ sơ, lọc theo mức nếu cần."""
    return [i.code for i in h.issues if i.code.startswith("P") and (level is None or i.level == level)]


def _msg(h, code):
    return [i.message for i in h.issues if i.code == code]


S = types.SimpleNamespace()        # cài đặt trống → loại hồ sơ quét mặc định


class TenFileKhTest(unittest.TestCase):
    def test_mot_thua(self):
        ki = P.kh_info("KH 2959.07498.57.40.TBXN.pdf")
        self.assertEqual(ki, {"ma_xa": "07498", "pairs": ["57.40"], "kind": "TBXN",
                              "stem": "KH 2959.07498.57.40.TBXN", "name": "KH 2959.07498.57.40.TBXN.pdf"})

    def test_nhieu_thua_so0_ky_so_duong_dan(self):
        ki = P.kh_info(os.path.join("D:\\HS", THON, "TB 9201", "KH 2959.07498.057.040-058.003.DDK_signed.pdf"))
        self.assertEqual(ki["pairs"], ["57.40", "58.3"])          # so khớp bỏ số 0 đầu
        self.assertEqual(ki["kind"], "DDK")
        self.assertEqual(ki["stem"], "KH 2959.07498.057.040-058.003.DDK")   # tên Lưu kho giữ nguyên chữ số, bỏ _signed
        self.assertEqual(ki["name"], "KH 2959.07498.057.040-058.003.DDK_signed.pdf")
        ki = P.kh_info("kh 2959.07498.57.40 - 57.41.tbxn.PDF")    # chữ thường, khoảng trắng quanh «-»
        self.assertEqual((ki["pairs"], ki["stem"]), (["57.40", "57.41"], "KH 2959.07498.57.40-57.41.TBXN"))

    def test_ten_khac_khong_phai_kh(self):
        for name in ("DDK.pdf", "TBT 57_40.pdf", "KH 2959.07498.57.40.TBXN (1).pdf", "KH 2959.07498.57.40.TBXN.docx",
                     "KH 2959.07498.57.TBXN.pdf", "KH 2959.7498.57.40.TBXN.pdf", "CHUACOGIAY_07498_57_40-TB.pdf", ""):
            self.assertIsNone(P.kh_info(name), name)

    def test_loai_file_va_khoa_thua(self):
        self.assertEqual(scan_dir.kind_of("KH 2959.07498.57.40-57.41.DDK.pdf"), "DDK")
        self.assertEqual(scan_dir.kind_of("KH 2959.07498.57.40-57.41.TBXN.pdf"), "TBXN")
        self.assertEqual(scan_dir.kind_of("KH 2959.07498.57.40.TBXN_signed.pdf"), "TBXN")
        self.assertEqual(P.key_thua("018", "035"), "18.35")
        self.assertEqual(P.key_thua(18, 35), "18.35")


class ChonFileKhTest(unittest.TestCase):
    """Một thư mục «TB <số>» tạm, file PDF giả; chọn file + kiểm (validator, stage_c) + thứ tự đẩy Lưu kho."""

    def setUp(self):
        self.d = tempfile.mkdtemp(prefix="vbdlis_kh_")

    def tearDown(self):
        shutil.rmtree(self.d, ignore_errors=True)

    def _hs(self, thua, files, tb="9201"):
        """files: {tên: bytes} → hồ sơ đã gắn file thư mục (như scan_dir.attach) và đã kiểm."""
        for name, data in files.items():
            _touch(os.path.join(self.d, name), data)
        h = _hoso(tb, thua)
        h.files = scan_dir.list_tb_files(self.d)[0]
        return _check(h)

    def _path(self, name):
        return os.path.join(self.d, name)

    def test_mot_thua(self):
        thua = [("57", "40")]
        h = self._hs(thua, {_ten(thua, "DDK"): PDF, _ten(thua, "TBXN"): PDF})
        self.assertEqual(_p(h), [])
        pick = P.chon_file(h.files, h.thua)
        self.assertEqual((pick["ddk"], pick["tbxn"], pick["tb"], pick["thieu"]),
                         (self._path(_ten(thua, "DDK")), self._path(_ten(thua, "TBXN")), {}, []))
        docs = engine.scan_docs(h, S)
        self.assertEqual([(x["ten"], x["moTa"], x["loai"]) for x in docs],
                         [("KH 2959.07498.57.40.DDK", "KH 2959.07498.57.40.DDK", engine.TEN_DON),
                          ("KH 2959.07498.57.40.TBXN", "KH 2959.07498.57.40.TBXN", engine.TEN_TBXN)])

    def test_nhieu_thua_mot_thong_bao(self):
        thua = [("57", "40"), ("57", "41"), ("58", "3")]
        h = self._hs(thua, {_ten(thua, "DDK"): PDF, _ten(thua, "TBXN"): PDF})
        self.assertEqual(_p(h), [])
        self.assertEqual([x["ten"] for x in engine.scan_docs(h, S)],
                         ["KH 2959.07498.57.40-57.41-58.3.DDK", "KH 2959.07498.57.40-57.41-58.3.TBXN"])

    def test_ban_tach_giong_nhau_day_ban_chua_thua_dau(self):
        # thửa đầu của hồ sơ (58.3) nằm ở bản tách đứng SAU theo tên → vẫn đẩy bản chứa thửa đầu
        thua = [("58", "3"), ("57", "40"), ("57", "41")]
        a, b = _ten(thua[:1], "TBXN"), _ten(thua[1:], "TBXN")
        h = self._hs(thua, {_ten(thua, "DDK"): PDF, a: PDF + b"%TB 9201\n", b: PDF + b"%TB 9201\n"})
        self.assertEqual(_p(h), [])
        r = P.chon_file(h.files, h.thua)["kh"]["TBXN"]
        self.assertEqual(r["chosen"], self._path(a))
        self.assertEqual(sorted(r["group"]), sorted([self._path(a), self._path(b)]))
        self.assertEqual([os.path.basename(f["path"]) for f in engine.ordered_scan_files(h)],
                         [_ten(thua, "DDK"), a])                # chỉ đẩy 1 bản
        self.assertEqual([x["ten"] for x in engine.scan_docs(h, S)][1], "KH 2959.07498.58.3.TBXN")

    def test_ba_ban_tach(self):
        thua = [("57", str(40 + i)) for i in range(9)]
        parts = [_ten(thua[i:i + 3], "TBXN") for i in (0, 3, 6)]
        files = {_ten(thua, "DDK"): PDF}
        files.update({n: PDF + b"%chung\n" for n in parts})
        h = self._hs(thua, files)
        self.assertEqual(_p(h), [])
        r = P.chon_file(h.files, h.thua)["kh"]["TBXN"]
        self.assertEqual(r["chosen"], self._path(parts[0]))
        self.assertEqual(len(r["group"]), 3)
        self.assertEqual(len(engine.ordered_scan_files(h)), 2)

    def test_ban_tach_khac_noi_dung_thi_chan(self):
        thua = [("57", "40"), ("57", "41")]
        h = self._hs(thua, {_ten(thua, "DDK"): PDF, _ten(thua[:1], "TBXN"): PDF + b"1\n",
                            _ten(thua[1:], "TBXN"): PDF + b"22\n"})
        self.assertIn("P01", _p(h, BLOCK))
        self.assertTrue(any("khác nội dung" in m for m in _msg(h, "P01")), _msg(h, "P01"))
        self.assertEqual(P.chon_file(h.files, h.thua)["kh"]["TBXN"]["chosen"], "")
        self.assertEqual([f["kind"] for f in engine.ordered_scan_files(h)], ["DDK"])   # không đẩy bừa Thông báo

    def test_ban_tach_khac_noi_dung_tbt_du_thua_thi_dung_tbt_canh_bao(self):
        # nhóm KH hỏng nhưng có đủ TBT từng thửa → đẩy TBT (luồng đợt trước), cảnh báo P07, không chặn
        thua = [("57", "40"), ("57", "41")]
        h = self._hs(thua, {_ten(thua, "DDK"): PDF, _ten(thua[:1], "TBXN"): PDF + b"1\n",
                            _ten(thua[1:], "TBXN"): PDF + b"22\n", "TBT 57_40.pdf": PDF, "TBT 57_41.pdf": PDF})
        self.assertEqual(_p(h, BLOCK), [], h.issues)
        self.assertTrue(any("khác nội dung" in m and "Thông báo từng thửa (TBT) thay thế" in m
                            for m in _msg(h, "P07")), _msg(h, "P07"))
        self.assertEqual([os.path.basename(f["path"]) for f in engine.ordered_scan_files(h)],
                         [_ten(thua, "DDK"), "TBT 57_40.pdf", "TBT 57_41.pdf"])

    def test_ban_tach_khac_noi_dung_tbt_thieu_thua_bao_ca_hai(self):
        # nhóm KH hỏng, TBT chỉ có thửa đầu → chặn, nhãn thiếu nói cả lý do nhóm KH lẫn TBT còn thiếu (không P07 trùng)
        thua = [("57", "40"), ("57", "41")]
        h = self._hs(thua, {_ten(thua, "DDK"): PDF, _ten(thua[:1], "TBXN"): PDF + b"1\n",
                            _ten(thua[1:], "TBXN"): PDF + b"22\n", "TBT 57_40.pdf": PDF})
        p01 = _msg(h, "P01")
        self.assertEqual(len(p01), 2, p01)
        self.assertIn("khác nội dung", p01[0])
        self.assertTrue(p01[1].endswith("thiếu file Thông báo thửa 57_41 (TBT 57_41.pdf)"), p01)
        self.assertFalse(any("thay thế" in m for m in _msg(h, "P07")), _msg(h, "P07"))

    def test_ban_tach_thieu_thua(self):
        thua = [("57", "40"), ("57", "41"), ("58", "3")]
        h = self._hs(thua, {_ten(thua, "DDK"): PDF, _ten(thua[:2], "TBXN"): PDF})
        self.assertIn("P01", _p(h, BLOCK))
        self.assertTrue(any("cho thửa 58_3" in m for m in _msg(h, "P01")), _msg(h, "P01"))

    def test_ban_ky_so_uu_tien_khong_canh_bao(self):
        thua = [("57", "40")]
        ky = _ten(thua, "TBXN", duoi="_signed.pdf")
        h = self._hs(thua, {_ten(thua, "DDK"): PDF, ky: PDF + b"%ky so\n", _ten(thua, "TBXN"): PDF})
        self.assertEqual(_p(h), [])
        self.assertEqual(P.chon_file(h.files, h.thua)["tbxn"], self._path(ky))
        self.assertEqual(engine.scan_docs(h, S)[1]["ten"], "KH 2959.07498.57.40.TBXN")

    def test_tbxn_thua_ten_khac_canh_bao_p07(self):
        thua = [("57", "40")]
        h = self._hs(thua, {_ten(thua, "DDK"): PDF, _ten(thua, "TBXN"): PDF,
                            "KH 2959.07498.57.40.TBXN (1).pdf": PDF + b"cu\n"})
        self.assertEqual(_p(h, BLOCK), [])
        self.assertIn("P07", _p(h, WARN))
        self.assertTrue(any("TBXN (1).pdf" in m for m in _msg(h, "P07")), _msg(h, "P07"))
        self.assertEqual(P.chon_file(h.files, h.thua)["tbxn"], self._path(_ten(thua, "TBXN")))

    def test_thong_bao_gop_bo_qua_tbt(self):
        thua = [("57", "40"), ("57", "41")]
        h = self._hs(thua, {_ten(thua, "DDK"): PDF, _ten(thua, "TBXN"): PDF, "TBT 57_40.pdf": PDF})
        self.assertEqual(_p(h, BLOCK), [])
        self.assertEqual(P.chon_file(h.files, h.thua)["tb"], {})
        self.assertTrue(any("1 file Thông báo thửa (TBT 57_40.pdf) không dùng" in m for m in _msg(h, "P04")),
                        _msg(h, "P04"))
        self.assertEqual([f["kind"] for f in engine.ordered_scan_files(h)], ["DDK", "TBXN"])

    def test_thong_bao_gop_tiep_nhan_dung_don(self):
        # tiep_nhan (luồng cũ «Đơn đăng ký+GT», giữ cho P11): có Thông báo gộp thì không lấy TBT lẻ của thửa đầu
        thua = [("57", "40"), ("57", "41")]
        h = self._hs(thua, {_ten(thua, "DDK"): PDF, _ten(thua, "TBXN"): PDF, "TBT 57_40.pdf": PDF})
        self.assertEqual(P.chon_file(h.files, h.thua)["tiep_nhan"], self._path(_ten(thua, "DDK")))

    def test_hai_file_du_thua_khac_noi_dung_khong_chon_nhom_tach(self):
        # 2 file ghi đủ bộ thửa (57.40 / 057.40 cùng khoá) mà khác dung lượng → không chọn bừa, kể cả khi bên cạnh có
        # nhóm bản tách hợp lệ cùng dung lượng: nội dung đã mâu thuẫn, người dùng dọn thư mục rồi chạy
        thua = [("57", "40"), ("57", "41")]
        h = self._hs(thua, {_ten(thua, "DDK"): PDF, _ten(thua, "TBXN"): PDF + b"1\n",
                            "KH 2959.07498.057.40-57.41.TBXN.pdf": PDF + b"22\n",
                            _ten(thua[:1], "TBXN"): PDF, _ten(thua[1:], "TBXN"): PDF})
        r = P.chon_file(h.files, h.thua)["kh"]["TBXN"]
        self.assertEqual(r["chosen"], "")
        self.assertIn("khác nội dung", r["label"])
        self.assertTrue(any("khác nội dung" in m for m in _msg(h, "P01")), _msg(h, "P01"))
        self.assertEqual([f["kind"] for f in engine.ordered_scan_files(h)], ["DDK"])

    def test_tbxn_ten_khac_da_bao_p07_khong_p04_trung(self):
        # TBXN tên khác cạnh «KH ….TBXN.pdf» đã chọn: chỉ báo P07 (app chỉ đẩy file KH), không thêm P04 cho cùng file
        thua = [("57", "40")]
        h = self._hs(thua, {_ten(thua, "DDK"): PDF, _ten(thua, "TBXN"): PDF, "TBXN_07498_signed.pdf": PDF + b"cu\n"})
        self.assertTrue(any("TBXN_07498_signed.pdf" in m for m in _msg(h, "P07")), _msg(h, "P07"))
        self.assertFalse(any("TBXN_07498_signed.pdf" in m for m in _msg(h, "P04")), _msg(h, "P04"))

    def test_tbxn_chua_ky_ngoai_p07_van_canh_bao_p04(self):
        # «KH ….TBXN_signed.pdf» được chọn: TBXN chưa ký tên khác không vào P07 → vẫn P04 «không giống bộ thửa»
        thua = [("57", "40")]
        h = self._hs(thua, {_ten(thua, "DDK"): PDF, _ten(thua, "TBXN", duoi="_signed.pdf"): PDF,
                            "TBXN cu.pdf": PDF + b"cu\n"})
        self.assertFalse(any("TBXN cu.pdf" in m for m in _msg(h, "P07")), _msg(h, "P07"))
        self.assertTrue(any("tên file TBXN cu.pdf không giống bộ thửa" in m for m in _msg(h, "P04")), _msg(h, "P04"))

    def test_ten_ghi_thua_ngoai_ho_so_thi_chan(self):
        thua = [("57", "40")]
        h = self._hs(thua, {"KH 2959.07498.57.40-99.9.DDK.pdf": PDF, _ten(thua, "TBXN"): PDF})
        self.assertIn("P05", _p(h, BLOCK))
        self.assertTrue(any("99_9" in m for m in _msg(h, "P05")), _msg(h, "P05"))
        self.assertTrue(any("thiếu file Đơn đăng ký (" in m for m in _msg(h, "P01")), _msg(h, "P01"))
        self.assertNotIn("DDK", [f["kind"] for f in engine.ordered_scan_files(h)])

    def test_so_dinh_danh_khac_canh_bao_p13(self):
        thua = [("57", "40")]
        ma = "KH 2959.07777."
        h = self._hs(thua, {_ten(thua, "DDK", ma): PDF, _ten(thua, "TBXN", ma): PDF})
        self.assertEqual(_p(h, BLOCK), [])
        self.assertEqual(_p(h, WARN), ["P13"])
        self.assertIn("2 file có số định danh khác KH 2959.07498", _msg(h, "P13")[0])

    def test_ten_qua_200_ky_tu_canh_bao_p12(self):
        """Giới hạn tên 200 ký tự tính cả «.pdf» (file không cần có thật – chỉ xét tên)."""
        base = [("57", str(1000 + i)) for i in range(21)]
        for cuoi, dai, p12 in ((("570", "10000"), 200, 0), (("5700", "10000"), 201, 1)):
            thua = base + [cuoi]
            names = [_ten(thua, "DDK"), _ten(thua, "TBXN")]
            self.assertEqual(len(names[1]), dai)
            h = _hoso("9202", thua)
            h.files = [{"raw": n, "kind": P.file_info(n)["kind"], "path": os.path.join("khong_co", n),
                        "src": "dir", "signed": False} for n in names]
            _check(h)
            self.assertEqual(_p(h, WARN).count("P12"), p12, h.issues)
            if p12:
                self.assertIn(f"dài {dai} ký tự (quá 200", _msg(h, "P12")[0])


class ThuMucKhTest(unittest.TestCase):
    """Quét thư mục đợt kiểu 03/12: «TB WORD …», «TB PDF …» và «<Thôn> <dd.mm>» cùng có «TB <số>»."""

    def setUp(self):
        self.root = tempfile.mkdtemp(prefix="vbdlis_kh_dot_")
        self.t1 = [("57", "40"), ("57", "41")]
        self.t2 = [("58", "3")]
        for tb, thua in (("9201", self.t1), ("9202", self.t2)):
            _touch(os.path.join(self.root, WORD, f"TB {tb}", _ten(thua, "TBXN", duoi=".docx")), b"PK\x03\x04")
            _touch(os.path.join(self.root, PDFD, f"TB {tb}", _ten(thua, "TBXN")))
            _touch(os.path.join(self.root, THON, f"TB {tb}", _ten(thua, "DDK")))
            _touch(os.path.join(self.root, THON, f"TB {tb}", _ten(thua, "TBXN")))

    def tearDown(self):
        shutil.rmtree(self.root, ignore_errors=True)

    def test_chon_thu_muc_thon(self):
        allf = scan_dir.find_tb_dirs_all(self.root)
        self.assertEqual(set(allf), {"9201", "9202"})
        self.assertEqual([os.path.basename(os.path.dirname(d)) for d in allf["9201"]], [THON, PDFD, WORD])
        self.assertEqual(scan_dir.find_tb_dirs(self.root)["9202"], os.path.join(self.root, THON, "TB 9202"))
        ds = Dataset(path="gia.xlsx", hoso=[_hoso("9201", self.t1), _hoso("9202", self.t2)])
        info = scan_dir.attach(ds, self.root)
        self.assertEqual((info["matched"], info["missing"]), (2, []))
        validator.validate(ds, stage_c=True)
        for h in ds.hoso:
            self.assertEqual(_p(h), [], h.issues)
        self.assertEqual([x["ten"] for x in engine.scan_docs(ds.hoso[0], S)],
                         ["KH 2959.07498.57.40-57.41.DDK", "KH 2959.07498.57.40-57.41.TBXN"])

    def test_hai_thu_muc_cung_du_file_canh_bao_p14(self):
        khac = "Thôn Mẫu B 03.12"
        _touch(os.path.join(self.root, khac, "TB 9201", _ten(self.t1, "DDK")))
        _touch(os.path.join(self.root, khac, "TB 9201", _ten(self.t1, "TBXN")))
        ds = Dataset(path="gia.xlsx", hoso=[_hoso("9201", self.t1), _hoso("9202", self.t2)])
        scan_dir.attach(ds, self.root)
        validator.validate(ds, stage_c=True)                # P14 (của attach) giữ qua validate
        h1, h2 = ds.hoso
        self.assertEqual(_p(h1, WARN), ["P14"])
        self.assertIn("có 2 thư mục «TB 9201» cùng đủ file", _msg(h1, "P14")[0])
        self.assertEqual(_p(h2), [])
        scan_dir.attach(ds, "")                             # bỏ gán thư mục → hết P14
        self.assertNotIn("P14", _p(h1))

    def test_hai_thu_muc_cung_chua_co_file_canh_bao_p14(self):
        # 2 thư mục «TB 9204» cùng chưa có file nhận ra loại (PDF lạ / chỉ .docx) → vẫn P14, không chọn thầm;
        # TB chỉ có 1 thư mục thì không P14
        t4, t5 = [("59", "1")], [("59", "2")]
        _touch(os.path.join(self.root, "Thôn A 03.12", "TB 9204", "ghi chu.pdf"))
        _touch(os.path.join(self.root, "Thôn B 03.12", "TB 9204", _ten(t4, "TBXN", duoi=".docx")), b"PK\x03\x04")
        _touch(os.path.join(self.root, "Thôn A 03.12", "TB 9205", _ten(t5, "TBXN", duoi=".docx")), b"PK\x03\x04")
        ds = Dataset(path="gia.xlsx", hoso=[_hoso("9204", t4), _hoso("9205", t5)])
        scan_dir.attach(ds, self.root)
        h4, h5 = ds.hoso
        self.assertTrue(any("có 2 thư mục «TB 9204» ngang nhau, chưa đủ file" in m for m in _msg(h4, "P14")),
                        h4.issues)
        self.assertNotIn("P14", _p(h5))

    def test_dot_truoc_ddk_va_tbt_so0(self):
        d = os.path.join(self.root, "Dot truoc", "TB 9203")
        for name in ("DDK.pdf", "TBT 57_40.pdf", "TBT 57_41.pdf"):
            _touch(os.path.join(d, name))
        h = _hoso("9203", [("057", "040"), ("057", "041")])        # Excel ghi số 0 đầu
        ds = Dataset(path="gia.xlsx", hoso=[h])
        scan_dir.attach(ds, self.root)
        validator.validate(ds, stage_c=True)
        self.assertEqual(_p(h, BLOCK), [], h.issues)
        self.assertEqual(_p(h, WARN), ["P09"], h.issues)          # «DDK.pdf» chưa ký số – cảnh báo sẵn có từ trước
        self.assertEqual([(x["ten"], x["loai"]) for x in engine.scan_docs(h, S)],
                         [("Đơn đăng ký", engine.TEN_DON), ("TBT 57_40", engine.TEN_TBXN),
                          ("TBT 57_41", engine.TEN_TBXN)])


class GiaoDienGiayToKhTest(unittest.TestCase):
    """Bảng tab «Giấy tờ» + dòng gợi ý thư mục khi thư mục TB là kiểu 03/12 (cửa sổ ẩn, chế độ Mô phỏng)."""

    @classmethod
    def setUpClass(cls):
        cls.home = tempfile.mkdtemp(prefix="vbdlis_kh_ui_")
        cls.good = tao_file_mau.write_samples(os.path.join(cls.home, "mau"))[0]

    @classmethod
    def tearDownClass(cls):
        shutil.rmtree(cls.home, ignore_errors=True)

    def setUp(self):
        self._old_home = os.environ.get("VBDLIS_AUTO_HOME")
        os.environ["VBDLIS_AUTO_HOME"] = self.home
        p = config.settings_path()
        if os.path.exists(p):
            os.remove(p)
        self._patches = [mock.patch.object(ui.messagebox, n, return_value=False)
                         for n in ("showinfo", "showwarning", "showerror", "askyesno", "askokcancel")]
        self._patches.append(mock.patch.object(ui.filedialog, "askdirectory", return_value=""))
        for pt in self._patches:
            pt.start()
        self.app = ui.App()
        self.app.withdraw()
        self.app.update_idletasks()

    def tearDown(self):
        try:
            for a in self.app.tk.splitlist(self.app.tk.call("after", "info")):
                self.app.tk.call("after", "cancel", a)
            self.app.destroy()
        except Exception:
            pass
        for pt in reversed(self._patches):
            pt.stop()
        if self._old_home is None:
            os.environ.pop("VBDLIS_AUTO_HOME", None)
        else:
            os.environ["VBDLIS_AUTO_HOME"] = self._old_home

    def _rows(self):
        """Các dòng bảng «Giấy tờ» như người dùng thấy (ký hiệu đã qua ui.G: ✓ → √, ⚠ → ▲)."""
        self.app._fill_gt()
        tv = self.app.t_gt["tv"]
        return [tuple(str(v) for v in tv.item(i, "values")) for i in tv.get_children()]

    def _set(self, scan):
        self.assertTrue(self.app.set_scan_dir(scan, force=True, warn_invalid=False))
        self.app.update_idletasks()
        return self.app.v_dir_hint.get()

    def test_thu_muc_kh_du_file_ban_tach_va_tbt_thua(self):
        app = self.app
        app.load_file(self.good)
        scan = os.path.join(self.home, "dot_0312")
        hs = app.ds.hoso
        n = len(hs)
        nhieu = next(h for h in hs if len(h.thua) >= 2)       # hồ sơ nhiều thửa → thử bản tách
        tn = [(t["so_to"], t["so_thua"]) for t in nhieu.thua]
        for h in hs:
            thua = [(t["so_to"], t["so_thua"]) for t in h.thua]
            _touch(os.path.join(scan, PDFD, f"TB {h.tb}", _ten(thua, "TBXN")))
            _touch(os.path.join(scan, THON, f"TB {h.tb}", _ten(thua, "DDK")))
            _touch(os.path.join(scan, THON, f"TB {h.tb}", _ten(thua, "TBXN")))

        # 1. Mọi TB đủ «KH ….DDK.pdf» + «KH ….TBXN.pdf» → đủ file, file KH hiện «✓ Có» (không «Chưa dùng được»)
        hint = self._set(scan)
        self.assertIn(f"{n}/{n} TB đủ file", hint)
        got = self._rows()
        self.assertFalse([r for r in got if r[2] == "(thiếu)"], got)
        kh = [r for r in got if os.path.basename(r[2]).startswith(KH)]
        self.assertEqual(len(kh), 2 * n, got)
        self.assertEqual({r[3] for r in kh}, {ui.G("✓ Có")}, kh)
        self.assertTrue(all(os.path.dirname(os.path.dirname(r[2])).endswith(THON) for r in kh), kh)

        # 2. Thông báo hồ sơ nhiều thửa chia 2 bản tách giống hệt nhau + 1 «TBT» thừa → vẫn đủ file
        d = os.path.join(scan, THON, f"TB {nhieu.tb}")
        os.remove(os.path.join(d, _ten(tn, "TBXN")))
        a, b = _ten(tn[:1], "TBXN"), _ten(tn[1:], "TBXN")
        _touch(os.path.join(d, a), PDF + b"%chung\n")
        _touch(os.path.join(d, b), PDF + b"%chung\n")
        tbt = f"TBT {tn[0][0]}_{tn[0][1]}.pdf"
        _touch(os.path.join(d, tbt))
        hint = self._set(scan)
        self.assertIn(f"{n}/{n} TB đủ file", hint)
        by = {os.path.basename(r[2]): r[3] for r in self._rows() if r[0] == nhieu.tb}
        self.assertEqual(by[a], ui.G("✓ Có"), by)
        self.assertEqual(by[b], ui.G("✓ Bản tách / bản trùng – cùng nội dung, không đẩy lại"), by)
        self.assertEqual(by[tbt], ui.G("⚠ Không dùng – đã có Thông báo gộp (P04)"), by)
        self.assertNotIn("(thiếu)", by)

        # 3. Hai bản tách khác nội dung, còn «TBT» thửa đầu → app lùi về TBT nhưng vẫn thiếu thửa sau: báo cả lý do
        #    nhóm KH (khác nội dung) lẫn TBT còn thiếu; 2 bản tách «Chưa dùng được», TBT «Có»
        _touch(os.path.join(d, b), PDF + b"%khac noi dung\n")
        hint = self._set(scan)
        self.assertIn(f"{n - 1}/{n} TB đủ file", hint)
        rows = [r for r in self._rows() if r[0] == nhieu.tb]
        by = {os.path.basename(r[2]): r[3] for r in rows}
        self.assertEqual((by[a], by[b]), (ui.G("⚠ Chưa dùng được – xem cảnh báo"),) * 2, by)
        self.assertEqual(by[tbt], ui.G("✓ Có"), by)
        thieu = [r[1] for r in rows if r[2] == "(thiếu)"]
        self.assertEqual(len(thieu), 2, rows)
        self.assertIn("khác nội dung", thieu[0])
        self.assertEqual(thieu[1], f"Thông báo thửa {tn[1][0]}_{tn[1][1]} (TBT {tn[1][0]}_{tn[1][1]}.pdf)")

        # 4. Bỏ «TBT» thừa → chỉ còn 1 dòng thiếu: Thông báo dùng được (khác nội dung)
        os.remove(os.path.join(d, tbt))
        hint = self._set(scan)
        self.assertIn(f"{n - 1}/{n} TB đủ file", hint)
        rows = [r for r in self._rows() if r[0] == nhieu.tb]
        thieu = [r[1] for r in rows if r[2] == "(thiếu)"]
        self.assertEqual(len(thieu), 1, rows)
        self.assertIn("khác nội dung", thieu[0])


if __name__ == "__main__":
    unittest.main()
