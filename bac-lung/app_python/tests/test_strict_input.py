"""Kiểm đầu vào từng cột: dữ liệu lỗi → TB bị bỏ (không nhập), TB đủ dữ liệu vẫn chạy.

Chỉ dùng dữ liệu giả (NGUYỄN VĂN GIẢ / TRẦN THỊ MẪU, TB 9101–9104, CCCD 0000900000xx).
Chạy: python -m unittest -v
"""
import csv
import os
import tempfile
import unittest

HOME = tempfile.mkdtemp(prefix="vbdlis_strict_")
os.environ.setdefault("VBDLIS_AUTO_HOME", HOME)

from vbdlis_auto import excel_io, parsing as P, validator  # noqa: E402
from vbdlis_auto.models import BLOCK, WARN, Dataset, HoSo  # noqa: E402

CHU_OK = "NGUYỄN VĂN GIẢ; 000090000001"          # CCCD giả → 1990, Nam
THUA_OK = "12.345; 200; LUC"


def hoso(tb="9101", chu=(CHU_OK,), thua=(THUA_OK,), dia_chi="Thôn Giả, Phường Việt Yên",
         sbn="", nop="", chung=None):
    h = HoSo(tb=tb, row=2, rows=[2])
    h.dia_chi = dia_chi
    for ln in chu:
        p, notes = P.parse_chu(ln)
        p["_notes"] = notes
        h.chu.append(p)
    h.thua = [P.parse_thua(ln) for ln in thua]
    h.so_bien_nhan_raw = sbn
    h.nguoi_nop_raw = nop
    h.chung = dict(chung or {})
    return h


def check(*hs):
    ds = Dataset(path="gia.xlsx")
    ds.hoso = list(hs)
    validator.validate(ds)
    return ds


def codes(h, level=BLOCK):
    return {i.code for i in h.issues if i.level == level}


class TestBase(unittest.TestCase):
    def test_hoso_chuan_khong_loi(self):
        h = hoso()
        check(h)
        self.assertFalse(h.blocked, [i.line() for i in h.issues])


class TestChu(unittest.TestCase):
    def test_phan_khong_doc_duoc(self):
        h = hoso(chu=("NGUYỄN VĂN GIẢ; 000090000001; Thôn Giả",))   # thiếu «đc:»
        check(h)
        self.assertIn("C11", codes(h))

    def test_thong_bao_che_so_giay_to(self):
        h = hoso(chu=("NGUYỄN VĂN GIẢ; 000090000001; xx 000090000009",))
        check(h)
        msg = " ".join(i.line() for i in h.issues if i.code == "C11")
        self.assertTrue(msg)
        self.assertNotIn("000090000009", msg)

    def test_ho_ten_co_so(self):
        h = hoso(chu=("NGUYỄN VĂN GIẢ 2; 000090000001",))
        check(h)
        self.assertIn("C12", codes(h))

    def test_ho_ten_mot_chu(self):
        h = hoso(chu=("GIẢ; 000090000001",))
        check(h)
        self.assertIn("C12", codes(h))

    def test_cccd_9_so(self):
        h = hoso(chu=("TRẦN THỊ MẪU; 000090001; 1990; Nữ; CCCD",))
        check(h)
        self.assertIn("C13", codes(h))

    def test_cccd_the_ky_tuong_lai(self):
        h = hoso(chu=("NGUYỄN VĂN GIẢ; 000890000001",))            # chữ số thế kỷ 8 → năm 2390
        check(h)
        self.assertIn("C14", codes(h))

    def test_nam_sinh_tuong_lai(self):
        h = hoso(chu=("TRẦN THỊ MẪU; 000090001; 2999; Nữ; CMND",))
        check(h)
        self.assertIn("C06", codes(h))


class TestChuKhongSoGiayTo(unittest.TestCase):
    """Bắc Lũng: số giấy tờ được để trống – chỉ cảnh báo, Nhập đơn nhận chủ theo họ tên."""

    def test_khong_so_chi_canh_bao(self):
        h = hoso(chu=("NGUYỄN VĂN GIẢ; 1960; Nam",))
        check(h)
        self.assertFalse(h.blocked, [i.line() for i in h.issues])
        self.assertIn("C02", codes(h, WARN))

    def test_khong_so_phai_co_gioi_tinh(self):
        h = hoso(chu=("NGUYỄN VĂN GIẢ; 1960",))
        check(h)
        self.assertIn("C07", codes(h))

    def test_trung_ten_khong_so_bi_chan(self):
        h = hoso(chu=("NGUYỄN VĂN GIẢ; 1960; Nam", "NGUYỄN VĂN GIẢ; 1985; Nam"))
        check(h)
        self.assertIn("C09", codes(h))

    def test_trung_ten_co_so_ca_hai_khong_chan(self):
        h = hoso(chu=("NGUYỄN VĂN GIẢ; 000090000001", "NGUYỄN VĂN GIẢ; 000085000002"))
        check(h)
        self.assertNotIn("C09", codes(h))

    def test_nguoi_nop_khong_so_khong_gioi_tinh(self):
        h = hoso(nop="TRẦN THỊ MẪU")
        check(h)
        self.assertFalse(any(i.where == "Người nộp" and i.code in ("C02", "C07") for i in h.issues))


class TestNguoiNop(unittest.TestCase):
    def test_nguoi_nop_kiem_nhu_chu(self):
        h = hoso(nop="TRẦN THỊ MẪU; 0000900000123")                # 13 số
        check(h)
        self.assertIn("C02", codes(h))
        self.assertTrue(any(i.where == "Người nộp" for i in h.issues))

    def test_nguoi_nop_thieu_khong_bao_2_lan(self):
        # Bắc Lũng: người nộp chỉ cần họ tên (CCCD bỏ trống) → không T09, không C02
        h = hoso(nop="TRẦN THỊ MẪU")
        check(h)
        self.assertNotIn("T09", codes(h))
        self.assertNotIn("C02", codes(h))

    def test_nguoi_nop_dung(self):
        h = hoso(nop="TRẦN THỊ MẪU; 000190000002")                # CCCD giả → 1990, Nữ
        check(h)
        self.assertFalse(h.blocked, [i.line() for i in h.issues])


class TestThua(unittest.TestCase):
    def test_phan_khong_doc_duoc(self):
        h = hoso(thua=("12.345; 200; LUC; abc xyz",))
        check(h)
        self.assertIn("D08", codes(h))

    def test_dien_tich_bang_0(self):
        h = hoso(thua=("12.345; 0; LUC",))
        check(h)
        self.assertIn("D09", codes(h))

    def test_so_thua_0(self):
        h = hoso(thua=("12.0; 200; LUC",))
        check(h)
        self.assertIn("D01", codes(h))

    def test_mdsd_sai_dang(self):
        h = hoso(thua=("12.345; 200",), chung={"mdsd": "Lúa 2 vụ"})
        check(h)
        self.assertIn("D10", codes(h))

    def test_mdsd_la_chi_canh_bao(self):
        h = hoso(thua=("12.345; 200; XYZ",))
        check(h)
        self.assertIn("D11", codes(h, WARN))
        self.assertFalse(h.blocked, [i.line() for i in h.issues])

    def test_thoi_han_sai_dang(self):
        h = hoso(chung={"thoi_han": "khoảng 50"})
        check(h)
        self.assertIn("D12", codes(h))

    def test_thoi_han_dung(self):
        for th in ("50 năm", "Lâu dài", "31/12/2070", "Đến ngày 31/12/2070"):
            h = hoso(chung={"thoi_han": th})
            check(h)
            self.assertNotIn("D12", codes(h), th)

    def test_thoi_han_ngay_khong_co(self):
        h = hoso(chung={"thoi_han": "31/02/2070"})
        check(h)
        self.assertIn("D12", codes(h))

    def test_dat_o_bo_qua_thoi_han_chung(self):
        h = hoso(thua=("12.345; 200; ONT",), chung={"thoi_han": "khoảng 50"})
        check(h)
        self.assertNotIn("D12", codes(h))                          # đất ở luôn Lâu dài

    def test_nguon_goc_rac(self):
        h = hoso(chung={"nguon_goc": "123"})
        check(h)
        self.assertIn("D13", codes(h))


class TestTb(unittest.TestCase):
    def test_so_tb_khong_phai_so(self):
        h = hoso(tb="91A1")
        check(h)
        self.assertIn("T10", codes(h))

    def test_dia_chi_qua_ngan(self):
        h = hoso(dia_chi="12")
        check(h)
        self.assertIn("T11", codes(h))


class TestBoTbLoi(unittest.TestCase):
    def test_tb_loi_bi_bo_tb_dung_van_chay(self):
        ds = check(hoso(tb="9101"), hoso(tb="9102", thua=("12.346; 0; LUC",)))
        self.assertEqual(validator.can_run(ds), (True, ""))
        self.assertEqual([h.tb for h in ds.hoso if h.blocked], ["9102"])

    def test_tat_ca_loi_thi_khong_chay(self):
        ds = check(hoso(tb="9101", dia_chi=""))
        ok, why = validator.can_run(ds)
        self.assertFalse(ok)
        self.assertIn("đều sai/thiếu", why)


class TestDongNoiTiep(unittest.TestCase):
    def _csv(self, rows):
        d = tempfile.mkdtemp(prefix="vbdlis_csv_")
        p = os.path.join(d, "gia.csv")
        with open(p, "w", encoding="utf-8-sig", newline="") as f:
            w = csv.writer(f)
            w.writerow(["Số TB", "Số biên nhận", "Địa chỉ", "Chủ sử dụng", "Thửa đất"])
            w.writerows(rows)
        ds = excel_io.load(p)
        validator.validate(ds)
        return ds

    def test_dong_noi_tiep_ghi_khac(self):
        ds = self._csv([
            ["9101", "12.345-12.346", "Thôn Giả, Phường Việt Yên", CHU_OK, "12.345; 200; LUC"],
            ["", "12.999", "", "", "12.346; 150; LUC"],
        ])
        self.assertIn("T12", codes(ds.hoso[0]))

    def test_dong_noi_tiep_de_trong_la_dung(self):
        ds = self._csv([
            ["9101", "12.345-12.346", "Thôn Giả, Phường Việt Yên", CHU_OK, "12.345; 200; LUC"],
            ["", "", "", "", "12.346; 150; LUC"],
        ])
        self.assertFalse(ds.hoso[0].blocked, [i.line() for i in ds.hoso[0].issues])


if __name__ == "__main__":
    unittest.main()
