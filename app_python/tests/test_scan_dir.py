"""Gán thư mục hồ sơ quét (dữ liệu giả, TB 9101–9104)."""
import os
import shutil
import tempfile
import unittest

from vbdlis_auto import scan_dir, validator
from vbdlis_auto.models import BLOCK, WARN, Dataset, HoSo


def _touch(path):
    os.makedirs(os.path.dirname(path), exist_ok=True)
    with open(path, "wb") as f:
        f.write(b"%PDF-1.4\n")


def _hoso(tb, so_to, so_thua):
    return HoSo(tb=tb, row=2, so_bien_nhan=f"KH 2959.07777.{so_to}.{so_thua}", dia_chi="Phường Giả",
                chu=[{"ho_ten": "NGUYỄN VĂN GIẢ", "so_giay_to": "000090000001", "loai_giay_to": "CCCD",
                      "nam_sinh": "1990", "gioi_tinh": "Nam", "dia_chi": "Phường Giả"}],
                thua=[{"so_to": so_to, "so_thua": so_thua, "dien_tich": "100", "mdsd": "ONT",
                       "thoi_han": "Lâu dài", "nguon_goc": "Công nhận"}])


class ScanDirTest(unittest.TestCase):
    def setUp(self):
        self.root = tempfile.mkdtemp(prefix="vbdlis_scan_")
        r = self.root
        _touch(os.path.join(r, "TB 9101", "KH 2959.07777.12.345.DDK.pdf"))
        _touch(os.path.join(r, "TB 9101", "KH 2959.07777.12.345.TBXN.pdf"))
        _touch(os.path.join(r, "TB 9101", "ghi chu.pdf"))                     # không DDK/TBXN → bỏ qua
        _touch(os.path.join(r, "lo 2", "TB_09102", "KH 2959.07777.13.1.DDK.pdf"))   # lồng 1 tầng, thiếu TBXN
        _touch(os.path.join(r, "TB 9103", "KH 2959.07777.99.9.DDK.pdf"))       # sai số biên nhận
        _touch(os.path.join(r, "TB 9103", "KH 2959.07777.14.2.TBXN.pdf"))
        _touch(os.path.join(r, "TB 9999", "KH 2959.07777.1.1.DDK.pdf"))        # không có trong Excel
        self.ds = Dataset(path="gia.xlsx", hoso=[_hoso("9101", "12", "345"), _hoso("9102", "13", "1"),
                                                  _hoso("9103", "14", "2"), _hoso("9104", "15", "3")])

    def tearDown(self):
        shutil.rmtree(self.root, ignore_errors=True)

    def test_kind_of(self):
        self.assertEqual(scan_dir.kind_of("KH 2959.07777.12.345.DDK.pdf"), "DDK")
        self.assertEqual(scan_dir.kind_of("KH 2959.07777.12.345.TBXN.pdf"), "TBXN")
        self.assertEqual(scan_dir.kind_of("Đơn đăng ký 9101.pdf"), "DDK")
        self.assertEqual(scan_dir.kind_of("Thông báo xác nhận.pdf"), "TBXN")
        self.assertEqual(scan_dir.kind_of("ddkx.pdf"), "")
        self.assertEqual(scan_dir.kind_of("ghi chu.pdf"), "")

    def test_find_tb_dirs(self):
        d = scan_dir.find_tb_dirs(self.root)
        self.assertEqual(set(d), {"9101", "9102", "9103", "9999"})
        self.assertTrue(d["9102"].endswith(os.path.join("lo 2", "TB_09102")))

    def test_attach_and_validate(self):
        info = scan_dir.attach(self.ds, self.root)
        self.assertEqual(info["dirs"], 4)
        self.assertEqual(info["matched"], 3)
        self.assertEqual(info["missing"], ["9104"])
        h1, h2, h3, h4 = self.ds.hoso
        self.assertEqual(sorted(f["kind"] for f in h1.files), ["DDK", "TBXN"])
        self.assertTrue(any(i.code == "P06" and i.level == WARN for i in h1.issues))
        self.assertTrue(any(i.code == "P08" for i in self.ds.file_issues))

        validator.validate(self.ds, stage_c=True)
        codes = {h.tb: {i.code for i in h.issues if i.level == BLOCK} for h in self.ds.hoso}
        self.assertNotIn("P01", codes["9101"])
        self.assertTrue(any(i.code == "P06" for i in h1.issues), "validate() không được xóa P06")
        self.assertIn("P01", codes["9102"])           # thiếu TBXN
        self.assertIn("P05", codes["9103"])           # số biên nhận trong tên file không khớp
        self.assertTrue(codes["9104"] & {"P01", "P02"})   # không có thư mục

    def test_reattach_clears_previous(self):
        scan_dir.attach(self.ds, self.root)
        self.assertTrue(self.ds.hoso[0].files)
        scan_dir.attach(self.ds, "")                  # bỏ thư mục → gỡ file đã gán
        self.assertFalse(any(h.files for h in self.ds.hoso))
        self.assertFalse(any(i.code == "P06" for h in self.ds.hoso for i in h.issues))
        self.assertFalse(any(i.code == "P08" for i in self.ds.file_issues))

    def test_excel_files_win(self):
        h = self.ds.hoso[0]
        h.files = [{"raw": "x", "kind": "DDK", "path": r"C:\khong_co\x.DDK.pdf"}]
        scan_dir.attach(self.ds, self.root)
        self.assertEqual(len(h.files), 1)
        self.assertEqual(h.files[0]["raw"], "x")


if __name__ == "__main__":
    unittest.main()
