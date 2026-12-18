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
    sbn = f"KH 2959.07777.{so_to}.{so_thua}"
    return HoSo(tb=tb, row=2, so_bien_nhan=sbn, so_bien_nhan_raw=sbn, dia_chi="Phường Giả",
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
        _touch(os.path.join(r, "TB 9101", "GIAY TO_07498_signed.pdf"))                  # Bắc Lũng: Giấy tờ
        _touch(os.path.join(r, "Noi dong", "CHUACOGIAY_07498_12_345-TB_signed.pdf"))   # thông báo thửa để chung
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
        self.assertEqual(sorted(f["kind"] for f in h1.files), ["DDK", "GT", "TBT", "TBXN"])
        self.assertTrue(any(i.code == "P06" and i.level == WARN for i in h1.issues))
        self.assertTrue(any(i.code == "P08" for i in self.ds.file_issues))

        validator.validate(self.ds, stage_c=True)
        codes = {h.tb: {i.code for i in h.issues if i.level == BLOCK} for h in self.ds.hoso}
        self.assertNotIn("P01", codes["9101"])
        self.assertTrue(any(i.code == "P06" for i in h1.issues), "validate() không được xóa P06")
        self.assertIn("P01", codes["9102"])           # thiếu Giấy tờ / Thông báo thửa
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
        self.assertEqual(h.files[0]["raw"], "x")
        self.assertFalse(any(f.get("src") == "dir" for f in h.files))       # không gắn file thư mục TB
        self.assertEqual([f["kind"] for f in h.files[1:]], ["TBT"])          # chỉ bổ sung thông báo thửa

    def test_normalize_dir_input(self):
        self.assertEqual(scan_dir.normalize_dir_input(""), "")
        self.assertEqual(scan_dir.normalize_dir_input('  "C:\\Temp\\TB 9101"  '), os.path.normpath(r"C:\Temp\TB 9101"))
        self.assertEqual(scan_dir.normalize_dir_input("'C:\\Temp\\lo 1'"), os.path.normpath(r"C:\Temp\lo 1"))
        self.assertEqual(scan_dir.normalize_dir_input("file:///C:/Temp/lo%201"), os.path.normpath(r"C:\Temp\lo 1"))

    def test_find_single_tb_dir_and_preview(self):
        single = os.path.join(self.root, "TB 9101")
        self.assertEqual(scan_dir.find_tb_dirs(single), {"9101": os.path.abspath(single)})
        self.assertEqual(scan_dir.find_tb_dirs(os.path.join(self.root, "khong_ton_tai")), {})
        prev = scan_dir.scan_preview(self.root)
        self.assertEqual(list(prev.keys()), ["9101", "9102", "9103", "9999"])
        self.assertEqual(sorted(f["kind"] for f in prev["9101"]), ["DDK", "GT", "TBXN"])
        self.assertEqual([f["kind"] for f in prev["9102"]], ["DDK"])


class ScanDirUiTest(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.mkdtemp(prefix="vbdlis_ui_scan_")
        self._old_home = os.environ.get("VBDLIS_AUTO_HOME")
        os.environ["VBDLIS_AUTO_HOME"] = os.path.join(self.tmp, "home")
        self.scan_root = os.path.join(self.tmp, "ky_so")
        _touch(os.path.join(self.scan_root, "TB 9101", "KH 2959.07777.12.345.DDK.pdf"))
        _touch(os.path.join(self.scan_root, "TB 9101", "KH 2959.07777.12.345.TBXN.pdf"))
        _touch(os.path.join(self.scan_root, "TB 9102", "KH 2959.07777.12.346.DDK.pdf"))
        from vbdlis_auto import tao_file_mau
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

    def test_set_scan_dir_before_and_after_excel_and_clear(self):
        app = self.app
        # Dán đường dẫn có ngoặc kép Windows khi chưa nạp Excel → xem trước ở tab Giấy tờ
        self.assertTrue(app.set_scan_dir(f'"{self.scan_root}"', force=True, warn_invalid=False))
        self.assertEqual(app.v_dir.get(), os.path.normpath(self.scan_root))
        self.assertTrue(app.v_stage_c.get())
        app._fill_gt()
        gt_rows = [app.t_gt["tv"].item(i, "values") for i in app.t_gt["tv"].get_children()]
        self.assertEqual(len(gt_rows), 4)  # 2 TB × (DDK + TBXN)
        self.assertTrue(any(r[0] == "9101" and "DDK" in r[1] and r[2].endswith(".DDK.pdf") for r in gt_rows))

        # Nạp Excel → tự ghép & lọc file theo TB trong Excel
        app.load_file(self.excel)
        h9101 = app._hoso("9101")
        h9102 = app._hoso("9102")
        self.assertEqual(sorted(f["kind"] for f in h9101.files), ["DDK", "TBXN"])
        self.assertEqual([f["kind"] for f in h9102.files], ["DDK"])

        # Đường dẫn không tồn tại (warn_invalid=False) → không ghi đè scan_dir đang đúng
        self.assertFalse(app.set_scan_dir(os.path.join(self.tmp, "khong_co"), warn_invalid=False))
        self.assertEqual(app.settings.scan_dir, os.path.normpath(self.scan_root))

        # Bỏ thư mục → xóa đường dẫn, tắt giai đoạn C, gỡ file đã gắn từ thư mục
        app._clear_dir()
        self.assertEqual(app.v_dir.get(), "")
        self.assertFalse(app.v_stage_c.get())
        self.assertEqual(app._hoso("9101").files, [])


if __name__ == "__main__":
    unittest.main()
