"""Dữ liệu dạng đợt 2 Bắc Lũng (dữ liệu giả): Excel dọc «Dòng» = Người nộp / Chủ N / Thửa N,
thư mục «TB <số>» chứa DDK.pdf + «TBT tờ_thửa.pdf», không có file Giấy tờ."""
import os
import shutil
import tempfile
import unittest
from unittest import mock

import openpyxl

from vbdlis_auto import excel_io, parsing as P, scan_dir, validator
from vbdlis_auto.engine import RealRunner
from vbdlis_auto.models import BLOCK

HDR = ["TB", "Dòng", "Họ tên", "Ngày sinh", "Năm sinh", "Giới tính", "Loại giấy tờ", "Số giấy tờ", "Số tờ",
       "Số thửa", "Diện tích", "MĐSD", "Nguồn gốc", "Thời hạn", "Địa chỉ", "Số biên nhận", "Địa chỉ tài sản",
       "Giấy tờ", "Ghi chú"]
DC = "Thôn Giả, xã Giả, tỉnh Giả"


def _row(tb, dong, **kw):
    r = dict.fromkeys(HDR)
    r.update({"TB": tb, "Dòng": dong, "Địa chỉ": DC}, **kw)
    return [r[k] for k in HDR]


def _touch(path):
    os.makedirs(os.path.dirname(path), exist_ok=True)
    with open(path, "wb") as f:
        f.write(b"%PDF-1.4\n")


class Dot2Test(unittest.TestCase):
    def setUp(self):
        self.dir = tempfile.mkdtemp(prefix="vbdlis_dot2_")
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "DuLieu"
        ws.append(HDR)
        ws.append(_row("9901", "Người nộp", **{"Họ tên": "Nguyễn Văn Giả", "Số giấy tờ": "000090000001"}))
        ws.append(_row("9901", "Chủ 1", **{"Họ tên": "Nguyễn Văn Giả", "Ngày sinh": "01/02/1990", "Năm sinh": "1990",
                                           "Giới tính": "Nam", "Loại giấy tờ": "Căn cước công dân",
                                           "Số giấy tờ": "000090000001"}))
        ws.append(_row("9901", "Thửa 1", **{"Số tờ": "72", "Số thửa": "267", "Diện tích": "339.2", "MĐSD": "LUC"}))
        ws.append(_row("9901", "Thửa 2", **{"Số tờ": "56", "Số thửa": "582", "Diện tích": "248.5", "MĐSD": "LUC"}))
        ws.append(_row("9902", "Người nộp", **{"Họ tên": "Trần Thị Giả"}))
        ws.append(_row("9902", "Chủ 1", **{"Họ tên": "Trần Thị Giả", "Ngày sinh": "03/04/1970", "Giới tính": "Nữ",
                                           "Số giấy tờ": 90000002}))
        ws.append(_row("9902", "Thửa 1", **{"Số tờ": "15", "Số thửa": "242", "Diện tích": "100", "MĐSD": "LUC"}))
        self.xlsx = os.path.join(self.dir, "du-lieu.xlsx")
        wb.save(self.xlsx)
        root = os.path.join(self.dir, "Noi Dong")
        for tb, pairs in (("9901", ("72_267", "56_582")), ("9902", ("15_242",))):
            _touch(os.path.join(root, f"TB {tb}", "DDK.pdf"))
            for p in pairs:
                _touch(os.path.join(root, f"TB {tb}", f"TBT {p}.pdf"))
        self.root = root

    def tearDown(self):
        shutil.rmtree(self.dir, ignore_errors=True)

    def test_file_info_tbt_dot2(self):
        self.assertEqual(P.file_info("TBT 56_399.pdf")["kind"], "TBT")
        self.assertEqual((P.file_info("TBT 56_399.pdf")["to"], P.file_info("TBT 56_399.pdf")["thua"]), ("56", "399"))
        self.assertEqual(P.file_info("DDK.pdf")["kind"], "DDK")

    def test_doc_excel_doc(self):
        ds = excel_io.load(self.xlsx)
        self.assertEqual([i.code for i in ds.file_issues], [])
        self.assertEqual([h.tb for h in ds.hoso], ["9901", "9902"])
        a, b = ds.hoso
        self.assertEqual(a.rows, [2, 3, 4, 5])
        self.assertEqual(a.dia_chi, DC)
        self.assertEqual(a.nguoi_nop_raw, "Nguyễn Văn Giả; 000090000001")
        self.assertEqual(a.chu[0]["ho_ten"], "NGUYỄN VĂN GIẢ")
        self.assertEqual((a.chu[0]["nam_sinh"], a.chu[0]["gioi_tinh"]), ("1990", "Nam"))
        self.assertEqual([(t["so_to"], t["so_thua"], t["dien_tich_raw"], t["mdsd"]) for t in a.thua],
                         [("72", "267", "339.2", "LUC"), ("56", "582", "248.5", "LUC")])
        self.assertEqual(b.chu[0]["nam_sinh"], "1970")          # Năm sinh trống → lấy năm của Ngày sinh
        self.assertTrue(b.chu[0]["_numeric_cell"])              # Số giấy tờ lưu dạng số → C03/C04 bắt

    def test_validate_hai_lan_khong_bao_D12(self):
        ds = excel_io.load(self.xlsx)
        scan_dir.attach(ds, self.root)
        validator.validate(ds)
        validator.validate(ds, stage_c=True)
        self.assertFalse([i.code for i in ds.all_issues() if i.code == "D12"])
        self.assertEqual(ds.hoso[0].thua[0]["thoi_han"], P.THOI_HAN_MAC_DINH)

    def test_thieu_giay_to_chi_canh_bao(self):
        """v44: app không đẩy file Giấy tờ → mặc định không nhắc P10. Bật lại validator.KIEM_FILE_GIAY_TO thì P10
        (chỉ cảnh báo, không chặn) như bản trước."""
        ds = excel_io.load(self.xlsx)
        scan_dir.attach(ds, self.root)
        validator.validate(ds, stage_c=True)
        a = ds.hoso[0]
        self.assertFalse([i for i in a.issues if i.level == BLOCK], [i.line() for i in a.issues])
        self.assertNotIn("P10", [i.code for i in a.issues])
        with mock.patch.object(validator, "KIEM_FILE_GIAY_TO", True):
            ds = excel_io.load(self.xlsx)
            scan_dir.attach(ds, self.root)
            validator.validate(ds, stage_c=True)
            a = ds.hoso[0]
            self.assertFalse([i for i in a.issues if i.level == BLOCK], [i.line() for i in a.issues])
            self.assertIn("P10", [i.code for i in a.issues])
        docs = RealRunner._docs_giay_to(type("S", (), {"s": type("C", (), {
            "loai_hsq_don": "Đơn", "loai_hsq_giay_to": "GT", "loai_hsq_thong_bao": "TB"})()})(), a)
        self.assertEqual([d["name"] for d in docs], ["ĐƠN ĐĂNG KÝ", "THÔNG BÁO THỬA 72_267", "THÔNG BÁO THỬA 56_582"])

    def test_tiep_nhan_thieu_file(self):
        """v44: Tiếp nhận không đính kèm file (như Việt Yên) → chưa gán thư mục TB vẫn không có P11. Luật P11 cũ
        giữ lại sau cờ validator.KIEM_FILE_TIEP_NHAN."""
        ds = excel_io.load(self.xlsx)                       # chưa gán thư mục TB
        validator.validate(ds, stage_a=True)
        self.assertFalse([i for h in ds.hoso for i in h.issues if i.code == "P11"])
        with mock.patch.object(validator, "KIEM_FILE_TIEP_NHAN", True):
            ds = excel_io.load(self.xlsx)                   # chưa gán thư mục TB
            ds.hoso[1].so_bien_nhan = "749812026009902"     # app đã lưu SBN ở lần chạy trước
            validator.validate(ds, stage_a=True)
            self.assertIn("P11", [i.code for i in ds.hoso[0].issues])
            self.assertNotIn("P11", [i.code for i in ds.hoso[1].issues])
            self.assertEqual(ds.hoso[1].so_bien_nhan, "749812026009902")
            ds = excel_io.load(self.xlsx)
            scan_dir.attach(ds, self.root)
            validator.validate(ds, stage_a=True)
            self.assertFalse([i for h in ds.hoso for i in h.issues if i.code == "P11"])
        self.assertTrue(P.chon_file(ds.hoso[0].files, ds.hoso[0].thua)["tiep_nhan"].endswith("TBT 72_267.pdf"))

    def test_xuat_ghi_so_bien_nhan(self):
        ds = excel_io.load(self.xlsx)
        ds.hoso[0].so_bien_nhan = "749812026009901"
        out = excel_io.export(ds, os.path.join(self.dir, "kq.xlsx"))
        ws = openpyxl.load_workbook(out)["DuLieu"]
        self.assertEqual(ws.cell(row=2, column=HDR.index("Số biên nhận") + 1).value, "749812026009901")


if __name__ == "__main__":
    unittest.main()
