"""Kiểm thử các fix R14–R21 (data fixer). Chạy: python -m unittest -v"""
import os
import tempfile
import unittest

HOME = tempfile.mkdtemp(prefix="vbdlis_fixdata_")
os.environ.setdefault("VBDLIS_AUTO_HOME", HOME)

from vbdlis_auto import parsing as P, excel_io, validator  # noqa: E402
from vbdlis_auto.models import BLOCK, FIX, Dataset, HoSo, Issue  # noqa: E402


# ---------------------------------------------------------------- helpers

def _make_hoso(tb="9101", chu=None, thua=None, sbn_raw="", nguoi_nop_raw="", dia_chi="12 Lê Lợi"):
    h = HoSo(tb=tb, row=2)
    h.rows = [2]
    h.dia_chi = dia_chi
    if chu is not None:
        h.chu = chu
    if thua is not None:
        h.thua = thua
    h.so_bien_nhan_raw = sbn_raw
    h.nguoi_nop_raw = nguoi_nop_raw
    return h


def _validate_hoso(h):
    ds = Dataset(path="fake.xlsx")
    ds.hoso = [h]
    validator.validate(ds)
    return ds


def _codes(ds):
    return {i.code for i in ds.all_issues()}


# ---------------------------------------------------------------- R14: parse_file_line nhận ra DDK:/TBXN:

class TestR14ParseFileLine(unittest.TestCase):
    def test_ddk_prefix_recognised(self):
        r = P.parse_file_line("DDK: D:\\ho_so\\9101_12.345.pdf")
        self.assertEqual(r["kind"], "DDK")
        self.assertIn("9101_12.345.pdf", r["path"])

    def test_tbxn_prefix_recognised(self):
        r = P.parse_file_line("TBXN: D:\\ho_so\\tbxn_9101.pdf")
        self.assertEqual(r["kind"], "TBXN")

    def test_lowercase_ddk(self):
        r = P.parse_file_line("ddk: C:\\thu muc\\file.pdf")
        self.assertEqual(r["kind"], "DDK")

    def test_drive_letter_not_misidentified(self):
        # "D:\\path\\file.pdf" — ký tự ổ đĩa không được nhận là DDK
        r = P.parse_file_line("D:\\path\\file.pdf")
        self.assertEqual(r["kind"], "")

    def test_no_prefix_kind_empty(self):
        r = P.parse_file_line("C:\\ho_so\\9101.pdf")
        self.assertEqual(r["kind"], "")


# ---------------------------------------------------------------- R15: ONT/CLN và CLN/ONT

class TestR15OntClnSlash(unittest.TestCase):
    def test_parse_thua_ont_slash_cln(self):
        t = P.parse_thua("12.345; 150; ONT/CLN")
        self.assertEqual(t.get("mdsd"), "ONT+CLN", t)

    def test_parse_thua_cln_slash_ont(self):
        t = P.parse_thua("12.345; 150; CLN/ONT")
        self.assertEqual(t.get("mdsd"), "CLN+ONT", t)

    def test_resolve_mdsd_ont_slash_cln_becomes_odt(self):
        t = P.parse_thua("12.345; 150; ONT/CLN")
        P.resolve_mdsd(t, {})
        self.assertEqual(t["mdsd"], "ONT")          # Bắc Lũng: đất ở nông thôn điền ONT
        self.assertEqual(t["thoi_han"], P.THOI_HAN_DAT_O)
        self.assertEqual(t["nguon_goc"], P.NGUON_GOC_DAT_O)

    def test_d05_fires_for_ont_slash_cln(self):
        chu = [{"ho_ten": "NGUYỄN VĂN GIẢ", "so_giay_to": "000090000012",
                "dia_chi": "12 Lê Lợi", "_numeric_cell": False, "_notes": []}]
        thua = [P.parse_thua("12.345; 150; ONT/CLN")]
        h = _make_hoso(sbn_raw="KH 2959.07777.12.345", chu=chu, thua=thua)
        ds = _validate_hoso(h)
        self.assertIn("D05", _codes(ds), ds.all_issues())


# ---------------------------------------------------------------- R16: T05 không giả dương khi D01 đã bắn

class TestR16T05NoFalsePositiveWithD01(unittest.TestCase):
    def test_t05_not_fired_alongside_d01(self):
        # thửa thiếu tờ/thửa → D01 phải bắn, T05 không được bắn thêm
        chu = [{"ho_ten": "TRẦN THỊ MẪU", "so_giay_to": "000195000001",
                "dia_chi": "12 Lê Lợi", "_numeric_cell": False, "_notes": []}]
        thua_bad = P.parse_thua("abc; 150; CLN")   # cặp tờ.thửa không tách được
        h = _make_hoso(sbn_raw="KH 2959.07777.12.345", chu=chu, thua=[thua_bad])
        ds = _validate_hoso(h)
        codes = _codes(ds)
        self.assertIn("D01", codes, codes)
        self.assertNotIn("T05", codes, codes)


# ---------------------------------------------------------------- R17: norm_area trả D03 cho '1.225.5'

class TestR17NormAreaAmbiguous(unittest.TestCase):
    def test_1_225_5_returns_d03(self):
        v, err = P.norm_area("1.225.5")
        self.assertIsNone(v)
        self.assertEqual(err, "D03")

    def test_1_225_50_returns_d03(self):
        v, err = P.norm_area("1.225.50")
        self.assertIsNone(v)
        self.assertEqual(err, "D03")

    def test_normal_thousands_still_d03(self):
        v, err = P.norm_area("1.225")
        self.assertIsNone(v)
        self.assertEqual(err, "D03")

    def test_valid_decimal_ok(self):
        v, err = P.norm_area("1225.5")
        self.assertEqual(v, "1225.5")
        self.assertIsNone(err)


# ---------------------------------------------------------------- R18: thời hạn dạng ngày dd/mm/yyyy

class TestR18ThoiHanDateFormat(unittest.TestCase):
    def test_date_thoi_han_recognised(self):
        t = P.parse_thua("12.345; 150; CLN; 31/12/2043")
        self.assertEqual(t.get("thoi_han"), "31/12/2043", t)
        self.assertNotIn("31/12/2043", t.get("khac", []))

    def test_date_not_duplicated_in_khac(self):
        t = P.parse_thua("12.345; 150; CLN; 01/01/2050")
        self.assertEqual(t.get("thoi_han"), "01/01/2050")

    def test_lau_dai_still_works(self):
        t = P.parse_thua("12.345; 150; ONT; Lâu dài")
        self.assertIn("lau", P.norm(t.get("thoi_han", "")))


# ---------------------------------------------------------------- R19: C03 cho CCCD lưu kiểu số

class TestR19NumericCCCD(unittest.TestCase):
    def _chu_numeric(self, so: str) -> dict:
        p, notes = P.parse_chu(so)
        p["_numeric_cell"] = True
        p["_notes"] = notes
        p.setdefault("dia_chi", "12 Lê Lợi")
        return p

    def test_c03_fires_for_numeric_12digit(self):
        # CCCD 12 số lưu dạng số → C03 BLOCK
        chu = [self._chu_numeric("NGUYỄN VĂN GIẢ; 000090000012")]
        chu[0]["_numeric_cell"] = True
        thua = [P.parse_thua("12.345; 150; CLN")]
        P.resolve_mdsd(thua[0], {})
        thua[0]["dien_tich"] = "150"
        h = _make_hoso(sbn_raw="KH 2959.07777.12.345", chu=chu, thua=thua)
        ds = _validate_hoso(h)
        codes_block = {i.code for i in ds.all_issues() if i.level == BLOCK}
        self.assertIn("C03", codes_block, ds.all_issues())

    def test_c03_not_fires_for_text_cell(self):
        # CCCD lưu dạng text → không C03
        p, notes = P.parse_chu("NGUYỄN VĂN GIẢ; 000090000012")
        p["_numeric_cell"] = False
        p["_notes"] = notes
        p["dia_chi"] = "12 Lê Lợi"
        thua = [P.parse_thua("12.345; 150; CLN")]
        P.resolve_mdsd(thua[0], {})
        thua[0]["dien_tich"] = "150"
        h = _make_hoso(sbn_raw="KH 2959.07777.12.345", chu=[p], thua=thua)
        ds = _validate_hoso(h)
        codes = _codes(ds)
        self.assertNotIn("C03", codes, ds.all_issues())


# ---------------------------------------------------------------- R20: T09 không bị bỏ qua khi h.chu trống

class TestR20T09WhenNoOwners(unittest.TestCase):
    def test_t09_fires_when_no_owners_but_nguoi_nop_incomplete(self):
        # chu = [], không có người nộp → T09 phải bắn (Bắc Lũng chỉ bắt buộc họ tên + địa chỉ)
        thua = [P.parse_thua("12.345; 150; CLN")]
        P.resolve_mdsd(thua[0], {})
        thua[0]["dien_tich"] = "150"
        h = _make_hoso(sbn_raw="KH 2959.07777.12.345", chu=[], thua=thua,
                       nguoi_nop_raw="")
        ds = _validate_hoso(h)
        codes = _codes(ds)
        # T08 vì không có chủ, và T09 vì thiếu họ tên người nộp
        self.assertIn("T09", codes, codes)


# ---------------------------------------------------------------- R21: export tô tất cả dòng TB nhiều dòng

class TestR21ExportColorAllRows(unittest.TestCase):
    def test_all_rows_colored_for_multirow_tb(self):
        import openpyxl
        from openpyxl.styles import PatternFill

        # Xây CSV 2 dòng cho TB 9103 (dòng nối tiếp không có số TB)
        tmp = tempfile.mkdtemp()
        csv_path = os.path.join(tmp, "test.csv")
        with open(csv_path, "w", encoding="utf-8-sig") as f:
            f.write("Số TB,Số biên nhận,Địa chỉ,Chủ sử dụng,Thửa đất\n")
            f.write("9103,KH 2959.07777.12.345,12 Lê Lợi,NGUYỄN VĂN GIẢ; 000090000012,12.345; 150; CLN\n")
            f.write(",,,TRẦN THỊ MẪU; 000195000001,12.346; 200; CLN\n")

        from vbdlis_auto import excel_io
        ds = excel_io.load(csv_path)
        self.assertEqual(len(ds.hoso), 1)
        h = ds.hoso[0]
        self.assertEqual(len(h.rows), 2, f"expected 2 rows, got {h.rows}")

        # Đặt trạng thái xong để fill màu
        from vbdlis_auto.models import ST_XONG
        h.status = ST_XONG

        out = os.path.join(tmp, "out.xlsx")
        excel_io.export(ds, out_path=out)

        wb = openpyxl.load_workbook(out)
        ws = wb.active
        # Kiểm tra cả 2 dòng (Excel rows 2 và 3) đều có fill
        for excel_row in h.rows:
            cell_fill = ws.cell(row=excel_row, column=1).fill
            self.assertNotEqual(
                cell_fill.patternType, None,
                f"Dòng {excel_row} không có màu fill"
            )
            self.assertNotEqual(
                cell_fill.fgColor.rgb, "00000000",
                f"Dòng {excel_row} có màu trong suốt"
            )


if __name__ == "__main__":
    unittest.main()
