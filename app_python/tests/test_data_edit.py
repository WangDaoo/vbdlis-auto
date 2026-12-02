"""Thêm / sửa / xoá dữ liệu và nạp CSV (dữ liệu giả): đọc file thô, ghi lại đúng chỗ, có sao lưu."""
import os
import shutil
import tempfile
import unicodedata
import unittest

import openpyxl

from vbdlis_auto import excel_io, validator

HDR = ["TB", "Dòng", "Họ tên", "Ngày sinh", "Năm sinh", "Giới tính", "Loại giấy tờ", "Số giấy tờ", "Số tờ",
       "Số thửa", "Diện tích", "MĐSD", "Địa chỉ", "Ghi chú"]
DC = "Thôn Giả, xã Giả, tỉnh Giả"


def _cp1258(text: str) -> bytes:
    """Như Excel lưu «CSV» trên Windows tiếng Việt: chữ có dấu thanh → chữ gốc + dấu thanh tổ hợp."""
    tones = {"̀", "́", "̃", "̉", "̣"}
    out = b""
    for ch in text:
        try:
            out += ch.encode("cp1258")
            continue
        except UnicodeEncodeError:
            pass
        d = unicodedata.normalize("NFD", ch)
        base = unicodedata.normalize("NFC", "".join(c for c in d if c not in tones))
        out += (base + "".join(c for c in d if c in tones)).encode("cp1258")
    return out


def _r(tb, dong, **kw):
    r = dict.fromkeys(HDR)
    r.update({"TB": tb, "Dòng": dong, "Địa chỉ": DC}, **kw)
    return [r[k] for k in HDR]


class DataEditTest(unittest.TestCase):
    def setUp(self):
        self.home = tempfile.mkdtemp(prefix="vbdlis_edit_")
        self._old = os.environ.get("VBDLIS_AUTO_HOME")
        os.environ["VBDLIS_AUTO_HOME"] = self.home
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "DuLieu"
        ws.append(["DỮ LIỆU GIẢ ĐỂ THỬ"])          # dòng tiêu đề phụ phía trên
        ws.append(HDR)
        ws.append(_r("9801", "Người nộp", **{"Họ tên": "Nguyễn Văn Giả"}))
        ws.append(_r("9801", "Chủ 1", **{"Họ tên": "Nguyễn Văn Giả", "Năm sinh": 1990, "Giới tính": "Nam",
                                         "Số giấy tờ": "000090000001"}))
        ws.append(_r("9801", "Thửa 1", **{"Số tờ": 72, "Số thửa": 267, "Diện tích": 339.2, "MĐSD": "LUC"}))
        ws.append(_r("9802", "Người nộp", **{"Họ tên": "Trần Thị Giả"}))
        ws.append(_r("9802", "Chủ 1", **{"Họ tên": "Trần Thị Giả", "Năm sinh": 1970, "Giới tính": "Nữ"}))
        ws.append(_r("9802", "Thửa 1", **{"Số tờ": 15, "Số thửa": 242, "Diện tích": 100, "MĐSD": "LUC"}))
        ws["N3"] = "=1+1"                            # công thức ở ô không sửa phải giữ nguyên
        self.xlsx = os.path.join(self.home, "du-lieu.xlsx")
        wb.save(self.xlsx)

    def tearDown(self):
        if self._old is None:
            os.environ.pop("VBDLIS_AUTO_HOME", None)
        else:
            os.environ["VBDLIS_AUTO_HOME"] = self._old
        shutil.rmtree(self.home, ignore_errors=True)

    def _csv(self, name, text, enc="utf-8-sig"):
        p = os.path.join(self.home, name)
        with open(p, "wb") as f:
            f.write(_cp1258(text) if enc == "cp1258" else text.encode(enc))
        return p

    def test_doc_table(self):
        t = excel_io.read_table(self.xlsx)
        self.assertTrue(t.long)
        self.assertEqual(t.header_row, 2)
        self.assertEqual(t.src, [3, 4, 5, 6, 7, 8])
        self.assertEqual(t.tbs(), ["9801", "9802"])
        self.assertEqual(t.rows_of_tb("9802"), [3, 4, 5])
        self.assertEqual(t.next_dong("9801", "Thửa"), "Thửa 2")
        self.assertEqual(t.next_dong("9801", "Chủ"), "Chủ 2")
        self.assertEqual([t.get(r, "dong") for r in t.new_tb_rows("9803", DC)], ["Người nộp", "Chủ 1", "Thửa 1"])

    def test_ghi_sua_xoa_them(self):
        t = excel_io.read_table(self.xlsx)
        t.rows[1][t.col("ho_ten")] = "Nguyễn Văn Giả Sửa"          # sửa 1 ô
        for i in reversed(t.rows_of_tb("9802")):                    # xoá cả TB 9802
            del t.rows[i]
            del t.src[i]
        row = t.blank()
        for k, v in (("tb", "9801"), ("dong", "Thửa 2"), ("so_to", "56"), ("so_thua", "582"),
                     ("dien_tich", "248.5"), ("mdsd", "LUC"), ("dia_chi", DC)):
            row[t.col(k)] = v
        t.rows.insert(3, row)
        t.src.insert(3, 0)
        bak = excel_io.write_table(t)
        self.assertTrue(os.path.isfile(bak))
        self.assertIn("sao-luu", bak)
        ws = openpyxl.load_workbook(self.xlsx)["DuLieu"]
        self.assertEqual(ws.max_row, 6)                             # tiêu đề phụ + hàng tiêu đề + 4 dòng
        self.assertEqual(ws["A1"].value, "DỮ LIỆU GIẢ ĐỂ THỬ")
        self.assertEqual(ws["C4"].value, "Nguyễn Văn Giả Sửa")
        self.assertEqual(ws["E4"].value, 1990)                      # ô không sửa giữ kiểu số
        self.assertEqual(ws["I5"].value, 72)
        self.assertEqual(ws["N3"].value, "=1+1")                    # công thức giữ nguyên
        self.assertEqual(ws["B6"].value, "Thửa 2")
        self.assertEqual(ws["I6"].value, "56")                      # ô mới ghi dạng chữ
        ds = excel_io.load(self.xlsx)
        self.assertEqual([h.tb for h in ds.hoso], ["9801"])
        self.assertEqual([(x["so_to"], x["so_thua"]) for x in ds.hoso[0].thua], [("72", "267"), ("56", "582")])
        self.assertEqual(t.src, [3, 4, 5, 6])                       # sau khi ghi: hàng gốc mới
        self.assertFalse(any(t.changed(i) for i in range(len(t.rows))))

    def test_csv_cham_phay_cp1258(self):
        text = "TB;Dòng;Họ tên;Số tờ;Số thửa;Diện tích;MĐSD;Địa chỉ\r\n" \
               "9811;Người nộp;Lê Văn Giả;;;;;Thôn Giả\r\n" \
               "9811;Chủ 1;Lê Văn Giả;;;;;Thôn Giả\r\n" \
               "9811;Thửa 1;;18;35;120,5;LUC;Thôn Giả\r\n"
        p = self._csv("du-lieu.csv", text, enc="cp1258")
        ds = excel_io.load(p)
        self.assertEqual([h.tb for h in ds.hoso], ["9811"])
        self.assertEqual(ds.hoso[0].chu[0]["ho_ten"], "LÊ VĂN GIẢ")
        t = excel_io.read_table(p)
        self.assertEqual(t.delimiter, ";")
        t.rows[2][t.col("so_thua")] = "36"
        excel_io.write_table(t)
        with open(p, "rb") as f:
            raw = f.read()
        self.assertTrue(raw.startswith(b"\xef\xbb\xbf"))           # ghi lại UTF-8 có BOM
        self.assertIn("9811;Thửa 1;;18;36;120,5;LUC;Thôn Giả", raw.decode("utf-8-sig"))
        ds = excel_io.load(p)
        self.assertEqual(ds.hoso[0].thua[0]["so_thua"], "36")

    def test_csv_dau_phay_ngoac_kep(self):
        p = self._csv("a.csv", 'TB,Dòng,Họ tên,Địa chỉ\n9821,Người nộp,"Phạm Giả",' + '"Thôn A, xã B"\n')
        t = excel_io.read_table(p)
        self.assertEqual(t.delimiter, ",")
        self.assertEqual(t.rows[0][3], "Thôn A, xã B")

    def test_nap_them_csv(self):
        t = excel_io.read_table(self.xlsx)
        p = self._csv("them.csv", "Dòng\tHọ tên\tTB\tCột lạ\n"
                                  "Người nộp\tVũ Giả\t9831\tx\n"
                                  "Chủ 1\tVũ Giả\t9831\t\n"
                                  "Thửa 1\t\t9801\t\n")
        plan = excel_io.prepare_import(t, p)
        self.assertEqual(len(plan["rows"]), 3)
        self.assertEqual(plan["skipped_cols"], ["Cột lạ"])
        self.assertEqual(plan["tbs"], ["9831", "9801"])
        self.assertEqual(plan["dup_tbs"], ["9801"])
        self.assertEqual(plan["rows"][0][t.col("ho_ten")], "Vũ Giả")
        self.assertEqual(plan["rows"][0][t.col("tb")], "9831")
        self.assertEqual(len(t.rows), 6)                            # không sửa t

    def test_nap_them_khac_dang(self):
        t = excel_io.read_table(self.xlsx)
        p = self._csv("ngang.csv", "TB,Người nộp,Chủ sử dụng,Thửa đất\n1,a,b,c\n")
        with self.assertRaises(ValueError):
            excel_io.prepare_import(t, p)

    def test_tao_file_moi(self):
        for name in ("moi.xlsx", "moi.csv"):
            p = excel_io.new_data_file(os.path.join(self.home, name))
            t = excel_io.read_table(p)
            self.assertTrue(t.long)
            self.assertEqual(t.rows, [])
            t.rows.extend(t.new_tb_rows("9841", DC))
            t.src.extend([0, 0, 0])
            t.rows[1][t.col("ho_ten")] = "Đỗ Giả"
            t.rows[2][t.col("so_to")], t.rows[2][t.col("so_thua")] = "1", "2"
            excel_io.write_table(t)
            ds = excel_io.load(p)
            validator.validate(ds)
            self.assertEqual([h.tb for h in ds.hoso], ["9841"], name)
            self.assertEqual(ds.hoso[0].chu[0]["ho_ten"], "ĐỖ GIẢ")

    def test_csv_hoa_so_cot_uu_tien_cham_phay(self):
        p = self._csv("hoa.csv", "TB;Dòng,Họ tên\n9841;Người nộp,Giả\n")
        self.assertEqual(excel_io._read_csv(p)[1], ";")

    def test_dong_chua_khong_thanh_chu(self):
        wb = openpyxl.load_workbook(self.xlsx)
        wb["DuLieu"].append(_r("9801", "Chưa rõ", **{"Họ tên": "Lê Văn Giả"}))
        wb.save(self.xlsx)
        ds = excel_io.load(self.xlsx)
        h = next(x for x in ds.hoso if x.tb == "9801")
        self.assertEqual(len(h.chu), 1)

    def test_sao_luu_khong_xoa_ban_cua_file_khac(self):
        from vbdlis_auto import config
        d = os.path.join(config.data_dir(), "sao-luu")
        os.makedirs(d, exist_ok=True)
        khac = [f"2020010{i}-000000-000000_extra_du-lieu.xlsx" for i in range(excel_io.BACKUP_KEEP + 2)]
        for f in khac:
            open(os.path.join(d, f), "wb").close()
        excel_io.write_table(excel_io.read_table(self.xlsx))
        self.assertTrue(all(os.path.exists(os.path.join(d, f)) for f in khac))

    def test_file_dang_mo_bao_loi(self):
        with self.assertRaises(ValueError):
            excel_io.read_table(os.path.join(self.home, "khong-co.xlsx"))


if __name__ == "__main__":
    unittest.main()
