"""Tạo 2 file mẫu dữ liệu giả (TB 9101–9104): mau_dung.xlsx và mau_co_loi.xlsx."""
from __future__ import annotations

import os

HEADERS = ["Số TB", "Số biên nhận", "Địa chỉ tài sản", "Chủ sử dụng", "Thửa đất", "MĐSD",
           "Người nộp", "File hồ sơ", "Ghi chú"]
DC = "Thôn Mai Hạ, Xã Nghĩa Phương"

GOOD = [
    ["9101", "KH2959.07486.12.345", DC,
     "NGUYỄN VĂN GIẢ; 000090000001; 15/06/1990; Nam; CCCD; đc: " + DC,
     "12.345; 120; ONT", "ONT", "", "", "Mẫu NP: 1 chủ (đủ ngày sinh), 1 thửa ONT"],
    ["9102", "KH2959.07486.12.346", DC,
     "NGUYỄN VĂN GIẢ; 000090000002; 10/03/1990; Nam; CCCD; đc: " + DC + "\n"
     "TRẦN THỊ MẪU; 000195000002; 22/08/1995; Nữ; CCCD; đc: " + DC,
     "12.346; 85,5; ONT", "ONT", "", "", "Mẫu NP: 2 vợ chồng (HGD + Cá nhân)"],
    ["9103", "", DC,
     "LÊ VĂN THỬ; 000090000003; 1990; Nam; CCCD; đc: " + DC,
     "12.347; 200; ONT\n12.348; 150; CLN; năm 2076", "", "", "", "Mẫu NP: 2 thửa (tự sinh SBN theo thửa đầu)"],
    ["9104", "KH2959.07486.13.10", DC,
     "PHẠM THỊ VÍ DỤ; 000195000004; 05/11/1995; Nữ; CCCD; đc: " + DC,
     "13.10; 300; LUC; năm 2076", "LUC",
     "PHẠM VĂN NỘP; 000090000005; 1990; Nam; CCCD; đc: " + DC, "", "Mẫu NP: đất NN (NG 3, năm 2076)"],
]

BAD = [
    GOOD[0],
    ["9102", "KH2959.07486.12.346", DC,
     "NGUYỄN VĂN GIẢ; 000090000002; 1985; Nữ; CCCD; đc: " + DC,
     "12.346; 85,5; ONT", "ONT", "", "", "Lỗi: năm sinh/giới tính lệch CCCD"],
    ["9103", "", DC, "LÊ VĂN THỬ; 0000900003; 1990; Nam", "", "", "", "", "Lỗi: thiếu thửa, sai số giấy tờ"],
    ["9101", "KH2959.07486.13.10", DC, "PHẠM THỊ VÍ DỤ; 000195000004; 1995; Nữ", "13.10; 300; ONT", "", "", "", "Lỗi: trùng số TB"],
]


def _write(path: str, rows: list[list[str]]) -> None:
    import openpyxl
    from openpyxl.styles import Alignment, Font
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "TB"
    ws.append(HEADERS)
    for c in ws[1]:
        c.font = Font(bold=True)
    for r in rows:
        ws.append(r)
    for row in ws.iter_rows(min_row=2):
        for c in row:
            c.number_format = "@"
            c.alignment = Alignment(wrap_text=True, vertical="top")
    for col, w in zip("ABCDEFGHI", (8, 26, 34, 60, 30, 8, 40, 30, 34)):
        ws.column_dimensions[col].width = w
    wb.save(path)


def write_samples(folder: str) -> list[str]:
    os.makedirs(folder, exist_ok=True)
    good, bad = os.path.join(folder, "mau_dung.xlsx"), os.path.join(folder, "mau_co_loi.xlsx")
    _write(good, GOOD)
    _write(bad, BAD)
    return [good, bad]
