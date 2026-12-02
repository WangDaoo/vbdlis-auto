"""Tạo 2 file mẫu DỮ LIỆU GIẢ (TB 9101–9104): mau_dung.xlsx (không lỗi cứng) và mau_co_loi.xlsx.

Số giấy tờ giả nhất quán với năm sinh / giới tính:
  nam 1990 → 0000900000xx,  nữ 1995 → 0001950000xx.
"""
from __future__ import annotations

import os

HEADERS = ["Số TB", "Số biên nhận", "Địa chỉ tài sản", "Chủ sử dụng", "Thửa đất", "MĐSD",
           "Người nộp", "File hồ sơ", "Ghi chú"]
DC = "Tổ dân phố Giả 1, Phường Việt Yên"

GOOD = [
    ["9101", "", DC,
     "NGUYỄN VĂN GIẢ; 000090000001; 1990; Nam; CCCD; đc: " + DC,
     "12.345; 120; ONT", "ONT", "", "", "Mẫu: 1 chủ, 1 thửa, số biên nhận tự ghép"],
    ["9102", "KH 2959.07777.12.346", DC,
     "NGUYỄN VĂN GIẢ; 000090000002; 1990; Nam; CCCD; đc: " + DC + "\n"
     "TRẦN THỊ MẪU; 000195000002; 1995; Nữ; CCCD; đc: " + DC,
     "12.346; 85,5; ONT", "ONT", "", "", "Mẫu: 2 vợ chồng"],
    ["9103", "", DC,
     "LÊ VĂN THỬ; 000090000003; 1990; Nam; CCCD; đc: " + DC,
     "12.347; 200; ONT\n12.348; 150; CLN; 50 năm", "", "", "", "Mẫu: 2 thửa"],
    ["9104", "", DC,
     "PHẠM THỊ VÍ DỤ; 000195000004; 1995; Nữ; CCCD; đc: " + DC,
     "13.10; 300; ONT", "ONT",
     "PHẠM VĂN NỘP; 000090000005; 1990; Nam; CCCD; đc: " + DC, "", "Mẫu: người nộp khác chủ"],
]

BAD = [
    GOOD[0],
    # C08: năm sinh / giới tính ghi lệch với số giấy tờ
    ["9102", "KH 2959.07777.12.346", DC,
     "NGUYỄN VĂN GIẢ; 000090000002; 1985; Nữ; CCCD; đc: " + DC,
     "12.346; 85,5; ONT", "ONT", "", "", "Lỗi: năm sinh/giới tính lệch"],
    # thiếu thửa + số giấy tờ sai độ dài
    ["9103", "", DC, "LÊ VĂN THỬ; 0000900003; 1990; Nam", "", "", "", "", "Lỗi: thiếu thửa, sai số giấy tờ"],
    # trùng TB
    ["9101", "", DC, "PHẠM THỊ VÍ DỤ; 000195000004; 1995; Nữ", "13.10; 300; ONT", "", "", "", "Lỗi: trùng số TB"],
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
            c.number_format = "@"          # mọi ô dạng Văn bản (tránh CCCD thành số)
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


if __name__ == "__main__":
    import sys
    print("\n".join(write_samples(sys.argv[1] if len(sys.argv) > 1 else ".")))
