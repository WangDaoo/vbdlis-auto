"""Tạo các file Excel MẪU (dữ liệu GIẢ) để nạp vào app VBDLIS Auto.

    python mau-excel/tao_mau.py            → ghi vào thư mục mau-excel/

Ra 3 file:
  bac-lung_du-lieu-MAU.xlsx   dạng «DuLieu» 19 cột (đầu ra của skill lap-excel-vbdlis-bac-lung) – xã Bắc Lũng
  viet-yen_mau_dung.xlsx       dạng 1 dòng / TB (app tự tạo ở nút «Tạo file mẫu») – không lỗi cứng
  viet-yen_mau_co_loi.xlsx     như trên nhưng cố ý có lỗi để xem app báo

Mọi họ tên, số giấy tờ, số TB, tờ/thửa đều GIẢ. Số giấy tờ giả theo quy ước của app:
  nam 1990 → 0000900000xx,  nữ 1995 → 0001950000xx  (khớp năm sinh / giới tính, không trùng người thật).
Thêm trường hợp mới: thêm 1 khối vào HO_SO bên dưới (ghi rõ «Trường hợp» ở cột Ghi chú) rồi chạy lại.
"""
from __future__ import annotations

import os
import sys

HERE = os.path.dirname(os.path.abspath(__file__))

# ---- dạng DuLieu (Bắc Lũng) – cùng thứ tự cột với skills/lap-excel-vbdlis-bac-lung/scripts/lap_excel.py
COT = ["TB", "Dòng", "Họ tên", "Ngày sinh", "Năm sinh", "Giới tính", "Loại giấy tờ", "Số giấy tờ",
       "Số tờ", "Số thửa", "Diện tích", "MĐSD", "Nguồn gốc", "Thời hạn", "Địa chỉ", "Số biên nhận",
       "Địa chỉ tài sản", "Giấy tờ", "Ghi chú"]
RONG = [7, 10, 24, 12, 9, 9, 18, 15, 7, 8, 10, 7, 12, 12, 40, 14, 40, 16, 60]
DC = "Thôn Mẫu 1, xã Bắc Lũng"


def ho_so(tb, ten, cccd, nam, gt, thua, ghi_chu, ngay_sinh=""):
    """1 hồ sơ = 1 dòng Người nộp + 1 dòng Chủ 1 + n dòng Thửa i (đúng như lap_excel.py ghi)."""
    rows = [[tb, "Người nộp", ten, "", "", "", "", cccd, "", "", "", "", "", "", DC, "", DC, "Đơn đăng ký+GT", ghi_chu],
            [tb, "Chủ 1", ten, ngay_sinh, nam, gt, "Căn cước công dân", cccd, "", "", "", "", "", "", DC, "", "", "", ""]]
    for i, (to, so, dt, md) in enumerate(thua, 1):
        rows.append([tb, f"Thửa {i}", "", "", "", "", "", "", to, so, dt, md, "", "", DC, "", "", "", ""])
    return rows


HO_SO = [
    # Trường hợp 1: 1 chủ, 1 thửa
    ho_so("9001", "NGUYỄN VĂN MẪU", "000090000011", "1990", "Nam",
          [("99", "901", "250", "ONT")],
          "Trường hợp: 1 chủ 1 thửa | TB Excel 9001; đơn: DON-MAU-9001.pdf"),
    # Trường hợp 2: 1 chủ, nhiều thửa (mỗi thửa 1 TB → thư mục có n file TBT)
    ho_so("9002", "TRẦN THỊ MẪU", "000195000012", "1995", "Nữ",
          [("99", "902", "120,5", "LUC"), ("99", "903", "300", "LUC"), ("98", "15", "80", "CLN")],
          "Trường hợp: 1 chủ 3 thửa | TB Excel 9002–9004; đơn: DON-MAU-9002.pdf", ngay_sinh="05/06/1995"),
    # Trường hợp 3: bỏ bớt thửa (đã có trong CSDL) – ghi lý do ở Ghi chú, --da-lam đọc lại được
    ho_so("9010", "LÊ VĂN THỬ", "000090000013", "1990", "Nam",
          [("97", "210", "150", "ONT"), ("97", "211", "95", "CLN")],
          "Trường hợp: bỏ thửa đã tồn tại | bỏ thửa: 212/97 (Thửa đất đã tồn tại); TB Excel 9010–9012; "
          "đơn: DON-MAU-9010.pdf"),
]

HUONG_DAN = [
    ("Cột", "Ghi gì"),
    ("TB", "Khóa hồ sơ = Số TB nhỏ nhất của các thửa trong hồ sơ. Mọi dòng của 1 hồ sơ cùng số TB."),
    ("Dòng", "«Người nộp» (1 dòng) · «Chủ 1», «Chủ 2»… · «Thửa 1», «Thửa 2»… (mỗi thửa 1 dòng)."),
    ("Họ tên", "IN HOA, đúng dấu theo thẻ CCCD."),
    ("Ngày sinh / Năm sinh", "Có ngày sinh thì ghi dd/mm/yyyy; không thì chỉ Năm sinh. Phải khớp số CCCD."),
    ("Giới tính", "Nam / Nữ – phải khớp số CCCD (chữ số thứ 4)."),
    ("Loại giấy tờ / Số giấy tờ", "«Căn cước công dân», 12 chữ số, ô dạng Văn bản (không để Excel bỏ số 0 đầu)."),
    ("Số tờ / Số thửa / Diện tích / MĐSD", "Theo TB (văn bản đã ký). Diện tích dùng dấu phẩy thập phân. MĐSD: ONT, LUC, CLN…"),
    ("Địa chỉ", "Địa chỉ thường trú (dòng chủ) / địa chỉ thửa (dòng thửa)."),
    ("Số biên nhận", "Để TRỐNG – app tự điền khi chạy thật bước A (VBDLIS cấp lúc Lưu hồ sơ)."),
    ("Địa chỉ tài sản", "App KHÔNG đọc cột này, chỉ để người soát xem."),
    ("Giấy tờ", "Dòng Người nộp: «Đơn đăng ký+GT»."),
    ("Ghi chú", "[bỏ thửa: thửa/tờ (lý do); ]TB Excel a–b; đơn: <file>. Thêm «Trường hợp: …» khi là mẫu."),
    ("", ""),
    ("Thư mục scan", "<thư mục chọn trong app>/TB <số>/DDK.pdf + TBT <tờ>_<thửa>.pdf (mỗi thửa đúng 1 file)."),
    ("Dữ liệu", "Mọi họ tên, số giấy tờ, số TB, tờ/thửa trong file này là GIẢ."),
]


def ghi_du_lieu(path: str) -> None:
    import openpyxl
    from openpyxl.styles import Alignment, Font
    from openpyxl.utils import get_column_letter
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "DuLieu"
    ws.append(COT)
    for c in ws[1]:
        c.font = Font(bold=True)
    for hs in HO_SO:
        for r in hs:
            ws.append([v if v != "" else None for v in r])
    for row in ws.iter_rows(min_row=2, max_row=ws.max_row, max_col=len(COT)):
        for c in row:
            c.number_format = "@"
    for i, w in enumerate(RONG, 1):
        ws.column_dimensions[get_column_letter(i)].width = w
    ws.freeze_panes = "C2"
    hd = wb.create_sheet("HuongDan")
    for r in HUONG_DAN:
        hd.append(list(r))
    hd["A1"].font = hd["B1"].font = Font(bold=True)
    hd.column_dimensions["A"].width = 34
    hd.column_dimensions["B"].width = 110
    for row in hd.iter_rows():
        for c in row:
            c.alignment = Alignment(wrap_text=True, vertical="top")
    wb.save(path)


def _pdf_gia(path: str, chu: str) -> None:
    """PDF 1 trang chỉ có 1 dòng chữ ASCII – để thử gán thư mục scan, KHÔNG dùng chạy thật."""
    noi = f"BT /F1 18 Tf 60 760 Td ({chu}) Tj ET".encode("ascii")
    objs = [b"<< /Type /Catalog /Pages 2 0 R >>",
            b"<< /Type /Pages /Kids [3 0 R] /Count 1 >>",
            b"<< /Type /Page /Parent 2 0 R /MediaBox [0 0 595 842] /Contents 4 0 R "
            b"/Resources << /Font << /F1 5 0 R >> >> >>",
            b"<< /Length %d >>\nstream\n" % len(noi) + noi + b"\nendstream",
            b"<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>"]
    out, offs = bytearray(b"%PDF-1.4\n"), []
    for i, o in enumerate(objs, 1):
        offs.append(len(out))
        out += b"%d 0 obj\n" % i + o + b"\nendobj\n"
    x = len(out)
    out += b"xref\n0 %d\n0000000000 65535 f \n" % (len(objs) + 1)
    out += b"".join(b"%010d 00000 n \n" % o for o in offs)
    out += b"trailer\n<< /Size %d /Root 1 0 R >>\nstartxref\n%d\n%%%%EOF\n" % (len(objs) + 1, x)
    with open(path, "wb") as f:
        f.write(out)


def ghi_thu_muc_scan(goc: str) -> str:
    """<goc>/TB <số>/DDK.pdf + TBT <tờ>_<thửa>.pdf – đúng cấu trúc thư mục đẩy lên của Bắc Lũng (PDF giả)."""
    for hs in HO_SO:
        tb = hs[0][0]
        d = os.path.join(goc, f"TB {tb}")
        os.makedirs(d, exist_ok=True)
        _pdf_gia(os.path.join(d, "DDK.pdf"), f"MAU GIA - DON DANG KY - TB {tb}")
        for r in hs:
            if r[1].startswith("Thửa"):
                _pdf_gia(os.path.join(d, f"TBT {r[8]}_{r[9]}.pdf"), f"MAU GIA - TB thua {r[9]} to {r[8]}")
    return goc


def main(out: str = HERE) -> list[str]:
    os.makedirs(out, exist_ok=True)
    p = os.path.join(out, "bac-lung_du-lieu-MAU.xlsx")
    ghi_du_lieu(p)
    made = [p, ghi_thu_muc_scan(os.path.join(out, "bac-lung_thu-muc-scan-MAU"))]
    app = os.path.join(os.path.dirname(HERE), "app_python")
    sys.path.insert(0, app)
    from vbdlis_auto import tao_file_mau  # mẫu dạng 1 dòng / TB của chính app
    for src in tao_file_mau.write_samples(out):
        dst = os.path.join(out, "viet-yen_" + os.path.basename(src))
        os.replace(src, dst)
        made.append(dst)
    return made


if __name__ == "__main__":
    sys.stdout.reconfigure(encoding="utf-8")
    print("\n".join(main(sys.argv[1] if len(sys.argv) > 1 else HERE)))
