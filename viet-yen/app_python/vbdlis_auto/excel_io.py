"""Đọc .xlsx/.csv (1 TB = 1 dòng) và xuất file kết quả có cột Lỗi riêng."""
from __future__ import annotations

import csv
import os
import re
import shutil
from datetime import datetime

from . import parsing as P
from .models import BLOCK, FIX, WARN, Dataset, HoSo, Issue

# key → regex trên norm(tên cột). Thứ tự quan trọng: "nguoi nop" phải thử trước "chu".
COLUMN_PATTERNS = [
    ("tb", r"^(so )?(tb|tbxn|thong bao)\b"),
    ("so_bien_nhan", r"^(so )?bien nhan|^ma don|^so bn\b"),
    ("nguoi_nop", r"^nguoi nop"),
    ("dia_chi", r"^dia chi"),
    ("chu", r"^(chu|nguoi su dung|nguoi sd)"),
    ("thua", r"^thua"),
    ("mdsd", r"^(mdsd|muc dich)"),
    ("thoi_han", r"^thoi han"),
    ("nguon_goc", r"^nguon goc"),
    ("file", r"^(file|duong dan|thu muc|tep)"),
    ("ghi_chu", r"^ghi chu"),
]
REQUIRED = {"tb": "Số TB", "so_bien_nhan": "Số biên nhận", "dia_chi": "Địa chỉ",
            "chu": "Chủ sử dụng", "thua": "Thửa đất"}
PREFERRED_SHEETS = ("tb", "du lieu", "data", "ho so", "danh sach")
DATE_COLUMNS = re.compile(r"^(ngay sinh|ngay cap|ngay het han)")
RESULT_HEADERS = ["Trạng thái", "Bước", "Lỗi", "Cảnh báo", "Thời điểm", "Luồng", "Ảnh lỗi"]


class Cell:
    """Giá trị ô + cờ 'ô kiểu số' (để bắt C03: CCCD lưu dạng số)."""
    __slots__ = ("text", "numeric")

    def __init__(self, text: str, numeric: bool = False):
        self.text, self.numeric = text, numeric


def _cell_text(v) -> Cell:
    if v is None:
        return Cell("")
    if isinstance(v, bool):
        return Cell(str(v))
    if isinstance(v, float):
        if v == int(v) and abs(v) < 1e15:
            return Cell(str(int(v)), True)
        return Cell(repr(v), True)
    if isinstance(v, int):
        return Cell(str(v), True)
    if isinstance(v, datetime):
        return Cell(v.strftime("%d/%m/%Y"))
    return Cell(str(v).strip())


def _map_columns(header: list[str]) -> dict:
    cols: dict = {}
    for idx, name in enumerate(header, start=1):
        n = P.norm(name)
        if not n:
            continue
        for key, pat in COLUMN_PATTERNS:
            if key not in cols and re.search(pat, n):
                cols[key] = idx
                break
    return cols


def _read_rows(path: str) -> tuple[str, list[list[Cell]]]:
    ext = os.path.splitext(path)[1].lower()
    if ext == ".csv":
        with open(path, encoding="utf-8-sig", newline="") as f:
            return "csv", [[Cell(c.strip()) for c in r] for r in csv.reader(f)]
    import openpyxl
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    try:
        names = wb.sheetnames
        order = sorted(names, key=lambda s: 0 if P.norm(s) in PREFERRED_SHEETS else 1)
        best = None
        for name in order:
            rows = [[_cell_text(v) for v in r] for r in wb[name].iter_rows(values_only=True)]
            if _find_header(rows) is not None:
                return name, rows
            best = best or (name, rows)
        return best or (names[0], [])
    finally:
        wb.close()


def _find_header(rows: list[list[Cell]]) -> int | None:
    for i, r in enumerate(rows[:15]):
        cols = _map_columns([c.text for c in r])
        if "tb" in cols and len(cols) >= 2:
            return i
    return None


def load(path: str) -> Dataset:
    """Đọc file → Dataset (chưa chạy kiểm tra nghiệp vụ; xem validator.validate)."""
    ds = Dataset(path=path)
    ext = os.path.splitext(path)[1].lower()
    try:
        with open(path, "rb") as f:
            magic = f.read(8)
    except PermissionError:
        ds.file_issues.append(Issue("F04", BLOCK, "File đang mở trong Excel – đóng lại rồi nạp", where="File"))
        return ds
    except OSError as e:
        ds.file_issues.append(Issue("F02", BLOCK, f"Không mở được file: {e.strerror}", where="File"))
        return ds
    if magic[:4] == b"\xd0\xcf\x11\xe0" or ext == ".xls":
        ds.file_issues.append(Issue("F01", BLOCK, "File .xls đời cũ – mở bằng Excel rồi Lưu thành Excel Workbook (.xlsx)", where="File"))
        return ds
    try:
        ds.sheet, rows = _read_rows(path)
    except PermissionError:
        ds.file_issues.append(Issue("F04", BLOCK, "File đang mở trong Excel – đóng lại rồi nạp", where="File"))
        return ds
    except Exception as e:  # file hỏng / không phải xlsx
        ds.file_issues.append(Issue("F02", BLOCK, f"Không đọc được file ({type(e).__name__}) – dùng file mẫu", where="File"))
        return ds
    h = _find_header(rows)
    if h is None:
        ds.file_issues.append(Issue("F02", BLOCK, "Không thấy hàng tiêu đề có cột Số TB – dùng file mẫu", where="File"))
        return ds
    ds.header_row = h + 1
    header = [c.text for c in rows[h]]
    ds.columns = _map_columns(header)
    for key, label in REQUIRED.items():
        if key not in ds.columns:
            ds.file_issues.append(Issue("F03", BLOCK, f'Thiếu cột "{label}"', where="File", row=ds.header_row))
    if any(DATE_COLUMNS.match(P.norm(x)) for x in header):
        ds.file_issues.append(Issue("F05", WARN, "File có cột Ngày sinh/Ngày cấp/Ngày hết hạn – app không nhập các trường này, xóa cột đi", where="File"))
    if any(i.code == "F03" for i in ds.file_issues):
        return ds

    def get(r: list[Cell], key: str) -> Cell:
        idx = ds.columns.get(key)
        return r[idx - 1] if idx and idx - 1 < len(r) else Cell("")

    by_tb: dict[str, HoSo] = {}
    cur: HoSo | None = None
    for i in range(h + 1, len(rows)):
        r = rows[i]
        excel_row = i + 1
        if not any(c.text for c in r):
            cur = None  # dòng trống ngắt chuỗi dòng nối tiếp
            continue
        tb = P.clean_tb(get(r, "tb").text)
        if not tb:
            if cur is None:
                ds.file_issues.append(Issue("T01", BLOCK, f"Hàng {excel_row}: thiếu số TB", row=excel_row, where=f"Hàng {excel_row}"))
                continue
            x = cur
        elif tb in by_tb:
            x = by_tb[tb]
            if x is not cur:
                x.issues.append(Issue("T02", BLOCK, f"TB {tb}: số TB bị trùng ở hàng {excel_row}", tb=tb, row=excel_row))
        else:
            x = HoSo(tb=tb, row=excel_row)
            by_tb[tb] = x
            ds.hoso.append(x)
        cur = x
        x.rows.append(excel_row)

        def keep(attr: str, label: str, v: str) -> None:
            """Ô 1-giá-trị-mỗi-TB: dòng nối tiếp để trống hoặc ghi giống dòng đầu; ghi khác → T12 (bỏ TB)."""
            old = getattr(x, attr)
            if not old:
                setattr(x, attr, v)
            elif v and P.norm(v) != P.norm(old):
                x.conflicts.append(("T12", f"hàng {excel_row} ghi {label} khác hàng {x.row} – mỗi TB chỉ 1 giá trị"))

        keep("so_bien_nhan_raw", "Số biên nhận", get(r, "so_bien_nhan").text)
        keep("dia_chi", "Địa chỉ", P.nfc(get(r, "dia_chi").text))
        keep("nguoi_nop_raw", "Người nộp", get(r, "nguoi_nop").text)
        if not x.ghi_chu:
            x.ghi_chu = get(r, "ghi_chu").text
        for key, label in (("mdsd", "MĐSD chung"), ("thoi_han", "Thời hạn chung"), ("nguon_goc", "Nguồn gốc chung")):
            v = P.nfc(get(r, key).text)
            if v and key not in x.chung:
                x.chung[key] = v
            elif v and P.norm(v) != P.norm(x.chung[key]):
                x.conflicts.append(("T12", f"hàng {excel_row} ghi {label} khác hàng {x.row} – ghi riêng vào dòng thửa"))
        chu_cell = get(r, "chu")
        for ln in P.split_lines(chu_cell.text):
            p, notes = P.parse_chu(ln)
            p["_numeric_cell"] = chu_cell.numeric
            p["_notes"] = notes
            x.chu.append(p)
        for ln in P.split_lines(get(r, "thua").text):
            x.thua.append(P.parse_thua(ln))
        for ln in P.split_lines(get(r, "file").text):
            x.files.append(P.parse_file_line(ln))
    return ds


# ---------------------------------------------------------------- xuất kết quả

def result_path(src: str, when: datetime | None = None) -> str:
    when = when or datetime.now()
    base, _ = os.path.splitext(src)
    return f"{base}_ketqua_{when:%Y%m%d_%H%M%S}.xlsx"


def issues_path(src: str, when: datetime | None = None) -> str:
    base, _ = os.path.splitext(src)
    return f"{base}_loi_{(when or datetime.now()):%Y%m%d_%H%M%S}.xlsx"


def export_issues(ds: Dataset, out_path: str | None = None) -> str:
    """Danh sách lỗi / chuẩn hóa / cảnh báo kiểm tra dữ liệu (§5) ra file riêng. Trả về đường dẫn."""
    import openpyxl
    from openpyxl.styles import Alignment, Font, PatternFill

    out_path = out_path or issues_path(ds.path)
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Kiểm tra dữ liệu"
    ws.append(["Mã", "Mức", "Số TB", "Hàng Excel", "Vị trí", "Nội dung"])
    for c in ws[1]:
        c.font = Font(bold=True)

    fills = {BLOCK: "FFC7CE", FIX: "DDEBF7", WARN: "FFEB9C"}
    names = {BLOCK: "Lỗi cứng", FIX: "Chuẩn hóa", WARN: "Cảnh báo"}
    order = {BLOCK: 0, WARN: 1, FIX: 2}
    rows = sorted(ds.all_issues(), key=lambda i: (order.get(i.level, 3), _tb_sort(i.tb), i.code))
    for i in rows:
        ws.append([i.code, names.get(i.level, i.level), i.tb or "", i.row or None, i.where, i.message])
        color = fills.get(i.level)
        if color:
            ws.cell(row=ws.max_row, column=2).fill = PatternFill("solid", fgColor=color)
    for col, w in zip("ABCDEF", (8, 12, 9, 11, 16, 90)):
        ws.column_dimensions[col].width = w
    for r in ws.iter_rows(min_row=2):
        r[5].alignment = Alignment(wrap_text=True, vertical="top")
    ws.freeze_panes = "A2"
    wb.save(out_path)
    return out_path


def _tb_sort(tb) -> tuple:
    t = str(tb or "")
    return (0, int(t), "") if t.isdigit() else (1, 0, t)


def export(ds: Dataset, out_path: str | None = None) -> str:
    """Bản sao file gốc + 7 cột kết quả bên phải + sheet Tổng hợp. Trả về đường dẫn file mới."""
    import openpyxl
    from openpyxl.styles import Alignment, Font, PatternFill

    out_path = out_path or result_path(ds.path)
    if ds.path.lower().endswith((".xlsx", ".xlsm")):
        shutil.copyfile(ds.path, out_path)
        wb = openpyxl.load_workbook(out_path)
        ws = wb[ds.sheet] if ds.sheet in wb.sheetnames else wb.active
    else:  # CSV → tạo workbook mới cùng cột
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "TB"
        with open(ds.path, encoding="utf-8-sig", newline="") as f:
            for r in csv.reader(f):
                ws.append(r)
    hdr = max(ds.header_row, 1)
    first = ws.max_column + 1
    for j, name in enumerate(RESULT_HEADERS):
        c = ws.cell(row=hdr, column=first + j, value=name)
        c.font = Font(bold=True)
    fills = {
        "✓": "C6EFCE", "◐": "FFEB9C", "○": "FFEB9C", "◇": "DDEBF7",
        "✗": "FFC7CE", "⚠": "F8CBAD",
    }
    wrap = Alignment(wrap_text=True, vertical="top")
    for h in ds.hoso:
        status = h.status if h.status != "đang chạy" else "Chưa chạy"
        if h.blocked and h.status in ("Chưa chạy", "Chờ"):
            status = "✗ Dữ liệu"
        vals = [status, h.step, h.errors_text(), h.warnings_text(), h.finished_at, h.worker, h.screenshot]
        for j, v in enumerate(vals):
            c = ws.cell(row=h.row, column=first + j, value=v or None)
            c.alignment = wrap
        color = fills.get(status[:1])
        if color:
            fill = PatternFill("solid", fgColor=color)
            for excel_row in h.rows:  # R21: tô tất cả dòng (kể cả dòng nối tiếp)
                for col in range(1, first + len(RESULT_HEADERS)):
                    ws.cell(row=excel_row, column=col).fill = fill
        if h.screenshot:
            ws.cell(row=h.row, column=first + 6).hyperlink = h.screenshot
    ws.column_dimensions[openpyxl.utils.get_column_letter(first + 2)].width = 60
    ws.column_dimensions[openpyxl.utils.get_column_letter(first + 3)].width = 45
    # Sheet tổng hợp
    if "Tổng hợp" in wb.sheetnames:
        del wb["Tổng hợp"]
    sm = wb.create_sheet("Tổng hợp")
    sm.append(["Trạng thái", "Số TB"])
    counts: dict = {}
    codes: dict = {}
    for h in ds.hoso:
        st = h.status if h.status != "đang chạy" else "Chưa chạy"
        if h.blocked and st in ("Chưa chạy", "Chờ"):
            st = "✗ Dữ liệu"
        counts[st] = counts.get(st, 0) + 1
        for ln in h.errors_text().splitlines():
            code = ln.split(" ", 1)[0]
            codes[code] = codes.get(code, 0) + 1
    for k, v in sorted(counts.items()):
        sm.append([k, v])
    sm.append([])
    sm.append(["Mã lỗi", "Số lần"])
    for k, v in sorted(codes.items()):
        sm.append([k, v])
    for c in ("A", "B"):
        sm.column_dimensions[c].width = 28
    for i in ds.file_issues:
        sm.append([i.code, i.message])
    wb.save(out_path)
    return out_path
