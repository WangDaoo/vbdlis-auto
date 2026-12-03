"""Đọc .xlsx/.csv (1 TB = 1 dòng) và xuất file kết quả có cột Lỗi riêng."""
from __future__ import annotations

import csv
import io
import os
import re
import shutil
import unicodedata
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
        return "csv", [[Cell(c.strip()) for c in r] for r in _read_csv(path)[0]]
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


def _read_csv(path: str) -> tuple[list[list[str]], str, str]:
    """CSV → (dòng, dấu phân cách, bảng mã). Nhận «,» «;» hoặc Tab; UTF-8 (có/không BOM), nếu không
    phải UTF-8 thì coi là bảng mã Windows tiếng Việt (cp1258) như Excel lưu kiểu «CSV (Comma delimited)»."""
    with open(path, "rb") as f:
        raw = f.read()
    enc = "utf-8-sig"
    try:
        text = raw.decode(enc)
    except UnicodeDecodeError:
        enc = "cp1258"                 # dấu thanh lưu tách rời (dấu tổ hợp) → ghép lại dạng dựng sẵn
        text = unicodedata.normalize("NFC", raw.decode(enc, errors="replace"))
    head = "\n".join(text.splitlines()[:30])

    def width(d: str) -> int:   # số cột hay gặp nhất khi tách thử 30 dòng đầu (tôn trọng dấu ngoặc kép)
        ws = [len(r) for r in csv.reader(io.StringIO(head, newline=""), delimiter=d) if any(c.strip() for c in r)]
        return max(set(ws), key=ws.count) if ws else 0
    # hoà số cột → ưu tiên Tab, rồi «;» (Excel tiếng Việt lưu CSV bằng «;», dấu «,» hay gặp trong địa chỉ)
    delim = max((",", ";", "\t"), key=lambda d: (width(d), ("\t", ";", ",").index(d) * -1))
    rows = list(csv.reader(io.StringIO(text, newline=""), delimiter=delim))
    return rows, delim, enc


def _find_header(rows: list[list[Cell]]) -> int | None:
    for i, r in enumerate(rows[:15]):
        cols = _map_columns([c.text for c in r])
        if "tb" in cols and len(cols) >= 2:
            return i
        lc = _map_long([c.text for c in r])          # dạng dọc tối giản: TB + Dòng + 1 cột nữa
        if "tb" in lc and "dong" in lc and len(lc) >= 3:
            return i
    return None


# ---------------------------------------------------------------- dạng dọc (1 dòng = 1 vai trò)
# Sheet «DuLieu» của dữ liệu Bắc Lũng: cột «Dòng» = «Người nộp» / «Chủ N» / «Thửa N»,
# mỗi thông tin một cột riêng (Họ tên, Năm sinh, Giới tính, Loại/Số giấy tờ, Số tờ, Số thửa, Diện tích, MĐSD…).
LONG_PATTERNS = [
    ("tb", r"^(so )?(tb|tbxn|thong bao)$"),
    ("dong", r"^(dong|vai tro|loai dong)$"),
    ("ho_ten", r"^ho (va )?ten"),
    ("nam_sinh", r"^nam sinh"),
    ("ngay_sinh", r"^ngay sinh"),
    ("gioi_tinh", r"^gioi tinh"),
    ("loai_gt", r"^loai giay to"),
    ("so_gt", r"^(so giay to|so cccd|cccd|so cmnd)"),
    ("so_to", r"^(so )?to( ban do)?$"),
    ("so_thua", r"^(so )?thua$"),
    ("dien_tich", r"^dien tich"),
    ("mdsd", r"^(mdsd|muc dich)"),
    ("nguon_goc", r"^nguon goc"),
    ("thoi_han", r"^thoi han"),
    ("dia_chi", r"^dia chi$"),
    ("so_bien_nhan", r"^(so )?bien nhan|^ma don|^so bn\b"),
    ("file", r"^(file|duong dan|tep)"),
    ("ghi_chu", r"^ghi chu"),
]
LONG_REQUIRED = {"tb": "TB", "dong": "Dòng", "ho_ten": "Họ tên", "so_to": "Số tờ", "so_thua": "Số thửa"}


def _map_long(header: list[str]) -> dict:
    cols: dict = {}
    for idx, name in enumerate(header, start=1):
        n = P.norm(name)
        for key, pat in LONG_PATTERNS:
            if n and key not in cols and re.search(pat, n):
                cols[key] = idx
                break
    return cols


def _is_long(header: list[str]) -> bool:
    cols = _map_long(header)
    return all(k in cols for k in ("tb", "dong", "ho_ten", "so_to", "so_thua"))


def _load_long(ds: Dataset, rows: list[list[Cell]], h: int, header: list[str]) -> Dataset:
    ds.columns = _map_long(header)
    for key, label in LONG_REQUIRED.items():
        if key not in ds.columns:
            ds.file_issues.append(Issue("F03", BLOCK, f'Thiếu cột "{label}"', where="File", row=ds.header_row))
    if any(i.code == "F03" for i in ds.file_issues):
        return ds

    def get(r: list[Cell], key: str) -> Cell:
        idx = ds.columns.get(key)
        return r[idx - 1] if idx and idx - 1 < len(r) else Cell("")

    def txt(r, key) -> str:
        return P.nfc(get(r, key).text)

    def person_line(r) -> tuple[str, bool]:
        nam = txt(r, "nam_sinh")
        if not nam:
            m = re.search(r"(\d{4})\s*$", txt(r, "ngay_sinh"))
            nam = m.group(1) if m else ""
        so = get(r, "so_gt")
        parts = [txt(r, "ho_ten"), so.text, nam, txt(r, "gioi_tinh"), txt(r, "loai_gt")]
        return "; ".join(p.replace(";", ",") for p in parts if p), so.numeric

    by_tb: dict[str, HoSo] = {}
    for i in range(h + 1, len(rows)):
        r = rows[i]
        excel_row = i + 1
        if not any(c.text for c in r):
            continue
        tb = P.clean_tb(get(r, "tb").text)
        if not tb:
            ds.file_issues.append(Issue("T01", BLOCK, f"Hàng {excel_row}: thiếu số TB", row=excel_row, where=f"Hàng {excel_row}"))
            continue
        x = by_tb.get(tb)
        if x is None:
            x = by_tb[tb] = HoSo(tb=tb, row=excel_row)
            ds.hoso.append(x)
        x.rows.append(excel_row)
        dc = txt(r, "dia_chi")
        if dc and not x.dia_chi:
            x.dia_chi = dc
        sbn = get(r, "so_bien_nhan").text
        if sbn:
            if not x.so_bien_nhan_raw:
                x.so_bien_nhan_raw = sbn
            elif P.norm(sbn) != P.norm(x.so_bien_nhan_raw):
                x.conflicts.append(("T12", f"hàng {excel_row} ghi Số biên nhận khác hàng {x.row} – mỗi TB chỉ 1 giá trị"))
        if not x.ghi_chu:
            x.ghi_chu = get(r, "ghi_chu").text
        for ln in P.split_lines(get(r, "file").text):
            x.files.append(P.parse_file_line(ln))
        dong = P.norm(get(r, "dong").text)
        if dong.startswith("nguoi nop"):
            line, _num = person_line(r)
            if x.nguoi_nop_raw and P.norm(line) != P.norm(x.nguoi_nop_raw):
                x.conflicts.append(("T12", f"hàng {excel_row} ghi Người nộp thứ hai – mỗi TB chỉ 1 người nộp"))
            elif line:
                x.nguoi_nop_raw = line
        elif re.match(r"chu(?![a-z])|nguoi su dung|nguoi sd", dong):   # «Chủ 1», không nhận «Chưa…»
            line, num = person_line(r)
            p, notes = P.parse_chu(line)
            p["_numeric_cell"] = num
            p["_notes"] = notes
            if dc and P.norm(dc) != P.norm(x.dia_chi):
                p["dia_chi"] = dc
            x.chu.append(p)
        elif dong.startswith("thua"):
            to, th = get(r, "so_to").text, get(r, "so_thua").text
            dt = get(r, "dien_tich").text
            line = "; ".join(s for s in (f"{to}.{th}" if to or th else "", dt, txt(r, "mdsd")) if s)
            t = P.parse_thua(line)
            for key in ("thoi_han", "nguon_goc"):
                v = txt(r, key)
                if v:
                    t[key] = v
            if dc and P.norm(dc) != P.norm(x.dia_chi):
                t["dia_chi"] = dc
            x.thua.append(t)
        else:
            x.issues.append(Issue("T01", BLOCK, f"TB {tb}: hàng {excel_row} cột Dòng ghi «{get(r, 'dong').text}» – "
                                  "chỉ nhận Người nộp / Chủ N / Thửa N", tb=tb, row=excel_row, where=f"Hàng {excel_row}"))
    return ds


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
    if _is_long(header):
        return _load_long(ds, rows, h, header)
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
        for r in _read_csv(ds.path)[0]:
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
        col_sbn = ds.columns.get("so_bien_nhan")   # Bắc Lũng: ghi Số biên nhận VBDLIS vừa cấp vào ô đang trống
        if col_sbn and h.so_bien_nhan and not str(ws.cell(row=h.row, column=col_sbn).value or "").strip():
            ws.cell(row=h.row, column=col_sbn, value=h.so_bien_nhan)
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
    from .journal import records
    from openpyxl.cell.cell import Cell, ILLEGAL_CHARACTERS_RE
    trace = wb.create_sheet("Nhật ký chạy")
    trace.append(["Thời điểm", "Lượt", "Luồng", "Số TB", "Giai đoạn", "Bước", "Lần thử", "Mức", "Diễn biến"])
    for row in records(ds.path):
        cells = []
        for value in row:
            if isinstance(value, str):
                cell = Cell(trace, value=ILLEGAL_CHARACTERS_RE.sub("", value))
                cell.data_type = "s"
                cells.append(cell)
            else:
                cells.append(value)
        trace.append(cells)
    trace.freeze_panes = "A2"
    trace.auto_filter.ref = trace.dimensions
    for col, width in zip("ABCDEFGHI", (25, 15, 8, 14, 13, 38, 10, 8, 100)):
        trace.column_dimensions[col].width = width
    wb.save(out_path)
    return out_path


# ---------------------------------------------------------------- sửa dữ liệu ngay trong app (Thêm / Sửa / Xoá)
# Bảng thô của file đang nạp: giữ nguyên cột, chỉ đổi giá trị các ô; ô không sửa giữ nguyên kiểu/công thức gốc.
LONG_TEMPLATE = ["TB", "Dòng", "Họ tên", "Ngày sinh", "Năm sinh", "Giới tính", "Loại giấy tờ", "Số giấy tờ",
                 "Số tờ", "Số thửa", "Diện tích", "MĐSD", "Nguồn gốc", "Thời hạn", "Địa chỉ", "Số biên nhận",
                 "Ghi chú"]
BACKUP_KEEP = 30          # số bản sao lưu giữ lại cho mỗi file
MAX_COLS = 200            # cột tối đa giữ nguyên khi dời dòng (tránh sheet định dạng tới cột XFD)


class Table:
    """Dữ liệu thô của 1 file: hàng tiêu đề + các dòng dữ liệu (văn bản), kèm hàng gốc để ghi lại đúng chỗ."""

    def __init__(self, path: str, sheet: str, header_row: int, header: list[str], rows: list[list[str]],
                 src: list[int], long: bool, delimiter: str = ",", pre: list[list[str]] | None = None):
        self.path, self.sheet, self.header_row, self.header = path, sheet, header_row, header
        self.rows, self.src, self.long = rows, src, long
        self.orig = {r: list(v) for r, v in zip(src, rows) if r}   # văn bản gốc theo hàng → biết ô nào đã sửa
        self.delimiter, self.pre = delimiter, pre or []
        self.cols = _map_long(header) if long else _map_columns(header)   # khóa → cột 1-based

    def col(self, key: str) -> int | None:
        """Chỉ số 0-based của cột theo khóa (tb, dong, ho_ten, dia_chi…), None nếu file không có cột đó."""
        i = self.cols.get(key)
        return i - 1 if i else None

    def get(self, row: list[str], key: str) -> str:
        i = self.col(key)
        return row[i] if i is not None and i < len(row) else ""

    def blank(self) -> list[str]:
        return [""] * len(self.header)

    def tb_of(self, i: int) -> str:
        """Số TB của dòng i (dạng ngang: dòng nối tiếp để trống TB → TB của dòng trên, như lúc nạp)."""
        for j in range(i, -1, -1):
            r = self.rows[j]
            if not any(c.strip() for c in r):
                return ""
            tb = P.clean_tb(self.get(r, "tb"))
            if tb or self.long:
                return tb
        return ""

    def rows_of_tb(self, tb: str) -> list[int]:
        tb = P.clean_tb(tb)
        return [i for i in range(len(self.rows)) if tb and self.tb_of(i) == tb]

    def tbs(self) -> list[str]:
        out: list[str] = []
        for i in range(len(self.rows)):
            t = self.tb_of(i)
            if t and t not in out:
                out.append(t)
        return out

    def changed(self, i: int) -> bool:
        return self.src[i] == 0 or self.orig.get(self.src[i]) != self.rows[i]

    def new_tb_rows(self, tb: str, dia_chi: str = "") -> list[list[str]]:
        """Khung 1 TB mới: dạng dọc = Người nộp + Chủ 1 + Thửa 1; dạng ngang = 1 dòng."""
        def mk(dong: str = "") -> list[str]:
            r = self.blank()
            for key, v in (("tb", tb), ("dong", dong), ("dia_chi", dia_chi)):
                i = self.col(key)
                if i is not None and v:
                    r[i] = v
            return r
        return [mk("Người nộp"), mk("Chủ 1"), mk("Thửa 1")] if self.long else [mk()]

    def next_dong(self, tb: str, kind: str) -> str:
        """«Chủ N» / «Thửa N» tiếp theo của TB (dạng dọc)."""
        n = 0
        for i in self.rows_of_tb(tb):
            m = re.match(rf"^{P.norm(kind)}\s*(\d+)", P.norm(self.get(self.rows[i], "dong")))
            if m:
                n = max(n, int(m.group(1)))
        return f"{kind} {n + 1}"


def read_table(path: str) -> Table:
    """Đọc file .xlsx/.xlsm/.csv thành Table. Lỗi → ValueError với lời tiếng Việt."""
    ext = os.path.splitext(path)[1].lower()
    if ext not in (".xlsx", ".xlsm", ".csv"):
        raise ValueError("Chỉ sửa được file .xlsx, .xlsm hoặc .csv")
    delim = ","
    try:
        if ext == ".csv":
            raw, delim, _enc = _read_csv(path)
            sheet, rows = "csv", [[Cell(c.strip()) for c in r] for r in raw]
        else:
            sheet, rows = _read_rows(path)
    except PermissionError:
        raise ValueError("File đang mở trong Excel – đóng lại rồi thử lại") from None
    except Exception as e:
        raise ValueError(f"Không đọc được file ({type(e).__name__})") from None
    h = _find_header(rows)
    if h is None:
        raise ValueError("Không thấy hàng tiêu đề có cột Số TB")
    header = [c.text for c in rows[h]]
    while header and not header[-1]:
        header.pop()
    n = len(header)
    body = [([c.text for c in r] + [""] * n)[:n] for r in rows[h + 1:]]
    src = list(range(h + 2, h + 2 + len(body)))
    while body and not any(c.strip() for c in body[-1]):      # bỏ dòng trống cuối file
        body.pop()
        src.pop()
    pre = [[c.text for c in r] for r in rows[:h]] if ext == ".csv" else []
    return Table(path, sheet, h + 1, header, body, src, _is_long(header), delim, pre)


def _backup(path: str) -> str:
    from . import config
    d = os.path.join(config.data_dir(), "sao-luu")
    os.makedirs(d, exist_ok=True)
    base = os.path.basename(path)
    dst = os.path.join(d, f"{datetime.now():%Y%m%d-%H%M%S-%f}_{base}")
    shutil.copyfile(path, dst)
    olds = sorted(f for f in os.listdir(d) if f.split("_", 1)[-1] == base)   # không lẫn data.xlsx với extra_data.xlsx
    for f in olds[:-BACKUP_KEEP]:
        try:
            os.remove(os.path.join(d, f))
        except OSError:
            pass
    return dst


def write_table(t: Table) -> str:
    """Ghi Table trở lại chính file, bản cũ sao lưu vào <thư mục dữ liệu app>/sao-luu (trả về đường dẫn bản đó).
    Ô không sửa giữ nguyên giá trị gốc (kiểu số, ngày, công thức); ô sửa ghi dạng chữ (giữ số 0 đầu CCCD).
    CSV luôn ghi lại bằng UTF-8 có BOM (Excel mở đúng dấu tiếng Việt), giữ dấu phân cách cũ."""
    ext = os.path.splitext(t.path)[1].lower()
    n = len(t.header)
    tmp = t.path + ".tmp~"
    try:
        bak = _backup(t.path)
        if ext == ".csv":
            with open(tmp, "w", encoding="utf-8-sig", newline="") as f:
                w = csv.writer(f, delimiter=t.delimiter)
                w.writerows(t.pre)
                w.writerow(t.header)
                w.writerows(t.rows)
        else:
            import openpyxl
            wb = openpyxl.load_workbook(t.path, keep_vba=ext == ".xlsm")
            try:
                ws = wb[t.sheet] if t.sheet in wb.sheetnames else wb.active
                width = max(n, min(ws.max_column, MAX_COLS))
                old = {r: [ws.cell(row=r, column=c).value for c in range(1, width + 1)] for r in set(t.src) if r}
                first = t.header_row + 1
                for k, row in enumerate(t.rows):
                    vals = list(old.get(t.src[k]) or [None] * width)
                    orig = t.orig.get(t.src[k])
                    for c in range(n):
                        if orig is None or orig[c] != row[c]:
                            vals[c] = row[c] if row[c] != "" else None
                    for c, v in enumerate(vals, start=1):
                        cell = ws.cell(row=first + k, column=c)
                        if cell.value != v:      # ô không đổi thì không gán lại (giữ giá trị đã tính của công thức)
                            cell.value = v
                end = first + len(t.rows)
                if ws.max_row >= end:
                    ws.delete_rows(end, ws.max_row - end + 1)
                wb.save(tmp)
            finally:
                wb.close()
        os.replace(tmp, t.path)
    except PermissionError:
        raise ValueError("File đang mở trong Excel – đóng file rồi bấm Lưu lại") from None
    except AttributeError:   # ô gộp (merged) trong vùng dữ liệu → openpyxl không cho ghi
        raise ValueError("Vùng dữ liệu có ô gộp (Merge) – bỏ gộp ô trong Excel rồi thử lại") from None
    finally:
        if os.path.exists(tmp):
            try:
                os.remove(tmp)
            except OSError:
                pass
    t.src = list(range(t.header_row + 1, t.header_row + 1 + len(t.rows)))
    t.orig = {r: list(v) for r, v in zip(t.src, t.rows)}
    return bak


def prepare_import(t: Table, src_path: str) -> dict:
    """Đọc file khác (CSV/Excel) để nạp thêm vào cuối Table, ghép cột theo tên (hoặc cùng loại cột).
    Không sửa t. Trả {'rows', 'skipped_cols', 'tbs', 'dup_tbs'} – dup_tbs = TB đã có trong file đang mở."""
    s = read_table(src_path)
    lc = _map_long(s.header)
    if not s.long and "tb" in lc and "dong" in lc:   # file nạp thêm chỉ có vài cột của dạng dọc
        s.long, s.cols = True, lc
    if s.long != t.long:
        raise ValueError("File nạp thêm khác dạng với file đang mở (một bên có cột «Dòng» Người nộp/Chủ/Thửa, "
                         "một bên mỗi TB một dòng)")
    key_of_t = {v - 1: k for k, v in t.cols.items()}
    target: dict[int, int] = {}
    skipped: list[str] = []
    for j, name in enumerate(s.header):
        hit = next((i for i, h in enumerate(t.header) if P.norm(name) and P.norm(h) == P.norm(name)), None)
        if hit is None:
            key = next((k for k, v in s.cols.items() if v - 1 == j), None)
            hit = next((i for i, k in key_of_t.items() if key and k == key), None)
        if hit is None or hit in target.values():
            if name.strip():
                skipped.append(name)
            continue
        target[j] = hit
    before = set(t.tbs())
    rows, tbs = [], []
    for k, r in enumerate(s.rows):
        if not any(c.strip() for c in r):
            continue
        row = t.blank()
        for j, i in target.items():
            row[i] = r[j] if j < len(r) else ""
        tb = s.tb_of(k)
        if not t.long and not P.clean_tb(t.get(row, "tb")) and tb:
            row[t.col("tb")] = tb            # dòng nối tiếp: ghi rõ TB để không dính vào TB cuối file đang mở
        rows.append(row)
        if tb and tb not in tbs:
            tbs.append(tb)
    return {"rows": rows, "skipped_cols": skipped, "tbs": tbs, "dup_tbs": [x for x in tbs if x in before]}


def new_data_file(path: str) -> str:
    """Tạo file dữ liệu trống dạng dọc (.xlsx hoặc .csv) chỉ có hàng tiêu đề."""
    if path.lower().endswith(".csv"):
        with open(path, "w", encoding="utf-8-sig", newline="") as f:
            csv.writer(f).writerow(LONG_TEMPLATE)
    else:
        import openpyxl
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "DuLieu"
        ws.append(LONG_TEMPLATE)
        wb.save(path)
    return path


def write_sbn(path: str, sbn: dict[str, str]) -> tuple[int, str]:
    """Ghi Số biên nhận (TB → số) vào cột «Số biên nhận» của file, dòng đầu của mỗi TB.
    Chỉ ghi khi mọi dòng của TB đó còn trống ô này (không đè số đã có). Trả về (số TB đã ghi, bản sao lưu)."""
    t = read_table(path)
    c = t.col("so_bien_nhan")
    if c is None:
        return 0, ""
    n = 0
    for tb, v in sbn.items():
        rows = t.rows_of_tb(tb)
        if not rows or not str(v or "").strip():
            continue
        if any(str(t.get(t.rows[i], "so_bien_nhan") or "").strip() for i in rows):
            continue
        r = t.rows[rows[0]]
        r.extend([""] * (c + 1 - len(r)))
        r[c] = str(v).strip()
        n += 1
    return n, (write_table(t) if n else "")
