# -*- coding: utf-8 -*-
"""Lập Excel dữ liệu + thư mục scan cho app VBDLIS Auto từ nguồn xã Bắc Lũng.

Nguồn (chỉ đọc, không sửa):
  --excel    Excel tổng (sheet kiểu "BIEU 01": mỗi dòng 1 thửa, 1 Số TB)
  --tb-dir   thư mục TB từng thửa: <TÌNH TRẠNG>_<mã xã>_<tờ>_<thửa>-TB_signed.pdf (có lớp chữ)
  --don-dir  thư mục đơn scan: <TÌNH TRẠNG>_<mã xã>_<tờ>_<thửa>[-don| đon|.don]_signed.pdf

Đầu ra (thư mục MỚI --out):
  du-lieu-<ten>-Phan-<k>.xlsx      sheet DuLieu, 19 cột, mọi ô dạng chữ "@"
  <ten> - Phan <k>/TB <key>/       DDK.pdf + TBT <tờ>_<thửa>.pdf (bản sao)
  danh-sach-<ten>.csv              danh sách hồ sơ đã lập
  can-xem-<ten>.csv                việc cần người xem (không tự lập hồ sơ)
  bao-cao-<ten>.txt                tóm tắt + kết quả tự kiểm bằng code app

Chạy:  python -I lap_excel.py --excel X.xlsx --tb-dir D1 --don-dir D2 --out OUT --ten "Noi Dong dot 3"
          [--da-lam du-lieu-cu.xlsx danh-sach-cu.csv ...] [--bo-thua 65_296:"Thửa đất đã tồn tại" ...]
          [--nhom "9575-9577,9638" ...] [--phan-size 25] [--app <thư mục app_python>]

Nhóm hồ sơ: theo CCCD; trong 1 chủ, các đoạn Số TB liền nhau có đơn gộp thành 1 hồ sơ
(DDK.pdf = đơn của thửa có Số TB nhỏ nhất); đoạn không có đơn → can-xem, không lập.
--nhom chỉ định tay 1 hồ sơ = danh sách Số TB (cùng 1 CCCD, có ít nhất 1 đơn).
"""
from __future__ import annotations

import argparse
import collections
import csv
import datetime
import hashlib
import os
import re
import shutil
import sys
import unicodedata
import warnings
from decimal import Decimal, InvalidOperation

COT = ["TB", "Dòng", "Họ tên", "Ngày sinh", "Năm sinh", "Giới tính", "Loại giấy tờ", "Số giấy tờ",
       "Số tờ", "Số thửa", "Diện tích", "MĐSD", "Nguồn gốc", "Thời hạn", "Địa chỉ", "Số biên nhận",
       "Địa chỉ tài sản", "Giấy tờ", "Ghi chú"]
# "Địa chỉ tài sản": app (excel_io, khớp ^dia chi$) KHÔNG đọc cột này – chỉ để người soát xem địa chỉ thửa.
RONG = [7, 10, 24, 12, 9, 9, 18, 15, 7, 8, 10, 7, 12, 12, 40, 14, 40, 16, 60]
COT_DS = ["TB", "Phần", "Thôn", "Họ tên", "CCCD", "Ngày sinh", "Giới tính", "Số thửa",
          "Các thửa (tờ_thửa)", "File đơn", "Ghi chú"]
COT_CX = ["Loại", "TB (khóa)", "Số TB", "Họ tên", "CCCD (che)", "Các thửa (tờ_thửa)", "File đơn",
          "Chi tiết", "Cách xử lý"]
NAM_NAY = datetime.date.today().year

# Cột Excel nguồn: khóa → regex trên tiêu đề đã bỏ dấu, viết thường
COT_NGUON = [
    ("so_tb", r"^so (tb|thong bao)$"),
    ("ho_ten", r"^ho (va )?ten"),
    ("cccd", r"^(so )?(cccd|can cuoc|giay to)"),
    ("dc_tt", r"^dia chi (thuong tru|thuong chu|lien he)|^dia chi$"),
    ("so_to", r"^(so )?to( ban do)?$"),
    ("so_thua", r"^(so )?thua( dat)?$"),
    ("thon", r"^thon"),
    ("dc_thua", r"^dia chi thua"),
    ("dien_tich", r"^dien tich"),
    ("loai_dat", r"^loai dat|^muc dich|^mdsd"),
    ("nguon_goc", r"^nguon goc"),
    ("check", r"^check"),            # vd "Check trùng tên file": có chữ → bỏ thửa
    ("stt", r"^stt$"),
]
BAT_BUOC = ("so_tb", "ho_ten", "cccd", "so_to", "so_thua", "dc_tt", "dc_thua", "dien_tich", "loai_dat")


def out(msg=""):
    print(msg, flush=True)


def che(v) -> str:
    """Che CCCD/số dài khi in ra màn hình."""
    return re.sub(r"\d{9,12}", lambda m: "#" * (len(m.group()) - 4) + m.group()[-4:], str(v))


def fold(s: str) -> str:
    s = unicodedata.normalize("NFD", str(s or "")).replace("đ", "d").replace("Đ", "D")
    s = "".join(c for c in s if unicodedata.category(c) != "Mn")
    return re.sub(r"\s+", " ", s).strip().lower()


def txt(v) -> str:
    if v is None:
        return ""
    if isinstance(v, float) and v.is_integer():
        v = int(v)
    return re.sub(r"\s+", " ", unicodedata.normalize("NFC", str(v))).strip()


def ten_key(s: str) -> str:
    return txt(s).casefold()


def so_nguyen(v) -> str | None:
    t = txt(v)
    return str(int(t)) if re.fullmatch(r"\d+", t) else None


def dien_tich(v) -> str | None:
    t = txt(v).replace(",", ".")
    try:
        d = Decimal(t)
    except InvalidOperation:
        return None
    if not d.is_finite() or d <= 0:
        return None
    return format(d.normalize(), "f")


def suy_ra(cccd: str):
    """CCCD 12 số → (năm sinh, giới tính) như parsing.cccd_suy_ra của app."""
    if not re.fullmatch(r"\d{12}", cccd or ""):
        return None
    g = int(cccd[3])
    nam = 1900 + (g // 2) * 100 + int(cccd[4:6])
    if not 1900 <= nam <= NAM_NAY:
        return None
    return str(nam), ("Nữ" if g % 2 else "Nam")


def tt(to, thua) -> str:
    return f"{to}_{thua}"


def sha1(path: str) -> str:
    h = hashlib.sha1()
    with open(path, "rb") as f:
        for b in iter(lambda: f.read(1 << 20), b""):
            h.update(b)
    return h.hexdigest()


def trong(a: str, b: str) -> bool:
    """a nằm trong (hoặc bằng) thư mục b."""
    a, b = os.path.normcase(os.path.abspath(a)), os.path.normcase(os.path.abspath(b))
    return a == b or a.startswith(b.rstrip("\\/") + os.sep)


# ---------------------------------------------------------------- đọc Excel nguồn
def doc_excel(path: str, sheet: str | None):
    import openpyxl
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    names = [sheet] if sheet else wb.sheetnames
    for name in names:
        if name not in wb.sheetnames:
            sys.exit(f"Không có sheet '{name}' trong Excel nguồn")
        rows = list(wb[name].iter_rows(values_only=True))
        for h in range(min(15, len(rows))):
            head = [fold(c) for c in rows[h]]
            col = {}
            for key, rx in COT_NGUON:
                for i, c in enumerate(head):
                    if c and re.search(rx, c) and i not in col.values():
                        col[key] = i
                        break
            if all(k in col for k in ("so_tb", "ho_ten", "cccd", "so_to", "so_thua")):
                thieu = [k for k in BAT_BUOC if k not in col]
                if thieu:
                    sys.exit(f"Sheet '{name}' thiếu cột: {', '.join(thieu)}")
                wb.close()
                return name, h + 1, col, rows[h + 1:]
    wb.close()
    sys.exit("Không tìm thấy sheet có các cột Số TB, Họ tên, CCCD, Số tờ, Số thửa")


def lam_dong(col, rows, header_row):
    """Chuẩn hoá từng dòng → list dict; lỗi dòng ghi vào d['loi']."""
    ds, bo_trong = [], 0
    for i, r in enumerate(rows):
        g = lambda k: r[col[k]] if k in col and col[k] < len(r) else None  # noqa: E731
        if all(v in (None, "") for v in r):
            bo_trong += 1
            continue
        d = {"hang": header_row + 1 + i, "loi": []}
        d["so_tb"] = so_nguyen(g("so_tb"))
        if d["so_tb"] is None:
            if txt(g("so_tb")) == "" and txt(g("ho_ten")) == "":
                bo_trong += 1
                continue
            d["loi"].append(f"Số TB không phải số nguyên ('{che(txt(g('so_tb')))}')")
        d["ho_ten"] = txt(g("ho_ten"))
        if not d["ho_ten"]:
            d["loi"].append("thiếu Họ tên")
        raw = txt(g("cccd"))
        so = re.sub(r"\D", "", raw)
        d["cccd_them0"] = False
        if raw and not re.fullmatch(r"[\d .]+", raw):
            d["loi"].append("CCCD có ký tự lạ")
        if len(so) == 11:
            so, d["cccd_them0"] = "0" + so, True
        d["cccd"] = so
        if len(so) != 12:
            d["loi"].append(f"CCCD không đủ 12 số ({len(so)} số)")
        elif not suy_ra(so):
            d["loi"].append("CCCD không suy ra được năm sinh hợp lệ")
        d["so_to"], d["so_thua"] = so_nguyen(g("so_to")), so_nguyen(g("so_thua"))
        if d["so_to"] is None or d["so_thua"] is None:
            d["loi"].append(f"Số tờ/thửa không phải số nguyên ('{txt(g('so_to'))}'/'{txt(g('so_thua'))}')")
        d["dien_tich"] = dien_tich(g("dien_tich"))
        if d["dien_tich"] is None:
            d["loi"].append(f"Diện tích không hợp lệ ('{txt(g('dien_tich'))}')")
        d["dc_tt"], d["dc_thua"] = txt(g("dc_tt")), txt(g("dc_thua"))
        if not d["dc_tt"]:
            d["loi"].append("thiếu Địa chỉ thường trú")
        if not d["dc_thua"]:
            d["loi"].append("thiếu Địa chỉ thửa đất")
        d["loai_dat"] = txt(g("loai_dat"))
        if not d["loai_dat"]:
            d["loi"].append("thiếu Loại đất")
        d["thon"], d["nguon_goc"], d["check"] = txt(g("thon")), txt(g("nguon_goc")), txt(g("check"))
        ds.append(d)
    # trùng Số TB / tờ_thửa trong nguồn
    for k, ten in (("so_tb", "Số TB"), ("tt", "tờ_thửa")):
        dem = collections.Counter(
            (d["so_tb"] if k == "so_tb" else tt(d["so_to"], d["so_thua"])) for d in ds
            if (d["so_tb"] if k == "so_tb" else (d["so_to"] and d["so_thua"])))
        for d in ds:
            v = d["so_tb"] if k == "so_tb" else (tt(d["so_to"], d["so_thua"]) if d["so_to"] and d["so_thua"] else None)
            if v and dem[v] > 1:
                d["loi"].append(f"trùng {ten} {v} trong Excel ({dem[v]} dòng)")
    return ds, bo_trong


# ---------------------------------------------------------------- đánh chỉ mục file
TB_RE = re.compile(r"_(\d+)_(\d+)\s*-\s*TB(.*)\.pdf$", re.I)
DON_RE = re.compile(r"^[A-Za-z]+_\d+_(\d+)_(\d+)(?!\d)(.*)\.pdf$")


def liet_ke(d: str):
    try:
        return sorted(e.name for e in os.scandir(d) if e.is_file() and e.name.lower().endswith(".pdf"))
    except FileNotFoundError:
        sys.exit(f"Không thấy thư mục: {d}")


def chi_muc_tb(d: str):
    idx = collections.defaultdict(list)
    for n in liet_ke(d):
        m = TB_RE.search(n)
        if not m:
            continue
        rest = m.group(3).lower()
        hang = 0 if rest == "_signed" else (1 if "signed" in rest and "(" not in rest else
                                              (2 if "signed" in rest else 3))
        idx[(str(int(m.group(1))), str(int(m.group(2))))].append((hang, len(n), n))
    return {k: [x[2] for x in sorted(v)] for k, v in idx.items()}


def chi_muc_don(d: str):
    idx = collections.defaultdict(list)
    for n in liet_ke(d):
        m = DON_RE.match(n)
        if not m or re.search(r"[-_\s.]tb", m.group(3), re.I):
            continue
        rest = fold(m.group(3))
        hang = (0 if "don" in rest else 1) + (0 if "(" not in rest else 2)
        idx[(str(int(m.group(1))), str(int(m.group(2))))].append((hang, len(n), n))
    return {k: [x[2] for x in sorted(v)] for k, v in idx.items()}


# ---------------------------------------------------------------- đọc chữ trên TB
def mo_pdf():
    warnings.filterwarnings("ignore")
    try:
        import pymupdf as fitz
    except ImportError:
        import fitz
    return fitz


def doc_tb(fitz, path: str) -> dict:
    try:
        doc = fitz.open(path)
        t = "\n".join(p.get_text() for p in doc)
        doc.close()
    except Exception as e:  # noqa: BLE001
        return {"loi": f"không mở được PDF ({type(e).__name__})"}
    t = unicodedata.normalize("NFC", t)
    r = {}
    m = re.search(r"Số\s*:\s*(\d+)\s*/\s*TB", t)
    r["so_tb"] = str(int(m.group(1))) if m else None
    m = re.search(r"Tên\s*:\s*(?:Hộ\s+)?(?:ông\s*\(\s*bà\s*\)|ông|bà)?\s*:?\s*([^\n]+)", t, re.I)
    r["ten"] = txt(m.group(1)) if m else None
    m = re.search(r"Giấy tờ nhân thân[^:\n]*:\s*([0-9][0-9 .]*)", t)
    r["cccd"] = re.sub(r"\D", "", m.group(1)) if m else None
    m = re.search(r"Thửa đất số\s*:\s*(\d+)\s*;\s*b\)\s*Tờ bản đồ số\s*:\s*(\d+)", t)
    r["thua"], r["to"] = (str(int(m.group(1))), str(int(m.group(2)))) if m else (None, None)
    m = re.search(r"Diện tích\s*:\s*([\d.,]+)\s*m", t)
    r["dien_tich"] = dien_tich(m.group(1)) if m else None
    m = re.search(r"mục đích\s*:\s*([^,\n]+?)\s*,", t)
    r["mdsd"] = txt(m.group(1)) if m else None
    return r


def so_tb_pdf(d: dict, info: dict) -> list[str]:
    if info.get("loi"):
        return [info["loi"]]
    lech = []
    if info["so_tb"] != d["so_tb"]:
        lech.append(f"Số TB trên PDF {info['so_tb']} ≠ Excel {d['so_tb']}")
    if info["ten"] is None or ten_key(info["ten"]) != ten_key(d["ho_ten"]):
        lech.append("Họ tên trên PDF khác Excel" + (f" ('{info['ten']}')" if info["ten"] else " (không đọc được)"))
    if info["cccd"] != d["cccd"]:
        lech.append("CCCD trên PDF khác Excel" + (f" ({che(info['cccd'])})" if info["cccd"] else " (không đọc được)"))
    if (info["to"], info["thua"]) != (d["so_to"], d["so_thua"]):
        lech.append(f"tờ/thửa trên PDF {info['to']}/{info['thua']} ≠ Excel {d['so_to']}/{d['so_thua']}")
    if info["dien_tich"] is None or Decimal(info["dien_tich"]) != Decimal(d["dien_tich"] or "0"):
        lech.append(f"diện tích trên PDF {info['dien_tich']} ≠ Excel {d['dien_tich']}")
    if info["mdsd"] is None or fold(info["mdsd"]) != fold(d["loai_dat"]):
        lech.append(f"mục đích trên PDF '{info['mdsd']}' ≠ Excel '{d['loai_dat']}'")
    return lech


# ---------------------------------------------------------------- file đã làm
def doc_da_lam(paths):
    """→ ({tt: file} thửa đã làm, {cccd: file}, {TB khóa: file}, {tt: (lý do, file)} thửa đã bỏ lần trước)."""
    import openpyxl
    thua, cccd, tbk, bo_truoc = {}, {}, {}, {}

    def doc_bo(ghi, ten):
        m = re.search(r"bỏ thửa\s*:\s*([^;]*)", txt(ghi))
        for x in re.finditer(r"(\d+)\s*/\s*(\d+)\s*(?:\(([^)]*)\))?", m.group(1) if m else ""):
            bo_truoc.setdefault(tt(int(x.group(2)), int(x.group(1))), (x.group(3) or "", ten))
    def doc_mot(p, ten):
        if p.lower().endswith(".csv"):
            with open(p, encoding="utf-8-sig", newline="") as f:
                rd = csv.DictReader(f)
                cot_tt = next((c for c in (rd.fieldnames or []) if fold(c).startswith("cac thua")), None)
                if not cot_tt:
                    sys.exit(f"--da-lam: {ten} không có cột 'Các thửa (tờ_thửa)'")
                for r in rd:
                    for x in (r.get(cot_tt) or "").split():
                        m = re.fullmatch(r"(\d+)_(\d+)", x)
                        if m:
                            thua.setdefault(tt(int(m.group(1)), int(m.group(2))), ten)
                    c = re.sub(r"\D", "", r.get("CCCD") or "")
                    if c:
                        cccd.setdefault(c, ten)
                    if so_nguyen(r.get("TB")):
                        tbk.setdefault(so_nguyen(r.get("TB")), ten)
                    doc_bo(r.get("Ghi chú"), ten)
        elif p.lower().endswith((".xlsx", ".xlsm")):
            wb = openpyxl.load_workbook(p, read_only=True, data_only=True)
            ws = wb["DuLieu"] if "DuLieu" in wb.sheetnames else wb.worksheets[0]
            rows = list(ws.iter_rows(values_only=True))
            wb.close()
            h = next((i for i, r in enumerate(rows[:15])
                      if {"tb", "dong", "so to", "so thua"} <= {fold(c) for c in r}), None)
            if h is None:
                sys.exit(f"--da-lam: {ten} không có tiêu đề TB/Dòng/Số tờ/Số thửa")
            head = [fold(c) for c in rows[h]]
            ci = {k: head.index(k) for k in ("tb", "dong", "so to", "so thua")}
            ci["sgt"] = head.index("so giay to") if "so giay to" in head else None
            ci["ghi"] = head.index("ghi chu") if "ghi chu" in head else None
            for r in rows[h + 1:]:
                dong = fold(r[ci["dong"]])
                if ci["ghi"] is not None and dong == "nguoi nop":
                    doc_bo(r[ci["ghi"]], ten)
                if so_nguyen(r[ci["tb"]]):
                    tbk.setdefault(so_nguyen(r[ci["tb"]]), ten)
                if dong.startswith("thua"):
                    to, th = so_nguyen(r[ci["so to"]]), so_nguyen(r[ci["so thua"]])
                    if to and th:
                        thua.setdefault(tt(to, th), ten)
                elif ci["sgt"] is not None and dong.startswith(("chu", "nguoi nop")):
                    c = re.sub(r"\D", "", txt(r[ci["sgt"]]))
                    if c:
                        cccd.setdefault(c, ten)
        else:
            sys.exit(f"--da-lam chỉ nhận .xlsx hoặc .csv: {ten}")

    for p in paths or []:
        ten = os.path.basename(p)
        if not os.path.isfile(p):
            sys.exit(f"--da-lam: không thấy file {p}")
        try:
            doc_mot(p, ten)
        except Exception as e:  # noqa: BLE001 – file hỏng/sai dạng: dừng, không lập khi chưa biết thửa đã làm
            sys.exit(f"--da-lam: không đọc được {ten}: {type(e).__name__}: {e}")
    return thua, cccd, tbk, bo_truoc


# ---------------------------------------------------------------- ghi đầu ra
def ghi_xlsx(path: str, rows: list[list[str]]):
    import openpyxl
    from openpyxl.styles import Font
    from openpyxl.utils import get_column_letter
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "DuLieu"
    ws.append(COT)
    for c in ws[1]:
        c.font = Font(bold=True)
    for r in rows:
        ws.append([v if v not in ("", None) else None for v in r])
    for row in ws.iter_rows(min_row=2, max_row=ws.max_row, max_col=len(COT)):
        for c in row:
            c.number_format = "@"
            if c.value is not None and not isinstance(c.value, str):
                c.value = str(c.value)
    for i, w in enumerate(RONG, 1):
        ws.column_dimensions[get_column_letter(i)].width = w
    ws.freeze_panes = "C2"
    wb.save(path)


def ghi_csv(path: str, cols, rows):
    with open(path, "w", encoding="utf-8-sig", newline="") as f:
        w = csv.writer(f)
        w.writerow(cols)
        w.writerows(rows)


# ---------------------------------------------------------------- tự kiểm bằng code app
def tu_kiem(app: str, phan: list[tuple[str, str]]):
    sys.dont_write_bytecode = True
    app = os.path.abspath(app)
    if not os.path.isfile(os.path.join(app, "vbdlis_auto", "excel_io.py")):
        return [f"--app không chứa vbdlis_auto/excel_io.py: {app}"]
    sys.path.insert(0, app)
    try:
        from vbdlis_auto import excel_io, scan_dir, validator
    except Exception as e:  # noqa: BLE001
        return [f"Không import được vbdlis_auto: {type(e).__name__}: {e}"]
    lines = []
    for xlsx, d in phan:
        ds = excel_io.load(xlsx)
        att = scan_dir.attach(ds, d)
        validator.validate(ds, stage_c=True, stage_a=True)
        iss = ds.all_issues()
        lv = collections.Counter(i.level for i in iss)
        by = collections.Counter(f"{i.level}{i.code}" for i in iss)
        lines.append(f"{os.path.basename(xlsx)}: {len(ds.hoso)} TB, thư mục khớp {att.get('matched')}/{len(ds.hoso)}, "
                     f"⛔ {lv.get('⛔', 0)}, ⚠ {lv.get('⚠', 0)}, khác {sum(lv.values()) - lv.get('⛔', 0) - lv.get('⚠', 0)}")
        if by:
            lines.append("    mã: " + ", ".join(f"{k}×{v}" for k, v in sorted(by.items())))
        for i in iss:
            if i.level == "⛔":
                lines.append(f"    ⛔ TB {i.tb} {i.where}: {i.code} – {che(i.message)}")
        if att.get("missing"):
            lines.append(f"    TB không có thư mục: {', '.join(att['missing'][:20])}")
    return lines


# ---------------------------------------------------------------- chính
def main():
    sys.stdout.reconfigure(encoding="utf-8")
    sys.stderr.reconfigure(encoding="utf-8")
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--excel", required=True)
    ap.add_argument("--sheet")
    ap.add_argument("--tb-dir", required=True)
    ap.add_argument("--don-dir", required=True)
    ap.add_argument("--out", required=True, help="thư mục MỚI (chưa có hoặc rỗng)")
    ap.add_argument("--ten", required=True, help='tên đợt, vd "Noi Dong dot 3"')
    ap.add_argument("--da-lam", nargs="+", default=[], help="du-lieu-*.xlsx / danh-sach-*.csv đã chạy")
    ap.add_argument("--bo-thua", nargs="*", default=[], help='tờ_thửa[:lý do], vd 65_296:"Thửa đất đã tồn tại"')
    ap.add_argument("--phan-size", type=int, default=25)
    ap.add_argument("--nhom", nargs="*", default=[],
                    help='1 hồ sơ = các Số TB chỉ định, vd "9575-9577,9638" (sau khi xem đơn)')
    ap.add_argument("--app", help="thư mục app_python (có vbdlis_auto) để tự kiểm")
    a = ap.parse_args()

    if a.phan_size < 1:
        sys.exit("--phan-size phải ≥ 1")
    if re.search(r'[\\/:*?"<>|]', a.ten) or not a.ten.strip():
        sys.exit("--ten không được chứa \\ / : * ? \" < > |")
    nguon = [os.path.dirname(os.path.abspath(a.excel)), a.tb_dir, a.don_dir] + \
            [os.path.dirname(os.path.abspath(p)) for p in a.da_lam]
    for s in nguon:
        if trong(a.out, s):
            sys.exit(f"--out nằm trong thư mục nguồn ({s}) – chọn thư mục khác")
    if os.path.exists(a.out) and (not os.path.isdir(a.out) or os.listdir(a.out)):
        sys.exit(f"--out đã có và không rỗng: {a.out}")

    bo = {}
    for x in a.bo_thua:
        m = re.fullmatch(r"\s*(\d+)_(\d+)\s*(?::\s*(.+))?", x)
        if not m:
            sys.exit(f"--bo-thua sai dạng tờ_thửa[:lý do]: {x}")
        bo[tt(int(m.group(1)), int(m.group(2)))] = txt(m.group(3)) or "bỏ theo yêu cầu"

    sheet, hr, col, raw = doc_excel(a.excel, a.sheet)
    rows, bo_trong = lam_dong(col, raw, hr)
    out(f"Excel: sheet '{sheet}', tiêu đề hàng {hr}, {len(rows)} dòng thửa (bỏ {bo_trong} dòng trống)")

    tb_idx, don_idx = chi_muc_tb(a.tb_dir), chi_muc_don(a.don_dir)
    out(f"TB: {sum(len(v) for v in tb_idx.values())} file / {len(tb_idx)} tờ_thửa; "
        f"đơn: {sum(len(v) for v in don_idx.values())} file / {len(don_idx)} tờ_thửa")
    da_thua, da_cccd, da_tb, bo_truoc = doc_da_lam(a.da_lam)
    if a.da_lam:
        out(f"Đã làm: {len(da_thua)} thửa, {len(da_cccd)} CCCD, {len(da_tb)} TB khóa từ {len(a.da_lam)} file")

    fitz = mo_pdf()
    excel_tt = {tt(d["so_to"], d["so_thua"]) for d in rows if d["so_to"] and d["so_thua"]}
    for k in bo:
        if k not in excel_tt:
            sys.exit(f"--bo-thua {k}: không có trong Excel")
    for d in rows:
        k = (d["so_to"], d["so_thua"])
        d["tt"] = tt(*k) if all(k) else None
        d["tb_file"] = (tb_idx.get(k) or [None])[0]
        d["tb_ban"] = len(tb_idx.get(k) or [])
        d["don"] = don_idx.get(k) or []
        d["pdf_lech"] = so_tb_pdf(d, doc_tb(fitz, os.path.join(a.tb_dir, d["tb_file"]))) if d["tb_file"] else []
        d["bo"] = bo.get(d["tt"]) or (d["check"] if d["check"] else None)

    can_xem = []        # list[list]

    def cx(loai, key, chu, ds_dong, chi_tiet, xu_ly):
        so_tb = sorted((r["so_tb"] for r in ds_dong if r["so_tb"]), key=int)
        can_xem.append([loai, key or "", (f"{so_tb[0]}–{so_tb[-1]}" if len(so_tb) > 1 else "".join(so_tb)),
                        chu.get("ten", ""), che(chu.get("cccd", "")),
                        " ".join(r["tt"] or "?" for r in ds_dong),
                        " | ".join(sorted({f for r in ds_dong for f in r["don"]})), chi_tiet, xu_ly])

    # file trong thư mục đơn không đọc được tờ_thửa
    for n in liet_ke(a.don_dir):
        m = DON_RE.match(n)
        if not m:
            can_xem.append(["Tên file đơn lạ", "", "", "", "", "", n, "không đọc được tờ_thửa từ tên file",
                            "xem file; đổi tên bản sao theo <TÌNH TRẠNG>_<mã xã>_<tờ>_<thửa>-don.pdf nếu là đơn"])
    # đơn không khớp thửa nào trong Excel
    for k, fs in sorted(don_idx.items(), key=lambda x: (int(x[0][0]), int(x[0][1]))):
        if tt(*k) not in excel_tt:
            can_xem.append(["Đơn không khớp thửa nào", "", "", "", "", tt(*k), " | ".join(fs),
                            "tên file đơn ghi tờ_thửa không có trong Excel",
                            "mở đơn xem thửa thật; sửa tên bản sao hoặc báo người lập Excel"])
        if len(fs) > 1 and len({sha1(os.path.join(a.don_dir, f)) for f in fs}) > 1:
            can_xem.append(["Đơn trùng tờ_thửa", "", "", "", "", tt(*k), " | ".join(fs),
                            f"{len(fs)} file đơn khác nội dung cùng tờ_thửa; đã chọn {fs[0]}",
                            "xem file nào đúng"])

    # nhóm theo CCCD
    nhom = collections.OrderedDict()
    for d in sorted(rows, key=lambda r: int(r["so_tb"] or 10**9)):
        nhom.setdefault(d["cccd"] or f"?{d['hang']}", []).append(d)

    # --nhom: mỗi giá trị là danh sách Số TB "a-b,c" → 1 hồ sơ riêng (người dùng đã xem đơn)
    tb2row = {d["so_tb"]: d for d in rows if d["so_tb"]}
    tb_nhom, so_nhom = {}, 0
    for x in a.nhom:
        ds_tb = []
        for part in re.split(r"[,;\s]+", x.strip()):
            if not part:
                continue
            m = re.fullmatch(r"(\d+)(?:-(\d+))?", part)
            if not m:
                sys.exit(f"--nhom sai dạng (vd 9575-9577,9638): {x}")
            lo, hi = int(m.group(1)), int(m.group(2) or m.group(1))
            if hi < lo or hi - lo > 300:
                sys.exit(f"--nhom khoảng Số TB sai: {part}")
            ds_tb += [str(n) for n in range(lo, hi + 1)]
        if not ds_tb:
            sys.exit(f"--nhom rỗng: '{x}'")
        thieu = [n for n in ds_tb if n not in tb2row]
        if thieu:
            sys.exit(f"--nhom {x}: Số TB không có trong Excel: {', '.join(thieu[:10])}")
        if len({tb2row[n]["cccd"] for n in ds_tb}) > 1:
            sys.exit(f"--nhom {x}: các Số TB thuộc nhiều CCCD khác nhau")
        for n in ds_tb:
            if n in tb_nhom:
                sys.exit(f"--nhom: Số TB {n} nằm trong 2 nhóm")
            tb_nhom[n] = so_nhom
        so_nhom += 1

    def doan(ds):
        """Chia các dòng (đã xếp theo Số TB) thành các đoạn Số TB liền nhau."""
        kq, cur = [], []
        for r in ds:
            if cur and int(r["so_tb"]) != int(cur[-1]["so_tb"]) + 1:
                kq.append(cur)
                cur = []
            cur.append(r)
        return kq + ([cur] if cur else [])

    def mo_ta(ds_doan):
        return "; ".join(
            (f"{d[0]['so_tb']}–{d[-1]['so_tb']}" if len(d) > 1 else d[0]["so_tb"])
            + f" ({len(d)} thửa, đơn: " + (", ".join(f for r in d for f in r["don"][:1]) or "không") + ")"
            for d in ds_doan)

    hoso, dem = [], collections.Counter()

    def lap(ds_dong, chu, cccd, tay):
        """Lập 1 hồ sơ từ các dòng (đã xếp theo Số TB); lỗi thì ghi cần xem, không lập."""
        nhan = "Nhóm --nhom: " if tay else ""
        bo_dong = [r for r in ds_dong if r["bo"]]
        giu = [r for r in ds_dong if not r["bo"]]
        if not giu:
            dem["bo_het"] += 1
            cx(nhan + "Bỏ hết thửa", "", chu, ds_dong, "mọi thửa đều bị bỏ (--bo-thua / cột Check)", "không lập hồ sơ")
            return
        thieu_tb = [r for r in giu if not r["tb_file"]]
        if thieu_tb:
            dem["thieu_tb"] += 1
            cx(nhan + "Thiếu file TB", "", chu, thieu_tb, f"{len(thieu_tb)} thửa không có file TB trong --tb-dir",
               "tìm TB hoặc thêm --bo-thua tờ_thửa:\"Scan thiếu\"")
            return
        lech = [f"{r['tt']}: {'; '.join(r['pdf_lech'])}" for r in giu if r["pdf_lech"]]
        if lech:
            dem["lech_pdf"] += 1
            cx(nhan + "Lệch TB PDF", "", chu, giu, " | ".join(lech), "xem TB đã ký và Excel, sửa chỗ sai")
            return
        don = [(r, f) for r in ds_dong for f in r["don"][:1]]
        if not don:
            dem["khong_don"] += 1
            cx(nhan + "Không có đơn", "", chu, ds_dong, "không file đơn nào mang tờ_thửa của nhóm này",
               "thêm vào --nhom một Số TB có đơn, hoặc tìm đơn scan")
            return
        key, ddk = giu[0]["so_tb"], don[0][1]
        ghi = ""
        if bo_dong:
            ghi = "bỏ thửa: " + ", ".join(f"{r['so_thua']}/{r['so_to']} ({r['bo']})" for r in bo_dong) + "; "
        ghi += f"TB Excel {giu[0]['so_tb']}–{giu[-1]['so_tb']}; đơn: {ddk}"
        if len(don) > 1:
            ghi += "; đơn khác: " + ", ".join(f for _, f in don[1:])
            dem["nhieu_don"] += 1
            cx(nhan + "Nhiều đơn (đã gộp)", key, chu, ds_dong,
               f"{len(don)} đơn, đoạn Số TB: {mo_ta(doan(ds_dong))}; DDK.pdf lấy {ddk}, đơn khác chỉ ghi ở Ghi chú",
               "soát đơn: đúng 1 hồ sơ thì giữ; là đơn riêng thì chạy lại với --nhom cho từng đơn")
        if bo_dong:
            cx(nhan + "Đã bỏ thửa", key, chu, bo_dong, "; ".join(f"{r['tt']}: {r['bo']}" for r in bo_dong),
               "thửa này không có trong hồ sơ; xử lý riêng nếu cần")
        if any(r["cccd_them0"] for r in ds_dong):
            cx("CCCD thêm số 0", key, chu, ds_dong, "Excel lưu CCCD 11 số, đã thêm 0 đầu (khớp TB PDF)", "soát thẻ")
        if any(r["tb_ban"] > 1 for r in giu):
            dem["tb_nhieu_ban"] += 1
        dem["tay"] += tay
        hoso.append({"key": key, "chu": chu, "giu": giu, "ddk": ddk, "ghi": ghi, "cccd": cccd,
                     "thon": giu[0]["thon"], "ns": suy_ra(cccd), "tay": tay})

    for cccd, ds_dong in nhom.items():
        ten_set = collections.OrderedDict((ten_key(r["ho_ten"]), r["ho_ten"]) for r in ds_dong)
        chu = {"ten": " / ".join(ten_set.values()), "cccd": cccd}
        loi_dong = [f"{r['tt'] or 'hàng ' + str(r['hang'])}: {'; '.join(r['loi'])}" for r in ds_dong if r["loi"]]
        if loi_dong:
            dem["loi_dong"] += 1
            cx("Dữ liệu Excel lỗi", "", chu, ds_dong, " | ".join(loi_dong), "sửa Excel nguồn (bản sao) rồi chạy lại")
            continue
        if len(ten_set) > 1:
            dem["nhieu_ten"] += 1
            cx("CCCD nhiều tên", "", chu, ds_dong, f"{len(ten_set)} tên cùng 1 CCCD",
               "xem thẻ CCCD trong đơn, sửa tên/CCCD trong Excel (bản sao)")
            continue
        # nhóm do người dùng chỉ định (--nhom): chỉ chặn khi trùng thửa đã làm
        tay = collections.defaultdict(list)
        for r in ds_dong:
            if r["so_tb"] in tb_nhom:
                tay[tb_nhom[r["so_tb"]]].append(r)
        for _, g in sorted(tay.items()):
            trung = [r for r in g if r["tt"] in da_thua]
            if trung:
                dem["tay_trung"] += 1
                cx("Nhóm --nhom trùng thửa đã làm", "", chu, trung,
                   f"đã có trong {', '.join(sorted({da_thua[r['tt']] for r in trung}))}",
                   "bỏ các Số TB này khỏi --nhom; KHÔNG chạy lại A/B")
                continue
            lap(g, chu, cccd, True)
        con = [r for r in ds_dong if r["so_tb"] not in tb_nhom]
        if not con:
            continue
        # chủ đã làm (trùng thửa hoặc CCCD trong file đã làm): phần còn lại chỉ ghi cần xem
        done = [r for r in con if r["tt"] in da_thua]
        if done or cccd in da_cccd:
            con2 = [r for r in con if r["tt"] not in da_thua]
            if not con2:
                dem["da_lam_het"] += 1
                continue
            dem["da_lam_mot_phan"] += 1
            nguon_dl = sorted({da_thua[r["tt"]] for r in done} | ({da_cccd[cccd]} if cccd in da_cccd else set()))
            ly_do = [f"{r['tt']} đã bỏ ở {bo_truoc[r['tt']][1]} ({bo_truoc[r['tt']][0]})"
                     for r in con2 if r["tt"] in bo_truoc]
            cx("Chủ đã làm một phần", "", chu, con2,
               (f"đã có {len(done)} thửa của chủ này" if done else "CCCD này (không trùng thửa) đã có")
               + f" trong {', '.join(nguon_dl)}; còn lại: {mo_ta(doan(con2))}"
               + (" | " + "; ".join(ly_do) if ly_do else ""),
               "KHÔNG chạy lại A/B hồ sơ cũ. Thửa đã bỏ lần trước thì bỏ qua; "
               "đoạn còn lại có đơn riêng chưa làm thì xem đơn rồi chạy lại với --nhom <Số TB>")
            continue
        # tự nhóm: các đoạn Số TB liền nhau có đơn → gộp 1 hồ sơ; đoạn không có đơn → cần xem
        runs = doan(con)
        co = [d for d in runs if any(r["don"] for r in d)]
        if not co:
            dem["khong_don"] += 1
            cx("Chủ không có đơn", "", chu, con, "không file đơn nào mang tờ_thửa của chủ này",
               "tìm đơn scan (có thể đặt tên theo thửa khác), rồi chạy lại hoặc dùng --nhom")
            continue
        for d in runs:
            if not any(r["don"] for r in d):
                dem["doan_khong_don"] += 1
                cx("Đoạn TB không có đơn", "", chu, d,
                   f"chủ có {len(runs)} đoạn Số TB: {mo_ta(runs)}; đoạn này không có file đơn nên KHÔNG đưa vào hồ sơ",
                   "thửa nằm trong đơn của đoạn khác (xem đơn) thì chạy lại với --nhom gộp các Số TB; "
                   "đơn riêng chưa scan thì chờ")
        lap([r for d in co for r in d], chu, cccd, False)

    hoso.sort(key=lambda h: int(h["key"]))
    phan = [hoso[i:i + a.phan_size] for i in range(0, len(hoso), a.phan_size)]

    # kiểm đường dẫn trước khi ghi
    os.makedirs(a.out, exist_ok=True)
    out_abs = os.path.abspath(a.out)
    for k, ph in enumerate(phan, 1):
        for h in ph:
            for r in h["giu"]:
                p = os.path.join(out_abs, f"{a.ten} - Phan {k}", f"TB {h['key']}", f"TBT {r['tt']}.pdf")
                if len(p) >= 250:
                    sys.exit(f"Đường dẫn quá dài ({len(p)} ký tự) – chọn --out ngắn hơn: {p}")

    # ghi can-xem ngay; danh-sach ghi lại sau mỗi phần → sao chép lỗi giữa chừng vẫn còn 2 file này
    ghi_csv(os.path.join(out_abs, f"can-xem-{a.ten}.csv"), COT_CX, can_xem)
    ds_path = os.path.join(out_abs, f"danh-sach-{a.ten}.csv")
    ds_rows, phan_out = [], []
    for k, ph in enumerate(phan, 1):
        xrows = []
        thu_muc = os.path.join(out_abs, f"{a.ten} - Phan {k}")
        for h in ph:
            r0, key = h["giu"][0], h["key"]
            nam, gt = h["ns"]
            xrows.append([key, "Người nộp", r0["ho_ten"], "", "", "", "", h["cccd"], "", "", "", "", "", "",
                          r0["dc_tt"], "", r0["dc_thua"], "Đơn đăng ký+GT", h["ghi"]])
            xrows.append([key, "Chủ 1", r0["ho_ten"], "", nam, gt, "Căn cước công dân", h["cccd"], "", "", "",
                          "", "", "", r0["dc_tt"], "", "", "", ""])
            for i, r in enumerate(h["giu"], 1):
                xrows.append([key, f"Thửa {i}", "", "", "", "", "", "", r["so_to"], r["so_thua"], r["dien_tich"],
                              r["loai_dat"], "", "", r["dc_thua"], "", "", "", ""])
            dst = os.path.join(thu_muc, f"TB {key}")
            os.makedirs(dst)
            cap = [(os.path.join(a.don_dir, h["ddk"]), os.path.join(dst, "DDK.pdf"))]
            cap += [(os.path.join(a.tb_dir, r["tb_file"]), os.path.join(dst, f"TBT {r['tt']}.pdf")) for r in h["giu"]]
            for s, t in cap:
                shutil.copyfile(s, t)
                if os.path.getsize(s) != os.path.getsize(t) or sha1(s) != sha1(t):
                    sys.exit(f"Sao chép lỗi: {t}")
            ds_rows.append([key, f"Phan-{k}", h["thon"], r0["ho_ten"], h["cccd"], "", gt, str(len(h["giu"])),
                            " ".join(r["tt"] for r in h["giu"]), h["ddk"], h["ghi"]])
        xlsx = os.path.join(out_abs, f"du-lieu-{a.ten}-Phan-{k}.xlsx")
        ghi_xlsx(xlsx, xrows)
        phan_out.append((xlsx, thu_muc))
        ghi_csv(ds_path, COT_DS, ds_rows)

    # báo cáo
    so_thua = sum(len(h["giu"]) for h in hoso)
    loai = collections.Counter(c[0] for c in can_xem)
    ng = collections.Counter(r["nguon_goc"] for r in rows if r["nguon_goc"])
    bc = [f"Lập Excel VBDLIS – {a.ten}",
          f"Nguồn: {os.path.basename(a.excel)} (sheet {sheet}), {len(rows)} dòng thửa, {len(nhom)} chủ (theo CCCD)",
          f"Kết quả: {len(hoso)} hồ sơ, {so_thua} thửa, {len(phan)} phần (≤{a.phan_size} hồ sơ/phần)",
          f"Bỏ qua vì đã làm hết: {dem['da_lam_het']} chủ; đã làm một phần: {dem['da_lam_mot_phan']} chủ",
          f"Nhóm --nhom: {len(a.nhom)} nhóm, lập được {dem['tay']} hồ sơ" if a.nhom
          else "Nhóm tự động theo đoạn Số TB liền nhau (không dùng --nhom)",
          "Cần xem: " + (", ".join(f"{k} {v}" for k, v in loai.most_common()) or "không có"),
          f"TB có nhiều bản (đã chọn bản -TB_signed.pdf): {dem['tb_nhieu_ban']} hồ sơ",
          "Nguồn gốc trong Excel: " + "; ".join(f"'{k}' ×{v}" for k, v in ng.most_common())
          + " – file để trống cột Nguồn gốc, app dùng mặc định (soát lại cho khớp TB)",
          "Ngày sinh để trống (không có trong nguồn). Năm sinh/giới tính suy từ CCCD.",
          "Họ tên lấy theo Excel/TB: soát với thẻ CCCD trong đơn trước khi chạy (lần trước 1/53 hồ sơ sai họ).",
          ""]
    for (xlsx, d), ph in zip(phan_out, phan):
        bc.append(f"{os.path.basename(xlsx)}: {len(ph)} hồ sơ, {sum(len(h['giu']) for h in ph)} thửa, "
                  f"TB {', '.join(h['key'] for h in ph)}")
    if a.app:
        bc += ["", "Tự kiểm bằng code app (excel_io.load + scan_dir.attach + validator.validate):"]
        bc += tu_kiem(a.app, phan_out)
    with open(os.path.join(out_abs, f"bao-cao-{a.ten}.txt"), "w", encoding="utf-8") as f:
        f.write("\n".join(bc) + "\n")
    out("\n".join(che(x) for x in bc))
    out(f"\nĐã ghi vào: {out_abs}")


if __name__ == "__main__":
    main()
