"""Dựng nguồn cho lap_excel.py từ thư mục hồ sơ chia theo chủ (kiểu «Bắc Lũng(chưa làm)», 01/12/2026).

Nguồn: mỗi chủ một thư mục con, trong đó có `TBT <tờ>_<thửa>.pdf` (TB từng thửa đã ký, có lớp chữ)
và đơn `DDK <tờ>_<thửa>.pdf` hoặc `DDK.pdf`. Không có Excel tổng.

Script chỉ đọc nguồn, ghi vào --out (thư mục mới, ngoài nguồn):
  nguon-<ten>.xlsx   sheet «BIEU 01», mỗi dòng 1 thửa, đọc từ lớp chữ TB (Số TB, tên, CCCD, địa chỉ, tờ, thửa, ...)
  tb/                bản sao TB, tên `ND_<mã xã>_<tờ>_<thửa>-TB_signed.pdf` (đúng mẫu lap_excel.TB_RE)
  don/               bản sao đơn, tên `ND_<mã xã>_<tờ>_<thửa>-don_signed.pdf` (đúng mẫu lap_excel.DON_RE)
  gan-don.csv        đơn nào được gán cho tờ_thửa nào, gán cách nào
  loi-nguon.csv      TB đọc không ra / lệch tên file / trùng tờ_thửa, đơn tên lạ (không đưa vào nguồn)

Sau đó chạy lap_excel.py với --excel nguon-<ten>.xlsx --tb-dir tb --don-dir don.
Chạy:  python -I dung_nguon_thu_muc.py --src <thư mục nguồn> --out <thư mục mới> [--ten chua-lam] [--ma-xa 7498]
"""
import argparse
import collections
import csv
import hashlib
import os
import re
import shutil
import sys
import warnings

warnings.filterwarnings("ignore")
try:
    import pymupdf as fitz
except ImportError:  # pymupdf cũ
    import fitz
import openpyxl

TBT_RE = re.compile(r"TBT\s+(\d+)_(\d+)\.pdf", re.I)
DDK_RE = re.compile(r"DDK\s+(\d+)_(\d+)\.pdf", re.I)
COT = ["Stt", "Số TB", "Họ tên", "CCCD", "Địa chỉ thường trú", "Số tờ", "Số thửa", "Thôn",
       "Địa chỉ thửa đất", "Diện tích", "Loại đất", "Nguồn gốc sử dụng", "Thư mục nguồn"]


def sha1(p):
    h = hashlib.sha1()
    with open(p, "rb") as f:
        for b in iter(lambda: f.read(1 << 20), b""):
            h.update(b)
    return h.hexdigest()


def cp(s, t):
    if os.path.exists(t):
        sys.exit(f"Trùng file đích (chưa ghi tiếp): {t}")
    shutil.copyfile(s, t)
    if sha1(s) != sha1(t):
        sys.exit(f"Sao chép lỗi (sha1 khác): {s}")


def doc_tb(p):
    with fitz.open(p) as doc:
        t = "\n".join(pg.get_text() for pg in doc)

    def g(rx):
        m = re.search(rx, t)
        return m.group(1).strip() if m else ""

    dc = re.findall(r"c\) Địa chỉ:\s*([^\n]+)", t) + ["", ""]
    return {
        "so_tb": g(r"Số:\s*(\d+)/TB"),
        "ten": g(r"Tên:\s*(?:Hộ\s*)?(?:ông\(bà\)|ông|bà)?:?\s*([^\n]+)"),
        "cccd": g(r"Giấy tờ nhân thân/pháp nhân:\s*([0-9 ]+)").replace(" ", ""),
        "dc_chu": dc[0].strip(), "dc_thua": dc[1].strip(),
        "thua": g(r"Thửa đất số:\s*(\d+)"), "to": g(r"Tờ bản đồ số:\s*(\d+)"),
        "dt": g(r"d\) Diện tích:\s*([\d.,]+)"), "mdsd": g(r"mục đích:\s*([A-ZĐ+, ]+?)[, ]*từ"),
        "nguon_goc": g(r"Nguồn gốc sử dụng đất:\s*([^\n]+)"),
    }


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--src", required=True)
    ap.add_argument("--out", required=True)
    ap.add_argument("--ten", default="chua-lam")
    ap.add_argument("--ma-xa", default="7498")
    a = ap.parse_args()
    src, out = os.path.abspath(a.src), os.path.abspath(a.out)
    if not os.path.isdir(src):
        sys.exit(f"Không thấy thư mục nguồn: {src}")
    if os.path.commonpath([src, out]) == src:
        sys.exit("--out không được nằm trong thư mục nguồn")
    if os.path.exists(out) and os.listdir(out):
        sys.exit("--out phải là thư mục mới hoặc rỗng")
    if re.search(r'[\\/:*?"<>|]', a.ten):
        sys.exit("--ten có ký tự không dùng được trong tên file")

    rows, loi = [], []
    for d in sorted(os.listdir(src)):
        pd = os.path.join(src, d)
        if not os.path.isdir(pd):
            continue
        for f in sorted(os.listdir(pd)):
            m = TBT_RE.fullmatch(f)
            if not m:
                continue
            try:
                r = doc_tb(os.path.join(pd, f))
            except Exception as e:  # noqa: BLE001
                loi.append((d, f, f"Không mở được PDF ({type(e).__name__})"))
                continue
            thieu = [k for k in ("so_tb", "ten", "cccd", "to", "thua") if not r[k]]
            if thieu:
                loi.append((d, f, "TB không đọc ra " + ", ".join(thieu) + " (không có lớp chữ?)"))
                continue
            if (r["to"].lstrip("0"), r["thua"].lstrip("0")) != (m[1].lstrip("0"), m[2].lstrip("0")):
                loi.append((d, f, f"Tên file {m[1]}_{m[2]} khác tờ/thửa in trên TB {r['to']}_{r['thua']} – "
                                  "dùng số trên TB"))
            r.update(thu_muc=d, file=f)
            rows.append(r)

    dem = collections.Counter((r["to"], r["thua"]) for r in rows)
    trung = {k for k, n in dem.items() if n > 1}
    dem_tb = collections.Counter(r["so_tb"] for r in rows)
    trung_tb = {k for k, n in dem_tb.items() if n > 1}
    giu = []
    for r in rows:
        if (r["to"], r["thua"]) in trung:
            loi.append((r["thu_muc"], r["file"], f"Trùng tờ_thửa {r['to']}_{r['thua']} với TB khác – bỏ, xem tay"))
        elif r["so_tb"] in trung_tb:
            loi.append((r["thu_muc"], r["file"], f"Trùng Số TB {r['so_tb']} với file khác – bỏ, xem tay"))
        else:
            giu.append(r)
    if not giu:
        sys.exit("Không đọc được TB nào")

    os.makedirs(os.path.join(out, "tb"))
    os.makedirs(os.path.join(out, "don"))
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "BIEU 01"
    ws.append(COT)
    by_dir = collections.defaultdict(list)
    for i, r in enumerate(sorted(giu, key=lambda r: int(r["so_tb"])), 1):
        m = re.match(r"Thôn ([^,]+)", r["dc_thua"])
        ws.append([str(i), r["so_tb"], r["ten"], r["cccd"], r["dc_chu"], r["to"], r["thua"],
                   m.group(1) if m else "", r["dc_thua"], r["dt"], r["mdsd"], r["nguon_goc"], r["thu_muc"]])
        cp(os.path.join(src, r["thu_muc"], r["file"]),
           os.path.join(out, "tb", f"ND_{a.ma_xa}_{r['to']}_{r['thua']}-TB_signed.pdf"))
        by_dir[r["thu_muc"]].append(r)
    for row in ws.iter_rows():
        for c in row:
            c.number_format = "@"
    wb.save(os.path.join(out, f"nguon-{a.ten}.xlsx"))

    gan = []
    for d, rs in sorted(by_dir.items()):
        for f in sorted(os.listdir(os.path.join(src, d))):
            if not (f.lower().startswith("ddk") and f.lower().endswith(".pdf")):
                continue
            m = DDK_RE.fullmatch(f)
            if m:
                to, thua, cach = m.group(1), m.group(2), "theo tên file"
            elif f.lower() == "ddk.pdf":
                r0 = min(rs, key=lambda r: int(r["so_tb"]))
                to, thua, cach = r0["to"], r0["thua"], f"gán thửa có Số TB nhỏ nhất {r0['so_tb']}"
            else:
                gan.append((d, f, "", "BỎ: tên lạ"))
                loi.append((d, f, "Tên đơn lạ (không phải DDK.pdf / DDK <tờ>_<thửa>.pdf) – không dùng"))
                continue
            cp(os.path.join(src, d, f), os.path.join(out, "don", f"ND_{a.ma_xa}_{to}_{thua}-don_signed.pdf"))
            gan.append((d, f, f"{to}_{thua}", cach))
    co_don = {d for d, _, tt, _ in gan if tt}
    for d in sorted(by_dir):
        if d not in co_don:
            loi.append((d, "", "Thư mục không có đơn DDK – lap_excel sẽ báo «Chủ không có đơn»"))

    with open(os.path.join(out, "gan-don.csv"), "w", encoding="utf-8-sig", newline="") as fh:
        w = csv.writer(fh)
        w.writerow(["Thư mục", "File đơn", "tờ_thửa gán", "Cách gán"])
        w.writerows(gan)
    with open(os.path.join(out, "loi-nguon.csv"), "w", encoding="utf-8-sig", newline="") as fh:
        w = csv.writer(fh)
        w.writerow(["Thư mục", "File", "Vấn đề"])
        w.writerows(loi)
    print(f"{len(by_dir)} thư mục chủ, {len(giu)} TB vào nguồn, {sum(1 for g in gan if g[2])} đơn, "
          f"{len(loi)} dòng loi-nguon.csv")
    print("Tiếp: lap_excel.py --excel", os.path.join(out, f"nguon-{a.ten}.xlsx"),
          "--tb-dir", os.path.join(out, "tb"), "--don-dir", os.path.join(out, "don"))


if __name__ == "__main__":
    main()
