"""Gán thư mục file PDF: thư mục gốc chứa các thư mục con «TB <số>» và/hoặc file thông báo từng thửa.

Quy ước tên file:
- Kiểu 03/12/2026 (mỗi hồ sơ một Thông báo gộp mọi thửa): thư mục ký số «<thư mục đợt>\\<Thôn> <dd.mm>\\TB <số>\\» có
  «KH 2959.07498.<tờ>.<thửa>[-<tờ>.<thửa>…].DDK.pdf» (Đơn đăng ký, nguyên đơn kèm Giấy tờ) và «….TBXN.pdf» (Thông báo
  đã ký, đóng dấu); tên dài quá 200 ký tự thì có nhiều bản tách giống hệt nhau (parsing._kh_chon).
  Cùng số TB còn có «TB WORD - …\\TB <số>» (.docx) và «TB PDF - …\\TB <số>» (chỉ TBXN) → find_tb_dirs_all xếp thư mục đủ
  Đơn đăng ký + Thông báo lên đầu; nhiều thư mục cùng đủ → cảnh báo P14.
- Đợt trước: «DDK.pdf» + mỗi thửa một «TBT <tờ>_<thửa>.pdf»; video: «DON DANG KY_07498_signed.pdf» (DDK),
  «GIAY TO_07498_signed.pdf» (GT), «CHUACOGIAY_07498_{tờ}_{thửa}-TB[_signed].pdf» (TBT). Thông báo thửa nhận theo
  tờ/thửa: nằm trong thư mục TB hoặc để chung một chỗ (vd thư mục «Nội đồng») – app tìm theo tờ/thửa của hồ sơ.
- Dạng cũ: DDK / TBXN trong tên file vẫn nhận.
- File không nhận ra loại thì bỏ qua (không đoán – gắn nhầm còn tệ hơn).
"""
from __future__ import annotations

import os
import re

from . import parsing as P
from .models import WARN, Dataset, Issue

TB_DIR_RE = re.compile(r"^tb[\s_\-.]*0*(\d+)\s*$", re.I)
MAX_DEPTH = 3


def normalize_dir_input(raw: str) -> str:
    """Chuẩn hóa đường dẫn người dùng dán vào (bỏ ngoặc kép Windows «Copy as path», file:///)."""
    s = str(raw or "").strip()
    while len(s) >= 2 and s[0] == s[-1] and s[0] in ("\"", "'"):
        s = s[1:-1].strip()
    s = re.sub(r"^file:/+", "", s, flags=re.I).replace("%20", " ").strip()
    return os.path.normpath(s) if s else ""


def kind_of(name: str) -> str:
    return P.file_info(name)["kind"]


def _entry(path: str, src: str) -> dict:
    info = P.file_info(path)
    e = {"raw": path, "kind": info["kind"], "path": path, "src": src, "signed": info["signed"]}
    if info["kind"] == "TBT":
        e.update(to=info["to"], thua=info["thua"])
    return e


def index_tbt(root: str) -> dict[str, list[dict]]:
    """«tờ.thửa» → các file thông báo thửa (CHUACOGIAY_…_{tờ}_{thửa}-TB[_signed].pdf) dưới thư mục gốc."""
    out: dict[str, list[dict]] = {}
    if not root or not os.path.isdir(root):
        return out
    root = os.path.abspath(root)
    base = root.rstrip("\\/").count(os.sep)
    for cur, dirs, files in os.walk(root):
        dirs.sort()
        if cur.rstrip("\\/").count(os.sep) - base >= MAX_DEPTH:
            dirs[:] = []
        for name in sorted(files):
            if not name.lower().endswith(".pdf"):
                continue
            e = _entry(os.path.join(cur, name), "idx")
            if e["kind"] == "TBT":
                out.setdefault(f"{e['to']}.{e['thua']}", []).append(e)
    return out


def du_file(tb_dir: str) -> int:
    """Độ đủ file của 1 thư mục «TB <số>»: có Đơn đăng ký (+1), có Thông báo – TBXN hoặc TBT (+1)."""
    kinds = {f["kind"] for f in list_tb_files(tb_dir)[0]}
    return ("DDK" in kinds) + bool(kinds & {"TBXN", "TBT"})


def find_tb_dirs_all(root: str) -> dict[str, list[str]]:
    """TB (bỏ số 0 đầu) → mọi thư mục «TB <số>» tìm thấy (sâu tối đa 3 tầng), thư mục dùng được đứng đầu.

    Kiểu 03/12/2026 một số TB có tới 3 thư mục: «TB WORD - …\\TB <số>» (.docx), «TB PDF - …\\TB <số>» (chỉ TBXN) và
    «<Thôn> <dd.mm>\\TB <số>» (Đơn đăng ký + TBXN – thư mục cần dùng). Xếp theo độ đủ file (du_file), rồi nhiều file
    nhận ra loại hơn; ngang nhau thì giữ thứ tự tìm thấy (như trước: thư mục gặp trước theo tên).
    """
    out: dict[str, list[str]] = {}
    if not root or not os.path.isdir(root):
        return out
    root = os.path.abspath(root)
    m_root = TB_DIR_RE.match(os.path.basename(root.rstrip("\\/")))
    if m_root:
        return {m_root.group(1): [root]}
    base = root.rstrip("\\/").count(os.sep)
    for cur, dirs, _files in os.walk(root):
        dirs.sort()
        if cur.rstrip("\\/").count(os.sep) - base >= MAX_DEPTH:
            dirs[:] = []
        for d in list(dirs):
            m = TB_DIR_RE.match(d)
            if m:
                out.setdefault(m.group(1), []).append(os.path.join(cur, d))
                dirs.remove(d)          # không đi sâu vào trong thư mục TB
    for k, ds in out.items():
        if len(ds) > 1:
            diem = {d: (du_file(d), len(list_tb_files(d)[0])) for d in ds}
            ds.sort(key=lambda d: (-diem[d][0], -diem[d][1]))       # sort ổn định: ngang điểm giữ thứ tự tìm thấy
    return out


def find_tb_dirs(root: str) -> dict[str, str]:
    """TB (bỏ số 0 đầu) → đường dẫn thư mục dùng được nhất (find_tb_dirs_all)."""
    return {k: ds[0] for k, ds in find_tb_dirs_all(root).items()}


def list_tb_files(tb_dir: str) -> tuple[list[dict], list[str]]:
    """Quét 1 thư mục «TB <số>» → (danh sách file DDK/TBXN, danh sách tên PDF khác bị bỏ qua)."""
    files, skipped = [], []
    try:
        names = sorted(os.listdir(tb_dir))
    except OSError:
        names = []
    for name in names:
        path = os.path.join(tb_dir, name)
        if not name.lower().endswith(".pdf") or not os.path.isfile(path):
            continue
        e = _entry(path, "dir")
        if not e["kind"]:
            skipped.append(name)
            continue
        files.append(e)
    return files, skipped


def scan_preview(root: str) -> dict[str, list[dict]]:
    """Quét nhanh thư mục gốc (chưa cần Excel): TB → danh sách file nhận ra loại."""
    dirs = find_tb_dirs(root)
    return {tb: list_tb_files(d)[0] for tb, d in sorted(dirs.items(), key=lambda kv: int(kv[0]))}


def attach(ds: Dataset, root: str) -> dict:
    """Gắn file PDF trong thư mục TB vào h.files, rồi bổ sung thông báo thửa tìm theo tờ/thửa.

    File ghi sẵn trong cột File hồ sơ của Excel được ưu tiên (không gắn thêm file trong thư mục TB).

    Trả về tóm tắt cho giao diện: {"dirs": số thư mục TB, "matched": số TB có thư mục, "missing": [TB…]}.
    """
    ds.file_issues = [i for i in ds.file_issues if i.code != "P08"]
    for h in ds.hoso:                    # bỏ kết quả gán lần trước (đổi / bỏ thư mục)
        h.files = [f for f in h.files if f.get("src") not in ("dir", "idx")]
        h.issues = [i for i in h.issues if i.code not in ("P06", "P14")]
    root = normalize_dir_input(root)
    if not root or not os.path.isdir(root):
        return {"dirs": 0, "matched": 0, "missing": [h.tb for h in ds.hoso]}
    dirs_all = find_tb_dirs_all(root)
    dirs = {k: v[0] for k, v in dirs_all.items()}
    tbt = index_tbt(root)
    known = set()
    matched, missing = 0, []
    for h in ds.hoso:
        key = h.tb.lstrip("0") or "0"
        known.add(key)
        excel = bool(h.files)            # cột File hồ sơ trong Excel được ưu tiên
        d = dirs.get(key)
        if not excel and d:
            files, skipped = list_tb_files(d)
            for name in skipped:
                h.issues.append(Issue("P06", WARN, f"TB {h.tb}: file {name} không nhận ra loại "
                                      "(Đơn đăng ký / Giấy tờ / Thông báo thửa) – bỏ qua",
                                      tb=h.tb, row=h.row, where="File hồ sơ"))
            h.files.extend(files)
            cands = dirs_all.get(key, [])
            top = du_file(d) if len(cands) > 1 else 0
            ngang = [c for c in cands if du_file(c) == top] if len(cands) > 1 else []
            if len(ngang) > 1:           # vd 2 đợt / 2 thôn có «TB <số>» ngang file (kể cả cùng 0) → không đoán thầm
                rel = lambda p: os.path.relpath(p, root)
                muc = "cùng đủ file" if top == 2 else "ngang nhau, chưa đủ file"
                h.issues.append(Issue("P14", WARN, f"TB {h.tb}: có {len(ngang)} thư mục «TB {key}» {muc} ("
                                      + "; ".join(rel(c) for c in ngang[:3]) + (" …" if len(ngang) > 3 else "")
                                      + f") – app dùng {rel(d)}, kiểm lại", tb=h.tb, row=h.row, where="File hồ sơ"))
        # Thông báo thửa còn thiếu → tìm theo tờ/thửa trong cả thư mục gốc
        co = {P.key_thua(f.get("to"), f.get("thua")) for f in h.files if f.get("kind") == "TBT"}
        for t in h.thua:
            k = P.key_thua(t.get("so_to"), t.get("so_thua"))       # khoá index_tbt: tờ/thửa bỏ số 0 đầu
            if k not in co and k in tbt:
                h.files.extend(dict(e) for e in tbt[k])
                co.add(k)
        if excel or d or co:
            matched += 1
        else:
            missing.append(h.tb)
    extra = sorted(k for k in dirs if k not in known)
    if extra:
        ds.file_issues.append(Issue("P08", WARN, "Thư mục quét có TB không nằm trong file Excel: "
                                    + ", ".join(f"TB {k}" for k in extra[:10]) + (" …" if len(extra) > 10 else ""),
                                    where="Thư mục quét"))
    return {"dirs": len(dirs), "matched": matched, "missing": missing}
