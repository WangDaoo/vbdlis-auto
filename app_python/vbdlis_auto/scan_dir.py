"""Gán thư mục hồ sơ quét: thư mục gốc chứa các thư mục con «TB <số>», trong đó có PDF DDK / TBXN.

Quy tắc lấy theo tiện ích Chrome (HUONG-DAN.md, panel.js «Chọn thư mục…»):
- Tên file có chữ DDK (hoặc «don dang ky») → Đơn đăng ký; TBXN (hoặc «thong bao xac nhan») → Thông báo xác nhận.
- File không có DDK / TBXN trong tên thì bỏ qua (không đoán – gắn nhầm còn tệ hơn).
- Số biên nhận trong tên file phải khớp TB (validator P05); đường dẫn ≥ 260 ký tự bị chặn (P03).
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
    n = " " + re.sub(r"[^a-z0-9]+", " ", P.norm(os.path.splitext(name)[0])) + " "
    if " ddk " in n or " don dang ky " in n:
        return "DDK"
    if " tbxn " in n or " thong bao xac nhan " in n:
        return "TBXN"
    return ""


def find_tb_dirs(root: str) -> dict[str, str]:
    """TB (bỏ số 0 đầu) → đường dẫn thư mục. Tìm sâu tối đa 3 tầng (thư mục giải nén lồng nhau)."""
    out: dict[str, str] = {}
    if not root or not os.path.isdir(root):
        return out
    root = os.path.abspath(root)
    m_root = TB_DIR_RE.match(os.path.basename(root.rstrip("\\/")))
    if m_root:
        return {m_root.group(1): root}
    base = root.rstrip("\\/").count(os.sep)
    for cur, dirs, _files in os.walk(root):
        dirs.sort()
        if cur.rstrip("\\/").count(os.sep) - base >= MAX_DEPTH:
            dirs[:] = []
        for d in list(dirs):
            m = TB_DIR_RE.match(d)
            if m:
                out.setdefault(m.group(1), os.path.join(cur, d))
                dirs.remove(d)          # không đi sâu vào trong thư mục TB
    return out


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
        k = kind_of(name)
        if not k:
            skipped.append(name)
            continue
        files.append({"raw": path, "kind": k, "path": path, "src": "dir"})
    return files, skipped


def scan_preview(root: str) -> dict[str, list[dict]]:
    """Quét nhanh thư mục gốc (chưa cần Excel): TB → danh sách file DDK/TBXN lọc được."""
    dirs = find_tb_dirs(root)
    return {tb: list_tb_files(d)[0] for tb, d in sorted(dirs.items(), key=lambda kv: int(kv[0]))}


def attach(ds: Dataset, root: str) -> dict:
    """Gắn file PDF trong thư mục TB vào h.files (chỉ TB chưa có file ghi sẵn trong Excel).

    Trả về tóm tắt cho giao diện: {"dirs": số thư mục TB, "matched": số TB có thư mục, "missing": [TB…]}.
    """
    ds.file_issues = [i for i in ds.file_issues if i.code != "P08"]
    for h in ds.hoso:                    # bỏ kết quả gán lần trước (đổi / bỏ thư mục)
        h.files = [f for f in h.files if f.get("src") != "dir"]
        h.issues = [i for i in h.issues if i.code != "P06"]
    root = normalize_dir_input(root)
    if not root or not os.path.isdir(root):
        return {"dirs": 0, "matched": 0, "missing": [h.tb for h in ds.hoso]}
    dirs = find_tb_dirs(root)
    known = set()
    matched, missing = 0, []
    for h in ds.hoso:
        key = h.tb.lstrip("0") or "0"
        known.add(key)
        h.files = [f for f in h.files if f.get("src") != "dir"]
        h.issues = [i for i in h.issues if i.code != "P06"]
        if h.files:                      # cột File hồ sơ trong Excel được ưu tiên
            matched += 1
            continue
        d = dirs.get(key)
        if not d:
            missing.append(h.tb)
            continue
        matched += 1
        files, skipped = list_tb_files(d)
        for name in skipped:
            h.issues.append(Issue("P06", WARN, f"TB {h.tb}: file {name} không có chữ DDK / TBXN – bỏ qua",
                                  tb=h.tb, row=h.row, where="File hồ sơ"))
        h.files.extend(files)
    extra = sorted(k for k in dirs if k not in known)
    if extra:
        ds.file_issues.append(Issue("P08", WARN, "Thư mục quét có TB không nằm trong file Excel: "
                                    + ", ".join(f"TB {k}" for k in extra[:10]) + (" …" if len(extra) > 10 else ""),
                                    where="Thư mục quét"))
    return {"dirs": len(dirs), "matched": matched, "missing": missing}
