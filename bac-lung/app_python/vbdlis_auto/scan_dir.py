"""Gán thư mục file PDF: thư mục gốc chứa các thư mục con «TB <số>» và/hoặc file thông báo từng thửa.

Quy ước tên file theo video Xã Bắc Lũng:
- «DON DANG KY_07498_signed.pdf» → Đơn đăng ký (DDK); «GIAY TO_07498_signed.pdf» → Giấy tờ (GT)
  – 2 file này nằm trong thư mục «TB <số>» của từng hồ sơ.
- «CHUACOGIAY_07498_{tờ}_{thửa}-TB.pdf» / «…-TB_signed.pdf» → Thông báo của thửa (TBT), nhận theo tờ/thửa:
  nằm trong thư mục TB hoặc để chung một chỗ (vd thư mục «Nội đồng») – app tìm theo tờ/thửa của hồ sơ.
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
        h.issues = [i for i in h.issues if i.code != "P06"]
    root = normalize_dir_input(root)
    if not root or not os.path.isdir(root):
        return {"dirs": 0, "matched": 0, "missing": [h.tb for h in ds.hoso]}
    dirs = find_tb_dirs(root)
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
        # Thông báo thửa còn thiếu → tìm theo tờ/thửa trong cả thư mục gốc
        co = {f"{f.get('to')}.{f.get('thua')}" for f in h.files if f.get("kind") == "TBT"}
        for t in h.thua:
            k = f"{t.get('so_to')}.{t.get('so_thua')}"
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
