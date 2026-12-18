"""Gán thư mục file PDF: thư mục gốc chứa các thư mục con «TB <số>» và/hoặc file thông báo từng thửa."""
from __future__ import annotations

import os
import re

from . import parsing as P
from .models import WARN, Dataset, Issue

TB_DIR_RE = re.compile(r"^tb[\s_\-.]*0*(\d+)\s*$", re.I)
MAX_DEPTH = 3


def normalize_dir_input(raw: str) -> str:
    s = str(raw or "").strip()
    while len(s) >= 2 and s[0] == s[-1] and s[0] in ("\"", "'"):
        s = s[1:-1].strip()
    s = re.sub(r"^file:/+", "", s, flags=re.I).replace("%20", " ").strip()
    return os.path.normpath(s) if s else ""


def kind_of(name: str) -> str:
    return P.file_info(name)["kind"]


def _entry(path: str, src: str) -> dict:
    info = P.file_info(path)
    e = {"raw": path, "kind": info["kind"], "path": path, "src": src, "signed": info["signed"],
         "pairs": info.get("pairs", [])}
    if info.get("to"):
        e.update(to=info["to"], thua=info["thua"])
    return e


def index_by_pair(root: str) -> dict[str, list[dict]]:
    """Lập chỉ mục các file PDF DDK / TBXN / TBT theo cặp tờ.thửa đầu trong tên file (Nghĩa Phương)."""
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
            if e["kind"] in ("DDK", "TBXN", "TBT") and e.get("to") and e.get("thua"):
                out.setdefault(f"{e['to']}.{e['thua']}", []).append(e)
    return out


index_tbt = index_by_pair


def find_tb_dirs(root: str) -> dict[str, str]:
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
                dirs.remove(d)
    return out


def list_tb_files(tb_dir: str) -> tuple[list[dict], list[str]]:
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
    dirs = find_tb_dirs(root)
    return {tb: list_tb_files(d)[0] for tb, d in sorted(dirs.items(), key=lambda kv: int(kv[0]))}


def attach(ds: Dataset, root: str) -> dict:
    ds.file_issues = [i for i in ds.file_issues if i.code != "P08"]
    for h in ds.hoso:
        h.files = [f for f in h.files if f.get("src") not in ("dir", "idx")]
        h.issues = [i for i in h.issues if i.code != "P06"]
    root = normalize_dir_input(root)
    if not root or not os.path.isdir(root):
        return {"dirs": 0, "matched": 0, "missing": [h.tb for h in ds.hoso]}
    dirs = find_tb_dirs(root)
    by_pair = index_by_pair(root)
    known = set()
    matched, missing = 0, []
    for h in ds.hoso:
        key = h.tb.lstrip("0") or "0"
        known.add(key)
        excel = bool(h.files)
        d = dirs.get(key)
        if not excel and d:
            files, skipped = list_tb_files(d)
            for name in skipped:
                h.issues.append(Issue("P06", WARN, f"TB {h.tb}: file {name} không nhận ra loại "
                                      "(Đơn đăng ký DDK / Thông báo xác nhận TBXN) – bỏ qua",
                                      tb=h.tb, row=h.row, where="File hồ sơ"))
            h.files.extend(files)
        have_paths = {f.get("path") for f in h.files}
        got_pair = False
        if h.thua and not (excel and {f.get("kind") for f in h.files} >= {"DDK", "TBXN"}):
            k0 = f"{h.thua[0].get('so_to')}.{h.thua[0].get('so_thua')}"
            for e in by_pair.get(k0, []):
                if e["path"] not in have_paths:
                    h.files.append(dict(e))
                    have_paths.add(e["path"])
                    got_pair = True
        if excel or d or got_pair or h.files:
            matched += 1
        else:
            missing.append(h.tb)
    extra = sorted(k for k in dirs if k not in known)
    if extra:
        ds.file_issues.append(Issue("P08", WARN, "Thư mục quét có TB không nằm trong file Excel: "
                                    + ", ".join(f"TB {k}" for k in extra[:10]) + (" …" if len(extra) > 10 else ""),
                                    where="Thư mục quét"))
    return {"dirs": len(dirs), "matched": matched, "missing": missing}
