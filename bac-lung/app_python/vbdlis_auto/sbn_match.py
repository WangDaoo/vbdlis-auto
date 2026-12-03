"""Dò Số biên nhận cho TB đã qua bước 1–2 mà máy này không lưu số (hồ sơ do người khác nhập).

Chỉ ĐỌC danh sách hồ sơ thụ lý trên VBDLIS (np_lib L_rows), rồi ghép từng TB với dòng theo họ tên
chủ / người nộp; trùng tên thì dùng số tờ, số thửa để tách. Chỉ nhận ghép khi CHẮC (1 dòng duy nhất,
không TB khác giành cùng dòng) – còn lại để người dùng tự chọn.
"""
from __future__ import annotations

import re
import unicodedata
from dataclasses import dataclass, field

from . import parsing as P
from .models import HoSo

SURE, MANY, NONE, CLASH = "chắc", "nhiều dòng", "không thấy", "trùng dòng"


def fold(s) -> str:
    s = unicodedata.normalize("NFD", str(s or "")).replace("đ", "d").replace("Đ", "D")
    s = "".join(c for c in s if unicodedata.category(c) != "Mn").lower()
    return re.sub(r"\s+", " ", s).strip()


_PREFIX = re.compile(r"^(ho )?(ong|ba|anh|chi|cu|ong\/ba)\s*:?\s+")


def _bare(s: str) -> str:
    return _PREFIX.sub("", fold(s)).strip(" ,;:-")


def row_fields(row: dict) -> list[str]:
    vals = [str(v) for v in (row.get("data") or {}).values()]
    if row.get("text"):
        vals.append(str(row["text"]))
    return [fold(v) for v in vals if v]


def name_score(fields: list[str], name: str) -> int:
    """3: có ô đúng bằng họ tên; 2: họ tên nằm trong ô (không dính chữ trước/sau); 0: không thấy."""
    n = fold(name)
    if not n:
        return 0
    if any(_bare(f) == n for f in fields):
        return 3
    if " " not in n:                 # tên 1 chữ (An, Nam…) dễ trùng địa danh trong cột địa chỉ – chỉ nhận khớp cả ô
        return 0
    pat = re.compile(r"(?<![a-z0-9])" + re.escape(n) + r"(?!\s*[a-z0-9])")
    return 2 if any(pat.search(f) for f in fields) else 0


def thua_score(fields: list[str], thua: list[dict]) -> int:
    """Số thửa (tờ, thửa) thấy được trên dòng: «thửa 35 tờ 18», «35 (18)», «18_35», «18/35»…"""
    text = " | ".join(fields)
    got = 0
    for t in thua:
        to, so = P.norm(t.get("so_to", "")), P.norm(t.get("so_thua", ""))
        if not to or not so:
            continue
        a, b = re.escape(so), re.escape(to)
        pats = (rf"(?<!\d){a}\s*\(\s*{b}\s*\)", rf"(?<!\d){b}\s*[_/]\s*{a}(?!\d)",
                rf"thua(?: dat)?(?: so)?\s*:?\s*{a}(?!\d)\D{{0,20}}to(?: ban do)?(?: so)?\s*:?\s*{b}(?!\d)",
                rf"to(?: ban do)?(?: so)?\s*:?\s*{b}(?!\d)\D{{0,20}}thua(?: dat)?(?: so)?\s*:?\s*{a}(?!\d)")
        if any(re.search(p, text) for p in pats):
            got += 1
    return got


def names_of(h: HoSo) -> list[str]:
    out: list[str] = []
    nop = str((h.nguoi_nop or {}).get("ho_ten") or "") or str(h.nguoi_nop_raw or "").split(";")[0].strip()
    for n in [nop] + [str(p.get("ho_ten") or "") for p in h.chu]:
        if n and fold(n) not in {fold(x) for x in out}:
            out.append(n)
    return out


@dataclass
class Match:
    tb: str
    names: list[str]
    result: str = NONE
    sbn: str = ""
    row: dict | None = None
    cands: list[tuple[int, dict]] = field(default_factory=list)   # (điểm, dòng), điểm cao trước
    note: str = ""


def match(hoso: list[HoSo], rows: list[dict], taken: dict[str, str] | None = None) -> list[Match]:
    """taken: số biên nhận → TB đã có sẵn (trong tiến độ app) – các dòng đó không ghép cho TB khác."""
    taken = dict(taken or {})
    rows = [r for r in rows if P.norm(r.get("soBN", ""))]
    fields = [row_fields(r) for r in rows]
    out: list[Match] = []
    for h in hoso:
        m = Match(h.tb, names_of(h))
        scored = []
        for r, f in zip(rows, fields):
            if taken.get(P.norm(r["soBN"]), h.tb) != h.tb:
                continue
            ns = max((name_score(f, n) for n in m.names), default=0)   # cộng dồn sẽ cho TB nhiều chủ «thắng» oan
            if not ns:
                continue
            scored.append((ns * 100 + thua_score(f, h.thua), r))
        scored.sort(key=lambda x: -x[0])
        m.cands = scored
        if not scored:
            m.note = "không có dòng nào mang họ tên chủ / người nộp"
        out.append(m)
    # Ghép dần: dòng là lựa chọn tốt nhất của đúng 1 TB → TB đó giữ; loại dòng đó khỏi TB khác rồi xét lại.
    # Một dòng là lựa chọn tốt nhất của 2 TB trở lên → báo trùng, để người dùng chọn.
    claimed: dict[str, str] = {}
    while True:
        best: dict[str, list[Match]] = {}
        for m in out:
            if m.result in (SURE, CLASH) or not m.cands:
                continue
            left = [c for c in m.cands if P.norm(c[1]["soBN"]) not in claimed]
            if not left:
                m.result, m.note = NONE, "các dòng cùng tên đã ghép cho TB khác"
                continue
            if len(left) == 1 or left[0][0] > left[1][0]:
                best.setdefault(P.norm(left[0][1]["soBN"]), []).append(m)
            else:
                m.result = MANY
                m.note = f"{len(left)} dòng cùng họ tên, không tách được bằng số thửa – tự chọn"
        if not best:
            break
        for sbn, ms in best.items():
            if len(ms) == 1:
                m = ms[0]
                m.result, m.sbn = SURE, sbn
                m.row = next(c[1] for c in m.cands if P.norm(c[1]["soBN"]) == sbn)
                m.note = (f"chọn dòng khớp nhiều thửa hơn / loại trừ ({len(m.cands)} dòng cùng tên)"
                          if len(m.cands) > 1 else "")
                claimed[sbn] = m.tb
            else:
                for m in ms:
                    m.result = CLASH
                    m.note = "cùng 1 dòng với TB " + ", ".join(x.tb for x in ms if x is not m) + " – tự chọn"
                claimed[sbn] = ""            # dòng đang tranh chấp: không cho TB khác tự nhận
    return out


def row_label(r: dict) -> str:
    st = r.get("stateTitle") or r.get("state") or "?"
    return f"{r.get('soBN', '')} · {st} · {str(r.get('text') or '')[:120]}"


def tb_for_row(hoso: list[HoSo], row: dict, known: dict[str, str] | None = None) -> tuple[str, str, list[tuple[int, str]]]:
    """Hồ sơ ĐANG MỞ trên màn hình (1 dòng «Xử lý công việc») là TB nào – chiều ngược của match().

    known: số biên nhận → TB (số đã có trong Excel / tiến độ app). Số của dòng đã thuộc 1 TB → nhận TB đó luôn.
    Còn lại chỉ xét TB CHƯA có số: điểm = họ tên ×100 + số thửa thấy trên dòng; nhận khi đúng 1 TB điểm cao nhất.
    Trả (tb hoặc "", ghi chú, [(điểm, tb)…] điểm cao trước) – không chắc thì tb = "" để người dùng tự chọn."""
    sbn = P.norm(row.get("soBN", ""))
    if not sbn:
        return "", "không đọc được số biên nhận của hồ sơ đang mở", []
    owner = {P.norm(k): v for k, v in (known or {}).items() if P.norm(k)}.get(sbn)
    if owner:
        return owner, f"số biên nhận {sbn} đã ghi cho TB {owner}", [(0, owner)]
    f = row_fields(row)
    scored: list[tuple[int, str]] = []
    have = {v for v in (known or {}).values()}
    for h in hoso:
        if h.tb in have:                 # TB đã có số khác → không phải hồ sơ này
            continue
        ns = max((name_score(f, n) for n in names_of(h)), default=0)
        if ns:
            scored.append((ns * 100 + thua_score(f, h.thua), h.tb))
    scored.sort(key=lambda x: -x[0])
    if not scored:
        return "", "không TB nào (chưa có số biên nhận) mang họ tên trên hồ sơ đang mở", []
    if len(scored) > 1 and scored[0][0] == scored[1][0]:
        same = [tb for s, tb in scored if s == scored[0][0]]
        return "", f"{len(same)} TB cùng điểm ({', '.join(same[:6])}) – chọn TB trong bảng rồi bấm lại", scored
    return scored[0][1], (f"ghép theo họ tên + thửa ({len(scored)} TB cùng tên)" if len(scored) > 1 else "ghép theo họ tên"), scored
