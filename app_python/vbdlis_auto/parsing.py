"""Tách và chuẩn hóa dữ liệu một ô Excel (port từ excel.js nhánh ban-may-1.20 và normArea của panel.js).

Không có I/O ở đây — chỉ hàm thuần, dễ test.
"""
from __future__ import annotations

import re
import unicodedata

PREFIX_SBN = "KH 2959.07777."

THOI_HAN_MAC_DINH = "50 năm"
THOI_HAN_DAT_O = "Lâu dài"
NGUON_GOC_MAC_DINH = "Công nhận QSDĐ như giao đất không thu tiền sử dụng đất"
NGUON_GOC_DAT_O = "Công nhận QSDĐ như giao đất có thu tiền sử dụng đất"
MDSD_DAT_O = {"ONT", "ONT+CLN", "CLN+ONT"}  # phường = đô thị → điền ODT (R15: ONT/CLN normalised to ONT+CLN at parse time)

LOAI_GT_CCCD = "Căn cước công dân"
LOAI_GT_CC = "Căn cước"
LOAI_GT_CMND = "Chứng minh nhân dân"


def norm(s) -> str:
    """Bỏ dấu, chữ thường, bỏ (…), đổi * và : thành dấu cách — dùng để so tên cột / từ khóa."""
    s = str(s or "")
    s = unicodedata.normalize("NFD", s)
    s = "".join(c for c in s if unicodedata.category(c) != "Mn")
    s = s.replace("đ", "d").replace("Đ", "d")
    s = re.sub(r"\([^)]*\)?", " ", s)
    s = re.sub(r"[*:]", " ", s)
    return re.sub(r"\s+", " ", s).strip().lower()


def nfc(s) -> str:
    return unicodedata.normalize("NFC", str(s or "")).strip()


def clean_tb(raw) -> str:
    s = re.sub(r"^\s*tb\s*", "", str(raw or ""), flags=re.I).strip()
    s = re.sub(r"\.0+$", "", s)
    if re.fullmatch(r"\d+", s):
        s = str(int(s))
    return s


def split_lines(value) -> list[str]:
    """Ô nhiều dòng (Alt+Enter) → danh sách dòng; bỏ đánh số đầu dòng."""
    out = []
    for ln in re.split(r"\r?\n|\r|\u2028", str(value or "")):
        ln = re.sub(r"^\s*(\d+[.)]|[-•+*])\s+", "", ln).strip()
        if ln:
            out.append(ln)
    return out


def _split_tokens(line: str) -> list[str]:
    toks = re.split(r"\s*[;|]\s*", line.strip())
    return [t for t in toks if t != ""]


# ---------------------------------------------------------------- chủ sử dụng

def cccd_suy_ra(so: str) -> tuple[str, str] | None:
    """CCCD 12 số → (năm sinh, giới tính). Chữ số thứ 4 = thế kỷ + giới tính, 5–6 = 2 số cuối năm sinh."""
    if not re.fullmatch(r"\d{12}", so or ""):
        return None
    g = int(so[3])
    nam = 1900 + (g // 2) * 100 + int(so[4:6])
    return str(nam), ("Nữ" if g % 2 else "Nam")


def parse_chu(line: str) -> tuple[dict, list[tuple[str, str]]]:
    """Một dòng chủ: `HỌ TÊN; số giấy tờ; năm sinh; Nam/Nữ; loại GT; nc: nơi cấp; đc: địa chỉ`.

    Trả về (chủ, [(mã, chi tiết)]) — mã là mã kiểm tra §5 khi phát hiện ngay lúc tách (C03/C04…).
    """
    toks = _split_tokens(line)
    if len(toks) == 1 and "," in line:
        toks = [t.strip() for t in line.split(",") if t.strip()]
    p: dict = {"raw": line}
    notes: list[tuple[str, str]] = []
    name = toks[0] if toks else ""
    m = re.match(r"^(ông|bà|anh|chị)\b\.?\s*", name, re.I)
    if m:
        pre = norm(m.group(1))
        if pre in ("ong", "ba"):
            p["gioi_tinh"] = "Nam" if pre == "ong" else "Nữ"
        name = name[m.end():]
    p["ho_ten"] = re.sub(r"\s+", " ", nfc(name).upper())
    for tok in toks[1:]:
        n = norm(tok)
        compact = re.sub(r"[\s.]", "", tok)
        if re.fullmatch(r"\d+(\.\d+)?[eE][+-]?\d+", compact):
            p.setdefault("so_giay_to", compact)
            notes.append(("C03", compact))
        elif re.fullmatch(r"\d{12}|\d{9}", compact):
            p.setdefault("so_giay_to", compact)
        elif re.fullmatch(r"\d{11}", compact):
            fixed = "0" + compact
            p.setdefault("so_giay_to", fixed)
            notes.append(("C04", fixed))
        elif re.fullmatch(r"\d{4}", compact) and "nam_sinh" not in p:
            p["nam_sinh"] = compact
        elif re.fullmatch(r"\d+", compact):
            p.setdefault("so_giay_to", compact)  # số lạ — C02 sẽ bắt
        elif n in ("nam", "nu"):
            p["gioi_tinh_ghi"] = "Nam" if n == "nam" else "Nữ"
        elif re.match(r"^(dc|dia chi)\b", n) and ":" in tok:
            p["dia_chi"] = tok.split(":", 1)[1].strip()
        elif re.match(r"^(nc|noi cap)\b", n) and ":" in tok:
            p["noi_cap"] = tok.split(":", 1)[1].strip()
        elif n in ("cccd", "can cuoc cong dan", "the can cuoc cong dan"):
            p["loai_giay_to"] = LOAI_GT_CCCD
        elif n in ("cc", "can cuoc", "the can cuoc"):
            p["loai_giay_to"] = LOAI_GT_CC
        elif n in ("cmnd", "chung minh nhan dan", "chung minh thu", "cmt"):
            p["loai_giay_to"] = LOAI_GT_CMND
        elif re.fullmatch(r"\d{1,3}", compact) or re.fullmatch(r"\d{5,8}|\d{10}|\d{13,}", compact):
            p.setdefault("so_giay_to", compact)
        else:
            p.setdefault("khac", []).append(tok)
    # giới tính ghi tay (Nam/Nữ) thắng tiền tố ông/bà nếu cả hai có
    if "gioi_tinh_ghi" in p:
        p["gioi_tinh"] = p.pop("gioi_tinh_ghi")
    so = p.get("so_giay_to", "")
    if "loai_giay_to" not in p and so:
        p["loai_giay_to"] = LOAI_GT_CMND if len(so) == 9 else LOAI_GT_CCCD
    return p, notes


# ---------------------------------------------------------------- thửa đất

def parse_pair(s: str) -> dict | None:
    n = norm(s)
    m = re.fullmatch(r"(\d+)\s*[./]\s*(\d+)", n)
    if m:
        return {"so_to": str(int(m[1])), "so_thua": str(int(m[2]))}
    m = re.fullmatch(r"(?:to|t)\s*(?:so)?\s*(\d+)\D+?(?:thua|th)\s*(?:so)?\s*(\d+)", n)
    if m:
        return {"so_to": str(int(m[1])), "so_thua": str(int(m[2]))}
    m = re.fullmatch(r"(?:thua|th)\s*(?:so)?\s*(\d+)\D+?(?:to|t)\s*(?:so)?\s*(\d+)", n)
    if m:
        return {"so_to": str(int(m[2])), "so_thua": str(int(m[1]))}
    return None


def parse_thua(line: str) -> dict:
    """Một dòng thửa: `<tờ>.<thửa>; diện tích; MĐSD; thời hạn; đc: địa chỉ; ng: nguồn gốc`."""
    toks = _split_tokens(line)
    if len(toks) == 1:
        toks = line.split()
    t: dict = {"raw": line}
    used = 0
    if toks:
        pair = parse_pair(toks[0])
        used = 1
        if not pair and len(toks) > 1:
            pair = parse_pair(toks[0] + " " + toks[1])
            used = 2 if pair else 1
        if pair:
            t.update(pair)
        else:
            t["pair_raw"] = toks[0]
    for tok in toks[used:]:
        n = norm(tok)
        a = re.sub(r"\s*(m2|m²)$", "", tok.strip(), flags=re.I)
        a = re.sub(r"^(dt|dien tich)\s*:?\s*", "", a, flags=re.I)
        if re.fullmatch(r"\d[\d.,]*", a) and "dien_tich_raw" not in t:
            t["dien_tich_raw"] = a
        elif re.match(r"^(dc|dia chi)\b", n) and ":" in tok:
            t["dia_chi"] = tok.split(":", 1)[1].strip()
        elif re.match(r"^(ng|nguon goc)\b", n) and ":" in tok:
            t["nguon_goc"] = tok.split(":", 1)[1].strip()
        elif re.fullmatch(r"[a-z]{2,4}([+/][a-z]{2,4})*", tok.strip(), re.I) and "mdsd" not in t:
            t["mdsd"] = tok.strip().upper().replace("/", "+")  # R15: chuẩn hoá ONT/CLN → ONT+CLN
        elif ("lau dai" in n or re.search(r"\d+\s*nam\b", n) or re.search(r"\d{1,2}/\d{1,2}/\d{4}", n)) and "thoi_han" not in t and len(n) < 40:  # R18: thêm dạng ngày dd/mm/yyyy
            t["thoi_han"] = nfc(tok)
        elif "dien_tich_raw" not in t and re.search(r"\d", a):
            t["dien_tich_raw"] = a  # để D02 báo "không phải số"
        else:
            t.setdefault("khac", []).append(tok)
    return t


def norm_area(raw) -> tuple[str | None, str | None]:
    """Diện tích → (giá trị chuẩn dấu chấm, None) hoặc (None, mã lỗi 'D02'/'D03')."""
    t = re.sub(r"\s+", "", str(raw or ""))
    t = re.sub(r"(m2|m²)$", "", t, flags=re.I)
    if not t:
        return None, "D02"
    if re.fullmatch(r"\d{1,3}(\.\d{3})+", t):
        return None, "D03"
    if re.fullmatch(r"\d{1,3}(\.\d{3})+\.\d{1,2}", t):  # R17: vd 1.225.5 → D03
        return None, "D03"
    if re.fullmatch(r"\d+(\.\d+)?", t):
        return t, None
    if re.fullmatch(r"\d+,\d{1,2}", t):
        return t.replace(",", "."), None
    if re.fullmatch(r"\d{1,3}(\.\d{3})+,\d{1,2}", t):
        return t.replace(".", "").replace(",", "."), None
    if re.fullmatch(r"\d{1,3}(,\d{3})+", t):
        return None, "D03"
    return None, "D02"


# ---------------------------------------------------------------- số biên nhận

SBN_RE = re.compile(r"^KH 2959\.07777\.\d+\.\d+(-\d+\.\d+)*$")


def build_bien_nhan(raw: str, thua: list[dict]) -> str:
    s = re.sub(r"\s+", " ", str(raw or "")).strip()
    if not s:
        pairs = [f"{t['so_to']}.{t['so_thua']}" for t in thua if t.get("so_to") and t.get("so_thua")]
        return PREFIX_SBN + "-".join(pairs) if pairs else ""
    if re.match(r"^kh\b", s, re.I):
        return re.sub(r"^kh\s*", "KH ", s, flags=re.I)
    if re.fullmatch(r"\d+\.\d+(-\d+\.\d+)*", s.replace(" ", "")):
        return PREFIX_SBN + s.replace(" ", "")
    return s


def pairs_of_sbn(sbn: str) -> list[str]:
    m = re.search(r"kh\s*2959\.07777\.([\d.\-]+)", sbn or "", re.I)
    if not m:
        return []
    out = []
    for seg in re.sub(r"[.\-]+$", "", m.group(1)).split("-"):
        parts = [x for x in seg.split(".") if x]
        if len(parts) == 2:
            out.append(f"{int(parts[0])}.{int(parts[1])}")
    return out


# ---------------------------------------------------------------- file hồ sơ quét

def parse_file_line(line: str) -> dict:
    s = str(line).strip().strip("\"'")
    kind = ""
    m = re.match(r"^(ddk|don\s*dang\s*ky|don|tbxn|thong\s*bao)\s*:", s.strip(), re.I)  # R14: khớp trực tiếp, không qua norm()
    if m and not re.match(r"^[a-z]:[\\/]", s, re.I):
        kind = "DDK" if m.group(1).lower().startswith(("ddk", "don")) else "TBXN"  # R14: so sánh lowercase vì re.I giữ case gốc
        s = s.split(":", 1)[1].strip()
    s = re.sub(r"^file:/+", "", s, flags=re.I).replace("%20", " ")
    return {"raw": str(line).strip(), "kind": kind, "path": s}


def resolve_mdsd(t: dict, chung: dict) -> None:
    """Điền MĐSD/thời hạn/nguồn gốc theo thứ tự: riêng của thửa → cột chung → mặc định theo MĐSD."""
    mdsd = (t.get("mdsd") or chung.get("mdsd") or "").upper().replace(" ", "")
    t["mdsd_goc"] = mdsd
    dat_o = mdsd in MDSD_DAT_O or mdsd == "ODT"
    if mdsd in MDSD_DAT_O:
        mdsd = "ODT"
    t["mdsd"] = mdsd
    if dat_o:
        t["thoi_han"] = THOI_HAN_DAT_O
        t["nguon_goc"] = t.get("nguon_goc") or NGUON_GOC_DAT_O
    else:
        t["thoi_han"] = t.get("thoi_han") or chung.get("thoi_han") or THOI_HAN_MAC_DINH
        t["nguon_goc"] = t.get("nguon_goc") or chung.get("nguon_goc") or NGUON_GOC_MAC_DINH
