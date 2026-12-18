"""Tách và chuẩn hóa dữ liệu một ô Excel (không có I/O)."""
from __future__ import annotations

import os
import re
import unicodedata

PREFIX_SBN = "KH2959.07486."

THOI_HAN_MAC_DINH = "năm 2076"
THOI_HAN_DAT_O = "Lâu dài"
NGUON_GOC_MAC_DINH = "Công nhận QSDĐ như giao đất không thu tiền sử dụng đất"
NGUON_GOC_DAT_O = "Công nhận QSDĐ như giao đất có thu tiền sử dụng đất"
MDSD_DAT_O = {"ONT", "ODT"}
MDSD_DAT_O_HON_HOP = {"ONT+CLN", "CLN+ONT", "ODT+CLN", "CLN+ODT"}
MDSD_DAT_O_DIEN = "ONT"
_VY_DEFAULTS = {
    "50nam",
    "50namketungaycapgiaychungnhan",
    "nhanuocgiaodatkhongthutiensudungdat",
    "congnhanqsddnhugiaodatkhongthutiensudungdat",
}

LOAI_GT_CCCD = "Căn cước công dân"
LOAI_GT_CC = "Căn cước"
LOAI_GT_CMND = "Chứng minh nhân dân"


def norm(s) -> str:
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
    out = []
    for ln in re.split(r"\r?\n|\r|\u2028", str(value or "")):
        ln = re.sub(r"^\s*(\d+[.)]|[-•+*])\s+", "", ln).strip()
        if ln:
            out.append(ln)
    return out


def _split_tokens(line: str) -> list[str]:
    toks = re.split(r"\s*[;|]\s*", line.strip())
    return [t for t in toks if t != ""]


def cccd_suy_ra(so: str) -> tuple[str, str] | None:
    if not re.fullmatch(r"\d{12}", so or ""):
        return None
    g = int(so[3])
    nam = 1900 + (g // 2) * 100 + int(so[4:6])
    return str(nam), ("Nữ" if g % 2 else "Nam")


def parse_chu(line: str) -> tuple[dict, list[tuple[str, str]]]:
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
        elif re.fullmatch(r"\d{1,2}/\d{1,2}/\d{4}", compact):
            d0, m0, y0 = compact.split("/")
            p["ngay_sinh"] = f"{int(d0):02d}/{int(m0):02d}/{y0}"
            p.setdefault("nam_sinh", y0)
        elif re.fullmatch(r"\d{4}", compact) and "nam_sinh" not in p:
            p["nam_sinh"] = compact
        elif re.fullmatch(r"\d+", compact):
            p.setdefault("so_giay_to", compact)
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
    if "gioi_tinh_ghi" in p:
        p["gioi_tinh"] = p.pop("gioi_tinh_ghi")
    so = p.get("so_giay_to", "")
    if "loai_giay_to" not in p and so:
        p["loai_giay_to"] = LOAI_GT_CMND if len(so) == 9 else LOAI_GT_CCCD
    return p, notes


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
            t["mdsd"] = tok.strip().upper().replace("/", "+")
        elif ("lau dai" in n or re.search(r"\d+\s*nam\b", n) or re.search(r"\bnam\s*\d{4}\b", n) or re.search(r"\d{1,2}/\d{1,2}/\d{4}", n)) and "thoi_han" not in t and len(n) < 40:
            t["thoi_han"] = nfc(tok)
        elif "dien_tich_raw" not in t and re.search(r"\d", a):
            t["dien_tich_raw"] = a
        else:
            t.setdefault("khac", []).append(tok)
    return t


def norm_area(raw) -> tuple[str | None, str | None]:
    t = re.sub(r"\s+", "", str(raw or ""))
    t = re.sub(r"(m2|m²)$", "", t, flags=re.I)
    if not t:
        return None, "D02"
    if re.fullmatch(r"\d{1,3}(\.\d{3})+", t):
        return None, "D03"
    if re.fullmatch(r"\d{1,3}(\.\d{3})+\.\d{1,2}", t):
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


SBN_RE = re.compile(r"^KH2959\.07486\.\d+[A-Za-z]?\.\d+[A-Za-z]?$", re.I)
SBN_SO_RE = re.compile(r"^\d{15}$")


def sbn_hop_le(sbn: str) -> bool:
    return bool(SBN_RE.match(sbn or "") or SBN_SO_RE.match(sbn or ""))


def _first_pair(thua: list[dict] | None) -> tuple[str, str]:
    for t in (thua or []):
        to = str(t.get("so_to") or "").strip()
        th = str(t.get("so_thua") or "").strip()
        if to and th:
            return to, th
    return "", ""


def build_bien_nhan(raw: str, thua: list[dict] | None = None) -> str:
    """Nghĩa Phương: KH2959.07486.<tờ>.<thửa> của thửa đầu (không dấu cách)."""
    s = re.sub(r"\s+", " ", str(raw or "")).strip()
    to0, th0 = _first_pair(thua)
    if not s:
        return f"{PREFIX_SBN}{to0}.{th0}" if (to0 and th0) else ""
    if re.fullmatch(r"[\d\s.]+", s) and len(re.sub(r"\D", "", s)) == 15:
        return re.sub(r"\D", "", s)
    m = re.match(r"^kh\s*2959\s*\.\s*07486\s*\.\s*(\d+[A-Za-z]?)\s*\.\s*(\d+[A-Za-z]?)", s, re.I)
    if m:
        if to0 and th0 and "-" in s:
            return f"{PREFIX_SBN}{to0}.{th0}"
        return f"{PREFIX_SBN}{m.group(1)}.{m.group(2)}"
    if re.fullmatch(r"\d+[A-Za-z]?\.\d+[A-Za-z]?(-\d+[A-Za-z]?\.\d+[A-Za-z]?)*", s.replace(" ", "")):
        first = s.replace(" ", "").split("-")[0]
        return PREFIX_SBN + first
    return s


def pairs_of_sbn(sbn: str) -> list[str]:
    m = re.search(r"kh\s*2959\.\d{5}\.([\dA-Za-z.\-]+)", sbn or "", re.I)
    if not m:
        return []
    out = []
    pairs_text = re.sub(r"(?i)(?:\.(?:ddk|tbxn|signed|pdf))+$", "", m.group(1))
    for seg in re.sub(r"[.\-]+$", "", pairs_text).split("-"):
        parts = [x for x in seg.split(".") if x]
        if len(parts) == 2:
            a = str(int(parts[0])) if parts[0].isdigit() else parts[0]
            b = str(int(parts[1])) if parts[1].isdigit() else parts[1]
            out.append(f"{a}.{b}")
    return out


_TBT_RE = re.compile(r"(?:^| )(\d+) (\d+) tb(?: |$)")
_TBT2_RE = re.compile(r"(?:^| )tbt (\d+) (\d+)(?: |$)")


def file_info(name: str) -> dict:
    base = os.path.splitext(os.path.basename(str(name or "")))[0]
    n = re.sub(r"[^a-z0-9]+", " ", norm(base)).strip()
    w = " " + n + " "
    out = {"kind": "", "signed": " signed " in w, "to": "", "thua": "", "pairs": pairs_of_sbn(base)}
    if " ddk " in w or " don dang ky " in w:
        out["kind"] = "DDK"
    elif " tbxn " in w or " thong bao xac nhan " in w:
        out["kind"] = "TBXN"
    else:
        m = _TBT_RE.search(n) or _TBT2_RE.search(n)
        if m:
            out.update(kind="TBT", to=str(int(m.group(1))), thua=str(int(m.group(2))))
        elif " giay to " in w or w.startswith(" gt "):
            out["kind"] = "GT"
    if not out["to"] and out["pairs"]:
        out["to"], out["thua"] = out["pairs"][0].split(".", 1)
    return out


def parse_file_line(line: str) -> dict:
    s = str(line).strip().strip("\"'")
    kind = ""
    m = re.match(r"^(ddk|don\s*dang\s*ky|don|tbxn|thong\s*bao|gt|giay\s*to|tb)\s*:", s.strip(), re.I)
    if m and not re.match(r"^[a-z]:[\\/]", s, re.I):
        pre = re.sub(r"\s+", "", m.group(1).lower())
        kind = ("DDK" if pre.startswith(("ddk", "don")) else "GT" if pre in ("gt", "giayto")
                else "TBXN")
        s = s.split(":", 1)[1].strip()
    s = re.sub(r"^file:/+", "", s, flags=re.I).replace("%20", " ")
    info = file_info(s)
    out = {"raw": str(line).strip(), "kind": kind or info["kind"], "path": s, "signed": info["signed"],
           "pairs": info.get("pairs", [])}
    if info.get("to"):
        out.update(to=info["to"], thua=info["thua"])
    return out


def chon_file(files: list[dict], thua: list[dict]) -> dict:
    """Nghĩa Phương: chỉ cần 2 file đã ký số cho Lưu kho hồ sơ quét: DDK + TBXN. Tiếp nhận không cần file."""
    def best(cands: list[dict], signed: bool) -> str:
        cands = sorted(cands, key=lambda f: (bool(f.get("signed")) != signed, f.get("path", "")))
        return cands[0]["path"] if cands else ""

    by = lambda k: [f for f in files if f.get("kind") == k]
    ddk = best(by("DDK"), True)
    tbxn = best(by("TBXN"), True)
    if not tbxn and thua:
        k0 = f"{thua[0].get('so_to')}.{thua[0].get('so_thua')}"
        mine = [f for f in by("TBT") if f"{f.get('to')}.{f.get('thua')}" == k0]
        tbxn = best(mine or by("TBT"), True)
    thieu = []
    if not ddk:
        thieu.append("Đơn đăng ký (DDK.pdf đã ký số)")
    if not tbxn:
        thieu.append("Thông báo xác nhận (TBXN.pdf đã ký số)")
    return {"ddk": ddk, "tbxn": tbxn, "gt": "", "tb": {}, "tiep_nhan": "", "thieu": thieu}


def resolve_mdsd(t: dict, chung: dict) -> None:
    """Nghĩa Phương: giữ nguyên ONT (không đổi ODT); ONT+CLN là ngoại lệ; đất NN luôn dùng 1 nguồn gốc (3) & thời hạn năm 2076."""
    if "_rieng" not in t:
        t["_rieng"] = {k: t.get(k, "") for k in ("mdsd", "thoi_han", "nguon_goc")}
    r = t["_rieng"]
    mdsd = (r["mdsd"] or chung.get("mdsd") or "").upper().replace(" ", "")
    t["mdsd_goc"] = mdsd
    t["mdsd"] = mdsd
    t["_ngoai_le_mdsd"] = mdsd in MDSD_DAT_O_HON_HOP
    dat_o = mdsd in MDSD_DAT_O or t["_ngoai_le_mdsd"]
    if dat_o:
        t["thoi_han"] = THOI_HAN_DAT_O
        ng = r["nguon_goc"] or ""
        t["nguon_goc"] = NGUON_GOC_DAT_O if (not ng or norm(ng).replace(" ", "") in _VY_DEFAULTS) else ng
    else:
        th = r["thoi_han"] or chung.get("thoi_han") or ""
        t["thoi_han"] = THOI_HAN_MAC_DINH if (not th or norm(th).replace(" ", "") in _VY_DEFAULTS) else th
        # Quy tắc 3.6.0 Nghĩa Phương: đất nông nghiệp chỉ có duy nhất 1 nguồn gốc (value "3")
        t["nguon_goc"] = NGUON_GOC_MAC_DINH
