"""Tách và chuẩn hóa dữ liệu một ô Excel (port từ excel.js nhánh ban-may-1.20 và normArea của panel.js).

Không có I/O ở đây — chỉ hàm thuần, dễ test.
"""
from __future__ import annotations

import os
import re
import unicodedata
from itertools import combinations

PREFIX_SBN = "KH 2959.07777."

# Mặc định theo video Xã Bắc Lũng («Nhập bước 2»); khi chạy thật app lấy giá trị trong Cài đặt.
THOI_HAN_MAC_DINH = "50 năm kể từ ngày cấp Giấy chứng nhận"
THOI_HAN_DAT_O = "Lâu dài"
NGUON_GOC_MAC_DINH = "Nhà nước giao đất không thu tiền sử dụng đất"
NGUON_GOC_DAT_O = "Công nhận QSDĐ như giao đất có thu tiền sử dụng đất"
# Xã = nông thôn → thửa đất ở điền ONT (bản Phường Việt Yên cũ điền ODT).
# R15: ONT/CLN được chuẩn hoá thành ONT+CLN lúc đọc.
MDSD_DAT_O = {"ONT", "ODT", "ONT+CLN", "CLN+ONT", "ODT+CLN", "CLN+ODT"}
MDSD_DAT_O_DIEN = "ONT"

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

SBN_RE = re.compile(r"^KH 2959\.07777\.\d+\.\d+(-\d+\.\d+)*$")   # dạng cũ (Phường Việt Yên)
SBN_SO_RE = re.compile(r"^\d{15}$")    # Bắc Lũng: VBDLIS tự cấp lúc Lưu Tiếp nhận, vd 749812026001234


def sbn_hop_le(sbn: str) -> bool:
    return bool(SBN_SO_RE.match(sbn or "") or SBN_RE.match(sbn or ""))


def build_bien_nhan(raw: str, thua: list[dict] | None = None) -> str:
    """Chuẩn hoá Số biên nhận ghi trong Excel. Trống → "" (VBDLIS cấp số lúc Tiếp nhận, không tự ghép)."""
    s = re.sub(r"\s+", " ", str(raw or "")).strip()
    if not s:
        return ""
    if re.fullmatch(r"[\d\s.]+", s) and len(re.sub(r"\D", "", s)) == 15:
        return re.sub(r"\D", "", s)       # 7498 1202 6001 234 → 749812026001234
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

# Loại file:
#   DDK  – Đơn đăng ký (DON DANG KY_07498_signed.pdf, …DDK…)
#   GT   – Giấy tờ (GIAY TO_07498_signed.pdf)
#   TBT  – Thông báo của 1 thửa: CHUACOGIAY_07498_{tờ}_{thửa}-TB[_signed].pdf hoặc «TBT {tờ}_{thửa}.pdf» (có to/thua)
#   TBXN – Thông báo xác nhận (dạng cũ, 1 file cho cả hồ sơ)
_TBT_RE = re.compile(r"(?:^| )(\d+) (\d+) tb(?: |$)")
_TBT2_RE = re.compile(r"(?:^| )tbt (\d+) (\d+)(?: |$)")    # «TBT 56_399.pdf» (thư mục TB đợt 2)


def file_info(name: str) -> dict:
    """Đoán loại file theo tên → {"kind", "signed", "to", "thua"} ("kind" rỗng nếu không nhận ra)."""
    base = os.path.splitext(os.path.basename(str(name or "")))[0]
    n = re.sub(r"[^a-z0-9]+", " ", norm(base)).strip()
    w = " " + n + " "
    out = {"kind": "", "signed": " signed " in w, "to": "", "thua": ""}
    m = _TBT_RE.search(n) or _TBT2_RE.search(n)
    if m:
        out.update(kind="TBT", to=str(int(m.group(1))), thua=str(int(m.group(2))))
    elif " ddk " in w or " don dang ky " in w:
        out["kind"] = "DDK"
    elif " tbxn " in w or " thong bao xac nhan " in w:
        out["kind"] = "TBXN"
    elif " giay to " in w or w.startswith(" gt "):
        out["kind"] = "GT"
    return out


def parse_file_line(line: str) -> dict:
    s = str(line).strip().strip("\"'")
    kind = ""
    # R14: khớp trực tiếp, không qua norm(); «D:\…» là ổ đĩa chứ không phải tiền tố
    m = re.match(r"^(ddk|don\s*dang\s*ky|don|tbxn|thong\s*bao|gt|giay\s*to|tb)\s*:", s.strip(), re.I)
    if m and not re.match(r"^[a-z]:[\\/]", s, re.I):
        pre = re.sub(r"\s+", "", m.group(1).lower())       # R14: so sánh lowercase vì re.I giữ case gốc
        kind = ("DDK" if pre.startswith(("ddk", "don")) else "GT" if pre in ("gt", "giayto")
                else "TB" if pre == "tb" else "TBXN")
        s = s.split(":", 1)[1].strip()
    s = re.sub(r"^file:/+", "", s, flags=re.I).replace("%20", " ")
    info = file_info(s)
    if kind == "TB":                          # «TB:» = thông báo của thửa → tờ/thửa lấy từ tên file
        kind = "TBT" if info["kind"] == "TBT" else "TBXN"
    out = {"raw": str(line).strip(), "kind": kind or info["kind"], "path": s, "signed": info["signed"]}
    if out["kind"] == "TBT":
        out.update(to=info["to"], thua=info["thua"])
    return out


# ---------------------------------------------------------------- tên file kiểu mới (Bắc Lũng, từ 03/12/2026)
# Mỗi hồ sơ một Thông báo gộp mọi thửa. Thư mục ký số «<thư mục đợt>\<Thôn> <dd.mm>\TB <số>\» có đúng 2 file:
#   KH 2959.07498.<tờ>.<thửa>[-<tờ>.<thửa>…].DDK.pdf    nguyên đơn (kèm Giấy tờ)
#   KH 2959.07498.<tờ>.<thửa>[-<tờ>.<thửa>…].TBXN.pdf   Thông báo đã ký số, đóng dấu
# Tên dài quá TEN_FILE_MAX ký tự (tính cả «.pdf») thì chia thành k bản GIỐNG HỆT NHAU (chép nguyên byte), mỗi bản mang
# một đoạn liên tiếp của danh sách thửa. App coi cả nhóm là một file và chỉ đẩy 1 bản (như scanPick của tiện ích).
MA_DINH_DANH = "KH 2959.07498"
TEN_FILE_MAX = 200
KH_MAU = MA_DINH_DANH + ".<tờ>.<thửa>…"
_KH_RE = re.compile(r"^\s*kh\s*2959\.(\d{5})\.(\d+\.\d+(?:\s*-\s*\d+\.\d+)*)\.(ddk|tbxn)(?:[\s_.\-]*signed)?\s*$",
                    re.I)
_KH_NHOM_MAX = 12          # số file tối đa đem dò nhóm bản tách (như tiện ích)


def _so0(x) -> str:
    s = str(x if x is not None else "").strip()
    return str(int(s)) if s.isascii() and s.isdigit() else s


def key_thua(to, thua) -> str:
    """Khoá so «tờ.thửa», bỏ số 0 đầu: ("018", "035") → "18.35"."""
    return f"{_so0(to)}.{_so0(thua)}"


def kh_info(name: str) -> dict | None:
    """Tên kiểu «KH 2959.<mã>.<tờ>.<thửa>[-<tờ>.<thửa>…].DDK|TBXN.pdf» → thông tin; tên khác → None.

    → {"ma_xa": "07498", "pairs": ["tờ.thửa", …] (bỏ số 0 đầu, đúng thứ tự trong tên), "kind": "DDK"|"TBXN",
       "stem": tên bỏ «.pdf» (và hậu tố «_signed») – Mô tả / Tên giấy tờ khi Lưu kho, "name": tên file}
    """
    base = re.split(r"[\\/]", str(name or ""))[-1].strip()
    m = _KH_RE.match(re.sub(r"\.pdf$", "", base, flags=re.I))
    if not m:
        return None
    segs = [re.sub(r"\s+", "", s) for s in m.group(2).split("-")]
    kind = m.group(3).upper()
    return {"ma_xa": m.group(1), "pairs": [key_thua(*s.split(".")) for s in segs], "kind": kind,
            "stem": f"KH 2959.{m.group(1)}.{'-'.join(segs)}.{kind}", "name": base}


def _size(path: str):
    try:
        return os.path.getsize(path)
    except (OSError, TypeError, ValueError):
        return None


def _ds_thua(keys: list[str], toi_da: int = 8) -> str:
    out = ", ".join(k.replace(".", "_") for k in keys[:toi_da])
    return out + (f" … (+{len(keys) - toi_da})" if len(keys) > toi_da else "")


def _kh_chon(files: list[dict], kind: str, want: list[str]) -> dict:
    """Chọn file tên kiểu KH cho một loại (DDK | TBXN) của hồ sơ có bộ thửa `want` (khoá key_thua, đúng thứ tự).

    → {"chosen": path|"" (file sẽ đẩy), "group": [path…] (các bản giống hệt nhau đã nhận, gồm cả chosen),
       "invalid": [path…] (tên có thửa ngoài hồ sơ), "files": [path…] (mọi file KH loại này), "label": nhãn thiếu|""}
    Giống scanPick của tiện ích; xét bản ký số «_signed» trước rồi mới tới mọi bản:
      1. File ghi đúng bộ thửa: 1 file, hoặc nhiều file cùng dung lượng (bản trùng) → đẩy file đầu theo đường dẫn;
         khác dung lượng → không chọn bừa.
      2. Nhóm bản tách: ≥ 2 file cùng dung lượng, thửa không trùng nhau, gộp lại đúng bộ thửa → đẩy bản chứa thửa đầu
         của hồ sơ, các bản kia là bản sao.
    """
    mine = []
    for f in files:
        ki = kh_info(f.get("path", "")) if f.get("kind") == kind else None
        if ki and ki["kind"] == kind:
            mine.append((f, ki))
    out = {"chosen": "", "group": [], "invalid": [], "files": [f.get("path", "") for f, _ in mine], "label": ""}
    if not mine or not want:
        return out
    wset = set(want)
    ok = [(f, ki) for f, ki in mine if set(ki["pairs"]) <= wset]
    out["invalid"] = [f.get("path", "") for f, ki in mine if not set(ki["pairs"]) <= wset]
    path = lambda fk: fk[0].get("path", "")
    for pool in ([fk for fk in ok if fk[0].get("signed")], ok):
        pool = sorted(pool, key=path)
        exact = [fk for fk in pool if set(fk[1]["pairs"]) == wset]
        if exact:
            if len({_size(path(fk)) for fk in exact}) == 1:
                out.update(chosen=path(exact[0]), group=[path(fk) for fk in exact])
                return out
            continue                       # cùng bộ thửa mà khác nội dung → không chọn bừa
        parts = [fk for fk in pool if set(fk[1]["pairs"]) < wset][:_KH_NHOM_MAX]
        for r in range(2, len(parts) + 1):
            for combo in combinations(parts, r):
                seen = [p for fk in combo for p in fk[1]["pairs"]]
                if (len(seen) == len(set(seen)) and set(seen) == wset
                        and len({_size(path(fk)) for fk in combo}) == 1):
                    first = next(fk for fk in combo if want[0] in fk[1]["pairs"])
                    out.update(chosen=path(first), group=[path(fk) for fk in combo])
                    return out
    if ok:
        ten = "Đơn đăng ký" if kind == "DDK" else "Thông báo xác nhận"
        co = {p for _, ki in ok for p in ki["pairs"]}
        thieu = [p for p in want if p not in co]
        if thieu:
            out["label"] = f"{ten} cho thửa {_ds_thua(thieu)} (các file {KH_MAU}.{kind}.pdf hiện có chưa gồm thửa này)"
        else:
            out["label"] = (f"{ten} dùng được: các file {KH_MAU}.{kind}.pdf cùng thửa nhưng khác nội dung "
                            "(khác dung lượng, hoặc bản tách trùng thửa) – bản tách phải chép nguyên byte từ một file")
    return out


def chon_file(files: list[dict], thua: list[dict]) -> dict:
    """Chọn file cho từng chỗ cần tải lên (ưu tiên bản ký số «_signed» cho Hoàn tất).

    → {"ddk": path|"", "gt": path|"", "tb": {"tờ.thửa": path}, "tbxn": path|"", "tiep_nhan": path|"", "thieu": [nhãn…],
       "kh": {"DDK": …, "TBXN": …} (kết quả _kh_chon – file tên kiểu «KH 2959.07498.<tờ>.<thửa>….DDK/.TBXN.pdf»)}
      Lưu kho hồ sơ quét (Hoàn tất) đẩy Đơn đăng ký + Thông báo:
      - kiểu 03/12/2026: «KH ….TBXN.pdf» ghi đủ thửa của hồ sơ (hoặc nhóm bản tách gộp lại đủ) → 1 Thông báo gộp mọi
        thửa, không dùng TBT; Đơn đăng ký «KH ….DDK.pdf» chọn cùng cách;
      - kiểu đợt trước: Thông báo từng thửa (TBT, khớp tờ/thửa bỏ số 0 đầu);
      - không có TBT nào khớp thửa mà có TBXN tên khác (1 thông báo cho cả hồ sơ, kiểu Việt Yên) → Đơn đăng ký + TBXN.
      Giấy tờ (gt) KHÔNG bắt buộc, không đẩy.
      thieu: thiếu Đơn đăng ký; thiếu Thông báo (nhãn chung khi chưa có file Thông báo nào, nhãn của nhóm KH khi file
      KH chưa đủ thửa / khác nội dung, còn lại theo từng thửa thiếu TBT – kèm nhãn nhóm KH nếu có file KH chưa dùng
      được).
      tiep_nhan = file gắn ở Tiếp nhận theo luồng cũ («Đơn đăng ký+GT», không dùng từ v44 – giữ lại cho kiểm P11):
      TB thửa đầu bản ĐÃ KÝ SỐ, không có thì Đơn đăng ký (kiểu 03/12 có «KH ….TBXN.pdf» gộp mọi thửa: Đơn đăng ký).
    """
    def best(cands: list[dict], signed: bool) -> str:
        cands = sorted(cands, key=lambda f: (bool(f.get("signed")) != signed, f.get("path", "")))
        return cands[0]["path"] if cands else ""

    want = []
    for t in thua:
        k = key_thua(t.get("so_to"), t.get("so_thua"))
        if k not in want:
            want.append(k)
    kh = {k: _kh_chon(files, k, want) for k in ("DDK", "TBXN")}
    khf = {p for r in kh.values() for p in r["files"]}
    by = lambda k: [f for f in files if f.get("kind") == k]
    cu = lambda k: [f for f in by(k) if f.get("path", "") not in khf]      # tên kiểu cũ (không phải «KH …»)
    out = {"ddk": kh["DDK"]["chosen"] or best(cu("DDK"), True), "gt": best(by("GT"), True), "tb": {},
           "tbxn": kh["TBXN"]["chosen"] or best(cu("TBXN"), True), "tiep_nhan": "", "thieu": [], "kh": kh}
    tbt = by("TBT")
    if not kh["TBXN"]["chosen"]:                   # đã có Thông báo gộp mọi thửa (kiểu 03/12) thì không dùng TBT
        for t in thua:
            k = key_thua(t.get("so_to"), t.get("so_thua"))
            mine = [f for f in tbt if key_thua(f.get("to"), f.get("thua")) == k]
            if mine:
                out["tb"][f"{t.get('so_to')}.{t.get('so_thua')}"] = best(mine, True)
    if not out["ddk"]:
        out["thieu"].append(kh["DDK"]["label"] or f"Đơn đăng ký ({KH_MAU}.DDK.pdf hoặc DDK.pdf)")
    # Giấy tờ không bắt buộc: dữ liệu đợt 2 chỉ có DDK.pdf + TBT tờ_thửa.pdf (validator cảnh báo P10)
    # Không có TBT nào khớp mà có TBXN → chỉ cần Đơn đăng ký + TBXN (một thông báo cho cả hồ sơ)
    if not out["tb"] and out["tbxn"]:
        pass
    elif not out["tb"] and kh["TBXN"]["label"]:
        out["thieu"].append(kh["TBXN"]["label"])
    elif not out["tb"] and thua:                   # chưa có file Thông báo nào → một nhãn chung
        out["thieu"].append(f"Thông báo ({KH_MAU}.TBXN.pdf gộp mọi thửa, hoặc mỗi thửa một file TBT <tờ>_<thửa>.pdf)")
    else:
        thieu_tb = [t for t in thua if f"{t.get('so_to')}.{t.get('so_thua')}" not in out["tb"]]
        if thieu_tb and kh["TBXN"]["label"]:       # có «KH ….TBXN.pdf» chưa dùng được + TBT lẻ → nói cả lý do KH
            out["thieu"].append(kh["TBXN"]["label"])
        for t in thieu_tb:
            out["thieu"].append(f"Thông báo thửa {t.get('so_to')}_{t.get('so_thua')} "
                                f"(TBT {_so0(t.get('so_to'))}_{_so0(t.get('so_thua'))}.pdf)")
    if thua and not kh["TBXN"]["chosen"]:          # Thông báo gộp mọi thửa (kiểu 03/12) → không lấy TBT, dùng Đơn
        k0 = key_thua(thua[0].get("so_to"), thua[0].get("so_thua"))
        out["tiep_nhan"] = best([f for f in tbt if key_thua(f.get("to"), f.get("thua")) == k0], True)
    out["tiep_nhan"] = out["tiep_nhan"] or out["ddk"]
    return out


def resolve_mdsd(t: dict, chung: dict) -> None:
    """Điền MĐSD/thời hạn/nguồn gốc theo thứ tự: riêng của thửa → cột chung → mặc định theo MĐSD."""
    # Giá trị người dùng ghi riêng cho thửa – giữ từ lần đầu để kiểm tra lại (validate chạy nhiều lần)
    # không coi giá trị mặc định app đã điền là do người dùng ghi.
    if "_rieng" not in t:
        t["_rieng"] = {k: t.get(k, "") for k in ("mdsd", "thoi_han", "nguon_goc")}
    r = t["_rieng"]
    mdsd = (r["mdsd"] or chung.get("mdsd") or "").upper().replace(" ", "")
    t["mdsd_goc"] = mdsd
    dat_o = mdsd in MDSD_DAT_O
    if dat_o:
        mdsd = MDSD_DAT_O_DIEN
    t["mdsd"] = mdsd
    if dat_o:
        t["thoi_han"] = THOI_HAN_DAT_O
        t["nguon_goc"] = r["nguon_goc"] or NGUON_GOC_DAT_O
    else:
        t["thoi_han"] = r["thoi_han"] or chung.get("thoi_han") or THOI_HAN_MAC_DINH
        t["nguon_goc"] = r["nguon_goc"] or chung.get("nguon_goc") or NGUON_GOC_MAC_DINH
