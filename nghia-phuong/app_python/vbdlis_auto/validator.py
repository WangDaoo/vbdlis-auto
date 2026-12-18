"""Cổng kiểm tra dữ liệu (README §5): BLOCK khóa Chạy, FIX tự chuẩn hóa, WARN cảnh báo."""
from __future__ import annotations

import os
import re
from datetime import date

from . import parsing as P
from .models import BLOCK, FIX, WARN, Dataset, HoSo, Issue

NAM_MIN = 1890
NAM_MAX = date.today().year

MDSD_BIET = {
    "LUA", "LUC", "LUK", "LUN", "CHN", "BHK", "NHK", "HNK", "CLN", "LNP", "RSX", "RPH", "RDD", "NTS",
    "CNT", "LMU", "NKH", "ONT", "ODT", "TSC", "TSN", "DTS", "DVH", "DXH", "DYT", "DGD", "DTT", "DKH",
    "DMT", "DKT", "DNG", "DSK", "CQP", "CAN", "SKK", "SKN", "SKC", "TMD", "SKS", "SKX", "CCC", "DGT",
    "DTL", "DNL", "DBV", "DSH", "DKV", "DCH", "DRA", "DCK", "DHT", "DDT", "DDL", "TON", "TIN", "NTD",
    "SON", "MNC", "PNK", "CSD", "BCS", "DCS", "NCS", "PNN",
}
MDSD_RE = re.compile(r"^[A-Z]{2,4}(\+[A-Z]{2,4})*$")
THOI_HAN_RE = re.compile(r"^(lau dai|(\d{1,3}) nam|(?:den )?nam (\d{4})|(?:den (?:ngay )?)?(\d{1,2})/(\d{1,2})/(\d{4}))$")


def _quote(v) -> str:
    return re.sub(r"\d{6,}", "…", str(v))[:20]


def _add(h: HoSo, code: str, level: str, msg: str, where: str = "") -> None:
    h.issues.append(Issue(code, level, msg, tb=h.tb, row=h.row, where=where))


def _check_person(h: HoSo, p: dict, w: str) -> str:
    pre = f"TB {h.tb} {w}"
    for code, detail in p.get("_notes", []):
        if code == "C03":
            _add(h, "C03", BLOCK, f"{pre}: số giấy tờ bị đổi dạng số mũ – định dạng ô là Văn bản rồi gõ lại", w)
        elif code == "C04":
            _add(h, "C04", FIX, f"{pre}: CCCD 11 chữ số – đã thêm số 0 đầu", w)
    ten = p.get("ho_ten", "")
    if not ten:
        _add(h, "C01", BLOCK, f"{pre}: thiếu họ tên", w)
    elif re.search(r"\d", ten):
        _add(h, "C12", BLOCK, f"{pre}: họ tên có chữ số – có thể ghi lệch cột hoặc thiếu dấu ; ngăn cách", w)
    elif len(ten.split()) < 2:
        _add(h, "C12", BLOCK, f"{pre}: họ tên chỉ có 1 chữ – ghi đủ họ và tên", w)
    khac = p.get("khac") or []
    if khac:
        _add(h, "C11", BLOCK, f"{pre}: có {len(khac)} phần không đọc được (vd \"{_quote(khac[0])}\") – "
                              "ghi đúng mẫu: họ tên; số giấy tờ; năm sinh; Nam/Nữ; loại GT; nc: …; đc: …", w)
    so = p.get("so_giay_to", "")
    if p.get("_numeric_cell") and so and len(so) in (11, 12):
        _add(h, "C03", BLOCK, f"{pre}: số giấy tờ bị lưu kiểu số – định dạng ô là Văn bản rồi gõ lại", w)
        so = ""
    elif any(c == "C03" for c, _ in p.get("_notes", [])):
        so = ""
    elif not so:
        _add(h, "C02", WARN, f"{pre}: không có số giấy tờ – Nhập đơn để trống ô Số giấy tờ, nhận chủ theo họ tên", w)
        if not p.get("gioi_tinh"):
            _add(h, "C07", BLOCK, f"{pre}: không có số giấy tờ nên phải ghi Giới tính (Nam/Nữ)", w)
    elif not re.fullmatch(r"\d{9}|\d{12}", so):
        _add(h, "C02", BLOCK, f"{pre}: số giấy tờ phải có 9 hoặc 12 chữ số (đang có {len(re.sub(r'\D', '', so))})", w)
        so = ""
    loai = p.get("loai_giay_to", "")
    if so and len(so) == 9 and loai in (P.LOAI_GT_CCCD, P.LOAI_GT_CC):
        _add(h, "C13", BLOCK, f"{pre}: loại giấy tờ là {loai} nhưng số chỉ có 9 chữ số (CCCD phải 12 số)", w)
        so = ""
    ns = p.get("nam_sinh", "")
    if ns and not (re.fullmatch(r"\d{4}", ns) and NAM_MIN <= int(ns) <= NAM_MAX):
        _add(h, "C06", BLOCK, f"{pre}: năm sinh không hợp lệ", w)
    gt = p.get("gioi_tinh", "")
    if len(so) == 12:
        suy = P.cccd_suy_ra(so)
        if suy and not (NAM_MIN <= int(suy[0]) <= NAM_MAX):
            _add(h, "C14", BLOCK, f"{pre}: số CCCD không hợp lệ (chữ số thế kỷ cho năm sinh {suy[0]})", w)
            suy = None
        if suy:
            nam_cccd, gt_cccd = suy
            if ns and ns != nam_cccd:
                _add(h, "C08", BLOCK, f"{pre}: năm sinh {ns} không khớp CCCD (CCCD cho {nam_cccd})", w)
            if gt and gt != gt_cccd:
                _add(h, "C08", BLOCK, f"{pre}: giới tính {gt} không khớp CCCD (CCCD cho {gt_cccd})", w)
            p.setdefault("nam_sinh", nam_cccd)
            p.setdefault("gioi_tinh", gt_cccd)
    elif len(so) == 9 and (not ns or not gt):
        _add(h, "C05", BLOCK, f"{pre}: CMND 9 số không suy được năm sinh/giới tính – ghi rõ", w)
    gt = p.get("gioi_tinh", "")
    if gt and gt not in ("Nam", "Nữ"):
        _add(h, "C07", BLOCK, f"{pre}: giới tính phải là Nam hoặc Nữ", w)
    if not p.get("dia_chi"):
        if h.dia_chi:
            p["dia_chi"] = h.dia_chi
        else:
            _add(h, "C10", BLOCK, f"{pre}: thiếu địa chỉ", w)
    return so


def _check_chu(h: HoSo) -> None:
    seen: dict[str, int] = {}
    ten: dict[str, tuple[int, str]] = {}
    for n, p in enumerate(h.chu, start=1):
        w = f"Chủ {n}"
        so = _check_person(h, p, w)
        if so:
            if so in seen:
                _add(h, "C09", BLOCK, f"TB {h.tb}: Chủ {n} trùng số giấy tờ với Chủ {seen[so]}", w)
            else:
                seen[so] = n
        k = P.norm(p.get("ho_ten", ""))
        if k:
            if k in ten and not (so and ten[k][1]):
                _add(h, "C09", BLOCK, f"TB {h.tb}: Chủ {n} trùng họ tên với Chủ {ten[k][0]} mà thiếu số giấy tờ – "
                                      "ghi số giấy tờ để phân biệt", w)
            ten.setdefault(k, (n, so))


def _check_thua(h: HoSo) -> None:
    seen: set[str] = set()
    for n, t in enumerate(h.thua, start=1):
        w = f"Thửa {n}"
        pre = f"TB {h.tb} {w}"
        if not t.get("so_to") or not t.get("so_thua"):
            _add(h, "D01", BLOCK, f"{pre}: thiếu số tờ/số thửa (đọc được: \"{t.get('pair_raw', '')}\")", w)
        elif t["so_to"] == "0" or t["so_thua"] == "0":
            _add(h, "D01", BLOCK, f"{pre}: số tờ / số thửa không được là 0", w)
        khac = t.get("khac") or []
        if khac:
            _add(h, "D08", BLOCK, f"{pre}: có {len(khac)} phần không đọc được (vd \"{_quote(khac[0])}\") – "
                                  "ghi đúng mẫu: tờ.thửa; diện tích; MĐSD; thời hạn; đc: …; ng: …", w)
        v, err = P.norm_area(t.get("dien_tich_raw", ""))
        raw = t.get("dien_tich_raw", "")
        if err == "D03":
            _add(h, "D03", BLOCK, f"{pre}: diện tích \"{raw}\" – không rõ dấu là hàng nghìn hay thập phân – ghi 1225 hoặc 1.2", w)
        elif err:
            _add(h, "D02", BLOCK, f"{pre}: diện tích \"{raw}\" không phải số" if raw else f"{pre}: thiếu diện tích", w)
        elif float(v) <= 0:
            _add(h, "D09", BLOCK, f"{pre}: diện tích phải lớn hơn 0", w)
        else:
            t["dien_tich"] = v
            if raw and raw != v:
                _add(h, "D02", FIX, f"{pre}: diện tích \"{raw}\" → {v}", w)
        P.resolve_mdsd(t, h.chung)
        th_rieng = t["_rieng"]["thoi_han"]
        if not t["mdsd"]:
            _add(h, "D04", BLOCK, f"{pre}: thiếu mục đích sử dụng", w)
        elif not MDSD_RE.match(t["mdsd_goc"]):
            _add(h, "D10", BLOCK, f"{pre}: MĐSD \"{t['mdsd_goc'][:20]}\" sai dạng – ghi mã chữ như LUC, BHK, ONT+CLN", w)
        else:
            la = [m for m in t["mdsd_goc"].split("+") if m not in MDSD_BIET]
            if la:
                _add(h, "D11", WARN, f"{pre}: MĐSD {', '.join(la)} không có trong danh mục app biết – kiểm lại", w)
            if t.get("_ngoai_le_mdsd"):
                _add(h, "D05", WARN, f"{pre}: MĐSD hỗn hợp {t['mdsd_goc']} – ngoại lệ Xã Nghĩa Phương, cần kiểm tra tay", w)
        th = th_rieng or h.chung.get("thoi_han", "")
        if th and t["thoi_han"] != P.THOI_HAN_DAT_O and not _thoi_han_ok(th):
            _add(h, "D12", BLOCK, f"{pre}: thời hạn \"{th[:25]}\" sai dạng – ghi «Lâu dài», «năm 2076», «50 năm» hoặc dd/mm/yyyy", w)
        ng = t.get("nguon_goc", "")
        if ng and ng not in ("2", "3") and (len(ng) < 8 or not re.search(r"[^\W\d_]", ng)):
            _add(h, "D13", BLOCK, f"{pre}: nguồn gốc \"{ng[:25]}\" không đọc được – để trống để app điền mặc định", w)
        key = f"{t.get('so_to')}.{t.get('so_thua')}"
        if t.get("so_to") and t.get("so_thua"):
            if key in seen:
                _add(h, "D06", BLOCK, f"TB {h.tb}: thửa {key} ghi 2 lần", w)
            seen.add(key)


def _thoi_han_ok(th: str) -> bool:
    m = THOI_HAN_RE.match(P.norm(th))
    if not m:
        return False
    if m.group(2):
        return 1 <= int(m.group(2)) <= 99
    if m.group(3):
        return 2020 <= int(m.group(3)) <= 2200
    if m.group(4):
        try:
            date(int(m.group(6)), int(m.group(5)), int(m.group(4)))
        except ValueError:
            return False
    return True


def _check_tb(h: HoSo) -> None:
    if not re.fullmatch(r"\d{1,7}", h.tb):
        _add(h, "T10", BLOCK, f"TB {h.tb}: số TB phải là số (vd 9101)")
    for code, msg in h.conflicts:
        _add(h, code, BLOCK, f"TB {h.tb}: {msg}")
    if not h.dia_chi:
        _add(h, "T07", BLOCK, f"TB {h.tb}: thiếu địa chỉ tài sản")
    elif len(h.dia_chi) < 5 or not re.search(r"[^\W\d_]", h.dia_chi):
        _add(h, "T11", BLOCK, f"TB {h.tb}: địa chỉ tài sản quá ngắn / không có chữ – ghi đủ thôn, xã")
    if not h.chu:
        _add(h, "T08", BLOCK, f"TB {h.tb}: chưa có chủ sử dụng")
    if not h.thua:
        _add(h, "T08", BLOCK, f"TB {h.tb}: chưa có thửa nào")
    built = P.build_bien_nhan(h.so_bien_nhan_raw, h.thua)
    if built and built != h.so_bien_nhan_raw and not h.so_bien_nhan:
        if not h.so_bien_nhan_raw:
            _add(h, "T04", FIX, f"TB {h.tb}: tự tạo Số biên nhận Nghĩa Phương {built} theo thửa đầu")
        elif P.norm(built) != P.norm(h.so_bien_nhan_raw):
            _add(h, "T04", FIX, f"TB {h.tb}: chuẩn hóa Số biên nhận → {built}")
    h.so_bien_nhan = built or h.so_bien_nhan
    if not h.so_bien_nhan:
        _add(h, "T04", BLOCK, f"TB {h.tb}: chưa tạo được Số biên nhận (cần có tờ/thửa đầu hoặc ghi KH2959.07486.<tờ>.<thửa>)")
    elif not P.sbn_hop_le(h.so_bien_nhan):
        _add(h, "T04", BLOCK, f"TB {h.tb}: Số biên nhận \"{h.so_bien_nhan[:30]}\" sai định dạng Nghĩa Phương – "
                              "đúng mẫu KH2959.07486.<tờ>.<thửa> (không dấu cách)")
    elif P.SBN_RE.match(h.so_bien_nhan):
        want = [f"{t['so_to']}.{t['so_thua']}" for t in h.thua if t.get("so_to") and t.get("so_thua")]
        got_p = P.pairs_of_sbn(h.so_bien_nhan)
        if h.thua and want and got_p and got_p[0] != want[0]:
            _add(h, "T05", BLOCK, f"TB {h.tb}: Số biên nhận {h.so_bien_nhan} không khớp thửa đầu ({want[0]})")
    if h.nguoi_nop_raw:
        p, notes = P.parse_chu(h.nguoi_nop_raw)
        p["_notes"] = notes
        if not p.get("dia_chi"):
            p["dia_chi"] = h.dia_chi
        h.nguoi_nop = p
        n0 = len(h.issues)
        _check_person(h, p, "Người nộp")
        for i in h.issues[n0:]:
            if (i.code in ("C01", "C02", "C10") and "thiếu" in i.message) or \
                    (i.code in ("C02", "C07") and "không có số giấy tờ" in i.message):
                h.issues.remove(i)
    elif h.chu:
        h.nguoi_nop = dict(h.chu[0])
    for key, label in (("ho_ten", "họ tên"), ("dia_chi", "địa chỉ")):
        if not h.nguoi_nop.get(key):
            _add(h, "T09", BLOCK, f"TB {h.tb}: thiếu {label} người nộp")


def _check_files(h: HoSo) -> None:
    chon = P.chon_file(h.files, h.thua)
    for label in chon["thieu"]:
        _add(h, "P01", BLOCK, f"TB {h.tb}: thiếu file {label}", "File hồ sơ")
    for kind, label in (("DDK", "Đơn đăng ký (DDK)"), ("TBXN", "Thông báo xác nhận (TBXN)")):
        n = sum(1 for f in h.files if f["kind"] == kind and f.get("signed"))
        if n > 1:
            _add(h, "P07", WARN, f"TB {h.tb}: có {n} file {label} đã ký – app lấy file đầu, kiểm lại", "File hồ sơ")
    pairs = [f"{t.get('so_to')}.{t.get('so_thua')}" for t in h.thua]
    want = P.pairs_of_sbn(h.so_bien_nhan)
    for f in h.files:
        path = f["path"]
        if len(path) >= 260:
            _add(h, "P03", BLOCK, f"TB {h.tb}: đường dẫn quá dài – chuyển thư mục lên nông hơn", "File hồ sơ")
        elif not os.path.isfile(path) or not path.lower().endswith(".pdf"):
            _add(h, "P02", BLOCK, f"TB {h.tb}: không thấy file PDF {os.path.basename(path) or path}", "File hồ sơ")
        elif want:
            name = os.path.basename(path)
            got = P.pairs_of_sbn(name)
            if got and got[0] != want[0]:
                _add(h, "P05", BLOCK, f"TB {h.tb}: số biên nhận trong tên file {name} khác thửa đầu "
                                      f"của TB ({h.so_bien_nhan}) – kẻo gắn nhầm hồ sơ", "File hồ sơ")


def validate(ds: Dataset, stage_c: bool = False, stage_a: bool = False, da_tiep_nhan=()) -> Dataset:
    da_tiep_nhan = set(da_tiep_nhan or ())
    for h in ds.hoso:
        h.issues = [i for i in h.issues if i.code in ("T01", "T02", "P06")]
        _check_chu(h)
        _check_thua(h)
        _check_tb(h)
        if stage_c:
            _check_files(h)
    sbn_owner: dict[str, str] = {}
    thua_owner: dict[str, str] = {}
    for h in ds.hoso:
        if h.so_bien_nhan:
            o = sbn_owner.setdefault(h.so_bien_nhan, h.tb)
            if o != h.tb:
                _add(h, "T06", BLOCK, f"TB {h.tb}: Số biên nhận trùng với TB {o}")
        for t in h.thua:
            if t.get("so_to") and t.get("so_thua"):
                key = f"{t['so_to']}.{t['so_thua']}"
                o = thua_owner.setdefault(key, h.tb)
                if o != h.tb:
                    _add(h, "D07", BLOCK, f"TB {h.tb}: thửa {key} đã có ở TB {o} – kẻo nhập 2 lần")
    return ds


def can_run(ds: Dataset, only_valid: bool = True) -> tuple[bool, str]:
    if any(i.level == BLOCK for i in ds.file_issues):
        return False, "File có lỗi cứng cấp file – sửa file rồi Nạp lại"
    if not ds.hoso:
        return False, "File không có TB nào"
    if all(h.blocked for h in ds.hoso):
        return False, f"Cả {len(ds.hoso)} TB đều sai/thiếu dữ liệu – sửa file Excel rồi Nạp lại"
    return True, ""
