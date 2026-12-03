"""Cổng kiểm tra dữ liệu (README §5): ⛔ khóa Chạy, 🔧 tự chuẩn hóa, ⚠ cảnh báo.

Lời nhắn không chép họ tên / số giấy tờ — chỉ ghi TB, vị trí, mã.
"""
from __future__ import annotations

import os
import re
from datetime import date

from . import parsing as P
from .models import BLOCK, FIX, WARN, Dataset, HoSo, Issue

NAM_MIN = 1890
NAM_MAX = date.today().year          # năm sinh không được ở tương lai

# Mã mục đích sử dụng đất hay gặp (TT 25/2014, TT 08/2024). Mã ngoài danh sách chỉ cảnh báo (D11),
# vì danh mục trên VBDLIS có thể có thêm mã; sai DẠNG mã (D10) mới bỏ TB.
MDSD_BIET = {
    "LUA", "LUC", "LUK", "LUN", "CHN", "BHK", "NHK", "HNK", "CLN", "LNP", "RSX", "RPH", "RDD", "NTS",
    "CNT", "LMU", "NKH", "ONT", "ODT", "TSC", "TSN", "DTS", "DVH", "DXH", "DYT", "DGD", "DTT", "DKH",
    "DMT", "DKT", "DNG", "DSK", "CQP", "CAN", "SKK", "SKN", "SKC", "TMD", "SKS", "SKX", "CCC", "DGT",
    "DTL", "DNL", "DBV", "DSH", "DKV", "DCH", "DRA", "DCK", "DHT", "DDT", "DDL", "TON", "TIN", "NTD",
    "SON", "MNC", "PNK", "CSD", "BCS", "DCS", "NCS", "PNN",
}
MDSD_RE = re.compile(r"^[A-Z]{2,4}(\+[A-Z]{2,4})*$")
THOI_HAN_RE = re.compile(r"^(lau dai|(\d{1,3}) nam|(?:den (?:ngay )?)?(\d{1,2})/(\d{1,2})/(\d{4}))$")
# v44 – nghiệp vụ như Việt Yên: Tiếp nhận KHÔNG đính kèm file (bỏ luật P11 «thiếu file gắn ở Tiếp nhận»);
# Lưu kho chỉ đẩy Đơn đăng ký + Thông báo thửa, KHÔNG đẩy Giấy tờ (bỏ nhắc P10 và P07/P09/P02/P03 cho file Giấy tờ).
# Giữ nguyên code các luật cũ – đặt True để bật lại.
KIEM_FILE_TIEP_NHAN = False
KIEM_FILE_GIAY_TO = False


def _quote(v) -> str:
    """Trích ngắn một phần dữ liệu cho thông báo – che dãy số dài (có thể là số giấy tờ)."""
    return re.sub(r"\d{6,}", "…", str(v))[:20]


def _add(h: HoSo, code: str, level: str, msg: str, where: str = "") -> None:
    h.issues.append(Issue(code, level, msg, tb=h.tb, row=h.row, where=where))


def _check_person(h: HoSo, p: dict, w: str) -> str:
    """Kiểm một người (chủ / người nộp). Trả về số giấy tờ dùng được ("" nếu lỗi)."""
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
    if p.get("_numeric_cell") and so and len(so) in (11, 12):  # R19: CCCD lưu dạng số
        _add(h, "C03", BLOCK, f"{pre}: số giấy tờ bị lưu kiểu số – định dạng ô là Văn bản rồi gõ lại", w)
        so = ""
    elif any(c == "C03" for c, _ in p.get("_notes", [])):
        so = ""
    elif not so:                         # Bắc Lũng: được để trống – Nhập đơn bỏ trống ô Số giấy tờ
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
    ten: dict[str, tuple[int, str]] = {}            # họ tên → (chủ thứ mấy, số giấy tờ đã kiểm hợp lệ)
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
                # không có CCCD thì app nhận chủ trong đơn theo họ tên → 2 người trùng tên sẽ lẫn nhau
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
            if t["mdsd_goc"] in P.MDSD_DAT_O and t["mdsd_goc"] != P.MDSD_DAT_O_DIEN:
                _add(h, "D05", FIX, f"{pre}: MĐSD {t['mdsd_goc']} sẽ điền {P.MDSD_DAT_O_DIEN} (xã), thời hạn Lâu dài", w)
        th = th_rieng or h.chung.get("thoi_han", "")
        if th and t["thoi_han"] != P.THOI_HAN_DAT_O and not _thoi_han_ok(th):
            _add(h, "D12", BLOCK, f"{pre}: thời hạn \"{th[:25]}\" sai dạng – ghi «Lâu dài», «50 năm» hoặc ngày dd/mm/yyyy", w)
        ng = t.get("nguon_goc", "")
        if ng and (len(ng) < 8 or not re.search(r"[^\W\d_]", ng)):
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
        try:
            date(int(m.group(5)), int(m.group(4)), int(m.group(3)))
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
    # Bắc Lũng: Số biên nhận do VBDLIS cấp lúc Lưu ở bước Tiếp nhận → Excel được để trống.
    # Ô Excel trống mà app đã lưu số VBDLIS cấp ở lần chạy trước (ui khôi phục trước khi kiểm) → giữ số đó.
    h.so_bien_nhan = P.build_bien_nhan(h.so_bien_nhan_raw) or h.so_bien_nhan
    if not h.so_bien_nhan:
        pass                              # giai đoạn Tiếp nhận sẽ lấy số và ghi lại
    elif not P.sbn_hop_le(h.so_bien_nhan):
        _add(h, "T04", BLOCK, f"TB {h.tb}: Số biên nhận \"{h.so_bien_nhan[:30]}\" sai định dạng – "
                              "ghi đủ 15 chữ số (vd 749812026001234) hoặc để trống")
    elif P.SBN_RE.match(h.so_bien_nhan):
        want = [f"{t['so_to']}.{t['so_thua']}" for t in h.thua if t.get("so_to") and t.get("so_thua")]  # R16: bỏ thửa chưa tách được tờ/thửa
        if h.thua and want and P.pairs_of_sbn(h.so_bien_nhan) != want:  # R16: bỏ qua khi want rỗng (mọi thửa đều D01)
            _add(h, "T05", BLOCK, f"TB {h.tb}: Số biên nhận không khớp danh sách thửa (số lượng/thứ tự tờ.thửa)")
    # Người nộp: trống → lấy chủ thứ nhất
    if h.nguoi_nop_raw:
        p, notes = P.parse_chu(h.nguoi_nop_raw)
        p["_notes"] = notes
        if not p.get("dia_chi"):
            p["dia_chi"] = h.dia_chi
        h.nguoi_nop = p
        n0 = len(h.issues)
        _check_person(h, p, "Người nộp")
        for i in h.issues[n0:]:          # thiếu họ tên / số giấy tờ đã có T09 bên dưới – tránh báo 2 lần
            if (i.code in ("C01", "C02", "C10") and "thiếu" in i.message) or \
                    (i.code in ("C02", "C07") and "không có số giấy tờ" in i.message):  # người nộp chỉ gõ họ tên
                h.issues.remove(i)
    elif h.chu:
        h.nguoi_nop = dict(h.chu[0])
    # Video Tiếp nhận: người nộp chỉ gõ họ tên (CCCD bỏ trống) → chỉ bắt buộc họ tên + địa chỉ
    for key, label in (("ho_ten", "họ tên"), ("dia_chi", "địa chỉ")):
        if not h.nguoi_nop.get(key):  # R20: bỏ điều kiện h.chu để T09 cũng bắt khi không có chủ
            _add(h, "T09", BLOCK, f"TB {h.tb}: thiếu {label} người nộp")


def _ds_ten(paths: list[str], toi_da: int = 3) -> str:
    names = [os.path.basename(p) or p for p in paths]
    return ", ".join(names[:toi_da]) + (" …" if len(names) > toi_da else "")


def _check_files(h: HoSo) -> None:
    # Lưu kho (từ v44): Đơn đăng ký + Thông báo (gộp mọi thửa «KH ….TBXN.pdf» kiểu 03/12, hoặc từng thửa TBT, hoặc
    # TBXN), bản ký số; Giấy tờ không đẩy → mặc định không kiểm file Giấy tờ (KIEM_FILE_GIAY_TO – giữ code P10 và
    # phần Giấy tờ của P07/P09/P02/P03). File tên «KH …» kiểm theo bộ thửa ở _check_kh.
    chon = P.chon_file(h.files, h.thua)
    kh = chon["kh"]
    khf = {p for r in kh.values() for p in r["files"]}
    for label in chon["thieu"]:
        _add(h, "P01", BLOCK, f"TB {h.tb}: thiếu file {label}", "File hồ sơ")
    if KIEM_FILE_GIAY_TO and not chon["gt"]:
        _add(h, "P10", WARN, f"TB {h.tb}: không có file Giấy tờ (GIAY TO…pdf) – Hoàn tất chỉ tải Đơn đăng ký "
                             "và Thông báo thửa", "File hồ sơ")
    kinds = (("DDK", "Đơn đăng ký"), ("GT", "Giấy tờ")) if KIEM_FILE_GIAY_TO else (("DDK", "Đơn đăng ký"),)
    for kind, label in kinds:
        if kind == "DDK" and kh["DDK"]["chosen"]:
            continue                                        # đã dùng «KH ….DDK.pdf» → file thừa báo ở _check_kh
        n = sum(1 for f in h.files if f["kind"] == kind and f.get("signed") and f["path"] not in khf)
        if n > 1:
            _add(h, "P07", WARN, f"TB {h.tb}: có {n} file {label} đã ký – app lấy file đầu, kiểm lại", "File hồ sơ")
    for kind, label in kinds:
        cu = [f for f in h.files if f["kind"] == kind and f["path"] not in khf]   # tên «KH …» không ghi «_signed»
        if kind == "DDK" and kh["DDK"]["chosen"]:
            cu = []
        if cu and not any(f.get("signed") for f in cu):
            _add(h, "P09", WARN, f"TB {h.tb}: file {label} chưa phải bản ký số (_signed) – kiểm lại", "File hồ sơ")
    pairs = [P.key_thua(t.get("so_to"), t.get("so_thua")) for t in h.thua]
    want = P.pairs_of_sbn(h.so_bien_nhan)
    tbt_bo = []                                             # TBT không dùng vì đã có Thông báo gộp mọi thửa
    for f in h.files:
        if f.get("kind") == "TBT":
            if P.key_thua(f.get("to"), f.get("thua")) not in pairs:
                _add(h, "P04", WARN, f"TB {h.tb}: file {os.path.basename(f['path'])} là thông báo thửa "
                                     f"{f.get('to')}_{f.get('thua')} – không thuộc TB này, sẽ bỏ qua", "File hồ sơ")
            elif kh["TBXN"]["chosen"]:
                tbt_bo.append(f["path"])
        if f.get("kind") in ("DDK", "GT", "TBT"):
            if f["kind"] == "GT" and not KIEM_FILE_GIAY_TO:
                continue                                    # Giấy tờ không đẩy lên Lưu kho → không chặn vì file này
            if len(f["path"]) >= 260:
                _add(h, "P03", BLOCK, f"TB {h.tb}: đường dẫn quá dài – chuyển thư mục lên nông hơn", "File hồ sơ")
            elif not os.path.isfile(f["path"]) or not f["path"].lower().endswith(".pdf"):
                _add(h, "P02", BLOCK, f"TB {h.tb}: không thấy file PDF {os.path.basename(f['path']) or f['path']}",
                     "File hồ sơ")
            elif f["kind"] != "TBT" and want and f["path"] not in khf:
                name = os.path.basename(f["path"])          # tên dạng cũ «KH ….tờ.thửa.DDK.pdf»
                got = P.pairs_of_sbn(name)
                if got and got != want:
                    _add(h, "P05", BLOCK, f"TB {h.tb}: số biên nhận trong tên file {name} khác số biên nhận "
                                          f"của TB ({h.so_bien_nhan}) – kẻo gắn nhầm hồ sơ", "File hồ sơ")
    if tbt_bo:
        _add(h, "P04", WARN, f"TB {h.tb}: {len(tbt_bo)} file Thông báo thửa ({_ds_ten(tbt_bo)}) không dùng – hồ sơ "
                             f"đã có Thông báo gộp mọi thửa {os.path.basename(kh['TBXN']['chosen'])}", "File hồ sơ")
    kx = kh["TBXN"]["chosen"]                               # TBXN khác đã báo ở P07 (_check_kh) → không P04 trùng
    ky = any(f.get("signed") for f in h.files if f.get("path") == kx)
    p07 = {f["path"] for f in h.files if kx and f.get("kind") == "TBXN" and (f.get("signed") or not ky)}
    for f in [f for f in h.files if f.get("kind") not in ("DDK", "GT", "TBT")]:
        path = f["path"]
        if len(path) >= 260:
            _add(h, "P03", BLOCK, f"TB {h.tb}: đường dẫn quá dài – chuyển thư mục lên nông hơn", "File hồ sơ")
        elif not os.path.isfile(path) or not path.lower().endswith(".pdf"):
            _add(h, "P02", BLOCK, f"TB {h.tb}: không thấy file PDF {os.path.basename(path) or path}", "File hồ sơ")
        elif path not in khf:
            name = os.path.basename(path)
            got = P.pairs_of_sbn(name)
            if got and want and got != want:
                _add(h, "P05", BLOCK, f"TB {h.tb}: số biên nhận trong tên file {name} khác số biên nhận của TB "
                                      f"({h.so_bien_nhan}) – kẻo gắn nhầm hồ sơ", "File hồ sơ")
            elif pairs and not any(pr in name for pr in pairs) and h.tb not in name and path not in p07:
                _add(h, "P04", WARN, f"TB {h.tb}: tên file {name} không giống bộ thửa của TB, kiểm lại", "File hồ sơ")
    _check_kh(h, chon)


def _check_kh(h: HoSo, chon: dict) -> None:
    """File tên kiểu 03/12/2026 «KH 2959.07498.<tờ>.<thửa>[-<tờ>.<thửa>…].DDK/.TBXN.pdf» (parsing._kh_chon)."""
    co = [P.key_thua(t.get("so_to"), t.get("so_thua")) for t in h.thua]
    sai_ma = []
    for kind, label in (("DDK", "Đơn đăng ký"), ("TBXN", "Thông báo xác nhận")):
        r = chon["kh"][kind]
        for p in r["invalid"]:
            ngoai = [x for x in P.kh_info(p)["pairs"] if x not in co]
            _add(h, "P05", BLOCK, f"TB {h.tb}: file {os.path.basename(p)} ghi thửa {P._ds_thua(ngoai)} – không có "
                                  f"trong hồ sơ (hồ sơ có {P._ds_thua(co)}) – kẻo gắn nhầm hồ sơ", "File hồ sơ")
        if r["chosen"]:
            ky = any(f.get("signed") for f in h.files if f.get("path") == r["chosen"])
            khac = [f["path"] for f in h.files if f.get("kind") == kind and f["path"] not in r["group"]
                    and f["path"] not in r["invalid"] and (f.get("signed") or not ky)]
            if khac:
                _add(h, "P07", WARN, f"TB {h.tb}: ngoài {os.path.basename(r['chosen'])} còn {len(khac)} file {label} "
                                     f"khác ({_ds_ten(khac)}) – app chỉ đẩy {os.path.basename(r['chosen'])}, kiểm lại",
                     "File hồ sơ")
        elif r["label"] and r["label"] not in chon["thieu"]:
            if kind == "DDK":
                thay = os.path.basename(chon["ddk"])
            else:                               # có TBT khớp thửa thì đẩy TBT (engine.ordered_scan_files), không thì TBXN
                thay = "Thông báo từng thửa (TBT)" if chon["tb"] else os.path.basename(chon["tbxn"])
            _add(h, "P07", WARN, f"TB {h.tb}: thiếu file {r['label']} – app dùng {thay} thay thế, kiểm lại",
                 "File hồ sơ")
        for p in r["files"]:
            ki = P.kh_info(p)
            if len(ki["name"]) > P.TEN_FILE_MAX:
                _add(h, "P12", WARN, f"TB {h.tb}: tên file {ki['name'][:40]}… dài {len(ki['name'])} ký tự "
                                     f"(quá {P.TEN_FILE_MAX}, tính cả «.pdf») – chia thành các bản tách giống hệt "
                                     "nhau, mỗi bản một đoạn thửa", "File hồ sơ")
            if ki["ma_xa"] != P.MA_DINH_DANH.rsplit(".", 1)[-1] and p not in sai_ma:
                sai_ma.append(p)
    if sai_ma:
        _add(h, "P13", WARN, f"TB {h.tb}: {len(sai_ma)} file có số định danh khác {P.MA_DINH_DANH} "
                             f"({_ds_ten(sai_ma)}) – kiểm lại tên file", "File hồ sơ")


def validate(ds: Dataset, stage_c: bool = False, stage_a: bool = False, da_tiep_nhan=()) -> Dataset:
    """Chạy toàn bộ kiểm tra lên Dataset (giữ nguyên issue T01/T02 đã có lúc đọc).

    stage_a: có chạy Tiếp nhận → TB chưa có Số biên nhận phải có file gắn ở Tiếp nhận (TB thửa đầu hoặc Đơn)
             – luật P11 cũ, chỉ khi KIEM_FILE_TIEP_NHAN (v44: Tiếp nhận không đính kèm file, như Việt Yên).
    da_tiep_nhan: TB đã xong Tiếp nhận theo tiến độ app (kể cả đánh dấu tay) – lượt này không Tiếp nhận lại.
    """
    da_tiep_nhan = set(da_tiep_nhan or ())
    for h in ds.hoso:
        h.issues = [i for i in h.issues if i.code in ("T01", "T02", "P06", "P14")]  # P06/P14: scan_dir.attach
        _check_chu(h)
        _check_thua(h)
        _check_tb(h)
        if stage_c:
            _check_files(h)
        if (KIEM_FILE_TIEP_NHAN and stage_a and h.tb not in da_tiep_nhan and not h.so_bien_nhan
                and not P.chon_file(h.files, h.thua)["tiep_nhan"]):
            _add(h, "P11", BLOCK, f"TB {h.tb}: thiếu file gắn ở Tiếp nhận (TBT <tờ>_<thửa>.pdf hoặc DDK.pdf) – "
                                  "gán thư mục TB trước khi chạy Tiếp nhận. Nếu TB ĐÃ tiếp nhận trên VBDLIS: "
                                  "đặt Trạng thái ○ Đã tiếp nhận / ◐ Đã chuyển LĐ ở ô «Hồ sơ đang chọn», hoặc Dò số "
                                  "biên nhận", "File hồ sơ")
    # Kiểm chéo giữa các TB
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
    """TB có lỗi dữ liệu luôn bị bỏ qua (không nhập), các TB đủ dữ liệu vẫn chạy.

    Chỉ chặn cả lượt khi lỗi ở cấp FILE (thiếu cột, file hỏng…) hoặc không còn TB nào đủ dữ liệu.
    Tham số only_valid giữ cho tương thích, không còn tác dụng.
    """
    if any(i.level == BLOCK for i in ds.file_issues):
        return False, "File có lỗi cứng cấp file – sửa file rồi Nạp lại"
    if not ds.hoso:
        return False, "File không có TB nào"
    if all(h.blocked for h in ds.hoso):
        return False, f"Cả {len(ds.hoso)} TB đều sai/thiếu dữ liệu – sửa file Excel rồi Nạp lại"
    return True, ""
