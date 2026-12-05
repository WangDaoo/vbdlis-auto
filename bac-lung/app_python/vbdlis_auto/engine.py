"""Bộ chạy nhiều luồng: hàng đợi TB dùng chung, mỗi luồng = 1 Chrome / 1 phiên / 1 tab.

Luồng làm việc KHÔNG chạm vào widget tkinter: mọi thay đổi gửi qua `events` (queue.Queue),
giao diện đọc hàng đợi bằng after() trên luồng chính.

Sự kiện: ("tb", tb, snapshot) · ("worker", n, {...}) · ("log", mức, chữ) · ("done", None, tổng kết)
"""
from __future__ import annotations

import queue
import random
import threading
import time
from contextlib import contextmanager
from datetime import datetime

from . import catalog, config
from .journal import RunJournal, diagnostic_text
from .models import (ST_CHAYTHU, ST_CHO, ST_CHUA, ST_CHUYENLD, ST_DANG, ST_KIEMTAY, ST_LOI,
                     ST_TIEPNHAN, ST_XONG, WARN, Dataset, HoSo, Issue)

STAGE_STATUS = {"A": ST_TIEPNHAN, "B": ST_CHUYENLD, "C": ST_XONG}
STAGE_NAME = {"A": "Tiếp nhận", "B": "Nhập đơn", "C": "Hoàn tất"}
DONE_LEVEL = {ST_TIEPNHAN: 1, ST_CHUYENLD: 2, ST_XONG: 3}
STAGE_LEVEL = {"A": 1, "B": 2, "C": 3}
PAGE_BATCH_SIZE = 4
# Giai đoạn C (Quy trình 5 tác vụ): bước ⚠ → mã tác vụ; ô «Đã xử lý» đã tích thì bỏ qua bước đó (precheck).
# Từ v44 (nghiệp vụ Việt Yên) plan C chỉ còn Pháp lý / Lưu kho / Kết ISO; «Lưu lại Nhập đơn» và «Giấy tờ đính kèm»
# không dùng nữa (Chuyển tiếp tích bù ô «Đã xử lý») – giữ lại trong bảng cho chạy ở màn hình đang mở / tương thích.
QT_CODE_C = {"⚠ Lưu lại Nhập đơn": "NhapDangKy", "⚠ Cập nhật dữ liệu pháp lý": "CapNhatDuLieuPhapLy",
             "⚠ Giấy tờ đính kèm": "GiayToDinhKem", "⚠ Lưu kho hồ sơ quét": "LuuKhoHoSoQuet", "⚠ Kết ISO": "KetISO"}
REQUEUE_CODES = {"S-DANGXUAT", "K-CRASH"}
# TB thiếu file / chưa tới lượt: tạm hoãn nhưng không tính vào cầu dao 5 TB lỗi liền (W-5TB-LIEN)
NO_BREAKER = {"W-THIEUFILE", "W-KHONGTHAYHS"}
# Chạy lẻ ở màn hình đang mở (như tiện ích): Quy trình xử lý → giai đoạn; cửa sổ tác vụ đang mở → chỉ làm tác vụ đó
C5_CODES = frozenset(QT_CODE_C.values())
# ds = danh sách, app tự bấm Xử lý hồ sơ; tra = Quy trình còn Kết ISO + Trả hồ sơ (sau Thực thi → Trả kết quả)
VARIANT_STAGE = {"tn": "A", "cv": "B", "kq": "C", "ds": "C", "tra": "C"}
VARIANT_NAME = {"tn": "Tiếp nhận hồ sơ", "cv": "Chuyên viên – 2 tác vụ (Nhập đơn)",
                "kq": "Chuyên viên – 5 tác vụ (Hoàn tất)", "tra": "Trả hồ sơ",
                "ds": "Danh sách Xử lý công việc – app bấm «Xử lý hồ sơ» rồi làm 5 tác vụ", "la": "Quy trình lạ", "": "(không có)"}
WIN_NAME = {"NhapDangKy": "Nhập đơn đăng ký", "GiayToDinhKem": "Giấy tờ đính kèm",
            "CapNhatDuLieuPhapLy": "Cập nhật dữ liệu pháp lý", "LuuKhoHoSoQuet": "Lưu kho hồ sơ quét",
            "KetISO": "Kết ISO", "TraHoSo": "Trả hồ sơ", "khac": "cửa sổ app không nhận ra", "": ""}


class StepError(Exception):
    # safe=True: lỗi sau khi đã bấm nhưng trang KHÔNG lưu gì (vd. Giấy tờ đính kèm báo tập tin chưa ký số, app đã đóng cửa sổ)
    # → không khoá TB (M-), gỡ dấu «đã bấm» để lượt sau làm lại bước này
    def __init__(self, code: str, detail: str = "", safe: bool = False, operation: str = ""):
        detail = diagnostic_text(detail)
        super().__init__(f"{code} {detail}".strip())
        self.code, self.detail, self.safe = code, detail, safe
        self.operation = operation


STEP_DA_CO_SBN = "Đã có Số biên nhận – bỏ qua Tiếp nhận"
STEP_MO_LAI_HS = "Mở lại hồ sơ đã lưu"
STEP_HERE = "Kiểm hồ sơ đang mở trên màn hình"
STEP_DOICHIEU = "Đối chiếu chủ sử dụng, số thửa (Nhập đăng ký – chỉ xem)"
STEP_SO_THU_TU = "⚠ Lấy Số thứ tự hồ sơ"
STEP_THUCTHI_KQ = "⚠ Thực thi → Trả kết quả"
STEP_MO_LAI_TRA = "Mở lại hồ sơ – Trả hồ sơ"
STEP_TRA = "⚠ Trả hồ sơ"
# Lưu kho hồ sơ quét: «Tên giấy tờ» = «Mô tả» của từng dòng (Thông báo thửa: «TBT <tờ>_<thửa>»; file tên
# «KH 2959.07498.<tờ>.<thửa>….DDK/.TBXN.pdf»: tên file bỏ «.pdf» – xem scan_docs)
TEN_DON = "Đơn đăng ký"
TEN_TBXN = "Thông báo xác nhận kết quả đăng ký"    # TBXN dự phòng: 1 thông báo cho cả hồ sơ (như Việt Yên)


def qt_variant(codes) -> str:
    """Loại cửa sổ Quy trình xử lý theo các mã tác vụ (như qtVariant của tiện ích)."""
    c = {str(x) for x in codes if x}
    if not c:
        return ""
    if c == C5_CODES:
        return "kq"
    if c == {"NhapDangKy", "GiayToDinhKem"}:
        return "cv"
    if "TiepNhan" in c:
        return "tn"
    if "TraHoSo" in c:
        return "tra"
    return "la"


def read_screen(sc: dict) -> dict:
    """Kết quả SCR_detect → {variant, stage, win, sbn, maDon, row, tasks, problem}. problem ≠ "" = không chạy được."""
    from . import parsing as P
    sc = sc or {}
    qt = sc.get("qt") or {}
    tasks = list(qt.get("tasks") or [])
    variant = qt_variant(t.get("code") for t in tasks)
    win = str(sc.get("win") or "")
    row = sc.get("row") or {}
    sbn = P.norm(row.get("soBN", "")) if sc.get("selCount") == 1 and row else ""
    if not sbn and not sc.get("rowCount"):
        sbn = P.norm(sc.get("pageSBN") or "")       # trang Cập nhật hồ sơ (sau Lưu Tiếp nhận), không có danh sách
    if not sc.get("qt") and not win and sc.get("selCount") == 1 and sbn:
        variant = "ds"                              # chỉ chọn dòng ở danh sách → app tự bấm Xử lý hồ sơ (5 tác vụ)
    out = {"variant": variant, "stage": VARIANT_STAGE.get(variant, ""), "win": win, "sbn": sbn,
           "maDon": str(sc.get("maDon") or ""), "row": row, "tasks": tasks, "problem": ""}
    jc = sc.get("jc") or {}
    if jc:
        why = (f"Trang đang hiện hộp «{jc.get('title', '')} – {str(jc.get('text', ''))[:120]}» – "
               "trả lời / đóng hộp đó rồi bấm lại")
    elif variant == "ds":
        why = ""
    elif not sc.get("qt"):
        why = ("Chưa mở cửa sổ Quy trình xử lý – trong danh sách Xử lý công việc chọn hồ sơ, bấm Xử lý hồ sơ "
               "(có thể mở thêm 1 tác vụ) rồi bấm lại")
    elif not qt.get("settled"):
        why = "Cửa sổ Quy trình xử lý đang tải – chờ xong rồi bấm lại"
    elif not out["stage"]:
        codes = ", ".join(str(t.get("code", "")) for t in tasks) or "trống"
        why = (f"Quy trình xử lý có tác vụ app không làm ({codes}) – app làm Tiếp nhận, "
               "Nhập đơn (2 tác vụ), Hoàn tất (5 tác vụ), Trả hồ sơ")
    elif win == "khac":
        why = "Đang mở 1 cửa sổ app không nhận ra – đóng nó (để lại Quy trình xử lý) rồi bấm lại"
    elif not sbn:
        why = (f"Không thấy đúng 1 dòng hồ sơ đang chọn (đang chọn {sc.get('selCount', 0)}) – mở Quy trình từ "
               "danh sách Xử lý công việc để app biết hồ sơ nào")
    else:
        why = ""
    out["problem"] = why
    return out


def here_plan(h: HoSo, stage: str, win: str = "", ticked=(), variant: str = "") -> list[tuple[str, str | None]]:
    """Các bước khi chạy ở màn hình đang mở. Có cửa sổ tác vụ → chỉ làm tác vụ đó (không chuyển bước);
    chỉ có Quy trình xử lý → làm hết giai đoạn (bỏ bước tìm hồ sơ). Không làm được → ValueError(lý do).
    ticked = mã tác vụ đã tích «Đã xử lý» trên Quy trình: Nhập đăng ký đã tích → không nhập lại (trùng chủ/thửa).
    variant = loại Quy trình (read_screen): «tra» (còn Kết ISO + Trả hồ sơ) → chỉ bước «⚠ Trả hồ sơ»."""
    first = [(STEP_HERE, None)]
    ticked = set(ticked or ())
    wname = WIN_NAME.get(win, win)
    if stage == "C" and variant == "tra":
        if win in ("", "TraHoSo"):
            return first + [(STEP_TRA, "M-TRAHOSO")]
        raise ValueError(f"Quy trình đang ở bước Trả hồ sơ – app chỉ làm «Trả hồ sơ»; đóng cửa sổ «{wname}» "
                         "(để lại Quy trình xử lý) rồi bấm lại")
    if stage == "C":
        full = plan_steps(h, "C")
        if win:
            st = [(x, m) for x, m in full if QT_CODE_C.get(x) == win]
            if not st:
                raise ValueError(f"Cửa sổ «{wname}» không thuộc tác vụ app làm (Cập nhật dữ liệu pháp lý, Lưu kho hồ sơ "
                                 "quét, Kết ISO) – đóng nó (để lại Quy trình xử lý) rồi bấm lại")
            return first + st
        return first + [(STEP_DOICHIEU, None)] + full[1:]
    if stage == "B":
        full = plan_steps(h, "B")
        if "NhapDangKy" in ticked:
            if win:
                raise ValueError("Nhập đăng ký đã tích «Đã xử lý» – app không nhập lại (tránh trùng chủ / thửa). "
                                 "Đóng cửa sổ tác vụ (để lại Quy trình xử lý) nếu chỉ cần chuyển Lãnh đạo")
            return first + [(x, m) for x, m in full if x.startswith(("Chuyển tiếp", "⚠ Thực thi"))]
        if win == "NhapDangKy":
            i = next(k for k, (x, _) in enumerate(full) if x.startswith("Mở Nhập đơn"))
            j = next(k for k, (x, _) in enumerate(full) if x.startswith("⚠ Lưu đơn"))
            return first + full[i:j + 1]
        if win:
            raise ValueError(f"App chưa làm tác vụ «{wname}» ở bước 2 tác vụ – đóng cửa sổ đó (để lại Quy trình "
                             "xử lý: app nhập đơn rồi chuyển Lãnh đạo) hoặc mở Nhập đơn đăng ký")
        return first + full[1:]
    if stage == "A":
        if win:
            raise ValueError(f"Tiếp nhận không có tác vụ «{wname}» – đóng cửa sổ đó rồi bấm lại")
        if not h.so_bien_nhan:
            raise ValueError("Tiếp nhận: chưa biết số biên nhận của hồ sơ đang mở")
        return first + plan_steps(h, "A", sau_luu=True)[1:]
    raise ValueError("Quy trình đang mở không phải bước app làm được")


def plan_steps(h: HoSo, stage: str, sau_luu: bool = False,
               sau_thuc_thi: bool = False) -> list[tuple[str, str | None]]:
    """Các bước của 1 giai đoạn – nghiệp vụ Việt Yên trên trang Xã Bắc Lũng (từ v44; khác Việt Yên ở Lưu kho:
    1 dòng Đơn đăng ký + N dòng Thông báo, mỗi thửa 1 dòng).

    Phần tử 2 = mã khóa M- nếu là nút ⚠ không hoàn tác được (chạy thử dừng trước bước đó).
    A – Tiếp nhận: Phường/Xã + Quy trình → thêm thửa đầu (kiểm thửa, địa chỉ tài sản) → người nộp → Lưu (VBDLIS tự
        cấp Số biên nhận) → Xử lý hồ sơ (tích «Đã xử lý» Tiếp nhận) → Chuyển tiếp «2. Chuyên viên».
        Không đính kèm giấy tờ nữa (bước «Đính kèm giấy tờ» cũ không dùng từ v44 – giữ code).
    B – Nhập đơn (tiện ích 1.22.3): tìm theo Số biên nhận → Nhập đăng ký (kiểm Mã đơn, «…» lấy Số thứ tự hồ sơ,
        thông tin đơn, mọi chủ «Thêm → Cá nhân», mọi thửa) → Lưu → Hoàn tất → tích 2 ô «Đã xử lý» → Chuyển tiếp
        «3. Lãnh đạo».
    C – Hoàn tất & Trả hồ sơ: Cập nhật dữ liệu pháp lý → Lưu kho hồ sơ quét (Đơn + Thông báo từng thửa) → Kết ISO
        → Chuyển tiếp «5. Trả kết quả» (tích bù các ô «Đã xử lý» còn thiếu) → mở lại hồ sơ → Trả hồ sơ.

    sau_luu: lần trước app đã Lưu hồ sơ (VBDLIS đã cấp Số biên nhận) nhưng Tiếp nhận chưa xong → chỉ còn mở lại
    hồ sơ, Chuyển tiếp, Thực thi (không Lưu lần nữa, cũng không nhảy sang Nhập đơn khi hồ sơ còn ở Tiếp nhận).
    sau_thuc_thi: lần trước đã xác nhận «⚠ Thực thi → Trả kết quả» mà chưa Trả hồ sơ → chỉ còn mở lại + Trả hồ sơ.
    """
    thua = [f"{t.get('so_to')}.{t.get('so_thua')}" for t in h.thua]
    if stage == "A":
        if h.so_bien_nhan and sau_luu:
            return [(STEP_MO_LAI_HS, None), ("Chuyển tiếp → Chuyên viên", None),
                    ("⚠ Thực thi → Chuyên viên", "M-THUCTHI")]
        if h.so_bien_nhan:
            return [(STEP_DA_CO_SBN, None)]
        return ([("Mở Tiếp nhận hồ sơ", None), ("Điền Phường/Xã, Quy trình", None)]
                + [(f"Thêm thửa {p}", None) for p in thua[:1]]
                + [("Điền người nộp", None), ("⚠ Lưu hồ sơ", "M-LUUHOSO"), ("Mở Xử lý hồ sơ", None),
                   ("Chuyển tiếp → Chuyên viên", None), ("⚠ Thực thi → Chuyên viên", "M-THUCTHI")])
    if stage == "B":
        return ([("Tìm hồ sơ", None), ("Mở Nhập đơn đăng ký – kiểm Mã đơn", None),
                 (STEP_SO_THU_TU, "M-SOTHUTU"), ("Thông tin đơn", None)]
                + [(f"Chủ {i}", None) for i in range(1, len(h.chu) + 1)]
                + [(f"Thửa {p}", None) for p in thua]
                + [("Đối chiếu", None), ("⚠ Lưu đơn – Hoàn tất", "M-LUUHOSO"),
                   ("Chuyển tiếp → Lãnh đạo", None), ("⚠ Thực thi → Lãnh đạo", "M-THUCTHI")])
    if stage == "C":
        tra = [(STEP_MO_LAI_TRA, None), (STEP_TRA, "M-TRAHOSO")]
        if sau_thuc_thi:
            return tra
        return [("Tìm hồ sơ thụ lý", None), ("⚠ Cập nhật dữ liệu pháp lý", "M-PHAPLY"),
                ("⚠ Lưu kho hồ sơ quét", "M-LUUKHO"), ("⚠ Kết ISO", "M-KETISO"),
                ("Chuyển tiếp → Trả kết quả", None), (STEP_THUCTHI_KQ, "M-THUCTHI")] + tra
    return []


def ordered_scan_files(h: HoSo) -> list[dict]:
    """File của TB theo thứ tự đẩy lên Lưu kho hồ sơ quét (từ v44): Đơn đăng ký rồi Thông báo từng thửa (TBT, theo
    thứ tự thửa); có «KH ….TBXN.pdf» gộp mọi thửa (kiểu 03/12/2026) hoặc không có TBT nào khớp thửa mà có TBXN → TBXN
    (1 thông báo cả hồ sơ, như Việt Yên; nhóm bản tách giống hệt nhau chỉ đẩy 1 bản).
    Mỗi chỗ lấy 1 file (ưu tiên bản ký số – theo parsing.chon_file). KHÔNG bao giờ đẩy Giấy tờ (GT) hay file khác."""
    from . import parsing as P
    pick = P.chon_file(h.files, h.thua)
    tbs = [pick["tb"][k] for k in (f"{t.get('so_to')}.{t.get('so_thua')}" for t in h.thua) if k in pick["tb"]]
    want = [pick["ddk"]] + (tbs or [pick.get("tbxn", "")])
    out, seen = [], set()
    for path in want:
        if not path or path in seen:
            continue
        f = next((x for x in h.files if x.get("path") == path), None)
        if f is not None:
            out.append(f)
            seen.add(path)
    return out


def _so(x) -> str:
    """«018» → «18» (số tờ / số thửa không số 0 đầu); không phải số thì giữ nguyên (bỏ khoảng trắng)."""
    s = str(x if x is not None else "").strip()
    return str(int(s)) if s.isdigit() else s


def scan_docs(h: HoSo, s) -> list[dict]:
    """Các dòng Lưu kho hồ sơ quét theo đúng thứ tự ordered_scan_files: [{path, kind, ten, moTa, loai}].
    Đơn đăng ký → «Đơn đăng ký»; Thông báo thửa → «TBT <tờ>_<thửa>»; TBXN dự phòng → «Thông báo xác nhận kết quả
    đăng ký». File tên kiểu 03/12/2026 «KH 2959.07498.<tờ>.<thửa>[-…].DDK/.TBXN.pdf» → tên file bỏ «.pdf» (đặt theo
    tờ/thửa; bản tách thì là tên của bản được đẩy). Tên giấy tờ = Mô tả (JS phân biệt các dòng bằng Tên giấy tờ)."""
    from . import parsing as P
    loai_don = str(getattr(s, "loai_hsq_don", "") or TEN_DON)
    loai_tb = str(getattr(s, "loai_hsq_thong_bao", "") or TEN_TBXN)
    out = []
    for f in ordered_scan_files(h):
        kind = f.get("kind")
        ki = P.kh_info(f.get("path", "")) if kind in ("DDK", "TBXN") else None
        if ki and ki["kind"] == kind:
            ten, loai = ki["stem"], (loai_don if kind == "DDK" else loai_tb)
        elif kind == "DDK":
            ten, loai = TEN_DON, loai_don
        elif kind == "TBT":
            ten, loai = f"TBT {_so(f.get('to'))}_{_so(f.get('thua'))}", loai_tb
        elif kind == "TBXN":
            ten, loai = TEN_TBXN, loai_tb
        else:
            continue
        out.append({"path": f.get("path", ""), "kind": kind, "ten": ten, "moTa": ten, "loai": loai})
    return out


# ------------------------------------------------------------------ runners

class DemoRunner:
    """Mô phỏng: không mở trang nào, chỉ ngủ và tung lỗi giả theo bảng lỗi thật."""
    FAULTS = [  # (mã, giai đoạn, tiền tố tên bước)
        ("W-THUA-TONTAI", "A", "Thêm thửa"),
        ("K-TIMEOUT", "A", "Điền người nộp"),
        ("M-LUUHOSO", "A", "⚠ Lưu hồ sơ"),
        ("W-CHONNGUOI", "A", "Chuyển tiếp"),
        ("W-MADON", "B", "Mở Nhập đơn"),
        ("W-GTTT-TONTAI", "B", "Chủ"),
        ("W-TONTAI-MOITHUA", "B", "Thửa"),
        ("W-DOICHIEU", "B", "Đối chiếu"),
        ("M-PHAPLY", "C", "⚠ Cập nhật dữ liệu pháp lý"),
        ("K-TIMEOUT", "C", "⚠ Lưu kho"),
        ("W-KETISO-LK3", "C", "⚠ Kết ISO"),
        ("M-TRAHOSO", "C", "⚠ Trả hồ sơ"),
    ]

    def __init__(self, n: int, settings, run_seed: int = 0):
        self.n, self.s, self.seed = n, settings, run_seed
        self.fault = None

    def open(self) -> str:
        time.sleep(0.2 * self.s.demo_toc_do)
        return "bgi.demo_vy"

    def begin_tb(self, h: HoSo) -> None:
        r = random.Random(f"{self.seed}:{h.tb}")
        self.fault = None
        if r.random() * 100 < self.s.demo_loi_pct:
            cands = [f for f in self.FAULTS if f[1] in self.s.stages]
            if cands:
                self.fault = r.choice(cands)

    def has_captcha(self) -> bool:
        return False

    def try_solve_captcha(self) -> bool:
        return False

    def show_for_captcha(self) -> None:
        pass

    def after_captcha(self) -> dict | None:
        return None

    def do(self, h: HoSo, stage: str, step: str, attempt: int) -> dict | None:
        time.sleep(random.uniform(0.15, 0.5) * self.s.demo_toc_do)
        f = self.fault
        if stage == "A" and step.startswith("⚠ Lưu hồ sơ") and not (f and f[1] == "A" and step.startswith(f[2])):
            digits = "".join(c for c in h.tb if c.isdigit()) or "0"
            return {"so_bien_nhan": f"749812026{int(digits) % 1000000:06d}"}   # VBDLIS tự cấp – giả lập
        if stage == "C" and step == "⚠ Kết ISO" and not getattr(self.s, "tu_ket_iso", True):
            raise StepError("W-KETISO-TAY", f"(mô phỏng) {step}", safe=True)   # dừng TRƯỚC khi bấm – không khoá
        if f and f[1] == stage and step.startswith(f[2]):
            if f[0] == "K-TIMEOUT" and attempt > 0:
                return  # lần thử lại thành công
            if f[0] not in ("K-TIMEOUT",):
                self.fault = None if catalog.action_of(f[0]) in ("warn", "skip_thua") else f
            # lỗi thử lại / cảnh báo ở bước ⚠ (vd. K-TIMEOUT ở Lưu kho) xảy ra TRƯỚC khi bấm → không khoá M
            safe = f[0][:2] == "K-" or catalog.action_of(f[0]) in ("warn", "skip_thua")
            raise StepError(f[0], f"(mô phỏng) {step}", safe=safe)

    def screenshot(self, path: str) -> str:
        return ""

    def close(self) -> None:
        pass


class RealRunner:
    """Gắn vào Chrome đã đăng nhập của luồng. Các bước VBDLIS chưa port → K-CHUAPORT."""
    # Nhập đơn xong → hồ sơ nằm ở Lãnh đạo tới khi ký: cùng lượt chạy không làm tiếp 5 tác vụ (lượt sau làm)
    CHO_LD = True

    def __init__(self, n: int, settings, run_seed: int = 0):
        from .chrome import Session
        self.n, self.s = n, settings
        self.sess = Session(n, settings)
        self.ghi = None                  # ghi_mau.Recorder khi bật «Ghi mẫu cho web giả lập» (Engine gắn vào)

    def open(self) -> str:
        try:
            self.sess.attach()
            ok, msg = self.sess.check_login()
        except StepError:
            raise
        except Exception as e:  # chromedriver / Chrome không chạy
            reason = str(e).partition("Stacktrace:")[0].strip()
            raise StepError("K-CRASH", f"Không gắn được vào Chrome luồng {self.n}: {type(e).__name__} · {reason}") from e
        if not ok:
            raise StepError(msg.split(" ", 1)[0], msg)
        if self.s.hide_chrome:
            self.sess.hide()
        if getattr(self.sess, "nhe_msg", ""):
            msg = f"{msg} · {self.sess.nhe_msg}"
        return msg

    def begin_tb(self, h: HoSo) -> None:
        ok, msg = self.sess.check_login()
        if not ok:
            raise StepError(msg.split(" ", 1)[0], msg)

    def has_captcha(self) -> bool:
        return self.sess.has_captcha()

    def show_for_captcha(self) -> None:
        self.sess.bring_to_front()

    def try_solve_captcha(self) -> bool:
        """AI kéo slider. True nếu CAPTCHA biến mất. Thiếu solver / kéo lệch → False (người dùng giải tay)."""
        fn = getattr(self.sess, "solve_captcha", None)
        if not callable(fn):
            return False
        rec = getattr(self, "ghi", None)
        got = []
        if rec is not None:
            self._ghi_chup("CAPTCHA", "hien")
            try:
                def _cb(png, info, _rec=rec):
                    got.append(1)
                    _rec.captcha(png, info)
                self.sess.on_captcha = _cb
            except Exception:
                rec = None
        try:
            return bool(fn())
        except Exception:
            return False
        finally:
            if rec is not None:
                try:
                    self.sess.on_captcha = None
                    if not got:          # AI không chạy (thiếu gói / không thấy slider) → vẫn giữ ảnh để thử sau
                        rec.captcha(self.sess.captcha_png(), {"ket_qua": "chua-giai"})
                except Exception:
                    rec.errors += 1

    def after_captcha(self) -> dict | None:
        """Sau khi người dùng giải CAPTCHA: JS CAP_after chờ captcha tắt hẳn, đóng hộp chỉ báo
        «… thành công» còn mở (vd. trang tự tải / lưu xong sau captcha) và cho biết trang đang ở đâu → engine ghi
        nhật ký rồi làm tiếp đúng bước đang dở. Không bấm nút nào khác; hộp hỏi / báo lỗi để nguyên cho bước sau."""
        sess = getattr(self, "sess", None)
        if sess is None or getattr(sess, "driver", None) is None:
            return None
        return self._js("CAP_after", {}, timeout=90)

    def upload_scan_files(self, h: HoSo, upload_fn, wait_captcha=None) -> list[str]:
        """Đẩy lần lượt từng file theo ordered_scan_files (Đơn đăng ký, Giấy tờ, Thông báo từng thửa, TBXN).
        Nếu phát hiện CAPTCHA: engine thử AI kéo slider trước; không được thì đưa Chrome lên,
        báo «Vui lòng giải CAPTCHA» và chờ tới khi xác nhận CAPTCHA đã biến mất,
        rồi mới đẩy file tiếp theo."""
        uploaded: list[str] = []
        waiter = wait_captcha or getattr(self, "_wait_captcha", None)
        for f in ordered_scan_files(h):
            kind = f.get("kind") or "PDF"
            if self.has_captcha():
                if waiter is None:
                    raise StepError("S-CAPTCHA", f"trước khi đẩy {kind}")
                if not waiter(f"trước khi đẩy {kind}"):
                    return uploaded
            while True:
                try:
                    upload_fn(f)
                    uploaded.append(f["path"])
                    break
                except StepError as e:
                    if e.code == "S-CAPTCHA" and waiter is not None:
                        if not waiter(f"khi đẩy {kind}"):
                            return uploaded
                        continue
                    raise
        return uploaded

    # ---- chạy thật: gọi các bước của np_lib (thư viện của tiện ích Bắc Lũng) trong trang VBDLIS
    def _driver(self):
        d = getattr(self.sess, "driver", None)
        if d is None:
            raise StepError("K-CRASH", "chưa gắn Chrome")
        return d

    def _url(self, path: str) -> str:
        base = self.s.base_url if self.s.base_url.endswith("/") else self.s.base_url + "/"
        return base + path

    def _goto(self, path: str) -> None:
        d = self._driver()
        try:
            d.get(self._url(path))
        except Exception as e:
            raise StepError("K-TIMEOUT", f"mở {path}: {type(e).__name__}") from e

    def _js(self, step: str, args: dict | None = None, timeout: int = 300) -> dict:
        from . import np_lib
        d = self._driver()
        a = dict(args or {})
        a["__delay"] = int(getattr(self.s, "tre_thao_tac_ms", 1500) or 0)
        if getattr(self, "ghi", None) is not None:
            self.ghi.set_step(step)
        try:
            ver = None
            for _ in range(20):          # trang vừa chuyển → chờ có jQuery / document sẵn sàng
                try:
                    ver = d.execute_script("return document.readyState === 'complete' ? "
                                           "(window.__vbdBl ? window.__vbdBl.version : 0) : null")
                except Exception:
                    ver = None
                if ver is not None:
                    break
                time.sleep(0.5)
            if ver != np_lib.VERSION:
                d.execute_script(np_lib.JS)
            d.set_script_timeout(timeout)
            r = d.execute_async_script(
                "var cb = arguments[arguments.length - 1];"
                "const route = () => /^https?:$/.test(location.protocol) ? location.origin + location.pathname : location.protocol;"
                "const start = route();"
                "const finish = r => cb(Object.assign({}, r, {routes: [start, route()]}));"
                "window.__vbdBl.run(arguments[0], arguments[1]).then(finish, function (e) {"
                "  finish({ok: false, error: String((e && e.message) || e), log: []}); });", step, a)
        except StepError:
            raise
        except Exception as e:
            name = type(e).__name__
            reason = str(e).partition("Stacktrace:")[0].strip()
            self._ghi_chup(step, "K-TIMEOUT" if "Timeout" in name else "K-TRANG-LAI")
            raise StepError("K-TIMEOUT" if "Timeout" in name else "K-TRANG-LAI",
                            f"{name}: {reason}", operation=step) from e
        if not isinstance(r, dict):
            raise StepError("K-TRANG-LAI", f"{step}: trang không trả kết quả")
        if getattr(self, "ghi", None) is not None:
            self._ghi_chup(step, "ok" if r.get("ok") else self._code_of(str(r.get("error") or "")))
        self.last_log = list(r.get("log") or [])
        report = getattr(self, "report_page", None)
        if report:
            for route in r.get("routes", ()):
                if route and route != getattr(self, "_last_route", ""):
                    report(step, f"Trang thực tế: {route}")
                    self._last_route = route
            for line in self.last_log:
                report(step, str(line))
        if not r.get("ok"):
            err = str(r.get("error") or "lỗi không rõ")
            if err.startswith("CHUA_LUU:"):          # JS báo: trang không lưu gì, cửa sổ đã đóng → không khoá TB
                msg = err[len("CHUA_LUU:"):].strip()
                raise StepError(self._code_of(msg), msg, safe=True, operation=step)
            raise StepError(self._code_of(err), err, operation=step)
        return r.get("data") or {}

    def _ghi_chup(self, step: str, outcome: str) -> None:
        """Ghi mẫu: chụp trang sau bước (chỉ đọc DOM đang có, không gửi gì lên VBDLIS). Lỗi bỏ qua."""
        rec = getattr(self, "ghi", None)
        if rec is None:
            return
        try:
            rec.snapshot(getattr(self.sess, "driver", None), step, outcome)
        except Exception:
            rec.errors += 1

    @staticmethod
    def _code_of(err: str) -> str:
        if err.startswith("CAPTCHA:"):           # JS Lưu kho (v44) thấy CAPTCHA: cửa sổ để nguyên, engine chờ rồi làm tiếp
            return "S-CAPTCHA"
        e = err.lower()
        if err.startswith(("TRÙNG:", "TRÙNG_DLG")) or "đã được sử dụng" in e:
            return "W-SBN-DUNG"
        if "mã đơn" in e:
            return "W-MADON"
        if "tài khoản" in e or "chưa chọn người nhận" in e or "bước tiếp theo là" in e:
            return "W-CHONNGUOI"
        if "chưa được ký số" in e:
            return "W-KYSO"
        if "hết thời gian" in e or "quá " in e and "giây" in e:
            return "K-TIMEOUT"
        if "không tìm thấy" in e or "không thấy" in e:
            return "K-KHONGTHAY"
        if "trang đang hiện hộp" in e or "hộp lạ" in e or "hộp thoại không mong đợi" in e:
            return "W-HOPLA"
        return "W-TOAST-LOI"

    def _need_sbn(self, h: HoSo) -> str:
        if not h.so_bien_nhan:
            # chưa bấm gì trên VBDLIS → an toàn (không khoá M kể cả khi gặp ở bước ⚠); engine bỏ qua TB
            raise StepError("W-SBN-THIEU", "chưa có Số biên nhận (chạy Tiếp nhận trước hoặc ghi vào Excel)", safe=True)
        return h.so_bien_nhan

    @staticmethod
    def _b64(path: str) -> dict:
        import base64
        import os
        if not path or not os.path.isfile(path):
            raise StepError("W-THIEUFILE", f"không thấy file {path or '(chưa gán)'}")
        with open(path, "rb") as f:
            data = base64.b64encode(f.read()).decode("ascii")
        return {"b64": data, "fileName": os.path.basename(path), "mime": "application/pdf"}

    @staticmethod
    def _thon(*addrs: str) -> str:
        import re
        for a in addrs:
            s = str(a or "").split(",")[0]
            s = re.sub(r"^\s*(thôn|tổ dân phố|tdp|xóm|khu phố|làng)\s+", "", s, flags=re.I)
            s = re.sub(r"\s+", " ", s).strip()
            if s:
                return s
        return ""

    @staticmethod
    def _person(p: dict) -> dict:
        import re
        return {"hoTen": p.get("ho_ten", ""), "namSinh": str(p.get("nam_sinh") or ""), "ngaySinh": "",
                "gioiTinhNam": p.get("gioi_tinh") == "Nam", "cccd": re.sub(r"\D", "", str(p.get("so_giay_to") or ""))}

    def _rule(self, t: dict) -> dict:
        from . import parsing as P
        if (t.get("mdsd") or "").split("+")[0].strip().upper() in ("ONT", "ODT"):   # «ONT+CLN» → đất ở
            th = t.get("thoi_han") or self.s.thoi_han_dat_o
            ng = t.get("nguon_goc") or ""
            ng = self.s.nguon_goc_dat_o if ng in ("", P.NGUON_GOC_DAT_O) else ng
        else:
            th = t.get("thoi_han") or ""
            th = self.s.thoi_han_nn if th in ("", P.THOI_HAN_MAC_DINH) else th
            ng = t.get("nguon_goc") or ""
            ng = self.s.nguon_goc_nn if ng in ("", P.NGUON_GOC_MAC_DINH) else ng
        return {"thoiHan": th, "nguonGoc": ng}

    def rows_xu_ly(self) -> tuple[list[dict], int]:
        """CHỈ ĐỌC danh sách «Xử lý công việc» của tài khoản đang đăng nhập (mọi trang) – để dò Số biên nhận."""
        self._goto("dc/Home/XuLyCongViec")
        data = self._js("L_rows", {}, timeout=300)
        rows = list(data.get("rows") or [])
        return rows, int(data.get("total") or len(rows))

    def detect_screen(self) -> dict:
        """CHỈ ĐỌC màn hình đang mở (Quy trình xử lý, cửa sổ tác vụ, dòng hồ sơ đang chọn) – không bấm gì."""
        return self._js("SCR_detect", {}, timeout=60)

    def screen_summary(self) -> str:
        """Chỉ đọc vị trí và tiêu đề hộp đang mở, kể cả khi WebDriver vừa báo lỗi."""
        from urllib.parse import urlsplit
        from . import cdp, chrome
        label = "Không đọc được màn hình Chrome"
        try:
            tabs = chrome.devtools_tabs(config.port_of(self.n), timeout=0.5)
            if not tabs:
                return "Không đọc được tab Chrome"
            urls = (urlsplit(t.get("url", "")) for t in tabs)
            paths = [(u.path[:160] or "/") if u.scheme in ("http", "https") else u.scheme for u in urls]
            label = f"{len(tabs)} tab · đường dẫn: " + ", ".join(paths[:6])
            if len(tabs) == 1:
                with cdp.CDP(tabs[0]["webSocketDebuggerUrl"], timeout=0.6) as page:
                    dialogs = page.eval("""Array.from(document.querySelectorAll(
                        '.modal-title,.k-window-title,.jconfirm-title,[role=dialog] h2'
                    )).filter(e => e.getClientRects().length).slice(0,4).map(e=>e.innerText.slice(0,90))""")
                if dialogs:
                    label += " · hộp đang mở: " + ", ".join(dialogs)
            return label
        except Exception:
            return label

    def _check_here(self, h: HoSo, stage: str) -> None:
        """Chạy ở màn hình đang mở: màn hình vẫn đúng hồ sơ / Quy trình / cửa sổ như lúc người dùng bấm."""
        from . import parsing as P
        here = getattr(self, "here", None)
        if not isinstance(here, dict):
            raise StepError("K-CHUAPORT", STEP_HERE)
        win = str(here.get("win") or "")
        rs = read_screen(self.detect_screen())
        files_ok = False
        if here.get("ds") and rs["variant"] == "ds" and not rs["problem"]:
            if rs["sbn"] != P.norm(h.so_bien_nhan):
                raise StepError("W-MANHINH", f"dòng đang chọn là {rs['sbn']}, không phải {h.so_bien_nhan} của TB {h.tb}")
            self._check_files(h)             # thiếu file → dừng trước khi bấm «Xử lý hồ sơ»
            files_ok = True
            self._js("L_openWorkflow", {"soBN": h.so_bien_nhan, "waitCode": "CapNhatDuLieuPhapLy"})
            rs = read_screen(self.detect_screen())
        if rs["problem"]:
            why = rs["problem"]
        elif rs["stage"] != stage:
            why = f"Quy trình đang mở là «{VARIANT_NAME.get(rs['variant'], rs['variant'])}», khác lúc bấm"
        elif (here.get("variant") == "tra") != (rs["variant"] == "tra"):
            why = (f"Quy trình đang mở là «{VARIANT_NAME.get(rs['variant'], rs['variant'])}», khác lúc bấm "
                   f"«{VARIANT_NAME.get(str(here.get('variant') or ''), here.get('variant'))}»")
        elif rs["win"] != win:
            why = (f"cửa sổ đang mở là «{WIN_NAME.get(rs['win'], rs['win']) or 'chỉ Quy trình'}», "
                   f"khác lúc bấm «{WIN_NAME.get(win, win) or 'chỉ Quy trình'}»")
        elif rs["sbn"] != P.norm(h.so_bien_nhan):
            why = f"hồ sơ đang mở là {rs['sbn']}, không phải {h.so_bien_nhan} của TB {h.tb}"
        elif stage == "B" and not here.get("nd_ticked") and any(
                t.get("code") == "NhapDangKy" and t.get("checked") for t in rs["tasks"]):
            why = "Nhập đăng ký đã tích «Đã xử lý» – app không nhập lại (tránh trùng chủ / thửa)"
        else:
            why = ""
        if why:
            raise StepError("W-MANHINH", why)
        here["maDon"], here["used"] = rs["maDon"], False
        if stage == "C" and not files_ok and here.get("variant") != "tra" and win in ("", "LuuKhoHoSoQuet"):
            self._check_files(h)             # thiếu file Lưu kho → dừng trước khi bấm gì
        # Tiếp nhận ở màn hình đang mở: chỉ Chuyển tiếp + Thực thi (ô «Đã xử lý» Tiếp nhận tích ở «Mở Xử lý hồ sơ»)

    def _check_files(self, h: HoSo) -> list[dict]:
        """File cho Lưu kho hồ sơ quét (từ v44): Đơn đăng ký + Thông báo từng thửa (không có TBT thì TBXN) – đủ và có
        trên đĩa, trước khi bấm gì. Thiếu → W-THIEUFILE (safe: chưa mở / bấm gì trên trang – kể cả khi file bị xoá
        giữa chừng và lỗi xảy ra ở đầu bước «⚠ Lưu kho» → không khoá M-LUUKHO). Trả scan_docs (đúng thứ tự đẩy)."""
        import os
        from . import parsing as P
        pick = P.chon_file(h.files, h.thua)
        if pick["thieu"]:
            raise StepError("W-THIEUFILE", "; ".join(pick["thieu"]), safe=True)
        docs = scan_docs(h, self.s)
        if not docs:
            raise StepError("W-THIEUFILE", "không có file Đơn đăng ký / Thông báo nào cho Lưu kho hồ sơ quét", safe=True)
        lost = [d["path"] for d in docs if not os.path.isfile(d["path"])]
        if lost:
            raise StepError("W-THIEUFILE", "không thấy file " + "; ".join(lost)[:250], safe=True)
        return docs

    def _them_thua_a(self, h: HoSo) -> dict | None:
        """Tiếp nhận (Việt Yên): chỉ thêm thửa đầu (Nhập đơn thêm các thửa sau) → kiểm bảng thửa → Địa chỉ tài sản.
        «Thửa đất đã tồn tại» → ghi chú W-THUA-TONTAI rồi làm tiếp (Nhập đơn thêm thửa sau)."""
        if not h.thua:
            raise StepError("W-TOAST-LOI", f"TB {h.tb} không có thửa để thêm ở Tiếp nhận")
        t = h.thua[0]
        chu1 = h.chu[0] if h.chu else {}
        thua, to = str(t.get("so_thua") or ""), str(t.get("so_to") or "")
        dc = str(t.get("dia_chi") or chu1.get("dia_chi") or h.dia_chi or "")   # địa chỉ thửa, trống thì địa chỉ chủ
        r = self._js("A_addThua", {"thua": thua, "to": to,
                                   "dienTich": str(t.get("dien_tich") or t.get("dien_tich_raw") or ""),
                                   "diaChi": dc}) or {}
        out = None
        if r.get("dupParcel"):
            n = r.get("notice") or {}
            msg = (f"thửa {to}.{thua}: {n.get('title', '')} – {n.get('text', '')} – bỏ qua thêm thửa ở Tiếp nhận, "
                   "Nhập đơn thêm sau")
            out = {"note": msg, "warn": msg, "warn_code": "W-THUA-TONTAI"}
        self._js("A_checkThua", {"parcels": [{"thua": thua, "to": to}]})   # không có thửa lạ / thửa thêm 2 lần
        ts = next((str(x.get("dia_chi")) for x in h.thua if x.get("dia_chi")), "") or dc
        if ts:
            self._js("A_taiSanAddr", {"diaChi": ts})                     # trang không có ô → JS bỏ qua
        return out

    def _nguoi_nop(self, h: HoSo) -> dict:
        """Người nộp (Việt Yên): dòng người nộp, không có thì chủ 1. Không ghi số giấy tờ mà trùng họ tên một chủ
        → lấy số giấy tờ của chủ đó. Không có địa chỉ → địa chỉ chủ 1 / địa chỉ chung của TB."""
        import re
        import unicodedata

        def ten(x) -> str:
            return " ".join(unicodedata.normalize("NFC", str(x or "")).split()).casefold()

        chu1 = h.chu[0] if h.chu else {}
        nn = h.nguoi_nop or chu1
        ho_ten = str(nn.get("ho_ten") or "").strip()
        if not ho_ten:
            raise StepError("W-TOAST-LOI", f"TB {h.tb}: không có họ tên người nộp")
        so = re.sub(r"\D", "", str(nn.get("so_giay_to") or ""))
        if not so:
            p = next((c for c in h.chu if ten(c.get("ho_ten")) == ten(ho_ten) and c.get("so_giay_to")), None)
            so = re.sub(r"\D", "", str(p.get("so_giay_to") or "")) if p else ""
        dc = str(nn.get("dia_chi") or chu1.get("dia_chi") or h.dia_chi or "")
        return {"hoTen": ho_ten, "giayChungMinh": so, "diaChi": dc}

    def _doi_chieu_nd(self, h: HoSo, sbn: str) -> dict:
        """Mở Nhập đăng ký (CHỈ XEM): chủ sử dụng + số thửa (đúng tờ/thửa) trên đơn khớp dữ liệu mới làm tiếp 5 tác vụ.
        Lệch → W-DOICHIEU (chưa bấm nút ⚠ nào). Khớp → đóng cửa sổ Nhập đăng ký (từ v44 không «Lưu lại Nhập đơn»;
        ô «Đã xử lý» của nó tích bù ở bước Chuyển tiếp)."""
        from . import parsing as P
        rs = read_screen(self.detect_screen())
        if rs["problem"] or rs["stage"] != "C":
            raise StepError("W-MANHINH", rs["problem"] or "không còn ở Quy trình xử lý 5 tác vụ")
        if rs["sbn"] != P.norm(sbn):
            raise StepError("W-MANHINH", f"hồ sơ đang mở là {rs['sbn']}, không phải {sbn} của TB {h.tb}")
        if rs["win"] == "NhapDangKy":
            if P.norm(rs["maDon"]) != P.norm(sbn):
                raise StepError("W-MADON", f"Mã đơn «{rs['maDon'] or 'trống'}» trên cửa sổ đang mở khác số biên nhận {sbn}")
        elif rs["win"]:
            raise StepError("W-MANHINH", f"đang mở cửa sổ «{WIN_NAME.get(rs['win'], rs['win'])}» – đóng nó rồi bấm lại")
        else:
            self._js("B_openTask", {"code": "NhapDangKy", "soBN": sbn}, timeout=150)
        r1 = self._js("B_checkChu", {"people": [self._person(p) for p in h.chu]})
        r2 = self._js("B_checkTree", {"parcels": [
            {"thua": str(t.get("so_thua")), "to": str(t.get("so_to")),
             "dienTich": str(t.get("dien_tich") or t.get("dien_tich_raw") or "")} for t in h.thua]})
        bad, warn = [], list(r1.get("nameWarn") or [])
        for p in r1.get("problems") or []:
            (bad if p.startswith("thiếu ") or p.endswith(" lần") else warn).append(p)
        for p in r2.get("problems") or []:
            (bad if p.startswith(("thiếu thửa", "thừa thửa", "trùng thửa")) else warn).append(p)
        cnt = int(r2.get("count") or 0)
        if cnt != len(h.thua):
            bad.insert(0, f"đơn trên VBDLIS có {cnt} thửa, dữ liệu TB {h.tb} có {len(h.thua)} thửa")
        if bad:
            raise StepError("W-DOICHIEU", "; ".join(bad)[:300])
        self._js("W_closeRemote")            # chỉ xem – không lưu lại Nhập đơn (không dùng từ v44)
        return {"note": f"đối chiếu khớp: {len(h.chu)} chủ sử dụng, {cnt} thửa"
                        + (" – lưu ý: " + "; ".join(warn)[:200] if warn else "")}

    def _open_task(self, js_step: str, code: str, timeout: int = 300, **args) -> dict:
        """Mở 1 tác vụ trong Quy trình xử lý – trừ khi người dùng đã mở sẵn đúng cửa sổ đó (chạy ở màn hình đang mở)."""
        here = getattr(self, "here", None)
        if isinstance(here, dict) and here.get("win") == code and not here.get("used"):
            here["used"] = True
            sbn = args.get("soBN")
            if code == "NhapDangKy" and sbn:
                from . import parsing as P
                md = str(here.get("maDon") or "")
                if P.norm(md) != P.norm(sbn):
                    raise StepError("W-MADON", f"Mã đơn «{md or 'trống'}» trên cửa sổ đang mở khác số biên nhận {sbn}")
            return {"here": True}
        return self._js(js_step, {"code": code, **args}, timeout=timeout)

    def _tim_ho_so(self, h: HoSo, wait_code: str) -> None:
        sbn = self._need_sbn(h)
        self._goto("dc/Home/XuLyCongViec")
        r = self._js("L_search", {"soBN": sbn})
        if not r.get("found"):
            raise StepError("W-KHONGTHAYHS", f"không thấy hồ sơ {sbn} trong Xử lý công việc")
        self._js("L_openWorkflow", {"soBN": sbn, "waitCode": wait_code})

    def _chuyen(self, user: str, expect: str) -> None:
        if not (user or "").strip():     # ô trống sẽ khớp dòng có ô rỗng → không bao giờ chuyển khi chưa điền tài khoản
            raise StepError("W-CHONNGUOI", f"Chưa điền tài khoản nhận cho bước «{expect}» ở tab Cài đặt – tool không chuyển")
        self._js("W_chuyenTiep", {"username": user, "expectActivity": expect})

    def _docs_giay_to(self, h: HoSo) -> list[dict]:
        """Giấy tờ đính kèm / Lưu kho (video Bước 4): ĐƠN ĐĂNG KÝ, GIẤY TỜ, THÔNG BÁO THỬA tờ_thửa."""
        from . import parsing as P
        pick = P.chon_file(h.files, h.thua)
        if pick["thieu"]:
            raise StepError("W-THIEUFILE", "; ".join(pick["thieu"]))
        out = [("ĐƠN ĐĂNG KÝ", pick["ddk"], self.s.loai_hsq_don)]
        if pick["gt"]:                   # không có file Giấy tờ (đợt 2) → bỏ qua chỗ này
            out.append(("GIẤY TỜ", pick["gt"], self.s.loai_hsq_giay_to))
        for t in h.thua:
            k = f"{t.get('so_to')}.{t.get('so_thua')}"
            out.append((f"THÔNG BÁO THỬA {t.get('so_to')}_{t.get('so_thua')}", pick["tb"][k], self.s.loai_hsq_thong_bao))
        return [{"name": n, "path": p, "loai": loai} for n, p, loai in out]

    def precheck(self, h: HoSo, stage: str, step: str) -> bool:
        """Trước khi bấm nút ⚠ (chưa đánh dấu «đã bấm»): True = việc đã làm trước đó → bỏ qua bước.
        Lỗi ở đây không khoá TB (chưa bấm gì trên VBDLIS)."""
        if stage == "B" and step == STEP_SO_THU_TU:
            # ô đã có số (lần trước / làm tay) → không bấm «…» (mỗi lần bấm VBDLIS cấp số mới); thiếu ô / nút → lỗi chưa khoá
            r = self._js("B_soThuTu", {"read": True}, timeout=60)
            if not r.get("found"):
                raise StepError("K-KHONGTHAY", "Không thấy ô «Số thứ tự hồ sơ thủ tục đăng ký» trong cửa sổ Nhập đơn đăng ký")
            if any(ch.isdigit() for ch in str(r.get("value") or "")):
                return True
            if not r.get("btn"):
                raise StepError("K-KHONGTHAY", "Không thấy nút «…» cạnh ô Số thứ tự hồ sơ")
            return False
        if stage == "B" and step.startswith("⚠ Lưu đơn"):
            # Mã đơn ≠ Số biên nhận → W-MADON trước khi đánh dấu «đã bấm» (không khoá TB vì chưa bấm Lưu)
            self._js("B_finishDK", {"soBN": self._need_sbn(h), "checkOnly": True}, timeout=60)
            return False
        code = QT_CODE_C.get(step) if stage == "C" else None
        if not code:
            return False
        self._qt_was = {}
        here = getattr(self, "here", None)
        if isinstance(here, dict) and here.get("win") == code and not here.get("used"):
            return False                     # người dùng đã mở sẵn cửa sổ tác vụ này (thường đã tích trước, như video) → làm
        r = self._js("QT_ticked", {"code": code})
        if not r.get("found"):
            raise StepError("K-KHONGTHAY", f"Không thấy tác vụ {step.lstrip('⚠ ')} trong cửa sổ Quy trình xử lý")
        self._qt_was = {code: bool(r.get("checked"))}
        if code == "GiayToDinhKem":
            # (không dùng từ v44 – giữ lại) luồng cũ tích «Đã xử lý» TRƯỚC khi mở → đã tích chưa chắc đã làm xong: mở xem
            return False
        if code == "KetISO" and not r.get("checked") and not getattr(self.s, "tu_ket_iso", True):
            # Cài đặt bỏ «Tự Kết ISO»: dừng TB TRƯỚC khi bấm gì (không khoá M); Kết ISO tay xong → lượt sau bỏ qua bước này
            raise StepError("W-KETISO-TAY", "Kết ISO chưa tích «Đã xử lý» – Cài đặt đang để Kết ISO làm tay", safe=True)
        # từ v44 (nghiệp vụ Việt Yên): app không tích trước khi mở → đã tích «Đã xử lý» (lần chạy trước / làm tay) là
        # việc đã xong → không làm lại (Pháp lý, Lưu kho hồ sơ quét, Kết ISO), như tiện ích
        return bool(r.get("checked"))

    def do(self, h: HoSo, stage: str, step: str, attempt: int) -> dict | None:
        s = self.s
        if stage == "A":
            if step == STEP_DA_CO_SBN:
                return None
            if step == STEP_HERE:
                self._check_here(h, "A")
                return None
            if step == "Mở Tiếp nhận hồ sơ":
                self._goto("dc/TiepNhanHoSo")
            elif step.startswith("Điền Phường/Xã"):
                self._js("A_quyTrinhBL", {"xaId": s.phuong_xa, "quyTrinh": s.quy_trinh})
            elif step.startswith("Thêm thửa"):     # Việt Yên: chỉ thêm thửa đầu ở Tiếp nhận (Nhập đơn thêm các thửa sau)
                return self._them_thua_a(h)
            elif step == "Điền người nộp":
                self._js("A_nguoiNopBL", self._nguoi_nop(h))
            elif step == "Đính kèm giấy tờ":      # (không dùng từ v44 – giữ lại) luồng cũ «Đơn đăng ký+GT»
                from . import parsing as P
                f = self._b64(P.chon_file(h.files, h.thua)["tiep_nhan"])
                self._js("A_giayToBL", {"name": s.ten_giay_to_tn, "daKySo": True, "motCua": True, **f}, timeout=300)
            elif step == "⚠ Lưu hồ sơ":
                self._js("A_save")
                d = self._driver()
                t0 = time.time()
                while time.time() - t0 < 60:     # trang chuyển sang CapNhatHoSo?id=…
                    try:
                        if "CapNhatHoSo" in (d.current_url or ""):
                            break
                    except Exception:
                        pass
                    time.sleep(0.5)
                r = self._js("A_readSBN", timeout=120)
                return {"so_bien_nhan": r.get("soBN", "")}
            elif step == "Mở Xử lý hồ sơ":    # Việt Yên: tích «Đã xử lý» tác vụ Tiếp nhận hồ sơ rồi mới Chuyển tiếp
                self._js("A_openWorkflow")
                self._js("B_ensureTicks", {"codes": ["TiepNhan"]})
            elif step == STEP_MO_LAI_HS:     # chạy lại sau lỗi: tìm theo Số biên nhận → Quy trình xử lý → tích Tiếp nhận
                self._tim_ho_so(h, "TiepNhan")
                self._js("B_ensureTicks", {"codes": ["TiepNhan"]})
            elif step.startswith("Chuyển tiếp"):
                self._chuyen(s.tk_chuyen_vien, "Chuyên viên")
            elif step.startswith("⚠ Thực thi"):
                self._js("W_execute")
            else:
                raise StepError("K-CHUAPORT", step)
            return None

        if stage == "B":
            if step == STEP_HERE:
                self._check_here(h, "B")
            elif step == "Tìm hồ sơ":
                self._tim_ho_so(h, "NhapDangKy")
            elif step.startswith("Mở Nhập đơn"):
                self._open_task("B_openTask", "NhapDangKy", timeout=150, soBN=self._need_sbn(h))
            elif step == STEP_SO_THU_TU:       # «…» → Đồng ý → ô có số (bấm đúng 1 lần, tiện ích 1.22.3)
                r = self._js("B_soThuTu", timeout=90)
                if r.get("value"):
                    return {"note": f"Số thứ tự hồ sơ: {r['value']}"}
            elif step == "Thông tin đơn":
                self._js("B_donInfo", {"dieuKienCapGiay": s.dieu_kien_cap_giay})
            elif step.startswith("Chủ "):
                i = int(step.split()[1]) - 1
                p = h.chu[i]
                a = self._person(p)
                # Việt Yên (từ v44): MỌI chủ, kể cả chủ 1 = Thêm → Cá nhân (Tổ dân phố theo thôn); đã có trong cây
                # (cùng số giấy tờ) thì JS bỏ qua. Luồng cũ chủ 1 = Hộ gia đình (B_addHGD) không dùng từ v44 – JS giữ lại.
                a["thon"] = self._thon(p.get("dia_chi"), h.dia_chi)
                r = self._js("B_addCoOwner", a)
                if not r.get("skipped"):
                    self._js("B_saveCoOwner", a)
            elif step.startswith("Thửa "):
                key = step.split(" ", 1)[1]
                t = next(x for x in h.thua if f"{x.get('so_to')}.{x.get('so_thua')}" == key)
                rule = self._rule(t)
                r = self._js("B_addParcel", {
                    "thua": str(t.get("so_thua")), "to": str(t.get("so_to")),
                    "dienTich": str(t.get("dien_tich") or t.get("dien_tich_raw") or ""),
                    "loaiDat": t.get("mdsd") or "", "mdsdMap": {},
                    "nhomDat": {"nongNghiep": ["LUC", "LUK", "LUN", "BHK", "NHK", "HNK", "CLN", "RSX", "RPH",
                                               "RDD", "NTS", "NKH", "LMU"], "datO": ["ONT", "ODT"]},
                    "quyTac": {"nongNghiep": rule, "datO": rule},
                    "thon": self._thon(t.get("dia_chi"), h.dia_chi), "dismiss": True})
                if r.get("duplicate"):
                    n = r.get("notice") or {}
                    raise StepError("W-TONTAI-MOITHUA", f"thửa {key}: {n.get('title', '')} – {n.get('text', '')}")
            elif step == "Đối chiếu":
                problems = []
                bo = {(i.where or "").split(" ", 1)[1] for i in h.issues     # thửa đã bỏ vì «đã tồn tại»
                      if i.code == "W-TONTAI-MOITHUA" and (i.where or "").startswith("Thửa ")}
                r1 = self._js("B_checkTree", {"parcels": [
                    {"thua": str(t.get("so_thua")), "to": str(t.get("so_to")),
                     "dienTich": str(t.get("dien_tich") or t.get("dien_tich_raw") or "")} for t in h.thua
                    if f"{t.get('so_to')}.{t.get('so_thua')}" not in bo]})
                problems += r1.get("problems") or []
                r2 = self._js("B_checkChu", {"people": [self._person(p) for p in h.chu]})
                problems += r2.get("problems") or []
                if problems:
                    raise StepError("W-DOICHIEU", "; ".join(problems)[:300])
            elif step.startswith("⚠ Lưu đơn"):
                self._js("B_finishDK", {"soBN": self._need_sbn(h)}, timeout=150)
            elif step.startswith("Chuyển tiếp"):
                # Việt Yên: tích «Đã xử lý» cả Nhập đăng ký lẫn Giấy tờ đính kèm rồi mới chuyển Lãnh đạo
                # (chưa điền tài khoản Lãnh đạo → _chuyen báo W-CHONNGUOI, không tích gì)
                if (s.tk_lanh_dao or "").strip():
                    self._js("B_ensureTicks", {"codes": ["NhapDangKy", "GiayToDinhKem"]})
                self._chuyen(s.tk_lanh_dao, "Lãnh đạo")
            elif step.startswith("⚠ Thực thi"):
                self._js("W_execute")
            else:
                raise StepError("K-CHUAPORT", step)
            return None

        if stage == "C":
            sbn = self._need_sbn(h)
            if step == STEP_HERE:
                self._check_here(h, "C")
            elif step == STEP_DOICHIEU:
                return self._doi_chieu_nd(h, sbn)
            elif step == "Tìm hồ sơ thụ lý":
                self._check_files(h)             # thiếu file Lưu kho (Đơn + Thông báo) → dừng trước khi bấm gì
                self._tim_ho_so(h, "CapNhatDuLieuPhapLy")
            elif step.startswith("⚠ Lưu lại Nhập đơn"):
                self._open_task("B_openTask", "NhapDangKy", timeout=150, soBN=sbn)
                self._js("C_donTask", {"soBN": sbn, "dieuKienCapGiay": s.dieu_kien_cap_giay,
                                       "parcels": [{"thua": str(t.get("so_thua") or ""), "to": str(t.get("so_to") or "")}
                                                   for t in h.thua]}, timeout=240)
            elif step == "⚠ Cập nhật dữ liệu pháp lý":
                # Việt Yên (từ v44): mở tác vụ KHÔNG tích «Đã xử lý» trước (trang tự tích khi xong; Chuyển tiếp tích bù)
                self._open_task("HT_openTask", "CapNhatDuLieuPhapLy")
                r = self._js("HT_phapLy", {"soBN": sbn}, timeout=260) or {}
                if r.get("note"):             # trang báo "Không thể cập nhật" → đã Đồng ý, tích, làm tiếp (như tiện ích)
                    return {"note": r["note"], "warn": r["note"], "warn_code": "W-PHAPLY"}
            elif step == "⚠ Giấy tờ đính kèm":
                # video «Bước 4»: tích «Đã xử lý» rồi mở; thêm dòng ĐƠN ĐĂNG KÝ / GIẤY TỜ / THÔNG BÁO THỬA bằng «Tên tài liệu» + «+»
                docs = [{"name": d["name"], "motCua": True, **self._b64(d["path"])} for d in self._docs_giay_to(h)]
                r0 = self._open_task("B_openTask", "GiayToDinhKem", tickFirst=True) or {}
                self._js("B_giayTo", {"docs": docs, "fresh": not r0.get("here")}, timeout=600 + 30 * len(docs))
            elif step == "⚠ Lưu kho hồ sơ quét":
                # từ v44: 1 hồ sơ quét = Đơn đăng ký + Thông báo từng thửa (HT_lkOpen / HT_lkFile / HT_lkSave);
                # luồng cũ HT_luuKho (Đơn + Giấy tờ + Thông báo, tích trước) giữ ở _luu_kho_cu – không gọi
                return self._luu_kho(h, sbn)
            elif step == "⚠ Kết ISO":           # đã tick sẵn thì precheck() bỏ qua bước này trước khi tới đây
                if not getattr(s, "tu_ket_iso", True):
                    # Cài đặt bỏ «Tự Kết ISO» (kể cả khi người dùng mở sẵn cửa sổ Kết ISO): không bấm gì, dừng TB
                    raise StepError("W-KETISO-TAY", "Cài đặt đang để Kết ISO làm tay – app không bấm Kết ISO", safe=True)
                self._open_task("HT_openTask", "KetISO")
                r = self._js("HT_ketISO", timeout=150) or {}
                if r and not r.get("autoTick"):  # không tự tích thay trang – bước Chuyển tiếp sẽ dừng (M-KETISO)
                    note = r.get("note") or "Kết ISO xong mà ô «Đã xử lý» của Kết ISO chưa tự tích – xem trên VBDLIS"
                    return {"note": note, "warn": note, "warn_code": "W-KETISO-TICK"}
            elif step.startswith("Chuyển tiếp"):
                t = self._js("HT_ticks") or {}
                # Việt Yên: tích bù ô «Đã xử lý» còn thiếu của 5 tác vụ (Nhập đăng ký, Giấy tờ đính kèm… app không mở)
                # TRỪ Kết ISO (trang tự tích khi Kết ISO xong) rồi mới chuyển
                need = [c for c, v in t.items() if c != "KetISO" and c in C5_CODES and not v]
                if need:
                    self._js("B_ensureTicks", {"codes": need})
                if t and "KetISO" in t and not t["KetISO"]:
                    raise StepError("M-KETISO", "Kết ISO: trang chưa tự tích «Đã xử lý» – xem trên VBDLIS; "
                                                "đã Kết ISO thật thì tích tay rồi chạy lại")
                self._chuyen(s.tk_chuyen_vien, "Trả kết quả")   # cùng 1 chuyên viên
            elif step.startswith("⚠ Thực thi"):    # «⚠ Thực thi → Trả kết quả»
                self._js("W_execute")
            elif step == STEP_MO_LAI_TRA:          # hồ sơ về lại «Xử lý công việc» ở bước Trả kết quả
                self._tim_ho_so(h, "TraHoSo")
            elif step == STEP_TRA:
                self._open_task("HT_openTask", "TraHoSo")
                self._js("HT_traHoSo", {}, timeout=360)    # JS chờ tới 5 phút «Đang xử lý…»
            else:
                raise StepError("K-CHUAPORT", step)
            return None
        raise StepError("K-CHUAPORT", step)

    def _luu_kho(self, h: HoSo, sbn: str) -> dict:
        """⚠ Lưu kho hồ sơ quét (từ v44, DESIGN §3–4): mở tác vụ → HT_lkOpen → đẩy từng file (Đơn đăng ký, Thông báo
        từng thửa) bằng upload_scan_files (CAPTCHA: AI / người dùng giải rồi đẩy tiếp) → HT_lkSave («Cập nhật» 1 lần).
        Mọi lỗi TRƯỚC khi bấm «Cập nhật» là an toàn (safe=True → không khoá M-LUUKHO; cửa sổ Hồ sơ quét để nguyên
        khi gặp CAPTCHA → lần thử sau làm tiếp trên cửa sổ đó, không mở lại tác vụ)."""
        docs = self._check_files(h)
        names = [d["ten"] for d in docs]
        was = (getattr(self, "_qt_was", None) or {}).get("LuuKhoHoSoQuet")   # ô «Đã xử lý» lúc precheck (chỉ để JS ghi log)
        waiter = getattr(self, "_wait_captcha", None)
        resume = getattr(self, "_lk_resume", None) == h.tb
        self._lk_resume = None

        def safe(e: StepError) -> StepError:
            if e.code == "S-CAPTCHA":
                self._lk_resume = h.tb           # cửa sổ Hồ sơ quét còn mở → lần sau làm tiếp trên đó
            return e if e.safe else StepError(e.code, e.detail, safe=True)

        try:
            if not (resume and read_screen(self.detect_screen()).get("win") == "LuuKhoHoSoQuet"):
                self._open_task("HT_openTask", "LuuKhoHoSoQuet")
            r = self._js("HT_lkOpen", {"soBN": sbn, "names": names, "wasTicked": was}, timeout=240) or {}
        except StepError as e:
            raise safe(e) from e
        if r.get("noParcel"):
            raise StepError("W-TOAST-LOI", "Lưu kho: Thông tin đăng ký chưa có thửa đất", safe=True)
        if r.get("already"):
            return {"note": "Lưu kho: đã đủ hồ sơ quét từ trước – chỉ tích «Đã xử lý»"}
        by_path = {d["path"]: d for d in docs}

        def up(f: dict) -> dict:
            d = by_path.get(f.get("path"))
            if d is None:                        # không xảy ra: upload_scan_files lặp đúng ordered_scan_files như scan_docs
                raise StepError("W-THIEUFILE", f"file {f.get('path')} không thuộc danh sách Lưu kho")
            return self._js("HT_lkFile", {"ten": d["ten"], "moTa": d["moTa"], "loai": d["loai"],
                                          **self._b64(d["path"])}, timeout=300)

        try:
            ok = self.upload_scan_files(h, upload_fn=up, wait_captcha=waiter)
        except StepError as e:
            raise safe(e) from e
        if len(ok) < len(docs):                  # người dùng bấm Dừng khi đang chờ CAPTCHA – chưa bấm «Cập nhật»
            self._lk_resume = h.tb
            raise StepError("S-CAPTCHA", "Lưu kho: dừng khi chờ CAPTCHA", safe=True)
        loai_of = {d["ten"]: d["loai"] for d in docs}
        t_save = max(300, 120 + min(240, 12 * len(names)))   # JS chờ «Cập nhật» tới min(240, max(150, 12·n)) giây
        # sau = 1 lần gọi HT_lkSave TRƯỚC đã bấm «Cập nhật» (báo «CAPTCHA: sau khi bấm …»). JS chỉ biết lần gọi của nó:
        # gọi lại mà gặp hộp hỏi / ô CAPTCHA / lỗi «CHUA_LUU:» thì với bước này vẫn là SAU khi bấm → dừng = khoá M-LUUKHO
        sau = False
        # again = gọi lại sau khi chờ CAPTCHA: JS kiểm trang đã báo «… thành công» cho lần bấm «Cập nhật» trước chưa
        # (window.__vbdBlOk) → đã lưu thì đóng cửa sổ Hồ sơ quét, chờ Lưu kho hiện hồ sơ quét, KHÔNG bấm lại
        again = resume
        while True:
            try:
                r = self._js("HT_lkSave", {"names": names, "loaiOf": loai_of, "again": again}, timeout=t_save) or {}
            except StepError as e:
                if e.code != "S-CAPTCHA":
                    if sau and e.safe:           # «CHUA_LUU:» đúng cho riêng lần gọi này – lần trước đã bấm «Cập nhật»
                        raise StepError(e.code, e.detail) from e
                    raise                        # trước «Cập nhật» JS báo CHUA_LUU: (safe); sau khi bấm → khoá M-LUUKHO
                self._lk_resume = h.tb           # cửa sổ còn mở → lần thử sau không mở lại tác vụ
                # JS: «CAPTCHA: sau khi bấm «Cập nhật» …» = đã bấm; CAPTCHA khác (hộp hỏi xác thực đang mở) = chưa bấm
                sau = sau or (not e.safe and "sau khi bấm" in str(e.detail or ""))
                what = "sau khi bấm «Cập nhật»" if sau else "trước khi bấm «Cập nhật»"
                if waiter is not None and waiter(f"Lưu kho: CAPTCHA {what}"):
                    again = True
                    continue                     # gọi lại: JS nhận ra đã lưu → late; chưa lưu → kiểm rồi bấm
                if sau:                          # đã bấm «Cập nhật» mà dừng / không chờ được → engine khoá M-LUUKHO
                    raise StepError(e.code, e.detail) from e
                raise StepError("S-CAPTCHA", f"Lưu kho: CAPTCHA {what}", safe=True) from e
            if r.get("captcha"):                 # CAPTCHA TRƯỚC khi bấm «Cập nhật» của lần gọi này (JS chưa bấm)
                self._lk_resume = h.tb
                if waiter is not None and waiter("Lưu kho: CAPTCHA " + ("sau khi bấm «Cập nhật»" if sau
                                                                       else "trước khi Cập nhật")):
                    again = True
                    continue
                if sau:
                    raise StepError("S-CAPTCHA", "Lưu kho: CAPTCHA – lần gọi trước đã bấm «Cập nhật», dừng khi chờ")
                raise StepError("S-CAPTCHA", "Lưu kho: CAPTCHA trước khi Cập nhật – chưa bấm «Cập nhật»", safe=True)
            break
        self._lk_resume = None
        n_tb = sum(1 for d in docs if d["kind"] != "DDK")
        return {"note": f"Lưu kho: {TEN_DON} + {n_tb} Thông báo"
                        + (" (đã lưu trong lúc chờ CAPTCHA)" if r.get("late") else "")}

    def _luu_kho_cu(self, h: HoSo, sbn: str) -> None:
        """(không dùng từ v44 – giữ lại) Lưu kho kiểu cũ HT_luuKho: Đơn + Giấy tờ + Thông báo, tích «Đã xử lý» trước."""
        import os
        docs = [{"name": d["name"], "loai": d["loai"], "stem": os.path.splitext(os.path.basename(d["path"]))[0]}
                for d in self._docs_giay_to(h)]          # như tiện ích: Đơn + Giấy tờ (nếu có) + từng TB
        was = (getattr(self, "_qt_was", None) or {}).get("LuuKhoHoSoQuet")   # ô «Đã xử lý» TRƯỚC khi app tích
        self._open_task("HT_openTask", "LuuKhoHoSoQuet", tickFirst=True)
        r = self._js("HT_luuKho", {"soBN": sbn, "docs": docs, "wasTicked": was}, timeout=600 + 30 * len(docs))
        if r.get("noParcel"):
            raise StepError("W-TOAST-LOI", "Lưu kho: Thông tin đăng ký chưa có thửa đất")

    def screenshot(self, path: str) -> str:
        return path if self.sess.screenshot(path) else ""

    def close(self) -> None:
        self.sess.detach()


# ------------------------------------------------------------------ engine

class Engine:
    def __init__(self, ds: Dataset, settings, events: queue.Queue, store, runner_cls=None, shot_dir: str = "",
                 only: set[str] | None = None, here: dict | None = None):
        self.ds, self.s, self.events, self.store = ds, settings, events, store
        self.journal = None
        self._context = threading.local()
        self._journal_failed = False
        self.only = set(only) if only else None   # chỉ chạy các TB này (chạy riêng / chạy dòng đã chọn)
        # chạy ở màn hình đang mở: {n, tb, stage, win, sbn} – 1 TB, 1 luồng, làm đúng bước trên màn hình
        self.here = dict(here) if here else None
        if self.here:
            self.only = {self.here["tb"]}
        self.runner_cls = runner_cls or (DemoRunner if settings.mode == "demo" else RealRunner)
        self.shot_dir = shot_dir
        self.q: queue.Queue = queue.Queue()
        self._pause = threading.Event()
        self._pause.set()
        self._stop = threading.Event()
        self._page_changed = threading.Condition()
        self._page_requested = 0
        self._page_finished = 0
        self._lock = threading.Lock()
        self._captcha_ev: dict[int, threading.Event] = {}   # luồng đang chờ người dùng giải CAPTCHA
        self.captcha_poll: float = 0.5                      # chu kỳ kiểm tra CAPTCHA biến mất (giây)
        self.threads: list[threading.Thread] = []
        self.alive = 0
        self.seed = int(time.time())
        self.counts = {"ok": 0, "fail": 0, "lock": 0}
        self.fails: dict[int, int] = {}   # số TB lỗi liền nhau hiện tại của từng luồng (cầu dao)
        self.total = 0
        self.finished = 0
        self._sbn_lock = threading.Lock()
        self._sbn_rows: dict[int, tuple[list[dict], int]] = {}   # luồng → danh sách «Xử lý công việc» đã đọc
        self.ghi = None                  # ghi_mau.Session của lượt (chỉ chạy thật + bật Ghi mẫu)

    # ---- điều khiển (gọi từ luồng giao diện)
    def eligible(self) -> list[HoSo]:
        out = []
        last = STAGE_LEVEL[self.s.stages[-1]] if self.s.stages else 0
        for h in self.ds.hoso:
            if h.blocked or (self.only is not None and h.tb not in self.only):
                continue
            if h.status == ST_KIEMTAY or self.store.pending_marks(h.tb):
                continue
            if self.here is None and self.store.get(h.tb).get("hoan"):
                continue                 # ⏸ Tạm hoãn (người dùng đặt) – không chạy tới khi đổi trạng thái
            if self.here is None and DONE_LEVEL.get(self._base_status(h), 0) >= last:
                continue
            out.append(h)
        # TB chưa làm bước nào chạy trước, TB đã qua một phần (○, ◐) chạy sau – không làm lẫn lộn.
        # sort ổn định: trong cùng nhóm vẫn giữ thứ tự hàng Excel.
        out.sort(key=lambda h: DONE_LEVEL.get(self._base_status(h), 0))
        return out

    def start(self) -> int:
        jobs = self.eligible()
        self.run_order = {h.tb: i for i, h in enumerate(jobs, 1)}
        for h in jobs:
            h.status, h.step, h.worker = ST_CHO, "", ""
            self._emit_tb(h)
            self.q.put(h)
        self.total = len(jobs)
        ids = config.parse_luong(getattr(self.s, "chi_luong", ""), self.s.workers)[0] or [1]
        if self.here:
            ids = [int(self.here["n"])]
        ids = ids[:len(jobs)]
        n = len(ids)
        self.alive = n
        self.ghi = None
        if n and isinstance(self.runner_cls, type) and issubclass(self.runner_cls, RealRunner) and getattr(self.s, "ghi_mau", "tat") in ("mot", "tatca"):
            try:
                from .ghi_mau import Session as GhiMau
                self.ghi = GhiMau(self.ds, self.s, ids)
                self.events.put(("log", "ℹ", f"Ghi mẫu cho web giả lập: luồng {', '.join(map(str, sorted(self.ghi.lanes)))}"
                                 f" → {self.ghi.dir}"))
            except Exception as exc:
                self.ghi = None
                self.events.put(("log", "⚠", f"Không bật được Ghi mẫu: {type(exc).__name__}: {exc}"))
        if n:
            self.journal = RunJournal(self.ds.path)
            mode = "Mô phỏng" if self.s.mode == "demo" else "Chrome thật"
            self._log("ℹ", f"{mode} · {len(jobs)} TB · giai đoạn {', '.join(self.s.stages)}"
                      + (" · chạy thử" if self.s.dry_run else ""))
        for i in ids:
            t = threading.Thread(target=self._worker, args=(i,), name=f"luong-{i}", daemon=True)
            self.threads.append(t)
            t.start()
        if not n:
            self.events.put(("done", None, {"msg": "Không có TB nào cần chạy", **self.counts}))
        return len(jobs)

    def pause(self):
        with self._page_changed:
            self._pause.clear()

    def resume(self):
        with self._page_changed:
            self._pause.set()
            self._page_changed.notify_all()

    def stop(self):
        with self._page_changed:
            self._stop.set()
            self._pause.set()
            self._page_changed.notify_all()
        self.resume_captcha()

    @contextmanager
    def _page_turn(self, h: HoSo, step: str):
        """Mỗi nhóm tối đa 4 yêu cầu, theo thứ tự tới. Nhóm sau chờ cả nhóm trước xong."""
        if step in (STEP_DA_CO_SBN, "Điền người nộp", "Đối chiếu"):
            self._pause.wait()
            yield not self._stop.is_set()
            return

        with self._page_changed:
            group = self._page_requested // PAGE_BATCH_SIZE
            self._page_requested += 1

            def ready():
                return self._stop.is_set() or (self._pause.is_set() and
                                               group == self._page_finished // PAGE_BATCH_SIZE)

            if not ready():
                previous_step = h.step
                self._set(h, step=f"Chờ nhóm tải {group + 1} · {step}")
                self._page_changed.wait_for(ready)
                self._set(h, step=previous_step)
            admitted = not self._stop.is_set()
        try:
            yield admitted
        finally:
            if admitted:
                with self._page_changed:
                    self._page_finished += 1
                    if self._page_finished % PAGE_BATCH_SIZE == 0:
                        self._page_changed.notify_all()

    def resume_captcha(self, n: int | None = None) -> list[int]:
        """Người dùng bấm «Tiếp tục» sau khi giải CAPTCHA trên Chrome. Trả về các luồng đã nhận yêu cầu kiểm tra lại."""
        with self._lock:
            targets = [n] if n is not None else list(self._captcha_ev)
            resumed = []
            for k in targets:
                ev = self._captcha_ev.get(k)
                if ev is not None:
                    ev.set()
                    resumed.append(k)
        return resumed

    def waiting_captcha(self) -> list[int]:
        with self._lock:
            return sorted(self._captcha_ev)

    @property
    def paused(self) -> bool:
        return not self._pause.is_set()

    def _try_ai_captcha(self, n: int, runner, h: HoSo, step: str = "") -> bool:
        """Gọi Session.solve_captcha. True = đã qua, không cần người dùng. False = giải tay."""
        fn = getattr(runner, "try_solve_captcha", None)
        if not callable(fn):
            return False
        where = f" ({step})" if step else ""
        self._log("ℹ", f"L{n} TB {h.tb}: phát hiện CAPTCHA{where} – AI đang giải")
        self._w(n, "chạy", "AI đang giải CAPTCHA", h.tb)
        self._set(h, step="AI đang giải CAPTCHA")
        try:
            ok = bool(fn())
        except Exception as e:
            self._log("⚠", f"L{n} TB {h.tb}: AI giải CAPTCHA lỗi ({type(e).__name__})")
            return False
        if ok:
            self._log("✓", f"L{n} TB {h.tb}: AI giải CAPTCHA xong{where}")
            self._w(n, "chạy", f"TB {h.tb}", h.tb)
            return True
        self._log("⚠", f"L{n} TB {h.tb}: AI không giải được CAPTCHA – đưa Chrome lên để giải tay")
        return False

    def wait_for_captcha(self, n: int, runner, h: HoSo, step: str = "", detail: str = "",
                         *, manual_only: bool = False) -> bool:
        """Phát hiện CAPTCHA → thử AI kéo slider. Không được thì đưa Chrome lên trước,
        báo «Vui lòng giải CAPTCHA», chờ tới khi đã kiểm tra CAPTCHA biến mất. Nút «Tiếp tục» yêu cầu kiểm tra ngay.
        Trả về False nếu bị Dừng."""
        ready = getattr(getattr(runner, "sess", None), "manual_input_ready", None)
        has_fn = getattr(runner, "has_captcha", None)

        def page_clear():
            try:
                if callable(ready):
                    return ready() is True
                return callable(has_fn) and has_fn() is False
            except Exception:
                return False

        if not manual_only and self._try_ai_captcha(n, runner, h, detail or step) and (not callable(ready) or page_clear()):
            return True
        show_fn = getattr(runner, "show_for_captcha", None)
        if callable(show_fn):
            try:
                show_fn()
            except Exception:
                pass
        self.events.put(("hidden", n, False))
        ctx = detail or step
        msg = f"Vui lòng giải CAPTCHA ({ctx})" if ctx else "Vui lòng giải CAPTCHA"
        try:                              # console cp1252 / pythonw (không có stdout) → bỏ qua, không làm chết luồng
            print(f"[L{n} TB {h.tb}] {msg}", flush=True)
        except (UnicodeEncodeError, OSError, AttributeError, ValueError):
            pass
        self._log("⚠", f"L{n} TB {h.tb}: {msg}")
        self._w(n, "captcha", msg, h.tb)
        self._set(h, step=f"⚠ {msg}")
        ev = threading.Event()
        with self._lock:
            self._captcha_ev[n] = ev
        try:
            while not self._stop.is_set():
                ev.wait(timeout=self.captcha_poll)
                ev.clear()
                if self._stop.is_set():
                    break
                if not page_clear():
                    continue
                result = self._after_captcha(n, runner, h, ctx)
                if not (isinstance(result, dict) and result.get("captcha")) and page_clear():
                    break
                self._set(h, step=f"⚠ {msg}")
        finally:
            with self._lock:
                if self._captcha_ev.get(n) is ev:
                    self._captcha_ev.pop(n, None)
        if self._stop.is_set():
            self._set(h, status=self._base_status(h), step=f"Dừng khi chờ CAPTCHA ({ctx})")
            return False
        self._log("✓", f"L{n} TB {h.tb}: Đã qua CAPTCHA – tiếp tục {ctx}".strip())
        self._w(n, "chạy", f"TB {h.tb}", h.tb)
        return True

    def _after_captcha(self, n: int, runner, h: HoSo, ctx: str = "") -> dict | None:
        """Sau khi qua CAPTCHA: hỏi trang đang ở bước nào (runner.after_captcha → JS CAP_after), đóng hộp chỉ báo
        «… thành công» còn mở, ghi nhật ký. Bước đang dở được chạy tiếp / gọi lại bởi nơi gọi (bước nào cũng tự kiểm
        trang trước khi làm, Lưu kho kiểm «đã lưu chưa» → không bấm «Cập nhật» lần hai). Lỗi ở đây không chặn luồng."""
        fn = getattr(runner, "after_captcha", None)
        if not callable(fn):
            return None
        who = f"L{n} TB {h.tb}"
        self._set(h, step="Kiểm trang sau CAPTCHA")
        try:
            r = fn()
        except Exception as e:
            why = e.detail if isinstance(e, StepError) else type(e).__name__
            self._log("⚠", f"{who}: không kiểm được trang sau CAPTCHA ({why}) – vẫn làm tiếp {ctx}".rstrip())
            r = None
        if not isinstance(r, dict):
            self._set(h, step=f"Làm tiếp sau CAPTCHA{(' – ' + ctx) if ctx else ''}")
            return None
        for c in r.get("closed") or []:
            t = " – ".join(x for x in (str(c.get("title") or "").strip(), str(c.get("text") or "").strip()) if x)
            self._log("ℹ", f"{who}: sau CAPTCHA đóng hộp «{t[:160]}»")
        here = str((r.get("here") or {}).get("text") or "").strip()
        if here:
            self._log("ℹ", f"{who}: sau CAPTCHA trang đang ở: {here[:300]}")
        if r.get("captcha"):
            self._log("⚠", f"{who}: CAPTCHA vẫn còn hiện sau khi chờ – làm tiếp, bước sau gặp lại sẽ chờ bạn giải")
        dlg = r.get("dlg") or {}
        if dlg:
            t = " – ".join(x for x in (str(dlg.get("title") or "").strip(), str(dlg.get("text") or "").strip()) if x)
            self._log("⚠", f"{who}: trang đang hiện hộp «{t[:160]}» – app không bấm, bước tiếp theo sẽ xét")
        self._set(h, step=f"Làm tiếp sau CAPTCHA{(' – ' + ctx) if ctx else ''}")
        return r

    # ---- bên trong luồng
    def _emit_tb(self, h: HoSo) -> None:
        # R1: carry snapshot copies so the main thread never touches live worker-owned lists
        rt_issues = [i for i in h.issues if i.code[:2] in ("W-", "K-", "S-", "M-")]
        self.events.put(("tb", h.tb, {
            "status": h.status, "step": h.step, "worker": h.worker, "finished_at": h.finished_at,
            "errors": list(h.errors), "rt_issues": rt_issues,
            "screenshot": h.screenshot}))

    def _w(self, n: int, state: str, msg: str = "", tb: str = "") -> None:
        self.events.put(("worker", n, {"state": state, "msg": msg, "tb": tb}))

    def _log(self, level: str, msg: str) -> None:
        msg = diagnostic_text(msg)
        try:
            if self.journal is not None:
                self.journal.write(level, msg, *getattr(self._context, "step", ()))
        except OSError as exc:
            if not self._journal_failed:
                self.events.put(("log", "⚠", f"Không ghi được nhật ký bước: {exc}"))
                self._journal_failed = True
        self.events.put(("log", level, f"{datetime.now():%H:%M:%S} {msg}"))

    def _worker(self, n: int) -> None:
        runner = None
        try:
            try:
                runner = self.runner_cls(n, self.s, self.seed)
                me = runner.open()
                self._w(n, "chạy", f"Phiên {me}")
                if self.ghi is not None and hasattr(runner, "ghi"):
                    try:
                        runner.ghi = self.ghi.recorder(n)
                    except Exception:
                        runner.ghi = None
            except StepError as e:
                self._w(n, "lỗi", catalog.describe(e.code) + (f" ({e.detail})" if e.detail else ""))
                self._log("⛔", f"Luồng {n}: Không bắt đầu được · {catalog.describe(e.code)} · {e.detail}")
                return
            except Exception as exc:
                detail = f"Không khởi tạo được luồng · {type(exc).__name__}: {exc}"
                self._w(n, "lỗi", detail)
                self._log("⛔", f"Luồng {n}: {detail}")
                return
            fails = 0
            while not self._stop.is_set():
                try:
                    h = self.q.get_nowait()
                except queue.Empty:
                    break
                self._w(n, "chạy", f"TB {h.tb}", h.tb)
                self._context.step = ("", "Kiểm phiên", 1)
                try:
                    res = self._run_tb(n, runner, h)
                except StepError as exc:
                    res = self._handle(n, h, exc, h.step, runner)
                except Exception as exc:
                    import traceback
                    from os.path import basename
                    frame = traceback.extract_tb(exc.__traceback__)[-1]
                    detail = f"{type(exc).__name__} tại {basename(frame.filename)}:{frame.lineno} ({frame.name}): {exc}"
                    marks = self.store.pending_marks(h.tb)
                    code = "M-CHUARO" if marks else "K-NGOAILE"
                    res = self._handle(n, h, StepError(code, detail), h.step, runner)
                self._context.step = ()
                if res in ("ok", "fail", "fail_soft", "lock", "skip", "fail_stop"):  # R8: include fail_stop
                    with self._lock:
                        self.finished += 1
                        done = self.finished
                    self.events.put(("progress", None, {"done": done, "total": self.total}))
                if res in ("fail", "lock", "fail_stop"):        # R7
                    fails += 1
                elif res != "fail_soft":                     # thiếu file / chưa tới lượt: không tính, không xoá chuỗi
                    fails = 0
                self.fails[n] = fails
                if res in ("stop_worker", "fail_stop"):  # R8: fail_stop also stops this worker
                    self._w(n, "lỗi", h.errors[-1] if h.errors else "Dừng luồng")
                    return
                if fails >= catalog.CIRCUIT_BREAKER:
                    self._log("⛔", f"Luồng {n}: {catalog.describe('W-5TB-LIEN')}")
                    self._w(n, "lỗi", "W-5TB-LIEN – 5 TB liên tiếp lỗi, đã dừng luồng")
                    return
            self._w(n, "dừng" if self._stop.is_set() else "xong", "")
        finally:
            rec = getattr(runner, "ghi", None)
            if rec is not None:
                try:
                    rec.close()
                except Exception:
                    pass
            try:
                runner.close()
            except Exception:
                pass
            with self._lock:
                self.alive -= 1
                last = self.alive == 0
            if last:
                if self.ghi is not None:
                    try:
                        self.events.put(("log", "ℹ", self.ghi.summary()))
                    except Exception:
                        pass
                if self.journal is not None:
                    try:
                        self.journal.close()
                    except OSError as exc:
                        self.events.put(("log", "⚠", f"Không đóng được file nhật ký bước: {exc}"))
                # TB còn trong hàng đợi (dừng giữa chừng / mọi luồng chết) trở về Chưa chạy
                while True:
                    try:
                        h = self.q.get_nowait()
                    except queue.Empty:
                        break
                    h.status = self.store.get(h.tb).get("status") or ST_CHUA
                    if h.status in (ST_CHO, ST_DANG):
                        h.status = ST_CHUA
                    self._emit_tb(h)
                self.events.put(("done", None, dict(self.counts)))

    def _set(self, h: HoSo, **kw) -> None:
        for k, v in kw.items():
            setattr(h, k, v)
        self._emit_tb(h)

    def _base_status(self, h: HoSo) -> str:
        """Giai đoạn cuối cùng đã XONG (lưu riêng ở 'done', không bị trạng thái lỗi ghi đè)."""
        st = self.store.get(h.tb).get("done", "")
        return st if st in DONE_LEVEL else ST_CHUA

    def _done_after(self, h: HoSo, stage: str) -> str:
        """Giai đoạn đã xong sau khi làm xong `stage` – không hạ mức đã ghi (chạy lẻ 1 giai đoạn trước đó)."""
        cur = self._base_status(h)
        return cur if DONE_LEVEL.get(cur, 0) > STAGE_LEVEL[stage] else STAGE_STATUS[stage]

    def _sau_thuc_thi(self, h: HoSo) -> bool:
        """Lần trước đã xác nhận «⚠ Thực thi → Trả kết quả» (mốc 'xacnhan', kể cả đã chuyển vào lịch sử khi Đã kiểm)
        mà TB chưa ✓ Xong → giai đoạn C chỉ còn mở lại hồ sơ + Trả hồ sơ (như sau_luu của Tiếp nhận).
        Chỉ xét mốc «⚠ Thực thi …» CUỐI CÙNG (vd. sau đó lại có «⚠ Thực thi → Lãnh đạo» thì không tính)."""
        fn = getattr(self.store, "mark_names", None)
        if not callable(fn):
            return False
        xs = [x for x in fn(h.tb, "xacnhan") if str(x).startswith("⚠ Thực thi")]
        return bool(xs) and xs[-1] == STEP_THUCTHI_KQ

    def _fail(self, n: int, h: HoSo, code: str, detail: str, status: str, step: str) -> None:
        msg = catalog.describe(code) + (f" ({detail})" if detail else "")
        h.errors.append(f"{code} – {msg.split(' – ', 1)[-1]}")
        self._set(h, status=status, step=step,
                  finished_at=f"{datetime.now():%d/%m/%Y %H:%M:%S}")
        self.store.update(h.tb, status=status, step=step, errors=h.errors[-5:], worker=f"L{n}",
                          finished_at=h.finished_at, screenshot=h.screenshot)
        self._log("⛔" if status != ST_KIEMTAY else "⚠",
                  f"L{n} TB {h.tb}: {status} ở bước «{step}» · {msg}"
                  + (f" · Ảnh lỗi: {h.screenshot}" if h.screenshot else ""))

    def _skip(self, n: int, h: HoSo, code: str, issue: str, msg: str) -> str:
        h.issues.append(Issue(code, WARN, issue, tb=h.tb))
        self._set(h, status=self._base_status(h), step="")
        with self._lock:
            self.counts["skip"] = self.counts.get("skip", 0) + 1
        self._log("⚠", f"L{n} TB {h.tb}: {code} · {msg}")
        return "skip"

    def _do_sbn(self, n: int, runner, h: HoSo) -> str:
        """Dữ liệu cũ (đã qua 2 bước, Excel không có Số biên nhận): đọc danh sách «Xử lý công việc» (CHỈ ĐỌC)
        và ghép theo họ tên chủ / người nộp + số tờ_thửa. Chỉ nhận khi đúng 1 dòng chắc chắn – không đoán.
        Trả "" nếu đã gán được Số biên nhận, ngược lại là lý do bỏ qua TB."""
        fn = getattr(runner, "rows_xu_ly", None)
        if not callable(fn):
            return "chạy Tiếp nhận trước hoặc ghi vào Excel"
        from . import parsing as P
        from . import sbn_match
        with self._sbn_lock:             # các luồng không nhận trùng 1 dòng
            got = self._sbn_rows.get(n)
            if got is None:
                self._log("ℹ", f"L{n}: đọc danh sách «Xử lý công việc» để dò Số biên nhận (chỉ đọc)…")
                got = self._sbn_rows[n] = fn()
                self._log("ℹ", f"L{n}: đọc {len(got[0])}/{got[1]} hồ sơ trong «Xử lý công việc»")
            rows, total = got
            if total > len(rows):
                return f"chỉ đọc được {len(rows)}/{total} hồ sơ trong «Xử lý công việc», không chắc"
            taken, cands = {}, []
            for x in self.ds.hoso:
                v = x.so_bien_nhan or str(self.store.get(x.tb).get("so_bien_nhan") or "")
                if v and x.tb != h.tb:
                    taken[P.norm(v)] = x.tb      # TB đã có số: giữ dòng của nó, không tranh dòng khác
                else:
                    cands.append(x)
            m = next((m for m in sbn_match.match(cands, rows, taken) if m.tb == h.tb), None)
            if m is None or m.result != sbn_match.SURE or not m.sbn:
                res = m.result if m else sbn_match.NONE
                return f"dò trong «Xử lý công việc»: {res}" + (f" – {m.note}" if m and m.note else "")
            h.so_bien_nhan = str(m.row.get("soBN") or m.sbn) if m.row else m.sbn
        self.store.update(h.tb, so_bien_nhan=h.so_bien_nhan)
        self._emit_tb(h)
        self._log("✓", f"L{n} TB {h.tb}: dò được Số biên nhận {h.so_bien_nhan} "
                       f"({sbn_match.row_label(m.row)[:140] if m.row else ''})" + (f" – {m.note}" if m.note else ""))
        return ""

    def _run_tb(self, n: int, runner, h: HoSo) -> str:
        h.errors = []
        h.finished_at = h.screenshot = ""
        if isinstance(runner, RealRunner):
            runner._last_route = ""
            people = list(h.chu) + [h.nguoi_nop or {}]
            private = {str(p.get(k) or "").strip() for p in people
                       for k in ("ho_ten", "dia_chi", "so_giay_to", "ngay_sinh")}
            private.add(h.dia_chi or "")
            masks = sorted((v for v in private if len(v) >= 4), key=len, reverse=True)

            def report_page(operation, line):
                for value in masks:
                    line = line.replace(value, "[ẩn]")
                level = "⚠" if "cảnh báo" in line.lower() or "⚠" in line else "ℹ"
                self._log(level, f"L{n} TB {h.tb}: {operation} · {line}")
            runner.report_page = report_page
        h.issues = [i for i in h.issues if i.code[:2] not in ("W-", "K-", "S-", "M-")]
        self._set(h, status=ST_DANG, worker=f"L{n}", step="Kiểm phiên")
        sbn_app = str(self.store.get(h.tb).get("so_bien_nhan") or "")   # số app đọc được sau Lưu hồ sơ
        if not h.so_bien_nhan:           # Số biên nhận VBDLIS đã cấp ở lần chạy trước (Excel để trống)
            h.so_bien_nhan = sbn_app
        here = self.here
        self._log("ℹ", f"L{n} TB {h.tb}: " + (
            f"Chạy từ màn hình đang mở · giai đoạn {here['stage']} · tác vụ {here.get('win') or 'quy trình'}"
            f" · đã tích: {', '.join(here.get('ticked') or []) or 'chưa có'}" if here else "Bắt đầu theo quy trình"))
        if here:
            if not h.so_bien_nhan and here.get("sbn"):    # số đọc trên màn hình (người dùng đã xác nhận)
                h.so_bien_nhan = str(here["sbn"])
                self.store.update(h.tb, so_bien_nhan=h.so_bien_nhan)
                self._emit_tb(h)
            runner.here = {"win": str(here.get("win") or ""),
                           "nd_ticked": "NhapDangKy" in (here.get("ticked") or ()),
                           "ds": here.get("variant") == "ds", "variant": str(here.get("variant") or "")}
        try:
            runner.begin_tb(h)
        except StepError as e:
            return self._handle(n, h, e, "Kiểm phiên", runner)
        level = DONE_LEVEL.get(self._base_status(h), 0)
        if here:
            try:
                plans = [(here["stage"], here_plan(h, here["stage"], str(here.get("win") or ""),
                                                   here.get("ticked") or (), variant=str(here.get("variant") or "")))]
            except ValueError as e:
                return self._handle(n, h, StepError("W-MANHINH", str(e)), STEP_HERE, None)
        else:
            plans = None
        if not here and "C" in self.s.stages and level == STAGE_LEVEL["C"] - 1 and not h.so_bien_nhan:
            try:
                with self._page_turn(h, "Dò số biên nhận") as admitted:
                    if not admitted:
                        self._set(h, status=self._base_status(h), step="Dừng trước «Dò số biên nhận»")
                        return "stopped"
                    why = self._do_sbn(n, runner, h)
            except StepError as e:
                return self._handle(n, h, e, "Dò số biên nhận", None)
            if why:
                return self._skip(n, h, "W-SBN-THIEU", f"TB {h.tb}: chưa có Số biên nhận – {why}",
                                  f"bỏ qua – chưa có Số biên nhận ({why}); dùng «Dò số biên nhận» để chọn tay")
        if plans is None:
            plans = [(st, None) for st in self.s.stages]
        ran_b = False
        for stage, steps in plans:
            idx = STAGE_LEVEL[stage]
            self._context.step = (stage, "", None)
            if stage == "C" and ran_b and not here and getattr(runner, "CHO_LD", False):
                # vừa chuyển Lãnh đạo: hồ sơ chưa về «Xử lý công việc» → dừng ở ◐, lượt sau tự làm 5 tác vụ
                self._log("ℹ", f"L{n} TB {h.tb}: đã chuyển Lãnh đạo – chờ ký, lượt chạy sau làm 5 tác vụ")
                break
            if here:
                pass                     # người dùng đã mở đúng bước trên VBDLIS → không xét giai đoạn đã xong / còn thiếu
            elif level >= idx:
                self._log("ℹ", f"L{n} TB {h.tb}: Bỏ qua {STAGE_NAME[stage]} · đã hoàn thành ở lượt trước")
                continue
            elif level < idx - 1:
                prev = STAGE_NAME.get('ABC'[idx - 2], '')
                if stage == "B" and not h.so_bien_nhan:
                    # chỉ chọn Nhập đơn mà TB chưa qua Tiếp nhận (chưa có Số biên nhận): không tạo hồ sơ mới
                    return self._skip(n, h, "W-SBN-THIEU", f"TB {h.tb}: chưa có Số biên nhận – chưa qua {prev}",
                                      f"bỏ qua – chưa có Số biên nhận (chưa qua {prev}); chỉ chạy Nhập đơn thì app "
                                      "không tạo hồ sơ mới – chọn cả Tiếp nhận, hoặc ghi Số biên nhận (15 số) vào "
                                      "Excel và đặt Trạng thái")
                return self._skip(n, h, "W-THIEUBUOC", f"TB {h.tb}: chưa qua giai đoạn trước {prev}",
                                  f"bỏ qua – chưa qua {prev} (đã làm trên VBDLIS thì đặt Trạng thái ở ô «Hồ sơ đang chọn»)")
            sau_luu = stage == "A" and bool(sbn_app) and h.so_bien_nhan == sbn_app
            sau_tt = stage == "C" and not here and self._sau_thuc_thi(h)
            if sau_tt:
                self._log("ℹ", f"L{n} TB {h.tb}: đã Thực thi → Trả kết quả ở lần trước – chỉ còn Trả hồ sơ")
            for step, mcode in (steps if steps is not None else plan_steps(h, stage, sau_luu, sau_thuc_thi=sau_tt)):
                self._context.step = (stage, step, 1)
                self._pause.wait()
                if self._stop.is_set():
                    self._set(h, status=self._base_status(h), step=f"Dừng trước «{step}»")
                    return "stopped"
                if mcode and self.s.dry_run:
                    self._set(h, status=ST_CHAYTHU, step=f"Dừng trước «{step}»",
                              finished_at=f"{datetime.now():%d/%m/%Y %H:%M:%S}")
                    self._log("◇", f"L{n} TB {h.tb}: chạy thử dừng trước «{step}»")
                    with self._lock:
                        self.counts["ok"] += 1
                    return "ok"
                self._set(h, step=f"{STAGE_NAME[stage]}: {step}")
                runner._wait_captcha = lambda detail="", _n=n, _r=runner, _h=h, _st=step: self.wait_for_captcha(
                    _n, _r, _h, _st, detail)
                has_cap = getattr(runner, "has_captcha", None)
                if callable(has_cap) and has_cap():
                    if not self.wait_for_captcha(n, runner, h, step):
                        return "stopped"
                    self._set(h, step=f"{STAGE_NAME[stage]}: {step}")
                attempt = 0
                pre = getattr(runner, "precheck", None)
                ready = getattr(getattr(runner, "sess", None), "manual_input_ready", None)
                wait_for_hand = False
                while True:
                    if wait_for_hand:
                        if not self.wait_for_captcha(n, runner, h, step, manual_only=True):
                            return "stopped"
                        self._set(h, step=f"{STAGE_NAME[stage]}: {step}")
                        wait_for_hand = False
                    pressed = False
                    self._context.step = (stage, step, attempt + 1)
                    try:
                        with self._page_turn(h, step) as admitted:
                            if not admitted:
                                self._set(h, status=self._base_status(h), step=f"Dừng trước «{step}»")
                                return "stopped"
                            if callable(ready) and ready() is not True:
                                wait_for_hand = True
                                continue
                            began = time.monotonic()
                            self._log("ℹ", f"L{n} TB {h.tb}: {stage} · {step} · bắt đầu lần {attempt + 1}")
                            if mcode and callable(pre) and pre(h, stage, step):
                                self._log("✓", f"L{n} TB {h.tb}: «{step}» đã làm trước đó – bỏ qua")
                                break
                            if mcode:
                                self.store.mark(h.tb, "bam", step)
                                pressed = True
                            res = runner.do(h, stage, step, attempt)
                        sbn = res.get("so_bien_nhan") if isinstance(res, dict) else None
                        if sbn:                  # Bắc Lũng: VBDLIS cấp Số biên nhận lúc Lưu hồ sơ → ghi lại ngay
                            h.so_bien_nhan = str(sbn)
                            self.store.update(h.tb, so_bien_nhan=h.so_bien_nhan)
                            self._emit_tb(h)
                            self._log("✓", f"L{n} TB {h.tb}: Số biên nhận {h.so_bien_nhan}")
                        note = res.get("note") if isinstance(res, dict) else None
                        if note:
                            self._log("ℹ", f"L{n} TB {h.tb}: {note}")
                        warn = res.get("warn") if isinstance(res, dict) else None
                        if warn:                 # ghi chú vào TB (cột lỗi/ghi chú) rồi làm tiếp
                            h.issues.append(Issue(res.get("warn_code") or "W-GHICHU", WARN, warn, tb=h.tb, where=step))
                            self._emit_tb(h)
                        if mcode:
                            self.store.mark(h.tb, "xacnhan", step)
                        self._log("✓", f"L{n} TB {h.tb}: {step} · hoàn thành sau {time.monotonic() - began:.2f} s")
                        if self._stop.is_set():
                            return "stopped"
                        break
                    except StepError as e:
                        self.events.put(("step_issue", n, (h.tb, h.step, e.code)))
                        screen = runner.screen_summary() if isinstance(runner, RealRunner) else ""
                        evidence = " · ".join(x for x in (e.operation, e.detail, screen) if x)
                        self._log("⚠", f"L{n} TB {h.tb}: {stage} · {step} · lần {attempt + 1} · "
                                  f"{e.code} sau {time.monotonic() - began:.2f} s · {evidence}")
                        if mcode and pressed and getattr(e, "safe", False):   # trang không lưu gì, cửa sổ đã đóng → không khoá M
                            self.store.drop_bam(h.tb, step, e.code)
                            pressed = False
                        if mcode and pressed and e.code[:2] != "M-":   # lỗi trước khi bấm → không khoá M
                            e = StepError(mcode, f"{e.code} sau khi bấm «{step}» · {evidence}")
                        act = catalog.action_of(e.code)
                        if act == "wait_captcha" and self._stop.is_set():
                            # đã bấm Dừng khi đang chờ CAPTCHA (vd. Lưu kho, chưa bấm «Cập nhật»): dừng luôn, không gọi
                            # AI giải lại; mốc «đã bấm» đã gỡ (safe) → lượt sau làm lại bước này
                            self._set(h, status=self._base_status(h), step=f"Dừng khi chờ CAPTCHA ({step})")
                            return "stopped"
                        if act == "wait_captcha":
                            if not self.wait_for_captcha(n, runner, h, step, e.detail):
                                return "stopped"
                            self._set(h, step=f"{STAGE_NAME[stage]}: {step}")
                            continue
                        if act == "retry" and attempt < catalog.MAX_RETRY and not self._stop.is_set():
                            attempt += 1
                            self._log("↻", f"L{n} TB {h.tb}: {e.code} – thử lại lần {attempt}")
                            continue
                        if act in ("warn", "skip_thua"):
                            h.issues.append(Issue(e.code, WARN, f"{catalog.describe(e.code)} · {e.detail}", tb=h.tb, where=step))
                            self._emit_tb(h)
                            self._log("⚠", f"L{n} TB {h.tb}: {e.code} – {catalog.ACTION_VI[act].lower()}")
                            break
                        if e.code == "W-KETISO-TAY" and not pressed:
                            # Cài đặt để Kết ISO làm tay: dừng TB TRƯỚC khi bấm Kết ISO, giữ trạng thái (không lỗi, không
                            # khoá); Kết ISO tay xong (ô «Đã xử lý» tích) → lượt sau precheck bỏ qua bước này, làm tiếp
                            return self._skip(n, h, "W-KETISO-TAY",
                                              f"TB {h.tb}: {catalog.describe('W-KETISO-TAY')}",
                                              "bỏ qua – Kết ISO làm tay (Cài đặt bỏ «Tự Kết ISO»): Kết ISO trên VBDLIS "
                                              "rồi chạy lại, app tự bỏ qua bước đã tích")
                        if e.code == "W-SBN-THIEU" and not pressed:
                            return self._skip(n, h, "W-SBN-THIEU",
                                              f"TB {h.tb}: chưa có Số biên nhận – {e.detail or 'chưa qua Tiếp nhận'}",
                                              "bỏ qua – chưa có Số biên nhận: chạy Tiếp nhận trước hoặc ghi Số biên "
                                              "nhận (15 số) vào Excel")
                        if stage == "C" and not here and e.code == "W-KHONGTHAYHS" and step == STEP_MO_LAI_TRA:
                            # đã Thực thi → Trả kết quả mà không thấy hồ sơ để Trả: có thể đã trả (tay / lần trước) →
                            # không tính lỗi, người dùng kiểm trên VBDLIS
                            return self._skip(n, h, "W-KHONGTHAYHS",
                                              f"TB {h.tb}: không thấy hồ sơ ở «Xử lý công việc» để Trả hồ sơ – có thể "
                                              "đã trả rồi; kiểm trên VBDLIS, đã trả thì đặt Trạng thái ✓ Xong",
                                              "bỏ qua – không thấy hồ sơ để Trả hồ sơ (có thể đã trả) – kiểm trên VBDLIS")
                        if stage == "C" and not here and e.code == "W-KHONGTHAYHS":
                            # chưa thấy hồ sơ ở «Xử lý công việc»: thường là Lãnh đạo chưa ký / chưa chuyển về →
                            # giữ ◐, không tính lỗi, lượt sau tự thử lại
                            return self._skip(n, h, "W-CHOHOSO-LD",
                                              f"TB {h.tb}: chưa thấy hồ sơ ở «Xử lý công việc» – có thể Lãnh đạo chưa "
                                              "ký / chưa chuyển về, hoặc sai Số biên nhận",
                                              "bỏ qua – chưa thấy hồ sơ ở «Xử lý công việc» (đang chờ Lãnh đạo ký?)")
                        return self._handle(n, h, e, step, runner)
            if here and here.get("win"):
                # chỉ làm 1 tác vụ đang mở → giai đoạn chưa xong, không ghi «đã xong»
                self.store.update(h.tb, status=self._base_status(h), step="", worker=f"L{n}")
                self._log("✓", f"L{n} TB {h.tb}: xong tác vụ «{WIN_NAME.get(here['win'], here['win'])}» "
                               "trên màn hình đang mở")
                continue
            level = max(level, idx)
            ran_b = ran_b or stage == "B"
            self.store.update(h.tb, status=STAGE_STATUS[stage], done=self._done_after(h, stage), step="", worker=f"L{n}")
            if stage != plans[-1][0]:  # R9: only emit for intermediate stages; last stage uses line below
                self._set(h, status=STAGE_STATUS[stage], step="")
        self._set(h, status=self._base_status(h), step="", finished_at=f"{datetime.now():%d/%m/%Y %H:%M:%S}")
        self._log("✓", f"L{n} TB {h.tb}: {h.status}")
        with self._lock:
            self.counts["ok"] += 1
        return "ok"

    def _handle(self, n: int, h: HoSo, e: StepError, step: str, runner) -> str:
        act = catalog.action_of(e.code)
        if runner is not None and self.shot_dir:
            import os
            try:
                h.screenshot = runner.screenshot(os.path.join(self.shot_dir, f"TB{h.tb}_{datetime.now():%Y%m%d_%H%M%S_%f}.png"))
            except Exception as exc:
                h.screenshot = ""
                self._log("⚠", f"L{n} TB {h.tb}: Không chụp được ảnh ở «{step}» ({type(exc).__name__})")
        if act == "lock_M":
            self._fail(n, h, e.code, e.detail, ST_KIEMTAY, step)
            with self._lock:
                self.counts["lock"] += 1
            return "lock"
        if act == "stop_worker":
            if e.code in REQUEUE_CODES and not self.store.pending_marks(h.tb):
                h.errors.append(catalog.describe(e.code))
                self._set(h, status=ST_CHO, step="Chờ luồng khác", worker="")
                self.q.put(h)
                self._log("⛔", f"L{n} TB {h.tb}: {e.code} ở «{step}» · {e.detail} · trả lại hàng đợi")
                return "stop_worker"
            else:
                self._fail(n, h, e.code, e.detail, ST_LOI, step)
                with self._lock:  # R7: count the permanent fail
                    self.counts["fail"] += 1
                return "fail_stop"  # R8: distinct code so _worker includes TB in finished
        self._fail(n, h, e.code, e.detail, ST_LOI, step)
        with self._lock:
            self.counts["fail"] += 1
        return "fail_soft" if e.code in NO_BREAKER else "fail"
