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
from datetime import datetime

from . import catalog, config
from .models import (ST_CHAYTHU, ST_CHO, ST_CHUA, ST_CHUYENLD, ST_DANG, ST_KIEMTAY, ST_LOI,
                     ST_TIEPNHAN, ST_XONG, WARN, Dataset, HoSo, Issue)

STAGE_STATUS = {"A": ST_TIEPNHAN, "B": ST_CHUYENLD, "C": ST_XONG}
STAGE_NAME = {"A": "Tiếp nhận", "B": "Nhập đơn", "C": "Hoàn tất"}
DONE_LEVEL = {ST_TIEPNHAN: 1, ST_CHUYENLD: 2, ST_XONG: 3}
STAGE_LEVEL = {"A": 1, "B": 2, "C": 3}
# Giai đoạn C (Quy trình 5 tác vụ): bước ⚠ → mã tác vụ; ô «Đã xử lý» đã tích thì bỏ qua bước đó
# (theo tiện ích 1.22.3: Lưu lại Nhập đơn KHÔNG bấm Hoàn tất – chỉ Sửa thửa → Lưu → Lưu thông tin đăng ký → Đóng)
QT_CODE_C = {"⚠ Lưu lại Nhập đơn": "NhapDangKy", "⚠ Cập nhật dữ liệu pháp lý": "CapNhatDuLieuPhapLy",
             "⚠ Giấy tờ đính kèm": "GiayToDinhKem", "⚠ Lưu kho hồ sơ quét": "LuuKhoHoSoQuet", "⚠ Kết ISO": "KetISO"}
REQUEUE_CODES = {"S-DANGXUAT", "K-CRASH"}
# TB thiếu file / chưa tới lượt: tạm hoãn nhưng không tính vào cầu dao 5 TB lỗi liền (W-5TB-LIEN)
NO_BREAKER = {"W-THIEUFILE", "W-KHONGTHAYHS"}
# Chạy lẻ ở màn hình đang mở (như tiện ích): Quy trình xử lý → giai đoạn; cửa sổ tác vụ đang mở → chỉ làm tác vụ đó
C5_CODES = frozenset(QT_CODE_C.values())
VARIANT_STAGE = {"tn": "A", "cv": "B", "kq": "C", "ds": "C"}     # ds = danh sách, app tự bấm Xử lý hồ sơ
VARIANT_NAME = {"tn": "Tiếp nhận hồ sơ", "cv": "Chuyên viên – 2 tác vụ (Nhập đơn)",
                "kq": "Chuyên viên – 5 tác vụ (Hoàn tất)", "tra": "Trả hồ sơ",
                "ds": "Danh sách Xử lý công việc – app bấm «Xử lý hồ sơ» rồi làm 5 tác vụ", "la": "Quy trình lạ", "": "(không có)"}
WIN_NAME = {"NhapDangKy": "Nhập đơn đăng ký", "GiayToDinhKem": "Giấy tờ đính kèm",
            "CapNhatDuLieuPhapLy": "Cập nhật dữ liệu pháp lý", "LuuKhoHoSoQuet": "Lưu kho hồ sơ quét",
            "KetISO": "Kết ISO", "TraHoSo": "Trả hồ sơ", "khac": "cửa sổ app không nhận ra", "": ""}


class StepError(Exception):
    # safe=True: lỗi sau khi đã bấm nhưng trang KHÔNG lưu gì (vd. Giấy tờ đính kèm báo tập tin chưa ký số, app đã đóng cửa sổ)
    # → không khoá TB (M-), gỡ dấu «đã bấm» để lượt sau làm lại bước này
    def __init__(self, code: str, detail: str = "", safe: bool = False):
        super().__init__(f"{code} {detail}".strip())
        self.code, self.detail, self.safe = code, detail, safe


STEP_DA_CO_SBN = "Đã có Số biên nhận – bỏ qua Tiếp nhận"
STEP_MO_LAI_HS = "Mở lại hồ sơ đã lưu"
STEP_HERE = "Kiểm hồ sơ đang mở trên màn hình"
STEP_DOICHIEU = "Đối chiếu chủ sử dụng, số thửa (Nhập đăng ký – chỉ xem)"
STEP_SO_THU_TU = "⚠ Lấy Số thứ tự hồ sơ"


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
    elif variant == "tra":
        why = "Hồ sơ đang ở bước Trả hồ sơ – app chưa làm bước này"
    elif not out["stage"]:
        codes = ", ".join(str(t.get("code", "")) for t in tasks) or "trống"
        why = (f"Quy trình xử lý có tác vụ app không làm ({codes}) – app làm Tiếp nhận, "
               "Nhập đơn (2 tác vụ), Hoàn tất (5 tác vụ)")
    elif win == "khac":
        why = "Đang mở 1 cửa sổ app không nhận ra – đóng nó (để lại Quy trình xử lý) rồi bấm lại"
    elif not sbn:
        why = (f"Không thấy đúng 1 dòng hồ sơ đang chọn (đang chọn {sc.get('selCount', 0)}) – mở Quy trình từ "
               "danh sách Xử lý công việc để app biết hồ sơ nào")
    else:
        why = ""
    out["problem"] = why
    return out


def here_plan(h: HoSo, stage: str, win: str = "", ticked=()) -> list[tuple[str, str | None]]:
    """Các bước khi chạy ở màn hình đang mở. Có cửa sổ tác vụ → chỉ làm tác vụ đó (không chuyển bước);
    chỉ có Quy trình xử lý → làm hết giai đoạn (bỏ bước tìm hồ sơ). Không làm được → ValueError(lý do).
    ticked = mã tác vụ đã tích «Đã xử lý» trên Quy trình: Nhập đăng ký đã tích → không nhập lại (trùng chủ/thửa)."""
    first = [(STEP_HERE, None)]
    ticked = set(ticked or ())
    wname = WIN_NAME.get(win, win)
    if stage == "C":
        full = plan_steps(h, "C")
        if win:
            st = [(x, m) for x, m in full if QT_CODE_C.get(x) == win]
            if not st:
                raise ValueError(f"Cửa sổ «{wname}» không thuộc 5 tác vụ – đóng nó (để lại Quy trình xử lý) rồi bấm lại")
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


def plan_steps(h: HoSo, stage: str, sau_luu: bool = False) -> list[tuple[str, str | None]]:
    """Các bước của 1 giai đoạn theo quy trình Xã Bắc Lũng (3 video «Nhập bước 1», «Nhập bước 2», «Bước 4»).

    Phần tử 2 = mã khóa M- nếu là nút ⚠ không hoàn tác được (chạy thử dừng trước bước đó).
    A – Tiếp nhận (video 1): Phường/Xã + Quy trình → người nộp → giấy tờ «Đơn đăng ký+GT» (TB thửa đầu đã ký số,
        tích «Giấy tờ gửi về một cửa») → Lưu (VBDLIS tự cấp Số biên nhận) → Xử lý hồ sơ (không tích «Đã xử lý») →
        Chuyển tiếp «2. Chuyên viên».
    B – Nhập đơn (video 2, tiện ích 1.22.3): tìm theo Số biên nhận → Nhập đăng ký (kiểm Mã đơn, «…» lấy Số thứ tự
        hồ sơ, thông tin đơn, chủ, thửa) → Lưu → Hoàn tất → Chuyển tiếp «3. Lãnh đạo».
    C – Hoàn tất (video 4): lưu lại Nhập đơn → Cập nhật dữ liệu pháp lý → Giấy tờ đính kèm (file đã ký số) →
        Lưu kho hồ sơ quét → Kết ISO → Chuyển tiếp «5. Trả kết quả».

    sau_luu: lần trước app đã Lưu hồ sơ (VBDLIS đã cấp Số biên nhận) nhưng Tiếp nhận chưa xong → chỉ còn mở lại
    hồ sơ, Chuyển tiếp, Thực thi (không Lưu lần nữa, cũng không nhảy sang Nhập đơn khi hồ sơ còn ở Tiếp nhận).
    """
    thua = [f"{t.get('so_to')}.{t.get('so_thua')}" for t in h.thua]
    if stage == "A":
        if h.so_bien_nhan and sau_luu:
            return [(STEP_MO_LAI_HS, None), ("Chuyển tiếp → Chuyên viên", None),
                    ("⚠ Thực thi → Chuyên viên", "M-THUCTHI")]
        if h.so_bien_nhan:
            return [(STEP_DA_CO_SBN, None)]
        return [("Mở Tiếp nhận hồ sơ", None), ("Điền Phường/Xã, Quy trình", None),
                ("Điền người nộp", None), ("Đính kèm giấy tờ", None),
                ("⚠ Lưu hồ sơ", "M-LUUHOSO"), ("Mở Xử lý hồ sơ", None),
                ("Chuyển tiếp → Chuyên viên", None), ("⚠ Thực thi → Chuyên viên", "M-THUCTHI")]
    if stage == "B":
        return ([("Tìm hồ sơ", None), ("Mở Nhập đơn đăng ký – kiểm Mã đơn", None),
                 (STEP_SO_THU_TU, "M-SOTHUTU"), ("Thông tin đơn", None)]
                + [(f"Chủ {i}", None) for i in range(1, len(h.chu) + 1)]
                + [(f"Thửa {p}", None) for p in thua]
                + [("Đối chiếu", None), ("⚠ Lưu đơn – Hoàn tất", "M-LUUHOSO"),
                   ("Chuyển tiếp → Lãnh đạo", None), ("⚠ Thực thi → Lãnh đạo", "M-THUCTHI")])
    if stage == "C":
        return [("Tìm hồ sơ thụ lý", None), ("⚠ Lưu lại Nhập đơn", "M-LUUHOSO"),
                ("⚠ Cập nhật dữ liệu pháp lý", "M-PHAPLY"), ("⚠ Giấy tờ đính kèm", "M-GIAYTO"),
                ("⚠ Lưu kho hồ sơ quét", "M-LUUKHO"), ("⚠ Kết ISO", "M-KETISO"),
                ("Chuyển tiếp → Trả kết quả", None), ("⚠ Thực thi → Trả kết quả", "M-THUCTHI")]
    return []


def ordered_scan_files(h: HoSo) -> list[dict]:
    """File của TB theo thứ tự đẩy lên: Đơn đăng ký, Giấy tờ, Thông báo từng thửa (theo thứ tự thửa),
    TBXN (dạng cũ), rồi file khác. Mỗi chỗ lấy 1 file (ưu tiên bản ký số)."""
    from . import parsing as P
    pick = P.chon_file(h.files, h.thua)
    want = [pick["ddk"], pick["gt"]] + [pick["tb"][k] for k in
                                        (f"{t.get('so_to')}.{t.get('so_thua')}" for t in h.thua) if k in pick["tb"]]
    out, seen = [], set()
    for path in want:
        f = next((x for x in h.files if x.get("path") == path), None)
        if f is not None and path not in seen:
            out.append(f)
            seen.add(path)
    tbxn = [f for f in h.files if f.get("kind") == "TBXN"]
    if tbxn:
        out.append(tbxn[0])
        seen.add(tbxn[0].get("path"))
    for f in h.files:
        if f.get("kind") not in ("DDK", "GT", "TBT", "TBXN") and f.get("path") not in seen:
            out.append(f)
    return out


# ------------------------------------------------------------------ runners

class DemoRunner:
    """Mô phỏng: không mở trang nào, chỉ ngủ và tung lỗi giả theo bảng lỗi thật."""
    FAULTS = [  # (mã, giai đoạn, tiền tố tên bước)
        ("K-TIMEOUT", "A", "Điền người nộp"),
        ("W-TOAST-LOI", "A", "Đính kèm giấy tờ"),
        ("M-LUUHOSO", "A", "⚠ Lưu hồ sơ"),
        ("W-CHONNGUOI", "A", "Chuyển tiếp"),
        ("W-MADON", "B", "Mở Nhập đơn"),
        ("W-GTTT-TONTAI", "B", "Chủ"),
        ("W-TONTAI-MOITHUA", "B", "Thửa"),
        ("W-DOICHIEU", "B", "Đối chiếu"),
        ("M-PHAPLY", "C", "⚠ Cập nhật dữ liệu pháp lý"),
        ("W-KETISO-LK3", "C", "⚠ Kết ISO"),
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

    def do(self, h: HoSo, stage: str, step: str, attempt: int) -> dict | None:
        time.sleep(random.uniform(0.15, 0.5) * self.s.demo_toc_do)
        f = self.fault
        if stage == "A" and step.startswith("⚠ Lưu hồ sơ") and not (f and f[1] == "A" and step.startswith(f[2])):
            digits = "".join(c for c in h.tb if c.isdigit()) or "0"
            return {"so_bien_nhan": f"749812026{int(digits) % 1000000:06d}"}   # VBDLIS tự cấp – giả lập
        if f and f[1] == stage and step.startswith(f[2]):
            if f[0] == "K-TIMEOUT" and attempt > 0:
                return  # lần thử lại thành công
            if f[0] not in ("K-TIMEOUT",):
                self.fault = None if catalog.action_of(f[0]) in ("warn", "skip_thua") else f
            raise StepError(f[0], f"(mô phỏng) {step}")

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

    def open(self) -> str:
        try:
            self.sess.attach()
            ok, msg = self.sess.check_login()
        except StepError:
            raise
        except Exception as e:  # chromedriver / Chrome không chạy
            raise StepError("K-CRASH", f"Không gắn được vào Chrome luồng {self.n}: {type(e).__name__}") from e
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
        try:
            return bool(fn())
        except Exception:
            return False

    def upload_scan_files(self, h: HoSo, upload_fn, wait_captcha=None) -> list[str]:
        """Đẩy lần lượt từng file theo ordered_scan_files (Đơn đăng ký, Giấy tờ, Thông báo từng thửa, TBXN).
        Nếu phát hiện CAPTCHA: engine thử AI kéo slider trước; không được thì đưa Chrome lên,
        báo «Vui lòng giải CAPTCHA» và chờ tới khi CAPTCHA biến mất hoặc người dùng bấm «Tiếp tục»,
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
                "window.__vbdBl.run(arguments[0], arguments[1]).then(cb, function (e) {"
                "  cb({ok: false, error: String((e && e.message) || e), log: []}); });", step, a)
        except StepError:
            raise
        except Exception as e:
            name = type(e).__name__
            raise StepError("K-TIMEOUT" if "Timeout" in name else "K-TRANG-LAI", f"{step}: {name}") from e
        if not isinstance(r, dict):
            raise StepError("K-TRANG-LAI", f"{step}: trang không trả kết quả")
        self.last_log = list(r.get("log") or [])
        if not r.get("ok"):
            err = str(r.get("error") or "lỗi không rõ")
            if err.startswith("CHUA_LUU:"):          # JS báo: trang không lưu gì, cửa sổ đã đóng → không khoá TB
                msg = err[len("CHUA_LUU:"):].strip()
                raise StepError(self._code_of(msg), msg[:300], safe=True)
            raise StepError(self._code_of(err), err[:300])
        return r.get("data") or {}

    @staticmethod
    def _code_of(err: str) -> str:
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
            raise StepError("W-SBN-THIEU", "chưa có Số biên nhận (chạy Tiếp nhận trước hoặc ghi vào Excel)")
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

    def _check_here(self, h: HoSo, stage: str) -> None:
        """Chạy ở màn hình đang mở: màn hình vẫn đúng hồ sơ / Quy trình / cửa sổ như lúc người dùng bấm."""
        from . import parsing as P
        here = getattr(self, "here", None)
        if not isinstance(here, dict):
            raise StepError("K-CHUAPORT", STEP_HERE)
        win = str(here.get("win") or "")
        rs = read_screen(self.detect_screen())
        if here.get("ds") and rs["variant"] == "ds" and not rs["problem"]:
            if rs["sbn"] != P.norm(h.so_bien_nhan):
                raise StepError("W-MANHINH", f"dòng đang chọn là {rs['sbn']}, không phải {h.so_bien_nhan} của TB {h.tb}")
            self._docs_giay_to(h)            # thiếu file → dừng trước khi bấm gì
            self._js("L_openWorkflow", {"soBN": h.so_bien_nhan, "waitCode": "CapNhatDuLieuPhapLy"})
            rs = read_screen(self.detect_screen())
        if rs["problem"]:
            why = rs["problem"]
        elif rs["stage"] != stage:
            why = f"Quy trình đang mở là «{VARIANT_NAME.get(rs['variant'], rs['variant'])}», khác lúc bấm"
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
        if stage == "C" and win in ("", "GiayToDinhKem", "LuuKhoHoSoQuet"):
            self._docs_giay_to(h)            # thiếu file → dừng trước khi bấm gì
        # Tiếp nhận: không tích «Đã xử lý» (video «Nhập bước 1», tiện ích 1.22.3) – Chuyển tiếp thẳng «2. Chuyên viên»

    def _doi_chieu_nd(self, h: HoSo, sbn: str) -> dict:
        """Mở Nhập đăng ký (CHỈ XEM): chủ sử dụng + số thửa (đúng tờ/thửa) trên đơn khớp dữ liệu mới làm tiếp 5 tác vụ.
        Lệch → W-DOICHIEU (chưa bấm nút ⚠ nào). Khớp → để cửa sổ mở cho «Lưu lại Nhập đơn» (đã tích thì đóng)."""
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
        here = getattr(self, "here", None)
        if self._js("QT_ticked", {"code": "NhapDangKy"}).get("checked") or not isinstance(here, dict):
            self._js("W_closeRemote")
        else:                                # «⚠ Lưu lại Nhập đơn» dùng luôn cửa sổ đang mở (đã kiểm Mã đơn)
            here.update(win="NhapDangKy", used=False, maDon=sbn)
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
        if code in ("GiayToDinhKem", "LuuKhoHoSoQuet"):
            # video «Bước 4»: tích «Đã xử lý» TRƯỚC khi mở → đã tích chưa chắc đã làm xong; mở tác vụ, xem nội dung (như tiện ích):
            # Giấy tờ đủ dòng + tập tin + «một cửa» → chỉ Đóng; Lưu kho đã có hồ sơ quét mà ô đã tích từ trước → chỉ Đóng
            return False
        return bool(r.get("checked"))       # đã tích «Đã xử lý» (lần chạy trước / làm tay) → không làm lại, như tiện ích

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
            elif step == "Điền người nộp":
                nn = h.nguoi_nop or (h.chu[0] if h.chu else {})
                if not nn.get("ho_ten"):
                    raise StepError("W-TOAST-LOI", "không có họ tên người nộp")
                self._js("A_nguoiNopBL", {"hoTen": nn["ho_ten"]})
            elif step == "Đính kèm giấy tờ":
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
            elif step == "Mở Xử lý hồ sơ":
                self._js("A_openWorkflow")
            elif step == STEP_MO_LAI_HS:     # chạy lại sau lỗi: tìm theo Số biên nhận → Quy trình xử lý (không tích – như video)
                self._tim_ho_so(h, "TiepNhan")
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
                if i == 0:          # chủ 1 = Thêm → Hộ gia đình → + Chủ hộ (Tổ dân phố theo thôn)
                    thon = self._thon(p.get("dia_chi"), h.dia_chi)
                    if not thon:
                        raise StepError("W-TOAST-LOI", f"chủ 1 ({a['hoTen']}) không có địa chỉ / thôn")
                    self._js("B_addHGD", {**a, "loaiChu": "2", "thon": thon})
                else:               # người đồng sử dụng = Thêm → Cá nhân
                    a["thon"] = self._thon(p.get("dia_chi"), h.dia_chi)   # Tổ dân phố như chủ 1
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
                self._docs_giay_to(h)            # thiếu file → dừng trước khi bấm gì
                self._tim_ho_so(h, "CapNhatDuLieuPhapLy")
            elif step.startswith("⚠ Lưu lại Nhập đơn"):
                self._open_task("B_openTask", "NhapDangKy", timeout=150, soBN=sbn)
                self._js("C_donTask", {"soBN": sbn, "dieuKienCapGiay": s.dieu_kien_cap_giay,
                                       "parcels": [{"thua": str(t.get("so_thua") or ""), "to": str(t.get("so_to") or "")}
                                                   for t in h.thua]}, timeout=240)
            elif step == "⚠ Cập nhật dữ liệu pháp lý":
                self._open_task("HT_openTask", "CapNhatDuLieuPhapLy", tickFirst=True)
                r = self._js("HT_phapLy", {"soBN": sbn}, timeout=260) or {}
                if r.get("note"):             # trang báo "Không thể cập nhật" → đã Đồng ý, tích, làm tiếp (như tiện ích)
                    return {"note": r["note"], "warn": r["note"], "warn_code": "W-PHAPLY"}
            elif step == "⚠ Giấy tờ đính kèm":
                # video «Bước 4»: tích «Đã xử lý» rồi mở; thêm dòng ĐƠN ĐĂNG KÝ / GIẤY TỜ / THÔNG BÁO THỬA bằng «Tên tài liệu» + «+»
                docs = [{"name": d["name"], "motCua": True, **self._b64(d["path"])} for d in self._docs_giay_to(h)]
                r0 = self._open_task("B_openTask", "GiayToDinhKem", tickFirst=True) or {}
                self._js("B_giayTo", {"docs": docs, "fresh": not r0.get("here")}, timeout=600 + 30 * len(docs))
            elif step == "⚠ Lưu kho hồ sơ quét":
                import os
                docs = [{"name": d["name"], "loai": d["loai"], "stem": os.path.splitext(os.path.basename(d["path"]))[0]}
                        for d in self._docs_giay_to(h)]          # như tiện ích: Đơn + Giấy tờ (nếu có) + từng TB
                was = (getattr(self, "_qt_was", None) or {}).get("LuuKhoHoSoQuet")   # ô «Đã xử lý» TRƯỚC khi app tích
                self._open_task("HT_openTask", "LuuKhoHoSoQuet", tickFirst=True)
                r = self._js("HT_luuKho", {"soBN": sbn, "docs": docs, "wasTicked": was}, timeout=600 + 30 * len(docs))
                if r.get("noParcel"):
                    raise StepError("W-TOAST-LOI", "Lưu kho: Thông tin đăng ký chưa có thửa đất")
            elif step == "⚠ Kết ISO":           # đã tick sẵn thì precheck() bỏ qua bước này trước khi tới đây
                self._open_task("HT_openTask", "KetISO")
                r = self._js("HT_ketISO", timeout=150) or {}
                if r and not r.get("autoTick"):  # không tự tích thay trang – bước Chuyển tiếp sẽ dừng (M-KETISO)
                    note = r.get("note") or "Kết ISO xong mà ô «Đã xử lý» của Kết ISO chưa tự tích – xem trên VBDLIS"
                    return {"note": note, "warn": note, "warn_code": "W-KETISO-TICK"}
            elif step.startswith("Chuyển tiếp"):
                t = self._js("HT_ticks") or {}
                need = [c for c, v in t.items() if c != "KetISO" and not v]
                if need:                         # như tiện ích: tích nốt ô «Đã xử lý» còn thiếu trước khi chuyển
                    self._js("B_ensureTicks", {"codes": need})
                if t and "KetISO" in t and not t["KetISO"]:
                    raise StepError("M-KETISO", "Kết ISO: trang chưa tự tích «Đã xử lý» – xem trên VBDLIS; "
                                                "đã Kết ISO thật thì tích tay rồi chạy lại")
                self._chuyen(s.tk_chuyen_vien, "Trả kết quả")   # cùng 1 chuyên viên
            elif step.startswith("⚠ Thực thi"):
                self._js("W_execute")
            else:
                raise StepError("K-CHUAPORT", step)
            return None
        raise StepError("K-CHUAPORT", step)

    def screenshot(self, path: str) -> str:
        return path if self.sess.screenshot(path) else ""

    def close(self) -> None:
        self.sess.detach()


# ------------------------------------------------------------------ engine

class Engine:
    def __init__(self, ds: Dataset, settings, events: queue.Queue, store, runner_cls=None, shot_dir: str = "",
                 only: set[str] | None = None, here: dict | None = None):
        self.ds, self.s, self.events, self.store = ds, settings, events, store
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
        for i in ids:
            t = threading.Thread(target=self._worker, args=(i,), name=f"luong-{i}", daemon=True)
            self.threads.append(t)
            t.start()
        if not n:
            self.events.put(("done", None, {"msg": "Không có TB nào cần chạy", **self.counts}))
        return len(jobs)

    def pause(self):
        self._pause.clear()

    def resume(self):
        self._pause.set()

    def stop(self):
        self._stop.set()
        self._pause.set()
        self.resume_captcha()

    def resume_captcha(self, n: int | None = None) -> list[int]:
        """Người dùng bấm «Tiếp tục» sau khi giải CAPTCHA trên Chrome. Trả về các luồng đã mở chờ."""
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

    def wait_for_captcha(self, n: int, runner, h: HoSo, step: str = "", detail: str = "") -> bool:
        """Phát hiện CAPTCHA → thử AI kéo slider. Không được thì đưa Chrome lên trước,
        báo «Vui lòng giải CAPTCHA», chờ tới khi CAPTCHA biến mất hoặc người dùng bấm «Tiếp tục».
        Trả về False nếu bị Dừng."""
        if self._try_ai_captcha(n, runner, h, detail or step):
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
        has_fn = getattr(runner, "has_captcha", None)
        try:
            while not self._stop.is_set():
                if ev.wait(timeout=self.captcha_poll):
                    break
                if callable(has_fn):
                    try:
                        if not has_fn():
                            break
                    except Exception:
                        pass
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
        self.events.put(("log", level, f"{datetime.now():%H:%M:%S} {msg}"))

    def _worker(self, n: int) -> None:
        runner = self.runner_cls(n, self.s, self.seed)
        try:
            try:
                me = runner.open()
                self._w(n, "chạy", f"Phiên {me}")
            except StepError as e:
                self._w(n, "lỗi", catalog.describe(e.code) + (f" ({e.detail})" if e.detail else ""))
                self._log("⛔", f"Luồng {n}: {e.code} – không bắt đầu được")
                return
            fails = 0
            while not self._stop.is_set():
                try:
                    h = self.q.get_nowait()
                except queue.Empty:
                    break
                self._w(n, "chạy", f"TB {h.tb}", h.tb)
                res = self._run_tb(n, runner, h)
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
            try:
                runner.close()
            except Exception:
                pass
            with self._lock:
                self.alive -= 1
                last = self.alive == 0
            if last:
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

    def _fail(self, n: int, h: HoSo, code: str, detail: str, status: str, step: str) -> None:
        msg = catalog.describe(code) + (f" ({detail})" if detail else "")
        h.errors.append(f"{code} – {msg.split(' – ', 1)[-1]}")
        self._set(h, status=status, step=step,
                  finished_at=f"{datetime.now():%d/%m/%Y %H:%M:%S}")
        self.store.update(h.tb, status=status, step=step, errors=h.errors[-5:], worker=f"L{n}")
        self._log("⛔" if status != ST_KIEMTAY else "⚠", f"L{n} TB {h.tb}: {code} ở bước «{step}»")

    def _skip(self, n: int, h: HoSo, code: str, issue: str, msg: str) -> str:
        h.issues.append(Issue(code, WARN, issue, tb=h.tb))
        self._set(h, status=self._base_status(h), step="")
        with self._lock:
            self.counts["skip"] = self.counts.get("skip", 0) + 1
        self._log("⚠", f"L{n} TB {h.tb}: {msg}")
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
        h.issues = [i for i in h.issues if i.code[:2] not in ("W-", "K-", "S-", "M-")]
        self._set(h, status=ST_DANG, worker=f"L{n}", step="Kiểm phiên")
        sbn_app = str(self.store.get(h.tb).get("so_bien_nhan") or "")   # số app đọc được sau Lưu hồ sơ
        if not h.so_bien_nhan:           # Số biên nhận VBDLIS đã cấp ở lần chạy trước (Excel để trống)
            h.so_bien_nhan = sbn_app
        here = self.here
        if here:
            if not h.so_bien_nhan and here.get("sbn"):    # số đọc trên màn hình (người dùng đã xác nhận)
                h.so_bien_nhan = str(here["sbn"])
                self.store.update(h.tb, so_bien_nhan=h.so_bien_nhan)
                self._emit_tb(h)
            runner.here = {"win": str(here.get("win") or ""),
                           "nd_ticked": "NhapDangKy" in (here.get("ticked") or ()),
                           "ds": here.get("variant") == "ds"}
        try:
            runner.begin_tb(h)
        except StepError as e:
            return self._handle(n, h, e, "Kiểm phiên", None)
        level = DONE_LEVEL.get(self._base_status(h), 0)
        if here:
            try:
                plans = [(here["stage"], here_plan(h, here["stage"], str(here.get("win") or ""),
                                                   here.get("ticked") or ()))]
            except ValueError as e:
                return self._handle(n, h, StepError("W-MANHINH", str(e)), STEP_HERE, None)
        else:
            plans = None
        if not here and "C" in self.s.stages and level == STAGE_LEVEL["C"] - 1 and not h.so_bien_nhan:
            try:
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
            if stage == "C" and ran_b and not here and getattr(runner, "CHO_LD", False):
                # vừa chuyển Lãnh đạo: hồ sơ chưa về «Xử lý công việc» → dừng ở ◐, lượt sau tự làm 5 tác vụ
                self._log("ℹ", f"L{n} TB {h.tb}: đã chuyển Lãnh đạo – chờ ký, lượt chạy sau làm 5 tác vụ")
                break
            if here:
                pass                     # người dùng đã mở đúng bước trên VBDLIS → không xét giai đoạn đã xong / còn thiếu
            elif level >= idx:
                continue
            elif level < idx - 1:
                prev = STAGE_NAME.get('ABC'[idx - 2], '')
                return self._skip(n, h, "W-THIEUBUOC", f"TB {h.tb}: chưa qua giai đoạn trước {prev}",
                                  f"bỏ qua – chưa qua {prev} (đã làm trên VBDLIS thì đặt Trạng thái ở ô «Hồ sơ đang chọn»)")
            sau_luu = stage == "A" and bool(sbn_app) and h.so_bien_nhan == sbn_app
            for step, mcode in (steps if steps is not None else plan_steps(h, stage, sau_luu)):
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
                while True:
                    pressed = False
                    try:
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
                        if self._stop.is_set():
                            return "stopped"
                        break
                    except StepError as e:
                        if mcode and pressed and getattr(e, "safe", False):   # trang không lưu gì, cửa sổ đã đóng → không khoá M
                            self.store.drop_bam(h.tb, step, e.code)
                            pressed = False
                        if mcode and pressed and e.code[:2] != "M-":   # lỗi trước khi bấm → không khoá M
                            e = StepError(mcode, f"{e.code} sau khi bấm «{step}»")
                        act = catalog.action_of(e.code)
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
                            h.issues.append(Issue(e.code, WARN, catalog.describe(e.code), tb=h.tb, where=step))
                            self._emit_tb(h)
                            self._log("⚠", f"L{n} TB {h.tb}: {e.code} – {catalog.ACTION_VI[act].lower()}")
                            break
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
            h.screenshot = runner.screenshot(os.path.join(self.shot_dir, f"TB{h.tb}_{datetime.now():%Y%m%d_%H%M%S}.png"))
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
                self._log("⛔", f"L{n}: {e.code} – TB {h.tb} trả lại hàng đợi")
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
