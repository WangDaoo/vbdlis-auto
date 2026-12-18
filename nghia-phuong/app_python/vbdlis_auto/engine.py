"""Bộ chạy nhiều luồng: hàng đợi TB dùng chung, mỗi luồng = 1 Chrome / 1 phiên / 1 tab."""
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
QT_CODE_C = {"⚠ Cập nhật dữ liệu pháp lý": "CapNhatDuLieuPhapLy",
             "⚠ Lưu kho hồ sơ quét": "LuuKhoHoSoQuet", "⚠ Kết ISO": "KetISO"}
REQUEUE_CODES = {"S-DANGXUAT", "K-CRASH"}
NO_BREAKER = {"W-THIEUFILE", "W-KHONGTHAYHS"}
C5_CODES = frozenset({"NhapDangKy", "GiayToDinhKem", "CapNhatDuLieuPhapLy", "LuuKhoHoSoQuet", "KetISO"})
VARIANT_STAGE = {"tn": "A", "cv": "B", "kq": "C", "tra": "C", "ds": "C"}
VARIANT_NAME = {"tn": "Tiếp nhận hồ sơ", "cv": "Chuyên viên – 2 tác vụ (Nhập đơn)",
                "kq": "Chuyên viên – 5 tác vụ (Hoàn tất)", "tra": "Trả hồ sơ (2 tác vụ)",
                "ds": "Danh sách Xử lý công việc – bấm Xử lý hồ sơ rồi làm Hoàn tất", "la": "Quy trình lạ", "": "(không có)"}
WIN_NAME = {"NhapDangKy": "Nhập đơn đăng ký", "GiayToDinhKem": "Giấy tờ đính kèm",
            "CapNhatDuLieuPhapLy": "Cập nhật dữ liệu pháp lý", "LuuKhoHoSoQuet": "Lưu kho hồ sơ quét",
            "KetISO": "Kết ISO", "TraHoSo": "Trả hồ sơ", "khac": "cửa sổ app không nhận ra", "": ""}


class StepError(Exception):
    def __init__(self, code: str, detail: str = ""):
        super().__init__(f"{code} {detail}".strip())
        self.code, self.detail = code, detail


STEP_DA_CO_SBN = "Đã có Số biên nhận – bỏ qua Tiếp nhận"
STEP_MO_LAI_HS = "Mở lại hồ sơ đã lưu"
STEP_HERE = "Kiểm hồ sơ đang mở trên màn hình"
STEP_DOICHIEU = "Đối chiếu chủ sử dụng, số thửa (Nhập đăng ký – chỉ xem)"


def qt_variant(codes) -> str:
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
    from . import parsing as P
    sc = sc or {}
    qt = sc.get("qt") or {}
    tasks = list(qt.get("tasks") or [])
    variant = qt_variant(t.get("code") for t in tasks)
    win = str(sc.get("win") or "")
    row = sc.get("row") or {}
    sbn = P.norm(row.get("soBN", "")) if sc.get("selCount") == 1 and row else ""
    if not sbn and not sc.get("rowCount"):
        sbn = P.norm(sc.get("pageSBN") or "")
    if not sc.get("qt") and not win and sc.get("selCount") == 1 and sbn:
        variant = "ds"
    out = {"variant": variant, "stage": VARIANT_STAGE.get(variant, ""), "win": win, "sbn": sbn,
           "maDon": str(sc.get("maDon") or ""), "row": row, "tasks": tasks, "problem": ""}
    jc = sc.get("jc") or {}
    if jc:
        why = f"Trang đang hiện hộp «{jc.get('title', '')} – {str(jc.get('text', ''))[:120]}» – đóng hộp đó rồi bấm lại"
    elif variant == "ds":
        why = ""
    elif not sc.get("qt"):
        why = "Chưa mở cửa sổ Quy trình xử lý – chọn hồ sơ, bấm Xử lý hồ sơ rồi bấm lại"
    elif not qt.get("settled"):
        why = "Cửa sổ Quy trình xử lý đang tải – chờ xong rồi bấm lại"
    elif variant == "tra":
        why = ""
    elif not out["stage"]:
        codes = ", ".join(str(t.get("code", "")) for t in tasks) or "trống"
        why = f"Quy trình xử lý có tác vụ app không làm ({codes})"
    elif win == "khac":
        why = "Đang mở 1 cửa sổ app không nhận ra – đóng nó rồi bấm lại"
    elif not sbn:
        why = f"Không thấy đúng 1 dòng hồ sơ đang chọn (đang chọn {sc.get('selCount', 0)})"
    else:
        why = ""
    out["problem"] = why
    return out


def here_plan(h: HoSo, stage: str, win: str = "", ticked=()) -> list[tuple[str, str | None]]:
    first = [(STEP_HERE, None)]
    ticked = set(ticked or ())
    wname = WIN_NAME.get(win, win)
    if stage == "C":
        full = plan_steps(h, "C")
        if win == "TraHoSo":
            return first + [("⚠ Trả hồ sơ", "M-TRAHOSO")]
        if win:
            st = [(x, m) for x, m in full if QT_CODE_C.get(x) == win]
            if not st:
                raise ValueError(f"Cửa sổ «{wname}» không thuộc tác vụ Hoàn tất")
            return first + st
        return first + [(STEP_DOICHIEU, None)] + full[1:]
    if stage == "B":
        full = plan_steps(h, "B")
        if "NhapDangKy" in ticked:
            if win:
                raise ValueError("Nhập đăng ký đã tích Đã xử lý – không nhập lại")
            return first + [(x, m) for x, m in full if x.startswith(("Chuyển tiếp", "⚠ Thực thi"))]
        if win == "NhapDangKy":
            i = next(k for k, (x, _) in enumerate(full) if x.startswith("Mở Nhập đơn"))
            j = next(k for k, (x, _) in enumerate(full) if x.startswith("⚠ Lưu đơn"))
            return first + full[i:j + 1]
        if win:
            raise ValueError(f"App chưa làm tác vụ «{wname}» ở bước 2 tác vụ")
        return first + full[1:]
    if stage == "A":
        if win:
            raise ValueError(f"Tiếp nhận không có tác vụ «{wname}»")
        if not h.so_bien_nhan:
            raise ValueError("Tiếp nhận: chưa biết số biên nhận của hồ sơ đang mở")
        return first + plan_steps(h, "A", sau_luu=True)[1:]
    raise ValueError("Quy trình đang mở không phải bước app làm được")


def plan_steps(h: HoSo, stage: str, sau_luu: bool = False) -> list[tuple[str, str | None]]:
    thua = [f"{t.get('so_to')}.{t.get('so_thua')}" for t in h.thua]
    if stage == "A":
        if h.so_bien_nhan and sau_luu:
            return [(STEP_MO_LAI_HS, None), ("Chuyển tiếp → Chuyên viên", None),
                    ("⚠ Thực thi → Chuyên viên", "M-THUCTHI")]
        return [("Mở Tiếp nhận hồ sơ", None), ("Điền Phường/Xã, Quy trình, SBN, Người nộp", None),
                ("Thêm thửa đầu (Tiếp nhận)", None),
                ("⚠ Lưu hồ sơ", "M-LUUHOSO"), ("Mở Xử lý hồ sơ", None),
                ("Chuyển tiếp → Chuyên viên", None), ("⚠ Thực thi → Chuyên viên", "M-THUCTHI")]
    if stage == "B":
        return ([("Tìm hồ sơ", None), ("Mở Nhập đơn đăng ký – kiểm Mã đơn", None), ("Thông tin đơn", None)]
                + [(f"Chủ {i}", None) for i in range(1, len(h.chu) + 1)]
                + [(f"Thửa {p}", None) for p in thua]
                + [("Đối chiếu", None), ("⚠ Lưu đơn – Hoàn tất", "M-LUUHOSO"),
                   ("Chuyển tiếp → Lãnh đạo", None), ("⚠ Thực thi → Lãnh đạo", "M-THUCTHI")])
    if stage == "C":
        return [("Tìm hồ sơ thụ lý", None),
                ("⚠ Cập nhật dữ liệu pháp lý", "M-PHAPLY"),
                ("⚠ Lưu kho hồ sơ quét", "M-LUUKHO"), ("⚠ Kết ISO", "M-KETISO"),
                ("Chuyển tiếp → Trả kết quả", None), ("⚠ Thực thi → Trả kết quả", "M-THUCTHI"),
                ("⚠ Trả hồ sơ", "M-TRAHOSO")]
    return []


class DemoRunner:
    FAULTS = [
        ("K-TIMEOUT", "A", "Điền Phường/Xã"),
        ("W-THUA-TONTAI", "A", "Thêm thửa đầu"),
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
        time.sleep(0.15 * self.s.demo_toc_do)
        return "bgi.demo_np"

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
        time.sleep(random.uniform(0.12, 0.35) * self.s.demo_toc_do)
        f = self.fault
        if stage == "A" and step.startswith("⚠ Lưu hồ sơ") and not (f and f[1] == "A" and step.startswith(f[2])):
            if h.so_bien_nhan:
                return {"so_bien_nhan": h.so_bien_nhan}
            t0 = h.thua[0] if h.thua else {"so_to": "1", "so_thua": h.tb}
            return {"so_bien_nhan": f"KH2959.07486.{t0.get('so_to', '1')}.{t0.get('so_thua', h.tb)}"}
        if f and f[1] == stage and step.startswith(f[2]):
            if f[0] == "K-TIMEOUT" and attempt > 0:
                return
            if f[0] not in ("K-TIMEOUT",):
                self.fault = None if catalog.action_of(f[0]) in ("warn", "skip_thua") else f
            raise StepError(f[0], f"(mô phỏng) {step}")

    def screenshot(self, path: str) -> str:
        return ""

    def close(self) -> None:
        pass


class RealRunner:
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
        except Exception as e:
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
        fn = getattr(self.sess, "solve_captcha", None)
        if not callable(fn):
            return False
        try:
            return bool(fn())
        except Exception:
            return False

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
            for _ in range(20):
                try:
                    ver = d.execute_script("return document.readyState === 'complete' ? "
                                           "(window.__vbdNp ? window.__vbdNp.version : 0) : null")
                except Exception:
                    ver = None
                if ver is not None:
                    break
                time.sleep(0.5)
            if ver is None:
                raise StepError("K-TIMEOUT", f"{step}: trang chưa tải xong, chưa thực hiện thao tác")
            if ver != np_lib.VERSION:
                d.execute_script(np_lib.JS)
            d.set_script_timeout(timeout)
            r = d.execute_async_script(
                "var cb = arguments[arguments.length - 1];"
                "window.__vbdNp.run(arguments[0], arguments[1]).then(cb, function (e) {"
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
        if "hết thời gian" in e or ("quá " in e and "giây" in e):
            return "K-TIMEOUT"
        if "không tìm thấy" in e or "không thấy" in e:
            return "K-KHONGTHAY"
        if "trang đang hiện hộp" in e or "hộp lạ" in e or "hộp thoại không mong đợi" in e:
            return "W-HOPLA"
        return "W-TOAST-LOI"

    def _need_sbn(self, h: HoSo) -> str:
        if not h.so_bien_nhan:
            raise StepError("W-SBN-THIEU", "chưa có Số biên nhận")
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
        ngay = str(p.get("ngay_sinh") or "").strip()
        if not re.fullmatch(r"\d{2}/\d{2}/\d{4}", ngay):
            ngay = ""
        return {"hoTen": p.get("ho_ten", ""), "namSinh": str(p.get("nam_sinh") or ""), "ngaySinh": ngay,
                "gioiTinhNam": p.get("gioi_tinh") == "Nam", "cccd": re.sub(r"\D", "", str(p.get("so_giay_to") or ""))}

    def _rule(self, t: dict) -> dict:
        from . import parsing as P
        if (t.get("mdsd") or "").split("+")[0].strip().upper() in ("ONT", "ODT"):
            th = t.get("thoi_han") or self.s.thoi_han_dat_o
            ng = t.get("nguon_goc") or ""
            ng = self.s.nguon_goc_dat_o if ng in ("", P.NGUON_GOC_DAT_O) else ng
        else:
            th = t.get("thoi_han") or ""
            th = self.s.thoi_han_nn if th in ("", P.THOI_HAN_MAC_DINH) else th
            # Quy tắc 3.6.0 Xã Nghĩa Phương: đất nông nghiệp chỉ dùng duy nhất 1 nguồn gốc (value "3")
            ng = self.s.nguon_goc_nn or "3"
        return {"thoiHan": th, "nguonGoc": ng}

    def rows_xu_ly(self) -> tuple[list[dict], int]:
        self._goto("dc/Home/XuLyCongViec")
        data = self._js("L_rows", {}, timeout=300)
        rows = list(data.get("rows") or [])
        return rows, int(data.get("total") or len(rows))

    def detect_screen(self) -> dict:
        return self._js("SCR_detect", {}, timeout=60)

    def _check_here(self, h: HoSo, stage: str) -> None:
        from . import parsing as P
        here = getattr(self, "here", None)
        if not isinstance(here, dict):
            raise StepError("K-CHUAPORT", STEP_HERE)
        win = str(here.get("win") or "")
        rs = read_screen(self.detect_screen())
        if here.get("ds") and rs["variant"] == "ds" and not rs["problem"]:
            if rs["sbn"] != P.norm(h.so_bien_nhan):
                raise StepError("W-MANHINH", f"dòng đang chọn là {rs['sbn']}, không phải {h.so_bien_nhan}")
            self._docs_giay_to(h)
            self._js("L_openWorkflow", {"soBN": h.so_bien_nhan, "waitCode": "CapNhatDuLieuPhapLy"})
            rs = read_screen(self.detect_screen())
        if rs["problem"]:
            why = rs["problem"]
        elif rs["stage"] != stage:
            why = f"Quy trình đang mở là «{VARIANT_NAME.get(rs['variant'], rs['variant'])}», khác lúc bấm"
        elif rs["win"] != win:
            why = f"cửa sổ đang mở khác lúc bấm"
        elif rs["sbn"] != P.norm(h.so_bien_nhan):
            why = f"hồ sơ đang mở là {rs['sbn']}, không phải {h.so_bien_nhan}"
        elif stage == "B" and not here.get("nd_ticked") and any(
                t.get("code") == "NhapDangKy" and t.get("checked") for t in rs["tasks"]):
            why = "Nhập đăng ký đã tích Đã xử lý"
        else:
            why = ""
        if why:
            raise StepError("W-MANHINH", why)
        here["maDon"], here["used"] = rs["maDon"], False
        if stage == "C" and win in ("", "GiayToDinhKem", "LuuKhoHoSoQuet"):
            self._docs_giay_to(h)
        if stage == "A":
            self._js("B_ensureTicks", {"codes": ["TiepNhan"]})

    def _doi_chieu_nd(self, h: HoSo, sbn: str) -> dict:
        from . import parsing as P
        rs = read_screen(self.detect_screen())
        if rs["problem"] or rs["stage"] != "C":
            raise StepError("W-MANHINH", rs["problem"] or "không còn ở Quy trình xử lý 5 tác vụ")
        if rs["sbn"] != P.norm(sbn):
            raise StepError("W-MANHINH", f"hồ sơ đang mở là {rs['sbn']}, không phải {sbn}")
        if rs["win"] == "NhapDangKy":
            if P.norm(rs["maDon"]) != P.norm(sbn):
                raise StepError("W-MADON", f"Mã đơn «{rs['maDon'] or 'trống'}» khác số biên nhận {sbn}")
        elif rs["win"]:
            raise StepError("W-MANHINH", f"đang mở cửa sổ «{WIN_NAME.get(rs['win'], rs['win'])}»")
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
        else:
            here.update(win="NhapDangKy", used=False, maDon=sbn)
        return {"note": f"đối chiếu khớp: {len(h.chu)} chủ sử dụng, {cnt} thửa"
                        + (" – lưu ý: " + "; ".join(warn)[:200] if warn else "")}

    def _open_task(self, js_step: str, code: str, timeout: int = 300, **args) -> dict:
        here = getattr(self, "here", None)
        if isinstance(here, dict) and here.get("win") == code and not here.get("used"):
            here["used"] = True
            sbn = args.get("soBN")
            if code == "NhapDangKy" and sbn:
                from . import parsing as P
                md = str(here.get("maDon") or "")
                if P.norm(md) != P.norm(sbn):
                    raise StepError("W-MADON", f"Mã đơn «{md or 'trống'}» khác số biên nhận {sbn}")
            return {}
        return self._js(js_step, {"code": code, **args}, timeout=timeout)

    def _tim_ho_so(self, h: HoSo, wait_code: str) -> None:
        sbn = self._need_sbn(h)
        self._goto("dc/Home/XuLyCongViec")
        r = self._js("L_search", {"soBN": sbn})
        if not r.get("found"):
            raise StepError("W-KHONGTHAYHS", f"không thấy hồ sơ {sbn} trong Xử lý công việc")
        self._js("L_openWorkflow", {"soBN": sbn, "waitCode": wait_code})

    def refresh_transfer(self, h: HoSo, stage: str, attempt: int) -> None:
        """Tải lại đúng bước trước khi chọn người nhận. Không lưu, không thực thi."""
        self._need_sbn(h)
        try:
            self._driver().refresh()
        except Exception as exc:
            raise StepError("K-TIMEOUT", f"Tải lại trang: {type(exc).__name__}") from exc
        self.begin_after_refresh()
        self._tim_ho_so(h, {"A":"TiepNhan", "B":"NhapDangKy", "C":"CapNhatDuLieuPhapLy"}[stage])
        ticks = self._js("HT_ticks") or {}
        expected = {"A":{"TiepNhan"}, "B":{"NhapDangKy", "GiayToDinhKem"}, "C":C5_CODES}[stage]
        if set(ticks) != expected:
            raise StepError("W-DOICHIEU", "Quy trình sau tải lại khác bước đang làm")
        if stage == "A" and not ticks.get("TiepNhan"):
            ticks = (self._js("B_ensureTicks", {"codes":["TiepNhan"]}) or {}).get("ticks", {})
        if not all(ticks.get(k) for k in expected):
            raise StepError("W-DOICHIEU", "Tải lại xong còn tác vụ chưa được xác nhận")

    def begin_after_refresh(self) -> None:
        ok, msg = self.sess.check_login()
        if not ok:
            raise StepError("S-DANGXUAT", str(msg))

    def _chuyen(self, user: str, expect: str) -> None:
        if not (user or "").strip():
            raise StepError("W-CHONNGUOI", f"Chưa điền tài khoản nhận cho bước «{expect}» ở Cài đặt")
        self._js("W_chuyenTiep", {"username": user, "expectActivity": expect})

    def _docs_giay_to(self, h: HoSo) -> list[dict]:
        """Nghĩa Phương: 2 file đã ký số cho Lưu kho hồ sơ quét: DDK + TBXN."""
        from . import parsing as P
        pick = P.chon_file(h.files, h.thua)
        if pick["thieu"]:
            raise StepError("W-THIEUFILE", "; ".join(pick["thieu"]))
        return [
            {"name": self.s.loai_hsq_don or "Đơn đăng ký", "path": pick["ddk"],
             "loai": self.s.loai_hsq_don or "Đơn đăng ký"},
            {"name": self.s.loai_hsq_thong_bao or "Thông báo xác nhận kết quả đăng ký", "path": pick["tbxn"],
             "loai": self.s.loai_hsq_thong_bao or "Thông báo xác nhận kết quả đăng ký"},
        ]

    def precheck(self, h: HoSo, stage: str, step: str) -> bool:
        code = QT_CODE_C.get(step) if stage == "C" else None
        if not code:
            return False
        r = self._js("QT_ticked", {"code": code})
        if not r.get("found"):
            raise StepError("K-KHONGTHAY", f"Không thấy tác vụ {step.lstrip('⚠ ')}")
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
                sbn = self._need_sbn(h)
                nn = h.nguoi_nop or (h.chu[0] if h.chu else {})
                if not nn.get("ho_ten"):
                    raise StepError("W-TOAST-LOI", "không có họ tên người nộp")
                self._js("A_fill", {
                    "xaId": s.phuong_xa,
                    "quyTrinh": s.quy_trinh,
                    "soBN": sbn,
                    "hoTen": nn["ho_ten"],
                    "giayChungMinh": str(nn.get("so_giay_to") or ""),
                    "diaChiNguoiNop": str(nn.get("dia_chi") or h.dia_chi or ""),
                })
                if h.dia_chi:
                    self._js("A_taiSanAddr", {"diaChi": h.dia_chi})
            elif step.startswith("Thêm thửa đầu"):
                added_any = False
                dups: list[str] = []
                for t in h.thua:
                    r = self._js("A_addThua", {
                        "thua": str(t.get("so_thua")),
                        "to": str(t.get("so_to")),
                        "dienTich": str(t.get("dien_tich") or t.get("dien_tich_raw") or ""),
                        "diaChi": str(t.get("dia_chi") or h.dia_chi or ""),
                    })
                    if r.get("dupParcel"):
                        dups.append(f"{t.get('so_to')}.{t.get('so_thua')}")
                        continue
                    added_any = True
                    break
                if not added_any:
                    raise StepError("W-TRUNG-THUA-ALL", f"mọi thửa đều trùng/biến động ({', '.join(dups)})")
                if dups:
                    return {"note": f"bỏ qua thửa trùng ở Tiếp nhận: {', '.join(dups)}", "warn_code": "W-THUA-TONTAI"}
            elif step == "⚠ Lưu hồ sơ":
                self._js("A_save")
                return {"so_bien_nhan": h.so_bien_nhan}
            elif step == "Mở Xử lý hồ sơ":
                self._js("A_openWorkflow")
            elif step == STEP_MO_LAI_HS:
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
            if any("+" in str(t.get("mdsd") or "") for t in h.thua):
                raise StepError("W-DOICHIEU", "Cần xác nhận riêng mục đích cho thửa có nhiều loại đất")
            if step == STEP_HERE:
                self._check_here(h, "B")
            elif step == "Tìm hồ sơ":
                self._tim_ho_so(h, "NhapDangKy")
            elif step.startswith("Mở Nhập đơn"):
                self._open_task("B_openTask", "NhapDangKy", timeout=150, soBN=self._need_sbn(h))
            elif step == "Thông tin đơn":
                self._js("B_donInfo", {"dieuKienCapGiay": s.dieu_kien_cap_giay})
            elif step.startswith("Chủ "):
                i = int(step.split()[1]) - 1
                p = h.chu[i]
                a = self._person(p)
                if i == 0:
                    thon = self._thon(p.get("dia_chi"), h.dia_chi)
                    if not thon:
                        raise StepError("W-TOAST-LOI", f"chủ 1 ({a['hoTen']}) không có địa chỉ / thôn")
                    self._js("B_addHGD", {**a, "loaiChu": "2", "thon": thon})
                else:
                    a["thon"] = self._thon(p.get("dia_chi"), h.dia_chi)
                    r = self._js("B_addCoOwner", a)
                    if not r.get("skipped"):
                        self._js("B_saveCoOwner", a)
            elif step.startswith("Thửa "):
                key = step.split(" ", 1)[1]
                t = next(x for x in h.thua if f"{x.get('so_to')}.{x.get('so_thua')}" == key)
                if "+" in t.get("mdsd", ""):
                    raise StepError("W-DOICHIEU", f"Cần xác nhận riêng mục đích cho thửa {key}")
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
                bo = {(i.where or "").split(" ", 1)[1] for i in h.issues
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
                self._js("B_finishDK", timeout=150)
                # Nghĩa Phương: tích cả 2 tác vụ Nhập đăng ký & Giấy tờ đính kèm trước khi chuyển tiếp Lãnh đạo
                t = self._js("HT_ticks") or {}
                need = [c for c in ("NhapDangKy", "GiayToDinhKem") if c in t and not t[c]]
                if need:
                    self._js("B_ensureTicks", {"codes": need})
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
                self._docs_giay_to(h)
                self._tim_ho_so(h, "CapNhatDuLieuPhapLy")
            elif step == "⚠ Cập nhật dữ liệu pháp lý":
                self._open_task("HT_openTask", "CapNhatDuLieuPhapLy")
                r = self._js("HT_phapLy", {"soBN": sbn}, timeout=260) or {}
                if r.get("note"):
                    return {"note": r["note"], "warn": r["note"], "warn_code": "W-PHAPLY"}
            elif step == "⚠ Lưu kho hồ sơ quét":
                # Nghĩa Phương: tải thẳng 2 file DDK + TBXN đã ký số lên ngay trong Lưu kho hồ sơ quét (upload=True)
                docs = [{"moTa": d["name"], "tenGiayTo": d["name"], "loai": d["loai"], **self._b64(d["path"])}
                        for d in self._docs_giay_to(h)]
                self._open_task("HT_openTask", "LuuKhoHoSoQuet")
                r = self._js("HT_luuKho", {"soBN": sbn, "upload": True, "docs": docs}, timeout=600 + 30 * len(docs))
                if r.get("noParcel"):
                    raise StepError("W-TOAST-LOI", "Lưu kho: Thông tin đăng ký chưa có thửa đất")
            elif step == "⚠ Kết ISO":
                self._open_task("HT_openTask", "KetISO")
                r = self._js("HT_ketISO", timeout=150) or {}
                if r and not r.get("autoTick"):
                    note = r.get("note") or "Kết ISO xong mà ô Đã xử lý chưa tự tích – xem trên VBDLIS"
                    return {"note": note, "warn": note, "warn_code": "W-KETISO-TICK"}
            elif step.startswith("Chuyển tiếp"):
                t = self._js("HT_ticks") or {}
                need = [c for c, v in t.items() if c != "KetISO" and not v]
                if need:
                    self._js("B_ensureTicks", {"codes": need})
                if t and "KetISO" in t and not t["KetISO"]:
                    raise StepError("M-KETISO", "Kết ISO: trang chưa tự tích Đã xử lý")
                self._chuyen(s.tk_chuyen_vien, "Trả kết quả")
            elif step.startswith("⚠ Thực thi"):
                self._js("W_execute")
            elif step == "⚠ Trả hồ sơ":
                if not getattr(s, "tu_tra_ho_so", True):
                    return {"note": "Tắt Tự Trả hồ sơ trong Cài đặt – dừng ở bước Trả kết quả"}
                here = getattr(self, "here", None)
                if not (isinstance(here, dict) and here.get("win") == "TraHoSo"):
                    self._tim_ho_so(h, "TraHoSo")
                self._open_task("HT_openTask", "TraHoSo")
                self._js("HT_traHoSo", timeout=340)
            else:
                raise StepError("K-CHUAPORT", step)
            return None
        raise StepError("K-CHUAPORT", step)

    def screenshot(self, path: str) -> str:
        return path if self.sess.screenshot(path) else ""

    def close(self) -> None:
        self.sess.detach()


class Engine:
    def __init__(self, ds: Dataset, settings, events: queue.Queue, store, runner_cls=None, shot_dir: str = "",
                 only: set[str] | None = None, here: dict | None = None):
        self.ds, self.s, self.events, self.store = ds, settings, events, store
        self.only = set(only) if only else None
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
        self._captcha_ev: dict[int, threading.Event] = {}
        self.captcha_poll: float = 0.5
        self.threads: list[threading.Thread] = []
        self.alive = 0
        self.seed = int(time.time())
        self.counts = {"ok": 0, "fail": 0, "lock": 0}
        self.fails: dict[int, int] = {}
        self.total = 0
        self.finished = 0
        self._sbn_lock = threading.Lock()
        self._sbn_rows: dict[int, tuple[list[dict], int]] = {}

    def eligible(self) -> list[HoSo]:
        out = []
        last = STAGE_LEVEL[self.s.stages[-1]] if self.s.stages else 0
        for h in self.ds.hoso:
            if h.blocked or (self.only is not None and h.tb not in self.only):
                continue
            if h.status == ST_KIEMTAY or self.store.pending_marks(h.tb):
                continue
            if self.here is None and self.store.get(h.tb).get("hoan"):
                continue
            if self.here is None and DONE_LEVEL.get(self._base_status(h), 0) >= last:
                continue
            out.append(h)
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
        fn = getattr(runner, "try_solve_captcha", None)
        if not callable(fn):
            return False
        where = f" ({step})" if step else ""
        self._log("info", f"L{n} TB {h.tb}: phát hiện CAPTCHA{where} – AI đang giải")
        self._w(n, "chạy", "AI đang giải CAPTCHA", h.tb)
        self._set(h, step="AI đang giải CAPTCHA")
        try:
            ok = bool(fn())
        except Exception as e:
            self._log("warn", f"L{n} TB {h.tb}: AI giải CAPTCHA lỗi ({type(e).__name__})")
            return False
        if ok:
            self._log("ok", f"L{n} TB {h.tb}: AI giải CAPTCHA xong{where}")
            self._w(n, "chạy", f"TB {h.tb}", h.tb)
            return True
        self._log("warn", f"L{n} TB {h.tb}: AI không giải được CAPTCHA – đưa Chrome lên để giải tay")
        return False

    def wait_for_captcha(self, n: int, runner, h: HoSo, step: str = "", detail: str = "") -> bool:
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
        self._log("warn", f"L{n} TB {h.tb}: {msg}")
        self._w(n, "captcha", msg, h.tb)
        self._set(h, step=msg)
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
        self._log("ok", f"L{n} TB {h.tb}: Đã qua CAPTCHA – tiếp tục {ctx}".strip())
        self._w(n, "chạy", f"TB {h.tb}", h.tb)
        return True

    def _emit_tb(self, h: HoSo) -> None:
        rt_issues = [i for i in h.issues if i.code[:2] in ("W-", "K-", "S-", "M-")]
        self.events.put(("tb", h.tb, {
            "status": h.status, "step": h.step, "worker": h.worker, "finished_at": h.finished_at,
            "errors": list(h.errors), "rt_issues": rt_issues,
            "screenshot": h.screenshot, "so_bien_nhan": h.so_bien_nhan}))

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
                self._log("err", f"Luồng {n}: {e.code} – không bắt đầu được")
                return
            fails = 0
            while not self._stop.is_set():
                try:
                    h = self.q.get_nowait()
                except queue.Empty:
                    break
                self._w(n, "chạy", f"TB {h.tb}", h.tb)
                res = self._run_tb(n, runner, h)
                if res in ("ok", "fail", "fail_soft", "lock", "skip", "fail_stop"):
                    with self._lock:
                        self.finished += 1
                        done = self.finished
                    self.events.put(("progress", None, {"done": done, "total": self.total}))
                if res in ("fail", "lock", "fail_stop"):
                    fails += 1
                elif res != "fail_soft":
                    fails = 0
                self.fails[n] = fails
                if res in ("stop_worker", "fail_stop"):
                    self._w(n, "lỗi", h.errors[-1] if h.errors else "Dừng luồng")
                    return
                if fails >= catalog.CIRCUIT_BREAKER:
                    self._log("err", f"Luồng {n}: {catalog.describe('W-5TB-LIEN')}")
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
        st = self.store.get(h.tb).get("done", "")
        return st if st in DONE_LEVEL else ST_CHUA

    def _done_after(self, h: HoSo, stage: str) -> str:
        cur = self._base_status(h)
        return cur if DONE_LEVEL.get(cur, 0) > STAGE_LEVEL[stage] else STAGE_STATUS[stage]

    def _fail(self, n: int, h: HoSo, code: str, detail: str, status: str, step: str) -> None:
        msg = catalog.describe(code) + (f" ({detail})" if detail else "")
        h.errors.append(f"{code} – {msg.split(' – ', 1)[-1]}")
        self._set(h, status=status, step=step, finished_at=f"{datetime.now():%d/%m/%Y %H:%M:%S}")
        self.store.update(h.tb, status=status, step=step, errors=h.errors[-5:], worker=f"L{n}")
        self._log("err" if status != ST_KIEMTAY else "warn", f"L{n} TB {h.tb}: {code} ở bước «{step}»")

    def _skip(self, n: int, h: HoSo, code: str, issue: str, msg: str) -> str:
        h.issues.append(Issue(code, WARN, issue, tb=h.tb))
        self._set(h, status=self._base_status(h), step="")
        with self._lock:
            self.counts["skip"] = self.counts.get("skip", 0) + 1
        self._log("warn", f"L{n} TB {h.tb}: {msg}")
        return "skip"

    def _do_sbn(self, n: int, runner, h: HoSo) -> str:
        fn = getattr(runner, "rows_xu_ly", None)
        if not callable(fn):
            return "chạy Tiếp nhận trước hoặc ghi vào Excel"
        from . import parsing as P
        from . import sbn_match
        with self._sbn_lock:
            got = self._sbn_rows.get(n)
            if got is None:
                self._log("info", f"L{n}: đọc danh sách Xử lý công việc để dò Số biên nhận (chỉ đọc)…")
                got = self._sbn_rows[n] = fn()
            rows, total = got
            if total > len(rows):
                return f"chỉ đọc được {len(rows)}/{total} hồ sơ, không chắc"
            taken, cands = {}, []
            for x in self.ds.hoso:
                v = x.so_bien_nhan or str(self.store.get(x.tb).get("so_bien_nhan") or "")
                if v and x.tb != h.tb:
                    taken[P.norm(v)] = x.tb
                else:
                    cands.append(x)
            m = next((m for m in sbn_match.match(cands, rows, taken) if m.tb == h.tb), None)
            if m is None or m.result != sbn_match.SURE or not m.sbn:
                res = m.result if m else sbn_match.NONE
                return f"dò trong Xử lý công việc: {res}" + (f" – {m.note}" if m and m.note else "")
            h.so_bien_nhan = str(m.row.get("soBN") or m.sbn) if m.row else m.sbn
        self.store.update(h.tb, so_bien_nhan=h.so_bien_nhan)
        self._emit_tb(h)
        self._log("ok", f"L{n} TB {h.tb}: dò được Số biên nhận {h.so_bien_nhan}")
        return ""

    def _run_tb(self, n: int, runner, h: HoSo) -> str:
        h.errors = []
        h.issues = [i for i in h.issues if i.code[:2] not in ("W-", "K-", "S-", "M-")]
        self._set(h, status=ST_DANG, worker=f"L{n}", step="Kiểm phiên")
        sbn_app = str(self.store.get(h.tb).get("so_bien_nhan") or "")
        if not h.so_bien_nhan:
            h.so_bien_nhan = sbn_app
        here = self.here
        if here:
            if not h.so_bien_nhan and here.get("sbn"):
                h.so_bien_nhan = str(here["sbn"])
                self.store.update(h.tb, so_bien_nhan=h.so_bien_nhan)
                self._emit_tb(h)
            runner.here = {"win": str(here.get("win") or ""),
                           "nd_ticked": "NhapDangKy" in (here.get("ticked") or ()),
                           "ds": here.get("variant") == "ds"}
        for attempt in range(catalog.TIMEOUT_RETRIES + 1):
            if self._stop.is_set():
                return "stopped"
            self._pause.wait()
            if self._stop.is_set():
                return "stopped"
            try:
                runner.lookup_attempt = attempt
                runner.begin_tb(h)
                break
            except StepError as e:
                if e.code != "K-TIMEOUT" or attempt >= catalog.TIMEOUT_RETRIES:
                    return self._handle(n, h, e, "Kiểm phiên", None)
                self._log("warn", f"L{n} TB {h.tb}: kiểm phiên hết thời gian chờ, thử lại {attempt+1}/{catalog.TIMEOUT_RETRIES}")
                self._set(h, step=f"Kiểm phiên (thử lại {attempt+1}/{catalog.TIMEOUT_RETRIES})")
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
                                  f"bỏ qua – chưa có Số biên nhận ({why})")
        if plans is None:
            plans = [(st, None) for st in self.s.stages]
        ran_b = False
        for stage, steps in plans:
            idx = STAGE_LEVEL[stage]
            if stage == "C" and ran_b and not here and getattr(runner, "CHO_LD", False):
                self._log("info", f"L{n} TB {h.tb}: đã chuyển Lãnh đạo – chờ ký, lượt sau làm 5 tác vụ")
                break
            if here:
                pass
            elif level >= idx:
                continue
            elif level < idx - 1:
                prev = STAGE_NAME.get('ABC'[idx - 2], '')
                return self._skip(n, h, "W-THIEUBUOC", f"TB {h.tb}: chưa qua giai đoạn trước {prev}",
                                  f"bỏ qua – chưa qua {prev}")
            sau_luu = stage == "A" and bool(sbn_app) and h.so_bien_nhan == sbn_app
            for step, mcode in (steps if steps is not None else plan_steps(h, stage, sau_luu)):
                self._pause.wait()
                if self._stop.is_set():
                    self._set(h, status=self._base_status(h), step=f"Dừng trước «{step}»")
                    return "stopped"
                if mcode and self.s.dry_run:
                    self._set(h, status=ST_CHAYTHU, step=f"Dừng trước «{step}»",
                              finished_at=f"{datetime.now():%d/%m/%Y %H:%M:%S}")
                    self._log("info", f"L{n} TB {h.tb}: chạy thử dừng trước «{step}»")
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
                timeout_retry = False
                pre = getattr(runner, "precheck", None)
                while True:
                    pressed = False
                    try:
                        if mcode and callable(pre) and pre(h, stage, step):
                            self._log("ok", f"L{n} TB {h.tb}: «{step}» đã làm trước đó – bỏ qua")
                            break
                        if mcode:
                            self.store.mark(h.tb, "bam", step)
                            pressed = True
                        if attempt and step.startswith("Chuyển tiếp") and callable(getattr(runner,"refresh_transfer",None)):
                            self._log("warn", f"L{n} TB {h.tb}: F5 và đối chiếu {h.so_bien_nhan} trước chuyển tiếp, lần {attempt}/3")
                            runner.refresh_transfer(h,stage,attempt)
                        res = runner.do(h, stage, step, attempt)
                        sbn = res.get("so_bien_nhan") if isinstance(res, dict) else None
                        if sbn:
                            h.so_bien_nhan = str(sbn)
                            self.store.update(h.tb, so_bien_nhan=h.so_bien_nhan)
                            self._emit_tb(h)
                            self._log("ok", f"L{n} TB {h.tb}: Số biên nhận {h.so_bien_nhan}")
                        note = res.get("note") if isinstance(res, dict) else None
                        if note:
                            self._log("info", f"L{n} TB {h.tb}: {note}")
                        warn = res.get("warn") if isinstance(res, dict) else None
                        if warn:
                            h.issues.append(Issue(res.get("warn_code") or "W-GHICHU", WARN, warn, tb=h.tb, where=step))
                            self._emit_tb(h)
                        if mcode:
                            self.store.mark(h.tb, "xacnhan", step)
                        if self._stop.is_set():
                            return "stopped"
                        break
                    except StepError as e:
                        if e.code == "S-CAPTCHA" and mcode and pressed and getattr(runner, "manual_wait", False):
                            if not self.wait_for_captcha(n, runner, h, step, "S-CAPTCHA " + step):
                                return "stopped"
                            e = StepError(mcode, f"Đã chờ xác thực khi thực hiện «{step}». Cần đối chiếu trạng thái.")
                        if mcode and pressed and e.code[:2] != "M-":
                            e = StepError(mcode, f"{e.code} sau khi bấm «{step}»")
                        act = catalog.action_of(e.code)
                        if act == "wait_captcha":
                            if not self.wait_for_captcha(n, runner, h, step, e.detail):
                                return "stopped"
                            self._set(h, step=f"{STAGE_NAME[stage]}: {step}")
                            continue
                        timeout_retry = timeout_retry or e.code == "K-TIMEOUT" or (step.startswith("Chuyển tiếp") and e.code == "K-KHONGTHAY")
                        retry_limit = catalog.TIMEOUT_RETRIES if timeout_retry else catalog.MAX_RETRY
                        if act == "retry" and attempt < retry_limit and not self._stop.is_set():
                            self._pause.wait()
                            if self._stop.is_set():
                                return "stopped"
                            attempt += 1
                            self._log("warn", f"L{n} TB {h.tb}: {step} – {e.code} – thử lại {attempt}/{retry_limit}")
                            self._set(h, step=f"{STAGE_NAME[stage]}: {step} (thử lại {attempt}/{retry_limit})")
                            continue
                        if act in ("warn", "skip_thua"):
                            h.issues.append(Issue(e.code, WARN, catalog.describe(e.code), tb=h.tb, where=step))
                            self._emit_tb(h)
                            self._log("warn", f"L{n} TB {h.tb}: {e.code} – {catalog.ACTION_VI[act].lower()}")
                            break
                        if stage == "C" and not here and e.code == "W-KHONGTHAYHS":
                            return self._skip(n, h, "W-CHOHOSO-LD",
                                              f"TB {h.tb}: chưa thấy hồ sơ ở Xử lý công việc – có thể Lãnh đạo chưa ký",
                                              "bỏ qua – chưa thấy hồ sơ ở Xử lý công việc (đang chờ Lãnh đạo ký?)")
                        return self._handle(n, h, e, step, runner)
            if here and here.get("win"):
                self.store.update(h.tb, status=self._base_status(h), step="", worker=f"L{n}")
                self._log("ok", f"L{n} TB {h.tb}: xong tác vụ «{WIN_NAME.get(here['win'], here['win'])}»")
                continue
            level = max(level, idx)
            ran_b = ran_b or stage == "B"
            self.store.update(h.tb, status=STAGE_STATUS[stage], done=self._done_after(h, stage), step="", worker=f"L{n}")
            if stage != plans[-1][0]:
                self._set(h, status=STAGE_STATUS[stage], step="")
        self._set(h, status=self._base_status(h), step="", finished_at=f"{datetime.now():%d/%m/%Y %H:%M:%S}")
        self._log("ok", f"L{n} TB {h.tb}: {h.status}")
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
                self._log("err", f"L{n}: {e.code} – TB {h.tb} trả lại hàng đợi")
                return "stop_worker"
            else:
                self._fail(n, h, e.code, e.detail, ST_LOI, step)
                with self._lock:
                    self.counts["fail"] += 1
                return "fail_stop"
        self._fail(n, h, e.code, e.detail, ST_LOI, step)
        with self._lock:
            self.counts["fail"] += 1
        return "fail_soft" if e.code in NO_BREAKER else "fail"
