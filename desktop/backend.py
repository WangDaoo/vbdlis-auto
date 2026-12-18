"""Bộ nối giao diện Nghĩa Phương với dữ liệu và luồng riêng của mỗi địa bàn."""
from __future__ import annotations

import collections
import copy
import json
import logging
import os
import queue
import re
import sys
import threading
import time
from dataclasses import asdict
from datetime import datetime
from importlib import import_module
from desktop.switching import SwitchSecret, origin

from . import catalog, cdp, config, excel_io, scan_dir, validator, tao_file_mau, engine
from . import parsing as P
from .engine import DONE_LEVEL, STAGE_LEVEL, Engine
VIET_YEN = config.APP_NAME == "VbdlisAutoVietYen"
if VIET_YEN:
    QT_CODE_C = {}
else:
    from . import sbn_match
    from .engine import QT_CODE_C, VARIANT_NAME, WIN_NAME, here_plan, read_screen
from .models import (BLOCK, FIX, ST_CHAYTHU, ST_CHO, ST_CHUA, ST_CHUYENLD, ST_DANG,
                     ST_KIEMTAY, ST_TIEPNHAN, ST_XONG, WARN, Dataset, HoSo)
from .state import StateStore


# Cùng thư mục, cùng cổng. Đọc trạng thái bằng mô-đun nhẹ của Bắc Lũng.
# Bộ mở cửa sổ và WebDriver riêng của mỗi địa bàn chỉ nạp khi sử dụng.
chrome = import_module("bac-lung.app_python.vbdlis_auto.chrome")


def launch_chrome(n, settings):
    from .chrome import launch
    if getattr(sys, "frozen", False) and not chrome.find_chrome_exe(settings.chrome_path):
        from desktop.portable import managed_chrome
        settings = copy.copy(settings)
        try:
            settings.chrome_path = managed_chrome()
        except RuntimeError as exc:
            return False, str(exc)
    return launch(n, settings)


log = logging.getLogger(config.APP_NAME)

DONE_STEPS = {ST_TIEPNHAN: 2, ST_CHUYENLD: 4, ST_XONG: 6}
FILE_KIND_LABEL = {"DDK": "Đơn đăng ký", "GT": "Giấy tờ", "TBT": "Thông báo thửa", "TBXN": "Thông báo xác nhận"}
KEY_LEVEL = {"chua": 0, "tn": 1, "ld": 2, "xong": 3}
LEVEL_KEY = {v: k for k, v in KEY_LEVEL.items()}
LEVEL_DONE = {0: "", 1: ST_TIEPNHAN, 2: ST_CHUYENLD, 3: ST_XONG}
STATUS_LABEL_KEY = {
    "chua": "Chưa làm",
    "tn": "Đã tiếp nhận",
    "ld": "Đã chuyển LĐ",
    "xong": "Xong",
    "hoan": "Tạm hoãn",
    "redo": "Làm lại từ Tiếp nhận",
}
_STRIP_SYM = re.compile(r"^[✓✔✗✖✕⛔⚠🔧◐○◇◆▶◀⏸ℹ✎⬇☰↻\s]+")
# Bỏ luôn dấu cách liền sau biểu tượng: «⚠ Lưu hồ sơ» → «Lưu hồ sơ» (không sót « Lưu hồ sơ»).
_ANY_EMOJI = re.compile(r"[\U0001F300-\U0001FAFF\u2600-\u27BF]\uFE0F?\s*")
_TB_PREFIX = re.compile(r"^TB [^:]{1,24}: ")
# Giao diện nhận ra lỗi này qua why_code, không dò theo chữ.
WHY_SCAN_DIR_MISSING = "Không thấy Thư mục PDF đã chọn - chọn lại hoặc bỏ chọn"


def _clean(text: str) -> str:
    s = _ANY_EMOJI.sub("", str(text or ""))
    return re.sub(r"\s+", " ", s).strip()


def _clean_lead(text: str) -> str:
    return _clean(_STRIP_SYM.sub("", str(text or "")))


def _strip_tb(text: str) -> str:
    return _TB_PREFIX.sub("", _clean(text))


def _short(path: str, n: int = 26) -> str:
    name = os.path.basename(os.path.normpath(path)) or path
    return name if len(name) <= n else name[:n - 1] + "..."


def _setup_logging() -> str:
    path = os.path.join(config.data_dir(), "logs", f"app_{datetime.now():%Y%m%d}.log")
    if not log.handlers:
        h = logging.FileHandler(path, encoding="utf-8")
        h.setFormatter(logging.Formatter("%(asctime)s %(levelname)s %(message)s"))
        log.addHandler(h)
        log.setLevel(logging.INFO)
    return path


def _step_pos(step: str) -> int | None:
    s = step or ""
    if s.startswith("Tiếp nhận:"):
        return 1 if any(k in s for k in ("Thực thi", "Chuyển tiếp", "Xử lý hồ sơ")) else 0
    if s.startswith("Nhập đơn:"):
        return 3 if any(k in s for k in ("Thực thi", "Chuyển tiếp")) else 2
    if s.startswith(("Hoàn tất:", "Trả hồ sơ:")):
        rest = s.split(":", 1)[1]
        return 5 if any(k in rest for k in ("Kết ISO", "Trả hồ sơ", "Chuyển tiếp", "Thực thi")) else 4
    return None


def _native_dialog(kind: str, **kw) -> str:
    """Mở hộp chọn file / thư mục chuẩn Windows bằng tkinter ẩn (trả đường dẫn thật trên ổ đĩa)."""
    import tkinter as tk
    from tkinter import filedialog
    root = tk.Tk()
    root.withdraw()
    try:
        root.attributes("-topmost", True)
    except Exception:
        pass
    try:
        if kind == "open":
            return filedialog.askopenfilename(parent=root, **kw) or ""
        if kind == "save":
            return filedialog.asksaveasfilename(parent=root, **kw) or ""
        if kind == "dir":
            return filedialog.askdirectory(parent=root, **kw) or ""
        return ""
    finally:
        try:
            root.destroy()
        except Exception:
            pass


def parse_luong(text, workers):
    if VIET_YEN:
        return list(range(1, workers + 1)), ""
    return config.parse_luong(text, workers)


class Backend:
    """Trạng thái & điều phối toàn bộ nghiệp vụ cho giao diện Web cục bộ."""

    def __init__(self, workspace, key):
        import sys
        self.module = sys.modules[__name__]
        self.workspace = workspace
        self.key = key
        self.title = workspace.areas[key]
        self.logfile = _setup_logging()
        self.settings = config.load_settings()
        self._legacy_profiles_dir = self.settings.profiles_dir
        self._legacy_mode = self.settings.mode, self.settings.dry_run
        self.settings.mode = "demo" if workspace.test_mode else "real"
        self.settings.dry_run = workspace.test_mode
        if key == "nghia-phuong" and not os.path.isfile(config.settings_path()):
            # Không kế thừa tài khoản Bắc Lũng khi chưa thiết lập Nghĩa Phương.
            self.settings.tai_khoan = ""
            self.settings.tk_chuyen_vien = ""
            self.settings.tk_lanh_dao = ""
        self.settings.profiles_dir = workspace.profiles
        self.switch_secret = SwitchSecret(workspace.root, key)
        if VIET_YEN:
            self.settings.chi_luong = ""
        self.lock = threading.RLock()
        self._dlg_lock = threading.Lock()
        self.events: queue.Queue = queue.Queue()
        self.ds: Dataset | None = None
        self._by_tb: dict[str, HoSo] = {}
        self._pending_done = False
        self.store: StateStore | None = None
        self.engine: Engine | None = None
        self.scan_info: dict = {}
        self.sessions: dict[int, tuple[str, str]] = {}
        self.workers_state: dict[int, tuple[str, str, str]] = {}
        self.hidden: dict[int, bool] = {}
        self.active_tbs: set[str] = set()
        self.prog: tuple[int, int] = (0, 0)
        self.logs: collections.deque = collections.deque(maxlen=800)
        self.err_logs: collections.deque = collections.deque(maxlen=400)
        self._profile_cache: dict[tuple[str, int], bool] = {}
        self._win_sem = threading.Semaphore(8)
        self._al_busy: set[int] = set()
        self._otp = ("", 0.0)
        self._otp_tried: dict[int, set] = collections.defaultdict(set)
        self._hud_last: dict[int, tuple] = {}
        self._hud_busy = False
        self._sse_clients: list[queue.Queue] = []
        self._sse_lock = threading.Lock()
        self._stop_bg = threading.Event()
        self._last_exports: set[str] = set()

        self._refresh_profile_cache()
        self._auto_stages()
        threading.Thread(target=self._pump_loop, name="ui-pump", daemon=True).start()
        threading.Thread(target=self._poll_chrome_loop, name="ui-poll", daemon=True).start()
        threading.Thread(target=self._hud_loop, name="ui-hud", daemon=True).start()

    # ---------------------------------------------------------------- helpers
    def _running(self) -> bool:
        return self._pending_done or (self.engine is not None and self.engine.alive > 0)

    def _run_data(self):
        # Các luồng cập nhật bản riêng, tránh để sự kiện cũ ghi đè số luồng và trạng thái mới.
        data = copy.copy(self.ds)
        data.hoso = [copy.copy(row) for row in self.ds.hoso]
        for h in data.hoso:
            h.issues = list(h.issues)
            h.errors = list(h.errors)
        return data

    def _auto_stages(self) -> None:
        self.settings.stage_c = bool(self.settings.scan_dir)

    def save_settings(self, settings):
        # Đường dẫn dùng chung chỉ thuộc giao diện mới. Giữ lựa chọn của bản chạy riêng.
        standalone = copy.copy(settings)
        standalone.profiles_dir = self._legacy_profiles_dir
        if not self.workspace.test_mode:
            standalone.mode, standalone.dry_run = self._legacy_mode
        config.save_settings(standalone)

    def _refresh_profile_cache(self) -> None:
        self._profile_cache.clear()

    def _has_profile(self, n: int) -> bool:
        root = self.settings.profiles_dir
        key = (root, n)
        if key not in self._profile_cache:
            self._profile_cache[key] = chrome.profile_status(n, self.settings)[1]
        return self._profile_cache[key]

    def _done_status(self, tb: str) -> str:
        return self.store.get(tb).get("done", "") if self.store else ""

    def _level(self, h: HoSo) -> int:
        return max(DONE_LEVEL.get(h.status, 0), DONE_LEVEL.get(self._done_status(h.tb), 0))

    def _bucket(self, h: HoSo) -> str:
        st = h.status or ST_CHUA
        if st == ST_KIEMTAY:
            return "kiemtay"
        if h.hoan and h.tb not in self.active_tbs and st != ST_DANG:
            return "hoan"
        if st == ST_XONG:
            return "xong"
        if st.startswith("✗"):
            return "loi"
        if st == ST_DANG or (st == ST_CHO and h.tb in self.active_tbs):
            return "dang"
        if h.blocked:
            return "loi"
        if st in (ST_TIEPNHAN, ST_CHUYENLD, ST_CHAYTHU):
            return "do"
        return "chua"

    def _status_key(self, h: HoSo) -> str:
        if h.hoan or (self.store and self.store.get(h.tb).get("hoan")):
            return "hoan"
        return LEVEL_KEY.get(self._level(h), "chua")

    def _resolve_target(self, h: HoSo) -> tuple[str, str]:
        if h.status != ST_KIEMTAY or not self.store:
            return "", ""
        pend = self.store.pending_marks(h.tb)
        text = "; ".join(pend)
        if "Trả hồ sơ" in text or "→ Trả kết quả" in text:
            return ST_XONG, text
        if "→ Lãnh đạo" in text:
            return ST_CHUYENLD, text
        if "→ Chuyên viên" in text or "→ Nhập đơn" in text:
            return ST_TIEPNHAN, text
        if any(k in text for k in QT_CODE_C):
            return ST_CHUYENLD, text
        rec = self.store.get(h.tb)
        step = rec.get("step") or h.step or ""
        errs = h.errors or rec.get("errors") or []
        if step.startswith("Chuyển tiếp → Trả kết quả") and any(str(e).startswith("M-KETISO") for e in errs):
            return ST_CHUYENLD, "Kết ISO (chưa tự tích Đã xử lý)"
        return "", text

    def _next_hint(self, h: HoSo, key: str) -> str:
        if h.status == ST_KIEMTAY or (self.store and self.store.pending_marks(h.tb)):
            return "Cần kiểm tra tay: mở VBDLIS xem bước đang treo rồi mở khóa hoặc đặt lại trạng thái."
        if key == "hoan":
            return "Tạm hoãn - app bỏ qua TB này tới khi đổi trạng thái."
        if key == "xong":
            return "Đã trả kết quả - app không chạy nữa."
        if h.blocked:
            return "Lỗi dữ liệu đầu vào - sửa file Excel rồi bấm Kiểm tra."
        if key == "chua":
            if h.so_bien_nhan:
                return "Lượt sau: đã có số biên nhận -> Nhập đơn -> chuyển LĐ."
            return "Lượt sau: Tiếp nhận mới -> Nhập đơn -> chuyển LĐ."
        if key == "tn":
            return "Lượt sau: Nhập đơn -> chuyển Lãnh đạo."
        txt = "Lượt sau: 5 tác vụ -> Kết ISO -> Trả kết quả."
        if not self.settings.scan_dir:
            txt += " Cần chọn Thư mục PDF."
        if not h.so_bien_nhan:
            txt += " Chưa có SBN: app tự dò (chỉ đọc)."
        return txt

    def _serialize_hoso(self, h: HoSo) -> dict:
        b = self._bucket(h)
        st_raw = h.status or ST_CHUA
        phase = b
        if b == "loi":
            phase = "excel" if h.blocked else "chay"
        elif b == "chua" and st_raw == ST_CHO:
            phase = "cho"
        elif b == "do" and st_raw == ST_CHAYTHU:
            phase = "thu"
        elif b == "do" and st_raw == ST_CHUYENLD:
            phase = "ld"
        worker = h.worker or ""
        if b == "dang":
            for n, (state, tb, _) in self.workers_state.items():
                if tb == h.tb and state in ("chạy", "captcha"):
                    worker = worker or f"L{n}"
                    if state == "captcha":
                        phase = "captcha"
                    break
        if b == "loi" and h.blocked and not st_raw.startswith("✗"):
            st_lbl = "Lỗi đầu vào"
        elif b == "dang":
            st_lbl = "Chờ xác thực" if phase == "captcha" else "Đang chạy"
        elif b == "hoan":
            st_lbl = "Tạm hoãn"
        else:
            st_lbl = _clean_lead(st_raw) or "Chưa chạy"

        done_s = DONE_STEPS.get(h.status) or DONE_STEPS.get(self._done_status(h.tb), 0)
        cur_step, cur_kind = -1, ""
        if b == "dang":
            p = _step_pos(h.step)
            cur_step = p if p is not None else done_s
            done_s = cur_step
            cur_kind = "run"
        elif b in ("loi", "kiemtay") or h.status == ST_CHAYTHU:
            if not (b == "loi" and h.blocked and not st_raw.startswith("✗")):
                cur_step = min(done_s, 5)
                cur_kind = {"loi": "err", "kiemtay": "warn"}.get(b, "run")

        probs = [_clean(e) for e in h.errors] + [
            f"{i.code} - {_strip_tb(i.message)}" for i in h.issues if i.level == BLOCK
        ]
        if not probs:
            warns = [f"{i.code} - {_strip_tb(i.message)}" for i in h.issues if i.level == WARN]
            if warns:
                prob = warns[0] + (f" (+{len(warns) - 1})" if len(warns) > 1 else "")
            else:
                fixes = sum(1 for i in h.issues if i.level == FIX)
                prob = f"Tự chuẩn hóa {fixes} chỗ" if fixes else ""
        else:
            prob = probs[0] + (f" (+{len(probs) - 1})" if len(probs) > 1 else "")

        lvl_map = {BLOCK: "BLOCK", WARN: "WARN", FIX: "FIX"}
        issues = [{
            "code": i.code,
            "level": lvl_map.get(i.level, "WARN"),
            "where": i.where or "",
            "message": _strip_tb(i.message),
        } for i in h.issues]

        marks_out = []
        if self.store:
            rec = self.store.get(h.tb)
            hist = [(m, False) for m in rec.get("marks", [])] + [(m, True) for m in rec.get("marks_done", [])]
            steps: dict[str, dict] = {}
            note = ""
            for m, old in hist:
                kind, _, rest = m.partition(":")
                name, _, when = rest.rpartition("@")
                if kind == "kiemtay":
                    note = f"{_clean(name)} ({when})"
                    continue
                e = steps.setdefault(name, {"bam": "", "xacnhan": "", "old": old})
                e[kind] = when
                e["old"] = e["old"] and old
            for name, e in steps.items():
                pend = bool(e["bam"] and not e["xacnhan"] and not e["old"])
                marks_out.append({
                    "name": _clean_lead(name),
                    "bam": e["bam"],
                    "xacnhan": e["xacnhan"],
                    "pending": pend,
                    "note": note if e["old"] else ("Đang treo - kiểm tra tay" if pend else ""),
                })

        nn = h.nguoi_nop or {}
        nn_txt = nn.get("ho_ten", "")
        if nn.get("so_giay_to"):
            nn_txt += f" ({nn['so_giay_to']})"
        kt_target, _ = self._resolve_target(h)
        key = self._status_key(h)
        return {
            "tb": h.tb,
            "sbn": h.so_bien_nhan or "",
            "dia_chi": h.dia_chi or "",
            "nguoi_nop": nn_txt,
            "ghi_chu": h.ghi_chu or "",
            "bucket": b,
            "phase": phase,
            "blocked": h.blocked,
            "run_err": bool(st_raw.startswith("✗")),
            "k_err": bool(st_raw.startswith("✗") and not h.blocked and any(e.startswith("K-") for e in h.errors)),
            "status_label": st_lbl,
            "status_key": key,
            "next_hint": self._next_hint(h, key),
            "step": _clean_lead(h.step or ""),
            "worker": worker,
            "finished_at": h.finished_at or "",
            "screenshot": h.screenshot if (h.screenshot and os.path.isfile(h.screenshot)) else "",
            "done_steps": done_s,
            "cur_step": cur_step,
            "cur_kind": cur_kind,
            "problem": prob,
            "errors": [_clean(e) for e in h.errors],
            "issues": issues,
            "marks": marks_out,
            "kt_target": _clean_lead(kt_target) if kt_target else "",
            "chu": [{
                "ho_ten": p.get("ho_ten", ""),
                "so_giay_to": p.get("so_giay_to", ""),
                "loai_giay_to": p.get("loai_giay_to", ""),
                "nam_sinh": p.get("nam_sinh", ""),
                "gioi_tinh": p.get("gioi_tinh", ""),
                "dia_chi": p.get("dia_chi", ""),
            } for p in h.chu],
            "thua": [{
                "so_to": t.get("so_to", ""),
                "so_thua": t.get("so_thua", ""),
                "dien_tich": t.get("dien_tich") or t.get("dien_tich_raw", ""),
                "mdsd": t.get("mdsd", ""),
                "mdsd_goc": t.get("mdsd_goc", ""),
                "thoi_han": t.get("thoi_han", ""),
                "nguon_goc": t.get("nguon_goc", ""),
            } for t in h.thua],
            "files": [{
                "kind": f.get("kind", ""),
                "kind_label": FILE_KIND_LABEL.get(f.get("kind", ""), f.get("kind", "PDF"))
                              + (f" {f.get('to')}_{f.get('thua')}" if f.get("kind") == "TBT" else ""),
                "signed": bool(f.get("signed")),
                "name": os.path.basename(f.get("path", "")) or f.get("path", ""),
                "path": f.get("path", ""),
                "exists": bool(f.get("path") and os.path.isfile(f["path"])),
            } for f in h.files],
        }

    def _serialize_workers(self) -> list[dict]:
        s = self.settings
        done_c, fail_c = collections.Counter(), collections.Counter()
        for h in (self.ds.hoso if self.ds else []):
            if h.worker:
                b = self._bucket(h)
                if b in ("xong", "do"):
                    done_c[h.worker] += 1
                elif b in ("loi", "kiemtay") and not h.blocked:
                    fail_c[h.worker] += 1
        chon = set(parse_luong(s.chi_luong, s.workers)[0])
        out = []
        for n in range(1, s.workers + 1):
            st, tb, note = self.workers_state.get(n, ("", "", ""))
            sst, smsg = self.sessions.get(n, ("off", "Chrome chưa mở"))
            acc = s.tai_khoan or "-"
            if sst == "ok":
                for pre in ("Đã đăng nhập ", "Phiên "):
                    if smsg.startswith(pre):
                        acc = smsg[len(pre):].split(" ")[0] or acc
            tabs = {"off": "0", "tabs": ">=2", "": "-"}.get(sst, "1")
            h = self._hoso(tb) if tb else None
            ngoai = bool(s.chi_luong and n not in chon and not st)
            if sst in ("reauth", "unconfigured", "switching", "switch_failed", "challenge", "otp"):
                disp = smsg
            elif st == "chạy" and h is not None:
                disp = _clean_lead(h.step or note or "Đang làm")
            elif st == "captcha":
                disp = _clean_lead(note or "Vui lòng giải CAPTCHA")
            elif st == "lỗi":
                disp = _clean_lead(note or "Lỗi luồng")
            elif ngoai:
                disp = "Ngoài danh sách chỉ chạy luồng"
            else:
                disp = {"xong": "Hết việc", "dừng": "Đã dừng"}.get(st) or _clean_lead(smsg)
            out.append({
                "n": n,
                "port": config.port_of(n),
                "has_profile": self._has_profile(n),
                "account": acc,
                "sess_state": sst,
                "run_state": st,
                "hidden": bool(self.hidden.get(n)),
                "tabs": tabs,
                "tb": tb if st in ("chạy", "captcha") else "",
                "display_state": disp,
                "done": done_c.get(f"L{n}", 0),
                "fail": fail_c.get(f"L{n}", 0),
            })
        return out

    def _can_run(self) -> tuple[bool, str]:
        if not self.ds:
            return False, ""
        if self.settings.mode == "real" and VIET_YEN:
            return False, "Việt Yên hiện chỉ hỗ trợ đăng nhập và kiểm tra phiên. Chưa hỗ trợ nhập hồ sơ thật."
        if not self.settings.stages:
            return False, "Hãy chọn ít nhất một giai đoạn trong Cài đặt."
        s = self.settings
        # Xét trước kết quả kiểm dữ liệu: thư mục mất thì mọi TB đều báo thiếu file,
        # nhưng nguyên nhân thật là thư mục chứ không phải tệp Excel.
        if s.scan_dir and not os.path.isdir(s.scan_dir):
            return False, WHY_SCAN_DIR_MISSING
        ok, why = validator.can_run(self.ds)
        err_l = parse_luong(s.chi_luong, s.workers)[1]
        if ok and err_l:
            return False, err_l
        return ok, why

    def _scan_hint(self) -> str:
        s = self.settings
        if not s.scan_dir:
            return "Chưa chọn Thư mục PDF"
        if not os.path.isdir(s.scan_dir):
            return "Thư mục PDF không tồn tại"
        if not self.ds:
            return f"{_short(s.scan_dir)} (chờ nạp Excel)"
        matched = self.scan_info.get("matched", 0)
        return f"{_short(s.scan_dir)} ({matched}/{len(self.ds.hoso)} TB)"

    def _meta(self) -> dict:
        ok, why = self._can_run()
        running = self._running()
        return {
            "area": self.title,
            "test_mode": self.workspace.test_mode,
            "switch_ready": bool(self.switch_secret.read(self.settings)),
            "switch_remember": self.switch_secret.path.is_file(),
            "running": running,
            "paused": bool(running and self.engine.paused),
            "stopping": bool(running and self.engine._stop.is_set()),
            "prog": list(self.prog),
            "breaker": max(self.engine.fails.values(), default=0) if self.engine else 0,
            "captcha": self.engine.waiting_captcha() if running else [],
            "can_run": ok,
            "why": _clean(why),
            "why_code": "scan_dir_missing" if why == WHY_SCAN_DIR_MISSING else "",
            "excel_path": self.ds.path if self.ds else "",
            "excel_name": os.path.basename(self.ds.path) if self.ds else "",
            "scan_dir": self.settings.scan_dir or "",
            "scan_matched": self.scan_info.get("matched", 0),
            "scan_hint": self._scan_hint(),
            "data_dir": config.data_dir(),
            "profiles_root": config.profiles_root(self.settings),
            "logfile": self.logfile,
        }

    def full_state(self) -> dict:
        with self.lock:
            lvl_map = {BLOCK: "BLOCK", WARN: "WARN", FIX: "FIX"}
            f_iss = [{
                "code": i.code,
                "level": lvl_map.get(i.level, "WARN"),
                "where": i.where or "File",
                "message": _clean(i.message),
            } for i in (self.ds.file_issues if self.ds else [])]
            return {
                "ok": True,
                "settings": asdict(self.settings),
                "meta": self._meta(),
                "file_issues": f_iss,
                "hoso": [self._serialize_hoso(h) for h in (self.ds.hoso if self.ds else [])],
                "workers": self._serialize_workers(),
                "logs": list(self.logs),
                "err_logs": list(self.err_logs),
            }

    def _hoso(self, tb: str) -> HoSo | None:
        return self._by_tb.get(tb)

    # ---------------------------------------------------------------- SSE & log
    def subscribe(self) -> queue.Queue:
        q: queue.Queue = queue.Queue(maxsize=64)
        with self._sse_lock:
            self._sse_clients.append(q)
        return q

    def unsubscribe(self, q: queue.Queue) -> None:
        with self._sse_lock:
            if q in self._sse_clients:
                self._sse_clients.remove(q)

    def _broadcast(self, payload: dict) -> None:
        raw = json.dumps(payload, ensure_ascii=False)
        with self._sse_lock:
            for q in self._sse_clients:
                try:
                    q.put_nowait(raw)
                except queue.Full:
                    # Gửi trạng thái mới nhất thay vì bỏ kết nối khi máy khách bị chậm.
                    try:
                        while True:
                            q.get_nowait()
                    except queue.Empty:
                        q.put_nowait('{"reload":true}')

    def log_line(self, level: str, msg: str, emit: bool = True) -> dict:
        lv = {"⛔": "err", "⚠": "warn", "✓": "ok", "◇": "info", "↻": "warn", "ℹ": "info"}.get(level, level)
        if lv not in ("err", "warn", "ok", "info"):
            lv = "info"
        clean_msg = _clean(msg)
        entry = {"t": datetime.now().strftime("%H:%M:%S"), "level": lv, "msg": clean_msg}
        log.info("[%s] %s", lv.upper(), clean_msg)
        with self.lock:
            self.logs.append(entry)
            if lv in ("err", "warn"):
                self.err_logs.append(entry)
        if emit:
            self._broadcast({"logs": [entry], "meta": self._meta()})
        return entry

    def _pump_loop(self) -> None:
        """Gom sự kiện từ Engine/luồng nền mỗi 120ms thành 1 gói patch SSE duy nhất -> 0 lag."""
        while not self._stop_bg.is_set():
            try:
                first = self.events.get(timeout=0.15)
            except queue.Empty:
                continue
            batch = [first]
            deadline = time.monotonic() + 0.10
            while len(batch) < 500 and time.monotonic() < deadline:
                try:
                    batch.append(self.events.get_nowait())
                except queue.Empty:
                    break
            tb_dirty: set[str] = set()
            w_dirty = False
            new_logs: list[dict] = []
            need_reload = False
            with self.lock:
                for kind, key, data in batch:
                    if kind == "tb":
                        h = self._hoso(key)
                        if h:
                            h.status = data["status"]
                            h.step = data["step"]
                            h.worker = data["worker"]
                            h.finished_at = data["finished_at"]
                            h.screenshot = data["screenshot"]
                            h.errors = data.get("errors", h.errors)
                            sbn = data.get("so_bien_nhan") or self.store.get(h.tb).get("so_bien_nhan")
                            if sbn:
                                h.so_bien_nhan = str(sbn)
                            if "rt_issues" in data:
                                static = [i for i in h.issues if i.code[:2] not in ("W-", "K-", "S-", "M-")]
                                h.issues = static + data["rt_issues"]
                            tb_dirty.add(key)
                    elif kind == "worker":
                        prev = self.active_tbs
                        old_state, old_tb, _ = self.workers_state.get(key, ("", "", ""))
                        self.workers_state[key] = (data["state"], data.get("tb", ""), data.get("msg", ""))
                        self.active_tbs = {w[1] for w in self.workers_state.values()
                                           if w[0] in ("chạy", "captcha") and w[1]}
                        tb_dirty.update(prev ^ self.active_tbs)
                        if old_tb and old_tb == data.get("tb") and old_state != data["state"]:
                            tb_dirty.add(old_tb)
                        if data["state"] == "lỗi":
                            self.sessions[key] = ("err", data.get("msg", ""))
                        elif data["state"] == "chạy" and data.get("msg", "").startswith("Phiên"):
                            self.sessions[key] = ("ok", data["msg"])
                        w_dirty = True
                    elif kind == "session":
                        self.sessions[key] = data
                        w_dirty = True
                    elif kind == "hidden":
                        self.hidden[key] = bool(data)
                        w_dirty = True
                    elif kind == "progress":
                        self.prog = (data["done"], data["total"])
                    elif kind == "log":
                        txt = str(data)
                        if len(txt) > 9 and txt[2] == ":" and txt[5] == ":":
                            txt = txt[9:]
                        new_logs.append(self.log_line(key, txt, emit=False))
                    elif kind == "done":
                        self._pending_done = False
                        self.active_tbs.clear()
                        if self.engine:
                            self.ds = self.engine.ds
                            self._by_tb = {h.tb: h for h in self.ds.hoso}
                        c = data
                        msg = c.get("msg") or (
                            f"Xong lượt: {c.get('ok', 0)} đạt, {c.get('fail', 0)} lỗi, "
                            f"{c.get('lock', 0)} cần kiểm tra tay"
                            + (f", {c['skip']} bỏ qua" if c.get("skip") else "")
                        )
                        new_logs.append(self.log_line("ok", msg, emit=False))
                        need_reload = True
                if need_reload:
                    self._broadcast({"reload": True})
                    continue
                patch: dict = {"meta": self._meta()}
                if tb_dirty:
                    patch["tbs"] = [self._serialize_hoso(h) for tb in tb_dirty if (h := self._hoso(tb))]
                if w_dirty or tb_dirty:
                    patch["workers"] = self._serialize_workers()
                if new_logs:
                    patch["logs"] = new_logs
            self._broadcast(patch)

    # ---------------------------------------------------------------- dữ liệu
    def write_samples(self, directory):
        """Tạo tệp mẫu riêng cho từng tab, không ghi đè tệp cũ của người dùng."""
        folder = os.path.join(directory, "mau-" + self.key)
        index = 1
        while os.path.exists(folder):
            index += 1
            folder = os.path.join(directory, f"mau-{self.key}-{index}")
        os.makedirs(folder)
        if self.key != "bac-lung":
            return tao_file_mau.write_samples(folder)
        # Các dòng mẫu Bắc Lũng trong bản cũ vẫn mang địa chỉ và mã của Việt Yên.
        paths = []
        for name, rows in (("mau_dung", tao_file_mau.GOOD), ("mau_co_loi", tao_file_mau.BAD)):
            path = os.path.join(folder, name + ".xlsx")
            local = [[cell.replace(tao_file_mau.DC, "Thôn Mẫu, Xã Bắc Lũng")
                          .replace(".07777.", "." + config.BL_PHUONG_XA.zfill(5) + ".")
                      for cell in row] for row in rows]
            tao_file_mau._write(path, local)
            paths.append(path)
        return paths

    def load_file(self, path: str) -> dict:
        with self.lock:
            if self._running():
                raise ValueError("Đang chạy - dừng trước khi nạp lại dữ liệu")
            self._auto_stages()
            ds = excel_io.load(path)
            self.scan_info = scan_dir.attach(ds, self.settings.scan_dir) if self.settings.scan_dir else {}
            self.store = StateStore(path)
            for h in ds.hoso:
                sbn = self.store.get(h.tb).get("so_bien_nhan")
                if sbn:
                    h.so_bien_nhan = str(sbn)
            da_tn = {h.tb for h in ds.hoso if DONE_LEVEL.get(self.store.get(h.tb).get("done", ""), 0) >= 1}
            if VIET_YEN:
                validator.validate(ds, stage_c=self.settings.stage_c)
            else:
                validator.validate(ds, stage_c=self.settings.stage_c, stage_a=self.settings.stage_a, da_tiep_nhan=da_tn)
            self.ds = ds
            self._by_tb = {h.tb: h for h in ds.hoso}
            self.engine = None
            self.workers_state.clear()
            self.active_tbs.clear()
            for h in ds.hoso:
                rec = self.store.get(h.tb)
                if self.store.pending_marks(h.tb):
                    h.status = ST_KIEMTAY
                    h.errors = rec.get("errors", []) or ["Đã bấm nút không hoàn tác mà chưa thấy xác nhận - kiểm tra tay"]
                elif rec.get("status"):
                    h.status = rec["status"]
                    if h.status in (ST_CHO, ST_DANG):
                        h.status = rec.get("done") or ST_CHUA
                    h.errors = rec.get("errors", []) if rec["status"] not in DONE_LEVEL else []
                h.worker = rec.get("worker", "")
                h.step = rec.get("step") or ""
                h.finished_at = rec.get("finished_at") or ""
                h.screenshot = rec.get("screenshot") or ""
                h.hoan = bool(rec.get("hoan"))
                if not h.so_bien_nhan and rec.get("so_bien_nhan"):
                    h.so_bien_nhan = str(rec["so_bien_nhan"])
            self.prog = (0, 0)
            self.log_line("info", f"Nạp {os.path.basename(path)}: {len(ds.hoso)} TB, "
                                  f"{ds.count(BLOCK)} lỗi cứng, {ds.count(FIX)} tự sửa, {ds.count(WARN)} cảnh báo",
                          emit=False)
            st = self.full_state()
        self._broadcast({"reload": True})
        return st

    def set_scan_dir(self, raw: str) -> dict:
        with self.lock:
            if self._running():
                raise ValueError("Đang chạy - không đổi được Thư mục PDF")
            path = scan_dir.normalize_dir_input(raw)
            if path and not os.path.isdir(path):
                raise ValueError(f"Thư mục không tồn tại: {path}")
            self.settings.scan_dir = path
            self._auto_stages()
            self.save_settings(self.settings)
            if self.ds:
                return self.load_file(self.ds.path)
            self.log_line("info", f"Thư mục PDF: {path or '(đã bỏ)'}", emit=False)
            st = self.full_state()
        self._broadcast({"reload": True})
        return st

    def update_settings(self, patch: dict) -> dict:
        with self.workspace.lock, self.lock:
            if self._running() or self._al_busy or self.workspace.switching is self:
                raise ValueError("Đang chạy hoặc đăng nhập, chưa thể đổi cài đặt.")
            s = copy.deepcopy(self.settings)
            old_prof = s.profiles_dir
            fields = asdict(s)
            for k, v in patch.items():
                if not self.workspace.test_mode and k in ("mode", "dry_run", "demo_loi_pct", "demo_toc_do"):
                    continue
                if k not in fields or k in ("extra", "nghiep_vu", "stage_c", "scan_dir"):
                    continue
                if k == "workers":
                    v = max(1, min(config.MAX_WORKERS, int(v or 1)))
                elif k == "tre_thao_tac_ms":
                    v = max(0, min(10000, int(v or 0)))
                elif k == "demo_loi_pct":
                    v = max(0, min(100, int(v or 0)))
                elif k == "demo_toc_do":
                    v = max(0.1, min(5.0, float(v or 1.0)))
                elif k == "chrome_scale":
                    v = max(0.45, min(1.0, float(v or 1.0)))
                elif k == "login_mode" and v not in config.LOGIN_MODES:
                    continue
                elif k == "chi_luong":
                    v = str(v or "").strip()
                    err = parse_luong(v, s.workers)[1]
                    if err:
                        raise ValueError(err)
                elif isinstance(getattr(s, k), bool):
                    v = bool(v)
                elif isinstance(getattr(s, k), str):
                    v = str(v or "").strip()
                setattr(s, k, v)
            if s.mode not in ("demo", "real"):
                raise ValueError("Chế độ chạy không hợp lệ")
            if "tk_lanh_dao" in patch and not VIET_YEN and s.tk_lanh_dao:
                recent = [s.tk_lanh_dao, self.settings.tk_lanh_dao, *s.extra.get("recent_leaders", [])]
                s.extra["recent_leaders"] = list(dict.fromkeys(name for name in recent if name))[:8]
            if "switch_sso" in patch:
                url = str(patch["switch_sso"]).strip()
                s.extra["switch_sso"] = origin(url) if url else ""
            password = patch.get("switch_password")
            if password and not s.tai_khoan:
                raise ValueError("Nhập tài khoản của địa bàn trước khi đặt mật khẩu.")
            if s.profiles_dir != old_prof:
                self.workspace.set_profiles(s.profiles_dir)
                s.profiles_dir = self.workspace.profiles
            s.stage_c = bool(s.scan_dir)
            if patch.get("switch_forget"):
                self.switch_secret.set(s, None)
            elif password:
                self.switch_secret.set(s, password, patch.get("switch_remember") is True)
            elif self.switch_secret.binding(self.settings) != self.switch_secret.binding(s):
                self.switch_secret.set(s, None)
            self.save_settings(s)
            if any(fields[k] != getattr(s, k) for k in ("tai_khoan", "base_url", "mode", "workers")):
                self.sessions.clear()
            self.settings = s
            self.log_line("ok", f"Lưu cài đặt: {s.workers} luồng, {'thật' if s.mode == 'real' else 'mô phỏng'}"
                                + (", chạy thử" if s.dry_run else ""), emit=False)
            st = self.load_file(self.ds.path) if self.ds and fields["stage_a"] != s.stage_a else self.full_state()
        self._broadcast({"reload": True})
        if self.settings.mode == "real":
            self.workspace.refresh_sessions(self, switch=bool(password))
        return st

    # ---------------------------------------------------------------- chạy
    def _real_summary(self, only: set[str] | None) -> str:
        s = self.settings
        pending = self.store.pending_marks if self.store else (lambda tb: False)
        hoan = (lambda tb: bool(self.store.get(tb).get("hoan"))) if self.store else (lambda tb: False)
        hs = [h for h in (self.ds.hoso if self.ds else [])
              if not h.blocked and (only is None or h.tb in only)
              and h.status != ST_KIEMTAY and not pending(h.tb) and not hoan(h.tb)]
        tn, nd, ht = [], [], []
        for h in hs:
            lv = DONE_LEVEL.get(self._done_status(h.tb), 0)
            sbn = h.so_bien_nhan or str((self.store.get(h.tb).get("so_bien_nhan") if self.store else "") or "")
            ran_b = False
            for stage in s.stages:
                idx = STAGE_LEVEL[stage]
                if stage == "C" and ran_b:
                    break
                if lv >= idx or lv < idx - 1:
                    continue
                ran_b = stage == "B"
                if stage == "A":
                    tn.append(h.tb)
                elif stage == "B":
                    nd.append(h.tb)
                elif stage == "C":
                    ht.append(h.tb)
                lv = idx
        if nd and not s.tk_lanh_dao.strip():
            raise ValueError("Nhập tài khoản lãnh đạo nhận hồ sơ trước khi chạy.")
        lines = [f"{self.title} · {os.path.basename(self.ds.path)}",
                 f"Tài khoản thực hiện · {s.tai_khoan or '(chưa điền)'}"]
        if tn:
            lines.append(f"Tiếp nhận · {len(tn)} TB")
        if nd:
            lines.append(f"Nhập đơn và chuyển cho {s.tk_lanh_dao} · {len(nd)} TB")
        if ht:
            lines.append(f"Hoàn tất hồ sơ · {len(ht)} TB")
        if tn or ht:
            lines.append(f"Chuyên viên nhận · {s.tk_chuyen_vien or '(chưa điền)'}")
        if s.scan_dir:
            lines.append(f"Thư mục PDF · {s.scan_dir}")
        lines.extend(["", "Ứng dụng sẽ lưu trên VBDLIS. Hãy kiểm tra các TB đã làm tay để tránh nhập trùng."])
        return "\n".join(lines)

    def start_run(self, only: list[str] | None, confirm_real: bool = False, *,
                  simple: bool = False, preview: str = "") -> dict:
        prepare = None
        with self.workspace.lock, self.lock:
            if self._running():
                raise ValueError("Đang có lượt chạy")
            ok, why = self._can_run()
            if not ok:
                raise ValueError(why or "Chưa có dữ liệu hợp lệ để chạy")
            only_set = set(only) if only is not None else None
            self._auto_stages()
            s = self.settings
            data = self.ds
            count = len(Engine(data, s, self.events, self.store, only=only_set).eligible())
            if not count:
                raise ValueError("Không còn TB đủ điều kiện chạy trong phạm vi đã chọn.")
            ids = parse_luong(s.chi_luong, s.workers)[0][:count]
            if s.mode == "real" and not s.dry_run:
                summary = self._real_summary(only_set)
                if not confirm_real:
                    return {"ok": True, "need_confirm": True, "summary": summary}
                if (simple or preview) and summary != preview:
                    raise ValueError("Hồ sơ hoặc người nhận đã thay đổi. Hãy kiểm tra và bấm Chạy lại.")
            if simple and s.mode == "real":
                self.workspace.check_access(self)
                if not s.tai_khoan.strip():
                    raise ValueError("Thiết lập tài khoản địa bàn trong Nâng cao trước khi chạy.")
                prepare = self.workspace.refresh_sessions(self, ids, switch=True, open_missing=True)
                if prepare is None:
                    raise ValueError("Đang đăng nhập. Vui lòng chờ xác nhận tài khoản.")
                version = self.workspace.generation
        # Không giữ khóa giao diện trong lúc Chrome mở hoặc đổi tài khoản.
        if prepare:
            prepare.result()
        with self.workspace.lock, self.lock:
            if self._running() or data is not self.ds or s is not self.settings or (
                    prepare and version != self.workspace.generation):
                raise ValueError("Địa bàn hoặc hồ sơ đã thay đổi. Hãy kiểm tra và bấm Chạy lại.")
            if prepare:
                self._refresh_profile_cache()
                for n in ids:
                    status, detail = self.sessions.get(n, ("off", ""))
                    if status in ("otp", "challenge"):
                        raise ValueError("Hoàn tất xác thực trên Chrome rồi bấm Chạy lại.")
                    if status == "switch_failed":
                        raise ValueError("Đăng nhập chưa thành công. Kiểm tra lại tài khoản địa bàn.")
                    if status == "err":
                        raise ValueError(detail)
                    if status != "ok":
                        raise ValueError(f"Chưa đăng nhập đúng {self.title}. Kiểm tra phiên trong Nâng cao.")
            if s.mode == "real":
                self.workspace.require_sessions(self, ids)
            self.save_settings(s)
            self.workers_state = {}
            self.active_tbs.clear()
            self.engine = Engine(
                self._run_data(), copy.copy(s), self.events, self.store,
                shot_dir=os.path.join(config.data_dir(), "anh-loi"), only=only_set
            )
            n = self.engine.start()
            self._pending_done = True
            self.prog = (0, n)
            if s.hide_chrome and s.mode == "real" and n:
                for k in ids:
                    self.hidden[k] = True
            self.log_line("info", f"Bắt đầu: {n} TB, {len(ids)} luồng, "
                                  + ("chạy thử" if s.dry_run else "chạy thật")
                                  + (", mô phỏng" if s.mode == "demo" else ""))
            return {"ok": True, "need_confirm": False, "count": n}

    def toggle_pause(self) -> dict:
        with self.lock:
            if not self._running():
                return {"ok": True}
            if self.engine.paused:
                self.engine.resume()
                self.log_line("info", "Chạy tiếp")
            else:
                self.engine.pause()
                self.log_line("warn", "Tạm dừng - các luồng dừng sau bước đang làm")
            return {"ok": True}

    def stop_run(self) -> dict:
        with self.lock:
            if self._running():
                self.engine.stop()
                self.log_line("warn", "Đang dừng an toàn...")
            return {"ok": True}

    def resume_captcha(self) -> dict:
        with self.lock:
            if self._running():
                res = self.engine.resume_captcha()
                if res:
                    self.log_line("info", "Tiếp tục sau CAPTCHA: " + ", ".join(f"L{n}" for n in res))
            return {"ok": True}

    # ---------------------------------------------------------------- trạng thái TB
    def set_status(self, tbs: list[str], key: str) -> dict:
        with self.lock:
            if self._running() or not self.store or not self.ds:
                raise ValueError("Không đổi được trạng thái lúc này")
            if key not in STATUS_LABEL_KEY or (VIET_YEN and key == "hoan"):
                raise ValueError("Trạng thái không hợp lệ")
            hs = [h for h in (self._hoso(tb) for tb in tbs) if h is not None]
            if not hs:
                raise ValueError("Chưa chọn TB nào")
            label = STATUS_LABEL_KEY[key]
            lv = KEY_LEVEL.get(key, 0)
            for h in hs:
                if self.store.pending_marks(h.tb):
                    self.store.resolve_marks(h.tb, f"đặt trạng thái tay -> {label}")
                if key == "hoan":
                    self.store.update(h.tb, hoan=True)
                    h.hoan = True
                elif key == "redo":
                    self.store.resolve_marks(h.tb, "làm lại từ Tiếp nhận")
                    self.store.update(h.tb, done="", status=ST_CHUA, step="", errors=[], so_bien_nhan="",
                                      hoan=False, danh_dau_b=False, worker="", finished_at="", screenshot="")
                else:
                    done = LEVEL_DONE[lv]
                    rec = {"done": done, "status": done or ST_CHUA, "step": "", "errors": [], "hoan": False,
                           "worker": "", "finished_at": "", "screenshot": ""}
                    if key == "ld":
                        rec.update(danh_dau_b=True, danh_dau_b_truoc=self._done_status(h.tb))
                    self.store.update(h.tb, **rec)
            self.log_line("ok", f"Đặt trạng thái «{label}» cho {len(hs)} TB", emit=False)
            return self.load_file(self.ds.path)

    def resolve_kiemtay(self, tb: str, action: str) -> dict:
        with self.lock:
            if self._running() or not self.store or not self.ds:
                raise ValueError("Không mở khóa được lúc này")
            h = self._hoso(tb)
            if not h:
                raise ValueError(f"Không thấy TB {tb}")
            target, pend = self._resolve_target(h)
            if action == "done":
                if not target:
                    raise ValueError("Không xác định được trạng thái đích cho TB này")
                self.store.resolve_marks(h.tb, f"đã kiểm tay -> {target}")
                old = self._done_status(h.tb)
                done = target if DONE_LEVEL.get(target, 0) >= DONE_LEVEL.get(old, 0) else old
                self.store.update(h.tb, status=target, done=done, errors=[], step="")
                self.log_line("ok", f"TB {tb}: xác nhận đã xong «{_clean(pend)}»", emit=False)
            else:
                self.store.resolve_marks(h.tb, "cho chạy lại từ đầu giai đoạn")
                done = self._done_status(h.tb)
                self.store.update(h.tb, status=done or ST_CHUA, done=done, errors=[], step="")
                self.log_line("info", f"TB {tb}: mở khóa cho chạy lại từ đầu giai đoạn", emit=False)
            return self.load_file(self.ds.path)

    # ---------------------------------------------------------------- sửa dữ liệu
    def editor_read(self) -> dict:
        with self.lock:
            if not self.ds or not os.path.isfile(self.ds.path):
                raise ValueError("Chưa nạp file dữ liệu")
            t = excel_io.read_table(self.ds.path)
            return {"ok": True, "header": t.header, "rows": t.rows, "src": t.src, "long": t.long, "path": t.path}

    def editor_save(self, rows: list[list[str]], src: list[int]) -> dict:
        with self.lock:
            if self._running() or not self.ds:
                raise ValueError("Không lưu được lúc này")
            t = excel_io.read_table(self.ds.path)
            n = len(t.header)
            t.rows = [([P.nfc(str(c or "").strip()) for c in r] + [""] * n)[:n] for r in rows]
            t.src = [int(x or 0) for x in (src or [0] * len(t.rows))][:len(t.rows)]
            while len(t.src) < len(t.rows):
                t.src.append(0)
            bak = excel_io.write_table(t)
            self.log_line("ok", f"Lưu dữ liệu {os.path.basename(t.path)} (sao lưu: {os.path.basename(bak)})", emit=False)
            return self.load_file(t.path)

    def editor_delete_tb(self, tb: str) -> dict:
        with self.lock:
            if self._running() or not self.ds:
                raise ValueError("Không xóa được lúc này")
            t = excel_io.read_table(self.ds.path)
            idx = t.rows_of_tb(tb)
            if not idx:
                raise ValueError(f"Không thấy TB {tb} trong file")
            for i in reversed(idx):
                del t.rows[i]
                del t.src[i]
            bak = excel_io.write_table(t)
            self.log_line("info", f"Xóa TB {tb} khỏi file (sao lưu: {os.path.basename(bak)})", emit=False)
            return self.load_file(t.path)

    # ---------------------------------------------------------------- Dò SBN & Chạy màn hình mở
    def sbn_scan(self, n: int) -> dict:
        with self.workspace.lock, self.lock:
            if self.settings.mode != "real":
                raise ValueError("Chọn nguồn VBDLIS để dò số biên nhận.")
            self.workspace.require_sessions(self, [n])
            if self._running() or not self.ds:
                raise ValueError("Nạp dữ liệu và dừng chạy trước khi dò số biên nhận")
            if chrome.devtools_tabs(config.port_of(n)) is None:
                raise ValueError(f"Chrome luồng L{n} chưa mở")
            s = copy.copy(self.settings)
            s.hide_chrome = False
        from .engine import RealRunner
        r = RealRunner(n, s)
        try:
            who = r.open()
            rows, total = r.rows_xu_ly()
        finally:
            r.close()
        with self.lock:
            have = {h.tb: h.so_bien_nhan for h in self.ds.hoso if h.so_bien_nhan}
            matches = sbn_match.match(self.ds.hoso, rows, {P.norm(v): tb for tb, v in have.items()})
            out = [{
                "tb": m.tb,
                "names": m.names,
                "result": m.result,
                "sbn": m.sbn,
                "note": m.note,
                "cands": [{"sbn": P.norm(rr.get("soBN", "")), "label": sbn_match.row_label(rr)} for _, rr in m.cands[:15]],
            } for m in matches]
            return {"ok": True, "total": total, "who": who, "matches": out,
                    "can_file": bool(self.ds.columns.get("so_bien_nhan"))}

    def sbn_apply(self, pick: dict[str, str], to_file: bool) -> dict:
        with self.lock:
            if self._running() or not self.ds or not self.store:
                raise ValueError("Không ghi được số biên nhận lúc này")
            for tb, v in pick.items():
                self.store.update(tb, so_bien_nhan=str(v).strip())
            if to_file:
                excel_io.write_sbn(self.ds.path, pick)
            self.log_line("ok", f"Ghi {len(pick)} số biên nhận dò được", emit=False)
            return self.load_file(self.ds.path)

    def run_here_detect(self, n: int, selected_tb: str) -> dict:
        with self.workspace.lock, self.lock:
            if self._running() or not self.ds:
                raise ValueError("Nạp file dữ liệu trước")
            if self.settings.mode != "real":
                raise ValueError("Chỉ dùng được ở chế độ Thật (đổi Nguồn chạy sang Thật trong Cài đặt)")
            if chrome.devtools_tabs(config.port_of(n)) is None:
                raise ValueError(f"Chrome luồng L{n} chưa mở")
            self.workspace.require_sessions(self, [n])
            s2 = copy.copy(self.settings)
            s2.hide_chrome = False
        from .engine import RealRunner
        r = RealRunner(n, s2)
        try:
            who = r.open()
            sc = r.detect_screen()
        finally:
            r.close()
        rs = read_screen(sc)
        if rs["problem"]:
            raise ValueError(rs["problem"])
        with self.lock:
            known = {}
            for h in self.ds.hoso:
                v = P.norm(h.so_bien_nhan or (self.store.get(h.tb).get("so_bien_nhan") if self.store else "") or "")
                if v:
                    known.setdefault(v, h.tb)
            sbn = rs["sbn"]
            tb = known.get(sbn) or ""
            if not tb:
                tb_guess, note, scored = sbn_match.tb_for_row(self.ds.hoso, rs["row"] or {"soBN": sbn}, known)
                if selected_tb and selected_tb in {t for _, t in scored}:
                    tb = selected_tb
                else:
                    tb = tb_guess
                if not tb:
                    raise ValueError(f"Không nhận ra TB của hồ sơ đang mở ({note})")
            h = self._hoso(tb)
            if not h or h.blocked:
                raise ValueError(f"TB {tb} đang bị lỗi dữ liệu đầu vào")
            if h.status == ST_KIEMTAY or (self.store and self.store.pending_marks(tb)):
                raise ValueError(f"TB {tb} đang chờ kiểm tra tay")
            hh = copy.copy(h)
            hh.so_bien_nhan = h.so_bien_nhan or sbn
            codes = [str(t.get("code") or "") for t in rs["tasks"] if t.get("checked")]
            steps = here_plan(hh, rs["stage"], rs["win"], codes)
            lines = [
                f"Chrome L{n} | {who}",
                f"Quy trình: {VARIANT_NAME.get(rs['variant'], rs['variant'])}",
                f"Hồ sơ: SBN {sbn} -> TB {tb}",
                "",
                "Các bước sẽ chạy:",
            ] + [f"  - {_clean_lead(st)}" for st, _ in steps]
            payload = {"n": n, "tb": tb, "stage": rs["stage"], "win": rs["win"],
                       "sbn": sbn, "ticked": codes, "variant": rs["variant"]}
            return {"ok": True, "tb": tb, "summary": "\n".join(lines), "payload": payload}

    def run_here_start(self, payload: dict) -> dict:
        with self.workspace.lock, self.lock:
            if self._running() or not self.ds or self.settings.mode != "real":
                raise ValueError("Không bắt đầu được lúc này")
            self.workspace.require_sessions(self, [int(payload["n"])])
            s2 = copy.copy(self.settings)
            s2.hide_chrome = False
            self.workers_state = {}
            self.active_tbs.clear()
            self.engine = Engine(
                self._run_data(), s2, self.events, self.store,
                shot_dir=os.path.join(config.data_dir(), "anh-loi"), here=payload
            )
            cnt = self.engine.start()
            self._pending_done = True
            self.prog = (0, cnt)
            self.log_line("info", f"Chạy màn hình mở: TB {payload.get('tb')} trên L{payload.get('n')}")
            return {"ok": True}

    # ---------------------------------------------------------------- Chrome & tự đăng nhập
    def chrome_open(self, ns: list[int]) -> None:
        s = copy.copy(self.settings)
        def work(n: int, delay: float):
            if self._stop_bg.wait(delay) or not self.workspace.owns_chrome(self) or s.profiles_dir != self.workspace.profiles:
                return
            try:
                ok, msg = launch_chrome(n, s)
            except Exception as e:
                ok, msg = False, f"Không mở được Chrome: {type(e).__name__}"
            self._profile_cache[(config.profiles_root(s), n)] = True
            self.events.put(("session", n, ("other" if ok else "err", msg)))
            self.events.put(("log", "info" if ok else "err", f"L{n}: {msg}"))
        for i, n in enumerate(ns):
            self.events.put(("session", n, ("other", "Đang mở Chrome...")))
            threading.Thread(target=work, args=(n, 0.6 * i), daemon=True).start()

    def chrome_close(self, ns: list[int]) -> None:
        def work(n: int):
            with self._win_sem:
                ok, msg = chrome.close(n)
                if ok:
                    self.events.put(("session", n, ("off", "Chrome chưa mở")))
                    self.events.put(("hidden", n, False))
                self.events.put(("log", "info" if ok else "warn", f"L{n}: {msg}"))
        for n in ns:
            threading.Thread(target=work, args=(n,), daemon=True).start()

    def chrome_check(self, ns: list[int]) -> None:
        self.workspace.refresh_sessions(self, ns)

    def chrome_visibility(self, ns: list[int], hide: bool) -> None:
        s = copy.copy(self.settings)
        def work(n: int):
            with self._win_sem:
                if not self.workspace.owns_chrome(self):
                    return
                if chrome.devtools_tabs(config.port_of(n)) is None:
                    self.events.put(("session", n, ("off", "Chrome chưa mở")))
                    return
                try:
                    cdp.hide(n, s) if hide else cdp.show(n, s)
                    self.events.put(("hidden", n, hide))
                except Exception as e:
                    self.events.put(("log", "warn", f"L{n}: lỗi ẩn/hiện cửa sổ ({type(e).__name__})"))
        for n in ns:
            threading.Thread(target=work, args=(n,), daemon=True).start()

    def chrome_arrange(self, how: str, ns: list[int]) -> None:
        s = copy.copy(self.settings)
        x, y, w, h = 0, 0, 1920, 1040
        try:
            import ctypes
            import ctypes.wintypes as wt
            r = wt.RECT()
            if ctypes.windll.user32.SystemParametersInfoW(0x30, 0, ctypes.byref(r), 0):
                x, y, w, h = r.left, r.top, r.right - r.left, r.bottom - r.top
        except Exception:
            pass
        area = {"right": (x + w * 2 // 5, y, w - w * 2 // 5, h), "left": (x, y, w // 2, h)}.get(how, (x, y, w, h))
        def work():
            live = [n for n in ns if chrome.devtools_tabs(config.port_of(n)) is not None]
            if not live:
                self.events.put(("log", "warn", "Xếp cửa sổ: chưa luồng nào mở Chrome"))
                return
            if how == "cascade":
                boxes = cdp.cascade(len(live), area)
            elif getattr(s, "chrome_app_mode", False):
                boxes = cdp.grid(len(live), area, min_w=240, min_h=170)
            else:
                boxes = cdp.grid(len(live), area)
            errs: list[str] = []
            elock = threading.Lock()

            def place(n: int, box: tuple[int, int, int, int]):
                l, t, bw, bh = box
                with self._win_sem:
                    try:
                        cdp.set_window(n, s, l, t, bw, bh, front=True)
                        self.events.put(("hidden", n, False))
                    except Exception as e:
                        with elock:
                            errs.append(f"L{n}:{type(e).__name__}")

            ts = [threading.Thread(target=place, args=(n, box), daemon=True)
                  for n, box in zip(live, boxes)]
            for th in ts:
                th.start()
            for th in ts:
                th.join(timeout=8.0)

            raised = self.workspace.wall.raise_windows(live, focus=(len(live) == 1))
            msg = f"Đã xếp {len(live)} cửa sổ Chrome ({how})"
            if raised:
                msg += f" - đã đưa {raised} cửa sổ nổi lên màn hình"
            elif os.name == "nt":
                msg += " (chưa thấy cửa sổ Chrome trên màn hình hiện tại - hãy mở lại từ desktop thật)"
            if errs:
                msg += f" (lỗi {len(errs)}: {', '.join(errs[:3])})"
            self.events.put(("log", "warn" if (errs or (os.name == "nt" and not raised)) else "info", msg))
        threading.Thread(target=work, daemon=True).start()

    def wall_snap(self, ns: list[int], quality: int = 35) -> dict[str, str]:
        """Chụp ảnh JPEG nén nhẹ từ các luồng Chrome đang mở (giới hạn 4 luồng chụp cùng lúc để không lag)."""
        s = copy.copy(self.settings)
        out: dict[str, str] = {}
        lock = threading.Lock()
        sem = threading.Semaphore(4)

        def one(n: int):
            with sem:
                try:
                    if not self.workspace.owns_chrome(self) or self.sessions.get(n, ("", ""))[0] != "ok":
                        return
                    if chrome.devtools_tabs(config.port_of(n), timeout=0.6) is None:
                        return
                    img = self.workspace.wall.capture_jpeg(n, s, quality=quality, timeout=2.5)
                    if img:
                        with lock:
                            out[str(n)] = img
                except Exception:
                    pass

        ts = [threading.Thread(target=one, args=(n,), daemon=True) for n in ns[:config.MAX_WORKERS]]
        for t in ts:
            t.start()
        for t in ts:
            t.join(timeout=4.0)
        return out

    def wall_peek(self, ns: list[int]) -> dict[str, dict]:
        """Đọc siêu nhẹ trạng thái DOM (URL, hộp thoại, toast, CAPTCHA) của từng luồng mà không chụp ảnh."""
        s = copy.copy(self.settings)
        out: dict[str, dict] = {}
        lock = threading.Lock()
        sem = threading.Semaphore(4)

        def one(n: int):
            with sem:
                try:
                    if not self.workspace.owns_chrome(self) or self.sessions.get(n, ("", ""))[0] != "ok":
                        return
                    if chrome.devtools_tabs(config.port_of(n), timeout=0.6) is None:
                        return
                    info = self.workspace.wall.peek_page(n, s, timeout=2.0)
                    if isinstance(info, dict):
                        with lock:
                            out[str(n)] = info
                except Exception:
                    pass

        ts = [threading.Thread(target=one, args=(n,), daemon=True) for n in ns[:config.MAX_WORKERS]]
        for t in ts:
            t.start()
        for t in ts:
            t.join(timeout=3.5)
        return out

    def chrome_reset_profile(self, ns: list[int]) -> None:
        if self._running():
            raise ValueError("Đang chạy - không xóa được phiên")
        s = copy.copy(self.settings)
        for n in ns:
            ok, msg = chrome.reset_profile(n, s)
            self._profile_cache[(config.profiles_root(s), n)] = False
            self.log_line("info" if ok else "warn", msg)
            if ok:
                self.events.put(("session", n, ("off", "Chrome chưa mở")))

    def chrome_import_profile(self, src_dir: str, n: int) -> None:
        if self._running():
            raise ValueError("Đang chạy - không chép được hồ sơ")
        s = copy.copy(self.settings)
        def work():
            ok, msg = chrome.import_profile(n, s, src_dir)
            self._refresh_profile_cache()
            self.events.put(("log", "ok" if ok else "warn", f"L{n}: {msg}"))
            if ok:
                self.events.put(("session", n, ("off", "Chrome chưa mở")))
        threading.Thread(target=work, daemon=True).start()

    def autologin(self, ns: list[int], user: str, password: str, remember: bool, skip_ok: bool, code: str = "") -> None:
        if code:
            self._otp = (code, time.monotonic())
        if user.strip().casefold() != self.settings.tai_khoan.strip().casefold() or not user.strip():
            raise ValueError(f"Tài khoản đăng nhập phải khớp với Cài đặt của {self.title}.")
        s = copy.copy(self.settings)
        if skip_ok:
            ns = [n for n in ns if self.sessions.get(n, ("", ""))[0] != "ok"]
        ns = [n for n in ns if n not in self._al_busy]
        sem = threading.Semaphore(6)
        self.log_line("info", f"Tự động đăng nhập {len(ns)} luồng")

        def work(n: int, delay: float):
            time.sleep(delay)
            with sem:
                try:
                    if chrome.devtools_tabs(config.port_of(n)) is None:
                        self.events.put(("session", n, ("other", "Đang mở Chrome...")))
                        ok, msg = launch_chrome(n, s)
                        if not ok:
                            self._al_done(n, "err", msg, s, remember)
                            return
                        time.sleep(1.5)
                    self.events.put(("session", n, ("other", "Đang điền tài khoản / mật khẩu...")))
                    k, msg = cdp.login_password(n, s, user, password, remember)
                except Exception as e:
                    k, msg = "err", f"Tự đăng nhập lỗi: {type(e).__name__}"
            self._al_done(n, k, msg, s, remember)

        for i, n in enumerate(ns):
            self._al_busy.add(n)
            self.events.put(("session", n, ("other", "Chờ tự đăng nhập...")))
            threading.Thread(target=work, args=(n, 0.6 * i), daemon=True).start()

    def autologin_otp(self, code: str, remember: bool) -> int:
        self._otp = (code, time.monotonic())
        s = copy.copy(self.settings)
        ns = [n for n in range(1, s.workers + 1)
              if self.sessions.get(n, ("", ""))[0] == "otp"
              and n not in self._al_busy and code not in self._otp_tried[n]]
        for n in ns:
            self._al_busy.add(n)
            self.events.put(("session", n, ("otp", "Đang gửi mã OTP...")))
            threading.Thread(target=self._otp_one, args=(n, code, s, remember), daemon=True).start()
        if ns:
            self.log_line("info", f"Gửi mã OTP cho {len(ns)} luồng")
        return len(ns)

    def _otp_one(self, n: int, code: str, s, remember: bool) -> None:
        self._otp_tried[n].add(code)
        try:
            k, msg = cdp.login_otp(n, s, code, remember)
        except Exception as e:
            k, msg = "err", f"Gửi mã lỗi: {type(e).__name__}"
        self._al_done(n, k, msg, s, remember)

    def _al_done(self, n: int, k: str, msg: str, s, remember: bool) -> None:
        try:
            if k in ("otp", "otp_bad"):
                c, t0 = self._otp
                if c and time.monotonic() - t0 < 45 and c not in self._otp_tried[n]:
                    self.events.put(("session", n, ("otp", "Đang gửi mã đã gõ...")))
                    self._otp_one(n, c, s, remember)
                    return
                self.events.put(("session", n, ("otp", msg)))
            elif k == "in":
                checked = self.workspace.session(self, n, s)
                self.events.put(("session", n, checked))
                self.events.put(("log", "ok" if checked[0] == "ok" else "warn", f"L{n}: {checked[1]}"))
                if checked[0] == "ok" and s.hide_chrome:
                    try:
                        cdp.hide(n, s)
                        self.events.put(("hidden", n, True))
                    except Exception:
                        pass
            else:
                self.events.put(("session", n, ("challenge" if k == "captcha" else "err", msg)))
                self.events.put(("log", "warn", f"L{n}: {msg}"))
                try:
                    cdp.show(n, s)
                    self.events.put(("hidden", n, False))
                except Exception:
                    pass
        finally:
            self._al_busy.discard(n)

    def _poll_chrome_loop(self) -> None:
        while not self._stop_bg.wait(8.0):
            if self.settings.mode == "real" and self.workspace.owns_chrome(self):
                self.workspace.refresh_sessions(self, periodic=True)

    def _hud_loop(self) -> None:
        while not self._stop_bg.wait(2.0):
            if self.workspace.switching or self._hud_busy or not self.workspace.owns_chrome(self) or self.settings.mode != "real":
                continue
            s = copy.copy(self.settings)
            on = bool(s.extra.get("hud", True))
            now = time.monotonic()
            jobs = []
            for n in range(1, s.workers + 1):
                if n in self._al_busy:
                    continue
                sst, smsg = self.sessions.get(n, ("off", ""))
                st, tb, note = self.workers_state.get(n, ("", "", ""))
                spec = None
                if on and sst != "off":
                    if sst == "reauth":
                        spec = (f"L{n} · {self.title} | Đăng nhập lại", "#B45309", f"[L{n} Đăng nhập lại]")
                    elif st == "captcha":
                        spec = (f"L{n} CAPTCHA - TB {tb}", "#C2410C", f"[L{n} CAPTCHA]")
                    elif st == "chạy" and tb:
                        h = self._hoso(tb)
                        step = _clean_lead((h.step if h else "") or note or "Đang làm")
                        spec = (f"L{n} TB {tb}\n{step}", "#1565C0", f"[L{n} TB {tb}]")
                    elif st == "lỗi" or sst in ("err", "tabs"):
                        spec = (f"L{n} LỖI\n{_clean_lead(note if st == 'lỗi' else smsg)}", "#C62828", f"[L{n} LOI]")
                    elif st == "xong":
                        spec = (f"L{n} Hết việc", "#2E7D32", f"[L{n} XONG]")
                    elif sst == "ok":
                        spec = (f"L{n} Sẵn sàng\n{_clean(smsg)}", "#546E7A", f"[L{n}]")
                last = self._hud_last.get(n)
                if spec is None:
                    if last and last[0]:
                        jobs.append((n, ("", "", "")))
                elif not last or last[0] != spec or now - last[1] > 6:
                    jobs.append((n, spec))
            if not jobs:
                continue
            self._hud_busy = True
            try:
                for n, spec in jobs:
                    try:
                        cdp.hud(n, s, spec[0], spec[1] or "#1565C0", spec[2])
                        self._hud_last[n] = (spec if spec[0] else None, time.monotonic())
                    except Exception:
                        self._hud_last.pop(n, None)
            finally:
                self._hud_busy = False

    def open_allowed_path(self, kind: str = "", path: str = "") -> None:
        if kind == "captcha":
            folder = self.workspace.captcha_dir
            try:
                folder.mkdir(exist_ok=True)
                if folder.is_symlink() or folder.is_junction() or not folder.is_dir():
                    raise ValueError("Captcha phải là thư mục thường bên cạnh ứng dụng.")
                os.startfile(str(folder), "explore")
            except OSError as exc:
                raise ValueError(f"Không mở được thư mục {folder}. Kiểm tra tên và quyền truy cập.") from exc
            return
        if kind == "data_dir":
            os.startfile(config.data_dir())
            return
        if kind == "shots":
            d = os.path.join(config.data_dir(), "anh-loi")
            os.makedirs(d, exist_ok=True)
            os.startfile(d)
            return
        if kind == "profiles":
            os.startfile(config.profiles_root(self.settings))
            return
        p = os.path.normpath(os.path.abspath(path or ""))
        allowed = set(self._last_exports)
        if self.ds:
            for h in self.ds.hoso:
                if h.screenshot:
                    allowed.add(os.path.normpath(os.path.abspath(h.screenshot)))
                for f in h.files:
                    if f.get("path"):
                        allowed.add(os.path.normpath(os.path.abspath(f["path"])))
        if p in allowed and os.path.exists(p):
            os.startfile(p)
        else:
            raise ValueError("Đường dẫn không tồn tại hoặc không thuộc dữ liệu hiện tại")
