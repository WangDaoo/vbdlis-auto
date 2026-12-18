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

from . import catalog
from .models import (ST_CHAYTHU, ST_CHO, ST_CHUA, ST_CHUYENLD, ST_DANG, ST_KIEMTAY, ST_LOI,
                     ST_TIEPNHAN, ST_XONG, WARN, Dataset, HoSo, Issue)

STAGE_STATUS = {"A": ST_TIEPNHAN, "B": ST_CHUYENLD, "C": ST_XONG}
STAGE_NAME = {"A": "Tiếp nhận", "B": "Nhập đơn", "C": "Trả hồ sơ"}
DONE_LEVEL = {ST_TIEPNHAN: 1, ST_CHUYENLD: 2, ST_XONG: 3}
STAGE_LEVEL = {"A": 1, "B": 2, "C": 3}
REQUEUE_CODES = {"S-DANGXUAT", "K-CRASH"}


class StepError(Exception):
    def __init__(self, code: str, detail: str = ""):
        super().__init__(f"{code} {detail}".strip())
        self.code, self.detail = code, detail


def plan_steps(h: HoSo, stage: str) -> list[tuple[str, str | None]]:
    """Các bước của 1 giai đoạn. Phần tử 2 = mã khóa M- nếu là nút ⚠ không hoàn tác được."""
    thua = [f"{t.get('so_to')}.{t.get('so_thua')}" for t in h.thua]
    if stage == "A":
        return ([("Mở Tiếp nhận hồ sơ", None), ("Điền Phường/Xã, Quy trình", None),
                 ("Điền Số biên nhận", None), ("Điền người nộp", None)]
                + [(f"Thêm thửa {p}", None) for p in thua]
                + [("⚠ Lưu hồ sơ", "M-LUUHOSO"), ("⚠ Thực thi → Nhập đơn", "M-THUCTHI")])
    if stage == "B":
        return ([("Mở Nhập đơn đăng ký", None), ("Kiểm Mã đơn", None)]
                + [(f"Chủ {i}", None) for i in range(1, len(h.chu) + 1)]
                + [(f"Thửa {p}", None) for p in thua]
                + [("Đối chiếu", None), ("⚠ Lưu đơn", "M-LUUHOSO"), ("⚠ Thực thi → Lãnh đạo", "M-THUCTHI")])
    if stage == "C":
        return [("Tìm hồ sơ thụ lý", None), ("Lưu kho hồ sơ quét", None),
                ("⚠ Kết ISO", "M-KETISO"), ("⚠ Trả hồ sơ", "M-TRAHOSO")]
    return []


def ordered_scan_files(h: HoSo) -> list[dict]:
    """Danh sách file ký số của TB theo thứ tự đẩy: DDK trước, TBXN sau (mỗi loại lấy file đầu)."""
    out, picked = [], set()
    for kind in ("DDK", "TBXN"):
        for f in h.files:
            if f.get("kind") == kind and kind not in picked:
                out.append(f)
                picked.add(kind)
                break
    for f in h.files:
        if f.get("kind") not in ("DDK", "TBXN"):
            out.append(f)
    return out


# ------------------------------------------------------------------ runners

class DemoRunner:
    """Mô phỏng: không mở trang nào, chỉ ngủ và tung lỗi giả theo bảng lỗi thật."""
    FAULTS = [  # (mã, giai đoạn, tiền tố tên bước)
        ("W-THUA-TONTAI", "A", "Thêm thửa"),
        ("K-TIMEOUT", "A", "Điền người nộp"),
        ("W-TOAST-LOI", "A", "Điền Số biên nhận"),
        ("M-LUUHOSO", "A", "⚠ Lưu hồ sơ"),
        ("W-GTTT-TONTAI", "B", "Chủ"),
        ("W-DOICHIEU", "B", "Đối chiếu"),
        ("W-MADON", "B", "Kiểm Mã đơn"),
        ("W-KYSO", "C", "Lưu kho"),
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

    def do(self, h: HoSo, stage: str, step: str, attempt: int) -> None:
        time.sleep(random.uniform(0.15, 0.5) * self.s.demo_toc_do)
        f = self.fault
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
        """Đẩy lần lượt từng file DDK rồi TBXN.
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

    def do(self, h: HoSo, stage: str, step: str, attempt: int) -> None:
        raise StepError("K-CHUAPORT", step)

    def screenshot(self, path: str) -> str:
        return path if self.sess.screenshot(path) else ""

    def close(self) -> None:
        self.sess.detach()


# ------------------------------------------------------------------ engine

class Engine:
    def __init__(self, ds: Dataset, settings, events: queue.Queue, store, runner_cls=None, shot_dir: str = "",
                 only: set[str] | None = None):
        self.ds, self.s, self.events, self.store = ds, settings, events, store
        self.only = set(only) if only else None   # chỉ chạy các TB này (chạy riêng / chạy dòng đã chọn)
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

    # ---- điều khiển (gọi từ luồng giao diện)
    def eligible(self) -> list[HoSo]:
        out = []
        last = STAGE_LEVEL[self.s.stages[-1]] if self.s.stages else 0
        for h in self.ds.hoso:
            if h.blocked or (self.only is not None and h.tb not in self.only):
                continue
            if h.status == ST_KIEMTAY or self.store.pending_marks(h.tb):
                continue
            if DONE_LEVEL.get(self._base_status(h), 0) >= last:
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
        n = max(1, min(self.s.workers, len(jobs))) if jobs else 0
        self.alive = n
        for i in range(1, n + 1):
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
        print(f"[L{n} TB {h.tb}] {msg}", flush=True)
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
                if res in ("ok", "fail", "lock", "skip", "fail_stop"):  # R8: include fail_stop
                    with self._lock:
                        self.finished += 1
                        done = self.finished
                    self.events.put(("progress", None, {"done": done, "total": self.total}))
                fails = fails + 1 if res in ("fail", "lock", "fail_stop") else 0  # R7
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

    def _fail(self, n: int, h: HoSo, code: str, detail: str, status: str, step: str) -> None:
        msg = catalog.describe(code) + (f" ({detail})" if detail else "")
        h.errors.append(f"{code} – {msg.split(' – ', 1)[-1]}")
        self._set(h, status=status, step=step,
                  finished_at=f"{datetime.now():%d/%m/%Y %H:%M:%S}")
        self.store.update(h.tb, status=status, step=step, errors=h.errors[-5:], worker=f"L{n}")
        self._log("⛔" if status != ST_KIEMTAY else "⚠", f"L{n} TB {h.tb}: {code} ở bước «{step}»")

    def _run_tb(self, n: int, runner, h: HoSo) -> str:
        h.errors = []
        h.issues = [i for i in h.issues if i.code[:2] not in ("W-", "K-", "S-", "M-")]
        self._set(h, status=ST_DANG, worker=f"L{n}", step="Kiểm phiên")
        try:
            runner.begin_tb(h)
        except StepError as e:
            return self._handle(n, h, e, "Kiểm phiên", None)
        level = DONE_LEVEL.get(self._base_status(h), 0)
        for stage in self.s.stages:
            idx = STAGE_LEVEL[stage]
            if level >= idx:
                continue
            if level < idx - 1:
                h.issues.append(Issue("W-THIEUBUOC", WARN, f"TB {h.tb}: chưa qua giai đoạn trước "
                                      f"{STAGE_NAME.get('ABC'[idx - 2], '')} – bật giai đoạn đó", tb=h.tb))
                self._set(h, status=self._base_status(h), step="")
                return "skip"
            for step, mcode in plan_steps(h, stage):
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
                while True:
                    try:
                        if mcode:
                            self.store.mark(h.tb, "bam", step)
                        runner.do(h, stage, step, attempt)
                        if mcode:
                            self.store.mark(h.tb, "xacnhan", step)
                        if self._stop.is_set():
                            return "stopped"
                        break
                    except StepError as e:
                        if mcode and e.code[:2] != "M-":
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
                        return self._handle(n, h, e, step, runner)
            level = idx
            self.store.update(h.tb, status=STAGE_STATUS[stage], done=STAGE_STATUS[stage], step="", worker=f"L{n}")
            if stage != self.s.stages[-1]:  # R9: only emit for intermediate stages; last stage uses line below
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
        return "fail"
