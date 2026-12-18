"""Kiểm thử cơ chế phát hiện CAPTCHA → đưa Chrome lên trước (cdp.show) → chờ người dùng giải
(chỉ tiếp tục khi trang xác nhận CAPTCHA đã biến mất) trước khi đẩy file DDK / TBXN tiếp theo."""
import os
import queue
import shutil
import tempfile
import threading
import time
import unittest
from unittest import mock

from vbdlis_auto import cdp, chrome, config, engine
from vbdlis_auto.engine import Engine, RealRunner, StepError, ordered_scan_files
from vbdlis_auto.models import ST_CHUYENLD, ST_XONG, Dataset, HoSo
from vbdlis_auto.state import StateStore


def _make_dataset(tb="9101"):
    h = HoSo(
        tb=tb,
        row=2,
        so_bien_nhan="KH 2959.07777.12.345",
        dia_chi="Phường Giả",
        chu=[{"ho_ten": "NGUYỄN VĂN GIẢ", "so_giay_to": "000090000001"}],
        thua=[{"so_to": "12", "so_thua": "345", "dien_tich": "100", "mdsd": "ODT"}],
        files=[
            {"kind": "TBXN", "path": r"C:\gia\TB 9101\KH 2959.07777.12.345.TBXN.pdf"},
            {"kind": "DDK", "path": r"C:\gia\TB 9101\KH 2959.07777.12.345.DDK.pdf"},
        ],
    )
    return Dataset(path="gia_captcha.xlsx", hoso=[h])


def _stage_c_settings():
    s = config.Settings()
    s.workers = 1
    s.mode = "real"
    s.dry_run = False
    s.stage_a = False
    s.stage_b = False
    s.stage_c = True
    return s


class TestCaptchaWait(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.mkdtemp(prefix="vbdlis_cap_")
        self._old_home = os.environ.get("VBDLIS_AUTO_HOME")
        os.environ["VBDLIS_AUTO_HOME"] = self.tmp

    def tearDown(self):
        if self._old_home is None:
            os.environ.pop("VBDLIS_AUTO_HOME", None)
        else:
            os.environ["VBDLIS_AUTO_HOME"] = self._old_home
        shutil.rmtree(self.tmp, ignore_errors=True)

    def test_manual_input_requires_positive_browser_read(self):
        sess = chrome.Session(1, config.Settings())
        self.assertFalse(sess.manual_input_ready())
        sess.driver = mock.Mock()
        sess.driver.execute_script.side_effect = [RuntimeError("page changed"), None, False, True]
        self.assertEqual([sess.manual_input_ready() for _ in range(4)], [False, False, False, True])

    def test_ordered_scan_files_ddk_then_tbxn(self):
        ds = _make_dataset()
        files = ordered_scan_files(ds.hoso[0])
        self.assertEqual([f["kind"] for f in files], ["DDK", "TBXN"])

    def test_captcha_between_ddk_and_tbxn_resumes_when_gone(self):
        ds = _make_dataset()
        store = StateStore(os.path.join(self.tmp, "f1.xlsx"))
        store.update("9101", status=ST_CHUYENLD, done=ST_CHUYENLD)

        state = {"captcha": False, "shown": 0, "uploaded": []}
        ddk_done = threading.Event()

        class FakeUploadRunner(RealRunner):
            def __init__(self, n, settings, run_seed=0):
                self.n, self.s = n, settings

            def open(self):
                return "bgi.test"

            def begin_tb(self, h):
                pass

            def precheck(self, h, stage, step):   # trang giả: không có popup Quy trình để đọc
                return False

            def has_captcha(self):
                return state["captcha"]

            def show_for_captcha(self):
                state["shown"] += 1

            def do(self, h, stage, step, attempt):
                if step == "⚠ Lưu kho hồ sơ quét":
                    def push(f):
                        state["uploaded"].append(f["kind"])
                        if f["kind"] == "DDK":
                            state["captcha"] = True  # CAPTCHA xuất hiện sau khi đẩy DDK
                            ddk_done.set()

                    self.upload_scan_files(h, push)

            def screenshot(self, path):
                return ""

            def close(self):
                pass

        ev = queue.Queue()
        eng = Engine(ds, _stage_c_settings(), ev, store, runner_cls=FakeUploadRunner)
        eng.captcha_poll = 0.02
        eng.start()

        self.assertTrue(ddk_done.wait(timeout=3))
        # Chờ luồng vào trạng thái chờ CAPTCHA
        t0 = time.time()
        while 1 not in eng.waiting_captcha() and time.time() - t0 < 3:
            time.sleep(0.01)
        self.assertEqual(eng.waiting_captcha(), [1])
        self.assertEqual(state["shown"], 1)
        self.assertEqual(state["uploaded"], ["DDK"])  # Chưa đẩy TBXN khi CAPTCHA còn hiện

        # Người dùng giải xong CAPTCHA trên Chrome → CAPTCHA biến mất
        state["captcha"] = False

        events = []
        t0 = time.time()
        while time.time() - t0 < 3:
            try:
                item = ev.get(timeout=0.05)
                events.append(item)
                if item[0] == "done":
                    break
            except queue.Empty:
                pass

        self.assertEqual(state["uploaded"], ["DDK", "TBXN"])
        self.assertEqual(ds.hoso[0].status, ST_XONG)
        self.assertTrue(any(k == "worker" and d.get("state") == "captcha" for k, _, d in events))
        self.assertTrue(any(k == "log" and "Vui lòng giải CAPTCHA" in d for k, _, d in events))

    def test_resume_rechecks_and_waits_for_clear_page(self):
        ds = _make_dataset()
        store = StateStore(os.path.join(self.tmp, "f2.xlsx"))
        store.update("9101", status=ST_CHUYENLD, done=ST_CHUYENLD)

        state = {"captcha": True, "shown": 0, "uploaded": []}

        class StickyCaptchaRunner(RealRunner):
            def __init__(self, n, settings, run_seed=0):
                self.n, self.s = n, settings

            def open(self):
                return "bgi.test"

            def begin_tb(self, h):
                pass

            def precheck(self, h, stage, step):   # trang giả: không có popup Quy trình để đọc
                return False

            def has_captcha(self):
                return state["captcha"]

            def show_for_captcha(self):
                state["shown"] += 1

            def do(self, h, stage, step, attempt):
                if step == "⚠ Lưu kho hồ sơ quét":
                    def push(f):
                        state["uploaded"].append(f["kind"])
                        state["captcha"] = False  # sau khi đẩy xong file đầu thì hết

                    self.upload_scan_files(h, push)

            def screenshot(self, path):
                return ""

            def close(self):
                pass

        ev = queue.Queue()
        eng = Engine(ds, _stage_c_settings(), ev, store, runner_cls=StickyCaptchaRunner)
        eng.captcha_poll = 0.05
        eng.start()

        # Đợi luồng dừng chờ ở bước đầu vì CAPTCHA đang hiện
        t0 = time.time()
        while 1 not in eng.waiting_captcha() and time.time() - t0 < 3:
            time.sleep(0.01)
        self.assertEqual(eng.waiting_captcha(), [1])
        self.assertGreaterEqual(state["shown"], 1)

        try:
            for pending in (True, None):
                state["captcha"] = pending
                for _ in range(3):
                    eng.resume_captcha()
                    time.sleep(.06)
                self.assertEqual(eng.waiting_captcha(), [1])
                self.assertEqual(state["uploaded"], [])
            state["captcha"] = False
            eng.resume_captcha()
            for thread in eng.threads:
                thread.join(3)
                self.assertFalse(thread.is_alive())
        finally:
            eng.stop()
            for thread in eng.threads:
                thread.join(3)

        self.assertEqual(state["uploaded"], ["DDK", "TBXN"])
        self.assertEqual(ds.hoso[0].status, ST_XONG)

    def test_after_human_solve_checks_page_then_continues(self):
        # Người dùng giải xong → app hỏi trang đang ở đâu (after_captcha) TRƯỚC khi đẩy file tiếp theo
        ds = _make_dataset()
        store = StateStore(os.path.join(self.tmp, "f4.xlsx"))
        store.update("9101", status=ST_CHUYENLD, done=ST_CHUYENLD)
        state = {"captcha": False, "uploaded": [], "after": []}
        ddk_done = threading.Event()

        class AfterRunner(RealRunner):
            def __init__(self, n, settings, run_seed=0):
                self.n, self.s = n, settings

            def open(self):
                return "bgi.test"

            def begin_tb(self, h):
                pass

            def precheck(self, h, stage, step):
                return False

            def has_captcha(self):
                return state["captcha"]

            def show_for_captcha(self):
                pass

            def after_captcha(self):
                state["after"].append(list(state["uploaded"]))
                return {"captcha": False, "closed": [{"title": "", "text": "Tải tập tin thành công"}],
                        "here": {"text": "Lưu kho hồ sơ quét › Hồ sơ quét"}}

            def do(self, h, stage, step, attempt):
                if step == "⚠ Lưu kho hồ sơ quét":
                    def push(f):
                        state["uploaded"].append(f["kind"])
                        if f["kind"] == "DDK":
                            state["captcha"] = True
                            ddk_done.set()

                    self.upload_scan_files(h, push)

            def screenshot(self, path):
                return ""

            def close(self):
                pass

        ev = queue.Queue()
        eng = Engine(ds, _stage_c_settings(), ev, store, runner_cls=AfterRunner)
        eng.captcha_poll = 0.02
        eng.start()
        self.assertTrue(ddk_done.wait(timeout=3))
        t0 = time.time()
        while 1 not in eng.waiting_captcha() and time.time() - t0 < 3:
            time.sleep(0.01)
        self.assertEqual(state["after"], [])
        state["captcha"] = False

        events = []
        t0 = time.time()
        while time.time() - t0 < 3:
            try:
                item = ev.get(timeout=0.05)
                events.append(item)
                if item[0] == "done":
                    break
            except queue.Empty:
                pass
        self.assertEqual(state["after"], [["DDK"]])             # kiểm trang 1 lần, trước khi đẩy TBXN
        self.assertEqual(state["uploaded"], ["DDK", "TBXN"])
        self.assertEqual(ds.hoso[0].status, ST_XONG)
        logs = [d for k, _, d in events if k == "log"]
        self.assertTrue(any("sau CAPTCHA đóng hộp «Tải tập tin thành công»" in x for x in logs), logs)
        self.assertTrue(any("sau CAPTCHA trang đang ở: Lưu kho hồ sơ quét › Hồ sơ quét" in x for x in logs), logs)

    def test_after_captcha_without_chrome_is_noop(self):
        class NoSess(RealRunner):
            def __init__(self, n, settings, run_seed=0):
                self.n, self.s = n, settings

        self.assertIsNone(NoSess(1, config.Settings()).after_captcha())
        self.assertIsNone(engine.DemoRunner(1, config.Settings()).after_captcha())

    def test_ai_solved_but_stop_pressed_skips_page_check(self):
        # bấm Dừng lúc AI đang kéo: AI xong thì không kiểm trang (CAP_after chờ tới 20 giây) – trả về ngay
        ds = _make_dataset()
        eng = Engine(ds, _stage_c_settings(), queue.Queue(), StateStore(os.path.join(self.tmp, "f5.xlsx")))
        calls = []

        class R:
            def after_captcha(self):
                calls.append("after")
                return {}

        h = ds.hoso[0]
        with mock.patch.object(eng, "_try_ai_captcha", side_effect=lambda *a: (eng._stop.set(), True)[1]):
            self.assertTrue(eng.wait_for_captcha(1, R(), h, "⚠ Lưu kho hồ sơ quét"))
        self.assertEqual(calls, [])
        eng._stop.clear()
        with mock.patch.object(eng, "_try_ai_captcha", return_value=True):
            self.assertTrue(eng.wait_for_captcha(1, R(), h, "⚠ Lưu kho hồ sơ quét"))
        self.assertEqual(calls, ["after"])

    def test_after_captcha_no_result_still_resets_step(self):
        ds = _make_dataset()
        eng = Engine(ds, _stage_c_settings(), queue.Queue(), StateStore(os.path.join(self.tmp, "f6.xlsx")))
        h = ds.hoso[0]
        self.assertIsNone(eng._after_captcha(1, engine.DemoRunner(1, config.Settings()), h, "Lưu kho"))
        self.assertEqual(h.step, "Làm tiếp sau CAPTCHA – Lưu kho")

        class Boom:
            def after_captcha(self):
                raise StepError("S-JS", "Hết thời gian chờ")

        h.step = ""
        self.assertIsNone(eng._after_captcha(1, Boom(), h))
        self.assertEqual(h.step, "Làm tiếp sau CAPTCHA")

    def test_stop_unblocks_captcha_wait(self):
        ds = _make_dataset()
        store = StateStore(os.path.join(self.tmp, "f3.xlsx"))
        store.update("9101", status=ST_CHUYENLD, done=ST_CHUYENLD)

        uploaded = []

        class ForeverCaptchaRunner(RealRunner):
            def __init__(self, n, settings, run_seed=0):
                self.n, self.s = n, settings

            def open(self):
                return "bgi.test"

            def begin_tb(self, h):
                pass

            def precheck(self, h, stage, step):   # trang giả: không có popup Quy trình để đọc
                return False

            def has_captcha(self):
                return True

            def show_for_captcha(self):
                pass

            def do(self, h, stage, step, attempt):
                if step == "⚠ Lưu kho hồ sơ quét":
                    self.upload_scan_files(h, lambda f: uploaded.append(f["kind"]))

            def screenshot(self, path):
                return ""

            def close(self):
                pass

        ev = queue.Queue()
        eng = Engine(ds, _stage_c_settings(), ev, store, runner_cls=ForeverCaptchaRunner)
        eng.captcha_poll = 0.05
        eng.start()

        t0 = time.time()
        while 1 not in eng.waiting_captcha() and time.time() - t0 < 3:
            time.sleep(0.01)
        self.assertEqual(eng.waiting_captcha(), [1])

        eng.stop()
        t0 = time.time()
        while eng.alive > 0 and time.time() - t0 < 3:
            time.sleep(0.02)
        self.assertEqual(eng.alive, 0)
        self.assertEqual(uploaded, [])

    def test_session_bring_to_front_uses_cdp_show_and_has_captcha(self):
        s = config.Settings()
        sess = chrome.Session(2, s)
        with mock.patch.object(cdp, "show") as m_show:
            sess.bring_to_front()
            m_show.assert_called_once_with(2, s)

        sess.driver = mock.MagicMock()
        sess.driver.execute_script.return_value = True
        self.assertTrue(sess.has_captcha())
        sess.driver.execute_script.assert_called_once()
        self.assertIn("iframe", sess.driver.execute_script.call_args[0][0])

    def test_ui_captcha_banner(self):
        from vbdlis_auto.ui import App

        app = App()
        app.withdraw()
        try:
            app.engine = mock.MagicMock()
            app.engine.alive = 1
            app.engine.paused = False
            app.engine._stop.is_set.return_value = False
            app.workers_state[1] = ("captcha", "9101", "Vui lòng giải CAPTCHA (trước khi đẩy TBXN)")
            app._paint_banner(True, "")
            self.assertEqual(app._banner_key, "captcha")
            self.assertIn("Vui lòng giải CAPTCHA", app.l_banner.cget("text"))
            self.assertIn("Tiếp tục", app.b_banner.cget("text"))
            app._resume_captcha()
            app.engine.resume_captcha.assert_called_once_with()
        finally:
            app.destroy()


if __name__ == "__main__":
    unittest.main()
