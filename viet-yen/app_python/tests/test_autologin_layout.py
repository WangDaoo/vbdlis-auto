"""Tự đăng nhập (mã Google Authenticator dùng chung) + xếp lưới cửa sổ Chrome – phần logic, không cần Chrome.
Chạy: python -m unittest tests.test_autologin_layout -v
"""
import collections
import os
import queue
import tempfile
import time
import types
import unittest

os.environ.setdefault("VBDLIS_AUTO_HOME", tempfile.mkdtemp(prefix="vbdlis_al_test_"))

from vbdlis_auto import cdp, ui  # noqa: E402


class GridTest(unittest.TestCase):
    AREA = (0, 0, 1366, 728)

    def _inside(self, boxes, area):
        x, y, w, h = area
        for l, t, cw, ch in boxes:
            self.assertGreaterEqual(l, x)
            self.assertGreaterEqual(t, y)
            self.assertLessEqual(l + cw, x + w)
            self.assertLessEqual(t + ch, y + h)

    def test_counts(self):
        for n in (0, 1, 2, 3, 4, 7, 12, 20, 32):
            self.assertEqual(len(cdp.grid(n, self.AREA)), n)
            self.assertEqual(len(cdp.cascade(n, self.AREA)), n)

    def test_min_size_and_inside(self):
        for n in (1, 2, 4, 6, 9, 20, 32):
            boxes = cdp.grid(n, self.AREA)
            self._inside(boxes, self.AREA)
            if n <= 4:
                self.assertTrue(all(b[2] >= cdp.MIN_W and b[3] >= cdp.MIN_H for b in boxes))

    def test_small_count_no_overlap(self):
        boxes = cdp.grid(4, self.AREA)
        self.assertEqual(len(set((b[0], b[1]) for b in boxes)), 4)
        self.assertEqual(boxes[0][:2], (0, 0))

    def test_layers_when_many(self):
        boxes = cdp.grid(20, self.AREA)          # 1366 px chỉ đủ 2 cột × 2 hàng ô ≥ 520×260 → nhiều lớp
        self.assertNotEqual(boxes[0][:2], boxes[4][:2])      # lớp 2 lệch khỏi lớp 1
        self.assertEqual((boxes[4][0] - boxes[0][0], boxes[4][1] - boxes[0][1]), (28, 28))

    def test_offset_area(self):
        area = (546, 0, 820, 728)                 # 3/5 bên phải
        boxes = cdp.grid(3, area)
        self._inside(boxes, area)
        self.assertTrue(all(b[0] >= 546 for b in boxes))

    def test_cascade_inside(self):
        boxes = cdp.cascade(12, self.AREA)
        self._inside(boxes, self.AREA)
        self.assertEqual(boxes[0][:2], (0, 0))


class ClassifyTest(unittest.TestCase):
    BASE = "https://bgi.example/app/"

    def test_order(self):
        c = cdp.classify
        self.assertEqual(c({}, self.BASE), "wait")
        self.assertEqual(c({"captcha": True, "pw": True}, self.BASE), "captcha")
        self.assertEqual(c({"pw": True, "otp": True}, self.BASE), "pw")
        self.assertEqual(c({"otp": True, "url": self.BASE}, self.BASE), "otp")
        self.assertEqual(c({"url": self.BASE + "x", "ready": "complete"}, self.BASE), "in")
        self.assertEqual(c({"url": self.BASE, "ready": "loading"}, self.BASE), "wait")
        self.assertEqual(c({"url": "https://sso.example/login", "ready": "complete"}, self.BASE), "wait")


def fake_app():
    """Đối tượng tối thiểu mang các hàm OTP của ui.App (không dựng cửa sổ Tk)."""
    a = types.SimpleNamespace(events=queue.Queue(), sessions={}, _al_busy=set(), _otp=("", 0.0),
                              _otp_tried=collections.defaultdict(set), settings=types.SimpleNamespace(workers=3, hide_chrome=False),
                              logs=[])
    for name in ("otp_remember", "_otp_fresh", "_otp_one", "_al_done", "autologin_otp"):
        setattr(a, name, getattr(ui.App, name).__get__(a))
    a._paint_session = lambda *x: None
    a.log_line = lambda *x: a.logs.append(x)
    return a


class OtpTest(unittest.TestCase):
    def setUp(self):
        self.calls = []
        self.answer = {}
        self._orig = cdp.login_otp, cdp.hide, cdp.show

        def login_otp(n, s, code, remember=True, timeout=20):
            self.calls.append((n, code))
            return self.answer.get(code, ("otp_bad", "Mã bị từ chối"))
        cdp.login_otp = login_otp
        cdp.hide = cdp.show = lambda *x: None
        self.s = types.SimpleNamespace(hide_chrome=False, workers=3)

    def tearDown(self):
        cdp.login_otp, cdp.hide, cdp.show = self._orig

    def _drain(self, a):
        out = []
        while not a.events.empty():
            out.append(a.events.get_nowait())
        return out

    def test_fresh_code_reused_once(self):
        a = fake_app()
        a.otp_remember("123456")
        self.answer["123456"] = ("in", "Đã đăng nhập")
        a._al_done(1, "otp", "Chờ mã", self.s, True)        # luồng tới bước mã sau khi đã gõ sẵn
        self.assertEqual(self.calls, [(1, "123456")])
        self.assertIn(("session", 1, ("ok", "Đã đăng nhập")), self._drain(a))
        self.assertNotIn(1, a._al_busy)

    def test_rejected_code_not_resent(self):
        a = fake_app()
        a.otp_remember("000000")
        a._al_done(2, "otp", "Chờ mã", self.s, True)
        self.assertEqual(self.calls, [(2, "000000")])        # thử 1 lần, bị từ chối → không lặp
        ev = self._drain(a)
        self.assertEqual(ev[-1], ("session", 2, ("otp", "Mã bị từ chối")))
        a.sessions = {2: ("otp", "Mã bị từ chối")}
        self.assertEqual(a._otp_fresh(2), "")
        self.assertEqual(a.autologin_otp("000000", True), 0)  # bấm gửi lại đúng mã đó → 0 luồng

    def test_stale_code_not_used(self):
        a = fake_app()
        a._otp = ("123456", time.monotonic() - 60)            # mã gõ từ hơn 45 giây trước
        a._al_done(1, "otp", "Chờ mã", self.s, True)
        self.assertEqual(self.calls, [])
        self.assertEqual(self._drain(a), [("session", 1, ("otp", "Chờ mã"))])

    def test_send_to_waiting_only(self):
        a = fake_app()
        a.sessions = {1: ("otp", ""), 2: ("ok", ""), 3: ("otp", "")}
        a._al_busy.add(3)                                     # luồng 3 còn đang điền mật khẩu
        self.answer["654321"] = ("in", "ok")
        self.assertEqual(a.autologin_otp("654321", True), 1)
        ev = []
        for _ in range(100):
            ev += self._drain(a)
            if ("session", 1, ("ok", "ok")) in ev and 1 not in a._al_busy:
                break
            time.sleep(0.02)
        self.assertEqual(self.calls, [(1, "654321")])
        self.assertIn(("session", 1, ("ok", "ok")), ev)
        self.assertEqual(a._al_busy, {3})

    def test_captcha_and_error_states(self):
        a = fake_app()
        a._al_done(1, "captcha", "Trang đòi captcha", self.s, True)
        a._al_done(2, "err", "Sai mật khẩu", self.s, True)
        sess = [e for e in self._drain(a) if e[0] == "session"]
        self.assertEqual(sess, [("session", 1, ("login", "Trang đòi captcha")), ("session", 2, ("err", "Sai mật khẩu"))])


if __name__ == "__main__":
    unittest.main()
