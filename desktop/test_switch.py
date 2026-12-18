"""Chuyển tài khoản trên các trang nội bộ, không kết nối VBDLIS."""
import json
import os
from pathlib import Path
import tempfile
import threading
import unittest
from unittest.mock import patch

from desktop.server import Workspace


class SwitchTests(unittest.TestCase):
    def setUp(self):
        self.home = tempfile.TemporaryDirectory()
        self.addCleanup(self.home.cleanup)
        env = patch.dict(os.environ, VBDLIS_AUTO_HOME=self.home.name)
        env.start()
        self.addCleanup(env.stop)
        self.app = Workspace(test_mode=True)
        self.addCleanup(self.app.close)
        self.tab = self.app.get("nghia-phuong")
        self.tab.settings.extra["hud"] = False
        self.tab.update_settings(dict(mode="real", tai_khoan="demo.np", workers=3,
                                      switch_password="fake-test-password"))
        self.show = patch.object(self.tab, "chrome_visibility")
        self.shown = self.show.start()
        self.addCleanup(self.show.stop)

    def test_credential_is_local_to_area_and_account(self):
        self.assertTrue(self.tab.full_state()["meta"]["switch_ready"])
        self.assertNotIn("fake-test-password", json.dumps(self.tab.full_state()))
        self.assertFalse(self.app.get("bac-lung").full_state()["meta"]["switch_ready"])
        self.tab.update_settings({"tai_khoan": "demo.other"})
        self.assertFalse(self.tab.full_state()["meta"]["switch_ready"])
        for f in Path(self.home.name).rglob("*"):
            if f.is_file():
                self.assertNotIn(b"fake-test-password", f.read_bytes())

    @unittest.skipUnless(os.name == "nt", "Bảo vệ dữ liệu trên Windows")
    def test_optional_remember_and_forget(self):
        from desktop.switching import SwitchSecret
        tab = self.tab
        tab.update_settings(dict(switch_password="will-be-protected", switch_remember=True))
        restored = SwitchSecret(self.app.root, tab.key)
        self.assertEqual(restored.read(tab.settings), "will-be-protected")
        self.assertNotIn(b"will-be-protected", restored.path.read_bytes())
        tab.update_settings(dict(switch_forget=True))
        self.assertFalse(tab.full_state()["meta"]["switch_ready"])
        self.assertIsNone(SwitchSecret(self.app.root, tab.key).read(tab.settings))

    def test_only_mismatched_worker_and_fresh_check(self):
        sessions = {1: "ok", 2: "reauth", 3: "off"}
        def check(tab, n, settings):
            return sessions[n], ""
        def change(tab, n, settings, password, current):
            self.assertTrue(current())
            self.assertEqual(password, "fake-test-password")
            sessions[n] = "ok"
            return "ok", "Done"
        with patch.object(self.app, "session", side_effect=check), \
                patch("desktop.server.switch_account", side_effect=change) as switch:
            self.app.activate(self.tab.key)
            self.app.scan.result(3)
            self.assertEqual([c.args[1] for c in switch.call_args_list], [2])
            self.assertEqual(self.tab.sessions[2][0], "ok")
            self.shown.assert_not_called()
            self.app.require_sessions(self.tab, [1, 2])

    def test_failure_does_not_repeat_on_poll_or_try_other_profiles(self):
        with patch.object(self.app, "session", return_value=("reauth", "")), \
                patch("desktop.server.switch_account", return_value=("switch_failed", "Không đổi được")) as switch:
            self.app.activate(self.tab.key)
            self.app.scan.result(3)
            self.app.refresh_sessions(self.tab, periodic=True)
            self.app.scan.result(3)
            self.assertEqual(switch.call_count, 1)
            self.assertEqual(self.tab.sessions[1][0], "switch_failed")
            with self.assertRaises(ValueError):
                self.app.require_sessions(self.tab, [1])

    def test_initial_open_and_demo_do_not_sign_out(self):
        with patch.object(self.app, "session", return_value=("reauth", "")), \
                patch("desktop.server.switch_account") as switch:
            self.app.activate(self.tab.key, initial=True)
            self.app.scan.result(3)
            self.tab.update_settings({"mode": "demo"})
            self.app.activate(self.tab.key)
            switch.assert_not_called()

    def test_wrong_origin_or_ambiguous_identity_never_clicks(self):
        from desktop.switching import switch_account
        with patch.object(self.tab.module.cdp, "LoginPage") as login:
            page = login.return_value
            for site, names in [("https://invalid.example/", ["old.account"]),
                                (self.tab.settings.base_url, ["user.one", "user.two"])]:
                page.state.return_value = dict(url=site, names=names)
                status, _ = switch_account(self.tab, 1, self.tab.settings, "dummy", lambda: True)
                self.assertEqual(status, "switch_failed")
                page.c.eval.assert_not_called()
            page.state.return_value = dict(url=self.tab.settings.base_url, captcha=True)
            status, _ = switch_account(self.tab, 1, self.tab.settings, "dummy", lambda: True)
            self.assertEqual(status, "challenge")
            page.c.eval.assert_not_called()

    def test_running_area_defers_switch_until_released(self):
        source = self.app.get("bac-lung")
        source.settings.mode = "real"
        with patch.object(self.app, "session", return_value=("reauth", "")), \
                patch("desktop.server.switch_account", return_value=("switch_failed", "stop")) as switch:
            with patch.object(source, "_running", return_value=True):
                result = self.app.activate(self.tab.key)
                self.assertEqual(result["owner"], source.title)
                switch.assert_not_called()
            self.app.refresh_sessions(self.tab, periodic=True)
            self.app.scan.result(3)
            switch.assert_called_once()

    def test_rapid_switch_cancels_pending_login(self):
        entered, release = threading.Event(), threading.Event()
        def change(tab, n, settings, password, current):
            entered.set()
            release.wait(3)
            self.assertFalse(current())
            return "cancelled", ""
        with patch.object(self.app, "session", return_value=("reauth", "")), \
                patch("desktop.server.switch_account", side_effect=change) as switch:
            self.app.activate(self.tab.key)
            job = self.app.scan
            self.assertTrue(entered.wait(2))
            self.app.activate("viet-yen")
            release.set()
            job.result(3)
            self.assertEqual(switch.call_count, 1)
            self.assertFalse(self.app.switching)
            self.assertFalse(self.app.loaded["viet-yen"].sessions)
