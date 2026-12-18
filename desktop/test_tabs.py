"""Kiểm tra bằng dữ liệu mẫu, không mở Chrome hay truy cập VBDLIS."""
import json
import os
from pathlib import Path
import tempfile
import time
import unittest
from unittest.mock import patch

from desktop.server import Workspace, AREAS, profile_root


class TabTests(unittest.TestCase):
    def setUp(self):
        temp = tempfile.TemporaryDirectory()
        self.addCleanup(temp.cleanup)
        self.root = Path(temp.name)
        home = patch.dict(os.environ, VBDLIS_AUTO_HOME=temp.name)
        home.start()
        self.addCleanup(home.stop)
        self.app = Workspace(test_mode=True)
        self.addCleanup(self.app.close)

    def test_tabs_are_lazy_and_keep_their_own_sessions(self):
        self.assertEqual(len(self.app.loaded), 0)
        bl = self.app.get("bac-lung")
        self.assertEqual(len(self.app.loaded), 1)
        self.assertIs(bl, self.app.get("bac-lung"))
        tabs = [self.app.get(key) for key in AREAS]
        states = [tab.full_state() for tab in tabs]
        for key in ("data_dir", "logfile"):
            self.assertEqual(len({s["meta"][key] for s in states}), 3)
        self.assertEqual(len({s["meta"]["profiles_root"] for s in states}), 1)
        self.assertEqual(len({s["workers"][0]["port"] for s in states}), 1)
        self.assertEqual(len({s["settings"]["phuong_xa"] for s in states}), 3)
        bl.update_settings({"workers": 7, "stage_b": False})
        self.assertFalse(bl.settings.stage_b)
        self.assertEqual([t.settings.workers for t in tabs], [7, 2, 2])
        shared = str(self.root / "Shared")
        Path(shared).mkdir()
        with patch.object(bl.module.chrome, "devtools_tabs", return_value=None):
            tabs[2].update_settings({"profiles_dir": shared})
        self.assertTrue(all(t.full_state()["meta"]["profiles_root"] == shared for t in tabs))
        self.assertEqual(tabs[2].module.config.load_settings().profiles_dir, "")
        self.assertEqual(json.loads(self.app.profile_file.read_text("utf-8"))["profiles_dir"], shared)

    def test_shared_folder_normalizes_nested_profile_without_moving_any_files(self):
        folder = self.root / "shared"
        one = folder / "w1"
        (one / "Default").mkdir(parents=True)
        (one / "w1").mkdir()
        self.assertEqual(profile_root(one), folder)
        self.assertEqual(profile_root(folder), folder)
        self.assertTrue((one / "w1").is_dir())

    def test_32_workers_check_four_at_a_time(self):
        import threading
        tab = self.app.get("nghia-phuong")
        tab.settings.workers = 32
        tab.settings.mode = "real"
        lock = threading.Lock()
        active = peak = 0
        def check(tab, n, settings):
            nonlocal active, peak
            with lock:
                active += 1
                peak = max(active, peak)
            time.sleep(.012)
            with lock:
                active -= 1
            return "ok", str(n)
        with patch.object(self.app, "session", side_effect=check):
            self.app.activate(tab.key)
            self.app.scan.result(3)
        self.assertLessEqual(peak, 4)
        self.assertEqual(len(tab.sessions), 32)
        self.assertEqual([t["port"] for t in tab.full_state()["workers"]], list(range(9422, 9454)))

    def test_check_before_switch_and_before_run(self):
        bl = self.app.get("bac-lung")
        np = self.app.get("nghia-phuong")
        for t, user in [(bl, "user.bl"), (np, "user.np")]:
            t.update_settings({"mode": "real", "tai_khoan": user, "workers": 1})
        with patch.object(np.module.chrome, "quick_status", return_value=("vbdlis", "")), \
                patch.object(np, "chrome_visibility"), \
                patch.object(np.module.cdp, "check_login", return_value=(False, "W-TAIKHOAN - user.bl")):
            self.app.activate("nghia-phuong")
            with self.assertRaisesRegex(ValueError, "L1"):
                self.app.require_sessions(np, [1])
            self.assertEqual(np.sessions[1][0], "reauth")
        with patch.object(np.module.chrome, "quick_status", return_value=("vbdlis", "")), \
                patch.object(np.module.cdp, "check_login", return_value=(True, "user.np")):
            self.app.require_sessions(np, [1])
            self.assertEqual(np.sessions[1][0], "ok")
        with patch.object(np, "_running", return_value=True):
            self.app.activate("bac-lung")
            with self.assertRaisesRegex(ValueError, "Nghĩa Phương"):
                self.app.require_sessions(bl, [1])

    def test_wrong_session_stops_run_even_if_cached_as_correct(self):
        tab = self.app.get("bac-lung")
        src, _ = tab.module.tao_file_mau.write_samples(str(self.root))
        tab.load_file(src)
        tab.settings.mode = "real"
        tab.settings.dry_run = True
        tab.settings.tai_khoan = "user.bl"
        tab.settings.workers = 2
        tab.settings.chi_luong = "2"
        tab.sessions[2] = ("ok", "user.bl")
        with patch.object(tab.module.chrome, "quick_status", return_value=("vbdlis", "")), \
                patch.object(tab.module.cdp, "check_login", return_value=(True, "user.np")), \
                patch.object(tab, "chrome_visibility") as show, \
                patch.object(tab.module.Engine, "start") as start:
            with self.assertRaisesRegex(ValueError, "L2"):
                tab.start_run(None)
            start.assert_not_called()
            show.assert_not_called()
            self.assertEqual(tab.sessions[2][0], "reauth")
            tab.chrome_check([2])
            self.app.scanner.submit(lambda: None).result(3)
            self.assertEqual(tab.sessions[2][0], "reauth")
        tab.settings.tai_khoan = ""
        with self.assertRaisesRegex(ValueError, "tài khoản"):
            tab.start_run(None)

    def test_old_session_results_discarded_on_switch(self):
        import threading
        tab = self.app.get("bac-lung")
        tab.settings.mode = "real"
        tab.settings.tai_khoan = "user.bl"
        tab.settings.workers = 1
        entered, release = threading.Event(), threading.Event()
        def delayed(*_):
            entered.set()
            release.wait(3)
            return "ok", "user.bl"
        with patch.object(self.app, "session", side_effect=delayed):
            self.app.activate("bac-lung")
            self.assertTrue(entered.wait(2))
            self.app.activate("viet-yen")
            release.set()
            self.app.scanner.submit(lambda: None).result(3)
        self.assertEqual(tab.sessions, {})
        self.assertEqual(self.app.loaded["viet-yen"].sessions, {})

    def test_missing_secret_keeps_old_session_and_reports_mismatch(self):
        tab = self.app.get("nghia-phuong")
        tab.settings.mode = "real"
        tab.settings.tai_khoan = "user.np"
        tab.settings.workers = 3
        with patch.object(tab.module.chrome, "quick_status", return_value=("vbdlis", "")), \
                patch.object(tab.module.cdp, "check_login", side_effect=lambda n, _: (True, "user.bl" if n == 2 else "USER.NP")), \
                patch.object(tab, "chrome_visibility") as show:
            self.app.activate(tab.key)
            self.app.scanner.submit(lambda: None).result(3)
            self.assertEqual([tab.sessions[n][0] for n in (1, 2, 3)], ["ok", "reauth", "ok"])
            show.assert_not_called()
            self.app.require_sessions(tab, [1, 3])

    def test_independent_files_simulation_and_export(self):
        for area in AREAS:
            with self.subTest(area=area):
                tab = self.app.get(area)
                src, _ = tab.write_samples(str(self.root))
                tab.update_settings({"mode": "demo", "dry_run": True, "demo_loi_pct": 0, "demo_toc_do": 0.1})
                state = tab.load_file(src)
                json.dumps(state)
                self.assertTrue(state["meta"]["can_run"], state["meta"]["why"])
                first = next(h for h in state["hoso"] if not h["blocked"])
                self.assertIn(AREAS[area], first["dia_chi"])
                result = tab.start_run([first["tb"]])
                self.assertEqual(result["count"], 1)
                deadline = time.monotonic() + 12
                while (tab._running() or not tab.prog[0]) and time.monotonic() < deadline:
                    time.sleep(.08)
                end = tab.full_state()
                self.assertFalse(end["meta"]["running"])
                row = next(h for h in end["hoso"] if h["tb"] == first["tb"])
                self.assertEqual(row["worker"], "L1")
                self.assertIn("Lưu", row["step"])
                self.assertTrue(Path(tab.module.excel_io.export(tab.ds)).is_file())
        self.assertEqual(len({self.app.get(k).store.path for k in AREAS}), 3)

    def test_viet_yen_keeps_its_original_live_mode_limit(self):
        tab = self.app.get("viet-yen")
        src, _ = tab.module.tao_file_mau.write_samples(str(self.root))
        tab.load_file(src)
        tab.update_settings({"mode": "real"})
        self.assertFalse(tab.full_state()["meta"]["can_run"])
        with self.assertRaises(ValueError):
            tab.start_run(None)
