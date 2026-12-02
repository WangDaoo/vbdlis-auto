"""Kiểm thử quản lý luồng Chrome, thư mục lưu phiên (profiles) và chế độ đăng nhập thủ công / tự động.
Chạy: python -m unittest tests.test_workers_chrome -v
"""
import os
import tempfile
import unittest
from unittest.mock import patch

HOME = tempfile.mkdtemp(prefix="vbdlis_workers_test_")
os.environ["VBDLIS_AUTO_HOME"] = HOME

from vbdlis_auto import chrome, config, ui  # noqa: E402


class TestConfigProfilesAndLoginMode(unittest.TestCase):
    def setUp(self):
        p = config.settings_path()
        if os.path.exists(p):
            os.remove(p)

    def test_default_profiles_root_and_profile_dir(self):
        s = config.Settings()
        expected_root = os.path.join(config.data_dir(), "profiles")
        self.assertEqual(config.profiles_root(s), expected_root)
        self.assertEqual(config.profile_dir(1, s), os.path.join(expected_root, "w1"))
        self.assertEqual(config.profile_dir(5), os.path.join(expected_root, "w5"))

    def test_custom_profiles_dir_and_quote_stripping(self):
        custom = tempfile.mkdtemp(prefix="vbdlis_custom_prof_")
        s = config.Settings(profiles_dir=f'"{custom}"')
        self.assertEqual(config.profiles_root(s), os.path.normpath(os.path.abspath(custom)))
        self.assertEqual(config.profile_dir(3, s), os.path.join(os.path.normpath(os.path.abspath(custom)), "w3"))

    def test_login_mode_save_and_validate(self):
        s = config.Settings(workers=4, login_mode="auto", profiles_dir=tempfile.mkdtemp(prefix="vbdlis_p_"))
        config.save_settings(s)
        loaded = config.load_settings()
        self.assertEqual(loaded.workers, 4)
        self.assertEqual(loaded.login_mode, "auto")
        self.assertEqual(loaded.profiles_dir, s.profiles_dir)

        # giá trị login_mode lạ → quay về manual
        s.login_mode = "invalid_mode"
        config.save_settings(s)
        self.assertEqual(config.load_settings().login_mode, "manual")


class TestChromeProfileAndClose(unittest.TestCase):
    def test_launch_uses_custom_profiles_dir(self):
        custom = tempfile.mkdtemp(prefix="vbdlis_launch_prof_")
        s = config.Settings(chrome_path="/fake/chrome.exe", profiles_dir=custom)
        with patch("vbdlis_auto.chrome.devtools_tabs", side_effect=[None, [{"type": "page"}]]), \
             patch("vbdlis_auto.chrome.find_chrome_exe", return_value="/fake/chrome.exe"), \
             patch("vbdlis_auto.chrome._profile_in_use", return_value=False), \
             patch("vbdlis_auto.chrome.subprocess.Popen") as mock_popen, \
             patch("vbdlis_auto.chrome.time.sleep"):
            ok, _msg = chrome.launch(3, s)
        self.assertTrue(ok)
        args = mock_popen.call_args[0][0]
        expected_flag = f"--user-data-dir={os.path.join(os.path.abspath(custom), 'w3')}"
        self.assertIn(expected_flag, args)

    def test_profile_status_and_reset(self):
        custom = tempfile.mkdtemp(prefix="vbdlis_reset_prof_")
        s = config.Settings(profiles_dir=custom)
        path, has_data = chrome.profile_status(1, s)
        self.assertFalse(has_data)
        self.assertEqual(path, os.path.join(os.path.abspath(custom), "w1"))

        os.makedirs(os.path.join(path, "Default"), exist_ok=True)
        _, has_data = chrome.profile_status(1, s)
        self.assertTrue(has_data)

        # đang chạy → không cho xóa
        with patch("vbdlis_auto.chrome.devtools_tabs", return_value=[{"type": "page"}]):
            ok, msg = chrome.reset_profile(1, s)
        self.assertFalse(ok)
        self.assertIn("đang mở", msg)
        self.assertTrue(os.path.isdir(path))

        # đã đóng → xóa sạch
        with patch("vbdlis_auto.chrome.devtools_tabs", return_value=None), \
             patch("vbdlis_auto.chrome._profile_in_use", return_value=False):
            ok, _msg = chrome.reset_profile(1, s)
        self.assertTrue(ok)
        self.assertFalse(os.path.isdir(path))

    def test_close_chrome(self):
        with patch("vbdlis_auto.chrome.devtools_tabs", return_value=None):
            ok, msg = chrome.close(1)
        self.assertTrue(ok)
        self.assertIn("đã đóng", msg)

        with patch("vbdlis_auto.chrome.devtools_tabs", side_effect=[[{"type": "page"}], None]), \
             patch("vbdlis_auto.cdp.close_browser", return_value=True) as mock_close, \
             patch("vbdlis_auto.chrome.time.sleep"):
            ok, msg = chrome.close(2)
        self.assertTrue(ok)
        mock_close.assert_called_once_with(2)


class TestUIWorkersAndLoginControls(unittest.TestCase):
    def setUp(self):
        p = config.settings_path()
        if os.path.exists(p):
            os.remove(p)
        self.app = ui.App()
        self.app.withdraw()
        self.app.update_idletasks()

    def tearDown(self):
        try:
            self.app.destroy()
        except Exception:
            pass

    def test_add_and_remove_workers_syncs_all_views(self):
        self.assertEqual(self.app.settings.workers, 2)
        self.assertEqual(len(self.app.tv_wl.get_children()), 2)

        self.assertTrue(self.app.change_workers(+2))
        self.assertEqual(self.app.settings.workers, 4)
        self.assertEqual(self.app.v_workers.get(), "4")
        self.assertEqual(len(self.app.tv_wl.get_children()), 4)
        self.assertEqual(len(self.app.tv_w.get_children()), 4)

        self.assertTrue(self.app.change_workers(-1))
        self.assertEqual(self.app.settings.workers, 3)
        self.assertEqual(len(self.app.tv_wl.get_children()), 3)

        # biên tối thiểu 1
        self.app.set_workers(0)
        self.assertEqual(self.app.settings.workers, 1)

    def test_login_mode_switch_and_dialog_sync(self):
        self.app.set_login_mode("manual")
        self.assertEqual(self.app.settings.login_mode, "manual")
        self.assertIn("Mở Chrome", self.app.b_w_login.cget("text"))

        self.app._open_login()
        dlg = self.app.login_dlg
        self.assertIsNotNone(dlg)
        self.app.update_idletasks()
        self.assertTrue(bool(dlg.manual_frame.winfo_manager()))
        self.assertFalse(bool(dlg.auto_frame.winfo_manager()))

        self.app.set_login_mode("auto")
        self.app.update_idletasks()
        self.assertEqual(self.app.settings.login_mode, "auto")
        self.assertIn("Tự động", self.app.b_w_login.cget("text"))
        self.assertTrue(bool(dlg.auto_frame.winfo_manager()))
        self.assertFalse(bool(dlg.manual_frame.winfo_manager()))

        # thêm luồng khi LoginDialog đang mở → danh sách trong dialog tự cập nhật
        self.app.change_workers(+2)
        self.app.update_idletasks()
        self.assertEqual(len(dlg.labels), self.app.settings.workers)
        dlg.destroy()

    def test_set_and_reset_profiles_dir(self):
        custom = tempfile.mkdtemp(prefix="vbdlis_ui_prof_")
        self.assertTrue(self.app.set_profiles_dir(custom))
        self.assertEqual(self.app.settings.profiles_dir, os.path.normpath(custom))
        self.assertEqual(self.app.v_profiles_show.get(), os.path.normpath(os.path.abspath(custom)))

        self.assertTrue(self.app.set_profiles_dir(""))
        self.assertEqual(self.app.settings.profiles_dir, "")
        self.assertEqual(self.app.v_profiles_show.get(), os.path.join(config.data_dir(), "profiles"))


if __name__ == "__main__":
    unittest.main()
