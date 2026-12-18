"""Kiểm tra chuyển EXE sang máy khác, không tải trình duyệt trong bài kiểm thử."""
import os
import sys
import tempfile
import unittest
from concurrent.futures import ThreadPoolExecutor
from pathlib import Path
from unittest.mock import patch

from desktop import portable
from desktop.server import Workspace, load_module


class PortableTests(unittest.TestCase):
    def test_folder_beside_exe_and_data_in_user_home(self):
        with tempfile.TemporaryDirectory() as home, \
                patch.dict(os.environ, VBDLIS_AUTO_HOME=home), \
                patch.object(sys, "frozen", True, create=True), \
                patch.object(sys, "executable", str(Path(home) / "Ứng dụng" / "VBDLIS.exe")):
            workspace = Workspace()
            try:
                self.assertEqual(workspace.captcha_dir, Path(home) / "Ứng dụng" / "Captcha")
                self.assertEqual(workspace.root, Path(home) / "VbdlisDesk")
            finally:
                workspace.close()

    def test_portable_uses_installed_chrome_without_downloading(self):
        adapter = load_module("bac-lung", "backend")
        settings = adapter.config.Settings(chrome_path="custom.exe")
        with patch.object(sys, "frozen", True, create=True), \
                patch.object(adapter.chrome, "find_chrome_exe", return_value="custom.exe"), \
                patch.object(adapter.chrome, "launch", return_value=(True, "")) as launch, \
                patch("desktop.portable.managed_chrome") as fetch:
            self.assertTrue(adapter.launch_chrome(1, settings)[0])
            fetch.assert_not_called()
            launch.assert_called_once_with(1, settings)

    def test_portable_missing_browser_keeps_settings_unchanged(self):
        with patch.object(sys, "frozen", True, create=True), \
                patch("desktop.portable.managed_chrome", return_value="cache/chrome.exe") as fetch:
            for key in ("bac-lung", "nghia-phuong", "viet-yen"):
                adapter = load_module(key, "backend")
                settings = adapter.config.Settings()
                with patch.object(adapter.chrome, "find_chrome_exe", return_value=""), \
                        patch.object(load_module(key, "chrome"), "launch", return_value=(True, "")) as launch:
                    self.assertTrue(adapter.launch_chrome(1, settings)[0])
                    self.assertEqual(launch.call_args.args[1].chrome_path, "cache/chrome.exe")
                    self.assertEqual(settings.chrome_path, "")
            self.assertEqual(fetch.call_count, 3)

    def test_first_launch_shares_one_download_for_all_workers(self):
        with tempfile.TemporaryDirectory() as home, patch.object(portable, "_browser", ""), \
                patch.object(portable, "_retry_after", 0), \
                patch("selenium.webdriver.common.selenium_manager.SeleniumManager.binary_paths") as fetch:
            exe = Path(home) / "chrome.exe"
            exe.touch()
            fetch.return_value = {"browser_path": str(exe)}
            with ThreadPoolExecutor(max_workers=4) as workers:
                paths = list(workers.map(lambda _: portable.managed_chrome(), range(32)))
            self.assertEqual(paths, [str(exe)] * 32)
            fetch.assert_called_once()

    def test_unavailable_browser_does_not_retry_per_worker(self):
        with patch.object(portable, "_browser", ""), patch.object(portable, "_retry_after", 0), \
                patch("selenium.webdriver.common.selenium_manager.SeleniumManager.binary_paths",
                      side_effect=OSError("offline")) as fetch:
            for _ in range(32):
                with self.assertRaisesRegex(RuntimeError, "Kiểm tra kết nối mạng"):
                    portable.managed_chrome()
            fetch.assert_called_once()
