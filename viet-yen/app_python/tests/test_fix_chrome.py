"""Kiểm thử sửa lỗi R10 và R12 trong vbdlis_auto/chrome.py.

Không mở Chrome, không kết nối mạng – dùng mock hoàn toàn.
"""
import os
import tempfile
import unittest
from unittest.mock import MagicMock, patch

HOME = tempfile.mkdtemp(prefix="vbdlis_chrome_test_")
os.environ["VBDLIS_AUTO_HOME"] = HOME

from vbdlis_auto import config  # noqa: E402
from vbdlis_auto.chrome import _profile_in_use, launch  # noqa: E402

FAKE_SETTINGS = config.Settings(
    base_url="https://bgi.mplis.gov.vn/",
    chrome_path="/fake/chrome.exe",
)


class TestProfileInUse(unittest.TestCase):
    """Kiểm tra hàm phụ _profile_in_use."""

    def test_no_lockfile_returns_false(self):
        d = tempfile.mkdtemp()
        self.assertFalse(_profile_in_use(d))

    def test_lockfile_openable_returns_false(self):
        """Lockfile tồn tại nhưng ta mở được → Chrome không giữ."""
        d = tempfile.mkdtemp()
        lf = os.path.join(d, "lockfile")
        with open(lf, "wb") as f:
            f.write(b"")
        self.assertFalse(_profile_in_use(d))

    def test_lockfile_permission_error_returns_true(self):
        """OSError khi mở lockfile → Chrome đang giữ exclusive lock."""
        d = tempfile.mkdtemp()
        lf = os.path.join(d, "lockfile")
        with open(lf, "wb") as f:
            f.write(b"")
        with patch("builtins.open", side_effect=PermissionError("locked")):
            self.assertTrue(_profile_in_use(d))


class TestLaunch(unittest.TestCase):
    """Kiểm tra hàm launch() với các kịch bản khác nhau."""

    def _base_patches(self):
        """Trả về dict các patch dùng chung."""
        return {
            "devtools": patch("vbdlis_auto.chrome.devtools_tabs", return_value=None),
            "popen": patch("vbdlis_auto.chrome.subprocess.Popen"),
            "sleep": patch("vbdlis_auto.chrome.time.sleep"),
            "profile_in_use": patch("vbdlis_auto.chrome._profile_in_use", return_value=False),
            "find_exe": patch("vbdlis_auto.chrome.find_chrome_exe", return_value="/fake/chrome.exe"),
            "makedirs": patch("vbdlis_auto.chrome.os.makedirs"),
            "clear_locks": patch("vbdlis_auto.chrome._clear_stale_locks"),
        }

    # --- Kịch bản 1: Cổng đã phản hồi → dùng lại, không spawn ---
    def test_port_already_up_returns_true_no_popen(self):
        """R12-prereq: Cổng DevTools đã mở → trả về True, Popen không được gọi."""
        with patch("vbdlis_auto.chrome.devtools_tabs", return_value=[{"type": "page"}]) as mock_dt, \
             patch("vbdlis_auto.chrome.subprocess.Popen") as mock_popen:
            ok, msg = launch(1, FAKE_SETTINGS)
        self.assertTrue(ok)
        self.assertIn("đang chạy", msg)
        mock_popen.assert_not_called()

    # --- Kịch bản 2: Hồ sơ bị khóa, cổng chưa mở → False, Popen không được gọi (R10) ---
    def test_profile_in_use_no_port_returns_false_no_popen(self):
        """R10: Chrome giữ hồ sơ nhưng không có debug port → báo lỗi, không spawn."""
        with patch("vbdlis_auto.chrome.devtools_tabs", return_value=None), \
             patch("vbdlis_auto.chrome.find_chrome_exe", return_value="/fake/chrome.exe"), \
             patch("vbdlis_auto.chrome.os.makedirs"), \
             patch("vbdlis_auto.chrome._profile_in_use", return_value=True) as mock_locked, \
             patch("vbdlis_auto.chrome.subprocess.Popen") as mock_popen:
            ok, msg = launch(1, FAKE_SETTINGS)
        self.assertFalse(ok)
        self.assertIn("đóng cửa sổ Chrome", msg)
        self.assertIn("luồng 1", msg)
        mock_popen.assert_not_called()
        mock_locked.assert_called_once()

    # --- Kịch bản 3: Popen ok nhưng cổng không bao giờ mở → False (R12) ---
    def test_popen_ok_port_never_up_returns_false(self):
        """R12: Sau Popen, cổng không phản hồi sau tất cả lần thử → False."""
        with patch("vbdlis_auto.chrome.devtools_tabs", return_value=None), \
             patch("vbdlis_auto.chrome.find_chrome_exe", return_value="/fake/chrome.exe"), \
             patch("vbdlis_auto.chrome.os.makedirs"), \
             patch("vbdlis_auto.chrome._profile_in_use", return_value=False), \
             patch("vbdlis_auto.chrome._clear_stale_locks"), \
             patch("vbdlis_auto.chrome.subprocess.Popen") as mock_popen, \
             patch("vbdlis_auto.chrome.time.sleep"):
            ok, msg = launch(2, FAKE_SETTINGS)
        self.assertFalse(ok)
        self.assertIn("không phản hồi", msg)
        mock_popen.assert_called_once()

    # --- Kịch bản 4: Popen ok, cổng mở sau vài lần poll → True (R12) ---
    def test_popen_ok_port_comes_up_returns_true(self):
        """R12: Sau Popen, cổng phản hồi ở lần poll thứ 3 → True."""
        call_count = [0]

        def fake_devtools(port, timeout=1.0):
            # Lần đầu (trước Popen check): None; sau đó: None, None, có tab
            call_count[0] += 1
            if call_count[0] <= 3:
                return None
            return [{"type": "page", "url": "https://bgi.mplis.gov.vn/"}]

        with patch("vbdlis_auto.chrome.devtools_tabs", side_effect=fake_devtools), \
             patch("vbdlis_auto.chrome.find_chrome_exe", return_value="/fake/chrome.exe"), \
             patch("vbdlis_auto.chrome.os.makedirs"), \
             patch("vbdlis_auto.chrome._profile_in_use", return_value=False), \
             patch("vbdlis_auto.chrome._clear_stale_locks"), \
             patch("vbdlis_auto.chrome.subprocess.Popen") as mock_popen, \
             patch("vbdlis_auto.chrome.time.sleep"):
            ok, msg = launch(3, FAKE_SETTINGS)
        self.assertTrue(ok)
        self.assertIn("đăng nhập", msg)
        mock_popen.assert_called_once()

    # --- Kịch bản 5: Chrome.exe không tìm thấy → False, Popen không được gọi ---
    def test_no_chrome_exe_returns_false(self):
        with patch("vbdlis_auto.chrome.devtools_tabs", return_value=None), \
             patch("vbdlis_auto.chrome.find_chrome_exe", return_value=""), \
             patch("vbdlis_auto.chrome.subprocess.Popen") as mock_popen:
            ok, msg = launch(1, FAKE_SETTINGS)
        self.assertFalse(ok)
        self.assertIn("chrome.exe", msg)
        mock_popen.assert_not_called()


if __name__ == "__main__":
    unittest.main()
