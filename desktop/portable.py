"""Tìm Chrome cho các luồng trên máy Windows chưa cài trình duyệt này."""
from pathlib import Path
import threading
import time


_lock = threading.Lock()
_browser = ""
_retry_after = 0.0
_ERROR = ("Chưa tìm thấy Chrome và không tải được Chrome for Testing. "
          "Kiểm tra kết nối mạng hoặc cài Google Chrome rồi chạy lại.")


def managed_chrome():
    """Cả ba địa bàn dùng chung một lần chuẩn bị Chrome, kể cả khi mở nhiều luồng."""
    global _browser, _retry_after
    with _lock:
        if _browser and Path(_browser).is_file():
            return _browser
        if time.monotonic() < _retry_after:
            raise RuntimeError(_ERROR)
        try:
            from selenium.webdriver.common.selenium_manager import SeleniumManager
            paths = SeleniumManager().binary_paths(["--browser", "chrome", "--avoid-stats"])
            if not Path(paths["browser_path"]).is_file():
                raise FileNotFoundError("chrome.exe")
            _browser = paths["browser_path"]
            return _browser
        except Exception as exc:
            # Không để 32 luồng lần lượt tải lại khi máy đang mất mạng.
            _retry_after = time.monotonic() + 30
            raise RuntimeError(_ERROR) from exc
