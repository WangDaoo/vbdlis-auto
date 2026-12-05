"""Mở Chrome cho từng luồng và kiểm phiên đăng nhập.

Nguyên tắc (README §2, §7, §10):
- 1 luồng = 1 thư mục hồ sơ Chrome riêng = 1 phiên đăng nhập = đúng 1 tab VBDLIS.
  Hai tab chung một hồ sơ trên trang thật bị văng → app không bao giờ mở tab thứ hai.
- Chrome thường, KHÔNG có cờ tự động hóa. Đăng nhập: người dùng tự gõ, hoặc app điền hộ qua cổng
  DevTools (cdp.py) bằng tài khoản / mật khẩu / mã Google Authenticator người dùng gõ vào app
  (chỉ giữ trong bộ nhớ). CAPTCHA slider (#vbd-ajax-recaptcha): Session.solve_captcha() nhờ
  sider_captcha_solver kéo; không giải được thì đưa cửa sổ lên để người dùng làm tay.
  App gắn Selenium vào sau (debugger_address).
- Không chép / tiêm cookie giữa các luồng. Ngoại lệ: người dùng chủ động chọn 1 hồ sơ Chrome có sẵn
  để chép (chỉ đọc bản gốc) vào 1 luồng – import_profile().
"""
from __future__ import annotations

import glob
import json
import os
import re
import shutil
import subprocess
import time
import urllib.request

from . import config
# --- AI giải CAPTCHA slider (#vbd-ajax-recaptcha). os / time đã import phía trên. ---
import tempfile
from functools import lru_cache


@lru_cache(maxsize=1)
def _load_session_tools():
    """Chỉ nạp các thư viện phiên thật khi cần gắn WebDriver."""
    global ActionChains, By, WebDriverWait, EC, sider_solve, _SiderPredictor
    try:
        from selenium.webdriver.common.action_chains import ActionChains
        from selenium.webdriver.common.by import By
        from selenium.webdriver.support.ui import WebDriverWait
        from selenium.webdriver.support import expected_conditions as EC
    except ImportError:          # thiếu selenium thì Session.attach cũng không chạy; không chặn cả app lúc import
        ActionChains = By = WebDriverWait = EC = None  # type: ignore
    try:
        from sider_captcha_solver import solve as sider_solve
    except ImportError:
        sider_solve = None       # type: ignore
    try:                         # bản PyPI 1.0.3 không có hàm solve, chỉ có CaptchaPredictor
        from sider_captcha_solver import CaptchaPredictor as _SiderPredictor
    except ImportError:
        _SiderPredictor = None   # type: ignore


_sider_predictor = None


ActionChains = By = WebDriverWait = EC = sider_solve = _SiderPredictor = None


def _sider_distance(path: str) -> float:
    """Khoảng cách kéo (px). Nhận cả API mới solve()['distance'] và API 1.0.3 gap_x - slider_x."""
    global _sider_predictor
    result = None
    if sider_solve is not None:
        try:
            result = sider_solve(path, detailed=True)
        except TypeError:
            result = sider_solve(path)
    elif _SiderPredictor is not None:
        if _sider_predictor is None:
            _sider_predictor = _SiderPredictor(model_path="best", device="auto")
        result = _sider_predictor.predict(path)
    else:
        raise RuntimeError("chua cai sider-captcha-solver")
    if isinstance(result, (int, float)):
        return float(result)
    if not isinstance(result, dict):
        raise RuntimeError(f"AI tra {type(result).__name__}")
    if result.get("distance") is not None:
        return float(result["distance"])
    if result.get("sliding_distance") is not None:
        return float(result["sliding_distance"])
    gx, sx = result.get("gap_x"), result.get("slider_x")
    if gx is not None and sx is not None:
        return float(gx) - float(sx)
    raise RuntimeError("AI khong tra khoang cach")
# ------------------------------------------------------------------------------------

LOGIN_JS = "const isAcc = " + config.ACCOUNT_JS + ";" + r"""
const sel = 'header *, nav *, .navbar *, .main-header *, .page-header *, .top-menu *, .user-info *, .dropdown-user *';
const vals = new Set();
for (const el of document.querySelectorAll(sel)) {
  if (el.children.length || el.closest('.modal, [role="dialog"], table, .dropdown-menu')) continue;
  const r = el.getBoundingClientRect();
  if (!r.width || !r.height) continue;
  const t = (el.textContent || '').trim();
  if (isAcc(el, t)) vals.add(t.toLowerCase());
}
return {url: location.href, pw: !!document.querySelector('input[type=password]'), names: [...vals]};
"""


# ---------------------------------------------------------------- Chế độ nhẹ (tăng tốc tải trang)
# Chặn tải ảnh / font / đo lượt truy cập và ẨN (không xóa) các khối nặng bằng CSS.
# Không bao giờ xóa phần tử: VBDLIS là ứng dụng một trang, xóa phần tử có thể làm hỏng nút Lưu.
NHE_STYLE_ID = "vbdlis-auto-nhe"
NHE_IMG_FLAG = "--blink-settings=imagesEnabled=false"


def _nhe_unsafe(p: str) -> bool:
    """Mẫu chặn nguy hiểm: chặn JS / CSS / API / mọi thứ → form VBDLIS hỏng."""
    q = p.strip().lower()
    core = q.strip("*")
    if not core or core in (".", "/", "http:", "https:", "http://", "https://"):
        return True
    if "/api" in q or "api/" in q:
        return True
    for ext in (".js", ".mjs", ".css", ".json", ".html", ".htm", ".aspx", ".ashx", ".asmx"):
        if core.endswith(ext) or (ext + "?") in core:
            return True
    return False


def nhe_patterns(raw: str) -> tuple[list[str], list[str]]:
    """Tách chuỗi mẫu chặn → (dùng được, bị loại vì nguy hiểm)."""
    ok, bad = [], []
    for p in re.split(r"[\s,;]+", raw or ""):
        if not p:
            continue
        (bad if _nhe_unsafe(p) else ok).append(p)
    return list(dict.fromkeys(ok)), list(dict.fromkeys(bad))


def nhe_selectors(raw: str) -> list[str]:
    """Tách bộ chọn CSS (cách nhau bởi dấu phẩy hoặc xuống dòng); bỏ bộ chọn ẩn cả trang."""
    out = []
    for sel in re.split(r"[,\n]+", raw or ""):
        sel = sel.strip()
        if not sel or re.fullmatch(r"(html|body|\*|:root|#app|app-root|form|main)", sel, re.I) or "{" in sel or "}" in sel:
            continue
        out.append(sel)
    return list(dict.fromkeys(out))


def nhe_script(selectors: list[str]) -> str:
    """JS chèn thẻ <style> ẩn các khối – chạy được cả trước khi trang dựng xong."""
    css = ",".join(selectors) + "{display:none !important}" if selectors else ""
    return ("(function(){var id=%s,css=%s;if(!css)return;"
            "function put(){if(document.getElementById(id))return;"
            "var st=document.createElement('style');st.id=id;st.textContent=css;"
            "(document.head||document.documentElement).appendChild(st);}"
            "if(document.documentElement)put();else document.addEventListener('DOMContentLoaded',put);})();"
            ) % (json.dumps(NHE_STYLE_ID), json.dumps(css))


def apply_nhe(driver, settings: config.Settings) -> str:
    """Bật chế độ nhẹ cho tab Selenium đang gắn. Trả về tóm tắt để ghi nhật ký."""
    pats, bad = nhe_patterns(settings.nhe_chan)
    sels = nhe_selectors(settings.nhe_an)
    driver.execute_cdp_cmd("Network.enable", {})
    driver.execute_cdp_cmd("Network.setBlockedURLs", {"urls": pats})
    if sels:
        js = nhe_script(sels)
        driver.execute_cdp_cmd("Page.addScriptToEvaluateOnNewDocument", {"source": js})
        driver.execute_script(js)                       # trang đang mở cũng ẩn luôn
    msg = f"Chế độ nhẹ: chặn {len(pats)} mẫu, ẩn {len(sels)} khối"
    if bad:
        msg += f" · bỏ {len(bad)} mẫu nguy hiểm ({' '.join(bad)[:60]})"
    return msg


def remove_nhe(driver) -> None:
    """Tắt chặn tải và gỡ thẻ ẩn khối trên trang đang mở (lần tải trang sau sẽ bình thường khi gắn lại)."""
    driver.execute_cdp_cmd("Network.setBlockedURLs", {"urls": []})
    driver.execute_script("var e=document.getElementById(arguments[0]);if(e)e.remove();", NHE_STYLE_ID)


def find_chrome_exe(configured: str = "") -> str:
    if configured and os.path.isfile(configured):
        return configured
    try:
        import winreg
        for hive in (winreg.HKEY_CURRENT_USER, winreg.HKEY_LOCAL_MACHINE):
            try:
                with winreg.OpenKey(hive, r"SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\chrome.exe") as k:
                    p = winreg.QueryValue(k, None)
                    if p and os.path.isfile(p):
                        return p
            except OSError:
                pass
    except ImportError:
        pass
    for base in (os.environ.get("PROGRAMFILES"), os.environ.get("PROGRAMFILES(X86)"), os.environ.get("LOCALAPPDATA")):
        if base:
            p = os.path.join(base, "Google", "Chrome", "Application", "chrome.exe")
            if os.path.isfile(p):
                return p
    return shutil.which("chrome") or shutil.which("chrome.exe") or ""


def devtools_tabs(port: int, timeout: float = 1.0) -> list[dict] | None:
    """Danh sách tab qua cổng DevTools (không cần chromedriver). None = Chrome không chạy ở cổng này."""
    try:
        with urllib.request.urlopen(f"http://127.0.0.1:{port}/json/list", timeout=timeout) as r:
            return [t for t in json.load(r) if t.get("type") == "page"]
    except (OSError, ValueError):
        return None


def _clear_stale_locks(profile: str) -> None:
    for name in ("SingletonLock", "SingletonCookie", "SingletonSocket"):
        for p in glob.glob(os.path.join(profile, name)):
            try:
                os.remove(p)
            except OSError:
                pass


def _profile_in_use(profile: str) -> bool:
    """True nếu Chrome đang giữ hồ sơ này mở (Windows: giữ 'lockfile' với quyền exclusive).

    Trên Windows, Chrome tạo file 'lockfile' trong thư mục hồ sơ và giữ mở với
    quyền truy cập độc quyền (exclusive) trong suốt thời gian chạy.  Nếu ta
    không thể mở file đó để ghi thì nghĩa là Chrome đang giữ nó.
    """
    lock = os.path.join(profile, "lockfile")
    if not os.path.exists(lock):
        return False
    try:
        # Thử mở để ghi – nếu Chrome đang giữ exclusive lock thì sẽ bị PermissionError
        with open(lock, "r+b"):
            pass
        return False
    except OSError:
        return True


def _no_password_prompt(profile: str) -> None:
    """Tắt trình quản lý mật khẩu của Chrome trong hồ sơ luồng: không hiện bong bóng «Lưu mật khẩu?»
    và không lưu mật khẩu VBDLIS vào hồ sơ. Gọi khi hồ sơ chưa mở (Chrome ghi đè Preferences lúc chạy)."""
    path = os.path.join(profile, "Default", "Preferences")
    try:
        os.makedirs(os.path.dirname(path), exist_ok=True)
        data = {}
        if os.path.exists(path):
            with open(path, encoding="utf-8") as f:
                data = json.load(f)
            if not isinstance(data, dict):
                return
        data["credentials_enable_service"] = False
        prof = data.get("profile")
        if not isinstance(prof, dict):
            prof = data["profile"] = {}
        prof["password_manager_enabled"] = False
        with open(path, "w", encoding="utf-8") as f:
            json.dump(data, f)
    except (OSError, ValueError):
        pass


# Số lần và khoảng cách poll sau khi Popen (5 s tổng)
_POLL_ATTEMPTS = 10
_POLL_SLEEP = 0.5


def launch(n: int, settings: config.Settings) -> tuple[bool, str]:
    """Mở Chrome thường (hiện) cho luồng n ở trang VBDLIS. Đã chạy sẵn thì không mở thêm."""
    port = config.port_of(n)

    # Nếu cổng đã phản hồi → Chrome luồng này đang chạy đúng cách, dùng lại
    if devtools_tabs(port) is not None:
        return True, f"Chrome luồng {n} đang chạy (cổng {port})"

    exe = find_chrome_exe(settings.chrome_path)
    if not exe:
        return False, "Không tìm thấy chrome.exe – điền đường dẫn ở tab Cài đặt"
    prof = config.profile_dir(n, settings)
    os.makedirs(prof, exist_ok=True)

    # R10: Phát hiện Chrome đang dùng hồ sơ này nhưng KHÔNG có cổng gỡ lỗi.
    # Nếu ta spawn Chrome mới, singleton IPC sẽ chuyển lệnh cho Chrome cũ và
    # mở thêm tab VBDLIS trong cửa sổ hiện có → vi phạm quy tắc 1 tab.
    if _profile_in_use(prof):
        return False, (
            f"Chrome đang dùng hồ sơ luồng {n} nhưng chưa bật cổng gỡ lỗi "
            f"– hãy đóng cửa sổ Chrome đó rồi bấm Mở Chrome lại"
        )

    _clear_stale_locks(prof)
    _no_password_prompt(prof)
    args = [exe, f"--user-data-dir={prof}", f"--remote-debugging-port={port}",
            "--remote-allow-origins=http://127.0.0.1", "--no-first-run", "--no-default-browser-check",
            "--new-window", settings.base_url]
    if getattr(settings, "che_do_nhe", False):
        args.insert(-1, NHE_IMG_FLAG)                  # không tải ảnh ngay cả lúc đăng nhập tay
    flags = getattr(subprocess, "CREATE_NEW_PROCESS_GROUP", 0) | getattr(subprocess, "DETACHED_PROCESS", 0)
    subprocess.Popen(args, close_fds=True, creationflags=flags,
                     stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)

    # R12: Poll để xác nhận cổng thực sự mở (phát hiện trường hợp singleton IPC
    # nhận lệnh và process mới thoát ngay mà không bao giờ bind cổng gỡ lỗi).
    for _ in range(_POLL_ATTEMPTS):
        time.sleep(_POLL_SLEEP)
        if devtools_tabs(port) is not None:
            return True, f"Đã mở Chrome luồng {n} – đăng nhập (mật khẩu + mã Google Authenticator) rồi bấm Kiểm tra"

    return False, (
        f"Chrome mở nhưng cổng {port} không phản hồi – "
        f"có thể Chrome đang chạy sẵn ở chế độ bình thường; đóng Chrome và thử lại"
    )


def quick_status(n: int, settings: config.Settings) -> tuple[str, str]:
    """Trạng thái nhanh từ cổng DevTools: ('off'|'login'|'tabs'|'vbdlis'|'other', mô tả)."""
    return tab_status(devtools_tabs(config.port_of(n)), settings)


def tab_status(tabs, settings):
    if tabs is None:
        return "off", "Chrome chưa mở"
    vb = [t for t in tabs if t.get("url", "").startswith(settings.base_url)]
    if len(vb) > 1:
        return "tabs", f"Có {len(vb)} tab VBDLIS trong cùng hồ sơ – đóng bớt, chỉ để 1 tab (2 tab sẽ văng)"
    if not vb:
        return "other", "Chưa ở trang VBDLIS (có thể đang ở trang đăng nhập)"
    if re.search(r"/(login|dang-nhap|account/login)", vb[0].get("url", ""), re.I):
        return "login", "Đang ở trang đăng nhập"
    return "vbdlis", "Đang ở VBDLIS – bấm Kiểm tra để xác nhận đã đăng nhập"


def profile_status(n: int, settings: config.Settings | None = None) -> tuple[str, bool]:
    """(đường dẫn thư mục hồ sơ Chrome của luồng n, True nếu đã có dữ liệu phiên)."""
    prof = config.profile_dir(n, settings)
    has_data = os.path.isdir(os.path.join(prof, "Default"))
    return prof, has_data


def close(n: int, timeout: float = 3.0) -> tuple[bool, str]:
    """Đóng Chrome của luồng n qua DevTools (giữ nguyên dữ liệu hồ sơ/phiên)."""
    from . import cdp
    port = config.port_of(n)
    if devtools_tabs(port) is None:
        return True, f"Chrome luồng {n} đã đóng sẵn"
    if not cdp.close_browser(n):
        return False, f"Không gửi được lệnh đóng tới Chrome luồng {n} (cổng {port})"
    deadline = time.time() + max(0.2, timeout)
    while time.time() < deadline:
        time.sleep(0.2)
        if devtools_tabs(port) is None:
            return True, f"Đã đóng Chrome luồng {n}"
    return False, f"Chrome luồng {n} chưa đóng hẳn sau {timeout:.0f}s"


def reset_profile(n: int, settings: config.Settings) -> tuple[bool, str]:
    """Xóa sạch dữ liệu phiên Chrome của luồng n (chỉ khi Chrome luồng đó đã đóng)."""
    port = config.port_of(n)
    prof = config.profile_dir(n, settings)
    if devtools_tabs(port) is not None or _profile_in_use(prof):
        return False, f"Chrome luồng {n} đang mở – hãy đóng cửa sổ Chrome luồng {n} trước khi xóa phiên"
    if not os.path.isdir(prof):
        return True, f"Hồ sơ Chrome luồng {n} chưa có dữ liệu"
    try:
        shutil.rmtree(prof)
    except OSError as e:
        return False, f"Không xóa được hồ sơ luồng {n}: {e}"
    return True, f"Đã xóa dữ liệu phiên Chrome luồng {n} ({prof})"


# ---------------------------------------------------------------- Dùng hồ sơ Chrome có sẵn cho 1 luồng
# Chrome mới không cho bật cổng gỡ lỗi trên thư mục dữ liệu mặc định → CHÉP hồ sơ người dùng chọn
# (chỉ đọc bản gốc) sang thư mục luồng. Không chép bộ nhớ đệm, tiện ích, mật khẩu đã lưu.
IMPORT_SKIP_DIRS = {
    "cache", "code cache", "gpucache", "dawncache", "dawngraphitecache", "dawnwebgpucache", "grshadercache",
    "shadercache", "graphitedawncache", "blob_storage", "crashpad", "extensions", "local extension settings",
    "extension state", "extension rules", "extension scripts", "sync extension settings",
    "managed extension settings", "cachestorage", "scriptcache", "optimization guide prediction models",
    "safe browsing", "download service", "feature engagement tracker",
}
IMPORT_SKIP_FILES = {"lockfile", "secure preferences", "login data", "login data-journal",
                     "login data for account", "login data for account-journal", "singletonlock",
                     "singletoncookie", "singletonsocket"}


def chrome_user_data_dir() -> str:
    return os.path.join(os.environ.get("LOCALAPPDATA") or os.path.expanduser("~"), "Google", "Chrome", "User Data")


def list_chrome_profiles(user_data: str | None = None) -> list[tuple[str, str, str]]:
    """[(thư mục, tên hồ sơ, tài khoản Google)] đọc từ Local State của Chrome (chỉ đọc)."""
    ud = user_data or chrome_user_data_dir()
    try:
        with open(os.path.join(ud, "Local State"), encoding="utf-8") as f:
            cache = (json.load(f).get("profile") or {}).get("info_cache") or {}
    except (OSError, ValueError, AttributeError):
        return []
    out = []
    for d, info in cache.items():
        if isinstance(info, dict) and os.path.isdir(os.path.join(ud, d)):
            out.append((d, str(info.get("name") or d), str(info.get("user_name") or "")))
    return sorted(out, key=lambda x: x[1].lower())


def _import_ignore(src: str, names: list[str]) -> set[str]:
    out = set()
    for x in names:
        lx = x.lower()
        p = os.path.join(src, x)
        if (lx in IMPORT_SKIP_DIRS and os.path.isdir(p)) or (lx in IMPORT_SKIP_FILES and not os.path.isdir(p)):
            out.add(x)
    return out


def import_profile(n: int, settings: config.Settings, src_dir: str, user_data: str | None = None) -> tuple[bool, str]:
    """Chép hồ sơ Chrome src_dir (vd «Profile 21») của Chrome thường sang hồ sơ luồng n.
    Bản gốc chỉ được đọc. Hồ sơ cũ của luồng được đổi tên thành <w n>.bak-<giờ>, không xoá."""
    ud = user_data or chrome_user_data_dir()
    src = os.path.join(ud, src_dir)
    bad = (not src_dir or src_dir.strip(" .") == "" or any(c in src_dir for c in "/\\:")
           or os.path.normpath(src_dir) != src_dir)
    if bad or not os.path.isdir(src):
        return False, f"Không thấy hồ sơ Chrome «{src_dir}»"
    if _profile_in_use(ud):
        return False, "Chrome thường đang mở – đóng HẾT cửa sổ Chrome (kể cả chạy ngầm) rồi làm lại"
    port = config.port_of(n)
    prof = config.profile_dir(n, settings)
    if devtools_tabs(port) is not None or _profile_in_use(prof):
        return False, f"Chrome luồng {n} đang mở – đóng Chrome luồng {n} trước"
    try:
        with open(os.path.join(ud, "Local State"), encoding="utf-8") as f:
            crypt = json.load(f).get("os_crypt")
    except (OSError, ValueError, AttributeError):
        crypt = None
    if not isinstance(crypt, dict):
        return False, "Không đọc được khoá mã hoá trong «Local State» của Chrome – không chép được phiên"
    bak = ""
    if os.path.exists(prof):
        bak = f"{prof}.bak-{time.strftime('%Y%m%d-%H%M%S')}"
        try:
            os.rename(prof, bak)
        except OSError as e:
            return False, f"Không cất được hồ sơ cũ của luồng {n}: {e}"
    errs: list = []
    try:
        shutil.copytree(src, os.path.join(prof, "Default"), ignore=_import_ignore)
    except shutil.Error as e:            # file lẻ không đọc được (đang bị giữ) – vẫn chép phần còn lại
        errs = list(e.args[0]) if e.args and isinstance(e.args[0], list) else [str(e)]
    except OSError as e:
        shutil.rmtree(prof, ignore_errors=True)
        if bak:
            try:
                os.rename(bak, prof)
            except OSError:
                pass
        return False, f"Chép hồ sơ thất bại: {e}"
    try:
        with open(os.path.join(prof, "Local State"), "w", encoding="utf-8") as f:
            json.dump({"os_crypt": crypt}, f)
        pref = os.path.join(prof, "Default", "Preferences")
        if os.path.exists(pref):        # bỏ đăng ký tiện ích (tiện ích nạp từ thư mục ngoài vẫn có thể chạy)
            with open(pref, encoding="utf-8") as f:
                data = json.load(f)
            if isinstance(data, dict):
                data.pop("extensions", None)
                with open(pref, "w", encoding="utf-8") as f:
                    json.dump(data, f)
    except (OSError, ValueError) as e:
        shutil.rmtree(prof, ignore_errors=True)
        if bak:
            try:
                os.rename(bak, prof)
            except OSError:
                pass
        return False, f"Đã chép nhưng không ghi được cấu hình hồ sơ: {e} – đã trả lại hồ sơ cũ"
    _no_password_prompt(prof)
    msg = f"Đã chép hồ sơ «{src_dir}» sang luồng {n} ({prof})"
    if bak:
        msg += f"; hồ sơ cũ cất ở {bak}"
    if errs:
        msg += f"; {len(errs)} file không chép được (bỏ qua)"
    return True, msg


class Session:
    """Selenium gắn vào Chrome của một luồng. Cần chromedriver (Selenium Manager tự tải nếu chưa có)."""

    def __init__(self, n: int, settings: config.Settings):
        self.n, self.settings, self.driver = n, settings, None
        self.nhe_msg = ""
        self.on_captcha = None           # Ghi mẫu: hàm (png, info) nhận ảnh CAPTCHA + kết quả mỗi lần AI kéo

    def attach(self):
        _load_session_tools()
        from selenium import webdriver
        from selenium.webdriver.chrome.options import Options
        from selenium.webdriver.chrome.service import Service
        opts = Options()
        opts.debugger_address = f"127.0.0.1:{config.port_of(self.n)}"
        nhe = getattr(self.settings, "che_do_nhe", False)
        if nhe:
            opts.page_load_strategy = "eager"           # chỉ chờ khung trang, không chờ ảnh / bản đồ tải hết
        svc = Service(self.settings.chromedriver_path) if self.settings.chromedriver_path else Service()
        self.driver = webdriver.Chrome(options=opts, service=svc)
        self._pick_vbdlis_tab()
        self.nhe_msg = ""
        if nhe:
            try:
                self.nhe_msg = apply_nhe(self.driver, self.settings)
            except Exception as e:                      # chế độ nhẹ hỏng thì vẫn chạy bình thường
                self.nhe_msg = f"Chế độ nhẹ không bật được ({type(e).__name__}) – chạy bình thường"
        return self.driver

    def _pick_vbdlis_tab(self) -> None:
        d = self.driver
        for h in d.window_handles:
            d.switch_to.window(h)
            if d.current_url.startswith(self.settings.base_url):
                return

    def check_login(self) -> tuple[bool, str]:
        if self.driver is None:
            self.attach()
        info = self.driver.execute_script(LOGIN_JS)
        if not str(info.get("url", "")).startswith(self.settings.base_url):
            return False, "S-DANGXUAT – không ở trang VBDLIS"
        if info.get("pw"):
            return False, "S-DANGXUAT – đang hiện ô mật khẩu (chưa đăng nhập)"
        return config.judge_login(info.get("names"), self.settings.tai_khoan)

    def hide(self) -> None:
        if self.driver:
            self.driver.set_window_position(-32000, -32000)

    def show(self) -> None:
        if self.driver:
            k = (self.n - 1) % 12                      # 20+ luồng: xếp bậc thang, quay vòng 12 nấc cho khỏi tràn màn hình
            self.driver.set_window_position(40 + 30 * k, 40 + 30 * k)

    def bring_to_front(self) -> None:
        """Đưa cửa sổ Chrome của luồng lên trước (ưu tiên cdp.show(), dự phòng Selenium show)."""
        from . import cdp
        try:
            cdp.show(self.n, self.settings)
        except Exception:
            self.show()

    def has_captcha(self) -> bool:
        """True nếu trang hiện tại có iframe hoặc phần tử CAPTCHA đang hiện (dùng để dừng chờ người dùng giải)."""
        from . import cdp
        if self.driver is not None:
            try:
                return bool(self.driver.execute_script("return " + cdp.CAPTCHA_DETECT_JS))
            except Exception:
                pass
        return cdp.has_captcha(self.n, self.settings)

    def manual_input_ready(self) -> bool:
        """Chỉ cho nhập khi đọc được biểu mẫu của phiên và ô xác minh đã biến mất."""
        from .cdp import CAPTCHA_DETECT_JS
        if self.driver is None:
            return False
        script = ("return document.readyState === 'complete' && location.href.startsWith(arguments[0])"
                  " && !(" + CAPTCHA_DETECT_JS + ");")
        try:
            return self.driver.execute_script(script, self.settings.base_url) is True
        except Exception:
            return False

    def _say(self, msg: str) -> None:
        try:
            print(f"[Luong {self.n}] {msg}", flush=True)
        except (UnicodeEncodeError, OSError, AttributeError, ValueError):
            pass

    @staticmethod
    def _png_size(data: bytes) -> tuple[int, int]:
        import struct
        if len(data) >= 24 and data[:8] == b"\x89PNG\r\n\x1a\n":
            return struct.unpack(">II", data[16:24])
        return 0, 0

    def _captcha_gone(self) -> bool:
        """Khung #vbd-ajax-recaptcha đã mất hoặc không còn hiện."""
        if self.driver is None:
            return False
        try:
            els = self.driver.find_elements(By.ID, "vbd-ajax-recaptcha")
        except Exception:
            return not self.has_captcha()
        if not els:
            return True
        try:
            if not els[0].is_displayed():
                return True
        except Exception:
            pass
        return not self.has_captcha()

    def _report_captcha(self, png: bytes, **info) -> None:
        """Gửi mẫu CAPTCHA cho bộ Ghi mẫu (nếu bật). Không bao giờ làm hỏng việc giải."""
        cb = getattr(self, "on_captcha", None)
        if cb is None or not png:
            return
        try:
            cb(png, info)
        except Exception:
            pass

    def _nhan_giai_xong(self) -> str:
        """Nhãn mẫu khi khung CAPTCHA biến mất: "ok" chỉ khi vẫn ở trang VBDLIS
        (trang bị chuyển đi – hết phiên, lỗi – thì khoảng cách không phải đáp án)."""
        try:
            url = str(self.driver.current_url or "")
        except Exception:
            return "roi-trang"
        return "ok" if url.startswith(self.settings.base_url) else "roi-trang"

    def captcha_png(self) -> bytes:
        """Ảnh nền canvas CAPTCHA đang hiện (b"" nếu không có) – để ghi mẫu khi AI không chạy."""
        if self.driver is None or By is None:
            return b""
        try:
            return self.driver.find_element(By.CSS_SELECTOR, "#vbd-ajax-recaptcha canvas:first-child").screenshot_as_png
        except Exception:
            return b""

    def _drag_slider(self, slider_el, distance: float) -> None:
        """Kéo 80% quãng đường rồi 20% còn lại, một chuỗi ActionChains (perform tách rời hay bị reset chuột)."""
        total = int(round(distance))
        fast = int(round(total * 0.8))
        slow = total - fast
        action = ActionChains(self.driver)
        action.click_and_hold(slider_el).pause(0.12)
        steps = 6
        prev = 0
        for i in range(1, steps + 1):
            cur = int(round(fast * i / steps))
            action.move_by_offset(cur - prev, 0).pause(0.02)
            prev = cur
        action.pause(0.15)
        action.move_by_offset(slow, 0).pause(0.1)
        action.release()
        action.perform()

    def solve_captcha(self) -> bool:
        """Đợi CAPTCHA slider → chụp ảnh nền → AI tính khoảng cách → kéo chuột → kiểm tra.

        CSS lấy từ F12: nền là canvas đầu trong #vbd-ajax-recaptcha, nút kéo là .sliderbg.
        Thiếu gói sider_captcha_solver / kéo lệch / giao diện đổi → False (engine đưa cửa sổ lên, giải tay).
        """
        if ActionChains is None or By is None or WebDriverWait is None or EC is None:
            self._say("Khong giai CAPTCHA: thieu selenium")
            return False
        if sider_solve is None and _SiderPredictor is None:
            self._say("Khong giai CAPTCHA: chua cai sider_captcha_solver (pip install sider-captcha-solver)")
            return False
        if self.driver is None:
            self.attach()

        css_bg = "#vbd-ajax-recaptcha canvas:first-child"
        css_slider = "#vbd-ajax-recaptcha .sliderbg, .sliderbg"
        self._say("Dang cho CAPTCHA xuat hien...")
        try:
            WebDriverWait(self.driver, 10).until(
                EC.presence_of_element_located((By.CSS_SELECTOR, css_bg))
            )
        except Exception as e:
            self._say(f"Khong thay CAPTCHA slider: {type(e).__name__}")
            return False

        for attempt in (1, 2):
            tmp_path = ""
            bg_png = b""
            meta: dict = {"lan": attempt}
            try:
                self._say(f"Da thay CAPTCHA. AI xu ly lan {attempt}.")
                bg_el = self.driver.find_element(By.CSS_SELECTOR, css_bg)
                bg_png = bg_el.screenshot_as_png
                with tempfile.NamedTemporaryFile(delete=False, suffix=".png") as tmp:
                    tmp.write(bg_png)
                    tmp_path = tmp.name
                self._say("AI dang tinh khoang cach...")
                distance = _sider_distance(tmp_path)
                iw, _ih = self._png_size(bg_png)
                css_w = 0
                try:
                    css_w = float(bg_el.size.get("width") or 0)
                except Exception:
                    css_w = 0
                if iw and css_w and abs(iw - css_w) > 2:
                    distance = distance * (css_w / iw)
                meta.update(khoang_cach=distance, rong_anh=iw, rong_css=css_w)
                if not (5 < distance <= 500):
                    self._say(f"Khoang cach khong dung duoc: {distance!r}")
                    self._report_captcha(bg_png, ket_qua="khong-dung", **meta)
                    return False
                self._say(f"Khoang cach can keo: {distance:.1f}px")
                slider_el = self.driver.find_element(By.CSS_SELECTOR, css_slider)
                self._say("Dang keo chuot...")
                self._drag_slider(slider_el, distance)
                time.sleep(2)
                if self._captcha_gone():
                    self._say("Giai CAPTCHA thanh cong")
                    self._report_captcha(bg_png, ket_qua=self._nhan_giai_xong(), **meta)
                    return True
                self._say("Keo lech hoac bi chan.")
                self._report_captcha(bg_png, ket_qua="lech", **meta)
            except Exception as e:
                self._say(f"Loi giai CAPTCHA: {type(e).__name__}: {e}")
                self._report_captcha(bg_png, ket_qua="loi", **meta)
                return False
            finally:
                if tmp_path and os.path.exists(tmp_path):
                    try:
                        os.remove(tmp_path)
                    except OSError:
                        pass
            time.sleep(1.0)
        return False

    def screenshot(self, path: str) -> bool:
        try:
            return bool(self.driver and self.driver.save_screenshot(path))
        except Exception:
            return False

    def detach(self) -> None:
        """Bỏ gắn Selenium nhưng KHÔNG tắt Chrome (giữ phiên đăng nhập)."""
        d, self.driver = self.driver, None
        if d is not None:
            try:
                d.service.stop()
            except Exception:
                pass
