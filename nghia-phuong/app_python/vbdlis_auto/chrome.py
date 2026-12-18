"""Mở Chrome cho từng luồng và kiểm phiên đăng nhập."""
from __future__ import annotations

import glob
import hashlib
import json
import os
import random
import re
import shutil
import subprocess
import tempfile
import time
import urllib.request

from . import config

try:
    from selenium.webdriver.common.action_chains import ActionChains
    from selenium.webdriver.common.by import By
    from selenium.webdriver.support.ui import WebDriverWait
    from selenium.webdriver.support import expected_conditions as EC
except ImportError:
    ActionChains = By = WebDriverWait = EC = None  # type: ignore
try:
    from sider_captcha_solver import solve as sider_solve
except ImportError:
    sider_solve = None       # type: ignore
try:
    from sider_captcha_solver import CaptchaPredictor as _SiderPredictor
except ImportError:
    _SiderPredictor = None   # type: ignore
_sider_predictor = None

CAPTCHA_BOX_ID = "vbd-ajax-recaptcha"
CAPTCHA_TRIES = 4
CAPTCHA_WAIT = 4.0
CAPTCHA_POLL = 0.25


def _sider_ready() -> bool:
    return sider_solve is not None or _SiderPredictor is not None


def _sider_new_predictor():
    global _sider_predictor
    if _sider_predictor is not None:
        return _sider_predictor
    last = None
    for kw in ({"model_path": "best", "device": "auto"}, {"model_path": "best.pt", "device": "auto"},
               {"model_path": "best"}, {"device": "auto"}, {}):
        try:
            _sider_predictor = _SiderPredictor(**kw)
            return _sider_predictor
        except Exception as e:
            last = e
    raise RuntimeError(f"khong tao duoc CaptchaPredictor: {last}")


def _sider_to_float(result) -> float:
    if isinstance(result, bool):
        raise RuntimeError("AI tra true/false")
    if isinstance(result, (int, float)):
        return float(result)
    if isinstance(result, dict):
        for k in ("distance", "sliding_distance", "slide_distance", "offset"):
            if result.get(k) is not None:
                return float(result[k])
        gx, sx = result.get("gap_x"), result.get("slider_x")
        if gx is not None and sx is not None:
            return float(gx) - float(sx)
        raise RuntimeError("AI khong tra khoang cach")
    for attr in ("distance", "sliding_distance"):
        v = getattr(result, attr, None)
        if v is not None:
            return float(v)
    raise RuntimeError(f"AI tra {type(result).__name__}")


def _sider_distance(path: str) -> float:
    result, last = None, None
    if sider_solve is not None:
        try:
            result = sider_solve(path, detailed=True)
        except TypeError:
            try:
                result = sider_solve(path)
            except Exception as e:
                last = e
        except Exception as e:
            last = e
    if result is None and _SiderPredictor is not None:
        pred = _sider_new_predictor()
        for meth in ("predict", "solve", "run"):
            fn = getattr(pred, meth, None)
            if not callable(fn):
                continue
            try:
                result = fn(path)
                break
            except Exception as e:
                last = e
    if result is None:
        if not _sider_ready():
            raise RuntimeError("chua cai sider-captcha-solver")
        raise RuntimeError(f"AI loi: {last}")
    return _sider_to_float(result)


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

NHE_STYLE_ID = "vbdlis-auto-nhe"
NHE_IMG_FLAG = "--blink-settings=imagesEnabled=false"


def _nhe_unsafe(p: str) -> bool:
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
    ok, bad = [], []
    for p in re.split(r"[\s,;]+", raw or ""):
        if not p:
            continue
        (bad if _nhe_unsafe(p) else ok).append(p)
    return list(dict.fromkeys(ok)), list(dict.fromkeys(bad))


def nhe_selectors(raw: str) -> list[str]:
    out = []
    for sel in re.split(r"[,\n]+", raw or ""):
        sel = sel.strip()
        if not sel or re.fullmatch(r"(html|body|\*|:root|#app|app-root|form|main)", sel, re.I) or "{" in sel or "}" in sel:
            continue
        out.append(sel)
    return list(dict.fromkeys(out))


def nhe_script(selectors: list[str]) -> str:
    css = ",".join(selectors) + "{display:none !important}" if selectors else ""
    return ("(function(){var id=%s,css=%s;if(!css)return;"
            "function put(){if(document.getElementById(id))return;"
            "var st=document.createElement('style');st.id=id;st.textContent=css;"
            "(document.head||document.documentElement).appendChild(st);}"
            "if(document.documentElement)put();else document.addEventListener('DOMContentLoaded',put);})();"
            ) % (json.dumps(NHE_STYLE_ID), json.dumps(css))


def apply_nhe(driver, settings: config.Settings) -> str:
    pats, bad = nhe_patterns(settings.nhe_chan)
    sels = nhe_selectors(settings.nhe_an)
    driver.execute_cdp_cmd("Network.enable", {})
    driver.execute_cdp_cmd("Network.setBlockedURLs", {"urls": pats})
    if sels:
        js = nhe_script(sels)
        driver.execute_cdp_cmd("Page.addScriptToEvaluateOnNewDocument", {"source": js})
        driver.execute_script(js)
    msg = f"Chế độ nhẹ: chặn {len(pats)} mẫu, ẩn {len(sels)} khối"
    if bad:
        msg += f" · bỏ {len(bad)} mẫu nguy hiểm ({' '.join(bad)[:60]})"
    return msg


def remove_nhe(driver) -> None:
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
    lock = os.path.join(profile, "lockfile")
    if not os.path.exists(lock):
        return False
    try:
        with open(lock, "r+b"):
            pass
        return False
    except OSError:
        return True


def _no_password_prompt(profile: str) -> None:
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


_POLL_ATTEMPTS = 10
_POLL_SLEEP = 0.5


def launch(n: int, settings: config.Settings) -> tuple[bool, str]:
    port = config.port_of(n)
    if devtools_tabs(port) is not None:
        return True, f"Chrome luồng {n} đang chạy (cổng {port})"
    exe = find_chrome_exe(settings.chrome_path)
    if not exe:
        return False, "Không tìm thấy chrome.exe – điền đường dẫn ở tab Cài đặt"
    prof = config.profile_dir(n, settings)
    os.makedirs(prof, exist_ok=True)
    if _profile_in_use(prof):
        return False, (
            f"Chrome đang dùng hồ sơ luồng {n} nhưng chưa bật cổng gỡ lỗi "
            f"– hãy đóng cửa sổ Chrome đó rồi bấm Mở Chrome lại"
        )
    _clear_stale_locks(prof)
    _no_password_prompt(prof)
    app_mode = bool(getattr(settings, "chrome_app_mode", False))
    scale = float(getattr(settings, "chrome_scale", 1.0) or 1.0)
    args = [exe, f"--user-data-dir={prof}", f"--remote-debugging-port={port}",
            "--remote-allow-origins=http://127.0.0.1", "--no-first-run", "--no-default-browser-check"]
    # Chrome phải tải được ảnh đăng nhập và xác thực. Chỉ lọc theo danh sách khi gắn phiên.
    if 0.45 <= scale < 0.99:
        args.append(f"--force-device-scale-factor={scale:.2f}")
    if app_mode:
        args.append(f"--app={settings.base_url}")
    else:
        args.extend(["--new-window", settings.base_url])
    flags = getattr(subprocess, "CREATE_NEW_PROCESS_GROUP", 0) | getattr(subprocess, "DETACHED_PROCESS", 0)
    subprocess.Popen(args, close_fds=True, creationflags=flags,
                     stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
    for _ in range(_POLL_ATTEMPTS):
        time.sleep(_POLL_SLEEP)
        if devtools_tabs(port) is not None:
            return True, f"Đã mở Chrome luồng {n} – đăng nhập rồi bấm Kiểm tra"
    return False, (
        f"Chrome mở nhưng cổng {port} không phản hồi – "
        f"có thể Chrome đang chạy sẵn ở chế độ bình thường; đóng Chrome và thử lại"
    )


def quick_status(n: int, settings: config.Settings) -> tuple[str, str]:
    tabs = devtools_tabs(config.port_of(n))
    if tabs is None:
        return "off", "Chrome chưa mở"
    vb = [t for t in tabs if t.get("url", "").startswith(settings.base_url)]
    if len(vb) > 1:
        return "tabs", f"Có {len(vb)} tab VBDLIS trong cùng hồ sơ – đóng bớt, chỉ để 1 tab"
    if not vb:
        return "other", "Chưa ở trang VBDLIS (có thể đang ở trang đăng nhập)"
    if re.search(r"/(login|dang-nhap|account/login)", vb[0].get("url", ""), re.I):
        return "login", "Đang ở trang đăng nhập"
    return "vbdlis", "Đang ở VBDLIS – bấm Kiểm tra để xác nhận đã đăng nhập"


def profile_status(n: int, settings: config.Settings | None = None) -> tuple[str, bool]:
    prof = config.profile_dir(n, settings)
    has_data = os.path.isdir(os.path.join(prof, "Default"))
    return prof, has_data


def close(n: int, timeout: float = 3.0) -> tuple[bool, str]:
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
    except shutil.Error as e:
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
        if os.path.exists(pref):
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
    def __init__(self, n: int, settings: config.Settings):
        self.n, self.settings, self.driver = n, settings, None
        self.nhe_msg = ""

    def attach(self):
        from selenium import webdriver
        from selenium.webdriver.chrome.options import Options
        from selenium.webdriver.chrome.service import Service
        opts = Options()
        opts.debugger_address = f"127.0.0.1:{config.port_of(self.n)}"
        nhe = getattr(self.settings, "che_do_nhe", False)
        if nhe:
            opts.page_load_strategy = "eager"
        svc = Service(self.settings.chromedriver_path) if self.settings.chromedriver_path else Service()
        self.driver = webdriver.Chrome(options=opts, service=svc)
        self._pick_vbdlis_tab()
        self.nhe_msg = ""
        if nhe:
            try:
                self.nhe_msg = apply_nhe(self.driver, self.settings)
            except Exception as e:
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
        # Với eager, đầu trang có thể chưa được dựng khi refresh() trả về.
        if getattr(self.settings, "che_do_nhe", False):
            import time
            for _ in range(30):
                if info.get("names") or info.get("pw") or not str(info.get("url", "")).startswith(self.settings.base_url):
                    break
                time.sleep(0.5)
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
            k = (self.n - 1) % 12
            self.driver.set_window_position(40 + 30 * k, 40 + 30 * k)

    def bring_to_front(self) -> None:
        from . import cdp
        try:
            cdp.show(self.n, self.settings)
        except Exception:
            self.show()

    def has_captcha(self) -> bool:
        from . import cdp
        if self.driver is not None:
            try:
                if self._captcha_box() is not None:
                    return True
            except Exception:
                pass
            try:
                return bool(self.driver.execute_script("return " + cdp.CAPTCHA_DETECT_JS))
            except Exception:
                pass
        return cdp.has_captcha(self.n, self.settings)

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

    def _captcha_box(self):
        if self.driver is None:
            return None
        try:
            boxes = self.driver.find_elements(By.ID, CAPTCHA_BOX_ID)
        except Exception:
            return None
        for box in boxes:
            try:
                if not box.is_displayed():
                    continue
                r = box.rect or {}
                if float(r.get("width") or 0) < 60 or float(r.get("height") or 0) < 30:
                    continue
                if not box.find_elements(By.CSS_SELECTOR, "canvas, img, .sliderbg, .btn_slide, [class*=slide]"):
                    continue
                return box
            except Exception:
                continue
        return None

    def _captcha_img(self, box):
        best, area = None, 0.0
        try:
            els = box.find_elements(By.CSS_SELECTOR, "canvas, img")
        except Exception:
            return None
        for el in els:
            try:
                if not el.is_displayed():
                    continue
                r = el.rect or {}
                a = float(r.get("width") or 0) * float(r.get("height") or 0)
                if a > area:
                    best, area = el, a
            except Exception:
                continue
        return best

    def _captcha_handle(self, box):
        fallback = None
        for css in (".sliderbg", ".btn_slide", ".slider-btn", ".slider", "[class*=slide]"):
            try:
                for el in box.find_elements(By.CSS_SELECTOR, css):
                    if not el.is_displayed():
                        continue
                    w = float((el.rect or {}).get("width") or 0)
                    if fallback is None:
                        fallback = el
                    if 8 <= w <= 90:
                        return el
            except Exception:
                continue
        return fallback

    def _captcha_png(self, img) -> bytes:
        try:
            return img.screenshot_as_png
        except Exception:
            pass
        rect = self.driver.execute_script(
            "const r=arguments[0].getBoundingClientRect();"
            "return {x:r.left,y:r.top,w:r.width,h:r.height};", img)
        shot = self.driver.get_screenshot_as_png()
        try:
            import io
            from PIL import Image
            buf = io.BytesIO()
            with Image.open(io.BytesIO(shot)) as im:
                im.crop((int(rect["x"]), int(rect["y"]),
                         int(rect["x"] + rect["w"]), int(rect["y"] + rect["h"]))).save(buf, "PNG")
            return buf.getvalue()
        except Exception:
            return shot

    def _drag_slider(self, handle, distance: float) -> None:
        total = max(4.0, float(distance))
        action = ActionChains(self.driver)
        action.move_to_element(handle)
        action.click_and_hold()
        action.pause(random.uniform(0.08, 0.18))
        moved = 0
        for f0, f1, n in ((0.0, 0.55, 9), (0.55, 0.88, 7), (0.88, 1.0, 5)):
            for i in range(1, n + 1):
                target = int(round(total * (f0 + (f1 - f0) * i / n)))
                if target != moved:
                    dy = random.choice((-1, 0, 0, 0, 1)) if random.random() < 0.2 else 0
                    action.move_by_offset(target - moved, dy)
                    moved = target
                action.pause(random.uniform(0.012, 0.03))
        if total >= 18:
            over = int(round(total + random.uniform(1.5, 4.0)))
            if over != moved:
                action.move_by_offset(over - moved, 0)
                moved = over
            action.pause(random.uniform(0.12, 0.22))
        if int(round(total)) != moved:
            action.move_by_offset(int(round(total)) - moved, 0)
            action.pause(random.uniform(0.08, 0.16))
        action.pause(random.uniform(0.15, 0.3))
        action.release()
        action.perform()

    def _captcha_watch(self, sig: str, timeout: float = CAPTCHA_WAIT):
        deadline = time.time() + timeout
        while time.time() < deadline:
            time.sleep(CAPTCHA_POLL)
            box = self._captcha_box()
            if box is None:
                return True, False
            img = self._captcha_img(box)
            if img is None:
                return True, False
            cur = ""
            try:
                cur = hashlib.md5(img.screenshot_as_png).hexdigest()
            except Exception:
                cur = ""
            if sig and cur and cur != sig:
                return False, True
        return self._captcha_box() is None, False

    def _refresh_captcha(self) -> None:
        box = self._captcha_box()
        if box is None:
            return
        for css in (".captcha-refresh", ".refresh", "[class*=refresh]", "[title*='lam' i]"):
            try:
                for el in box.find_elements(By.CSS_SELECTOR, css):
                    if el.is_displayed():
                        el.click()
                        time.sleep(0.4)
                        return
            except Exception:
                continue

    def solve_captcha(self) -> bool:
        from . import cdp
        if _sider_ready():
            try:
                if cdp.solve_slider(self.n, self.settings):
                    self._say("Giai CAPTCHA thanh cong (DevTools)")
                    return True
            except Exception as e:
                self._say(f"DevTools chua giai duoc CAPTCHA: {type(e).__name__}")
        else:
            self._say("Chua cai sider_captcha_solver (pip install sider-captcha-solver)")
        if not _sider_ready() or self.driver is None or ActionChains is None or By is None:
            return False
        return self._solve_captcha_selenium()

    def _solve_captcha_selenium(self) -> bool:
        for attempt in range(1, CAPTCHA_TRIES + 1):
            box = self._captcha_box()
            if box is None:
                return True
            img = self._captcha_img(box)
            handle = self._captcha_handle(box)
            if img is None or handle is None:
                self._say("Khung CAPTCHA thieu anh nen / num keo")
                return False
            tmp_path = ""
            try:
                png = self._captcha_png(img)
                sig = hashlib.md5(png).hexdigest()
                with tempfile.NamedTemporaryFile(delete=False, suffix=".png") as tmp:
                    tmp.write(png)
                    tmp_path = tmp.name
                self._say(f"CAPTCHA: AI tinh khoang cach (lan {attempt}/{CAPTCHA_TRIES})")
                d_img = _sider_distance(tmp_path)
                iw, _ih = self._png_size(png)
                try:
                    css_w = float((img.rect or {}).get("width") or 0)
                except Exception:
                    css_w = 0.0
                dist = d_img
                if iw and css_w and abs(iw - css_w) > 1.5:
                    dist = d_img * (css_w / iw)
                if css_w:
                    dist = max(3.0, min(dist, css_w - 2))
                if not (3 <= dist <= 900):
                    self._refresh_captcha()
                    continue
                self._drag_slider(handle, dist)
                passed, new_challenge = self._captcha_watch(sig)
                if passed:
                    self._say("Giai CAPTCHA thanh cong")
                    return True
                if not new_challenge:
                    self._refresh_captcha()
            except Exception as e:
                self._say(f"Loi giai CAPTCHA: {type(e).__name__}: {e}")
            finally:
                if tmp_path and os.path.exists(tmp_path):
                    try:
                        os.remove(tmp_path)
                    except OSError:
                        pass
            time.sleep(random.uniform(0.4, 0.9))
        return False

    def screenshot(self, path: str) -> bool:
        try:
            return bool(self.driver and self.driver.save_screenshot(path))
        except Exception:
            return False

    def detach(self) -> None:
        d, self.driver = self.driver, None
        if d is not None:
            try:
                d.service.stop()
            except Exception:
                pass
