"""Một máy chủ cục bộ, ba bộ nghiệp vụ Python, một nhóm phiên Chrome."""
from __future__ import annotations

import importlib
import json
import os
import queue
import secrets
import subprocess
import sys
import threading
import time
import webbrowser
from concurrent.futures import ThreadPoolExecutor
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
from urllib.parse import urlsplit, parse_qs

from .routes import dispatch
from .switching import origin, switch_account

HERE = Path(__file__).resolve().parent
WEB = HERE / "web"
AREAS = {"bac-lung": "Bắc Lũng", "viet-yen": "Việt Yên", "nghia-phuong": "Nghĩa Phương"}


def load_module(key, name):
    # Các bản dùng cùng tên gói. Giữ tên đầy đủ để import tương đối luôn về đúng địa bàn.
    if key not in AREAS:
        raise ValueError("Địa bàn không hợp lệ")
    package = importlib.import_module(f"{key}.app_python.vbdlis_auto")
    if str(HERE) not in package.__path__:
        package.__path__.append(str(HERE))
    return importlib.import_module(f"{package.__name__}.{name}")


def profile_root(path):
    """Bản cũ có thể trỏ nhầm tới w1 thay vì thư mục chứa w1, w2, ..."""
    folder = Path(path).resolve()
    if folder.name[:1].lower() == "w" and folder.name[1:].isdigit() and (folder / "Default").is_dir():
        return folder.parent
    return folder


class Workspace:
    areas = AREAS

    def __init__(self, *, test_mode=False):
        # Dữ liệu đặt cạnh EXE phải còn sau khi PyInstaller dọn thư mục tạm.
        app_dir = Path(sys.executable).resolve().parent if getattr(sys, "frozen", False) else HERE.parent
        self.captcha_dir = app_dir / "Captcha"
        self.test_mode = test_mode
        self.lock = threading.RLock()
        self.loaded = {}
        self.active = "bac-lung"
        self.generation = 0
        self.testing_home = os.environ.get("VBDLIS_AUTO_HOME")
        self._originals = {}
        self.root = Path(self.testing_home or os.getenv("LOCALAPPDATA") or Path.home()) / "VbdlisDesk"
        if self.test_mode:
            self.root = self.root / "kiem-thu"
            self.testing_home = str(self.root)
        self.root.mkdir(exist_ok=True, parents=True)
        self.profile_file = self.root / "chrome.json"
        base = self.config("bac-lung")
        self.port = 9421 if self.test_mode else base.BASE_PORT
        base.BASE_PORT = self.port
        try:
            profiles = json.loads(self.profile_file.read_text("utf-8"))["profiles_dir"]
            if not isinstance(profiles, str) or not profiles.strip():
                raise ValueError
        except (OSError, ValueError, KeyError, TypeError):
            profiles = base.profiles_root(base.load_settings())
        self.profiles = str(profile_root(profiles))
        self.pool = ThreadPoolExecutor(max_workers=4, thread_name_prefix="check-session")
        self.scanner = ThreadPoolExecutor(max_workers=1, thread_name_prefix="session-refresh")
        self.scan = None
        self.switching = None
        self.pending_switch = None
        self.closed = False

    def config(self, key):
        cfg = load_module(key, "config")
        self._originals.setdefault(cfg, (cfg.data_dir, cfg.BASE_PORT))
        if self.testing_home:
            home = Path(self.testing_home) / cfg.APP_NAME
            for sub in ("logs", "state", "anh-loi", "profiles"):
                (home / sub).mkdir(parents=True, exist_ok=True)
            cfg.data_dir = lambda: str(home)
        return cfg

    @property
    def wall(self):
        return load_module("nghia-phuong", "cdp")

    def get(self, key):
        with self.lock:
            if self.closed:
                raise ValueError("Ứng dụng đang đóng")
            if key not in self.loaded:
                cfg = self.config(key)
                cfg.BASE_PORT = self.port
                adapter = load_module(key, "backend")
                self.loaded[key] = adapter.Backend(self, key)
            return self.loaded[key]

    def owner(self):
        return next((t for t in self.loaded.copy().values()
                     if t._al_busy or (t.settings.mode == "real" and t._running())), None)

    def owns_chrome(self, tab):
        owner = self.owner()
        return owner is tab if owner else self.active == tab.key

    def check_access(self, tab):
        if self.switching:
            raise ValueError("Đang đổi tài khoản Chrome. Hãy chờ xác nhận phiên mới.")
        owner = self.owner()
        if owner and owner is not tab:
            raise ValueError(f"{owner.title} đang sử dụng Chrome. Hãy đợi lượt đó kết thúc.")
        if self.active != tab.key and owner is not tab:
            raise ValueError("Hãy chọn lại đúng tab trước khi thao tác Chrome.")

    def set_profiles(self, directory):
        with self.lock:
            if self.owner() or self.switching:
                raise ValueError("Dừng lượt đang dùng Chrome trước khi đổi thư mục chung.")
            directory = directory.strip().strip('"')
            if not directory:
                directory = str(Path(self.config("bac-lung").data_dir()) / "profiles")
            folder = profile_root(directory)
            if not folder.is_dir():
                raise ValueError("Thư mục phiên Chrome không tồn tại.")
            if os.path.normcase(str(folder)) == os.path.normcase(self.profiles):
                return
            chrome = load_module("bac-lung", "chrome")
            if any(self.pool.map(lambda n: chrome.devtools_tabs(self.port + n, timeout=.2) is not None,
                                 range(1, 33))):
                raise ValueError("Hãy đóng Chrome của các luồng trước khi đổi thư mục chung.")
            tmp = self.profile_file.with_suffix(".tmp")
            tmp.write_text(json.dumps({"profiles_dir": str(folder)}, ensure_ascii=False), "utf-8")
            tmp.replace(self.profile_file)
            self.profiles = str(folder)
            self.generation += 1
            for tab in self.loaded.values():
                with tab.lock:
                    tab.settings.profiles_dir = self.profiles
                    tab.sessions.clear()
                    tab.hidden.clear()
                    tab._refresh_profile_cache()
                    tab._broadcast({"reload": True})

    def activate(self, key, *, initial=False):
        with self.lock:
            tab = self.get(key)
            self.active = key
            self.generation += 1
            owner = self.owner()
            with tab.lock:
                if not tab._running() and not tab._al_busy:
                    tab.sessions.clear()
                    tab._refresh_profile_cache()
                    tab._broadcast({"workers": tab._serialize_workers()})
            self.pending_switch = None
            if tab.settings.mode == "real":
                if owner is None:
                    self.refresh_sessions(tab, switch=not initial)
                elif owner is not tab and not initial:
                    self.pending_switch = tab
            return {"ok": True, "owner": owner.title if owner and owner is not tab else ""}

    def refresh_sessions(self, tab, workers=None, *, periodic=False, switch=False, open_missing=False):
        """Chỉ nút Chạy ở màn hình đơn giản mới mở thêm các cửa sổ còn thiếu."""
        with self.lock:
            if self.closed or not self.owns_chrome(tab) or tab._al_busy or tab._running():
                return
            if periodic and self.scan and not self.scan.done():
                return
            if self.pending_switch is tab:
                self.pending_switch = None
                switch = True
            self.generation += 1
            version = self.generation
            settings = tab.settings
            ids = list(range(1, settings.workers + 1) if workers is None else workers)
            password = tab.switch_secret.read(settings) if switch and settings.mode == "real" else None

            def current():
                return (not self.closed and self.generation == version and settings is tab.settings
                        and self.active == tab.key and not self.owner() and not tab._running())

            def refresh():
                try:
                    self._scan(tab, ids, settings, current, password, periodic, open_missing)
                finally:
                    with self.lock:
                        if self.switching is tab:
                            self.switching = None
            self.scan = self.scanner.submit(refresh)
            return self.scan

    def _scan(self, tab, ids, settings, current, password, periodic, open_missing=False):
        def check(n):
            result = self.session(tab, n, settings)
            if not open_missing or result[0] != "off" or not current():
                return result
            ok, detail = tab.module.launch_chrome(n, settings)
            if not ok:
                return "err", detail
            # Cổng Chrome có thể đã mở trước khi trang đăng nhập tải xong.
            deadline = time.monotonic() + 8
            while current():
                result = self.session(tab, n, settings)
                if result[0] not in ("off", "other") or time.monotonic() >= deadline:
                    return result
                time.sleep(.25)
            return result

        verified = False
        for start in range(0, len(ids), 4):
            if not current():
                return
            ns = ids[start:start + 4]
            results = list(self.pool.map(check, ns))
            with self.lock, tab.lock:
                if not current():
                    return
                change = []
                changed = False
                for n, result in zip(ns, results):
                    old = tab.sessions.get(n, ("off", ""))
                    if (periodic or open_missing) and old[0] in ("otp", "challenge", "switch_failed") and result[0] in (
                            "login", "reauth", "other"):
                        continue
                    if password and result[0] in ("reauth", "login"):
                        change.append(n)
                    if result != old:
                        tab.sessions[n] = result
                        changed = True
                if changed:
                    tab._broadcast({"workers": tab._serialize_workers()})
            while change and password:
                # Thử một phiên trước. Nếu bị từ chối thì giữ nguyên các phiên còn lại.
                batch = change[:4 if verified else 1]
                del change[:len(batch)]
                with self.lock, tab.lock:
                    if not current():
                        return
                    self.switching = tab
                    for n in batch:
                        tab.sessions[n] = ("switching", f"Đang đổi tài khoản {tab.title}…")
                    tab._broadcast({"workers": tab._serialize_workers()})
                def exchange(n):
                    try:
                        result = switch_account(tab, n, settings, password, current)
                        if result[0] == "ok" and current():
                            result = self.session(tab, n, settings)
                            if result[0] != "ok":
                                return "switch_failed", "Kiểm tra lại chưa khớp tài khoản mới."
                        return result
                    except Exception as exc:
                        # Không đưa chuỗi lệnh trình duyệt hay dữ liệu đăng nhập vào nhật ký.
                        return "switch_failed", f"Không hoàn tất đổi tài khoản ({type(exc).__name__})."
                outcomes = list(self.pool.map(exchange, batch))
                with self.lock, tab.lock:
                    if not current():
                        return
                    for n, result in zip(batch, outcomes):
                        status, message = result
                        tab.sessions[n] = result
                        if status == "ok":
                            verified = True
                        elif status == "switch_failed":
                            password = None
                        elif status in ("challenge", "otp"):
                            tab.chrome_visibility([n], False)
                        tab.log_line("ok" if status == "ok" else "warn", f"L{n} · {tab.title} · {message}")
                    tab._broadcast({"workers": tab._serialize_workers()})

    @staticmethod
    def session(tab, n, settings):
        try:
            state, detail = tab.module.chrome.quick_status(n, settings)
            if state == "other" and settings.extra.get("switch_sso"):
                pages = tab.module.cdp.pages(tab.module.config.port_of(n))
                if len(pages) == 1 and origin(pages[0]["url"]) == settings.extra["switch_sso"]:
                    return "login", "Đang ở trang đăng nhập SSO đã chọn."
            if state != "vbdlis":
                return state, detail
            expected = settings.tai_khoan.strip().casefold()
            if not expected:
                return "unconfigured", f"Điền tài khoản {tab.title} trong Cài đặt."
            ok, info = tab.module.cdp.check_login(n, settings)
            if ok and info.strip().casefold() == expected:
                return "ok", f"Đã đăng nhập {info}"
            if ok or info.startswith("W-TAIKHOAN"):
                return "reauth", f"Đăng nhập lại bằng {settings.tai_khoan} cho {tab.title}."
            return "login", info
        except Exception as exc:
            return "err", f"Không kiểm tra được phiên ({type(exc).__name__})."

    def require_sessions(self, tab, workers):
        with self.lock:
            self.check_access(tab)
            if tab._al_busy:
                raise ValueError("Đang đăng nhập Chrome, vui lòng đợi kiểm phiên.")
            if not tab.settings.tai_khoan.strip():
                raise ValueError(f"Điền tài khoản {tab.title} trong Cài đặt trước khi chạy.")
            if any(n < 1 or n > tab.settings.workers for n in workers):
                raise ValueError("Số luồng ngoài phạm vi đã chọn")
            self.generation += 1
            results = list(self.pool.map(lambda n: self.session(tab, n, tab.settings), workers))
            tab.sessions.update(zip(workers, results))
            tab._broadcast({"workers": tab._serialize_workers()})
            bad = [f"L{n}" for n, (status, _) in zip(workers, results) if status != "ok"]
            if bad:
                raise ValueError(f"{', '.join(bad)} chưa đúng phiên {tab.title}. Mở Luồng Chrome để đăng nhập lại.")

    def close(self):
        with self.lock:
            self.closed = True
            self.generation += 1
            for tab in self.loaded.values():
                tab._stop_bg.set()
                if tab._running():
                    tab.engine.stop()
        self.scanner.shutdown(wait=True, cancel_futures=True)
        self.pool.shutdown(wait=True, cancel_futures=True)
        for tab in self.loaded.values():
            if tab.engine:
                for thread in tab.engine.threads:
                    thread.join()
            for handler in list(tab.module.log.handlers):
                handler.close()
                tab.module.log.removeHandler(handler)
        for cfg, (data_dir, port) in self._originals.items():
            cfg.data_dir, cfg.BASE_PORT = data_dir, port


class Handler(BaseHTTPRequestHandler):
    protocol_version = "HTTP/1.1"

    def log_message(self, *args):
        pass

    def handle_one_request(self):
        try:
            super().handle_one_request()
        except (ConnectionAbortedError, ConnectionResetError):
            # Chrome đóng kết nối chờ khi người dùng đóng cửa sổ.
            self.close_connection = True

    def send_bytes(self, body, mime, code=200):
        self.send_response(code)
        self.send_header("Content-Type", mime + "; charset=utf-8")
        self.send_header("Cache-Control", "no-store")
        self.send_header("X-Frame-Options", "SAMEORIGIN")
        self.send_header("Content-Security-Policy", "default-src 'self'; style-src 'self' 'unsafe-inline'; img-src 'self' data:; object-src 'none'; frame-ancestors 'self'; base-uri 'none'")
        self.send_header("Referrer-Policy", "no-referrer")
        self.send_header("Content-Length", str(len(body)))
        self.end_headers()
        self.wfile.write(body)

    def json(self, data, code=200):
        self.send_bytes(json.dumps(data, ensure_ascii=False).encode(), "application/json", code)

    def do_GET(self):
        self.handle_request(False)

    def do_POST(self):
        self.handle_request(True)

    def handle_request(self, post):
        server = self.server
        url = urlsplit(self.path)
        if self.headers.get("Host") != server.address or self.headers.get("Origin", server.origin) != server.origin:
            self.close_connection = True
            return self.json({"ok": False, "error": "Sai địa chỉ ứng dụng"}, 403)
        path = url.path
        if not post and path == "/favicon.ico":
            return self.send_bytes(b"", "image/x-icon", 204)
        if not post and path in server.assets:
            return self.send_bytes(*server.assets[path])
        token = self.headers.get("X-Token", "")
        if not post and path.endswith("/events"):
            token = parse_qs(url.query).get("token", [""])[0]
        if not secrets.compare_digest(token.encode(), server.token.encode()):
            self.close_connection = True
            return self.json({"ok": False, "error": "Phiên không hợp lệ"}, 403)
        try:
            server.last_seen = time.monotonic()
            if path == "/heartbeat" and not post:
                return self.json({"ok": True})
            key, _, suffix = path[1:].partition("/")
            action = "/" + suffix
            tab = server.workspace.get(key)
            if tab.module.VIET_YEN and (action.startswith(("/api/editor/", "/api/sbn/", "/api/run-here/"))
                    or action in ("/api/chrome/profiles-list", "/api/chrome/import-profile",
                                  "/api/dialog/new-data", "/api/dialog/import-data")):
                raise ValueError("Chức năng này chưa có trong bản Việt Yên.")
            if not post:
                if action == "/api/events":
                    return self.stream(tab)
                if action == "/api/state":
                    return self.json(tab.full_state())
                if action == "/api/editor/read":
                    return self.json(tab.editor_read())
                if action == "/api/chrome/profiles-list":
                    profiles = tab.module.chrome.list_chrome_profiles()
                    return self.json({"ok": True, "profiles": [
                        {"dir": d, "name": name, "user": user} for d, name, user in profiles]})
                raise ValueError("Đường dẫn không hợp lệ")
            size = int(self.headers.get("Content-Length", "0"))
            if not 0 <= size <= 32 * 1024 * 1024:
                self.close_connection = True
                raise ValueError("Kích thước yêu cầu không hợp lệ")
            body = json.loads(self.rfile.read(size) or b"{}")
            if not isinstance(body, dict):
                raise ValueError("Dữ liệu không hợp lệ")
            if action == "/api/activate":
                return self.json(server.workspace.activate(key, initial=body.get("initial") is True))
            if action == "/api/chrome/switch":
                with server.workspace.lock:
                    server.workspace.check_access(tab)
                    if tab.settings.mode != "real" or not tab.switch_secret.read(tab.settings):
                        raise ValueError("Hãy đặt tài khoản và mật khẩu chuyển địa bàn trong Cài đặt.")
                    if server.workspace.owner():
                        raise ValueError("Đang có lượt sử dụng Chrome.")
                    server.workspace.refresh_sessions(tab, switch=True)
                return self.json({"ok": True})
            if action.startswith(("/api/chrome/", "/api/wall/", "/api/sbn/", "/api/run-here/")):
                server.workspace.check_access(tab)
                try:
                    first = body.get("n")
                    ns = [int(n) for n in [1 if first is None else first, *(body.get("ns") or [])]]
                except (TypeError, ValueError):
                    raise ValueError("Luồng không hợp lệ") from None
                if any(not 1 <= n <= tab.settings.workers for n in ns):
                    raise ValueError("Luồng không hợp lệ")
                if action in ("/api/chrome/autologin", "/api/chrome/autologin-otp",
                              "/api/chrome/reset-profile", "/api/chrome/import-profile"):
                    with server.workspace.lock, tab.lock:
                        server.workspace.check_access(tab)
                        if tab._running():
                            raise ValueError("Hãy đợi lượt đang chạy kết thúc trước khi đổi phiên.")
                        server.workspace.generation += 1
                        return dispatch(self, tab, action, body)
            dispatch(self, tab, action, body)
        except (ConnectionError, BrokenPipeError):
            pass
        except KeyError as exc:
            # str(KeyError) chỉ là «'tb'», người dùng không hiểu được.
            name = exc.args[0] if exc.args else ""
            self.json({"ok": False, "error": f"Thiếu hoặc sai dữ liệu «{name}» trong yêu cầu."}, 400)
        except Exception as exc:
            self.json({"ok": False, "error": str(exc) or type(exc).__name__}, 400)

    def stream(self, tab):
        self.send_response(200)
        self.send_header("Content-Type", "text/event-stream")
        self.send_header("Cache-Control", "no-store")
        self.end_headers()
        messages = tab.subscribe()
        try:
            while not tab._stop_bg.is_set():
                try:
                    block = "data: " + messages.get(timeout=7) + "\n\n"
                except queue.Empty:
                    block = ": ping\n\n"
                self.wfile.write(block.encode())
                self.wfile.flush()
                self.server.last_seen = time.monotonic()
        except OSError:
            pass
        finally:
            tab.unsubscribe(messages)


class LocalApp(ThreadingHTTPServer):
    def __init__(self, *, test_mode=False):
        super().__init__(("127.0.0.1", 0), Handler)
        self.workspace = Workspace(test_mode=test_mode)
        self.address = f"127.0.0.1:{self.server_port}"
        self.origin = "http://" + self.address
        self.token = secrets.token_hex(24)
        self.last_seen = time.monotonic()
        self.assets = {}
        mime = {".html": "text/html", ".js": "text/javascript", ".css": "text/css"}
        for file in WEB.iterdir():
            if file.suffix in mime:
                path = "/" if file.name == "index.html" else "/" + file.name
                data = file.read_bytes().replace(b"__SESSION_KEY__", self.token.encode())
                self.assets[path] = (data, mime[file.suffix])

    def service_actions(self):
        if time.monotonic() - self.last_seen > 45 and not any(
                t._running() or t._al_busy for t in self.workspace.loaded.copy().values()):
            threading.Thread(target=self.shutdown, daemon=True).start()

    def server_close(self):
        super().server_close()
        if hasattr(self, "workspace"):
            self.workspace.close()


def main(area="bac-lung", *, test_mode=False):
    with LocalApp(test_mode=test_mode) as app:
        print(app.origin, flush=True)
        if os.environ.get("VBDLIS_NO_BROWSER") != "1":
            url = app.origin + "/#" + (area if area in AREAS else "bac-lung")
            chrome = load_module("bac-lung", "chrome")
            exe = chrome.find_chrome_exe(load_module("bac-lung", "config").load_settings().chrome_path)
            if exe:
                subprocess.Popen([exe, "--app=" + url, "--window-size=1500,940",
                                  "--user-data-dir=" + str(app.workspace.root / "interface"),
                                  "--no-first-run", "--no-default-browser-check"])
            else:
                webbrowser.open(url)
        try:
            app.serve_forever()
        except KeyboardInterrupt:
            pass
