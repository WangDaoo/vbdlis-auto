"""Thử đổi tài khoản bằng Chrome riêng và trang localhost. Cần Chrome và Playwright."""
import os
import socket
import tempfile
import threading
import unittest
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from unittest.mock import patch

from desktop.server import LocalApp

try:
    from playwright.sync_api import sync_playwright, expect
except ImportError:
    sync_playwright = None


class Demo(BaseHTTPRequestHandler):
    def log_message(self, *args):
        pass

    def do_GET(self):
        html = """<!doctype html><meta charset=utf-8><main></main>
        <script>
        const main = document.querySelector('main');
        const account = localStorage.account || 'demo.bl';
        const login = () => {
          main.innerHTML = '<form><input id="username"><input id="password" type="password"><button type="submit">Đăng nhập</button></form>';
          document.querySelector('form').onsubmit = event => {
            event.preventDefault();
            localStorage.submits = Number(localStorage.submits || 0) + 1;
            if (password.value !== 'demo-' + username.value) {
              main.insertAdjacentHTML('beforeend','<div class="alert-danger">Sai mật khẩu</div>');
              return;
            }
            if (localStorage.stop === 'otp') {
              main.innerHTML = '<input autocomplete="one-time-code" placeholder="OTP">';
              return;
            }
            localStorage.account = username.value;
            location.href = '/';
          };
        };
        if (location.pathname === '/login') login();
        else main.innerHTML = '<header><div class="dropdown-user"><button class="dropdown-toggle" onclick="document.querySelector(\\'.dropdown-menu\\').hidden=false"><b>' + account + '</b></button>' +
          '<div class="dropdown-menu" hidden><a href="/login" onclick="localStorage.exits=Number(localStorage.exits || 0)+1">Đăng xuất</a></div></div></header>';
        </script>"""
        body = html.encode()
        self.send_response(200)
        self.send_header("Content-Type", "text/html; charset=utf-8")
        self.send_header("Content-Length", str(len(body)))
        self.end_headers()
        self.wfile.write(body)


@unittest.skipUnless(sync_playwright, "Cần Playwright để chạy kiểm thử trình duyệt")
class BrowserSwitchTests(unittest.TestCase):
    def test_round_trip(self):
        with tempfile.TemporaryDirectory() as home, patch.dict(os.environ, VBDLIS_AUTO_HOME=home), \
                ThreadingHTTPServer(("127.0.0.1", 0), Demo) as site, LocalApp(test_mode=True) as web, sync_playwright() as pw:
            for server in (web, site):
                threading.Thread(target=server.serve_forever, daemon=True).start()
            try:
                with socket.socket() as sock:
                    sock.bind(("127.0.0.1", 0))
                    port = sock.getsockname()[1]
                worker = pw.chromium.launch(channel="chrome", args=[f"--remote-debugging-port={port}"])
                worker_page = worker.new_page()
                url = f"http://127.0.0.1:{site.server_port}/"
                worker_page.goto(url)
                ui = pw.chromium.launch(channel="chrome")
                page = ui.new_page(viewport={"width": 1440, "height": 920})
                errors = []
                page.on("pageerror", lambda e: errors.append(str(e)))
                app = web.workspace
                app.port = port - 1
                for key, user in (("bac-lung", "demo.bl"), ("nghia-phuong", "demo.np")):
                    tab = app.get(key)
                    tab.settings.extra["hud"] = False
                    tab.update_settings(dict(workers=1, base_url=url, mode="real", tai_khoan=user))
                page.goto(web.origin)
                page.locator("#advanced").click()
                def select(key):
                    page.locator("#" + key).click()
                    frame = page.frame_locator("#workspace-" + key)
                    expect(frame.locator("#topChromeText")).to_contain_text("1/1", timeout=10000)
                select("bac-lung")
                def setup(key, user):
                    frame = page.frame_locator("#workspace-" + key)
                    frame.locator("[data-view=caidat]").click()
                    frame.locator("#switchPassword").fill("demo-" + user)
                    frame.locator("#btnSaveSettings").click()
                    expect(frame.locator("#switchState")).to_contain_text("Đã đặt")
                    expect(frame.locator("#switchPassword")).to_have_value("")
                    frame.locator("[data-view=hoso]").click()
                setup("bac-lung", "demo.bl")
                self.assertIsNone(worker_page.evaluate("localStorage.exits"))
                page.locator("#nghia-phuong").click()
                frame = page.frame_locator("#workspace-nghia-phuong")
                expect(frame.locator("#reviewLogin")).to_have_text("Thiết lập đăng nhập")
                self.assertIsNone(worker_page.evaluate("localStorage.exits"))
                setup("nghia-phuong", "demo.np")
                select("nghia-phuong")
                expect(worker_page.locator("header b")).to_have_text("demo.np")
                select("bac-lung")
                expect(worker_page.locator("header b")).to_have_text("demo.bl")
                self.assertEqual(worker_page.evaluate("[localStorage.exits,localStorage.submits]"), ["2", "2"])
                select("nghia-phuong")
                expect(worker_page.locator("header b")).to_have_text("demo.np")
                self.assertEqual(worker_page.evaluate("localStorage.submits"), "3")
                worker_page.evaluate("localStorage.stop = 'otp'")
                page.locator("#bac-lung").click()
                expect(worker_page.locator('input[autocomplete="one-time-code"]')).to_be_visible()
                app.scan.result(5)
                self.assertEqual(app.get("bac-lung").sessions[1][0], "otp")
                self.assertEqual(worker_page.evaluate("localStorage.submits"), "4")
                self.assertFalse(errors)
                ui.close()
                worker.close()
            finally:
                web.shutdown()
                site.shutdown()
