"""Thử chính trang phát hành bằng Chrome. Không chạm hồ sơ hoặc trang thật."""
from pathlib import Path
import threading
import unittest

from demo.serve import local_server

try:
    from playwright.sync_api import sync_playwright, expect
except ImportError:
    sync_playwright = None


@unittest.skipUnless(sync_playwright, "Cần Playwright và Chrome")
class DemoTests(unittest.TestCase):
    def test_offline_and_localhost(self):
        # Dừng vòng phục vụ rồi mới đóng cổng; đóng trước sẽ làm luồng serve_forever báo lỗi.
        server = local_server(0)
        self.addCleanup(server.server_close)
        threading.Thread(target=server.serve_forever, daemon=True).start()
        self.addCleanup(server.shutdown)
        with sync_playwright() as pw:
            base = f"http://127.0.0.1:{server.server_port}/"
            browser = pw.chromium.launch(channel="chrome")
            html = Path(__file__).parent / "bac-lung" / "index.html"
            for url in (html.resolve().as_uri(), base, base + "dc/TiepNhanHoSo?noext=1"):
                with self.subTest(url=url):
                    page = browser.new_page()
                    errors = []
                    page.on("pageerror", lambda exc: errors.append(str(exc)))
                    page.on("response", lambda r: errors.append(r.url) if r.status >= 400 else None)
                    page.on("request", lambda r: errors.append(r.url) if not r.url.startswith(
                        ("file:", "data:", base)) else None)
                    page.goto(url)
                    expect(page.locator("#blTaiKhoan")).to_contain_text("bl.chuyenvien")
                    page.locator("#btnOpenFormAddThuaDat").click()
                    for name, value in zip(("soThua", "soTo", "dienTich", "diaChi"), ("1", "12", "120", "Thôn Mẫu")):
                        page.locator(f"#frmAddThuaDat [name={name}]").fill(value)
                    page.locator("#btnAddThuaDat").click()
                    expect(page.locator("#tbThuaDat tbody")).to_contain_text("Thôn Mẫu")
                    page.locator("#blThuXacThuc").click()
                    expect(page.locator("#practice-box canvas").first).to_be_visible()
                    expect(page.locator("#manual-widget")).to_contain_text("Kéo mảnh ghép")
                    page.keyboard.press("Escape")
                    expect(page.locator("#practice-box")).to_be_hidden()
                    self.assertEqual(page.evaluate("BLM.S.hoSo.length"), 0)
                    page.locator("#blThuBuoc2").click()
                    page.locator("#blThuBuoc4").click()
                    self.assertEqual(page.evaluate("BLM.S.hoSo.map(h=>h.step)"), [2, 4])
                    self.assertFalse(page.evaluate("sessionStorage.previewSaveClicks"))
                    self.assertFalse(errors, errors)
                    page.close()
            browser.close()
