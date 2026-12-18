"""Kiểm tra bảng, tổng quan và tiến độ bằng hồ sơ mẫu riêng biệt."""
import json
import os
from pathlib import Path
import tempfile
import threading
import time
import unittest
from unittest.mock import patch

from desktop.server import LocalApp, AREAS, load_module
try:
    from playwright.sync_api import sync_playwright, expect
except ImportError:
    sync_playwright = None


def sample(tab, root, count):
    folder = Path(root) / tab.key
    folder.mkdir(exist_ok=True)
    path = str(folder / f"test-{count}.xlsx")
    samples = tab.module.tao_file_mau
    rows = []
    for i in range(count):
        row = list(samples.GOOD[0])
        row[0] = str(1001 + i)
        row[1] = ""
        row[4] = f"{12+i//800}.{i%800+1}; 120; ONT"
        row[2] = "Thôn Mẫu, Xã Bắc Lũng" if tab.key == "bac-lung" else row[2]
        rows.append(row)
    samples._write(path, rows)
    return path


def pdf_folder(root, count):
    pdf = Path(root) / "PDF"
    for i in range(count):
        sub = pdf / f"TB {1001 + i}"
        sub.mkdir(parents=True)
        (sub / "DDK.pdf").touch()
        (sub / f"TBT 12_{i+1}.pdf").touch()
    return str(pdf)


class ProductionTests(unittest.TestCase):
    def test_shared_captcha_folder_opens_only_the_directory(self):
        with tempfile.TemporaryDirectory() as root, patch.dict(os.environ, VBDLIS_AUTO_HOME=root), \
                LocalApp() as web, patch.object(os, "startfile", create=True) as explore:
            folder = Path(root) / "Captcha"
            web.workspace.captcha_dir = folder
            for key in AREAS:
                tab = web.workspace.get(key)
                tab.open_allowed_path("captcha", str(folder / "ignored.exe"))
                self.assertTrue(folder.is_dir())
                explore.assert_called_once_with(str(folder), "explore")
                explore.reset_mock()
            self.assertEqual(list(folder.iterdir()), [])
            folder.rmdir()
            folder.write_text("Không phải thư mục", encoding="utf-8")
            with self.assertRaises(ValueError):
                tab.open_allowed_path("captcha")
            explore.assert_not_called()

    def test_live_start_ignores_old_demo_settings(self):
        with tempfile.TemporaryDirectory() as root, patch.dict(os.environ, VBDLIS_AUTO_HOME=root), \
                LocalApp() as web, patch.object(web.workspace, "refresh_sessions"):
            for key in AREAS:
                cfg = web.workspace.config(key)
                cfg.save_settings(cfg.Settings(mode="demo", dry_run=True))
                tab = web.workspace.get(key)
                self.assertEqual((tab.settings.mode, tab.settings.dry_run), ("real", False))
                tab.update_settings(dict(mode="demo", dry_run=True))
                self.assertEqual((tab.settings.mode, tab.settings.dry_run), ("real", False))
                self.assertFalse(tab.full_state()["meta"]["test_mode"])
                self.assertEqual(cfg.load_settings().mode, "demo")

    @unittest.skipUnless(sync_playwright, "Cần Playwright và Chrome")
    def test_user_interface_ends_at_confirmation(self):
        with tempfile.TemporaryDirectory() as root, patch.dict(os.environ, VBDLIS_AUTO_HOME=root), \
                LocalApp() as web, patch.object(web.workspace, "refresh_sessions"), sync_playwright() as pw:
            tab = web.workspace.get("bac-lung")
            tab.update_settings(dict(tai_khoan="demo.test", tk_chuyen_vien="cv.test"))
            tab.load_file(sample(tab, root, 2))
            threading.Thread(target=web.serve_forever, daemon=True).start()
            try:
                browser = pw.chromium.launch(channel="chrome")
                page = browser.new_page()
                page.goto(web.origin)
                f = page.frame_locator("#workspace-bac-lung")
                expect(f.locator("#lblRun")).to_have_text("Chạy")
                expect(f.locator("#btnRun")).to_be_enabled()
                f.locator("#quickLeader").fill("ld.test")
                f.locator("#btnRun").click()
                expect(f.locator("#modalBody")).to_contain_text("ld.test")
                self.assertIsNone(tab.engine)
                f.locator("#modalClose").click()
                web.workspace.captcha_dir = Path(root) / "Captcha"
                folder = f.get_by_role("button", name="Mở thư mục", exact=True)
                expect(folder).to_have_count(0)
                with patch.object(tab, "chrome_visibility") as show, \
                        patch.object(os, "startfile", create=True) as explore, \
                        patch.object(tab, "resume_captcha") as resume:
                    tab._broadcast({"meta": {"running": True, "captcha": [2]},
                                    "workers": [{"n": 2, "run_state": "captcha", "tb": "1002"}]})
                    expect(f.locator("#bannerText")).to_contain_text("1002")
                    expect(folder).to_be_visible()
                    explore.assert_not_called()
                    with page.expect_response(lambda r: r.url.endswith("/api/open-path")) as opened:
                        folder.click()
                    self.assertTrue(opened.value.ok)
                    explore.assert_called_once_with(str(web.workspace.captcha_dir), "explore")
                    expect(folder).to_be_visible()
                    show.assert_not_called()
                    resume.assert_not_called()
                    with page.expect_response(lambda r: r.url.endswith("/api/chrome/visibility")):
                        f.locator("#bannerAction").click()
                    show.assert_called_once_with([2], False)
                    page.locator("#advanced").click()
                    f.locator('[data-view="wall"]').click()
                    expect(folder).to_be_visible()
                    tab._broadcast({"reload": True})
                    expect(f.locator("#btnRun")).to_be_visible()
                    expect(folder).to_have_count(0)
                    with patch.object(tab.module.cdp, "show"):
                        tab._al_done(1, "captcha", "Cần xác thực", tab.settings, False)
                    expect(folder).to_be_visible()
                    tab._al_done(1, "otp", "Cần OTP", tab.settings, False)
                    expect(f.locator("#sessionAlert")).to_contain_text("OTP")
                    expect(folder).to_have_count(0)
                    self.assertEqual(explore.call_count, 1)
                f.locator('[data-view="caidat"]').click()
                expect(f.locator("#cfg_dry_run")).to_be_hidden()
                expect(f.locator("#btnModeDry")).to_be_hidden()
                expect(f.locator('[name=cfgMode][value=demo]')).to_be_hidden()
                expect(f.locator("#cfg_demo_loi_pct")).to_be_hidden()
                browser.close()
            finally:
                web.shutdown()


class OverviewTests(unittest.TestCase):
    def setUp(self):
        home = tempfile.TemporaryDirectory()
        self.addCleanup(home.cleanup)
        self.root = home.name
        env = patch.dict(os.environ, VBDLIS_AUTO_HOME=self.root)
        env.start()
        self.addCleanup(env.stop)
        self.web = LocalApp(test_mode=True)
        self.addCleanup(self.web.server_close)

    def test_waiting_and_resuming_updates_same_tb(self):
        tab = self.web.workspace.get("bac-lung")
        tab.load_file(sample(tab, self.root, 2))
        h = tab.ds.hoso[1]
        h.status, h.worker = tab.module.ST_DANG, "L2"
        messages = tab.subscribe()
        self.addCleanup(tab.unsubscribe, messages)
        for state, phase in [("chạy", "dang"), ("captcha", "captcha"), ("chạy", "dang")]:
            tab.events.put(("worker", 2, {"state": state, "tb": h.tb}))
            rows = json.loads(messages.get(timeout=3)).get("tbs", [])
            self.assertEqual([(r["tb"], r["worker"], r["phase"]) for r in rows], [(h.tb, "L2", phase)])

    def test_missing_pdf_folder_has_reason_code(self):
        tab = self.web.workspace.get("bac-lung")
        tab.load_file(sample(tab, self.root, 2))
        self.assertEqual(tab.full_state()["meta"]["why_code"], "")
        tab.settings.scan_dir = os.path.join(self.root, "da-xoa")
        meta = tab.full_state()["meta"]
        self.assertFalse(meta["can_run"])
        self.assertEqual(meta["why_code"], "scan_dir_missing")

    def test_deleted_pdf_folder_wins_over_blocked_rows(self):
        # Thư mục không khớp TB nào → mọi TB bị chặn vì thiếu file. Xoá thư mục đi thì lý do
        # phải là «mất thư mục», không phải «sửa tệp Excel».
        tab = self.web.workspace.get("bac-lung")
        tab.load_file(sample(tab, self.root, 2))
        folder = Path(self.root) / "PDF-khac"
        (folder / "TB 9999").mkdir(parents=True)
        tab.set_scan_dir(str(folder))
        self.assertFalse(tab.full_state()["meta"]["can_run"])
        (folder / "TB 9999").rmdir()
        folder.rmdir()
        self.assertEqual(tab.full_state()["meta"]["why_code"], "scan_dir_missing")

    def test_icons_inside_text_leave_no_gap(self):
        backend = load_module("bac-lung", "backend")
        self.assertEqual(backend._clean("Dừng trước «⚠ Lưu hồ sơ»"), "Dừng trước «Lưu hồ sơ»")
        self.assertEqual(backend._clean("⚠️ Cảnh báo  mới ✓"), "Cảnh báo mới")

    def test_missing_field_error_is_readable(self):
        from urllib.error import HTTPError
        from urllib.request import Request, urlopen
        threading.Thread(target=self.web.serve_forever, daemon=True).start()
        self.addCleanup(self.web.shutdown)
        req = Request(self.web.origin + "/bac-lung/api/data/load", data=b"{}", method="POST",
                      headers={"X-Token": self.web.token, "Content-Type": "application/json"})
        with self.assertRaises(HTTPError) as caught:
            urlopen(req, timeout=5)
        body = json.loads(caught.exception.read())
        caught.exception.close()
        self.assertEqual(caught.exception.code, 400)
        self.assertIn("«path»", body["error"])

    def test_distinct_phases(self):
        for key in AREAS:
            tab = self.web.workspace.get(key)
            tab.load_file(sample(tab, self.root, 10))
            m = tab.module
            h = tab.ds.hoso[0]
            for status, phase in [(m.ST_CHO, "cho"), (m.ST_DANG, "dang"), (m.ST_CHAYTHU, "thu"),
                                  (m.ST_KIEMTAY, "kiemtay"), (m.ST_CHUYENLD, "ld"), (m.ST_TIEPNHAN, "do"),
                                  (m.ST_XONG, "xong"), (m.ST_CHUA, "chua")]:
                h.status = status
                self.assertEqual(tab._serialize_hoso(h)["phase"], phase)
            h.status = "✗ Lỗi"
            self.assertEqual(tab._serialize_hoso(h)["phase"], "chay")
            h.issues.append(load_module(key, "models").Issue("T02", m.BLOCK, "Lỗi dữ liệu"))
            self.assertEqual(tab._serialize_hoso(h)["phase"], "excel")
            h.status = m.ST_KIEMTAY
            self.assertEqual(tab._serialize_hoso(h)["phase"], "kiemtay")

    def test_leader_for_one_area_only(self):
        tab = self.web.workspace.get("bac-lung")
        tab.load_file(sample(tab, self.root, 2))
        tab.update_settings({"tk_lanh_dao": "ld.one"})
        tab.update_settings({"tk_lanh_dao": " ld.two "})
        saved = tab.module.config.load_settings()
        self.assertEqual(saved.tk_lanh_dao, "ld.two")
        self.assertEqual(saved.extra["recent_leaders"], ["ld.two", "ld.one"])
        self.assertEqual(self.web.workspace.get("nghia-phuong").settings.tk_lanh_dao, "")
        tab.settings.mode = "real"
        tab.settings.dry_run = False
        preview = tab.start_run(None)
        self.assertTrue(preview["need_confirm"])
        self.assertIn("ld.two", preview["summary"])
        tab.settings.tk_lanh_dao = ""
        with self.assertRaisesRegex(ValueError, "lãnh đạo"):
            tab.start_run(None)

    def test_quick_run_prepares_only_required_browsers(self):
        app = self.web.workspace
        tab = app.get("bac-lung")
        tab.load_file(sample(tab, self.root, 2))
        tab.settings.mode = "real"
        tab.settings.workers = 8
        tab.settings.tai_khoan = "demo.test"
        tab.settings.tk_lanh_dao = "ld.test"
        tab.settings.dry_run = False
        online = {1}

        def status(n, _):
            return ("vbdlis", "") if n in online else ("off", "")

        def launch(n, _):
            online.add(n)
            return True, ""

        with patch.object(tab.module.chrome, "quick_status", side_effect=status), \
                patch.object(tab.module, "launch_chrome", side_effect=launch) as opening, \
                patch.object(tab.module.cdp, "check_login", return_value=(True, "demo.test")), \
                patch.object(tab.module.Engine, "start", side_effect=ValueError("Dừng trước khi nhập")):
            preview = tab.start_run(None, simple=True)
            opening.assert_not_called()
            with self.assertRaisesRegex(ValueError, "Dừng trước khi nhập"):
                tab.start_run(None, True, simple=True, preview=preview["summary"])
            self.assertEqual(online, {1, 2})
            opening.assert_called_once()
            tab.settings.tk_lanh_dao = "ld.changed"
            with self.assertRaisesRegex(ValueError, "thay đổi"):
                tab.start_run(None, True, simple=True, preview=preview["summary"])

    def test_quick_run_aborts_if_area_changes(self):
        app = self.web.workspace
        tab = app.get("bac-lung")
        tab.load_file(sample(tab, self.root, 1))
        tab.settings.mode = "real"
        tab.settings.tai_khoan = "demo.test"
        def launch(n, s):
            app.activate("nghia-phuong")
            return True, ""
        with patch.object(tab.module.chrome, "quick_status", return_value=("off", "")), \
                patch.object(tab.module, "launch_chrome", side_effect=launch), \
                patch.object(tab.module.Engine, "start") as start:
            with self.assertRaisesRegex(ValueError, "thay đổi"):
                tab.start_run(None, simple=True)
            start.assert_not_called()

    @unittest.skipUnless(sync_playwright, "Cần Playwright và Chrome")
    def test_simple_ui_and_overview(self):
        tab = self.web.workspace.get("bac-lung")
        tab.update_settings(dict(workers=32, mode="demo", dry_run=True, demo_loi_pct=0, demo_toc_do=.1))
        path = sample(tab, self.root, 143)
        pdf = pdf_folder(self.root, 143)
        demo = self.web.workspace.get("viet-yen")
        demo.load_file(sample(demo, self.root, 1))
        np = self.web.workspace.get("nghia-phuong")
        np.load_file(sample(np, self.root, 1001))
        models = load_module(np.key, "models")
        np.ds.hoso[-1].issues.extend(models.Issue("C01", models.WARN, "Mẫu") for _ in range(505))
        threading.Thread(target=self.web.serve_forever, daemon=True).start()
        self.addCleanup(self.web.shutdown)
        with sync_playwright() as pw, patch.object(tab.module, "_native_dialog", side_effect=[path, pdf]):
            browser = pw.chromium.launch(channel="chrome")
            page = browser.new_page(viewport={"width": 1440, "height": 900})
            errors = []
            page.on("pageerror", lambda e: errors.append(str(e)))
            page.goto(self.web.origin)
            f = page.frame_locator("#workspace-bac-lung")
            expect(f.locator("#quickExcel")).to_be_visible()
            expect(f.locator(".rail")).to_be_hidden()
            expect(f.locator("#btnRun")).to_be_disabled()
            f.locator("#quickLeader").fill("ld.test")
            f.locator("#quickExcel").click()
            expect(f.locator(".tb-tile")).to_have_count(143)
            f.locator("#quickFolder").click()
            expect(f.locator("#quickDir")).to_have_value(pdf)
            self.assertEqual(tab.scan_info['matched'], 143)
            self.assertFalse(any(h.blocked for h in tab.ds.hoso))
            expect(f.locator("#quickLeader")).to_have_value("ld.test")
            f.locator(".tb-tile").last.click()
            expect(f.locator("#insTitle")).to_have_text("TB 1143")
            f.locator("#btnCloseIns").click()
            f.locator("#btnRun").click()
            expect(f.locator("#btnStop")).to_be_visible()
            self.assertEqual(tab.engine.s.tk_lanh_dao, "ld.test")
            f.locator("#btnPause").click()
            expect(f.locator("#btnPause")).to_contain_text("Chạy tiếp")
            f.locator("#btnPause").click()
            expect(f.locator(".tb-tile[data-phase=thu]")).to_have_count(143, timeout=25000)
            expect(f.locator("#btnStop")).to_be_hidden()
            self.assertEqual(f.locator(".tb-tile b").all_text_contents(), [str(i) for i in range(1001,1144)])
            page.locator("#advanced").click()
            expect(f.locator("#lblProg")).to_contain_text("143/143")
            expect(f.locator("#summaryDone")).to_contain_text("0 / 143")
            self.assertTrue(all(t.startswith("L") for t in f.locator(".tb-tile span").all_text_contents()))
            f.locator("#filterWorker").select_option("L1")
            expect(f.locator("#resetFilter")).to_be_visible()
            f.locator("#resetFilter").click()
            page.locator("#advanced").click()
            page.locator("#viet-yen").click()
            y = page.frame_locator("#workspace-viet-yen")
            expect(y.locator(".tb-tile")).to_have_count(1)
            expect(y.locator("#quickLeader")).to_be_hidden()
            page.locator("#nghia-phuong").click()
            g = page.frame_locator("#workspace-nghia-phuong")
            expect(g.locator("#summaryCount")).to_have_text("1.001 TB")
            self.assertLess(g.locator(".tb-tile").count(), 500)
            g.locator("#tbMap").evaluate("el=>el.scrollTop=el.scrollHeight")
            expect(g.locator('.tb-tile[data-tb="2001"]')).to_be_in_viewport()
            page.locator("#advanced").click()
            g.locator('[data-view="kiemtra"]').click()
            g.locator('[data-ichip="C"]').click()
            for _ in range(5):
                g.locator("#nextIssues").click()
            expect(g.locator("#issueRange")).to_contain_text("501")
            g.locator('[data-jump-tb="2001"]').last.dblclick()
            expect(g.locator("#insTitle")).to_have_text("TB 2001")
            expect(g.locator('.vrow[data-tb="2001"]')).to_be_in_viewport()
            self.assertFalse(errors)
            browser.close()

    def test_143_and_32_workers(self):
        tab = self.web.workspace.get("bac-lung")
        tab.update_settings(dict(workers=32, mode="demo", dry_run=True, demo_loi_pct=0, demo_toc_do=.1))
        tab.load_file(sample(tab, self.root, 143))
        self.assertEqual(tab.start_run(None)["count"], 143)
        limit = time.monotonic() + 25
        while tab._running() and time.monotonic() < limit:
            time.sleep(.1)
        state = tab.full_state()
        self.assertEqual(state["meta"]["prog"], [143, 143])
        self.assertEqual(len(state["hoso"]), 143)
        self.assertEqual({h["phase"] for h in state["hoso"]}, {"thu"})
        self.assertTrue(all(h["worker"] and "Lưu" in h["step"] for h in state["hoso"]))
        self.assertEqual(sum(w["done"] for w in state["workers"]), 143)
        tab.load_file(sample(tab, self.root, 2))
        self.assertEqual(tab.prog, (0, 0))
        self.assertFalse(any(w["run_state"] for w in tab.full_state()["workers"]))
