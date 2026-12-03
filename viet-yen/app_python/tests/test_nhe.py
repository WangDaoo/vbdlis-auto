"""Chế độ nhẹ: lọc mẫu chặn an toàn, ẩn khối bằng CSS, cờ Chrome, gọi CDP đúng thứ tự."""
import unittest
from unittest import mock

from vbdlis_auto import chrome, config


class FakeDriver:
    def __init__(self, fail=False):
        self.cdp, self.js, self.fail = [], [], fail

    def execute_cdp_cmd(self, cmd, params):
        if self.fail:
            raise RuntimeError("cdp hỏng")
        self.cdp.append((cmd, params))
        return {}

    def execute_script(self, js, *args):
        self.js.append((js, args))


class TestPatterns(unittest.TestCase):
    def test_default_patterns_all_safe(self):
        ok, bad = chrome.nhe_patterns(config.NHE_CHAN_MAC_DINH)
        self.assertEqual(bad, [])
        self.assertIn("*.png", ok)
        self.assertIn("*.woff2", ok)

    def test_unsafe_patterns_dropped(self):
        ok, bad = chrome.nhe_patterns("*.png  *.js, *.css?v=2 */api/* *api/hoso* * ** *.json *.aspx *tile* *.png")
        self.assertEqual(ok, ["*.png", "*tile*"])          # bỏ trùng, giữ thứ tự
        for p in ("*.js", "*.css?v=2", "*/api/*", "*api/hoso*", "*", "**", "*.json", "*.aspx"):
            self.assertIn(p, bad)

    def test_empty(self):
        self.assertEqual(chrome.nhe_patterns(""), ([], []))
        self.assertEqual(chrome.nhe_selectors(""), [])


class TestSelectors(unittest.TestCase):
    def test_page_wide_selectors_refused(self):
        sels = chrome.nhe_selectors("#map, .footer\nbody, *, html, form, .x{color:red}, #map")
        self.assertEqual(sels, ["#map", ".footer"])

    def test_script_hides_not_removes(self):
        js = chrome.nhe_script(["#map", ".footer"])
        self.assertIn("display:none !important", js)
        self.assertIn(chrome.NHE_STYLE_ID, js)
        self.assertNotIn(".remove(", js)
        self.assertIn("#map,.footer{", js)


class TestApply(unittest.TestCase):
    def s(self, **kw):
        st = config.Settings()
        for k, v in kw.items():
            setattr(st, k, v)
        return st

    def test_apply_calls_cdp(self):
        d = FakeDriver()
        msg = chrome.apply_nhe(d, self.s(nhe_chan="*.png *.js", nhe_an="#map"))
        cmds = [c for c, _ in d.cdp]
        self.assertEqual(cmds, ["Network.enable", "Network.setBlockedURLs", "Page.addScriptToEvaluateOnNewDocument"])
        self.assertEqual(d.cdp[1][1], {"urls": ["*.png"]})
        self.assertEqual(len(d.js), 1)                        # trang đang mở cũng ẩn
        self.assertIn("chặn 1 mẫu, ẩn 1 khối", msg)
        self.assertIn("bỏ 1 mẫu nguy hiểm", msg)

    def test_apply_without_selectors_no_script(self):
        d = FakeDriver()
        chrome.apply_nhe(d, self.s(nhe_an=""))
        self.assertNotIn("Page.addScriptToEvaluateOnNewDocument", [c for c, _ in d.cdp])
        self.assertEqual(d.js, [])

    def test_remove(self):
        d = FakeDriver()
        chrome.remove_nhe(d)
        self.assertEqual(d.cdp, [("Network.setBlockedURLs", {"urls": []})])
        self.assertEqual(d.js[0][1], (chrome.NHE_STYLE_ID,))

    def test_settings_defaults(self):
        st = config.Settings()
        self.assertFalse(st.che_do_nhe)
        self.assertEqual(st.nhe_an, "")


class TestLaunchAttach(unittest.TestCase):
    def _launch_args(self, nhe):
        st = config.Settings()
        st.che_do_nhe = nhe
        got = {}

        def fake_popen(args, **kw):
            got["args"] = args
            return mock.Mock(pid=1)
        with mock.patch.object(chrome, "find_chrome_exe", return_value="chrome.exe"), \
                mock.patch.object(chrome.subprocess, "Popen", side_effect=fake_popen), \
                mock.patch.object(chrome, "devtools_tabs", return_value=None), \
                mock.patch.object(chrome.config, "profile_dir", return_value="X:/khong_co/w1"), \
                mock.patch.object(chrome.os, "makedirs"), \
                mock.patch.object(chrome, "_profile_in_use", return_value=False), \
                mock.patch.object(chrome, "_clear_stale_locks"), \
                mock.patch.object(chrome.time, "sleep"):
            try:
                chrome.launch(1, st)
            except Exception:
                pass
        return got.get("args", [])

    def test_launch_flag_only_when_on(self):
        on, off = self._launch_args(True), self._launch_args(False)
        self.assertTrue(on, "launch không gọi Popen")
        self.assertIn(chrome.NHE_IMG_FLAG, on)
        self.assertNotIn(chrome.NHE_IMG_FLAG, off)
        self.assertEqual(on[-1], config.Settings().base_url)   # địa chỉ vẫn ở cuối

    def _attach(self, nhe, fail=False):
        st = config.Settings()
        st.che_do_nhe, st.nhe_an = nhe, "#map"
        d = FakeDriver(fail=fail)
        captured = {}

        def fake_chrome(options=None, service=None):
            captured["opts"] = options
            return d
        sess = chrome.Session(1, st)
        with mock.patch("selenium.webdriver.Chrome", side_effect=fake_chrome), \
                mock.patch("selenium.webdriver.chrome.service.Service"), \
                mock.patch.object(chrome.Session, "_pick_vbdlis_tab"):
            sess.attach()
        return sess, d, captured["opts"]

    def test_attach_eager_and_apply(self):
        sess, d, opts = self._attach(True)
        self.assertEqual(opts.page_load_strategy, "eager")
        self.assertIn("Network.setBlockedURLs", [c for c, _ in d.cdp])
        self.assertIn("Chế độ nhẹ", sess.nhe_msg)

    def test_attach_off_untouched(self):
        sess, d, opts = self._attach(False)
        self.assertNotEqual(opts.page_load_strategy, "eager")
        self.assertEqual(d.cdp, [])
        self.assertEqual(sess.nhe_msg, "")

    def test_attach_cdp_failure_still_runs(self):
        sess, d, _ = self._attach(True, fail=True)
        self.assertIs(sess.driver, d)
        self.assertIn("không bật được", sess.nhe_msg)


if __name__ == "__main__":
    unittest.main()
