"""Ghi mẫu cho web giả lập (ghi_mau.py) + máy chủ phát lại (phat_lai_mau.py)."""
import base64
import json
import os
import queue
import shutil
import tempfile
import threading
import time
import unittest
import urllib.error
import urllib.request
from unittest import mock

from vbdlis_auto import config, ghi_mau, np_lib, phat_lai_mau
from vbdlis_auto.engine import Engine, RealRunner
from vbdlis_auto.models import Dataset, HoSo
from vbdlis_auto.state import StateStore

BASE = "https://bgi.mplis.gov.vn/vbdlis"
HOST = "https://bgi.mplis.gov.vn"


def _read(path):
    with open(path, encoding="utf-8") as f:
        return f.read()


def _ds():
    h = HoSo(tb="9101", row=2, so_bien_nhan="KH 2959.07777.12.345", dia_chi="Thôn Đồng Giả, xã Bắc Lũng",
             chu=[{"ho_ten": "Nguyễn Văn Thật", "so_giay_to": "024090000123", "dia_chi": "Thôn Đồng Giả"}],
             nguoi_nop={"ho_ten": "TRẦN THỊ THẬT", "so_giay_to": "024190000456"})
    return Dataset(path="gia.xlsx", hoso=[h])


def _settings(mode="mot"):
    s = config.Settings()
    s.base_url = BASE
    s.mode = "real"
    s.ghi_mau = mode
    s.tai_khoan = "bgi.chuyenvien.that"
    return s


class TestAnDanh(unittest.TestCase):
    def setUp(self):
        self.an = ghi_mau.AnDanh(_ds(), _settings(), salt=b"k" * 16)

    def test_known_values_and_patterns_replaced(self):
        src = ("<td>NGUYỄN VĂN THẬT</td><td>024090000123</td><td>Trần Thị Thật</td>"
               "<span>bgi.chuyenvien.that</span><td>KH 2959.07777.12.345</td>"
               "<input name='__RequestVerificationToken' value='abcSECRET'> a@b.vn "
               "<p>Lê Hoàng Minh Tâm</p> eyJhbGciOi.eyJzdWIiOiIx.c2lnbmF0dXJl")
        out = self.an.text(src)
        for bad in ("THẬT", "Thật", "024090000123", "bgi.chuyenvien.that", "07777", "abcSECRET", "a@b.vn",
                    "Lê Hoàng Minh Tâm", "eyJhbGci"):
            self.assertNotIn(bad, out, bad)

    def test_ui_text_kept(self):
        for ui in ("HỒ SƠ QUÉT", "Hồ Sơ Quét", "Lưu kho hồ sơ", "Nhập đơn đăng ký", "Cập nhật dữ liệu pháp lý"):
            self.assertEqual(self.an.text(ui), ui)

    def test_same_number_same_fake_in_html_json_url(self):
        n = "036123456789"
        h = self.an.text(f"<b>{n}</b>")
        j = json.loads(self.an.json_text(json.dumps({"soGiayTo": n, "x": f"so {n}"})))
        u = self.an.url(f"{BASE}/api/x?cccd={n}&token=zzz")
        fake = self.an.digits(n)
        self.assertNotEqual(fake, n)
        self.assertEqual(len(fake), len(n))
        self.assertIn(fake, h)
        self.assertEqual(j["soGiayTo"], fake)
        self.assertIn(fake, j["x"])
        self.assertIn(f"cccd={fake}", u)
        self.assertIn("token=MAU", u)

    def test_json_pii_keys(self):
        out = json.loads(self.an.json_text(json.dumps(
            {"data": [{"HoTen": "Phạm Văn Bí Mật", "DiaChi": "Số 1 ngõ Thật", "Email": "x@y.z",
                       "TenDangNhap": "abc", "TrangThai": "Đang xử lý", "Id": 5}]})))
        r = out["data"][0]
        self.assertNotIn("Bí Mật", r["HoTen"])
        self.assertTrue(r["DiaChi"].startswith("Địa chỉ mẫu"))
        self.assertTrue(r["Email"].endswith("@example.invalid"))
        self.assertTrue(r["TenDangNhap"].startswith("taikhoan_mau_"))
        self.assertEqual(r["TrangThai"], "Đang xử lý")
        self.assertEqual(r["Id"], 5)

    def test_spaced_numbers_tokens_and_entities(self):
        src = ("<td>024 090 000 123</td><td>036.123.456.789</td><td>0901-234-567</td>"
               "<meta name='__RequestVerificationToken' content='CfDJ8metaSECRET'>"
               "<td>NGUY&#7876;N V&#258;N TH&#7852;T</td>")
        out = self.an.text(src)
        for bad in ("024 090 000 123", "036.123.456.789", "0901-234-567", "CfDJ8metaSECRET", "TH&#7852;T"):
            self.assertNotIn(bad, out, bad)
        for keep in ("Ngày 2026-12-05 10:20", "05.12.2026", "1.250.000 đồng"):
            self.assertEqual(self.an.text(keep), keep)
        j = json.loads(self.an.json_text(json.dumps({"access_token": "opaqueSECRET", "antiForgery": "CfDJ8x"})))
        self.assertEqual(j, {"access_token": "MAU", "antiForgery": "MAU"})

    def test_salt_differs_between_runs(self):
        a = ghi_mau.AnDanh().digits("036123456789")
        b = ghi_mau.AnDanh().digits("036123456789")
        self.assertNotEqual(a, b)


class TestQuota(unittest.TestCase):
    def test_per_key_digest_and_size(self):
        q = ghi_mau.Quota(per_key=2, max_mb=1)
        self.assertTrue(q.claim("k", 10, "h1"))
        self.assertFalse(q.claim("k", 10, "h1"))          # trùng nội dung
        self.assertTrue(q.claim("k", 10, "h2"))
        self.assertFalse(q.claim("k", 10, "h3"))          # đủ 2 mẫu
        self.assertFalse(q.wants("k"))
        self.assertTrue(q.wants("k2"))
        self.assertFalse(q.claim("big", 2 * 1024 * 1024))
        self.assertTrue(q.claim("TN a", 5, limit=1))
        self.assertFalse(q.claim("TN a", 5, limit=1))

    def test_32_threads_share_limit(self):
        q = ghi_mau.Quota(per_key=3, max_mb=10)
        won = []
        barrier = threading.Barrier(32)

        def go(i):
            barrier.wait()
            for j in range(20):
                if q.claim("TRANG HT_x ok", 100, f"h{i}-{j}"):
                    won.append(i)
        ts = [threading.Thread(target=go, args=(i,)) for i in range(32)]
        [t.start() for t in ts]
        [t.join() for t in ts]
        self.assertEqual(len(won), 3)

    def test_endpoint_key(self):
        self.assertEqual(ghi_mau.endpoint_key("get", f"{BASE}/HoSo/Xem/12345?x=1"), "GET /vbdlis/HoSo/Xem/{so}")


class FakeWS:
    """websocket giả: trả lần lượt các sự kiện CDP, rồi trả lời Network.getResponseBody theo bảng."""

    def __init__(self, events, bodies):
        self.inbox = queue.Queue()
        for e in events:
            self.inbox.put(json.dumps(e))
        self.bodies = bodies
        self.sent = []
        self.closed = False

    def settimeout(self, t):
        pass

    def send(self, raw):
        m = json.loads(raw)
        self.sent.append(m)
        if m["method"] == "Network.getResponseBody":
            body, b64 = self.bodies[m["params"]["requestId"]]
            self.inbox.put(json.dumps({"id": m["id"], "result": {"body": body, "base64Encoded": b64}}))

    def recv(self):
        try:
            return self.inbox.get(timeout=0.05)
        except queue.Empty:
            raise TimeoutError("timed out")

    def close(self):
        self.closed = True


def _req(rid, url, typ, status=200, mime="text/html", method="GET"):
    return [
        {"method": "Network.requestWillBeSent",
         "params": {"requestId": rid, "type": typ, "request": {"url": url, "method": method}}},
        {"method": "Network.responseReceived",
         "params": {"requestId": rid, "type": typ, "response": {"status": status, "mimeType": mime}}},
        {"method": "Network.loadingFinished", "params": {"requestId": rid, "encodedDataLength": 100}},
    ]


class FakeDriver:
    def __init__(self, html, url=f"{BASE}/XuLyCongViec/Index"):
        self.html, self.url = html, url

    def execute_script(self, js, *args):
        if js is ghi_mau.SNAP_JS:
            return {"url": self.url, "title": "VBDLIS", "modals": ["mdlRemoteForm"], "jc": [],
                    "html": "<!DOCTYPE html>\n" + self.html, "len": len(self.html)}
        if "readyState" in js:
            return np_lib.VERSION
        return None

    def set_script_timeout(self, t):
        pass

    def execute_async_script(self, js, step, args):
        return {"ok": True, "data": {"step": step}, "log": [], "routes": []}


class TestRecorder(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.mkdtemp(prefix="vbdlis_ghi_")

    def tearDown(self):
        shutil.rmtree(self.tmp, ignore_errors=True)

    def _wait(self, cond, t=3):
        end = time.time() + t
        while time.time() < end and not cond():
            time.sleep(0.02)
        return cond()

    def test_network_capture_anonymized_and_filtered(self):
        s = _settings()
        events = (_req("1", f"{BASE}/api/HoSo?cccd=024090000123", "XHR", mime="application/json")
                  + _req("2", f"{HOST}/Content/site.css", "Stylesheet", mime="text/css")
                  + _req("3", f"{HOST}/Content/site.css", "Stylesheet", mime="text/css")
                  + _req("4", "https://sso.mplis.gov.vn/connect/token", "XHR")
                  + _req("5", f"{BASE}/Account/Login", "Document")
                  + _req("6", f"{BASE}/File/Pdf/1", "Document", mime="application/pdf"))
        bodies = {"1": (json.dumps({"HoTen": "Nguyễn Văn Thật", "SoGiayTo": "024090000123"}), False),
                  "2": ("body{color:red}", False), "3": ("body{color:red}", False),
                  "4": ("{}", False), "5": ("<html>login</html>", False),
                  "6": (base64.b64encode(b"%PDF-\xff\xfe").decode(), True)}
        ws = FakeWS(events, bodies)
        gs = ghi_mau.Session(_ds(), s, [1], root=self.tmp, stamp="t")
        rec = gs.recorder(1, connect=lambda: ws)
        self.assertTrue(self._wait(lambda: rec.counts["mang"] == 1 and rec.counts["tainguyen"] == 1))
        rec.close()
        self.assertTrue(ws.closed)
        d = os.path.join(self.tmp, "t", "L1")
        rows = [json.loads(x) for x in _read(os.path.join(d, "chi_muc.jsonl")).splitlines()]
        self.assertEqual(sorted(r["loai"] for r in rows), ["mang", "tainguyen"])
        net = next(r for r in rows if r["loai"] == "mang")
        body = _read(os.path.join(d, net["tep"]))
        self.assertNotIn("Thật", body)
        self.assertNotIn("024090000123", body)
        self.assertNotIn("024090000123", net["url"])
        got = [m["params"]["requestId"] for m in ws.sent if m["method"] == "Network.getResponseBody"]
        self.assertNotIn("4", got)                         # SSO / login không đọc
        self.assertNotIn("5", got)
        self.assertTrue(os.path.isfile(os.path.join(self.tmp, "t", "DOC_TRUOC.txt")))
        self.assertIn("1 phản hồi", gs.summary())

    def test_snapshot_dedup_and_quota(self):
        s = _settings()
        gs = ghi_mau.Session(_ds(), s, [1, 2], root=self.tmp, stamp="t")
        self.assertIsNone(gs.recorder(2))                  # chế độ «mot» chỉ ghi luồng đầu
        rec = gs.recorder(1, connect=lambda: (_ for _ in ()).throw(OSError("no ws")))
        self.assertFalse(rec.listening)                    # không nghe mạng được vẫn chụp trang
        drv = FakeDriver("<html><body><td>NGUYỄN VĂN THẬT</td></body></html>")
        self.assertTrue(rec.snapshot(drv, "HT_openTask", "ok"))
        self.assertFalse(rec.snapshot(drv, "HT_openTask", "ok"))   # trùng nội dung
        drv.html += "<i>2</i>"
        self.assertTrue(rec.snapshot(drv, "HT_openTask", "ok"))
        drv.url = "https://sso.mplis.gov.vn/login"
        self.assertFalse(rec.snapshot(drv, "HT_x", "ok"))         # khác máy chủ
        files = os.listdir(os.path.join(self.tmp, "t", "L1", "trang"))
        self.assertEqual(len(files), 2)
        html = _read(os.path.join(self.tmp, "t", "L1", "trang", files[0]))
        self.assertNotIn("THẬT", html)
        rec.close()

    def test_tatca_mode_lanes(self):
        gs = ghi_mau.Session(None, _settings("tatca"), [3, 5, 7], root=self.tmp, stamp="t")
        self.assertEqual(gs.lanes, {3, 5, 7})
        gs2 = ghi_mau.Session(None, _settings("tatca"), [3], root=self.tmp, stamp="t")
        self.assertNotEqual(gs.dir, gs2.dir)               # cùng giây → thư mục khác


class TestEngineHook(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.mkdtemp(prefix="vbdlis_ghie_")
        self._old = os.environ.get("VBDLIS_AUTO_HOME")
        os.environ["VBDLIS_AUTO_HOME"] = self.tmp

    def tearDown(self):
        if self._old is None:
            os.environ.pop("VBDLIS_AUTO_HOME", None)
        else:
            os.environ["VBDLIS_AUTO_HOME"] = self._old
        shutil.rmtree(self.tmp, ignore_errors=True)

    def _run(self, s, boom=False):
        drv = FakeDriver("<html><body>ok</body></html>")

        class R(RealRunner):
            def __init__(self, n, settings, run_seed=0):
                self.n, self.s, self.ghi = n, settings, None
                self.sess = mock.Mock(driver=drv)

            def open(self):
                return "tk"

            def close(self):
                pass

        def run_tb(eng, n, runner, h):
            if boom and runner.ghi is not None:
                runner.ghi.snapshot = mock.Mock(side_effect=RuntimeError("boom"))
            self.data = runner._js("HT_openTask")
            return "ok"

        ev = queue.Queue()
        store = StateStore(os.path.join(self.tmp, "f.xlsx"))
        with mock.patch.object(Engine, "_run_tb", run_tb), \
                mock.patch("vbdlis_auto.ghi_mau.Recorder._open_ws", side_effect=OSError("no chrome")):
            eng = Engine(_ds(), s, ev, store, runner_cls=R)
            eng.start()
            for t in eng.threads:
                t.join(10)
        logs = []
        while not ev.empty():
            e = ev.get()
            if e[0] == "log":
                logs.append(e[2])
        return eng, logs

    def test_recorder_attached_and_page_captured(self):
        s = _settings()
        s.stage_a, s.stage_b, s.stage_c, s.dry_run = True, False, False, True
        eng, logs = self._run(s)
        self.assertEqual(self.data, {"step": "HT_openTask"})
        self.assertIsNotNone(eng.ghi)
        self.assertTrue(any(x.startswith("Ghi mẫu: 1 trang") for x in logs), logs)
        self.assertTrue(os.path.isdir(os.path.join(self.tmp, "ghi-mau")))

    def test_recorder_failure_does_not_break_step(self):
        s = _settings()
        eng, logs = self._run(s, boom=True)
        self.assertEqual(self.data, {"step": "HT_openTask"})

    def test_off_by_default(self):
        s = _settings("tat")
        eng, logs = self._run(s)
        self.assertIsNone(eng.ghi)
        self.assertFalse(os.path.isdir(os.path.join(self.tmp, "ghi-mau")))

    def test_settings_validation(self):
        with open(config.settings_path(), "w", encoding="utf-8") as f:
            json.dump({"ghi_mau": "lung tung", "ghi_mau_moi_loai": "x", "ghi_mau_captcha": 9999}, f)
        s = config.load_settings()
        self.assertEqual(s.ghi_mau, "tat")
        self.assertEqual(s.ghi_mau_moi_loai, 3)
        self.assertEqual(s.ghi_mau_captcha, 500)


class TestPhatLai(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.mkdtemp(prefix="vbdlis_pl_")
        d = os.path.join(self.tmp, "L1")
        for sub in ("trang", "mang", "tainguyen"):
            os.makedirs(os.path.join(d, sub))

        def put(rel, data):
            with open(os.path.join(d, rel), "wb") as f:
                f.write(data.encode())
        put("trang/1.html", f"<html><link href='{HOST}/Content/site.css'><a href='//bgi.mplis.gov.vn/x'>x</a></html>")
        put("mang/1.txt", json.dumps({"url": f"{HOST}/a"}).replace("/", "\\/"))
        put("tainguyen/c.css", "body{}")
        rows = [
            {"loai": "trang", "tep": "trang/1.html", "buoc": "HT_openTask", "ket_qua": "ok",
             "url": f"{BASE}/XuLyCongViec/Index?id=1", "luong": 1},
            {"loai": "mang", "tep": "mang/1.txt", "method": "POST", "url": f"{BASE}/api/HoSo/12?a=1",
             "mime": "application/json", "status": 200},
            {"loai": "tainguyen", "tep": "tainguyen/c.css", "url": f"{HOST}/Content/site.css", "mime": "text/css"},
            {"loai": "mang", "tep": "../../../../etc/passwd", "method": "GET", "url": f"{BASE}/evil"},
        ]
        with open(os.path.join(d, "chi_muc.jsonl"), "w", encoding="utf-8") as f:
            f.write("\n".join(json.dumps(r) for r in rows) + "\nnot json\n")
        self.srv = phat_lai_mau.serve(self.tmp, 0)
        self.port = self.srv.server_address[1]
        threading.Thread(target=self.srv.serve_forever, daemon=True).start()

    def tearDown(self):
        self.srv.shutdown()
        self.srv.server_close()
        shutil.rmtree(self.tmp, ignore_errors=True)

    def get(self, path, method="GET", data=None):
        req = urllib.request.Request(f"http://127.0.0.1:{self.port}{path}", method=method, data=data)
        try:
            with urllib.request.urlopen(req, timeout=5) as r:
                return r.status, r.read().decode("utf-8")
        except urllib.error.HTTPError as e:
            return e.code, e.read().decode("utf-8")

    def test_index_page_and_assets(self):
        self.assertEqual(self.srv.server_address[0], "127.0.0.1")
        code, body = self.get("/")
        self.assertEqual(code, 200)
        self.assertIn("HT_openTask", body)
        self.assertIn("__mau=0", body)
        code, page = self.get("/vbdlis/XuLyCongViec/Index?id=1&__mau=0")
        self.assertEqual(code, 200)
        self.assertNotIn("bgi.mplis.gov.vn", page)
        self.assertIn("href='/Content/site.css'", page)
        self.assertEqual(self.get("/Content/site.css"), (200, "body{}"))
        code, page = self.get("/vbdlis/XuLyCongViec/Index?id=1")      # theo đường dẫn → ảnh trang
        self.assertEqual(code, 200)

    def test_ajax_lookup_fallbacks_and_misses(self):
        code, body = self.get("/vbdlis/api/HoSo/12?a=1", "POST", b"x=1")
        self.assertEqual(code, 200)
        self.assertNotIn("bgi.mplis.gov.vn", body)
        self.assertEqual(self.get("/vbdlis/api/HoSo/99?b=2", "POST", b"")[0], 200)   # cùng loại
        self.assertEqual(self.get("/vbdlis/api/HoSo/12", "GET")[0], 404)
        self.assertEqual(self.get("/vbdlis/evil")[0], 404)             # tệp ngoài thư mục không phục vụ
        thieu = _read(os.path.join(self.tmp, "thieu.txt"))
        self.assertIn("GET /vbdlis/api/HoSo/12", thieu)

    def test_bad_inputs_do_not_break_server(self):
        self.assertEqual(self.get("/vbdlis/XuLyCongViec/Index?id=1&__mau=-1")[0], 404)
        import http.client
        c = http.client.HTTPConnection("127.0.0.1", self.port, timeout=5)
        c.putrequest("POST", "/vbdlis/api/HoSo/12?a=1")
        c.putheader("Content-Length", "abc")
        c.endheaders()
        self.assertEqual(c.getresponse().status, 200)
        c.close()


def _png(w=320, h=160, tag=b""):
    import struct
    return (b"\x89PNG\r\n\x1a\n" + struct.pack(">I", 13) + b"IHDR" + struct.pack(">II", w, h)
            + b"\x08\x02\x00\x00\x00" + tag)


class TestCaptcha(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.mkdtemp(prefix="vbdlis_cap_")

    def tearDown(self):
        shutil.rmtree(self.tmp, ignore_errors=True)

    def _rec(self, limit=2, events=(), bodies=None):
        s = _settings()
        s.ghi_mau_captcha = limit
        gs = ghi_mau.Session(None, s, [1], root=self.tmp, stamp="t")
        if events:
            ws = FakeWS(list(events), bodies or {})
            return gs, gs.recorder(1, connect=lambda: ws)
        return gs, gs.recorder(1, connect=lambda: (_ for _ in ()).throw(OSError("no ws")))

    def _rows(self):
        return [json.loads(x) for x in _read(os.path.join(self.tmp, "t", "L1", "chi_muc.jsonl")).splitlines()]

    def _wait(self, cond, t=3):
        end = time.time() + t
        while time.time() < end and not cond():
            time.sleep(0.02)
        return cond()

    def test_samples_saved_with_label_limit_and_dedup(self):
        gs, rec = self._rec(limit=2)
        rec.set_step("A_luuKho")
        self.assertTrue(rec.captcha(_png(tag=b"1"), {"ket_qua": "ok", "khoang_cach": 123.456, "rong_anh": 320,
                                                     "rong_css": 300.0, "lan": 1, "khac": "bo"}))
        self.assertFalse(rec.captcha(_png(tag=b"1"), {"ket_qua": "lech"}))      # trùng ảnh
        self.assertTrue(rec.captcha(_png(tag=b"2"), {"ket_qua": "../lech"}))
        self.assertFalse(rec.captcha(_png(tag=b"3"), {"ket_qua": "ok"}))        # hết hạn mức 2
        self.assertFalse(rec.captcha(b"", {"ket_qua": "ok"}))
        rows = self._rows()
        self.assertEqual(len(rows), 2)
        r = rows[0]
        self.assertEqual((r["loai"], r["ket_qua"], r["buoc"], r["khoang_cach"], r["rong_css"]),
                         ("captcha", "ok", "A_luuKho", 123.5, 300.0))
        self.assertNotIn("khac", r)
        self.assertTrue(os.path.isfile(os.path.join(self.tmp, "t", "L1", r["tep"])))
        self.assertTrue(rows[1]["tep"].startswith("captcha/") and ".." not in rows[1]["tep"])
        self.assertIn("2 CAPTCHA", gs.summary())
        rec.close()

    def test_zero_limit_disables(self):
        _gs, rec = self._rec(limit=0)
        self.assertFalse(rec.captcha(_png(), {"ket_qua": "ok"}))
        rec.close()

    def test_captcha_images_on_network_share_one_limit(self):
        ev, bodies = [], {}
        for i in range(4):
            ev += _req(str(i), f"{HOST}/vbdlis/Captcha/Image?t={i}", "Image", mime="image/png")
            bodies[str(i)] = (base64.b64encode(_png(tag=bytes([i]))).decode(), True)
        _gs, rec = self._rec(limit=2, events=ev, bodies=bodies)
        self.assertTrue(self._wait(lambda: rec.counts["tainguyen"] >= 2))
        time.sleep(0.3)
        rec.close()
        self.assertEqual(rec.counts["tainguyen"], 2)

    def _runner(self, rec, solve):
        r = RealRunner.__new__(RealRunner)
        r.n, r.s, r.ghi = 1, _settings(), rec
        sess = mock.Mock(driver=FakeDriver("<html><body><div id='vbd-ajax-recaptcha'></div></body></html>"))
        sess.on_captcha = None
        sess.solve_captcha = lambda: solve(sess)
        sess.captcha_png = lambda: _png(tag=b"tay")
        r.sess = sess
        return r

    def test_runner_hook_records_ai_attempts_and_restores(self):
        _gs, rec = self._rec(limit=5)

        def solve(sess):
            sess.on_captcha(_png(tag=b"a"), {"ket_qua": "lech", "khoang_cach": 50.0, "lan": 1})
            sess.on_captcha(_png(tag=b"b"), {"ket_qua": "ok", "khoang_cach": 81.0, "lan": 2})
            return True
        r = self._runner(rec, solve)
        self.assertTrue(r.try_solve_captcha())
        self.assertIsNone(r.sess.on_captcha)
        kinds = [(x["loai"], x.get("ket_qua")) for x in self._rows()]
        self.assertIn(("trang", "hien"), kinds)
        self.assertIn(("captcha", "lech"), kinds)
        self.assertIn(("captcha", "ok"), kinds)
        rec.close()

    def test_runner_hook_keeps_image_when_ai_missing_and_never_breaks(self):
        _gs, rec = self._rec(limit=5)
        self.assertFalse(self._runner(rec, lambda sess: False).try_solve_captcha())
        self.assertIn(("captcha", "chua-giai"), [(x["loai"], x.get("ket_qua")) for x in self._rows()])
        rec.captcha = mock.Mock(side_effect=RuntimeError("disk"))
        self.assertTrue(self._runner(rec, lambda sess: True).try_solve_captcha())   # ghi lỗi vẫn trả đúng
        self.assertGreaterEqual(rec.errors, 1)
        rec.close()

    def test_chrome_solve_captcha_reports_each_attempt(self):
        from vbdlis_auto import chrome
        png = _png(320, 160)
        bg = mock.Mock(screenshot_as_png=png, size={"width": 320})
        drv = mock.Mock()
        drv.find_element.return_value = bg
        sess = chrome.Session(1, _settings())
        sess.driver = drv
        drv.current_url = sess.settings.base_url.rstrip("/") + "/Home/Index"
        got = []
        sess.on_captcha = lambda p, info: got.append((p, dict(info)))
        gone = iter([False, True])
        with mock.patch.multiple(chrome, ActionChains=mock.Mock(), By=mock.Mock(), WebDriverWait=mock.Mock(),
                                 EC=mock.Mock(), sider_solve=mock.Mock(), _SiderPredictor=None), \
                mock.patch.object(chrome, "_sider_distance", side_effect=[60.0, 75.0]), \
                mock.patch.object(chrome.Session, "_drag_slider"), \
                mock.patch.object(chrome.Session, "_captcha_gone", side_effect=lambda: next(gone)), \
                mock.patch.object(chrome.time, "sleep"):
            self.assertTrue(sess.solve_captcha())
        self.assertEqual([(i["ket_qua"], i["khoang_cach"], i["lan"]) for _p, i in got],
                         [("lech", 60.0, 1), ("ok", 75.0, 2)])
        self.assertEqual(got[0][0], png)
        drv.current_url = "https://sso.example/login"      # bị chuyển trang: không coi là đáp án
        self.assertEqual(sess._nhan_giai_xong(), "roi-trang")
        type(drv).current_url = mock.PropertyMock(side_effect=RuntimeError("chết"))
        self.assertEqual(sess._nhan_giai_xong(), "roi-trang")
        sess.on_captcha = mock.Mock(side_effect=RuntimeError("x"))
        sess._report_captcha(png, ket_qua="ok")      # callback lỗi không lan ra
        sess.on_captcha = None
        sess._report_captcha(png, ket_qua="ok")      # tắt ghi mẫu: không làm gì

    def test_replay_lists_serves_and_retests(self):
        _gs, rec = self._rec(limit=5)
        rec.captcha(_png(tag=b"1"), {"ket_qua": "ok", "khoang_cach": 100.0, "rong_anh": 320, "rong_css": 320})
        rec.captcha(_png(tag=b"2"), {"ket_qua": "lech", "khoang_cach": 40.0})
        rec.close()
        root = os.path.join(self.tmp, "t")
        out = []
        res = phat_lai_mau.thu_captcha(root, solve=lambda path: 103.0, out=out.append)
        self.assertEqual((res["tong"], res["co_dap_an"], res["trong_5px"], res["lech_tb"]), (2, 1, 1, 3.0))
        self.assertTrue(any("đáp án" in x for x in out))
        srv = phat_lai_mau.serve(root, 0)
        self.assertNotIn(("GET", "/", ""), srv.kho.exact)      # mẫu CAPTCHA không lẫn vào tra cứu yêu cầu
        port = srv.server_address[1]
        threading.Thread(target=srv.serve_forever, daemon=True).start()
        try:
            with urllib.request.urlopen(f"http://127.0.0.1:{port}/", timeout=5) as r:
                body = r.read().decode("utf-8")
            self.assertIn("/__captcha/0", body)
            self.assertIn("Mẫu CAPTCHA", body)
            with urllib.request.urlopen(f"http://127.0.0.1:{port}/__captcha/1", timeout=5) as r:
                self.assertEqual(r.headers["Content-Type"], "image/png")
                self.assertTrue(r.read().startswith(b"\x89PNG"))
            for bad in ("/__captcha/-1", "/__captcha/9", "/__captcha/x"):
                with self.assertRaises(urllib.error.HTTPError) as cm:
                    urllib.request.urlopen(f"http://127.0.0.1:{port}{bad}", timeout=5)
                self.assertEqual(cm.exception.code, 404)
        finally:
            srv.shutdown()
            srv.server_close()


if __name__ == "__main__":
    unittest.main()
