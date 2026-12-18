"""np_lib v44 – Lưu kho theo luồng Việt Yên mới (HT_lkOpen / HT_lkFile / HT_lkSave): kiểm tĩnh JS nhúng.

Không mở trang thật; chỉ đọc chuỗi JS (và `node --check` nếu máy có node)."""
import os
import re
import shutil
import subprocess
import tempfile
import unittest
from pathlib import Path

os.environ.setdefault("VBDLIS_AUTO_HOME", tempfile.mkdtemp(prefix="vbdlis_np_luukho_"))

from vbdlis_auto import np_lib  # noqa: E402

NEW_STEPS = ("HT_lkOpen", "HT_lkFile", "HT_lkSave")


def _body(js, name):
    """Thân một bước trong STEPS: từ `async <name>(` tới bước kế tiếp."""
    k = js.index(f"async {name}(a, log) {{")
    return js[k:js.index("\n    async ", k + 20)]


class TestNpLibLuuKho(unittest.TestCase):
    js = np_lib.JS

    def test_version_45(self):
        self.assertEqual(np_lib.VERSION, 45)
        self.assertIn("const VERSION = 45;", self.js)
        self.assertEqual(self.js.count("const VERSION = "), 1)

    def test_ba_buoc_moi_co_va_buoc_cu_giu_lai(self):
        for s in NEW_STEPS:
            self.assertEqual(self.js.count(f"async {s}(a, log) {{"), 1, s)
        self.assertIn("async HT_luuKho(a, log) {", self.js)          # hàm cũ giữ nguyên (không dùng từ v44)

    def test_khong_nam_trong_readonly(self):
        m = re.search(r"const READONLY = new Set\(\[(.*?)\]\)", self.js)
        self.assertIsNotNone(m)
        for s in NEW_STEPS:
            self.assertNotIn(f"'{s}'", m.group(1))

    def test_rang_buoc_dau_nhay(self):
        src = Path(np_lib.__file__).read_text(encoding="utf-8")
        self.assertNotIn("'''", self.js)                              # JS nằm trong r'''…''' của Python
        self.assertEqual(src.count("'''"), 2)
        self.assertNotIn('"' * 3, src)

    def test_chuoi_then_chot(self):
        for s in ("btnAddHoSoQuet", "btnAddFileHoSoQuet", "btnLuuHoSoQuet", "btnCapNhatHoSoQuet",
                  "loaiHoSoQuet", "tenGiayTo", "moTa", "CHUA_LUU:", "CAPTCHA:", "tbDanhSachFile"):
            self.assertIn(s, self.js, s)

    def test_mot_ham_quyet_dong_da_tai(self):
        # MỘT hàm duy nhất quyết định «dòng đã có tập tin», bảng dòng dùng hàm đó
        self.assertEqual(len(re.findall(r"function lkUploaded\(", self.js)), 1)
        self.assertIn("uploaded: lkUploaded(tr)", self.js)
        self.assertIn("btn(ReviewFile|DeleteFile)", self.js)
        # nhận dòng theo cột «Tên giấy tờ»
        self.assertIn("g.col(/^ten giay to\\b/)", self.js)

    def test_loi_truoc_cap_nhat_la_chua_luu_captcha_giu_nguyen(self):
        i = self.js.index("async function lkFail(")
        f = self.js[i:i + 700]
        self.assertIn("if (/^CAPTCHA:/.test(msg)) return", f)              # captcha: không đóng cửa sổ
        self.assertIn("lkCloseKids(log)", f)
        self.assertIn("'CHUA_LUU: '", f)
        for s in ("HT_lkOpen", "HT_lkFile"):
            self.assertIn("catch (e) { throw await lkFail(e, log); }", _body(self.js, s), s)

    def test_lk_save_bam_cap_nhat_mot_lan(self):
        b = _body(self.js, "HT_lkSave")
        self.assertEqual(b.count("click(cap);"), 1)
        k = b.index("click(cap);")
        self.assertIn("return { captcha: true };", b[:k])                  # captcha hiện trước: không bấm
        self.assertIn("clicked = true;", b[k:k + 60])
        self.assertIn("if (clicked || hard) throw e;", b)                    # đã bấm: lỗi thường, không CHUA_LUU
        self.assertIn("CAPTCHA: sau khi bấm «Cập nhật»", b[k:])
        self.assertIn("late: true", b)                                       # gọi lại khi đã lưu (DESIGN §3.3 mục 6)
        self.assertIn("ensureTicks(['LuuKhoHoSoQuet'], log)", b)

    def test_lk_open_khong_them_ho_so_quet_thu_hai(self):
        b = _body(self.js, "HT_lkOpen")
        self.assertIn("app không thêm hồ sơ quét thứ hai", b)
        self.assertIn("resumed: true", b)
        self.assertIn("noParcel: true", b)
        self.assertIn("already: true", b)

    def test_run_hop_mo_san(self):
        self.assertIn("throw lkPreDlg(step, i, new Error(", self.js)
        self.assertEqual(self.js.count("if (!NODUP) { const d = await dupSoBN("), 2)

    # ---- v45: sau khi giải captcha tự kiểm trang đang ở đâu rồi làm tiếp
    def test_captcha_nhan_theo_phan_tu(self):
        self.assertIn("#vbd-ajax-recaptcha", self.js)                        # hộp captcha nhận theo phần tử, không theo chữ
        self.assertIn("const jcBtns = (j) => (jcCap(j) ? [] :", self.js)    # không trả nút của hộp captcha → không bấm
        i = self.js.index("function jcClick(")
        self.assertIn("CAPTCHA", self.js[i:i + 600])

    def test_run_kiem_captcha_truoc_moi_buoc(self):
        m = re.search(r"const READONLY = new Set\(\[(.*?)\]\)", self.js)
        self.assertIn("'CAP_after'", m.group(1))
        self.assertIn("const NODUP = step === 'SCR_detect' || step === 'CAP_after';", self.js)
        i = self.js.index("if (!READONLY.has(step)) {")
        pre = self.js[i:i + 1600]
        k = pre.index("if (capNow()) throw new Error('CHUA_LUU: CAPTCHA:")          # captcha đang hiện → chưa làm gì
        self.assertLess(k, pre.index("let j = openJc();"))
        self.assertIn("if (j && await jcOkClose(j, log)) j = openJc();", pre)    # hộp «… thành công» còn mở → đóng
        self.assertIn("'CHUA_LUU: ' : '') + 'CAPTCHA: ' + core", self.js)         # lỗi lúc captcha hiện → CAPTCHA

    def test_cap_after_chi_dong_hop_thanh_cong(self):
        b = _body(self.js, "CAP_after")
        self.assertIn("await jcOkClose(j, log)", b)
        self.assertIn("here: pageWhere()", b)
        self.assertNotIn("click(", b)                                         # không tự bấm gì ngoài jcOkClose
        i = self.js.index("async function jcOkClose(")
        f = self.js[i:i + 700]
        self.assertIn("i.cap", f)                                              # không bao giờ đóng hộp captcha
        self.assertIn("/thanh cong/.test(f)", f)
        self.assertIn("ERR_W.test(f)", f)
        self.assertIn("okNote(i)", f)

    def test_lk_save_goi_lai_khong_bam_lan_hai(self):
        b = _body(self.js, "HT_lkSave")
        k = b.index("click(cap);")
        self.assertIn("window.__vbdBlLkSaveAt = Date.now();", b[k - 80:k])
        self.assertIn("if (a.again && m && vis(m)) {", b[:k])
        self.assertIn("okAfterSave()", b[:k])
        self.assertIn("xac thuc|captcha", b[:k])                                # «Xác thực thành công» không tính
        self.assertIn("window.__vbdBlLkSaveAt = 0;", _body(self.js, "HT_lkOpen"))

    def test_thong_bao_truoc_khi_bam_khong_tinh_la_da_luu(self):
        # thông báo nổi còn sót từ trước lần bấm «Cập nhật» (vd. «Tải tập tin thành công») không phải bằng chứng đã lưu
        b = _body(self.js, "HT_lkSave")
        k = b.index("click(cap);")
        self.assertIn("window.__vbdBlLkPre = new Set(seen);", b[k - 300:k])
        self.assertIn("window.__vbdBlLkPre = null;", _body(self.js, "HT_lkOpen"))
        self.assertIn("!(pre && pre.has(t))", _body(self.js, "CAP_after"))

    @unittest.skipUnless(shutil.which("node"), "máy không có node")
    def test_ok_after_save_chi_tinh_bao_cap_nhat_sau_khi_bam(self):
        # chạy đúng dòng okAfterSave của HT_lkSave trên node, window giả
        fns = {n: re.search(rf"^  const {n} = .*;$", self.js, re.M).group(0).strip() for n in ("norm", "fold")}
        ok = re.search(r"const okAfterSave = .*;", _body(self.js, "HT_lkSave")).group(0)
        prog = "\n".join([
            "const window = {};", fns["norm"], fns["fold"], ok, "const out = [];",
            "window.__vbdBlLkSaveAt = 1000;",
            "window.__vbdBlOk = [{t: 1500, title: 'Thông báo', text: 'Tải tập tin thành công'},"
            " {t: 1600, title: 'Xác thực', text: 'Xác thực thành công'},"
            " {t: 900, title: '', text: 'Cập nhật thành công'}];",
            "out.push(okAfterSave());",                       # tải tập tin / captcha / trước khi bấm → chưa lưu
            "window.__vbdBlOk.push({t: 1700, title: 'Thông báo', text: 'Cập nhật thành công'});",
            "out.push(okAfterSave());",                       # «Cập nhật thành công» sau khi bấm → đã lưu
            "window.__vbdBlLkSaveAt = 0;",
            "out.push(okAfterSave());",                       # cửa sổ mới, chưa bấm lần nào
            "console.log(JSON.stringify(out));",
        ])
        d = tempfile.mkdtemp(prefix="vbdlis_np_ok_")
        p = os.path.join(d, "ok.js")
        try:
            with open(p, "w", encoding="utf-8") as fh:
                fh.write(prog)
            r = subprocess.run([shutil.which("node"), p], capture_output=True, text=True,
                               encoding="utf-8", errors="replace", timeout=60)
            self.assertEqual(r.returncode, 0, r.stderr)
            self.assertEqual(r.stdout.strip(), "[false,true,false]")
        finally:
            shutil.rmtree(d, ignore_errors=True)

    @unittest.skipUnless(shutil.which("node"), "máy không có node")
    def test_node_check(self):
        d = tempfile.mkdtemp(prefix="vbdlis_np_js_")
        p = os.path.join(d, "np_lib.js")
        try:
            with open(p, "w", encoding="utf-8") as fh:
                fh.write(self.js)
            r = subprocess.run([shutil.which("node"), "--check", p], capture_output=True, text=True,
                               encoding="utf-8", errors="replace", timeout=60)
            self.assertEqual(r.returncode, 0, r.stderr)
        finally:
            shutil.rmtree(d, ignore_errors=True)


if __name__ == "__main__":
    unittest.main()
