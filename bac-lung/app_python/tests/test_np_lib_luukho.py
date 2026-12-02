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

    def test_version_44(self):
        self.assertEqual(np_lib.VERSION, 44)
        self.assertIn("const VERSION = 44;", self.js)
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
