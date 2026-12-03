"""Chế độ Thật – giai đoạn C: thư viện JS cùng số phiên bản, Kết ISO không bấm lại khi đã tick."""
import unittest

from vbdlis_auto import config, np_lib
from vbdlis_auto.engine import RealRunner, StepError
from vbdlis_auto.models import HoSo


class _Runner(RealRunner):
    def __init__(self, ticked: bool):
        self.n, self.s = 1, config.Settings()
        self.ticked, self.calls, self.found = ticked, [], True

    def _js(self, step, args=None, timeout=300):
        self.calls.append(step)
        return {"found": self.found, "checked": self.ticked} if step == "QT_ticked" else {}


class RealStageCTest(unittest.TestCase):
    def test_js_cung_phien_ban(self):
        # khác số → app nạp lại thư viện trước MỖI bước (mất thông báo đã ghi trong trang)
        self.assertIn(f"const VERSION = {np_lib.VERSION};", np_lib.JS)
        self.assertIn("async QT_ticked(", np_lib.JS)

    def _ho_so(self):
        h = HoSo(tb="1", row=2)
        h.so_bien_nhan = "123"
        return h

    def test_ket_iso_da_tick_thi_precheck_bo_qua(self):
        r = _Runner(ticked=True)
        self.assertTrue(r.precheck(self._ho_so(), "C", "⚠ Kết ISO"))
        self.assertEqual(r.calls, ["QT_ticked"])

    def test_ket_iso_chua_tick_thi_bam(self):
        r = _Runner(ticked=False)
        h = self._ho_so()
        self.assertFalse(r.precheck(h, "C", "⚠ Kết ISO"))
        r.do(h, "C", "⚠ Kết ISO", 0)
        self.assertEqual(r.calls, ["QT_ticked", "HT_openTask", "HT_ketISO"])

    def test_khong_thay_tac_vu_ket_iso_la_loi_K(self):
        r = _Runner(ticked=False)
        r.found = False
        with self.assertRaises(StepError) as cm:
            r.precheck(self._ho_so(), "C", "⚠ Kết ISO")
        self.assertEqual(cm.exception.code[:2], "K-")

    def test_tac_vu_da_tick(self):
        # từ v44 (nghiệp vụ Việt Yên): app không tích trước khi mở → đã tích «Đã xử lý» = việc đã xong → bỏ qua
        # (Pháp lý, Lưu kho hồ sơ quét, Kết ISO). «Giấy tờ đính kèm» (không dùng từ v44 – giữ lại) vẫn mở xem.
        from vbdlis_auto.engine import QT_CODE_C, plan_steps
        h = self._ho_so()
        steps = [s for s, m in plan_steps(h, "C") if m and s in QT_CODE_C]
        self.assertEqual([QT_CODE_C[s] for s in steps],      # tên bước trong kế hoạch khớp bảng mã
                         ["CapNhatDuLieuPhapLy", "LuuKhoHoSoQuet", "KetISO"])
        for st in steps:
            code = QT_CODE_C[st]
            r = _Runner(ticked=True)
            self.assertTrue(r.precheck(h, "C", st), st)
            self.assertEqual(r._qt_was, {code: True})  # ô «Đã xử lý» lúc precheck (Lưu kho gửi JS để ghi log)
        r = _Runner(ticked=True)
        self.assertFalse(r.precheck(h, "C", "⚠ Giấy tờ đính kèm"))

    def test_buoc_khac_khong_kiem_truoc(self):
        r = _Runner(ticked=True)
        self.assertFalse(r.precheck(self._ho_so(), "C", "⚠ Thực thi → Trả kết quả"))
        self.assertFalse(r.precheck(self._ho_so(), "B", "⚠ Kết ISO"))
        self.assertEqual(r.calls, [])

    def test_tai_khoan_mac_dinh_de_trong(self):
        # repo công khai: không ghi sẵn tài khoản thật; người dùng điền ở tab Cài đặt
        s = config.Settings()
        self.assertEqual((s.tk_chuyen_vien, s.tk_lanh_dao), ("", ""))

    def test_chua_dien_tai_khoan_thi_khong_chuyen(self):
        r = _Runner(ticked=True)
        for user in ("", "   ", None):
            with self.assertRaises(StepError) as cm:
                r._chuyen(user, "Trả kết quả")
            self.assertEqual(cm.exception.code, "W-CHONNGUOI")
        self.assertNotIn("W_chuyenTiep", r.calls)
        r._chuyen("abcct123", "Trả kết quả")
        self.assertEqual(r.calls[-1], "W_chuyenTiep")


if __name__ == "__main__":
    unittest.main()
