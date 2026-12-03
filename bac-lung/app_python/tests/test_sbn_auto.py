"""Bước 5 tác vụ cho dữ liệu cũ không có Số biên nhận: app tự dò trong «Xử lý công việc» (chỉ đọc)."""
import os
import tempfile
import unittest

from tests.test_core import Scripted, load, run
from vbdlis_auto import tao_file_mau
from vbdlis_auto.engine import StepError
from vbdlis_auto.models import ST_CHAYTHU, ST_CHUYENLD
from vbdlis_auto.state import StateStore

ROWS = [
    {"soBN": "749812026000001", "text": "NGUYỄN VĂN GIẢ · Thửa 345 tờ 12 · Cập nhật dữ liệu pháp lý"},
    {"soBN": "749812026000003", "text": "LÊ VĂN THỬ · thôn Mẫu"},
    {"soBN": "749812026000004", "text": "Ông PHẠM VĂN NỘP · thôn A"},
    {"soBN": "749812026000005", "text": "Ông PHẠM VĂN NỘP · thôn B"},
]


class Doc(Scripted):
    rows, total, reads, steps = ROWS, len(ROWS), [], []

    def rows_xu_ly(self):
        Doc.reads.append(self.n)
        return list(Doc.rows), Doc.total

    def do(self, h, stage, step, attempt):
        Doc.steps.append((h.tb, h.so_bien_nhan, step))


class TestSbnAuto(unittest.TestCase):
    def setUp(self):
        good = tao_file_mau.write_samples(os.path.join(tempfile.mkdtemp(prefix="vbdlis_sbn_"), "mau"))[0]
        self.ds = load(good)
        self.store = StateStore(good)
        self.store.forget()
        for h in self.ds.hoso:          # đã làm 2 bước trên VBDLIS (Đánh dấu đã xong 2 bước)
            self.store.update(h.tb, done=ST_CHUYENLD, status=ST_CHUYENLD)
        Doc.rows, Doc.total, Doc.reads, Doc.steps = ROWS, len(ROWS), [], []

    def _run(self, cls=Doc, **kw):
        return run(self.ds, self.store, runner_cls=cls, stage_a=False, stage_b=False, stage_c=True,
                   dry_run=True, workers=1, **kw)

    def test_do_duoc_thi_chay_tiep_va_luu_so(self):
        res, ev = self._run()
        self.assertEqual(res["9101"].so_bien_nhan, "749812026000001")      # tên + thửa khớp đúng 1 dòng
        self.assertEqual(res["9103"].so_bien_nhan, "749812026000003")      # tên khớp đúng 1 dòng
        self.assertEqual(self.store.get("9101")["so_bien_nhan"], "749812026000001")
        self.assertEqual(res["9101"].status, ST_CHAYTHU)
        self.assertIn(("9101", "749812026000001", "Tìm hồ sơ thụ lý"), Doc.steps)
        self.assertEqual(Doc.reads, [1])                                    # đọc danh sách 1 lần / luồng

    def test_khong_chac_thi_bo_qua_khong_doan(self):
        res, ev = self._run()
        self.assertEqual(res["9104"].so_bien_nhan, "")                     # 2 dòng cùng tên, không có thửa
        self.assertEqual(res["9104"].status, ST_CHUYENLD)
        self.assertIn("W-SBN-THIEU", [i.code for i in res["9104"].issues])
        self.assertFalse(any(tb == "9104" for tb, _, _ in Doc.steps))

    def test_tb_da_co_so_khong_doc_lai(self):
        res, _ = self._run()
        self.assertEqual(res["9102"].so_bien_nhan, "KH 2959.07777.12.346")

    def test_danh_sach_doc_thieu_trang_thi_bo_qua(self):
        Doc.total = 500
        res, _ = self._run()
        self.assertTrue(all(res[tb].so_bien_nhan == "" for tb in ("9101", "9103", "9104")))
        self.assertFalse(any(tb != "9102" for tb, _, _ in Doc.steps))

    def test_mot_dong_khong_gan_cho_2_tb(self):
        Doc.rows = [{"soBN": "749812026000009", "text": "NGUYỄN VĂN GIẢ · LÊ VĂN THỬ"}]
        res, _ = self._run()
        got = [tb for tb in ("9101", "9103") if res[tb].so_bien_nhan]
        self.assertEqual(got, [])                                           # cùng 1 dòng → không TB nào tự nhận

    def test_runner_khong_doc_duoc_danh_sach_thi_bo_qua(self):
        res, _ = self._run(cls=Scripted)
        self.assertIn("W-SBN-THIEU", [i.code for i in res["9101"].issues])

    def test_loi_khi_doc_danh_sach_la_loi_luong(self):
        class Hong(Doc):
            def rows_xu_ly(self):
                raise StepError("K-TIMEOUT", "mở dc/Home/XuLyCongViec")

        res, _ = self._run(cls=Hong)
        self.assertEqual(res["9101"].so_bien_nhan, "")
        self.assertFalse(any(tb == "9101" for tb, _, _ in Doc.steps))


if __name__ == "__main__":
    unittest.main()
