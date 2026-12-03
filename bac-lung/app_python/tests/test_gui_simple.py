"""Giao diện «một việc – một chỗ» (v44, DESIGN §5) – kiểm trên cửa sổ chính, chế độ Mô phỏng, dữ liệu giả.

- Mỗi cài đặt chỉ có ĐÚNG 1 ô nhập: số luồng / cách đăng nhập / thư mục phiên Chrome (tab «Luồng & đăng nhập»),
  Chạy thử / Ẩn Chrome (hộp «3. Chạy»), thư mục Thông báo (hộp «2. Dữ liệu»).
- 3 ô giai đoạn chỉ ở hộp «3. Chạy»: ô 1 / 2 người dùng chọn (lưu cài đặt), ô 3 bật ⇔ đã gán thư mục Thông báo.
- Không tích ô nào → nút ▶ Chạy bị khoá, có lý do.
- Tab «Cài đặt» có ô «Tự Kết ISO», không còn ô trùng; Notebook không còn tab Biên nhận / Chủ sử dụng / Thửa đất.
- Hộp «1. Cài đặt · Phiên đăng nhập» bên phải chỉ có trạng thái + 1 nút «Đăng nhập…».
- Thanh 4 bước tô màu theo trạng thái thật; cột «Vấn đề / Lỗi» nói mã lỗi bằng lời (catalog.describe).

Không mở Chrome, không mở trang thật, không đăng nhập. Chạy: python -m unittest tests.test_gui_simple -v
"""
import os
import shutil
import tempfile
import tkinter as tk
import unittest
from unittest import mock

HOME = tempfile.mkdtemp(prefix="vbdlis_gui_simple_")
os.environ["VBDLIS_AUTO_HOME"] = HOME

from vbdlis_auto import catalog, config, tao_file_mau, ui  # noqa: E402

SAMPLES = os.path.join(HOME, "mau_gui_simple")
GOOD, _BAD = tao_file_mau.write_samples(SAMPLES)

# lớp widget người dùng gõ / chọn được (ttk.Checkbutton kiểu «Dim.TCheckbutton» vẫn có lớp TCheckbutton)
INPUT_CLASSES = {"TEntry", "TSpinbox", "TCombobox", "TCheckbutton", "TRadiobutton", "TScale",
                 "Entry", "Spinbox", "Checkbutton", "Radiobutton", "Scale"}
BUTTON_CLASSES = {"TButton", "Button", "TMenubutton", "Menubutton"}


def tearDownModule():
    shutil.rmtree(HOME, ignore_errors=True)


def _walk(w):
    """Mọi widget con cháu của w trong cùng cửa sổ (không đi vào Toplevel con: Đăng nhập, Chi tiết TB…)."""
    for c in w.winfo_children():
        if isinstance(c, tk.Toplevel):
            continue
        yield c
        yield from _walk(c)


def _inputs(root, var):
    """Các ô nhập (Entry / Spinbox / Combobox / Checkbutton / Radiobutton …) gắn với biến var."""
    name = str(var)
    out = []
    for w in _walk(root):
        if w.winfo_class() not in INPUT_CLASSES:
            continue
        for opt in ("textvariable", "variable"):
            try:
                v = w.cget(opt)
            except tk.TclError:
                continue
            if v and str(v) == name:
                out.append(w)
                break
    return out


def _inside(w, parent) -> bool:
    return str(w).startswith(str(parent) + ".")


def _texts(root, classes):
    out = []
    for w in _walk(root):
        if w.winfo_class() in classes:
            try:
                out.append(str(w.cget("text")))
            except tk.TclError:
                pass
    return out


class TestGiaoDienMotViecMotCho(unittest.TestCase):
    def setUp(self):
        # VBDLIS_AUTO_HOME có thể đã bị module test khác (nạp sau) đặt đè → đặt lại cho riêng test này, trả lại sau
        self._old_home = os.environ.get("VBDLIS_AUTO_HOME")
        os.environ["VBDLIS_AUTO_HOME"] = HOME
        p = config.settings_path()
        if os.path.exists(p):
            os.remove(p)
        # không để hộp thoại nào chặn test (không có người bấm)
        self._patches = [mock.patch.object(ui.messagebox, n, return_value=False)
                         for n in ("showinfo", "showwarning", "showerror", "askyesno", "askokcancel")]
        self._patches.append(mock.patch.object(ui.filedialog, "askdirectory", return_value=""))
        for pt in self._patches:
            pt.start()
        self.app = ui.App()
        self.app.withdraw()
        self.app.update_idletasks()

    def tearDown(self):
        try:
            for a in self.app.tk.splitlist(self.app.tk.call("after", "info")):
                self.app.tk.call("after", "cancel", a)    # huỷ hẹn giờ còn treo → khỏi in «invalid command name …»
            self.app.destroy()
        except Exception:
            pass
        for pt in reversed(self._patches):
            pt.stop()
        if self._old_home is None:
            os.environ.pop("VBDLIS_AUTO_HOME", None)
        else:
            os.environ["VBDLIS_AUTO_HOME"] = self._old_home

    # ---------------------------------------------------------------- 1 cài đặt = 1 ô nhập
    def test_moi_cai_dat_dung_mot_o_nhap(self):
        app = self.app
        cases = (("workers", app.v_workers, app.tab_workers),
                 ("profiles_dir", app.v_profiles_show, app.tab_workers),
                 ("dry_run", app.side_bv["dry_run"], app.box_run),
                 ("hide_chrome", app.side_bv["hide_chrome"], app.box_run),
                 ("scan_dir", app.v_dir, app.box_data))
        for name, var, home in cases:
            with self.subTest(name):
                ws = _inputs(app, var)
                self.assertEqual(len(ws), 1, f"{name}: {[str(w) for w in ws]}")
                self.assertTrue(_inside(ws[0], home), f"{name} nằm sai chỗ: {ws[0]}")
        # cách đăng nhập: đúng 1 cặp nút chọn Thủ công / Tự động, cùng 1 chỗ (tab «Luồng & đăng nhập»)
        radios = _inputs(app, app.v_login_mode)
        self.assertEqual(sorted(str(w.cget("value")) for w in radios), ["auto", "manual"])
        self.assertEqual(len({str(w.master) for w in radios}), 1)
        self.assertTrue(all(_inside(w, app.tab_workers) for w in radios))
        # theo chữ: không còn ô «Chạy thử» / «Ẩn Chrome» thứ hai gắn biến khác
        cbs = _texts(app, {"TCheckbutton", "Checkbutton"})
        for t in ("Chạy thử", "Ẩn Chrome"):
            self.assertEqual(cbs.count(t), 1, t)

    def test_tab_cai_dat_khong_lap_va_co_tu_ket_iso(self):
        app = self.app
        sp = app.settings_panel
        keys = set(sp.sv) | set(sp.iv) | set(sp.bv)
        for k in ("workers", "login_mode", "profiles_dir", "dry_run", "hide_chrome", "scan_dir",
                  "stage_a", "stage_b", "stage_c", "ten_giay_to_tn", "loai_hsq_giay_to"):
            self.assertNotIn(k, keys)
        self.assertEqual(sp.cb_ket_iso.winfo_class(), "TCheckbutton")
        self.assertEqual(str(sp.cb_ket_iso.cget("variable")), str(sp.bv["tu_ket_iso"]))
        self.assertIn("Kết ISO", str(sp.cb_ket_iso.cget("text")))
        self.assertTrue(_inside(sp.cb_ket_iso, app.tab_settings))
        self.assertEqual(bool(sp.bv["tu_ket_iso"].get()), bool(app.settings.tu_ket_iso))
        self.assertEqual(len(_inputs(app, sp.bv["tu_ket_iso"])), 1)
        # 2 giá trị bỏ khỏi giao diện vẫn còn trong cài đặt (engine còn đọc)
        self.assertTrue(hasattr(app.settings, "ten_giay_to_tn"))
        self.assertTrue(hasattr(app.settings, "loai_hsq_giay_to"))

    # ---------------------------------------------------------------- 3 ô giai đoạn ở hộp «3. Chạy»
    def test_o_giai_doan_chi_o_hop_chay(self):
        app = self.app
        for name, var in (("stage_a", app.v_stage_a), ("stage_b", app.v_stage_b), ("stage_c", app.v_stage_c)):
            with self.subTest(name):
                ws = _inputs(app, var)
                self.assertEqual(len(ws), 1, f"{name}: {[str(w) for w in ws]}")
                self.assertTrue(_inside(ws[0], app.box_run))
        cbs = _texts(app, {"TCheckbutton", "Checkbutton"})
        for t in ("1. Tiếp nhận", "2. Nhập đơn", "3. Hoàn tất & trả hồ sơ"):
            self.assertEqual(cbs.count(t), 1, t)
        # mặc định: ô 1 + 2 bật, ô 3 tắt (chưa gán thư mục Thông báo)
        self.assertTrue(app.v_stage_a.get())
        self.assertTrue(app.v_stage_b.get())
        self.assertFalse(app.v_stage_c.get())
        self.assertEqual(app._chosen_stages(), ["A", "B"])

    def test_bo_o_1_luu_cai_dat_va_khong_bi_bat_lai(self):
        app = self.app
        app.cb_stage_a.invoke()
        self.assertFalse(app.settings.stage_a)
        self.assertNotIn("A", app.settings.stages)
        self.assertIn("B", app.settings.stages)
        self.assertFalse(config.load_settings().stage_a)          # đã lưu settings.json
        app._auto_stages()                                         # không còn tự bật lại A / B
        self.assertNotIn("A", app.settings.stages)
        self.assertEqual(app._chosen_stages(), ["B"])
        app.cb_stage_a.invoke()
        self.assertTrue(app.settings.stage_a)
        self.assertIn("A", app.settings.stages)
        self.assertTrue(config.load_settings().stage_a)

    def test_o_3_theo_thu_muc_thong_bao(self):
        app = self.app
        scan = os.path.join(HOME, "scan_gui_simple")
        os.makedirs(os.path.join(scan, "TB 9101"), exist_ok=True)
        app.update_idletasks()
        # chưa gán thư mục: ô 3 mờ + có gợi ý
        self.assertFalse(app.v_stage_c.get())
        self.assertEqual(str(app.cb_stage_c.cget("style")), "Dim.TCheckbutton")
        self.assertTrue(str(app.l_stage_hint.cget("text")))
        # bấm ô 3 khi chưa có thư mục → mở hộp chọn thư mục; huỷ → ô 3 vẫn tắt
        with mock.patch.object(ui.filedialog, "askdirectory", return_value="") as ask:
            app.cb_stage_c.invoke()
        ask.assert_called_once()
        self.assertFalse(app.v_stage_c.get())
        self.assertNotIn("C", app._chosen_stages())
        # chọn thư mục → ô 3 tự bật, hết mờ
        with mock.patch.object(ui.filedialog, "askdirectory", return_value=scan):
            app.cb_stage_c.invoke()
        self.assertTrue(app.v_stage_c.get())
        self.assertEqual(os.path.normcase(os.path.normpath(app.settings.scan_dir)),
                         os.path.normcase(os.path.normpath(scan)))
        self.assertIn("C", app._chosen_stages())
        self.assertIn("C", app.settings.stages)
        self.assertEqual(str(app.cb_stage_c.cget("style")), "TCheckbutton")
        self.assertEqual(str(app.l_stage_hint.cget("text")), "")
        # bỏ tích ô 3 → bỏ gán thư mục
        app.cb_stage_c.invoke()
        self.assertEqual(app.settings.scan_dir, "")
        self.assertEqual(app.v_dir.get(), "")
        self.assertNotIn("C", app.settings.stages)
        self.assertEqual(config.load_settings().scan_dir, "")

    def test_khong_tich_giai_doan_nao_thi_khoa_nut_chay(self):
        app = self.app
        app.load_file(GOOD)
        app.cb_stage_a.invoke()
        app.cb_stage_b.invoke()
        app.update_idletasks()
        self.assertEqual(app._chosen_stages(), [])
        ok, why = app._can_run()
        self.assertFalse(ok)
        self.assertIn("giai đoạn", why)
        self.assertTrue(app.b_run.instate(["disabled"]))
        self.assertIn("giai đoạn", str(app.l_stage_hint.cget("text")))
        self.assertEqual(str(app.l_stage_hint.cget("foreground")), ui.RED)
        self.assertIn("Chưa tích giai đoạn", str(app.l_auto.cget("text")))
        self.assertEqual(app.steps_lbl["chay"].cget("fg"), ui.RED)
        # tích lại ô 2 → chạy được
        app.cb_stage_b.invoke()
        app.update_idletasks()
        self.assertTrue(app._can_run()[0])
        self.assertTrue(app.b_run.instate(["!disabled"]))

    def test_chua_gan_thu_muc_moi_cho_cung_bao_chon_thu_muc(self):
        """v44: Tiếp nhận không đính kèm file (như Việt Yên) → TB chưa có số biên nhận KHÔNG cần thư mục Thông báo:
        chưa gán thư mục vẫn chạy được, gợi ý chỉ nói thư mục «chỉ cần cho giai đoạn 3».
        Luật P11 cũ (cờ validator.KIEM_FILE_TIEP_NHAN): thanh bước, dải «Chờ bạn», lý do khoá nút Chạy và dòng kế
        hoạch hộp 3 cùng bảo «chọn thư mục ở hộp 2» – không bảo «sửa Excel» (Excel không sai)."""
        app = self.app
        p = os.path.join(SAMPLES, "mau_chua_so_bien_nhan.xlsx")
        tao_file_mau._write(p, [[r[0], ""] + r[2:] for r in tao_file_mau.GOOD])
        # mặc định: mọi TB chưa có số biên nhận (dữ liệu giả) vẫn chạy được, không đòi thư mục
        app.load_file(p)
        app.update_idletasks()
        self.assertEqual(app._n_can_thu_muc(), 0)
        self.assertFalse([h.tb for h in app.ds.hoso if h.blocked])
        self.assertTrue(app._can_run()[0])
        self.assertTrue(app.b_run.instate(["!disabled"]))
        self.assertNotIn(app._banner_key, ("skip", "why"))
        self.assertIn("chỉ cần cho giai đoạn 3", app.v_dir_hint.get())
        with mock.patch.object(ui.validator, "KIEM_FILE_TIEP_NHAN", True):
            # file mẫu: 3/4 TB chưa có số biên nhận → vẫn chạy được TB còn lại, nhưng việc nên làm tiếp là gán thư mục
            app.load_file(GOOD)
            app.update_idletasks()
            n11 = app._n_can_thu_muc()
            self.assertTrue(0 < n11 < len(app.ds.hoso), n11)
            self.assertTrue(app._can_run()[0])
            self.assertEqual(app.steps_lbl["du"].cget("fg"), ui.AMBER)
            self.assertEqual(app._stepper_cur, "du")
            self.assertIn("thư mục Thông báo", str(app.l_step_next.cget("text")))
            self.assertEqual(app._banner_key, "skip")
            self.assertIn("thư mục Thông báo", str(app.l_banner.cget("text")))
            self.assertNotIn("sửa Excel", str(app.l_banner.cget("text")))
            # mọi TB chưa có số biên nhận (dữ liệu giả) → khoá nút Chạy; lý do nói chọn thư mục
            app.load_file(p)
            app.update_idletasks()
            self.assertEqual(app._n_can_thu_muc(), len(app.ds.hoso))
            ok, why = app._can_run()
            self.assertFalse(ok)
            self.assertIn("thư mục Thông báo", why)
            self.assertNotIn("sửa file Excel", why)
            self.assertEqual(app._banner_key, "why")
            self.assertIn("thư mục Thông báo", str(app.l_banner.cget("text")))
            self.assertIn("thư mục Thông báo", str(app.l_auto.cget("text")))
            self.assertEqual(app.steps_lbl["du"].cget("fg"), ui.RED)
            self.assertEqual(app._stepper_cur, "du")

    # ---------------------------------------------------------------- tab, tiêu đề, hộp đăng nhập
    def test_tab_va_tieu_de(self):
        app = self.app
        tabs = [app.nb.tab(t, "text") for t in app.nb.tabs()]
        self.assertEqual(tabs, ["Tổng quan", "Luồng & đăng nhập", "Giấy tờ", "Cài đặt"])
        for t in ("Biên nhận", "Chủ sử dụng", "Thửa đất"):
            self.assertFalse([x for x in tabs if t in x], t)
        self.assertEqual(app.title(), "VBDLIS Tự Động – Bắc Lũng")

    def test_hop_dang_nhap_ben_phai_chi_trang_thai_va_1_nut(self):
        app = self.app
        btns = _texts(app.box_login, BUTTON_CLASSES)
        self.assertEqual(btns, ["Đăng nhập…"])
        self.assertFalse([w for w in _walk(app.box_login) if w.winfo_class() in INPUT_CLASSES])
        # cả khung bên phải: Mở Chrome / Kiểm phiên chỉ ở tab «Luồng & đăng nhập»
        side = _texts(app.side.inner, BUTTON_CLASSES) + _texts(app.side_fixed, BUTTON_CLASSES)
        for bad in ("Mở Chrome", "Kiểm phiên"):
            self.assertFalse([t for t in side if bad in t], bad)
        tab = _texts(app.tab_workers, BUTTON_CLASSES)
        self.assertTrue([t for t in tab if "Mở Chrome" in t])
        self.assertTrue([t for t in tab if "Kiểm phiên" in t])

    # ---------------------------------------------------------------- thanh 4 bước
    def test_thanh_4_buoc_to_mau_theo_trang_thai(self):
        app = self.app
        self.assertEqual(list(app.steps_lbl), ["cai", "du", "chay", "kq"])
        for k, base in ui.App.STEPPER:
            self.assertIn(base, str(app.steps_lbl[k].cget("text")))
        # mới mở (Mô phỏng, chưa có file): bước 1 xong, bước 2 là việc tiếp theo (in đậm)
        self.assertEqual(app.steps_lbl["cai"].cget("fg"), ui.GREEN)
        self.assertEqual(app.steps_lbl["du"].cget("fg"), ui.BLUE)
        self.assertIn("bold", str(app.steps_lbl["du"].cget("font")))
        self.assertNotIn("bold", str(app.steps_lbl["chay"].cget("font")))
        self.assertTrue(str(app.l_step_next.cget("text")).startswith("Tiếp theo"))
        before = [lb.cget("text") + lb.cget("fg") for lb in app.steps_lbl.values()]
        # nạp file → bước 2 hết là «việc tiếp theo»
        app.load_file(GOOD)
        app.update_idletasks()
        self.assertIn(app.steps_lbl["du"].cget("fg"), (ui.GREEN, ui.AMBER, ui.RED))
        self.assertNotEqual(before, [lb.cget("text") + lb.cget("fg") for lb in app.steps_lbl.values()])
        # bấm bước 3 → cuộn tới hộp «3. Chạy» (không lỗi), bước 1 → tab «Cài đặt» (Mô phỏng)
        app._goto_step("chay")
        app._goto_step("cai")
        self.assertEqual(app.nb.select(), str(app.tab_settings))

    def test_buoc_1_che_do_that_theo_phien_dang_nhap(self):
        """Chỉ tô thanh bước với phiên giả – không mở Chrome, không chạy."""
        app = self.app
        s = app.settings
        s.mode = "real"
        try:
            app.sessions.clear()
            app.sessions.update({1: ("ok", "<tk-chuyen-vien>"), 2: ("off", "")})
            app._paint_stepper()
            self.assertEqual(app.steps_lbl["cai"].cget("fg"), ui.AMBER)
            app.sessions[2] = ("ok", "<tk-chuyen-vien>")
            app._paint_stepper()
            self.assertEqual(app.steps_lbl["cai"].cget("fg"), ui.GREEN)
            app.sessions.clear()
            app._paint_stepper()
            self.assertEqual(app.steps_lbl["cai"].cget("fg"), ui.BLUE)
            self.assertIn("bold", str(app.steps_lbl["cai"].cget("font")))
            app._goto_step("cai")                   # chưa đăng nhập đủ → tab «Luồng & đăng nhập»
            self.assertEqual(app.nb.select(), str(app.tab_workers))
        finally:
            s.mode = "demo"
            app.sessions.clear()

    def test_delayed_wait_event_preserves_assigned_worker(self):
        app = self.app
        app.load_file(GOOD)
        h = app.ds.hoso[0]
        engine = ui.Engine(app.ds, app.settings, app.events, app.store)
        stop = "Dừng trước «⚠ Lưu hồ sơ»"
        engine._set(h, status=ui.ST_CHO, worker="")
        # The worker finishes while Tk is draining the earlier waiting notification.
        app.events.put(("call", lambda: engine._set(h, status=ui.ST_CHAYTHU, step=stop), ()))
        engine._set(h, status=ui.ST_DANG, worker="L17")
        app._pump()
        self.assertEqual(app.tv.set(h.tb, "Luồng"), "L17")
        self.assertEqual((h.worker, h.status, h.step), ("L17", ui.ST_CHAYTHU, stop))

        engine._set(h, status=ui.ST_CHO, step="", worker="")
        app._pump()
        self.assertEqual(app.tv.set(h.tb, "Luồng"), "—")

    # ---------------------------------------------------------------- §5.7 mã lỗi kèm câu ngắn
    def test_cot_van_de_noi_ma_loi_bang_loi(self):
        app = self.app
        app.load_file(GOOD)
        h = app.ds.hoso[0]
        code = "W-GTTT-TONTAI"
        self.assertIn(code, catalog.RUNTIME)
        old = list(h.errors)
        try:
            h.errors = [code]
            prob = app._row_values(h)[5]
            self.assertTrue(prob.startswith(catalog.describe(code)), prob)
        finally:
            h.errors = old

    # ---------------------------------------------------------------- bố cục: thanh bước + 4 hộp liền nhau
    def test_thanh_4_buoc_ngang_dau_cua_so_va_4_hop_lien_nhau(self):
        app = self.app
        app.update_idletasks()
        # thanh bước nằm ngang đầu cửa sổ – không chiếm chỗ khung bên phải, không nằm trong các ô kéo giãn
        for lb in list(app.steps_lbl.values()) + [app.l_step_next]:
            self.assertFalse(_inside(lb, app.side.inner), str(lb))
            self.assertFalse(_inside(lb, app.pw), str(lb))
        # khung bên phải: hộp 1 → 2 → 3 → 4 liền nhau, «Hồ sơ đang chọn» (theo dòng đang chọn) ở sau hộp 4
        order = app.side.inner.pack_slaves()
        idx = [order.index(b) for b in (app.box_login, app.box_data, app.box_run, app.box_result)]
        self.assertEqual(idx, list(range(idx[0], idx[0] + 4)))

        def title(w):
            try:
                return str(w.cget("text"))
            except tk.TclError:
                return ""
        self.assertGreater([title(w) for w in order].index("Hồ sơ đang chọn"), idx[3])

    def test_khung_phai_suot_chieu_cao_va_hang_loc_du_nut(self):
        """v44: khung bên phải (hộp 1–4 + «Điều khiển») chạy suốt chiều cao cửa sổ, cạnh cả 3 tầng – không nằm trong
        tầng trên hay các ô kéo giãn nên không bị cắt. Bảng dữ liệu: hàng 1 = ô tìm + «✎ Sửa dữ liệu» (+ «Chạy lại
        lỗi kỹ thuật» CHỈ khi có TB lỗi mã K-); hàng 2 = chip lọc riêng cả bề ngang (không bị ô tìm / nút chèn thành
        1 cột như ở 1366×768). Nhãn nút nói bằng lời, không còn «§»."""
        app = self.app
        app.update_idletasks()
        for w in (app.side, app.side_fixed):
            self.assertTrue(_inside(w, app._side_wrap), str(w))
            self.assertFalse(_inside(w, app.pw), str(w))
            self.assertFalse(_inside(w, app.top), str(w))
        self.assertFalse(_inside(app._side_wrap, app.pw))
        bar = app.b_edit.master
        lf = bar.master
        self.assertIs(app._chip_flow.master, lf)
        order = lf.pack_slaves()
        self.assertLess(order.index(bar), order.index(app._chip_flow))
        self.assertLess(order.index(app._chip_flow), order.index(app.grid_frame))
        self.assertIn("Sửa dữ liệu", str(app.b_edit.cget("text")))
        self.assertEqual(app.b_retry.winfo_manager(), "")       # chưa có TB lỗi kỹ thuật → không hiện nút
        app.load_file(GOOD)
        h = app.ds.hoso[0]
        h.status, h.errors = "✗ Lỗi", ["K-CHUAPORT – mô phỏng"]
        app._refresh()
        self.assertEqual(app.b_retry.winfo_manager(), "pack")
        self.assertIs(app.b_retry.master, bar)
        order = bar.pack_slaves()
        self.assertLess(order.index(app.b_retry), order.index(app.b_edit))   # hiện bên phải «✎ Sửa dữ liệu»
        self.assertEqual(str(app.b_retry.cget("text")), "» Chạy lại lỗi kỹ thuật (1)")
        h.status, h.errors = "", []
        app._refresh()
        self.assertEqual(app.b_retry.winfo_manager(), "")
        btns = _texts(app, BUTTON_CLASSES)
        for t in ("Tạo file mẫu…", "Xuất TB lỗi…"):
            self.assertIn(t, btns)
        self.assertFalse([t for t in btns if "§" in t], btns)

    def test_chip_loc_tu_xuong_dong(self):
        """Thiếu chỗ thì chip lọc xuống dòng (không chip nào bị cắt / che nút), đủ chỗ thì 1 hàng; chip «Đang lọc TB …»
        chỉ hiện khi đang lọc theo 1 TB."""
        app = self.app
        flow = app._chip_flow
        app.update_idletasks()
        shown = [w for w in flow._items if flow._on.get(str(w))]
        self.assertGreaterEqual(len(shown), 2)
        with mock.patch.object(flow, "winfo_width", return_value=160):
            flow.relayout()
            self.assertGreater(flow.rows(), 1)
            for w in flow._items:
                self.assertEqual(bool(w.place_info()), bool(flow._on.get(str(w))), str(w))
        with mock.patch.object(flow, "winfo_width", return_value=100000):
            flow.relayout()
            self.assertEqual(flow.rows(), 1)
        self.assertFalse(app.b_tbchip.place_info())
        app.load_file(GOOD)
        app.update_idletasks()
        tb = app.ds.hoso[0].tb
        app.selected_tb = tb
        app._paint_tbchip()
        self.assertTrue(app.b_tbchip.place_info())
        self.assertIn(str(tb), str(app.b_tbchip.cget("text")))
        app._clear_tb_filter()
        self.assertFalse(app.b_tbchip.place_info())

    def test_nhan_thu_muc_chi_cho_giai_doan_3(self):
        """v44: Tiếp nhận không đính kèm file (P11 tắt) → nhãn thư mục Thông báo chỉ nói giai đoạn 3."""
        text = str(self.app.l_dir_title.cget("text"))
        self.assertNotIn("Tiếp nhận", text)
        self.assertIn("giai đoạn 3", text)

    def test_dong_tiep_theo_dan_toi_dung_cho(self):
        """Khung bên phải thấp (cửa sổ nhỏ) → chọn file Excel xong, khung tự cuộn tới hộp của bước tiếp theo; bấm
        dòng «Tiếp theo: …» đầu cửa sổ cũng tới đó. Chọn file xong KHÔNG tự đổi tab."""
        app = self.app
        boxes = {"du": app.box_data, "chay": app.box_run, "kq": app.box_result}
        self.assertTrue(app.l_step_next.bind("<Button-1>"))
        self.assertEqual(str(app.l_step_next.cget("cursor")), "hand2")
        tab0 = app.nb.select()
        with mock.patch.object(ui.filedialog, "askopenfilename", return_value=GOOD), \
                mock.patch.object(app, "_scroll_side_to") as scroll:
            app._load()
        self.assertTrue(app.ds)
        self.assertIn(app._stepper_cur, boxes)
        scroll.assert_called_once()
        self.assertIs(scroll.call_args[0][0], boxes[app._stepper_cur])
        if app._n_can_thu_muc():               # TB chờ thư mục Thông báo → cuộn thẳng tới dòng chọn thư mục
            self.assertEqual(app._stepper_cur, "du")
            self.assertIs(scroll.call_args[0][1], app.l_dir_title)
        self.assertEqual(app.nb.select(), tab0)
        app._goto_step("du")                    # cuộn thật (không giả lập) – không lỗi
        # bỏ ô 1 → việc tiếp theo ở hộp «3. Chạy» → bấm dòng «Tiếp theo» cuộn tới hộp 3
        app.cb_stage_a.invoke()
        with mock.patch.object(app, "_scroll_side_to") as scroll:
            app._goto_next_step()
        self.assertEqual(app._stepper_cur, "chay")
        scroll.assert_called_once_with(app.box_run, None)
        # Thật, chưa đăng nhập (phiên giả, chỉ tô thanh bước): sau khi chọn file không tự đổi tab; bấm dòng
        # «Tiếp theo» → tab «Luồng & đăng nhập»
        s = app.settings
        s.mode = "real"
        try:
            app.sessions.clear()
            with mock.patch.object(app, "_scroll_side_to") as scroll:
                app._goto_next_step(side_only=True)
            self.assertEqual(app._stepper_cur, "cai")
            scroll.assert_not_called()
            self.assertEqual(app.nb.select(), tab0)
            app._goto_next_step()
            self.assertEqual(app.nb.select(), str(app.tab_workers))
        finally:
            s.mode = "demo"
            app.sessions.clear()

    # ---------------------------------------------------------------- thư mục Thông báo: luật file Bắc Lũng
    def test_thu_muc_thong_bao_dem_file_theo_luat_bac_lung(self):
        """Đủ file = Đơn đăng ký + Thông báo từng thửa (như parsing.chon_file khi chạy) – không còn đòi TBXN kiểu
        Việt Yên. Thư mục giả, file PDF rỗng."""
        app = self.app
        app.load_file(GOOD)
        scan = os.path.join(HOME, "scan_luat_bac_lung")
        miss = None
        for h in app.ds.hoso:
            d = os.path.join(scan, f"TB {h.tb}")
            os.makedirs(d, exist_ok=True)
            open(os.path.join(d, "DDK.pdf"), "wb").close()
            for t in h.thua:
                p = os.path.join(d, f"TBT {t.get('so_to')}_{t.get('so_thua')}.pdf")
                open(p, "wb").close()
                miss = miss or (h.tb, p)
        self.assertIsNotNone(miss, "file mẫu phải có ít nhất 1 thửa")
        n = len(app.ds.hoso)
        tv = app.t_gt["tv"]

        def rows():
            app._fill_gt()
            return [tuple(str(v) for v in tv.item(i, "values")) for i in tv.get_children()]

        self.assertTrue(app.set_scan_dir(scan, force=True, warn_invalid=False))
        app.update_idletasks()
        hint = app.v_dir_hint.get()
        self.assertIn(f"{n}/{n} TB đủ file", hint)
        self.assertNotIn("thiếu", hint)
        got = rows()
        self.assertFalse([r for r in got if r[2] == "(thiếu)"], got)
        self.assertTrue([r for r in got if r[1].startswith("Thông báo thửa")], got)
        # bỏ 1 file Thông báo thửa → đúng TB đó thiếu đúng 1 Thông báo thửa
        tb, path = miss
        os.remove(path)
        self.assertTrue(app.set_scan_dir(scan, force=True, warn_invalid=False))
        app.update_idletasks()
        hint = app.v_dir_hint.get()
        self.assertIn(f"{n - 1}/{n} TB đủ file", hint)
        self.assertIn("thiếu / sai", hint)
        thieu = [r for r in rows() if r[2] == "(thiếu)"]
        self.assertEqual(len(thieu), 1, thieu)
        self.assertEqual(thieu[0][0], str(tb))
        self.assertIn("Thông báo", thieu[0][1])


if __name__ == "__main__":
    unittest.main()
