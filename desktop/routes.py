"""Các thao tác từ giao diện VBDLIS cục bộ."""
import os


def dispatch(self, backend, p, body):
    excel_io = backend.module.excel_io
    config = backend.module.config
    _native_dialog = backend.module._native_dialog
    if p == "/api/settings":
        self.json({"ok": True, "state": backend.update_settings(body)})
    elif p == "/api/data/load":
        self.json({"ok": True, "state": backend.load_file(body["path"])})
    elif p == "/api/data/reload":
        if not backend.ds:
            raise ValueError("Chưa nạp file")
        self.json({"ok": True, "state": backend.load_file(backend.ds.path)})
    elif p == "/api/data/set-dir":
        self.json({"ok": True, "state": backend.set_scan_dir(body.get("path", ""))})
    elif p == "/api/data/forget-state":
        if backend._running() or not backend.store or not backend.ds:
            raise ValueError("Không quên tiến độ được lúc này")
        backend.store.forget()
        self.json({"ok": True, "state": backend.load_file(backend.ds.path)})
    elif p == "/api/data/export":
        if not backend.ds or backend._running():
            raise ValueError("Không xuất được lúc này")
        out = excel_io.export(backend.ds)
        backend._last_exports.add(os.path.normpath(os.path.abspath(out)))
        backend.log_line("ok", f"Đã xuất {out}")
        self.json({"ok": True, "path": out})
    elif p == "/api/data/export-issues":
        if not backend.ds:
            raise ValueError("Chưa có dữ liệu")
        out = excel_io.export_issues(backend.ds)
        backend._last_exports.add(os.path.normpath(os.path.abspath(out)))
        backend.log_line("ok", f"Đã xuất danh sách lỗi: {out}")
        self.json({"ok": True, "path": out})
    elif p == "/api/run":
        self.json(backend.start_run(body.get("only"), body.get("confirm_real") is True,
                                    simple=body.get("simple") is True, preview=body.get("preview", "")))
    elif p == "/api/pause":
        self.json(backend.toggle_pause())
    elif p == "/api/stop":
        self.json(backend.stop_run())
    elif p == "/api/captcha/resume":
        self.json(backend.resume_captcha())
    elif p == "/api/tb/status":
        self.json({"ok": True, "state": backend.set_status(body.get("tbs", []), body.get("key", ""))})
    elif p == "/api/tb/kiemtay":
        self.json({"ok": True, "state": backend.resolve_kiemtay(body["tb"], body["action"])})
    elif p == "/api/editor/save":
        self.json({"ok": True, "state": backend.editor_save(body["rows"], body.get("src", []))})
    elif p == "/api/editor/delete-tb":
        self.json({"ok": True, "state": backend.editor_delete_tb(body["tb"])})
    elif p == "/api/sbn/scan":
        self.json(backend.sbn_scan(int(body.get("n", 1))))
    elif p == "/api/sbn/apply":
        self.json({"ok": True, "state": backend.sbn_apply(body.get("pick", {}), bool(body.get("to_file")))})
    elif p == "/api/run-here/detect":
        self.json(backend.run_here_detect(int(body.get("n", 1)), body.get("selected_tb", "")))
    elif p == "/api/run-here/start":
        self.json(backend.run_here_start(body["payload"]))
    elif p == "/api/chrome/open":
        backend.chrome_open([int(x) for x in body.get("ns", [])])
        self.json({"ok": True})
    elif p == "/api/chrome/close":
        backend.chrome_close([int(x) for x in body.get("ns", [])])
        self.json({"ok": True})
    elif p == "/api/chrome/check":
        backend.chrome_check([int(x) for x in body.get("ns", [])])
        self.json({"ok": True})
    elif p == "/api/chrome/visibility":
        backend.chrome_visibility([int(x) for x in body.get("ns", [])], bool(body.get("hide")))
        self.json({"ok": True})
    elif p == "/api/chrome/arrange":
        backend.chrome_arrange(body.get("how", "grid"), [int(x) for x in body.get("ns", [])])
        self.json({"ok": True})
    elif p == "/api/chrome/reset-profile":
        backend.chrome_reset_profile([int(x) for x in body.get("ns", [])])
        self.json({"ok": True})
    elif p == "/api/chrome/import-profile":
        backend.chrome_import_profile(body["src_dir"], int(body.get("n", 1)))
        self.json({"ok": True})
    elif p == "/api/chrome/autologin":
        backend.autologin([int(x) for x in body.get("ns", [])], body.get("user", ""), body.get("password", ""),
                          bool(body.get("remember", True)), bool(body.get("skip_ok", True)), body.get("code", ""))
        self.json({"ok": True})
    elif p == "/api/chrome/autologin-otp":
        cnt = backend.autologin_otp(body.get("code", ""), bool(body.get("remember", True)))
        self.json({"ok": True, "count": cnt})
    elif p == "/api/chrome/hud":
        with backend.lock:
            backend.settings.extra["hud"] = bool(body.get("enabled", True))
            backend.save_settings(backend.settings)
        self.json({"ok": True})
    elif p == "/api/wall/snap":
        shots = backend.wall_snap([int(x) for x in body.get("ns", [])], int(body.get("quality", 35)))
        self.json({"ok": True, "shots": shots})
    elif p == "/api/wall/peek":
        peeks = backend.wall_peek([int(x) for x in body.get("ns", [])])
        self.json({"ok": True, "peeks": peeks})
    elif p == "/api/open-path":
        backend.open_allowed_path(body.get("kind", ""), body.get("path", ""))
        self.json({"ok": True})
    elif p == "/api/dialog/open-excel":
        with backend._dlg_lock:
            fp = _native_dialog("open", title="Chọn file Excel dữ liệu",
                                filetypes=[("Excel / CSV", "*.xlsx *.xlsm *.csv"), ("Tất cả", "*.*")])
        self.json({"ok": True, "state": backend.load_file(fp) if fp else None})
    elif p == "/api/dialog/pick-dir":
        cur = backend.settings.scan_dir
        with backend._dlg_lock:
            dp = _native_dialog("dir", title="Chọn Thư mục PDF (chứa các thư mục TB)",
                                initialdir=cur if cur and os.path.isdir(cur) else None)
        self.json({"ok": True, "state": backend.set_scan_dir(dp) if dp else None})
    elif p == "/api/dialog/pick-profiles":
        cur = config.profiles_root(backend.settings)
        with backend._dlg_lock:
            dp = _native_dialog("dir", title="Chọn thư mục lưu phiên Chrome (profiles)",
                                initialdir=cur if os.path.isdir(cur) else None)
        st = backend.update_settings({"profiles_dir": dp}) if dp else None
        self.json({"ok": True, "state": st})
    elif p == "/api/dialog/pick-exe":
        with backend._dlg_lock:
            fp = _native_dialog("open", title="Chọn chương trình", filetypes=[("Chương trình", "*.exe")])
        self.json({"ok": True, "path": fp})
    elif p == "/api/dialog/make-sample":
        with backend._dlg_lock:
            dp = _native_dialog("dir", title="Lưu file mẫu (dữ liệu giả) vào thư mục")
        if dp:
            paths = backend.write_samples(dp)
            self.json({"ok": True, "created": paths, "state": backend.load_file(paths[0])})
        else:
            self.json({"ok": True, "created": []})
    elif p == "/api/dialog/new-data":
        with backend._dlg_lock:
            fp = _native_dialog("save", title="Tạo file dữ liệu mới", defaultextension=".xlsx",
                                initialfile="du-lieu-moi.xlsx",
                                filetypes=[("Excel", "*.xlsx"), ("CSV (UTF-8)", "*.csv")])
        if fp:
            excel_io.new_data_file(fp)
            self.json({"ok": True, "state": backend.load_file(fp)})
        else:
            self.json({"ok": True})
    elif p == "/api/dialog/import-data":
        if not backend.ds:
            raise ValueError("Chưa nạp file")
        with backend._dlg_lock:
            fp = _native_dialog("open", title="Chọn file CSV / Excel nạp thêm",
                                filetypes=[("CSV / Excel", "*.csv *.xlsx *.xlsm"), ("Tất cả", "*.*")])
        if fp:
            t = excel_io.read_table(backend.ds.path)
            plan = excel_io.prepare_import(t, fp)
            self.json({"ok": True, **plan})
        else:
            self.json({"ok": True, "rows": [], "tbs": []})
    else:
        self.json({"ok": False, "error": "Không tìm thấy API"})
