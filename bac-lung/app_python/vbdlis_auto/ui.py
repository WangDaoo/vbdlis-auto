"""Giao diện tkinter – một cửa sổ, đi theo 4 bước cố định: 1 Cài đặt → 2 Dữ liệu → 3 Chạy → 4 Kết quả.

┌ Tệp  Chạy  Xem  Nâng cao ────────────────────────────────────────────────────────────────────────┐
│ 1. Cài đặt › 2. Dữ liệu › 3. Chạy › 4. Kết quả        Tiếp theo: …                               │
├──────────────────────────────────────────────────────────────────┬───────────────────────────────┤
│ [Tổng quan][Luồng & đăng nhập][Giấy tờ][Cài đặt]                 │ 1. Cài đặt · Phiên đăng nhập  │
│  ô đếm · bảng luồng · bảng lỗi kiểm tra dữ liệu                  │    trạng thái + «Đăng nhập…»  │
├ Bảng dữ liệu Excel ──────────────────────────────────────────────┤ 2. Dữ liệu: file Excel,       │
│ [Tìm…]       ✎ Sửa dữ liệu  » Chạy lại lỗi KT (khi có)  x/y dòng │    thư mục Thông báo          │
│ [Tất cả][Chưa chạy][Dở dang][✓ Xong][⏸ Hoãn]…  (hàng riêng)      │ 3. Chạy: giai đoạn 1/2/3,     │
│ □ │ Số TB │ Số biên nhận │ Trạng thái │ Bước │ Vấn đề / Lỗi │ …  │    Chạy thử, Ẩn Chrome        │
├ Thông báo lỗi ───────────────┬ Nhật ký hoạt động ────────────────┤ 4. Kết quả: Xuất, Ảnh lỗi     │
│ mã lỗi · TB · cách xử lý     │ giờ · luồng · việc đang làm       │ Hồ sơ đang chọn  ‹ TB ›       │
│                              │                                   │ Điều khiển: ▶ Chạy ‖ ■ (đáy)  │
├──────────────────────────────┴───────────────────────────────────┴───────────────────────────────┤
│ Tổng N TB · ✓ · ◐ · ⚠ · ✗ · Chờ                              Chế độ: Mô phỏng · Chạy thử         │
└──────────────────────────────────────────────────────────────────────────────────────────────────┘
Khung bên phải chạy suốt chiều cao cửa sổ (cạnh cả 3 tầng), «Điều khiển» luôn ở đáy khung – không bị cắt.
Một việc – một chỗ: Số luồng / Đăng nhập / Thư mục phiên Chrome chỉ ở tab «Luồng & đăng nhập»; Chạy thử / Ẩn Chrome
và 3 ô giai đoạn chỉ ở hộp «3. Chạy»; thư mục Thông báo chỉ ở hộp «2. Dữ liệu»; còn lại ở tab «Cài đặt».
Chọn một dòng → các tab phía trên chỉ hiện TB đó. Cột □ chọn dòng để «Chạy (n dòng đã chọn)».
Chuột phải dòng ⚠ Cần kiểm tra tay để mở khóa. Bấm đúp → ảnh chụp lỗi hoặc cửa sổ chi tiết TB.
Widget chỉ được đụng trên luồng chính; luồng chạy gửi sự kiện qua queue, đọc bằng after(150).
"""
from __future__ import annotations

import collections
import copy
import logging
import os
import queue
import re
import threading
import time
import tkinter as tk
from datetime import datetime
from tkinter import filedialog, messagebox, simpledialog, ttk

from . import catalog, cdp, chrome, config, excel_io, ghi_mau, sbn_match, scan_dir, validator
from . import parsing as P
from .engine import (DONE_LEVEL, QT_CODE_C, STAGE_LEVEL, STEP_THUCTHI_KQ, VARIANT_NAME, WIN_NAME, Engine, here_plan,
                     read_screen)
from .models import (BLOCK, FIX, ST_CHAYTHU, ST_CHO, ST_CHUA, ST_CHUYENLD, ST_DANG, ST_KIEMTAY,
                     ST_TIEPNHAN, ST_XONG, WARN, Dataset, HoSo)
from .state import StateStore

log = logging.getLogger("vbdlis")

# ---------------------------------------------------------------- màu & chữ
BG, CARD, LINE = "#dcdad5", "#ffffff", "#aba79e"
INK, MUTED = "#1a1a1a", "#555555"
HEAD = "#4a6984"
GREEN, AMBER, BLUE, GRAY, RED, ORANGE = "#15803d", "#b45309", "#1d4ed8", "#6b7280", "#b91c1c", "#c2410c"
SOFT = {GREEN: "#dcfce7", AMBER: "#fef3c7", BLUE: "#dbeafe", GRAY: "#f3f4f6", RED: "#fee2e2", ORANGE: "#ffedd5"}
F = "Segoe UI"
_K = 1.0   # hệ số phóng chữ của Windows (1.0 = 100 %), đặt khi tạo App


def px(n: float) -> int:
    """Đổi kích thước thiết kế ở 100 % sang pixel thật (cột bảng, độ rộng khung, ngắt dòng)."""
    return int(round(n * _K))

LEVEL_VI = {BLOCK: "⛔ Lỗi", FIX: "🔧 Tự sửa", WARN: "⚠ Cảnh báo"}
DKCG = ["Chưa đủ điều kiện cấp giấy", "Đủ điều kiện cấp giấy",
        "Không đủ điều kiện cấp giấy", "Không có nhu cầu cấp giấy"]
STEPS = ["Tiếp nhận", "Chuyển CV", "Nhập đơn", "Chuyển LĐ", "Pháp lý + Lưu kho", "Kết ISO + Trả KQ"]
FILE_KIND_LABEL = {"DDK": "Đơn đăng ký", "GT": "Giấy tờ", "TBT": "Thông báo thửa", "TBXN": "Thông báo xác nhận"}
DONE_STEPS = {ST_TIEPNHAN: 2, ST_CHUYENLD: 4, ST_XONG: 6}

# nhóm trạng thái → (nhãn ô đếm, màu)
BUCKETS = [("xong", "✓ Xong", GREEN), ("do", "◐ Dở dang", AMBER), ("dang", "▶ Đang chạy", BLUE),
           ("chua", "○ Chưa chạy", GRAY), ("loi", "⛔ Lỗi", RED), ("kiemtay", "⚠ Kiểm tay", ORANGE),
           ("hoan", "⏸ Tạm hoãn", GRAY)]
BUCKET_COLOR = {k: c for k, _, c in BUCKETS}
BUCKET_HINT = {
    "xong": "Đã Trả hồ sơ – xong hẳn",
    "do": "Đã nhập một phần (○ tiếp nhận / ◐ chuyển LĐ / ◇ chạy thử) – lượt sau làm tiếp",
    "dang": "Đang có luồng làm",
    "chua": "Chưa chạy hoặc đang chờ trong hàng đợi",
    "loi": "Dữ liệu sai/thiếu (bỏ qua, không nhập) hoặc lỗi lúc chạy",
    "kiemtay": "Đã bấm nút không hoàn tác được mà chưa thấy xác nhận – kiểm tra tay trên VBDLIS",
    "hoan": "Bạn đặt ⏸ Tạm hoãn – app không chạy tới khi đổi trạng thái",
}


# Tk trên Windows vẽ hỏng phần lớn ký hiệu/emoji khi phải mượn font khác (nhất là chữ đậm), còn font
# «Segoe UI Symbol» thì hỏng dấu tiếng Việt. Nên mọi chữ hiển thị đi qua G(): chỉ giữ ký hiệu có sẵn
# trong Segoe UI (bộ WGL4). Dữ liệu, file nhật ký và file kết quả vẫn giữ ký hiệu gốc.
GLYPH = {"✓": "√", "✔": "√", "✗": "×", "✖": "×", "✕": "×", "⛔": "×", "⚠": "▲", "◐": "●", "◇": "◊",
         "◆": "♦", "▶": "►", "◀": "◄", "⏸": "‖", "ℹ": "•", "🔧": "≈", "✎": "≈", "⬇": "↓", "☰": "≡",
         "↻": "»", "️": ""}
_DROP = re.compile("[\U0001F300-\U0001FAFF☀-⛿] ?")
_GT = str.maketrans(GLYPH)


def G(text):
    if not isinstance(text, str):
        return text
    return _DROP.sub("", text.translate(_GT))


def _install_glyph_fix():
    """Cho mọi option text/label/values của widget đi qua G() (gồm Treeview, Notebook, Menu)."""
    if getattr(tk.Misc, "_glyph_fixed", False):
        return

    def clean(cnf):
        for k in ("text", "label", "values"):
            if k in cnf:
                v = cnf[k]
                cnf[k] = [G(x) for x in v] if isinstance(v, (list, tuple)) else G(v)
        return cnf

    orig_opts, orig_fmt = tk.Misc._options, ttk._format_optdict

    def _options(self, cnf, kw=None):
        if isinstance(cnf, dict):
            cnf = clean(dict(cnf))
        if kw:
            kw = clean(dict(kw))
        return orig_opts(self, cnf, kw)

    def _format_optdict(optdict, script=False, ignore=None):
        return orig_fmt(clean(dict(optdict)), script, ignore)

    tk.Misc._options = _options
    ttk._format_optdict = _format_optdict
    tk.Misc._glyph_fixed = True


def _setup_logging() -> str:
    path = os.path.join(config.data_dir(), "logs", f"app_{datetime.now():%Y%m%d}.log")
    if not log.handlers:
        h = logging.FileHandler(path, encoding="utf-8")
        h.setFormatter(logging.Formatter("%(asctime)s %(levelname)s %(message)s"))
        log.addHandler(h)
        log.setLevel(logging.INFO)
    return path


# ---------------------------------------------------------------- phân loại TB (không đụng widget)

ACTIVE: set[str] = set()   # TB đang có luồng giữ (App cập nhật từ sự kiện «worker», chỉ trên luồng chính)


def bucket(h: HoSo) -> str:
    st = h.status or ST_CHUA
    if h.hoan and h.tb not in ACTIVE and st != ST_DANG:
        return "hoan"
    if st == ST_XONG:
        return "xong"
    if st == ST_KIEMTAY:
        return "kiemtay"
    if st.startswith("✗"):
        return "loi"
    if h.tb in ACTIVE or st == ST_DANG:      # engine giữ ○/◐ trong lúc làm giai đoạn sau
        return "dang"
    if h.blocked and st in (ST_CHUA, ST_CHO):
        return "loi"
    if st in (ST_TIEPNHAN, ST_CHUYENLD, ST_CHAYTHU):
        return "do"
    return "chua"


def needs_look(h: HoSo) -> bool:
    return bool(h.errors) or any(i.level in (BLOCK, WARN) for i in h.issues) or bucket(h) in ("loi", "kiemtay")


def step_pos(step: str) -> int | None:
    """Tên bước của engine («Nhập đơn: Chủ 2») → vị trí trên thanh 6 bước."""
    s = step or ""
    if s.startswith("Tiếp nhận:"):
        return 1 if any(k in s for k in ("Thực thi", "Chuyển tiếp", "Xử lý hồ sơ")) else 0
    if s.startswith("Nhập đơn:"):
        return 3 if any(k in s for k in ("Thực thi", "Chuyển tiếp")) else 2
    if s.startswith(("Hoàn tất:", "Trả hồ sơ:")):
        rest = s.split(":", 1)[1]
        return 5 if any(k in rest for k in ("Kết ISO", "Trả hồ sơ", "Chuyển tiếp", "Thực thi")) else 4
    return None


def progress_of(h: HoSo, done_status: str = "") -> tuple[int, int | None, str]:
    """(số bước đã xong, vị trí bước hiện tại hoặc None, kiểu bước hiện tại run/err/warn/dry)."""
    done = DONE_STEPS.get(h.status) or DONE_STEPS.get(done_status, 0)
    b = bucket(h)
    if b == "dang":
        p = step_pos(h.step)
        return (p if p is not None else done), (p if p is not None else done), "run"
    if b in ("loi", "kiemtay") or h.status == ST_CHAYTHU:
        if b == "loi" and h.blocked and not h.status.startswith("✗"):
            return 0, None, ""
        kind = {"loi": "err", "kiemtay": "warn"}.get(b, "dry")
        return done, min(done, 5), kind
    return done, None, ""


def progress_text(done: int, cur: int | None, kind: str) -> str:
    mark = {"run": "▶", "err": "✗", "warn": "▲", "dry": "◇"}.get(kind, "")
    out = []
    for i in range(6):
        if cur is not None and i == cur and mark:
            out.append(mark)
        else:
            out.append("●" if i < done else "○")
    return "".join(out)


def first_problem(h: HoSo) -> str:
    items = list(h.errors) + [i.line() for i in h.issues if i.level == BLOCK] + \
        [i.line() for i in h.issues if i.level == WARN]
    if not items:
        fixes = sum(1 for i in h.issues if i.level == FIX)
        return f"🔧 {fixes} chỗ app tự chuẩn hóa" if fixes else ""
    icon = "⛔" if (h.errors or h.blocked) else "⚠"
    more = f"  (+{len(items) - 1})" if len(items) > 1 else ""
    return f"{icon} {items[0]}{more}"


# ---------------------------------------------------------------- khối giao diện nhỏ

class Card(tk.Frame):
    def __init__(self, master, title: str = "", **kw):
        super().__init__(master, bg=CARD, highlightbackground=LINE, highlightthickness=1, **kw)
        if title:
            tk.Label(self, text=title, bg=CARD, fg=MUTED, font=(F, 9, "bold")).pack(anchor="w", padx=10, pady=(6, 0))


class Stepper(tk.Frame):
    """Thanh 6 bước: xanh = xong, lam = đang làm, đỏ = lỗi, cam = kiểm tay, xám = chưa tới."""

    def __init__(self, master, bg=CARD, small=False):
        super().__init__(master, bg=bg)
        self.cells = []
        for i, name in enumerate(STEPS):
            lb = tk.Label(self, text=name, font=(F, 8 if small else 9), padx=6 if small else 9, pady=1 if small else 3,
                          bg=SOFT[GRAY], fg=MUTED)
            lb.pack(side="left", padx=(0, 2))
            self.cells.append(lb)

    def set(self, done: int, cur: int | None = None, kind: str = "", off_from: int = 6):
        for i, lb in enumerate(self.cells):
            if cur is not None and i == cur and kind:
                c = {"run": BLUE, "err": RED, "warn": ORANGE, "dry": BLUE}[kind]
                lb.configure(bg=c, fg="white", text=("▶ " if kind == "run" else "") + STEPS[i])
            elif i < done:
                lb.configure(bg=GREEN, fg="white", text="✓ " + STEPS[i])
            elif i >= off_from:
                lb.configure(bg=BG, fg="#b8bec7", text=STEPS[i])
            else:
                lb.configure(bg=SOFT[GRAY], fg=MUTED, text=STEPS[i])


def _tree(master, cols, height=8, stretch=()):
    frame = tk.Frame(master, bg=CARD)
    tv = ttk.Treeview(frame, columns=[c[0] for c in cols], show="headings", height=height, selectmode="browse")
    for name, w in cols:
        tv.heading(name, text=name, anchor="w")
        tv.column(name, width=w, stretch=name in stretch, anchor="w")
    sy = ttk.Scrollbar(frame, orient="vertical", command=tv.yview)
    tv.configure(yscrollcommand=sy.set)
    tv.pack(side="left", fill="both", expand=True)
    sy.pack(side="right", fill="y")
    tv.tag_configure("block", foreground=RED)
    tv.tag_configure("warn", foreground=AMBER)
    tv.tag_configure("fix", foreground=BLUE)
    return frame, tv


def _fill(tv, rows, tags=None):
    tv.delete(*tv.get_children())
    for i, r in enumerate(rows):
        tv.insert("", "end", values=r, tags=(tags[i],) if tags else ())


def _issue_rows(issues):
    tag = {BLOCK: "block", FIX: "fix", WARN: "warn"}
    return ([(LEVEL_VI.get(i.level, i.level), i.code, i.where, i.message) for i in issues],
            [tag.get(i.level, "") for i in issues])


class _RtIssue:
    """Lỗi lúc chạy (chuỗi 'MÃ – nội dung') hiển thị chung bảng với Issue."""
    def __init__(self, text: str):
        self.code, _, self.message = text.partition(" – ")
        self.level, self.where, self.tb, self.row = BLOCK, "Lúc chạy", "", 0


# ====================================================================== cửa sổ chi tiết TB

class DetailWindow(tk.Toplevel):
    def __init__(self, app: "App"):
        super().__init__(app, bg=BG)
        self.app = app
        self.tb = ""
        self.title("Chi tiết TB")
        self.geometry("980x600")
        self.minsize(760, 460)
        self.protocol("WM_DELETE_WINDOW", self._close)
        self.bind("<Escape>", lambda e: self._close())
        self.bind("<Left>", lambda e: self.app.move_selection(-1))
        self.bind("<Right>", lambda e: self.app.move_selection(1))

        top = tk.Frame(self, bg=BG)
        top.pack(fill="x", padx=12, pady=(10, 4))
        self.l_title = tk.Label(top, text="TB", bg=BG, fg=INK, font=(F, 16, "bold"))
        self.l_title.pack(side="left")
        self.l_status = tk.Label(top, text="", font=(F, 10, "bold"), padx=10, pady=2)
        self.l_status.pack(side="left", padx=10)
        tk.Button(top, text="TB sau ▶", relief="flat", bg=CARD, command=lambda: self.app.move_selection(1)).pack(side="right")
        tk.Button(top, text="◀ TB trước", relief="flat", bg=CARD, command=lambda: self.app.move_selection(-1)).pack(side="right", padx=4)
        self.stepper = Stepper(self, bg=BG)
        self.stepper.pack(fill="x", padx=12)
        self.l_step = tk.Label(self, text="", bg=BG, fg=MUTED, font=(F, 9), anchor="w")
        self.l_step.pack(fill="x", padx=12, pady=(2, 6))

        self.nb = ttk.Notebook(self)
        self.nb.pack(fill="both", expand=True, padx=12, pady=(0, 10))

        # Tab 1: tổng quát
        t1 = tk.Frame(self.nb, bg=CARD)
        self.kv = {}
        grid = tk.Frame(t1, bg=CARD)
        grid.pack(fill="x", padx=10, pady=8)
        for r, key in enumerate(("Số biên nhận", "Địa chỉ tài sản", "Người nộp", "Luồng · thời điểm", "Ghi chú Excel")):
            tk.Label(grid, text=key, bg=CARD, fg=MUTED, font=(F, 9)).grid(row=r, column=0, sticky="nw", pady=2, padx=(0, 12))
            v = tk.Label(grid, text="", bg=CARD, fg=INK, font=(F, 10), anchor="w", justify="left", wraplength=px(780))
            v.grid(row=r, column=1, sticky="w", pady=2)
            self.kv[key] = v
        shot = tk.Frame(t1, bg=CARD)
        shot.pack(fill="x", padx=10)
        self.b_shot = tk.Button(shot, text="🖼 Mở ảnh chụp lúc lỗi", relief="flat", bg=SOFT[RED], command=self._open_shot)
        tk.Label(t1, text="Lỗi & cảnh báo", bg=CARD, fg=MUTED, font=(F, 9, "bold")).pack(anchor="w", padx=10, pady=(8, 2))
        f, self.tv_iss = _tree(t1, [("Mức", 105), ("Mã", 120), ("Ở đâu", 110), ("Nội dung", 600)], 8, ("Nội dung",))
        f.pack(fill="both", expand=True, padx=10, pady=(0, 10))
        self.nb.add(t1, text="  Tổng quát  ")

        # Tab 2–4
        t2 = tk.Frame(self.nb, bg=CARD)
        f, self.tv_chu = _tree(t2, [("#", 30), ("Họ tên", 190), ("Số giấy tờ", 110), ("Loại", 130), ("Năm sinh", 70),
                                    ("Giới", 50), ("Địa chỉ", 320)], 6, ("Địa chỉ",))
        f.pack(fill="both", expand=True, padx=10, pady=(10, 4))
        f, self.tv_chu_iss = _tree(t2, [("Mức", 105), ("Mã", 60), ("Ở đâu", 110), ("Nội dung", 600)], 5, ("Nội dung",))
        f.pack(fill="both", expand=True, padx=10, pady=(0, 10))
        self.nb.add(t2, text="  Chủ sử dụng  ")

        t3 = tk.Frame(self.nb, bg=CARD)
        f, self.tv_thua = _tree(t3, [("Tờ", 45), ("Thửa", 55), ("Diện tích", 80), ("MĐSD", 70), ("Thời hạn", 90),
                                     ("Nguồn gốc", 260), ("Địa chỉ", 250)], 6, ("Nguồn gốc", "Địa chỉ"))
        f.pack(fill="both", expand=True, padx=10, pady=(10, 4))
        f, self.tv_thua_iss = _tree(t3, [("Mức", 105), ("Mã", 60), ("Ở đâu", 110), ("Nội dung", 600)], 5, ("Nội dung",))
        f.pack(fill="both", expand=True, padx=10, pady=(0, 10))
        self.nb.add(t3, text="  Thửa đất  ")

        t4 = tk.Frame(self.nb, bg=CARD)
        bar = tk.Frame(t4, bg=CARD)
        bar.pack(fill="x", padx=10, pady=(8, 0))
        self.l_files = tk.Label(bar, text="", bg=CARD, fg=INK, font=(F, 9))
        self.l_files.pack(side="left")
        tk.Button(bar, text="📂 Mở thư mục TB", relief="flat", bg=SOFT[BLUE], command=self._open_dir).pack(side="right")
        f, self.tv_files = _tree(t4, [("Loại", 150), ("Tên file", 420), ("Có trên máy", 110), ("Dài đường dẫn", 120)],
                                 5, ("Tên file",))
        f.pack(fill="both", expand=True, padx=10, pady=(6, 4))
        f, self.tv_file_iss = _tree(t4, [("Mức", 105), ("Mã", 60), ("Ở đâu", 110), ("Nội dung", 600)], 5, ("Nội dung",))
        f.pack(fill="both", expand=True, padx=10, pady=(0, 10))
        self.nb.add(t4, text="  Giấy tờ quét  ")

        t5 = tk.Frame(self.nb, bg=CARD)
        self.logbox = tk.Text(t5, wrap="none", font=("Consolas", 9), state="disabled", relief="flat", bg="#fbfbfc")
        sb = ttk.Scrollbar(t5, orient="vertical", command=self.logbox.yview)
        self.logbox.configure(yscrollcommand=sb.set)
        self.logbox.pack(side="left", fill="both", expand=True, padx=(10, 0), pady=10)
        sb.pack(side="right", fill="y", pady=10)
        self.nb.add(t5, text="  Nhật ký TB  ")
        self.tabs = [t1, t2, t3, t4, t5]
        self.h: HoSo | None = None

    def _close(self):
        self.app.detail = None
        self.destroy()

    def _open_shot(self):
        if self.h and self.h.screenshot and os.path.isfile(self.h.screenshot):
            os.startfile(self.h.screenshot)

    def _open_dir(self):
        if not self.h:
            return
        for f in self.h.files:
            d = os.path.dirname(f["path"])
            if os.path.isdir(d):
                os.startfile(d)
                return
        messagebox.showinfo("Không có thư mục", f"TB {self.h.tb} chưa có file quét nào trên máy.", parent=self)

    def show(self, h: HoSo | None):
        self.h = h
        if h is None:
            self.l_title.configure(text="Chưa chọn TB")
            return
        app, s = self.app, self.app.settings
        self.tb = h.tb
        self.title(f"Chi tiết TB {h.tb}")
        b = bucket(h)
        c = BUCKET_COLOR[b]
        self.l_title.configure(text=f"TB {h.tb}")
        self.l_status.configure(text=h.status + ("  · dữ liệu lỗi" if h.blocked and b == "loi" else ""), bg=SOFT[c], fg=c)
        done, cur, kind = progress_of(h, app.done_status(h.tb))
        self.stepper.set(done, cur, kind, off_from=6 if s.scan_dir else 4)
        self.l_step.configure(text=(f"Bước: {h.step}" if h.step else "")
                              + ("" if s.scan_dir else "   ·   Chưa gán thư mục quét → chỉ chạy tới Chuyển LĐ (◐)"))

        nn = h.nguoi_nop or {}
        src = "cột Người nộp" if h.nguoi_nop_raw else "lấy chủ thứ nhất"
        self.kv["Số biên nhận"].configure(text=h.so_bien_nhan or "(trống)")
        self.kv["Địa chỉ tài sản"].configure(text=h.dia_chi or "(trống)")
        self.kv["Người nộp"].configure(text=f"{nn.get('ho_ten', '')} · {nn.get('so_giay_to', '')} · {nn.get('dia_chi', '')}  ({src})")
        self.kv["Luồng · thời điểm"].configure(text=" · ".join(x for x in (h.worker, h.finished_at) if x) or "—")
        self.kv["Ghi chú Excel"].configure(text=h.ghi_chu or "—")
        if h.screenshot and os.path.isfile(h.screenshot):
            self.b_shot.pack(side="left")
        else:
            self.b_shot.pack_forget()

        all_iss = list(h.issues) + [_RtIssue(e) for e in h.errors]
        _fill(self.tv_iss, *_issue_rows(all_iss))
        chu_iss = [i for i in all_iss if i.where.startswith("Chủ") or i.code.startswith("C")]
        thua_iss = [i for i in all_iss if i.where.startswith("Thửa") or i.code.startswith("D")]
        f_iss = [i for i in all_iss if i.code.startswith("P")]
        _fill(self.tv_chu, [(k, p.get("ho_ten", ""), p.get("so_giay_to", ""), p.get("loai_giay_to", ""),
                             p.get("nam_sinh", ""), p.get("gioi_tinh", ""), p.get("dia_chi", ""))
                            for k, p in enumerate(h.chu, 1)])
        _fill(self.tv_chu_iss, *_issue_rows(chu_iss))
        _fill(self.tv_thua, [(t.get("so_to", ""), t.get("so_thua", ""), t.get("dien_tich") or t.get("dien_tich_raw", ""),
                              t.get("mdsd", ""), t.get("thoi_han", ""), t.get("nguon_goc", ""),
                              t.get("dia_chi", "") or h.dia_chi) for t in h.thua])
        _fill(self.tv_thua_iss, *_issue_rows(thua_iss))
        chon = P.chon_file(h.files, h.thua)
        n_tb = len(chon["tb"])
        if chon["kh"]["TBXN"]["chosen"]:              # kiểu 03/12/2026: 1 Thông báo gộp mọi thửa
            tb_txt = f"✓ Có Thông báo gộp {len(h.thua)} thửa ({os.path.basename(chon['tbxn'])})"
        elif not chon["tb"] and chon["tbxn"]:
            tb_txt = "✓ Có Thông báo xác nhận (TBXN – 1 file cả hồ sơ)"
        else:
            tb_txt = ("✓" if n_tb == len(h.thua) else "✗") + f" Thông báo thửa {n_tb}/{len(h.thua)}"
        # Giấy tờ không bắt buộc, không đẩy lên (validator.KIEM_FILE_GIAY_TO) → chỉ nêu khi có file / khi bật kiểm
        gt_txt = ((("✓ Có" if chon["gt"] else "✗ Thiếu") + " Giấy tờ    ")
                  if chon["gt"] or validator.KIEM_FILE_GIAY_TO else "")
        self.l_files.configure(text=(("✓ Có" if chon["ddk"] else "✗ Thiếu") + " Đơn đăng ký    " + gt_txt + tb_txt)
                               if s.scan_dir or h.files else "Chưa gán thư mục file PDF – giai đoạn Hoàn tất (C) không chạy")
        _fill(self.tv_files, [(FILE_KIND_LABEL.get(f["kind"], "?")
                               + (f" {f.get('to')}_{f.get('thua')}" if f["kind"] == "TBT" else "")
                               + (" (ký số)" if f.get("signed") else ""),
                               os.path.basename(f["path"]) or f["path"],
                               "Có" if os.path.isfile(f["path"]) else "Không", len(f["path"])) for f in h.files])
        _fill(self.tv_file_iss, *_issue_rows(f_iss))
        for tab, name, iss, n in ((1, "Chủ sử dụng", chu_iss, len(h.chu)), (2, "Thửa đất", thua_iss, len(h.thua)),
                                  (3, "Giấy tờ quét", f_iss, len(h.files))):
            nb_ = sum(1 for i in iss if i.level == BLOCK)
            nw = sum(1 for i in iss if i.level == WARN)
            mark = (f" ⛔{nb_}" if nb_ else "") + (f" ⚠{nw}" if nw else "")
            self.nb.tab(self.tabs[tab], text=f"  {name} ({n}){mark}  ")
        nb_ = sum(1 for i in all_iss if i.level == BLOCK)
        self.nb.tab(self.tabs[0], text="  Tổng quát" + (f" ⛔{nb_}" if nb_ else "") + "  ")
        self._fill_log()

    def _fill_log(self):
        if not self.h:
            return
        key = f"TB {self.h.tb}"
        lines = [ln for ln in self.app.log_lines if key in ln]
        self.logbox.configure(state="normal")
        self.logbox.delete("1.0", "end")
        self.logbox.insert("end", G("\n".join(lines)) if lines else "(chưa có dòng nhật ký nào của TB này)")
        self.logbox.configure(state="disabled")
        self.logbox.see("end")


# ====================================================================== nhật ký chung

class LogWindow(tk.Toplevel):
    def __init__(self, app: "App"):
        super().__init__(app)
        self.app = app
        self.title("Nhật ký chạy")
        self.geometry("900x420")
        self.protocol("WM_DELETE_WINDOW", self._close)
        bar = tk.Frame(self)
        bar.pack(fill="x", padx=8, pady=4)
        tk.Button(bar, text="Mở file nhật ký", relief="flat", command=lambda: os.startfile(app.logfile)).pack(side="right")
        tk.Label(bar, text=app.logfile, fg=MUTED).pack(side="left")
        self.box = tk.Text(self, wrap="none", font=("Consolas", 9))
        for tag, color in (("⛔", RED), ("⚠", AMBER), ("✓", GREEN), ("◇", BLUE), ("↻", MUTED)):
            self.box.tag_configure(tag, foreground=color)
        sb = ttk.Scrollbar(self, orient="vertical", command=self.box.yview)
        self.box.configure(yscrollcommand=sb.set)
        self.box.pack(side="left", fill="both", expand=True, padx=(8, 0), pady=(0, 8))
        sb.pack(side="right", fill="y", pady=(0, 8))
        for ln in app.log_lines:
            self.add(ln)

    def add(self, line: str):
        lvl = line.split(" ", 2)[1] if line[:2].isdigit() and " " in line else line[:1]
        self.box.insert("end", G(line) + "\n", (lvl,))
        self.box.see("end")

    def _close(self):
        self.app.logwin = None
        self.destroy()


# ====================================================================== khung cuộn (thanh bên, tab Cài đặt)

def _box_img(master, s: int, fill: str, border: str, mark: str | None) -> tk.PhotoImage:
    """Ảnh ô tick s×s (+4 px trong suốt bên phải làm khoảng cách với chữ)."""
    img = tk.PhotoImage(master=master, width=s + 4, height=s)
    img.put(border, to=(0, 0, s, s))
    img.put(fill, to=(1, 1, s - 1, s - 1))
    if mark:
        t = max(2, s // 6)                       # độ dày nét ✓
        pts = []
        a, b, c = (s * 0.22, s * 0.52), (s * 0.42, s * 0.72), (s * 0.80, s * 0.28)
        for (x0, y0), (x1, y1) in ((a, b), (b, c)):
            n = int(max(abs(x1 - x0), abs(y1 - y0)) * 2) + 1
            pts += [(x0 + (x1 - x0) * i / n, y0 + (y1 - y0) * i / n) for i in range(n + 1)]
        for x, y in pts:
            xi, yi = int(round(x)), int(round(y))
            img.put(mark, to=(xi, yi - t // 2, xi + t // 2 + 1, yi + (t + 1) // 2))
    return img


def _autoscroll(sb: ttk.Scrollbar):
    """Thanh cuộn (đặt bằng grid) chỉ hiện khi nội dung dài hơn khung."""
    def set_(lo, hi):
        if float(lo) <= 0.0 and float(hi) >= 1.0:
            sb.grid_remove()
        else:
            sb.grid()
        sb.set(lo, hi)
    return set_


class ScrollFrame(ttk.Frame):
    """Canvas + khung trong; thanh cuộn tự ẩn khi nội dung vừa. Lăn chuột: App._wheel."""

    def __init__(self, master, width: int | None = None):
        super().__init__(master)
        self.canvas = tk.Canvas(self, bg=BG, highlightthickness=0, bd=0)
        if width:
            self.canvas.configure(width=width)
        self.sb = ttk.Scrollbar(self, orient="vertical", command=self.canvas.yview)
        self.inner = ttk.Frame(self.canvas)
        self._win = self.canvas.create_window(0, 0, window=self.inner, anchor="nw")
        self.canvas.configure(yscrollcommand=self._on_scroll)
        self.canvas.pack(side="left", fill="both", expand=True)
        self.inner.bind("<Configure>", lambda e: self.canvas.configure(scrollregion=self.canvas.bbox("all")))
        self.canvas.bind("<Configure>", lambda e: self.canvas.itemconfigure(self._win, width=e.width))

    def _on_scroll(self, lo, hi):
        self.sb.set(lo, hi)
        if float(lo) <= 0.0 and float(hi) >= 1.0:
            if self.sb.winfo_ismapped():
                self.sb.pack_forget()
        elif not self.sb.winfo_ismapped():
            self.sb.pack(side="right", fill="y", before=self.canvas)


class _Flow(ttk.Frame):
    """Hàng nút tự xuống dòng khi thiếu chỗ (như hàng nhãn lọc của Gmail / Outlook) – không nút nào bị cắt mất.
    Nút con tạo với master=self rồi add(w); show(w, on) ẩn / hiện mà vẫn giữ thứ tự."""

    def __init__(self, master, padx: int = 4, pady: int = 2):
        super().__init__(master)
        self._items: list = []
        self._on: dict = {}
        self._gap = (padx, pady)
        self._job = None
        self._h = 0
        self.bind("<Configure>", lambda e: self._later())

    def add(self, w, on: bool = True):
        self._items.append(w)
        self._on[str(w)] = bool(on)
        w.bind("<Configure>", lambda e: self._later(), add="+")   # đổi chữ → đổi rộng → xếp lại
        self.relayout()
        return w

    def show(self, w, on: bool) -> None:
        if self._on.get(str(w)) != bool(on):
            self._on[str(w)] = bool(on)
            self.relayout()

    def _later(self) -> None:
        if self._job is None:
            try:
                self._job = self.after_idle(self.relayout)
            except tk.TclError:
                pass

    def relayout(self) -> None:
        if self._job is not None:
            try:
                self.after_cancel(self._job)
            except tk.TclError:
                pass
            self._job = None
        try:
            width = self.winfo_width()
            if width <= 1:
                width = 1 << 20          # chưa vẽ: xếp 1 hàng; <Configure> sẽ xếp lại theo bề rộng thật
            gx, gy = self._gap
            x = y = row_h = 0
            for w in self._items:
                if not self._on.get(str(w)):
                    w.place_forget()
                    continue
                ww, wh = w.winfo_reqwidth(), w.winfo_reqheight()
                if x and x + ww > width:
                    x, y, row_h = 0, y + row_h + gy, 0
                w.place(x=x, y=y)
                x += ww + gx
                row_h = max(row_h, wh)
            h = max(1, y + row_h)
            if h != self._h:
                self._h = h
                self.configure(height=h)
        except tk.TclError:
            pass

    def rows(self) -> int:
        """Số hàng đang xếp (để kiểm thử)."""
        ys = set()
        for w in self._items:
            if self._on.get(str(w)):
                try:
                    ys.add(int(w.place_info().get("y", 0)))
                except (tk.TclError, ValueError):
                    pass
        return len(ys)


# ====================================================================== cài đặt

class SettingsPanel(ttk.Frame):
    """Cài đặt ít đổi – tab «Cài đặt» (bước 1) và SettingsDialog.

    Một việc – một chỗ (từ v44): Số luồng / Đăng nhập / Thư mục phiên Chrome chỉ ở tab «Luồng & đăng nhập»;
    Chạy thử / Ẩn Chrome / 3 ô giai đoạn chỉ ở hộp «3. Chạy»; thư mục Thông báo chỉ ở hộp «2. Dữ liệu».
    Hai ô «Tên giấy tờ lúc Tiếp nhận» và «Loại dòng GIẤY TỜ» bỏ khỏi giao diện – giá trị vẫn giữ trong settings.json."""

    def __init__(self, master, app: "App"):
        super().__init__(master, padding=(10, 6))
        self.app = app
        self.sv = {k: tk.StringVar() for k in
                   ("base_url", "chrome_path", "chromedriver_path", "tai_khoan", "phuong_xa",
                    "quy_trinh", "dieu_kien_cap_giay", "noi_cap", "nhe_chan", "nhe_an",
                    "tk_chuyen_vien", "tk_lanh_dao",
                    "thoi_han_nn", "nguon_goc_nn", "thoi_han_dat_o", "nguon_goc_dat_o",
                    "loai_hsq_don", "loai_hsq_thong_bao")}
        self.iv = {"demo_loi_pct": tk.IntVar(), "tre_thao_tac_ms": tk.IntVar(), "ghi_mau_captcha": tk.IntVar()}
        self.dv = tk.DoubleVar()
        self.bv = {k: tk.BooleanVar() for k in ("dang_ky_lan_dau", "tu_ket_iso", "che_do_nhe")}
        self.mode = tk.StringVar()
        self.ghi_mau = tk.StringVar()    # nhãn hiển thị của chế độ Ghi mẫu (ghi_mau.MODE_LABELS)
        self.load()
        body = self
        body.columnconfigure(1, weight=1)
        r = 0
        self._adv: list = []            # ô thuộc nhóm «Nâng cao» – ẩn/hiện bằng nút ► Nâng cao
        bucket = None

        def keep(w):
            if bucket is not None:
                bucket.append(w)
            return w

        def head(text):
            nonlocal r
            keep(ttk.Label(body, text=text, font=(F, 10, "bold"), foreground=HEAD)).grid(
                row=r, column=0, columnspan=3, sticky="w", pady=(8, 2))
            r += 1

        def row(label, widget, extra=None):
            nonlocal r
            keep(ttk.Label(body, text=label)).grid(row=r, column=0, sticky="w", pady=2)
            keep(widget).grid(row=r, column=1, sticky="we", padx=6)
            if extra:
                keep(extra).grid(row=r, column=2)
            r += 1

        notes: list = []

        def note(text, pady=(0, 4)):
            nonlocal r
            lb = keep(ttk.Label(body, foreground=MUTED, justify="left", wraplength=px(820), text=text))
            lb.grid(row=r, column=0, columnspan=3, sticky="w", pady=pady)
            notes.append(lb)
            r += 1

        def rewrap(e) -> None:          # chú thích xuống dòng theo bề ngang thật của tab (không bị cắt mép phải)
            w = max(px(300), e.width - px(24))
            for lb in notes:
                if str(lb.cget("wraplength")) != str(w):
                    lb.configure(wraplength=w)

        if isinstance(getattr(master, "master", None), tk.Canvas):   # nằm trong ScrollFrame (tab «Cài đặt»):
            self.bind("<Configure>", rewrap, add="+")                 # bề ngang do khung cuộn quyết định

        note("Bước 1 – các cài đặt ít đổi (lưu một lần). Không lặp ở đây: Số luồng · Cách đăng nhập · Thư mục phiên "
             "Chrome → tab «Luồng & đăng nhập»;  Chạy thử · Ẩn Chrome · chọn giai đoạn → hộp «3. Chạy»;  "
             "thư mục Thông báo → hộp «2. Dữ liệu» (khung bên phải).", pady=(0, 2))

        head("Chế độ chạy")
        m = ttk.Frame(body)
        ttk.Radiobutton(m, text="Mô phỏng (không vào VBDLIS)", value="demo", variable=self.mode).pack(side="left")
        ttk.Radiobutton(m, text="Thật (VBDLIS)", value="real", variable=self.mode).pack(side="left", padx=10)
        row("Chế độ", m)

        head("Tài khoản chuyển tiếp (tên đăng nhập VBDLIS) – 1 chuyên viên, 1 lãnh đạo")
        row("Tài khoản đang dùng (đúng chữ ở đầu trang VBDLIS)",
            ttk.Entry(body, textvariable=self.sv["tai_khoan"], width=60))
        row("Chuyên viên nhận (bước 2 và 5. Trả kết quả)", ttk.Entry(body, textvariable=self.sv["tk_chuyen_vien"], width=60))
        row("Lãnh đạo nhận (3. Lãnh đạo UBND xã)", ttk.Entry(body, textvariable=self.sv["tk_lanh_dao"], width=60))

        head("Hồ sơ VBDLIS – Xã Bắc Lũng")
        row("Phường/Xã (mã hoặc chữ đầu)", ttk.Entry(body, textvariable=self.sv["phuong_xa"], width=60))
        row("Quy trình (mã hoặc chữ đầu)", ttk.Entry(body, textvariable=self.sv["quy_trinh"], width=60))
        row("Điều kiện cấp giấy", ttk.Combobox(body, textvariable=self.sv["dieu_kien_cap_giay"], values=DKCG,
                                                state="readonly", width=58))
        row("", ttk.Checkbutton(body, text="Đăng ký lần đầu", variable=self.bv["dang_ky_lan_dau"]))
        row("Nơi cấp mặc định", ttk.Entry(body, textvariable=self.sv["noi_cap"], width=60))

        head("Thửa đất (áp cho mọi thửa)")
        row("Nông nghiệp – thời hạn", ttk.Entry(body, textvariable=self.sv["thoi_han_nn"], width=60))
        row("Nông nghiệp – nguồn gốc", ttk.Entry(body, textvariable=self.sv["nguon_goc_nn"], width=60))
        row("Đất ở (ONT) – thời hạn", ttk.Entry(body, textvariable=self.sv["thoi_han_dat_o"], width=60))
        row("Đất ở (ONT) – nguồn gốc (mã/chữ)", ttk.Entry(body, textvariable=self.sv["nguon_goc_dat_o"], width=60))

        head("Lưu kho hồ sơ quét & Hoàn tất (giai đoạn 3)")
        row("Loại của dòng ĐƠN ĐĂNG KÝ", ttk.Entry(body, textvariable=self.sv["loai_hsq_don"], width=60))
        row("Loại của dòng THÔNG BÁO THỬA …", ttk.Entry(body, textvariable=self.sv["loai_hsq_thong_bao"], width=60))
        self.cb_ket_iso = ttk.Checkbutton(body, text="Tự Kết ISO", variable=self.bv["tu_ket_iso"])
        row("", self.cb_ket_iso)
        note("Bỏ tích = app dừng trước Kết ISO để bạn làm tay (rồi tự Trả hồ sơ).")

        self.b_adv = ttk.Button(body, text="► Nâng cao (độ trễ, Chrome, chế độ nhẹ, mô phỏng)", command=self._toggle_adv)
        self.b_adv.grid(row=r, column=0, columnspan=3, sticky="w", pady=(10, 2))
        r += 1
        bucket = self._adv
        row("Nghỉ giữa thao tác (ms)",
            ttk.Spinbox(body, from_=0, to=10000, increment=250, width=7, textvariable=self.iv["tre_thao_tac_ms"]))
        row("Địa chỉ VBDLIS", ttk.Entry(body, textvariable=self.sv["base_url"], width=60))
        row("Chrome (trống = tự tìm)", ttk.Entry(body, textvariable=self.sv["chrome_path"], width=60),
            ttk.Button(body, text="Chọn…", command=lambda: self._pick("chrome_path")))
        row("chromedriver (trống = tự tải)", ttk.Entry(body, textvariable=self.sv["chromedriver_path"], width=60),
            ttk.Button(body, text="Chọn…", command=lambda: self._pick("chromedriver_path")))
        row("", ttk.Checkbutton(body, text="Chế độ nhẹ – không tải ảnh/font, ẩn khối nặng, không chờ trang tải hết",
                                variable=self.bv["che_do_nhe"]))
        row("Không tải (mẫu địa chỉ)", ttk.Entry(body, textvariable=self.sv["nhe_chan"], width=60))
        row("Ẩn khối (bộ chọn CSS)", ttk.Entry(body, textvariable=self.sv["nhe_an"], width=60))
        note("Chế độ nhẹ chỉ ẨN khối (không xóa), nút nhập liệu vẫn nguyên; không bao giờ chặn .js / .css / API. "
             "Mẫu cách nhau bởi dấu cách (vd *.png *tile*), bộ chọn cách nhau bởi dấu phẩy (vd #map, .footer). "
             "Có hiệu lực từ lần mở Chrome / chạy tiếp theo. Lỗi giao diện thì tắt ô này.", pady=(0, 2))
        row("Ghi mẫu cho web giả lập",
            ttk.Combobox(body, textvariable=self.ghi_mau, values=list(ghi_mau.MODE_LABELS.values()),
                         state="readonly", width=58),
            ttk.Button(body, text="Mở thư mục", command=self._open_ghi_mau))
        note("Khi chạy thật: chụp trang + phản hồi VBDLIS (đọc sẵn trong Chrome, KHÔNG gửi thêm yêu cầu nào) để dựng "
             "web giả lập chạy trên máy. Tên, số giấy tờ, địa chỉ, tài khoản… được thay bằng dữ liệu giả trước khi lưu; "
             "không lưu cookie / trang đăng nhập. Mỗi loại trang giữ tối đa 3 mẫu, cả lượt tối đa 300 MB – nhiều luồng "
             "dùng chung hạn mức. Phát lại: python -m vbdlis_auto.phat_lai_mau --mo", pady=(0, 2))
        row("Ghi mẫu CAPTCHA (ảnh/lượt)",
            ttk.Spinbox(body, from_=0, to=500, increment=10, width=7, textvariable=self.iv["ghi_mau_captcha"]))
        note("Lưu ảnh CAPTCHA slider AI nhận + khoảng cách AI kéo + kết quả (qua / lệch). 0 = không lưu. "
             "Thử lại bộ giải trên máy, không gọi VBDLIS: python -m vbdlis_auto.phat_lai_mau --thu-captcha", pady=(0, 2))
        d = ttk.Frame(body)
        ttk.Spinbox(d, from_=0, to=100, width=5, textvariable=self.iv["demo_loi_pct"]).pack(side="left")
        ttk.Label(d, text="% TB gặp lỗi giả     hệ số thời gian").pack(side="left", padx=4)
        ttk.Spinbox(d, from_=0.1, to=5, increment=0.1, width=5, textvariable=self.dv).pack(side="left")
        row("Mô phỏng – lỗi giả", d)
        bucket = None
        for w in self._adv:
            w.grid_remove()
        ttk.Label(body, foreground=MUTED, text=f"Dữ liệu app: {config.data_dir()}  ·  Không lưu mật khẩu / mã OTP.").grid(
            row=r, column=0, columnspan=3, sticky="w", pady=(8, 0))
        r += 1
        self.bot = ttk.Frame(body)
        self.bot.grid(row=r, column=0, columnspan=3, sticky="we", pady=(10, 0))
        self.b_save = ttk.Button(self.bot, text="Lưu cài đặt", style="Run.TButton", command=self._save)
        self.b_save.pack(side="right")
        self.l_run = ttk.Label(self.bot, text="", foreground=RED)
        self.l_run.pack(side="left")

    def _toggle_adv(self):
        """Ẩn/hiện nhóm «Nâng cao» (mặc định ẩn – như nút Advanced của trình cài đặt Windows)."""
        self._adv_on = show = not getattr(self, "_adv_on", False)
        for w in self._adv:
            if show:
                w.grid()
            else:
                w.grid_remove()
        self.b_adv.configure(text=("▼ Nâng cao" if show else "► Nâng cao") + " (độ trễ, Chrome, chế độ nhẹ, mô phỏng)")

    def load(self):
        s = self.app.settings
        for k, v in self.sv.items():
            v.set(getattr(s, k))
        for k, v in self.bv.items():
            v.set(getattr(s, k))
        self.iv["demo_loi_pct"].set(s.demo_loi_pct)
        self.iv["tre_thao_tac_ms"].set(s.tre_thao_tac_ms)
        self.dv.set(s.demo_toc_do)
        self.mode.set(s.mode)
        self.iv["ghi_mau_captcha"].set(getattr(s, "ghi_mau_captcha", 30))
        self.ghi_mau.set(ghi_mau.MODE_LABELS.get(getattr(s, "ghi_mau", "tat"), ghi_mau.MODE_LABELS["tat"]))

    def set_running(self, running: bool):
        self.b_save.state(["disabled"] if running else ["!disabled"])
        self.l_run.configure(text="Đang chạy – dừng rồi mới đổi cài đặt" if running else "")

    def _pick(self, key):
        p = filedialog.askopenfilename(parent=self, filetypes=[("Chương trình", "*.exe")])
        if p:
            self.sv[key].set(p)

    def _pick_profiles(self):
        """Không dùng từ v44 – giữ lại (thư mục phiên Chrome chỉ đổi ở tab «Luồng & đăng nhập»)."""
        cur = config.profiles_root(self.app.settings)
        d = filedialog.askdirectory(parent=self, title="Chọn thư mục lưu dữ liệu phiên Chrome (profiles)",
                                    initialdir=cur if os.path.isdir(cur) else None)
        if d and "profiles_dir" in self.sv:
            self.sv["profiles_dir"].set(d)

    def _save(self) -> bool:
        """Lưu các ô của tab này. Không đụng Số luồng / Đăng nhập / Thư mục phiên Chrome / Chạy thử / Ẩn Chrome
        (mỗi thứ có chỗ riêng, lưu ngay khi đổi)."""
        if self.app._running():
            return False
        s = self.app.settings
        try:
            loi = max(0, min(100, int(self.iv["demo_loi_pct"].get())))
            toc = max(0.1, min(5.0, float(self.dv.get())))
            tre = max(0, min(10000, int(self.iv["tre_thao_tac_ms"].get())))
        except (tk.TclError, ValueError):
            messagebox.showerror("Sai số", "% lỗi / hệ số thời gian / nghỉ giữa thao tác (mục Nâng cao) phải là số.",
                                 parent=self)
            return False
        for k, v in self.sv.items():
            setattr(s, k, v.get().strip())
        for k, v in self.bv.items():
            setattr(s, k, v.get())
        s.demo_loi_pct, s.demo_toc_do, s.tre_thao_tac_ms = loi, toc, tre
        s.mode = self.mode.get()
        s.ghi_mau = next((k for k, v in ghi_mau.MODE_LABELS.items() if v == self.ghi_mau.get()), "tat")
        try:
            s.ghi_mau_captcha = max(0, min(500, int(self.iv["ghi_mau_captcha"].get())))
        except (tk.TclError, ValueError):
            s.ghi_mau_captcha = 30
        self.app.settings_changed()
        return True

    def _open_ghi_mau(self):
        d = ghi_mau.ghi_mau_root()
        os.makedirs(d, exist_ok=True)
        try:
            os.startfile(d)              # Windows
        except (AttributeError, OSError) as e:
            messagebox.showinfo("Thư mục ghi mẫu", f"{d}\n({e})", parent=self)


class SettingsDialog(tk.Toplevel):
    """Cửa sổ cài đặt rời (giữ cho tương thích); giao diện chính dùng tab «Cài đặt»."""

    def __init__(self, app: "App"):
        super().__init__(app, bg=BG)
        self.app = app
        self.title("Cài đặt")
        self.transient(app)
        self.resizable(False, False)
        self.panel = SettingsPanel(self, app)
        self.panel.pack(fill="both", expand=True)
        self.panel.set_running(app._running())
        self.panel.b_save.configure(command=self._save)
        ttk.Button(self.panel.bot, text="Đóng", command=self.destroy).pack(side="right", padx=6)
        self.sv, self.iv, self.dv, self.bv, self.mode = (self.panel.sv, self.panel.iv, self.panel.dv,
                                                          self.panel.bv, self.panel.mode)
        self.grab_set()

    def _save(self):
        if self.panel._save():
            self.destroy()


# ====================================================================== cửa sổ đăng nhập

class LoginDialog(tk.Toplevel):
    """Bảng đăng nhập (mở từ nút «Đăng nhập…» ở hộp «1. Đăng nhập» hoặc tab «Luồng & đăng nhập»).
    Mỗi luồng 1 Chrome riêng; hiện khung Thủ công hoặc Tự động (mật khẩu + 1 mã Google Authenticator dùng chung)
    theo cách đăng nhập đã chọn. Số luồng / cách đăng nhập / thư mục phiên Chrome chỉ hiện ở đây (chỉ đọc) –
    đổi ở tab «Luồng & đăng nhập» (từ v44)."""

    def __init__(self, app: "App", target_ns: list[int] | None = None):
        super().__init__(app, bg=BG)
        self.app = app
        self.target_ns = list(target_ns) if target_ns else None
        self.title("Đăng nhập VBDLIS & quản lý luồng Chrome")
        self.transient(app)
        self.resizable(True, True)

        # Hàng trên cùng – CHỈ HIỆN (từ v44): Số luồng / Cách đăng nhập / Thư mục phiên Chrome chỉ đổi ở
        # tab «Luồng & đăng nhập» (một việc – một chỗ); bảng này đi theo các thiết lập đó.
        top = ttk.Frame(self, padding=(8, 8, 8, 4))
        top.pack(fill="x")
        self.l_info = ttk.Label(top, text="", foreground=MUTED)
        self.l_info.pack(side="left", fill="x", expand=True)
        b_tab = ttk.Button(top, text="Đổi ở tab «Luồng & đăng nhập»…", command=self._goto_tab)
        b_tab.pack(side="right")
        _Tip.set(b_tab, "Số luồng, cách đăng nhập (Thủ công / Tự động) và thư mục phiên Chrome chỉ đổi ở tab "
                        "«Luồng & đăng nhập» của cửa sổ chính – bảng này tự cập nhật theo.")

        # Khung chuyển đổi giữa Tự động và Thủ công
        self.mode_host = ttk.Frame(self)
        self.mode_host.pack(fill="x", padx=8, pady=(0, 4))
        self._build_auto(self.mode_host)
        self._build_manual(self.mode_host)

        # Thanh nút dưới cùng
        bot = ttk.Frame(self, padding=8)
        bot.pack(side="bottom", fill="x")
        ttk.Button(bot, text="Mở tất cả", command=self.open_all).pack(side="left")
        ttk.Button(bot, text="Kiểm tra tất cả", command=self.check_all).pack(side="left", padx=4)
        # Ẩn / Hiện / Đóng Chrome, mở thư mục wN, xếp cửa sổ: chỉ ở tab «Luồng & đăng nhập» (từ v44)
        ttk.Label(bot, text="Ẩn / hiện / đóng Chrome, xếp cửa sổ: tab «Luồng & đăng nhập»",
                  foreground=MUTED).pack(side="left", padx=(10, 0))
        ttk.Button(bot, text="Đóng bảng", command=self.destroy).pack(side="right")

        # Danh sách luồng (tự dựng lại khi + Thêm / − Bớt luồng)
        self.list_host = ttk.Frame(self)
        self.list_host.pack(fill="both", expand=True, padx=8)
        self.labels: dict[int, tk.StringVar] = {}
        self.sync_mode()
        self.rebuild_rows()

    def _build_manual(self, parent):
        mf = ttk.LabelFrame(parent, text="Đăng nhập thủ công – giữ phiên bền vững trong từng hồ sơ Chrome", padding=8)
        self.manual_frame = mf
        ttk.Label(mf, wraplength=px(900), justify="left", text=(
            "1. Bấm «Mở tất cả» (hoặc «Mở Chrome» ở từng luồng bên dưới) để mở cửa sổ Chrome tới trang VBDLIS.\n"
            "2. Tự nhập tài khoản, mật khẩu và mã Google Authenticator trực tiếp trên từng cửa sổ Chrome "
            "(tích ghi nhớ 24h nếu có). Phiên đăng nhập tự lưu vào thư mục hồ sơ w1, w2, … cho lần chạy sau.\n"
            "3. Bấm «Kiểm tra tất cả» để xác nhận đã vào VBDLIS.  "
            "⚠ Mỗi luồng chỉ để ĐÚNG 1 tab VBDLIS – mở 2 tab chung hồ sơ sẽ bị văng.")).pack(fill="x")

    def _build_auto(self, parent):
        app = self.app
        af = ttk.LabelFrame(parent, text="Tự động đăng nhập hàng loạt – mã Google Authenticator dùng chung", padding=8)
        self.auto_frame = af
        self.v_user = tk.StringVar(value=app.settings.tai_khoan)
        self.v_pw = tk.StringVar()
        self.v_code = tk.StringVar()
        self.v_rem = tk.BooleanVar(value=True)
        self.v_skip_ok = tk.BooleanVar(value=True)
        r1 = ttk.Frame(af)
        r1.pack(fill="x")
        ttk.Label(r1, text="Tài khoản").pack(side="left")
        ttk.Entry(r1, textvariable=self.v_user, width=20).pack(side="left", padx=(4, 10))
        ttk.Label(r1, text="Mật khẩu").pack(side="left")
        e_pw = ttk.Entry(r1, textvariable=self.v_pw, width=18, show="•")
        e_pw.pack(side="left", padx=(4, 10))
        e_pw.bind("<Return>", lambda e: self.step1())
        ttk.Checkbutton(r1, text="Tích «lưu 24h»", variable=self.v_rem).pack(side="left")
        ttk.Checkbutton(r1, text="Bỏ qua luồng đã ĐN", variable=self.v_skip_ok).pack(side="left", padx=(8, 0))
        scope = f" ({len(self.target_ns)} luồng đã chọn)" if self.target_ns else " – mọi luồng"
        self.b1 = ttk.Button(r1, text=f"① Điền mật khẩu{scope}", style="Run.TButton", command=self.step1)
        self.b1.pack(side="right")
        r2 = ttk.Frame(af)
        r2.pack(fill="x", pady=(8, 0))
        ttk.Label(r2, text="Mã Google Authenticator").pack(side="left")
        e_code = ttk.Entry(r2, textvariable=self.v_code, width=10, font=(F, 13, "bold"), justify="center")
        e_code.pack(side="left", padx=(6, 8))
        e_code.bind("<Return>", lambda e: self.step2())
        self.b2 = ttk.Button(r2, text="② Gửi mã cho các luồng đang chờ", command=self.step2)
        self.b2.pack(side="left")
        self.l_al = ttk.Label(r2, text="", foreground=MUTED)
        self.l_al.pack(side="left", padx=12)
        ttk.Label(af, foreground=MUTED, wraplength=px(900), justify="left", text=(
            "Mật khẩu và mã chỉ nằm trong bộ nhớ khi bảng này mở – không ghi ra đĩa, không vào nhật ký; "
            "đóng bảng là xóa. Mã đổi sau mỗi 30 giây: gõ mã đang hiện rồi bấm ② ngay. Mã gõ sẵn (dưới 45 giây) "
            "tự dùng cho luồng nào tới bước nhập mã sau. Trang đòi captcha → luồng đó dừng, cửa sổ hiện ra để bạn tự làm.")).pack(
            fill="x", pady=(6, 0))

    def sync_mode(self) -> None:
        if not self.winfo_exists():
            return
        self.auto_frame.pack_forget()
        self.manual_frame.pack_forget()
        if self.app.settings.login_mode == "auto":
            self.auto_frame.pack(fill="x")
            self._paint_counts()
        else:
            self.manual_frame.pack(fill="x")
        self._paint_info()

    def _paint_info(self) -> None:
        """Dòng chỉ đọc «Số luồng · Đăng nhập · Phiên Chrome» (đổi ở tab «Luồng & đăng nhập»)."""
        if not self.winfo_exists() or not hasattr(self, "l_info"):
            return
        s = self.app.settings
        how = "Tự động (TK + MK + OTP)" if s.login_mode == "auto" else "Thủ công (tự gõ trong Chrome)"
        self.l_info.configure(text=f"Số luồng: {s.workers}   ·   Đăng nhập: {how}   ·   "
                                   f"Phiên Chrome: {_short(config.profiles_root(s), 38)}")

    def _goto_tab(self) -> None:
        """Đưa cửa sổ chính về tab «Luồng & đăng nhập» – nơi duy nhất đổi số luồng / cách đăng nhập / thư mục phiên."""
        app = self.app
        tab = getattr(app, "tab_workers", None)
        if tab is not None:
            app.nb.select(tab)
        app.lift()
        app.focus_force()

    def rebuild_rows(self) -> None:
        if not self.winfo_exists():
            return
        app = self.app
        nw = app.settings.workers
        self._paint_info()
        if self.target_ns:
            self.target_ns = [n for n in self.target_ns if 1 <= n <= nw] or None
            scope = f" ({len(self.target_ns)} luồng đã chọn)" if self.target_ns else " – mọi luồng"
            self.b1.configure(text=f"① Điền mật khẩu{scope}")
        for w in self.list_host.winfo_children():
            w.destroy()
        if nw > 8:                        # nhiều luồng: danh sách cuộn, cửa sổ không cao quá màn hình
            sf = ScrollFrame(self.list_host)
            sf.canvas.configure(height=px(34) * 10, width=px(960))
            sf.pack(fill="both", expand=True)
            grid = sf.inner
        else:
            grid = ttk.Frame(self.list_host, padding=(0, 4))
            grid.pack(fill="x")
        for j, h in enumerate(("Luồng", "Cổng", "Hồ sơ", "Trạng thái", "")):
            ttk.Label(grid, text=h, font=(F, 9, "bold")).grid(row=0, column=j, sticky="w", padx=4)
        self.labels = {}
        for n in range(1, nw + 1):
            ttk.Label(grid, text=f"L{n}").grid(row=n, column=0, padx=4, pady=3)
            ttk.Label(grid, text=str(config.port_of(n))).grid(row=n, column=1, padx=4)
            _p, has_data = chrome.profile_status(n, app.settings)
            ttk.Label(grid, text=f"w{n} ({'đã lưu' if has_data else 'mới'})",
                      foreground=GREEN if has_data else MUTED).grid(row=n, column=2, sticky="w", padx=4)
            v = tk.StringVar(value=G(app.sessions.get(n, ("", "Chưa kiểm"))[1]))
            self.labels[n] = v
            ttk.Label(grid, textvariable=v, width=48).grid(row=n, column=3, sticky="w", padx=4)
            b = ttk.Frame(grid)
            b.grid(row=n, column=4)
            ttk.Button(b, text="Mở Chrome", command=lambda n=n: self.open(n)).pack(side="left", padx=2)
            ttk.Button(b, text="Kiểm tra", command=lambda n=n: self.check(n)).pack(side="left", padx=2)
        self._paint_counts()

    def step1(self) -> None:
        pw = self.v_pw.get()
        if not pw:
            messagebox.showwarning("Thiếu mật khẩu", "Gõ mật khẩu VBDLIS trước.", parent=self)
            return
        user = self.v_user.get().strip()
        if user and user != self.app.settings.tai_khoan:
            self.app.settings.tai_khoan = user
            try:
                config.save_settings(self.app.settings)
            except OSError:
                pass
            self.app.settings_panel.load()
        code = "".join(ch for ch in self.v_code.get() if ch.isdigit())
        if code:
            self.app.otp_remember(code)
        ns = list(self.target_ns) if self.target_ns else list(self.labels)
        if self.v_skip_ok.get():
            ns = [n for n in ns if self.app.sessions.get(n, ("", ""))[0] != "ok"]
            if not ns:
                messagebox.showinfo("Đã đăng nhập", "Mọi luồng đã ở trạng thái đăng nhập (ok). "
                                    "Bỏ tick «Bỏ qua luồng đã ĐN» nếu vẫn muốn chạy lại.", parent=self)
                return
        self.app.autologin(ns, user, pw, self.v_rem.get())
        self._paint_counts()

    def step2(self) -> None:
        code = "".join(ch for ch in self.v_code.get() if ch.isdigit())
        if not 6 <= len(code) <= 8:
            messagebox.showwarning("Mã chưa đúng", "Gõ mã 6 số đang hiện trong Google Authenticator.", parent=self)
            return
        k = self.app.autologin_otp(code, self.v_rem.get())
        self.v_code.set("")
        self.l_al.configure(text=f"Đã gửi mã cho {k} luồng" if k else
                            "Chưa luồng nào chờ mã – mã được giữ 45 giây cho luồng tới sau", foreground=BLUE)
        self.after(2500, self._paint_counts)

    def _paint_counts(self) -> None:
        if not self.winfo_exists() or not hasattr(self, "labels") or not hasattr(self, "l_al"):
            return
        c = collections.Counter(self.app.sessions.get(n, ("off", ""))[0] for n in self.labels)
        busy = len(self.app._al_busy)
        parts = [f"Chờ mã: {c['otp']}", f"Đã vào: {c['ok']}", f"Lỗi / cần làm tay: {c['err'] + c['login'] + c['tabs']}"]
        if busy:
            parts.append(f"Đang xử lý: {busy}")
        self.l_al.configure(text=" · ".join(parts), foreground=AMBER if c["otp"] else MUTED)

    def destroy(self):
        for v in ("v_pw", "v_code"):        # không giữ mật khẩu / mã sau khi đóng bảng
            if hasattr(self, v):
                getattr(self, v).set("")
        super().destroy()

    def update_row(self, n: int, text: str) -> None:
        if n in self.labels and self.winfo_exists():
            self.labels[n].set(G(text))
            if hasattr(self, "l_al") and not str(self.l_al.cget("text")).startswith(("Đã gửi", "Chưa luồng")):
                self._paint_counts()

    def open(self, n: int) -> None:
        self.update_row(n, "Đang mở Chrome…")
        self.app.open_chrome(n)

    def open_all(self) -> None:
        self.app.open_chrome_many(list(self.labels))

    def check(self, n: int) -> None:
        self.update_row(n, "Đang kiểm…")
        self.app.check_session(n)

    def check_all(self) -> None:
        for n in self.labels:
            self.check(n)


# ====================================================================== sửa dữ liệu (Thêm / Sửa / Xoá)

DONG_CHOICES = ["Người nộp"] + [f"Chủ {i}" for i in range(1, 7)] + [f"Thửa {i}" for i in range(1, 31)]
FIELD_CHOICES = {"dong": DONG_CHOICES, "gioi_tinh": ["Nam", "Nữ"],
                 "loai_gt": ["Căn cước công dân", "Căn cước", "Chứng minh nhân dân", "Hộ chiếu"]}
LONG_HINT = ("Người nộp: Họ tên (+ Số giấy tờ)   ·   Chủ N: Họ tên, Ngày/Năm sinh, Giới tính, Loại + Số giấy tờ   ·   "
             "Thửa N: Số tờ, Số thửa, Diện tích, MĐSD")


class RowDialog(tk.Toplevel):
    """Hộp sửa 1 dòng dữ liệu: mỗi cột của file là 1 ô. result = danh sách giá trị mới, None nếu Huỷ."""

    def __init__(self, master, t: excel_io.Table, values: list[str], title: str):
        super().__init__(master, bg=BG)
        self.t, self.result = t, None
        self.title(title)
        self.transient(master)
        self.resizable(True, False)
        key_of = {v - 1: k for k, v in t.cols.items()}
        body = ttk.Frame(self, padding=12)
        body.pack(fill="both", expand=True)
        self.widgets: list = []
        per_col = (len(t.header) + 1) // 2
        for i, name in enumerate(t.header):
            key = key_of.get(i, "")
            r, c = (i % per_col, (i // per_col) * 2) if len(t.header) > 8 else (i, 0)
            ttk.Label(body, text=name or f"Cột {i + 1}").grid(row=r, column=c, sticky="ne", padx=(8, 6), pady=3)
            v = values[i] if i < len(values) else ""
            if not t.long and key in ("chu", "thua", "file") or "\n" in v:
                w = tk.Text(body, width=46, height=3, font=(F, 9), wrap="word", relief="solid", bd=1)
                w.insert("1.0", v)
            elif key in FIELD_CHOICES:
                w = ttk.Combobox(body, values=FIELD_CHOICES[key], width=34)
                w.set(v)
            else:
                w = ttk.Entry(body, width=36)
                w.insert(0, v)
            w.grid(row=r, column=c + 1, sticky="we", pady=3)
            self.widgets.append(w)
        body.columnconfigure(1, weight=1)
        body.columnconfigure(3, weight=1)
        if t.long:
            ttk.Label(self, text=LONG_HINT, foreground=MUTED, wraplength=px(760), padding=(12, 0)).pack(anchor="w")
        bar = ttk.Frame(self, padding=(12, 8))
        bar.pack(fill="x")
        ttk.Button(bar, text="Huỷ", command=self.destroy).pack(side="right")
        ttk.Button(bar, text="✓ Đồng ý", command=self._ok).pack(side="right", padx=6)
        self.bind("<Escape>", lambda e: self.destroy())
        self.bind("<Return>", lambda e: self._ok() if not isinstance(e.widget, tk.Text) else None)
        if self.widgets:
            self.widgets[0].focus_set()
        self.grab_set()
        self.wait_window(self)

    def _ok(self):
        out = []
        for w in self.widgets:
            v = w.get("1.0", "end-1c") if isinstance(w, tk.Text) else w.get()
            out.append(P.nfc(v.strip()))
        self.result = out
        self.destroy()


class SbnDialog(tk.Toplevel):
    """Kết quả dò Số biên nhận trên VBDLIS: TB ↔ dòng hồ sơ. Người dùng soát, đổi, rồi bấm Ghi."""
    COLS = [("TB", 60), ("Họ tên (chủ / người nộp)", 230), ("Kết quả", 90), ("Số biên nhận", 140),
            ("Bước trên VBDLIS", 170), ("Ghi chú", 380)]

    def __init__(self, app, matches: list, have: dict[str, str], total: int, who: str, dump: str, can_file: bool):
        super().__init__(app, bg=BG)
        self.app, self.order = app, [m.tb for m in matches]
        self.matches = {m.tb: m for m in matches}
        self.have = have                                   # TB → số biên nhận app đang giữ
        self.pick: dict[str, str] = {}
        self.rowof: dict[str, dict] = {}
        for m in matches:
            if m.result == sbn_match.SURE:
                self.pick[m.tb], self.rowof[m.tb] = m.sbn, m.row
        self.title("Dò số biên nhận trên VBDLIS (chỉ đọc)")
        self.transient(app)
        self.geometry(f"{px(1120)}x{px(580)}")
        top = ttk.Frame(self, padding=(12, 10, 12, 4))
        top.pack(fill="x")
        ttk.Label(top, wraplength=px(1080), foreground=MUTED, text=(
            f"Đã đọc {total} hồ sơ trong «Xử lý công việc» của tài khoản {who or '?'}. Ghép theo họ tên chủ / người nộp; "
            "trùng tên thì tách bằng số tờ_thửa. Dòng «chắc» đã chọn sẵn, các dòng khác bấm đúp để chọn. "
            "Soát kỹ trước khi Ghi: số sai thì bước 5 tác vụ sẽ mở nhầm hồ sơ.")).pack(anchor="w")
        frame, self.tv = _tree(self, self.COLS, height=18, stretch=("Ghi chú",))
        frame.pack(fill="both", expand=True, padx=12, pady=6)
        self.tv.tag_configure("ok", foreground=GREEN)
        self.tv.bind("<Double-1>", self._choose)
        self.tv.bind("<Return>", self._choose)
        bar = ttk.Frame(self, padding=(12, 4, 12, 10))
        bar.pack(fill="x")
        self.v_file = tk.BooleanVar(value=can_file)
        cb = ttk.Checkbutton(bar, text="Ghi cả vào cột «Số biên nhận» của file dữ liệu (ô trống, có sao lưu)",
                             variable=self.v_file)
        cb.pack(side="left")
        if not can_file:
            cb.state(["disabled"])
        if dump:
            ttk.Button(bar, text="Mở danh sách đã đọc", command=lambda: os.startfile(dump)).pack(side="left", padx=8)
        ttk.Button(bar, text="Huỷ", command=self.destroy).pack(side="right")
        ttk.Button(bar, text="✓ Ghi số đã chọn", command=self._ok).pack(side="right", padx=6)
        self.l_sum = ttk.Label(bar, foreground=MUTED)
        self.l_sum.pack(side="right", padx=8)
        self.bind("<Escape>", lambda e: self.destroy())
        self._paint()
        self.grab_set()

    def _paint(self):
        sel = self.tv.focus()
        self.tv.delete(*self.tv.get_children())
        for tb in self.order:
            m = self.matches[tb]
            v = self.pick.get(tb, "")
            row = self.rowof.get(tb)
            step = (row.get("stateTitle") or row.get("state") or "") if row else ""
            note = m.note
            if v and v != m.sbn:
                note = "chọn tay" + (f" · {note}" if note else "")
            if self.have.get(tb) and self.have[tb] != v:
                note = f"app đang giữ {self.have[tb]}" + (f" · {note}" if note else "")
            res = m.result if not v or v == m.sbn else "chọn tay"
            self.tv.insert("", "end", iid=tb, values=(tb, "; ".join(m.names), res, v, step, note),
                           tags=("ok",) if v else ("warn",))
        if sel and self.tv.exists(sel):
            self.tv.focus(sel)
            self.tv.selection_set(sel)
        self.l_sum.configure(text=f"Đã chọn {sum(1 for t in self.order if self.pick.get(t))}/{len(self.order)} TB")

    def _owner(self, sbn: str, me: str) -> str:
        return next((t for t, v in self.pick.items() if v == sbn and t != me), "")

    def _choose(self, e=None):
        tb = self.tv.focus()
        m = self.matches.get(tb)
        if m is None:
            return
        menu = tk.Menu(self, tearoff=0)
        for score, r in m.cands[:20]:
            sbn = P.norm(r.get("soBN", ""))
            own = self._owner(sbn, tb)
            menu.add_command(label=(f"{sbn_match.row_label(r)[:110]}  (điểm {score})"
                                    + (f"  ← đang chọn cho TB {own}" if own else "")),
                             command=lambda s=sbn, rr=r: self._set(tb, s, rr))
        if m.cands:
            menu.add_separator()
        menu.add_command(label="Nhập tay số biên nhận…", command=lambda: self._manual(tb))
        menu.add_command(label="Bỏ chọn (để trống)", command=lambda: self._set(tb, "", None))
        bb = self.tv.bbox(tb, "Số biên nhận") or (0, 0, 0, 0)
        try:
            menu.tk_popup(self.tv.winfo_rootx() + bb[0], self.tv.winfo_rooty() + bb[1] + bb[3])
        finally:
            menu.grab_release()

    def _set(self, tb: str, sbn: str, row):
        if sbn:
            self.pick[tb], self.rowof[tb] = sbn, row
        else:
            self.pick.pop(tb, None)
            self.rowof.pop(tb, None)
        self._paint()

    def _manual(self, tb: str):
        v = simpledialog.askstring("Số biên nhận", f"Số biên nhận của TB {tb} (15 chữ số, xem trên VBDLIS):",
                                   initialvalue=self.pick.get(tb, ""), parent=self)
        if v is None:
            return
        v = re.sub(r"\s+", "", v)
        if v and not P.sbn_hop_le(v):
            messagebox.showerror("Số biên nhận", f"«{v}» không đúng dạng số biên nhận (15 chữ số).", parent=self)
            return
        self._set(tb, v, None)

    def _ok(self):
        new = {tb: v for tb, v in self.pick.items() if v}
        final = dict(self.have)
        final.update(new)
        seen: dict[str, str] = {}
        for tb, v in final.items():
            if v in seen and (tb in new or seen[v] in new):    # trùng sẵn có từ trước (không do lần dò này) thì bỏ qua
                messagebox.showerror("Trùng số", f"TB {seen[v]} và TB {tb} cùng mang số {v}. Sửa lại trước khi ghi.",
                                     parent=self)
                return
            seen[v] = tb
        pick = {tb: v for tb, v in self.pick.items() if v and v != self.have.get(tb)}
        if not pick:
            messagebox.showinfo("Dò số biên nhận", "Không có số mới cần ghi.", parent=self)
            return
        over = [tb for tb in pick if self.have.get(tb)]
        if not messagebox.askyesno("Ghi số biên nhận", (
                f"Ghi {len(pick)} số biên nhận vào tiến độ app"
                + (" và file dữ liệu" if self.v_file.get() else "") + "?"
                + (f"\n\n{len(over)} TB đang có số khác sẽ bị thay: {', '.join(over[:10])}" if over else "")),
                parent=self):
            return
        if not self.app.apply_sbn(pick, self.v_file.get()):
            messagebox.showerror("Dò số biên nhận", "Chưa ghi được: app đang chạy hoặc chưa nạp dữ liệu. "
                                 "Dừng chạy rồi bấm Ghi lại.", parent=self)
            return
        self.destroy()


class ChromeProfileDialog(tk.Toplevel):
    """Chọn 1 hồ sơ Chrome thường (vd «VBDLIS 2») và luồng nhận. result = (thư mục, tên, luồng) hoặc None."""

    def __init__(self, master, profiles: list[tuple[str, str, str]], n: int, workers: int):
        super().__init__(master, bg=BG)
        self.result = None
        self.profiles = profiles
        self.title("Dùng hồ sơ Chrome có sẵn cho 1 luồng")
        self.transient(master)
        body = ttk.Frame(self, padding=12)
        body.pack(fill="both", expand=True)
        ttk.Label(body, wraplength=px(620), foreground=MUTED, text=(
            "Chép hồ sơ Chrome bạn đang dùng (cookie, trang đã mở…) sang hồ sơ riêng của 1 luồng. Bản gốc chỉ được đọc, "
            "không sửa. Phải ĐÓNG HẾT cửa sổ Chrome thường trước khi chép. Mật khẩu đã lưu không được chép.")).pack(anchor="w")
        frame, self.tv = _tree(body, [("Thư mục", 110), ("Tên hồ sơ", 200), ("Tài khoản Google", 260)], height=10)
        frame.pack(fill="both", expand=True, pady=8)
        for i, (d, name, user) in enumerate(profiles):
            self.tv.insert("", "end", iid=str(i), values=(d, name, user))
        if profiles:
            self.tv.selection_set("0")
            self.tv.focus("0")
        self.tv.bind("<Double-1>", lambda e: self._ok())
        row = ttk.Frame(body)
        row.pack(fill="x")
        ttk.Label(row, text="Chép vào luồng:").pack(side="left")
        self.v_n = tk.IntVar(value=max(1, min(n, workers)))
        ttk.Spinbox(row, from_=1, to=max(1, workers), width=5, textvariable=self.v_n).pack(side="left", padx=6)
        ttk.Button(row, text="Huỷ", command=self.destroy).pack(side="right")
        ttk.Button(row, text="✓ Chép", command=self._ok).pack(side="right", padx=6)
        self.bind("<Escape>", lambda e: self.destroy())
        self.grab_set()
        self.wait_window(self)

    def _ok(self):
        sel = self.tv.selection()
        try:
            n = int(self.v_n.get())
        except (tk.TclError, ValueError):
            return
        if not sel or n < 1:
            return
        d, name, _user = self.profiles[int(sel[0])]
        self.result = (d, name, n)
        self.destroy()


class DataEditor(tk.Toplevel):
    """Cửa sổ Thêm / Sửa / Xoá dữ liệu của file đang nạp; Lưu = ghi lại chính file (có sao lưu) rồi kiểm tra lại."""

    def __init__(self, app: "App", path: str, only_tb: str = ""):
        t = excel_io.read_table(path)               # ValueError → nơi gọi báo (đọc trước để lỗi không để lại cửa sổ trống)
        super().__init__(app, bg=BG)
        self.app, self.dirty, self.t = app, False, t
        self.title("Sửa dữ liệu – " + os.path.basename(path))
        self.geometry("1180x620")
        self.minsize(820, 420)
        self.protocol("WM_DELETE_WINDOW", self._close)
        self.bind("<Escape>", lambda e: self._close())

        top = ttk.Frame(self, padding=(10, 8, 10, 4))
        top.pack(fill="x")
        kind = ("dạng dọc – mỗi dòng là Người nộp / Chủ N / Thửa N" if self.t.long
                else "mỗi TB một dòng (dòng để trống TB = dòng nối tiếp của TB trên)")
        ttk.Label(top, text=f"{_short(path, 60)}   ·   {kind}", foreground=MUTED).pack(side="left")
        self.v_q = tk.StringVar(value=only_tb)
        e = ttk.Entry(top, textvariable=self.v_q, width=18)
        e.pack(side="right", padx=(4, 0))
        ttk.Label(top, text="Lọc TB / chữ:").pack(side="right")
        e.bind("<Escape>", lambda ev: (self.v_q.set(""), "break")[1])
        self.v_q.trace_add("write", lambda *a: self._fill())

        bar = ttk.Frame(self, padding=(10, 0, 10, 6))
        bar.pack(fill="x")
        self.ctrls = []
        for text, cmd, tip in (
                ("➕ Thêm TB mới", self._add_tb, "Thêm khung 1 TB mới (Người nộp, Chủ 1, Thửa 1) rồi sửa từng dòng"),
                ("➕ Thêm dòng", self._add_row, "Thêm 1 dòng vào TB đang chọn (Chủ / Thửa tiếp theo)"),
                ("✎ Sửa dòng", self._edit_row, "Sửa dòng đang chọn (hoặc nháy đúp vào dòng)"),
                ("🗑 Xoá dòng", self._del_rows, "Xoá các dòng đang chọn (giữ Ctrl/Shift để chọn nhiều)"),
                ("🗑 Xoá cả TB", self._del_tb, "Xoá mọi dòng của TB đang chọn"),
                ("📥 Nạp thêm CSV / Excel…", self._import, "Thêm các dòng của file CSV/Excel khác vào cuối file này")):
            b = ttk.Button(bar, text=text, command=cmd)
            b.pack(side="left", padx=(0, 4))
            _Tip.set(b, tip)
            self.ctrls.append(b)
        self.b_save = ttk.Button(bar, text="💾 Lưu & kiểm tra lại", style="Run.TButton", command=self._save)
        self.b_save.pack(side="right")
        _Tip.set(self.b_save, "Ghi vào chính file (bản cũ được sao lưu trong thư mục dữ liệu app\\sao-luu) "
                              "rồi nạp lại để kiểm tra")
        self.l_info = ttk.Label(bar, text="", foreground=MUTED)
        self.l_info.pack(side="right", padx=8)

        f = ttk.Frame(self, padding=(10, 0, 10, 10))
        f.pack(fill="both", expand=True)
        cols = ["#"] + [f"c{i}" for i in range(len(self.t.header))]
        tv = self.tv = ttk.Treeview(f, columns=cols, show="headings", selectmode="extended")
        tv.heading("#", text="Hàng", anchor="w")
        tv.column("#", width=px(56), stretch=False)
        wide = {"chu": 260, "thua": 200, "dia_chi": 220, "ho_ten": 170, "file": 200, "ghi_chu": 140}
        key_of = {v - 1: k for k, v in self.t.cols.items()}
        for i, name in enumerate(self.t.header):
            tv.heading(f"c{i}", text=name, anchor="w")
            tv.column(f"c{i}", width=px(wide.get(key_of.get(i, ""), 90)), stretch=False, anchor="w")
        sy = ttk.Scrollbar(f, orient="vertical", command=tv.yview)
        sx = ttk.Scrollbar(f, orient="horizontal", command=tv.xview)
        tv.configure(yscrollcommand=sy.set, xscrollcommand=sx.set)
        tv.grid(row=0, column=0, sticky="nsew")
        sy.grid(row=0, column=1, sticky="ns")
        sx.grid(row=1, column=0, sticky="ew")
        f.rowconfigure(0, weight=1)
        f.columnconfigure(0, weight=1)
        tv.tag_configure("new", background=SOFT[GREEN])
        tv.tag_configure("edit", background=SOFT[AMBER])
        tv.tag_configure("first", font=(F, 9, "bold"))
        tv.bind("<Double-1>", lambda e: self._edit_row() if tv.identify_row(e.y) else None)
        tv.bind("<Delete>", lambda e: self._del_rows())
        tv.bind("<Return>", lambda e: self._edit_row())
        self._fill()

    # ---- hiển thị
    def _fill(self, keep: list[int] | None = None):
        tv, t = self.tv, self.t
        sel = keep if keep is not None else self._sel()
        tv.delete(*tv.get_children())
        q = P.norm(self.v_q.get())
        prev_tb = None
        for i, r in enumerate(t.rows):
            tb = t.tb_of(i)
            if q and not (q == P.norm(tb) or q in P.norm(" ".join(r))):
                continue
            tags = ["new"] if t.src[i] == 0 else (["edit"] if t.changed(i) else [])
            if tb != prev_tb:
                tags.append("first")
            prev_tb = tb
            tv.insert("", "end", iid=str(i), values=[t.src[i] or "mới"] + [c.replace("\n", " ⏎ ") for c in r],
                      tags=tags)
        for i in sel:
            if tv.exists(str(i)):
                tv.selection_add(str(i))
                tv.see(str(i))
        n_new = sum(1 for s in t.src if s == 0)
        n_edit = sum(1 for i in range(len(t.rows)) if t.src[i] and t.changed(i))
        self.l_info.configure(text=f"{len(t.tbs())} TB · {len(t.rows)} dòng"
                                   + (f" · {n_new} mới · {n_edit} sửa – chưa lưu" if self.dirty else ""))
        self.title(("● " if self.dirty else "") + "Sửa dữ liệu – " + os.path.basename(t.path))

    def _sel(self) -> list[int]:
        return sorted(int(x) for x in self.tv.selection())

    def _changed(self, keep: list[int] | None = None):
        self.dirty = True
        self._fill(keep)

    def _warn_ran(self, tbs) -> bool:
        """TB đã chạy trên VBDLIS: sửa/xoá ở đây không đổi gì trên VBDLIS → hỏi lại."""
        ran = []
        for tb in tbs:
            h = self.app._hoso(tb)
            if h and (h.so_bien_nhan or (h.status or ST_CHUA) not in (ST_CHUA, ST_CHO)):
                ran.append(tb)
        if not ran:
            return True
        return messagebox.askyesno(
            "TB đã chạy", f"TB {', '.join(ran[:8])} đã chạy/có Số biên nhận trên VBDLIS.\n"
                          "Sửa hay xoá ở đây KHÔNG sửa hồ sơ trên VBDLIS. Vẫn làm?", parent=self)

    # ---- thao tác
    def _add_tb(self):
        tbs = self.t.tbs()
        nums = [int(x) for x in tbs if x.isdigit()]
        tb = simpledialog.askstring("Thêm TB mới", "Số TB mới:", parent=self,
                                    initialvalue=str(max(nums) + 1) if nums else "")
        tb = P.clean_tb(tb or "")
        if not tb:
            return
        if tb in tbs:
            messagebox.showwarning("Trùng TB", f"TB {tb} đã có trong file – chọn TB đó rồi bấm «Thêm dòng».", parent=self)
            return
        dc = ""
        sel = self._sel()
        if sel:
            dc = self.t.get(self.t.rows[sel[0]], "dia_chi")
        new = self.t.new_tb_rows(tb, dc)
        k = 1 if self.t.long and len(new) > 1 else 0   # dạng dọc: sửa ngay dòng Chủ 1
        r = RowDialog(self, self.t, new[k], f"Thêm TB mới – TB {tb}").result
        if r is None:                    # bấm Huỷ → không thêm gì
            return
        new[k] = r
        start = len(self.t.rows)
        self.t.rows.extend(new)
        self.t.src.extend([0] * len(new))
        self.v_q.set("")
        self._changed([start + k])

    def _add_row(self):
        t, sel = self.t, self._sel()
        if not sel:
            if not t.rows:
                return self._add_tb()
            messagebox.showinfo("Thêm dòng", "Chọn 1 dòng của TB cần thêm (hoặc bấm «Thêm TB mới»).", parent=self)
            return
        tb = t.tb_of(sel[-1])
        base = t.rows[sel[-1]]
        row = t.blank()
        for key in ("tb", "dia_chi"):
            i = t.col(key)
            if i is not None:
                row[i] = t.get(base, key)
        if t.long and t.col("dong") is not None:
            cur = P.norm(t.get(base, "dong"))
            row[t.col("dong")] = t.next_dong(tb, "Thửa" if cur.startswith("thua") else "Chủ")
        r = RowDialog(self, t, row, f"Thêm dòng – TB {tb}").result
        if r is None:
            return
        pos = (t.rows_of_tb(tb) or [sel[-1]])[-1] + 1
        t.rows.insert(pos, r)
        t.src.insert(pos, 0)
        self.v_q.set("")                 # bỏ lọc để thấy dòng vừa thêm
        self._changed([pos])

    def _edit_row(self):
        sel = self._sel()
        if not sel:
            return
        i = sel[0]
        if not self._warn_ran([self.t.tb_of(i)]):
            return
        r = RowDialog(self, self.t, self.t.rows[i], f"Sửa dòng – TB {self.t.tb_of(i)}"
                                                     + (f" (hàng {self.t.src[i]})" if self.t.src[i] else "")).result
        if r is not None and r != self.t.rows[i]:
            self.t.rows[i] = r
            self._changed([i])

    def _drop(self, idx: list[int]):
        for i in sorted(idx, reverse=True):
            del self.t.rows[i]
            del self.t.src[i]
        self._changed([])

    def _del_rows(self):
        sel = self._sel()
        if not sel:
            return
        tbs = {self.t.tb_of(i) for i in sel}
        if not self._warn_ran(tbs):
            return
        if messagebox.askyesno("Xoá dòng", f"Xoá {len(sel)} dòng đang chọn (TB {', '.join(sorted(tbs))[:80]})?\n"
                                           "Chỉ ghi vào file khi bấm Lưu.", parent=self):
            self._drop(sel)

    def _del_tb(self):
        sel = self._sel()
        if not sel:
            return
        tbs = sorted({self.t.tb_of(i) for i in sel} - {""})
        if not tbs or not self._warn_ran(tbs):
            return
        idx = sorted({j for tb in tbs for j in self.t.rows_of_tb(tb)})
        if messagebox.askyesno("Xoá TB", f"Xoá TB {', '.join(tbs)} ({len(idx)} dòng)?\nChỉ ghi vào file khi bấm Lưu.",
                               parent=self):
            self._drop(idx)

    def _import(self):
        p = filedialog.askopenfilename(parent=self, title="Chọn file CSV / Excel để nạp thêm",
                                       filetypes=[("CSV / Excel", "*.csv *.xlsx *.xlsm"), ("Tất cả", "*.*")])
        if not p:
            return
        if os.path.normcase(os.path.abspath(p)) == os.path.normcase(os.path.abspath(self.t.path)):
            messagebox.showwarning("Nạp thêm", "Đây chính là file đang sửa.", parent=self)
            return
        try:
            plan = excel_io.prepare_import(self.t, p)
        except ValueError as e:
            messagebox.showerror("Nạp thêm", str(e), parent=self)
            return
        if not plan["rows"]:
            messagebox.showinfo("Nạp thêm", "File không có dòng dữ liệu nào.", parent=self)
            return
        msg = f"Thêm {len(plan['rows'])} dòng của {len(plan['tbs'])} TB từ {os.path.basename(p)}."
        if plan["dup_tbs"]:
            msg += (f"\n\n⚠ TB đã có sẵn: {', '.join(plan['dup_tbs'][:12])}"
                    + (" – các dòng sẽ GỘP vào TB đó (thêm chủ/thửa)." if self.t.long else " – sẽ bị báo trùng TB."))
        if plan["skipped_cols"]:
            msg += f"\n\nBỏ qua cột không có trong file đang sửa: {', '.join(plan['skipped_cols'][:12])}"
        if not messagebox.askyesno("Nạp thêm", msg + "\n\nTiếp tục?", parent=self):
            return
        start = len(self.t.rows)
        self.t.rows.extend(plan["rows"])
        self.t.src.extend([0] * len(plan["rows"]))
        self.v_q.set("")
        self._changed(list(range(start, len(self.t.rows))))

    def _save(self) -> bool:
        if self.app._running():
            messagebox.showwarning("Đang chạy", "Dừng chạy trước khi lưu dữ liệu.", parent=self)
            return False
        if not self.dirty:
            return True
        try:
            bak = excel_io.write_table(self.t)
        except (ValueError, OSError) as e:
            messagebox.showerror("Không lưu được", str(e), parent=self)
            return False
        self.dirty = False
        self.app.log_line("ℹ", f"Đã lưu dữ liệu vào {os.path.basename(self.t.path)} (bản cũ: {bak})")
        if not self.app.ds or os.path.normcase(self.app.ds.path) == os.path.normcase(self.t.path):
            self.app.load_file(self.t.path)
        self._fill()
        return True

    def _close(self):
        if self.dirty:
            a = messagebox.askyesnocancel("Chưa lưu", "Lưu các thay đổi vào file trước khi đóng?", parent=self)
            if a is None or (a and not self._save()):
                return
        self.app.editor = None
        self.destroy()


# ====================================================================== cửa sổ chính

LEVEL_NAME = {BLOCK: "⛔ Lỗi cứng", FIX: "🔧 Chuẩn hóa", WARN: "⚠ Cảnh báo"}
LEVEL_ORDER = {BLOCK: 0, WARN: 1, FIX: 2}
ROW_TAG = {"xong": "ok", "do": "mid", "loi": "err", "kiemtay": "manual", "dang": "running", "hoan": "paused"}
ROW_BG = {"ok": "#E8F5E9", "mid": "#FFFDE7", "err": "#FFEBEE", "manual": "#FFF3E0", "running": "#E3F2FD",
          "paused": "#ECEFF1"}
CHIPS = [("all", "Tất cả"), ("chua", "Chưa chạy"), ("do", "Dở dang"), ("xong", "✓ Xong"), ("hoan", "⏸ Hoãn"),
         ("kiemtay", "Cần kiểm tra tay"), ("excel", "Lỗi Excel"), ("chay", "Lỗi lúc chạy")]
CHIP_HINT = {"chua": "Chưa chạy lần nào (không tính TB lỗi Excel)",
             "xong": "Đã trả kết quả – app không chạy nữa",
             "hoan": "Bạn đặt ⏸ Tạm hoãn – app không chạy tới khi đổi trạng thái",
             "do": "Đã nhập một phần (○ tiếp nhận / ◐ chuyển LĐ / ◇ chạy thử) – lượt sau làm tiếp",
             "kiemtay": "Đã bấm nút không hoàn tác được mà chưa thấy xác nhận – kiểm tra tay trên VBDLIS",
             "excel": "Sai/thiếu dữ liệu Excel – app bỏ qua, không nhập",
             "chay": "Lỗi trong lúc chạy (hết giờ chờ, mất phiên…)"}
_TB_PREFIX = re.compile(r"^TB [^:]{1,24}: ")


def _strip_tb(text: str) -> str:
    return _TB_PREFIX.sub("", text or "")


def _files_missing(h: HoSo) -> list[str]:
    """Nhãn file còn thiếu của TB theo đúng luật Bắc Lũng mà app dùng khi chạy (parsing.chon_file: Đơn đăng ký +
    Thông báo từng thửa; Giấy tờ không bắt buộc) – v44 thay cho kiểu Việt Yên «đủ DDK + TBXN»."""
    try:
        return list(P.chon_file(h.files, h.thua).get("thieu") or [])
    except Exception:                       # dữ liệu dở (thửa thiếu khoá…) – coi như chưa đủ
        return ["?"]


def _files_ok(h: HoSo) -> bool:
    """TB đủ file và không có lỗi file chặn (P…: đường dẫn dài, không thấy file, nhầm số biên nhận…)."""
    return not _files_missing(h) and not any(i.code.startswith("P") and i.level == BLOCK for i in h.issues)


def _preview_full(files: list[dict]) -> bool:
    """Xem trước thư mục khi chưa nạp Excel (chưa biết thửa): có Đơn đăng ký và ít nhất 1 Thông báo (TBT / TBXN)."""
    kinds = {f.get("kind") for f in files}
    return "DDK" in kinds and bool(kinds & {"TBT", "TBXN"})


# Ô «Trạng thái» của TB (như tiện ích): app tự ghi khi chạy, người dùng sửa khi đã làm tay trên VBDLIS
STATUS_OPTS = [("chua", "○ Chưa làm"), ("tn", "○ Đã tiếp nhận (còn Nhập đơn)"),
               ("ld", "◐ Đã chuyển LĐ (còn 5 tác vụ)"), ("xong", "✓ Xong (đã trả kết quả)"),
               ("hoan", "⏸ Tạm hoãn"), ("redo", "↺ Làm lại từ Tiếp nhận (xoá lịch sử)")]
KEY_LEVEL = {"chua": 0, "tn": 1, "ld": 2, "xong": 3}
LEVEL_KEY = {v: k for k, v in KEY_LEVEL.items()}
LEVEL_DONE = {0: "", 1: ST_TIEPNHAN, 2: ST_CHUYENLD, 3: ST_XONG}


def _chip_ok(key: str, h: HoSo) -> bool:
    b = bucket(h)
    st = h.status or ST_CHUA
    if key == "chua":
        return b == "chua" and not h.blocked
    if key == "do":
        return b == "do"
    if key in ("kiemtay", "xong", "hoan"):
        return b == key
    if key == "excel":
        return h.blocked
    if key == "chay":
        return st.startswith("✗") and not h.blocked
    return True


def _tb_key(tb: str):
    return (0, int(tb), "") if str(tb).isdigit() else (1, 0, str(tb))


class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.logfile = _setup_logging()
        self.settings = config.load_settings()
        self.title("VBDLIS Tự Động – Bắc Lũng")
        sw, sh = self.winfo_screenwidth(), self.winfo_screenheight()
        w, h = min(1600, sw - 40), min(950, sh - 90)
        self.geometry(f"{w}x{h}+{max(0, (sw - w) // 2)}+{max(0, (sh - h) // 2 - 20)}")
        self.minsize(min(1200, w), min(700, h))
        self.configure(bg=BG)
        self.events: queue.Queue = queue.Queue()
        self.ds: Dataset | None = None
        self.store: StateStore | None = None
        self.engine: Engine | None = None
        self.editor: DataEditor | None = None
        self.sessions: dict[int, tuple[str, str]] = {}   # n → (trạng thái, mô tả)
        self.workers_state: dict[int, tuple[str, str, str]] = {}   # n → (trạng thái, TB, ghi chú)
        self.hidden: dict[int, bool] = {}                # n → đã ẩn cửa sổ Chrome (theo lệnh của app)
        self.w_since: dict[int, datetime] = {}           # n → lúc luồng bắt đầu TB hiện tại
        self._win_sem = threading.Semaphore(8)           # ẩn/hiện / xếp cửa sổ hàng loạt: tối đa 8 luồng cùng lúc
        self._al_busy: set[int] = set()                  # luồng đang tự đăng nhập (không cho dò 5 s/lần ghi đè)
        self._otp = ("", 0.0)                            # (mã, lúc gõ) – chỉ trong bộ nhớ
        self._otp_tried: dict[int, set] = collections.defaultdict(set)
        self._hud_last: dict[int, tuple] = {}            # n → (nội dung khung tiến độ, lúc đẩy)
        self._hud_busy = False
        self.checked: set[str] = set()                   # TB tick ở cột □
        self.login_dlg: LoginDialog | None = None
        self.detail: DetailWindow | None = None
        self.logwin: LogWindow | None = None
        self.log_lines: collections.deque = collections.deque(maxlen=3000)
        self.selected_tb = ""
        self.filter = "all"
        self.prog = (0, 0)          # (xong, tổng) lượt đang chạy
        self.run_t0 = 0.0
        self.scan_info: dict = {}
        self._dir_preview_cache: tuple[str, dict] = ("", {})
        self._tab_dirty = True
        self._top_sash: int | None = None
        global _K
        _K = max(1.0, self.winfo_fpixels("1i") / 96.0)
        _install_glyph_fix()
        self._style()
        self._build()
        self._fill_grid()
        self._paint_workers()
        self._refresh()
        self._fill_tab()
        self.protocol("WM_DELETE_WINDOW", self._on_close)
        self.bind_all("<MouseWheel>", self._wheel)
        self.after(150, self._pump)
        self.after(500, self._poll_chrome)
        self.after(1000, self._tick)
        self.after(2000, self._hud_tick)
        self.after(60, self._init_sashes)

    # ------------------------------------------------------------------ dựng giao diện
    def _style(self):
        st = ttk.Style(self)
        st.theme_use("clam")
        self.option_add("*Font", (F, 9))
        self.option_add("*TLabel.font", "")   # ttk.Label lấy font theo style (Val.TLabel in đậm)
        self.option_add("*Menu.font", (F, 9))
        st.configure(".", background=BG, foreground=INK, font=(F, 9))
        st.configure("Treeview", rowheight=px(22), background=CARD, fieldbackground=CARD, bordercolor=LINE, font=(F, 9))
        st.configure("Treeview.Heading", background="#f5f4f1", foreground=INK, font=(F, 9), relief="flat",
                     bordercolor="#c5c1b8")
        st.map("Treeview", background=[("selected", HEAD)], foreground=[("selected", "white")])
        st.configure("TLabelframe", background=BG, bordercolor=LINE, labeloutside=False, labelmargins=(8, 0, 8, 0))
        st.configure("TLabelframe.Label", background=BG, foreground=INK, font=(F, 9))
        st.configure("Val.TLabel", font=(F, 12, "bold"))
        st.configure("ValSm.TLabel", font=(F, 9, "bold"))
        st.configure("Run.TButton", font=(F, 10, "bold"), padding=(6, 4))
        st.configure("TButton", padding=(6, 2), background="#ecebe8", bordercolor=LINE)
        # width=0: chip co theo chữ (clam đặt TButton -width -11 → chip ngắn cũng rộng ~11 ký tự, hàng lọc dài gấp đôi)
        st.configure("Chip.TButton", padding=(6, 1), width=0)
        st.configure("ChipOn.TButton", padding=(6, 1), width=0, background=HEAD, foreground="white")
        st.map("ChipOn.TButton", background=[("active", "#3d5a73")], foreground=[("active", "white")])
        st.configure("TNotebook", background=BG)
        st.configure("TNotebook.Tab", padding=(12, 3))
        st.configure("TEntry", fieldbackground=CARD)
        st.configure("Horizontal.TProgressbar", thickness=14, troughcolor="#e8e6e1", background=GREEN,
                     lightcolor=GREEN, darkcolor=GREEN, bordercolor=LINE)
        # ô tick kiểu Windows: nền xanh + dấu ✓ trắng (clam mặc định vẽ dấu ×)
        s = px(13)
        self._img = {k: _box_img(self, s, *a) for k, a in {
            "off": ("#ffffff", "#8a8a8a", None), "on": ("#1976D2", "#1976D2", "#ffffff"),
            "off_dis": ("#ecebe8", "#c5c1b8", None), "on_dis": ("#9fb7cf", "#9fb7cf", "#ffffff")}.items()}
        try:
            st.element_create("Box.indicator", "image", self._img["off"],
                              ("selected", "disabled", self._img["on_dis"]), ("disabled", self._img["off_dis"]),
                              ("selected", self._img["on"]), sticky="")
        except tk.TclError:
            pass
        st.layout("TCheckbutton", [("Checkbutton.padding", {"sticky": "nswe", "children": [
            ("Box.indicator", {"side": "left", "sticky": ""}),
            ("Checkbutton.focus", {"side": "left", "sticky": "w", "children": [
                ("Checkbutton.label", {"sticky": "nswe"})]})]})])
        st.configure("Dim.TCheckbutton", foreground="#8a8a8a")   # v44: ô «3.» mờ khi chưa gán thư mục Thông báo
        st.configure("Flash.TLabelframe", background=BG, bordercolor=BLUE)   # v44: bấm 1 bước → nháy hộp tương ứng
        st.configure("Flash.TLabelframe.Label", background=BG, foreground=BLUE, font=(F, 9, "bold"))
        st.layout("Treeview.Item", [("Treeitem.padding", {"sticky": "nswe", "children": [
            ("Treeitem.image", {"side": "left", "sticky": ""}),
            ("Treeitem.focus", {"side": "left", "sticky": "", "children": [
                ("Treeitem.text", {"side": "left", "sticky": ""})]})]})])

    def _build(self):
        self._build_menu()
        self._build_status()
        # v44: thanh 4 bước «1. Cài đặt › 2. Dữ liệu › 3. Chạy › 4. Kết quả» + «Tiếp theo» nằm ngang đầu cửa sổ
        # (kiểu trình cài đặt Windows) – luôn thấy, không chiếm chỗ của khung bên phải
        head = ttk.Frame(self)
        head.pack(fill="x", padx=6, pady=(6, 0))
        self._build_stepper(head)
        # v44: khung bên phải (1. Đăng nhập · 2. Dữ liệu · 3. Chạy · Điều khiển) chạy SUỐT chiều cao, cạnh cả 3 tầng
        # (tab · bảng dữ liệu · thông báo / nhật ký). Trước đây nó nằm trong tầng trên nên hộp «3. Chạy» bị cắt.
        body = ttk.Frame(self)
        body.pack(fill="both", expand=True, padx=6, pady=(4, 0))
        self._side_wrap = ttk.Frame(body)
        self._side_wrap.pack(side="right", fill="y", padx=(6, 0))
        self.pw = ttk.PanedWindow(body, orient="vertical")
        self.pw.pack(side="left", fill="both", expand=True)
        self.top, self.mid, self.bot = ttk.Frame(self.pw), ttk.Frame(self.pw), ttk.Frame(self.pw)
        self.pw.add(self.top, weight=5)
        self.pw.add(self.mid, weight=3)
        self.pw.add(self.bot, weight=2)
        self._build_top(self.top)
        self._build_mid(self.mid)
        self.b_collapse.pack_forget()   # v44: bỏ nút «▲ Thu gọn trên» (kéo thanh chia để thu gọn) – giữ nút & hàm
        self._build_bot(self.bot)

    def _init_sashes(self):
        h = self.pw.winfo_height()
        if h < 200:
            self.after(100, self._init_sashes)
            return
        # v44: tầng trên chỉ còn các tab – nhường chỗ cho bảng dữ liệu; cửa sổ thấp (màn 1366×768, phóng to chữ)
        # nhường thêm cho bảng (tab phía trên vẫn cuộn được, thanh chia vẫn kéo được)
        low = h < 800
        self.pw.sashpos(0, int(h * (0.30 if low else 0.40)))
        self.pw.sashpos(1, int(h * (0.80 if low else 0.78)))

    def _toggle_top(self):
        """Không dùng từ v44 (nút «▲ Thu gọn trên» đã ẩn khỏi giao diện) – giữ lại."""
        if self._top_sash is None:
            self._top_sash = self.pw.sashpos(0)
            self.pw.sashpos(0, 0)
            self.b_collapse.configure(text="▼ Mở rộng trên")
        else:
            self.pw.sashpos(0, self._top_sash)
            self._top_sash = None
            self.b_collapse.configure(text="▲ Thu gọn trên")

    def _wheel(self, e):
        """Lăn chuột: Treeview/Text tự cuộn; còn lại cuộn khung ScrollFrame gần nhất (thanh bên, tab Cài đặt)."""
        try:
            w = self.winfo_containing(e.x_root, e.y_root)
        except (KeyError, tk.TclError):
            return
        while w is not None:
            if isinstance(w, (ttk.Treeview, tk.Text, ttk.Combobox, ttk.Spinbox)):
                return
            if isinstance(w, ScrollFrame):
                if w.sb.winfo_ismapped():
                    w.canvas.yview_scroll(int(-e.delta / 120) or (-1 if e.delta > 0 else 1), "units")
                return
            w = getattr(w, "master", None)

    def _build_menu(self):
        m = tk.Menu(self)
        f = tk.Menu(m, tearoff=0)
        f.add_command(label="Chọn file Excel…", accelerator="Ctrl+O", command=self._load)
        f.add_command(label="Chọn thư mục Thông báo (file ký số)…", command=self._pick_dir)
        f.add_command(label="Kiểm tra / Nạp lại", command=self._reload)
        f.add_separator()
        f.add_command(label="Sửa dữ liệu (thêm / sửa / xoá, nạp thêm CSV)…", accelerator="Ctrl+E",
                      command=self.open_editor)
        f.add_command(label="Tạo file dữ liệu mới (Excel / CSV)…", command=self._new_data_file)
        f.add_separator()
        f.add_command(label="Tạo file Excel mẫu (dữ liệu giả)…", command=self._make_sample)
        f.add_command(label="Mở thư mục dữ liệu app", command=lambda: os.startfile(config.data_dir()))
        f.add_command(label="Mở file nhật ký", command=lambda: os.startfile(self.logfile))
        f.add_separator()
        f.add_command(label="Quên tiến độ của file đang nạp…", command=self._forget_state)
        f.add_separator()
        f.add_command(label="Thoát", command=self._on_close)
        m.add_cascade(label="Tệp", menu=f)
        r = tk.Menu(m, tearoff=0)
        r.add_command(label="Chạy", accelerator="F5", command=self._run_click)
        r.add_command(label="Tạm dừng / Chạy tiếp", command=self._pause)
        r.add_command(label="Dừng an toàn", command=self._stop)
        r.add_command(label="Chạy ở màn hình đang mở trên Chrome (chạy lẻ 1 bước)…", command=self.run_here_ui)
        r.add_separator()
        r.add_command(label="Dò số biên nhận trên VBDLIS (chỉ đọc)…", command=self.find_sbn_ui)
        sm = tk.Menu(r, tearoff=0)
        for key, label in STATUS_OPTS:
            sm.add_command(label=label, command=lambda k=key: self.set_status(self._tbs_for_status(), k))
        r.add_cascade(label="Đặt trạng thái (TB đã tick, hoặc TB đang chọn)", menu=sm)
        m.add_cascade(label="Chạy", menu=r)
        v = tk.Menu(m, tearoff=0)
        v.add_command(label="Nhật ký chạy", command=self._open_log)
        v.add_command(label="Chi tiết TB…", accelerator="Enter", command=self._open_detail)
        v.add_command(label="Đăng nhập…", command=self._open_login)
        v.add_command(label="Luồng & đăng nhập", command=lambda: self.nb.select(self.tab_workers))
        v.add_separator()
        v.add_command(label="Cài đặt", command=self._open_settings)
        m.add_cascade(label="Xem", menu=v)
        # Nâng cao: việc hiếm dùng – để khỏi rối các bước chính ① Cài đặt → ② Dữ liệu → ③ Chạy → ④ Kết quả
        a = tk.Menu(m, tearoff=0)
        a.add_command(label="Dùng hồ sơ Chrome có sẵn cho 1 luồng…", command=self.import_profile_ui)
        a.add_command(label="Cầu dao lỗi liên tiếp (W-5TB-LIEN)…", command=self._show_breaker)
        m.add_cascade(label="Nâng cao", menu=a)
        self.configure(menu=m)
        self.bind_all("<Control-o>", lambda e: self._load())
        self.bind_all("<Control-e>", lambda e: self.open_editor())
        self.bind_all("<F5>", lambda e: self._run_click())

    # ---- tầng trên: tab dữ liệu + thanh bên
    def _build_top(self, p):
        self.side_ctrls: list = []
        self._worker_ctrls: list = []
        self.v_workers = tk.StringVar(value=str(self.settings.workers))
        self.v_chi_luong = tk.StringVar(value=self.settings.chi_luong)
        self.v_login_mode = tk.StringVar(value=self.settings.login_mode)
        self.v_profiles_show = tk.StringVar(value=config.profiles_root(self.settings))
        self.v_dir = tk.StringVar(value=self.settings.scan_dir or "")
        self.v_dir_hint = tk.StringVar()
        self._dir_hint_labels: list[ttk.Label] = []
        self._dir_clear_btns: list[ttk.Button] = []
        self._dir_open_btns: list[ttk.Button] = []
        wrap = getattr(self, "_side_wrap", None)
        if wrap is None:         # dựng tầng trên riêng (không qua _build): thanh bên nằm trong tầng trên như bản cũ
            wrap = ttk.Frame(p)
            wrap.pack(side="right", fill="y", padx=(6, 0))
        self.side_fixed = ttk.Frame(wrap)
        self.side_fixed.pack(side="bottom", fill="x")
        # thanh 4 bước (1. Cài đặt → 2. Dữ liệu → 3. Chạy → 4. Kết quả) dựng ở _build, ngang đầu cửa sổ
        self.side = ScrollFrame(wrap, width=px(292))
        self.side.pack(side="top", fill="both", expand=True)
        self.nb = ttk.Notebook(p)
        self.nb.pack(side="left", fill="both", expand=True)
        self._build_tab_overview()
        self._build_tab_workers()
        # v44: bỏ 3 tab Biên nhận / Chủ sử dụng / Thửa đất khỏi Notebook (cùng nội dung đã có ở «Chi tiết TB…» và
        # «Sửa dữ liệu») – giữ hàm dựng _data_tab / _fill_bn / _fill_chu / _fill_thua, chỉ ngừng gọi
        self.t_bn = self.t_chu = self.t_thua = None
        self.t_gt = self._data_tab(
            "Giấy tờ",
            ["TB đủ Đơn + Thông báo", "TB thiếu file", "Đường dẫn dài (P03)", "Lỗi file"],
            [("Số TB", 70), ("Loại hồ sơ quét", 160), ("Đường dẫn", 520), ("Kiểm tra", 200)], ("Đường dẫn",),
            ["Giai đoạn 3 (Hoàn tất)", "Đã trả hồ sơ (✓)", "Cần kiểm tra tay (⚠)"], None, None,
            top_builder=self._build_gt_dir_info)
        self.t_gt["tv"].bind("<Double-1>", self._gt_double)
        _Tip.set(self.t_gt["tv"], "Bấm đúp một dòng có đường dẫn hợp lệ để mở file PDF")
        sf = ScrollFrame(self.nb)
        self.settings_panel = SettingsPanel(sf.inner, self)
        self.settings_panel.pack(fill="both", expand=True)
        self.nb.add(sf, text="Cài đặt")
        self.tab_settings = sf
        self.nb.bind("<<NotebookTabChanged>>", lambda e: self._fill_tab())
        self._build_side(self.side.inner)

    def _build_top_v43_tabs(self):
        """Không dùng từ v44 – giữ lại: 3 tab dữ liệu Biên nhận / Chủ sử dụng / Thửa đất của bản trước."""
        self.t_bn = self._data_tab(
            "Biên nhận",
            ["Quy trình", "Hợp lệ SBN", "Trùng SBN (T06)", "Đã tiếp nhận (○)"],
            [("Số TB", 70), ("Số biên nhận", 230), ("Địa chỉ tài sản (1c TBXN)", 360), ("Người nộp", 220)],
            ("Địa chỉ tài sản (1c TBXN)",),
            ["Đã chuyển LĐ (◐)", "Đã trả hồ sơ (✓)", "Lỗi biên nhận"],
            [("Số TB", 70), ("Mốc không đảo ngược (⚠)", 220), ("Đã bấm", 140), ("Đã xác nhận", 140),
             ("Ghi chú StateStore", 360)], ("Ghi chú StateStore",))
        self.t_chu = self._data_tab(
            "Chủ sử dụng",
            ["Tổng số chủ", "CCCD 12 số", "Tự thêm số 0 (C04)", "Lỗi chủ"],
            [("Số TB", 70), ("#", 34), ("Họ và tên", 200), ("Số giấy tờ", 120), ("Năm sinh", 70),
             ("Giới tính", 70), ("Địa chỉ", 380)], ("Địa chỉ",),
            ["Cảnh báo", "Tự chuẩn hóa", "Lỗi cứng"], None, None)
        self.t_thua = self._data_tab(
            "Thửa đất",
            ["Tổng số thửa", "ONT → ODT (D05)", "Trùng tờ.thửa (D07)", "Lỗi diện tích (D03)"],
            [("Số TB", 70), ("Tờ.Thửa", 90), ("Diện tích", 90), ("MĐSD gốc", 100), ("MĐSD điền", 100),
             ("Thời hạn", 100), ("Nguồn gốc", 380)], ("Nguồn gốc",),
            ["Cảnh báo", "Tự chuẩn hóa", "Lỗi cứng"], None, None)

    # 4 bước cố định (kiểu trình cài đặt Windows): khoá, nhãn, nơi làm bước đó
    STEPPER = (("cai", "1. Cài đặt"), ("du", "2. Dữ liệu"), ("chay", "3. Chạy"), ("kq", "4. Kết quả"))

    def _build_stepper(self, parent) -> None:
        """Thanh bước «1. Cài đặt › 2. Dữ liệu › 3. Chạy › 4. Kết quả» ngang đầu cửa sổ: tô màu theo trạng thái
        thật (xanh = xong, cam = cần xem, đỏ = chặn, xanh dương = việc tiếp theo, xám = chưa tới); bấm 1 bước để tới
        đúng chỗ làm bước đó. Dòng bên phải nói việc nên làm tiếp."""
        bar = tk.Frame(parent, bg=BG)
        bar.pack(side="left")
        self.steps_lbl: dict[str, tk.Label] = {}
        tips = {"cai": "Bước 1 – tab «Cài đặt» (ít đổi) và tab «Luồng & đăng nhập» (số luồng, đăng nhập Chrome)",
                "du": "Bước 2 – hộp «2. Dữ liệu»: chọn file Excel, thư mục Thông báo (file ký số)",
                "chay": "Bước 3 – hộp «3. Chạy»: chọn giai đoạn, Chạy thử / Ẩn Chrome rồi bấm ▶ Chạy (F5)",
                "kq": "Bước 4 – hộp «4. Kết quả»: xuất file …_ketqua.xlsx, xem ảnh lỗi"}
        for i, (key, text) in enumerate(self.STEPPER):
            if i:
                tk.Label(bar, text="›", font=(F, 11), bg=BG, fg=GRAY).pack(side="left", padx=px(3))
            lb = tk.Label(bar, text=text, font=(F, 9), bg=SOFT[GRAY], fg=GRAY, width=12, padx=px(4), pady=px(3),
                          cursor="hand2", highlightthickness=1, highlightbackground=LINE)
            lb.pack(side="left")
            lb.bind("<Button-1>", lambda _e, k=key: self._goto_step(k))
            _Tip.set(lb, tips[key])
            self.steps_lbl[key] = lb
        self.l_step_next = tk.Label(parent, text="", font=(F, 9), bg=BG, fg=INK, anchor="w", justify="left",
                                    wraplength=px(640), cursor="hand2")
        self.l_step_next.pack(side="left", fill="x", expand=True, padx=(px(12), 0))
        self.l_step_next.bind("<Button-1>", lambda _e: self._goto_next_step())
        _Tip.set(self.l_step_next, "Bấm để tới đúng chỗ làm việc này (như nút «Tiếp theo» của trình cài đặt)")
        self._stepper_cur = None
        wrap_w = [px(640)]

        def rewrap(e) -> None:              # xuống dòng theo bề ngang còn lại (câu dài không đẩy cửa sổ rộng ra)
            w = e.width - px(4)
            if w > px(120) and abs(w - wrap_w[0]) > 2:
                wrap_w[0] = w
                self.l_step_next.configure(wraplength=w)

        self.l_step_next.bind("<Configure>", rewrap)
        self._stepper_key = None

    def _cards(self, parent, titles):
        row = ttk.Frame(parent)
        row.pack(fill="x", pady=(2, 4))
        vals = []
        for i, t in enumerate(titles):
            lf = ttk.LabelFrame(row, text=t, padding=(6, 0, 6, 2))
            lf.grid(row=0, column=i, sticky="nsew", padx=(0 if i == 0 else 6, 0))
            row.columnconfigure(i, weight=1, uniform="c")
            v = ttk.Label(lf, text="0", style="Val.TLabel")
            v.pack(anchor="w")
            vals.append(v)
        return vals

    def _table(self, parent, cols, stretch=(), height=5):
        f = ttk.Frame(parent)
        f.pack(fill="both", expand=True, pady=(0, 4))
        tv = ttk.Treeview(f, columns=[c[0] for c in cols], show="headings", height=height, selectmode="browse")
        for name, w in cols:
            tv.heading(name, text=name, anchor="w")
            tv.column(name, width=px(w), minwidth=px(30), stretch=name in stretch, anchor="w")
        sy = ttk.Scrollbar(f, orient="vertical", command=tv.yview)
        tv.configure(yscrollcommand=_autoscroll(sy))
        tv.grid(row=0, column=0, sticky="nsew")
        sy.grid(row=0, column=1, sticky="ns")
        f.rowconfigure(0, weight=1)
        f.columnconfigure(0, weight=1)
        tv.tag_configure("block", foreground=RED)
        tv.tag_configure("warn", foreground=AMBER)
        tv.tag_configure("fix", foreground=BLUE)
        tv.tag_configure("muted", foreground=MUTED)
        return tv

    def _tab(self, name):
        t = ttk.Frame(self.nb, padding=(4, 4, 4, 0))
        self.nb.add(t, text=name)
        return t

    ISSUE_COLS = [("Số TB", 70), ("Vị trí", 110), ("Mã", 60), ("Mức", 110), ("Chi tiết", 520)]

    def _data_tab(self, name, cards1, cols, stretch, cards2, iss_cols, iss_stretch, top_builder=None):
        t = self._tab(name)
        if top_builder:
            top_builder(t)
        d = {"frame": t, "c1": self._cards(t, cards1), "tv": self._table(t, cols, stretch, height=6),
             "c2": self._cards(t, cards2)}
        d["iss"] = self._table(t, iss_cols or self.ISSUE_COLS, iss_stretch or ("Chi tiết",), height=4)
        return d

    def _bind_dir_entry(self, entry: ttk.Entry, placeholder: str) -> None:
        """Gắn gợi ý (placeholder), Enter = tự lọc, FocusOut = áp dụng nếu hợp lệ, Esc = hoàn lại."""
        ph = tk.Label(entry.master, text=placeholder, bg=CARD, fg="#8a8a8a", font=(F, 9), cursor="xterm")
        ph.bind("<Button-1>", lambda _ev: entry.focus_set())

        def _sync(*_a):
            if not entry.winfo_exists():
                return
            try:
                foc = self.focus_get()
            except (KeyError, tk.TclError):
                foc = None
            if self.v_dir.get() or foc is entry:
                ph.place_forget()
            else:
                ph.place(in_=entry, x=px(4), rely=0.5, anchor="w")

        entry.bind("<FocusIn>", _sync, add="+")
        entry.bind("<FocusOut>", lambda _ev: (_sync(), self._apply_dir_entry(force=False, warn_invalid=False)), add="+")
        entry.bind("<Return>", lambda _ev: (self._apply_dir_entry(force=True, warn_invalid=True), "break")[1])
        entry.bind("<Escape>", lambda _ev: (self.v_dir.set(self.settings.scan_dir or ""), _sync(), "break")[2])
        self.v_dir.trace_add("write", lambda *_a: (_sync(), entry.winfo_exists() and entry.after_idle(
            lambda: entry.winfo_exists() and entry.xview_moveto(1))))
        self.after_idle(_sync)
        _Tip.set(entry, "Đường dẫn thư mục gốc chứa các thư mục con «TB <số>» (sâu tối đa 3 tầng). "
                        "Dán đường dẫn rồi bấm Enter hoặc «Tự lọc» để ghép file ký số (Đơn đăng ký + Thông báo thửa).")

    def _build_gt_dir_info(self, parent: ttk.Frame) -> None:
        """Đầu tab «Giấy tờ»: chỉ HIỆN thư mục Thông báo đang dùng (một việc – một chỗ: chọn / đổi / bỏ thư mục ở
        hộp «2. Dữ liệu» bên phải)."""
        bar = ttk.Frame(parent)
        bar.pack(fill="x", pady=(0, 4))
        lb = ttk.Label(bar, textvariable=self.v_dir_hint, foreground=MUTED)
        lb.pack(side="left")
        self._dir_hint_labels.append(lb)
        b_open = ttk.Button(bar, text="Mở thư mục", command=self._open_scan_dir)
        b_open.pack(side="right")
        _Tip.set(b_open, "Mở thư mục Thông báo đang dùng trong Windows Explorer")
        self._dir_open_btns.append(b_open)
        go = ttk.Label(bar, text="Chọn / đổi ở hộp «2. Dữ liệu» bên phải", foreground=BLUE, cursor="hand2")
        go.pack(side="right", padx=(0, 8))
        go.bind("<Button-1>", lambda _e: self._goto_step("du"))

    def _build_gt_dir_bar(self, parent: ttk.Frame) -> None:
        """Không dùng từ v44 (thư mục Thông báo chỉ chọn ở hộp «2. Dữ liệu») – giữ lại.
        Thanh chọn / dán đường dẫn thư mục TB ở đầu tab «Giấy tờ» để tự lọc file ký số."""
        wrap = ttk.Frame(parent)
        wrap.pack(fill="x", pady=(0, 4))
        bar = ttk.Frame(wrap)
        bar.pack(fill="x")
        ttk.Label(bar, text="Thư mục TB (file ký số):").pack(side="left")
        e = ttk.Entry(bar, textvariable=self.v_dir)
        e.pack(side="left", fill="x", expand=True, padx=(6, 4))
        self._bind_dir_entry(e, "Dán đường dẫn thư mục TB rồi bấm Enter, hoặc bấm «Chọn thư mục…»")
        b_pick = ttk.Button(bar, text="Chọn thư mục…", command=self._pick_dir)
        b_pick.pack(side="left", padx=(0, 4))
        b_scan = ttk.Button(bar, text="Tự lọc", command=lambda: self._apply_dir_entry(force=True, warn_invalid=True))
        b_scan.pack(side="left", padx=(0, 4))
        b_clear = ttk.Button(bar, text="Bỏ", width=5, command=self._clear_dir)
        b_clear.pack(side="left", padx=(0, 4))
        b_open = ttk.Button(bar, text="Mở TM", command=self._open_scan_dir)
        b_open.pack(side="left")
        _Tip.set(b_pick, "Chọn thư mục chứa các thư mục «TB <số>» có file ký số DDK / TBXN")
        _Tip.set(b_scan, "Quét lại thư mục TB và tự lọc ghép file DDK + TBXN vào từng TB")
        _Tip.set(b_clear, "Bỏ gán thư mục TB (tắt giai đoạn C)")
        _Tip.set(b_open, "Mở thư mục TB đang chọn trong Windows Explorer")
        self.side_ctrls += [e, b_pick, b_scan]
        self._dir_clear_btns.append(b_clear)
        self._dir_open_btns.append(b_open)
        lb = ttk.Label(wrap, textvariable=self.v_dir_hint, foreground=MUTED)
        lb.pack(anchor="w", pady=(2, 0))
        self._dir_hint_labels.append(lb)

    def _gt_double(self, e) -> None:
        tv = self.t_gt["tv"]
        iid = tv.identify_row(e.y)
        if not iid:
            return
        vals = tv.item(iid, "values")
        if len(vals) >= 3 and os.path.isfile(vals[2]):
            os.startfile(vals[2])

    def _build_tab_overview(self):
        t = self._tab("Tổng quan")
        self.tab_ov = t
        self.c_ov = self._cards(t, ["Tổng số TB", "Đạt chuẩn (chạy được)", "Bỏ qua (lỗi Excel)", "Đã xong (✓)"])
        tv = self._table(t, [("Luồng", 60), ("Cổng debug", 90), ("Tài khoản VBDLIS", 170), ("Số tab", 60),
                             ("TB đang làm", 90), ("Trạng thái luồng", 420)], ("Trạng thái luồng",), height=3)
        tv.tag_configure("err", background="#FFEBEE", foreground="#B71C1C")
        tv.tag_configure("vis", background="#FFF8E1", foreground="#7C4D00")
        tv.bind("<Double-1>", self._w_double)
        tv.bind("<Button-3>", self._w_menu)
        self.tv_w = tv
        self.tv_ws = [tv]
        self.c_ov2 = self._cards(t, ["Đang chờ Lãnh đạo (◐)", "Cần kiểm tra tay (⚠)", "Lỗi lúc chạy (✗)",
                                     "Cầu dao lỗi liên tiếp"])
        _Tip.set(self.c_ov2[3].master, f"Số TB lỗi liền nhau nhiều nhất trong các luồng lượt này – "
                                       f"tới {catalog.CIRCUIT_BREAKER} thì luồng đó tự dừng (W-5TB-LIEN)")
        lf = self.c_ov2[3].master        # v44: ô «Cầu dao lỗi liên tiếp» chuyển vào menu Nâng cao (vẫn tính, chỉ ẩn)
        lf.grid_remove()
        lf.master.columnconfigure(3, weight=0, uniform="")
        self.tv_ov = self._table(t, [("Mã", 60), ("Mức", 110), ("Số TB", 70), ("Vị trí", 110),
                                     ("Nội dung kiểm tra dữ liệu", 520)], ("Nội dung kiểm tra dữ liệu",),
                                 height=4)
        _Tip.set(tv, "Bấm đúp một luồng để ẩn/hiện cửa sổ Chrome · chuột phải: mở Chrome, kiểm phiên · "
                     "xem đủ mọi luồng ở tab «Luồng & đăng nhập»")

    W_COLS = [("Luồng", 50), ("Cổng", 52), ("Hồ sơ Chrome", 104), ("Tài khoản", 120), ("Cửa sổ", 64),
              ("Số tab", 50), ("TB đang làm", 84), ("Bước đang làm", 230), ("Bắt đầu TB", 72), ("Đã làm", 52),
              ("Lỗi", 40), ("Ghi chú", 240)]

    def _build_tab_workers(self):
        """Tab «Luồng & đăng nhập» (bước 1): NƠI DUY NHẤT đổi số luồng, cách đăng nhập (Thủ công / Tự động) và
        thư mục lưu phiên Chrome; mở / kiểm / ẩn / hiện / đóng / xếp cửa sổ Chrome và theo dõi từng luồng trực tiếp.
        Các nút hàng 2 áp cho luồng đang chọn trong bảng (chưa chọn dòng nào = mọi luồng)."""
        t = self._tab("Luồng & đăng nhập")
        self.tab_workers = t

        # Hàng 1: số luồng (+ / -) + chế độ đăng nhập (Thủ công / Tự động)
        bar0 = ttk.Frame(t)
        bar0.pack(fill="x", pady=(0, 4))
        ttk.Label(bar0, text=f"Số luồng (1–{config.MAX_WORKERS}):").pack(side="left")
        sp_w = ttk.Spinbox(bar0, from_=1, to=config.MAX_WORKERS, width=4, textvariable=self.v_workers,
                           command=self._workers_from_var)
        sp_w.pack(side="left", padx=(4, 4))
        sp_w.bind("<Return>", lambda e: self._workers_from_var())
        sp_w.bind("<FocusOut>", lambda e: self._workers_from_var())
        self.b_w_plus = ttk.Button(bar0, text="+ Thêm luồng", command=lambda: self.change_workers(+1))
        self.b_w_plus.pack(side="left", padx=(0, 3))
        self.b_w_minus = ttk.Button(bar0, text="− Bớt luồng", command=lambda: self.change_workers(-1))
        self.b_w_minus.pack(side="left", padx=(0, 8))
        self._worker_ctrls.append(sp_w)
        _Tip.set(self.b_w_plus, f"Bổ sung thêm 1 luồng Chrome (tối đa {config.MAX_WORKERS} luồng, mỗi luồng 1 hồ sơ riêng)")
        _Tip.set(self.b_w_minus, "Giảm bớt 1 luồng Chrome (tối thiểu 1 luồng)")

        ttk.Separator(bar0, orient="vertical").pack(side="left", fill="y", padx=(0, 8))
        ttk.Label(bar0, text="Đăng nhập:").pack(side="left")
        r_man = ttk.Radiobutton(bar0, text="Thủ công", value="manual", variable=self.v_login_mode,
                                command=lambda: self.set_login_mode("manual"))
        r_man.pack(side="left", padx=(4, 4))
        r_aut = ttk.Radiobutton(bar0, text="Tự động", value="auto", variable=self.v_login_mode,
                                command=lambda: self.set_login_mode("auto"))
        r_aut.pack(side="left", padx=(2, 8))
        _Tip.set(r_man, "Đăng nhập thủ công: mở Chrome để bạn tự gõ tài khoản, mật khẩu và OTP")
        _Tip.set(r_aut, "Tự động đăng nhập: gõ tài khoản, mật khẩu và mã OTP 1 lần – app tự điền cho các luồng")
        self.b_w_login = ttk.Button(bar0, text="Mở Chrome đăng nhập", style="Run.TButton", command=self._w_primary_login)
        self.b_w_login.pack(side="left", padx=(0, 4))
        # v44: bỏ nút «Bảng đăng nhập…» ở đây – trùng nút «Đăng nhập…» ở hộp «1. Đăng nhập» (khung bên phải)

        # Hàng 2: điều khiển Chrome & xếp cửa sổ – áp cho luồng đang chọn, chưa chọn = mọi luồng
        # (v44: gộp 6 nút «Mở tất cả / Mở đã chọn / Đóng đã chọn / Kiểm phiên tất cả / Ẩn tất cả / Hiện tất cả»;
        #  mở Chrome = nút «Mở Chrome đăng nhập» ở hàng 1)
        bar = ttk.Frame(t)
        bar.pack(fill="x", pady=(0, 4))
        ttk.Label(bar, text="Luồng đang chọn (trống = tất cả):").pack(side="left", padx=(0, 4))
        for text, cmd, tip in (
                ("Kiểm phiên", self._check_sel, "Đọc tên tài khoản đang đăng nhập trên Chrome của từng luồng"),
                ("Ẩn", lambda: self.hide_show_many(self._sel_or_all(), True), "Đưa cửa sổ Chrome ra ngoài màn hình"),
                ("Hiện", lambda: self.hide_show_many(self._sel_or_all(), False), "Đưa cửa sổ Chrome về màn hình"),
                ("Đóng Chrome", self._close_chrome_ui, "Đóng Chrome (phiên đăng nhập vẫn lưu trong hồ sơ wN)")):
            b = ttk.Button(bar, text=text, command=cmd)
            if len(text) <= 4:          # «Ẩn» / «Hiện»: nút gọn để cả hàng (kể cả ô «Hiện tiến độ…») vừa cửa sổ mặc định
                b.configure(width=5)
            b.pack(side="left", padx=(0, 4))
            _Tip.set(b, tip + " – áp cho luồng đang chọn trong bảng (không chọn dòng nào = mọi luồng)")
        mb = ttk.Menubutton(bar, text="Xếp cửa sổ ▾")
        m = tk.Menu(mb, tearoff=0)
        m.add_command(label="Lưới kín màn hình", command=lambda: self.arrange("grid"))
        m.add_command(label="Lưới 3/5 bên phải (chừa chỗ cho app)", command=lambda: self.arrange("right"))
        m.add_command(label="Lưới nửa trái màn hình", command=lambda: self.arrange("left"))
        m.add_command(label="Xếp chồng lệch nhau", command=lambda: self.arrange("cascade"))
        m.add_separator()
        m.add_command(label="Đưa app lên trên cùng", command=lambda: (self.lift(), self.focus_force()))
        mb["menu"] = m
        mb.pack(side="left", padx=(0, 4))
        _Tip.set(mb, "Xếp các cửa sổ Chrome đang mở (đang chọn dòng nào thì chỉ xếp các luồng đó) thành lưới để "
                     "theo dõi. Cửa sổ ẩn sẽ được hiện lại.")
        self.v_hud = tk.BooleanVar(value=bool(self.settings.extra.get("hud", True)))
        hb = ttk.Checkbutton(bar, text="Hiện tiến độ trên Chrome", variable=self.v_hud, command=self._hud_toggle)
        hb.pack(side="left", padx=(6, 0))
        _Tip.set(hb, "Khung nhỏ góc dưới phải mỗi trang VBDLIS: luồng, TB, bước đang làm, lỗi (không chặn chuột). "
                     "Tiêu đề tab có tiền tố [L3 ► 9101] để nhận ra trên thanh tác vụ.")

        # Hàng 3: thư mục lưu dữ liệu phiên Chrome (profiles)
        pbar = ttk.Frame(t)
        pbar.pack(fill="x", pady=(0, 4))
        ttk.Label(pbar, text="Thư mục lưu phiên Chrome:").pack(side="left")
        e_prof = ttk.Entry(pbar, textvariable=self.v_profiles_show, state="readonly")
        e_prof.pack(side="left", fill="x", expand=True, padx=(6, 4))
        self.v_profiles_show.trace_add("write", lambda *_a: e_prof.winfo_exists() and e_prof.after_idle(
            lambda: e_prof.winfo_exists() and e_prof.xview_moveto(1)))
        _Tip.set(e_prof, "Nơi lưu dữ liệu phiên Chrome (cookie, đăng nhập). Mỗi luồng L1, L2… nằm ở thư mục con w1, w2…")
        b_pdir = ttk.Button(pbar, text="Chọn thư mục…", command=self._pick_profiles_dir)
        b_pdir.pack(side="left", padx=(0, 4))
        self.b_prof_default = ttk.Button(pbar, text="Mặc định", command=self._reset_profiles_dir_default)
        self.b_prof_default.pack(side="left", padx=(0, 4))
        ttk.Button(pbar, text="Mở thư mục", command=lambda: self.open_profiles_dir()).pack(side="left")
        b_imp = ttk.Button(pbar, text="Dùng hồ sơ Chrome có sẵn…", command=self.import_profile_ui)
        # v44: việc hiếm dùng → menu «Nâng cao ▸ Dùng hồ sơ Chrome có sẵn…» (nút giữ lại nhưng không hiện)
        _Tip.set(b_imp, "Chép 1 hồ sơ Chrome bạn đang dùng (vd «VBDLIS 2») sang hồ sơ của 1 luồng – chỉ đọc bản gốc")
        self._worker_ctrls.append(b_pdir)
        self._worker_ctrls.append(b_imp)
        _Tip.set(b_pdir, "Đổi thư mục lưu dữ liệu phiên Chrome (profiles) sang vị trí khác")
        _Tip.set(self.b_prof_default, f"Quay về thư mục mặc định: {os.path.join(config.data_dir(), 'profiles')}")

        self.l_wsum = ttk.Label(t, text="", foreground=MUTED)
        self.l_wsum.pack(fill="x", pady=(0, 4))
        tv = self._table(t, self.W_COLS, ("Bước đang làm", "Ghi chú"), height=18)
        tv.configure(selectmode="extended")
        tv.tag_configure("err", background="#FFEBEE", foreground="#B71C1C")
        tv.tag_configure("vis", background="#FFF8E1", foreground="#7C4D00")
        tv.tag_configure("run", background="#E3F2FD")
        tv.bind("<Double-1>", self._w_double)
        tv.bind("<Button-3>", self._w_menu)
        tv.bind("<Control-a>", lambda e: (tv.selection_set(tv.get_children()), "break")[1])
        _Tip.set(tv, "Bấm đúp: ẩn/hiện cửa sổ Chrome luồng đó · Ctrl/Shift + bấm để chọn nhiều luồng · "
                     "chuột phải: mở/đóng Chrome, tự động đăng nhập, mở thư mục hồ sơ wN hoặc xóa phiên")
        self.tv_wl = tv
        self.tv_ws.append(tv)

    def _all_w(self) -> list[int]:
        return list(range(1, self.settings.workers + 1))

    def _sel_w(self) -> list[int]:
        out = [int(i[1:]) for i in self.tv_wl.selection() if i.startswith("w") and i[1:].isdigit()]
        if not out:
            messagebox.showinfo("Chọn luồng", "Chọn một hoặc nhiều luồng trong bảng trước (Ctrl/Shift + bấm).",
                                parent=self)
        return out

    def _sel_or_all(self) -> list[int]:
        """Luồng đang chọn ở bảng tab «Luồng & đăng nhập»; chưa chọn dòng nào = mọi luồng."""
        sel = [int(i[1:]) for i in self.tv_wl.selection() if i.startswith("w") and i[1:].isdigit()]
        return sel or self._all_w()

    def _check_sel(self) -> None:
        for n in self._sel_or_all():
            self._paint_session(n, "other", "Đang kiểm…")
            self.check_session(n)

    def _close_chrome_ui(self) -> None:
        sel = [int(i[1:]) for i in self.tv_wl.selection() if i.startswith("w") and i[1:].isdigit()]
        if not sel:
            if not messagebox.askyesno("Đóng Chrome", f"Chưa chọn luồng nào – đóng Chrome của cả "
                                                      f"{self.settings.workers} luồng?\n\n(Dữ liệu phiên đăng nhập "
                                                      "vẫn lưu trong hồ sơ Chrome của từng luồng.)",
                                       parent=self):
                return
            sel = self._all_w()
        self.close_chrome_many(sel)

    # ---- thanh bên
    def _side_box(self, parent, title):
        lf = ttk.LabelFrame(parent, text=title, padding=(6, 2, 6, 6))
        lf.pack(fill="x", pady=(0, 6))
        return lf

    def _two_buttons(self, parent, a, b):
        f = ttk.Frame(parent)
        f.pack(fill="x", pady=(4, 0))
        f.columnconfigure((0, 1), weight=1, uniform="b")
        b1 = ttk.Button(f, text=a[0], command=a[1])
        b1.grid(row=0, column=0, sticky="we")
        b2 = ttk.Button(f, text=b[0], command=b[1])
        b2.grid(row=0, column=1, sticky="we", padx=(4, 0))
        return b1, b2

    def _build_side(self, p):
        """Khung bên phải đi theo 4 bước cố định (v44 – «một việc, một chỗ»):
        1. Phiên đăng nhập: chỉ HIỆN trạng thái từng luồng + 1 nút «Đăng nhập…»; số luồng, cách đăng nhập, thư mục
           phiên Chrome, Mở Chrome / Kiểm phiên chỉ ở tab «Luồng & đăng nhập» (bấm dòng chữ xanh để tới);
        2. Dữ liệu: file Excel + thư mục Thông báo (file ký số) – nơi DUY NHẤT chọn thư mục này;
        3. Chạy: 3 ô giai đoạn, Chạy thử, Ẩn Chrome, Chỉ chạy luồng – nơi DUY NHẤT có các ô này;
        4. Kết quả: xuất …_ketqua.xlsx, ảnh lỗi. Nút ▶ Chạy / Tạm dừng / Dừng an toàn luôn hiện ở đáy khung.
        Sau 4 hộp: «Hồ sơ đang chọn» (đi theo dòng đang chọn trong bảng, không phải 1 bước)."""
        s = self.settings
        # 1. Cài đặt · Phiên đăng nhập – chỉ trạng thái + 1 nút (không còn ô chọn / nút trùng tab «Luồng & đăng nhập»)
        box = self.box_login = self._side_box(p, "1. Cài đặt · Phiên đăng nhập")
        self.sess_box = ttk.Frame(box)
        self.sess_box.pack(fill="x")
        self.b_side_login = ttk.Button(box, text="Đăng nhập…", command=self._open_login)
        self.b_side_login.pack(fill="x", pady=(4, 0))
        self.l_login_info = ttk.Label(box, text="", foreground=BLUE, cursor="hand2", wraplength=px(262),
                                      justify="left")
        self.l_login_info.pack(fill="x", pady=(3, 0))
        self.l_login_info.bind("<Button-1>", lambda e: self.nb.select(self.tab_workers))
        _Tip.set(self.l_login_info, "Số luồng, cách đăng nhập (Thủ công / Tự động), thư mục lưu phiên Chrome, "
                                    "Mở Chrome, Kiểm phiên, Ẩn / Hiện, Xếp cửa sổ: chỉ ở tab «Luồng & đăng nhập» – "
                                    "bấm để mở tab đó")
        l_set = ttk.Label(box, text="Tài khoản, quy trình, Tự Kết ISO… → tab «Cài đặt»", foreground=BLUE,
                          cursor="hand2", wraplength=px(262), justify="left")
        l_set.pack(fill="x")
        l_set.bind("<Button-1>", lambda e: self._open_settings())
        _Tip.set(l_set, "Cài đặt ít đổi (tài khoản chuyên viên / lãnh đạo, quy trình, Tự Kết ISO, chế độ Mô phỏng / Thật…)")
        self._sync_login_mode_ui()
        self._build_session_labels()

        # 2. Dữ liệu – file Excel + thư mục Thông báo (nơi duy nhất chọn thư mục này)
        box = self.box_data = self._side_box(p, "2. Dữ liệu (.xlsx / CSV UTF-8)")
        self.v_excel = tk.StringVar(value="(chưa chọn file)")
        e = ttk.Entry(box, textvariable=self.v_excel, state="readonly")
        e.pack(fill="x")
        self.v_excel.trace_add("write", lambda *a: e.after_idle(lambda: e.xview_moveto(1)))
        self.side_ctrls += self._two_buttons(box, ("Chọn file…", self._load), ("Kiểm tra", self._reload))
        self._cnt_frame = cnt = ttk.Frame(box)
        cnt.pack(fill="x", pady=(4, 0))
        self.l_cnt = {}
        for lvl, color in ((BLOCK, RED), (FIX, BLUE), (WARN, AMBER)):
            lb = ttk.Label(cnt, text="", foreground=color)
            lb.pack(side="left", padx=(0, 8))
            self.l_cnt[lvl] = lb
        self.v_excel_hint = tk.StringVar()
        self.l_excel_hint = ttk.Label(box, textvariable=self.v_excel_hint, wraplength=px(262), justify="left")
        self.l_excel_hint.pack(fill="x", pady=(2, 0))
        ttk.Separator(box).pack(fill="x", pady=(6, 4))
        # v44: Tiếp nhận không đính kèm file (P11 tắt) → thư mục chỉ cần cho giai đoạn 3
        self.l_dir_title = ttk.Label(box, text="Thư mục Thông báo (file PDF ký số từng TB) – chỉ cần cho giai đoạn 3 "
                                               "«Hoàn tất & trả hồ sơ»:", wraplength=px(262), justify="left")
        self.l_dir_title.pack(anchor="w")
        e_dir = ttk.Entry(box, textvariable=self.v_dir)
        e_dir.pack(fill="x", pady=(2, 0))
        self._bind_dir_entry(e_dir, "Dán đường dẫn thư mục Thông báo…")
        self.side_ctrls.append(e_dir)
        db = ttk.Frame(box)
        db.pack(fill="x", pady=(4, 0))
        db.columnconfigure((0, 1, 2), weight=1, uniform="db")
        b_dp = ttk.Button(db, text="Chọn…", command=self._pick_dir)
        b_dp.grid(row=0, column=0, sticky="we")
        b_df = ttk.Button(db, text="Tự lọc", command=lambda: self._apply_dir_entry(force=True, warn_invalid=True))
        b_df.grid(row=0, column=1, sticky="we", padx=(4, 0))
        b_dc = ttk.Button(db, text="Bỏ", command=self._clear_dir)
        b_dc.grid(row=0, column=2, sticky="we", padx=(4, 0))
        _Tip.set(b_dp, "Chọn thư mục chứa các thư mục «TB <số>» có file ký số (Đơn đăng ký + Thông báo thửa) – "
                       "chọn xong, ô «3. Hoàn tất & trả hồ sơ» ở hộp «3. Chạy» tự bật")
        _Tip.set(b_df, "Quét lại thư mục và tự lọc ghép file Đơn đăng ký + Thông báo thửa vào từng TB")
        _Tip.set(b_dc, "Bỏ gán thư mục Thông báo (tắt giai đoạn 3)")
        self.side_ctrls += [b_dp, b_df]
        self._dir_clear_btns.append(b_dc)
        self.l_side_dir_hint = ttk.Label(box, textvariable=self.v_dir_hint, wraplength=px(262), justify="left")
        self.l_side_dir_hint.pack(fill="x", pady=(2, 0))
        self._dir_hint_labels.append(self.l_side_dir_hint)
        b1, self.b_exp_iss = self._two_buttons(box, ("Tạo file mẫu…", self._make_sample),
                                               ("Xuất TB lỗi…", self._export_issues))
        _Tip.set(b1, "Tạo file Excel mẫu (dữ liệu giả) đúng các cột app đọc")
        _Tip.set(self.b_exp_iss, "Xuất toàn bộ lỗi / cảnh báo kiểm tra dữ liệu ra file …_loi_<giờ>.xlsx để sửa Excel")

        # 3. Chạy – nơi DUY NHẤT chọn giai đoạn, Chạy thử, Ẩn Chrome, Chỉ chạy luồng
        box = self.box_run = self._side_box(p, "3. Chạy")
        self.side_bv = {k: tk.BooleanVar(value=getattr(s, k)) for k in ("dry_run", "hide_chrome")}
        self.v_stage_a = tk.BooleanVar(value=bool(s.stage_a))     # người dùng chọn, lưu vào cài đặt (mặc định bật)
        self.v_stage_b = tk.BooleanVar(value=bool(s.stage_b))
        self.v_stage_c = tk.BooleanVar(value=bool(s.scan_dir))    # ô 3 bật ⇔ đã gán thư mục Thông báo
        ttk.Label(box, text="Giai đoạn sẽ làm (TB nào xong phần nào thì tự bỏ phần đó):", wraplength=px(262),
                  justify="left").pack(anchor="w")
        self.cb_stage_a = ttk.Checkbutton(box, text="1. Tiếp nhận", variable=self.v_stage_a,
                                          command=self._stage_changed)
        self.cb_stage_b = ttk.Checkbutton(box, text="2. Nhập đơn", variable=self.v_stage_b,
                                          command=self._stage_changed)
        self.cb_stage_c = ttk.Checkbutton(box, text="3. Hoàn tất & trả hồ sơ", variable=self.v_stage_c,
                                          command=self._toggle_c)
        for cb in (self.cb_stage_a, self.cb_stage_b, self.cb_stage_c):
            cb.pack(anchor="w", padx=(px(6), 0), pady=(2, 0))
        _Tip.set(self.cb_stage_a, "Tiếp nhận hồ sơ trên VBDLIS (cấp số biên nhận). TB đã tiếp nhận (○ / có số biên "
                                  "nhận) thì tự bỏ qua bước này.")
        _Tip.set(self.cb_stage_b, "Nhập đơn đăng ký (chủ, thửa) rồi chuyển Lãnh đạo – TB dừng ở ◐ chờ ký, lượt chạy "
                                  "sau mới làm giai đoạn 3.")
        _Tip.set(self.cb_stage_c, "5 tác vụ → Kết ISO → Trả kết quả cho TB ◐ (đã chuyển Lãnh đạo). Cần thư mục "
                                  "Thông báo (Đơn đăng ký + Thông báo thửa ký số): chưa có thì bấm ô này để chọn; bỏ tích = bỏ gán "
                                  "thư mục.")
        self.side_ctrls += [self.cb_stage_a, self.cb_stage_b, self.cb_stage_c]
        self.l_stage_hint = ttk.Label(box, text="", foreground=MUTED, wraplength=px(262), justify="left")
        self.l_stage_hint.pack(fill="x", pady=(1, 0))
        ttk.Separator(box).pack(fill="x", pady=(5, 4))
        ck = ttk.Frame(box)
        ck.pack(fill="x")
        w_dry = ttk.Checkbutton(ck, text="Chạy thử", variable=self.side_bv["dry_run"], command=self._side_changed)
        w_dry.pack(side="left")
        w_hide = ttk.Checkbutton(ck, text="Ẩn Chrome", variable=self.side_bv["hide_chrome"],
                                 command=self._side_changed)
        w_hide.pack(side="left", padx=(12, 0))
        _Tip.set(w_dry, "Dừng ngay trước nút ⚠ đầu tiên (Lưu / Thực thi) – không bấm thật. "
                        "Bỏ tích = chạy thật (app hỏi lại trước khi chạy).")
        _Tip.set(w_hide, "Đưa cửa sổ Chrome ra ngoài màn hình khi chạy")
        self.side_ctrls += [w_dry, w_hide]
        wr = ttk.Frame(box)
        wr.pack(fill="x", pady=(4, 0))
        ttk.Label(wr, text="Chỉ chạy luồng").pack(side="left")
        en = ttk.Entry(wr, width=8, textvariable=self.v_chi_luong)
        en.pack(side="left", padx=(4, 0))
        ttk.Label(wr, text="(trống = mọi luồng)", foreground=MUTED).pack(side="left", padx=(4, 0))
        en.bind("<Return>", lambda e: self._side_changed())
        en.bind("<FocusOut>", lambda e: self._side_changed())
        self.side_ctrls.append(en)
        _Tip.set(en, "Ghi số luồng sẽ chạy, vd 2 (chỉ L2), 2,3 hoặc 2-4. Để trống = chạy mọi luồng "
                     "(số luồng đổi ở tab «Luồng & đăng nhập»).")
        self.l_auto = ttk.Label(box, text="", foreground=MUTED, wraplength=px(262), justify="left")
        self.l_auto.pack(fill="x", pady=(4, 0))
        _Tip.set(self.l_auto, "Kế hoạch lượt chạy tới theo các ô giai đoạn đã tích và trạng thái từng TB "
                              "(○ chưa làm → Tiếp nhận → Nhập đơn → chuyển LĐ; ◐ → giai đoạn 3 → Trả kết quả). "
                              "Vừa chuyển LĐ thì dừng ở ◐ chờ ký, lượt sau mới làm giai đoạn 3.")

        # Điều khiển – luôn hiện ở đáy khung bên phải
        box = self._side_box(self.side_fixed, "Điều khiển")
        box.pack_configure(pady=(4, 0))
        self.b_run = ttk.Button(box, text="▶ Chạy", style="Run.TButton", command=self._run_click)
        self.b_run.pack(fill="x")
        self.b_pause, self.b_stop = self._two_buttons(box, ("‖ Tạm dừng", self._pause), ("■ Dừng an toàn", self._stop))
        self.pb = ttk.Progressbar(box, mode="determinate")
        self.pb.pack(fill="x", pady=(6, 0))
        self.l_prog = ttk.Label(box, text="", foreground=MUTED, wraplength=px(262), justify="left")
        self.l_prog.pack(fill="x", pady=(2, 0))

        # 4. Kết quả
        box = self.box_result = self._side_box(p, "4. Kết quả")
        self.b_export, b_shot = self._two_buttons(box, ("Xuất …_ketqua", self._export), ("Ảnh lỗi", self._open_shots))
        self.b_export.master.pack_configure(pady=0)
        _Tip.set(self.b_export, "Xuất file …_ketqua.xlsx (trạng thái, số biên nhận, lỗi từng TB)")
        _Tip.set(b_shot, "Mở thư mục ảnh chụp lỗi")

        # Hồ sơ đang chọn – trạng thái từng TB như tiện ích (mỗi TB tự bỏ phần đã xong theo trạng thái này).
        # v44: đặt sau hộp 4 để 4 bước 1 → 2 → 3 → 4 liền nhau; hộp này đi theo dòng đang chọn trong bảng.
        box = self._side_box(p, "Hồ sơ đang chọn")
        nav = ttk.Frame(box)
        nav.pack(fill="x")
        b_prev = ttk.Button(nav, text="‹", width=3, command=lambda: self.move_selection(-1))
        b_prev.pack(side="left")
        b_nx = ttk.Button(nav, text="›", width=3, command=lambda: self.move_selection(1))
        b_nx.pack(side="right")
        _Tip.set(b_prev, "TB trước trong bảng")
        _Tip.set(b_nx, "TB sau trong bảng")
        self.l_tb_cur = ttk.Label(nav, text="(chọn 1 dòng trong bảng)", anchor="center")
        self.l_tb_cur.pack(side="left", fill="x", expand=True, padx=4)
        self.v_tb_status = tk.StringVar()
        self.cb_tb_status = ttk.Combobox(box, textvariable=self.v_tb_status, state="disabled", width=12,
                                         values=[label for _, label in STATUS_OPTS])
        self.cb_tb_status.pack(fill="x", pady=(4, 0))
        self.cb_tb_status.bind("<<ComboboxSelected>>", self._tb_status_picked)
        _Tip.set(self.cb_tb_status, "App tự ghi: ○ khi tiếp nhận, ◐ khi đã chuyển Lãnh đạo, ✓ khi trả kết quả xong. "
                                    "Đã làm tay trên VBDLIS hoặc app ghi sai thì sửa ở đây – lượt chạy sau app tự làm "
                                    "tiếp đúng công đoạn còn lại. Nhiều TB: tick rồi chuột phải ▸ Đặt trạng thái.")
        self.l_tb_next = ttk.Label(box, text="", foreground=MUTED, wraplength=px(262), justify="left")
        self.l_tb_next.pack(fill="x", pady=(2, 0))
        b_todo, b_det = self._two_buttons(box, ("→ TB chưa xong", self._goto_todo), ("Chi tiết…", self._open_detail))
        _Tip.set(b_todo, "Nhảy tới TB kế tiếp còn việc (chưa chạy / dở dang) trong bảng đang lọc")

    def _build_session_labels(self):
        for w in self.sess_box.winfo_children():
            w.destroy()
        self.sess_lbl: dict[int, ttk.Label] = {}
        self.sess_sum = None
        if self.settings.workers > 6:          # nhiều luồng: 1 dòng tóm tắt + các luồng có vấn đề, chi tiết ở tab «Luồng & đăng nhập»
            self.sess_sum = ttk.Label(self.sess_box, text="", cursor="hand2", wraplength=px(262), justify="left")
            self.sess_sum.pack(anchor="w")
            self.sess_bad = ttk.Label(self.sess_box, text="", cursor="hand2", wraplength=px(262), justify="left",
                                      foreground=RED)
            self.sess_bad.pack(anchor="w")
            for lb in (self.sess_sum, self.sess_bad):
                lb.bind("<Button-1>", lambda e: self._open_login())
            _Tip.set(self.sess_sum, "Bấm để mở bảng đăng nhập từng luồng · xem từng luồng ở tab «Luồng & đăng nhập»")
            self._paint_sess_summary()
            return
        for n in range(1, self.settings.workers + 1):
            lb = ttk.Label(self.sess_box, text="", cursor="hand2", wraplength=px(262), justify="left")
            lb.pack(anchor="w")
            lb.bind("<Button-1>", lambda e: self._open_login())
            self.sess_lbl[n] = lb
            st, msg = self.sessions.get(n, ("off", "Chưa kiểm"))
            self._paint_session(n, st, msg)

    def _paint_sess_summary(self):
        nw = self.settings.workers
        ok, bad, wait, hid, otp = 0, [], 0, 0, 0
        for n in range(1, nw + 1):
            st, msg = self.sessions.get(n, ("off", "Chưa kiểm"))
            otp += st == "otp"
            if st == "ok":
                ok += 1
            elif st in ("err", "login", "tabs"):
                bad.append(f"L{n}: {_strip_tb(msg)[:48]}")
            else:
                wait += 1
            hid += bool(self.hidden.get(n))
        parts = [f"● {ok}/{nw} đã đăng nhập"] + ([f"{len(bad)} lỗi"] if bad else []) + \
                ([f"{otp} chờ mã"] if otp else []) + ([f"{wait - otp} chưa sẵn sàng"] if wait > otp else []) + \
                [f"ẩn {hid}/{nw}"]
        self.sess_sum.configure(text=" · ".join(parts), foreground=GREEN if ok == nw else AMBER if not bad else RED)
        more = f"\n… và {len(bad) - 5} luồng khác" if len(bad) > 5 else ""
        self.sess_bad.configure(text="\n".join(bad[:5]) + more)

    def _paint_session(self, n, st, msg):
        if getattr(self, "sess_sum", None) is not None:
            self._paint_sess_summary()
            return
        color = {"ok": GREEN, "vbdlis": AMBER, "login": RED, "tabs": RED, "err": RED, "other": AMBER,
                 "otp": AMBER}.get(st, MUTED)
        if n in self.sess_lbl:
            mm = re.match(r"(?:Phiên|Đã đăng nhập)\s+(\S+)", msg or "") if st == "ok" else None
            show = f"Đã đăng nhập · {mm.group(1)}" if mm else msg
            self.sess_lbl[n].configure(text=f"L{n} ({config.port_of(n)}): ● {show}"
                                       + (" (Ẩn)" if self.hidden.get(n) else ""), foreground=color)
            _Tip.set(self.sess_lbl[n], f"Luồng {n}: {msg} – bấm để mở bảng đăng nhập từng luồng")

    # ---- tầng giữa: bảng dữ liệu Excel
    def _build_mid(self, p):
        lf = ttk.LabelFrame(p, text="Bảng dữ liệu Excel (cập nhật realtime — chuột phải dòng ⚠ để mở khóa)",
                            padding=(6, 2, 6, 6))
        lf.pack(fill="both", expand=True)
        bar = ttk.Frame(lf)
        bar.pack(fill="x", pady=(0, 4))
        # v44: hàng 1 = ô tìm (trái) + «✎ Sửa dữ liệu» · «Chạy lại lỗi kỹ thuật» · «Hiển thị x / y» (phải, xếp TRƯỚC
        # nên luôn đủ chỗ); hàng 2 = các nút lọc (_Flow riêng, cả bề ngang – thiếu chỗ thì tự xuống dòng).
        # Trước đây chip nằm chung hàng 1 nên cửa sổ 1366×768 dồn chip thành 1 cột hẹp, che mất cả bảng.
        self.l_shown = ttk.Label(bar, text="", foreground=MUTED)
        self.l_shown.pack(side="right")
        self.b_collapse = ttk.Button(bar, text="▲ Thu gọn trên", command=self._toggle_top)
        self.b_collapse.pack(side="right", padx=(0, 8))
        # chỉ gói (hiện) khi có TB lỗi kỹ thuật mã K- – xem _refresh; nút mờ «(0)» thường trực chỉ gây rối
        self.b_retry = ttk.Button(bar, text="Chạy lại lỗi kỹ thuật (0)", command=self._retry_k)
        self.b_edit = b_edit = ttk.Button(bar, text="✎ Sửa dữ liệu", command=self.open_editor)
        b_edit.pack(side="right", padx=(0, 4))
        _Tip.set(b_edit, "Thêm / sửa / xoá dòng, thêm TB mới, nạp thêm từ CSV/Excel – lưu vào chính file đang nạp (Ctrl+E)")
        _Tip.set(self.b_retry, "Chạy lại các TB lỗi kỹ thuật (mã K-: hết giờ chờ, mất kết nối…) – "
                               "không đụng TB lỗi dữ liệu")
        self.v_search = tk.StringVar()
        e = ttk.Entry(bar, textvariable=self.v_search, width=26)
        e.pack(side="left", padx=(0, 8))
        e.bind("<Escape>", lambda ev: self.v_search.set(""))
        _Tip.set(e, "Tìm theo số TB, số biên nhận hoặc tên chủ (Esc để xóa)")
        ph = tk.Label(bar, text="Tìm Số TB / Số biên nhận…", bg=CARD, fg="#8a8a8a", font=(F, 9), cursor="xterm")
        ph.bind("<Button-1>", lambda ev: e.focus_set())

        def _ph(*_a):
            try:
                foc = self.focus_get()
            except (KeyError, tk.TclError):
                foc = None
            if self.v_search.get() or foc is e:
                ph.place_forget()
            else:
                ph.place(in_=e, x=px(4), rely=0.5, anchor="w")
        e.bind("<FocusIn>", _ph, add="+")
        e.bind("<FocusOut>", _ph, add="+")
        self.after_idle(_ph)
        self.v_search.trace_add("write", lambda *a: (_ph(), self._fill_grid()))
        self._chip_flow = _Flow(lf, padx=px(4), pady=px(3))
        self._chip_flow.pack(fill="x", pady=(0, 4))
        self.chips = {}
        for key, label in CHIPS:
            b = ttk.Button(self._chip_flow, text=label, style="Chip.TButton",
                           command=lambda k=key: self._set_filter(k))
            self._chip_flow.add(b)
            if key in CHIP_HINT:
                _Tip.set(b, CHIP_HINT[key])
            self.chips[key] = (b, label)
        self.b_tbchip = ttk.Button(self._chip_flow, text="", style="ChipOn.TButton", command=self._clear_tb_filter)
        self._chip_flow.add(self.b_tbchip, on=False)
        _Tip.set(self.b_tbchip, "Các tab phía trên đang chỉ hiện TB này – bấm để bỏ lọc")

        self.banner_anchor = ttk.Frame(lf, height=0)
        self.banner_anchor.pack(fill="x")
        self.banner = tk.Frame(lf, bg=SOFT[AMBER], highlightthickness=1, highlightbackground=AMBER)
        self.l_banner = tk.Label(self.banner, text="", bg=SOFT[AMBER], fg=AMBER, font=(F, 9, "bold"),
                                 anchor="w", justify="left", wraplength=px(1100))
        self.l_banner.pack(side="left", fill="x", expand=True, padx=8, pady=3)
        self.b_banner = tk.Button(self.banner, text="", relief="flat", font=(F, 9, "bold"), padx=10)
        self.b_banner.pack(side="right", padx=6, pady=2)
        self._banner_key = None

        cols = [("Số TB", 62), ("Số biên nhận", 210), ("Trạng thái", 150), ("Bước", 175),
                ("Luồng", 52), ("Vấn đề / Lỗi", 330), ("Cảnh báo", 100), ("Thời điểm", 118)]
        self.grid_frame = f = ttk.Frame(lf)
        f.pack(fill="both", expand=True)
        tv = ttk.Treeview(f, columns=[c[0] for c in cols], show=("tree", "headings"), selectmode="browse")
        for name, w in cols:
            tv.heading(name, text=name, anchor="w")
            tv.column(name, width=px(w), minwidth=px(30), stretch=name == "Vấn đề / Lỗi", anchor="w")
        tv.heading("#0", image=self._img["off"], anchor="center", command=self._toggle_all)
        tv.column("#0", width=px(30), minwidth=px(30), stretch=False, anchor="center")
        for tag, color in ROW_BG.items():
            tv.tag_configure(tag, background=color)
        sy = ttk.Scrollbar(f, orient="vertical", command=tv.yview)
        sx = ttk.Scrollbar(f, orient="horizontal", command=tv.xview)
        tv.configure(yscrollcommand=_autoscroll(sy), xscrollcommand=_autoscroll(sx))
        tv.grid(row=0, column=0, sticky="nsew")
        sy.grid(row=0, column=1, sticky="ns")
        sx.grid(row=1, column=0, sticky="ew")
        f.rowconfigure(0, weight=1)
        f.columnconfigure(0, weight=1)
        tv.bind("<<TreeviewSelect>>", self._on_select)
        tv.bind("<Button-1>", self._tv_click)
        tv.bind("<Double-1>", self._tv_double)
        tv.bind("<Return>", lambda e: self._open_detail())
        tv.bind("<Button-3>", self._tv_menu)
        self.tv = tv
        self.l_empty = ttk.Label(f, text="Chọn file Excel ở thanh bên (Dữ liệu → Chọn file…) – dữ liệu sẽ hiện ở đây.\n"
                                         "Chưa có file? Bấm «Tạo file mẫu…» (hộp «2. Dữ liệu») để tạo file dữ liệu giả.",
                                 background=CARD, foreground=MUTED, font=(F, 10), justify="center")

    # ---- tầng dưới: thông báo lỗi + nhật ký
    def _build_bot(self, p):
        pw = ttk.PanedWindow(p, orient="horizontal")
        pw.pack(fill="both", expand=True, pady=(0, 2))
        a = ttk.LabelFrame(pw, text="Thông báo lỗi", padding=4)
        b = ttk.LabelFrame(pw, text="Nhật ký hoạt động", padding=4)
        pw.add(a, weight=1)
        pw.add(b, weight=1)
        self.errbox = self._textbox(a)
        self.logbox = self._textbox(b)

    def _textbox(self, parent):
        f = ttk.Frame(parent)
        f.pack(fill="both", expand=True)
        box = tk.Text(f, wrap="word", font=("Consolas", 9), state="disabled", relief="flat", bg=CARD, fg=INK,
                      highlightthickness=1, highlightbackground="#c5c1b8", padx=6, pady=4, height=6)
        sb = ttk.Scrollbar(f, orient="vertical", command=box.yview)
        box.configure(yscrollcommand=_autoscroll(sb))
        box.grid(row=0, column=0, sticky="nsew")
        sb.grid(row=0, column=1, sticky="ns")
        f.rowconfigure(0, weight=1)
        f.columnconfigure(0, weight=1)
        for tag, color in (("⛔", RED), ("⚠", AMBER), ("✓", GREEN), ("◇", BLUE), ("↻", MUTED)):
            box.tag_configure(tag, foreground=color)
        return box

    def _build_status(self):
        bar = ttk.Frame(self, padding=(8, 2, 8, 3))
        bar.pack(fill="x", side="bottom")
        self.l_stat = ttk.Label(bar, text="")
        self.l_stat.pack(side="left")
        self.l_mode = ttk.Label(bar, text="")
        self.l_mode.pack(side="right")

    # ------------------------------------------------------------------ chọn file / thư mục
    def _load(self):
        if self._running():
            return
        p = filedialog.askopenfilename(title="Chọn file Excel dữ liệu",
                                       filetypes=[("Excel / CSV", "*.xlsx *.xlsm *.csv"), ("Tất cả", "*.*")])
        if p:
            self.load_file(p)
            if self.ds:                   # v44: cuộn khung bên phải tới bước tiếp (thường là hộp «3. Chạy»)
                self._goto_next_step(side_only=True)

    def _reload(self):
        if self.ds and not self._running():
            self.load_file(self.ds.path)

    def _dir_preview(self, path: str, refresh: bool = False) -> dict[str, list[dict]]:
        """Cache kết quả quét thư mục TB khi chưa nạp Excel (tránh os.walk lặp mỗi giây)."""
        if not path or not os.path.isdir(path):
            self._dir_preview_cache = ("", {})
            return {}
        if refresh or self._dir_preview_cache[0] != path:
            self._dir_preview_cache = (path, scan_dir.scan_preview(path))
        return self._dir_preview_cache[1]

    def set_scan_dir(self, raw: str, force: bool = False, warn_invalid: bool = True) -> bool:
        """Gán / đổi / bỏ đường dẫn thư mục TB (từ ô nhập hoặc nút Chọn…) rồi tự lọc file DDK / TBXN."""
        if self._running():
            self.v_dir.set(self.settings.scan_dir or "")
            return False
        path = scan_dir.normalize_dir_input(raw)
        if not path:
            if self.settings.scan_dir or force:
                self.settings.scan_dir = ""
                self._dir_changed()
            else:
                self.v_dir.set("")
            return True
        if not os.path.isdir(path):
            if warn_invalid:
                messagebox.showwarning("Không thấy thư mục", f"Đường dẫn thư mục TB không tồn tại:\n{path}", parent=self)
            return False
        if not force and path == self.settings.scan_dir:
            if self.v_dir.get() != path:
                self.v_dir.set(path)
            return True
        self.settings.scan_dir = path
        self._dir_changed()
        return True

    def _apply_dir_entry(self, force: bool = False, warn_invalid: bool = True) -> bool:
        return self.set_scan_dir(self.v_dir.get(), force=force, warn_invalid=warn_invalid)

    def _pick_dir(self) -> bool:
        if self._running():
            return False
        cur = self.settings.scan_dir
        d = filedialog.askdirectory(title="Chọn thư mục TB chứa file ký số (các thư mục con «TB <số>»)",
                                    initialdir=cur if cur and os.path.isdir(cur) else None)
        if d:
            ok = self.set_scan_dir(d, force=True, warn_invalid=True)
            if ok:                        # v44: gán xong → cuộn khung bên phải tới bước tiếp
                self._goto_next_step(side_only=True)
            return ok
        return False

    def _clear_dir(self):
        if self._running():
            return
        if not self.settings.scan_dir and not self.v_dir.get().strip():
            return
        self.settings.scan_dir = ""
        self._dir_changed()

    def _open_scan_dir(self):
        d = self.settings.scan_dir
        if d and os.path.isdir(d):
            os.startfile(d)

    def _toggle_c(self):
        if self._running():
            self.v_stage_c.set(bool(self.settings.scan_dir))
            return
        if self.v_stage_c.get():
            if not self.settings.scan_dir and not self._pick_dir():
                self.v_stage_c.set(False)
        else:
            self._clear_dir()

    def _dir_changed(self):
        s = self.settings
        self.v_dir.set(s.scan_dir or "")
        self.v_stage_c.set(bool(s.scan_dir))
        self._auto_stages()               # v44: stage_c theo thư mục ngay (kể cả khi chưa nạp Excel) rồi mới lưu
        try:
            config.save_settings(s)
        except OSError:
            pass
        if self.ds:
            self.load_file(self.ds.path)
            if s.scan_dir and self.scan_info:
                self.log_line("ℹ", f"Tự lọc thư mục TB ({_short(s.scan_dir, 40)}): "
                                   f"{self.scan_info.get('dirs', 0)} thư mục TB, "
                                   f"khớp {self.scan_info.get('matched', 0)}/{len(self.ds.hoso)} TB")
            elif not s.scan_dir:
                self.log_line("ℹ", "Đã bỏ gán thư mục Thông báo (tắt giai đoạn 3)")
        else:
            prev = self._dir_preview(s.scan_dir, refresh=True)
            if s.scan_dir:
                nfull = sum(1 for fs in prev.values() if _preview_full(fs))
                self.log_line("ℹ", f"Tự lọc thư mục TB ({_short(s.scan_dir, 40)}): "
                                   f"{len(prev)} thư mục TB ({nfull} có Đơn + Thông báo) – nạp Excel để ghép")
            else:
                self.log_line("ℹ", "Đã bỏ gán thư mục TB")
            self._refresh()
            self._fill_tab()

    def load_file(self, path: str):
        if self._running():
            messagebox.showwarning("Đang chạy", "Dừng chạy trước khi nạp lại dữ liệu.")
            return
        s = self.settings
        self._auto_stages()
        ds = excel_io.load(path)
        self.scan_info = scan_dir.attach(ds, s.scan_dir) if s.scan_dir else {}
        self.store = StateStore(path)
        for h in ds.hoso:  # Số biên nhận VBDLIS đã cấp ở lần chạy trước – cần có trước khi kiểm (P11, chạy lại)
            sbn = self.store.get(h.tb).get("so_bien_nhan")
            if sbn:
                h.so_bien_nhan = str(sbn)
        da_tn = {h.tb for h in ds.hoso if DONE_LEVEL.get(self.store.get(h.tb).get("done", ""), 0) >= 1}
        validator.validate(ds, stage_c=s.stage_c, stage_a=s.stage_a, da_tiep_nhan=da_tn)
        self.ds = ds
        for h in ds.hoso:  # khôi phục tiến độ lần chạy trước
            rec = self.store.get(h.tb)
            if self.store.pending_marks(h.tb):
                h.status = ST_KIEMTAY
                h.errors = rec.get("errors", []) or ["Đã bấm nút ⚠ mà chưa thấy xác nhận – kiểm tra tay trên VBDLIS"]
            elif rec.get("status"):
                h.status = rec["status"]
                h.errors = rec.get("errors", []) if rec["status"] not in DONE_LEVEL else []
            h.worker = rec.get("worker", "")
            h.hoan = bool(rec.get("hoan"))
            if not h.so_bien_nhan and rec.get("so_bien_nhan"):   # VBDLIS đã cấp ở lần chạy trước
                h.so_bien_nhan = str(rec["so_bien_nhan"])
        log.info("Nạp %s: %d TB, %d lỗi cứng", os.path.basename(path), len(ds.hoso), ds.count(BLOCK))
        self.errbox.configure(state="normal")   # thông báo lỗi của file cũ không còn đúng
        self.errbox.delete("1.0", "end")
        self.errbox.configure(state="disabled")
        self.v_excel.set(path)
        self.prog = (0, 0)
        tbs = {h.tb for h in ds.hoso}
        self.checked &= tbs
        if self.selected_tb not in tbs:
            self.selected_tb = ""
        self._fill_grid()
        self._refresh()
        self._fill_tab()
        self.log_line("ℹ", f"Nạp {os.path.basename(path)}: {len(ds.hoso)} TB, "
                           f"{ds.count(BLOCK)} lỗi, {ds.count(FIX)} tự sửa, {ds.count(WARN)} cảnh báo")
        nb = sum(1 for h in ds.hoso if h.blocked)
        if nb:
            self.log_line("⚠", f"{nb} TB sai/thiếu dữ liệu sẽ bị bỏ qua khi chạy: "
                               + ", ".join(h.tb for h in ds.hoso if h.blocked)[:200])
        for i in sorted(ds.all_issues(), key=lambda i: (LEVEL_ORDER.get(i.level, 3), _tb_key(i.tb))):
            if i.level == BLOCK:
                self.log_line("⛔", (f"TB {i.tb} [{i.code}]: " if i.tb else f"[{i.code}]: ") + _strip_tb(i.message),
                              to_log=False)

    # ------------------------------------------------------------------ bảng Excel
    def _row_values(self, h: HoSo):
        b = bucket(h)
        st = h.status or ST_CHUA
        if b == "loi" and h.blocked and not st.startswith("✗"):
            st = "✗ Bỏ qua (lỗi Excel)"
        elif b == "dang":
            st = "▶ đang chạy"
        elif b == "hoan":
            st = "⏸ Tạm hoãn" + (f" · {st}" if st not in (ST_CHUA, ST_CHO) else "")
        if h.step:
            step = h.step
        elif h.blocked and not (h.status or "").startswith("✗") and b == "loi":
            step = "Kiểm tra dữ liệu"
        else:
            step = "—"
        # v44: mã lỗi luôn kèm câu ngắn – lỗi chạy chỉ ghi mã (bản cũ lưu trong StateStore) → catalog.describe;
        # TB chưa có lỗi thì cột «Vấn đề / Lỗi» nói cảnh báo đầu tiên bằng lời (cột «Cảnh báo» vẫn liệt kê các mã)
        probs = [catalog.describe(str(e).strip()) if str(e).strip() in catalog.RUNTIME else e for e in h.errors] + \
                [f"{i.code} – {_strip_tb(i.message)}" for i in h.issues if i.level == BLOCK]
        if not probs:
            probs = [f"⚠ {i.code} – {_strip_tb(i.message) or catalog.RUNTIME.get(i.code, ('', '', ''))[2]}"
                     for i in h.issues if i.level == WARN]
        prob = (probs[0] + (f"  (+{len(probs) - 1})" if len(probs) > 1 else "")) if probs else ""
        warn = "; ".join(sorted({i.code for i in h.issues if i.level in (WARN, FIX)}))
        return (h.tb, h.so_bien_nhan, st, step, h.worker or "—", prob, warn, h.finished_at or "")

    def _row_img(self, h: HoSo):
        return self._img["on" if h.tb in self.checked else "off"]

    def _row_tag(self, h: HoSo) -> str:
        b = bucket(h)
        if b == "chua":
            return "mid" if needs_look(h) else ""
        return ROW_TAG.get(b, "")

    def _visible(self, h: HoSo) -> bool:
        if not _chip_ok(self.filter, h):
            return False
        q = self.v_search.get().strip().lower() if hasattr(self, "v_search") else ""
        if q:
            hay = " ".join([h.tb, h.so_bien_nhan] + [p.get("ho_ten", "") for p in h.chu]).lower()
            return q in hay
        return True

    def _fill_grid(self):
        if not hasattr(self, "tv"):
            return
        keep = self.selected_tb
        y = self.tv.yview()[0]
        self.tv.delete(*self.tv.get_children())
        for h in self.ds.hoso if self.ds else []:
            if self._visible(h):
                tag = self._row_tag(h)
                self.tv.insert("", "end", iid=h.tb, values=self._row_values(h), image=self._row_img(h),
                               tags=(tag,) if tag else ())
        if keep and self.tv.exists(keep):
            self.tv.selection_set(keep)
        self.tv.yview_moveto(y)
        if self.ds and self.ds.hoso:
            self.l_empty.place_forget()
        else:
            self.l_empty.place(relx=0.5, rely=0.5, anchor="center")
            self.l_empty.lift()
        self._paint_filter()

    def _update_row(self, h: HoSo) -> bool:
        """Cập nhật 1 dòng. Trả về True nếu dòng phải ẩn/hiện (cần vẽ lại cả bảng)."""
        vis = self._visible(h)
        if self.tv.exists(h.tb) != vis:
            return True
        if vis:
            tag = self._row_tag(h)
            self.tv.item(h.tb, values=self._row_values(h), image=self._row_img(h), tags=(tag,) if tag else ())
        return False

    def _set_filter(self, key: str, toggle: bool = False):
        self.filter = "all" if (toggle and self.filter == key) else key
        self._fill_grid()

    def _paint_filter(self):
        hs = self.ds.hoso if self.ds else []
        for key, (b, label) in self.chips.items():
            n = sum(1 for h in hs if _chip_ok(key, h))
            b.configure(text=f"{label} ({n})", style="ChipOn.TButton" if self.filter == key else "Chip.TButton")
        vis = set(self.tv.get_children())
        self.l_shown.configure(text=f"Hiển thị {len(vis)} / {len(hs)} dòng")
        self.tv.heading("#0", image=self._img["on" if vis and vis <= self.checked else "off"])
        self._paint_tbchip()

    def _paint_tbchip(self):
        if self.selected_tb:
            self.b_tbchip.configure(text=f"Đang lọc TB {self.selected_tb}  ×")
        self._chip_flow.show(self.b_tbchip, bool(self.selected_tb))

    def _clear_tb_filter(self):
        self.selected_tb = ""
        sel = self.tv.selection()
        if sel:
            self.tv.selection_remove(*sel)
        self._paint_tbchip()
        self._paint_tbbox()
        self._fill_tab()

    def _on_select(self, _e=None):
        sel = self.tv.selection()
        if sel and sel[0] != self.selected_tb:
            self.selected_tb = sel[0]
            if self.detail and self.detail.winfo_exists():
                self.detail.show(self._hoso(self.selected_tb))
            self._paint_tbchip()
            self._paint_tbbox()
            self._fill_tab()

    def _tv_click(self, e):
        if self.tv.identify_region(e.x, e.y) in ("tree", "cell") and self.tv.identify_column(e.x) == "#0":
            tb = self.tv.identify_row(e.y)
            if tb:
                self.checked.symmetric_difference_update({tb})
                h = self._hoso(tb)
                if h:
                    self._update_row(h)
                self._paint_run_btn()
                return "break"
        return None

    def _toggle_all(self):
        vis = set(self.tv.get_children())
        if vis and vis <= self.checked:
            self.checked -= vis
        else:
            self.checked |= vis
        self._fill_grid()
        self._paint_run_btn()

    def _tv_double(self, e):
        tb = self.tv.identify_row(e.y)
        if not tb or self.tv.identify_column(e.x) == "#0":
            return
        h = self._hoso(tb)
        if h and h.screenshot and os.path.isfile(h.screenshot):
            os.startfile(h.screenshot)
        else:
            self._open_detail()

    def _tv_menu(self, e):
        tb = self.tv.identify_row(e.y)
        if not tb:
            return
        if tb not in self.tv.selection():
            self.tv.selection_set(tb)
        h = self._hoso(tb)
        if h is None:
            return
        running = self._running()
        has_shot = bool(h.screenshot and os.path.isfile(h.screenshot))
        target, pend = self._resolve_target(h)
        m = tk.Menu(self, tearoff=0)
        m.add_command(label="Xem ảnh chụp lỗi", state="normal" if has_shot else "disabled",
                      command=lambda: os.startfile(h.screenshot))
        m.add_command(label="Chạy riêng TB này", state="disabled" if running or h.blocked else "normal",
                      command=lambda: self._run(only={tb}))
        m.add_command(label="Chi tiết TB…", command=self._open_detail)
        m.add_separator()
        m.add_command(label="✎ Sửa dữ liệu TB này…", state="disabled" if running else "normal",
                      command=lambda: self.open_editor(tb))
        m.add_command(label="➕ Thêm TB mới…", state="disabled" if running else "normal",
                      command=lambda: self.open_editor(add_tb=True))
        m.add_command(label="🗑 Xoá TB này khỏi file…", state="disabled" if running else "normal",
                      command=lambda: self._delete_tb(tb))
        m.add_separator()
        m.add_command(label="Đã kiểm — đánh dấu xong bước này" + (f" ({target})" if target else ""),
                      state="normal" if target and not running else "disabled",
                      command=lambda: self._mark_checked(h, target, pend))
        m.add_command(label="Cho chạy lại từ đầu giai đoạn",
                      state="normal" if h.status == ST_KIEMTAY and not running else "disabled",
                      command=lambda: self._allow_rerun(h, pend))
        m.add_separator()
        tgt = self._tbs_for_status() if tb in self.checked else [tb]
        who = f"TB {tb}" if len(tgt) == 1 else f"{len(tgt)} TB đã tick"
        sm = tk.Menu(m, tearoff=0)
        for key, label in STATUS_OPTS:
            sm.add_command(label=label, command=lambda k=key: self.set_status(tgt, k))
        m.add_cascade(label=f"Đặt trạng thái – {who}", menu=sm, state="disabled" if running else "normal")
        m.add_command(label="Dò số biên nhận trên VBDLIS (chỉ đọc)…",
                      state="disabled" if running else "normal", command=self.find_sbn_ui)
        try:
            m.tk_popup(e.x_root, e.y_root)
        finally:
            m.grab_release()

    def _resolve_target(self, h: HoSo) -> tuple[str, str]:
        """TB «Cần kiểm tra tay»: mốc ⚠ đang treo → trạng thái nếu người dùng xác nhận đã làm xong."""
        if h.status != ST_KIEMTAY or not self.store:
            return "", ""
        pend = self.store.pending_marks(h.tb)
        text = "; ".join(pend)
        if "Trả hồ sơ" in text:
            return ST_XONG, text
        if "→ Trả kết quả" in text:
            # đã Thực thi → Trả kết quả nhưng CHƯA «Trả hồ sơ» → chưa ✓ Xong; lượt sau chỉ mở lại hồ sơ + Trả hồ sơ
            return ST_CHUYENLD, text
        if "→ Lãnh đạo" in text:
            return ST_CHUYENLD, text
        if "→ Chuyên viên" in text or "→ Nhập đơn" in text:
            return ST_TIEPNHAN, text
        # 5 tác vụ (chưa Chuyển tiếp → Trả kết quả): vẫn ◐, lượt sau làm tiếp, bỏ qua tác vụ đã tích «Đã xử lý».
        # KHÔNG ghi ✓ Xong – hồ sơ chưa chuyển Trả kết quả.
        if any(k in text for k in QT_CODE_C):
            return ST_CHUYENLD, text
        if not pend:
            rec = self.store.get(h.tb)
            step = rec.get("step") or h.step or ""
            errs = h.errors or rec.get("errors") or []
            if step.startswith("Chuyển tiếp → Trả kết quả") and any(str(e).startswith("M-KETISO") for e in errs):
                return ST_CHUYENLD, "Kết ISO (ô «Đã xử lý» chưa tự tích)"
        return "", text

    def _clear_kiemtay(self, h: HoSo, status: str, done: str):
        self.store.update(h.tb, status=status, done=done, errors=[], step="")
        h.status, h.errors, h.step = status, [], ""
        h.issues = [i for i in h.issues if i.code[:2] not in ("W-", "K-", "S-", "M-")]
        if self._update_row(h):     # đổi trạng thái → dòng phải rời / vào bộ lọc đang chọn (vd «⚠ Kiểm tay»)
            self._fill_grid()
        self._refresh()
        self._fill_tab()

    def _mark_checked(self, h: HoSo, new: str, pend: str):
        if not new or self._running():
            return
        extra = ""
        if new == ST_CHUYENLD and "→ Trả kết quả" in pend:
            extra = "\n\nLượt sau app chỉ còn mở lại hồ sơ và bấm «Trả hồ sơ» (không làm lại 5 tác vụ)."
        elif new == ST_CHUYENLD and (any(k in pend for k in QT_CODE_C) or "Kết ISO" in pend):
            # v44: plan C không còn mở «Giấy tờ đính kèm» (Chuyển tiếp tích bù ô đó); tác vụ đã tích thì precheck bỏ qua
            extra = ("\n\nLượt sau app làm tiếp 5 tác vụ: tác vụ đã tích «Đã xử lý» (Cập nhật dữ liệu pháp lý / "
                     "Lưu kho hồ sơ quét / Kết ISO) thì bỏ qua; Lưu kho đã có đủ hồ sơ quét thì app chỉ tích «Đã xử lý», "
                     "không đẩy lại file (thiếu giấy tờ thì app dừng, không thêm hồ sơ quét thứ hai). "
                     "Tác vụ đã xong mà chưa tích «Đã xử lý» trên VBDLIS thì bạn tích tay trước.")
        if not messagebox.askyesno("Đã kiểm tay", (
                f"TB {h.tb}: bạn đã mở VBDLIS và thấy bước «{pend}» ĐÃ thực hiện xong?\n\n"
                f"App sẽ ghi TB này là «{new}» và lượt sau chạy tiếp giai đoạn kế tiếp.{extra}")):
            return
        if new == ST_CHUYENLD and STEP_THUCTHI_KQ in self.store.pending_marks(h.tb):
            # ghi mốc xác nhận để Engine._sau_thuc_thi biết: lượt sau chỉ mở lại hồ sơ + «Trả hồ sơ»
            self.store.mark(h.tb, "xacnhan", STEP_THUCTHI_KQ)
        self.store.resolve_marks(h.tb, f"đã kiểm tay → {new}")
        old = self.done_status(h.tb)
        done = new if DONE_LEVEL.get(new, 0) >= DONE_LEVEL.get(old, 0) else old
        self._clear_kiemtay(h, new, done)
        self.log_line("✓", f"TB {h.tb}: người dùng xác nhận đã xong «{pend}» → {new}")

    def _allow_rerun(self, h: HoSo, pend: str):
        if self._running():
            return
        if not messagebox.askyesno("Cho chạy lại", (
                f"TB {h.tb}: chỉ làm khi bạn đã kiểm trên VBDLIS rằng bước «{pend or 'đang treo'}» CHƯA được thực hiện.\n\n"
                "Nếu thực ra đã thực hiện, chạy lại sẽ NHẬP TRÙNG hồ sơ. Tiếp tục?"), icon="warning"):
            return
        self.store.resolve_marks(h.tb, "cho chạy lại từ đầu giai đoạn")
        done = self.done_status(h.tb)
        self._clear_kiemtay(h, done or ST_CHUA, done)
        self.log_line("ℹ", f"TB {h.tb}: mở khóa, lượt sau chạy lại từ đầu giai đoạn đang dở")

    def move_selection(self, step: int):
        kids = list(self.tv.get_children())
        if not kids:
            return
        i = kids.index(self.selected_tb) if self.selected_tb in kids else -1
        j = max(0, min(len(kids) - 1, i + step))
        self.tv.selection_set(kids[j])
        self.tv.see(kids[j])

    def _hoso(self, tb) -> HoSo | None:
        if not self.ds:
            return None
        for h in self.ds.hoso:
            if h.tb == tb:
                return h
        return None

    def done_status(self, tb: str) -> str:
        return self.store.get(tb).get("done", "") if self.store else ""

    def _level(self, h: HoSo) -> int:
        return max(DONE_LEVEL.get(h.status, 0), DONE_LEVEL.get(self.done_status(h.tb), 0))

    def _open_detail(self):
        if not self.ds:
            return
        h = self._hoso(self.selected_tb)
        if h is None:
            kids = self.tv.get_children()
            if not kids:
                return
            self.tv.selection_set(kids[0])
            h = self._hoso(kids[0])
        if not self.detail or not self.detail.winfo_exists():
            self.detail = DetailWindow(self)
        self.detail.show(h)
        self.detail.lift()
        self.detail.focus_set()

    # ------------------------------------------------------------------ các tab phía trên
    def _shown(self) -> list[HoSo]:
        hs = self.ds.hoso if self.ds else []
        if self.selected_tb:
            return [h for h in hs if h.tb == self.selected_tb]
        return list(hs)

    @staticmethod
    def _refill(tv, rows, tags=None):
        y = tv.yview()[0]
        tv.delete(*tv.get_children())
        for i, r in enumerate(rows):
            tv.insert("", "end", values=r, tags=(tags[i],) if tags and tags[i] else ())
        tv.yview_moveto(y)

    @staticmethod
    def _set_cards(labels, values):
        for lb, v in zip(labels, values):
            lb.configure(text=str(v))

    def _issues(self, prefix: str = "", shown=None) -> list:
        """Lỗi kiểm tra dữ liệu (không gồm lỗi lúc chạy) của các TB đang hiện; mã bắt đầu bằng prefix."""
        if not self.ds:
            return []
        tbs = {h.tb for h in (shown if shown is not None else self._shown())}
        out = [i for i in self.ds.all_issues() if (i.tb in tbs or (not i.tb and not self.selected_tb))
               and i.code.startswith(prefix) and i.code[:2] not in ("W-", "K-", "S-", "M-")]
        return sorted(out, key=lambda i: (LEVEL_ORDER.get(i.level, 3), _tb_key(i.tb), i.code))

    def _iss_rows(self, issues):
        tag = {BLOCK: "block", FIX: "fix", WARN: "warn"}
        rows = [(i.tb or "—", i.where or "—", i.code, LEVEL_NAME.get(i.level, i.level), _strip_tb(i.message))
                for i in issues]
        return rows, [tag.get(i.level, "") for i in issues]

    def _fill_tab(self):
        """Vẽ tab đang mở. Tra theo khung tab (không theo thứ tự) – v44 đã bỏ 3 tab Biên nhận / Chủ / Thửa."""
        self._tab_dirty = False
        try:
            cur = self.nb.select()
        except tk.TclError:
            return
        fill = {str(self.tab_ov): self._fill_overview, str(self.tab_workers): self._paint_workers,
                str(self.t_gt["frame"]): self._fill_gt}
        for d, fn in ((self.t_bn, self._fill_bn), (self.t_chu, self._fill_chu), (self.t_thua, self._fill_thua)):
            if d:                                   # chỉ khi ai đó dựng lại các tab cũ (_build_top_v43_tabs)
                fill[str(d["frame"])] = fn
        if str(cur) in fill:
            try:
                fill[str(cur)]()
            except Exception:
                log.exception("Lỗi vẽ tab")

    def _fill_overview(self):
        hs = self.ds.hoso if self.ds else []
        nb = sum(1 for h in hs if h.blocked)
        self._set_cards(self.c_ov, [len(hs), len(hs) - nb, nb, sum(1 for h in hs if h.status == ST_XONG)])
        self._set_cards(self.c_ov2, [sum(1 for h in hs if h.status == ST_CHUYENLD),
                                     sum(1 for h in hs if h.status == ST_KIEMTAY),
                                     sum(1 for h in hs if (h.status or "").startswith("✗") and not h.blocked),
                                     ""])
        m, top = max(self.engine.fails.values(), default=0) if self.engine else 0, catalog.CIRCUIT_BREAKER
        self.c_ov2[3].configure(text=f"{m} / {top}", foreground=RED if m >= top else AMBER if m else INK)
        iss = self._issues()
        tag = {BLOCK: "block", FIX: "fix", WARN: "warn"}
        self._refill(self.tv_ov, [(i.code, LEVEL_NAME.get(i.level, i.level), i.tb or "File", i.where or "—",
                                   _strip_tb(i.message)) for i in iss], [tag.get(i.level, "") for i in iss])

    def _fill_bn(self):
        """Không dùng từ v44 (tab «Biên nhận» đã bỏ khỏi Notebook) – giữ lại."""
        d, hs, shown = self.t_bn, (self.ds.hoso if self.ds else []), self._shown()
        tbad = {i.tb for h in hs for i in h.issues if i.code.startswith("T") and i.level == BLOCK}
        q = self.settings.quy_trinh or "—"
        self._set_cards(d["c1"], [q if len(q) <= 34 else q[:33] + "…",
                                  f"{len(hs) - len(tbad)} / {len(hs)}",
                                  sum(1 for h in hs for i in h.issues if i.code == "T06"),
                                  sum(1 for h in hs if self._level(h) >= 1)])
        d["c1"][0].configure(style="ValSm.TLabel")
        self._set_cards(d["c2"], [sum(1 for h in hs if self._level(h) >= 2),
                                  sum(1 for h in hs if self._level(h) >= 3), len(tbad)])
        self._refill(d["tv"], [(h.tb, h.so_bien_nhan, h.dia_chi, (h.nguoi_nop or {}).get("ho_ten", ""))
                               for h in shown], ["block" if h.tb in tbad else "" for h in shown])
        rows, tags = [], []
        for h in shown:
            rec = self.store.get(h.tb) if self.store else {}
            hist = [(m, False) for m in rec.get("marks", [])] + [(m, True) for m in rec.get("marks_done", [])]
            steps: dict[str, dict] = {}
            note = ""
            for m, old in hist:
                kind, _, rest = m.partition(":")
                name, _, when = rest.rpartition("@")
                if kind == "kiemtay":
                    note = f"{name} ({when})"
                    continue
                e = steps.setdefault(name, {"bam": "", "xacnhan": "", "old": old})
                e[kind] = when
                e["old"] = e["old"] and old
            for name, e in steps.items():
                pending = e["bam"] and not e["xacnhan"] and not e["old"]
                rows.append((h.tb, name, e["bam"] or "—", e["xacnhan"] or ("⚠ chưa thấy" if pending else "—"),
                             note if e["old"] else ("Đang treo – kiểm tay" if pending else "")))
                tags.append("warn" if pending else ("muted" if e["old"] else ""))
        self._refill(d["iss"], rows, tags)

    def _fill_lvl_cards(self, labels, issues):
        self._set_cards(labels, [sum(1 for i in issues if i.level == WARN), sum(1 for i in issues if i.level == FIX),
                                 sum(1 for i in issues if i.level == BLOCK)])

    def _fill_chu(self):
        """Không dùng từ v44 (tab «Chủ sử dụng» đã bỏ khỏi Notebook) – giữ lại."""
        d, hs, shown = self.t_chu, (self.ds.hoso if self.ds else []), self._shown()
        all_c = [i for h in hs for i in h.issues if i.code.startswith("C")]
        chu = [p for h in hs for p in h.chu]
        self._set_cards(d["c1"], [len(chu), sum(1 for p in chu if re.fullmatch(r"\d{12}", p.get("so_giay_to", "") or "")),
                                  sum(1 for i in all_c if i.code == "C04"), sum(1 for i in all_c if i.level == BLOCK)])
        self._fill_lvl_cards(d["c2"], all_c)
        cbad = {(i.tb, i.where) for i in all_c if i.level == BLOCK}
        rows, tags = [], []
        for h in shown:
            for k, p in enumerate(h.chu, 1):
                rows.append((h.tb, k, p.get("ho_ten", ""), p.get("so_giay_to", ""), p.get("nam_sinh", ""),
                             p.get("gioi_tinh", ""), p.get("dia_chi", "")))
                tags.append("block" if (h.tb, f"Chủ {k}") in cbad else "")
        self._refill(d["tv"], rows, tags)
        self._refill(d["iss"], *self._iss_rows(self._issues("C", shown)))

    def _fill_thua(self):
        """Không dùng từ v44 (tab «Thửa đất» đã bỏ khỏi Notebook) – giữ lại."""
        d, hs, shown = self.t_thua, (self.ds.hoso if self.ds else []), self._shown()
        all_d = [i for h in hs for i in h.issues if i.code.startswith("D")]
        self._set_cards(d["c1"], [sum(len(h.thua) for h in hs)] +
                        [sum(1 for i in all_d if i.code == c) for c in ("D05", "D07", "D03")])
        self._fill_lvl_cards(d["c2"], all_d)
        dbad = {(i.tb, i.where) for i in all_d if i.level == BLOCK}
        rows, tags = [], []
        for h in shown:
            for k, t in enumerate(h.thua, 1):
                goc = t.get("mdsd_goc", "") or t.get("mdsd", "")
                rows.append((h.tb, f"{t.get('so_to', '?')}.{t.get('so_thua', '?')}",
                             t.get("dien_tich") or t.get("dien_tich_raw", ""), goc, t.get("mdsd", ""),
                             t.get("thoi_han", ""), t.get("nguon_goc", "")))
                tags.append("block" if (h.tb, f"Thửa {k}") in dbad else ("fix" if goc != t.get("mdsd", "") else ""))
        self._refill(d["tv"], rows, tags)
        self._refill(d["iss"], *self._iss_rows(self._issues("D", shown)))

    def _fill_gt(self):
        d, hs, shown = self.t_gt, (self.ds.hoso if self.ds else []), self._shown()
        s = self.settings
        # v44 – luật Bắc Lũng (như khi chạy, parsing.chon_file): Đơn đăng ký + Thông báo từng thửa (TBT tờ_thửa;
        # không có TBT thì TBXN); Giấy tờ có thì liệt kê, không bắt buộc. Trước đây đếm kiểu Việt Yên «DDK + TBXN».
        def label_of(f: dict) -> str:
            k = f.get("kind") or ""
            return (FILE_KIND_LABEL.get(k, "File khác") + (f" {f.get('to')}_{f.get('thua')}" if k == "TBT" else "")
                    + (f" ({k})" if k else ""))

        groups = ((("DDK",), "Đơn đăng ký (DDK)"), (("GT",), ""),
                  (("TBT", "TBXN"), "Thông báo (KH ….TBXN gộp mọi thửa / TBT tờ_thửa)"))
        if not self.ds and s.scan_dir and os.path.isdir(s.scan_dir):
            prev = self._dir_preview(s.scan_dir)
            nfull = sum(1 for fs in prev.values() if _preview_full(fs))
            nlong = sum(1 for fs in prev.values() for f in fs if len(f["path"]) >= 260)
            self._set_cards(d["c1"], [f"{nfull} / {len(prev)}", len(prev) - nfull, nlong, 0])
            self._set_cards(d["c2"], ["Bật (chờ nạp Excel)", 0, 0])
            d["c2"][0].configure(style="ValSm.TLabel")
            rows, tags = [], []
            for tb, tb_files in prev.items():
                for kinds, need in groups:
                    fs = [f for f in tb_files if f["kind"] in kinds]
                    if not fs:
                        if need:                     # Giấy tờ không bắt buộc → không báo thiếu
                            rows.append((tb, need, "(thiếu)", "✗ Thiếu file"))
                            tags.append("block")
                        continue
                    for f in fs:
                        long_ = len(f["path"]) >= 260
                        chk = (f"⚠ Đường dẫn dài {len(f['path'])} ký tự") if long_ else "✓ Có (chờ nạp Excel)"
                        rows.append((tb, label_of(f), f["path"], chk))
                        tags.append("warn" if long_ else "muted")
            self._refill(d["tv"], rows, tags)
            self._refill(d["iss"], [], [])
            return
        all_p = [i for h in hs for i in h.issues if i.code.startswith("P")]
        nfull = sum(1 for h in hs if not _files_missing(h))
        self._set_cards(d["c1"], [f"{nfull} / {len(hs)}", (len(hs) - nfull) if s.scan_dir else "—",
                                  sum(1 for i in all_p if i.code == "P03"), sum(1 for i in all_p if i.level == BLOCK)])
        self._set_cards(d["c2"], ["Bật" if s.scan_dir else "Tắt (chưa gán thư mục quét)",
                                  sum(1 for h in hs if self._level(h) >= 3),
                                  sum(1 for h in hs if h.status == ST_KIEMTAY)])
        d["c2"][0].configure(style="ValSm.TLabel")
        rows, tags = [], []
        if s.scan_dir or any(h.files for h in hs):
            order = {"DDK": 0, "GT": 1, "TBT": 2, "TBXN": 3}
            for h in shown:
                pairs = {P.key_thua(t.get("so_to"), t.get("so_thua")) for t in h.thua}
                kh = P.chon_file(h.files, h.thua)["kh"]   # file tên «KH 2959.07498.<tờ>.<thửa>….DDK/.TBXN.pdf»
                for f in sorted(h.files, key=lambda f: order.get(f.get("kind"), 4)):
                    long_ = len(f["path"]) >= 260
                    ok = os.path.isfile(f["path"])
                    other = f.get("kind") == "TBT" and P.key_thua(f.get("to"), f.get("thua")) not in pairs
                    r = kh.get(f.get("kind")) or {}
                    dung = r.get("chosen") or ""              # file KH sẽ đẩy cho loại này (rỗng: đợt trước)
                    if long_:
                        chk, tag = "⚠ Đường dẫn dài " + str(len(f["path"])) + " ký tự", "warn"
                    elif not ok:
                        chk, tag = "✗ Không thấy file", "block"
                    elif other:
                        chk, tag = "⚠ Thửa khác – bỏ qua (P04)", "warn"
                    elif f["path"] in r.get("invalid", ()):
                        chk, tag = "✗ Tên ghi thửa ngoài hồ sơ (P05)", "block"
                    elif dung and f["path"] != dung and f["path"] in r.get("group", ()):
                        chk, tag = "✓ Bản tách / bản trùng – cùng nội dung, không đẩy lại", "muted"
                    elif dung and f["path"] != dung:
                        chk, tag = f"⚠ Không dùng – app đẩy {os.path.basename(dung)} (P07)", "warn"
                    elif not dung and f["path"] in r.get("files", ()):
                        chk, tag = "⚠ Chưa dùng được – xem cảnh báo", "warn"   # nhóm KH chưa đủ thửa / khác nội dung
                    elif f.get("kind") == "TBT" and kh["TBXN"]["chosen"]:
                        chk, tag = "⚠ Không dùng – đã có Thông báo gộp (P04)", "warn"
                    else:
                        chk, tag = "✓ Có", ""
                    rows.append((h.tb, label_of(f), f["path"], chk))
                    tags.append(tag)
                for need in _files_missing(h):         # nhãn thiếu lấy đúng từ luật chọn file khi chạy
                    rows.append((h.tb, need, "(thiếu)", "✗ Thiếu file"))
                    tags.append("block")
        self._refill(d["tv"], rows, tags)
        self._refill(d["iss"], *self._iss_rows(self._issues("P", shown)))

    # ------------------------------------------------------------------ luồng (bảng Tổng quan)
    def _paint_workers(self):
        s = self.settings
        want = {f"w{n}" for n in range(1, s.workers + 1)}
        for tv in self.tv_ws:
            for iid in tv.get_children():
                if iid not in want:
                    tv.delete(iid)
        done, fail = collections.Counter(), collections.Counter()
        for h in (self.ds.hoso if self.ds else []):
            if h.worker:
                b = bucket(h)
                if b in ("xong", "do"):
                    done[h.worker] += 1
                elif b in ("loi", "kiemtay") and not h.blocked:
                    fail[h.worker] += 1
        cnt = collections.Counter()
        chon = set(config.parse_luong(s.chi_luong, s.workers)[0])
        for n in range(1, s.workers + 1):
            st, tb, note = self.workers_state.get(n, ("", "", ""))
            ngoai = s.chi_luong and n not in chon and not st
            sst, smsg = self.sessions.get(n, ("", "Chưa kiểm"))
            acc = s.tai_khoan or "—"
            if sst == "ok":
                for pre in ("Đã đăng nhập ", "Phiên "):
                    if smsg.startswith(pre):
                        acc = smsg[len(pre):].split(" ")[0] or acc
            tabs = {"off": "0", "tabs": "≥2", "": "—"}.get(sst, "1")
            h = self._hoso(tb) if tb else None
            if st == "chạy" and h is not None:
                state = f"▶ {h.step or note or 'đang làm'}"
            elif st == "captcha":
                state = f"⚠ {note or 'Vui lòng giải CAPTCHA'}"
            elif st == "lỗi":
                state = f"⛔ {note}"
            elif ngoai:
                state = "○ Không chạy (ngoài ô Chỉ chạy luồng)"
            else:
                state = {"xong": "✓ hết việc", "dừng": "đã dừng"}.get(st) or f"● Rảnh ({smsg})"
            hid = self.hidden.get(n)
            bad = st == "lỗi" or sst in ("err", "login", "tabs")
            cap = st == "captcha"
            running = st in ("chạy", "captcha") and bool(tb)
            cnt["lỗi" if bad else "chạy" if running else "xong" if st == "xong" else "ngoài" if ngoai else "rảnh"] += 1
            cnt["ẩn"] += bool(hid)
            tb_txt = f"TB {tb}" if running else "—"
            win = "Chưa mở" if sst == "off" else {True: "Ẩn", False: "Hiện"}.get(hid, "—")
            since = self.w_since.get(n)
            step = (h.step or note or "đang làm") if running and h is not None else ""
            note = _strip_tb(note)
            if running and not cap and note in (step, f"TB {tb}"):
                note = ""
            if not running and st not in ("lỗi", "xong", "dừng", "captcha"):
                note = smsg
            tag = "err" if bad else "vis" if cap else ("run" if running else ("vis" if hid is False else ""))
            tags = (tag,) if tag else ()
            _pp, has_data = chrome.profile_status(n, s)
            prof_txt = f"w{n} ({'đã lưu' if has_data else 'mới'})"
            rows = {self.tv_w: (f"L{n}", config.port_of(n), acc, tabs, tb_txt, state + (" [Ẩn]" if hid else "")),
                    self.tv_wl: (f"L{n}", config.port_of(n), prof_txt, acc, win, tabs, tb_txt, step or "—",
                                 since.strftime("%H:%M:%S") if running and since else "—",
                                 done.get(f"L{n}", 0), fail.get(f"L{n}", 0),
                                 {"xong": "✓ hết việc", "dừng": "đã dừng", "lỗi": f"⛔ {note}",
                                  "captcha": f"⚠ {note or 'Vui lòng giải CAPTCHA'}"}.get(st, note or "")),
                    }
            iid = f"w{n}"
            for tv in self.tv_ws:
                vals = rows[tv]
                if tv.exists(iid):
                    tv.item(iid, values=vals, tags=tags if tv is self.tv_wl or tag != "run" else ())
                else:
                    tv.insert("", "end", iid=iid, values=vals, tags=tags if tv is self.tv_wl or tag != "run" else ())
        lm_txt = "Tự động" if s.login_mode == "auto" else "Thủ công"
        self.l_wsum.configure(text=(
            f"{s.workers} luồng"
            + (f" (chỉ chạy L{', L'.join(map(str, sorted(chon)))})" if s.chi_luong and chon else "")
            + f" · Đăng nhập: {lm_txt} · ▶ đang làm {cnt['chạy']} · ● rảnh {cnt['rảnh']} · "
            f"✓ hết việc {cnt['xong']} · ⛔ lỗi {cnt['lỗi']} · cửa sổ ẩn {cnt['ẩn']}/{s.workers}"
            f"   (tự cập nhật – {datetime.now():%H:%M:%S})"))

    def _w_of(self, e) -> int:
        iid = e.widget.identify_row(e.y)
        return int(iid[1:]) if iid.startswith("w") and iid[1:].isdigit() else 0

    def _w_double(self, e):
        n = self._w_of(e)
        if n:
            self.hide_show(n, not self.hidden.get(n, False))

    def _w_menu(self, e):
        n = self._w_of(e)
        if not n:
            return
        tv = e.widget
        if f"w{n}" not in tv.selection():
            tv.selection_set(f"w{n}")
        ns = [int(i[1:]) for i in tv.selection() if i.startswith("w") and i[1:].isdigit()] or [n]
        who = f"L{n}" if len(ns) == 1 else f"{len(ns)} luồng đã chọn"
        running = self._running()
        m = tk.Menu(self, tearoff=0)
        m.add_command(label=f"Mở Chrome (thủ công) – {who}", command=lambda: self.open_chrome_many(ns))
        m.add_command(label=f"Tự động đăng nhập… – {who}",
                      command=lambda: self._open_login(mode="auto", target_ns=ns))
        m.add_command(label=f"Kiểm phiên – {who}", command=lambda: [self.check_session(k) for k in ns])
        m.add_separator()
        m.add_command(label=f"Hiện cửa sổ Chrome {who}", command=lambda: self.hide_show_many(ns, False))
        m.add_command(label=f"Ẩn cửa sổ Chrome {who}", command=lambda: self.hide_show_many(ns, True))
        m.add_command(label=f"Đóng Chrome – {who}", command=lambda: self.close_chrome_many(ns))
        m.add_separator()
        m.add_command(label=f"Mở thư mục hồ sơ Chrome ({f'w{n}' if len(ns) == 1 else 'thư mục gốc'})",
                      command=lambda: self.open_profiles_dir(n if len(ns) == 1 else None))
        m.add_command(label=f"Xóa dữ liệu phiên (reset hồ sơ) – {who}…",
                      state="disabled" if running else "normal",
                      command=lambda: self.reset_profiles_ui(ns))
        m.add_command(label=f"Dùng hồ sơ Chrome có sẵn cho L{n}…", state="disabled" if running else "normal",
                      command=lambda: self.import_profile_ui(n))
        m.add_separator()
        m.add_command(label=f"Xếp lưới kín màn hình – {who}", command=lambda: self.arrange("grid", ns))
        m.add_command(label=f"Xếp lưới 3/5 bên phải – {who}", command=lambda: self.arrange("right", ns))
        try:
            m.tk_popup(e.x_root, e.y_root)
        finally:
            m.grab_release()

    # ------------------------------------------------------------------ vẽ trạng thái chung
    def _refresh(self):
        """Vẽ lại mọi thứ không phải từng dòng bảng: thanh bên, nút chạy, chip, thanh trạng thái, banner."""
        s = self.settings
        running = self._running()
        ds = self.ds
        # Dữ liệu
        if not ds:
            self._hint(self.v_excel_hint, "Chọn file .xlsx / .csv (mỗi TB một dòng)")
            self.l_excel_hint.configure(foreground=MUTED)
            for lb in self.l_cnt.values():
                lb.configure(text="")
        else:
            for lvl, lb in self.l_cnt.items():
                lb.configure(text=f"{LEVEL_NAME[lvl]}: {ds.count(lvl)}")
            nb = sum(1 for h in ds.hoso if h.blocked)
            ferr = [i for i in ds.file_issues if i.level == BLOCK]
            if ferr:
                self._hint(self.v_excel_hint, f"⛔ {ferr[0].message}")
                self.l_excel_hint.configure(foreground=RED)
            elif nb:
                self._hint(self.v_excel_hint, f"⚠ {len(ds.hoso)} TB đọc được · {nb} TB lỗi dữ liệu sẽ bỏ qua")
                self.l_excel_hint.configure(foreground=AMBER)
            else:
                self._hint(self.v_excel_hint, "")
        if self.v_excel_hint.get():
            if not self.l_excel_hint.winfo_ismapped():
                self.l_excel_hint.pack(fill="x", pady=(2, 0), after=self._cnt_frame)
        else:
            self.l_excel_hint.pack_forget()
        # thư mục TB (file ký số)
        dir_tip = ((s.scan_dir + "\n\n" if s.scan_dir else "")
                   + "Thư mục chứa các thư mục con «TB <số>» (chọn thư mục đợt hoặc thư mục thôn), mỗi thư mục có PDF "
                     "Đơn đăng ký và Thông báo:\n"
                     "• từ 03/12/2026: KH 2959.07498.<tờ>.<thửa>[-<tờ>.<thửa>…].DDK.pdf + ….TBXN.pdf (Thông báo gộp "
                     "mọi thửa; tên dài thì các bản tách giống hệt nhau – app đẩy 1 bản)\n"
                     "• đợt trước: DDK.pdf + mỗi thửa một TBT <tờ>_<thửa>.pdf\n"
                     "Cùng số TB có cả «TB WORD…», «TB PDF…» và thư mục thôn → app dùng thư mục đủ Đơn + Thông báo. "
                     "File Giấy tờ (nếu có) app không đẩy lên")
        if not s.scan_dir:
            # P11 (validator): TB chưa có số biên nhận cần file trong thư mục này để Tiếp nhận
            n11 = self._n_can_thu_muc()
            if n11:
                self._hint(self.v_dir_hint, f"⚠ Chưa gán thư mục Thông báo – {n11} TB cần file trong thư mục này để "
                                            "Tiếp nhận (P11); giai đoạn 3 cũng cần")
                dir_fg = AMBER
            else:
                self._hint(self.v_dir_hint, "Chưa gán thư mục Thông báo – chỉ cần cho giai đoạn 3 "
                                            "(Lưu kho hồ sơ quét)")
                dir_fg = MUTED
        elif not os.path.isdir(s.scan_dir):
            self._hint(self.v_dir_hint, "⛔ Không thấy thư mục này nữa – chọn lại")
            dir_fg = RED
        elif not ds:
            prev = self._dir_preview(s.scan_dir)
            n = len(prev)
            nfull = sum(1 for fs in prev.values() if _preview_full(fs))
            self._hint(self.v_dir_hint, f"{_short(s.scan_dir)}: {n} thư mục TB ({nfull} có Đơn + Thông báo)")
            dir_fg = GREEN if n and nfull == n else AMBER
        else:
            full = sum(1 for h in ds.hoso if _files_ok(h))
            tot = len(ds.hoso)
            if full == tot:
                self._hint(self.v_dir_hint, f"✓ {_short(s.scan_dir)}: {full}/{tot} TB đủ file (Đơn + Thông báo)")
                dir_fg = GREEN
            else:
                self._hint(self.v_dir_hint, f"⚠ {_short(s.scan_dir)}: {full}/{tot} TB đủ file · {tot - full} thiếu / "
                                            "sai – xem tab «Giấy tờ»")
                dir_fg = AMBER
        for lb in self._dir_hint_labels:
            lb.configure(foreground=dir_fg)
            _Tip.set(lb, dir_tip)
        has_dir = bool(s.scan_dir)
        dir_ok = has_dir and os.path.isdir(s.scan_dir)
        # điều khiển
        ok, why = self._can_run()
        self._paint_run_btn(ok, why)
        stopping = running and self.engine._stop.is_set()
        self.b_pause.state(["!disabled"] if running and not stopping else ["disabled"])
        self.b_pause.configure(text="▶ Chạy tiếp" if running and self.engine.paused else "‖ Tạm dừng")
        self.b_stop.state(["!disabled"] if running and not stopping else ["disabled"])
        self.b_stop.configure(text="… đang dừng" if stopping else "■ Dừng an toàn")
        for w in self.side_ctrls:
            w.state(["disabled"] if running else ["!disabled"])
        self._paint_tbbox()
        self._paint_auto()
        self._paint_stages()
        for w in self._worker_ctrls:
            w.state(["disabled"] if running else ["!disabled"])
        self.b_w_plus.state(["disabled"] if running or s.workers >= config.MAX_WORKERS else ["!disabled"])
        self.b_w_minus.state(["disabled"] if running or s.workers <= 1 else ["!disabled"])
        self.b_prof_default.state(["disabled"] if running or not s.profiles_dir else ["!disabled"])
        self.v_profiles_show.set(config.profiles_root(s))
        self._sync_login_mode_ui()
        for w in self._dir_clear_btns:
            w.state(["disabled"] if running or not has_dir else ["!disabled"])
        for w in self._dir_open_btns:
            w.state(["!disabled"] if dir_ok else ["disabled"])
        self.b_export.state(["!disabled"] if ds and ds.hoso and not running else ["disabled"])
        self.b_exp_iss.state(["!disabled"] if ds and ds.all_issues() else ["disabled"])
        self.settings_panel.set_running(running)
        nk = len(self._k_errors())
        self.b_retry.configure(text=f"» Chạy lại lỗi kỹ thuật ({nk})" if nk else "Chạy lại lỗi kỹ thuật (0)")
        self.b_retry.state(["!disabled"] if nk and not running else ["disabled"])
        if nk and not self.b_retry.winfo_manager():
            self.b_retry.pack(side="right", padx=(0, 8), before=self.b_edit)
        elif not nk and self.b_retry.winfo_manager():
            self.b_retry.pack_forget()
        self._paint_progress()
        self._paint_filter()
        self._paint_status()
        self._paint_banner(ok, why)
        self._paint_stepper(ok, why)
        self._tab_dirty = True

    def _paint_run_btn(self, ok: bool | None = None, why: str = ""):
        if ok is None:
            ok, why = self._can_run()
        n = len(self.checked)
        running = self._running()
        self.b_run.configure(text=f"▶ Chạy ({n} dòng đã chọn)" if n else "▶ Chạy")
        self.b_run.state(["!disabled"] if ok and not running else ["disabled"])
        _Tip.set(self.b_run, "Đang chạy – Tạm dừng / Dừng an toàn ở ngay dưới" if running else
                 (f"Bắt đầu chạy (F5): {self._stage_names() or '(chưa chọn giai đoạn)'}" if ok else
                  "Chưa chạy được: " + (why or "chọn file Excel ở hộp «2. Dữ liệu» trước")))

    def _paint_status(self):
        s = self.settings
        hs = self.ds.hoso if self.ds else []
        c = collections.Counter(bucket(h) for h in hs)
        text = (f"Tổng {len(hs)} TB · ✓ {c['xong']} · ◐ {c['do']} · ⚠ {c['kiemtay']} · ✗ {c['loi']} · Chờ {c['chua']}"
                + (f" · ⏸ {c['hoan']}" if c["hoan"] else "")
                + (f" · ▶ {c['dang']}" if c["dang"] or self._running() else ""))
        self.l_stat.configure(text=text)
        self.l_mode.configure(text="Chế độ: " + ("Mô phỏng" if s.mode == "demo" else "Thật (VBDLIS)") + " · "
                              + ("Chạy thử (an toàn)" if s.dry_run else "Bấm thật các nút ⚠")
                              + (" · Ẩn Chrome" if s.hide_chrome else ""),
                              foreground=INK if s.dry_run or s.mode == "demo" else RED)

    def _paint_progress(self):
        ds = self.ds
        if not ds:
            self.pb.configure(maximum=1, value=0)
            self.l_prog.configure(text="Chưa có dữ liệu – chọn file Excel ở hộp «2. Dữ liệu».")
            return
        done, total = self.prog
        running = self._running()
        if running or total:
            self.pb.configure(maximum=max(total, 1), value=done)
            pct = done * 100 // max(total, 1)
            text = f"{done} / {total} TB lượt này · {pct}%"
            if running:
                el = time.monotonic() - self.run_t0
                text += f" · đã chạy {_dur(el)}"
                if done and total > done:
                    text += f" · còn ~{_dur(el / done * (total - done))}"
                if self.engine.paused:
                    text += " · ĐANG TẠM DỪNG"
            self.l_prog.configure(text=text)
        else:
            st = self._chosen_stages()          # xong tới giai đoạn cuối đã tích ở hộp «3. Chạy»
            last = STAGE_LEVEL[st[-1]] if st else (3 if self.settings.scan_dir else 2)
            fin = sum(1 for h in ds.hoso if self._level(h) >= last)
            self.pb.configure(maximum=max(len(ds.hoso), 1), value=fin)
            self.l_prog.configure(text=f"{fin} / {len(ds.hoso)} TB đã xong tới "
                                  + {1: "Tiếp nhận", 2: "Chuyển LĐ", 3: "Trả hồ sơ"}.get(last, "Trả hồ sơ")
                                  + f" · {fin * 100 // max(len(ds.hoso), 1)}%")

    def _paint_banner(self, ok: bool, why: str):
        """Dải «Chờ bạn» trên bảng Excel: chỉ hiện khi cần người dùng làm gì đó. Ưu tiên việc gấp nhất."""
        ds = self.ds
        running = self._running()
        b = None
        if running:
            cap_w = [n for n, w in sorted(self.workers_state.items()) if w[0] == "captcha"]
            if cap_w:
                who = ", ".join(f"L{n}" for n in cap_w)
                b = ("captcha", ORANGE,
                     f"⚠ Vui lòng giải CAPTCHA trên cửa sổ Chrome ({who}) – luồng đang chờ, "
                     "chỉ nhập tiếp khi CAPTCHA đã biến mất. Bấm «Tiếp tục» để kiểm tra lại.",
                     "▶ Tiếp tục", self._resume_captcha)
        if not b and running and self.engine.paused:
            b = ("pause", AMBER, "⏸ Đã tạm dừng – các luồng dừng lại sau bước đang làm.", "▶ Chạy tiếp", self._pause)
        if not b:
            bad = [(n, w[2]) for n, w in self.workers_state.items() if w[0] == "lỗi"]
            if bad:
                n, note = bad[0]
                b = ("worker", RED, f"⛔ Chờ bạn: luồng L{n} đã dừng – {note}. Đăng nhập / mở lại Chrome rồi bấm ▶ Chạy"
                     + (" (các luồng khác vẫn chạy)" if running else "") + ".", "Mở đăng nhập", self._open_login)
        if not b and ds:
            k = sum(1 for h in ds.hoso if h.status == ST_KIEMTAY)
            if k:
                b = ("kiemtay", ORANGE, f"⚠ Chờ bạn: {k} TB đã bấm nút không hoàn tác được mà chưa thấy xác nhận – "
                     "mở VBDLIS kiểm tra tay, rồi chuột phải dòng đó để mở khóa.", "Xem các TB này",
                     lambda: self._set_filter("kiemtay"))
        if not b and not running and ds and not ok and why:
            b = ("why", RED, f"⛔ {why}", "Xem TB lỗi", lambda: self._set_filter("excel"))
        if not b and not running and ds:
            nb = sum(1 for h in ds.hoso if h.blocked)
            n11 = self._n_can_thu_muc()
            if nb and n11:   # v44: TB chỉ chờ thư mục Thông báo (P11) – Excel không sai, đừng bảo «sửa Excel»
                b = ("skip", AMBER, f"⚠ {nb} TB sẽ bị bỏ qua, chỉ nhập {len(ds.hoso) - nb} TB: {n11} TB cần thư mục "
                     "Thông báo để Tiếp nhận (P11) – chọn ở hộp «2. Dữ liệu»"
                     + (f"; {nb - n11} TB sai/thiếu dữ liệu – xem cột «Vấn đề / Lỗi»." if nb > n11 else "."),
                     "Xem TB lỗi", lambda: self._set_filter("excel"))
            elif nb:   # TB lỗi dữ liệu luôn bị bỏ qua – app chỉ nhập TB đủ dữ liệu
                b = ("skip", AMBER, f"⚠ {nb} TB sai/thiếu dữ liệu sẽ bị bỏ qua, chỉ nhập {len(ds.hoso) - nb} TB đủ dữ liệu. "
                     "Lý do ở cột «Vấn đề / Lỗi» (bấm «Xuất TB lỗi…» để ra file Excel); sửa Excel rồi «Kiểm tra» nếu muốn "
                     "nhập cả các TB này.",
                     "Xem TB lỗi", lambda: self._set_filter("excel"))
        if not b and ds and ds.file_issues and not running:
            i = ds.file_issues[0]
            b = ("fileinfo", AMBER, f"⚠ {i.message}", "Ẩn", self._hide_banner)
        if b and getattr(self, "_banner_hidden", None) == G(b[2]):
            b = None
        if not b:
            self.banner.pack_forget()
            self._banner_key = None
            return
        key, color, text, btn, cmd = b
        self._banner_key = key
        self.banner.configure(bg=SOFT[color], highlightbackground=color)
        self.l_banner.configure(text=text, bg=SOFT[color], fg=color)
        self.b_banner.configure(text=btn, command=cmd, bg=color, fg="white", activebackground=color)
        if not self.banner.winfo_ismapped():
            self.banner.pack(fill="x", pady=(0, 4), after=self.banner_anchor)

    @staticmethod
    def _hint(var, text):
        var.set(G(text))

    def _hide_banner(self):
        self._banner_hidden = self.l_banner.cget("text")   # ẩn đúng thông báo này, thông báo khác vẫn hiện
        self._refresh()

    def _tick(self):
        try:
            if self._running():
                self._paint_progress()
            if self._tab_dirty:
                self._fill_tab()
            self._paint_stepper()        # phiên đăng nhập đổi theo _poll_chrome → bước 1 tô lại (có cache, rẻ)
        except Exception:
            log.exception("Lỗi vẽ định kỳ")
        self.after(1000, self._tick)

    # ------------------------------------------------------------------ chạy
    def _running(self) -> bool:
        return self.engine is not None and self.engine.alive > 0

    def _can_run(self) -> tuple[bool, str]:
        s = self.settings
        if not self.ds:
            return False, ""
        ok, why = validator.can_run(self.ds)
        n11 = 0 if ok or any(i.level == BLOCK for i in self.ds.file_issues) else self._n_can_thu_muc()
        if n11 and all(h.blocked for h in self.ds.hoso):
            # v44: câu chung «sửa file Excel» không đúng khi TB chỉ đang chờ thư mục Thông báo (P11)
            nk = len(self.ds.hoso) - n11
            why = (f"{n11} TB cần thư mục Thông báo để Tiếp nhận (P11) – chọn ở hộp «2. Dữ liệu»"
                   + (f"; {nk} TB lỗi khác – xem cột «Vấn đề / Lỗi»" if nk else ""))
        if ok and not self._chosen_stages():
            return False, "Chưa tích giai đoạn nào ở hộp «3. Chạy» – tích ít nhất 1 ô"
        if ok and s.scan_dir and not os.path.isdir(s.scan_dir):
            return False, "Không thấy thư mục Thông báo đã gán – chọn lại ở hộp «2. Dữ liệu» hoặc bỏ tích ô 3"
        if ok and config.parse_luong(s.chi_luong, s.workers)[1]:
            return False, config.parse_luong(s.chi_luong, s.workers)[1]
        return ok, why

    def _n_can_thu_muc(self) -> int:
        """Số TB đang bị chặn vì chưa gán thư mục Thông báo (P11: Tiếp nhận TB chưa có số biên nhận cần file).
        Từ v44 luôn 0 (Tiếp nhận không đính kèm file – validator.KIEM_FILE_TIEP_NHAN = False) – giữ lại."""
        if not self.ds or self.settings.scan_dir:
            return 0
        return sum(1 for h in self.ds.hoso if any(i.code == "P11" for i in h.issues))

    def _confirm_real(self, only: set[str] | None) -> bool:
        """Chạy thật (bấm nút ⚠ không hoàn tác được): hỏi lại, nói rõ bao nhiêu TB sẽ Tiếp nhận / Nhập đơn MỚI."""
        s = self.settings
        pending = self.store.pending_marks if self.store else (lambda tb: False)
        hoan = (lambda tb: bool(self.store.get(tb).get("hoan"))) if self.store else (lambda tb: False)
        hs = [h for h in (self.ds.hoso if self.ds else [])       # cùng điều kiện như Engine.eligible
              if not h.blocked and (only is None or h.tb in only)
              and h.status != ST_KIEMTAY and not pending(h.tb) and not hoan(h.tb)]
        n_hoan = sum(1 for h in (self.ds.hoso if self.ds else []) if (only is None or h.tb in only) and hoan(h.tb))
        tn, tn_tiep, nd, ht, thieu, do_sbn, cho_dir = [], [], [], [], [], [], []
        for h in hs:                                                # mô phỏng Engine._run_tb
            level = DONE_LEVEL.get(self.done_status(h.tb), 0)
            if level == STAGE_LEVEL["C"] - 1 and "C" not in s.stages:
                cho_dir.append(h.tb)
            sbn_app = str((self.store.get(h.tb).get("so_bien_nhan") if self.store else "") or "")
            sbn = h.so_bien_nhan or sbn_app
            if "C" in s.stages and level == STAGE_LEVEL["C"] - 1 and not sbn:
                do_sbn.append(h.tb)                                 # Engine._do_sbn: tự dò, không chắc thì bỏ qua
            ran_b = False
            for stage in s.stages:
                idx = STAGE_LEVEL[stage]
                if stage == "C" and ran_b:                          # Engine: CHO_LD – vừa chuyển LĐ thì dừng ở ◐
                    break
                if level >= idx:
                    continue
                if level < idx - 1:
                    thieu.append(h.tb)
                    break
                ran_b = stage == "B"
                if stage == "A":
                    if not sbn:
                        tn.append(h.tb)
                    elif sbn_app and sbn == sbn_app:                # Engine: sau_luu → mở lại, Thực thi → Chuyên viên
                        tn_tiep.append(h.tb)
                else:
                    (nd if stage == "B" else ht).append(h.tb)
                level = idx
        lines = [f"Chế độ THẬT, không chạy thử – app sẽ bấm thật các nút ⚠ trên VBDLIS (không hoàn tác được).",
                 f"Giai đoạn: {self._stage_names(s.stages) or '(chưa chọn)'} (mỗi TB tự bỏ phần đã xong) · "
                 f"tài khoản {s.tai_khoan or '(chưa điền)'} · "
                 f"chuyển «Trả kết quả» cho {s.tk_chuyen_vien or '(chưa điền)'}", ""]
        if tn:
            lines.append(f"⚠ {len(tn)} TB sẽ TIẾP NHẬN MỚI (VBDLIS cấp số biên nhận mới): {', '.join(tn[:8])}"
                         + (" …" if len(tn) > 8 else ""))
        if tn_tiep:
            lines.append(f"⚠ {len(tn_tiep)} TB đã Lưu Tiếp nhận ở lần trước: mở lại và CHUYỂN «2. Chuyên viên» "
                         f"(Thực thi): {', '.join(tn_tiep[:8])}" + (" …" if len(tn_tiep) > 8 else ""))
        if nd:
            lines.append(f"⚠ {len(nd)} TB sẽ NHẬP ĐƠN và chuyển Lãnh đạo: {', '.join(nd[:8])}" + (" …" if len(nd) > 8 else ""))
        if tn or nd:
            lines.append("   TB nào đã làm tay trên VBDLIS thì phải đặt Trạng thái (○ Đã tiếp nhận / ◐ Đã chuyển LĐ) "
                         "ở ô «Hồ sơ đang chọn» trước, nếu không sẽ tạo hồ sơ TRÙNG.")
        if nd:
            lines.append("   Nhập đơn xong → chuyển Lãnh đạo rồi dừng ở ◐ chờ ký; lượt chạy sau mới làm 5 tác vụ.")
        if s.stage_c:
            lines.append(f"{len(ht)} TB sẽ làm giai đoạn 3: Hoàn tất (5 tác vụ) → "
                         + ("Kết ISO → " if getattr(s, "tu_ket_iso", True) else "")
                         + "chuyển Trả kết quả.")
        if cho_dir:
            lines.append(f"{len(cho_dir)} TB ◐ chờ giai đoạn 3 – chưa gán thư mục Thông báo (ô 3) nên lượt này bỏ qua.")
        if n_hoan:
            lines.append(f"{n_hoan} TB đang ⏸ Tạm hoãn – không chạy.")
        if do_sbn:
            lines.append(f"   {len(do_sbn)} TB chưa có số biên nhận: app tự dò trong «Xử lý công việc» (chỉ đọc) theo "
                         "họ tên + tờ_thửa; TB không dò chắc được sẽ bị bỏ qua.")
        if thieu:
            lines.append(f"{len(thieu)} TB chưa qua giai đoạn trước sẽ bị bỏ qua: {', '.join(thieu[:8])}"
                         + (" …" if len(thieu) > 8 else ""))
        lines += ["", "Chạy thật?"]
        return messagebox.askyesno("Xác nhận chạy THẬT", "\n".join(lines), icon="warning", default="no")

    def _k_errors(self) -> list[str]:
        return [h.tb for h in (self.ds.hoso if self.ds else [])
                if (h.status or "").startswith("✗") and not h.blocked and any(e.startswith("K-") for e in h.errors)]

    def _retry_k(self):
        tbs = self._k_errors()
        if tbs:
            self._run(only=set(tbs))

    def _run_click(self):
        if not self._running():
            self._run(only=set(self.checked) if self.checked else None)

    def _run(self, only: set[str] | None = None):
        if self._running():
            return
        ok, why = self._can_run()
        if not ok:
            if why:
                messagebox.showwarning("Chưa chạy được", why)
            return
        s = self.settings
        self._auto_stages()
        if s.mode == "real" and not s.dry_run and not self._confirm_real(only):
            return
        try:
            config.save_settings(s)
        except OSError:
            pass
        self.workers_state = {}
        self.w_since = {}
        ACTIVE.clear()
        self.engine = Engine(self.ds, copy.copy(s), self.events, self.store,  # bản sao cài đặt riêng cho lượt chạy
                             shot_dir=os.path.join(config.data_dir(), "anh-loi"), only=only)
        n = self.engine.start()
        self.prog = (0, n)
        self.run_t0 = time.monotonic()
        nb = sum(1 for h in self.ds.hoso if h.blocked)
        ids = config.parse_luong(s.chi_luong, s.workers)[0][:max(n, 1)]   # cùng cách chọn như Engine.start
        if s.hide_chrome and s.mode == "real" and n:   # engine tự đưa cửa sổ ra ngoài sau khi gắn phiên
            for k in ids:
                self.hidden[k] = True
        self.log_line("ℹ", f"Bắt đầu: {n} TB, {len(ids)} luồng (L{', L'.join(map(str, ids))}), "
                           f"giai đoạn {self._stage_names(s.stages)} (mỗi TB tự bỏ phần đã xong)"
                           + (f", chỉ {len(only)} TB đã chọn" if only else "")
                           + (", chạy thử" if s.dry_run else "") + (", mô phỏng" if s.mode == "demo" else "")
                           + (f" · bỏ qua {nb} TB lỗi dữ liệu" if nb and not only else ""))
        self._refresh()

    def _pause(self):
        if not self._running():
            return
        if self.engine.paused:
            self.engine.resume()
            self.log_line("ℹ", "Chạy tiếp")
        else:
            self.engine.pause()
            self.log_line("ℹ", "Tạm dừng – các luồng dừng sau bước đang làm")
        self._refresh()

    def _resume_captcha(self):
        if not self._running():
            return
        resumed = self.engine.resume_captcha()
        if resumed:
            who = ", ".join(f"L{n}" for n in resumed)
            self.log_line("ℹ", f"Yêu cầu kiểm tra lại CAPTCHA ({who})")
        self._refresh()

    def _stop(self):
        if self._running():
            self.engine.stop()
            self.log_line("ℹ", "Đang dừng – mỗi luồng làm xong bước hiện tại rồi dừng")
            self._refresh()

    def _export(self):
        if not self.ds:
            return
        try:
            out = excel_io.export(self.ds)
        except PermissionError:
            messagebox.showerror("Không ghi được", "File kết quả đang mở trong Excel – đóng lại rồi xuất.")
            return
        except Exception as e:
            messagebox.showerror("Lỗi xuất file", f"{type(e).__name__}: {e}")
            return
        self.log_line("✓", f"Đã xuất {out}")
        if messagebox.askyesno("Đã xuất", f"{out}\n\nMở thư mục chứa file?"):
            os.startfile(os.path.dirname(out))

    def _export_issues(self):
        if not self.ds:
            return
        try:
            out = excel_io.export_issues(self.ds)
        except PermissionError:
            messagebox.showerror("Không ghi được", "File lỗi đang mở trong Excel – đóng lại rồi xuất.")
            return
        except Exception as e:
            messagebox.showerror("Lỗi xuất file", f"{type(e).__name__}: {e}")
            return
        self.log_line("✓", f"Đã xuất danh sách lỗi kiểm tra dữ liệu: {out}")
        if messagebox.askyesno("Đã xuất", f"{out}\n\nMở thư mục chứa file?"):
            os.startfile(os.path.dirname(out))

    def _open_shots(self):
        d = os.path.join(config.data_dir(), "anh-loi")
        os.makedirs(d, exist_ok=True)
        os.startfile(d)

    # ------------------------------------------------------------------ sự kiện từ luồng chạy
    def _pump(self):
        changed = regrid = False
        try:
            for _ in range(400):
                kind, key, data = self.events.get_nowait()
                changed = True
                if kind == "tb":
                    h = self._hoso(key)
                    if h:
                        # Engine cập nhật chính HoSo này. Sự kiện có thể đến muộn,
                        # nên chỉ vẽ lại dòng từ trạng thái hiện tại.
                        regrid = self._update_row(h) or regrid
                        if self.detail and key == self.detail.tb:
                            self.detail.show(h)
                elif kind == "worker":
                    old_tb = self.workers_state.get(key, ("", "", ""))[1]
                    if data.get("tb") and data.get("tb") != old_tb:
                        self.w_since[key] = datetime.now()
                    self.workers_state[key] = (data["state"], data.get("tb", ""), data.get("msg", ""))
                    now = {w[1] for w in self.workers_state.values() if w[0] in ("chạy", "captcha") and w[1]}
                    if now != ACTIVE:
                        ACTIVE.clear()
                        ACTIVE.update(now)
                        regrid = True
                    if data["state"] == "lỗi":
                        self.sessions[key] = ("err", data.get("msg", ""))
                        self._paint_session(key, "err", data.get("msg", ""))
                    elif data["state"] == "chạy" and data.get("msg", "").startswith("Phiên"):
                        self.sessions[key] = ("ok", data["msg"])
                        self._paint_session(key, "ok", data["msg"])
                elif kind == "log":
                    self.log_line(key, data, stamp=False)
                elif kind == "call":
                    key(*data)
                elif kind == "progress":
                    self.prog = (data["done"], data["total"])
                elif kind == "hidden":
                    self.hidden[key] = data
                    self._paint_session(key, *self.sessions.get(key, ("off", "Chưa kiểm")))
                elif kind == "session":
                    self.sessions[key] = data
                    self._paint_session(key, *data)
                    if self.login_dlg and self.login_dlg.winfo_exists():
                        self.login_dlg.update_row(key, data[1])
                elif kind == "done":
                    c = data
                    msg = c.get("msg") or (f"Xong lượt: {c.get('ok', 0)} đạt, {c.get('fail', 0)} lỗi, "
                                           f"{c.get('lock', 0)} cần kiểm tra tay"
                                           + (f", {c['skip']} bỏ qua vì chưa qua bước trước" if c.get("skip") else ""))
                    self.log_line("✓", msg)
                    self.after(50, self._after_done)
        except queue.Empty:
            pass
        except Exception:  # không để 1 sự kiện hỏng làm dừng cập nhật realtime
            log.exception("Lỗi xử lý sự kiện")
        finally:
            try:
                if regrid:
                    self._fill_grid()
                if changed:
                    self._paint_workers()
                    self._refresh()
            except Exception:
                log.exception("Lỗi vẽ giao diện")
            self.after(150, self._pump)

    def _after_done(self):
        ACTIVE.clear()
        self._fill_grid()
        self._paint_workers()
        self._refresh()
        self._fill_tab()
        if self.detail and self.detail.winfo_exists():
            self.detail.show(self._hoso(self.detail.tb))

    _LINE = re.compile(r"^(?:(\d\d:\d\d:\d\d) (\S+)|(\S+) (\d\d:\d\d:\d\d)) ?(.*)$", re.S)

    def log_line(self, level: str, msg: str, stamp: bool = True, to_log: bool = True):
        text = (f"{datetime.now():%H:%M:%S} " if stamp else "") + f"{level} {msg}"
        if to_log:
            log.info(text)
            self.log_lines.append(text)
            if self.logwin and self.logwin.winfo_exists():
                self.logwin.add(text)
        m = self._LINE.match(text)
        if m:
            t, lvl, rest = m.group(1) or m.group(4), m.group(2) or m.group(3), m.group(5)
        else:
            t, lvl, rest = f"{datetime.now():%H:%M:%S}", level, msg
        line = f"[{t}] {rest}"
        if to_log:
            self._append(self.logbox, line, lvl)
        if lvl in ("⛔", "⚠"):
            self._append(self.errbox, line, lvl)

    @staticmethod
    def _append(box: tk.Text, line: str, tag: str):
        box.configure(state="normal")
        box.insert("end", G(line) + "\n", (tag,))
        n = int(box.index("end-1c").split(".")[0])
        if n > 2000:
            box.delete("1.0", f"{n - 2000}.0")
        box.see("end")
        box.configure(state="disabled")

    # ------------------------------------------------------------------ cửa sổ phụ
    def _open_log(self):
        if not self.logwin or not self.logwin.winfo_exists():
            self.logwin = LogWindow(self)
        self.logwin.lift()

    def _open_settings(self):
        self.settings_panel.load()
        self.nb.select(self.tab_settings)

    def _sync_side(self):
        s = self.settings
        for k, v in self.side_bv.items():
            v.set(getattr(s, k))
        self.v_stage_a.set(bool(s.stage_a))
        self.v_stage_b.set(bool(s.stage_b))
        self.v_stage_c.set(bool(s.scan_dir))
        self.v_workers.set(str(s.workers))
        self.v_chi_luong.set(s.chi_luong)
        self.v_login_mode.set(s.login_mode)
        self.v_profiles_show.set(config.profiles_root(s))
        self._sync_login_mode_ui()

    def _sync_login_mode_ui(self):
        s = self.settings
        is_auto = s.login_mode == "auto"
        prof = config.profiles_root(s)
        if hasattr(self, "b_w_login"):
            self.b_w_login.configure(text="Tự động đăng nhập…" if is_auto else "Mở Chrome đăng nhập")
            _Tip.set(self.b_w_login,
                     "Mở bảng tự động đăng nhập (điền tài khoản, mật khẩu và mã Google Authenticator)" if is_auto else
                     "Mở cửa sổ Chrome các luồng đang chọn (hoặc tất cả nếu chưa chọn) để đăng nhập thủ công")
        if hasattr(self, "b_side_login"):   # v44: 1 nút cố định, cách đăng nhập hiện ở dòng chữ xanh ngay dưới
            self.b_side_login.configure(text="Đăng nhập…")
            _Tip.set(self.b_side_login,
                     "Mở bảng đăng nhập: gõ tài khoản, mật khẩu, mã Google Authenticator một lần – app điền cho các "
                     "luồng" if is_auto else
                     "Mở bảng đăng nhập: mở Chrome từng luồng để tự đăng nhập + nhập mã, rồi kiểm tra phiên")
        if hasattr(self, "l_login_info"):
            self.l_login_info.configure(text=f"{s.workers} luồng · Đăng nhập {'Tự động' if is_auto else 'Thủ công'}"
                                             " – đổi ở tab «Luồng & đăng nhập» →")
        if hasattr(self, "b_side_prof"):
            _Tip.set(self.b_side_prof, f"Mở thư mục lưu dữ liệu phiên Chrome:\n{prof}\n"
                                       "(mỗi luồng lưu riêng trong thư mục con w1, w2, …)")

    def _workers_from_var(self, *_):
        try:
            n = int(self.v_workers.get())
        except (ValueError, tk.TclError):
            self.v_workers.set(str(self.settings.workers))
            return
        self.set_workers(n)

    def set_workers(self, n: int) -> bool:
        """Đổi số luồng Chrome (1..MAX_WORKERS), đồng bộ mọi tab, thanh bên, cài đặt và bảng đăng nhập."""
        s = self.settings
        if self._running():
            self.v_workers.set(str(s.workers))
            return False
        n = max(1, min(config.MAX_WORKERS, int(n)))
        self.v_workers.set(str(n))
        if n == s.workers:
            return False
        old = s.workers
        s.workers = n
        try:
            config.save_settings(s)
        except OSError:
            pass
        self._build_session_labels()
        self._paint_workers()
        self.settings_panel.load()
        if self.login_dlg and self.login_dlg.winfo_exists():
            self.login_dlg.rebuild_rows()
        self.log_line("ℹ", f"Đã đổi số luồng Chrome: {old} → {n} luồng "
                           f"(cổng {config.port_of(1)}–{config.port_of(n)}, lưu tại {config.profiles_root(s)})")
        self._warn_luong()
        self._refresh()
        return True

    def change_workers(self, delta: int) -> bool:
        return self.set_workers(self.settings.workers + delta)

    def set_login_mode(self, mode: str) -> None:
        """Chuyển chế độ đăng nhập: 'manual' (Thủ công) hoặc 'auto' (Tự động)."""
        if mode not in config.LOGIN_MODES:
            return
        s = self.settings
        self.v_login_mode.set(mode)
        changed = s.login_mode != mode
        s.login_mode = mode
        if changed:
            try:
                config.save_settings(s)
            except OSError:
                pass
            self.settings_panel.load()
            self.log_line("ℹ", "Chế độ đăng nhập Chrome: "
                               + ("Tự động (TK + MK + OTP)" if mode == "auto" else "Thủ công (tự gõ trong Chrome)"))
        self._sync_login_mode_ui()
        self._paint_workers()
        if self.login_dlg and self.login_dlg.winfo_exists():
            self.login_dlg.sync_mode()

    def set_profiles_dir(self, raw: str) -> bool:
        """Đổi thư mục lưu dữ liệu phiên Chrome (profiles). Rỗng → quay về mặc định."""
        if self._running():
            return False
        path = scan_dir.normalize_dir_input(raw)
        s = self.settings
        if path:
            try:
                os.makedirs(path, exist_ok=True)
            except OSError as e:
                messagebox.showerror("Không tạo được thư mục", f"Không thể dùng thư mục:\n{path}\n\n{e}", parent=self)
                return False
        s.profiles_dir = path
        try:
            config.save_settings(s)
        except OSError:
            pass
        resolved = config.profiles_root(s)
        self.v_profiles_show.set(resolved)
        self.settings_panel.load()
        self._paint_workers()
        if self.login_dlg and self.login_dlg.winfo_exists():
            self.login_dlg.rebuild_rows()
        self.log_line("ℹ", f"Thư mục lưu phiên Chrome: {resolved} (áp dụng cho lần mở Chrome tiếp theo)")
        self._refresh()
        return True

    def _pick_profiles_dir(self) -> None:
        if self._running():
            return
        cur = config.profiles_root(self.settings)
        d = filedialog.askdirectory(title="Chọn thư mục lưu dữ liệu phiên Chrome (w1, w2, …)",
                                    initialdir=cur if os.path.isdir(cur) else None)
        if d:
            self.set_profiles_dir(d)

    def _reset_profiles_dir_default(self) -> None:
        if self.settings.profiles_dir:
            self.set_profiles_dir("")

    def open_profiles_dir(self, n: int | None = None) -> None:
        path = config.profile_dir(n, self.settings) if n else config.profiles_root(self.settings)
        os.makedirs(path, exist_ok=True)
        os.startfile(path)

    def _w_primary_login(self) -> None:
        sel = [int(i[1:]) for i in self.tv_wl.selection() if i.startswith("w") and i[1:].isdigit()]
        if self.settings.login_mode == "auto":
            self._open_login(mode="auto", target_ns=sel or None)
        else:
            self.open_chrome_many(sel or self._all_w())

    def _side_changed(self, *_):
        s = self.settings
        if self._running():
            self._sync_side()
            return
        for k, v in self.side_bv.items():
            setattr(s, k, v.get())
        try:
            n = max(1, min(config.MAX_WORKERS, int(self.v_workers.get())))
        except (ValueError, tk.TclError):
            n = s.workers
        self.v_workers.set(str(n))
        more = n != s.workers
        s.workers = n
        want = self.v_chi_luong.get().strip()
        bad = config.parse_luong(want, n)[1]
        if bad:
            self.log_line("⚠", bad + f" – giữ «{s.chi_luong or 'mọi luồng'}»")
            self.v_chi_luong.set(s.chi_luong)
        else:
            s.chi_luong = want
            if more:
                self._warn_luong()
        try:
            config.save_settings(s)
        except OSError:
            pass
        if more:
            self._build_session_labels()
            self._paint_workers()
            if self.login_dlg and self.login_dlg.winfo_exists():
                self.login_dlg.rebuild_rows()
        self.settings_panel.load()
        self._refresh()

    def _warn_luong(self) -> None:
        """Ô «Chỉ chạy luồng» không còn hợp với Số luồng → báo ngay (nút Chạy sẽ bị khoá)."""
        bad = config.parse_luong(self.settings.chi_luong, self.settings.workers)[1]
        if bad:
            self.log_line("⚠", bad)

    def settings_changed(self):
        s = self.settings
        self._warn_luong()
        try:
            config.save_settings(s)
        except OSError:
            pass
        self._build_session_labels()
        self._paint_workers()
        self._sync_side()
        self.settings_panel.load()
        if self.login_dlg and self.login_dlg.winfo_exists():
            self.login_dlg.sync_mode()
            self.login_dlg.rebuild_rows()
        self.log_line("ℹ", f"Đã lưu cài đặt: {s.workers} luồng, {'mô phỏng' if s.mode == 'demo' else 'thật'}"
                           + (", chạy thử" if s.dry_run else "")
                           + (", ĐN tự động" if s.login_mode == "auto" else ", ĐN thủ công"))
        if self.ds:
            self._fill_grid()
        self._refresh()

    def _open_login(self, mode: str | None = None, target_ns: list[int] | None = None):
        if mode in config.LOGIN_MODES:
            self.set_login_mode(mode)
        if self.login_dlg and self.login_dlg.winfo_exists():
            self.login_dlg.destroy()
        self.login_dlg = LoginDialog(self, target_ns=target_ns)

    # ------------------------------------------------------------------ đăng nhập / Chrome
    def open_chrome(self, n: int) -> None:
        """Mở Chrome của luồng n (hồ sơ riêng, cổng riêng) để người dùng tự đăng nhập + nhập OTP."""
        self._paint_session(n, "other", "Đang mở Chrome…")
        events, s = self.events, copy.copy(self.settings)

        def work():   # chrome.launch có thể chờ cổng DevTools tới ~5 s → chạy nền, báo về qua hàng đợi
            try:
                ok, msg = chrome.launch(n, s)
            except Exception as e:
                ok, msg = False, f"Không mở được Chrome: {type(e).__name__}"
            events.put(("session", n, ("other" if ok else "err", msg)))
            events.put(("log", "ℹ" if ok else "⛔", f"{datetime.now():%H:%M:%S} L{n}: {msg}"))
        threading.Thread(target=work, daemon=True).start()

    def open_chrome_many(self, ns: list[int]) -> None:
        """Mở Chrome của nhiều luồng giãn cách 0,6 s/luồng để tránh treo máy khi mở hàng loạt."""
        ns = list(ns)
        for i, n in enumerate(ns):
            msg = "Đang mở Chrome…" if i == 0 else "Chờ mở Chrome…"
            self._paint_session(n, "other", msg)
            if self.login_dlg and self.login_dlg.winfo_exists():
                self.login_dlg.update_row(n, msg)
            if i == 0:
                self.open_chrome(n)
            else:
                self.after(600 * i, lambda n=n: self.open_chrome(n))

    def close_chrome_many(self, ns: list[int]) -> None:
        """Đóng Chrome của các luồng ns qua DevTools (giữ nguyên dữ liệu phiên trong hồ sơ)."""
        ns = list(ns)
        if not ns:
            return
        events = self.events

        def work(n: int):
            with self._win_sem:
                ok, msg = chrome.close(n)
                if ok:
                    events.put(("session", n, ("off", "Chrome chưa mở")))
                    events.put(("hidden", n, False))
                events.put(("log", "ℹ" if ok else "⚠", f"{datetime.now():%H:%M:%S} L{n}: {msg}"))

        for n in ns:
            threading.Thread(target=work, args=(n,), daemon=True).start()

    def reset_profiles_ui(self, ns: list[int]) -> None:
        """Xóa dữ liệu phiên (cookie, đăng nhập) của các luồng ns sau khi xác nhận."""
        if self._running() or not ns:
            return
        who = ", ".join(f"L{n}" for n in ns)
        if not messagebox.askyesno(
                "Xóa dữ liệu phiên Chrome",
                f"Xóa toàn bộ dữ liệu phiên (cookie, đăng nhập đã lưu) của {who}?\n\n"
                "Chỉ xóa được khi cửa sổ Chrome của luồng đó đã đóng. Lần mở tiếp theo bạn sẽ cần đăng nhập lại.",
                icon="warning"):
            return
        s = copy.copy(self.settings)
        for n in ns:
            ok, msg = chrome.reset_profile(n, s)
            self.log_line("ℹ" if ok else "⚠", msg)
            if ok:
                self.sessions[n] = ("off", "Chrome chưa mở")
                self._paint_session(n, "off", "Chrome chưa mở")
        self._paint_workers()
        if self.login_dlg and self.login_dlg.winfo_exists():
            self.login_dlg.rebuild_rows()

    # ------------------------------------------------------------------ giai đoạn (hộp «3. Chạy») + thanh 4 bước
    STAGE_NAMES = {"A": "1. Tiếp nhận", "B": "2. Nhập đơn", "C": "3. Hoàn tất & trả hồ sơ"}

    def _chosen_stages(self) -> list[str]:
        """Giai đoạn đã tích ở hộp «3. Chạy» theo thứ tự A → B → C (ô 3 bật ⇔ đã gán thư mục Thông báo)."""
        s = self.settings
        a = bool(self.v_stage_a.get()) if hasattr(self, "v_stage_a") else bool(s.stage_a)
        b = bool(self.v_stage_b.get()) if hasattr(self, "v_stage_b") else bool(s.stage_b)
        return [k for k, on in (("A", a), ("B", b), ("C", bool(s.scan_dir))) if on]

    def _stage_names(self, stages=None) -> str:
        """«1. Tiếp nhận + 2. Nhập đơn …» – rỗng nếu chưa tích ô nào."""
        st = self._chosen_stages() if stages is None else stages
        return " + ".join(self.STAGE_NAMES[k] for k in st if k in self.STAGE_NAMES)

    def _stage_changed(self) -> None:
        """Tích / bỏ ô «1. Tiếp nhận» / «2. Nhập đơn»: lưu ngay vào cài đặt. Đổi ô 1 thì kiểm lại Excel
        (luật P11 «thiếu file gắn ở Tiếp nhận» chỉ áp khi có chạy Tiếp nhận – tắt từ v44, khi đó chỉ vẽ lại)."""
        s = self.settings
        if self._running():
            self.v_stage_a.set(bool(s.stage_a))
            self.v_stage_b.set(bool(s.stage_b))
            return
        a, b = bool(self.v_stage_a.get()), bool(self.v_stage_b.get())
        a_changed = a != bool(s.stage_a)
        s.stage_a, s.stage_b = a, b
        try:
            config.save_settings(s)
        except OSError:
            pass
        self.log_line("ℹ", "Giai đoạn sẽ chạy: " + (self._stage_names() or "(chưa chọn – nút Chạy bị khoá)"))
        if a_changed and self.ds and validator.KIEM_FILE_TIEP_NHAN:
            self.load_file(self.ds.path)
        else:
            self._refresh()

    def _paint_stages(self) -> None:
        """Ô 3 mờ khi chưa gán thư mục Thông báo; dòng gợi ý dưới 3 ô nói việc còn thiếu (trống khi đã ổn)."""
        if not hasattr(self, "l_stage_hint"):
            return
        s = self.settings
        if not self._chosen_stages():
            text, fg = "⛔ Chưa tích giai đoạn nào – tích ít nhất 1 ô để chạy.", RED
        elif s.scan_dir and not os.path.isdir(s.scan_dir):
            text, fg = "⛔ Không thấy thư mục Thông báo đã gán – chọn lại ở hộp «2. Dữ liệu».", RED
        elif not s.scan_dir:
            text, fg = "Ô 3 cần thư mục Thông báo (file ký số) – bấm ô 3 để chọn.", MUTED
        else:
            text, fg = "", MUTED
        self.l_stage_hint.configure(text=G(text), foreground=fg)
        if text and not self.l_stage_hint.winfo_ismapped():
            self.l_stage_hint.pack(fill="x", pady=(1, 0), after=self.cb_stage_c)
        elif not text:
            self.l_stage_hint.pack_forget()
        self.cb_stage_c.configure(style="TCheckbutton" if s.scan_dir else "Dim.TCheckbutton")
        _Tip.set(self.cb_stage_c, (f"Thư mục Thông báo: {s.scan_dir}\n" if s.scan_dir else "")
                 + "5 tác vụ → Kết ISO → Trả kết quả cho TB ◐ (đã chuyển Lãnh đạo). Cần thư mục Thông báo "
                   "(Đơn đăng ký + Thông báo thửa ký số): chưa có thì bấm ô này để chọn; bỏ tích = bỏ gán thư mục.")

    def _paint_stepper(self, ok: bool | None = None, why: str = "") -> None:
        """Tô thanh «1. Cài đặt → 2. Dữ liệu → 3. Chạy → 4. Kết quả» theo trạng thái THẬT (kiểu trình cài đặt Windows):
        xanh lá = xong, cam = được nhưng nên xem, đỏ = đang chặn, xanh dương = việc làm tiếp, xám = chưa tới.
        Bước đang làm in đậm; dòng bên phải thanh bước nói việc nên làm tiếp."""
        if not hasattr(self, "steps_lbl"):
            return
        if ok is None:
            ok, why = self._can_run()
        s, ds = self.settings, self.ds
        running = self._running()
        n11 = self._n_can_thu_muc()          # TB chờ thư mục Thông báo để Tiếp nhận (P11)
        st: dict[str, tuple[str, str]] = {}
        # 1. Cài đặt – phiên đăng nhập các luồng sẽ chạy (Mô phỏng không cần đăng nhập)
        if s.mode == "demo":
            st["cai"] = ("done", "Chế độ Mô phỏng – không cần đăng nhập")
        else:
            ids = config.parse_luong(s.chi_luong, s.workers)[0] or self._all_w()
            n_ok = sum(1 for n in ids if self.sessions.get(n, ("off", ""))[0] == "ok")
            if n_ok >= len(ids):
                st["cai"] = ("done", f"{n_ok}/{len(ids)} luồng đã đăng nhập")
            elif n_ok:
                st["cai"] = ("warn", f"{n_ok}/{len(ids)} luồng đã đăng nhập – luồng chưa đăng nhập sẽ dừng khi chạy")
            else:
                st["cai"] = ("current", "Đăng nhập VBDLIS cho các luồng – bấm «Đăng nhập…» ở hộp 1")
        # 2. Dữ liệu
        if not ds:
            st["du"] = ("current", "Chọn file Excel ở hộp «2. Dữ liệu»")
        else:
            nb = sum(1 for h in ds.hoso if h.blocked)
            ferr = [i for i in ds.file_issues if i.level == BLOCK]
            if ferr:
                st["du"] = ("blocked", _strip_tb(ferr[0].message))
            elif s.scan_dir and not os.path.isdir(s.scan_dir):
                st["du"] = ("blocked", "Không thấy thư mục Thông báo đã gán – chọn lại ở hộp «2. Dữ liệu»")
            elif (not ds.hoso or nb >= len(ds.hoso)) and n11:
                st["du"] = ("blocked", f"Chọn thư mục Thông báo ở hộp «2. Dữ liệu» – {n11} TB cần file trong đó để "
                                       "Tiếp nhận (P11)")
            elif not ds.hoso or nb >= len(ds.hoso):
                st["du"] = ("blocked", "Không còn TB nào đủ dữ liệu – sửa Excel (cột «Vấn đề / Lỗi») rồi «Kiểm tra»")
            elif nb and n11:
                st["du"] = ("warn", f"{nb}/{len(ds.hoso)} TB sẽ bỏ qua – {n11} TB cần thư mục Thông báo để Tiếp nhận "
                                    "(P11): chọn ở hộp «2. Dữ liệu»")
            elif nb:
                st["du"] = ("warn", f"{nb}/{len(ds.hoso)} TB lỗi dữ liệu sẽ bỏ qua – xem cột «Vấn đề / Lỗi»")
            else:
                st["du"] = ("done", f"{len(ds.hoso)} TB đủ dữ liệu")
        # 3. Chạy – kế hoạch lượt tới do _paint_auto đếm sẵn (None khi chưa có dữ liệu / chưa tích ô / đang chạy)
        plan = getattr(self, "_plan_last", None)
        work = sum(plan[k] for k in "ABC") if plan is not None else 0
        if running:
            st["chay"] = ("current", "Đang chạy – Tạm dừng / Dừng an toàn ở đáy khung bên phải")
        elif not ds or st["du"][0] == "blocked":
            st["chay"] = ("todo", "Xong bước 2 trước")
        elif not ok:
            st["chay"] = ("blocked", why or "Chưa chạy được")
        elif plan is not None and not work and (plan["thieu"] or plan["cho_c"]):
            st["chay"] = ("warn", "Lượt tới không làm được TB nào – "
                                  + " · ".join(([f"{plan['thieu']} TB chưa qua giai đoạn trước (tích thêm ô 1 / 2)"]
                                                if plan["thieu"] else [])
                                               + ([f"{plan['cho_c']} TB ◐ chờ giai đoạn 3 (bật ô 3)"]
                                                  if plan["cho_c"] else [])))
        elif plan is not None and not work:
            st["chay"] = ("done", "Không còn TB nào cần chạy với các giai đoạn đã tích")
        elif self.prog[1]:
            st["chay"] = ("done", f"Lượt vừa rồi: {self.prog[0]}/{self.prog[1]} TB · còn {work} TB có thể chạy "
                                  "tiếp – bấm ▶ Chạy (F5)")
        else:
            st["chay"] = ("current", f"Bấm ▶ Chạy (F5): {self._stage_names()}"
                                     + (" · Chạy thử" if s.dry_run else " · chạy THẬT"))
        # 4. Kết quả – có TB đã làm được phần nào / có lỗi chạy
        has_res = bool(ds) and any(self._level(h) > 0 or ((h.status or "").startswith("✗") and not h.blocked)
                                   for h in ds.hoso)
        if has_res and not running:
            st["kq"] = ("done", "Có kết quả – bấm «Xuất …_ketqua» ở hộp «4. Kết quả»")
        else:
            st["kq"] = ("todo", "Chạy xong sẽ xuất được file …_ketqua.xlsx")
        # bước đang làm: bước đang chạy, không thì bước đầu tiên bị chặn / cần làm (ô 3 «không làm được TB nào»;
        # bước 2 còn TB chờ thư mục Thông báo – gán 1 lần là chạy được cả các TB đó)
        cur = "chay" if running else next((k for k, _ in self.STEPPER if st[k][0] in ("blocked", "current")
                                           or (k == "chay" and st[k][0] == "warn")
                                           or (k == "du" and st[k][0] == "warn" and n11)), None)
        if running:
            nxt = "Đang chạy – theo dõi tiến độ ở đáy khung bên phải; Tạm dừng / Dừng an toàn khi cần."
        elif cur and st[cur][0] == "blocked":
            nxt = f"⛔ {st[cur][1]}"
        elif cur and st[cur][0] == "warn":
            nxt = f"⚠ {st[cur][1]}"
        elif cur:
            nxt = f"Tiếp theo: {st[cur][1]}"
        elif st["kq"][0] == "done":
            nxt = "Tiếp theo: xuất file …_ketqua.xlsx ở hộp «4. Kết quả»" + (
                f" · còn {work} TB có thể chạy tiếp (▶ Chạy)" if work else "") + "."
        else:
            nxt = ""
        self._stepper_cur = cur or ("kq" if st["kq"][0] == "done" and not running else None)
        key = (tuple(st[k] for k, _ in self.STEPPER), cur, nxt)
        if key == self._stepper_key:
            return
        self._stepper_key = key
        color = {"done": GREEN, "warn": AMBER, "blocked": RED, "current": BLUE, "todo": GRAY}
        mark = {"done": "✓ ", "warn": "⚠ ", "blocked": "⛔ ", "current": "", "todo": ""}
        base = dict(self.STEPPER)
        for k, lb in self.steps_lbl.items():
            state, msg = st[k]
            c = color[state]
            lb.configure(text=G(mark[state] + base[k]), fg=c, bg=SOFT[c], highlightbackground=c if k == cur else LINE,
                         font=(F, 9, "bold") if k == cur else (F, 9))
            _Tip.set(lb, f"{base[k]}: {msg}")
        self.l_step_next.configure(text=G(nxt), fg=RED if nxt.startswith("⛔") else AMBER if nxt.startswith("⚠")
                                   else INK)

    def _goto_step(self, key: str) -> None:
        """Bấm 1 bước trên thanh bước → tới đúng chỗ làm bước đó."""
        if key == "cai":
            s = self.settings
            ids = config.parse_luong(s.chi_luong, s.workers)[0] or self._all_w()
            if s.mode == "real" and any(self.sessions.get(n, ("off", ""))[0] != "ok" for n in ids):
                self.nb.select(self.tab_workers)       # chưa đăng nhập đủ → tab «Luồng & đăng nhập»
            else:
                self._open_settings()
            return
        box = {"du": getattr(self, "box_data", None), "chay": getattr(self, "box_run", None),
               "kq": getattr(self, "box_result", None)}.get(key)
        if box is not None:
            s = self.settings
            dir_bad = self._n_can_thu_muc() or (s.scan_dir and not os.path.isdir(s.scan_dir))
            # bước 2 vướng thư mục Thông báo → cuộn thẳng tới dòng chọn thư mục (khỏi tìm trong hộp 2)
            self._scroll_side_to(box, getattr(self, "l_dir_title", None) if key == "du" and dir_bad else None)

    def _goto_next_step(self, side_only: bool = False) -> None:
        """Tới chỗ làm việc tiếp theo mà thanh bước đang chỉ («Tiếp theo: …»). side_only: chỉ cuộn khung bên phải
        (dùng sau khi người dùng tự chọn file / thư mục – không tự đổi tab)."""
        self._paint_stepper()
        k = getattr(self, "_stepper_cur", None)
        if k and not (side_only and k == "cai"):
            self._goto_step(k)

    def _scroll_side_to(self, box, anchor=None) -> None:
        """Cuộn khung bên phải tới hộp `box` (con trực tiếp của khung cuộn) – hoặc tới widget `anchor` nằm trong hộp
        đó – rồi viền xanh hộp đó chốc lát."""
        try:
            self.update_idletasks()
            h = max(1, self.side.inner.winfo_height())
            y = box.winfo_y() if anchor is None else anchor.winfo_rooty() - self.side.inner.winfo_rooty()
            self.side.canvas.yview_moveto(max(0, y - px(4)) / h)
            box.configure(style="Flash.TLabelframe")
            self.after(900, lambda: box.winfo_exists() and box.configure(style="TLabelframe"))
        except (tk.TclError, AttributeError):
            pass

    def _show_breaker(self) -> None:
        """Menu Nâng cao ▸ Cầu dao: giải thích W-5TB-LIEN + số TB lỗi liền nhau của từng luồng lượt này."""
        top = catalog.CIRCUIT_BREAKER
        lines = [f"Cầu dao W-5TB-LIEN: một luồng lỗi {top} TB liên tiếp thì luồng đó tự dừng (tránh hỏng hàng loạt khi "
                 "mất phiên / trang VBDLIS đổi). Các luồng khác vẫn chạy; sửa nguyên nhân rồi bấm ▶ Chạy để chạy "
                 "tiếp.", ""]
        fails = dict(getattr(self.engine, "fails", None) or {}) if self.engine is not None else None
        if fails is None:
            lines.append("Chưa chạy lượt nào.")
        elif not any(fails.values()):
            lines.append("Lượt này chưa luồng nào lỗi liên tiếp.")
        else:
            for n in sorted(fails):
                m = fails[n]
                lines.append(f"L{n}: {m} / {top} TB lỗi liền nhau" + ("  ← đã ngắt" if m >= top else ""))
        messagebox.showinfo("Cầu dao lỗi liên tiếp", "\n".join(lines), parent=self)

    # ------------------------------------------------------------------ trạng thái từng TB (như tiện ích)
    def _auto_stages(self) -> None:
        """Chép 3 ô giai đoạn ở hộp «3. Chạy» vào cài đặt trước khi kiểm / chạy: ô 1, 2 do người dùng chọn (lưu lại,
        mặc định bật); ô 3 bật ⇔ đã gán thư mục Thông báo. Mỗi TB vẫn tự bỏ phần đã xong (Engine._run_tb)."""
        s = self.settings
        if hasattr(self, "v_stage_a"):
            s.stage_a = bool(self.v_stage_a.get())
            s.stage_b = bool(self.v_stage_b.get())
        s.stage_c = bool(s.scan_dir)

    def status_key(self, h: HoSo) -> str:
        if h.hoan or (self.store and self.store.get(h.tb).get("hoan")):
            return "hoan"
        return LEVEL_KEY.get(self._level(h), "chua")

    def _next_text(self, h: HoSo, key: str) -> str:
        if h.status == ST_KIEMTAY or (self.store and self.store.pending_marks(h.tb)):
            return "⚠ Cần kiểm tra tay: mở VBDLIS xem bước đang treo rồi đặt lại trạng thái đúng ở trên."
        if key == "hoan":
            return "Tạm hoãn – app không chạy TB này tới khi bạn đổi trạng thái."
        if key == "xong":
            return "Đã trả kết quả – app không chạy nữa."
        if h.blocked:
            return "✗ Lỗi dữ liệu Excel – sửa (chuột phải ▸ Sửa) rồi bấm Kiểm tra."
        if key == "chua":
            if h.so_bien_nhan:
                return "Lượt sau: đã có số biên nhận (không tiếp nhận lại) → Nhập đơn → chuyển LĐ."
            return "Lượt sau: Tiếp nhận MỚI → Nhập đơn → chuyển LĐ (đã tiếp nhận trên VBDLIS thì đổi trạng thái)."
        if key == "tn":
            return "Lượt sau: Nhập đơn → chuyển Lãnh đạo."
        txt = "Lượt sau: 5 tác vụ → Kết ISO → Trả kết quả."
        if not self.settings.scan_dir:
            txt += " Cần gán thư mục TB."
        if not h.so_bien_nhan:
            txt += " Chưa có số biên nhận: app tự dò (chỉ đọc)."
        return txt

    def _paint_tbbox(self) -> None:
        if not hasattr(self, "cb_tb_status"):
            return
        h = self._hoso(self.selected_tb) if self.selected_tb else None
        if h is None:
            self.l_tb_cur.configure(text="(chọn 1 dòng trong bảng)")
            self.v_tb_status.set("")
            self.cb_tb_status.configure(state="disabled")
            self.l_tb_next.configure(text="")
            return
        chu = str(h.chu[0].get("ho_ten", "")) if h.chu else ""
        cur = f"TB {h.tb}" + (f" · {chu}" if chu else "")
        self.l_tb_cur.configure(text=cur if len(cur) <= 34 else cur[:33] + "…")
        key = self.status_key(h)
        self.v_tb_status.set(G(dict(STATUS_OPTS)[key]))
        self.cb_tb_status.configure(state="disabled" if self._running() else "readonly")
        kt = h.status == ST_KIEMTAY
        self.l_tb_next.configure(text=self._next_text(h, key), foreground=RED if kt else MUTED)

    def _plan(self, stages: list[str]) -> collections.Counter:
        """Lượt tới với `stages` (đã tích): A / B / C = số TB sẽ làm giai đoạn đó; thieu = số TB bị bỏ vì chưa qua
        giai đoạn trước (W-THIEUBUOC); cho_c = số TB ◐ chờ giai đoạn 3 mà ô 3 chưa bật. Cùng cách Engine.eligible /
        Engine._run_tb bỏ phần đã xong (chỉ đếm, không đổi gì)."""
        c = collections.Counter()
        if not stages or not self.ds:
            return c
        last = STAGE_LEVEL[stages[-1]]
        cho_ld = self.settings.mode != "demo"      # RealRunner.CHO_LD: vừa chuyển LĐ thì dừng ở ◐
        for h in self.ds.hoso:
            if h.blocked or h.status == ST_KIEMTAY or (self.store and self.store.pending_marks(h.tb)):
                continue
            key = self.status_key(h)
            if key in ("xong", "hoan"):
                continue
            level = KEY_LEVEL.get(key, 0)
            if level >= last:                      # Engine.eligible: đã xong tới giai đoạn cuối đã tích
                if level == STAGE_LEVEL["C"] - 1 and "C" not in stages:
                    c["cho_c"] += 1
                continue
            ran_b = False
            for stage in stages:                   # mô phỏng Engine._run_tb
                idx = STAGE_LEVEL[stage]
                if stage == "C" and ran_b and cho_ld:
                    break
                if level >= idx:
                    continue
                if level < idx - 1:
                    c["thieu"] += 1
                    break
                c[stage] += 1
                ran_b = ran_b or stage == "B"
                level = idx
        return c

    def _paint_auto(self) -> None:
        """Dòng kế hoạch cuối hộp «3. Chạy»: lượt tới làm gì với các giai đoạn đã tích – đếm theo trạng thái từng TB,
        cùng cách Engine.eligible / Engine._run_tb bỏ phần đã xong, bỏ qua TB chưa qua giai đoạn trước."""
        if not hasattr(self, "l_auto"):
            return
        self._plan_last = None
        if self._running():
            self.l_auto.configure(text="Đang chạy – mỗi TB làm tiếp đúng giai đoạn còn lại.")
            return
        stages = self._chosen_stages()
        if not stages:
            self.l_auto.configure(text=G("Chưa tích giai đoạn nào – nút ▶ Chạy bị khoá."))
            return
        if not self.ds:
            self.l_auto.configure(text=f"Sẽ làm: {self._stage_names(stages)} – chọn file Excel để xem số TB.")
            return
        c = self._plan_last = self._plan(stages)
        parts = [f"{name} {c[k]}" for k, name in (("A", "Tiếp nhận"), ("B", "Nhập đơn"), ("C", "Hoàn tất")) if c[k]]
        if c["thieu"]:
            parts.append(f"{c['thieu']} TB chưa qua giai đoạn trước – bỏ qua")
        if c["cho_c"]:
            parts.append(f"{c['cho_c']} TB ◐ chờ giai đoạn 3 (cần thư mục Thông báo)")
        nb = sum(1 for h in self.ds.hoso if h.blocked)
        n11 = self._n_can_thu_muc()
        if not parts and nb and n11:
            text = f"chưa có TB nào chạy được – {n11} TB cần thư mục Thông báo (P11): chọn ở hộp «2. Dữ liệu»."
        elif not parts and nb:
            text = f"chưa có TB nào chạy được – {nb} TB lỗi dữ liệu (xem cột «Vấn đề / Lỗi»)."
        elif not parts:
            text = "không còn TB nào cần làm với các giai đoạn đã tích."
        else:
            text = " · ".join(parts)
        self.l_auto.configure(text=G("Lượt tới: " + text))

    def _tbs_for_status(self) -> list[str]:
        """TB đã tick (theo thứ tự Excel), không có thì TB đang chọn."""
        hs = self.ds.hoso if self.ds else []
        tick = [h.tb for h in hs if h.tb in self.checked]
        return tick or ([self.selected_tb] if self.selected_tb else [])

    def _tb_status_picked(self, _e=None) -> None:
        label = self.v_tb_status.get()
        key = next((k for k, lb in STATUS_OPTS if label in (lb, G(lb))), "")   # G(): ký hiệu thay khi thiếu font
        h = self._hoso(self.selected_tb) if self.selected_tb else None
        try:
            self.cb_tb_status.selection_clear()
        except tk.TclError:
            pass
        if key and h is not None and (key == "redo" or key != self.status_key(h)):
            self.set_status([h.tb], key)
        self._paint_tbbox()              # bỏ / không đổi → trả ô về trạng thái thật

    def _goto_todo(self) -> None:
        kids = list(self.tv.get_children())
        i = kids.index(self.selected_tb) if self.selected_tb in kids else -1
        for tb in kids[i + 1:] + kids[:i + 1]:
            h = self._hoso(tb)
            if h is not None and not h.blocked and bucket(h) in ("chua", "do"):
                self.tv.selection_set(tb)
                self.tv.see(tb)
                return
        self.log_line("ℹ", "Không còn TB chưa xong trong bảng đang lọc.")

    def set_status(self, tbs: list[str], key: str) -> bool:
        """Người dùng đặt trạng thái TB (như ô Trạng thái của tiện ích). Không bấm gì trên VBDLIS – chỉ đổi tiến độ
        app ghi, để lượt chạy sau làm đúng công đoạn còn lại. Trả True nếu đã đổi."""
        if self._running() or not self.store or not self.ds or key not in dict(STATUS_OPTS):
            return False
        hs = [h for h in (self._hoso(tb) for tb in tbs) if h is not None]
        if not hs:
            messagebox.showinfo("Đặt trạng thái", "Chưa chọn TB nào – chọn 1 dòng hoặc tick các TB cần đặt.")
            return False
        label = dict(STATUS_OPTS)[key]
        who = f"TB {hs[0].tb}" if len(hs) == 1 else f"{len(hs)} TB ({', '.join(h.tb for h in hs[:10])}" \
            + ("…" if len(hs) > 10 else "") + ")"
        kt = [h.tb for h in hs if h.status == ST_KIEMTAY or self.store.pending_marks(h.tb)]
        warn = False
        lv = KEY_LEVEL.get(key, 0)
        if key == "hoan":
            msg = f"Tạm hoãn {who}?\n\nApp sẽ KHÔNG chạy các TB này tới khi bạn đặt lại trạng thái khác."
            kt = []
        elif key == "redo":
            warn = True
            msg = (f"{who}: XÓA tiến độ app đã ghi (trạng thái, số biên nhận app đọc được, mốc nút đã bấm) và làm lại "
                   "từ Tiếp nhận?\n\nChỉ làm khi trên VBDLIS hồ sơ CHƯA được tiếp nhận hoặc đã bị xoá. Nếu hồ sơ còn "
                   "trên VBDLIS, lượt sau sẽ TIẾP NHẬN MỚI → tạo hồ sơ TRÙNG.")
        else:
            down = [h.tb for h in hs if self._level(h) > lv]
            msg = f"Đặt {who} là «{label}»?\n\n"
            if lv:
                msg += ("Chỉ chọn khi trên VBDLIS hồ sơ ĐÃ " + {1: "được tiếp nhận (đã chuyển «2. Chuyên viên»)",
                                                              2: "nhập đơn và chuyển Lãnh đạo",
                                                              3: "trả kết quả xong"}[lv]
                        + ". App sẽ không làm lại các bước đó.")
            else:
                msg += "Lượt sau app chạy từ Tiếp nhận (TB chưa có số biên nhận sẽ được TIẾP NHẬN MỚI)."
            if lv in (1, 2):
                no_sbn = [h.tb for h in hs if not h.so_bien_nhan]
                if no_sbn:
                    msg += (f"\n\n{len(no_sbn)} TB chưa có số biên nhận – "
                            + ("Nhập đơn cần số biên nhận (ghi vào Excel hoặc «Dò số biên nhận»)"
                               if lv == 1 else "khi làm 5 tác vụ app tự dò trong «Xử lý công việc» (chỉ đọc), "
                                               "không dò chắc thì bỏ qua")
                            + f": {', '.join(no_sbn[:10])}{'…' if len(no_sbn) > 10 else ''}")
            if down:
                warn = True
                msg += (f"\n\n⚠ {len(down)} TB đang ở mức cao hơn: hạ xuống thì lượt sau app LÀM LẠI bước đã xong "
                        f"→ có thể tạo hồ sơ TRÙNG trên VBDLIS: {', '.join(down[:10])}{'…' if len(down) > 10 else ''}")
        if kt:
            msg += (f"\n\n{len(kt)} TB đang «Cần kiểm tra tay»: đặt trạng thái nghĩa là bạn ĐÃ kiểm tay trên VBDLIS: "
                    f"{', '.join(kt[:10])}{'…' if len(kt) > 10 else ''}")
        if not messagebox.askyesno("Đặt trạng thái", msg, icon="warning" if warn or kt else "question",
                                   default="no" if warn else "yes"):
            return False
        for h in hs:
            if h.tb in kt:
                self.store.resolve_marks(h.tb, f"đặt trạng thái tay → {label}")
            if key == "hoan":
                self.store.update(h.tb, hoan=True)
                h.hoan = True
            elif key == "redo":
                self.store.resolve_marks(h.tb, "làm lại từ Tiếp nhận (xoá lịch sử)")
                self.store.update(h.tb, done="", status=ST_CHUA, step="", errors=[], so_bien_nhan="", hoan=False,
                                  danh_dau_b=False, worker="")
                h.status, h.step, h.errors, h.hoan, h.worker = ST_CHUA, "", [], False, ""
            else:
                done = LEVEL_DONE[lv]
                rec = {"done": done, "status": done or ST_CHUA, "step": "", "errors": [], "hoan": False}
                if key == "ld":
                    rec.update(danh_dau_b=True, danh_dau_b_truoc=self.done_status(h.tb))
                self.store.update(h.tb, **rec)
                h.status, h.step, h.errors, h.hoan = done or ST_CHUA, "", [], False
            h.issues = [i for i in h.issues if i.code[:2] not in ("W-", "K-", "S-", "M-")]
        self.log_line("✓" if not warn else "⚠", f"Đặt trạng thái «{label}»: "
                      f"{', '.join(h.tb for h in hs[:20])}{'…' if len(hs) > 20 else ''}")
        self._reload()
        return True

    # ------------------------------------------------------------------ TB đã qua 2 bước ở nơi khác
    def mark_done_b(self, tbs: list[str]) -> None:
        """TB đã Tiếp nhận + Nhập đơn (đã chuyển Lãnh đạo) trên VBDLIS mà app không chạy → ghi là xong giai đoạn B,
        để lượt sau chỉ chạy bước 5 tác vụ. Không bấm gì trên VBDLIS."""
        if self._running() or not self.store or not self.ds:
            return
        lv = DONE_LEVEL[ST_CHUYENLD]
        hs, skip = [], []
        for tb in tbs:
            h = self._hoso(tb)
            if h is None:
                continue
            if h.status == ST_KIEMTAY or self.store.pending_marks(h.tb):
                skip.append(h.tb)
            elif self._level(h) < lv:
                hs.append(h)
        if not hs:
            messagebox.showinfo("Đánh dấu đã xong 2 bước", "Không có TB nào cần đánh dấu"
                                + (f" ({len(skip)} TB đang «Cần kiểm tra tay» – xử lý riêng)" if skip else "")
                                + ".")
            return
        no_sbn = [h.tb for h in hs if not h.so_bien_nhan]
        if not messagebox.askyesno("Đánh dấu đã xong 2 bước", (
                f"Ghi {len(hs)} TB là ĐÃ XONG Tiếp nhận + Nhập đơn (đã chuyển Lãnh đạo)?\n\n"
                "Chỉ làm khi bạn chắc trên VBDLIS các hồ sơ này đã qua 2 bước đó. App sẽ KHÔNG chạy lại Tiếp nhận / "
                "Nhập đơn cho các TB này; lượt sau chỉ chạy bước 5 tác vụ (cần gán thư mục TB)."
                + (f"\n\n{len(no_sbn)} TB chưa có số biên nhận – khi chạy bước 5 tác vụ app tự dò trong «Xử lý "
                   "công việc» (chỉ đọc), TB không dò chắc được sẽ bị bỏ qua: "
                   f"{', '.join(no_sbn[:12])}{'…' if len(no_sbn) > 12 else ''}" if no_sbn else "")
                + (f"\n\nBỏ qua {len(skip)} TB đang «Cần kiểm tra tay»." if skip else "")), icon="warning"):
            return
        for h in hs:
            prev = self.done_status(h.tb)
            self.store.update(h.tb, done=ST_CHUYENLD, status=ST_CHUYENLD, step="", errors=[],
                              danh_dau_b=True, danh_dau_b_truoc=prev)
            h.status, h.step, h.errors = ST_CHUYENLD, "", []
            self._update_row(h)
        self.log_line("✓", f"Đánh dấu {len(hs)} TB đã xong 2 bước (đã chuyển Lãnh đạo): "
                           f"{', '.join(h.tb for h in hs[:20])}{'…' if len(hs) > 20 else ''}")
        self._reload()

    def unmark_done_b(self, tbs: list[str]) -> None:
        if self._running() or not self.store or not self.ds:
            return
        hs = []
        for tb in tbs:
            h = self._hoso(tb)
            rec = self.store.get(tb) if h else {}
            if (h and rec.get("danh_dau_b") and rec.get("done") == ST_CHUYENLD
                    and h.status not in (ST_DANG, ST_CHO, ST_KIEMTAY) and not self.store.pending_marks(tb)):
                hs.append(h)
        if not hs:
            messagebox.showinfo("Bỏ đánh dấu", "Không có TB nào do bạn đánh dấu «đã xong 2 bước» mà chưa chạy tiếp.")
            return
        if not messagebox.askyesno("Bỏ đánh dấu đã xong 2 bước", (
                f"Bỏ đánh dấu {len(hs)} TB? Lượt sau app sẽ coi các TB này như chưa qua 2 bước "
                "(nếu bật Tiếp nhận / Nhập đơn thì sẽ NHẬP LẠI trên VBDLIS).")):
            return
        for h in hs:
            prev = str(self.store.get(h.tb).get("danh_dau_b_truoc") or "")
            prev = prev if prev in DONE_LEVEL else ""
            self.store.update(h.tb, done=prev, status=prev or ST_CHUA, step="", errors=[], danh_dau_b=False)
            h.status, h.step, h.errors = prev or ST_CHUA, "", []
            self._update_row(h)
        self.log_line("ℹ", f"Bỏ đánh dấu đã xong 2 bước: {', '.join(h.tb for h in hs[:20])}")
        self._reload()

    def _tbs_for_menu(self) -> list[str]:
        sel = list(self.tv.selection())
        return sel or [h.tb for h in (self.ds.hoso if self.ds else [])]

    # ------------------------------------------------------------------ chạy ở màn hình đang mở (như tiện ích)
    def run_here_ui(self) -> None:
        """Người dùng tự mở 1 bước trên VBDLIS (Quy trình xử lý, có thể thêm 1 cửa sổ tác vụ) → app đọc màn hình
        (CHỈ ĐỌC), nhận TB, hỏi lại rồi chỉ làm đúng bước đó trên Chrome của luồng đã chọn."""
        T = "Chạy ở màn hình đang mở"
        if self._running():
            return
        if not self.ds:
            messagebox.showinfo(T, "Nạp file dữ liệu trước.")
            return
        s = self.settings
        if s.mode != "real":
            messagebox.showinfo(T, "Chỉ dùng ở chế độ Thật (Mô phỏng không mở VBDLIS). Đổi Chế độ sang Thật rồi bấm lại "
                                   "– để Chạy thử bật cho lần đầu.")
            return
        if getattr(self, "_here_busy", False):
            messagebox.showinfo(T, "Đang đọc màn hình, chờ chút.")
            return
        ids = config.parse_luong(s.chi_luong, s.workers)[0] or [1]
        n = ids[0]
        if s.workers > 1:
            n = simpledialog.askinteger(T, "Màn hình đang mở ở Chrome của luồng nào?", initialvalue=n,
                                        minvalue=1, maxvalue=s.workers, parent=self)
            if not n:
                return
        if chrome.devtools_tabs(config.port_of(n)) is None:
            messagebox.showwarning(T, f"Chrome của luồng L{n} chưa mở. Mở Chrome luồng đó, đăng nhập VBDLIS, "
                                      "mở hồ sơ cần làm rồi bấm lại.")
            return
        if not self._driver_ok():
            return
        s2 = copy.copy(s)
        s2.hide_chrome = False           # người dùng đang làm trên cửa sổ này – không đưa ra ngoài màn hình
        sel = list(self.tv.selection())
        self._here_busy = True
        self.log_line("ℹ", f"{T}: đọc màn hình Chrome L{n} (chỉ đọc)…")

        def work():
            from .engine import RealRunner, StepError
            sc, who, err, r = {}, "", "", None
            try:
                r = RealRunner(n, s2)
                who = r.open()
                sc = r.detect_screen()
            except StepError as e:
                err = f"{e.code} – {e.detail}"
            except Exception as e:
                err = f"{type(e).__name__}: {e}"[:300]
            finally:
                if r is not None:
                    try:
                        r.close()
                    except Exception:
                        pass
            self.events.put(("call", self._here_detected, (n, s2, sel, sc, who, err)))
        threading.Thread(target=work, daemon=True).start()

    def _here_tb(self, rs: dict, sel: list[str]) -> tuple[str, str]:
        """Màn hình (đã đọc) là TB nào. Trả (tb, "") hoặc ("", lý do không chạy)."""
        known: dict[str, str] = {}
        for h in self.ds.hoso:
            v = P.norm(h.so_bien_nhan or (self.store.get(h.tb).get("so_bien_nhan") if self.store else "") or "")
            if v:
                known.setdefault(v, h.tb)
        sbn = rs["sbn"]
        owner = known.get(sbn)
        if owner:
            if sel and sel != [owner]:
                return "", (f"Hồ sơ đang mở (số biên nhận {sbn}) là TB {owner}, khác TB đang chọn trong bảng "
                            f"({', '.join(sel[:5])}). Bỏ chọn hoặc chọn đúng TB {owner} rồi bấm lại.")
            return owner, ""
        if len(sel) > 1:
            return "", "Đang chọn nhiều TB – chọn đúng 1 TB của hồ sơ đang mở (hoặc bỏ chọn để app tự nhận)."
        tb, note, scored = sbn_match.tb_for_row(self.ds.hoso, rs["row"] or {"soBN": sbn}, known)
        if sel:
            h = next((x for x in self.ds.hoso if x.tb == sel[0]), None)
            if h is None:
                return "", f"Không thấy TB {sel[0]}."
            mine = P.norm(h.so_bien_nhan or (self.store.get(h.tb).get("so_bien_nhan") if self.store else "") or "")
            if mine and mine != sbn:
                return "", f"TB {h.tb} đã có số biên nhận {mine}, khác hồ sơ đang mở ({sbn})."
            if not rs["row"]:            # trang Cập nhật hồ sơ: không có họ tên để đối chiếu TB đang chọn
                return "", (f"Trang đang mở không có họ tên để đối chiếu, và số biên nhận {sbn} chưa gắn với TB nào "
                            "trong app – mở hồ sơ từ danh sách Xử lý công việc (chọn đúng dòng) rồi bấm lại.")
            if sel[0] not in {t for _, t in scored}:
                return "", (f"Họ tên trên hồ sơ đang mở không khớp TB {sel[0]} – kiểm lại"
                            + (f" (app đoán: {tb})" if tb else "") + ".")
            return sel[0], ""
        if tb:
            return tb, ""
        return "", f"Không nhận ra TB của hồ sơ đang mở ({note}). Chọn đúng 1 TB trong bảng rồi bấm lại."

    def _here_detected(self, n: int, s2, sel: list[str], sc: dict, who: str, err: str) -> None:
        T = "Chạy ở màn hình đang mở"
        self._here_busy = False
        if err:
            self.log_line("⚠", f"{T}: {err}")
            messagebox.showerror(T, f"Không đọc được màn hình Chrome L{n}:\n{err}")
            return
        if self._running() or not self.ds:
            return
        rs = read_screen(sc)
        win, stage = rs["win"], rs["stage"]
        if rs["problem"]:
            self.log_line("⚠", f"{T}: {rs['problem']}")
            messagebox.showwarning(T, rs["problem"])
            return
        tb, why = self._here_tb(rs, sel)
        if not tb:
            self.log_line("⚠", f"{T}: {why}")
            messagebox.showwarning(T, why)
            return
        h = next(x for x in self.ds.hoso if x.tb == tb)
        if h.blocked:
            messagebox.showwarning(T, f"TB {tb} đang có lỗi dữ liệu (chặn chạy) – sửa dữ liệu trước.")
            return
        if h.status == ST_KIEMTAY or (self.store and self.store.pending_marks(tb)):
            messagebox.showwarning(T, f"TB {tb} đang chờ kiểm tay (có nút ⚠ đã bấm chưa rõ kết quả) – kiểm trên VBDLIS "
                                      "và xác nhận ở Chi tiết TB trước.")
            return
        hh = copy.copy(h)
        hh.so_bien_nhan = h.so_bien_nhan or str((self.store.get(tb).get("so_bien_nhan") if self.store else "") or "") \
            or rs["sbn"]
        codes = [str(t.get("code") or "") for t in rs["tasks"] if t.get("checked")]
        try:
            steps = here_plan(hh, stage, win, codes, variant=rs["variant"])
        except ValueError as e:
            messagebox.showwarning(T, str(e))
            return
        ticked = [t.get("name") or t.get("code") for t in rs["tasks"] if t.get("checked")]
        da_xong = DONE_LEVEL.get(self.done_status(tb), 0) >= STAGE_LEVEL.get(stage, 9)
        lines = [f"Chrome L{n} · {who}",
                 f"Quy trình: {VARIANT_NAME.get(rs['variant'], rs['variant'])}"
                 + (f" · cửa sổ đang mở: {WIN_NAME.get(win, win)}" if win else " · chưa mở tác vụ nào (làm cả bước)"),
                 f"Hồ sơ: số biên nhận {rs['sbn']} → TB {tb} ({', '.join(c.get('ho_ten', '') for c in h.chu[:2])})"]
        if ticked:
            lines.append(f"Đã tích «Đã xử lý»: {', '.join(map(str, ticked))} – app bỏ qua các tác vụ này")
        if rs["variant"] == "ds":
            lines.append("App bấm «Xử lý hồ sơ» cho dòng đang chọn, mở Nhập đăng ký (chỉ xem) đối chiếu chủ sử dụng "
                         f"+ {len(h.thua)} thửa; khớp mới làm 5 tác vụ, lệch thì dừng (chưa bấm nút ⚠ nào).")
        if da_xong:
            lines += ["", f"⚠ App ghi TB {tb} ĐÃ XONG bước này ở lần trước – chỉ chạy nếu hồ sơ bị trả lại "
                          "đúng bước này trên VBDLIS (chạy lại có thể nhập / chuyển trùng)."]
        lines += ["", "App sẽ làm:"] + [f"  {'⚠ ' if m and not st.startswith('⚠') else ''}{st}" for st, m in steps]
        if s2.dry_run:
            lines += ["", "Đang bật Chạy thử: app dừng trước nút ⚠ đầu tiên (không bấm gì không hoàn tác được)."]
        else:
            lines += ["", "CHẠY THẬT: các nút ⚠ sẽ được bấm thật trên VBDLIS (không hoàn tác được)."]
        if win:
            lines.append("Chỉ làm tác vụ đang mở – không chuyển bước. Xong thì mở tác vụ tiếp theo rồi bấm lại.")
        lines += ["", "Chạy?"]
        if not messagebox.askyesno(T, "\n".join(lines), icon="warning",
                                   default="yes" if s2.dry_run and not da_xong else "no"):
            return
        self.workers_state = {}
        self.w_since = {}
        ACTIVE.clear()
        self.engine = Engine(self.ds, s2, self.events, self.store,
                             shot_dir=os.path.join(config.data_dir(), "anh-loi"),
                             here={"n": n, "tb": tb, "stage": stage, "win": win, "sbn": rs["sbn"],
                                   "ticked": codes, "variant": rs["variant"]})
        cnt = self.engine.start()
        self.prog = (0, cnt)
        self.run_t0 = time.monotonic()
        self.log_line("ℹ", f"{T}: TB {tb}, số biên nhận {rs['sbn']}, L{n}, "
                           f"{WIN_NAME.get(win, win) or VARIANT_NAME.get(rs['variant'], '')}"
                           + (", chạy thử" if s2.dry_run else ", CHẠY THẬT"))
        self._refresh()

    # ------------------------------------------------------------------ dò Số biên nhận trên VBDLIS (chỉ đọc)
    def find_sbn_ui(self) -> None:
        if self._running():
            return
        if not self.ds:
            messagebox.showinfo("Dò số biên nhận", "Nạp file dữ liệu trước.")
            return
        if getattr(self, "_sbn_busy", False):
            messagebox.showinfo("Dò số biên nhận", "Đang đọc danh sách hồ sơ, chờ chút.")
            return
        s = copy.copy(self.settings)
        n = 1
        if s.workers > 1:
            n = simpledialog.askinteger(
                "Dò số biên nhận", "Đọc bằng Chrome của luồng nào? (luồng đã đăng nhập tài khoản chuyên viên)",
                initialvalue=1, minvalue=1, maxvalue=s.workers, parent=self)
            if not n:
                return
        if chrome.devtools_tabs(config.port_of(n)) is None:
            messagebox.showwarning("Dò số biên nhận", f"Chrome của luồng L{n} chưa mở. Mở Chrome luồng đó, "
                                                      "đăng nhập VBDLIS rồi thử lại.")
            return
        if not self._driver_ok():
            return
        s.tai_khoan = ""            # chỉ đọc: không so tên tài khoản, nhưng ghi lại tài khoản đang đăng nhập
        s.hide_chrome = False
        self._sbn_busy = True
        self.log_line("ℹ", f"Dò số biên nhận: đọc danh sách «Xử lý công việc» bằng Chrome L{n} (chỉ đọc)…")
        stamp = f"{datetime.now():%Y%m%d-%H%M%S}"

        def work():
            from .engine import RealRunner, StepError
            rows, total, who, err, dump = [], 0, "", "", ""
            r = None
            try:
                r = RealRunner(n, s)
                who = r.open()
                r._goto("dc/Home/XuLyCongViec")
                data = r._js("L_rows", {}, timeout=300)
                rows = list(data.get("rows") or [])
                total = int(data.get("total") or len(rows))
                for line in (r.last_log or [])[-5:]:
                    self.events.put(("log", "ℹ", f"{datetime.now():%H:%M:%S} L{n}: {line}"))
            except StepError as e:
                err = f"{e.code} – {e.detail}"
            except Exception as e:
                err = f"{type(e).__name__}: {e}"[:300]
            finally:
                if r is not None:
                    try:
                        r.close()
                    except Exception:
                        pass
            if rows:
                try:
                    d = os.path.join(config.data_dir(), "logs")
                    os.makedirs(d, exist_ok=True)
                    dump = os.path.join(d, f"ds-ho-so-vbdlis-{stamp}.json")
                    import json
                    with open(dump, "w", encoding="utf-8") as f:
                        json.dump({"total": total, "who": who, "rows": rows}, f, ensure_ascii=False, indent=1)
                except Exception:            # ghi bản lưu hỏng không được làm kẹt nút Dò
                    dump = ""
            self.events.put(("call", self._sbn_loaded, (rows, total, who, err, dump)))
        threading.Thread(target=work, daemon=True).start()

    def _sbn_loaded(self, rows: list, total: int, who: str, err: str, dump: str) -> None:
        self._sbn_busy = False
        if err:
            self.log_line("⚠", f"Dò số biên nhận lỗi: {err}")
            messagebox.showerror("Dò số biên nhận", f"Không đọc được danh sách hồ sơ:\n{err}")
            return
        self.log_line("ℹ", f"Dò số biên nhận: đọc {len(rows)}/{total} hồ sơ của {who or '?'}")
        if not rows:
            messagebox.showinfo("Dò số biên nhận", f"Tài khoản {who or '?'} không có hồ sơ nào trong «Xử lý công việc».")
            return
        if not self.ds or self._running():
            self.log_line("⚠", f"Dò số biên nhận: đọc được {len(rows)} hồ sơ nhưng app đang chạy – chưa ghép; "
                               "dừng chạy rồi Dò lại" + (f" (bản lưu: {dump})" if dump else ""))
            return
        have = {h.tb: h.so_bien_nhan for h in self.ds.hoso if h.so_bien_nhan}
        matches = sbn_match.match(self.ds.hoso, rows, {P.norm(v): tb for tb, v in have.items()})
        sure = sum(1 for m in matches if m.result == sbn_match.SURE)
        self.log_line("ℹ", f"Dò số biên nhận: chắc {sure}/{len(matches)} TB – mở bảng để soát")
        SbnDialog(self, matches, have, total, who, dump, bool(self.ds.columns.get("so_bien_nhan")))

    def apply_sbn(self, pick: dict[str, str], to_file: bool) -> bool:
        if not self.store or not self.ds or self._running():
            return False
        for tb, v in pick.items():
            self.store.update(tb, so_bien_nhan=v)
        self.log_line("✓", f"Ghi {len(pick)} số biên nhận dò được vào tiến độ app: "
                           + ", ".join(f"{tb}={v}" for tb, v in list(pick.items())[:8])
                           + ("…" if len(pick) > 8 else ""))
        if to_file:
            try:
                n, bak = excel_io.write_sbn(self.ds.path, pick)
                self.log_line("✓" if n else "ℹ", f"Ghi {n} số vào cột Số biên nhận của file"
                                                  + (f" (bản cũ: {bak})" if bak else " (ô đã có số thì giữ nguyên)"))
            except (ValueError, OSError) as e:
                self.log_line("⚠", f"Không ghi được vào file dữ liệu ({e}); số đã lưu trong tiến độ app")
        self._reload()
        return True

    # ------------------------------------------------------------------ dùng hồ sơ Chrome có sẵn
    def import_profile_ui(self, n: int | None = None) -> None:
        if self._running():
            return
        profs = chrome.list_chrome_profiles()
        if not profs:
            messagebox.showinfo("Hồ sơ Chrome", "Không đọc được danh sách hồ sơ Chrome trên máy này.")
            return
        dlg = ChromeProfileDialog(self, profs, n or 1, self.settings.workers)
        if not dlg.result:
            return
        src, name, n = dlg.result
        if not messagebox.askyesno("Dùng hồ sơ Chrome có sẵn", (
                f"Chép hồ sơ Chrome «{name}» ({src}) sang luồng L{n}?\n\n"
                f"• Đóng HẾT cửa sổ Chrome thường và Chrome của L{n} trước (app chỉ đọc bản gốc).\n"
                f"• Hồ sơ cũ của L{n} được giữ lại thành thư mục .bak.\n"
                "• Mật khẩu đã lưu không được chép; trang hỏi đăng nhập thì bạn tự đăng nhập.")):
            return
        s = copy.copy(self.settings)
        self.log_line("ℹ", f"Đang chép hồ sơ Chrome «{name}» sang L{n}…")

        def work():
            try:
                ok, msg = chrome.import_profile(n, s, src)
            except Exception as e:
                ok, msg = False, f"Lỗi chép hồ sơ: {type(e).__name__}: {e}"
            self.events.put(("log", "✓" if ok else "⚠", f"{datetime.now():%H:%M:%S} L{n}: {msg}"))
            if ok:
                self.events.put(("session", n, ("off", "Chrome chưa mở")))
        threading.Thread(target=work, daemon=True).start()

    def _open_all_chrome(self):
        self.open_chrome_many(self._all_w())

    def _check_all(self):
        for n in range(1, self.settings.workers + 1):
            self._paint_session(n, "other", "Đang kiểm…")
            self.check_session(n)

    def _driver_ok(self) -> bool:
        """Selenium Manager tải chromedriver từ Google lần đầu – hỏi người dùng trước."""
        s = self.settings
        if s.chromedriver_path or s.extra.get("cho_tai_driver"):
            return True
        if messagebox.askyesno("Cần chromedriver", (
                "Để đọc tên tài khoản trên trang, app cần chromedriver khớp với bản Chrome của máy.\n"
                "Selenium sẽ tự tải chromedriver chính thức của Google (khoảng 10 MB) vào thư mục cache.\n\n"
                "Đồng ý tải? (Chọn Không nếu muốn tự chỉ đường dẫn chromedriver ở tab Cài đặt)")):
            s.extra["cho_tai_driver"] = True
            config.save_settings(s)
            return True
        return False

    def check_session(self, n: int):
        """Đọc tên tài khoản trên trang qua cổng DevTools (không cần chromedriver)."""
        s = copy.copy(self.settings)

        def work():
            st, msg = chrome.quick_status(n, s)
            if st in ("off", "tabs", "other", "login"):
                self.events.put(("session", n, (st, msg)))
                return
            try:
                ok, info = cdp.check_login(n, s)
                res = ("ok", f"Đã đăng nhập {info}") if ok else ("err", info)
                if ok and s.hide_chrome:
                    cdp.hide(n, s)
                    self.events.put(("hidden", n, True))
            except Exception as e:
                res = ("err", f"Không đọc được trang: {type(e).__name__}")
            self.events.put(("session", n, res))
        threading.Thread(target=work, daemon=True).start()

    def hide_show(self, n: int, hide: bool):
        self.hide_show_many([n], hide)

    def hide_show_many(self, ns, hide: bool):
        """Ẩn/hiện cửa sổ Chrome của nhiều luồng qua cổng DevTools; tối đa 8 luồng cùng lúc."""
        s = copy.copy(self.settings)
        if not ns:
            return
        for n in ns:
            self.hidden[n] = hide
            self._paint_session(n, *self.sessions.get(n, ("off", "Chưa kiểm")))
        self._paint_workers()

        def work(n):
            with self._win_sem:
                if chrome.devtools_tabs(config.port_of(n)) is None:
                    self.events.put(("session", n, ("off", "Chrome chưa mở")))
                    return
                try:
                    cdp.hide(n, s) if hide else cdp.show(n, s)
                except Exception as e:
                    self.events.put(("log", "⚠", f"{datetime.now():%H:%M:%S} L{n}: không điều khiển được cửa sổ "
                                                 f"({type(e).__name__})"))
        for n in ns:
            threading.Thread(target=work, args=(n,), daemon=True).start()

    # ------------------------------------------------------------------ xếp cửa sổ
    def _work_area(self) -> tuple[int, int, int, int]:
        try:
            import ctypes
            import ctypes.wintypes as wt
            r = wt.RECT()
            if ctypes.windll.user32.SystemParametersInfoW(0x30, 0, ctypes.byref(r), 0):   # SPI_GETWORKAREA
                return r.left, r.top, r.right - r.left, r.bottom - r.top
        except Exception:
            pass
        return 0, 0, self.winfo_screenwidth(), self.winfo_screenheight() - 40

    def arrange(self, how: str, ns=None) -> None:
        """Xếp cửa sổ Chrome các luồng: grid = lưới kín màn hình, right = lưới 3/5 phải, left = nửa trái,
        cascade = xếp chồng. ns=None → luồng đang chọn ở tab «Luồng», không chọn thì mọi luồng."""
        s = copy.copy(self.settings)
        x, y, w, h = self._work_area()
        area = {"right": (x + w * 2 // 5, y, w - w * 2 // 5, h), "left": (x, y, w // 2, h)}.get(how, (x, y, w, h))
        if ns is None:
            sel = [int(i[1:]) for i in self.tv_wl.selection() if i.startswith("w") and i[1:].isdigit()]
            ns = sel or self._all_w()
        ns = list(ns)
        events = self.events

        def work():
            live = [n for n in ns if chrome.devtools_tabs(config.port_of(n)) is not None]
            if not live:
                events.put(("log", "⚠", f"{datetime.now():%H:%M:%S} Xếp cửa sổ: chưa luồng nào mở Chrome"))
                return
            boxes = cdp.cascade(len(live), area) if how == "cascade" else cdp.grid(len(live), area)
            bad = []
            for n, (l, t, bw, bh) in zip(live, boxes):
                try:
                    cdp.set_window(n, s, l, t, bw, bh, front=how == "cascade")
                    events.put(("hidden", n, False))
                except Exception:
                    bad.append(f"L{n}")
            events.put(("log", "ℹ", f"{datetime.now():%H:%M:%S} Đã xếp {len(live) - len(bad)} cửa sổ Chrome"
                                    + (f" · không xếp được {', '.join(bad)}" if bad else "")))
        threading.Thread(target=work, daemon=True).start()

    # ------------------------------------------------------------------ tự đăng nhập hàng loạt
    def otp_remember(self, code: str) -> None:
        self._otp = (code, time.monotonic())

    def _otp_fresh(self, n: int) -> str:
        code, t = self._otp
        return code if code and time.monotonic() - t < 45 and code not in self._otp_tried[n] else ""

    def autologin(self, ns, user: str, password: str, remember: bool) -> None:
        """Bước 1: mở Chrome (nếu chưa) + điền tài khoản / mật khẩu + tích lưu 24h cho các luồng ns.
        Mật khẩu chỉ nằm trong bộ nhớ của các luồng nền này – không ghi đĩa, không ghi nhật ký."""
        s = copy.copy(self.settings)
        ns = [n for n in ns if n not in self._al_busy]
        sem = threading.Semaphore(6)                      # 6 trang đăng nhập cùng lúc cho máy khỏi treo
        self.log_line("ℹ", f"Tự đăng nhập {len(ns)} luồng" + (f" – tài khoản {user}" if user else ""))

        def work(n, delay):
            time.sleep(delay)
            with sem:
                try:
                    if chrome.devtools_tabs(config.port_of(n)) is None:
                        self.events.put(("session", n, ("other", "Đang mở Chrome…")))
                        ok, msg = chrome.launch(n, s)
                        if not ok:
                            self._al_done(n, "err", msg, s, remember)
                            return
                        time.sleep(1.5)
                    self.events.put(("session", n, ("other", "Đang điền tài khoản / mật khẩu…")))
                    k, msg = cdp.login_password(n, s, user, password, remember)
                except Exception as e:
                    k, msg = "err", f"Tự đăng nhập lỗi: {type(e).__name__}"
            self._al_done(n, k, msg, s, remember)

        for i, n in enumerate(ns):
            self._al_busy.add(n)
            self.sessions[n] = ("other", "Chờ tự đăng nhập…")
            self._paint_session(n, *self.sessions[n])
            if self.login_dlg and self.login_dlg.winfo_exists():
                self.login_dlg.update_row(n, "Chờ tự đăng nhập…")
            threading.Thread(target=work, args=(n, 0.6 * i), daemon=True).start()

    def autologin_otp(self, code: str, remember: bool) -> int:
        """Bước 2: gửi cùng một mã Google Authenticator cho mọi luồng đang chờ mã (song song, cho kịp 30 giây)."""
        self.otp_remember(code)
        s = copy.copy(self.settings)
        ns = [n for n in range(1, s.workers + 1)
              if self.sessions.get(n, ("", ""))[0] == "otp" and n not in self._al_busy and code not in self._otp_tried[n]]
        for n in ns:
            self._al_busy.add(n)
            self.sessions[n] = ("otp", "Đang gửi mã…")
            self._paint_session(n, *self.sessions[n])
            threading.Thread(target=self._otp_one, args=(n, code, s, remember), daemon=True).start()
        if ns:
            self.log_line("ℹ", f"Gửi mã Google Authenticator cho {len(ns)} luồng")
        return len(ns)

    def _otp_one(self, n: int, code: str, s, remember: bool) -> None:
        self._otp_tried[n].add(code)
        try:
            k, msg = cdp.login_otp(n, s, code, remember)
        except Exception as e:
            k, msg = "err", f"Gửi mã lỗi: {type(e).__name__}"
        self._al_done(n, k, msg, s, remember)

    def _al_done(self, n: int, k: str, msg: str, s, remember: bool) -> None:
        """Kết quả 1 luồng (chạy ở luồng nền): báo về giao diện, ẩn / hiện cửa sổ."""
        ev = self.events
        try:
            if k == "otp" or k == "otp_bad":
                code = self._otp_fresh(n)
                if code:                       # đã có mã gõ sẵn còn mới → dùng luôn
                    ev.put(("session", n, ("otp", "Đang gửi mã đã gõ…")))
                    self._otp_one(n, code, s, remember)
                    return
                ev.put(("session", n, ("otp", msg)))
            elif k == "in":
                ev.put(("session", n, ("ok", msg)))
                ev.put(("log", "✓", f"{datetime.now():%H:%M:%S} L{n}: {msg}"))
                if s.hide_chrome:
                    try:
                        cdp.hide(n, s)
                        ev.put(("hidden", n, True))
                    except Exception:
                        pass
            else:                              # captcha / lỗi: hiện cửa sổ để người dùng tự làm
                ev.put(("session", n, ("login" if k == "captcha" else "err", msg)))
                ev.put(("log", "⚠", f"{datetime.now():%H:%M:%S} L{n}: {msg}"))
                try:
                    cdp.show(n, s)
                    ev.put(("hidden", n, False))
                except Exception:
                    pass
        finally:
            self._al_busy.discard(n)

    # ------------------------------------------------------------------ khung tiến độ trên Chrome
    def _hud_toggle(self):
        self.settings.extra["hud"] = bool(self.v_hud.get())
        try:
            config.save_settings(self.settings)
        except OSError:
            pass

    def _hud_spec(self, n: int, done, fail):
        st, tb, note = self.workers_state.get(n, ("", "", ""))
        sst, smsg = self.sessions.get(n, ("off", ""))
        if sst == "off":
            return None
        d, f = done.get(f"L{n}", 0), fail.get(f"L{n}", 0)
        tail = f"✓ {d} xong · ✗ {f} lỗi"
        if st == "captcha":
            return (f"L{n} ⚠ Vui lòng giải CAPTCHA\n"
                    + (f"TB {tb} · " if tb else "") + "Giải xong trên Chrome hoặc bấm «Tiếp tục»\n" + tail,
                    "#C2410C", f"[L{n} CAPTCHA]")
        if st == "chạy" and tb:
            h = self._hoso(tb)
            step = (h.step if h else "") or _strip_tb(note) or "đang làm"
            since = self.w_since.get(n)
            el = f"  · {_dur((datetime.now() - since).total_seconds())}" if since else ""
            return (f"L{n} ► TB {tb}{el}\n{step}\n{tail}", "#1565C0", f"[L{n} ► {tb}]")
        if st == "lỗi" or sst in ("err", "tabs"):
            return (f"L{n} ⛔ LỖI\n{_strip_tb(note) if st == 'lỗi' else smsg}\n{tail}", "#C62828", f"[L{n} ⛔]")
        if st == "xong":
            return (f"L{n} ✓ Hết việc\n{tail}", "#2E7D32", f"[L{n} ✓]")
        if st == "dừng":
            return (f"L{n} ‖ Đã dừng\n{tail}", "#546E7A", f"[L{n} ‖]")
        if sst == "otp":
            return (f"L{n} · Chờ mã Google Authenticator\nGõ mã trong app VBDLIS Tự Động (nút ②)", "#B45309",
                    f"[L{n} mã]")
        if sst == "login":
            return (f"L{n} · {smsg}", "#B45309", f"[L{n} !]")
        if sst == "ok":
            return (f"L{n} · Sẵn sàng\n{smsg}", "#546E7A", f"[L{n}]")
        return None                            # chưa đăng nhập: không chen chữ vào trang đăng nhập

    def _hud_tick(self):
        try:
            self._hud_push()
        except Exception:
            log.exception("Lỗi khung tiến độ")
        self.after(1500, self._hud_tick)

    def _hud_push(self):
        if self._hud_busy:
            return
        s = copy.copy(self.settings)
        on = bool(getattr(self, "v_hud", None) and self.v_hud.get())
        jobs, now = [], time.monotonic()
        if on:
            done, fail = collections.Counter(), collections.Counter()
            for h in (self.ds.hoso if self.ds else []):
                if h.worker:
                    b = bucket(h)
                    if b in ("xong", "do"):
                        done[h.worker] += 1
                    elif b in ("loi", "kiemtay") and not h.blocked:
                        fail[h.worker] += 1
            for n in range(1, s.workers + 1):
                if n in self._al_busy:
                    continue
                spec = self._hud_spec(n, done, fail)
                last = self._hud_last.get(n)
                if spec is None:
                    if last and last[0]:
                        jobs.append((n, ("", "", "")))
                elif not last or last[0] != spec or now - last[1] > 6:   # trang chuyển → khung mất, đẩy lại
                    jobs.append((n, spec))
        else:
            jobs = [(n, ("", "", "")) for n, last in self._hud_last.items() if last[0]]
        if not jobs:
            return
        self._hud_busy = True

        def work():
            try:
                for n, spec in jobs:
                    try:
                        cdp.hud(n, s, spec[0], spec[1] or "#1565C0", spec[2])
                        self._hud_last[n] = (spec if spec[0] else None, time.monotonic())
                    except Exception:
                        self._hud_last.pop(n, None)
            finally:
                self._hud_busy = False
        threading.Thread(target=work, daemon=True).start()

    def _poll_chrome(self):
        """5 giây/lần: hỏi cổng DevTools (không cần chromedriver) để biết Chrome luồng nào đang mở."""
        s = self.settings
        n_workers = s.workers
        sessions_snap = dict(self.sessions)

        busy = set(self._al_busy)

        def work():
            for n in range(1, n_workers + 1):
                if n in busy:
                    continue
                st, msg = chrome.quick_status(n, s)
                old, old_msg = sessions_snap.get(n, ("", ""))
                if st != "off" and (old == "otp" or (old == "login" and "captcha" in old_msg)):
                    continue                     # đang chờ mã / chờ người làm captcha – giữ nguyên lời nhắn
                if st == "off" or old not in ("ok", "err") or st in ("tabs", "login"):
                    if (st, msg) != sessions_snap.get(n):
                        self.events.put(("session", n, (st, msg)))
        if not self._running() or s.mode == "real":
            threading.Thread(target=work, daemon=True).start()
        self.after(5000, self._poll_chrome)

    # ------------------------------------------------------------------ khác
    def _make_sample(self):
        from .tao_file_mau import write_samples
        d = filedialog.askdirectory(title="Lưu file mẫu (dữ liệu giả) vào thư mục")
        if not d:
            return
        paths = write_samples(d)
        self.log_line("ℹ", "Đã tạo " + ", ".join(os.path.basename(p) for p in paths))
        if messagebox.askyesno("File mẫu", "Đã tạo file mẫu dữ liệu giả.\nNạp file 'mau_dung.xlsx' luôn?"):
            self.load_file(paths[0])

    # ---- sửa dữ liệu
    def _editable_path(self) -> str:
        p = self.ds.path if self.ds else ""
        if not p or not os.path.isfile(p) or os.path.splitext(p)[1].lower() not in (".xlsx", ".xlsm", ".csv"):
            return ""
        return p

    def open_editor(self, tb: str = "", add_tb: bool = False):
        if self._running():
            messagebox.showwarning("Đang chạy", "Dừng chạy trước khi sửa dữ liệu.")
            return
        if self.editor is not None and self.editor.winfo_exists():
            self.editor.deiconify()
            self.editor.lift()
            if tb:
                self.editor.v_q.set(tb)
            if add_tb:
                self.editor._add_tb()
            return
        p = self._editable_path()
        if not p:
            if messagebox.askyesno("Sửa dữ liệu", "Chưa nạp file Excel/CSV nào.\n\n"
                                                   "Tạo file dữ liệu mới? (Không = chọn file có sẵn)"):
                self._new_data_file()
            else:
                self._load()
                if self._editable_path():
                    self.open_editor(tb, add_tb)
            return
        try:
            self.editor = DataEditor(self, p, only_tb=tb)
        except ValueError as e:
            messagebox.showerror("Không mở được file", str(e))
            return
        if add_tb:
            self.editor._add_tb()

    def _new_data_file(self):
        if self._running():
            return
        p = filedialog.asksaveasfilename(title="Tạo file dữ liệu mới", defaultextension=".xlsx",
                                         initialfile="du-lieu-moi.xlsx",
                                         filetypes=[("Excel", "*.xlsx"), ("CSV (UTF-8)", "*.csv")])
        if not p:
            return
        try:
            excel_io.new_data_file(p)
        except OSError as e:
            messagebox.showerror("Không tạo được file", str(e))
            return
        self.log_line("ℹ", f"Đã tạo file dữ liệu mới {os.path.basename(p)}")
        if self.editor is not None and self.editor.winfo_exists():
            self.editor._close()
            if self.editor is not None:
                return
        self.load_file(p)
        self.open_editor(add_tb=True)

    def _delete_tb(self, tb: str):
        if self._running() or not self._editable_path():
            return
        same = lambda a, b: os.path.normcase(os.path.abspath(a)) == os.path.normcase(os.path.abspath(b))
        if self.editor is not None and self.editor.winfo_exists() and same(self.editor.t.path, self._editable_path()):
            messagebox.showinfo("Xoá TB", "Cửa sổ Sửa dữ liệu đang mở – xoá TB trong cửa sổ đó.")
            self.open_editor(tb)
            return
        try:
            t = excel_io.read_table(self._editable_path())
        except ValueError as e:
            messagebox.showerror("Không mở được file", str(e))
            return
        idx = t.rows_of_tb(tb)
        if not idx:
            messagebox.showwarning("Xoá TB", f"Không thấy TB {tb} trong file.")
            return
        h = self._hoso(tb)
        warn = ("\n\n⚠ TB này đã chạy / có Số biên nhận trên VBDLIS – xoá ở file KHÔNG xoá hồ sơ trên VBDLIS."
                if h and (h.so_bien_nhan or (h.status or ST_CHUA) not in (ST_CHUA, ST_CHO)) else "")
        if not messagebox.askyesno("Xoá TB", f"Xoá TB {tb} ({len(idx)} dòng) khỏi file "
                                              f"{os.path.basename(t.path)}?\nBản cũ được sao lưu trong thư mục "
                                              f"dữ liệu app\\sao-luu.{warn}"):
            return
        for i in reversed(idx):
            del t.rows[i]
            del t.src[i]
        try:
            bak = excel_io.write_table(t)
        except (ValueError, OSError) as e:
            messagebox.showerror("Không lưu được", str(e))
            return
        self.log_line("ℹ", f"Đã xoá TB {tb} khỏi {os.path.basename(t.path)} (bản cũ: {bak})")
        self.load_file(t.path)

    def _forget_state(self):
        if not self.store or self._running():
            return
        if messagebox.askyesno("Quên tiến độ", "Xóa tiến độ đã lưu của file này?\n"
                               "TB đã nhập trên VBDLIS sẽ bị coi là chưa chạy – chỉ làm khi chắc chắn."):
            self.store.forget()
            self.load_file(self.ds.path)

    def _on_close(self):
        if self._running():
            if not messagebox.askyesno("Đang chạy", "Còn luồng đang chạy. Dừng và thoát?\n(Chrome và phiên đăng nhập vẫn giữ.)"):
                return
            self.engine.stop()
        try:
            config.save_settings(self.settings)
        except OSError:
            pass
        self.destroy()


# ---------------------------------------------------------------- tiện ích

def _dur(sec: float) -> str:
    sec = int(sec)
    if sec < 60:
        return f"{sec} giây"
    if sec < 3600:
        return f"{sec // 60} phút {sec % 60:02d}s"
    return f"{sec // 3600} giờ {sec % 3600 // 60:02d} phút"


def _short(path: str, n: int = 22) -> str:
    """Tên thư mục cuối, cắt bớt nếu dài."""
    name = os.path.basename(os.path.normpath(path)) or path
    return name if len(name) <= n else name[:n - 1] + "…"


class _Tip:
    """Chú thích nhỏ khi rê chuột (dùng chung 1 cửa sổ)."""
    _win: tk.Toplevel | None = None
    _text: dict = {}

    @classmethod
    def set(cls, widget, text: str):
        first = widget not in cls._text
        cls._text[widget] = text
        if first:
            widget.bind("<Enter>", lambda e, w=widget: cls._show(w), add="+")
            widget.bind("<Leave>", lambda e: cls._hide(), add="+")

    @classmethod
    def _show(cls, w):
        cls._hide()
        text = cls._text.get(w)
        if not text:
            return
        win = tk.Toplevel(w)
        win.wm_overrideredirect(True)
        win.wm_geometry(f"+{w.winfo_rootx() + 10}+{w.winfo_rooty() + w.winfo_height() + 4}")
        tk.Label(win, text=text, bg="#111827", fg="white", padx=8, pady=4, font=(F, 9), wraplength=px(420),
                 justify="left").pack()
        cls._win = win

    @classmethod
    def _hide(cls):
        if cls._win is not None:
            try:
                cls._win.destroy()
            except tk.TclError:
                pass
            cls._win = None


def main(argv=None):
    import sys
    argv = sys.argv[1:] if argv is None else argv
    app = App()
    if argv and os.path.isfile(argv[0]):
        app.after(200, lambda: app.load_file(argv[0]))
    app.mainloop()
