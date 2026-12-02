r"""VBDLIS Auto – Việt Yên – Bản gộp 1 file Python duy nhất (All-in-One).

Chứa toàn bộ mã nguồn của gói vbdlis_auto (models, config, catalog, parsing, scan_dir,
validator, excel_io, state, cdp, chrome, engine, tao_file_mau, ui) dưới dạng mã nguồn thuần
để chạy độc lập hoặc chỉnh sửa trực tiếp trong 1 file duy nhất.

Cách chạy (cần Python 3.11+, pip install openpyxl selenium websocket-client sider-captcha-solver):
    python vbdlis_auto_all_in_one.py
    python vbdlis_auto_all_in_one.py "D:\duong\dan\file.xlsx"
"""
from __future__ import annotations

import importlib.abc
import importlib.machinery
import sys

_SOURCES: dict[str, str] = {}

# ==============================================================================
# MODULE: vbdlis_auto (__init__.py)
# ==============================================================================
_SOURCES['vbdlis_auto'] = r'''
"""VBDLIS Auto – bản thử Python/tkinter: nạp Excel, kiểm tra, chạy nhiều luồng (mỗi luồng 1 hồ sơ Chrome)."""
__version__ = "0.1.0"

'''

# ==============================================================================
# MODULE: vbdlis_auto.models (models.py)
# ==============================================================================
_SOURCES['vbdlis_auto.models'] = r'''
"""Kiểu dữ liệu dùng chung."""
from __future__ import annotations

from dataclasses import dataclass, field

BLOCK = "⛔"   # lỗi cứng — khóa nút Chạy
FIX = "🔧"     # app tự chuẩn hóa
WARN = "⚠"     # cảnh báo

# Trạng thái TB (cột Trạng thái của lưới và file kết quả)
ST_CHUA = "Chưa chạy"
ST_CHO = "Chờ"
ST_DANG = "đang chạy"
ST_TIEPNHAN = "○ Đã tiếp nhận"
ST_CHUYENLD = "◐ Đã chuyển LĐ"
ST_XONG = "✓ Xong"
ST_DULIEU = "✗ Dữ liệu"
ST_LOI = "✗ Lỗi"
ST_KIEMTAY = "⚠ Cần kiểm tra tay"
ST_CHAYTHU = "◇ Chạy thử xong"


@dataclass
class Issue:
    code: str
    level: str          # BLOCK / FIX / WARN
    message: str
    tb: str = ""        # số TB, "" nếu cấp file
    row: int = 0        # hàng Excel (1-based), 0 nếu không rõ
    where: str = ""     # "Chủ 1", "Thửa 2", "File"…

    def line(self) -> str:
        return f"{self.code} – {self.message}"


@dataclass
class HoSo:
    tb: str
    row: int                                   # hàng Excel đầu tiên của TB
    rows: list[int] = field(default_factory=list)
    so_bien_nhan: str = ""
    so_bien_nhan_raw: str = ""
    dia_chi: str = ""
    nguoi_nop: dict = field(default_factory=dict)
    nguoi_nop_raw: str = ""
    chu: list[dict] = field(default_factory=list)
    thua: list[dict] = field(default_factory=list)
    files: list[dict] = field(default_factory=list)
    chung: dict = field(default_factory=dict)  # mdsd / thoi_han / nguon_goc chung
    ghi_chu: str = ""
    conflicts: list = field(default_factory=list)   # (mã, lời) – dòng nối tiếp ghi khác dòng đầu
    issues: list[Issue] = field(default_factory=list)
    # trạng thái chạy (chỉ trong bộ nhớ; bền vững nằm ở StateStore)
    status: str = ST_CHUA
    step: str = ""
    worker: str = ""
    errors: list[str] = field(default_factory=list)
    finished_at: str = ""
    screenshot: str = ""

    @property
    def blocked(self) -> bool:
        return any(i.level == BLOCK for i in self.issues)

    def warnings_text(self) -> str:
        return "\n".join(i.line() for i in self.issues if i.level in (FIX, WARN))

    def errors_text(self) -> str:
        data = [i.line() for i in self.issues if i.level == BLOCK]
        return "\n".join(data + self.errors)


@dataclass
class Dataset:
    path: str
    sheet: str = ""
    header_row: int = 0                      # 1-based
    columns: dict = field(default_factory=dict)   # key → chỉ số cột 1-based
    hoso: list[HoSo] = field(default_factory=list)
    file_issues: list[Issue] = field(default_factory=list)

    def all_issues(self) -> list[Issue]:
        out = list(self.file_issues)
        for h in self.hoso:
            out.extend(h.issues)
        return out

    def count(self, level: str) -> int:
        return sum(1 for i in self.all_issues() if i.level == level)

'''

# ==============================================================================
# MODULE: vbdlis_auto.config (config.py)
# ==============================================================================
_SOURCES['vbdlis_auto.config'] = r'''
"""Thư mục dữ liệu và cài đặt (settings.json). Không lưu mật khẩu / mã OTP."""
from __future__ import annotations

import json
import os
import threading
from dataclasses import asdict, dataclass, field

APP_NAME = "VbdlisAutoVietYen"   # Bắc Lũng dùng "VbdlisAuto" – 2 app không dùng chung dữ liệu
BASE_URL = "https://bgi.mplis.gov.vn/"
BASE_PORT = 9321            # luồng N dùng cổng 9321+N (Bắc Lũng 9221+N → chạy song song 2 app được)
MAX_WORKERS = 32          # cổng 9322…9353; mỗi luồng 1 hồ sơ Chrome riêng, khoảng 300–500 MB RAM/luồng
LOGIN_MODES = ("manual", "auto")   # manual = Đăng nhập thủ công | auto = Tự động đăng nhập
# Chế độ nhẹ: mặc định chỉ chặn ảnh, font và đo lượt truy cập – KHÔNG chặn .js/.css/API của VBDLIS.
NHE_CHAN_MAC_DINH = ("*.png *.jpg *.jpeg *.gif *.webp *.bmp *.ico *.woff *.woff2 *.ttf *.otf *.eot "
                     "*google-analytics.com* *googletagmanager.com*")


def data_dir() -> str:
    root = os.environ.get("VBDLIS_AUTO_HOME") or os.path.join(
        os.environ.get("LOCALAPPDATA") or os.path.expanduser("~"), APP_NAME)
    for sub in ("profiles", "logs", "anh-loi", "state"):
        os.makedirs(os.path.join(root, sub), exist_ok=True)
    return root


def profiles_root(settings: "Settings | None" = None) -> str:
    """Thư mục gốc chứa các hồ sơ phiên Chrome (w1, w2, …). Trống → <data_dir>/profiles."""
    custom = str(getattr(settings, "profiles_dir", "") or "").strip() if settings is not None else ""
    while len(custom) >= 2 and custom[0] == custom[-1] and custom[0] in ("\"", "'"):
        custom = custom[1:-1].strip()
    root = os.path.normpath(os.path.abspath(custom)) if custom else os.path.join(data_dir(), "profiles")
    try:
        os.makedirs(root, exist_ok=True)
    except OSError:
        pass
    return root


def profile_dir(n: int, settings: "Settings | None" = None) -> str:
    return os.path.join(profiles_root(settings), f"w{n}")


def port_of(n: int) -> int:
    return BASE_PORT + n


@dataclass
class Settings:
    base_url: str = BASE_URL
    chrome_path: str = ""          # trống = tự tìm
    chromedriver_path: str = ""    # trống = Selenium Manager tự tải (cần mạng, hỏi trước)
    profiles_dir: str = ""         # trống = mặc định <data_dir>/profiles (lưu phiên Chrome w1, w2, …)
    login_mode: str = "manual"     # manual (Đăng nhập thủ công) | auto (Tự động đăng nhập)
    workers: int = 2
    mode: str = "demo"             # demo | real
    dry_run: bool = True           # Chạy thử: dừng trước mọi nút ⚠ không hoàn tác được
    only_valid: bool = False       # Chỉ chạy TB đạt chuẩn (mặc định: nghiêm ngặt)
    stage_a: bool = True           # Tiếp nhận hồ sơ
    stage_b: bool = True           # Nhập đơn đăng ký → chuyển LĐ
    stage_c: bool = False          # Hồ sơ quét → Kết ISO → Trả hồ sơ
    tai_khoan: str = ""            # bgi.xxx — tài khoản chuyên viên (để so với tên trên trang)
    phuong_xa: str = "Phường Việt Yên (Phường Bích Động - Thị xã Việt Yên cũ)"
    quy_trinh: str = "XA_KH2959"
    dieu_kien_cap_giay: str = "Chưa đủ điều kiện cấp giấy"
    dang_ky_lan_dau: bool = True
    noi_cap: str = "Cục Cảnh sát Quản lý hành chính về TTXH"
    demo_loi_pct: int = 15         # Mô phỏng: % TB gặp lỗi giả
    demo_toc_do: float = 1.0       # Mô phỏng: hệ số thời gian (nhỏ = nhanh)
    scan_dir: str = ""             # thư mục hồ sơ quét (chứa các thư mục «TB <số>»); có → chạy cả giai đoạn C
    hide_chrome: bool = False      # sau khi đăng nhập: đưa cửa sổ Chrome ra ngoài màn hình
    che_do_nhe: bool = False       # Chế độ nhẹ: không tải ảnh/font, ẩn khối nặng, không chờ trang tải hết
    nhe_chan: str = NHE_CHAN_MAC_DINH   # mẫu địa chỉ không tải (cách nhau bởi dấu cách), vd *.png *tile*
    nhe_an: str = ""               # bộ chọn CSS các khối cần ẩn (cách nhau bởi dấu phẩy), vd #map, .footer
    extra: dict = field(default_factory=dict)

    @property
    def stages(self) -> list[str]:
        return [s for s, on in (("A", self.stage_a), ("B", self.stage_b), ("C", self.stage_c)) if on]


_lock = threading.Lock()


def settings_path() -> str:
    return os.path.join(data_dir(), "settings.json")


def load_settings() -> Settings:
    s = Settings()
    try:
        with open(settings_path(), encoding="utf-8") as f:
            raw = json.load(f)
    except (OSError, ValueError):
        return s
    for k, v in raw.items():
        if hasattr(s, k) and k != "stages":
            setattr(s, k, v)
    s.workers = max(1, min(MAX_WORKERS, int(s.workers or 1)))
    if s.login_mode not in LOGIN_MODES:
        s.login_mode = "manual"
    s.profiles_dir = str(s.profiles_dir or "").strip()
    return s


def save_settings(s: Settings) -> None:
    with _lock:
        tmp = settings_path() + ".tmp"
        with open(tmp, "w", encoding="utf-8") as f:
            json.dump(asdict(s), f, ensure_ascii=False, indent=2)
        os.replace(tmp, settings_path())

'''

# ==============================================================================
# MODULE: vbdlis_auto.catalog (catalog.py)
# ==============================================================================
_SOURCES['vbdlis_auto.catalog'] = r'''
"""Danh mục lỗi lúc chạy (sinh từ bảng lỗi của tiện ích — README §8.2).

action: warn = ghi cảnh báo rồi đi tiếp; skip_thua = bỏ thửa; skip_tb = tạm hoãn TB;
retry = thử lại tối đa 2 lần; stop_worker = dừng luồng; lock_M = khóa TB (cần kiểm tra tay, không tự chạy lại).
"""

RUNTIME = {
    'K-CHUAPORT': ('any', 'stop_worker', 'Bước này chưa được viết cho bản Python – tạm dùng tiện ích Chrome'),
    'W-SBN-DUNG': ('A', 'warn', 'Số biên nhận … đã được sử dụng cho hồ sơ khác'),
    'W-THUA-TONTAI': ('A', 'skip_thua', 'THÔNG BÁO – Thửa đất đã tồn tại'),
    'W-TONTAI-MOITHUA': ('B', 'skip_thua', 'Thửa đã tồn tại (trong cửa sổ Nhập đơn đăng ký)'),
    'W-GTTT-TONTAI': ('B', 'warn', 'Giấy tờ tùy thân đã tồn tại'),
    'W-CAPNHAT-DIACHI': ('A', 'warn', 'Cập nhật địa chỉ tài sản – Đồng ý / Không'),
    'W-MADON': ('B', 'skip_tb', 'Mã đơn trên trang khác Số biên nhận của TB – không nhập để tránh nhập nhầm hồ sơ'),
    'W-DOICHIEU': ('B', 'skip_tb', 'Phiếu đối chiếu: <n> ô lệch so với dữ liệu (ví dụ: Thửa 12.346: diện tích trang 802 ≠ dữ liệu 820)'),
    'W-PHAPLY': ('C', 'skip_tb', 'Không thể cập nhật dữ liệu pháp lý'),
    'W-KYSO': ('C', 'skip_tb', 'Tập tin … chưa được ký số'),
    'W-KETISO-LK3': ('C', 'warn', 'HỒ SƠ CHƯA ĐÁP ỨNG LIÊN KẾT 3 KHỐI LIÊN KẾT KHÔNG GIAN – Thửa đất … không tồn tại dữ liệu không gian. Bạn có thật sự muốn tiếp tục thực hiện kết ISO hay không?'),
    'W-TRAHOSO-LK3': ('C', 'warn', 'Hồ sơ chưa đáp ứng liên kết 3 khối … Bạn có muốn tiếp tục trả hồ sơ?'),
    'W-CHONNGUOI': ('any', 'skip_tb', 'Không tìm thấy đúng 1 dòng tài khoản trong cửa sổ Chọn người xử lý tác vụ tiếp theo'),
    'W-HOPLA': ('any', 'skip_tb', 'Hộp thoại lạ – tiện ích không nhận ra và dừng lại'),
    'W-DUP-HOSOSO': ('C', 'skip_tb', 'Có <n> hồ sơ cùng số biên nhận <KH…> (ngày tiếp nhận khác nhau – trùng?)'),
    'W-TRAHOSO-Q': ('C', 'warn', 'Bạn có thật sự muốn trả hồ sơ hay không? – Đồng ý / Không'),
    'W-LUUHOSO-Q': ('A', 'warn', 'XÁC NHẬN THÊM MỚI HỒ SƠ – Bạn có thật sự muốn thêm mới hồ sơ hay không?'),
    'W-CHUYEN-Q': ('any', 'warn', 'Hộp xác nhận chuyển tiếp – Bạn có muốn chuyển tiếp hồ sơ?'),
    'W-TOAST-LOI': ('any', 'skip_tb', 'Trang báo lỗi: "<nội dung toast>"'),
    'K-TIMEOUT': ('any', 'retry', 'Hết thời gian chờ phần tử / trang phản hồi'),
    'K-KHONGTHAY': ('any', 'retry', 'Không tìm thấy nút / ô cần điền trên trang'),
    'K-CRASH': ('any', 'stop_worker', 'Chrome / ChromeDriver bị tắt đột ngột hoặc không phản hồi'),
    'K-TRANG-LAI': ('any', 'retry', 'Trang VBDLIS tải lại bất ngờ giữa chừng'),
    'K-CUASO-SAI': ('B', 'retry', 'Cửa sổ hiện không phải cửa sổ cần điền (đang mở cửa sổ khác)'),
    'S-DANGXUAT': ('login', 'stop_worker', 'Phiên đăng nhập hết hạn – bị đưa về trang đăng nhập'),
    'S-CAPTCHA': ('C', 'wait_captcha', 'Vui lòng giải CAPTCHA trên cửa sổ Chrome rồi bấm Tiếp tục'),
    'M-LUUHOSO': ('A', 'lock_M', 'Đã bấm Lưu hồ sơ nhưng chưa xác nhận – cần kiểm tra tay trên VBDLIS'),
    'M-THUCTHI': ('any', 'lock_M', 'Đã bấm Thực thi chuyển bước nhưng chưa xác nhận – cần kiểm tra tay'),
    'M-KETISO': ('C', 'lock_M', 'Đã bấm Thực hiện Kết ISO nhưng chưa thấy xác nhận thành công – cần kiểm tra tay'),
    'M-TRAHOSO': ('C', 'lock_M', 'Đã bấm Thực hiện Trả hồ sơ nhưng chưa xác nhận xong – cần kiểm tra tay'),
    'W-CHOHOSO-LD': ('C', 'warn', 'Không tìm thấy hồ sơ trong Danh sách hồ sơ thụ lý – TB vẫn đang chờ Lãnh đạo ký'),
    'W-5TB-LIEN': ('any', 'stop_worker', '5 TB liên tiếp tạm hoãn không làm được bước nào – có thể trang đổi giao diện hoặc mạng lỗi'),
    'W-TRUNG-THUA-ALL': ('A', 'skip_tb', 'Mọi thửa của TB <x> đều bị bỏ qua – không còn thửa nào để tiếp nhận'),
    'W-NHIEU-TB-MADON': ('B', 'skip_tb', 'Mã đơn <x> khớp cả TB <a>, <b>, … (dữ liệu trùng số biên nhận) – chọn đúng TB rồi bấm Chạy cả TB'),
    'W-TAIKHOAN': ('B', 'skip_tb', 'Tài khoản đang đăng nhập là "<me>", khác tài khoản chuyên viên trong cài đặt ("<acc>") – sửa ở tab Biên nhận'),
}

ACTION_VI = {
    "warn": "Cảnh báo, chạy tiếp",
    "skip_thua": "Bỏ thửa, chạy tiếp",
    "skip_tb": "Tạm hoãn TB",
    "retry": "Thử lại",
    "stop_worker": "Dừng luồng",
    "lock_M": "Khóa TB – kiểm tra tay",
    "wait_captcha": "Chờ người dùng giải CAPTCHA",
}

CIRCUIT_BREAKER = 5   # 5 TB liên tiếp thất bại → dừng luồng (W-5TB-LIEN)
MAX_RETRY = 2

def describe(code: str) -> str:
    st, act, msg = RUNTIME.get(code, ("", "", code))
    return f"{code} – {msg}"

def action_of(code: str) -> str:
    return RUNTIME.get(code, ("", "skip_tb", ""))[1]

'''

# ==============================================================================
# MODULE: vbdlis_auto.parsing (parsing.py)
# ==============================================================================
_SOURCES['vbdlis_auto.parsing'] = r'''
"""Tách và chuẩn hóa dữ liệu một ô Excel (port từ excel.js nhánh ban-may-1.20 và normArea của panel.js).

Không có I/O ở đây — chỉ hàm thuần, dễ test.
"""
from __future__ import annotations

import re
import unicodedata

PREFIX_SBN = "KH 2959.07777."

THOI_HAN_MAC_DINH = "50 năm"
THOI_HAN_DAT_O = "Lâu dài"
NGUON_GOC_MAC_DINH = "Công nhận QSDĐ như giao đất không thu tiền sử dụng đất"
NGUON_GOC_DAT_O = "Công nhận QSDĐ như giao đất có thu tiền sử dụng đất"
MDSD_DAT_O = {"ONT", "ONT+CLN", "CLN+ONT"}  # phường = đô thị → điền ODT (R15: ONT/CLN normalised to ONT+CLN at parse time)

LOAI_GT_CCCD = "Căn cước công dân"
LOAI_GT_CC = "Căn cước"
LOAI_GT_CMND = "Chứng minh nhân dân"


def norm(s) -> str:
    """Bỏ dấu, chữ thường, bỏ (…), đổi * và : thành dấu cách — dùng để so tên cột / từ khóa."""
    s = str(s or "")
    s = unicodedata.normalize("NFD", s)
    s = "".join(c for c in s if unicodedata.category(c) != "Mn")
    s = s.replace("đ", "d").replace("Đ", "d")
    s = re.sub(r"\([^)]*\)?", " ", s)
    s = re.sub(r"[*:]", " ", s)
    return re.sub(r"\s+", " ", s).strip().lower()


def nfc(s) -> str:
    return unicodedata.normalize("NFC", str(s or "")).strip()


def clean_tb(raw) -> str:
    s = re.sub(r"^\s*tb\s*", "", str(raw or ""), flags=re.I).strip()
    s = re.sub(r"\.0+$", "", s)
    if re.fullmatch(r"\d+", s):
        s = str(int(s))
    return s


def split_lines(value) -> list[str]:
    """Ô nhiều dòng (Alt+Enter) → danh sách dòng; bỏ đánh số đầu dòng."""
    out = []
    for ln in re.split(r"\r?\n|\r|\u2028", str(value or "")):
        ln = re.sub(r"^\s*(\d+[.)]|[-•+*])\s+", "", ln).strip()
        if ln:
            out.append(ln)
    return out


def _split_tokens(line: str) -> list[str]:
    toks = re.split(r"\s*[;|]\s*", line.strip())
    return [t for t in toks if t != ""]


# ---------------------------------------------------------------- chủ sử dụng

def cccd_suy_ra(so: str) -> tuple[str, str] | None:
    """CCCD 12 số → (năm sinh, giới tính). Chữ số thứ 4 = thế kỷ + giới tính, 5–6 = 2 số cuối năm sinh."""
    if not re.fullmatch(r"\d{12}", so or ""):
        return None
    g = int(so[3])
    nam = 1900 + (g // 2) * 100 + int(so[4:6])
    return str(nam), ("Nữ" if g % 2 else "Nam")


def parse_chu(line: str) -> tuple[dict, list[tuple[str, str]]]:
    """Một dòng chủ: `HỌ TÊN; số giấy tờ; năm sinh; Nam/Nữ; loại GT; nc: nơi cấp; đc: địa chỉ`.

    Trả về (chủ, [(mã, chi tiết)]) — mã là mã kiểm tra §5 khi phát hiện ngay lúc tách (C03/C04…).
    """
    toks = _split_tokens(line)
    if len(toks) == 1 and "," in line:
        toks = [t.strip() for t in line.split(",") if t.strip()]
    p: dict = {"raw": line}
    notes: list[tuple[str, str]] = []
    name = toks[0] if toks else ""
    m = re.match(r"^(ông|bà|anh|chị)\b\.?\s*", name, re.I)
    if m:
        pre = norm(m.group(1))
        if pre in ("ong", "ba"):
            p["gioi_tinh"] = "Nam" if pre == "ong" else "Nữ"
        name = name[m.end():]
    p["ho_ten"] = re.sub(r"\s+", " ", nfc(name).upper())
    for tok in toks[1:]:
        n = norm(tok)
        compact = re.sub(r"[\s.]", "", tok)
        if re.fullmatch(r"\d+(\.\d+)?[eE][+-]?\d+", compact):
            p.setdefault("so_giay_to", compact)
            notes.append(("C03", compact))
        elif re.fullmatch(r"\d{12}|\d{9}", compact):
            p.setdefault("so_giay_to", compact)
        elif re.fullmatch(r"\d{11}", compact):
            fixed = "0" + compact
            p.setdefault("so_giay_to", fixed)
            notes.append(("C04", fixed))
        elif re.fullmatch(r"\d{4}", compact) and "nam_sinh" not in p:
            p["nam_sinh"] = compact
        elif re.fullmatch(r"\d+", compact):
            p.setdefault("so_giay_to", compact)  # số lạ — C02 sẽ bắt
        elif n in ("nam", "nu"):
            p["gioi_tinh_ghi"] = "Nam" if n == "nam" else "Nữ"
        elif re.match(r"^(dc|dia chi)\b", n) and ":" in tok:
            p["dia_chi"] = tok.split(":", 1)[1].strip()
        elif re.match(r"^(nc|noi cap)\b", n) and ":" in tok:
            p["noi_cap"] = tok.split(":", 1)[1].strip()
        elif n in ("cccd", "can cuoc cong dan", "the can cuoc cong dan"):
            p["loai_giay_to"] = LOAI_GT_CCCD
        elif n in ("cc", "can cuoc", "the can cuoc"):
            p["loai_giay_to"] = LOAI_GT_CC
        elif n in ("cmnd", "chung minh nhan dan", "chung minh thu", "cmt"):
            p["loai_giay_to"] = LOAI_GT_CMND
        elif re.fullmatch(r"\d{1,3}", compact) or re.fullmatch(r"\d{5,8}|\d{10}|\d{13,}", compact):
            p.setdefault("so_giay_to", compact)
        else:
            p.setdefault("khac", []).append(tok)
    # giới tính ghi tay (Nam/Nữ) thắng tiền tố ông/bà nếu cả hai có
    if "gioi_tinh_ghi" in p:
        p["gioi_tinh"] = p.pop("gioi_tinh_ghi")
    so = p.get("so_giay_to", "")
    if "loai_giay_to" not in p and so:
        p["loai_giay_to"] = LOAI_GT_CMND if len(so) == 9 else LOAI_GT_CCCD
    return p, notes


# ---------------------------------------------------------------- thửa đất

def parse_pair(s: str) -> dict | None:
    n = norm(s)
    m = re.fullmatch(r"(\d+)\s*[./]\s*(\d+)", n)
    if m:
        return {"so_to": str(int(m[1])), "so_thua": str(int(m[2]))}
    m = re.fullmatch(r"(?:to|t)\s*(?:so)?\s*(\d+)\D+?(?:thua|th)\s*(?:so)?\s*(\d+)", n)
    if m:
        return {"so_to": str(int(m[1])), "so_thua": str(int(m[2]))}
    m = re.fullmatch(r"(?:thua|th)\s*(?:so)?\s*(\d+)\D+?(?:to|t)\s*(?:so)?\s*(\d+)", n)
    if m:
        return {"so_to": str(int(m[2])), "so_thua": str(int(m[1]))}
    return None


def parse_thua(line: str) -> dict:
    """Một dòng thửa: `<tờ>.<thửa>; diện tích; MĐSD; thời hạn; đc: địa chỉ; ng: nguồn gốc`."""
    toks = _split_tokens(line)
    if len(toks) == 1:
        toks = line.split()
    t: dict = {"raw": line}
    used = 0
    if toks:
        pair = parse_pair(toks[0])
        used = 1
        if not pair and len(toks) > 1:
            pair = parse_pair(toks[0] + " " + toks[1])
            used = 2 if pair else 1
        if pair:
            t.update(pair)
        else:
            t["pair_raw"] = toks[0]
    for tok in toks[used:]:
        n = norm(tok)
        a = re.sub(r"\s*(m2|m²)$", "", tok.strip(), flags=re.I)
        a = re.sub(r"^(dt|dien tich)\s*:?\s*", "", a, flags=re.I)
        if re.fullmatch(r"\d[\d.,]*", a) and "dien_tich_raw" not in t:
            t["dien_tich_raw"] = a
        elif re.match(r"^(dc|dia chi)\b", n) and ":" in tok:
            t["dia_chi"] = tok.split(":", 1)[1].strip()
        elif re.match(r"^(ng|nguon goc)\b", n) and ":" in tok:
            t["nguon_goc"] = tok.split(":", 1)[1].strip()
        elif re.fullmatch(r"[a-z]{2,4}([+/][a-z]{2,4})*", tok.strip(), re.I) and "mdsd" not in t:
            t["mdsd"] = tok.strip().upper().replace("/", "+")  # R15: chuẩn hoá ONT/CLN → ONT+CLN
        elif ("lau dai" in n or re.search(r"\d+\s*nam\b", n) or re.search(r"\d{1,2}/\d{1,2}/\d{4}", n)) and "thoi_han" not in t and len(n) < 40:  # R18: thêm dạng ngày dd/mm/yyyy
            t["thoi_han"] = nfc(tok)
        elif "dien_tich_raw" not in t and re.search(r"\d", a):
            t["dien_tich_raw"] = a  # để D02 báo "không phải số"
        else:
            t.setdefault("khac", []).append(tok)
    return t


def norm_area(raw) -> tuple[str | None, str | None]:
    """Diện tích → (giá trị chuẩn dấu chấm, None) hoặc (None, mã lỗi 'D02'/'D03')."""
    t = re.sub(r"\s+", "", str(raw or ""))
    t = re.sub(r"(m2|m²)$", "", t, flags=re.I)
    if not t:
        return None, "D02"
    if re.fullmatch(r"\d{1,3}(\.\d{3})+", t):
        return None, "D03"
    if re.fullmatch(r"\d{1,3}(\.\d{3})+\.\d{1,2}", t):  # R17: vd 1.225.5 → D03
        return None, "D03"
    if re.fullmatch(r"\d+(\.\d+)?", t):
        return t, None
    if re.fullmatch(r"\d+,\d{1,2}", t):
        return t.replace(",", "."), None
    if re.fullmatch(r"\d{1,3}(\.\d{3})+,\d{1,2}", t):
        return t.replace(".", "").replace(",", "."), None
    if re.fullmatch(r"\d{1,3}(,\d{3})+", t):
        return None, "D03"
    return None, "D02"


# ---------------------------------------------------------------- số biên nhận

SBN_RE = re.compile(r"^KH 2959\.07777\.\d+\.\d+(-\d+\.\d+)*$")


def build_bien_nhan(raw: str, thua: list[dict]) -> str:
    s = re.sub(r"\s+", " ", str(raw or "")).strip()
    if not s:
        pairs = [f"{t['so_to']}.{t['so_thua']}" for t in thua if t.get("so_to") and t.get("so_thua")]
        return PREFIX_SBN + "-".join(pairs) if pairs else ""
    if re.match(r"^kh\b", s, re.I):
        return re.sub(r"^kh\s*", "KH ", s, flags=re.I)
    if re.fullmatch(r"\d+\.\d+(-\d+\.\d+)*", s.replace(" ", "")):
        return PREFIX_SBN + s.replace(" ", "")
    return s


def pairs_of_sbn(sbn: str) -> list[str]:
    m = re.search(r"kh\s*2959\.07777\.([\d.\-]+)", sbn or "", re.I)
    if not m:
        return []
    out = []
    for seg in re.sub(r"[.\-]+$", "", m.group(1)).split("-"):
        parts = [x for x in seg.split(".") if x]
        if len(parts) == 2:
            out.append(f"{int(parts[0])}.{int(parts[1])}")
    return out


# ---------------------------------------------------------------- file hồ sơ quét

def parse_file_line(line: str) -> dict:
    s = str(line).strip().strip("\"'")
    kind = ""
    m = re.match(r"^(ddk|don\s*dang\s*ky|don|tbxn|thong\s*bao)\s*:", s.strip(), re.I)  # R14: khớp trực tiếp, không qua norm()
    if m and not re.match(r"^[a-z]:[\\/]", s, re.I):
        kind = "DDK" if m.group(1).lower().startswith(("ddk", "don")) else "TBXN"  # R14: so sánh lowercase vì re.I giữ case gốc
        s = s.split(":", 1)[1].strip()
    s = re.sub(r"^file:/+", "", s, flags=re.I).replace("%20", " ")
    return {"raw": str(line).strip(), "kind": kind, "path": s}


def resolve_mdsd(t: dict, chung: dict) -> None:
    """Điền MĐSD/thời hạn/nguồn gốc theo thứ tự: riêng của thửa → cột chung → mặc định theo MĐSD."""
    mdsd = (t.get("mdsd") or chung.get("mdsd") or "").upper().replace(" ", "")
    t["mdsd_goc"] = mdsd
    dat_o = mdsd in MDSD_DAT_O or mdsd == "ODT"
    if mdsd in MDSD_DAT_O:
        mdsd = "ODT"
    t["mdsd"] = mdsd
    if dat_o:
        t["thoi_han"] = THOI_HAN_DAT_O
        t["nguon_goc"] = t.get("nguon_goc") or NGUON_GOC_DAT_O
    else:
        t["thoi_han"] = t.get("thoi_han") or chung.get("thoi_han") or THOI_HAN_MAC_DINH
        t["nguon_goc"] = t.get("nguon_goc") or chung.get("nguon_goc") or NGUON_GOC_MAC_DINH

'''

# ==============================================================================
# MODULE: vbdlis_auto.scan_dir (scan_dir.py)
# ==============================================================================
_SOURCES['vbdlis_auto.scan_dir'] = r'''
"""Gán thư mục hồ sơ quét: thư mục gốc chứa các thư mục con «TB <số>», trong đó có PDF DDK / TBXN.

Quy tắc lấy theo tiện ích Chrome (HUONG-DAN.md, panel.js «Chọn thư mục…»):
- Tên file có chữ DDK (hoặc «don dang ky») → Đơn đăng ký; TBXN (hoặc «thong bao xac nhan») → Thông báo xác nhận.
- File không có DDK / TBXN trong tên thì bỏ qua (không đoán – gắn nhầm còn tệ hơn).
- Số biên nhận trong tên file phải khớp TB (validator P05); đường dẫn ≥ 260 ký tự bị chặn (P03).
"""
from __future__ import annotations

import os
import re

from . import parsing as P
from .models import WARN, Dataset, Issue

TB_DIR_RE = re.compile(r"^tb[\s_\-.]*0*(\d+)\s*$", re.I)
MAX_DEPTH = 3


def normalize_dir_input(raw: str) -> str:
    """Chuẩn hóa đường dẫn người dùng dán vào (bỏ ngoặc kép Windows «Copy as path», file:///)."""
    s = str(raw or "").strip()
    while len(s) >= 2 and s[0] == s[-1] and s[0] in ("\"", "'"):
        s = s[1:-1].strip()
    s = re.sub(r"^file:/+", "", s, flags=re.I).replace("%20", " ").strip()
    return os.path.normpath(s) if s else ""


def kind_of(name: str) -> str:
    n = " " + re.sub(r"[^a-z0-9]+", " ", P.norm(os.path.splitext(name)[0])) + " "
    if " ddk " in n or " don dang ky " in n:
        return "DDK"
    if " tbxn " in n or " thong bao xac nhan " in n:
        return "TBXN"
    return ""


def find_tb_dirs(root: str) -> dict[str, str]:
    """TB (bỏ số 0 đầu) → đường dẫn thư mục. Tìm sâu tối đa 3 tầng (thư mục giải nén lồng nhau)."""
    out: dict[str, str] = {}
    if not root or not os.path.isdir(root):
        return out
    root = os.path.abspath(root)
    m_root = TB_DIR_RE.match(os.path.basename(root.rstrip("\\/")))
    if m_root:
        return {m_root.group(1): root}
    base = root.rstrip("\\/").count(os.sep)
    for cur, dirs, _files in os.walk(root):
        dirs.sort()
        if cur.rstrip("\\/").count(os.sep) - base >= MAX_DEPTH:
            dirs[:] = []
        for d in list(dirs):
            m = TB_DIR_RE.match(d)
            if m:
                out.setdefault(m.group(1), os.path.join(cur, d))
                dirs.remove(d)          # không đi sâu vào trong thư mục TB
    return out


def list_tb_files(tb_dir: str) -> tuple[list[dict], list[str]]:
    """Quét 1 thư mục «TB <số>» → (danh sách file DDK/TBXN, danh sách tên PDF khác bị bỏ qua)."""
    files, skipped = [], []
    try:
        names = sorted(os.listdir(tb_dir))
    except OSError:
        names = []
    for name in names:
        path = os.path.join(tb_dir, name)
        if not name.lower().endswith(".pdf") or not os.path.isfile(path):
            continue
        k = kind_of(name)
        if not k:
            skipped.append(name)
            continue
        files.append({"raw": path, "kind": k, "path": path, "src": "dir"})
    return files, skipped


def scan_preview(root: str) -> dict[str, list[dict]]:
    """Quét nhanh thư mục gốc (chưa cần Excel): TB → danh sách file DDK/TBXN lọc được."""
    dirs = find_tb_dirs(root)
    return {tb: list_tb_files(d)[0] for tb, d in sorted(dirs.items(), key=lambda kv: int(kv[0]))}


def attach(ds: Dataset, root: str) -> dict:
    """Gắn file PDF trong thư mục TB vào h.files (chỉ TB chưa có file ghi sẵn trong Excel).

    Trả về tóm tắt cho giao diện: {"dirs": số thư mục TB, "matched": số TB có thư mục, "missing": [TB…]}.
    """
    ds.file_issues = [i for i in ds.file_issues if i.code != "P08"]
    for h in ds.hoso:                    # bỏ kết quả gán lần trước (đổi / bỏ thư mục)
        h.files = [f for f in h.files if f.get("src") != "dir"]
        h.issues = [i for i in h.issues if i.code != "P06"]
    root = normalize_dir_input(root)
    if not root or not os.path.isdir(root):
        return {"dirs": 0, "matched": 0, "missing": [h.tb for h in ds.hoso]}
    dirs = find_tb_dirs(root)
    known = set()
    matched, missing = 0, []
    for h in ds.hoso:
        key = h.tb.lstrip("0") or "0"
        known.add(key)
        h.files = [f for f in h.files if f.get("src") != "dir"]
        h.issues = [i for i in h.issues if i.code != "P06"]
        if h.files:                      # cột File hồ sơ trong Excel được ưu tiên
            matched += 1
            continue
        d = dirs.get(key)
        if not d:
            missing.append(h.tb)
            continue
        matched += 1
        files, skipped = list_tb_files(d)
        for name in skipped:
            h.issues.append(Issue("P06", WARN, f"TB {h.tb}: file {name} không có chữ DDK / TBXN – bỏ qua",
                                  tb=h.tb, row=h.row, where="File hồ sơ"))
        h.files.extend(files)
    extra = sorted(k for k in dirs if k not in known)
    if extra:
        ds.file_issues.append(Issue("P08", WARN, "Thư mục quét có TB không nằm trong file Excel: "
                                    + ", ".join(f"TB {k}" for k in extra[:10]) + (" …" if len(extra) > 10 else ""),
                                    where="Thư mục quét"))
    return {"dirs": len(dirs), "matched": matched, "missing": missing}

'''

# ==============================================================================
# MODULE: vbdlis_auto.validator (validator.py)
# ==============================================================================
_SOURCES['vbdlis_auto.validator'] = r'''
"""Cổng kiểm tra dữ liệu (README §5): ⛔ khóa Chạy, 🔧 tự chuẩn hóa, ⚠ cảnh báo.

Lời nhắn không chép họ tên / số giấy tờ — chỉ ghi TB, vị trí, mã.
"""
from __future__ import annotations

import os
import re
from datetime import date

from . import parsing as P
from .models import BLOCK, FIX, WARN, Dataset, HoSo, Issue

NAM_MIN = 1890
NAM_MAX = date.today().year          # năm sinh không được ở tương lai

# Mã mục đích sử dụng đất hay gặp (TT 25/2014, TT 08/2024). Mã ngoài danh sách chỉ cảnh báo (D11),
# vì danh mục trên VBDLIS có thể có thêm mã; sai DẠNG mã (D10) mới bỏ TB.
MDSD_BIET = {
    "LUA", "LUC", "LUK", "LUN", "CHN", "BHK", "NHK", "HNK", "CLN", "LNP", "RSX", "RPH", "RDD", "NTS",
    "CNT", "LMU", "NKH", "ONT", "ODT", "TSC", "TSN", "DTS", "DVH", "DXH", "DYT", "DGD", "DTT", "DKH",
    "DMT", "DKT", "DNG", "DSK", "CQP", "CAN", "SKK", "SKN", "SKC", "TMD", "SKS", "SKX", "CCC", "DGT",
    "DTL", "DNL", "DBV", "DSH", "DKV", "DCH", "DRA", "DCK", "DHT", "DDT", "DDL", "TON", "TIN", "NTD",
    "SON", "MNC", "PNK", "CSD", "BCS", "DCS", "NCS", "PNN",
}
MDSD_RE = re.compile(r"^[A-Z]{2,4}(\+[A-Z]{2,4})*$")
THOI_HAN_RE = re.compile(r"^(lau dai|(\d{1,3}) nam|(?:den (?:ngay )?)?(\d{1,2})/(\d{1,2})/(\d{4}))$")


def _quote(v) -> str:
    """Trích ngắn một phần dữ liệu cho thông báo – che dãy số dài (có thể là số giấy tờ)."""
    return re.sub(r"\d{6,}", "…", str(v))[:20]


def _add(h: HoSo, code: str, level: str, msg: str, where: str = "") -> None:
    h.issues.append(Issue(code, level, msg, tb=h.tb, row=h.row, where=where))


def _check_person(h: HoSo, p: dict, w: str) -> str:
    """Kiểm một người (chủ / người nộp). Trả về số giấy tờ dùng được ("" nếu lỗi)."""
    pre = f"TB {h.tb} {w}"
    for code, detail in p.get("_notes", []):
        if code == "C03":
            _add(h, "C03", BLOCK, f"{pre}: số giấy tờ bị đổi dạng số mũ – định dạng ô là Văn bản rồi gõ lại", w)
        elif code == "C04":
            _add(h, "C04", FIX, f"{pre}: CCCD 11 chữ số – đã thêm số 0 đầu", w)
    ten = p.get("ho_ten", "")
    if not ten:
        _add(h, "C01", BLOCK, f"{pre}: thiếu họ tên", w)
    elif re.search(r"\d", ten):
        _add(h, "C12", BLOCK, f"{pre}: họ tên có chữ số – có thể ghi lệch cột hoặc thiếu dấu ; ngăn cách", w)
    elif len(ten.split()) < 2:
        _add(h, "C12", BLOCK, f"{pre}: họ tên chỉ có 1 chữ – ghi đủ họ và tên", w)
    khac = p.get("khac") or []
    if khac:
        _add(h, "C11", BLOCK, f"{pre}: có {len(khac)} phần không đọc được (vd \"{_quote(khac[0])}\") – "
                              "ghi đúng mẫu: họ tên; số giấy tờ; năm sinh; Nam/Nữ; loại GT; nc: …; đc: …", w)
    so = p.get("so_giay_to", "")
    if p.get("_numeric_cell") and so and len(so) in (11, 12):  # R19: CCCD lưu dạng số
        _add(h, "C03", BLOCK, f"{pre}: số giấy tờ bị lưu kiểu số – định dạng ô là Văn bản rồi gõ lại", w)
        so = ""
    elif any(c == "C03" for c, _ in p.get("_notes", [])):
        so = ""
    elif not so:
        _add(h, "C02", BLOCK, f"{pre}: thiếu số giấy tờ (9 hoặc 12 chữ số)", w)
    elif not re.fullmatch(r"\d{9}|\d{12}", so):
        _add(h, "C02", BLOCK, f"{pre}: số giấy tờ phải có 9 hoặc 12 chữ số (đang có {len(re.sub(r'\D', '', so))})", w)
        so = ""
    loai = p.get("loai_giay_to", "")
    if so and len(so) == 9 and loai in (P.LOAI_GT_CCCD, P.LOAI_GT_CC):
        _add(h, "C13", BLOCK, f"{pre}: loại giấy tờ là {loai} nhưng số chỉ có 9 chữ số (CCCD phải 12 số)", w)
        so = ""
    ns = p.get("nam_sinh", "")
    if ns and not (re.fullmatch(r"\d{4}", ns) and NAM_MIN <= int(ns) <= NAM_MAX):
        _add(h, "C06", BLOCK, f"{pre}: năm sinh không hợp lệ", w)
    gt = p.get("gioi_tinh", "")
    if len(so) == 12:
        suy = P.cccd_suy_ra(so)
        if suy and not (NAM_MIN <= int(suy[0]) <= NAM_MAX):
            _add(h, "C14", BLOCK, f"{pre}: số CCCD không hợp lệ (chữ số thế kỷ cho năm sinh {suy[0]})", w)
            suy = None
        if suy:
            nam_cccd, gt_cccd = suy
            if ns and ns != nam_cccd:
                _add(h, "C08", BLOCK, f"{pre}: năm sinh {ns} không khớp CCCD (CCCD cho {nam_cccd})", w)
            if gt and gt != gt_cccd:
                _add(h, "C08", BLOCK, f"{pre}: giới tính {gt} không khớp CCCD (CCCD cho {gt_cccd})", w)
            p.setdefault("nam_sinh", nam_cccd)
            p.setdefault("gioi_tinh", gt_cccd)
    elif len(so) == 9 and (not ns or not gt):
        _add(h, "C05", BLOCK, f"{pre}: CMND 9 số không suy được năm sinh/giới tính – ghi rõ", w)
    gt = p.get("gioi_tinh", "")
    if gt and gt not in ("Nam", "Nữ"):
        _add(h, "C07", BLOCK, f"{pre}: giới tính phải là Nam hoặc Nữ", w)
    if not p.get("dia_chi"):
        if h.dia_chi:
            p["dia_chi"] = h.dia_chi
        else:
            _add(h, "C10", BLOCK, f"{pre}: thiếu địa chỉ", w)
    return so


def _check_chu(h: HoSo) -> None:
    seen: dict[str, int] = {}
    for n, p in enumerate(h.chu, start=1):
        w = f"Chủ {n}"
        so = _check_person(h, p, w)
        if so:
            if so in seen:
                _add(h, "C09", BLOCK, f"TB {h.tb}: Chủ {n} trùng số giấy tờ với Chủ {seen[so]}", w)
            else:
                seen[so] = n


def _check_thua(h: HoSo) -> None:
    seen: set[str] = set()
    for n, t in enumerate(h.thua, start=1):
        w = f"Thửa {n}"
        pre = f"TB {h.tb} {w}"
        if not t.get("so_to") or not t.get("so_thua"):
            _add(h, "D01", BLOCK, f"{pre}: thiếu số tờ/số thửa (đọc được: \"{t.get('pair_raw', '')}\")", w)
        elif t["so_to"] == "0" or t["so_thua"] == "0":
            _add(h, "D01", BLOCK, f"{pre}: số tờ / số thửa không được là 0", w)
        khac = t.get("khac") or []
        if khac:
            _add(h, "D08", BLOCK, f"{pre}: có {len(khac)} phần không đọc được (vd \"{_quote(khac[0])}\") – "
                                  "ghi đúng mẫu: tờ.thửa; diện tích; MĐSD; thời hạn; đc: …; ng: …", w)
        v, err = P.norm_area(t.get("dien_tich_raw", ""))
        raw = t.get("dien_tich_raw", "")
        if err == "D03":
            _add(h, "D03", BLOCK, f"{pre}: diện tích \"{raw}\" – không rõ dấu là hàng nghìn hay thập phân – ghi 1225 hoặc 1.2", w)
        elif err:
            _add(h, "D02", BLOCK, f"{pre}: diện tích \"{raw}\" không phải số" if raw else f"{pre}: thiếu diện tích", w)
        elif float(v) <= 0:
            _add(h, "D09", BLOCK, f"{pre}: diện tích phải lớn hơn 0", w)
        else:
            t["dien_tich"] = v
            if raw and raw != v:
                _add(h, "D02", FIX, f"{pre}: diện tích \"{raw}\" → {v}", w)
        th_rieng = t.get("thoi_han", "")
        P.resolve_mdsd(t, h.chung)
        if not t["mdsd"]:
            _add(h, "D04", BLOCK, f"{pre}: thiếu mục đích sử dụng", w)
        elif not MDSD_RE.match(t["mdsd_goc"]):
            _add(h, "D10", BLOCK, f"{pre}: MĐSD \"{t['mdsd_goc'][:20]}\" sai dạng – ghi mã chữ như LUC, BHK, ONT+CLN", w)
        else:
            la = [m for m in t["mdsd_goc"].split("+") if m not in MDSD_BIET]
            if la:
                _add(h, "D11", WARN, f"{pre}: MĐSD {', '.join(la)} không có trong danh mục app biết – kiểm lại", w)
            if t["mdsd_goc"] in P.MDSD_DAT_O:
                _add(h, "D05", FIX, f"{pre}: MĐSD {t['mdsd_goc']} sẽ điền ODT, thời hạn Lâu dài", w)
        th = th_rieng or h.chung.get("thoi_han", "")
        if th and t["thoi_han"] != P.THOI_HAN_DAT_O and not _thoi_han_ok(th):
            _add(h, "D12", BLOCK, f"{pre}: thời hạn \"{th[:25]}\" sai dạng – ghi «Lâu dài», «50 năm» hoặc ngày dd/mm/yyyy", w)
        ng = t.get("nguon_goc", "")
        if ng and (len(ng) < 8 or not re.search(r"[^\W\d_]", ng)):
            _add(h, "D13", BLOCK, f"{pre}: nguồn gốc \"{ng[:25]}\" không đọc được – để trống để app điền mặc định", w)
        key = f"{t.get('so_to')}.{t.get('so_thua')}"
        if t.get("so_to") and t.get("so_thua"):
            if key in seen:
                _add(h, "D06", BLOCK, f"TB {h.tb}: thửa {key} ghi 2 lần", w)
            seen.add(key)


def _thoi_han_ok(th: str) -> bool:
    m = THOI_HAN_RE.match(P.norm(th))
    if not m:
        return False
    if m.group(2):
        return 1 <= int(m.group(2)) <= 99
    if m.group(3):
        try:
            date(int(m.group(5)), int(m.group(4)), int(m.group(3)))
        except ValueError:
            return False
    return True


def _check_tb(h: HoSo) -> None:
    if not re.fullmatch(r"\d{1,7}", h.tb):
        _add(h, "T10", BLOCK, f"TB {h.tb}: số TB phải là số (vd 9101)")
    for code, msg in h.conflicts:
        _add(h, code, BLOCK, f"TB {h.tb}: {msg}")
    if not h.dia_chi:
        _add(h, "T07", BLOCK, f"TB {h.tb}: thiếu địa chỉ tài sản")
    elif len(h.dia_chi) < 5 or not re.search(r"[^\W\d_]", h.dia_chi):
        _add(h, "T11", BLOCK, f"TB {h.tb}: địa chỉ tài sản quá ngắn / không có chữ – ghi đủ thôn, xã")
    if not h.chu:
        _add(h, "T08", BLOCK, f"TB {h.tb}: chưa có chủ sử dụng")
    if not h.thua:
        _add(h, "T08", BLOCK, f"TB {h.tb}: chưa có thửa nào")
    h.so_bien_nhan = P.build_bien_nhan(h.so_bien_nhan_raw, h.thua)
    if not h.so_bien_nhan:
        _add(h, "T03", BLOCK, f"TB {h.tb}: thiếu Số biên nhận")
    elif not P.SBN_RE.match(h.so_bien_nhan):
        _add(h, "T04", BLOCK, f"TB {h.tb}: Số biên nhận sai định dạng (phải là KH 2959.07777.<tờ>.<thửa>…)")
    else:
        if not h.so_bien_nhan_raw:
            _add(h, "T03", FIX, f"TB {h.tb}: Số biên nhận trống – đã ghép từ danh sách thửa")
        want = [f"{t['so_to']}.{t['so_thua']}" for t in h.thua if t.get("so_to") and t.get("so_thua")]  # R16: bỏ thửa chưa tách được tờ/thửa
        if h.thua and want and P.pairs_of_sbn(h.so_bien_nhan) != want:  # R16: bỏ qua khi want rỗng (mọi thửa đều D01)
            _add(h, "T05", BLOCK, f"TB {h.tb}: Số biên nhận không khớp danh sách thửa (số lượng/thứ tự tờ.thửa)")
    # Người nộp: trống → lấy chủ thứ nhất
    if h.nguoi_nop_raw:
        p, notes = P.parse_chu(h.nguoi_nop_raw)
        p["_notes"] = notes
        if not p.get("dia_chi"):
            p["dia_chi"] = h.dia_chi
        h.nguoi_nop = p
        n0 = len(h.issues)
        _check_person(h, p, "Người nộp")
        for i in h.issues[n0:]:          # thiếu họ tên / số giấy tờ đã có T09 bên dưới – tránh báo 2 lần
            if i.code in ("C01", "C02", "C10") and "thiếu" in i.message:
                h.issues.remove(i)
    elif h.chu:
        h.nguoi_nop = dict(h.chu[0])
    for key, label in (("ho_ten", "họ tên"), ("so_giay_to", "số giấy tờ"), ("dia_chi", "địa chỉ")):
        if not h.nguoi_nop.get(key):  # R20: bỏ điều kiện h.chu để T09 cũng bắt khi không có chủ
            _add(h, "T09", BLOCK, f"TB {h.tb}: thiếu {label} người nộp")


def _check_files(h: HoSo) -> None:
    kinds = {f["kind"] for f in h.files}
    for kind, label in (("DDK", "Đơn đăng ký (DDK:)"), ("TBXN", "Thông báo xác nhận (TBXN:)")):
        if kind not in kinds:
            _add(h, "P01", BLOCK, f"TB {h.tb}: thiếu file {label}", "File hồ sơ")
    for kind, label in (("DDK", "DDK"), ("TBXN", "TBXN")):
        n = sum(1 for f in h.files if f["kind"] == kind)
        if n > 1:
            _add(h, "P07", WARN, f"TB {h.tb}: có {n} file {label} – app lấy file đầu, kiểm lại", "File hồ sơ")
    pairs = [f"{t.get('so_to')}.{t.get('so_thua')}" for t in h.thua]
    want = P.pairs_of_sbn(h.so_bien_nhan)
    for f in h.files:
        path = f["path"]
        if len(path) >= 260:
            _add(h, "P03", BLOCK, f"TB {h.tb}: đường dẫn quá dài – chuyển thư mục lên nông hơn", "File hồ sơ")
        elif not os.path.isfile(path) or not path.lower().endswith(".pdf"):
            _add(h, "P02", BLOCK, f"TB {h.tb}: không thấy file PDF {os.path.basename(path) or path}", "File hồ sơ")
        else:
            name = os.path.basename(path)
            got = P.pairs_of_sbn(name)
            if got and want and got != want:
                _add(h, "P05", BLOCK, f"TB {h.tb}: số biên nhận trong tên file {name} khác số biên nhận của TB "
                                      f"({h.so_bien_nhan}) – kẻo gắn nhầm hồ sơ", "File hồ sơ")
            elif pairs and not any(pr in name for pr in pairs) and h.tb not in name:
                _add(h, "P04", WARN, f"TB {h.tb}: tên file {name} không giống bộ thửa của TB, kiểm lại", "File hồ sơ")


def validate(ds: Dataset, stage_c: bool = False) -> Dataset:
    """Chạy toàn bộ kiểm tra lên Dataset (giữ nguyên issue T01/T02 đã có lúc đọc)."""
    for h in ds.hoso:
        h.issues = [i for i in h.issues if i.code in ("T01", "T02", "P06")]  # P06: scan_dir.attach
        _check_chu(h)
        _check_thua(h)
        _check_tb(h)
        if stage_c:
            _check_files(h)
    # Kiểm chéo giữa các TB
    sbn_owner: dict[str, str] = {}
    thua_owner: dict[str, str] = {}
    for h in ds.hoso:
        if h.so_bien_nhan:
            o = sbn_owner.setdefault(h.so_bien_nhan, h.tb)
            if o != h.tb:
                _add(h, "T06", BLOCK, f"TB {h.tb}: Số biên nhận trùng với TB {o}")
        for t in h.thua:
            if t.get("so_to") and t.get("so_thua"):
                key = f"{t['so_to']}.{t['so_thua']}"
                o = thua_owner.setdefault(key, h.tb)
                if o != h.tb:
                    _add(h, "D07", BLOCK, f"TB {h.tb}: thửa {key} đã có ở TB {o} – kẻo nhập 2 lần")
    return ds


def can_run(ds: Dataset, only_valid: bool = True) -> tuple[bool, str]:
    """TB có lỗi dữ liệu luôn bị bỏ qua (không nhập), các TB đủ dữ liệu vẫn chạy.

    Chỉ chặn cả lượt khi lỗi ở cấp FILE (thiếu cột, file hỏng…) hoặc không còn TB nào đủ dữ liệu.
    Tham số only_valid giữ cho tương thích, không còn tác dụng.
    """
    if any(i.level == BLOCK for i in ds.file_issues):
        return False, "File có lỗi cứng cấp file – sửa file rồi Nạp lại"
    if not ds.hoso:
        return False, "File không có TB nào"
    if all(h.blocked for h in ds.hoso):
        return False, f"Cả {len(ds.hoso)} TB đều sai/thiếu dữ liệu – sửa file Excel rồi Nạp lại"
    return True, ""

'''

# ==============================================================================
# MODULE: vbdlis_auto.excel_io (excel_io.py)
# ==============================================================================
_SOURCES['vbdlis_auto.excel_io'] = r'''
"""Đọc .xlsx/.csv (1 TB = 1 dòng) và xuất file kết quả có cột Lỗi riêng."""
from __future__ import annotations

import csv
import os
import re
import shutil
from datetime import datetime

from . import parsing as P
from .models import BLOCK, FIX, WARN, Dataset, HoSo, Issue

# key → regex trên norm(tên cột). Thứ tự quan trọng: "nguoi nop" phải thử trước "chu".
COLUMN_PATTERNS = [
    ("tb", r"^(so )?(tb|tbxn|thong bao)\b"),
    ("so_bien_nhan", r"^(so )?bien nhan|^ma don|^so bn\b"),
    ("nguoi_nop", r"^nguoi nop"),
    ("dia_chi", r"^dia chi"),
    ("chu", r"^(chu|nguoi su dung|nguoi sd)"),
    ("thua", r"^thua"),
    ("mdsd", r"^(mdsd|muc dich)"),
    ("thoi_han", r"^thoi han"),
    ("nguon_goc", r"^nguon goc"),
    ("file", r"^(file|duong dan|thu muc|tep)"),
    ("ghi_chu", r"^ghi chu"),
]
REQUIRED = {"tb": "Số TB", "so_bien_nhan": "Số biên nhận", "dia_chi": "Địa chỉ",
            "chu": "Chủ sử dụng", "thua": "Thửa đất"}
PREFERRED_SHEETS = ("tb", "du lieu", "data", "ho so", "danh sach")
DATE_COLUMNS = re.compile(r"^(ngay sinh|ngay cap|ngay het han)")
RESULT_HEADERS = ["Trạng thái", "Bước", "Lỗi", "Cảnh báo", "Thời điểm", "Luồng", "Ảnh lỗi"]


class Cell:
    """Giá trị ô + cờ 'ô kiểu số' (để bắt C03: CCCD lưu dạng số)."""
    __slots__ = ("text", "numeric")

    def __init__(self, text: str, numeric: bool = False):
        self.text, self.numeric = text, numeric


def _cell_text(v) -> Cell:
    if v is None:
        return Cell("")
    if isinstance(v, bool):
        return Cell(str(v))
    if isinstance(v, float):
        if v == int(v) and abs(v) < 1e15:
            return Cell(str(int(v)), True)
        return Cell(repr(v), True)
    if isinstance(v, int):
        return Cell(str(v), True)
    if isinstance(v, datetime):
        return Cell(v.strftime("%d/%m/%Y"))
    return Cell(str(v).strip())


def _map_columns(header: list[str]) -> dict:
    cols: dict = {}
    for idx, name in enumerate(header, start=1):
        n = P.norm(name)
        if not n:
            continue
        for key, pat in COLUMN_PATTERNS:
            if key not in cols and re.search(pat, n):
                cols[key] = idx
                break
    return cols


def _read_rows(path: str) -> tuple[str, list[list[Cell]]]:
    ext = os.path.splitext(path)[1].lower()
    if ext == ".csv":
        with open(path, encoding="utf-8-sig", newline="") as f:
            return "csv", [[Cell(c.strip()) for c in r] for r in csv.reader(f)]
    import openpyxl
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    try:
        names = wb.sheetnames
        order = sorted(names, key=lambda s: 0 if P.norm(s) in PREFERRED_SHEETS else 1)
        best = None
        for name in order:
            rows = [[_cell_text(v) for v in r] for r in wb[name].iter_rows(values_only=True)]
            if _find_header(rows) is not None:
                return name, rows
            best = best or (name, rows)
        return best or (names[0], [])
    finally:
        wb.close()


def _find_header(rows: list[list[Cell]]) -> int | None:
    for i, r in enumerate(rows[:15]):
        cols = _map_columns([c.text for c in r])
        if "tb" in cols and len(cols) >= 2:
            return i
    return None


def load(path: str) -> Dataset:
    """Đọc file → Dataset (chưa chạy kiểm tra nghiệp vụ; xem validator.validate)."""
    ds = Dataset(path=path)
    ext = os.path.splitext(path)[1].lower()
    try:
        with open(path, "rb") as f:
            magic = f.read(8)
    except PermissionError:
        ds.file_issues.append(Issue("F04", BLOCK, "File đang mở trong Excel – đóng lại rồi nạp", where="File"))
        return ds
    except OSError as e:
        ds.file_issues.append(Issue("F02", BLOCK, f"Không mở được file: {e.strerror}", where="File"))
        return ds
    if magic[:4] == b"\xd0\xcf\x11\xe0" or ext == ".xls":
        ds.file_issues.append(Issue("F01", BLOCK, "File .xls đời cũ – mở bằng Excel rồi Lưu thành Excel Workbook (.xlsx)", where="File"))
        return ds
    try:
        ds.sheet, rows = _read_rows(path)
    except PermissionError:
        ds.file_issues.append(Issue("F04", BLOCK, "File đang mở trong Excel – đóng lại rồi nạp", where="File"))
        return ds
    except Exception as e:  # file hỏng / không phải xlsx
        ds.file_issues.append(Issue("F02", BLOCK, f"Không đọc được file ({type(e).__name__}) – dùng file mẫu", where="File"))
        return ds
    h = _find_header(rows)
    if h is None:
        ds.file_issues.append(Issue("F02", BLOCK, "Không thấy hàng tiêu đề có cột Số TB – dùng file mẫu", where="File"))
        return ds
    ds.header_row = h + 1
    header = [c.text for c in rows[h]]
    ds.columns = _map_columns(header)
    for key, label in REQUIRED.items():
        if key not in ds.columns:
            ds.file_issues.append(Issue("F03", BLOCK, f'Thiếu cột "{label}"', where="File", row=ds.header_row))
    if any(DATE_COLUMNS.match(P.norm(x)) for x in header):
        ds.file_issues.append(Issue("F05", WARN, "File có cột Ngày sinh/Ngày cấp/Ngày hết hạn – app không nhập các trường này, xóa cột đi", where="File"))
    if any(i.code == "F03" for i in ds.file_issues):
        return ds

    def get(r: list[Cell], key: str) -> Cell:
        idx = ds.columns.get(key)
        return r[idx - 1] if idx and idx - 1 < len(r) else Cell("")

    by_tb: dict[str, HoSo] = {}
    cur: HoSo | None = None
    for i in range(h + 1, len(rows)):
        r = rows[i]
        excel_row = i + 1
        if not any(c.text for c in r):
            cur = None  # dòng trống ngắt chuỗi dòng nối tiếp
            continue
        tb = P.clean_tb(get(r, "tb").text)
        if not tb:
            if cur is None:
                ds.file_issues.append(Issue("T01", BLOCK, f"Hàng {excel_row}: thiếu số TB", row=excel_row, where=f"Hàng {excel_row}"))
                continue
            x = cur
        elif tb in by_tb:
            x = by_tb[tb]
            if x is not cur:
                x.issues.append(Issue("T02", BLOCK, f"TB {tb}: số TB bị trùng ở hàng {excel_row}", tb=tb, row=excel_row))
        else:
            x = HoSo(tb=tb, row=excel_row)
            by_tb[tb] = x
            ds.hoso.append(x)
        cur = x
        x.rows.append(excel_row)

        def keep(attr: str, label: str, v: str) -> None:
            """Ô 1-giá-trị-mỗi-TB: dòng nối tiếp để trống hoặc ghi giống dòng đầu; ghi khác → T12 (bỏ TB)."""
            old = getattr(x, attr)
            if not old:
                setattr(x, attr, v)
            elif v and P.norm(v) != P.norm(old):
                x.conflicts.append(("T12", f"hàng {excel_row} ghi {label} khác hàng {x.row} – mỗi TB chỉ 1 giá trị"))

        keep("so_bien_nhan_raw", "Số biên nhận", get(r, "so_bien_nhan").text)
        keep("dia_chi", "Địa chỉ", P.nfc(get(r, "dia_chi").text))
        keep("nguoi_nop_raw", "Người nộp", get(r, "nguoi_nop").text)
        if not x.ghi_chu:
            x.ghi_chu = get(r, "ghi_chu").text
        for key, label in (("mdsd", "MĐSD chung"), ("thoi_han", "Thời hạn chung"), ("nguon_goc", "Nguồn gốc chung")):
            v = P.nfc(get(r, key).text)
            if v and key not in x.chung:
                x.chung[key] = v
            elif v and P.norm(v) != P.norm(x.chung[key]):
                x.conflicts.append(("T12", f"hàng {excel_row} ghi {label} khác hàng {x.row} – ghi riêng vào dòng thửa"))
        chu_cell = get(r, "chu")
        for ln in P.split_lines(chu_cell.text):
            p, notes = P.parse_chu(ln)
            p["_numeric_cell"] = chu_cell.numeric
            p["_notes"] = notes
            x.chu.append(p)
        for ln in P.split_lines(get(r, "thua").text):
            x.thua.append(P.parse_thua(ln))
        for ln in P.split_lines(get(r, "file").text):
            x.files.append(P.parse_file_line(ln))
    return ds


# ---------------------------------------------------------------- xuất kết quả

def result_path(src: str, when: datetime | None = None) -> str:
    when = when or datetime.now()
    base, _ = os.path.splitext(src)
    return f"{base}_ketqua_{when:%Y%m%d_%H%M%S}.xlsx"


def issues_path(src: str, when: datetime | None = None) -> str:
    base, _ = os.path.splitext(src)
    return f"{base}_loi_{(when or datetime.now()):%Y%m%d_%H%M%S}.xlsx"


def export_issues(ds: Dataset, out_path: str | None = None) -> str:
    """Danh sách lỗi / chuẩn hóa / cảnh báo kiểm tra dữ liệu (§5) ra file riêng. Trả về đường dẫn."""
    import openpyxl
    from openpyxl.styles import Alignment, Font, PatternFill

    out_path = out_path or issues_path(ds.path)
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Kiểm tra dữ liệu"
    ws.append(["Mã", "Mức", "Số TB", "Hàng Excel", "Vị trí", "Nội dung"])
    for c in ws[1]:
        c.font = Font(bold=True)

    fills = {BLOCK: "FFC7CE", FIX: "DDEBF7", WARN: "FFEB9C"}
    names = {BLOCK: "Lỗi cứng", FIX: "Chuẩn hóa", WARN: "Cảnh báo"}
    order = {BLOCK: 0, WARN: 1, FIX: 2}
    rows = sorted(ds.all_issues(), key=lambda i: (order.get(i.level, 3), _tb_sort(i.tb), i.code))
    for i in rows:
        ws.append([i.code, names.get(i.level, i.level), i.tb or "", i.row or None, i.where, i.message])
        color = fills.get(i.level)
        if color:
            ws.cell(row=ws.max_row, column=2).fill = PatternFill("solid", fgColor=color)
    for col, w in zip("ABCDEF", (8, 12, 9, 11, 16, 90)):
        ws.column_dimensions[col].width = w
    for r in ws.iter_rows(min_row=2):
        r[5].alignment = Alignment(wrap_text=True, vertical="top")
    ws.freeze_panes = "A2"
    wb.save(out_path)
    return out_path


def _tb_sort(tb) -> tuple:
    t = str(tb or "")
    return (0, int(t), "") if t.isdigit() else (1, 0, t)


def export(ds: Dataset, out_path: str | None = None) -> str:
    """Bản sao file gốc + 7 cột kết quả bên phải + sheet Tổng hợp. Trả về đường dẫn file mới."""
    import openpyxl
    from openpyxl.styles import Alignment, Font, PatternFill

    out_path = out_path or result_path(ds.path)
    if ds.path.lower().endswith((".xlsx", ".xlsm")):
        shutil.copyfile(ds.path, out_path)
        wb = openpyxl.load_workbook(out_path)
        ws = wb[ds.sheet] if ds.sheet in wb.sheetnames else wb.active
    else:  # CSV → tạo workbook mới cùng cột
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "TB"
        with open(ds.path, encoding="utf-8-sig", newline="") as f:
            for r in csv.reader(f):
                ws.append(r)
    hdr = max(ds.header_row, 1)
    first = ws.max_column + 1
    for j, name in enumerate(RESULT_HEADERS):
        c = ws.cell(row=hdr, column=first + j, value=name)
        c.font = Font(bold=True)
    fills = {
        "✓": "C6EFCE", "◐": "FFEB9C", "○": "FFEB9C", "◇": "DDEBF7",
        "✗": "FFC7CE", "⚠": "F8CBAD",
    }
    wrap = Alignment(wrap_text=True, vertical="top")
    for h in ds.hoso:
        status = h.status if h.status != "đang chạy" else "Chưa chạy"
        if h.blocked and h.status in ("Chưa chạy", "Chờ"):
            status = "✗ Dữ liệu"
        vals = [status, h.step, h.errors_text(), h.warnings_text(), h.finished_at, h.worker, h.screenshot]
        for j, v in enumerate(vals):
            c = ws.cell(row=h.row, column=first + j, value=v or None)
            c.alignment = wrap
        color = fills.get(status[:1])
        if color:
            fill = PatternFill("solid", fgColor=color)
            for excel_row in h.rows:  # R21: tô tất cả dòng (kể cả dòng nối tiếp)
                for col in range(1, first + len(RESULT_HEADERS)):
                    ws.cell(row=excel_row, column=col).fill = fill
        if h.screenshot:
            ws.cell(row=h.row, column=first + 6).hyperlink = h.screenshot
    ws.column_dimensions[openpyxl.utils.get_column_letter(first + 2)].width = 60
    ws.column_dimensions[openpyxl.utils.get_column_letter(first + 3)].width = 45
    # Sheet tổng hợp
    if "Tổng hợp" in wb.sheetnames:
        del wb["Tổng hợp"]
    sm = wb.create_sheet("Tổng hợp")
    sm.append(["Trạng thái", "Số TB"])
    counts: dict = {}
    codes: dict = {}
    for h in ds.hoso:
        st = h.status if h.status != "đang chạy" else "Chưa chạy"
        if h.blocked and st in ("Chưa chạy", "Chờ"):
            st = "✗ Dữ liệu"
        counts[st] = counts.get(st, 0) + 1
        for ln in h.errors_text().splitlines():
            code = ln.split(" ", 1)[0]
            codes[code] = codes.get(code, 0) + 1
    for k, v in sorted(counts.items()):
        sm.append([k, v])
    sm.append([])
    sm.append(["Mã lỗi", "Số lần"])
    for k, v in sorted(codes.items()):
        sm.append([k, v])
    for c in ("A", "B"):
        sm.column_dimensions[c].width = 28
    for i in ds.file_issues:
        sm.append([i.code, i.message])
    wb.save(out_path)
    return out_path

'''

# ==============================================================================
# MODULE: vbdlis_auto.state (state.py)
# ==============================================================================
_SOURCES['vbdlis_auto.state'] = r'''
"""Tiến độ bền vững theo từng file Excel (README §8.3): chạy lại không làm lại TB đã xong,
không tự chạy lại TB đã bấm nút ⚠ mà chưa thấy xác nhận (khóa M-).

Chỉ lưu số TB, trạng thái, bước, mã lỗi, mốc thời gian — không lưu họ tên / số giấy tờ.
"""
from __future__ import annotations

import hashlib
import json
import os
import threading
from datetime import datetime

from . import config


def _key(path: str) -> str:
    return hashlib.sha1(os.path.abspath(path).lower().encode("utf-8")).hexdigest()[:16]


class StateStore:
    def __init__(self, src_path: str):
        self.path = os.path.join(config.data_dir(), "state", _key(src_path) + ".json")
        self._lock = threading.Lock()
        self.data: dict = {"src": os.path.basename(src_path), "tb": {}}
        try:
            with open(self.path, encoding="utf-8") as f:
                self.data = json.load(f)
        except (OSError, ValueError):
            pass

    def get(self, tb: str) -> dict:
        with self._lock:
            return dict(self.data["tb"].get(tb, {}))

    def update(self, tb: str, **kw) -> None:
        with self._lock:
            rec = self.data["tb"].setdefault(tb, {"marks": []})
            rec.update(kw)
            self._save()

    def mark(self, tb: str, kind: str, name: str) -> None:
        """kind = 'bam' (vừa bấm nút không hoàn tác) / 'xacnhan' (đã thấy trang xác nhận)."""
        with self._lock:
            rec = self.data["tb"].setdefault(tb, {"marks": []})
            rec.setdefault("marks", []).append(f"{kind}:{name}@{datetime.now():%Y-%m-%d %H:%M:%S}")
            self._save()

    def pending_marks(self, tb: str) -> list[str]:
        """Nút đã bấm mà chưa có xác nhận → TB phải kiểm tra tay."""
        marks = self.get(tb).get("marks", [])
        bam = [m.split("@")[0][4:] for m in marks if m.startswith("bam:")]
        ok = {m.split("@")[0][8:] for m in marks if m.startswith("xacnhan:")}
        return [b for b in bam if b not in ok]

    def resolve_marks(self, tb: str, note: str) -> list[str]:
        """Người dùng đã kiểm tay trên VBDLIS: chuyển mọi mốc sang 'marks_done' (giữ lịch sử, kèm ghi chú)
        để lần bấm sau vẫn phát hiện được nút treo. Trả về tên các nút đang treo vừa gỡ."""
        with self._lock:
            rec = self.data["tb"].setdefault(tb, {"marks": []})
            marks = rec.get("marks", [])
            bam = [m.split("@")[0][4:] for m in marks if m.startswith("bam:")]
            ok = {m.split("@")[0][8:] for m in marks if m.startswith("xacnhan:")}
            pending = [b for b in bam if b not in ok]
            if marks:
                rec.setdefault("marks_done", []).extend(marks)
                rec["marks_done"].append(f"kiemtay:{note}@{datetime.now():%Y-%m-%d %H:%M:%S}")
            rec["marks"] = []
            self._save()
            return pending

    def forget(self) -> None:
        with self._lock:
            self.data["tb"] = {}
            self._save()

    def _save(self) -> None:
        tmp = self.path + ".tmp"
        with open(tmp, "w", encoding="utf-8") as f:
            json.dump(self.data, f, ensure_ascii=False, indent=1)
        os.replace(tmp, self.path)

'''

# ==============================================================================
# MODULE: vbdlis_auto.cdp (cdp.py)
# ==============================================================================
_SOURCES['vbdlis_auto.cdp'] = r'''
"""Nói chuyện thẳng với Chrome qua cổng DevTools (không cần chromedriver).

Dùng cho những việc nhẹ, làm cùng lúc trên 20+ luồng:
- tự đăng nhập (điền tài khoản, mật khẩu, mã Google Authenticator do NGƯỜI DÙNG gõ vào app);
- xếp / ẩn / hiện cửa sổ Chrome;
- bảng tiến độ nhỏ (HUD) ở góc trang VBDLIS + tiền tố tiêu đề tab.

Không lưu mật khẩu / mã OTP xuống đĩa, không ghi vào nhật ký. Gặp captcha thì dừng, để người dùng tự làm.
"""
from __future__ import annotations

import itertools
import json
import time
import urllib.request

from . import config


class CDPError(Exception):
    pass


class CDP:
    """Một kết nối websocket tới một target (tab hoặc trình duyệt)."""

    def __init__(self, ws_url: str, timeout: float = 10):
        import websocket
        self.ws = websocket.create_connection(ws_url, timeout=timeout, suppress_origin=True)
        self._ids = itertools.count(1)

    def call(self, method: str, **params):
        i = next(self._ids)
        self.ws.send(json.dumps({"id": i, "method": method, "params": params}))
        while True:
            msg = json.loads(self.ws.recv())
            if msg.get("id") == i:
                if "error" in msg:
                    raise CDPError(msg["error"].get("message", "lỗi CDP"))
                return msg.get("result", {})

    def eval(self, expr: str):
        r = self.call("Runtime.evaluate", expression=expr, returnByValue=True, awaitPromise=True)
        if r.get("exceptionDetails"):
            d = r["exceptionDetails"]
            raise CDPError((d.get("exception") or {}).get("description") or d.get("text") or "lỗi JS")
        return (r.get("result") or {}).get("value")

    def close(self) -> None:
        try:
            self.ws.close()
        except Exception:
            pass

    def __enter__(self):
        return self

    def __exit__(self, *a):
        self.close()


def _get_json(port: int, path: str, timeout: float = 1.5):
    with urllib.request.urlopen(f"http://127.0.0.1:{port}{path}", timeout=timeout) as r:
        return json.loads(r.read().decode("utf-8"))


def pages(port: int) -> list[dict]:
    try:
        return [t for t in _get_json(port, "/json/list") if t.get("type") == "page"]
    except Exception:
        return []


def main_page(port: int, base_url: str) -> dict | None:
    """Tab VBDLIS của luồng; chưa có thì tab trang thường đầu tiên (có thể là trang đăng nhập SSO)."""
    ps = pages(port)
    for t in ps:
        if t.get("url", "").startswith(base_url):
            return t
    for t in ps:
        if not t.get("url", "").startswith(("devtools://", "chrome-extension://", "chrome://")):
            return t
    return ps[0] if ps else None


def page_conn(n: int, settings, timeout: float = 10) -> tuple[CDP, dict]:
    t = main_page(config.port_of(n), settings.base_url)
    if not t or not t.get("webSocketDebuggerUrl"):
        raise CDPError("Chrome chưa mở hoặc không có tab")
    return CDP(t["webSocketDebuggerUrl"], timeout=timeout), t


def browser_conn(n: int) -> CDP:
    v = _get_json(config.port_of(n), "/json/version")
    return CDP(v["webSocketDebuggerUrl"])


# ---------------------------------------------------------------- cửa sổ
def set_window(n: int, settings, left=None, top=None, width=None, height=None, front: bool = False) -> None:
    """Đổi vị trí / cỡ cửa sổ Chrome của luồng n (left=-32000 → đưa ra ngoài màn hình = ẩn)."""
    t = main_page(config.port_of(n), settings.base_url)
    if not t:
        raise CDPError("Chrome chưa mở")
    with browser_conn(n) as b:
        wid = b.call("Browser.getWindowForTarget", targetId=t["id"])["windowId"]
        b.call("Browser.setWindowBounds", windowId=wid, bounds={"windowState": "normal"})
        bounds = {k: int(v) for k, v in (("left", left), ("top", top), ("width", width), ("height", height))
                  if v is not None}
        if bounds:
            b.call("Browser.setWindowBounds", windowId=wid, bounds=bounds)
    if front and t.get("webSocketDebuggerUrl"):
        with CDP(t["webSocketDebuggerUrl"]) as p:
            p.call("Page.bringToFront")


def hide(n: int, settings) -> None:
    set_window(n, settings, left=-32000, top=-32000)


def show(n: int, settings) -> None:
    k = (n - 1) % 12
    set_window(n, settings, left=40 + 30 * k, top=40 + 30 * k, front=True)


def close_browser(n: int) -> bool:
    """Đóng cửa sổ Chrome của luồng n qua DevTools (giữ nguyên dữ liệu phiên / hồ sơ trên đĩa)."""
    try:
        with browser_conn(n) as b:
            b.call("Browser.close")
        return True
    except Exception:
        return False


MIN_W, MIN_H = 520, 260      # Chrome không cho cửa sổ hẹp hơn ~516 px; thấp quá thì không đọc được


def grid(count: int, area: tuple[int, int, int, int], cols: int = 0,
         min_w: int = MIN_W, min_h: int = MIN_H) -> list[tuple[int, int, int, int]]:
    """Chia vùng (x, y, w, h) thành lưới cho `count` cửa sổ → [(left, top, width, height)].
    Ô gần tỉ lệ 4:3 nhưng không nhỏ hơn min_w × min_h. Nhiều cửa sổ hơn số ô thì xếp thành nhiều lớp,
    mỗi lớp lệch 28 px để vẫn thấy tiêu đề [L3 ► 9101] của cửa sổ phía sau."""
    import math
    x, y, w, h = area
    if count <= 0:
        return []
    if not cols:
        cols = round(math.sqrt(count * (w / max(h, 1)) / (4 / 3))) or 1
    cols = max(1, min(cols, count, max(1, w // min_w)))
    rows = max(1, min(-(-count // cols), max(1, h // min_h)))
    cap = cols * rows
    layers = -(-count // cap)
    off = 28 if layers > 1 else 0
    cw, ch = (w - off * (layers - 1)) // cols, (h - off * (layers - 1)) // rows
    return [(x + (i % cap % cols) * cw + off * (i // cap), y + (i % cap // cols) * ch + off * (i // cap), cw, ch)
            for i in range(count)]


def cascade(count: int, area: tuple[int, int, int, int], step: int = 30) -> list[tuple[int, int, int, int]]:
    """Xếp chồng lệch nhau, mỗi cửa sổ chiếm ~2/3 vùng."""
    x, y, w, h = area
    cw, ch = max(500, w * 2 // 3), max(400, h * 2 // 3)
    k = max(1, min(count, (h - ch) // step + 1, (w - cw) // step + 1))
    return [(x + step * (i % k), y + step * (i % k), cw, ch) for i in range(count)]


# ---------------------------------------------------------------- bảng tiến độ trên trang (HUD)
HUD_JS = r"""
((text, color, tag) => {
  const ID = 'vbdlis-auto-hud';
  let d = document.getElementById(ID);
  const base = document.title.replace(/^\[L\d+[^\]]*\]\s*/, '');
  if (!text) { if (d) d.remove(); document.title = base; return 'off'; }
  if (!d) { d = document.createElement('div'); d.id = ID; (document.body || document.documentElement).appendChild(d); }
  d.style.cssText = 'position:fixed;right:10px;bottom:10px;z-index:2147483647;pointer-events:none;' +
    'max-width:440px;padding:6px 10px;border-radius:6px;font:600 13px/1.4 "Segoe UI",Arial,sans-serif;' +
    'color:#fff;opacity:.93;box-shadow:0 2px 10px rgba(0,0,0,.35);white-space:pre-wrap;background:' + color;
  d.textContent = text;
  document.title = tag + ' ' + base;
  return 'ok';
})(%s, %s, %s)
"""


def hud(n: int, settings, text: str, color: str = "#1565C0", tag: str = "") -> None:
    """Hiện (text != '') hoặc gỡ (text == '') khung tiến độ ở góc dưới phải trang. Không chặn chuột."""
    c, _ = page_conn(n, settings, timeout=3)
    with c:
        c.eval(HUD_JS % (json.dumps(text), json.dumps(color), json.dumps(tag or f"[L{n}]")))


# ---------------------------------------------------------------- phát hiện CAPTCHA (không tự giải)
CAPTCHA_DETECT_JS = r"""
(() => {
  const vis = el => { if (!el) return false; const r = el.getBoundingClientRect(), s = getComputedStyle(el);
    return r.width > 0 && r.height > 0 && s.visibility !== 'hidden' && s.display !== 'none'; };
  const RE = /captcha|recaptcha|hcaptcha|geetest|turnstile|g-recaptcha/i;
  return [...document.querySelectorAll('[id*=captcha i],[class*=captcha i],[data-sitekey],img[src*=captcha i],iframe')]
    .some(el => {
      if (el.closest('#vbdlis-auto-hud') || !vis(el)) return false;
      if (el.tagName !== 'IFRAME') return true;
      return RE.test([el.src, el.title, el.name, el.id, el.className].join(' '));
    });
})()
"""


def has_captcha(n: int, settings, timeout: float = 3) -> bool:
    """True nếu trang hiện tại của luồng n có iframe / phần tử CAPTCHA đang hiện."""
    try:
        c, _ = page_conn(n, settings, timeout=timeout)
        with c:
            return bool(c.eval(CAPTCHA_DETECT_JS))
    except Exception:
        return False


# ---------------------------------------------------------------- tự đăng nhập
# Dò trang theo cách chung (chưa có ảnh cấu trúc trang đăng nhập thật): ô mật khẩu, ô mã OTP,
# ô tích «ghi nhớ / 24h», nút gửi. Gặp captcha → báo người dùng làm tay, KHÔNG tự xử lý.
LOGIN_LIB = r"""
const vis = el => { if (!el) return false; const r = el.getBoundingClientRect(), s = getComputedStyle(el);
  return r.width > 0 && r.height > 0 && s.visibility !== 'hidden' && s.display !== 'none'; };
const attrs = el => [el.name, el.id, el.placeholder, el.getAttribute('aria-label'), el.getAttribute('autocomplete'),
  el.getAttribute('formcontrolname'), el.className].join(' ');
const labelOf = el => { let t = '';
  if (el.id) { const l = document.querySelector('label[for="' + CSS.escape(el.id) + '"]'); if (l) t += l.textContent; }
  const c = el.closest('label'); if (c) t += ' ' + c.textContent;
  if (!t.trim() && el.parentElement) t = el.parentElement.textContent; return t.replace(/\s+/g, ' ').trim(); };
const bodyText = () => { const h = document.getElementById('vbdlis-auto-hud');   // bỏ chữ của khung tiến độ
  const t = document.body ? document.body.innerText : ''; return h ? t.replace(h.innerText, '') : t; };
const inputs = () => [...document.querySelectorAll('input')].filter(vis);
const textish = el => /^(text|email|tel|number|)$/i.test(el.getAttribute('type') || '');
const pw = () => inputs().find(el => (el.type || '').toLowerCase() === 'password');
const OTP_RE = /otp|totp|one-time|2fa|mfa|authen|verif|token|x[aá]c (th|nh)|m[aã] ?(x[aá]c|b[aả]o|code)|\bcode\b|\bm[aã]\b/i;
const otpBoxes = () => { const all = inputs().filter(el => textish(el) && !el.readOnly && !el.disabled);
  const single = all.filter(el => el.maxLength === 1); if (single.length >= 6) return single.slice(0, 8);
  const hit = all.find(el => /one-time-code/i.test(el.getAttribute('autocomplete') || '') || OTP_RE.test(attrs(el)) ||
    OTP_RE.test(labelOf(el)) || ((el.maxLength === 6 || el.maxLength === 8) && all.length <= 2));
  if (hit) return [hit];
  if (all.length === 1 && /authenticator|x[aá]c th[uự]c|m[aã] (x[aá]c|otp)|otp/i.test(bodyText())) return all;
  return []; };
const userBox = () => { const p = pw(); if (!p) return null;
  const all = inputs().filter(el => textish(el) && !el.readOnly && !el.disabled);
  const before = all.filter(el => el.compareDocumentPosition(p) & Node.DOCUMENT_POSITION_FOLLOWING);
  const named = before.find(el => /user|login|account|t[aà]i ?kho[aả]n|email|name/i.test(attrs(el)));
  return named || before[before.length - 1] || null; };
const REM_RE = /24\s*(h|gi[oờ])|ghi nh[oớ]|\bnh[oớ]\b|remember|trust|tin c[aậ]y|kh[oô]ng h[oỏ]i l[aạ]i|don.?t ask/i;
const remember = () => [...document.querySelectorAll('input[type=checkbox]')].find(el => {
  const lb = labelOf(el); return REM_RE.test(lb) && (vis(el) || vis(el.closest('label')) || vis(el.parentElement)); });
const captcha = () => [...document.querySelectorAll('[id*=captcha i],[class*=captcha i],iframe')].some(el =>
  vis(el) && (el.tagName !== 'IFRAME' || /captcha|recaptcha|hcaptcha|geetest|turnstile/i.test(el.src || '')));
const SUBMIT_RE = /đăng nhập|dang nhap|login|log in|sign in|x[aá]c (nh[aậ]n|th[uự]c|minh)|ti[eế]p t[uụ]c|continue|verify|g[uử]i|submit|^ok$/i;
const submitBtn = near => { const f = near && near.closest('form');
  const pool = [...(f || document).querySelectorAll('button,input[type=submit],input[type=button],a.btn,[role=button]')].filter(vis);
  return pool.find(b => (b.type || '').toLowerCase() === 'submit' && SUBMIT_RE.test((b.textContent || b.value || '').trim()))
      || pool.find(b => SUBMIT_RE.test((b.textContent || b.value || '').trim()))
      || pool.find(b => (b.type || '').toLowerCase() === 'submit') || null; };
const errText = () => { const e = [...document.querySelectorAll('.alert-danger,.alert-error,.text-danger,.error,.error-message,' +
  '.invalid-feedback,.validation-summary-errors,.field-validation-error,[role=alert],.toast-error,.ant-message-error,.el-message--error')]
  .filter(el => vis(el) && el.textContent.trim()); return e.length ? e.map(x => x.textContent.trim()).join(' · ').slice(0, 160) : ''; };
const names = () => { const v = new Set();
  for (const el of document.querySelectorAll('header *, nav *, .navbar *, .main-header *, .page-header *, .top-menu *, .user-info *, .dropdown-user *')) {
    if (el.children.length || el.closest('.modal, [role="dialog"], table, .dropdown-menu')) continue;
    if (!vis(el)) continue; const t = (el.textContent || '').trim(); if (/^bgi\.[\w.]+$/i.test(t)) v.add(t.toLowerCase()); }
  return [...v]; };
const state = () => ({url: location.href, ready: document.readyState, captcha: captcha(), pw: !!pw(),
  user: !!userBox(), otp: otpBoxes().length, remember: !!remember(), err: errText(), names: names()});
"""


def _js(body: str) -> str:
    return "(() => {" + LOGIN_LIB + body + "})()"


STATE_JS = _js("return state();")
FOCUS_JS = _js("""const w = %s; let el = null;
if (w === 'user') el = userBox(); else if (w === 'pw') el = pw(); else { const b = otpBoxes(); el = b[%d] || null; }
if (!el) return false; el.focus(); if (el.select) el.select(); return true;""")
BLUR_JS = _js("""const el = document.activeElement; if (el) { el.dispatchEvent(new Event('change', {bubbles: true})); }
return true;""")
REMEMBER_JS = _js("""const c = remember(); if (!c) return 'none'; if (c.checked) return 'had';
const lb = c.closest('label'); (vis(c) ? c : (lb || c)).click(); if (!c.checked) c.click(); return c.checked ? 'ticked' : 'fail';""")
SUBMIT_JS = _js("""const near = %s === 'otp' ? otpBoxes()[0] : pw(); const b = submitBtn(near);
if (b) { b.click(); return 'click'; } return 'none';""")


class LoginPage:
    """Một tab (trang đăng nhập / VBDLIS) của một luồng."""

    def __init__(self, n: int, settings):
        self.n, self.s = n, settings
        self.c, self.t = page_conn(n, settings)

    def close(self):
        self.c.close()

    def state(self) -> dict:
        return self.c.eval(STATE_JS) or {}

    def type_into(self, which: str, text: str, idx: int = 0) -> bool:
        if not self.c.eval(FOCUS_JS % (json.dumps(which), idx)):
            return False
        self.c.call("Input.insertText", text=text)       # như gõ phím: Angular / React đều nhận sự kiện input
        self.c.eval(BLUR_JS)
        return True

    def enter(self) -> None:
        for typ in ("keyDown", "keyUp"):
            self.c.call("Input.dispatchKeyEvent", type=typ, key="Enter", code="Enter",
                        windowsVirtualKeyCode=13, nativeVirtualKeyCode=13, **({"text": "\r"} if typ == "keyDown" else {}))

    def submit(self, which: str) -> str:
        how = self.c.eval(SUBMIT_JS % json.dumps(which))
        if how == "none":
            self.enter()
            how = "enter"
        return how

    def remember(self) -> str:
        return self.c.eval(REMEMBER_JS)

    def goto(self, url: str) -> None:
        self.c.call("Page.navigate", url=url)


def classify(st: dict, base_url: str) -> str:
    """'captcha' | 'pw' | 'otp' | 'in' | 'wait'."""
    if not st:
        return "wait"
    if st.get("captcha"):
        return "captcha"
    if st.get("pw"):
        return "pw"
    if st.get("otp"):
        return "otp"
    if str(st.get("url", "")).startswith(base_url) and st.get("ready") != "loading":
        return "in"
    return "wait"


def _wait_change(p: LoginPage, base_url: str, was: str, timeout: float, old_err: str = "") -> tuple[str, dict]:
    """Chờ trang đổi bước. Lời báo lỗi cũ còn trên trang (từ lần thử trước) thì chưa tính là lỗi mới
    cho tới khi hết 3 giây mà trang vẫn đứng yên."""
    t0, st = time.time(), {}
    while time.time() - t0 < timeout:
        time.sleep(0.4)
        try:
            st = p.state()
        except Exception:          # trang đang chuyển → kết nối tới tab cũ có thể rớt
            try:
                p.close()
                p.c, p.t = page_conn(p.n, p.s)
            except Exception:
                pass
            continue
        k = classify(st, base_url)
        err = st.get("err") or ""
        if k != was or (err and (err != old_err or time.time() - t0 > 3)):
            return k, st
    return classify(st, base_url), st


def login_password(n: int, settings, user: str, password: str, remember: bool = True,
                   timeout: float = 40) -> tuple[str, str]:
    """Bước 1: điền tài khoản + mật khẩu. Trả ('otp'|'in'|'captcha'|'err', mô tả)."""
    base = settings.base_url
    p = LoginPage(n, settings)
    try:
        t0, tried, nav = time.time(), 0, False
        while time.time() - t0 < timeout:
            try:
                st = p.state()
            except Exception:
                time.sleep(0.5)
                p.close()
                p.c, p.t = page_conn(n, settings)
                continue
            k = classify(st, base)
            if k == "captcha":
                return "captcha", "Trang đòi captcha – làm tay trong cửa sổ Chrome luồng này"
            if k == "otp":
                return "otp", "Chờ mã Google Authenticator"
            if k == "in":
                return "in", _who(st)
            if k == "pw":
                if tried >= 2:
                    return "err", "Không đăng nhập được: " + (st.get("err") or "trang vẫn đòi mật khẩu")
                if st.get("user") and user:
                    p.type_into("user", user)
                if not p.type_into("pw", password):
                    return "err", "Không thấy ô mật khẩu"
                if remember:
                    p.remember()
                p.submit("pw")
                tried += 1
                k2, st2 = _wait_change(p, base, "pw", 15, st.get("err") or "")
                if k2 == "pw" and st2.get("err"):
                    return "err", "Sai tài khoản / mật khẩu? Trang báo: " + st2["err"]
                continue
            # chưa ra trang đăng nhập / VBDLIS: chờ, quá 8 s thì mở lại địa chỉ VBDLIS
            if not nav and time.time() - t0 > 8:
                p.goto(base)
                nav = True
            time.sleep(0.5)
        return "err", "Hết giờ chờ trang đăng nhập"
    finally:
        p.close()


def login_otp(n: int, settings, code: str, remember: bool = True, timeout: float = 20) -> tuple[str, str]:
    """Bước 2: điền mã Google Authenticator (dùng chung cho các luồng). Trả ('in'|'otp_bad'|'err'|…, mô tả)."""
    base = settings.base_url
    p = LoginPage(n, settings)
    try:
        st = p.state()
        k = classify(st, base)
        if k != "otp":
            return (k, _who(st)) if k == "in" else ("err", f"Không ở bước nhập mã (đang: {k})")
        boxes = int(st.get("otp") or 1)
        if boxes >= 6:
            for i, ch in enumerate(code[:boxes]):
                p.type_into("otp", ch, i)
        else:
            p.type_into("otp", code)
        rem = p.remember() if remember else "off"
        p.submit("otp")
        k2, st2 = _wait_change(p, base, "otp", timeout, st.get("err") or "")
        if k2 == "in":
            if not str(st2.get("url", "")).startswith(base):
                p.goto(base)
            note = " · đã tích lưu 24h" if rem in ("ticked", "had") else (" · không thấy ô lưu 24h" if remember else "")
            return "in", _who(st2) + note
        if k2 == "otp":
            return "otp_bad", "Mã bị từ chối / hết hạn – nhập mã mới" + (f" ({st2['err']})" if st2.get("err") else "")
        if k2 == "captcha":
            return "captcha", "Trang đòi captcha – làm tay trong cửa sổ Chrome luồng này"
        if k2 == "pw":
            return "err", "Trang quay lại ô mật khẩu – thử đăng nhập lại"
        return "err", "Hết giờ chờ sau khi gửi mã"
    finally:
        p.close()


def check_login(n: int, settings) -> tuple[bool, str]:
    """Giống chrome.Session.check_login nhưng qua CDP (không cần chromedriver)."""
    p = LoginPage(n, settings)
    try:
        st = p.state()
    finally:
        p.close()
    if not str(st.get("url", "")).startswith(settings.base_url):
        return False, "S-DANGXUAT – không ở trang VBDLIS"
    if st.get("pw") or st.get("otp"):
        return False, "S-DANGXUAT – đang hiện ô mật khẩu / mã (chưa đăng nhập)"
    names = st.get("names") or []
    if len(names) != 1:
        return False, "S-DANGXUAT – không thấy đúng 1 tên tài khoản bgi.* ở đầu trang"
    me = names[0]
    acc = (settings.tai_khoan or "").strip().lower()
    if acc and me != acc:
        return False, f"W-TAIKHOAN – đang đăng nhập {me}, khác tài khoản cài đặt {acc}"
    return True, me


def _who(st: dict) -> str:
    ns = st.get("names") or []
    return f"Đã đăng nhập {ns[0]}" if len(ns) == 1 else "Đã vào VBDLIS (chưa đọc được tên tài khoản)"

'''

# ==============================================================================
# MODULE: vbdlis_auto.chrome (chrome.py)
# ==============================================================================
_SOURCES['vbdlis_auto.chrome'] = r'''
"""Mở Chrome cho từng luồng và kiểm phiên đăng nhập.

Nguyên tắc (README §2, §7, §10):
- 1 luồng = 1 thư mục hồ sơ Chrome riêng = 1 phiên đăng nhập = đúng 1 tab VBDLIS.
  Hai tab chung một hồ sơ trên trang thật bị văng → app không bao giờ mở tab thứ hai.
- Chrome thường, KHÔNG có cờ tự động hóa. Đăng nhập: người dùng tự gõ, hoặc app điền hộ qua cổng
  DevTools (cdp.py) bằng tài khoản / mật khẩu / mã Google Authenticator người dùng gõ vào app
  (chỉ giữ trong bộ nhớ). CAPTCHA slider (#vbd-ajax-recaptcha): Session.solve_captcha() nhờ
  sider_captcha_solver kéo; không giải được thì đưa cửa sổ lên để người dùng làm tay.
  App gắn Selenium vào sau (debugger_address).
- Không chép / tiêm cookie giữa các luồng.
"""
from __future__ import annotations

import glob
import json
import os
import re
import shutil
import subprocess
import time
import urllib.request

from . import config
# --- AI giải CAPTCHA slider (#vbd-ajax-recaptcha). os / time đã import phía trên. ---
import tempfile
try:
    from selenium.webdriver.common.action_chains import ActionChains
    from selenium.webdriver.common.by import By
    from selenium.webdriver.support.ui import WebDriverWait
    from selenium.webdriver.support import expected_conditions as EC
except ImportError:          # thiếu selenium thì Session.attach cũng không chạy; không chặn cả app lúc import
    ActionChains = By = WebDriverWait = EC = None  # type: ignore
try:
    from sider_captcha_solver import solve as sider_solve
except ImportError:
    sider_solve = None       # type: ignore
try:                         # bản PyPI 1.0.3 không có hàm solve, chỉ có CaptchaPredictor
    from sider_captcha_solver import CaptchaPredictor as _SiderPredictor
except ImportError:
    _SiderPredictor = None   # type: ignore
_sider_predictor = None


def _sider_distance(path: str) -> float:
    """Khoảng cách kéo (px). Nhận cả API mới solve()['distance'] và API 1.0.3 gap_x - slider_x."""
    global _sider_predictor
    result = None
    if sider_solve is not None:
        try:
            result = sider_solve(path, detailed=True)
        except TypeError:
            result = sider_solve(path)
    elif _SiderPredictor is not None:
        if _sider_predictor is None:
            _sider_predictor = _SiderPredictor(model_path="best", device="auto")
        result = _sider_predictor.predict(path)
    else:
        raise RuntimeError("chua cai sider-captcha-solver")
    if isinstance(result, (int, float)):
        return float(result)
    if not isinstance(result, dict):
        raise RuntimeError(f"AI tra {type(result).__name__}")
    if result.get("distance") is not None:
        return float(result["distance"])
    if result.get("sliding_distance") is not None:
        return float(result["sliding_distance"])
    gx, sx = result.get("gap_x"), result.get("slider_x")
    if gx is not None and sx is not None:
        return float(gx) - float(sx)
    raise RuntimeError("AI khong tra khoang cach")
# ------------------------------------------------------------------------------------

LOGIN_JS = r"""
const sel = 'header *, nav *, .navbar *, .main-header *, .page-header *, .top-menu *, .user-info *, .dropdown-user *';
const vals = new Set();
for (const el of document.querySelectorAll(sel)) {
  if (el.children.length || el.closest('.modal, [role="dialog"], table, .dropdown-menu')) continue;
  const r = el.getBoundingClientRect();
  if (!r.width || !r.height) continue;
  const t = (el.textContent || '').trim();
  if (/^bgi\.[\w.]+$/i.test(t)) vals.add(t.toLowerCase());
}
return {url: location.href, pw: !!document.querySelector('input[type=password]'), names: [...vals]};
"""


# ---------------------------------------------------------------- Chế độ nhẹ (tăng tốc tải trang)
# Chặn tải ảnh / font / đo lượt truy cập và ẨN (không xóa) các khối nặng bằng CSS.
# Không bao giờ xóa phần tử: VBDLIS là ứng dụng một trang, xóa phần tử có thể làm hỏng nút Lưu.
NHE_STYLE_ID = "vbdlis-auto-nhe"
NHE_IMG_FLAG = "--blink-settings=imagesEnabled=false"


def _nhe_unsafe(p: str) -> bool:
    """Mẫu chặn nguy hiểm: chặn JS / CSS / API / mọi thứ → form VBDLIS hỏng."""
    q = p.strip().lower()
    core = q.strip("*")
    if not core or core in (".", "/", "http:", "https:", "http://", "https://"):
        return True
    if "/api" in q or "api/" in q:
        return True
    for ext in (".js", ".mjs", ".css", ".json", ".html", ".htm", ".aspx", ".ashx", ".asmx"):
        if core.endswith(ext) or (ext + "?") in core:
            return True
    return False


def nhe_patterns(raw: str) -> tuple[list[str], list[str]]:
    """Tách chuỗi mẫu chặn → (dùng được, bị loại vì nguy hiểm)."""
    ok, bad = [], []
    for p in re.split(r"[\s,;]+", raw or ""):
        if not p:
            continue
        (bad if _nhe_unsafe(p) else ok).append(p)
    return list(dict.fromkeys(ok)), list(dict.fromkeys(bad))


def nhe_selectors(raw: str) -> list[str]:
    """Tách bộ chọn CSS (cách nhau bởi dấu phẩy hoặc xuống dòng); bỏ bộ chọn ẩn cả trang."""
    out = []
    for sel in re.split(r"[,\n]+", raw or ""):
        sel = sel.strip()
        if not sel or re.fullmatch(r"(html|body|\*|:root|#app|app-root|form|main)", sel, re.I) or "{" in sel or "}" in sel:
            continue
        out.append(sel)
    return list(dict.fromkeys(out))


def nhe_script(selectors: list[str]) -> str:
    """JS chèn thẻ <style> ẩn các khối – chạy được cả trước khi trang dựng xong."""
    css = ",".join(selectors) + "{display:none !important}" if selectors else ""
    return ("(function(){var id=%s,css=%s;if(!css)return;"
            "function put(){if(document.getElementById(id))return;"
            "var st=document.createElement('style');st.id=id;st.textContent=css;"
            "(document.head||document.documentElement).appendChild(st);}"
            "if(document.documentElement)put();else document.addEventListener('DOMContentLoaded',put);})();"
            ) % (json.dumps(NHE_STYLE_ID), json.dumps(css))


def apply_nhe(driver, settings: config.Settings) -> str:
    """Bật chế độ nhẹ cho tab Selenium đang gắn. Trả về tóm tắt để ghi nhật ký."""
    pats, bad = nhe_patterns(settings.nhe_chan)
    sels = nhe_selectors(settings.nhe_an)
    driver.execute_cdp_cmd("Network.enable", {})
    driver.execute_cdp_cmd("Network.setBlockedURLs", {"urls": pats})
    if sels:
        js = nhe_script(sels)
        driver.execute_cdp_cmd("Page.addScriptToEvaluateOnNewDocument", {"source": js})
        driver.execute_script(js)                       # trang đang mở cũng ẩn luôn
    msg = f"Chế độ nhẹ: chặn {len(pats)} mẫu, ẩn {len(sels)} khối"
    if bad:
        msg += f" · bỏ {len(bad)} mẫu nguy hiểm ({' '.join(bad)[:60]})"
    return msg


def remove_nhe(driver) -> None:
    """Tắt chặn tải và gỡ thẻ ẩn khối trên trang đang mở (lần tải trang sau sẽ bình thường khi gắn lại)."""
    driver.execute_cdp_cmd("Network.setBlockedURLs", {"urls": []})
    driver.execute_script("var e=document.getElementById(arguments[0]);if(e)e.remove();", NHE_STYLE_ID)


def find_chrome_exe(configured: str = "") -> str:
    if configured and os.path.isfile(configured):
        return configured
    try:
        import winreg
        for hive in (winreg.HKEY_CURRENT_USER, winreg.HKEY_LOCAL_MACHINE):
            try:
                with winreg.OpenKey(hive, r"SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\chrome.exe") as k:
                    p = winreg.QueryValue(k, None)
                    if p and os.path.isfile(p):
                        return p
            except OSError:
                pass
    except ImportError:
        pass
    for base in (os.environ.get("PROGRAMFILES"), os.environ.get("PROGRAMFILES(X86)"), os.environ.get("LOCALAPPDATA")):
        if base:
            p = os.path.join(base, "Google", "Chrome", "Application", "chrome.exe")
            if os.path.isfile(p):
                return p
    return shutil.which("chrome") or shutil.which("chrome.exe") or ""


def devtools_tabs(port: int, timeout: float = 1.0) -> list[dict] | None:
    """Danh sách tab qua cổng DevTools (không cần chromedriver). None = Chrome không chạy ở cổng này."""
    try:
        with urllib.request.urlopen(f"http://127.0.0.1:{port}/json/list", timeout=timeout) as r:
            return [t for t in json.load(r) if t.get("type") == "page"]
    except (OSError, ValueError):
        return None


def _clear_stale_locks(profile: str) -> None:
    for name in ("SingletonLock", "SingletonCookie", "SingletonSocket"):
        for p in glob.glob(os.path.join(profile, name)):
            try:
                os.remove(p)
            except OSError:
                pass


def _profile_in_use(profile: str) -> bool:
    """True nếu Chrome đang giữ hồ sơ này mở (Windows: giữ 'lockfile' với quyền exclusive).

    Trên Windows, Chrome tạo file 'lockfile' trong thư mục hồ sơ và giữ mở với
    quyền truy cập độc quyền (exclusive) trong suốt thời gian chạy.  Nếu ta
    không thể mở file đó để ghi thì nghĩa là Chrome đang giữ nó.
    """
    lock = os.path.join(profile, "lockfile")
    if not os.path.exists(lock):
        return False
    try:
        # Thử mở để ghi – nếu Chrome đang giữ exclusive lock thì sẽ bị PermissionError
        with open(lock, "r+b"):
            pass
        return False
    except OSError:
        return True


def _no_password_prompt(profile: str) -> None:
    """Tắt trình quản lý mật khẩu của Chrome trong hồ sơ luồng: không hiện bong bóng «Lưu mật khẩu?»
    và không lưu mật khẩu VBDLIS vào hồ sơ. Gọi khi hồ sơ chưa mở (Chrome ghi đè Preferences lúc chạy)."""
    path = os.path.join(profile, "Default", "Preferences")
    try:
        os.makedirs(os.path.dirname(path), exist_ok=True)
        data = {}
        if os.path.exists(path):
            with open(path, encoding="utf-8") as f:
                data = json.load(f)
            if not isinstance(data, dict):
                return
        data["credentials_enable_service"] = False
        prof = data.get("profile")
        if not isinstance(prof, dict):
            prof = data["profile"] = {}
        prof["password_manager_enabled"] = False
        with open(path, "w", encoding="utf-8") as f:
            json.dump(data, f)
    except (OSError, ValueError):
        pass


# Số lần và khoảng cách poll sau khi Popen (5 s tổng)
_POLL_ATTEMPTS = 10
_POLL_SLEEP = 0.5


def launch(n: int, settings: config.Settings) -> tuple[bool, str]:
    """Mở Chrome thường (hiện) cho luồng n ở trang VBDLIS. Đã chạy sẵn thì không mở thêm."""
    port = config.port_of(n)

    # Nếu cổng đã phản hồi → Chrome luồng này đang chạy đúng cách, dùng lại
    if devtools_tabs(port) is not None:
        return True, f"Chrome luồng {n} đang chạy (cổng {port})"

    exe = find_chrome_exe(settings.chrome_path)
    if not exe:
        return False, "Không tìm thấy chrome.exe – điền đường dẫn ở tab Cài đặt"
    prof = config.profile_dir(n, settings)
    os.makedirs(prof, exist_ok=True)

    # R10: Phát hiện Chrome đang dùng hồ sơ này nhưng KHÔNG có cổng gỡ lỗi.
    # Nếu ta spawn Chrome mới, singleton IPC sẽ chuyển lệnh cho Chrome cũ và
    # mở thêm tab VBDLIS trong cửa sổ hiện có → vi phạm quy tắc 1 tab.
    if _profile_in_use(prof):
        return False, (
            f"Chrome đang dùng hồ sơ luồng {n} nhưng chưa bật cổng gỡ lỗi "
            f"– hãy đóng cửa sổ Chrome đó rồi bấm Mở Chrome lại"
        )

    _clear_stale_locks(prof)
    _no_password_prompt(prof)
    args = [exe, f"--user-data-dir={prof}", f"--remote-debugging-port={port}",
            "--remote-allow-origins=http://127.0.0.1", "--no-first-run", "--no-default-browser-check",
            "--new-window", settings.base_url]
    if getattr(settings, "che_do_nhe", False):
        args.insert(-1, NHE_IMG_FLAG)                  # không tải ảnh ngay cả lúc đăng nhập tay
    flags = getattr(subprocess, "CREATE_NEW_PROCESS_GROUP", 0) | getattr(subprocess, "DETACHED_PROCESS", 0)
    subprocess.Popen(args, close_fds=True, creationflags=flags,
                     stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)

    # R12: Poll để xác nhận cổng thực sự mở (phát hiện trường hợp singleton IPC
    # nhận lệnh và process mới thoát ngay mà không bao giờ bind cổng gỡ lỗi).
    for _ in range(_POLL_ATTEMPTS):
        time.sleep(_POLL_SLEEP)
        if devtools_tabs(port) is not None:
            return True, f"Đã mở Chrome luồng {n} – đăng nhập (mật khẩu + mã Google Authenticator) rồi bấm Kiểm tra"

    return False, (
        f"Chrome mở nhưng cổng {port} không phản hồi – "
        f"có thể Chrome đang chạy sẵn ở chế độ bình thường; đóng Chrome và thử lại"
    )


def quick_status(n: int, settings: config.Settings) -> tuple[str, str]:
    """Trạng thái nhanh từ cổng DevTools: ('off'|'login'|'tabs'|'vbdlis'|'other', mô tả)."""
    tabs = devtools_tabs(config.port_of(n))
    if tabs is None:
        return "off", "Chrome chưa mở"
    vb = [t for t in tabs if t.get("url", "").startswith(settings.base_url)]
    if len(vb) > 1:
        return "tabs", f"Có {len(vb)} tab VBDLIS trong cùng hồ sơ – đóng bớt, chỉ để 1 tab (2 tab sẽ văng)"
    if not vb:
        return "other", "Chưa ở trang VBDLIS (có thể đang ở trang đăng nhập)"
    if re.search(r"/(login|dang-nhap|account/login)", vb[0].get("url", ""), re.I):
        return "login", "Đang ở trang đăng nhập"
    return "vbdlis", "Đang ở VBDLIS – bấm Kiểm tra để xác nhận đã đăng nhập"


def profile_status(n: int, settings: config.Settings | None = None) -> tuple[str, bool]:
    """(đường dẫn thư mục hồ sơ Chrome của luồng n, True nếu đã có dữ liệu phiên)."""
    prof = config.profile_dir(n, settings)
    has_data = os.path.isdir(os.path.join(prof, "Default"))
    return prof, has_data


def close(n: int, timeout: float = 3.0) -> tuple[bool, str]:
    """Đóng Chrome của luồng n qua DevTools (giữ nguyên dữ liệu hồ sơ/phiên)."""
    from . import cdp
    port = config.port_of(n)
    if devtools_tabs(port) is None:
        return True, f"Chrome luồng {n} đã đóng sẵn"
    if not cdp.close_browser(n):
        return False, f"Không gửi được lệnh đóng tới Chrome luồng {n} (cổng {port})"
    deadline = time.time() + max(0.2, timeout)
    while time.time() < deadline:
        time.sleep(0.2)
        if devtools_tabs(port) is None:
            return True, f"Đã đóng Chrome luồng {n}"
    return False, f"Chrome luồng {n} chưa đóng hẳn sau {timeout:.0f}s"


def reset_profile(n: int, settings: config.Settings) -> tuple[bool, str]:
    """Xóa sạch dữ liệu phiên Chrome của luồng n (chỉ khi Chrome luồng đó đã đóng)."""
    port = config.port_of(n)
    prof = config.profile_dir(n, settings)
    if devtools_tabs(port) is not None or _profile_in_use(prof):
        return False, f"Chrome luồng {n} đang mở – hãy đóng cửa sổ Chrome luồng {n} trước khi xóa phiên"
    if not os.path.isdir(prof):
        return True, f"Hồ sơ Chrome luồng {n} chưa có dữ liệu"
    try:
        shutil.rmtree(prof)
    except OSError as e:
        return False, f"Không xóa được hồ sơ luồng {n}: {e}"
    return True, f"Đã xóa dữ liệu phiên Chrome luồng {n} ({prof})"


class Session:
    """Selenium gắn vào Chrome của một luồng. Cần chromedriver (Selenium Manager tự tải nếu chưa có)."""

    def __init__(self, n: int, settings: config.Settings):
        self.n, self.settings, self.driver = n, settings, None
        self.nhe_msg = ""

    def attach(self):
        from selenium import webdriver
        from selenium.webdriver.chrome.options import Options
        from selenium.webdriver.chrome.service import Service
        opts = Options()
        opts.debugger_address = f"127.0.0.1:{config.port_of(self.n)}"
        nhe = getattr(self.settings, "che_do_nhe", False)
        if nhe:
            opts.page_load_strategy = "eager"           # chỉ chờ khung trang, không chờ ảnh / bản đồ tải hết
        svc = Service(self.settings.chromedriver_path) if self.settings.chromedriver_path else Service()
        self.driver = webdriver.Chrome(options=opts, service=svc)
        self._pick_vbdlis_tab()
        self.nhe_msg = ""
        if nhe:
            try:
                self.nhe_msg = apply_nhe(self.driver, self.settings)
            except Exception as e:                      # chế độ nhẹ hỏng thì vẫn chạy bình thường
                self.nhe_msg = f"Chế độ nhẹ không bật được ({type(e).__name__}) – chạy bình thường"
        return self.driver

    def _pick_vbdlis_tab(self) -> None:
        d = self.driver
        for h in d.window_handles:
            d.switch_to.window(h)
            if d.current_url.startswith(self.settings.base_url):
                return

    def check_login(self) -> tuple[bool, str]:
        if self.driver is None:
            self.attach()
        info = self.driver.execute_script(LOGIN_JS)
        if not str(info.get("url", "")).startswith(self.settings.base_url):
            return False, "S-DANGXUAT – không ở trang VBDLIS"
        if info.get("pw"):
            return False, "S-DANGXUAT – đang hiện ô mật khẩu (chưa đăng nhập)"
        names = info.get("names") or []
        if len(names) != 1:
            return False, "S-DANGXUAT – không thấy đúng 1 tên tài khoản bgi.* ở đầu trang"
        me = names[0]
        acc = (self.settings.tai_khoan or "").strip().lower()
        if acc and me != acc:
            return False, f"W-TAIKHOAN – đang đăng nhập {me}, khác tài khoản cài đặt {acc}"
        return True, me

    def hide(self) -> None:
        if self.driver:
            self.driver.set_window_position(-32000, -32000)

    def show(self) -> None:
        if self.driver:
            k = (self.n - 1) % 12                      # 20+ luồng: xếp bậc thang, quay vòng 12 nấc cho khỏi tràn màn hình
            self.driver.set_window_position(40 + 30 * k, 40 + 30 * k)

    def bring_to_front(self) -> None:
        """Đưa cửa sổ Chrome của luồng lên trước (ưu tiên cdp.show(), dự phòng Selenium show)."""
        from . import cdp
        try:
            cdp.show(self.n, self.settings)
        except Exception:
            self.show()

    def has_captcha(self) -> bool:
        """True nếu trang hiện tại có iframe hoặc phần tử CAPTCHA đang hiện (dùng để dừng chờ người dùng giải)."""
        from . import cdp
        if self.driver is not None:
            try:
                return bool(self.driver.execute_script("return " + cdp.CAPTCHA_DETECT_JS))
            except Exception:
                pass
        return cdp.has_captcha(self.n, self.settings)

    def _say(self, msg: str) -> None:
        try:
            print(f"[Luong {self.n}] {msg}", flush=True)
        except (UnicodeEncodeError, OSError, AttributeError, ValueError):
            pass

    @staticmethod
    def _png_size(data: bytes) -> tuple[int, int]:
        import struct
        if len(data) >= 24 and data[:8] == b"\x89PNG\r\n\x1a\n":
            return struct.unpack(">II", data[16:24])
        return 0, 0

    def _captcha_gone(self) -> bool:
        """Khung #vbd-ajax-recaptcha đã mất hoặc không còn hiện."""
        if self.driver is None:
            return False
        try:
            els = self.driver.find_elements(By.ID, "vbd-ajax-recaptcha")
        except Exception:
            return not self.has_captcha()
        if not els:
            return True
        try:
            if not els[0].is_displayed():
                return True
        except Exception:
            pass
        return not self.has_captcha()

    def _drag_slider(self, slider_el, distance: float) -> None:
        """Kéo 80% quãng đường rồi 20% còn lại, một chuỗi ActionChains (perform tách rời hay bị reset chuột)."""
        total = int(round(distance))
        fast = int(round(total * 0.8))
        slow = total - fast
        action = ActionChains(self.driver)
        action.click_and_hold(slider_el).pause(0.12)
        steps = 6
        prev = 0
        for i in range(1, steps + 1):
            cur = int(round(fast * i / steps))
            action.move_by_offset(cur - prev, 0).pause(0.02)
            prev = cur
        action.pause(0.15)
        action.move_by_offset(slow, 0).pause(0.1)
        action.release()
        action.perform()

    def solve_captcha(self) -> bool:
        """Đợi CAPTCHA slider → chụp ảnh nền → AI tính khoảng cách → kéo chuột → kiểm tra.

        CSS lấy từ F12: nền là canvas đầu trong #vbd-ajax-recaptcha, nút kéo là .sliderbg.
        Thiếu gói sider_captcha_solver / kéo lệch / giao diện đổi → False (engine đưa cửa sổ lên, giải tay).
        """
        if ActionChains is None or By is None or WebDriverWait is None or EC is None:
            self._say("Khong giai CAPTCHA: thieu selenium")
            return False
        if sider_solve is None and _SiderPredictor is None:
            self._say("Khong giai CAPTCHA: chua cai sider_captcha_solver (pip install sider-captcha-solver)")
            return False
        if self.driver is None:
            self.attach()

        css_bg = "#vbd-ajax-recaptcha canvas:first-child"
        css_slider = "#vbd-ajax-recaptcha .sliderbg, .sliderbg"
        self._say("Dang cho CAPTCHA xuat hien...")
        try:
            WebDriverWait(self.driver, 10).until(
                EC.presence_of_element_located((By.CSS_SELECTOR, css_bg))
            )
        except Exception as e:
            self._say(f"Khong thay CAPTCHA slider: {type(e).__name__}")
            return False

        for attempt in (1, 2):
            tmp_path = ""
            try:
                self._say(f"Da thay CAPTCHA. AI xu ly lan {attempt}.")
                bg_el = self.driver.find_element(By.CSS_SELECTOR, css_bg)
                bg_png = bg_el.screenshot_as_png
                with tempfile.NamedTemporaryFile(delete=False, suffix=".png") as tmp:
                    tmp.write(bg_png)
                    tmp_path = tmp.name
                self._say("AI dang tinh khoang cach...")
                distance = _sider_distance(tmp_path)
                iw, _ih = self._png_size(bg_png)
                css_w = 0
                try:
                    css_w = float(bg_el.size.get("width") or 0)
                except Exception:
                    css_w = 0
                if iw and css_w and abs(iw - css_w) > 2:
                    distance = distance * (css_w / iw)
                if not (5 < distance <= 500):
                    self._say(f"Khoang cach khong dung duoc: {distance!r}")
                    return False
                self._say(f"Khoang cach can keo: {distance:.1f}px")
                slider_el = self.driver.find_element(By.CSS_SELECTOR, css_slider)
                self._say("Dang keo chuot...")
                self._drag_slider(slider_el, distance)
                time.sleep(2)
                if self._captcha_gone():
                    self._say("Giai CAPTCHA thanh cong")
                    return True
                self._say("Keo lech hoac bi chan.")
            except Exception as e:
                self._say(f"Loi giai CAPTCHA: {type(e).__name__}: {e}")
                return False
            finally:
                if tmp_path and os.path.exists(tmp_path):
                    try:
                        os.remove(tmp_path)
                    except OSError:
                        pass
            time.sleep(1.0)
        return False

    def screenshot(self, path: str) -> bool:
        try:
            return bool(self.driver and self.driver.save_screenshot(path))
        except Exception:
            return False

    def detach(self) -> None:
        """Bỏ gắn Selenium nhưng KHÔNG tắt Chrome (giữ phiên đăng nhập)."""
        d, self.driver = self.driver, None
        if d is not None:
            try:
                d.service.stop()
            except Exception:
                pass

'''

# ==============================================================================
# MODULE: vbdlis_auto.engine (engine.py)
# ==============================================================================
_SOURCES['vbdlis_auto.engine'] = r'''
"""Bộ chạy nhiều luồng: hàng đợi TB dùng chung, mỗi luồng = 1 Chrome / 1 phiên / 1 tab.

Luồng làm việc KHÔNG chạm vào widget tkinter: mọi thay đổi gửi qua `events` (queue.Queue),
giao diện đọc hàng đợi bằng after() trên luồng chính.

Sự kiện: ("tb", tb, snapshot) · ("worker", n, {...}) · ("log", mức, chữ) · ("done", None, tổng kết)
"""
from __future__ import annotations

import queue
import random
import threading
import time
from datetime import datetime

from . import catalog
from .models import (ST_CHAYTHU, ST_CHO, ST_CHUA, ST_CHUYENLD, ST_DANG, ST_KIEMTAY, ST_LOI,
                     ST_TIEPNHAN, ST_XONG, WARN, Dataset, HoSo, Issue)

STAGE_STATUS = {"A": ST_TIEPNHAN, "B": ST_CHUYENLD, "C": ST_XONG}
STAGE_NAME = {"A": "Tiếp nhận", "B": "Nhập đơn", "C": "Trả hồ sơ"}
DONE_LEVEL = {ST_TIEPNHAN: 1, ST_CHUYENLD: 2, ST_XONG: 3}
STAGE_LEVEL = {"A": 1, "B": 2, "C": 3}
REQUEUE_CODES = {"S-DANGXUAT", "K-CRASH"}


class StepError(Exception):
    def __init__(self, code: str, detail: str = ""):
        super().__init__(f"{code} {detail}".strip())
        self.code, self.detail = code, detail


def plan_steps(h: HoSo, stage: str) -> list[tuple[str, str | None]]:
    """Các bước của 1 giai đoạn. Phần tử 2 = mã khóa M- nếu là nút ⚠ không hoàn tác được."""
    thua = [f"{t.get('so_to')}.{t.get('so_thua')}" for t in h.thua]
    if stage == "A":
        return ([("Mở Tiếp nhận hồ sơ", None), ("Điền Phường/Xã, Quy trình", None),
                 ("Điền Số biên nhận", None), ("Điền người nộp", None)]
                + [(f"Thêm thửa {p}", None) for p in thua]
                + [("⚠ Lưu hồ sơ", "M-LUUHOSO"), ("⚠ Thực thi → Nhập đơn", "M-THUCTHI")])
    if stage == "B":
        return ([("Mở Nhập đơn đăng ký", None), ("Kiểm Mã đơn", None)]
                + [(f"Chủ {i}", None) for i in range(1, len(h.chu) + 1)]
                + [(f"Thửa {p}", None) for p in thua]
                + [("Đối chiếu", None), ("⚠ Lưu đơn", "M-LUUHOSO"), ("⚠ Thực thi → Lãnh đạo", "M-THUCTHI")])
    if stage == "C":
        return [("Tìm hồ sơ thụ lý", None), ("Lưu kho hồ sơ quét", None),
                ("⚠ Kết ISO", "M-KETISO"), ("⚠ Trả hồ sơ", "M-TRAHOSO")]
    return []


def ordered_scan_files(h: HoSo) -> list[dict]:
    """Danh sách file ký số của TB theo thứ tự đẩy: DDK trước, TBXN sau (mỗi loại lấy file đầu)."""
    out, picked = [], set()
    for kind in ("DDK", "TBXN"):
        for f in h.files:
            if f.get("kind") == kind and kind not in picked:
                out.append(f)
                picked.add(kind)
                break
    for f in h.files:
        if f.get("kind") not in ("DDK", "TBXN"):
            out.append(f)
    return out


# ------------------------------------------------------------------ runners

class DemoRunner:
    """Mô phỏng: không mở trang nào, chỉ ngủ và tung lỗi giả theo bảng lỗi thật."""
    FAULTS = [  # (mã, giai đoạn, tiền tố tên bước)
        ("W-THUA-TONTAI", "A", "Thêm thửa"),
        ("K-TIMEOUT", "A", "Điền người nộp"),
        ("W-TOAST-LOI", "A", "Điền Số biên nhận"),
        ("M-LUUHOSO", "A", "⚠ Lưu hồ sơ"),
        ("W-GTTT-TONTAI", "B", "Chủ"),
        ("W-DOICHIEU", "B", "Đối chiếu"),
        ("W-MADON", "B", "Kiểm Mã đơn"),
        ("W-KYSO", "C", "Lưu kho"),
    ]

    def __init__(self, n: int, settings, run_seed: int = 0):
        self.n, self.s, self.seed = n, settings, run_seed
        self.fault = None

    def open(self) -> str:
        time.sleep(0.2 * self.s.demo_toc_do)
        return "bgi.demo_vy"

    def begin_tb(self, h: HoSo) -> None:
        r = random.Random(f"{self.seed}:{h.tb}")
        self.fault = None
        if r.random() * 100 < self.s.demo_loi_pct:
            cands = [f for f in self.FAULTS if f[1] in self.s.stages]
            if cands:
                self.fault = r.choice(cands)

    def has_captcha(self) -> bool:
        return False

    def try_solve_captcha(self) -> bool:
        return False

    def show_for_captcha(self) -> None:
        pass

    def do(self, h: HoSo, stage: str, step: str, attempt: int) -> None:
        time.sleep(random.uniform(0.15, 0.5) * self.s.demo_toc_do)
        f = self.fault
        if f and f[1] == stage and step.startswith(f[2]):
            if f[0] == "K-TIMEOUT" and attempt > 0:
                return  # lần thử lại thành công
            if f[0] not in ("K-TIMEOUT",):
                self.fault = None if catalog.action_of(f[0]) in ("warn", "skip_thua") else f
            raise StepError(f[0], f"(mô phỏng) {step}")

    def screenshot(self, path: str) -> str:
        return ""

    def close(self) -> None:
        pass


class RealRunner:
    """Gắn vào Chrome đã đăng nhập của luồng. Các bước VBDLIS chưa port → K-CHUAPORT."""

    def __init__(self, n: int, settings, run_seed: int = 0):
        from .chrome import Session
        self.n, self.s = n, settings
        self.sess = Session(n, settings)

    def open(self) -> str:
        try:
            self.sess.attach()
            ok, msg = self.sess.check_login()
        except StepError:
            raise
        except Exception as e:  # chromedriver / Chrome không chạy
            raise StepError("K-CRASH", f"Không gắn được vào Chrome luồng {self.n}: {type(e).__name__}") from e
        if not ok:
            raise StepError(msg.split(" ", 1)[0], msg)
        if self.s.hide_chrome:
            self.sess.hide()
        if getattr(self.sess, "nhe_msg", ""):
            msg = f"{msg} · {self.sess.nhe_msg}"
        return msg

    def begin_tb(self, h: HoSo) -> None:
        ok, msg = self.sess.check_login()
        if not ok:
            raise StepError(msg.split(" ", 1)[0], msg)

    def has_captcha(self) -> bool:
        return self.sess.has_captcha()

    def show_for_captcha(self) -> None:
        self.sess.bring_to_front()

    def try_solve_captcha(self) -> bool:
        """AI kéo slider. True nếu CAPTCHA biến mất. Thiếu solver / kéo lệch → False (người dùng giải tay)."""
        fn = getattr(self.sess, "solve_captcha", None)
        if not callable(fn):
            return False
        try:
            return bool(fn())
        except Exception:
            return False

    def upload_scan_files(self, h: HoSo, upload_fn, wait_captcha=None) -> list[str]:
        """Đẩy lần lượt từng file DDK rồi TBXN.
        Nếu phát hiện CAPTCHA: engine thử AI kéo slider trước; không được thì đưa Chrome lên,
        báo «Vui lòng giải CAPTCHA» và chờ tới khi CAPTCHA biến mất hoặc người dùng bấm «Tiếp tục»,
        rồi mới đẩy file tiếp theo."""
        uploaded: list[str] = []
        waiter = wait_captcha or getattr(self, "_wait_captcha", None)
        for f in ordered_scan_files(h):
            kind = f.get("kind") or "PDF"
            if self.has_captcha():
                if waiter is None:
                    raise StepError("S-CAPTCHA", f"trước khi đẩy {kind}")
                if not waiter(f"trước khi đẩy {kind}"):
                    return uploaded
            while True:
                try:
                    upload_fn(f)
                    uploaded.append(f["path"])
                    break
                except StepError as e:
                    if e.code == "S-CAPTCHA" and waiter is not None:
                        if not waiter(f"khi đẩy {kind}"):
                            return uploaded
                        continue
                    raise
        return uploaded

    def do(self, h: HoSo, stage: str, step: str, attempt: int) -> None:
        raise StepError("K-CHUAPORT", step)

    def screenshot(self, path: str) -> str:
        return path if self.sess.screenshot(path) else ""

    def close(self) -> None:
        self.sess.detach()


# ------------------------------------------------------------------ engine

class Engine:
    def __init__(self, ds: Dataset, settings, events: queue.Queue, store, runner_cls=None, shot_dir: str = "",
                 only: set[str] | None = None):
        self.ds, self.s, self.events, self.store = ds, settings, events, store
        self.only = set(only) if only else None   # chỉ chạy các TB này (chạy riêng / chạy dòng đã chọn)
        self.runner_cls = runner_cls or (DemoRunner if settings.mode == "demo" else RealRunner)
        self.shot_dir = shot_dir
        self.q: queue.Queue = queue.Queue()
        self._pause = threading.Event()
        self._pause.set()
        self._stop = threading.Event()
        self._lock = threading.Lock()
        self._captcha_ev: dict[int, threading.Event] = {}   # luồng đang chờ người dùng giải CAPTCHA
        self.captcha_poll: float = 0.5                      # chu kỳ kiểm tra CAPTCHA biến mất (giây)
        self.threads: list[threading.Thread] = []
        self.alive = 0
        self.seed = int(time.time())
        self.counts = {"ok": 0, "fail": 0, "lock": 0}
        self.fails: dict[int, int] = {}   # số TB lỗi liền nhau hiện tại của từng luồng (cầu dao)
        self.total = 0
        self.finished = 0

    # ---- điều khiển (gọi từ luồng giao diện)
    def eligible(self) -> list[HoSo]:
        out = []
        last = STAGE_LEVEL[self.s.stages[-1]] if self.s.stages else 0
        for h in self.ds.hoso:
            if h.blocked or (self.only is not None and h.tb not in self.only):
                continue
            if h.status == ST_KIEMTAY or self.store.pending_marks(h.tb):
                continue
            if DONE_LEVEL.get(self._base_status(h), 0) >= last:
                continue
            out.append(h)
        # TB chưa làm bước nào chạy trước, TB đã qua một phần (○, ◐) chạy sau – không làm lẫn lộn.
        # sort ổn định: trong cùng nhóm vẫn giữ thứ tự hàng Excel.
        out.sort(key=lambda h: DONE_LEVEL.get(self._base_status(h), 0))
        return out

    def start(self) -> int:
        jobs = self.eligible()
        for h in jobs:
            h.status, h.step, h.worker = ST_CHO, "", ""
            self._emit_tb(h)
            self.q.put(h)
        self.total = len(jobs)
        n = max(1, min(self.s.workers, len(jobs))) if jobs else 0
        self.alive = n
        for i in range(1, n + 1):
            t = threading.Thread(target=self._worker, args=(i,), name=f"luong-{i}", daemon=True)
            self.threads.append(t)
            t.start()
        if not n:
            self.events.put(("done", None, {"msg": "Không có TB nào cần chạy", **self.counts}))
        return len(jobs)

    def pause(self):
        self._pause.clear()

    def resume(self):
        self._pause.set()

    def stop(self):
        self._stop.set()
        self._pause.set()
        self.resume_captcha()

    def resume_captcha(self, n: int | None = None) -> list[int]:
        """Người dùng bấm «Tiếp tục» sau khi giải CAPTCHA trên Chrome. Trả về các luồng đã mở chờ."""
        with self._lock:
            targets = [n] if n is not None else list(self._captcha_ev)
            resumed = []
            for k in targets:
                ev = self._captcha_ev.get(k)
                if ev is not None:
                    ev.set()
                    resumed.append(k)
        return resumed

    def waiting_captcha(self) -> list[int]:
        with self._lock:
            return sorted(self._captcha_ev)

    @property
    def paused(self) -> bool:
        return not self._pause.is_set()

    def _try_ai_captcha(self, n: int, runner, h: HoSo, step: str = "") -> bool:
        """Gọi Session.solve_captcha. True = đã qua, không cần người dùng. False = giải tay."""
        fn = getattr(runner, "try_solve_captcha", None)
        if not callable(fn):
            return False
        where = f" ({step})" if step else ""
        self._log("ℹ", f"L{n} TB {h.tb}: phát hiện CAPTCHA{where} – AI đang giải")
        self._w(n, "chạy", "AI đang giải CAPTCHA", h.tb)
        self._set(h, step="AI đang giải CAPTCHA")
        try:
            ok = bool(fn())
        except Exception as e:
            self._log("⚠", f"L{n} TB {h.tb}: AI giải CAPTCHA lỗi ({type(e).__name__})")
            return False
        if ok:
            self._log("✓", f"L{n} TB {h.tb}: AI giải CAPTCHA xong{where}")
            self._w(n, "chạy", f"TB {h.tb}", h.tb)
            return True
        self._log("⚠", f"L{n} TB {h.tb}: AI không giải được CAPTCHA – đưa Chrome lên để giải tay")
        return False

    def wait_for_captcha(self, n: int, runner, h: HoSo, step: str = "", detail: str = "") -> bool:
        """Phát hiện CAPTCHA → thử AI kéo slider. Không được thì đưa Chrome lên trước,
        báo «Vui lòng giải CAPTCHA», chờ tới khi CAPTCHA biến mất hoặc người dùng bấm «Tiếp tục».
        Trả về False nếu bị Dừng."""
        if self._try_ai_captcha(n, runner, h, detail or step):
            return True
        show_fn = getattr(runner, "show_for_captcha", None)
        if callable(show_fn):
            try:
                show_fn()
            except Exception:
                pass
        self.events.put(("hidden", n, False))
        ctx = detail or step
        msg = f"Vui lòng giải CAPTCHA ({ctx})" if ctx else "Vui lòng giải CAPTCHA"
        print(f"[L{n} TB {h.tb}] {msg}", flush=True)
        self._log("⚠", f"L{n} TB {h.tb}: {msg}")
        self._w(n, "captcha", msg, h.tb)
        self._set(h, step=f"⚠ {msg}")
        ev = threading.Event()
        with self._lock:
            self._captcha_ev[n] = ev
        has_fn = getattr(runner, "has_captcha", None)
        try:
            while not self._stop.is_set():
                if ev.wait(timeout=self.captcha_poll):
                    break
                if callable(has_fn):
                    try:
                        if not has_fn():
                            break
                    except Exception:
                        pass
        finally:
            with self._lock:
                if self._captcha_ev.get(n) is ev:
                    self._captcha_ev.pop(n, None)
        if self._stop.is_set():
            self._set(h, status=self._base_status(h), step=f"Dừng khi chờ CAPTCHA ({ctx})")
            return False
        self._log("✓", f"L{n} TB {h.tb}: Đã qua CAPTCHA – tiếp tục {ctx}".strip())
        self._w(n, "chạy", f"TB {h.tb}", h.tb)
        return True

    # ---- bên trong luồng
    def _emit_tb(self, h: HoSo) -> None:
        # R1: carry snapshot copies so the main thread never touches live worker-owned lists
        rt_issues = [i for i in h.issues if i.code[:2] in ("W-", "K-", "S-", "M-")]
        self.events.put(("tb", h.tb, {
            "status": h.status, "step": h.step, "worker": h.worker, "finished_at": h.finished_at,
            "errors": list(h.errors), "rt_issues": rt_issues,
            "screenshot": h.screenshot}))

    def _w(self, n: int, state: str, msg: str = "", tb: str = "") -> None:
        self.events.put(("worker", n, {"state": state, "msg": msg, "tb": tb}))

    def _log(self, level: str, msg: str) -> None:
        self.events.put(("log", level, f"{datetime.now():%H:%M:%S} {msg}"))

    def _worker(self, n: int) -> None:
        runner = self.runner_cls(n, self.s, self.seed)
        try:
            try:
                me = runner.open()
                self._w(n, "chạy", f"Phiên {me}")
            except StepError as e:
                self._w(n, "lỗi", catalog.describe(e.code) + (f" ({e.detail})" if e.detail else ""))
                self._log("⛔", f"Luồng {n}: {e.code} – không bắt đầu được")
                return
            fails = 0
            while not self._stop.is_set():
                try:
                    h = self.q.get_nowait()
                except queue.Empty:
                    break
                self._w(n, "chạy", f"TB {h.tb}", h.tb)
                res = self._run_tb(n, runner, h)
                if res in ("ok", "fail", "lock", "skip", "fail_stop"):  # R8: include fail_stop
                    with self._lock:
                        self.finished += 1
                        done = self.finished
                    self.events.put(("progress", None, {"done": done, "total": self.total}))
                fails = fails + 1 if res in ("fail", "lock", "fail_stop") else 0  # R7
                self.fails[n] = fails
                if res in ("stop_worker", "fail_stop"):  # R8: fail_stop also stops this worker
                    self._w(n, "lỗi", h.errors[-1] if h.errors else "Dừng luồng")
                    return
                if fails >= catalog.CIRCUIT_BREAKER:
                    self._log("⛔", f"Luồng {n}: {catalog.describe('W-5TB-LIEN')}")
                    self._w(n, "lỗi", "W-5TB-LIEN – 5 TB liên tiếp lỗi, đã dừng luồng")
                    return
            self._w(n, "dừng" if self._stop.is_set() else "xong", "")
        finally:
            try:
                runner.close()
            except Exception:
                pass
            with self._lock:
                self.alive -= 1
                last = self.alive == 0
            if last:
                # TB còn trong hàng đợi (dừng giữa chừng / mọi luồng chết) trở về Chưa chạy
                while True:
                    try:
                        h = self.q.get_nowait()
                    except queue.Empty:
                        break
                    h.status = self.store.get(h.tb).get("status") or ST_CHUA
                    if h.status in (ST_CHO, ST_DANG):
                        h.status = ST_CHUA
                    self._emit_tb(h)
                self.events.put(("done", None, dict(self.counts)))

    def _set(self, h: HoSo, **kw) -> None:
        for k, v in kw.items():
            setattr(h, k, v)
        self._emit_tb(h)

    def _base_status(self, h: HoSo) -> str:
        """Giai đoạn cuối cùng đã XONG (lưu riêng ở 'done', không bị trạng thái lỗi ghi đè)."""
        st = self.store.get(h.tb).get("done", "")
        return st if st in DONE_LEVEL else ST_CHUA

    def _fail(self, n: int, h: HoSo, code: str, detail: str, status: str, step: str) -> None:
        msg = catalog.describe(code) + (f" ({detail})" if detail else "")
        h.errors.append(f"{code} – {msg.split(' – ', 1)[-1]}")
        self._set(h, status=status, step=step,
                  finished_at=f"{datetime.now():%d/%m/%Y %H:%M:%S}")
        self.store.update(h.tb, status=status, step=step, errors=h.errors[-5:], worker=f"L{n}")
        self._log("⛔" if status != ST_KIEMTAY else "⚠", f"L{n} TB {h.tb}: {code} ở bước «{step}»")

    def _run_tb(self, n: int, runner, h: HoSo) -> str:
        h.errors = []
        h.issues = [i for i in h.issues if i.code[:2] not in ("W-", "K-", "S-", "M-")]
        self._set(h, status=ST_DANG, worker=f"L{n}", step="Kiểm phiên")
        try:
            runner.begin_tb(h)
        except StepError as e:
            return self._handle(n, h, e, "Kiểm phiên", None)
        level = DONE_LEVEL.get(self._base_status(h), 0)
        for stage in self.s.stages:
            idx = STAGE_LEVEL[stage]
            if level >= idx:
                continue
            if level < idx - 1:
                h.issues.append(Issue("W-THIEUBUOC", WARN, f"TB {h.tb}: chưa qua giai đoạn trước "
                                      f"{STAGE_NAME.get('ABC'[idx - 2], '')} – bật giai đoạn đó", tb=h.tb))
                self._set(h, status=self._base_status(h), step="")
                return "skip"
            for step, mcode in plan_steps(h, stage):
                self._pause.wait()
                if self._stop.is_set():
                    self._set(h, status=self._base_status(h), step=f"Dừng trước «{step}»")
                    return "stopped"
                if mcode and self.s.dry_run:
                    self._set(h, status=ST_CHAYTHU, step=f"Dừng trước «{step}»",
                              finished_at=f"{datetime.now():%d/%m/%Y %H:%M:%S}")
                    self._log("◇", f"L{n} TB {h.tb}: chạy thử dừng trước «{step}»")
                    with self._lock:
                        self.counts["ok"] += 1
                    return "ok"
                self._set(h, step=f"{STAGE_NAME[stage]}: {step}")
                runner._wait_captcha = lambda detail="", _n=n, _r=runner, _h=h, _st=step: self.wait_for_captcha(
                    _n, _r, _h, _st, detail)
                has_cap = getattr(runner, "has_captcha", None)
                if callable(has_cap) and has_cap():
                    if not self.wait_for_captcha(n, runner, h, step):
                        return "stopped"
                    self._set(h, step=f"{STAGE_NAME[stage]}: {step}")
                attempt = 0
                while True:
                    try:
                        if mcode:
                            self.store.mark(h.tb, "bam", step)
                        runner.do(h, stage, step, attempt)
                        if mcode:
                            self.store.mark(h.tb, "xacnhan", step)
                        if self._stop.is_set():
                            return "stopped"
                        break
                    except StepError as e:
                        if mcode and e.code[:2] != "M-":
                            e = StepError(mcode, f"{e.code} sau khi bấm «{step}»")
                        act = catalog.action_of(e.code)
                        if act == "wait_captcha":
                            if not self.wait_for_captcha(n, runner, h, step, e.detail):
                                return "stopped"
                            self._set(h, step=f"{STAGE_NAME[stage]}: {step}")
                            continue
                        if act == "retry" and attempt < catalog.MAX_RETRY and not self._stop.is_set():
                            attempt += 1
                            self._log("↻", f"L{n} TB {h.tb}: {e.code} – thử lại lần {attempt}")
                            continue
                        if act in ("warn", "skip_thua"):
                            h.issues.append(Issue(e.code, WARN, catalog.describe(e.code), tb=h.tb, where=step))
                            self._emit_tb(h)
                            self._log("⚠", f"L{n} TB {h.tb}: {e.code} – {catalog.ACTION_VI[act].lower()}")
                            break
                        return self._handle(n, h, e, step, runner)
            level = idx
            self.store.update(h.tb, status=STAGE_STATUS[stage], done=STAGE_STATUS[stage], step="", worker=f"L{n}")
            if stage != self.s.stages[-1]:  # R9: only emit for intermediate stages; last stage uses line below
                self._set(h, status=STAGE_STATUS[stage], step="")
        self._set(h, status=self._base_status(h), step="", finished_at=f"{datetime.now():%d/%m/%Y %H:%M:%S}")
        self._log("✓", f"L{n} TB {h.tb}: {h.status}")
        with self._lock:
            self.counts["ok"] += 1
        return "ok"

    def _handle(self, n: int, h: HoSo, e: StepError, step: str, runner) -> str:
        act = catalog.action_of(e.code)
        if runner is not None and self.shot_dir:
            import os
            h.screenshot = runner.screenshot(os.path.join(self.shot_dir, f"TB{h.tb}_{datetime.now():%Y%m%d_%H%M%S}.png"))
        if act == "lock_M":
            self._fail(n, h, e.code, e.detail, ST_KIEMTAY, step)
            with self._lock:
                self.counts["lock"] += 1
            return "lock"
        if act == "stop_worker":
            if e.code in REQUEUE_CODES and not self.store.pending_marks(h.tb):
                h.errors.append(catalog.describe(e.code))
                self._set(h, status=ST_CHO, step="Chờ luồng khác", worker="")
                self.q.put(h)
                self._log("⛔", f"L{n}: {e.code} – TB {h.tb} trả lại hàng đợi")
                return "stop_worker"
            else:
                self._fail(n, h, e.code, e.detail, ST_LOI, step)
                with self._lock:  # R7: count the permanent fail
                    self.counts["fail"] += 1
                return "fail_stop"  # R8: distinct code so _worker includes TB in finished
        self._fail(n, h, e.code, e.detail, ST_LOI, step)
        with self._lock:
            self.counts["fail"] += 1
        return "fail"

'''

# ==============================================================================
# MODULE: vbdlis_auto.tao_file_mau (tao_file_mau.py)
# ==============================================================================
_SOURCES['vbdlis_auto.tao_file_mau'] = r'''
"""Tạo 2 file mẫu DỮ LIỆU GIẢ (TB 9101–9104): mau_dung.xlsx (không lỗi cứng) và mau_co_loi.xlsx.

Số giấy tờ giả nhất quán với năm sinh / giới tính:
  nam 1990 → 0000900000xx,  nữ 1995 → 0001950000xx.
"""
from __future__ import annotations

import os

HEADERS = ["Số TB", "Số biên nhận", "Địa chỉ tài sản", "Chủ sử dụng", "Thửa đất", "MĐSD",
           "Người nộp", "File hồ sơ", "Ghi chú"]
DC = "Tổ dân phố Giả 1, Phường Việt Yên"

GOOD = [
    ["9101", "", DC,
     "NGUYỄN VĂN GIẢ; 000090000001; 1990; Nam; CCCD; đc: " + DC,
     "12.345; 120; ONT", "ONT", "", "", "Mẫu: 1 chủ, 1 thửa, số biên nhận tự ghép"],
    ["9102", "KH 2959.07777.12.346", DC,
     "NGUYỄN VĂN GIẢ; 000090000002; 1990; Nam; CCCD; đc: " + DC + "\n"
     "TRẦN THỊ MẪU; 000195000002; 1995; Nữ; CCCD; đc: " + DC,
     "12.346; 85,5; ONT", "ONT", "", "", "Mẫu: 2 vợ chồng"],
    ["9103", "", DC,
     "LÊ VĂN THỬ; 000090000003; 1990; Nam; CCCD; đc: " + DC,
     "12.347; 200; ONT\n12.348; 150; CLN; 50 năm", "", "", "", "Mẫu: 2 thửa"],
    ["9104", "", DC,
     "PHẠM THỊ VÍ DỤ; 000195000004; 1995; Nữ; CCCD; đc: " + DC,
     "13.10; 300; ONT", "ONT",
     "PHẠM VĂN NỘP; 000090000005; 1990; Nam; CCCD; đc: " + DC, "", "Mẫu: người nộp khác chủ"],
]

BAD = [
    GOOD[0],
    # C08: năm sinh / giới tính ghi lệch với số giấy tờ
    ["9102", "KH 2959.07777.12.346", DC,
     "NGUYỄN VĂN GIẢ; 000090000002; 1985; Nữ; CCCD; đc: " + DC,
     "12.346; 85,5; ONT", "ONT", "", "", "Lỗi: năm sinh/giới tính lệch"],
    # thiếu thửa + số giấy tờ sai độ dài
    ["9103", "", DC, "LÊ VĂN THỬ; 0000900003; 1990; Nam", "", "", "", "", "Lỗi: thiếu thửa, sai số giấy tờ"],
    # trùng TB
    ["9101", "", DC, "PHẠM THỊ VÍ DỤ; 000195000004; 1995; Nữ", "13.10; 300; ONT", "", "", "", "Lỗi: trùng số TB"],
]


def _write(path: str, rows: list[list[str]]) -> None:
    import openpyxl
    from openpyxl.styles import Alignment, Font
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "TB"
    ws.append(HEADERS)
    for c in ws[1]:
        c.font = Font(bold=True)
    for r in rows:
        ws.append(r)
    for row in ws.iter_rows(min_row=2):
        for c in row:
            c.number_format = "@"          # mọi ô dạng Văn bản (tránh CCCD thành số)
            c.alignment = Alignment(wrap_text=True, vertical="top")
    for col, w in zip("ABCDEFGHI", (8, 26, 34, 60, 30, 8, 40, 30, 34)):
        ws.column_dimensions[col].width = w
    wb.save(path)


def write_samples(folder: str) -> list[str]:
    os.makedirs(folder, exist_ok=True)
    good, bad = os.path.join(folder, "mau_dung.xlsx"), os.path.join(folder, "mau_co_loi.xlsx")
    _write(good, GOOD)
    _write(bad, BAD)
    return [good, bad]


if __name__ == "__main__":
    import sys
    print("\n".join(write_samples(sys.argv[1] if len(sys.argv) > 1 else ".")))

'''

# ==============================================================================
# MODULE: vbdlis_auto.ui (ui.py)
# ==============================================================================
_SOURCES['vbdlis_auto.ui'] = r'''
"""Giao diện tkinter – một cửa sổ, bố cục theo bản dựng HTML của người dùng.

┌ Tệp  Chạy  Xem ─────────────────────────────────────────────────────────────────────────┐
│ [Tổng quan][Biên nhận][Chủ sử dụng][Thửa đất][Giấy tờ][Cài đặt]   │ Phiên đăng nhập       │
│  ô đếm · bảng luồng / bảng dữ liệu theo tab · bảng lỗi kiểm tra §5 │ Dữ liệu (.xlsx / CSV) │
│                                                                   │ Chạy (giai đoạn A/B/C)│
│                                                                   │ Điều khiển  ▶ ■ ‖     │
├ Bảng dữ liệu Excel  Tìm [   ] [Tất cả][Chưa chạy][Dở dang][Kiểm tay][Lỗi Excel][Lỗi chạy] ┤
│ □ │ Số TB │ Số biên nhận │ Trạng thái │ Bước │ Luồng │ Vấn đề / Lỗi │ Cảnh báo │ Thời điểm │
├ Thông báo lỗi ───────────────────────────┬ Nhật ký hoạt động ─────────────────────────────┤
└ Tổng N TB · ✓ · ◐ · ⚠ · ✗ · Chờ                          Chế độ: Mô phỏng · Chạy thử ─────┘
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
from tkinter import filedialog, messagebox, ttk

from . import catalog, cdp, chrome, config, excel_io, scan_dir, validator
from .engine import DONE_LEVEL, Engine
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
STEPS = ["Tiếp nhận", "Chuyển CV", "Nhập đơn", "Chuyển LĐ", "Hồ sơ quét", "Trả hồ sơ"]
DONE_STEPS = {ST_TIEPNHAN: 2, ST_CHUYENLD: 4, ST_XONG: 6}

# nhóm trạng thái → (nhãn ô đếm, màu)
BUCKETS = [("xong", "✓ Xong", GREEN), ("do", "◐ Dở dang", AMBER), ("dang", "▶ Đang chạy", BLUE),
           ("chua", "○ Chưa chạy", GRAY), ("loi", "⛔ Lỗi", RED), ("kiemtay", "⚠ Kiểm tay", ORANGE)]
BUCKET_COLOR = {k: c for k, _, c in BUCKETS}
BUCKET_HINT = {
    "xong": "Đã Trả hồ sơ – xong hẳn",
    "do": "Đã nhập một phần (○ tiếp nhận / ◐ chuyển LĐ / ◇ chạy thử) – lượt sau làm tiếp",
    "dang": "Đang có luồng làm",
    "chua": "Chưa chạy hoặc đang chờ trong hàng đợi",
    "loi": "Dữ liệu sai/thiếu (bỏ qua, không nhập) hoặc lỗi lúc chạy",
    "kiemtay": "Đã bấm nút không hoàn tác được mà chưa thấy xác nhận – kiểm tra tay trên VBDLIS",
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
        return 1 if "Thực thi" in s else 0
    if s.startswith("Nhập đơn:"):
        return 3 if "Thực thi" in s else 2
    if s.startswith("Trả hồ sơ:"):
        rest = s.split(":", 1)[1]
        return 5 if ("Kết ISO" in rest or "Trả hồ sơ" in rest) else 4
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
        kinds = {f["kind"] for f in h.files}
        self.l_files.configure(text=(("✓ Có" if "DDK" in kinds else "✗ Thiếu") + " Đơn đăng ký (DDK)    "
                                     + ("✓ Có" if "TBXN" in kinds else "✗ Thiếu") + " Thông báo xác nhận (TBXN)")
                               if s.scan_dir or h.files else "Chưa gán thư mục quét – giai đoạn Hồ sơ quét / Trả hồ sơ không chạy")
        _fill(self.tv_files, [({"DDK": "Đơn đăng ký", "TBXN": "Thông báo xác nhận"}.get(f["kind"], "?"),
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


# ====================================================================== cài đặt

class SettingsPanel(ttk.Frame):
    """Toàn bộ ô cài đặt. Dùng trong tab «Cài đặt» và trong SettingsDialog."""

    def __init__(self, master, app: "App"):
        super().__init__(master, padding=(10, 6))
        self.app = app
        self.sv = {k: tk.StringVar() for k in
                   ("base_url", "chrome_path", "chromedriver_path", "profiles_dir", "tai_khoan", "phuong_xa",
                    "quy_trinh", "dieu_kien_cap_giay", "noi_cap", "nhe_chan", "nhe_an")}
        self.iv = {"workers": tk.IntVar(), "demo_loi_pct": tk.IntVar()}
        self.dv = tk.DoubleVar()
        self.bv = {k: tk.BooleanVar() for k in
                   ("dry_run", "stage_a", "stage_b", "dang_ky_lan_dau", "hide_chrome", "che_do_nhe")}
        self.mode = tk.StringVar()
        self.login_mode = tk.StringVar()
        self.load()
        body = self
        body.columnconfigure(1, weight=1)
        r = 0

        def head(text):
            nonlocal r
            ttk.Label(body, text=text, font=(F, 10, "bold"), foreground=HEAD).grid(
                row=r, column=0, columnspan=3, sticky="w", pady=(8, 2))
            r += 1

        def row(label, widget, extra=None):
            nonlocal r
            ttk.Label(body, text=label).grid(row=r, column=0, sticky="w", pady=2)
            widget.grid(row=r, column=1, sticky="we", padx=6)
            if extra:
                extra.grid(row=r, column=2)
            r += 1

        head("Chạy")
        row("Số luồng (Chrome chạy cùng lúc)",
            ttk.Spinbox(body, from_=1, to=config.MAX_WORKERS, width=5, textvariable=self.iv["workers"]))
        m = ttk.Frame(body)
        ttk.Radiobutton(m, text="Mô phỏng (không vào VBDLIS)", value="demo", variable=self.mode).pack(side="left")
        ttk.Radiobutton(m, text="Thật (VBDLIS)", value="real", variable=self.mode).pack(side="left", padx=10)
        row("Chế độ", m)
        row("", ttk.Checkbutton(body, text="Chạy thử – dừng ngay trước nút Lưu / Thực thi đầu tiên",
                                variable=self.bv["dry_run"]))
        st = ttk.Frame(body)
        ttk.Checkbutton(st, text="Tiếp nhận (A)", variable=self.bv["stage_a"]).pack(side="left")
        ttk.Checkbutton(st, text="Nhập đơn → LĐ (B)", variable=self.bv["stage_b"]).pack(side="left", padx=8)
        ttk.Label(st, text="Hoàn tất (C): bật khi gán thư mục quét", foreground=MUTED).pack(side="left", padx=8)
        row("Giai đoạn", st)

        head("Hồ sơ VBDLIS")
        row("Tài khoản chuyên viên (bgi.…)", ttk.Entry(body, textvariable=self.sv["tai_khoan"], width=60))
        row("Phường/Xã", ttk.Entry(body, textvariable=self.sv["phuong_xa"], width=60))
        row("Quy trình", ttk.Entry(body, textvariable=self.sv["quy_trinh"], width=60))
        row("Điều kiện cấp giấy", ttk.Combobox(body, textvariable=self.sv["dieu_kien_cap_giay"], values=DKCG,
                                                state="readonly", width=58))
        row("Nơi cấp mặc định", ttk.Entry(body, textvariable=self.sv["noi_cap"], width=60))
        row("", ttk.Checkbutton(body, text="Đăng ký lần đầu", variable=self.bv["dang_ky_lan_dau"]))

        head("Chrome")
        row("Địa chỉ VBDLIS", ttk.Entry(body, textvariable=self.sv["base_url"], width=60))
        lm = ttk.Frame(body)
        ttk.Radiobutton(lm, text="Đăng nhập thủ công (tự gõ trong Chrome)", value="manual",
                        variable=self.login_mode).pack(side="left")
        ttk.Radiobutton(lm, text="Tự động đăng nhập (điền TK + MK + OTP)", value="auto",
                        variable=self.login_mode).pack(side="left", padx=10)
        row("Chế độ đăng nhập", lm)
        pb = ttk.Frame(body)
        ttk.Button(pb, text="Chọn…", command=self._pick_profiles).pack(side="left")
        ttk.Button(pb, text="Mở TM", command=lambda: self.app.open_profiles_dir()).pack(side="left", padx=(4, 0))
        row("Thư mục phiên Chrome (trống = mặc định)", ttk.Entry(body, textvariable=self.sv["profiles_dir"], width=60), pb)
        ttk.Label(body, foreground=MUTED, justify="left",
                  text=f"Mặc định: {os.path.join(config.data_dir(), 'profiles')} (mỗi luồng lưu riêng ở w1, w2, …). "
                       "Đổi thư mục sẽ áp dụng cho lần mở Chrome tiếp theo.").grid(
            row=r, column=0, columnspan=3, sticky="w", pady=(0, 4))
        r += 1
        row("Chrome (trống = tự tìm)", ttk.Entry(body, textvariable=self.sv["chrome_path"], width=60),
            ttk.Button(body, text="Chọn…", command=lambda: self._pick("chrome_path")))
        row("chromedriver (trống = tự tải)", ttk.Entry(body, textvariable=self.sv["chromedriver_path"], width=60),
            ttk.Button(body, text="Chọn…", command=lambda: self._pick("chromedriver_path")))
        row("", ttk.Checkbutton(body, text="Ẩn cửa sổ Chrome khi chạy (đưa ra ngoài màn hình, không tắt)",
                                variable=self.bv["hide_chrome"]))

        head("Tăng tốc trang VBDLIS")
        row("", ttk.Checkbutton(body, text="Chế độ nhẹ – không tải ảnh/font, ẩn khối nặng, không chờ trang tải hết",
                                variable=self.bv["che_do_nhe"]))
        row("Không tải (mẫu địa chỉ)", ttk.Entry(body, textvariable=self.sv["nhe_chan"], width=60))
        row("Ẩn khối (bộ chọn CSS)", ttk.Entry(body, textvariable=self.sv["nhe_an"], width=60))
        ttk.Label(body, foreground=MUTED, justify="left", text=(
            "Chỉ ẨN khối (không xóa), nút nhập liệu vẫn nguyên. Không bao giờ chặn .js / .css / API – app tự bỏ mẫu nguy hiểm.\n"
            "Mẫu cách nhau bởi dấu cách (vd *.png *tile*), bộ chọn cách nhau bởi dấu phẩy (vd #map, .footer).\n"
            "Có hiệu lực từ lần mở Chrome / chạy tiếp theo. Lỗi giao diện thì tắt ô này.")).grid(
            row=r, column=0, columnspan=3, sticky="w", pady=(0, 2))
        r += 1

        head("Mô phỏng")
        d = ttk.Frame(body)
        ttk.Spinbox(d, from_=0, to=100, width=5, textvariable=self.iv["demo_loi_pct"]).pack(side="left")
        ttk.Label(d, text="% TB gặp lỗi giả     hệ số thời gian").pack(side="left", padx=4)
        ttk.Spinbox(d, from_=0.1, to=5, increment=0.1, width=5, textvariable=self.dv).pack(side="left")
        row("Lỗi giả", d)
        ttk.Label(body, foreground=MUTED, text=f"Dữ liệu app: {config.data_dir()}  ·  Không lưu mật khẩu / mã OTP.").grid(
            row=r, column=0, columnspan=3, sticky="w", pady=(8, 0))
        r += 1
        self.bot = ttk.Frame(body)
        self.bot.grid(row=r, column=0, columnspan=3, sticky="we", pady=(10, 0))
        self.b_save = ttk.Button(self.bot, text="Lưu cài đặt", style="Run.TButton", command=self._save)
        self.b_save.pack(side="right")
        self.l_run = ttk.Label(self.bot, text="", foreground=RED)
        self.l_run.pack(side="left")

    def load(self):
        s = self.app.settings
        for k, v in self.sv.items():
            v.set(getattr(s, k))
        for k, v in self.bv.items():
            v.set(getattr(s, k))
        self.iv["workers"].set(s.workers)
        self.iv["demo_loi_pct"].set(s.demo_loi_pct)
        self.dv.set(s.demo_toc_do)
        self.mode.set(s.mode)
        self.login_mode.set(s.login_mode)

    def set_running(self, running: bool):
        self.b_save.state(["disabled"] if running else ["!disabled"])
        self.l_run.configure(text="Đang chạy – dừng rồi mới đổi cài đặt" if running else "")

    def _pick(self, key):
        p = filedialog.askopenfilename(parent=self, filetypes=[("Chương trình", "*.exe")])
        if p:
            self.sv[key].set(p)

    def _pick_profiles(self):
        cur = config.profiles_root(self.app.settings)
        d = filedialog.askdirectory(parent=self, title="Chọn thư mục lưu dữ liệu phiên Chrome (profiles)",
                                    initialdir=cur if os.path.isdir(cur) else None)
        if d:
            self.sv["profiles_dir"].set(d)

    def _save(self) -> bool:
        if self.app._running():
            return False
        s = self.app.settings
        try:
            workers = max(1, min(config.MAX_WORKERS, int(self.iv["workers"].get())))
            loi = max(0, min(100, int(self.iv["demo_loi_pct"].get())))
            toc = max(0.1, min(5.0, float(self.dv.get())))
        except (tk.TclError, ValueError):
            messagebox.showerror("Sai số", "Số luồng / % lỗi / hệ số thời gian phải là số.", parent=self)
            return False
        for k, v in self.sv.items():
            setattr(s, k, v.get().strip())
        for k, v in self.bv.items():
            setattr(s, k, v.get())
        s.workers, s.demo_loi_pct, s.demo_toc_do = workers, loi, toc
        s.mode = self.mode.get()
        lm = self.login_mode.get()
        s.login_mode = lm if lm in config.LOGIN_MODES else "manual"
        self.app.settings_changed()
        return True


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
    """Mỗi luồng 1 Chrome riêng. Hỗ trợ chuyển đổi giữa Đăng nhập thủ công và Tự động đăng nhập
    (mật khẩu + 1 mã Google Authenticator dùng chung), thêm/bớt luồng và mở thư mục lưu phiên Chrome."""

    def __init__(self, app: "App", target_ns: list[int] | None = None):
        super().__init__(app, bg=BG)
        self.app = app
        self.target_ns = list(target_ns) if target_ns else None
        self.title("Đăng nhập VBDLIS & quản lý luồng Chrome")
        self.transient(app)
        self.resizable(True, True)

        # Hàng trên cùng: số luồng (+ / -) và chế độ đăng nhập (Thủ công / Tự động)
        top = ttk.Frame(self, padding=(8, 8, 8, 4))
        top.pack(fill="x")
        ttk.Label(top, text=f"Số luồng (1–{config.MAX_WORKERS}):").pack(side="left")
        self.sp_w = ttk.Spinbox(top, from_=1, to=config.MAX_WORKERS, width=4, textvariable=app.v_workers,
                                command=app._workers_from_var)
        self.sp_w.pack(side="left", padx=(4, 4))
        self.sp_w.bind("<Return>", lambda e: app._workers_from_var())
        self.sp_w.bind("<FocusOut>", lambda e: app._workers_from_var())
        self.b_add = ttk.Button(top, text="+ Thêm luồng", command=lambda: app.change_workers(+1))
        self.b_add.pack(side="left", padx=(0, 3))
        self.b_sub = ttk.Button(top, text="− Bớt luồng", command=lambda: app.change_workers(-1))
        self.b_sub.pack(side="left", padx=(0, 10))
        ttk.Separator(top, orient="vertical").pack(side="left", fill="y", padx=(0, 10))
        ttk.Label(top, text="Chế độ đăng nhập:").pack(side="left")
        ttk.Radiobutton(top, text="Thủ công", value="manual", variable=app.v_login_mode,
                        command=lambda: app.set_login_mode("manual")).pack(side="left", padx=(6, 4))
        ttk.Radiobutton(top, text="Tự động (TK + MK + OTP)", value="auto", variable=app.v_login_mode,
                        command=lambda: app.set_login_mode("auto")).pack(side="left", padx=(2, 0))

        # Hàng thư mục lưu phiên Chrome
        pbar = ttk.Frame(self, padding=(8, 0, 8, 6))
        pbar.pack(fill="x")
        ttk.Label(pbar, text="Dữ liệu phiên Chrome:").pack(side="left")
        e_prof = ttk.Entry(pbar, textvariable=app.v_profiles_show, state="readonly")
        e_prof.pack(side="left", fill="x", expand=True, padx=(6, 4))
        self.b_pdir = ttk.Button(pbar, text="Chọn thư mục…", command=app._pick_profiles_dir)
        self.b_pdir.pack(side="left", padx=(0, 4))
        ttk.Button(pbar, text="Mở thư mục", command=lambda: app.open_profiles_dir()).pack(side="left")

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
        ttk.Button(bot, text="Đóng tất cả Chrome", command=lambda: app.close_chrome_many(list(self.labels))).pack(
            side="left", padx=4)
        ttk.Button(bot, text="Ẩn tất cả", command=lambda: app.hide_show_many(list(self.labels), True)).pack(
            side="left", padx=4)
        ttk.Button(bot, text="Hiện tất cả", command=lambda: app.hide_show_many(list(self.labels), False)).pack(
            side="left", padx=4)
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

    def rebuild_rows(self) -> None:
        if not self.winfo_exists():
            return
        app = self.app
        nw = app.settings.workers
        running = app._running()
        self.sp_w.state(["disabled"] if running else ["!disabled"])
        self.b_add.state(["disabled"] if running or nw >= config.MAX_WORKERS else ["!disabled"])
        self.b_sub.state(["disabled"] if running or nw <= 1 else ["!disabled"])
        self.b_pdir.state(["disabled"] if running else ["!disabled"])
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
            ttk.Button(b, text="Ẩn", width=5, command=lambda n=n: self.app.hide_show(n, True)).pack(side="left", padx=2)
            ttk.Button(b, text="Hiện", width=5, command=lambda n=n: self.app.hide_show(n, False)).pack(side="left", padx=2)
            ttk.Button(b, text="TM", width=4, command=lambda n=n: self.app.open_profiles_dir(n)).pack(side="left", padx=2)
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


# ====================================================================== cửa sổ chính

LEVEL_NAME = {BLOCK: "⛔ Lỗi cứng", FIX: "🔧 Chuẩn hóa", WARN: "⚠ Cảnh báo"}
LEVEL_ORDER = {BLOCK: 0, WARN: 1, FIX: 2}
ROW_TAG = {"xong": "ok", "do": "mid", "loi": "err", "kiemtay": "manual", "dang": "running"}
ROW_BG = {"ok": "#E8F5E9", "mid": "#FFFDE7", "err": "#FFEBEE", "manual": "#FFF3E0", "running": "#E3F2FD"}
CHIPS = [("all", "Tất cả"), ("chua", "Chưa chạy"), ("do", "Dở dang"), ("kiemtay", "Cần kiểm tra tay"),
         ("excel", "Lỗi Excel"), ("chay", "Lỗi lúc chạy")]
CHIP_HINT = {"chua": "Chưa chạy lần nào (không tính TB lỗi Excel)",
             "do": "Đã nhập một phần (○ tiếp nhận / ◐ chuyển LĐ / ◇ chạy thử) – lượt sau làm tiếp",
             "kiemtay": "Đã bấm nút không hoàn tác được mà chưa thấy xác nhận – kiểm tra tay trên VBDLIS",
             "excel": "Sai/thiếu dữ liệu Excel – app bỏ qua, không nhập",
             "chay": "Lỗi trong lúc chạy (hết giờ chờ, mất phiên…)"}
_TB_PREFIX = re.compile(r"^TB [^:]{1,24}: ")


def _strip_tb(text: str) -> str:
    return _TB_PREFIX.sub("", text or "")


def _chip_ok(key: str, h: HoSo) -> bool:
    b = bucket(h)
    st = h.status or ST_CHUA
    if key == "chua":
        return b == "chua" and not h.blocked
    if key == "do":
        return b == "do"
    if key == "kiemtay":
        return b == "kiemtay"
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
        self.title("VBDLIS Tự Động – Việt Yên – nhập hồ sơ đất từ Excel")
        sw, sh = self.winfo_screenwidth(), self.winfo_screenheight()
        w, h = min(1600, sw - 40), min(950, sh - 90)
        self.geometry(f"{w}x{h}+{max(0, (sw - w) // 2)}+{max(0, (sh - h) // 2 - 20)}")
        self.minsize(min(1200, w), min(700, h))
        self.configure(bg=BG)
        self.events: queue.Queue = queue.Queue()
        self.ds: Dataset | None = None
        self.store: StateStore | None = None
        self.engine: Engine | None = None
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
        st.configure("Chip.TButton", padding=(6, 1))
        st.configure("ChipOn.TButton", padding=(6, 1), background=HEAD, foreground="white")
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
        st.layout("Treeview.Item", [("Treeitem.padding", {"sticky": "nswe", "children": [
            ("Treeitem.image", {"side": "left", "sticky": ""}),
            ("Treeitem.focus", {"side": "left", "sticky": "", "children": [
                ("Treeitem.text", {"side": "left", "sticky": ""})]})]})])

    def _build(self):
        self._build_menu()
        self._build_status()
        self.pw = ttk.PanedWindow(self, orient="vertical")
        self.pw.pack(fill="both", expand=True, padx=6, pady=(6, 0))
        self.top, self.mid, self.bot = ttk.Frame(self.pw), ttk.Frame(self.pw), ttk.Frame(self.pw)
        self.pw.add(self.top, weight=5)
        self.pw.add(self.mid, weight=3)
        self.pw.add(self.bot, weight=2)
        self._build_top(self.top)
        self._build_mid(self.mid)
        self._build_bot(self.bot)

    def _init_sashes(self):
        h = self.pw.winfo_height()
        if h < 200:
            self.after(100, self._init_sashes)
            return
        self.pw.sashpos(0, int(h * 0.52))
        self.pw.sashpos(1, int(h * 0.79))

    def _toggle_top(self):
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
        f.add_command(label="Chọn thư mục TB (file ký số)…", command=self._pick_dir)
        f.add_command(label="Kiểm tra / Nạp lại", command=self._reload)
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
        m.add_cascade(label="Chạy", menu=r)
        v = tk.Menu(m, tearoff=0)
        v.add_command(label="Nhật ký chạy", command=self._open_log)
        v.add_command(label="Chi tiết TB…", accelerator="Enter", command=self._open_detail)
        v.add_command(label="Đăng nhập từng luồng…", command=self._open_login)
        v.add_separator()
        v.add_command(label="Cài đặt", command=self._open_settings)
        m.add_cascade(label="Xem", menu=v)
        self.configure(menu=m)
        self.bind_all("<Control-o>", lambda e: self._load())
        self.bind_all("<F5>", lambda e: self._run_click())

    # ---- tầng trên: tab dữ liệu + thanh bên
    def _build_top(self, p):
        self.side_ctrls: list = []
        self._worker_ctrls: list = []
        self.v_workers = tk.StringVar(value=str(self.settings.workers))
        self.v_login_mode = tk.StringVar(value=self.settings.login_mode)
        self.v_profiles_show = tk.StringVar(value=config.profiles_root(self.settings))
        self.v_dir = tk.StringVar(value=self.settings.scan_dir or "")
        self.v_dir_hint = tk.StringVar()
        self._dir_hint_labels: list[ttk.Label] = []
        self._dir_clear_btns: list[ttk.Button] = []
        self._dir_open_btns: list[ttk.Button] = []
        wrap = ttk.Frame(p)
        wrap.pack(side="right", fill="y", padx=(6, 0))
        self.side_fixed = ttk.Frame(wrap)
        self.side_fixed.pack(side="bottom", fill="x")
        self.side = ScrollFrame(wrap, width=px(292))
        self.side.pack(side="top", fill="both", expand=True)
        self.nb = ttk.Notebook(p)
        self.nb.pack(side="left", fill="both", expand=True)
        self._build_tab_overview()
        self._build_tab_workers()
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
        self.t_gt = self._data_tab(
            "Giấy tờ",
            ["TB đủ DDK + TBXN", "Thiếu DDK / TBXN", "Đường dẫn dài (P03)", "Lỗi file"],
            [("Số TB", 70), ("Loại hồ sơ quét", 160), ("Đường dẫn", 520), ("Kiểm tra", 200)], ("Đường dẫn",),
            ["Giai đoạn C (Hoàn tất)", "Đã trả hồ sơ (✓)", "Cần kiểm tra tay (⚠)"], None, None,
            top_builder=self._build_gt_dir_bar)
        self.t_gt["tv"].bind("<Double-1>", self._gt_double)
        _Tip.set(self.t_gt["tv"], "Bấm đúp một dòng có đường dẫn hợp lệ để mở file PDF")
        sf = ScrollFrame(self.nb)
        self.settings_panel = SettingsPanel(sf.inner, self)
        self.settings_panel.pack(fill="both", expand=True)
        self.nb.add(sf, text="Cài đặt")
        self.tab_settings = sf
        self.nb.bind("<<NotebookTabChanged>>", lambda e: self._fill_tab())
        self._build_side(self.side.inner)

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
                        "Dán đường dẫn rồi bấm Enter hoặc «Tự lọc» để ghép file ký số DDK / TBXN.")

    def _build_gt_dir_bar(self, parent: ttk.Frame) -> None:
        """Thanh chọn / dán đường dẫn thư mục TB ở đầu tab «Giấy tờ» để tự lọc file ký số."""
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
        self.tv_ov = self._table(t, [("Mã", 60), ("Mức", 110), ("Số TB", 70), ("Vị trí", 110),
                                     ("Nội dung kiểm tra dữ liệu (§5)", 520)], ("Nội dung kiểm tra dữ liệu (§5)",),
                                 height=4)
        _Tip.set(tv, "Bấm đúp một luồng để ẩn/hiện cửa sổ Chrome · chuột phải: mở Chrome, kiểm phiên · "
                     "xem đủ mọi luồng ở tab «Luồng»")

    W_COLS = [("Luồng", 50), ("Cổng", 52), ("Hồ sơ Chrome", 104), ("Tài khoản", 120), ("Cửa sổ", 64),
              ("Số tab", 50), ("TB đang làm", 84), ("Bước đang làm", 230), ("Bắt đầu TB", 72), ("Đã làm", 52),
              ("Lỗi", 40), ("Ghi chú", 240)]

    def _build_tab_workers(self):
        """Tab «Luồng»: thêm/bớt luồng, chọn chế độ đăng nhập (Thủ công / Tự động), xem/đổi nơi lưu
        dữ liệu phiên Chrome và theo dõi từng luồng trực tiếp."""
        t = self._tab("Luồng")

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
        ttk.Button(bar0, text="Bảng đăng nhập…", command=self._open_login).pack(side="left", padx=(0, 4))

        # Hàng 2: điều khiển Chrome & xếp cửa sổ
        bar = ttk.Frame(t)
        bar.pack(fill="x", pady=(0, 4))
        for text, cmd in (("Mở tất cả Chrome", self._open_all_chrome),
                          ("Mở đã chọn", lambda: self.open_chrome_many(self._sel_w())),
                          ("Đóng đã chọn", lambda: self.close_chrome_many(self._sel_w())),
                          ("Kiểm phiên tất cả", self._check_all),
                          ("Ẩn tất cả", lambda: self.hide_show_many(self._all_w(), True)),
                          ("Hiện tất cả", lambda: self.hide_show_many(self._all_w(), False))):
            ttk.Button(bar, text=text, command=cmd).pack(side="left", padx=(0, 4))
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
        self._worker_ctrls.append(b_pdir)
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
        # Phiên đăng nhập
        box = self._side_box(p, "Phiên đăng nhập")
        self.sess_box = ttk.Frame(box)
        self.sess_box.pack(fill="x")
        lm_row = ttk.Frame(box)
        lm_row.pack(fill="x", pady=(4, 0))
        ttk.Label(lm_row, text="Đăng nhập:").pack(side="left")
        ttk.Radiobutton(lm_row, text="Thủ công", value="manual", variable=self.v_login_mode,
                        command=lambda: self.set_login_mode("manual")).pack(side="left", padx=(4, 2))
        ttk.Radiobutton(lm_row, text="Tự động", value="auto", variable=self.v_login_mode,
                        command=lambda: self.set_login_mode("auto")).pack(side="left", padx=(4, 0))
        self._two_buttons(box, ("Mở Chrome ĐN", self._open_all_chrome), ("Kiểm phiên", self._check_all))
        self.b_side_login = ttk.Button(box, text="Mở bảng đăng nhập từng luồng…", command=self._open_login)
        self.b_side_login.pack(fill="x", pady=(4, 0))
        self.b_side_prof = ttk.Button(box, text="Mở thư mục phiên Chrome", command=lambda: self.open_profiles_dir())
        self.b_side_prof.pack(fill="x", pady=(4, 0))
        self._sync_login_mode_ui()
        self._build_session_labels()

        # Dữ liệu
        box = self._side_box(p, "Dữ liệu (.xlsx / CSV UTF-8)")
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
        ttk.Label(box, text="Thư mục TB (file ký số DDK / TBXN):").pack(anchor="w")
        e_dir = ttk.Entry(box, textvariable=self.v_dir)
        e_dir.pack(fill="x", pady=(2, 0))
        self._bind_dir_entry(e_dir, "Dán đường dẫn thư mục TB…")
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
        _Tip.set(b_dp, "Chọn thư mục chứa các thư mục «TB <số>» có file ký số DDK / TBXN")
        _Tip.set(b_df, "Quét lại thư mục TB và tự lọc ghép file DDK + TBXN vào từng TB")
        _Tip.set(b_dc, "Bỏ gán thư mục TB (tắt giai đoạn C)")
        self.side_ctrls += [b_dp, b_df]
        self._dir_clear_btns.append(b_dc)
        self.l_side_dir_hint = ttk.Label(box, textvariable=self.v_dir_hint, wraplength=px(262), justify="left")
        self.l_side_dir_hint.pack(fill="x", pady=(2, 0))
        self._dir_hint_labels.append(self.l_side_dir_hint)
        b1, self.b_exp_iss = self._two_buttons(box, ("File mẫu §4", self._make_sample),
                                               ("Xuất TB lỗi §5", self._export_issues))
        _Tip.set(b1, "Tạo file Excel mẫu (dữ liệu giả) đúng các cột app đọc")
        _Tip.set(self.b_exp_iss, "Xuất toàn bộ lỗi / cảnh báo kiểm tra dữ liệu ra file …_loi_<giờ>.xlsx để sửa Excel")

        # Chạy
        box = self._side_box(p, "Chạy")
        s = self.settings
        self.side_bv = {k: tk.BooleanVar(value=getattr(s, k)) for k in ("stage_a", "stage_b", "dry_run", "hide_chrome")}
        self.v_stage_c = tk.BooleanVar(value=bool(s.scan_dir))

        def cb(text, var, cmd):
            w = ttk.Checkbutton(box, text=text, variable=var, command=cmd)
            w.pack(anchor="w", pady=1)
            self.side_ctrls.append(w)
            return w
        cb("Giai đoạn A: Tiếp nhận", self.side_bv["stage_a"], self._side_changed)
        cb("Giai đoạn B: Nhập đơn → Lãnh đạo", self.side_bv["stage_b"], self._side_changed)
        c = cb("Giai đoạn C: Hoàn tất (cần thư mục quét)", self.v_stage_c, self._toggle_c)
        _Tip.set(c, "Lưu kho hồ sơ quét → Kết ISO → Trả hồ sơ. Bật = chọn thư mục quét, tắt = bỏ thư mục.")
        dr = ttk.Frame(box)
        dr.pack(fill="x", padx=(px(20), 0))
        b_dir = ttk.Button(dr, text="Chọn…", style="Chip.TButton", command=self._pick_dir)
        b_dir.pack(side="right", anchor="n")
        self.side_ctrls.append(b_dir)
        _Tip.set(b_dir, "Chọn / đổi thư mục hồ sơ quét")
        self.l_dir_hint = ttk.Label(dr, textvariable=self.v_dir_hint, wraplength=px(172), justify="left")
        self.l_dir_hint.pack(side="left", fill="x", expand=True)
        self._dir_hint_labels.append(self.l_dir_hint)
        ttk.Separator(box).pack(fill="x", pady=4)
        iso = ttk.Checkbutton(box, text="Tự Kết ISO (mặc định tắt)", variable=tk.BooleanVar(value=False))
        iso.state(["disabled"])
        iso.pack(anchor="w", pady=1)
        _Tip.set(iso, "Chưa hỗ trợ trong bản này – bước Kết ISO luôn dừng ở mốc ⚠ để người làm tự kiểm.")
        cb("Chạy thử (dừng trước nút ⚠)", self.side_bv["dry_run"], self._side_changed)
        cb("Chạy ẩn (đưa cửa sổ ra ngoài)", self.side_bv["hide_chrome"], self._side_changed)
        wr = ttk.Frame(box)
        wr.pack(fill="x", pady=(4, 0))
        ttk.Label(wr, text=f"Số luồng (1–{config.MAX_WORKERS}):").pack(side="left")
        sp = ttk.Spinbox(wr, from_=1, to=config.MAX_WORKERS, width=5, textvariable=self.v_workers,
                         command=self._side_changed)
        sp.pack(side="right")
        sp.bind("<Return>", lambda e: self._side_changed())
        sp.bind("<FocusOut>", lambda e: self._side_changed())
        self.side_ctrls.append(sp)
        _Tip.set(sp, f"Tối đa {config.MAX_WORKERS} luồng. Mỗi luồng = 1 Chrome riêng (khoảng 300–500 MB RAM), "
                     "đăng nhập một lần cho từng luồng – dùng «Tự đăng nhập tất cả» để điền hộ hàng loạt.")

        # Điều khiển
        box = self._side_box(self.side_fixed, "Điều khiển")
        box.pack_configure(pady=(4, 0))
        self.b_run = ttk.Button(box, text="▶ Chạy", style="Run.TButton", command=self._run_click)
        self.b_run.pack(fill="x")
        self.b_pause, self.b_stop = self._two_buttons(box, ("‖ Tạm dừng", self._pause), ("■ Dừng an toàn", self._stop))
        self.pb = ttk.Progressbar(box, mode="determinate")
        self.pb.pack(fill="x", pady=(6, 0))
        self.l_prog = ttk.Label(box, text="", foreground=MUTED, wraplength=px(262), justify="left")
        self.l_prog.pack(fill="x", pady=(2, 0))

        # Xuất kết quả
        box = self._side_box(p, "Xuất kết quả")
        self.b_export = ttk.Button(box, text="Xuất file …_ketqua.xlsx", command=self._export)
        self.b_export.pack(fill="x")
        ttk.Button(box, text="Mở thư mục ảnh lỗi", command=self._open_shots).pack(fill="x", pady=(4, 0))

    def _build_session_labels(self):
        for w in self.sess_box.winfo_children():
            w.destroy()
        self.sess_lbl: dict[int, ttk.Label] = {}
        self.sess_sum = None
        if self.settings.workers > 6:          # 20+ luồng: 1 dòng tóm tắt + các luồng có vấn đề, chi tiết ở tab «Luồng»
            self.sess_sum = ttk.Label(self.sess_box, text="", cursor="hand2", wraplength=px(262), justify="left")
            self.sess_sum.pack(anchor="w")
            self.sess_bad = ttk.Label(self.sess_box, text="", cursor="hand2", wraplength=px(262), justify="left",
                                      foreground=RED)
            self.sess_bad.pack(anchor="w")
            for lb in (self.sess_sum, self.sess_bad):
                lb.bind("<Button-1>", lambda e: self._open_login())
            _Tip.set(self.sess_sum, "Bấm để mở bảng đăng nhập từng luồng · xem từng luồng ở tab «Luồng»")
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
        self.chips = {}
        for key, label in CHIPS:
            b = ttk.Button(bar, text=label, style="Chip.TButton", command=lambda k=key: self._set_filter(k))
            b.pack(side="left", padx=(0, 4))
            if key in CHIP_HINT:
                _Tip.set(b, CHIP_HINT[key])
            self.chips[key] = (b, label)
        self.b_tbchip = ttk.Button(bar, text="", style="ChipOn.TButton", command=self._clear_tb_filter)
        _Tip.set(self.b_tbchip, "Các tab phía trên đang chỉ hiện TB này – bấm để bỏ lọc")
        self.l_shown = ttk.Label(bar, text="", foreground=MUTED)
        self.l_shown.pack(side="right")
        self.b_collapse = ttk.Button(bar, text="▲ Thu gọn trên", command=self._toggle_top)
        self.b_collapse.pack(side="right", padx=(0, 8))
        self.b_retry = ttk.Button(bar, text="Lỗi K-* (0)", command=self._retry_k)
        self.b_retry.pack(side="right", padx=(0, 4))
        _Tip.set(self.b_retry, "Chạy lại các TB lỗi kỹ thuật (K-: hết giờ chờ, mất kết nối…) – không đụng TB lỗi dữ liệu")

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
                                         "Chưa có file? Bấm «File mẫu §4» để tạo file dữ liệu giả.",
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
            return self.set_scan_dir(d, force=True, warn_invalid=True)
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
                self.log_line("ℹ", "Đã bỏ gán thư mục TB (tắt giai đoạn C)")
        else:
            prev = self._dir_preview(s.scan_dir, refresh=True)
            if s.scan_dir:
                nfull = sum(1 for fs in prev.values() if {"DDK", "TBXN"} <= {f["kind"] for f in fs})
                self.log_line("ℹ", f"Tự lọc thư mục TB ({_short(s.scan_dir, 40)}): "
                                   f"{len(prev)} thư mục TB ({nfull} đủ DDK + TBXN) – nạp Excel để ghép")
            else:
                self.log_line("ℹ", "Đã bỏ gán thư mục TB")
            self._refresh()
            self._fill_tab()

    def load_file(self, path: str):
        if self._running():
            messagebox.showwarning("Đang chạy", "Dừng chạy trước khi nạp lại dữ liệu.")
            return
        s = self.settings
        s.stage_c = bool(s.scan_dir)
        ds = excel_io.load(path)
        self.scan_info = scan_dir.attach(ds, s.scan_dir) if s.scan_dir else {}
        validator.validate(ds, stage_c=s.stage_c)
        self.ds = ds
        self.store = StateStore(path)
        for h in ds.hoso:  # khôi phục tiến độ lần chạy trước
            rec = self.store.get(h.tb)
            if self.store.pending_marks(h.tb):
                h.status = ST_KIEMTAY
                h.errors = rec.get("errors", []) or ["Đã bấm nút ⚠ mà chưa thấy xác nhận – kiểm tra tay trên VBDLIS"]
            elif rec.get("status"):
                h.status = rec["status"]
                h.errors = rec.get("errors", []) if rec["status"] not in DONE_LEVEL else []
            h.worker = rec.get("worker", "")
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
        if h.step:
            step = h.step
        elif h.blocked and not (h.status or "").startswith("✗") and b == "loi":
            step = "Kiểm tra §5"
        else:
            step = "—"
        probs = list(h.errors) + [f"{i.code} – {_strip_tb(i.message)}" for i in h.issues if i.level == BLOCK]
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
            if not self.b_tbchip.winfo_ismapped():
                self.b_tbchip.pack(side="left", padx=(6, 4))
        else:
            self.b_tbchip.pack_forget()

    def _clear_tb_filter(self):
        self.selected_tb = ""
        sel = self.tv.selection()
        if sel:
            self.tv.selection_remove(*sel)
        self._paint_tbchip()
        self._fill_tab()

    def _on_select(self, _e=None):
        sel = self.tv.selection()
        if sel and sel[0] != self.selected_tb:
            self.selected_tb = sel[0]
            if self.detail and self.detail.winfo_exists():
                self.detail.show(self._hoso(self.selected_tb))
            self._paint_tbchip()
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
        m.add_command(label="Đã kiểm — đánh dấu xong bước này" + (f" ({target})" if target else ""),
                      state="normal" if target and not running else "disabled",
                      command=lambda: self._mark_checked(h, target, pend))
        m.add_command(label="Cho chạy lại từ đầu giai đoạn",
                      state="normal" if h.status == ST_KIEMTAY and not running else "disabled",
                      command=lambda: self._allow_rerun(h, pend))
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
        if "Lãnh đạo" in text:
            return ST_CHUYENLD, text
        if "Nhập đơn" in text:
            return ST_TIEPNHAN, text
        return "", text

    def _clear_kiemtay(self, h: HoSo, status: str, done: str):
        self.store.update(h.tb, status=status, done=done, errors=[], step="")
        h.status, h.errors, h.step = status, [], ""
        h.issues = [i for i in h.issues if i.code[:2] not in ("W-", "K-", "S-", "M-")]
        self._update_row(h)
        self._refresh()
        self._fill_tab()

    def _mark_checked(self, h: HoSo, new: str, pend: str):
        if not new or self._running():
            return
        if not messagebox.askyesno("Đã kiểm tay", (
                f"TB {h.tb}: bạn đã mở VBDLIS và thấy bước «{pend}» ĐÃ thực hiện xong?\n\n"
                f"App sẽ ghi TB này là «{new}» và lượt sau chạy tiếp giai đoạn kế tiếp.")):
            return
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
        self._tab_dirty = False
        try:
            idx = self.nb.index("current")
        except tk.TclError:
            return
        fill = [self._fill_overview, self._paint_workers, self._fill_bn, self._fill_chu, self._fill_thua,
                self._fill_gt]
        if idx < len(fill):
            try:
                fill[idx]()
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
        if not self.ds and s.scan_dir and os.path.isdir(s.scan_dir):
            prev = self._dir_preview(s.scan_dir)
            nfull = sum(1 for fs in prev.values() if {"DDK", "TBXN"} <= {f["kind"] for f in fs})
            nlong = sum(1 for fs in prev.values() for f in fs if len(f["path"]) >= 260)
            self._set_cards(d["c1"], [f"{nfull} / {len(prev)}", len(prev) - nfull, nlong, 0])
            self._set_cards(d["c2"], ["Bật (chờ nạp Excel)", 0, 0])
            d["c2"][0].configure(style="ValSm.TLabel")
            rows, tags = [], []
            for tb, tb_files in prev.items():
                for kind, label in (("DDK", "Đơn đăng ký (DDK)"), ("TBXN", "Thông báo xác nhận (TBXN)")):
                    fs = [f for f in tb_files if f["kind"] == kind]
                    if not fs:
                        rows.append((tb, label, "(thiếu)", "✗ Thiếu file"))
                        tags.append("block")
                        continue
                    for f in fs:
                        long_ = len(f["path"]) >= 260
                        chk = (f"⚠ Đường dẫn dài {len(f['path'])} ký tự") if long_ else "✓ Có (chờ nạp Excel)"
                        rows.append((tb, label, f["path"], chk))
                        tags.append("warn" if long_ else "muted")
            self._refill(d["tv"], rows, tags)
            self._refill(d["iss"], [], [])
            return
        all_p = [i for h in hs for i in h.issues if i.code.startswith("P")]

        def full(h):
            return {"DDK", "TBXN"} <= {f["kind"] for f in h.files}
        nfull = sum(1 for h in hs if full(h))
        self._set_cards(d["c1"], [f"{nfull} / {len(hs)}", (len(hs) - nfull) if s.scan_dir else "—",
                                  sum(1 for i in all_p if i.code == "P03"), sum(1 for i in all_p if i.level == BLOCK)])
        self._set_cards(d["c2"], ["Bật" if s.scan_dir else "Tắt (chưa gán thư mục quét)",
                                  sum(1 for h in hs if self._level(h) >= 3),
                                  sum(1 for h in hs if h.status == ST_KIEMTAY)])
        d["c2"][0].configure(style="ValSm.TLabel")
        rows, tags = [], []
        if s.scan_dir or any(h.files for h in hs):
            for h in shown:
                for kind, label in (("DDK", "Đơn đăng ký (DDK)"), ("TBXN", "Thông báo xác nhận (TBXN)")):
                    fs = [f for f in h.files if f["kind"] == kind]
                    if not fs:
                        rows.append((h.tb, label, "(thiếu)", "✗ Thiếu file"))
                        tags.append("block")
                        continue
                    for f in fs:
                        long_ = len(f["path"]) >= 260
                        ok = os.path.isfile(f["path"])
                        chk = ("⚠ Đường dẫn dài " + str(len(f["path"])) + " ký tự") if long_ else \
                            ("✓ Có" if ok else "✗ Không thấy file")
                        rows.append((h.tb, label, f["path"], chk))
                        tags.append("warn" if long_ else ("" if ok else "block"))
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
        for n in range(1, s.workers + 1):
            st, tb, note = self.workers_state.get(n, ("", "", ""))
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
            else:
                state = {"xong": "✓ hết việc", "dừng": "đã dừng"}.get(st) or f"● Rảnh ({smsg})"
            hid = self.hidden.get(n)
            bad = st == "lỗi" or sst in ("err", "login", "tabs")
            cap = st == "captcha"
            running = st in ("chạy", "captcha") and bool(tb)
            cnt["lỗi" if bad else "chạy" if running else "xong" if st == "xong" else "rảnh"] += 1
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
            f"{s.workers} luồng · Đăng nhập: {lm_txt} · ▶ đang làm {cnt['chạy']} · ● rảnh {cnt['rảnh']} · "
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
                   + "Thư mục chứa các thư mục con «TB <số>», mỗi thư mục có PDF …DDK.pdf và …TBXN.pdf")
        if not s.scan_dir:
            self._hint(self.v_dir_hint, "Chưa gán thư mục TB (không bắt buộc)")
            dir_fg = MUTED
        elif not os.path.isdir(s.scan_dir):
            self._hint(self.v_dir_hint, "⛔ Không thấy thư mục này nữa – chọn lại")
            dir_fg = RED
        elif not ds:
            prev = self._dir_preview(s.scan_dir)
            n = len(prev)
            nfull = sum(1 for fs in prev.values() if {"DDK", "TBXN"} <= {f["kind"] for f in fs})
            self._hint(self.v_dir_hint, f"{_short(s.scan_dir)}: {n} thư mục TB ({nfull} đủ DDK + TBXN)")
            dir_fg = GREEN if n and nfull == n else AMBER
        else:
            full = sum(1 for h in ds.hoso if {"DDK", "TBXN"} <= {f["kind"] for f in h.files}
                       and not any(i.code.startswith("P") and i.level == BLOCK for i in h.issues))
            tot = len(ds.hoso)
            if full == tot:
                self._hint(self.v_dir_hint, f"✓ {_short(s.scan_dir)}: {full}/{tot} TB đủ DDK + TBXN")
                dir_fg = GREEN
            else:
                self._hint(self.v_dir_hint, f"⚠ {_short(s.scan_dir)}: {full}/{tot} TB đủ file · {tot - full} thiếu / sai")
                dir_fg = AMBER
        for lb in self._dir_hint_labels:
            lb.configure(foreground=dir_fg)
            _Tip.set(lb, dir_tip)
        has_dir = bool(s.scan_dir)
        dir_ok = has_dir and os.path.isdir(s.scan_dir)
        # điều khiển
        ok, why = self._can_run()
        self._paint_run_btn(ok)
        stopping = running and self.engine._stop.is_set()
        self.b_pause.state(["!disabled"] if running and not stopping else ["disabled"])
        self.b_pause.configure(text="▶ Chạy tiếp" if running and self.engine.paused else "‖ Tạm dừng")
        self.b_stop.state(["!disabled"] if running and not stopping else ["disabled"])
        self.b_stop.configure(text="… đang dừng" if stopping else "■ Dừng an toàn")
        for w in self.side_ctrls:
            w.state(["disabled"] if running else ["!disabled"])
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
        self.b_retry.configure(text=f"» Chạy lại lỗi K-* ({nk})" if nk else "Lỗi K-* (0)")
        self.b_retry.state(["!disabled"] if nk and not running else ["disabled"])
        self._paint_progress()
        self._paint_filter()
        self._paint_status()
        self._paint_banner(ok, why)
        self._tab_dirty = True

    def _paint_run_btn(self, ok: bool | None = None):
        if ok is None:
            ok = self._can_run()[0]
        n = len(self.checked)
        self.b_run.configure(text=f"▶ Chạy ({n} dòng đã chọn)" if n else "▶ Chạy")
        self.b_run.state(["!disabled"] if ok and not self._running() else ["disabled"])

    def _paint_status(self):
        s = self.settings
        hs = self.ds.hoso if self.ds else []
        c = collections.Counter(bucket(h) for h in hs)
        text = (f"Tổng {len(hs)} TB · ✓ {c['xong']} · ◐ {c['do']} · ⚠ {c['kiemtay']} · ✗ {c['loi']} · Chờ {c['chua']}"
                + (f" · ▶ {c['dang']}" if c["dang"] or self._running() else ""))
        self.l_stat.configure(text=text)
        self.l_mode.configure(text="Chế độ: " + ("Mô phỏng" if s.mode == "demo" else "Thật (VBDLIS)") + " · "
                              + ("Chạy thử (an toàn)" if s.dry_run else "Bấm thật các nút ⚠")
                              + (" · Chạy ẩn" if s.hide_chrome else ""),
                              foreground=INK if s.dry_run or s.mode == "demo" else RED)

    def _paint_progress(self):
        ds = self.ds
        if not ds:
            self.pb.configure(maximum=1, value=0)
            self.l_prog.configure(text="Chưa có dữ liệu – chọn file Excel ở mục Dữ liệu.")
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
            last = 3 if self.settings.scan_dir else 2
            fin = sum(1 for h in ds.hoso if self._level(h) >= last)
            self.pb.configure(maximum=max(len(ds.hoso), 1), value=fin)
            self.l_prog.configure(text=f"{fin} / {len(ds.hoso)} TB đã xong tới "
                                  + ("Trả hồ sơ" if last == 3 else "Chuyển LĐ")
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
                     "sẽ tự chạy tiếp khi CAPTCHA biến mất hoặc khi bạn bấm «Tiếp tục».",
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
            if nb:   # TB lỗi dữ liệu luôn bị bỏ qua – app chỉ nhập TB đủ dữ liệu
                b = ("skip", AMBER, f"⚠ {nb} TB sai/thiếu dữ liệu sẽ bị bỏ qua, chỉ nhập {len(ds.hoso) - nb} TB đủ dữ liệu. "
                     "Lý do ở cột «Vấn đề / Lỗi» và «Xuất TB lỗi §5»; sửa Excel rồi «Kiểm tra» nếu muốn nhập cả các TB này.",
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
        if ok and s.scan_dir and not os.path.isdir(s.scan_dir):
            return False, "Không thấy thư mục quét đã gán – chọn lại hoặc bấm «Bỏ»"
        if ok and s.mode == "real":
            return False, ("Chế độ Thật: bản này mới có Đăng nhập / Kiểm tra phiên; các bước nhập VBDLIS chưa port – "
                           "vào tab Cài đặt chọn Mô phỏng để thử luồng chạy")
        if ok and not (s.stage_a or s.stage_b or s.scan_dir):
            return False, "Chưa bật giai đoạn nào – tick Giai đoạn A / B / C ở mục Chạy"
        return ok, why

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
        s.stage_c = bool(s.scan_dir)
        try:
            config.save_settings(s)
        except OSError:
            pass
        self.workers_state = {}
        self.w_since = {}
        if s.hide_chrome and s.mode == "real":       # engine tự đưa cửa sổ ra ngoài sau khi gắn phiên
            for k in range(1, s.workers + 1):
                self.hidden[k] = True
        ACTIVE.clear()
        self.engine = Engine(self.ds, copy.copy(s), self.events, self.store,  # bản sao cài đặt riêng cho lượt chạy
                             shot_dir=os.path.join(config.data_dir(), "anh-loi"), only=only)
        n = self.engine.start()
        self.prog = (0, n)
        self.run_t0 = time.monotonic()
        nb = sum(1 for h in self.ds.hoso if h.blocked)
        self.log_line("ℹ", f"Bắt đầu: {n} TB, {min(s.workers, max(n, 1))} luồng, giai đoạn {'+'.join(s.stages)}"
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
            self.log_line("ℹ", f"Bấm Tiếp tục sau khi giải CAPTCHA ({who})")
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
                        h.status, h.step, h.worker = data["status"], data["step"], data["worker"]
                        h.finished_at, h.screenshot = data["finished_at"], data["screenshot"]
                        h.errors = data.get("errors", h.errors)
                        if "rt_issues" in data:
                            static = [i for i in h.issues if i.code[:2] not in ("W-", "K-", "S-", "M-")]
                            h.issues = static + data["rt_issues"]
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
                                           f"{c.get('lock', 0)} cần kiểm tra tay")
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
        self.v_stage_c.set(bool(s.scan_dir))
        self.v_workers.set(str(s.workers))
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
        if hasattr(self, "b_side_login"):
            self.b_side_login.configure(
                text="Tự động đăng nhập (TK + MK + mã)…" if is_auto else "Mở bảng đăng nhập thủ công…")
            _Tip.set(self.b_side_login,
                     "Gõ tài khoản, mật khẩu, mã Google Authenticator một lần – app điền cho các luồng" if is_auto else
                     "Mở bảng quản lý từng luồng Chrome (mở, kiểm tra, ẩn/hiện, mở thư mục phiên)")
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

    def settings_changed(self):
        s = self.settings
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

'''

# ==============================================================================
# TRÌNH NẠP GÓI TRONG BỘ NHỚ & ĐIỂM KHỞI CHẠY
# ==============================================================================

class _AllInOneLoader(importlib.abc.MetaPathFinder, importlib.abc.Loader):
    def find_spec(self, fullname, path, target=None):
        if fullname not in _SOURCES:
            return None
        is_pkg = fullname == "vbdlis_auto"
        spec = importlib.machinery.ModuleSpec(fullname, self, is_package=is_pkg)
        if is_pkg:
            spec.submodule_search_locations = []
        return spec

    def create_module(self, spec):
        return None

    def exec_module(self, module):
        name = module.__name__
        src = _SOURCES[name].lstrip("\n")
        module.__file__ = f"<all_in_one>/{name.replace('.', '/')}.py"
        if name == "vbdlis_auto":
            module.__package__ = "vbdlis_auto"
            module.__path__ = []
        else:
            module.__package__ = "vbdlis_auto"
        exec(compile(src, module.__file__, "exec"), module.__dict__)


def install() -> None:
    """Đăng ký gói vbdlis_auto từ chính file này (ưu tiên hơn thư mục bên ngoài)."""
    for k in [k for k in sys.modules if k == "vbdlis_auto" or k.startswith("vbdlis_auto.")]:
        del sys.modules[k]
    sys.meta_path[:] = [f for f in sys.meta_path if not isinstance(f, _AllInOneLoader)]
    sys.meta_path.insert(0, _AllInOneLoader())


def main(argv=None) -> None:
    install()
    from vbdlis_auto.ui import main as ui_main
    ui_main(argv)


if __name__ == "__main__":
    main()
