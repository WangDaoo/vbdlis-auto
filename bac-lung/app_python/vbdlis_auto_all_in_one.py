r"""VBDLIS Auto – Bắc Lũng – Bản gộp 1 file Python duy nhất (All-in-One).

Chứa toàn bộ mã nguồn của gói vbdlis_auto (models, config, catalog, parsing, scan_dir,
validator, excel_io, state, sbn_match, cdp, chrome, np_lib, engine, journal, ghi_mau, phat_lai_mau,
tao_file_mau, ui) dưới dạng mã nguồn thuần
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
    hoan: bool = False                         # ⏸ Tạm hoãn (người dùng đặt) – app không chạy TB này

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
_SOURCES['vbdlis_auto.config'] = r'''"""Thư mục dữ liệu và cài đặt (settings.json). Không lưu mật khẩu / mã OTP."""
from __future__ import annotations

import json
import os
import threading
from dataclasses import asdict, dataclass, field

APP_NAME = "VbdlisAuto"
BASE_URL = "https://bgi.mplis.gov.vn/"
BASE_PORT = 9221            # luồng N dùng cổng 9221+N
MAX_WORKERS = 32          # cổng 9222…9253; mỗi luồng 1 hồ sơ Chrome riêng, khoảng 300–500 MB RAM/luồng
LOGIN_MODES = ("manual", "auto")   # manual = Đăng nhập thủ công | auto = Tự động đăng nhập
NGHIEP_VU = "bac_lung"
BL_PHUONG_XA = "7498"                       # Xã Bắc Lũng (xã Yên Sơn - huyện Lục Nam cũ)
BL_QUY_TRINH = "BNI_XA_KH2959_DK_KCG"       # XA_KH2959: Đăng ký đất đai … lần đầu (Thực hiện KH 2959)
# Cài đặt cũ (bản Việt Yên) lưu giá trị Phường Việt Yên → khi đổi sang nghiệp vụ Bắc Lũng thì bỏ các ô này
_DOI_NGHIEP_VU = ("phuong_xa", "quy_trinh")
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


def parse_luong(text: str, workers: int) -> tuple[list[int], str]:
    """Ô «Chỉ chạy luồng»: «2», «2,3», «2-4» (trống = mọi luồng 1…workers). Trả (danh sách luồng, lỗi)."""
    t = str(text or "").replace(";", ",").replace(" ", ",").strip(", ")
    if not t:
        return list(range(1, workers + 1)), ""
    out: list[int] = []
    for part in (x for x in t.split(",") if x):
        a, _, b = part.partition("-")
        try:
            lo, hi = int(a), int(b or a)
        except ValueError:
            return [], f"Ô «Chỉ chạy luồng» không hiểu «{part}» – ghi số luồng, vd 2 hoặc 2,3 hoặc 2-4"
        if lo > hi:
            lo, hi = hi, lo
        for n in range(lo, hi + 1):
            if not 1 <= n <= workers:
                return [], f"Không có luồng {n} (Số luồng đang là {workers}) – sửa ô «Chỉ chạy luồng» hoặc tăng Số luồng"
            if n not in out:
                out.append(n)
    return sorted(out), ""


# Chữ tên tài khoản ở thanh trên cùng VBDLIS: có thể là «bgi.xxx» hoặc tên không tiền tố («abcct123»).
# Lọc ở trang (JS): chữ liền, không dấu, bắt đầu bằng chữ cái; có số / dấu chấm / gạch dưới, hoặc nằm trong <b>/<strong>.
ACCOUNT_JS = r"""((el, t) => /^[a-z][\w.@-]{2,49}$/i.test(t)
  && (/[\d._@]/.test(t) || /^(B|STRONG)$/.test(el.tagName) || !!el.closest('.user-info, .dropdown-user, .user-name, .username')))"""


def judge_login(names, tai_khoan: str) -> tuple[bool, str]:
    """Chọn tài khoản đang đăng nhập từ các tên đọc được ở đầu trang, so với tài khoản cài đặt (nếu có)."""
    ns = sorted({str(x).strip().lower() for x in (names or []) if str(x).strip()})
    acc = (tai_khoan or "").strip().lower()
    if acc and acc in ns:
        return True, acc
    if not ns:
        return False, "S-DANGXUAT – không đọc được tên tài khoản ở đầu trang (chưa đăng nhập?)"
    if len(ns) > 1:
        if acc:
            return False, f"W-TAIKHOAN – không thấy {acc} ở đầu trang (thấy: {', '.join(ns[:5])})"
        return False, (f"S-DANGXUAT – thấy nhiều chữ giống tên tài khoản ({', '.join(ns[:5])}) – "
                       "điền ô «Tài khoản đang dùng» ở tab Cài đặt")
    me = ns[0]
    if acc and me != acc:
        return False, f"W-TAIKHOAN – đang đăng nhập {me}, khác tài khoản cài đặt {acc}"
    return True, me


@dataclass
class Settings:
    base_url: str = BASE_URL
    chrome_path: str = ""          # trống = tự tìm
    chromedriver_path: str = ""    # trống = Selenium Manager tự tải (cần mạng, hỏi trước)
    profiles_dir: str = ""         # trống = mặc định <data_dir>/profiles (lưu phiên Chrome w1, w2, …)
    login_mode: str = "manual"     # manual (Đăng nhập thủ công) | auto (Tự động đăng nhập)
    workers: int = 2
    chi_luong: str = ""            # chỉ chạy các luồng này, vd «2» / «2,3» / «2-4»; trống = mọi luồng 1…workers
    mode: str = "demo"             # demo | real
    dry_run: bool = True           # Chạy thử: dừng trước mọi nút ⚠ không hoàn tác được
    only_valid: bool = False       # Chỉ chạy TB đạt chuẩn (mặc định: nghiêm ngặt)
    stage_a: bool = True           # Tiếp nhận hồ sơ
    stage_b: bool = True           # Nhập đơn đăng ký → chuyển LĐ
    stage_c: bool = False          # Hồ sơ quét → Kết ISO → Trả hồ sơ
    tai_khoan: str = ""            # tài khoản chuyên viên, đúng chữ ở đầu trang VBDLIS (vd abcct123, bgi.xxx)
    nghiep_vu: str = NGHIEP_VU     # quy trình nghiệp vụ đang dùng (Xã Bắc Lũng theo video 3 bước)
    phuong_xa: str = BL_PHUONG_XA  # mã (value) hoặc chữ đầu của lựa chọn trong ô Phường/Xã
    quy_trinh: str = BL_QUY_TRINH  # mã (value) hoặc chữ đầu của lựa chọn trong ô Quy trình/Thủ tục
    dieu_kien_cap_giay: str = "Chưa đủ điều kiện cấp giấy"
    dang_ky_lan_dau: bool = True
    # --- Xã Bắc Lũng (theo video «Nhập bước 1», «Nhập bước 2», «Bước 4») ---
    ten_giay_to_tn: str = "Đơn đăng ký+GT"            # Tiếp nhận: tên giấy tờ đính kèm (tải lên PDF, tick Đã ký số)
    # 1 chuyên viên + 1 lãnh đạo: chuyên viên nhận ở «2. Chuyên viên» và «5. Trả kết quả», lãnh đạo ở «3. Lãnh đạo»
    # Không ghi sẵn tài khoản thật trong mã (repo công khai): điền ở tab Cài đặt, lưu trong settings.json trên máy.
    tk_chuyen_vien: str = ""                           # Tiếp nhận → «2. Chuyên viên»; Hoàn tất → «5. Trả kết quả»
    tk_lanh_dao: str = ""                             # Nhập đơn → «3. Lãnh đạo UBND xã»
    thoi_han_nn: str = "50 năm kể từ ngày cấp Giấy chứng nhận"     # thửa nông nghiệp (LUC, BHK, CLN…)
    nguon_goc_nn: str = "Nhà nước giao đất không thu tiền sử dụng đất"
    thoi_han_dat_o: str = "Lâu dài"                   # thửa đất ở (ONT/ODT)
    nguon_goc_dat_o: str = "2"                        # mã lựa chọn (theo tiện ích Bắc Lũng) hoặc chữ hiển thị
    loai_hsq_don: str = "Đơn đăng ký"                 # Lưu kho hồ sơ quét: Loại của dòng ĐƠN ĐĂNG KÝ
    loai_hsq_giay_to: str = "Giấy tờ hồ sơ"           # … dòng GIẤY TỜ
    loai_hsq_thong_bao: str = "Thông báo xác nhận kết quả đăng ký"   # … dòng THÔNG BÁO THỬA
    tu_ket_iso: bool = True                           # Hoàn tất: tự bấm Kết ISO; tắt = dừng trước Kết ISO để làm tay
    tre_thao_tac_ms: int = 1500                       # nghỉ giữa các thao tác trên trang (như tiện ích)
    noi_cap: str = "Cục Cảnh sát Quản lý hành chính về TTXH"
    demo_loi_pct: int = 15         # Mô phỏng: % TB gặp lỗi giả
    demo_toc_do: float = 1.0       # Mô phỏng: hệ số thời gian (nhỏ = nhanh)
    scan_dir: str = ""             # thư mục hồ sơ quét (chứa các thư mục «TB <số>»); có → chạy cả giai đoạn C
    hide_chrome: bool = False      # sau khi đăng nhập: đưa cửa sổ Chrome ra ngoài màn hình
    che_do_nhe: bool = False       # Chế độ nhẹ: không tải ảnh/font, ẩn khối nặng, không chờ trang tải hết
    nhe_chan: str = NHE_CHAN_MAC_DINH   # mẫu địa chỉ không tải (cách nhau bởi dấu cách), vd *.png *tile*
    nhe_an: str = ""               # bộ chọn CSS các khối cần ẩn (cách nhau bởi dấu phẩy), vd #map, .footer
    ghi_mau: str = "tat"           # Ghi mẫu cho web giả lập khi chạy thật: tat | mot (luồng đầu) | tatca
    ghi_mau_moi_loai: int = 3      # số mẫu tối đa mỗi loại trang / yêu cầu (dùng chung mọi luồng)
    ghi_mau_toi_da_mb: int = 300   # dung lượng tối đa một lượt ghi
    ghi_mau_captcha: int = 30      # số ảnh CAPTCHA slider tối đa một lượt (0 = không ghi CAPTCHA)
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
    if raw.get("nghiep_vu") != NGHIEP_VU:
        for k in _DOI_NGHIEP_VU:
            raw.pop(k, None)
        raw["nghiep_vu"] = NGHIEP_VU
    for k, v in raw.items():
        if hasattr(s, k) and k != "stages":
            setattr(s, k, v)
    s.workers = max(1, min(MAX_WORKERS, int(s.workers or 1)))
    if s.login_mode not in LOGIN_MODES:
        s.login_mode = "manual"
    s.profiles_dir = str(s.profiles_dir or "").strip()
    s.chi_luong = str(s.chi_luong or "").strip()
    if s.ghi_mau not in ("tat", "mot", "tatca"):
        s.ghi_mau = "tat"
    try:
        s.ghi_mau_moi_loai = max(1, min(50, int(s.ghi_mau_moi_loai)))
        s.ghi_mau_toi_da_mb = max(10, min(5000, int(s.ghi_mau_toi_da_mb)))
    except (TypeError, ValueError):
        s.ghi_mau_moi_loai, s.ghi_mau_toi_da_mb = 3, 300
    try:
        s.ghi_mau_captcha = max(0, min(500, int(s.ghi_mau_captcha)))
    except (TypeError, ValueError):
        s.ghi_mau_captcha = 30
    try:
        s.tre_thao_tac_ms = max(0, min(10000, int(s.tre_thao_tac_ms)))
    except (TypeError, ValueError):
        s.tre_thao_tac_ms = 1500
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
    'W-THUA-TONTAI': ('A', 'warn', 'THÔNG BÁO – Thửa đất đã tồn tại (Tiếp nhận) – bỏ qua thêm thửa, Nhập đơn thêm sau, làm tiếp'),
    'W-TONTAI-MOITHUA': ('B', 'skip_tb', 'Thửa đã tồn tại (trong cửa sổ Nhập đơn đăng ký) – tạm hoãn cả TB, không lưu đơn thiếu thửa (tiện ích 1.22.3)'),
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
    'W-MANHINH': ('any', 'skip_tb', 'Màn hình trên Chrome không đúng / đã đổi so với lúc bấm – mở lại đúng hồ sơ rồi bấm lại'),
    'W-DUP-HOSOSO': ('C', 'skip_tb', 'Có <n> hồ sơ cùng số biên nhận <KH…> (ngày tiếp nhận khác nhau – trùng?)'),
    'W-TRAHOSO-Q': ('C', 'warn', 'Bạn có thật sự muốn trả hồ sơ hay không? – Đồng ý / Không'),
    'W-LUUHOSO-Q': ('A', 'warn', 'XÁC NHẬN THÊM MỚI HỒ SƠ – Bạn có thật sự muốn thêm mới hồ sơ hay không?'),
    'W-CHUYEN-Q': ('any', 'warn', 'Hộp xác nhận chuyển tiếp – Bạn có muốn chuyển tiếp hồ sơ?'),
    'W-TOAST-LOI': ('any', 'skip_tb', 'Trang báo lỗi: "<nội dung toast>"'),
    'K-TIMEOUT': ('any', 'retry', 'Hết thời gian chờ phần tử / trang phản hồi'),
    'K-KHONGTHAY': ('any', 'retry', 'Không tìm thấy nút / ô cần điền trên trang'),
    'K-CRASH': ('any', 'stop_worker', 'Chrome / ChromeDriver bị tắt đột ngột hoặc không phản hồi'),
    'K-NGOAILE': ('any', 'stop_worker', 'Lỗi chương trình ngoài dự kiến, đã dừng luồng'),
    'M-CHUARO': ('any', 'lock_M', 'Lỗi chương trình khi còn mốc chưa xác nhận, kiểm tra tay trên VBDLIS'),
    'K-TRANG-LAI': ('any', 'retry', 'Trang VBDLIS tải lại bất ngờ giữa chừng'),
    'K-CUASO-SAI': ('B', 'retry', 'Cửa sổ hiện không phải cửa sổ cần điền (đang mở cửa sổ khác)'),
    'S-DANGXUAT': ('login', 'stop_worker', 'Phiên đăng nhập hết hạn – bị đưa về trang đăng nhập'),
    'S-CAPTCHA': ('C', 'wait_captcha', 'Vui lòng giải CAPTCHA trên cửa sổ Chrome rồi bấm Tiếp tục'),
    'M-LUUHOSO': ('A', 'lock_M', 'Đã bấm Lưu hồ sơ nhưng chưa xác nhận – cần kiểm tra tay trên VBDLIS'),
    'M-THUCTHI': ('any', 'lock_M', 'Đã bấm Thực thi chuyển bước nhưng chưa xác nhận – cần kiểm tra tay'),
    'M-KETISO': ('C', 'lock_M', 'Kết ISO chưa xác nhận xong (đã bấm Thực hiện mà chưa thấy thành công, hoặc trang chưa tự tích «Đã xử lý») – kiểm tra tay; đã Kết ISO thật thì tích tay «Đã xử lý» rồi chọn «Đã kiểm» / chạy lại'),
    'M-TRAHOSO': ('C', 'lock_M', 'Đã bấm Thực hiện Trả hồ sơ nhưng chưa xác nhận xong – kiểm trên VBDLIS: hồ sơ đã rời danh sách «Xử lý công việc» là đã trả, chọn «Đã kiểm»'),
    'W-CHOHOSO-LD': ('C', 'warn', 'Không tìm thấy hồ sơ trong Danh sách hồ sơ thụ lý – TB vẫn đang chờ Lãnh đạo ký'),
    'W-SBN-THIEU': ('B', 'skip_tb', 'TB chưa có Số biên nhận – chạy Tiếp nhận trước hoặc ghi Số biên nhận (15 số) vào Excel'),
    'W-THIEUFILE': ('any', 'skip_tb', 'Thiếu file PDF cần tải lên Lưu kho hồ sơ quét (Đơn đăng ký / Thông báo thửa)'),
    'W-KHONGTHAYHS': ('any', 'skip_tb', 'Không tìm thấy hồ sơ theo Số biên nhận trong Danh sách hồ sơ thụ lý (chưa tới lượt / đã chuyển đi)'),
    'M-PHAPLY': ('C', 'lock_M', 'Đã bấm Thực hiện Cập nhật dữ liệu pháp lý nhưng chưa xác nhận xong – cần kiểm tra tay trên VBDLIS (xong thật thì tích «Đã xử lý» rồi chọn «Đã kiểm»)'),
    'M-GIAYTO': ('C', 'lock_M', 'Đã tải / Cập nhật Giấy tờ đính kèm nhưng chưa xác nhận xong – cần kiểm tra tay (lượt chạy lại app mở tác vụ xem: đủ dòng + tập tin + «gửi về một cửa» thì chỉ Đóng, thiếu thì làm tiếp)'),
    'M-LUUKHO': ('C', 'lock_M', 'Đã bấm Cập nhật Lưu kho hồ sơ quét nhưng chưa xác nhận xong – kiểm tra tay trên VBDLIS: đủ hồ sơ quét (Đơn + Thông báo) thì tích «Đã xử lý» rồi chọn «Đã kiểm»'),
    'W-KETISO-TAY': ('C', 'skip_tb', 'Đang để Kết ISO làm tay – Kết ISO trên VBDLIS rồi chạy lại, app tự bỏ qua bước đã tích'),
    'M-SOTHUTU': ('B', 'lock_M', 'Đã bấm «…» lấy Số thứ tự hồ sơ nhưng chưa thấy số – kiểm tra tay (mỗi lần bấm VBDLIS cấp một số mới, app không bấm lại)'),
    'W-KETISO-TICK': ('C', 'warn', 'Kết ISO xong mà ô «Đã xử lý» của Kết ISO chưa tự tích – xem trên VBDLIS'),
    'W-GHICHU': ('any', 'warn', 'Ghi chú khi chạy (trang báo, tool đã xử lý theo tiện ích rồi làm tiếp)'),
    'W-5TB-LIEN': ('any', 'stop_worker', '5 TB liên tiếp tạm hoãn không làm được bước nào – có thể trang đổi giao diện hoặc mạng lỗi'),
    'W-TRUNG-THUA-ALL': ('A', 'skip_tb', 'Mọi thửa của TB <x> đều bị bỏ qua – không còn thửa nào để tiếp nhận'),
    'W-NHIEU-TB-MADON': ('B', 'skip_tb', 'Mã đơn <x> khớp cả TB <a>, <b>, … (dữ liệu trùng số biên nhận) – chọn đúng TB rồi bấm Chạy cả TB'),
    'W-TAIKHOAN': ('B', 'skip_tb', 'Tài khoản đang đăng nhập là "<me>", khác ô «Tài khoản đang dùng» trong cài đặt ("<acc>") – sửa ở tab Cài đặt, mục «Tài khoản chuyển tiếp»'),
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

import os
import re
import unicodedata
from itertools import combinations

PREFIX_SBN = "KH 2959.07777."

# Mặc định theo video Xã Bắc Lũng («Nhập bước 2»); khi chạy thật app lấy giá trị trong Cài đặt.
THOI_HAN_MAC_DINH = "50 năm kể từ ngày cấp Giấy chứng nhận"
THOI_HAN_DAT_O = "Lâu dài"
NGUON_GOC_MAC_DINH = "Nhà nước giao đất không thu tiền sử dụng đất"
NGUON_GOC_DAT_O = "Công nhận QSDĐ như giao đất có thu tiền sử dụng đất"
# Xã = nông thôn → thửa đất ở điền ONT (bản Phường Việt Yên cũ điền ODT).
# R15: ONT/CLN được chuẩn hoá thành ONT+CLN lúc đọc.
MDSD_DAT_O = {"ONT", "ODT", "ONT+CLN", "CLN+ONT", "ODT+CLN", "CLN+ODT"}
MDSD_DAT_O_DIEN = "ONT"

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

SBN_RE = re.compile(r"^KH 2959\.07777\.\d+\.\d+(-\d+\.\d+)*$")   # dạng cũ (Phường Việt Yên)
SBN_SO_RE = re.compile(r"^\d{15}$")    # Bắc Lũng: VBDLIS tự cấp lúc Lưu Tiếp nhận, vd 749812026001234


def sbn_hop_le(sbn: str) -> bool:
    return bool(SBN_SO_RE.match(sbn or "") or SBN_RE.match(sbn or ""))


def build_bien_nhan(raw: str, thua: list[dict] | None = None) -> str:
    """Chuẩn hoá Số biên nhận ghi trong Excel. Trống → "" (VBDLIS cấp số lúc Tiếp nhận, không tự ghép)."""
    s = re.sub(r"\s+", " ", str(raw or "")).strip()
    if not s:
        return ""
    if re.fullmatch(r"[\d\s.]+", s) and len(re.sub(r"\D", "", s)) == 15:
        return re.sub(r"\D", "", s)       # 7498 1202 6001 234 → 749812026001234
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

# Loại file:
#   DDK  – Đơn đăng ký (DON DANG KY_07498_signed.pdf, …DDK…)
#   GT   – Giấy tờ (GIAY TO_07498_signed.pdf)
#   TBT  – Thông báo của 1 thửa: CHUACOGIAY_07498_{tờ}_{thửa}-TB[_signed].pdf hoặc «TBT {tờ}_{thửa}.pdf» (có to/thua)
#   TBXN – Thông báo xác nhận (dạng cũ, 1 file cho cả hồ sơ)
_TBT_RE = re.compile(r"(?:^| )(\d+) (\d+) tb(?: |$)")
_TBT2_RE = re.compile(r"(?:^| )tbt (\d+) (\d+)(?: |$)")    # «TBT 56_399.pdf» (thư mục TB đợt 2)


def file_info(name: str) -> dict:
    """Đoán loại file theo tên → {"kind", "signed", "to", "thua"} ("kind" rỗng nếu không nhận ra)."""
    base = os.path.splitext(os.path.basename(str(name or "")))[0]
    n = re.sub(r"[^a-z0-9]+", " ", norm(base)).strip()
    w = " " + n + " "
    out = {"kind": "", "signed": " signed " in w, "to": "", "thua": ""}
    m = _TBT_RE.search(n) or _TBT2_RE.search(n)
    if m:
        out.update(kind="TBT", to=str(int(m.group(1))), thua=str(int(m.group(2))))
    elif " ddk " in w or " don dang ky " in w:
        out["kind"] = "DDK"
    elif " tbxn " in w or " thong bao xac nhan " in w:
        out["kind"] = "TBXN"
    elif " giay to " in w or w.startswith(" gt "):
        out["kind"] = "GT"
    return out


def parse_file_line(line: str) -> dict:
    s = str(line).strip().strip("\"'")
    kind = ""
    # R14: khớp trực tiếp, không qua norm(); «D:\…» là ổ đĩa chứ không phải tiền tố
    m = re.match(r"^(ddk|don\s*dang\s*ky|don|tbxn|thong\s*bao|gt|giay\s*to|tb)\s*:", s.strip(), re.I)
    if m and not re.match(r"^[a-z]:[\\/]", s, re.I):
        pre = re.sub(r"\s+", "", m.group(1).lower())       # R14: so sánh lowercase vì re.I giữ case gốc
        kind = ("DDK" if pre.startswith(("ddk", "don")) else "GT" if pre in ("gt", "giayto")
                else "TB" if pre == "tb" else "TBXN")
        s = s.split(":", 1)[1].strip()
    s = re.sub(r"^file:/+", "", s, flags=re.I).replace("%20", " ")
    info = file_info(s)
    if kind == "TB":                          # «TB:» = thông báo của thửa → tờ/thửa lấy từ tên file
        kind = "TBT" if info["kind"] == "TBT" else "TBXN"
    out = {"raw": str(line).strip(), "kind": kind or info["kind"], "path": s, "signed": info["signed"]}
    if out["kind"] == "TBT":
        out.update(to=info["to"], thua=info["thua"])
    return out


# ---------------------------------------------------------------- tên file kiểu mới (Bắc Lũng, từ 03/12/2026)
# Mỗi hồ sơ một Thông báo gộp mọi thửa. Thư mục ký số «<thư mục đợt>\<Thôn> <dd.mm>\TB <số>\» có đúng 2 file:
#   KH 2959.07498.<tờ>.<thửa>[-<tờ>.<thửa>…].DDK.pdf    nguyên đơn (kèm Giấy tờ)
#   KH 2959.07498.<tờ>.<thửa>[-<tờ>.<thửa>…].TBXN.pdf   Thông báo đã ký số, đóng dấu
# Tên dài quá TEN_FILE_MAX ký tự (tính cả «.pdf») thì chia thành k bản GIỐNG HỆT NHAU (chép nguyên byte), mỗi bản mang
# một đoạn liên tiếp của danh sách thửa. App coi cả nhóm là một file và chỉ đẩy 1 bản (như scanPick của tiện ích).
MA_DINH_DANH = "KH 2959.07498"
TEN_FILE_MAX = 200
KH_MAU = MA_DINH_DANH + ".<tờ>.<thửa>…"
_KH_RE = re.compile(r"^\s*kh\s*2959\.(\d{5})\.(\d+\.\d+(?:\s*-\s*\d+\.\d+)*)\.(ddk|tbxn)(?:[\s_.\-]*signed)?\s*$",
                    re.I)
_KH_NHOM_MAX = 12          # số file tối đa đem dò nhóm bản tách (như tiện ích)


def _so0(x) -> str:
    s = str(x if x is not None else "").strip()
    return str(int(s)) if s.isascii() and s.isdigit() else s


def key_thua(to, thua) -> str:
    """Khoá so «tờ.thửa», bỏ số 0 đầu: ("018", "035") → "18.35"."""
    return f"{_so0(to)}.{_so0(thua)}"


def kh_info(name: str) -> dict | None:
    """Tên kiểu «KH 2959.<mã>.<tờ>.<thửa>[-<tờ>.<thửa>…].DDK|TBXN.pdf» → thông tin; tên khác → None.

    → {"ma_xa": "07498", "pairs": ["tờ.thửa", …] (bỏ số 0 đầu, đúng thứ tự trong tên), "kind": "DDK"|"TBXN",
       "stem": tên bỏ «.pdf» (và hậu tố «_signed») – Mô tả / Tên giấy tờ khi Lưu kho, "name": tên file}
    """
    base = re.split(r"[\\/]", str(name or ""))[-1].strip()
    m = _KH_RE.match(re.sub(r"\.pdf$", "", base, flags=re.I))
    if not m:
        return None
    segs = [re.sub(r"\s+", "", s) for s in m.group(2).split("-")]
    kind = m.group(3).upper()
    return {"ma_xa": m.group(1), "pairs": [key_thua(*s.split(".")) for s in segs], "kind": kind,
            "stem": f"KH 2959.{m.group(1)}.{'-'.join(segs)}.{kind}", "name": base}


def _size(path: str):
    try:
        return os.path.getsize(path)
    except (OSError, TypeError, ValueError):
        return None


def _ds_thua(keys: list[str], toi_da: int = 8) -> str:
    out = ", ".join(k.replace(".", "_") for k in keys[:toi_da])
    return out + (f" … (+{len(keys) - toi_da})" if len(keys) > toi_da else "")


def _kh_chon(files: list[dict], kind: str, want: list[str]) -> dict:
    """Chọn file tên kiểu KH cho một loại (DDK | TBXN) của hồ sơ có bộ thửa `want` (khoá key_thua, đúng thứ tự).

    → {"chosen": path|"" (file sẽ đẩy), "group": [path…] (các bản giống hệt nhau đã nhận, gồm cả chosen),
       "invalid": [path…] (tên có thửa ngoài hồ sơ), "files": [path…] (mọi file KH loại này), "label": nhãn thiếu|""}
    Giống scanPick của tiện ích; xét bản ký số «_signed» trước rồi mới tới mọi bản:
      1. File ghi đúng bộ thửa: 1 file, hoặc nhiều file cùng dung lượng (bản trùng) → đẩy file đầu theo đường dẫn;
         khác dung lượng → không chọn bừa.
      2. Nhóm bản tách: ≥ 2 file cùng dung lượng, thửa không trùng nhau, gộp lại đúng bộ thửa → đẩy bản chứa thửa đầu
         của hồ sơ, các bản kia là bản sao.
    """
    mine = []
    for f in files:
        ki = kh_info(f.get("path", "")) if f.get("kind") == kind else None
        if ki and ki["kind"] == kind:
            mine.append((f, ki))
    out = {"chosen": "", "group": [], "invalid": [], "files": [f.get("path", "") for f, _ in mine], "label": ""}
    if not mine or not want:
        return out
    wset = set(want)
    ok = [(f, ki) for f, ki in mine if set(ki["pairs"]) <= wset]
    out["invalid"] = [f.get("path", "") for f, ki in mine if not set(ki["pairs"]) <= wset]
    path = lambda fk: fk[0].get("path", "")
    for pool in ([fk for fk in ok if fk[0].get("signed")], ok):
        pool = sorted(pool, key=path)
        exact = [fk for fk in pool if set(fk[1]["pairs"]) == wset]
        if exact:
            if len({_size(path(fk)) for fk in exact}) == 1:
                out.update(chosen=path(exact[0]), group=[path(fk) for fk in exact])
                return out
            continue                       # cùng bộ thửa mà khác nội dung → không chọn bừa
        parts = [fk for fk in pool if set(fk[1]["pairs"]) < wset][:_KH_NHOM_MAX]
        for r in range(2, len(parts) + 1):
            for combo in combinations(parts, r):
                seen = [p for fk in combo for p in fk[1]["pairs"]]
                if (len(seen) == len(set(seen)) and set(seen) == wset
                        and len({_size(path(fk)) for fk in combo}) == 1):
                    first = next(fk for fk in combo if want[0] in fk[1]["pairs"])
                    out.update(chosen=path(first), group=[path(fk) for fk in combo])
                    return out
    if ok:
        ten = "Đơn đăng ký" if kind == "DDK" else "Thông báo xác nhận"
        co = {p for _, ki in ok for p in ki["pairs"]}
        thieu = [p for p in want if p not in co]
        if thieu:
            out["label"] = f"{ten} cho thửa {_ds_thua(thieu)} (các file {KH_MAU}.{kind}.pdf hiện có chưa gồm thửa này)"
        else:
            out["label"] = (f"{ten} dùng được: các file {KH_MAU}.{kind}.pdf cùng thửa nhưng khác nội dung "
                            "(khác dung lượng, hoặc bản tách trùng thửa) – bản tách phải chép nguyên byte từ một file")
    return out


def chon_file(files: list[dict], thua: list[dict]) -> dict:
    """Chọn file cho từng chỗ cần tải lên (ưu tiên bản ký số «_signed» cho Hoàn tất).

    → {"ddk": path|"", "gt": path|"", "tb": {"tờ.thửa": path}, "tbxn": path|"", "tiep_nhan": path|"", "thieu": [nhãn…],
       "kh": {"DDK": …, "TBXN": …} (kết quả _kh_chon – file tên kiểu «KH 2959.07498.<tờ>.<thửa>….DDK/.TBXN.pdf»)}
      Lưu kho hồ sơ quét (Hoàn tất) đẩy Đơn đăng ký + Thông báo:
      - kiểu 03/12/2026: «KH ….TBXN.pdf» ghi đủ thửa của hồ sơ (hoặc nhóm bản tách gộp lại đủ) → 1 Thông báo gộp mọi
        thửa, không dùng TBT; Đơn đăng ký «KH ….DDK.pdf» chọn cùng cách;
      - kiểu đợt trước: Thông báo từng thửa (TBT, khớp tờ/thửa bỏ số 0 đầu);
      - không có TBT nào khớp thửa mà có TBXN tên khác (1 thông báo cho cả hồ sơ, kiểu Việt Yên) → Đơn đăng ký + TBXN.
      Giấy tờ (gt) KHÔNG bắt buộc, không đẩy.
      thieu: thiếu Đơn đăng ký; thiếu Thông báo (nhãn chung khi chưa có file Thông báo nào, nhãn của nhóm KH khi file
      KH chưa đủ thửa / khác nội dung, còn lại theo từng thửa thiếu TBT – kèm nhãn nhóm KH nếu có file KH chưa dùng
      được).
      tiep_nhan = file gắn ở Tiếp nhận theo luồng cũ («Đơn đăng ký+GT», không dùng từ v44 – giữ lại cho kiểm P11):
      TB thửa đầu bản ĐÃ KÝ SỐ, không có thì Đơn đăng ký (kiểu 03/12 có «KH ….TBXN.pdf» gộp mọi thửa: Đơn đăng ký).
    """
    def best(cands: list[dict], signed: bool) -> str:
        cands = sorted(cands, key=lambda f: (bool(f.get("signed")) != signed, f.get("path", "")))
        return cands[0]["path"] if cands else ""

    want = []
    for t in thua:
        k = key_thua(t.get("so_to"), t.get("so_thua"))
        if k not in want:
            want.append(k)
    kh = {k: _kh_chon(files, k, want) for k in ("DDK", "TBXN")}
    khf = {p for r in kh.values() for p in r["files"]}
    by = lambda k: [f for f in files if f.get("kind") == k]
    cu = lambda k: [f for f in by(k) if f.get("path", "") not in khf]      # tên kiểu cũ (không phải «KH …»)
    out = {"ddk": kh["DDK"]["chosen"] or best(cu("DDK"), True), "gt": best(by("GT"), True), "tb": {},
           "tbxn": kh["TBXN"]["chosen"] or best(cu("TBXN"), True), "tiep_nhan": "", "thieu": [], "kh": kh}
    tbt = by("TBT")
    if not kh["TBXN"]["chosen"]:                   # đã có Thông báo gộp mọi thửa (kiểu 03/12) thì không dùng TBT
        for t in thua:
            k = key_thua(t.get("so_to"), t.get("so_thua"))
            mine = [f for f in tbt if key_thua(f.get("to"), f.get("thua")) == k]
            if mine:
                out["tb"][f"{t.get('so_to')}.{t.get('so_thua')}"] = best(mine, True)
    if not out["ddk"]:
        out["thieu"].append(kh["DDK"]["label"] or f"Đơn đăng ký ({KH_MAU}.DDK.pdf hoặc DDK.pdf)")
    # Giấy tờ không bắt buộc: dữ liệu đợt 2 chỉ có DDK.pdf + TBT tờ_thửa.pdf (validator cảnh báo P10)
    # Không có TBT nào khớp mà có TBXN → chỉ cần Đơn đăng ký + TBXN (một thông báo cho cả hồ sơ)
    if not out["tb"] and out["tbxn"]:
        pass
    elif not out["tb"] and kh["TBXN"]["label"]:
        out["thieu"].append(kh["TBXN"]["label"])
    elif not out["tb"] and thua:                   # chưa có file Thông báo nào → một nhãn chung
        out["thieu"].append(f"Thông báo ({KH_MAU}.TBXN.pdf gộp mọi thửa, hoặc mỗi thửa một file TBT <tờ>_<thửa>.pdf)")
    else:
        thieu_tb = [t for t in thua if f"{t.get('so_to')}.{t.get('so_thua')}" not in out["tb"]]
        if thieu_tb and kh["TBXN"]["label"]:       # có «KH ….TBXN.pdf» chưa dùng được + TBT lẻ → nói cả lý do KH
            out["thieu"].append(kh["TBXN"]["label"])
        for t in thieu_tb:
            out["thieu"].append(f"Thông báo thửa {t.get('so_to')}_{t.get('so_thua')} "
                                f"(TBT {_so0(t.get('so_to'))}_{_so0(t.get('so_thua'))}.pdf)")
    if thua and not kh["TBXN"]["chosen"]:          # Thông báo gộp mọi thửa (kiểu 03/12) → không lấy TBT, dùng Đơn
        k0 = key_thua(thua[0].get("so_to"), thua[0].get("so_thua"))
        out["tiep_nhan"] = best([f for f in tbt if key_thua(f.get("to"), f.get("thua")) == k0], True)
    out["tiep_nhan"] = out["tiep_nhan"] or out["ddk"]
    return out


def resolve_mdsd(t: dict, chung: dict) -> None:
    """Điền MĐSD/thời hạn/nguồn gốc theo thứ tự: riêng của thửa → cột chung → mặc định theo MĐSD."""
    # Giá trị người dùng ghi riêng cho thửa – giữ từ lần đầu để kiểm tra lại (validate chạy nhiều lần)
    # không coi giá trị mặc định app đã điền là do người dùng ghi.
    if "_rieng" not in t:
        t["_rieng"] = {k: t.get(k, "") for k in ("mdsd", "thoi_han", "nguon_goc")}
    r = t["_rieng"]
    mdsd = (r["mdsd"] or chung.get("mdsd") or "").upper().replace(" ", "")
    t["mdsd_goc"] = mdsd
    dat_o = mdsd in MDSD_DAT_O
    if dat_o:
        mdsd = MDSD_DAT_O_DIEN
    t["mdsd"] = mdsd
    if dat_o:
        t["thoi_han"] = THOI_HAN_DAT_O
        t["nguon_goc"] = r["nguon_goc"] or NGUON_GOC_DAT_O
    else:
        t["thoi_han"] = r["thoi_han"] or chung.get("thoi_han") or THOI_HAN_MAC_DINH
        t["nguon_goc"] = r["nguon_goc"] or chung.get("nguon_goc") or NGUON_GOC_MAC_DINH
'''

# ==============================================================================
# MODULE: vbdlis_auto.scan_dir (scan_dir.py)
# ==============================================================================
_SOURCES['vbdlis_auto.scan_dir'] = r'''
"""Gán thư mục file PDF: thư mục gốc chứa các thư mục con «TB <số>» và/hoặc file thông báo từng thửa.

Quy ước tên file:
- Kiểu 03/12/2026 (mỗi hồ sơ một Thông báo gộp mọi thửa): thư mục ký số «<thư mục đợt>\\<Thôn> <dd.mm>\\TB <số>\\» có
  «KH 2959.07498.<tờ>.<thửa>[-<tờ>.<thửa>…].DDK.pdf» (Đơn đăng ký, nguyên đơn kèm Giấy tờ) và «….TBXN.pdf» (Thông báo
  đã ký, đóng dấu); tên dài quá 200 ký tự thì có nhiều bản tách giống hệt nhau (parsing._kh_chon).
  Cùng số TB còn có «TB WORD - …\\TB <số>» (.docx) và «TB PDF - …\\TB <số>» (chỉ TBXN) → find_tb_dirs_all xếp thư mục đủ
  Đơn đăng ký + Thông báo lên đầu; nhiều thư mục cùng đủ → cảnh báo P14.
- Đợt trước: «DDK.pdf» + mỗi thửa một «TBT <tờ>_<thửa>.pdf»; video: «DON DANG KY_07498_signed.pdf» (DDK),
  «GIAY TO_07498_signed.pdf» (GT), «CHUACOGIAY_07498_{tờ}_{thửa}-TB[_signed].pdf» (TBT). Thông báo thửa nhận theo
  tờ/thửa: nằm trong thư mục TB hoặc để chung một chỗ (vd thư mục «Nội đồng») – app tìm theo tờ/thửa của hồ sơ.
- Dạng cũ: DDK / TBXN trong tên file vẫn nhận.
- File không nhận ra loại thì bỏ qua (không đoán – gắn nhầm còn tệ hơn).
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
    return P.file_info(name)["kind"]


def _entry(path: str, src: str) -> dict:
    info = P.file_info(path)
    e = {"raw": path, "kind": info["kind"], "path": path, "src": src, "signed": info["signed"]}
    if info["kind"] == "TBT":
        e.update(to=info["to"], thua=info["thua"])
    return e


def index_tbt(root: str) -> dict[str, list[dict]]:
    """«tờ.thửa» → các file thông báo thửa (CHUACOGIAY_…_{tờ}_{thửa}-TB[_signed].pdf) dưới thư mục gốc."""
    out: dict[str, list[dict]] = {}
    if not root or not os.path.isdir(root):
        return out
    root = os.path.abspath(root)
    base = root.rstrip("\\/").count(os.sep)
    for cur, dirs, files in os.walk(root):
        dirs.sort()
        if cur.rstrip("\\/").count(os.sep) - base >= MAX_DEPTH:
            dirs[:] = []
        for name in sorted(files):
            if not name.lower().endswith(".pdf"):
                continue
            e = _entry(os.path.join(cur, name), "idx")
            if e["kind"] == "TBT":
                out.setdefault(f"{e['to']}.{e['thua']}", []).append(e)
    return out


def du_file(tb_dir: str) -> int:
    """Độ đủ file của 1 thư mục «TB <số>»: có Đơn đăng ký (+1), có Thông báo – TBXN hoặc TBT (+1)."""
    kinds = {f["kind"] for f in list_tb_files(tb_dir)[0]}
    return ("DDK" in kinds) + bool(kinds & {"TBXN", "TBT"})


def find_tb_dirs_all(root: str) -> dict[str, list[str]]:
    """TB (bỏ số 0 đầu) → mọi thư mục «TB <số>» tìm thấy (sâu tối đa 3 tầng), thư mục dùng được đứng đầu.

    Kiểu 03/12/2026 một số TB có tới 3 thư mục: «TB WORD - …\\TB <số>» (.docx), «TB PDF - …\\TB <số>» (chỉ TBXN) và
    «<Thôn> <dd.mm>\\TB <số>» (Đơn đăng ký + TBXN – thư mục cần dùng). Xếp theo độ đủ file (du_file), rồi nhiều file
    nhận ra loại hơn; ngang nhau thì giữ thứ tự tìm thấy (như trước: thư mục gặp trước theo tên).
    """
    out: dict[str, list[str]] = {}
    if not root or not os.path.isdir(root):
        return out
    root = os.path.abspath(root)
    m_root = TB_DIR_RE.match(os.path.basename(root.rstrip("\\/")))
    if m_root:
        return {m_root.group(1): [root]}
    base = root.rstrip("\\/").count(os.sep)
    for cur, dirs, _files in os.walk(root):
        dirs.sort()
        if cur.rstrip("\\/").count(os.sep) - base >= MAX_DEPTH:
            dirs[:] = []
        for d in list(dirs):
            m = TB_DIR_RE.match(d)
            if m:
                out.setdefault(m.group(1), []).append(os.path.join(cur, d))
                dirs.remove(d)          # không đi sâu vào trong thư mục TB
    for k, ds in out.items():
        if len(ds) > 1:
            diem = {d: (du_file(d), len(list_tb_files(d)[0])) for d in ds}
            ds.sort(key=lambda d: (-diem[d][0], -diem[d][1]))       # sort ổn định: ngang điểm giữ thứ tự tìm thấy
    return out


def find_tb_dirs(root: str) -> dict[str, str]:
    """TB (bỏ số 0 đầu) → đường dẫn thư mục dùng được nhất (find_tb_dirs_all)."""
    return {k: ds[0] for k, ds in find_tb_dirs_all(root).items()}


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
        e = _entry(path, "dir")
        if not e["kind"]:
            skipped.append(name)
            continue
        files.append(e)
    return files, skipped


def scan_preview(root: str) -> dict[str, list[dict]]:
    """Quét nhanh thư mục gốc (chưa cần Excel): TB → danh sách file nhận ra loại."""
    dirs = find_tb_dirs(root)
    return {tb: list_tb_files(d)[0] for tb, d in sorted(dirs.items(), key=lambda kv: int(kv[0]))}


def attach(ds: Dataset, root: str) -> dict:
    """Gắn file PDF trong thư mục TB vào h.files, rồi bổ sung thông báo thửa tìm theo tờ/thửa.

    File ghi sẵn trong cột File hồ sơ của Excel được ưu tiên (không gắn thêm file trong thư mục TB).

    Trả về tóm tắt cho giao diện: {"dirs": số thư mục TB, "matched": số TB có thư mục, "missing": [TB…]}.
    """
    ds.file_issues = [i for i in ds.file_issues if i.code != "P08"]
    for h in ds.hoso:                    # bỏ kết quả gán lần trước (đổi / bỏ thư mục)
        h.files = [f for f in h.files if f.get("src") not in ("dir", "idx")]
        h.issues = [i for i in h.issues if i.code not in ("P06", "P14")]
    root = normalize_dir_input(root)
    if not root or not os.path.isdir(root):
        return {"dirs": 0, "matched": 0, "missing": [h.tb for h in ds.hoso]}
    dirs_all = find_tb_dirs_all(root)
    dirs = {k: v[0] for k, v in dirs_all.items()}
    tbt = index_tbt(root)
    known = set()
    matched, missing = 0, []
    for h in ds.hoso:
        key = h.tb.lstrip("0") or "0"
        known.add(key)
        excel = bool(h.files)            # cột File hồ sơ trong Excel được ưu tiên
        d = dirs.get(key)
        if not excel and d:
            files, skipped = list_tb_files(d)
            for name in skipped:
                h.issues.append(Issue("P06", WARN, f"TB {h.tb}: file {name} không nhận ra loại "
                                      "(Đơn đăng ký / Giấy tờ / Thông báo thửa) – bỏ qua",
                                      tb=h.tb, row=h.row, where="File hồ sơ"))
            h.files.extend(files)
            cands = dirs_all.get(key, [])
            top = du_file(d) if len(cands) > 1 else 0
            ngang = [c for c in cands if du_file(c) == top] if len(cands) > 1 else []
            if len(ngang) > 1:           # vd 2 đợt / 2 thôn có «TB <số>» ngang file (kể cả cùng 0) → không đoán thầm
                rel = lambda p: os.path.relpath(p, root)
                muc = "cùng đủ file" if top == 2 else "ngang nhau, chưa đủ file"
                h.issues.append(Issue("P14", WARN, f"TB {h.tb}: có {len(ngang)} thư mục «TB {key}» {muc} ("
                                      + "; ".join(rel(c) for c in ngang[:3]) + (" …" if len(ngang) > 3 else "")
                                      + f") – app dùng {rel(d)}, kiểm lại", tb=h.tb, row=h.row, where="File hồ sơ"))
        # Thông báo thửa còn thiếu → tìm theo tờ/thửa trong cả thư mục gốc
        co = {P.key_thua(f.get("to"), f.get("thua")) for f in h.files if f.get("kind") == "TBT"}
        for t in h.thua:
            k = P.key_thua(t.get("so_to"), t.get("so_thua"))       # khoá index_tbt: tờ/thửa bỏ số 0 đầu
            if k not in co and k in tbt:
                h.files.extend(dict(e) for e in tbt[k])
                co.add(k)
        if excel or d or co:
            matched += 1
        else:
            missing.append(h.tb)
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
# v44 – nghiệp vụ như Việt Yên: Tiếp nhận KHÔNG đính kèm file (bỏ luật P11 «thiếu file gắn ở Tiếp nhận»);
# Lưu kho chỉ đẩy Đơn đăng ký + Thông báo thửa, KHÔNG đẩy Giấy tờ (bỏ nhắc P10 và P07/P09/P02/P03 cho file Giấy tờ).
# Giữ nguyên code các luật cũ – đặt True để bật lại.
KIEM_FILE_TIEP_NHAN = False
KIEM_FILE_GIAY_TO = False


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
    elif not so:                         # Bắc Lũng: được để trống – Nhập đơn bỏ trống ô Số giấy tờ
        _add(h, "C02", WARN, f"{pre}: không có số giấy tờ – Nhập đơn để trống ô Số giấy tờ, nhận chủ theo họ tên", w)
        if not p.get("gioi_tinh"):
            _add(h, "C07", BLOCK, f"{pre}: không có số giấy tờ nên phải ghi Giới tính (Nam/Nữ)", w)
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
    ten: dict[str, tuple[int, str]] = {}            # họ tên → (chủ thứ mấy, số giấy tờ đã kiểm hợp lệ)
    for n, p in enumerate(h.chu, start=1):
        w = f"Chủ {n}"
        so = _check_person(h, p, w)
        if so:
            if so in seen:
                _add(h, "C09", BLOCK, f"TB {h.tb}: Chủ {n} trùng số giấy tờ với Chủ {seen[so]}", w)
            else:
                seen[so] = n
        k = P.norm(p.get("ho_ten", ""))
        if k:
            if k in ten and not (so and ten[k][1]):
                # không có CCCD thì app nhận chủ trong đơn theo họ tên → 2 người trùng tên sẽ lẫn nhau
                _add(h, "C09", BLOCK, f"TB {h.tb}: Chủ {n} trùng họ tên với Chủ {ten[k][0]} mà thiếu số giấy tờ – "
                                      "ghi số giấy tờ để phân biệt", w)
            ten.setdefault(k, (n, so))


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
        P.resolve_mdsd(t, h.chung)
        th_rieng = t["_rieng"]["thoi_han"]
        if not t["mdsd"]:
            _add(h, "D04", BLOCK, f"{pre}: thiếu mục đích sử dụng", w)
        elif not MDSD_RE.match(t["mdsd_goc"]):
            _add(h, "D10", BLOCK, f"{pre}: MĐSD \"{t['mdsd_goc'][:20]}\" sai dạng – ghi mã chữ như LUC, BHK, ONT+CLN", w)
        else:
            la = [m for m in t["mdsd_goc"].split("+") if m not in MDSD_BIET]
            if la:
                _add(h, "D11", WARN, f"{pre}: MĐSD {', '.join(la)} không có trong danh mục app biết – kiểm lại", w)
            if t["mdsd_goc"] in P.MDSD_DAT_O and t["mdsd_goc"] != P.MDSD_DAT_O_DIEN:
                _add(h, "D05", FIX, f"{pre}: MĐSD {t['mdsd_goc']} sẽ điền {P.MDSD_DAT_O_DIEN} (xã), thời hạn Lâu dài", w)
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
    # Bắc Lũng: Số biên nhận do VBDLIS cấp lúc Lưu ở bước Tiếp nhận → Excel được để trống.
    # Ô Excel trống mà app đã lưu số VBDLIS cấp ở lần chạy trước (ui khôi phục trước khi kiểm) → giữ số đó.
    h.so_bien_nhan = P.build_bien_nhan(h.so_bien_nhan_raw) or h.so_bien_nhan
    if not h.so_bien_nhan:
        pass                              # giai đoạn Tiếp nhận sẽ lấy số và ghi lại
    elif not P.sbn_hop_le(h.so_bien_nhan):
        _add(h, "T04", BLOCK, f"TB {h.tb}: Số biên nhận \"{h.so_bien_nhan[:30]}\" sai định dạng – "
                              "ghi đủ 15 chữ số (vd 749812026001234) hoặc để trống")
    elif P.SBN_RE.match(h.so_bien_nhan):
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
            if (i.code in ("C01", "C02", "C10") and "thiếu" in i.message) or \
                    (i.code in ("C02", "C07") and "không có số giấy tờ" in i.message):  # người nộp chỉ gõ họ tên
                h.issues.remove(i)
    elif h.chu:
        h.nguoi_nop = dict(h.chu[0])
    # Video Tiếp nhận: người nộp chỉ gõ họ tên (CCCD bỏ trống) → chỉ bắt buộc họ tên + địa chỉ
    for key, label in (("ho_ten", "họ tên"), ("dia_chi", "địa chỉ")):
        if not h.nguoi_nop.get(key):  # R20: bỏ điều kiện h.chu để T09 cũng bắt khi không có chủ
            _add(h, "T09", BLOCK, f"TB {h.tb}: thiếu {label} người nộp")


def _ds_ten(paths: list[str], toi_da: int = 3) -> str:
    names = [os.path.basename(p) or p for p in paths]
    return ", ".join(names[:toi_da]) + (" …" if len(names) > toi_da else "")


def _check_files(h: HoSo) -> None:
    # Lưu kho (từ v44): Đơn đăng ký + Thông báo (gộp mọi thửa «KH ….TBXN.pdf» kiểu 03/12, hoặc từng thửa TBT, hoặc
    # TBXN), bản ký số; Giấy tờ không đẩy → mặc định không kiểm file Giấy tờ (KIEM_FILE_GIAY_TO – giữ code P10 và
    # phần Giấy tờ của P07/P09/P02/P03). File tên «KH …» kiểm theo bộ thửa ở _check_kh.
    chon = P.chon_file(h.files, h.thua)
    kh = chon["kh"]
    khf = {p for r in kh.values() for p in r["files"]}
    for label in chon["thieu"]:
        _add(h, "P01", BLOCK, f"TB {h.tb}: thiếu file {label}", "File hồ sơ")
    if KIEM_FILE_GIAY_TO and not chon["gt"]:
        _add(h, "P10", WARN, f"TB {h.tb}: không có file Giấy tờ (GIAY TO…pdf) – Hoàn tất chỉ tải Đơn đăng ký "
                             "và Thông báo thửa", "File hồ sơ")
    kinds = (("DDK", "Đơn đăng ký"), ("GT", "Giấy tờ")) if KIEM_FILE_GIAY_TO else (("DDK", "Đơn đăng ký"),)
    for kind, label in kinds:
        if kind == "DDK" and kh["DDK"]["chosen"]:
            continue                                        # đã dùng «KH ….DDK.pdf» → file thừa báo ở _check_kh
        n = sum(1 for f in h.files if f["kind"] == kind and f.get("signed") and f["path"] not in khf)
        if n > 1:
            _add(h, "P07", WARN, f"TB {h.tb}: có {n} file {label} đã ký – app lấy file đầu, kiểm lại", "File hồ sơ")
    for kind, label in kinds:
        cu = [f for f in h.files if f["kind"] == kind and f["path"] not in khf]   # tên «KH …» không ghi «_signed»
        if kind == "DDK" and kh["DDK"]["chosen"]:
            cu = []
        if cu and not any(f.get("signed") for f in cu):
            _add(h, "P09", WARN, f"TB {h.tb}: file {label} chưa phải bản ký số (_signed) – kiểm lại", "File hồ sơ")
    pairs = [P.key_thua(t.get("so_to"), t.get("so_thua")) for t in h.thua]
    want = P.pairs_of_sbn(h.so_bien_nhan)
    tbt_bo = []                                             # TBT không dùng vì đã có Thông báo gộp mọi thửa
    for f in h.files:
        if f.get("kind") == "TBT":
            if P.key_thua(f.get("to"), f.get("thua")) not in pairs:
                _add(h, "P04", WARN, f"TB {h.tb}: file {os.path.basename(f['path'])} là thông báo thửa "
                                     f"{f.get('to')}_{f.get('thua')} – không thuộc TB này, sẽ bỏ qua", "File hồ sơ")
            elif kh["TBXN"]["chosen"]:
                tbt_bo.append(f["path"])
        if f.get("kind") in ("DDK", "GT", "TBT"):
            if f["kind"] == "GT" and not KIEM_FILE_GIAY_TO:
                continue                                    # Giấy tờ không đẩy lên Lưu kho → không chặn vì file này
            if len(f["path"]) >= 260:
                _add(h, "P03", BLOCK, f"TB {h.tb}: đường dẫn quá dài – chuyển thư mục lên nông hơn", "File hồ sơ")
            elif not os.path.isfile(f["path"]) or not f["path"].lower().endswith(".pdf"):
                _add(h, "P02", BLOCK, f"TB {h.tb}: không thấy file PDF {os.path.basename(f['path']) or f['path']}",
                     "File hồ sơ")
            elif f["kind"] != "TBT" and want and f["path"] not in khf:
                name = os.path.basename(f["path"])          # tên dạng cũ «KH ….tờ.thửa.DDK.pdf»
                got = P.pairs_of_sbn(name)
                if got and got != want:
                    _add(h, "P05", BLOCK, f"TB {h.tb}: số biên nhận trong tên file {name} khác số biên nhận "
                                          f"của TB ({h.so_bien_nhan}) – kẻo gắn nhầm hồ sơ", "File hồ sơ")
    if tbt_bo:
        _add(h, "P04", WARN, f"TB {h.tb}: {len(tbt_bo)} file Thông báo thửa ({_ds_ten(tbt_bo)}) không dùng – hồ sơ "
                             f"đã có Thông báo gộp mọi thửa {os.path.basename(kh['TBXN']['chosen'])}", "File hồ sơ")
    kx = kh["TBXN"]["chosen"]                               # TBXN khác đã báo ở P07 (_check_kh) → không P04 trùng
    ky = any(f.get("signed") for f in h.files if f.get("path") == kx)
    p07 = {f["path"] for f in h.files if kx and f.get("kind") == "TBXN" and (f.get("signed") or not ky)}
    for f in [f for f in h.files if f.get("kind") not in ("DDK", "GT", "TBT")]:
        path = f["path"]
        if len(path) >= 260:
            _add(h, "P03", BLOCK, f"TB {h.tb}: đường dẫn quá dài – chuyển thư mục lên nông hơn", "File hồ sơ")
        elif not os.path.isfile(path) or not path.lower().endswith(".pdf"):
            _add(h, "P02", BLOCK, f"TB {h.tb}: không thấy file PDF {os.path.basename(path) or path}", "File hồ sơ")
        elif path not in khf:
            name = os.path.basename(path)
            got = P.pairs_of_sbn(name)
            if got and want and got != want:
                _add(h, "P05", BLOCK, f"TB {h.tb}: số biên nhận trong tên file {name} khác số biên nhận của TB "
                                      f"({h.so_bien_nhan}) – kẻo gắn nhầm hồ sơ", "File hồ sơ")
            elif pairs and not any(pr in name for pr in pairs) and h.tb not in name and path not in p07:
                _add(h, "P04", WARN, f"TB {h.tb}: tên file {name} không giống bộ thửa của TB, kiểm lại", "File hồ sơ")
    _check_kh(h, chon)


def _check_kh(h: HoSo, chon: dict) -> None:
    """File tên kiểu 03/12/2026 «KH 2959.07498.<tờ>.<thửa>[-<tờ>.<thửa>…].DDK/.TBXN.pdf» (parsing._kh_chon)."""
    co = [P.key_thua(t.get("so_to"), t.get("so_thua")) for t in h.thua]
    sai_ma = []
    for kind, label in (("DDK", "Đơn đăng ký"), ("TBXN", "Thông báo xác nhận")):
        r = chon["kh"][kind]
        for p in r["invalid"]:
            ngoai = [x for x in P.kh_info(p)["pairs"] if x not in co]
            _add(h, "P05", BLOCK, f"TB {h.tb}: file {os.path.basename(p)} ghi thửa {P._ds_thua(ngoai)} – không có "
                                  f"trong hồ sơ (hồ sơ có {P._ds_thua(co)}) – kẻo gắn nhầm hồ sơ", "File hồ sơ")
        if r["chosen"]:
            ky = any(f.get("signed") for f in h.files if f.get("path") == r["chosen"])
            khac = [f["path"] for f in h.files if f.get("kind") == kind and f["path"] not in r["group"]
                    and f["path"] not in r["invalid"] and (f.get("signed") or not ky)]
            if khac:
                _add(h, "P07", WARN, f"TB {h.tb}: ngoài {os.path.basename(r['chosen'])} còn {len(khac)} file {label} "
                                     f"khác ({_ds_ten(khac)}) – app chỉ đẩy {os.path.basename(r['chosen'])}, kiểm lại",
                     "File hồ sơ")
        elif r["label"] and r["label"] not in chon["thieu"]:
            if kind == "DDK":
                thay = os.path.basename(chon["ddk"])
            else:                               # có TBT khớp thửa thì đẩy TBT (engine.ordered_scan_files), không thì TBXN
                thay = "Thông báo từng thửa (TBT)" if chon["tb"] else os.path.basename(chon["tbxn"])
            _add(h, "P07", WARN, f"TB {h.tb}: thiếu file {r['label']} – app dùng {thay} thay thế, kiểm lại",
                 "File hồ sơ")
        for p in r["files"]:
            ki = P.kh_info(p)
            if len(ki["name"]) > P.TEN_FILE_MAX:
                _add(h, "P12", WARN, f"TB {h.tb}: tên file {ki['name'][:40]}… dài {len(ki['name'])} ký tự "
                                     f"(quá {P.TEN_FILE_MAX}, tính cả «.pdf») – chia thành các bản tách giống hệt "
                                     "nhau, mỗi bản một đoạn thửa", "File hồ sơ")
            if ki["ma_xa"] != P.MA_DINH_DANH.rsplit(".", 1)[-1] and p not in sai_ma:
                sai_ma.append(p)
    if sai_ma:
        _add(h, "P13", WARN, f"TB {h.tb}: {len(sai_ma)} file có số định danh khác {P.MA_DINH_DANH} "
                             f"({_ds_ten(sai_ma)}) – kiểm lại tên file", "File hồ sơ")


def validate(ds: Dataset, stage_c: bool = False, stage_a: bool = False, da_tiep_nhan=()) -> Dataset:
    """Chạy toàn bộ kiểm tra lên Dataset (giữ nguyên issue T01/T02 đã có lúc đọc).

    stage_a: có chạy Tiếp nhận → TB chưa có Số biên nhận phải có file gắn ở Tiếp nhận (TB thửa đầu hoặc Đơn)
             – luật P11 cũ, chỉ khi KIEM_FILE_TIEP_NHAN (v44: Tiếp nhận không đính kèm file, như Việt Yên).
    da_tiep_nhan: TB đã xong Tiếp nhận theo tiến độ app (kể cả đánh dấu tay) – lượt này không Tiếp nhận lại.
    """
    da_tiep_nhan = set(da_tiep_nhan or ())
    for h in ds.hoso:
        h.issues = [i for i in h.issues if i.code in ("T01", "T02", "P06", "P14")]  # P06/P14: scan_dir.attach
        _check_chu(h)
        _check_thua(h)
        _check_tb(h)
        if stage_c:
            _check_files(h)
        if (KIEM_FILE_TIEP_NHAN and stage_a and h.tb not in da_tiep_nhan and not h.so_bien_nhan
                and not P.chon_file(h.files, h.thua)["tiep_nhan"]):
            _add(h, "P11", BLOCK, f"TB {h.tb}: thiếu file gắn ở Tiếp nhận (TBT <tờ>_<thửa>.pdf hoặc DDK.pdf) – "
                                  "gán thư mục TB trước khi chạy Tiếp nhận. Nếu TB ĐÃ tiếp nhận trên VBDLIS: "
                                  "đặt Trạng thái ○ Đã tiếp nhận / ◐ Đã chuyển LĐ ở ô «Hồ sơ đang chọn», hoặc Dò số "
                                  "biên nhận", "File hồ sơ")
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
import io
import os
import re
import shutil
import unicodedata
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
        return "csv", [[Cell(c.strip()) for c in r] for r in _read_csv(path)[0]]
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


def _read_csv(path: str) -> tuple[list[list[str]], str, str]:
    """CSV → (dòng, dấu phân cách, bảng mã). Nhận «,» «;» hoặc Tab; UTF-8 (có/không BOM), nếu không
    phải UTF-8 thì coi là bảng mã Windows tiếng Việt (cp1258) như Excel lưu kiểu «CSV (Comma delimited)»."""
    with open(path, "rb") as f:
        raw = f.read()
    enc = "utf-8-sig"
    try:
        text = raw.decode(enc)
    except UnicodeDecodeError:
        enc = "cp1258"                 # dấu thanh lưu tách rời (dấu tổ hợp) → ghép lại dạng dựng sẵn
        text = unicodedata.normalize("NFC", raw.decode(enc, errors="replace"))
    head = "\n".join(text.splitlines()[:30])

    def width(d: str) -> int:   # số cột hay gặp nhất khi tách thử 30 dòng đầu (tôn trọng dấu ngoặc kép)
        ws = [len(r) for r in csv.reader(io.StringIO(head, newline=""), delimiter=d) if any(c.strip() for c in r)]
        return max(set(ws), key=ws.count) if ws else 0
    # hoà số cột → ưu tiên Tab, rồi «;» (Excel tiếng Việt lưu CSV bằng «;», dấu «,» hay gặp trong địa chỉ)
    delim = max((",", ";", "\t"), key=lambda d: (width(d), ("\t", ";", ",").index(d) * -1))
    rows = list(csv.reader(io.StringIO(text, newline=""), delimiter=delim))
    return rows, delim, enc


def _find_header(rows: list[list[Cell]]) -> int | None:
    for i, r in enumerate(rows[:15]):
        cols = _map_columns([c.text for c in r])
        if "tb" in cols and len(cols) >= 2:
            return i
        lc = _map_long([c.text for c in r])          # dạng dọc tối giản: TB + Dòng + 1 cột nữa
        if "tb" in lc and "dong" in lc and len(lc) >= 3:
            return i
    return None


# ---------------------------------------------------------------- dạng dọc (1 dòng = 1 vai trò)
# Sheet «DuLieu» của dữ liệu Bắc Lũng: cột «Dòng» = «Người nộp» / «Chủ N» / «Thửa N»,
# mỗi thông tin một cột riêng (Họ tên, Năm sinh, Giới tính, Loại/Số giấy tờ, Số tờ, Số thửa, Diện tích, MĐSD…).
LONG_PATTERNS = [
    ("tb", r"^(so )?(tb|tbxn|thong bao)$"),
    ("dong", r"^(dong|vai tro|loai dong)$"),
    ("ho_ten", r"^ho (va )?ten"),
    ("nam_sinh", r"^nam sinh"),
    ("ngay_sinh", r"^ngay sinh"),
    ("gioi_tinh", r"^gioi tinh"),
    ("loai_gt", r"^loai giay to"),
    ("so_gt", r"^(so giay to|so cccd|cccd|so cmnd)"),
    ("so_to", r"^(so )?to( ban do)?$"),
    ("so_thua", r"^(so )?thua$"),
    ("dien_tich", r"^dien tich"),
    ("mdsd", r"^(mdsd|muc dich)"),
    ("nguon_goc", r"^nguon goc"),
    ("thoi_han", r"^thoi han"),
    ("dia_chi", r"^dia chi$"),
    ("so_bien_nhan", r"^(so )?bien nhan|^ma don|^so bn\b"),
    ("file", r"^(file|duong dan|tep)"),
    ("ghi_chu", r"^ghi chu"),
]
LONG_REQUIRED = {"tb": "TB", "dong": "Dòng", "ho_ten": "Họ tên", "so_to": "Số tờ", "so_thua": "Số thửa"}


def _map_long(header: list[str]) -> dict:
    cols: dict = {}
    for idx, name in enumerate(header, start=1):
        n = P.norm(name)
        for key, pat in LONG_PATTERNS:
            if n and key not in cols and re.search(pat, n):
                cols[key] = idx
                break
    return cols


def _is_long(header: list[str]) -> bool:
    cols = _map_long(header)
    return all(k in cols for k in ("tb", "dong", "ho_ten", "so_to", "so_thua"))


def _load_long(ds: Dataset, rows: list[list[Cell]], h: int, header: list[str]) -> Dataset:
    ds.columns = _map_long(header)
    for key, label in LONG_REQUIRED.items():
        if key not in ds.columns:
            ds.file_issues.append(Issue("F03", BLOCK, f'Thiếu cột "{label}"', where="File", row=ds.header_row))
    if any(i.code == "F03" for i in ds.file_issues):
        return ds

    def get(r: list[Cell], key: str) -> Cell:
        idx = ds.columns.get(key)
        return r[idx - 1] if idx and idx - 1 < len(r) else Cell("")

    def txt(r, key) -> str:
        return P.nfc(get(r, key).text)

    def person_line(r) -> tuple[str, bool]:
        nam = txt(r, "nam_sinh")
        if not nam:
            m = re.search(r"(\d{4})\s*$", txt(r, "ngay_sinh"))
            nam = m.group(1) if m else ""
        so = get(r, "so_gt")
        parts = [txt(r, "ho_ten"), so.text, nam, txt(r, "gioi_tinh"), txt(r, "loai_gt")]
        return "; ".join(p.replace(";", ",") for p in parts if p), so.numeric

    by_tb: dict[str, HoSo] = {}
    for i in range(h + 1, len(rows)):
        r = rows[i]
        excel_row = i + 1
        if not any(c.text for c in r):
            continue
        tb = P.clean_tb(get(r, "tb").text)
        if not tb:
            ds.file_issues.append(Issue("T01", BLOCK, f"Hàng {excel_row}: thiếu số TB", row=excel_row, where=f"Hàng {excel_row}"))
            continue
        x = by_tb.get(tb)
        if x is None:
            x = by_tb[tb] = HoSo(tb=tb, row=excel_row)
            ds.hoso.append(x)
        x.rows.append(excel_row)
        dc = txt(r, "dia_chi")
        if dc and not x.dia_chi:
            x.dia_chi = dc
        sbn = get(r, "so_bien_nhan").text
        if sbn:
            if not x.so_bien_nhan_raw:
                x.so_bien_nhan_raw = sbn
            elif P.norm(sbn) != P.norm(x.so_bien_nhan_raw):
                x.conflicts.append(("T12", f"hàng {excel_row} ghi Số biên nhận khác hàng {x.row} – mỗi TB chỉ 1 giá trị"))
        if not x.ghi_chu:
            x.ghi_chu = get(r, "ghi_chu").text
        for ln in P.split_lines(get(r, "file").text):
            x.files.append(P.parse_file_line(ln))
        dong = P.norm(get(r, "dong").text)
        if dong.startswith("nguoi nop"):
            line, _num = person_line(r)
            if x.nguoi_nop_raw and P.norm(line) != P.norm(x.nguoi_nop_raw):
                x.conflicts.append(("T12", f"hàng {excel_row} ghi Người nộp thứ hai – mỗi TB chỉ 1 người nộp"))
            elif line:
                x.nguoi_nop_raw = line
        elif re.match(r"chu(?![a-z])|nguoi su dung|nguoi sd", dong):   # «Chủ 1», không nhận «Chưa…»
            line, num = person_line(r)
            p, notes = P.parse_chu(line)
            p["_numeric_cell"] = num
            p["_notes"] = notes
            if dc and P.norm(dc) != P.norm(x.dia_chi):
                p["dia_chi"] = dc
            x.chu.append(p)
        elif dong.startswith("thua"):
            to, th = get(r, "so_to").text, get(r, "so_thua").text
            dt = get(r, "dien_tich").text
            line = "; ".join(s for s in (f"{to}.{th}" if to or th else "", dt, txt(r, "mdsd")) if s)
            t = P.parse_thua(line)
            for key in ("thoi_han", "nguon_goc"):
                v = txt(r, key)
                if v:
                    t[key] = v
            if dc and P.norm(dc) != P.norm(x.dia_chi):
                t["dia_chi"] = dc
            x.thua.append(t)
        else:
            x.issues.append(Issue("T01", BLOCK, f"TB {tb}: hàng {excel_row} cột Dòng ghi «{get(r, 'dong').text}» – "
                                  "chỉ nhận Người nộp / Chủ N / Thửa N", tb=tb, row=excel_row, where=f"Hàng {excel_row}"))
    return ds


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
    if _is_long(header):
        return _load_long(ds, rows, h, header)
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
        for r in _read_csv(ds.path)[0]:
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
        col_sbn = ds.columns.get("so_bien_nhan")   # Bắc Lũng: ghi Số biên nhận VBDLIS vừa cấp vào ô đang trống
        if col_sbn and h.so_bien_nhan and not str(ws.cell(row=h.row, column=col_sbn).value or "").strip():
            ws.cell(row=h.row, column=col_sbn, value=h.so_bien_nhan)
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
    from .journal import records
    from openpyxl.cell.cell import Cell, ILLEGAL_CHARACTERS_RE
    trace = wb.create_sheet("Nhật ký chạy")
    trace.append(["Thời điểm", "Lượt", "Luồng", "Số TB", "Giai đoạn", "Bước", "Lần thử", "Mức", "Diễn biến"])
    for row in records(ds.path):
        cells = []
        for value in row:
            if isinstance(value, str):
                cell = Cell(trace, value=ILLEGAL_CHARACTERS_RE.sub("", value))
                cell.data_type = "s"
                cells.append(cell)
            else:
                cells.append(value)
        trace.append(cells)
    trace.freeze_panes = "A2"
    trace.auto_filter.ref = trace.dimensions
    for col, width in zip("ABCDEFGHI", (25, 15, 8, 14, 13, 38, 10, 8, 100)):
        trace.column_dimensions[col].width = width
    wb.save(out_path)
    return out_path


# ---------------------------------------------------------------- sửa dữ liệu ngay trong app (Thêm / Sửa / Xoá)
# Bảng thô của file đang nạp: giữ nguyên cột, chỉ đổi giá trị các ô; ô không sửa giữ nguyên kiểu/công thức gốc.
LONG_TEMPLATE = ["TB", "Dòng", "Họ tên", "Ngày sinh", "Năm sinh", "Giới tính", "Loại giấy tờ", "Số giấy tờ",
                 "Số tờ", "Số thửa", "Diện tích", "MĐSD", "Nguồn gốc", "Thời hạn", "Địa chỉ", "Số biên nhận",
                 "Ghi chú"]
BACKUP_KEEP = 30          # số bản sao lưu giữ lại cho mỗi file
MAX_COLS = 200            # cột tối đa giữ nguyên khi dời dòng (tránh sheet định dạng tới cột XFD)


class Table:
    """Dữ liệu thô của 1 file: hàng tiêu đề + các dòng dữ liệu (văn bản), kèm hàng gốc để ghi lại đúng chỗ."""

    def __init__(self, path: str, sheet: str, header_row: int, header: list[str], rows: list[list[str]],
                 src: list[int], long: bool, delimiter: str = ",", pre: list[list[str]] | None = None):
        self.path, self.sheet, self.header_row, self.header = path, sheet, header_row, header
        self.rows, self.src, self.long = rows, src, long
        self.orig = {r: list(v) for r, v in zip(src, rows) if r}   # văn bản gốc theo hàng → biết ô nào đã sửa
        self.delimiter, self.pre = delimiter, pre or []
        self.cols = _map_long(header) if long else _map_columns(header)   # khóa → cột 1-based

    def col(self, key: str) -> int | None:
        """Chỉ số 0-based của cột theo khóa (tb, dong, ho_ten, dia_chi…), None nếu file không có cột đó."""
        i = self.cols.get(key)
        return i - 1 if i else None

    def get(self, row: list[str], key: str) -> str:
        i = self.col(key)
        return row[i] if i is not None and i < len(row) else ""

    def blank(self) -> list[str]:
        return [""] * len(self.header)

    def tb_of(self, i: int) -> str:
        """Số TB của dòng i (dạng ngang: dòng nối tiếp để trống TB → TB của dòng trên, như lúc nạp)."""
        for j in range(i, -1, -1):
            r = self.rows[j]
            if not any(c.strip() for c in r):
                return ""
            tb = P.clean_tb(self.get(r, "tb"))
            if tb or self.long:
                return tb
        return ""

    def rows_of_tb(self, tb: str) -> list[int]:
        tb = P.clean_tb(tb)
        return [i for i in range(len(self.rows)) if tb and self.tb_of(i) == tb]

    def tbs(self) -> list[str]:
        out: list[str] = []
        for i in range(len(self.rows)):
            t = self.tb_of(i)
            if t and t not in out:
                out.append(t)
        return out

    def changed(self, i: int) -> bool:
        return self.src[i] == 0 or self.orig.get(self.src[i]) != self.rows[i]

    def new_tb_rows(self, tb: str, dia_chi: str = "") -> list[list[str]]:
        """Khung 1 TB mới: dạng dọc = Người nộp + Chủ 1 + Thửa 1; dạng ngang = 1 dòng."""
        def mk(dong: str = "") -> list[str]:
            r = self.blank()
            for key, v in (("tb", tb), ("dong", dong), ("dia_chi", dia_chi)):
                i = self.col(key)
                if i is not None and v:
                    r[i] = v
            return r
        return [mk("Người nộp"), mk("Chủ 1"), mk("Thửa 1")] if self.long else [mk()]

    def next_dong(self, tb: str, kind: str) -> str:
        """«Chủ N» / «Thửa N» tiếp theo của TB (dạng dọc)."""
        n = 0
        for i in self.rows_of_tb(tb):
            m = re.match(rf"^{P.norm(kind)}\s*(\d+)", P.norm(self.get(self.rows[i], "dong")))
            if m:
                n = max(n, int(m.group(1)))
        return f"{kind} {n + 1}"


def read_table(path: str) -> Table:
    """Đọc file .xlsx/.xlsm/.csv thành Table. Lỗi → ValueError với lời tiếng Việt."""
    ext = os.path.splitext(path)[1].lower()
    if ext not in (".xlsx", ".xlsm", ".csv"):
        raise ValueError("Chỉ sửa được file .xlsx, .xlsm hoặc .csv")
    delim = ","
    try:
        if ext == ".csv":
            raw, delim, _enc = _read_csv(path)
            sheet, rows = "csv", [[Cell(c.strip()) for c in r] for r in raw]
        else:
            sheet, rows = _read_rows(path)
    except PermissionError:
        raise ValueError("File đang mở trong Excel – đóng lại rồi thử lại") from None
    except Exception as e:
        raise ValueError(f"Không đọc được file ({type(e).__name__})") from None
    h = _find_header(rows)
    if h is None:
        raise ValueError("Không thấy hàng tiêu đề có cột Số TB")
    header = [c.text for c in rows[h]]
    while header and not header[-1]:
        header.pop()
    n = len(header)
    body = [([c.text for c in r] + [""] * n)[:n] for r in rows[h + 1:]]
    src = list(range(h + 2, h + 2 + len(body)))
    while body and not any(c.strip() for c in body[-1]):      # bỏ dòng trống cuối file
        body.pop()
        src.pop()
    pre = [[c.text for c in r] for r in rows[:h]] if ext == ".csv" else []
    return Table(path, sheet, h + 1, header, body, src, _is_long(header), delim, pre)


def _backup(path: str) -> str:
    from . import config
    d = os.path.join(config.data_dir(), "sao-luu")
    os.makedirs(d, exist_ok=True)
    base = os.path.basename(path)
    dst = os.path.join(d, f"{datetime.now():%Y%m%d-%H%M%S-%f}_{base}")
    shutil.copyfile(path, dst)
    olds = sorted(f for f in os.listdir(d) if f.split("_", 1)[-1] == base)   # không lẫn data.xlsx với extra_data.xlsx
    for f in olds[:-BACKUP_KEEP]:
        try:
            os.remove(os.path.join(d, f))
        except OSError:
            pass
    return dst


def write_table(t: Table) -> str:
    """Ghi Table trở lại chính file, bản cũ sao lưu vào <thư mục dữ liệu app>/sao-luu (trả về đường dẫn bản đó).
    Ô không sửa giữ nguyên giá trị gốc (kiểu số, ngày, công thức); ô sửa ghi dạng chữ (giữ số 0 đầu CCCD).
    CSV luôn ghi lại bằng UTF-8 có BOM (Excel mở đúng dấu tiếng Việt), giữ dấu phân cách cũ."""
    ext = os.path.splitext(t.path)[1].lower()
    n = len(t.header)
    tmp = t.path + ".tmp~"
    try:
        bak = _backup(t.path)
        if ext == ".csv":
            with open(tmp, "w", encoding="utf-8-sig", newline="") as f:
                w = csv.writer(f, delimiter=t.delimiter)
                w.writerows(t.pre)
                w.writerow(t.header)
                w.writerows(t.rows)
        else:
            import openpyxl
            wb = openpyxl.load_workbook(t.path, keep_vba=ext == ".xlsm")
            try:
                ws = wb[t.sheet] if t.sheet in wb.sheetnames else wb.active
                width = max(n, min(ws.max_column, MAX_COLS))
                old = {r: [ws.cell(row=r, column=c).value for c in range(1, width + 1)] for r in set(t.src) if r}
                first = t.header_row + 1
                for k, row in enumerate(t.rows):
                    vals = list(old.get(t.src[k]) or [None] * width)
                    orig = t.orig.get(t.src[k])
                    for c in range(n):
                        if orig is None or orig[c] != row[c]:
                            vals[c] = row[c] if row[c] != "" else None
                    for c, v in enumerate(vals, start=1):
                        cell = ws.cell(row=first + k, column=c)
                        if cell.value != v:      # ô không đổi thì không gán lại (giữ giá trị đã tính của công thức)
                            cell.value = v
                end = first + len(t.rows)
                if ws.max_row >= end:
                    ws.delete_rows(end, ws.max_row - end + 1)
                wb.save(tmp)
            finally:
                wb.close()
        os.replace(tmp, t.path)
    except PermissionError:
        raise ValueError("File đang mở trong Excel – đóng file rồi bấm Lưu lại") from None
    except AttributeError:   # ô gộp (merged) trong vùng dữ liệu → openpyxl không cho ghi
        raise ValueError("Vùng dữ liệu có ô gộp (Merge) – bỏ gộp ô trong Excel rồi thử lại") from None
    finally:
        if os.path.exists(tmp):
            try:
                os.remove(tmp)
            except OSError:
                pass
    t.src = list(range(t.header_row + 1, t.header_row + 1 + len(t.rows)))
    t.orig = {r: list(v) for r, v in zip(t.src, t.rows)}
    return bak


def prepare_import(t: Table, src_path: str) -> dict:
    """Đọc file khác (CSV/Excel) để nạp thêm vào cuối Table, ghép cột theo tên (hoặc cùng loại cột).
    Không sửa t. Trả {'rows', 'skipped_cols', 'tbs', 'dup_tbs'} – dup_tbs = TB đã có trong file đang mở."""
    s = read_table(src_path)
    lc = _map_long(s.header)
    if not s.long and "tb" in lc and "dong" in lc:   # file nạp thêm chỉ có vài cột của dạng dọc
        s.long, s.cols = True, lc
    if s.long != t.long:
        raise ValueError("File nạp thêm khác dạng với file đang mở (một bên có cột «Dòng» Người nộp/Chủ/Thửa, "
                         "một bên mỗi TB một dòng)")
    key_of_t = {v - 1: k for k, v in t.cols.items()}
    target: dict[int, int] = {}
    skipped: list[str] = []
    for j, name in enumerate(s.header):
        hit = next((i for i, h in enumerate(t.header) if P.norm(name) and P.norm(h) == P.norm(name)), None)
        if hit is None:
            key = next((k for k, v in s.cols.items() if v - 1 == j), None)
            hit = next((i for i, k in key_of_t.items() if key and k == key), None)
        if hit is None or hit in target.values():
            if name.strip():
                skipped.append(name)
            continue
        target[j] = hit
    before = set(t.tbs())
    rows, tbs = [], []
    for k, r in enumerate(s.rows):
        if not any(c.strip() for c in r):
            continue
        row = t.blank()
        for j, i in target.items():
            row[i] = r[j] if j < len(r) else ""
        tb = s.tb_of(k)
        if not t.long and not P.clean_tb(t.get(row, "tb")) and tb:
            row[t.col("tb")] = tb            # dòng nối tiếp: ghi rõ TB để không dính vào TB cuối file đang mở
        rows.append(row)
        if tb and tb not in tbs:
            tbs.append(tb)
    return {"rows": rows, "skipped_cols": skipped, "tbs": tbs, "dup_tbs": [x for x in tbs if x in before]}


def new_data_file(path: str) -> str:
    """Tạo file dữ liệu trống dạng dọc (.xlsx hoặc .csv) chỉ có hàng tiêu đề."""
    if path.lower().endswith(".csv"):
        with open(path, "w", encoding="utf-8-sig", newline="") as f:
            csv.writer(f).writerow(LONG_TEMPLATE)
    else:
        import openpyxl
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "DuLieu"
        ws.append(LONG_TEMPLATE)
        wb.save(path)
    return path


def write_sbn(path: str, sbn: dict[str, str]) -> tuple[int, str]:
    """Ghi Số biên nhận (TB → số) vào cột «Số biên nhận» của file, dòng đầu của mỗi TB.
    Chỉ ghi khi mọi dòng của TB đó còn trống ô này (không đè số đã có). Trả về (số TB đã ghi, bản sao lưu)."""
    t = read_table(path)
    c = t.col("so_bien_nhan")
    if c is None:
        return 0, ""
    n = 0
    for tb, v in sbn.items():
        rows = t.rows_of_tb(tb)
        if not rows or not str(v or "").strip():
            continue
        if any(str(t.get(t.rows[i], "so_bien_nhan") or "").strip() for i in rows):
            continue
        r = t.rows[rows[0]]
        r.extend([""] * (c + 1 - len(r)))
        r[c] = str(v).strip()
        n += 1
    return n, (write_table(t) if n else "")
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

    def mark_names(self, tb: str, kind: str) -> list[str]:
        """Tên các mốc `kind` ('bam' / 'xacnhan' / …) theo thứ tự ghi: lịch sử ('marks_done') rồi mốc hiện tại.
        Dùng để biết bước nào đã xác nhận xong kể cả khi người dùng đã gỡ mốc (Đã kiểm tay)."""
        rec = self.get(tb)
        out = []
        for m in list(rec.get("marks_done") or []) + list(rec.get("marks") or []):
            head = str(m).split("@")[0]
            if head.startswith(kind + ":"):
                out.append(head[len(kind) + 1:])
        return out

    def drop_bam(self, tb: str, name: str, note: str) -> None:
        """Bấm rồi nhưng trang không lưu gì (app đã đóng cửa sổ) → gỡ dấu 'bam' cuối của nút đó, ghi lại vào 'marks_done'."""
        with self._lock:
            rec = self.data["tb"].setdefault(tb, {"marks": []})
            marks = rec.setdefault("marks", [])
            for i in range(len(marks) - 1, -1, -1):
                if marks[i].split("@")[0] == f"bam:{name}":
                    rec.setdefault("marks_done", []).append(marks.pop(i))
                    rec["marks_done"].append(f"boqua:{name}:{note}@{datetime.now():%Y-%m-%d %H:%M:%S}")
                    break
            self._save()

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
# MODULE: vbdlis_auto.sbn_match (sbn_match.py)
# ==============================================================================
_SOURCES['vbdlis_auto.sbn_match'] = r'''
"""Dò Số biên nhận cho TB đã qua bước 1–2 mà máy này không lưu số (hồ sơ do người khác nhập).

Chỉ ĐỌC danh sách hồ sơ thụ lý trên VBDLIS (np_lib L_rows), rồi ghép từng TB với dòng theo họ tên
chủ / người nộp; trùng tên thì dùng số tờ, số thửa để tách. Chỉ nhận ghép khi CHẮC (1 dòng duy nhất,
không TB khác giành cùng dòng) – còn lại để người dùng tự chọn.
"""
from __future__ import annotations

import re
import unicodedata
from dataclasses import dataclass, field

from . import parsing as P
from .models import HoSo

SURE, MANY, NONE, CLASH = "chắc", "nhiều dòng", "không thấy", "trùng dòng"


def fold(s) -> str:
    s = unicodedata.normalize("NFD", str(s or "")).replace("đ", "d").replace("Đ", "D")
    s = "".join(c for c in s if unicodedata.category(c) != "Mn").lower()
    return re.sub(r"\s+", " ", s).strip()


_PREFIX = re.compile(r"^(ho )?(ong|ba|anh|chi|cu|ong\/ba)\s*:?\s+")


def _bare(s: str) -> str:
    return _PREFIX.sub("", fold(s)).strip(" ,;:-")


def row_fields(row: dict) -> list[str]:
    vals = [str(v) for v in (row.get("data") or {}).values()]
    if row.get("text"):
        vals.append(str(row["text"]))
    return [fold(v) for v in vals if v]


def name_score(fields: list[str], name: str) -> int:
    """3: có ô đúng bằng họ tên; 2: họ tên nằm trong ô (không dính chữ trước/sau); 0: không thấy."""
    n = fold(name)
    if not n:
        return 0
    if any(_bare(f) == n for f in fields):
        return 3
    if " " not in n:                 # tên 1 chữ (An, Nam…) dễ trùng địa danh trong cột địa chỉ – chỉ nhận khớp cả ô
        return 0
    pat = re.compile(r"(?<![a-z0-9])" + re.escape(n) + r"(?!\s*[a-z0-9])")
    return 2 if any(pat.search(f) for f in fields) else 0


def thua_score(fields: list[str], thua: list[dict]) -> int:
    """Số thửa (tờ, thửa) thấy được trên dòng: «thửa 35 tờ 18», «35 (18)», «18_35», «18/35»…"""
    text = " | ".join(fields)
    got = 0
    for t in thua:
        to, so = P.norm(t.get("so_to", "")), P.norm(t.get("so_thua", ""))
        if not to or not so:
            continue
        a, b = re.escape(so), re.escape(to)
        pats = (rf"(?<!\d){a}\s*\(\s*{b}\s*\)", rf"(?<!\d){b}\s*[_/]\s*{a}(?!\d)",
                rf"thua(?: dat)?(?: so)?\s*:?\s*{a}(?!\d)\D{{0,20}}to(?: ban do)?(?: so)?\s*:?\s*{b}(?!\d)",
                rf"to(?: ban do)?(?: so)?\s*:?\s*{b}(?!\d)\D{{0,20}}thua(?: dat)?(?: so)?\s*:?\s*{a}(?!\d)")
        if any(re.search(p, text) for p in pats):
            got += 1
    return got


def names_of(h: HoSo) -> list[str]:
    out: list[str] = []
    nop = str((h.nguoi_nop or {}).get("ho_ten") or "") or str(h.nguoi_nop_raw or "").split(";")[0].strip()
    for n in [nop] + [str(p.get("ho_ten") or "") for p in h.chu]:
        if n and fold(n) not in {fold(x) for x in out}:
            out.append(n)
    return out


@dataclass
class Match:
    tb: str
    names: list[str]
    result: str = NONE
    sbn: str = ""
    row: dict | None = None
    cands: list[tuple[int, dict]] = field(default_factory=list)   # (điểm, dòng), điểm cao trước
    note: str = ""


def match(hoso: list[HoSo], rows: list[dict], taken: dict[str, str] | None = None) -> list[Match]:
    """taken: số biên nhận → TB đã có sẵn (trong tiến độ app) – các dòng đó không ghép cho TB khác."""
    taken = dict(taken or {})
    rows = [r for r in rows if P.norm(r.get("soBN", ""))]
    fields = [row_fields(r) for r in rows]
    out: list[Match] = []
    for h in hoso:
        m = Match(h.tb, names_of(h))
        scored = []
        for r, f in zip(rows, fields):
            if taken.get(P.norm(r["soBN"]), h.tb) != h.tb:
                continue
            ns = max((name_score(f, n) for n in m.names), default=0)   # cộng dồn sẽ cho TB nhiều chủ «thắng» oan
            if not ns:
                continue
            scored.append((ns * 100 + thua_score(f, h.thua), r))
        scored.sort(key=lambda x: -x[0])
        m.cands = scored
        if not scored:
            m.note = "không có dòng nào mang họ tên chủ / người nộp"
        out.append(m)
    # Ghép dần: dòng là lựa chọn tốt nhất của đúng 1 TB → TB đó giữ; loại dòng đó khỏi TB khác rồi xét lại.
    # Một dòng là lựa chọn tốt nhất của 2 TB trở lên → báo trùng, để người dùng chọn.
    claimed: dict[str, str] = {}
    while True:
        best: dict[str, list[Match]] = {}
        for m in out:
            if m.result in (SURE, CLASH) or not m.cands:
                continue
            left = [c for c in m.cands if P.norm(c[1]["soBN"]) not in claimed]
            if not left:
                m.result, m.note = NONE, "các dòng cùng tên đã ghép cho TB khác"
                continue
            if len(left) == 1 or left[0][0] > left[1][0]:
                best.setdefault(P.norm(left[0][1]["soBN"]), []).append(m)
            else:
                m.result = MANY
                m.note = f"{len(left)} dòng cùng họ tên, không tách được bằng số thửa – tự chọn"
        if not best:
            break
        for sbn, ms in best.items():
            if len(ms) == 1:
                m = ms[0]
                m.result, m.sbn = SURE, sbn
                m.row = next(c[1] for c in m.cands if P.norm(c[1]["soBN"]) == sbn)
                m.note = (f"chọn dòng khớp nhiều thửa hơn / loại trừ ({len(m.cands)} dòng cùng tên)"
                          if len(m.cands) > 1 else "")
                claimed[sbn] = m.tb
            else:
                for m in ms:
                    m.result = CLASH
                    m.note = "cùng 1 dòng với TB " + ", ".join(x.tb for x in ms if x is not m) + " – tự chọn"
                claimed[sbn] = ""            # dòng đang tranh chấp: không cho TB khác tự nhận
    return out


def row_label(r: dict) -> str:
    st = r.get("stateTitle") or r.get("state") or "?"
    return f"{r.get('soBN', '')} · {st} · {str(r.get('text') or '')[:120]}"


def tb_for_row(hoso: list[HoSo], row: dict, known: dict[str, str] | None = None) -> tuple[str, str, list[tuple[int, str]]]:
    """Hồ sơ ĐANG MỞ trên màn hình (1 dòng «Xử lý công việc») là TB nào – chiều ngược của match().

    known: số biên nhận → TB (số đã có trong Excel / tiến độ app). Số của dòng đã thuộc 1 TB → nhận TB đó luôn.
    Còn lại chỉ xét TB CHƯA có số: điểm = họ tên ×100 + số thửa thấy trên dòng; nhận khi đúng 1 TB điểm cao nhất.
    Trả (tb hoặc "", ghi chú, [(điểm, tb)…] điểm cao trước) – không chắc thì tb = "" để người dùng tự chọn."""
    sbn = P.norm(row.get("soBN", ""))
    if not sbn:
        return "", "không đọc được số biên nhận của hồ sơ đang mở", []
    owner = {P.norm(k): v for k, v in (known or {}).items() if P.norm(k)}.get(sbn)
    if owner:
        return owner, f"số biên nhận {sbn} đã ghi cho TB {owner}", [(0, owner)]
    f = row_fields(row)
    scored: list[tuple[int, str]] = []
    have = {v for v in (known or {}).values()}
    for h in hoso:
        if h.tb in have:                 # TB đã có số khác → không phải hồ sơ này
            continue
        ns = max((name_score(f, n) for n in names_of(h)), default=0)
        if ns:
            scored.append((ns * 100 + thua_score(f, h.thua), h.tb))
    scored.sort(key=lambda x: -x[0])
    if not scored:
        return "", "không TB nào (chưa có số biên nhận) mang họ tên trên hồ sơ đang mở", []
    if len(scored) > 1 and scored[0][0] == scored[1][0]:
        same = [tb for s, tb in scored if s == scored[0][0]]
        return "", f"{len(same)} TB cùng điểm ({', '.join(same[:6])}) – chọn TB trong bảng rồi bấm lại", scored
    return scored[0][1], (f"ghép theo họ tên + thửa ({len(scored)} TB cùng tên)" if len(scored) > 1 else "ghép theo họ tên"), scored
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
const isAcc = """ + config.ACCOUNT_JS + r""";
const names = () => { const v = new Set();
  for (const el of document.querySelectorAll('header *, nav *, .navbar *, .main-header *, .page-header *, .top-menu *, .user-info *, .dropdown-user *')) {
    if (el.children.length || el.closest('.modal, [role="dialog"], table, .dropdown-menu')) continue;
    if (!vis(el)) continue; const t = (el.textContent || '').trim(); if (isAcc(el, t)) v.add(t.toLowerCase()); }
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
    return config.judge_login(st.get("names"), settings.tai_khoan)


def _who(st: dict) -> str:
    ns = st.get("names") or []
    return f"Đã đăng nhập {ns[0]}" if len(ns) == 1 else "Đã vào VBDLIS (chưa đọc được tên tài khoản)"
'''

# ==============================================================================
# MODULE: vbdlis_auto.chrome (chrome.py)
# ==============================================================================
_SOURCES['vbdlis_auto.chrome'] = r'''"""Mở Chrome cho từng luồng và kiểm phiên đăng nhập.

Nguyên tắc (README §2, §7, §10):
- 1 luồng = 1 thư mục hồ sơ Chrome riêng = 1 phiên đăng nhập = đúng 1 tab VBDLIS.
  Hai tab chung một hồ sơ trên trang thật bị văng → app không bao giờ mở tab thứ hai.
- Chrome thường, KHÔNG có cờ tự động hóa. Đăng nhập: người dùng tự gõ, hoặc app điền hộ qua cổng
  DevTools (cdp.py) bằng tài khoản / mật khẩu / mã Google Authenticator người dùng gõ vào app
  (chỉ giữ trong bộ nhớ). CAPTCHA slider (#vbd-ajax-recaptcha): Session.solve_captcha() nhờ
  sider_captcha_solver kéo; không giải được thì đưa cửa sổ lên để người dùng làm tay.
  App gắn Selenium vào sau (debugger_address).
- Không chép / tiêm cookie giữa các luồng. Ngoại lệ: người dùng chủ động chọn 1 hồ sơ Chrome có sẵn
  để chép (chỉ đọc bản gốc) vào 1 luồng – import_profile().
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
from functools import lru_cache


@lru_cache(maxsize=1)
def _load_session_tools():
    """Chỉ nạp các thư viện phiên thật khi cần gắn WebDriver."""
    global ActionChains, By, WebDriverWait, EC, sider_solve, _SiderPredictor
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


ActionChains = By = WebDriverWait = EC = sider_solve = _SiderPredictor = None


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

LOGIN_JS = "const isAcc = " + config.ACCOUNT_JS + ";" + r"""
const sel = 'header *, nav *, .navbar *, .main-header *, .page-header *, .top-menu *, .user-info *, .dropdown-user *';
const vals = new Set();
for (const el of document.querySelectorAll(sel)) {
  if (el.children.length || el.closest('.modal, [role="dialog"], table, .dropdown-menu')) continue;
  const r = el.getBoundingClientRect();
  if (!r.width || !r.height) continue;
  const t = (el.textContent || '').trim();
  if (isAcc(el, t)) vals.add(t.toLowerCase());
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
    return tab_status(devtools_tabs(config.port_of(n)), settings)


def tab_status(tabs, settings):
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


# ---------------------------------------------------------------- Dùng hồ sơ Chrome có sẵn cho 1 luồng
# Chrome mới không cho bật cổng gỡ lỗi trên thư mục dữ liệu mặc định → CHÉP hồ sơ người dùng chọn
# (chỉ đọc bản gốc) sang thư mục luồng. Không chép bộ nhớ đệm, tiện ích, mật khẩu đã lưu.
IMPORT_SKIP_DIRS = {
    "cache", "code cache", "gpucache", "dawncache", "dawngraphitecache", "dawnwebgpucache", "grshadercache",
    "shadercache", "graphitedawncache", "blob_storage", "crashpad", "extensions", "local extension settings",
    "extension state", "extension rules", "extension scripts", "sync extension settings",
    "managed extension settings", "cachestorage", "scriptcache", "optimization guide prediction models",
    "safe browsing", "download service", "feature engagement tracker",
}
IMPORT_SKIP_FILES = {"lockfile", "secure preferences", "login data", "login data-journal",
                     "login data for account", "login data for account-journal", "singletonlock",
                     "singletoncookie", "singletonsocket"}


def chrome_user_data_dir() -> str:
    return os.path.join(os.environ.get("LOCALAPPDATA") or os.path.expanduser("~"), "Google", "Chrome", "User Data")


def list_chrome_profiles(user_data: str | None = None) -> list[tuple[str, str, str]]:
    """[(thư mục, tên hồ sơ, tài khoản Google)] đọc từ Local State của Chrome (chỉ đọc)."""
    ud = user_data or chrome_user_data_dir()
    try:
        with open(os.path.join(ud, "Local State"), encoding="utf-8") as f:
            cache = (json.load(f).get("profile") or {}).get("info_cache") or {}
    except (OSError, ValueError, AttributeError):
        return []
    out = []
    for d, info in cache.items():
        if isinstance(info, dict) and os.path.isdir(os.path.join(ud, d)):
            out.append((d, str(info.get("name") or d), str(info.get("user_name") or "")))
    return sorted(out, key=lambda x: x[1].lower())


def _import_ignore(src: str, names: list[str]) -> set[str]:
    out = set()
    for x in names:
        lx = x.lower()
        p = os.path.join(src, x)
        if (lx in IMPORT_SKIP_DIRS and os.path.isdir(p)) or (lx in IMPORT_SKIP_FILES and not os.path.isdir(p)):
            out.add(x)
    return out


def import_profile(n: int, settings: config.Settings, src_dir: str, user_data: str | None = None) -> tuple[bool, str]:
    """Chép hồ sơ Chrome src_dir (vd «Profile 21») của Chrome thường sang hồ sơ luồng n.
    Bản gốc chỉ được đọc. Hồ sơ cũ của luồng được đổi tên thành <w n>.bak-<giờ>, không xoá."""
    ud = user_data or chrome_user_data_dir()
    src = os.path.join(ud, src_dir)
    bad = (not src_dir or src_dir.strip(" .") == "" or any(c in src_dir for c in "/\\:")
           or os.path.normpath(src_dir) != src_dir)
    if bad or not os.path.isdir(src):
        return False, f"Không thấy hồ sơ Chrome «{src_dir}»"
    if _profile_in_use(ud):
        return False, "Chrome thường đang mở – đóng HẾT cửa sổ Chrome (kể cả chạy ngầm) rồi làm lại"
    port = config.port_of(n)
    prof = config.profile_dir(n, settings)
    if devtools_tabs(port) is not None or _profile_in_use(prof):
        return False, f"Chrome luồng {n} đang mở – đóng Chrome luồng {n} trước"
    try:
        with open(os.path.join(ud, "Local State"), encoding="utf-8") as f:
            crypt = json.load(f).get("os_crypt")
    except (OSError, ValueError, AttributeError):
        crypt = None
    if not isinstance(crypt, dict):
        return False, "Không đọc được khoá mã hoá trong «Local State» của Chrome – không chép được phiên"
    bak = ""
    if os.path.exists(prof):
        bak = f"{prof}.bak-{time.strftime('%Y%m%d-%H%M%S')}"
        try:
            os.rename(prof, bak)
        except OSError as e:
            return False, f"Không cất được hồ sơ cũ của luồng {n}: {e}"
    errs: list = []
    try:
        shutil.copytree(src, os.path.join(prof, "Default"), ignore=_import_ignore)
    except shutil.Error as e:            # file lẻ không đọc được (đang bị giữ) – vẫn chép phần còn lại
        errs = list(e.args[0]) if e.args and isinstance(e.args[0], list) else [str(e)]
    except OSError as e:
        shutil.rmtree(prof, ignore_errors=True)
        if bak:
            try:
                os.rename(bak, prof)
            except OSError:
                pass
        return False, f"Chép hồ sơ thất bại: {e}"
    try:
        with open(os.path.join(prof, "Local State"), "w", encoding="utf-8") as f:
            json.dump({"os_crypt": crypt}, f)
        pref = os.path.join(prof, "Default", "Preferences")
        if os.path.exists(pref):        # bỏ đăng ký tiện ích (tiện ích nạp từ thư mục ngoài vẫn có thể chạy)
            with open(pref, encoding="utf-8") as f:
                data = json.load(f)
            if isinstance(data, dict):
                data.pop("extensions", None)
                with open(pref, "w", encoding="utf-8") as f:
                    json.dump(data, f)
    except (OSError, ValueError) as e:
        shutil.rmtree(prof, ignore_errors=True)
        if bak:
            try:
                os.rename(bak, prof)
            except OSError:
                pass
        return False, f"Đã chép nhưng không ghi được cấu hình hồ sơ: {e} – đã trả lại hồ sơ cũ"
    _no_password_prompt(prof)
    msg = f"Đã chép hồ sơ «{src_dir}» sang luồng {n} ({prof})"
    if bak:
        msg += f"; hồ sơ cũ cất ở {bak}"
    if errs:
        msg += f"; {len(errs)} file không chép được (bỏ qua)"
    return True, msg


class Session:
    """Selenium gắn vào Chrome của một luồng. Cần chromedriver (Selenium Manager tự tải nếu chưa có)."""

    def __init__(self, n: int, settings: config.Settings):
        self.n, self.settings, self.driver = n, settings, None
        self.nhe_msg = ""
        self.on_captcha = None           # Ghi mẫu: hàm (png, info) nhận ảnh CAPTCHA + kết quả mỗi lần AI kéo

    def attach(self):
        _load_session_tools()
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
        return config.judge_login(info.get("names"), self.settings.tai_khoan)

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

    def manual_input_ready(self) -> bool:
        """Chỉ cho nhập khi đọc được biểu mẫu của phiên và ô xác minh đã biến mất."""
        from .cdp import CAPTCHA_DETECT_JS
        if self.driver is None:
            return False
        script = ("return document.readyState === 'complete' && location.href.startsWith(arguments[0])"
                  " && !(" + CAPTCHA_DETECT_JS + ");")
        try:
            return self.driver.execute_script(script, self.settings.base_url) is True
        except Exception:
            return False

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

    def _report_captcha(self, png: bytes, **info) -> None:
        """Gửi mẫu CAPTCHA cho bộ Ghi mẫu (nếu bật). Không bao giờ làm hỏng việc giải."""
        cb = getattr(self, "on_captcha", None)
        if cb is None or not png:
            return
        try:
            cb(png, info)
        except Exception:
            pass

    def _nhan_giai_xong(self) -> str:
        """Nhãn mẫu khi khung CAPTCHA biến mất: "ok" chỉ khi vẫn ở trang VBDLIS
        (trang bị chuyển đi – hết phiên, lỗi – thì khoảng cách không phải đáp án)."""
        try:
            url = str(self.driver.current_url or "")
        except Exception:
            return "roi-trang"
        return "ok" if url.startswith(self.settings.base_url) else "roi-trang"

    def captcha_png(self) -> bytes:
        """Ảnh nền canvas CAPTCHA đang hiện (b"" nếu không có) – để ghi mẫu khi AI không chạy."""
        if self.driver is None or By is None:
            return b""
        try:
            return self.driver.find_element(By.CSS_SELECTOR, "#vbd-ajax-recaptcha canvas:first-child").screenshot_as_png
        except Exception:
            return b""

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
            bg_png = b""
            meta: dict = {"lan": attempt}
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
                meta.update(khoang_cach=distance, rong_anh=iw, rong_css=css_w)
                if not (5 < distance <= 500):
                    self._say(f"Khoang cach khong dung duoc: {distance!r}")
                    self._report_captcha(bg_png, ket_qua="khong-dung", **meta)
                    return False
                self._say(f"Khoang cach can keo: {distance:.1f}px")
                slider_el = self.driver.find_element(By.CSS_SELECTOR, css_slider)
                self._say("Dang keo chuot...")
                self._drag_slider(slider_el, distance)
                time.sleep(2)
                if self._captcha_gone():
                    self._say("Giai CAPTCHA thanh cong")
                    self._report_captcha(bg_png, ket_qua=self._nhan_giai_xong(), **meta)
                    return True
                self._say("Keo lech hoac bi chan.")
                self._report_captcha(bg_png, ket_qua="lech", **meta)
            except Exception as e:
                self._say(f"Loi giai CAPTCHA: {type(e).__name__}: {e}")
                self._report_captcha(bg_png, ket_qua="loi", **meta)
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
# MODULE: vbdlis_auto.np_lib (np_lib.py)
# ==============================================================================
_SOURCES['vbdlis_auto.np_lib'] = r"""
# Thư viện thao tác trang VBDLIS chạy trong trang (Selenium execute_async_script).
#
# Lấy từ np-lib.js của tiện ích «VBDLIS điền nhanh Bắc Lũng» 1.0.1 (VERSION 34) – không sửa tay file này,
# sinh lại bằng build_np_lib.py. Khác bản gốc:
# - VERSION 35; Lưu kho: so Loại giấy tờ bằng isOpt, chờ Cập nhật hồ sơ quét tới 150 giây;
# - Kết ISO: cho phép hộp hỏi liên kết không gian / Tiếp tục;
# - thêm A_quyTrinhBL, A_nguoiNopBL, A_giayToBL, A_readSBN (Tiếp nhận theo video «Nhập bước 1»);
# - VERSION 37 (Python và JS cùng số); thêm QT_ticked (hỏi ô Đã xử lý của 1 tác vụ – Kết ISO không bấm lại);
# - VERSION 38: thêm SCR_detect (CHỈ ĐỌC màn hình đang mở: Quy trình xử lý, cửa sổ tác vụ, dòng hồ sơ đang chọn).
# - VERSION 41: bước 5 tác vụ theo tiện ích 1.22.3 (C_donTask, pháp lý 180 s + không có gì cập nhật, ISO tự tích,
#   Lưu kho chờ nút +, chọn người tải lại danh sách / 1 dòng)
# - VERSION 42: soát đối kháng – pháp lý đóng cửa sổ / không cập nhật được, ô bước nhận phải là «(Tiếp theo)»,
#   Lưu kho chờ Cập nhật theo số giấy tờ
# - VERSION 43: nghiệp vụ theo tiện ích 1.22.3 + 3 video: Tiếp nhận không tích «Đã xử lý», tích «Giấy tờ gửi về
#   một cửa»; Nhập đơn lấy «Số thứ tự hồ sơ» (B_soThuTu), Diện tích PL để trống; 5 tác vụ tích «Đã xử lý» trước
#   khi mở (pháp lý / giấy tờ / lưu kho), Giấy tờ chờ «Cập nhật thành công», Lưu kho «Chọn tập tin» + «Chỉnh sửa» Loại
# - VERSION 44: Lưu kho theo luồng Việt Yên mới – HT_lkOpen / HT_lkFile / HT_lkSave («+» → «Thêm tập tin» → Loại / Mô tả /
#   Tên giấy tờ → Lưu → «Tải lên» từng dòng → «Cập nhật» một lần); lỗi trước «Cập nhật» → «CHUA_LUU: …», captcha →
#   «CAPTCHA: …»; HT_luuKho giữ nguyên (không dùng từ v44 – giữ lại)

VERSION = 46

JS = r'''/*
 * Thư viện thao tác trang VBDLIS (bước riêng của Xã Bắc Lũng) – chạy trong MAIN world của trang (để dùng jQuery/Select2 của trang).
 * Mỗi bước được gọi qua window.__vbdBl.run(tenBuoc, thamSo) và luôn trả về {ok, data, log, error}.
 * Không đọc cookie/token, không gọi API nội bộ – chỉ thao tác giao diện như người dùng.
 */
(() => {
  const VERSION = 46;
  let DELAY = 2000; // thời gian chờ tải dữ liệu sau xác nhận/chuyển tiếp (ms), Extension gửi sang
  // Lần cuối NGƯỜI DÙNG bấm / gõ trên trang (sự kiện thật, isTrusted) – luồng Việt Yên không bấm nút khi người dùng đang thao tác
  if (!window.__vbdBlUserHook) {
    window.__vbdBlUserHook = true; window.__vbdBlUserAt = 0;
    ['mousedown', 'keydown', 'wheel', 'touchstart'].forEach((ev) => window.addEventListener(ev, (e) => { if (e.isTrusted) window.__vbdBlUserAt = Date.now(); }, true));
  }
  if (window.__vbdBl && window.__vbdBl.version === VERSION) return;

  // ---------- tiện ích chung ----------
  const sleep = (ms) => new Promise((r) => setTimeout(r, ms));
  const vis = (e) => !!(e && e.isConnected && (e.offsetWidth || e.offsetHeight || e.getClientRects().length));
  const norm = (s) => String(s == null ? '' : s).normalize('NFC').replace(/\s+/g, ' ').trim();
  const low = (s) => norm(s).toLowerCase();
  const q = (sel, root = document) => (root ? root.querySelector(sel) : null);
  const qa = (sel, root = document) => (root ? [...root.querySelectorAll(sel)] : []);
  const J = () => window.jQuery;

  // đang chờ gì đó mà trang bật hộp "Số biên nhận … đã được sử dụng" → thôi chờ ngay (không đợi hết thời gian)
  let inDup = false;
  const dupOpen = () => { const j = openJc(); return !!j && /đã được sử dụng/i.test(norm(j.textContent)); };
  async function waitFor(fn, timeout = 15000, step = 200, label = '') {
    const t0 = Date.now();
    while (Date.now() - t0 < timeout) {
      try { const v = fn(); if (v) return v; } catch (e) { /* bỏ qua, thử lại */ }
      if (!inDup && dupOpen()) throw new Error('TRÙNG_DLG');
      await sleep(step);
    }
    throw new Error('Hết thời gian chờ: ' + label);
  }

  function must(el, label) { if (!el) throw new Error('Không tìm thấy: ' + label); return el; }

  function click(el) {
    must(el, 'phần tử để bấm');
    try { el.scrollIntoView({ block: 'center' }); } catch (e) {}
    el.click();
  }

  // Gán giá trị ô nhập như người dùng gõ
  function setVal(el, v, { blur = true } = {}) {
    must(el, 'ô nhập');
    const proto = el.tagName === 'TEXTAREA' ? HTMLTextAreaElement.prototype : HTMLInputElement.prototype;
    const setter = Object.getOwnPropertyDescriptor(proto, 'value').set;
    try { el.focus(); } catch (e) {}
    setter.call(el, v == null ? '' : String(v));
    el.dispatchEvent(new Event('input', { bubbles: true }));
    el.dispatchEvent(new Event('change', { bubbles: true }));
    if (blur) el.dispatchEvent(new Event('blur', { bubbles: true }));
  }


  // ---------- điền ô có định dạng (input mask / số) ----------
  function readNum(el) {
    let v = '';
    try { if (el.inputmask && el.inputmask.unmaskedvalue) v = String(el.inputmask.unmaskedvalue()); } catch (e) {}
    if (!v) v = String(el.value || '');
    v = v.replace(/[^\d.,-]/g, '');
    if (v.includes('.') && v.includes(',')) v = v.indexOf(',') < v.indexOf('.') ? v.replace(/,/g, '') : v.replace(/\./g, '').replace(',', '.');
    else if (v.includes(',')) v = /,\d{3}$/.test(v) ? v.replace(/,/g, '') : v.replace(',', '.');
    return v === '' ? NaN : parseFloat(v);
  }
  const sameVal = (el, v, numeric) => numeric ? Math.abs(readNum(el) - parseFloat(v)) < 1e-6 : norm(el.value) === norm(v);

  async function fill(el, v, { numeric = false, label = '' } = {}) {
    must(el, label || 'ô nhập');
    const s = String(v);
    const setter = Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, 'value').set;
    const fire = (t) => el.dispatchEvent(new Event(t, { bubbles: true }));
    try { el.focus(); } catch (e) {}
    // Cách 1: API inputmask hoặc jQuery .val() (thư viện mask móc vào valHooks)
    try {
      if (el.inputmask && el.inputmask.setValue) el.inputmask.setValue(s);
      else if (J()) J()(el).val(s);
      else setter.call(el, s);
    } catch (e) { setter.call(el, s); }
    fire('change');
    await sleep(150);
    if (sameVal(el, s, numeric)) { fire('blur'); await sleep(100); if (sameVal(el, s, numeric)) return; }
    // Cách 2: gõ từng ký tự
    try { el.focus(); } catch (e) {}
    setter.call(el, ''); fire('input');
    for (const ch of s) {
      const kc = ch.charCodeAt(0);
      el.dispatchEvent(new KeyboardEvent('keydown', { bubbles: true, key: ch, keyCode: kc, which: kc }));
      setter.call(el, el.value + ch);
      el.dispatchEvent(new InputEvent('input', { bubbles: true, data: ch, inputType: 'insertText' }));
      el.dispatchEvent(new KeyboardEvent('keyup', { bubbles: true, key: ch, keyCode: kc, which: kc }));
      await sleep(40);
    }
    fire('change'); fire('blur');
    await sleep(200);
    if (!sameVal(el, s, numeric)) throw new Error(`Không ghi được "${label}": cần "${s}", ô đang là "${el.value}"`);
  }


  // ---------- chờ trang tải xong dữ liệu ----------
  function busy(root = document) {
    if (qa('.dataTables_processing, .blockUI, .loading, .spinner, .loader, [class*="processing"]', root)
      .some((e) => vis(e) && e.offsetWidth > 20)) return true;
    return qa('div, span', root).some((e) => vis(e) && e.children.length < 3 && /^Đang xử lý/i.test(norm(e.textContent)));
  }
  async function waitIdle(root, label = 'tải dữ liệu', timeout = 30000) {
    await sleep(300);
    await waitFor(() => !busy(root), timeout, 200, label);
    await sleep(300);
    await waitFor(() => !busy(root), timeout, 200, label);
  }

  // ---------- bắt hộp alert() của trang trong lúc Extension thao tác ----------
  const alerts = [];
  const origAlert = window.alert;
  function hookAlert(on) {
    if (on) window.alert = (msg) => { alerts.push(norm(msg)); console.warn('[VBDLIS-Ext] alert bị chặn:', msg); };
    else window.alert = origAlert;
  }
  function takeAlert() { return alerts.length ? alerts.splice(0).join(' | ') : ''; }

  function topModal(prefix) { return qa(`[id^="${prefix}"]`).filter(vis).pop() || null; }
  const byText = (root, sel, text) => qa(sel, root).filter(vis).find((b) => norm(b.textContent) === text);

  // ---------- jQuery-confirm ----------
  const openJc = () => qa('.jconfirm.jconfirm-open').filter(vis).pop() || null;
  // ô captcha (VBDLIS: #vbd-ajax-recaptcha – canvas nền, mảnh ghép, thanh kéo «Thử lại» – nằm trong 1 hộp jconfirm):
  // nhận theo PHẦN TỬ đang hiện, cùng bộ chọn / cách xét «đang hiện» với cdp.CAPTCHA_DETECT_JS (chữ của hộp có thể không
  // nói gì tới captcha)
  const CAP_SEL = '#vbd-ajax-recaptcha, [id*="captcha" i], [class*="captcha" i], [data-sitekey], img[src*="captcha" i], iframe[src*="captcha" i], iframe[title*="captcha" i]';
  const capShown = (e) => {
    if (!e || !e.isConnected || e.closest('#vbdlis-auto-hud')) return false;
    const r = e.getBoundingClientRect(); if (!(r.width > 0 && r.height > 0)) return false;
    const s = getComputedStyle(e); return s.visibility !== 'hidden' && s.display !== 'none';
  };
  // hộp jconfirm đang chứa ô captcha → app KHÔNG bấm nút nào của hộp đó (AI / người dùng giải)
  const jcCap = (j) => !!j && qa(CAP_SEL, j).some(capShown);
  function jcInfo(j) {
    return {
      title: norm(q('.jconfirm-title', j) && q('.jconfirm-title', j).textContent),
      text: norm((q('.jconfirm-content', j) || j).textContent).slice(0, 400),
      buttons: qa('.jconfirm-buttons button', j).map((b) => norm(b.textContent)),
      red: /jconfirm-type-red/.test(j.innerHTML) || !!q('.jconfirm-buttons button.btn-red', j),
      cap: jcCap(j),
    };
  }
  async function jcClick(j, kind = 'ok') {
    let b;
    if (kind === 'ok') {
      b = q('.jconfirm-buttons button.btn-orange', j) ||
        qa('.jconfirm-buttons button', j).find((x) => /đồng ý|ok|có|xác nhận|đóng/i.test(x.textContent)) ||
        q('.jconfirm-buttons button', j);
    } else {
      b = q('.jconfirm-buttons button.btn-default', j);
    }
    click(must(b, 'nút trong hộp thoại'));
    await waitFor(() => !j.isConnected || !j.classList.contains('jconfirm-open') || !vis(j), 8000, 100, 'đóng hộp thoại');
    await sleep(DELAY);
  }
  // thông báo trùng: "đã tồn tại", "Số biên nhận … đã được sử dụng cho hồ sơ khác"…
  const DUP_RE = /đã tồn tại|trùng|đã có|đã được sử dụng/i;
  async function throwIfDupDialog() {
    const j = openJc(); if (!j) return;
    const info = jcInfo(j);
    if (DUP_RE.test(info.title + ' ' + info.text)) {
      await jcClick(j, 'ok').catch(() => {});
      await waitFor(() => !openJc(), 5000, 150, 'đóng hộp thông báo').catch(() => {});
      throw new Error(`TRÙNG: ${info.title} – ${info.text}`);
    }
  }
  // Hộp "Số biên nhận … đã được sử dụng cho hồ sơ khác" có thể bật ra ở BẤT KỲ lúc nào của Tiếp nhận (rời ô Số biên nhận,
  // thêm thửa, Lưu…) → bấm ĐỒNG Ý ngay và báo TRÙNG để tool ghi Trạng thái, sang hồ sơ sau
  async function dupSoBN(waitMs) {
    if (inDup) return '';
    inDup = true;
    try { return await dupSoBN0(waitMs); } finally { inDup = false; }
  }
  async function dupSoBN0(waitMs) {
    const t0 = Date.now();
    for (;;) {
      const j = openJc();
      if (j) {
        const i = jcInfo(j);
        if (/đã được sử dụng/i.test(i.title + ' ' + i.text)) {
          await jcClick(j, 'ok').catch(() => {});
          await waitFor(() => !openJc(), 5000, 150, 'đóng hộp thông báo').catch(() => {});
          return `TRÙNG: ${i.title} – ${i.text}`;
        }
      }
      if (Date.now() - t0 >= waitMs) return '';
      await sleep(150);
    }
  }
  // ô nhập theo nhãn (đúng nhãn, bỏ dấu *) trong một vùng
  function inputByLabel(root, re) {
    const lb = qa('label', root).filter(vis).find((l) => re.test(norm(l.textContent).replace(/\s*\*\s*$/, '')));
    if (!lb) return null;
    if (lb.htmlFor) { const x = document.getElementById(lb.htmlFor); if (x) return x; }
    const grp = lb.closest('.form-group, .col, [class*="col-"]') || lb.parentElement;
    return q('input:not([type=hidden]), textarea', grp);
  }
  // Hộp báo lỗi: hộp đỏ (jconfirm-type-red / nút btn-red, vd. "Không thể cập nhật dữ liệu pháp lý"), hoặc chữ báo lỗi
  // (theo DLG_ERR / ERR_TOAST của luồng Việt Yên – so không dấu)
  const ERR_RE = /(khong the|khong duoc|that bai|khong thanh cong|(co|bi|gap|xay ra) loi|^loi\b|\bloi:|vui long|chua chon|chua dap ung|khong co quyen|khong co ma dinh danh|\berror\b|exception)/;
  const fold = (x) => norm(x).toLowerCase().normalize('NFD').replace(/[\u0300-\u036f]/g, '').replace(/đ/g, 'd');
  // hộp đỏ chỉ tính là lỗi khi không phải câu hỏi xác nhận ("…có muốn / thật sự / xác nhận…?")
  const isErrorNotice = (info) => (!!info.red && !/\?|muon|xac nhan|that su/.test(fold(info.title + ' ' + info.text))) ||
    ERR_RE.test(fold(info.title)) || ERR_RE.test(fold(info.text));
  // gợi ý cách sửa cho các lỗi hay gặp trên trang thật
  function errHint(info) {
    const t = fold(info.title + ' ' + info.text);
    if (/ma dinh danh/.test(t)) return ' → GỢI Ý: chủ sử dụng trong đơn chưa có mã định danh (CCCD 12 số; CMND 9 số không đủ). Mở Nhập đơn đăng ký → sửa người đó: Loại giấy tờ = Căn cước công dân, Số giấy tờ + Mã số định danh = số CCCD 12 số → Lưu, rồi làm lại Cập nhật dữ liệu pháp lý.';
    if (/chua dap ung nhom/.test(t)) return ' → GỢI Ý: thông tin đăng ký (chủ / thửa) còn thiếu so với yêu cầu nhóm dữ liệu – xem chi tiết trong hộp, sửa ở Nhập đơn đăng ký rồi làm lại.';
    return '';
  }

  function collectNotices() {
    const out = [];
    const j = openJc(); if (j) out.push(jcInfo(j));
    qa('.jq-toast-single, .toast, .noty_bar, .growl, .bootbox, .swal2-popup').filter(vis)
      .forEach((t) => out.push({ title: 'toast', text: norm(t.textContent).slice(0, 300) }));
    qa('label.error, .field-validation-error').filter(vis)
      .forEach((t) => out.push({ title: 'validate', text: norm(t.textContent).slice(0, 200) }));
    return out;
  }

  // Bấm một nút rồi xử lý mọi hộp thông báo cho tới khi doneFn() đúng
  // allow: chỉ Đồng ý những hộp có chữ khớp (hộp hỏi của đúng bước này / báo thành công); hộp lạ → dừng, không bấm
  async function actAndSettle(btn, doneFn, label, notices, { timeout = 30000, quietMs = 0, allow = null } = {}) {
    click(btn);
    const t0 = Date.now(); let last = Date.now();
    while (Date.now() - t0 < timeout) {
      const j = openJc();
      if (j) {
        const info = jcInfo(j); notices.push(info); last = Date.now();
        if (isErrorNotice(info)) { await jcClick(j, 'ok').catch(() => {}); throw new Error(`${label}: hệ thống báo "${info.title} – ${info.text}"${errHint(info)}`); }
        if (allow && !allow.test(info.title + ' ' + info.text) && !/thành công/i.test(info.title + ' ' + info.text)) throw new Error(`${label}: trang hiện hộp lạ "${info.title} – ${info.text}" – tool không bấm, kiểm tra tay`);
        await jcClick(j, 'ok');
        continue;
      }
      if (quietMs && Date.now() - last > quietMs && Date.now() - t0 > quietMs) { if (!doneFn || doneFn()) return; }
      if (!quietMs && doneFn()) return;
      await sleep(200);
    }
    throw new Error('Hết thời gian chờ: ' + label);
  }

  // ---------- theo tiện ích 1.22.3: thông báo nổi + hộp tự trả lời ----------
  const ERR_TOAST = /(khong thanh cong|that bai|^loi\b|\b(co|bi|gap|xay ra) loi\b|vui long|chua chon|khong the|khong duoc|khong co quyen|\berror\b)/;
  const ERR_W = /(vui long|khong the|khong duoc|that bai|khong thanh cong|(co|bi|gap|xay ra) loi)/;
  const txtSp = (el) => { const p = []; const w = document.createTreeWalker(el, NodeFilter.SHOW_TEXT); for (let n = w.nextNode(); n && p.length < 200; n = w.nextNode()) p.push(n.nodeValue); return norm(p.join(' ')); };
  const toastEls = () => qa('.jq-toast-single, .toast, .noty_bar, .growl, .swal2-popup').filter(vis);
  const toastInfo = (t) => ({ title: 'toast', text: txtSp(t).slice(0, 300), cls: String(t.className || '') });
  const toastBad = (x) => ERR_TOAST.test(fold(x.text)) || /toast-error|toast-warning|swal2-error|jq-icon-error|jq-icon-warning/.test(x.cls);
  const toastOk = (x) => !ERR_TOAST.test(fold(x.text)) && (/toast-success|swal2-success|jq-icon-success/.test(x.cls) || /thanh cong/.test(fold(x.text)));
  function newToasts(seen) { const out = []; for (const t of toastEls()) { if (seen.has(t)) continue; seen.add(t); out.push(toastInfo(t)); } return out; }
  // hộp hỏi được tự Đồng ý (AUTO_DIALOGS của tiện ích)
  const AUTO_F = /cap nhat (lai )?dia chi tai san|giay to tuy than da ton tai|lien ket 3 khoi.*tiep tuc/;
  const ASK_W = /\?|co muon|co chac|ban muon|that su muon|hay khong|xac nhan/;
  // hộp captcha: không có nút nào để app bấm (jcSole / jcYes / lkAck đều bỏ qua)
  const jcBtns = (j) => (jcCap(j) ? [] : qa('.jconfirm-buttons button', j).filter((b) => vis(b) && norm(b.textContent) && !/^[×x]$/.test(norm(b.textContent))));
  // hộp chỉ có đúng 1 nút Đồng ý / OK / Đóng và không hỏi gì (soleOk của tiện ích)
  const jcSole = (j) => { const bs = jcBtns(j); const i = jcInfo(j); return bs.length === 1 && /^(dong y|ok|dong)$/.test(fold(bs[0].textContent)) && !ASK_W.test(fold(i.title + ' ' + i.text)) ? bs[0] : null; };
  // hộp «… thành công» app đã đóng (window.__vbdBlOk, giữ 30 hộp cuối): HT_lkSave gọi lại sau captcha nhờ đó biết trang
  // đã lưu cho lần bấm «Cập nhật» trước → không bấm lần hai
  const okNote = (i) => {
    const a = (window.__vbdBlOk = Array.isArray(window.__vbdBlOk) ? window.__vbdBlOk : []);
    a.push({ t: Date.now(), title: String(i.title || ''), text: String(i.text || '').slice(0, 200) });
    if (a.length > 30) a.splice(0, a.length - 30);
  };
  // hộp chỉ báo «… thành công» (đúng 1 nút Đồng ý / OK / Đóng, không hỏi, không báo lỗi, không có captcha) còn mở
  // → bấm cho đóng, ghi lại; trả về chữ của hộp (null: không phải hộp đó, không bấm gì)
  async function jcOkClose(j, log) {
    if (!j) return null;
    const i = jcInfo(j); const f = fold(i.title + ' ' + i.text);
    const one = jcSole(j);
    if (!one || i.cap || !/thanh cong/.test(f) || ERR_W.test(f) || isErrorNotice(i)) return null;
    okNote(i);
    click(one);
    await waitFor(() => !j.isConnected || !j.classList.contains('jconfirm-open') || !vis(j), 8000, 100, '').catch(() => null);
    if (log) log.push(`Đóng hộp «${i.title ? i.title + ': ' : ''}${i.text.slice(0, 120)}» còn mở`);
    return { title: i.title, text: i.text.slice(0, 200) };
  }
  // trang báo tập tin chưa ký số (KY_SO của tiện ích 1.22.3)
  const KY_SO = /chua duoc ky so|ky so tap tin/;
  // so tên dòng / tên giấy tờ (không dấu, bỏ dấu * cuối)
  const sameName = (s, n) => fold(s).replace(/[\s*]+$/, '') === fold(n);
  // chữ của ô (ô có ô nhập chữ: giá trị ô đó)
  const cellVal = (td) => { if (!td) return ''; const i = q('input[type="text"], input:not([type]), textarea', td); const v = i ? norm(i.value) : ''; return v || norm(td.textContent); };
  // chữ của nút (nút chỉ có biểu tượng: theo title / aria-label)
  const btnTxt = (b) => {
    const f = (s) => fold(s || '').replace(/[^a-z0-9 ]+/g, ' ').replace(/\s+/g, ' ').trim();
    return f(b.value || b.textContent) || f(b.title || b.getAttribute('aria-label') || b.getAttribute('data-original-title'));
  };
  // đúng MỘT nút khớp chữ trong root (trùng thì lấy nút ở chân cửa sổ, vẫn phải một) – btn1 của tiện ích
  const btnOne = (root, re) => {
    if (!root) return null;
    const cs0 = qa('button, a, input[type="button"], input[type="submit"]', root).filter((b) => vis(b) && !b.disabled && re.test(btnTxt(b)));
    const cs = cs0.filter((b) => !cs0.some((o) => o !== b && b.contains(o)));
    if (cs.length <= 1) return cs[0] || null;
    const f = cs.filter((b) => b.closest('.modal-footer, .panel-footer'));
    return f.length === 1 ? f[0] : null;
  };
  // bảng trong root có hàng tiêu đề chứa cột headRe (so không dấu) – DataTables có thể tách tiêu đề / thân thành 2 bảng
  function gridOf(root, headRe) {
    if (!root) return null;
    const head = qa('tr', root).find((tr) => [...tr.cells].some((h) => headRe.test(fold(h.textContent))));
    if (!head) return null;
    const hc = [...head.cells];
    const heads = hc.map((h) => fold(h.textContent));
    const n = hc.length;
    const t0 = head.closest('table');
    const bodyOf = (t) => (t ? qa('tbody > tr', t).filter((tr) => tr !== head && !q('th', tr) && tr.cells.length > 1) : []);
    let body = bodyOf(t0).filter((tr) => tr.cells.length === n);
    if (!body.length) {
      const t1 = qa('table', root).find((t) => t !== t0 && bodyOf(t).some((tr) => tr.cells.length === n));
      body = bodyOf(t1).filter((tr) => tr.cells.length === n);
    }
    return { hc, heads, col: (re) => heads.findIndex((h) => re.test(h)), rows: body.filter(vis) };
  }
  // đóng 1 cửa sổ (Đóng / Thoát / ×) – không lưu; hiện hộp hỏi → dừng
  async function closeWin(w, what) {
    if (!w || !vis(w)) return;
    const x = byText(w, 'button, a.btn', 'Đóng') || byText(w, 'button, a.btn', 'Thoát') || qa('.close, [data-dismiss="modal"]', w).find(vis);
    click(must(x, 'nút Đóng ' + what));
    await waitFor(() => !vis(w) || openJc(), 15000, 200, 'đóng ' + what);
    const j = openJc();
    if (j) { const i = jcInfo(j); throw new Error(`Đóng ${what} hiện hộp "${i.title} – ${i.text}" – kiểm tra tay`); }
    await sleep(300);
  }
  async function jcYes(j, re = /^(dong y|co|ok)$/) {
    const b = jcBtns(j).find((x) => re.test(fold(x.textContent)));
    if (!b) return false;
    click(b);
    await waitFor(() => !j.isConnected || !j.classList.contains('jconfirm-open') || !vis(j), 8000, 100, 'đóng hộp thoại');
    await sleep(DELAY);
    return true;
  }
  // Bấm nút rồi theo dõi: thông báo nổi báo lỗi → dừng; hộp tự trả lời (AUTO_F) → Đồng ý; hộp lỗi → OK rồi dừng;
  // hộp báo thành công → OK; hộp lạ → dừng, không bấm. okRe (so không dấu): phải thấy thông báo khớp mới coi là xong.
  async function clickSettle(btn, doneFn, label, notices, { timeout = 30000, okRe = null, auto = AUTO_F, root = null } = {}) {
    const seen = new Set(toastEls());
    let ok = !okRe;
    click(btn);
    const t0 = Date.now();
    while (Date.now() - t0 < timeout) {
      for (const x of newToasts(seen)) {
        notices.push(x);
        if (toastBad(x)) throw new Error(`${label}: trang báo "${x.text}"${errHint({ title: '', text: x.text })}`);
        if (okRe && okRe.test(fold(x.text))) ok = true;
      }
      const j = openJc();
      if (j) {
        const info = jcInfo(j); const f = fold(info.title + ' ' + info.text);
        notices.push(info);
        if (auto && auto.test(f) && !ERR_W.test(f) && await jcYes(j)) continue;
        if (isErrorNotice(info)) { await jcClick(j, 'ok').catch(() => {}); throw new Error(`${label}: hệ thống báo "${info.title} – ${info.text}"${errHint(info)}`); }
        if (okRe && okRe.test(f)) ok = true;
        else if (!/thanh cong/.test(f)) throw new Error(`${label}: trang hiện hộp lạ "${info.title} – ${info.text}" – tool không bấm, kiểm tra tay`);
        await jcClick(j, 'ok');
        continue;
      }
      if (ok && (!doneFn || doneFn())) return;
      await sleep(200);
    }
    const errs = root ? qa('label.error, .field-validation-error', root).filter(vis).map((x) => norm(x.textContent)).filter(Boolean) : [];
    throw new Error('Hết thời gian chờ: ' + label + (ok ? '' : ' (chưa thấy thông báo thành công)') + (errs.length ? ' – ô báo: ' + errs.slice(0, 5).join('; ') : ''));
  }

  // ---------- Select2 ----------
  const s2Items = () => qa('.select2-container--open .select2-results__option')
    .filter((x) => !x.classList.contains('select2-results__message') && !x.classList.contains('loading-results') &&
      x.getAttribute('aria-disabled') !== 'true');

  function typeInto(f, text) {
    const setter = Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, 'value').set;
    setter.call(f, text);
    f.dispatchEvent(new Event('input', { bubbles: true }));
    f.dispatchEvent(new KeyboardEvent('keyup', { bubbles: true, key: 'a' }));
  }

  // Nút “+ Thêm tổ dân phố "…"” VBDLIS hiện trong dropdown khi gõ tên không có trong danh sách (vd. Ba Gò)
  const s2AddBtn = (re) => qa('.select2-container--open .select2-results button, .select2-container--open .select2-results a')
    .filter(vis).find((b) => re.test(norm(b.textContent)));

  async function sel2UI(el, pick, searchText, { addRe = null, addAfter = 2500 } = {}) {
    const $ = J(); const $el = $(el);
    $el.select2('open');
    await waitFor(() => qa('.select2-container--open .select2-results').length, 4000, 100, 'mở dropdown ' + el.name);
    if (searchText != null) {
      const f = await waitFor(() => qa('.select2-container--open .select2-search__field').filter(vis)[0], 3000, 100, 'ô tìm kiếm');
      typeInto(f, searchText);
      await sleep(600);
    }
    // có gợi ý khớp → chọn; không có gợi ý mà có nút “+ Thêm …” (chờ addAfter ms cho chắc danh sách đã lọc xong) → bấm nút đó
    const t0 = Date.now(); let addBtn = null;
    const li = await waitFor(() => {
      const x = s2Items().find(pick); if (x) return x;
      if (addRe && Date.now() - t0 >= addAfter) { addBtn = s2AddBtn(addRe); if (addBtn) return addBtn; }
      return null;
    }, 10000, 200, 'lựa chọn phù hợp trong ' + el.name);
    if (addBtn) { click(addBtn); await sleep(600); return { added: true, text: norm(addBtn.textContent) }; }
    const data = $(li).data('data');
    $(li).trigger('mouseenter').trigger('mouseup');
    await sleep(250);
    if (qa('.select2-container--open .select2-results').length) {
      li.dispatchEvent(new MouseEvent('mouseup', { bubbles: true }));
      await sleep(200);
    }
    if (qa('.select2-container--open .select2-results').length) $el.select2('close');
    return data;
  }

  async function sel2(el, want, { verify } = {}) {
    must(el, 'dropdown');
    // Danh sách lựa chọn có thể tải sau (vd. quy trình tải sau khi chọn xã) → chờ tối đa 20 giây
    // "want" là value của lựa chọn hoặc chữ hiển thị (khớp nguyên văn, hoặc chữ hiển thị bắt đầu bằng "want")
    let opt = null;
    try { opt = await waitFor(() => findOpt(el, want), 20000, 200, `lựa chọn "${want}" trong ${el.name}`); }
    catch (e) {
      const have = [...el.options].filter((o) => o.value && o.value !== '0').slice(0, 8).map((o) => `${o.value}=${norm(o.textContent).slice(0, 40)}`).join('; ');
      throw new Error(`Dropdown "${el.name}" không có lựa chọn "${want}" sau 20 giây (đang có: ${have || 'trống'})`);
    }
    const value = opt.value;
    const ok = verify || (() => String(el.value) === String(value));
    const $ = J();
    if ($ && $(el).data('select2')) {
      try { await sel2UI(el, (li) => { const d = $(li).data('data'); return d && String(d.id) === String(value); }); } catch (e) { /* dùng cách dự phòng */ }
      if (!ok()) {
        $(el).val(value).trigger('change');
        $(el).trigger({ type: 'select2:select', params: { data: { id: value, text: opt.text, element: opt } } });
      }
    } else {
      el.value = value; el.dispatchEvent(new Event('change', { bubbles: true }));
    }
    await waitFor(ok, 6000, 100, `chọn ${el.name} = ${value}`);
  }

  // Tìm theo chữ, chọn gợi ý đầu tiên khớp (dùng cho Tổ dân phố)
  // Điền cửa sổ "Thông tin cá nhân": Họ tên, Ngày/Năm sinh, Giới tính, Số giấy tờ (CCCD), Tổ dân phố; đọc lại kiểm tra
  // Popup "Thông tin cá nhân": Bắc Lũng (trong Hộ gia đình) = #mdlCaNhanChiTiet-…;
  // Việt Yên (Thêm → Cá nhân, đọc DOM 24/11) = #mdlChiTietChuSuDung-… chứa #vModuleCaNhanChiTietV2-… và nút #btnSaveCaNhan-…
  function caNhanModal() {
    return topModal('mdlCaNhanChiTiet-') ||
      qa('[id^="mdlChiTietChuSuDung-"]').filter(vis).filter((m) => q('[id^="btnSaveCaNhan-"]', m) && q('[id^="vModuleCaNhanChiTiet"]', m)).pop() || null;
  }
  async function fillCaNhan(cm, a, log, who) {
    await sleep(700);
    setVal(must(q('input[name="hoTen"]', cm), 'Họ tên'), a.hoTen);
    if (a.ngaySinh && !a.onlyNamSinh) await fill(q('input[name="ngaySinh"]', cm), a.ngaySinh, { label: 'Ngày sinh' });
    await sleep(300);
    // Năm sinh: ô name=namSinh, không có thì tìm theo nhãn "Năm sinh :" (Việt Yên chỉ điền ô này, Ngày sinh để trống)
    const ns = q('input[name="namSinh"]', cm) || inputByLabel(cm, /^Năm sinh\s*:?$/i);
    if (a.onlyNamSinh && a.namSinh && !ns) throw new Error('Không tìm thấy ô Năm sinh trong popup Thông tin cá nhân');
    if (ns && a.namSinh && ns.value !== a.namSinh) await fill(ns, a.namSinh, { label: 'Năm sinh' });
    if (a.onlyNamSinh && ns && a.namSinh && norm(ns.value) !== a.namSinh) throw new Error(`Không ghi được Năm sinh (${a.namSinh})`);
    const gt = must(q('input[type="checkbox"][name="gioiTinh"]', cm), 'ô Giới tính');
    if (gt.checked !== a.gioiTinhNam) { click(gt); await waitFor(() => gt.checked === a.gioiTinhNam, 3000, 100, 'giới tính'); }
    if (a.cccd) await fill(q('input[name="soGiayTo"]', cm), a.cccd, { label: 'Số giấy tờ' });
    const mdd = q('input[name="maSoDinhDanh"]', cm);
    if (mdd && /^\d{12}$/.test(a.cccd || '') && norm(mdd.value) !== a.cccd) { setVal(mdd, a.cccd); log.push('Mã số định danh = ' + a.cccd); }
    if (a.diaChiChiTiet) {
      // Việt Yên: tổ dân phố chọn thử (không được thì bỏ qua), Địa chỉ chi tiết = địa chỉ trong dữ liệu
      const tdp = q('select[name="toDanPhoId"]', cm);
      if (a.thon && tdp) { try { await sel2Search(tdp, a.thon, log); } catch (e) { log.push(`Tổ dân phố "${a.thon}": ${e.message} – bỏ qua, chỉ ghi Địa chỉ chi tiết`); } }
      await sleep(400);
      const dct = must(q('input[name="diaChiChiTiet"]', cm), 'ô Địa chỉ chi tiết');
      setVal(dct, a.diaChiChiTiet); await sleep(200);
      if (norm(dct.value) !== norm(a.diaChiChiTiet)) throw new Error(`Không ghi được Địa chỉ chi tiết của ${who}`);
    } else if (a.thon && q('select[name="toDanPhoId"]', cm)) await sel2Search(q('select[name="toDanPhoId"]', cm), a.thon, log);
    if (norm(q('input[name="hoTen"]', cm).value) !== norm(a.hoTen)) throw new Error(`Họ tên ${who} không khớp`);
    { const sg = norm(q('input[name="soGiayTo"]', cm).value);
      if (a.cccd && sg !== a.cccd) throw new Error(`Số giấy tờ ${who} không khớp`);
      if (!a.cccd && sg) log.push(`${who}: Excel không có số giấy tờ, trang tự điền sẵn "${sg}" – giữ nguyên`); }
    if (gt.checked !== a.gioiTinhNam) throw new Error(`Giới tính ${who} không khớp`);
    log.push(`Đã điền ${who}: ${a.hoTen} · ${a.onlyNamSinh ? 'năm sinh ' + a.namSinh : (a.ngaySinh || a.namSinh)} · ${a.gioiTinhNam ? 'Nam' : 'Nữ'} · ${idOf(a)}${a.diaChiChiTiet ? ' · ' + a.diaChiChiTiet : ''}`);
  }
  // Bấm Lưu cửa sổ Cá nhân; "Giấy tờ tùy thân đã tồn tại…" → ĐỒNG Ý (quy tắc Q3); thông báo khác → dừng
  async function saveCaNhan(cm, notices, log) {
    click(must(q('[id^="btnSaveCaNhan-"]', cm), 'nút Lưu cá nhân'));
    const r = await waitFor(() => { const j = openJc(); if (j) return { j }; if (!vis(cm)) return { closed: true }; return null; }, 25000, 200, 'lưu cá nhân');
    if (r.j) {
      const info = jcInfo(r.j); notices.push(info);
      if (/đã tồn tại/i.test(info.text)) { log.push('CCCD đã tồn tại → ĐỒNG Ý'); await jcClick(r.j, 'ok'); }
      else throw new Error(`Lưu cá nhân: ${info.title} – ${info.text}`);
      await waitFor(() => !vis(cm), 20000, 200, 'đóng popup cá nhân');
    }
  }

  // Bấm nút mở hộp chọn file (vd. "Tải lên") nhưng không để hộp chọn file của máy hiện ra:
  // trong lúc bấm, mọi input[type=file] bị gọi click()/showPicker() nhận luôn "file" rồi phát sự kiện change.
  async function pickFileVia(trigger, file, fallbackInput) {
    const P = HTMLInputElement.prototype; const oc = P.click, osp = P.showPicker;
    let used = null;
    const fake = function () {
      if (this.type !== 'file') return oc.apply(this, arguments);
      const dt = new DataTransfer(); dt.items.add(file); this.files = dt.files; used = this;
      setTimeout(() => { this.dispatchEvent(new Event('input', { bubbles: true })); this.dispatchEvent(new Event('change', { bubbles: true })); }, 0);
    };
    P.click = fake; if (osp) P.showPicker = fake;
    try {
      if (trigger) { click(trigger); try { await waitFor(() => used, 4000, 100, 'ô chọn file'); } catch (e) { /* dùng dự phòng */ } }
    } finally { P.click = oc; if (osp) P.showPicker = osp; }
    if (!used) {
      const fi = must(typeof fallbackInput === 'function' ? fallbackInput() : fallbackInput, 'ô chọn file (input type=file)');
      const dt = new DataTransfer(); dt.items.add(file); fi.files = dt.files;
      fi.dispatchEvent(new Event('change', { bubbles: true }));
      used = fi;
      return 'input';
    }
    return 'button';
  }
  const b64File = (d) => { const bin = atob(d.b64); const bytes = new Uint8Array(bin.length); for (let i = 0; i < bin.length; i++) bytes[i] = bin.charCodeAt(i); return new File([bytes], d.fileName, { type: d.mime || 'application/pdf' }); };

  // lựa chọn khớp "want": value bằng want, hoặc chữ hiển thị bằng / bắt đầu bằng want (không phân biệt hoa thường)
  function findOpt(el, want) {
    const w = norm(want).toLowerCase(); if (!w) return null;
    const os = [...el.options];
    return os.find((o) => String(o.value) === String(want)) ||
      os.find((o) => norm(o.textContent).toLowerCase() === w) ||
      os.find((o) => o.value && o.value !== '0' && norm(o.textContent).toLowerCase().startsWith(w)) || null;
  }
  // ô chọn đang ở đúng lựa chọn "want" chưa
  const isOpt = (el, want) => { const o = el && findOpt(el, want); return !!o && String(el.value) === String(o.value); };

  async function sel2Search(el, text, log) {
    must(el, 'dropdown tìm kiếm');
    const term = low(text);
    const $ = J();
    // chỉ bấm “+ Thêm tổ dân phố” khi nút ghi đúng tên đang tìm (vd. Thêm tổ dân phố "Ba Gò")
    const esc = String(text).normalize('NFC').trim().replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
    const addRe = new RegExp('^\\+?\\s*Thêm\\s+tổ\\s+dân\\s+phố\\s*["“”\']?\\s*' + esc + '\\s*["“”\']?$', 'i');
    // (3.1.11) chọn gợi ý KHỚP NHẤT, không lấy gợi ý đầu tiên có chứa chữ (ảnh 27/11: gõ “Ngạc” → gợi ý đầu “Ngạc Làng”,
    // đúng phải là “Thôn Ngạc” ở dưới). Bỏ chữ “Thôn / Tổ dân phố / Xóm…” ở đầu rồi so:
    // 4 = trùng hẳn (“Thôn Ngạc” = “Ngạc”) · 2 = bắt đầu bằng tên + chữ khác (“Ngạc Làng”) · 1 = chỉ chứa tên
    const core = (x) => low(x).replace(/^(thôn|tổ dân phố|tdp|tổ|xóm|khu phố|khu|làng|ấp|bản)\s+/, '').trim();
    const T = core(text);
    const score = (x) => { const c = core(x); return !T ? 0 : c === T ? 4 : c.startsWith(T + ' ') ? 2 : c.includes(T) ? 1 : 0; };
    const liOk = (li) => { const d = $(li).data('data'); return d && d.id !== '' && d.id != null && String(d.id) !== '0' ? d : null; };
    const t0 = Date.now();
    const pick = (li) => {
      const d = liOk(li); if (!d) return false;
      const best = Math.max(0, ...s2Items().map((x) => { const e = liOk(x); return e ? score(e.text) : 0; }));
      if (!best || score(d.text) !== best) return false;
      if (best >= 4) return true;
      // chỉ có gợi ý gần đúng: chờ thêm cho danh sách lọc xong; có nút “+ Thêm tổ dân phố "<đúng tên>"” thì để bấm nút đó
      if (Date.now() - t0 < 3000 || s2AddBtn(addRe)) return false;
      return true;
    };
    let data = null;
    try { data = await sel2UI(el, pick, text, { addRe, addAfter: 3200 }); } catch (e) { /* dự phòng */ }
    if (data && data.added) {
      if (log) log.push(`Tổ dân phố "${text}" chưa có trong danh sách → bấm “${data.text}”`);
      const rendered = () => { const c = el.nextElementSibling; const r = c && c.querySelector && c.querySelector('.select2-selection__rendered'); return low(r ? r.textContent : ''); };
      const okAdd = () => (el.value && el.value !== '0') || low(el.selectedOptions[0] ? el.selectedOptions[0].text : '').includes(term) || rendered().includes(term);
      // VBDLIS hỏi lại (ảnh 27/11): “Xác nhận – Bạn có thật sự muốn thêm tổ dân phố <b>Ba Gò</b> vào đơn vị hành chính đang chọn hay không?”
      // [Đồng ý] [Không] → chỉ bấm Đồng ý khi hộp đúng câu hỏi thêm tổ dân phố VÀ có đúng tên đang thêm
      const jcAdd = () => { const j = openJc(); if (!j) return null; const i = jcInfo(j); return /thêm tổ dân phố/i.test(i.text) && low(i.text).includes(term) ? j : null; };
      const r1 = await waitFor(() => (okAdd() ? 'ok' : jcAdd()), 6000, 150, 'hỏi xác nhận thêm tổ dân phố').catch(() => null);
      if (r1 && r1 !== 'ok') {
        const i = jcInfo(r1);
        await jcClick(r1, 'ok');
        if (log) log.push(`Hộp “${i.title}”: ${i.text.slice(0, 120)} → bấm “Đồng ý”`);
      } else if (!r1 && openJc()) {
        const i = jcInfo(openJc());
        throw new Error(`Đã bấm “${data.text}” nhưng hiện hộp thoại lạ “${i.title}: ${i.text.slice(0, 150)}” – xem và bấm tay rồi chạy tiếp`);
      }
      try { await waitFor(okAdd, 10000, 200, 'thêm tổ dân phố ' + text); }
      catch (e) { throw new Error(`Đã bấm “${data.text}” nhưng ô Tổ dân phố chưa nhận "${text}" sau 10 giây – xem trang, chọn tay rồi chạy tiếp`); }
      if (qa('.select2-container--open .select2-results').length) J()(el).select2('close');
      if (log) log.push(`Tổ dân phố: "${text}" → ${el.value || '(mới thêm)'} (${norm(el.selectedOptions[0] ? el.selectedOptions[0].text : '') || rendered()})`);
      return data;
    }
    if (!el.value || el.value === '0') {
      const cand = [...el.options].filter((o) => o.value && o.value !== '0' && score(o.text) > 0).sort((a, b) => score(b.text) - score(a.text));
      const opt = cand[0];
      if (!opt) throw new Error(`Không tìm thấy tổ dân phố/thôn "${text}"`);
      $(el).val(opt.value).trigger('change');
      $(el).trigger({ type: 'select2:select', params: { data: { id: opt.value, text: opt.text, element: opt } } });
      data = { id: opt.value, text: opt.text };
    }
    await waitFor(() => el.value && el.value !== '0', 6000, 100, 'chọn thôn ' + text);
    const chon = norm(el.selectedOptions[0] && el.selectedOptions[0].text);
    if (log) log.push(`Tổ dân phố: "${text}" → ${el.value} (${chon})` + (score(chon) < 4 ? ` ⚠ không có thôn trùng hẳn tên "${text}" – đã chọn gợi ý gần nhất, kiểm tra lại` : ''));
    return data;
  }

  function resolveMdsd(sel, text) {
    const t = norm(text);
    const opts = [...sel.options].filter((o) => o.value && o.value !== '0');
    const byVal = opts.find((o) => o.value.toUpperCase() === t.toUpperCase());
    if (byVal) return byVal.value;
    const m = t.match(/^([A-ZĐ]{3})\b/i);
    if (m) { const o = opts.find((x) => x.value.toUpperCase() === m[1].toUpperCase()); if (o) return o.value; }
    const lt = low(t);
    const nameOf = (o) => { const mm = norm(o.text).match(/\((.*)\)\s*$/); return low(mm ? mm[1] : o.text); };
    let hit = opts.filter((o) => nameOf(o) === lt);
    if (hit.length === 1) return hit[0].value;
    hit = opts.filter((o) => nameOf(o).includes(lt) || lt.includes(nameOf(o)));
    if (hit.length === 1) return hit[0].value;
    return null;
  }

  // ---------- cây jsTree trong popup Nhập đơn đăng ký ----------
  function panelTree(btnSel) {
    const b = q(btnSel); if (!b) return null;
    let c = b.parentElement;
    for (let i = 0; i < 8 && c; i++, c = c.parentElement) { const t = q('.jstree', c); if (t) return t; }
    return null;
  }
  function taiSanNodes() {
    const t = panelTree('#btnThemTaiSan'); if (!t) return [];
    let lis = qa('li.jstree-node[aria-level="1"]', t);
    if (!lis.length) lis = qa(':scope > ul > li', t);
    return lis.map((li) => norm((li.querySelector(':scope > a') || li).textContent))
      .filter((x) => !/Không có dữ liệu/i.test(x));
  }
  // Số biên nhận khớp chính xác (không để .160.21 khớp nhầm .160.212)
  const hasSoBN = (text, soBN) => new RegExp(String(soBN).replace(/[.*+?^${}()|[\]\\]/g, '\\$&') + '(?![\\d.])').test(text);
  // CCCD xuất hiện đúng dãy số (không dính chữ số khác) trong text; đếm số lần (phát hiện thêm trùng)
  const cccdCount = (text, cccd) => (String(text || '').match(new RegExp(`(^|\\D)${cccd}(?=\\D|$)`, 'g')) || []).length;
  const hasCccd = (text, cccd) => cccdCount(text, cccd) > 0;
  // Chủ không có CCCD (Bắc Lũng cho để trống): nhận theo họ tên, không dính chữ cái trước/sau
  const nameCount = (text, name) => {
    const n = norm(name).normalize('NFC');
    if (!n) return 0;
    const esc = n.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
    // sau tên không được là chữ, kể cả sau dấu cách: "Trần Thị Thu" không khớp trong "Trần Thị Thu Hà"
    const re = new RegExp('(^|[^\\p{L}])' + esc + '(?!\\s*\\p{L})', 'giu');
    return (norm(text).normalize('NFC').match(re) || []).length;
  };
  const personCount = (text, p) => (p.cccd ? cccdCount(text, p.cccd) : nameCount(text, p.hoTen));
  const hasPerson = (text, p) => personCount(text, p) > 0;
  const idOf = (p) => (p.cccd ? `CCCD ${p.cccd}` : 'không CCCD');
  const parcelKey = (thua, to) => `${norm(thua)} (${norm(to)})`;
  const nodeHas = (n, thua, to) => n.includes(' ' + parcelKey(thua, to) + ' ') || n.includes('_ ' + parcelKey(thua, to)) || n.includes(parcelKey(thua, to) + ' -');
  function parseNode(n) {
    const m = n.match(/(\S+)\s+\((\S+)\)\s*-\s*Diện tích:\s*([\d.,]+)/);
    return m ? { thua: m[1], to: m[2], dienTich: m[3].replace(/[.,]+$/, '') } : null;
  }
  // Diện tích trên cây có thể là 1445.3 / 1445,3 / 1.445,3 / 1,445.3 → thử mọi cách đọc
  function numCands(s) {
    s = String(s || '').trim();
    const out = new Set();
    [s.replace(/,/g, ''), s.replace(/\./g, '').replace(',', '.'), s.replace(',', '.')]
      .forEach((x) => { const v = parseFloat(x); if (!isNaN(v)) out.add(v); });
    return [...out];
  }
  const sameArea = (shown, excel) => numCands(shown).some((v) => Math.abs(v - parseFloat(excel)) < 1e-6);

  // Dữ liệu 1 dòng DataTables → {khóa: chữ} phẳng (để app ghép họ tên / số thửa) – chỉ đọc
  const flatData = (d) => {
    const out = {};
    const put = (k, v) => { if (v == null || typeof v === 'object' || typeof v === 'function') return; const s = norm(v); if (s) out[k] = s.slice(0, 300); };
    Object.keys(d || {}).forEach((k) => {
      const v = d[k];
      if (v && typeof v === 'object' && !Array.isArray(v)) Object.keys(v).forEach((k2) => put(k + '.' + k2, v[k2]));
      else if (Array.isArray(v)) v.slice(0, 20).forEach((x, i) => { if (x && typeof x === 'object') Object.keys(x).forEach((k2) => put(`${k}[${i}].${k2}`, x[k2])); else put(`${k}[${i}]`, x); });
      else put(k, v);
    });
    return out;
  };

  // ---------- Quy trình xử lý ----------
  const QT = '#modalQuyTrinhXuLy';
  async function ensureTicks(codes, log) {
    const m = await waitFor(() => { const x = q(QT); return vis(x) ? x : null; }, 15000, 200, 'popup Quy trình xử lý');
    await sleep(DELAY);
    for (const code of codes) {
      const cb = await waitFor(() => q(`input[type="checkbox"][data-actioncode="${code}"]`, m), 15000, 200, 'ô Đã xử lý ' + code);
      if (!cb.checked) { click(cb); await waitFor(() => cb.checked, 4000, 100, 'tick ' + code); log && log.push('Đã tick Đã xử lý: ' + code); }
    }
    return qa('tbody tr', m).map((r) => norm(r.cells[1] && r.cells[1].textContent) + (q('input[type=checkbox]', r) && q('input[type=checkbox]', r).checked ? ' [x]' : ' [ ]'));
  }

  // ---------- Lưu kho hồ sơ quét – luồng Việt Yên mới (v44: HT_lkOpen / HT_lkFile / HT_lkSave) ----------
  // Chép từ các hàm cục bộ của HT_luuKho (HT_luuKho giữ nguyên – không dùng từ v44, giữ lại).
  const lkWin = () => q('#mdlRemoteForm');
  const lkModalOf = (sel) => { const x = qa(sel).find(vis); const w = x && x.closest('.modal'); return w && w !== lkWin() && vis(w) ? w : null; };
  // cửa sổ «Hồ sơ quét» (mdlAddHoSoQuet-…): «Thêm tập tin», bảng «Danh sách tập tin» (#tbDanhSachFile), «Cập nhật»
  const lkHsqWin = () => topModal('mdlAddHoSoQuet-') || lkModalOf('#btnCapNhatHoSoQuet') || lkModalOf('#btnAddFileHoSoQuet') || lkModalOf('#tbDanhSachFile');
  // cửa sổ «Thông tin hồ sơ quét» (mdlChiTietHoSoQuet-…): Loại hồ sơ quét / Mô tả / Tên giấy tờ, «Lưu»
  const lkTtWin = () => topModal('mdlChiTietHoSoQuet-') || lkModalOf('#btnLuuHoSoQuet');
  // hồ sơ quét ĐÃ lưu của Lưu kho (mỗi lần «Cập nhật» thành công thêm 1 mục)
  const lkRecs = (m = lkWin()) => qa('#lstHoSoQuet .hosoquet-item', m);
  const lkEsc = (s) => String(s).replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
  // tên n có trong chữ t (t đã fold) thành một cụm riêng (không dính chữ / số liền trước, liền sau: «TBT 12_3» ≠ «TBT 12_34»)
  const lkWordIn = (t, n) => new RegExp('(^|[^a-z0-9_])' + lkEsc(fold(n)) + '($|[^a-z0-9_])').test(t);
  // «Dòng đã có tập tin tải lên» – MỘT hàm duy nhất cho cả 3 bước (theo scanRows().uploaded của tiện ích Việt Yên):
  // dòng chưa có tập tin chỉ hiện nút «Tải lên» (#btnUploadFile); tải lên xong trang ẩn «Tải lên» và hiện nút «Xem tập tin»
  // (#btnReviewFileHoSoQuet) / «Xóa tập tin» (#btnDeleteFile) của dòng. Chỉ tin các nút đó đang HIỆN: không đoán theo chữ
  // tên tập tin trong ô (chữ có thể hiện trước khi tải xong), không đòi «Tải lên» phải ẩn (trang có thể vẫn để nút đó).
  function lkUploaded(tr) {
    return qa('a, button, input[type="button"]', tr)
      .some((b) => vis(b) && (/^btn(ReviewFile|DeleteFile)/i.test(b.id || '') || /^(xem|xoa) tap tin$/.test(btnTxt(b))));
  }
  // bảng «Danh sách tập tin» của cửa sổ Hồ sơ quét → [{tr, input, id, ten, loai, uploaded}] (null: cửa sổ chưa mở).
  // Nhận dòng theo cột «Tên giấy tờ» (Bắc Lũng có nhiều dòng cùng loại Thông báo); bảng không có cột đó thì theo «Mô tả»
  // (app ghi Mô tả = Tên giấy tờ). loai = chữ cột «Loại hồ sơ quét» (null: bảng không có cột này).
  function lkRows() {
    const w = lkHsqWin();
    if (!w) return null;
    const t = qa('#tbDanhSachFile', w).find(vis);
    const root = t ? (t.closest('.dataTables_wrapper') || t) : w;
    const g = gridOf(root, /^ten giay to\b/) || gridOf(root, /^mo ta\b/) || gridOf(root, /^loai (ho so quet|giay to)\b/);
    const iTen = g ? g.col(/^ten giay to\b/) : -1;
    const iName = iTen >= 0 ? iTen : (g ? g.col(/^mo ta\b/) : -1);
    const iLoai = g ? g.col(/^loai (ho so quet|giay to)\b/) : -1;
    const trs = g ? g.rows : qa('tbody tr', root).filter((r) => vis(r) && q('input[type="file"]', r));
    if (trs.length && iName < 0) throw new Error('Bảng «Danh sách tập tin» không có cột «Tên giấy tờ» / «Mô tả» – app không biết dòng nào là giấy tờ nào');
    return trs.map((tr) => {
      const cs = [...tr.cells];
      const input = q('input[type="file"]', tr);
      const lc = iLoai >= 0 ? cs[iLoai] : null;
      const sl = lc && q('select', lc);
      return {
        tr, input,
        id: (input && input.getAttribute('data-id')) || tr.getAttribute('data-id') || '',
        ten: cellVal(cs[iName]),
        loai: !lc ? null : sl ? norm((sl.options[sl.selectedIndex] || {}).text || '') : cellVal(lc),
        uploaded: lkUploaded(tr),
      };
    });
  }
  const lkBrief = (r) => ({ ten: r.ten, loai: r.loai, uploaded: r.uploaded });

  // ---------- captcha «Tôi không phải là người máy»: chỉ PHÁT HIỆN (không giải) – TƯƠNG ĐƯƠNG cdp.CAPTCHA_DETECT_JS ----------
  const CAP_RE = /captcha|recaptcha|hcaptcha|geetest|turnstile|g-recaptcha/i;
  // hộp / chữ hỏi xác thực người dùng (so không dấu) – như captchaText của tiện ích
  const CAP_TXT = /xac (thuc|nhan) nguoi dung|khong phai (la )?nguoi may|not a robot|captcha/;
  // ô mã trả lời của reCAPTCHA / hCaptcha / Turnstile: có mã (> 20 ký tự) = người dùng đã giải xong
  const CAP_DONE = 'textarea[name="g-recaptcha-response"], textarea.g-recaptcha-response, textarea[name="h-captcha-response"], input[name="cf-turnstile-response"]';
  function capVis() {
    const shown = (e) => {
      if (!e || !e.isConnected || e.closest('#vbdlis-auto-hud')) return false;
      const r = e.getBoundingClientRect(); if (!(r.width > 0 && r.height > 0)) return false;
      const s = getComputedStyle(e); return s.visibility !== 'hidden' && s.display !== 'none';
    };
    // giải xong thì khung reCAPTCHA / hCaptcha / Turnstile vẫn hiện (dấu tích xanh) → không tính khung đó nữa
    const solved = qa(CAP_DONE).some((x) => String(x.value || '').length > 20);
    const done = (e) => solved && !!e.closest('[data-sitekey], .g-recaptcha, .h-captcha, .cf-turnstile');
    if (qa('[id*="captcha" i], [class*="captcha" i], [data-sitekey], img[src*="captcha" i]').some((e) => shown(e) && !done(e))) return true;
    if (qa('iframe').some((f) => CAP_RE.test([f.src, f.title, f.name, f.id, String(f.className || '')].join(' ')) && shown(f) && !done(f))) return true;
    // cộng thêm: chữ «Tôi không phải là người máy» / «not a robot» đang hiện
    const tw = document.createTreeWalker(document.body || document.documentElement, NodeFilter.SHOW_TEXT);
    for (let n = tw.nextNode(); n; n = tw.nextNode()) {
      const v = n.nodeValue;
      if (!v || v.length > 300 || !/[yY]|robot/.test(v)) continue;
      const p = n.parentElement;
      if (p && !p.closest('script, style, template, noscript') && /khong phai (la )?nguoi may|not a robot/.test(fold(v)) && shown(p) && !done(p)) return true;
    }
    return false;
  }

  // hộp jconfirm bật ra khi đang làm Lưu kho mới → lỗi: hộp hỏi xác thực người dùng → «CAPTCHA: …», hộp khác → lỗi thường
  const lkDlgErr = (i, what) => (CAP_TXT.test(fold(i.title + ' ' + i.text))
    ? new Error(`CAPTCHA: ${what}, trang hỏi "${i.title} – ${i.text}" – bạn xác nhận / giải rồi bấm Tiếp tục`)
    : new Error(`${what}, trang báo "${i.title} – ${i.text}"${errHint(i)} – xem trên trang rồi chạy lại`));
  // trước khi bấm nút: đang có hộp mở sẵn → không bấm
  const lkNoDlg = (what) => {
    const j = openJc(); if (!j) return;
    const i = jcInfo(j);
    if (CAP_TXT.test(fold(i.title + ' ' + i.text))) throw new Error(`CAPTCHA: trang đang hỏi "${i.title} – ${i.text}" – bạn xác nhận / giải rồi bấm Tiếp tục`);
    throw new Error(`Trang đang hiện hộp "${i.title} – ${i.text}" – app không bấm ${what}; trả lời / đóng hộp đó rồi chạy lại`);
  };
  // hộp có 1 nút (OK / Đồng ý) báo lỗi → bấm cho hộp đóng (trang chưa lưu gì), rồi báo lỗi
  async function lkAck(j) {
    const one = jcSole(j);
    if (one) { click(one); await waitFor(() => !openJc(), 8000, 100, 'đóng hộp thông báo').catch(() => null); }
  }
  // lỗi TRƯỚC khi bấm «Cập nhật»: đóng cửa sổ con (Thông tin hồ sơ quét, Hồ sơ quét – không lưu) nếu đóng được;
  // trả ghi chú phần chưa đóng được (đang có hộp mở / bấm Đóng bị hỏi lại) để người dùng đóng tay
  async function lkCloseKids(log) {
    const left = [];
    for (const [fn, what] of [[lkTtWin, 'cửa sổ Thông tin hồ sơ quét'], [lkHsqWin, 'cửa sổ Hồ sơ quét']]) {
      const w = fn();
      if (!w) continue;
      if (openJc()) { left.push(what); continue; }
      try { await closeWin(w, what); log && log.push(`Đã đóng ${what} (chưa lưu gì)`); } catch (e) { left.push(what); }
    }
    return left.length ? ` (app chưa đóng được ${left.join(', ')} – bạn đóng tay)` : '';
  }
  // lỗi trước «Cập nhật» → «CHUA_LUU: …» (Python: an toàn, không khoá TB) sau khi đóng cửa sổ con;
  // «CAPTCHA: …» giữ nguyên, KHÔNG đóng gì (người dùng giải trên cửa sổ đang mở rồi app làm tiếp)
  async function lkFail(e, log) {
    const msg = String((e && e.message) || e);
    if (/^CAPTCHA:/.test(msg)) return e instanceof Error ? e : new Error(msg);
    const why = msg.replace(/^CHUA_LUU:\s*/, '');
    let note = '';
    try { note = await lkCloseKids(log); } catch (x) { note = ''; }
    return new Error('CHUA_LUU: ' + why + note);
  }
  // run(): hộp đang mở sẵn trước 3 bước Lưu kho mới – hộp hỏi xác thực người dùng → «CAPTCHA: …»; HT_lkOpen / HT_lkFile
  // → «CHUA_LUU: …» (chưa lưu gì; hộp đang mở nên không đóng cửa sổ nào – chạy lại sẽ làm tiếp trên cửa sổ đang mở);
  // HT_lkSave giữ lỗi thường (lần gọi trước có thể đã bấm «Cập nhật»)
  function lkPreDlg(step, i, e) {
    if (!/^HT_lk(Open|File|Save)$/.test(step)) return e;
    if (CAP_TXT.test(fold(i.title + ' ' + i.text))) return new Error(`CAPTCHA: trang đang hỏi "${i.title} – ${i.text}" – bạn xác nhận / giải rồi bấm Tiếp tục`);
    return step === 'HT_lkSave' ? e : new Error('CHUA_LUU: ' + e.message);
  }
  // chờ cửa sổ Lưu kho tải xong danh sách hồ sơ quét: 3 lần đọc liền (cách 0,5 giây) giống nhau
  // (danh sách của đơn / hồ sơ trước có thể còn hiện một lúc sau khi chọn đơn)
  async function lkSettled(m, ms = 30000) {
    const t0 = Date.now(); let prev = ''; let same = 0;
    for (;;) {
      const list = q('#lstHoSoQuet', m); const tree = q('#treeThongTinDangKy', m);
      const ready = !!list && !!q('.empty, .hosoquet-item', list) && !(tree && q('.jstree-loading', tree)) && !busy(m);
      const sg = ready ? lkRecs(m).length + '#' + norm(list.textContent).length : '';
      same = sg && sg === prev ? same + 1 : 0;
      if (same >= 2) return;
      prev = sg;
      if (Date.now() - t0 > ms) throw new Error('Hết thời gian chờ: cửa sổ Lưu kho hồ sơ quét chưa tải xong danh sách hồ sơ quét – chờ trang tải xong rồi chạy lại');
      await sleep(500);
    }
  }
  // trang đang ở đâu (chỉ đọc) – để app ghi nhật ký sau khi giải captcha rồi làm tiếp đúng bước
  function pageWhere() {
    const out = {}; const say = [];
    const j = openJc();
    if (j) { const i = jcInfo(j); out.dlg = { title: i.title, text: i.text.slice(0, 160), cap: i.cap }; say.push(`hộp «${i.title ? i.title + ': ' : ''}${i.text.slice(0, 80)}»`); }
    if (lkTtWin()) { out.ttWin = true; say.push('cửa sổ Thông tin hồ sơ quét'); }
    if (lkHsqWin()) {
      let rs = []; try { rs = lkRows() || []; } catch (e) { rs = []; }
      out.hsqWin = { rows: rs.length, uploaded: rs.filter((r) => r.uploaded).length };
      say.push(`cửa sổ Hồ sơ quét (${rs.length} dòng, ${out.hsqWin.uploaded} đã tải tập tin)`);
    }
    const m = lkWin();
    if (m && vis(m)) { out.lkWin = { recs: lkRecs(m).length }; say.push(`cửa sổ Lưu kho (${out.lkWin.recs} hồ sơ quét đã lưu)`); }
    if (vis(q(QT))) { out.qt = true; say.push('Quy trình xử lý'); }
    out.path = location.pathname;
    out.text = say.length ? say.join(' › ') : `trang ${location.pathname}`;
    return out;
  }
  // «Thêm tập tin» → cửa sổ Thông tin hồ sơ quét: Loại hồ sơ quét / Mô tả / Tên giấy tờ → «Lưu» → chờ dòng «ten» hiện trong bảng
  async function lkAddRow(a, ten, log) {
    const h = must(lkHsqWin(), 'cửa sổ Hồ sơ quét');
    const loai = norm(a.loai);
    if (!loai) throw new Error(`Chưa có tên loại hồ sơ quét cho «${ten}» – điền trong Cài đặt rồi chạy lại`);
    const add = qa('#btnAddFileHoSoQuet', h).find(vis) || btnOne(h, /^them tap tin$/);
    lkNoDlg('«Thêm tập tin»');
    click(must(add, 'nút «Thêm tập tin» của cửa sổ Hồ sơ quét'));
    const r = await waitFor(() => {
      const al = takeAlert(); if (al) return { al };
      const j = openJc(); if (j) return { j };
      const w = lkTtWin(); return w ? { w } : null;
    }, 15000, 200, 'cửa sổ Thông tin hồ sơ quét sau khi bấm «Thêm tập tin»');
    if (r.al) throw new Error(`Bấm «Thêm tập tin», trang báo: ${r.al}`);
    if (r.j) { const i = jcInfo(r.j); const err = lkDlgErr(i, 'Bấm «Thêm tập tin»'); if (!/^CAPTCHA:/.test(err.message) && isErrorNotice(i)) await lkAck(r.j); throw err; }
    const w = r.w;
    await waitIdle(w, 'tải cửa sổ Thông tin hồ sơ quét');
    const sl = await waitFor(() => qa('select[name="loaiHoSoQuet"]', w).find((x) => vis(x) || (x.nextElementSibling && vis(x.nextElementSibling))),
      10000, 200, 'ô Loại hồ sơ quét của cửa sổ Thông tin hồ sơ quét');
    if (!findOpt(sl, loai)) await waitFor(() => findOpt(sl, loai), 8000, 200, '').catch(() => null);
    if (!findOpt(sl, loai)) {
      const have = [...sl.options].filter((o) => o.value && o.value !== '0').map((o) => norm(o.textContent)).filter(Boolean);
      throw new Error(`Trang không có loại hồ sơ quét "${loai}" (đang có: ${have.slice(0, 8).join('; ') || 'trống'}) – sửa tên loại trong Cài đặt cho khớp rồi chạy lại`);
    }
    if (!isOpt(sl, loai)) await sel2(sl, loai);
    await sleep(300);
    const moTa = norm(a.moTa) || ten;
    const iMoTa = must(qa('input[name="moTa"], textarea[name="moTa"]', w).find(vis) || q('[name="moTa"]', w), 'ô Mô tả của cửa sổ Thông tin hồ sơ quét');
    const iTen = must(qa('input[name="tenGiayTo"], textarea[name="tenGiayTo"]', w).find(vis) || q('[name="tenGiayTo"]', w), 'ô Tên giấy tờ của cửa sổ Thông tin hồ sơ quét');
    setVal(iMoTa, moTa);
    setVal(iTen, ten);
    await sleep(250);
    if (!isOpt(sl, loai) || norm(iMoTa.value) !== moTa || norm(iTen.value) !== ten) {
      throw new Error(`Không ghi được Loại «${loai}» / Mô tả / Tên giấy tờ «${ten}» vào cửa sổ Thông tin hồ sơ quét`);
    }
    const save = qa('#btnLuuHoSoQuet', w).find(vis) || btnOne(w, /^luu$/);
    lkNoDlg('«Lưu» (Thông tin hồ sơ quét)');
    const seen = new Set(toastEls());
    click(must(save, 'nút «Lưu» của cửa sổ Thông tin hồ sơ quét'));
    const what = `Lưu Thông tin hồ sơ quét «${ten}»`;
    const t0 = Date.now();
    for (;;) {
      await sleep(250);
      const al = takeAlert(); if (al) throw new Error(`${what}, trang báo: ${al}`);
      for (const x of newToasts(seen)) if (toastBad(x)) throw new Error(`${what}, trang báo "${x.text}"`);
      const j = openJc();
      if (j) {
        const i = jcInfo(j); const f = fold(i.title + ' ' + i.text);
        if (CAP_TXT.test(f)) throw lkDlgErr(i, what);
        const one = jcSole(j);
        if (one && /thanh cong/.test(f) && !ERR_W.test(f)) { click(one); await waitFor(() => !openJc(), 8000, 100, 'đóng hộp thành công').catch(() => null); continue; }
        if (isErrorNotice(i) || ERR_W.test(f)) await lkAck(j);
        throw lkDlgErr(i, what);
      }
      if (capVis()) throw new Error(`CAPTCHA: trang hiện ô «Tôi không phải là người máy» khi lưu «${ten}» – bạn giải rồi bấm Tiếp tục`);
      if (!lkTtWin() && (lkRows() || []).some((x) => sameName(x.ten, ten))) break;
      if (Date.now() - t0 > 20000) {
        const tw = lkTtWin();
        const errs = tw ? qa('label.error, .field-validation-error', tw).filter(vis).map((x) => norm(x.textContent)).filter(Boolean) : [];
        throw new Error(`Hết thời gian chờ: 20 giây chưa thấy dòng «${ten}» trong Danh sách tập tin sau khi Lưu`
          + (errs.length ? ' – ô báo: ' + errs.slice(0, 5).join('; ') : '') + ' – chạy lại TB này');
      }
    }
    log.push(`Thêm dòng «${ten}» (${loai})`);
  }
  // tải tập tin của dòng lên: nút «Tải lên» của dòng (dòng không có ô chọn file riêng thì nút chung của cửa sổ),
  // trang không mở hộp chọn file của máy (pickFileVia) → chờ dòng có tập tin (lkUploaded) tới 60 giây
  async function lkUpload(r, a, ten, log) {
    if (!a.b64) throw new Error(`Không có nội dung tập tin cho «${ten}» – app chưa đọc được file`);
    const h = must(lkHsqWin(), 'cửa sổ Hồ sơ quét');
    const rowNow = () => {
      const rs = lkRows() || [];
      const byId = r.id ? rs.find((x) => x.id === r.id) : null;
      if (byId) return byId;
      const same = rs.filter((x) => sameName(x.ten, ten));
      return same.length === 1 ? same[0] : null;
    };
    // nút «Tải lên»: của dòng; dòng không có ô chọn file riêng thì nút chung của cửa sổ (không lấy nút của dòng khác)
    const upOf = (root, inRow) => qa('a, button, input[type="button"]', root)
      .find((b) => vis(b) && (inRow || !b.closest('tr')) && (/^btnUploadFile$/i.test(b.id || '') || /^tai len$/.test(btnTxt(b))));
    const trig = upOf(r.tr, true) || (r.input ? null : upOf(h, false)) || null;
    lkNoDlg(`«Tải lên» (${ten})`);
    const seen = new Set(toastEls());
    const how = await pickFileVia(trig, b64File(a), () => {
      const x = rowNow();
      return (x && x.input) || (r.id ? qa('input[type="file"]', h).find((i) => i.getAttribute('data-id') === r.id) : null) || r.input;
    });
    const what = `Tải lên «${ten}»`;
    const t0 = Date.now();
    for (;;) {
      await sleep(300);
      const al = takeAlert(); if (al) throw new Error(`${what}, trang báo: ${al}`);
      for (const x of newToasts(seen)) if (toastBad(x)) throw new Error(`${what}, trang báo "${x.text}"`);
      const j = openJc();
      if (j) {
        const i = jcInfo(j); const f = fold(i.title + ' ' + i.text);
        if (CAP_TXT.test(f)) throw lkDlgErr(i, what);
        if (KY_SO.test(f)) { await lkAck(j); throw new Error(`Trang báo tập tin «${ten}» chưa được ký số – ký số tập tin rồi chạy lại`); }
        const one = jcSole(j);
        if (one && /thanh cong/.test(f) && !ERR_W.test(f)) { click(one); await waitFor(() => !openJc(), 8000, 100, 'đóng hộp thành công').catch(() => null); continue; }
        if (isErrorNotice(i) || ERR_W.test(f)) await lkAck(j);
        throw lkDlgErr(i, what);
      }
      if (capVis()) throw new Error(`CAPTCHA: trang hiện ô «Tôi không phải là người máy» khi tải «${ten}» lên – bạn giải rồi bấm Tiếp tục`);
      const x = rowNow();
      if (x && x.uploaded) break;
      if (!lkHsqWin()) throw new Error(`Cửa sổ Hồ sơ quét đã đóng khi đang tải «${ten}» lên – chạy lại TB này`);
      if (Date.now() - t0 > 60000) throw new Error(`Hết thời gian chờ: 60 giây chưa thấy «${ten}» tải lên xong – xem dòng đó trên trang rồi chạy lại`);
    }
    log.push(`Tải lên «${ten}»: ${a.fileName || 'tập tin'}${how === 'input' ? ' (gán thẳng vào ô chọn file của dòng)' : ''}`);
  }

  // =====================================================================
  const STEPS = {
    // ---------- Giai đoạn A: Tiếp nhận ----------
    async A_fill(a, log) {
      await waitFor(() => q('select[name="xaId"]') && q('select[name="quytrinh"]') && q('#hoTenNguoiNopHoSo'), 25000, 200, 'form Tiếp nhận hồ sơ');
      await sleep(500);
      const xa = q('select[name="xaId"]');
      if (!isOpt(xa, a.xaId)) { await sel2(xa, a.xaId); log.push('Chọn phường/xã ' + a.xaId); await sleep(800); }
      const hasRow = () => qa('#tblDanhSachQuyTrinh tbody tr').some((r) => r.cells.length > 2 && !/Vui lòng/i.test(r.textContent));
      if (!hasRow()) {
        await sel2(q('select[name="quytrinh"]'), a.quyTrinh, { verify: hasRow });
        log.push('Chọn quy trình ' + a.quyTrinh);
      }
      const n = qa('#tblDanhSachQuyTrinh tbody tr').filter((r) => r.cells.length > 2).length;
      if (n !== 1) throw new Error('Bảng quy trình có ' + n + ' dòng (mong đợi 1)');
      const start = q('#tblDanhSachQuyTrinh input.chkIsStartFirst');
      if (start && !start.checked) click(start);
      await fill(q('input[name="soBienNhan"]'), a.soBN, { label: 'Số biên nhận' });
      setVal(q('#hoTenNguoiNopHoSo'), a.hoTen);
      if (a.giayChungMinh) { const g = q('input[name="giayChungMinh"]'); if (g) await fill(g, a.giayChungMinh, { label: 'Số giấy tờ người nộp' }); }
      if (a.diaChiNguoiNop) { const d = q('input[name="diachi"]'); if (d) setVal(d, a.diaChiNguoiNop); }
      await sleep(300);
      // trang kiểm tra số biên nhận ngay khi rời ô (ảnh 24/11: "Số biên nhận … đã được sử dụng cho hồ sơ khác") → chờ tối đa 3 giây
      { const t0 = Date.now(); while (Date.now() - t0 < 3000) { await throwIfDupDialog(); await sleep(250); } }
      if (q('input[name="soBienNhan"]').value !== a.soBN) throw new Error('Không ghi được Số biên nhận');
      if (norm(q('#hoTenNguoiNopHoSo').value) !== norm(a.hoTen)) throw new Error('Không ghi được Họ tên người nộp');
      return { henTra: (q('input[name="ngayhenTra"]') || {}).value };
    },

    // Việt Yên: Thông tin tài sản → "+ Thêm thửa đất" → popup Thêm thửa đất (Số thứ tự thửa, Số hiệu tờ bản đồ, Diện tích) → Lưu
    async A_addThua(a, log) {
      // DOM thật (đọc 24/11, Việt Yên): nút a#btnOpenFormAddThuaDat → #modalAddThuaDat > form#frmAddThuaDat
      //   input[name=soThua], [name=soTo], [name=dienTich] (inputmask .area), [name=diaChi] (sẵn) → button#btnAddThuaDat "Lưu"
      //   bảng #tbThuaDat (DataTables): STT | Số thửa | Số tờ | Diện tích | Địa chỉ | Xóa
      await throwIfDupDialog();
      const tbl = q('#tbThuaDat');
      const hasRow = () => !!tbl && qa('tbody tr', tbl).some((r) => r.cells.length > 3 && norm(r.cells[1].textContent) === String(+a.thua) && norm(r.cells[2].textContent) === String(+a.to));
      if (hasRow()) { log.push(`Thửa ${a.thua} tờ ${a.to} đã có trong Thông tin tài sản – bỏ qua`); return { skipped: true }; }
      click(must(q('#btnOpenFormAddThuaDat'), 'nút + Thêm thửa đất'));
      const f = await waitFor(() => { const x = q('#frmAddThuaDat'); return vis(x) ? x : null; }, 15000, 200, 'popup Thêm thửa đất');
      await sleep(500);
      await fill(must(q('input[name="soThua"]', f), 'ô Số thứ tự thửa'), a.thua, { label: 'Số thứ tự thửa' });
      await fill(must(q('input[name="soTo"]', f), 'ô Số hiệu tờ bản đồ'), a.to, { label: 'Số hiệu tờ bản đồ' });
      await fill(must(q('input[name="dienTich"]', f), 'ô Diện tích'), String(a.dienTich), { numeric: true, label: 'Diện tích' });
      // Địa chỉ: theo dữ liệu (Địa chỉ thửa đất trong Excel; trống thì Địa chỉ người SDĐ); không có thì giữ giá trị trang điền sẵn
      const dc = must(q('input[name="diaChi"]', f), 'ô Địa chỉ (Thêm thửa đất)');
      if (a.diaChi) { setVal(dc, a.diaChi); await sleep(200); if (norm(dc.value) !== norm(a.diaChi)) throw new Error('Không ghi được Địa chỉ của thửa'); }
      if (!norm(dc.value)) throw new Error('Ô Địa chỉ của thửa trống');
      await sleep(300);
      if (norm(q('input[name="soThua"]', f).value) !== String(a.thua) || norm(q('input[name="soTo"]', f).value) !== String(a.to)) throw new Error('Không ghi được Số thửa / Số tờ vào popup Thêm thửa đất');
      click(must(q('#btnAddThuaDat', f), 'nút Lưu (Thêm thửa đất)'));
      const t0 = Date.now();
      while (Date.now() - t0 < 20000) {
        const j = openJc();
        if (j) {
          const info = jcInfo(j); log.push(`Hộp thoại: ${info.title} – ${info.text}`);
          if (/thửa/i.test(info.title + ' ' + info.text) && /đã tồn tại|trùng|đã có/i.test(info.title + ' ' + info.text) && !/số biên nhận/i.test(info.text)) {
            // "Thửa đất đã tồn tại" (1 nút ĐỒNG Ý) → Đồng ý → Hủy bỏ cửa sổ thửa → bỏ qua thửa này
            await jcClick(j, 'ok').catch(() => {});
            for (let k = 0; k < 3 && vis(f); k++) { const c = q('#btnCancelAddThuaDat', f) || q('.close, [data-dismiss="modal"]', q('#modalAddThuaDat')); if (!c) break; click(c); await sleep(600); const j2 = openJc(); if (j2) await jcClick(j2, 'ok').catch(() => {}); }
            if (vis(f)) throw new Error('Thửa đã tồn tại nhưng không đóng được cửa sổ Thêm thửa đất');
            log.push(`Thửa ${a.thua} tờ ${a.to}: ${info.title} – ${info.text} → bỏ qua thửa này`);
            return { dupParcel: true, notice: info };
          }
          if (DUP_RE.test(info.title + ' ' + info.text)) { await jcClick(j, 'ok').catch(() => {}); throw new Error(`TRÙNG: ${info.title} – ${info.text}`); }
          if (isErrorNotice(info)) { await jcClick(j, 'ok').catch(() => {}); throw new Error(`Thêm thửa đất: ${info.title} – ${info.text}`); }
          await jcClick(j, 'ok');   // vd. "Cập nhật địa chỉ tài sản" → Đồng ý
          continue;
        }
        const bad = qa('label.error, .field-validation-error', f).filter(vis).map((x) => norm(x.textContent)).filter(Boolean);
        if (bad.length) throw new Error('Popup Thêm thửa đất báo: ' + bad.join('; '));
        if (!vis(f) && hasRow()) break;
        await sleep(250);
      }
      if (vis(f)) throw new Error('Popup Thêm thửa đất chưa đóng sau khi Lưu');
      await sleep(600);
      const j2 = openJc();
      if (j2) { const info = jcInfo(j2); log.push(`Hộp thoại: ${info.title} – ${info.text}`); if (DUP_RE.test(info.title + ' ' + info.text)) { await jcClick(j2, 'ok').catch(() => {}); throw new Error(`TRÙNG: ${info.title} – ${info.text}`); } await jcClick(j2, 'ok'); }
      if (!hasRow()) throw new Error(`Đã Lưu nhưng bảng Thông tin tài sản chưa có thửa ${a.thua} tờ ${a.to}`);
      const row = qa('#tbThuaDat tbody tr').find((r) => r.cells.length > 3 && norm(r.cells[1].textContent) === String(+a.thua));
      log.push(`Thêm thửa đất (tiếp nhận): thửa ${a.thua}, tờ ${a.to}, diện tích trên trang ${norm(row.cells[3].textContent)}, địa chỉ "${norm(row.cells[4].textContent)}"`);
      return { added: true };
    },

    // Tài khoản đang đăng nhập (chữ "abcct123" / "bgi.xxx" ở thanh trên cùng)
    async whoAmI() {
      const x = qa('a, span, b, strong, div, li').filter((e) => e.children.length === 0 && vis(e) && e.getBoundingClientRect().top < 90)
        .map((e) => norm(e.textContent)).find((t) => /^[a-z][\w.@-]{2,49}$/i.test(t) && /[\d._@]/.test(t));
      return { user: x || '' };
    },

    // Ô "Địa chỉ tài sản" (mục Thông tin tài sản) = địa chỉ theo dữ liệu
    async A_taiSanAddr(a, log) {
      const inp = inputByLabel(document, /^Địa chỉ tài sản$/i);
      if (!inp) { log.push('Không thấy ô Địa chỉ tài sản – bỏ qua'); return { skipped: true }; }
      if (norm(inp.value) !== norm(a.diaChi)) { setVal(inp, a.diaChi); await sleep(200); }
      if (norm(inp.value) !== norm(a.diaChi)) throw new Error('Không ghi được Địa chỉ tài sản');
      log.push('Địa chỉ tài sản: ' + a.diaChi);
      return {};
    },

    // Đối chiếu bảng thửa ở Tiếp nhận: không được có thửa lạ (của hồ sơ khác còn sót trên trang)
    async A_checkThua(a, log) {
      const rows = qa('#tbThuaDat tbody tr').filter((r) => r.cells.length > 3).map((r) => ({ thua: norm(r.cells[1].textContent), to: norm(r.cells[2].textContent) }));
      const mine = new Set(a.parcels.map((t) => `${+t.to}/${+t.thua}`));
      const foreign = rows.filter((r) => !mine.has(`${+r.to}/${+r.thua}`));
      if (foreign.length) throw new Error('Bảng thửa ở Tiếp nhận có thửa không thuộc hồ sơ này: ' + foreign.map((r) => `${r.thua}/${r.to}`).join(', ') + ' – mở màn hình Tiếp nhận mới');
      const dup = rows.filter((r, i) => rows.findIndex((x) => x.to === r.to && x.thua === r.thua) !== i);
      if (dup.length) throw new Error('Bảng thửa ở Tiếp nhận có thửa bị thêm 2 lần: ' + dup.map((r) => `${r.thua}/${r.to}`).join(', '));
      return { count: rows.length };
    },

    // chỉ để kiểm tra hộp "Số biên nhận … đã được sử dụng" (run() bắt và bấm Đồng ý trước khi chạy bước)
    async ping() { return true; },

    async A_save(a, log) {
      click(must(q('#btnSaveDKHoSo'), 'nút Lưu hồ sơ'));
      const j = await waitFor(() => openJc() || (collectNotices().find((n) => n.title === 'validate') ? 'invalid' : null), 15000, 150, 'hộp xác nhận thêm mới');
      if (j === 'invalid') throw new Error('Form báo thiếu dữ liệu: ' + collectNotices().map((n) => n.text).join('; '));
      const info = jcInfo(j); log.push('Hộp thoại: ' + info.title);
      if (!/THÊM MỚI/i.test(info.title)) {
        if (DUP_RE.test(info.title + ' ' + info.text)) { await jcClick(j, 'ok').catch(() => {}); throw new Error(`TRÙNG: ${info.title} – ${info.text}`); }
        throw new Error(`Hộp thoại không mong đợi: ${info.title} – ${info.text}`);
      }
      await jcClick(j, 'ok');
      return info;
    },

    // Bắc Lũng (video «Nhập bước 1», tiện ích 1.22.3): Xử lý hồ sơ → chờ Quy trình xử lý – KHÔNG tích «Đã xử lý» của Tiếp nhận
    async A_openWorkflow(a, log) {
      const b = await waitFor(() => { const x = q('#btnXuLyHoSo'); return vis(x) ? x : null; }, 20000, 200, 'nút Xử lý hồ sơ');
      click(b);
      const m = await waitFor(() => { const x = q(QT); return vis(x) && q('input[type="checkbox"][data-actioncode]', x) ? x : null; }, 30000, 200, 'popup Quy trình xử lý');
      await waitIdle(m, 'tải Quy trình xử lý');
      await sleep(DELAY);
      const codes = qa('input[type="checkbox"][data-actioncode]', m).map((x) => x.getAttribute('data-actioncode'));
      if (!codes.includes('TiepNhan')) throw new Error('Quy trình xử lý không có tác vụ Tiếp nhận hồ sơ (đang có: ' + (codes.join(', ') || 'trống') + ')');
      log.push('Mở Quy trình xử lý (không tích «Đã xử lý» – như video)');
      return { codes };
    },

    // ---------- Chuyển tiếp ----------
    async W_chuyenTiep(a, log) {
      const m = must(q(QT), 'popup Quy trình xử lý');
      // "Chuyển tiếp" và "Chuyển lại" cùng class → chọn theo chữ
      const btnCT = qa('button.btnWorkflowCommand', m).find((b) => /^Chuyển tiếp$/i.test(norm(b.textContent)));
      click(must(btnCT, 'nút Chuyển tiếp'));
      const um = await waitFor(() => topModal('modalSelectUser-') || openJc(), 20000, 200, 'popup Chọn người xử lý');
      if (um.classList && um.classList.contains('jconfirm')) { const i = jcInfo(um); throw new Error(`Chuyển tiếp bị chặn: ${i.title} – ${i.text}`); }
      await sleep(DELAY);
      { // danh sách trống ("Không có dữ liệu") quá 1,5 giây → bấm "Tải lại danh sách tài khoản" (tối đa 3 lần), như tiện ích
        const rows = () => qa('#frmChuyenTiepHoSo_tbUsers tbody tr', um);
        const umBusy = () => qa('.dataTables_processing, .blockUI.blockOverlay', um).some(vis);
        const isEmpty = () => { if (umBusy()) return false; const r = rows().filter(vis); return r.length === 1 && r[0].cells.length === 1 && /^(khong co du lieu|khong tim thay)/.test(fold(r[0].textContent)); };
        let t0 = Date.now(), emptyAt = 0, reloads = 0;
        for (;;) {
          if (rows().some((r) => r.cells.length > 2)) break;
          if (isEmpty()) {
            if (!emptyAt) emptyAt = Date.now();
            else if (Date.now() - emptyAt >= 1500) {
              const link = qa('a, button, span, label', um).find((x) => vis(x) && !q('a, button', x) && /^tai lai danh sach tai khoan$/.test(fold(x.textContent)));
              if (!link) throw new Error('Danh sách cán bộ trống và không thấy nút "Tải lại danh sách tài khoản"');
              if (reloads >= 3) throw new Error('Danh sách cán bộ vẫn trống sau 3 lần "Tải lại danh sách tài khoản"');
              reloads++;
              log.push(`Danh sách cán bộ trống – bấm "Tải lại danh sách tài khoản" (lần ${reloads})`);
              click(link); emptyAt = 0; t0 = Date.now();
              await sleep(800);
              continue;
            }
          } else emptyAt = 0;
          if (Date.now() - t0 > 20000) throw new Error('Hết thời gian chờ: danh sách cán bộ');
          await sleep(200);
        }
      }
      const act = q('#cbbActivity', um);
      const actText = norm(act && act.selectedOptions[0] && act.selectedOptions[0].text);
      if (a.expectActivity && !actText.includes(a.expectActivity)) throw new Error(`Bước tiếp theo là "${actText}", không phải "${a.expectActivity}"`);
      { const st = fold(actText); if (!/\(tiep theo\)/.test(st) || /tra ve|\(truoc\)/.test(st)) throw new Error(`Ô bước nhận đang là "${actText || 'trống'}", không phải bước "(Tiếp theo)" – tool không chuyển`); }
      // danh sách phải đứng yên (không còn tải / thay đổi) rồi mới chọn
      const sig = () => qa('#frmChuyenTiepHoSo_tbUsers tbody tr', um).map((r) => norm(r.textContent)).join('|');
      { let prev = ''; const t0 = Date.now(); for (;;) { const x = sig(); if (x && x === prev) break; prev = x; if (Date.now() - t0 > 15000) break; await sleep(700); } }
      const acc = (x) => norm(x).toLowerCase();
      let hits = qa('#frmChuyenTiepHoSo_tbUsers tbody tr', um).filter((r) => [...r.cells].some((c) => acc(c.textContent) === acc(a.username)));
      let who = a.username;
      if (hits.length === 0 && a.expectActivity === 'Trả kết quả') {
        // như tiện ích: không có tài khoản đã đặt mà bảng chỉ có đúng 1 tài khoản → chọn dòng đó
        const data = qa('#frmChuyenTiepHoSo_tbUsers tbody tr', um).filter((r) => r.cells.length > 2);
        if (data.length === 1) {
          hits = data;
          who = norm([...data[0].cells].map((c) => norm(c.textContent)).filter(Boolean).slice(0, 3).join(' ')).slice(0, 80) || '1 dòng';
          log.push(`Không có tài khoản ${a.username} – bảng chỉ có 1 tài khoản (${who}), chọn dòng đó (như tiện ích)`);
        }
      }
      if (hits.length !== 1) throw new Error(hits.length ? `Thấy ${hits.length} dòng tài khoản ${a.username}` : `Không có tài khoản ${a.username} trong danh sách người nhận (${actText})`);
      const row = hits[0];
      if (!vis(row)) throw new Error(`Dòng tài khoản ${a.username} đang bị ẩn (ô tìm kiếm đang lọc?)`);
      // không gõ vào ô tìm kiếm (Enter có thể làm trang chạy lệnh) – chỉ bấm đúng dòng
      if (!row.classList.contains('selectUser')) { click(row.cells[1] || row); await waitFor(() => row.classList.contains('selectUser'), 5000, 100, 'chọn ' + a.username); }
      await sleep(800);
      const sel = qa('#frmChuyenTiepHoSo_tbUsers tbody tr.selectUser', um);
      if (sel.length !== 1 || sel[0] !== row) throw new Error(`Đang có ${sel.length} dòng được chọn${sel.length ? ' (' + sel.map((r) => norm(r.textContent).slice(0, 40)).join('; ') + ')' : ''} – chỉ được chọn đúng ${a.username}, không Thực thi`);
      log.push(`Người nhận: ${who} – bước "${actText}"`);
      return { activity: actText, user: who };
    },

    async W_execute(a, log) {
      const um = must(topModal('modalSelectUser-'), 'popup Chọn người xử lý');
      if (!q('#frmChuyenTiepHoSo_tbUsers tbody tr.selectUser', um)) throw new Error('Chưa chọn người nhận');
      const notices = [];
      await actAndSettle(must(q('#btnExecuteCommand', um), 'nút Thực thi'), () => !vis(um), 'Thực thi chuyển tiếp', notices, { timeout: 40000, allow: /chuyển|thực thi|xử lý|tiếp theo/i });
      notices.forEach((n) => log.push('Thông báo: ' + n.title + ' – ' + n.text));
      await sleep(DELAY);
      return { notices };
    },

    // ---------- Danh sách hồ sơ ----------
    async L_search(a, log) {
      const inp = await waitFor(() => q('#txtTraCuuHoSoTiepNhan'), 25000, 200, 'ô Số biên nhận');
      await sleep(500);
      setVal(inp, a.soBN, { blur: false });
      click(must(q('#btnTraCuuHoSoTiepNhan'), 'nút tìm'));
      await sleep(1200);
      // "1 lần tìm chắc chắn": bảng không còn đang tải, ô tìm vẫn đúng số đó, mới kết luận có / không
      const busy = () => qa('.dataTables_processing').some(vis);
      const r = await waitFor(() => {
        if (busy() || norm(inp.value) !== norm(a.soBN)) return null;
        const rows = qa('#tblTraCuuHoSoTiepNhan tbody tr');
        const hit = rows.find((x) => hasSoBN(x.textContent, a.soBN));
        if (hit) return { row: hit };
        if (rows.length === 1 && /Không tìm thấy|Không có dữ liệu/i.test(rows[0].textContent)) return { none: true };
        return null;
      }, 25000, 300, 'kết quả tìm kiếm');
      if (r.none) { await sleep(1200); if (!busy() && qa('#tblTraCuuHoSoTiepNhan tbody tr').some((x) => hasSoBN(x.textContent, a.soBN))) return await this.L_search(a, log); }
      if (r.none) return { found: false };
      const txt = norm(r.row.textContent);
      const m = txt.match(/Bước XL:\s*(.+?)\s*CB chuyển/);
      return { found: true, buocXL: m ? m[1] : '', text: txt.slice(0, 300) };
    },

    async L_openWorkflow(a, log) {
      const row = must(qa('#tblTraCuuHoSoTiepNhan tbody tr').find((x) => hasSoBN(x.textContent, a.soBN)), 'dòng hồ sơ ' + a.soBN);
      if (!row.classList.contains('selected')) { click(row.cells[2] || row.cells[0] || row); await waitFor(() => row.classList.contains('selected'), 6000, 100, 'chọn dòng hồ sơ'); }
      await sleep(400);
      click(must(q('#btnXuly'), 'nút Xử lý hồ sơ'));
      await waitFor(() => vis(q(QT)) && qa(`${QT} input[type="checkbox"][data-actioncode]`).length, 20000, 200, 'popup Quy trình xử lý');
      await sleep(DELAY);
      if (a.waitCode && !q(`${QT} [data-actioncode="${a.waitCode}"]`)) throw new Error('Hồ sơ không có tác vụ ' + a.waitCode + ' (đang ở bước khác?)');
      return { tasks: qa(`${QT} tbody tr`).map((r) => norm(r.cells[1] && r.cells[1].textContent)) };
    },

    // ---------- Lãnh đạo: liệt kê hồ sơ theo tiền tố số biên nhận (đi qua mọi trang như bấm ›) ----------
    async LD_list(a, log) {
      const t = await waitFor(() => q('#tblTraCuuHoSoTiepNhan'), 25000, 200, 'bảng hồ sơ');
      const $ = J();
      await waitFor(() => $ && $.fn.dataTable && $.fn.dataTable.isDataTable(t), 15000, 200, 'bảng DataTables');
      const api = $(t).DataTable();
      // Chờ bảng nhận xong dữ liệu lần đầu từ máy chủ (ngay sau khi tải trang bảng còn rỗng)
      await waitFor(() => api.settings()[0].json !== undefined, 30000, 200, 'bảng hồ sơ tải dữ liệu');
      await waitIdle(document, 'bảng hồ sơ tải dữ liệu');
      await sleep(DELAY);
      const drawn = async (fn, label) => {
        const d0 = api.settings()[0].iDraw;
        fn();
        try { await waitFor(() => api.settings()[0].iDraw > d0, 20000, 200, label); } catch (e) { log.push('Không thấy bảng tải lại: ' + label); }
        await waitIdle(document, label);
      };
      const inp = q('#txtTraCuuHoSoTiepNhan');
      if (inp && inp.value) await drawn(() => { setVal(inp, '', { blur: false }); click(must(q('#btnTraCuuHoSoTiepNhan'), 'nút tìm')); }, 'bỏ lọc số biên nhận');
      await sleep(500);
      if (api.page.info().page !== 0) await drawn(() => api.page('first').draw('page'), 'về trang đầu');
      const all = [];
      for (let guard = 0; guard < 50; guard++) {
        api.rows({ page: 'current' }).data().toArray().forEach((d) => {
          const x = norm(d && d.soBienNhan);
          if (!x || all.some((y) => y.soBN === x)) return;
          all.push({ soBN: x, state: norm(d.StateName || (d.state && d.state.State) || ''), stateTitle: norm(d.state && d.state.Title) });
        });
        const info = api.page.info();
        if (info.page >= info.pages - 1) break;
        await drawn(() => api.page('next').draw('page'), 'trang ' + (info.page + 2));
      }
      const info = api.page.info();
      if (!all.length && info.recordsDisplay > 0) throw new Error(`Bảng báo ${info.recordsDisplay} hồ sơ nhưng chưa đọc được dòng nào – bấm Quét lại`);
      const titleRe = a.titleRe ? new RegExp(a.titleRe, 'i') : null;
      const stepOk = (x) => {
        if (!a.state && !a.states && !titleRe) return true;
        if (a.state && x.state === a.state) return true;
        if (a.states && a.states.includes(x.state)) return true;
        return !!(titleRe && titleRe.test(x.stateTitle || ''));
      };
      const mine = all.filter((x) => x.soBN.startsWith(a.prefix));
      const list = mine.filter(stepOk).map((x) => x.soBN);
      log.push(`Danh sách: ${info.recordsDisplay} hồ sơ, ${list.length} hồ sơ khớp "${a.prefix}"${a.states ? ' và bước ' + a.states.join('/') : ''}${titleRe ? ' hoặc tên bước ~ ' + a.titleRe : ''}`);
      if (mine.length && !list.length) {
        const seen = [...new Set(mine.map((x) => `${x.state || '?'} = "${x.stateTitle || '?'}"`))].slice(0, 8);
        log.push('Các bước đang có của hồ sơ khớp tiền tố (mã = tên): ' + seen.join('; '));
      }
      return { total: info.recordsDisplay, list, others: all.length - list.length };
    },

    // ---------- Chỉ đọc: mọi dòng của bảng hồ sơ (số biên nhận, bước, chữ trên dòng, dữ liệu dòng) – không bấm gì ----------
    async L_rows(a, log) {
      const t = await waitFor(() => q('#tblTraCuuHoSoTiepNhan'), 25000, 200, 'bảng hồ sơ');
      const $ = J();
      await waitFor(() => $ && $.fn.dataTable && $.fn.dataTable.isDataTable(t), 15000, 200, 'bảng DataTables');
      const api = $(t).DataTable();
      await waitFor(() => api.settings()[0].json !== undefined, 30000, 200, 'bảng hồ sơ tải dữ liệu');
      await waitIdle(document, 'bảng hồ sơ tải dữ liệu');
      const drawn = async (fn, label) => {
        const d0 = api.settings()[0].iDraw;
        fn();
        try { await waitFor(() => api.settings()[0].iDraw > d0, 20000, 200, label); } catch (e) { log.push('Không thấy bảng tải lại: ' + label); }
        await waitIdle(document, label);
      };
      const inp = q('#txtTraCuuHoSoTiepNhan');
      if (inp && inp.value) log.push('Ô tìm đang lọc "' + inp.value + '" – chỉ đọc các dòng đang hiện');
      if (api.page.len() < 100) { try { await drawn(() => api.page.len(100).draw(), 'hiện 100 dòng/trang'); } catch (e) { log.push('Không đổi được số dòng/trang'); } }
      if (api.page.info().page !== 0) await drawn(() => api.page('first').draw('page'), 'về trang đầu');
      const flat = flatData;
      const rows = [];
      const max = Math.max(1, Math.min(Number(a.maxPages) || 60, 200));
      for (let guard = 0; guard < max; guard++) {
        const nodes = api.rows({ page: 'current' }).nodes().toArray();
        api.rows({ page: 'current' }).data().toArray().forEach((d, i) => {
          const soBN = norm(d && d.soBienNhan);
          if (soBN && rows.some((y) => y.soBN === soBN)) return;
          rows.push({ soBN, state: norm((d && (d.StateName || (d.state && d.state.State))) || ''), stateTitle: norm(d && d.state && d.state.Title),
                      text: norm(nodes[i] && nodes[i].textContent).slice(0, 600), data: flat(d) });
        });
        const info = api.page.info();
        if (info.page >= info.pages - 1) break;
        if (guard === max - 1) { log.push(`Dừng ở trang ${info.page + 1}/${info.pages} (giới hạn ${max} trang)`); break; }
        await drawn(() => api.page('next').draw('page'), 'trang ' + (info.page + 2));
      }
      const info = api.page.info();
      log.push(`Đọc ${rows.length}/${info.recordsDisplay} hồ sơ trong danh sách`);
      return { total: info.recordsDisplay, rows };
    },

    async B_openTask(a, log) {
      const m = must(q(QT), 'popup Quy trình xử lý');
      if (a.tickFirst) await ensureTicks([a.code], log);   // Giấy tờ đính kèm: tích «Đã xử lý» trước khi mở (video «Bước 4»)
      click(must(q(`a.btnXuLyTacVu[data-actioncode="${a.code}"]`, m), 'Xử lý tác vụ ' + a.code));
      const R = '#mdlRemoteForm';
      if (a.code === 'NhapDangKy') {
        await waitFor(() => vis(q(R)) && vis(q('#btnThemTaiSan')) && q(`${R} input[name="maDon"]`), 30000, 300, 'popup Nhập đơn đăng ký');
        // Mã đơn được hệ thống điền chậm (có khi vài chục giây) → chờ tới khi có giá trị
        const maDonEl = () => q(`${R} input[name="maDon"]`);
        try { await waitFor(() => maDonEl() && norm(maDonEl().value), 60000, 400, 'Mã đơn được điền'); }
        catch (e) { throw new Error('Sau 60 giây ô Mã đơn vẫn trống – hệ thống chưa tạo đơn đăng ký cho hồ sơ này'); }
        await waitIdle(q(R), 'tải đơn đăng ký');
        await sleep(DELAY + 1000);
        const maDon = maDonEl().value;
        if (a.soBN && norm(maDon) !== norm(a.soBN)) throw new Error(`Mã đơn "${maDon}" khác số biên nhận "${a.soBN}"`);
        return { maDon };
      }
      await waitFor(() => vis(q(R)) && vis(q('#txtFileName')) && vis(q('#btnNewFile')), 30000, 300, 'popup Giấy tờ đính kèm');
      await waitIdle(q(R), 'tải danh sách giấy tờ');
      await sleep(DELAY + 1000);
      await waitIdle(q(R), 'tải danh sách giấy tờ');
      return {};
    },

    // ---------- Nhập đơn đăng ký ----------
    // «Số thứ tự hồ sơ thủ tục đăng ký» (tiện ích 1.22.3 bl-buoc2 stt(), video «Nhập bước 2»): ô trống → bấm nút «…» MỘT lần →
    // hộp «Bạn muốn lấy số thứ tự hồ sơ thủ tục đăng ký mới?» → Đồng ý → ô có số. Mỗi lần bấm VBDLIS cấp một số mới nên
    // không bao giờ bấm lại (bấm rồi mà ô vẫn trống → lỗi, engine khoá M-SOTHUTU). a.read = chỉ đọc ô (precheck, chưa bấm gì).
    async B_soThuTu(a, log) {
      const m = must(q('#mdlRemoteForm'), 'popup Nhập đơn');
      const STT_RE = /so thu tu ho so/;
      const box = () => {
        const lb = qa('label', m).filter(vis).find((l) => STT_RE.test(fold(l.textContent)));
        if (lb) {
          if (lb.htmlFor) { const x = document.getElementById(lb.htmlFor); if (x) return x; }
          const grp = lb.closest('.form-group, .col, [class*="col-"]') || lb.parentElement;
          const x = q('input:not([type=hidden]):not([type=checkbox]), textarea', grp);
          if (x) return x;
        }
        return q('input[name="soThuTuHoSo"]', m) ||
          qa('input:not([type=hidden]):not([type=checkbox])', m).find((x) => /sothutu/i.test((x.name || '') + ' ' + (x.id || ''))) || null;
      };
      const val = () => { const x = box(); return x ? norm(x.value) : ''; };
      const has = () => /\d/.test(val());
      const findBtn = () => {
        const inp = box(); if (!inp) return null;
        let b = q('#btnLaySoThuTu', m);
        for (let c = inp.parentElement, i = 0; c && i < 4 && !(b && vis(b)); c = c.parentElement, i++) {
          b = qa('button, a, span.input-group-addon, span.input-group-btn > *, i', c).filter(vis).find((x) =>
            x !== inp && (/^(…|\.\.\.)$/.test(norm(x.textContent)) || x.matches('.fa-ellipsis-h, .fa-ellipsis') ||
              !!q('.fa-ellipsis-h, .fa-ellipsis', x))) || null;
        }
        if (!(b && vis(b))) return null;
        return b.tagName === 'I' ? (b.closest('button, a') || b) : b;
      };
      if (a.read) return { found: !!box(), value: val(), btn: !!findBtn() };
      must(box(), 'ô «Số thứ tự hồ sơ thủ tục đăng ký»');
      // hộp hỏi lấy số / thông báo: Đồng ý; hộp lỗi / hộp hỏi khác → dừng (không đoán)
      const answer = async () => {
        const al = takeAlert();
        if (al) throw new Error('Trang báo lỗi khi lấy Số thứ tự hồ sơ: ' + al);
        const j = openJc(); if (!j) return false;
        const i = jcInfo(j);
        if (/lay so thu tu/.test(fold(i.title + ' ' + i.text))) {
          if (!(await jcYes(j, /^(dong y|co|ok)$/))) throw new Error('Không thấy nút «Đồng ý» trong hộp lấy số thứ tự hồ sơ');
          log.push('Hộp «lấy số thứ tự hồ sơ … mới?» → Đồng ý');
          return true;
        }
        if (isErrorNotice(i)) throw new Error(`Lấy Số thứ tự hồ sơ: ${i.title} – ${i.text}`);
        const sole = jcSole(j);
        if (sole) { click(sole); await sleep(DELAY); log.push(`Thông báo: ${i.title} – ${i.text}`); return true; }
        throw new Error(`Hộp thoại không mong đợi khi lấy Số thứ tự hồ sơ: ${i.title} – ${i.text}`);
      };
      const waitNum = async (ms) => {
        let t0 = Date.now();
        while (Date.now() - t0 < ms) {
          await sleep(400);
          if (await answer()) { t0 = Date.now(); continue; }
          if (has()) return true;
        }
        return has();
      };
      // hộp hỏi đang mở (bấm «…» tay từ trước) → trả lời rồi mới đọc ô
      if (openJc()) await waitNum(8000);
      if (!has()) { await sleep(600); }
      if (has()) { log.push('Số thứ tự hồ sơ đã có: ' + val()); return { value: val(), taken: false }; }
      click(must(findBtn(), 'nút «…» cạnh ô Số thứ tự hồ sơ'));
      log.push('Bấm «…» lấy Số thứ tự hồ sơ (một lần)');
      if (!(await waitNum(20000))) throw new Error('Đã bấm «…» lấy Số thứ tự hồ sơ mà ô vẫn trống sau 20 giây – không bấm lại (mỗi lần bấm VBDLIS cấp một số mới), xem trang');
      await waitIdle(m, 'điền Số thứ tự hồ sơ');
      log.push('Số thứ tự hồ sơ: ' + val());
      return { value: val(), taken: true };
    },

    async B_donInfo(a, log) {
      const m = must(q('#mdlRemoteForm'), 'popup Nhập đơn');
      const dk = must(q('select[name="dieuKienCapGiay"]', m), 'Điều kiện cấp giấy');
      if (!isOpt(dk, a.dieuKienCapGiay)) { await sel2(dk, a.dieuKienCapGiay); log.push('Điều kiện cấp giấy = ' + a.dieuKienCapGiay); }
      const cb = must(q('#chkdangKyLanDau'), 'ô Đăng ký lần đầu');
      if (!cb.checked) { click(cb); await waitFor(() => cb.checked, 3000, 100, 'tick Đăng ký lần đầu'); }
      return { chu: norm((panelTree('#btnThemChuSuDung') || {}).textContent || ''), thua: taiSanNodes() };
    },

    async B_addHGD(a, log) {
      const tree = panelTree('#btnThemChuSuDung');
      if (tree && hasPerson(norm(tree.textContent), a)) { log.push('Chủ sử dụng đã có – bỏ qua'); return { skipped: true }; }
      const btn = must(q('#btnThemChuSuDung'), 'nút Thêm chủ sử dụng');
      click(btn);
      const item = await waitFor(() => { const x = btn.parentElement.querySelector(`.dropdown-menu a[data-value="${a.loaiChu}"]`); return vis(x) ? x : null; }, 5000, 100, 'menu Hộ gia đình');
      click(item);
      const hm = await waitFor(() => topModal('mdlChiTietChuSuDung-'), 20000, 200, 'popup Hộ gia đình');
      await sleep(700);
      await sel2Search(q('select[name="toDanPhoId"]', hm), a.thon, log);

      // nút + của mục Chủ hộ
      let plus = null;
      const label = qa('*', hm).find((e) => [...e.childNodes].filter((n) => n.nodeType === 3).map((n) => n.textContent).join('').trim() === 'Chủ hộ');
      for (let c = label, i = 0; c && i < 4 && !plus; c = c.parentElement, i++) {
        plus = qa('.btn-green, .btn-success', c).find((x) => vis(x) && !/^btnSave/.test(x.id || ''));
      }
      if (!plus) plus = qa('.btn-green, .btn-success', hm).find((x) => vis(x) && !/^btnSave/.test(x.id || ''));
      click(must(plus, 'nút + Chủ hộ'));

      const cm = await waitFor(() => topModal('mdlCaNhanChiTiet-'), 20000, 200, 'popup Thông tin cá nhân');
      await fillCaNhan(cm, a, log, 'chủ hộ');
      const notices = [];
      await saveCaNhan(cm, notices, log);
      await waitFor(() => vis(hm) && hasPerson(norm(hm.textContent), a), 20000, 200, 'chủ hộ hiện trong Hộ gia đình');
      const chuLine = (norm(hm.textContent).match(/Cá nhân[^:]*:\s*(Ông|Bà)?/) || [])[1] || '';
      if (chuLine && (chuLine === 'Ông') !== a.gioiTinhNam) log.push(`CẢNH BÁO: danh xưng "${chuLine}" không khớp giới tính`);

      await actAndSettle(must(q('[id^="btnSaveHoGiaDinh-"]', hm), 'nút Lưu Hộ gia đình'), () => !vis(hm), 'Lưu Hộ gia đình', notices, { timeout: 25000 });
      await waitFor(() => { const t = panelTree('#btnThemChuSuDung'); return t && hasPerson(norm(t.textContent), a); }, 20000, 200, 'cây Chủ sử dụng');
      notices.forEach((n) => log.push('Thông báo: ' + n.title + ' – ' + n.text));
      return { added: true };
    },

    // ---------- Chung quyền: người đồng sử dụng thứ 2, 3… = mỗi người một lần "Thêm → Cá nhân" trong đơn ----------
    // Bước 1: mở cửa sổ Cá nhân và điền (chưa Lưu). Đã có CCCD trong cây Chủ sử dụng → bỏ qua (chạy lại không thêm trùng)
    async B_addCoOwner(a, log) {
      const treeText = () => norm((panelTree('#btnThemChuSuDung') || {}).textContent || '');
      if (hasPerson(treeText(), a)) { log.push(`${a.hoTen} (${idOf(a)}) đã có trong đơn – bỏ qua`); return { skipped: true }; }
      const open = caNhanModal();
      if (open) throw new Error('Đang mở một cửa sổ Thông tin cá nhân khác – Lưu hoặc Đóng cửa sổ đó rồi chạy tiếp');
      const btn = must(q('#btnThemChuSuDung'), 'nút Thêm chủ sử dụng');
      click(btn);
      // mục "Cá nhân" trong danh sách thả xuống: so theo chữ, phải duy nhất (không đoán data-value)
      const item = await waitFor(() => {
        const box = btn.closest('.dropdown, .btn-group') || btn.parentElement;
        const list = box && box.querySelector('.dropdown-menu, [role="menu"]');
        if (!list) return null;
        const items = qa('a, button, li', list).filter((x) => norm(x.textContent).toLowerCase() === 'cá nhân');
        const deep = items.filter((x) => !items.some((o) => o !== x && x.contains(o)));
        return deep.length === 1 && vis(deep[0]) ? deep[0] : null;
      }, 5000, 100, 'mục "Cá nhân" trong nút Thêm chủ sử dụng');
      if (item.tagName === 'A' && item.getAttribute('href') && !/^#|^javascript/i.test(item.getAttribute('href')))
        item.addEventListener('click', (e) => e.preventDefault(), { capture: true, once: true });
      click(item);
      const cm = await waitFor(() => caNhanModal(), 30000, 200, 'popup Thông tin cá nhân');
      await fillCaNhan(cm, a, log, 'người đồng sử dụng');
      return { filled: true };
    },
    // Bước 2: Lưu cửa sổ Cá nhân đang mở (người dùng có thể đã tự Lưu trong lúc tạm dừng) → chờ CCCD hiện trong cây
    async B_saveCoOwner(a, log) {
      const treeHas = () => hasPerson(norm((panelTree('#btnThemChuSuDung') || {}).textContent || ''), a);
      const cm = caNhanModal();
      const notices = [];
      if (cm) {
        const mine = a.cccd ? norm(q('input[name="soGiayTo"]', cm).value) === a.cccd
          : norm((q('input[name="hoTen"]', cm) || {}).value || '').toLowerCase() === norm(a.hoTen).toLowerCase();
        if (!mine) throw new Error(`Cửa sổ Cá nhân đang mở không phải của ${a.hoTen} (${a.cccd ? 'CCCD' : 'họ tên'} khác) – kiểm tra tay`);
        await saveCaNhan(cm, notices, log);
      } else if (!treeHas()) throw new Error(`Cửa sổ Cá nhân của ${a.hoTen} đã đóng mà đơn chưa có ${a.hoTen} (${idOf(a)}) (bấm Đóng?) – chạy lại bước Nhập đơn để thêm lại`);
      await waitFor(treeHas, 20000, 200, `${a.hoTen} (${idOf(a)}) hiện trong cây Chủ sử dụng`);
      notices.forEach((n) => log.push('Thông báo: ' + n.title + ' – ' + n.text));
      return { added: true };
    },
    // Đối chiếu cây Chủ sử dụng: đủ mọi CCCD của hồ sơ, không CCCD nào bị thêm 2 lần
    async B_checkChu(a) {
      const t = norm((panelTree('#btnThemChuSuDung') || {}).textContent || '');
      const problems = [];
      const nameWarn = [];
      const fold = (x) => norm(x).toLowerCase().normalize('NFD').replace(/[\u0300-\u036f]/g, '').replace(/đ/g, 'd');
      const nodes = qa('li.jstree-node', panelTree('#btnThemChuSuDung') || document.createElement('div')).map((l) => norm((l.querySelector(':scope > a') || l).textContent));
      for (const p of a.people) {
        const n = personCount(t, p);
        if (!n) problems.push(`thiếu ${p.hoTen} (${idOf(p)})`);
        else if (n > 1) problems.push(`${p.hoTen} (${idOf(p)}) có ${n} lần`);
        else {
          // "Giấy tờ tùy thân đã tồn tại" → Đồng ý có thể lấy lại thông tin người cũ trên hệ thống: đối chiếu tên
          const node = nodes.find((x) => personCount(x, p) > 0);
          if (node && p.cccd && !fold(node).includes(fold(p.hoTen))) nameWarn.push(`CCCD ${p.cccd}: trong đơn là "${node.slice(0, 90)}", Excel ghi ${p.hoTen}`);
          // Phiếu đối chiếu: nút "Bà: Tên - Năm sinh:1957 - … - Số CCCD:…" – năm sinh trống / khác, giới tính chưa chọn (Ông/Bà) / khác
          if (node) {
            const ns = (node.match(/Năm sinh\s*:\s*(\d{0,4})/i) || [])[1];
            if (ns !== undefined && p.namSinh) { if (!ns) problems.push(`${p.hoTen}: Năm sinh trong đơn đang trống`); else if (ns !== String(p.namSinh)) problems.push(`${p.hoTen}: Năm sinh trong đơn ${ns}, Excel ${p.namSinh}`); }
            const g = (node.match(/^(Ông\/Bà|Ông|Bà)\s*:/) || [])[1];
            if (g === 'Ông/Bà') problems.push(`${p.hoTen}: giới tính trong đơn chưa chọn (Ông/Bà)`);
            else if (g && p.gioiTinhNam != null && (g === 'Ông') !== !!p.gioiTinhNam) problems.push(`${p.hoTen}: trong đơn là "${g}", Excel ghi ${p.gioiTinhNam ? 'Nam' : 'Nữ'}`);
          }
        }
      }
      return { ok: !problems.length, problems, nameWarn };
    },

    async B_addParcel(a, log) {
      if (taiSanNodes().some((n) => nodeHas(n, a.thua, a.to))) { log.push(`Thửa ${parcelKey(a.thua, a.to)} đã có – bỏ qua`); return { skipped: true }; }
      const btn = must(q('#btnThemTaiSan'), 'nút Thêm tài sản');
      click(btn);
      const item = await waitFor(() => { const x = btn.parentElement.querySelector('.dropdown-menu a[data-value="6"]'); return vis(x) ? x : null; }, 5000, 100, 'menu Thửa đất');
      click(item);
      const pm = await waitFor(() => topModal('mdlChiTietTaiSan-'), 20000, 200, 'popup Thông tin thửa đất');
      await sleep(700);
      const dt = String(a.dienTich);
      const dts = () => qa('input[name="dienTich"]', pm);
      await fill(q('input[name="soThuTuThua"]', pm), a.thua, { label: 'Số thửa' });
      await fill(q('input[name="soHieuToBanDo"]', pm), a.to, { label: 'Số tờ' });
      // Trang thật: hộp "THÔNG BÁO – Thửa đất đã tồn tại" (1 nút ĐỒNG Ý) có thể hiện ngay lúc điền Số thửa/Số tờ
      await sleep(600);
      { const j0 = openJc(); if (j0 && /đã tồn tại|trùng|đã được sử dụng/i.test(jcInfo(j0).title + ' ' + jcInfo(j0).text)) return await parcelDup({ j: j0 }); }
      await fill(dts()[0], dt, { numeric: true, label: 'Diện tích thửa' });
      // Diện tích pháp lý ĐỂ TRỐNG (tiện ích 1.22.3 clearPL, video «Nhập bước 2») – trang có thể tự chép diện tích sang → xoá
      const plEl = () => q('input[name="dienTichPhapLy"]', pm);
      const clearPL = async () => { const x = plEl(); if (x && norm(x.value)) { setVal(x, ''); await sleep(200); } };
      await clearPL();

      const md = must(q('select[name="loaiMucDichSuDungId"]', pm), 'MĐSD cấp giấy');
      let code = resolveMdsd(md, a.loaiDat);
      if (code && a.mdsdMap && a.mdsdMap[code]) { const to2 = resolveMdsd(md, a.mdsdMap[code]); if (!to2) throw new Error(`Ô MĐSD không có mã ${a.mdsdMap[code]}`); log.push(`MĐSD ${code} → ${to2} (theo cấu hình phường/xã)`); code = to2; }
      if (!code) throw new Error(`Không xác định được mã MĐSD cho "${a.loaiDat}"`);
      let rule = null;
      if (a.nhomDat.nongNghiep.includes(code)) rule = a.quyTac.nongNghiep;
      else if (a.nhomDat.datO.includes(code)) rule = a.quyTac.datO;
      if (!rule) throw new Error(`Mã ${code} không thuộc nhóm nông nghiệp/đất ở đã cấu hình`);
      await sel2(md, code);
      await sleep(400);
      if (dts()[1]) await fill(dts()[1], dt, { numeric: true, label: 'Diện tích MĐSD' });
      setVal(must(q('input[name="thoiHanSuDung"]', pm), 'Thời hạn SD'), rule.thoiHan);
      await sel2(must(q('select[name="loaiNguonGocSuDungDatId"]', pm), 'Nguồn gốc đất'), rule.nguonGoc);
      await sleep(400);
      if (dts()[2]) await fill(dts()[2], dt, { numeric: true, label: 'Diện tích nguồn gốc' });
      await sel2Search(q('select[name="toDanPhoId"]', pm), a.thon, log);
      await sleep(300);
      await clearPL();                  // xoá lại trước khi Lưu (như checkThua của tiện ích)
      // kiểm tra lại toàn bộ
      const errs = [];
      if (plEl() && norm(plEl().value)) errs.push(`Diện tích PL "${plEl().value}" (phải để trống)`);
      const vThua = q('input[name="soThuTuThua"]', pm).value, vTo = q('input[name="soHieuToBanDo"]', pm).value;
      if (!sameVal(q('input[name="soThuTuThua"]', pm), a.thua, false)) errs.push(`Số thửa "${vThua}" ≠ ${a.thua}`);
      if (!sameVal(q('input[name="soHieuToBanDo"]', pm), a.to, false)) errs.push(`Số tờ "${vTo}" ≠ ${a.to}`);
      dts().forEach((x, i) => { if (!sameVal(x, dt, true)) errs.push(`Diện tích #${i + 1} "${x.value}" ≠ ${dt}`); });
      if (md.value !== code) errs.push('MĐSD');
      if (!isOpt(q('select[name="loaiNguonGocSuDungDatId"]', pm), rule.nguonGoc)) errs.push('Nguồn gốc');
      if (norm(q('input[name="thoiHanSuDung"]', pm).value) !== rule.thoiHan) errs.push('Thời hạn');
      if (errs.length) throw new Error('Popup thửa sai giá trị: ' + errs.join(', '));

      const save = must(byText(pm, 'button, a.btn', 'Lưu'), 'nút Lưu thửa');
      click(save);
      const r = await waitFor(() => {
        const j = openJc(); if (j) return { j };
        const other = qa('.modal').filter(vis).find((x) => x !== pm && x.id !== 'mdlRemoteForm' && x.id !== 'modalQuyTrinhXuLy');
        if (other) return { other };
        if (!vis(pm)) return { closed: true };
        return null;
      }, 25000, 200, 'lưu thửa');
      if (r.closed) {
        await waitFor(() => taiSanNodes().some((n) => nodeHas(n, a.thua, a.to)), 15000, 200, 'thửa hiện trong cây');
        log.push(`Đã thêm thửa ${parcelKey(a.thua, a.to)} – ${dt} m² – ${code} – NG ${rule.nguonGoc} – ${rule.thoiHan}`);
        return { added: true, code };
      }
      return await parcelDup(r);
      async function parcelDup(r) {
      const info = r.j ? jcInfo(r.j) : { title: 'Popup', text: norm(r.other.textContent).slice(0, 300) };
      log.push(`Hệ thống báo ở thửa ${parcelKey(a.thua, a.to)}: ${info.title} – ${info.text}`);
      // đóng thông báo + cửa sổ thửa để quay về Nhập đơn đăng ký (thửa này bỏ qua)
      let dismissed = false;
      if (a.dismiss) {
        try {
          if (r.j) { await jcClick(r.j, 'ok'); await sleep(500); }
          else if (r.other) {
            const x = byText(r.other, 'button, a.btn', 'Đóng') || q('.close, [data-dismiss="modal"]', r.other);
            if (x) { click(x); await waitFor(() => !vis(r.other), 8000, 150, 'đóng thông báo'); }
          }
          for (let k = 0; k < 3 && vis(pm); k++) {
            const close = byText(pm, 'button, a.btn', 'Đóng') || byText(pm, 'button, a.btn', 'Hủy bỏ') || q('.close, [data-dismiss="modal"]', pm);
            if (!close) break;
            click(close);
            const j2 = await waitFor(() => openJc() || (!vis(pm) ? 'closed' : null), 8000, 150, 'đóng cửa sổ thửa').catch(() => null);
            if (j2 && j2 !== 'closed') await jcClick(j2, 'ok');
          }
          dismissed = !vis(pm) && vis(q('#mdlRemoteForm')) && !openJc();
        } catch (e) { log.push('Không tự đóng được cửa sổ thửa: ' + e.message); }
        log.push(dismissed ? `Đã đóng cửa sổ thửa ${parcelKey(a.thua, a.to)} – bỏ qua thửa này` : 'Cửa sổ thửa vẫn mở – cần xử lý tay');
      }
      return { duplicate: true, notice: info, dismissed };
      }
    },

    async B_treeState() {
      return { nodes: taiSanNodes(), parsed: taiSanNodes().map(parseNode) };
    },

    async B_checkTree(a) {
      const parsed = taiSanNodes().map(parseNode).filter(Boolean);
      const problems = [];
      for (const p of a.parcels) {
        const hit = parsed.filter((x) => x.thua === String(p.thua) && x.to === String(p.to));
        if (hit.length === 0) problems.push(`thiếu thửa ${parcelKey(p.thua, p.to)}`);
        else if (hit.length > 1) problems.push(`trùng thửa ${parcelKey(p.thua, p.to)}`);
        else if (!sameArea(hit[0].dienTich, p.dienTich)) problems.push(`thửa ${parcelKey(p.thua, p.to)} diện tích ${hit[0].dienTich} ≠ ${p.dienTich}`);
      }
      const ign = (x) => (a.ignore || []).some((p) => String(+p.thua) === String(+x.thua) && String(+p.to) === String(+x.to));
      const extra = parsed.filter((x) => !a.parcels.some((p) => String(p.thua) === x.thua && String(p.to) === x.to) && !ign(x));
      extra.forEach((x) => problems.push(`thừa thửa ${parcelKey(x.thua, x.to)}`));
      return { ok: problems.length === 0, problems, count: parsed.length };
    },

    async B_finishDK(a, log) {
      const m = must(q('#mdlRemoteForm'), 'popup Nhập đơn');
      // kiểm lại Mã đơn = Số biên nhận ngay trước Lưu (tiện ích 1.22.3 checkMa) – khác thì không lưu gì
      if (a.soBN) {
        const md = q('#mdlRemoteForm input[name="maDon"]');
        const v = md ? norm(md.value) : '';
        if (norm(v) !== norm(a.soBN)) throw new Error(`Mã đơn "${v}" khác số biên nhận "${a.soBN}" – không Lưu đơn`);
      }
      if (a.checkOnly) return { maDon: a.soBN };
      const notices = [];
      await actAndSettle(must(q('#btnLuuDangKyThongTinDangKy'), 'nút Lưu thông tin đăng ký'), null, 'Lưu thông tin đăng ký', notices, { timeout: 30000, quietMs: 5000 });
      log.push('Lưu thông tin đăng ký xong' + (notices.length ? ' – ' + notices.map((n) => n.title + ': ' + n.text).join(' | ') : ' (không có thông báo)'));
      const n2 = [];
      await actAndSettle(must(q('#btnLuuDangKyThongTinDangKyx'), 'nút Hoàn tất'), () => !vis(m) && vis(q(QT)), 'Hoàn tất', n2, { timeout: 40000 });
      log.push('Hoàn tất' + (n2.length ? ' – ' + n2.map((n) => n.title + ': ' + n.text).join(' | ') : ''));
      await sleep(600);
      const ticks = await ensureTicks(['NhapDangKy'], log);
      return { notices: notices.concat(n2), ticks };
    },

    // Bước 5 tác vụ – mở lại Nhập đơn đăng ký (như tiện ích 1.22.3): Điều kiện cấp giấy + Đăng ký lần đầu, Mã đơn = số biên nhận,
    // chọn thửa đầu của hồ sơ trên cây → Sửa → Lưu (không đổi gì) → Lưu thông tin đăng ký (chờ "… đơn đăng ký thành công") → Đóng.
    // KHÔNG bấm Hoàn tất.
    async C_donTask(a, log) {
      const m = must(q('#mdlRemoteForm'), 'popup Nhập đơn');
      const notices = [];
      // 1. Điều kiện cấp giấy + Đăng ký lần đầu
      let changed = false;
      const want = a.dieuKienCapGiay || 'Chưa đủ điều kiện cấp giấy';
      const dk = must(q('select[name="dieuKienCapGiay"]', m), 'Điều kiện cấp giấy');
      if (!isOpt(dk, want)) { await sel2(dk, want); changed = true; log.push('Điều kiện cấp giấy = ' + want); }
      if (!isOpt(dk, want)) throw new Error(`Không chọn được Điều kiện cấp giấy "${want}"`);
      const cb = must(q('#chkdangKyLanDau', m), 'ô Đăng ký lần đầu');
      if (!cb.checked) { click(cb); await waitFor(() => cb.checked, 3000, 100, 'tick Đăng ký lần đầu'); changed = true; log.push('Tích Đăng ký lần đầu'); }
      if (changed) await sleep(800); // trang có thể điền lại Mã đơn sau khi tích Đăng ký lần đầu
      // 2. Mã đơn phải đúng số biên nhận
      const maEl = () => q('input[name="maDon"]', m);
      await waitFor(() => maEl() && norm(maEl().value), 5000, 200, 'Mã đơn').catch(() => null);
      const ma = norm(maEl() && maEl().value);
      if (!ma) throw new Error('Không đọc được Mã đơn của cửa sổ đơn – tool không lưu đơn');
      if (ma !== norm(a.soBN)) throw new Error(`Mã đơn "${ma}" khác số biên nhận "${a.soBN}" – tool không lưu đơn`);
      // 3. thửa ĐẦU của hồ sơ trên cây "Thửa đất và tài sản" → Sửa
      const numRe = (v) => { const t = String(v == null ? '' : v).trim(); return /^\d+$/.test(t) ? `0*${parseInt(t, 10)}` : t.replace(/[.*+?^${}()|[\]\\]/g, '\\$&'); };
      const idN = (v) => { const t = String(v == null ? '' : v).trim(); return /^\d+$/.test(t) ? String(parseInt(t, 10)) : norm(t); };
      const ths = (a.parcels || []).filter((p) => p && norm(p.thua) && norm(p.to));
      if (!ths.length) throw new Error('Hồ sơ không có số thửa / số tờ – tool không sửa thửa');
      const treeOf = () => q('#treeTaiSan', m) || panelTree('#btnThemTaiSan');
      const firstParcel = () => {
        const tree = treeOf();
        if (!tree || q('.jstree-loading', tree)) return null;
        let as = qa('a.jstree-anchor', tree);
        if (!as.length) as = qa('a', tree);
        for (const el of as.filter(vis)) {
          const s = norm(el.textContent);
          const t = ths.find((p) => new RegExp(`(^|[^\\d])${numRe(p.thua)}\\s*\\(\\s*${numRe(p.to)}\\s*\\)`).test(s));
          if (t) return { a: el, t };
        }
        return null;
      };
      const picked = (el) => el.classList.contains('jstree-clicked') || el.getAttribute('aria-selected') === 'true' ||
        (!!el.closest('li') && el.closest('li').getAttribute('aria-selected') === 'true');
      const fp = await waitFor(firstParcel, 10000, 300, 'thửa trên cây').catch(() => null);
      if (!fp) throw new Error('Cây "Thửa đất và tài sản" của đơn chưa có thửa của hồ sơ – tool không sửa thửa');
      for (let k = 0; k < 2 && !picked(fp.a); k++) { click(fp.a); await waitFor(() => picked(fp.a), 3000, 100, 'chọn thửa').catch(() => null); }
      let sua = qa('#btnSuaTaiSan', m).find(vis) || null;
      if (!sua) {
        const tree = treeOf();
        const box = (tree && tree.closest('fieldset, .panel, .box, .card')) || m;
        const bs = qa('button, a', box).filter((b) => vis(b) && /^sua$/.test(fold(b.textContent)));
        sua = bs.length === 1 ? bs[0] : null;
      }
      if (!sua) throw new Error('Không thấy (đúng một) nút "Sửa" của khối Thửa đất');
      if (openJc()) throw new Error('Trang đang hiện hộp – tool không bấm "Sửa"');
      click(sua);
      const thuaWin = () => {
        const x = topModal('mdlChiTietTaiSan-');
        if (x && x !== m) return x;
        return qa('.modal').filter((y) => vis(y) && y !== m && !y.matches(QT) && q('input[name="soThuTuThua"]', y)).pop() || null;
      };
      const r1 = await waitFor(() => { const j = openJc(); if (j) return { j }; const pm = thuaWin(); return pm ? { pm } : null; }, 15000, 200, 'cửa sổ thửa đất').catch(() => null);
      if (!r1) throw new Error('Bấm "Sửa" rồi mà chưa thấy cửa sổ thửa đất');
      if (r1.j) { const i = jcInfo(r1.j); throw new Error(`Bấm "Sửa" thửa, trang hiện hộp lạ "${i.title} – ${i.text}" – kiểm tra tay`); }
      const pm = r1.pm;
      const sv = (n) => norm((q(`input[name="${n}"]`, pm) || {}).value);
      await waitFor(() => sv('soThuTuThua') && sv('soHieuToBanDo'), 10000, 200, 'Số thửa / Số tờ').catch(() => null);
      const nThua = sv('soThuTuThua'), nTo = sv('soHieuToBanDo');
      if (!nThua || !nTo) throw new Error('Cửa sổ thửa đất chưa hiện Số thửa / Số tờ (cửa sổ thêm mới?) – tool không bấm Lưu');
      if (idN(nThua) !== idN(fp.t.thua) || idN(nTo) !== idN(fp.t.to))
        throw new Error(`Cửa sổ thửa đang mở là thửa ${nThua} tờ ${nTo}, không phải thửa ${fp.t.thua} tờ ${fp.t.to} vừa chọn – tool không bấm Lưu`);
      await clickSettle(must(byText(pm, 'button, a.btn', 'Lưu'), 'nút Lưu cửa sổ thửa'), () => !vis(pm) && vis(m), 'Lưu cửa sổ thửa', notices, { timeout: 30000, root: pm });
      log.push(`Sửa thửa ${nThua} tờ ${nTo} → Lưu (không đổi gì)`);
      // 4. Lưu thông tin đăng ký – phải thấy "Cập nhật đơn đăng ký thành công"
      await clickSettle(must(q('#btnLuuDangKyThongTinDangKy', m), 'nút Lưu thông tin đăng ký'), null, 'Lưu thông tin đăng ký', notices,
        { timeout: 90000, okRe: /(cap nhat|luu) (don|thong tin) dang ky thanh cong/, root: m });
      log.push('Lưu thông tin đăng ký: trang báo thành công');
      // 5. Đóng cửa sổ đơn (KHÔNG Hoàn tất) → về Quy trình xử lý
      await clickSettle(must(byText(m, 'button, a.btn', 'Đóng'), 'nút Đóng cửa sổ đơn'), () => !vis(m) && vis(q(QT)), 'Đóng cửa sổ đơn', notices, { timeout: 20000 });
      notices.forEach((n) => log.push('Thông báo: ' + n.title + ' – ' + String(n.text || '').slice(0, 150)));
      await sleep(600);
      const ticks = await ensureTicks(['NhapDangKy'], log);
      return { notices, ticks, thua: parcelKey(fp.t.thua, fp.t.to) };
    },

    // ---------- Giấy tờ đính kèm ----------
    // Giấy tờ đính kèm (video «Bước 4», tiện ích 1.22.3): ĐƠN ĐĂNG KÝ / GIẤY TỜ / THÔNG BÁO THỬA tờ_thửa – mỗi tên đúng 1 dòng
    // (gõ «Tên tài liệu muốn thêm» → «+»), tải file đã ký số lên dòng chưa có tập tin, tích «Giấy tờ gửi về một cửa», chọn tất cả
    // (như Việt Yên) → bấm «Cập nhật» MỘT lần → chờ «Cập nhật thành công!» (ít nhất 2 phút, 12 giây mỗi dòng) → Đóng → tích «Đã xử lý».
    // Vừa mở từ Quy trình (a.fresh) mà đã đủ dòng + tập tin + một cửa → lần trước đã lưu, chỉ Đóng.
    // Trang báo tập tin chưa ký số → Đồng ý, đóng cửa sổ (trang không lưu) → lỗi «CHUA_LUU:» (không khoá TB).
    async B_giayTo(a, log) {
      const m = must(q('#mdlRemoteForm'), 'popup Giấy tờ');
      const grid = () => gridOf(m, /^ten (giay to|tai lieu)\b/);
      const rowsOf = () => { const g = grid(); return g ? g.rows : qa('table tbody tr', m).filter((r) => r.cells.length > 5); };
      const named = (n) => {
        const g = grid(); const iName = g ? g.col(/^ten (giay to|tai lieu)\b/) : -1;
        return rowsOf().filter((r) => (iName >= 0 ? [r.cells[iName]] : [...r.cells].slice(0, 4)).some((c) => c && sameName(cellVal(c), n)));
      };
      const rowByName = (n) => {
        const rs = named(n);
        if (rs.length > 1) throw new Error(`Bảng giấy tờ có ${rs.length} dòng «${n}» – app không đoán, bạn xoá bớt dòng thừa`);
        return rs[0] || null;
      };
      const fileOf = (r) => {
        if (!r) return false;
        const x = q('input[name="tepDinhKem"]', r);
        return !!(x && x.value) || qa('[id^="btnReviewFile"], [id^="btnDeleteFile"]', r).some(vis);
      };
      const motCol = () => { const g = grid(); return g ? g.col(/gui ve mot cua/) : -1; };
      const mcOf = (r) => {
        if (!r) return null;
        const i = motCol();
        if (i >= 0 && r.cells[i]) return q('input[type="checkbox"]', r.cells[i]);
        return q('input[name="dongBoLenMotCua"]', r);
      };
      const kyOf = (r) => {
        const g = grid(); const i = g ? g.col(/^da ky so\b/) : -1;
        const cb = i >= 0 && r && r.cells[i] ? q('input[type="checkbox"]', r.cells[i]) : null;
        return cb ? cb.checked : null;
      };
      const rowOk = (d) => {
        const rs = named(d.name);
        if (rs.length !== 1 || !fileOf(rs[0])) return false;
        if (!d.motCua) return true;
        const mc = mcOf(rs[0]);
        return mc ? mc.checked : motCol() < 0;
      };
      const complete = () => a.docs.every(rowOk);
      const finish = async () => {
        await closeWin(m, 'cửa sổ Giấy tờ đính kèm');
        await waitFor(() => !vis(m) && vis(q(QT)), 15000, 200, 'quay về Quy trình xử lý');
        await sleep(500);
        return await ensureTicks(['GiayToDinhKem'], log);
      };
      // tập tin chưa ký số: Đồng ý hộp 1 nút → đóng cửa sổ (trang không lưu) → lỗi không khoá TB
      const kySo = async (j, when) => {
        const one = jcSole(j);
        if (!one) throw new Error(`Giấy tờ đính kèm: trang báo tập tin chưa được ký số ${when} – hộp có câu hỏi / nhiều nút, app không tự bấm – kiểm tra tay`);
        click(one);
        await waitFor(() => !openJc(), 5000, 100, 'đóng hộp ký số').catch(() => null);
        const bad = [];
        for (const d of a.docs) { try { if (kyOf(rowByName(d.name)) === false) bad.push(d.name); } catch (e) { /* trùng dòng: bỏ qua khi liệt kê */ } }
        try { await closeWin(m, 'cửa sổ Giấy tờ đính kèm'); }
        catch (e) { throw new Error(`Giấy tờ đính kèm: trang báo tập tin chưa được ký số ${when}, app chưa đóng được cửa sổ (${e.message}) – kiểm tra tay`); }
        throw new Error(`CHUA_LUU: Tập tin ${bad.length ? 'dòng ' + bad.join(', ') + ' ' : ''}chưa được ký số (trang báo ${when}, không lưu) – app đã đóng cửa sổ Giấy tờ đính kèm; ký số file rồi chạy lại`);
      };
      await waitIdle(m, 'tải Giấy tờ đính kèm');
      // đọc bảng tới khi 2 lần liền giống nhau (bảng nạp chậm → tưởng thiếu dòng → thêm trùng)
      {
        const t0 = Date.now(); let prev = null;
        for (;;) {
          const rs = rowsOf();
          const sg = rs.length + '#' + rs.map((r) => norm(r.textContent).slice(0, 80) + ':' + (fileOf(r) ? 1 : 0)).join('|');
          if (sg === prev && !busy(m)) break;
          prev = sg;
          if (Date.now() - t0 > 20000) break;
          await sleep(700);
        }
      }
      for (const d of a.docs) rowByName(d.name);           // trùng tên → dừng trước khi đụng vào bảng
      // (dòng có «Đã ký số» bỏ trống → chưa coi là xong: làm tiếp, «Cập nhật» sẽ cho trang báo chưa ký số nếu đúng là chưa ký)
      if (a.fresh && complete() && a.docs.every((d) => kyOf(rowByName(d.name)) !== false)) {
        log.push('Mở ra đã đủ dòng, đủ tập tin, đã tích «gửi về một cửa» – đã lưu từ trước, chỉ Đóng');
        return { already: true, ticks: await finish() };
      }
      for (const d of a.docs) {
        // 1. thêm dòng còn thiếu: gõ tên → «+» (chưa thấy dòng thì không bấm lại, tránh thêm trùng)
        if (!rowByName(d.name)) {
          await waitIdle(m, 'trước khi thêm ' + d.name);
          setVal(must(q('#txtFileName', m), 'ô Tên tài liệu'), d.name, { blur: false });
          await sleep(400);
          click(must(q('#btnNewFile', m), 'nút + Thêm tài liệu'));
          const rr = await waitFor(() => { const al = takeAlert(); if (al) return { al }; const x = rowByName(d.name); return x ? { x } : null; }, 15000, 200, 'dòng giấy tờ ' + d.name);
          if (rr.al) throw new Error(`Trang báo lỗi khi thêm dòng ${d.name}: ${rr.al}`);
          await waitIdle(m, 'sau khi thêm ' + d.name);
          await sleep(800);
          log.push('Thêm dòng giấy tờ ' + d.name);
        }
        // 2. tải file đã ký số lên dòng chưa có tập tin (dòng đã có tập tin: giữ nguyên, không xoá tệp)
        if (!fileOf(rowByName(d.name))) {
          let fi = q('input[type="file"]', rowByName(d.name));
          if (!fi) { const all = qa('input[type="file"]', m); if (all.length === 1) fi = all[0]; }
          must(fi, 'ô chọn file dòng ' + d.name);
          const dtf = new DataTransfer(); dtf.items.add(b64File(d)); fi.files = dtf.files;
          fi.dispatchEvent(new Event('change', { bubbles: true }));
          const up = await waitFor(() => { const al = takeAlert(); if (al) return { al }; const j = openJc(); if (j) return { j }; return fileOf(rowByName(d.name)) ? { ok: true } : null; }, 120000, 400, 'tải lên ' + d.fileName);
          if (up.al) throw new Error(`Trang báo lỗi khi tải ${d.fileName}: ${up.al}`);
          if (up.j) {
            const i = jcInfo(up.j);
            if (KY_SO.test(fold(i.title + ' ' + i.text))) await kySo(up.j, 'khi tải lên ' + d.name);
            if (isErrorNotice(i)) throw new Error(`Tải lên ${d.fileName}: ${i.title} – ${i.text}`);
            log.push(`Thông báo khi tải ${d.name}: ${i.title} – ${i.text}`);
            await jcClick(up.j, 'ok');
            await waitFor(() => fileOf(rowByName(d.name)), 60000, 400, 'tải lên ' + d.fileName);
          }
          log.push(`Đã tải lên ${d.name}: ${d.fileName}`);
          if (kyOf(rowByName(d.name)) === false) log.push(`⚠ Cột «Đã ký số» dòng ${d.name} chưa tích – xem file đã ký số chưa`);
        }
        // 3. tích «Giấy tờ gửi về một cửa»
        if (d.motCua) {
          const mc = mcOf(rowByName(d.name));
          if (!mc) { if (motCol() >= 0) throw new Error(`Dòng «${d.name}» không có ô «Giấy tờ gửi về một cửa»`); }
          else if (!mc.checked) {
            if (mc.disabled) throw new Error(`Ô «Giấy tờ gửi về một cửa» dòng «${d.name}» đang bị khoá`);
            click(mc);
            await waitFor(() => { const y = mcOf(rowByName(d.name)); return !!(y && y.checked); }, 3000, 100, '«Giấy tờ gửi về một cửa» ' + d.name);
            log.push('Tích «Giấy tờ gửi về một cửa»: ' + d.name);
          }
        }
      }
      // 4. kiểm đủ rồi mới Cập nhật
      await waitIdle(m, 'trước khi Cập nhật');
      await sleep(DELAY);
      const lack = a.docs.filter((d) => !rowOk(d)).map((d) => d.name);
      if (lack.length) throw new Error('Bảng giấy tờ chưa đủ dòng / tập tin / ô «gửi về một cửa»: ' + lack.join(', ') + ' – app không bấm «Cập nhật»');
      { const j0 = openJc(); if (j0) { const i = jcInfo(j0); throw new Error(`Giấy tờ đính kèm: trang đang hiện hộp "${i.title} – ${i.text}" – app không bấm «Cập nhật»`); } }
      // chọn tất cả (như Việt Yên)
      const sa = q('thead input[name="selectAll"]', m);
      if (sa && vis(sa)) {
        const allSel = () => rowsOf().length > 0 && rowsOf().every((r) => r.classList.contains('selected'));
        if (!allSel()) {
          if (sa.checked) { click(sa); await sleep(400); }
          click(sa);
          await waitFor(allSel, 6000, 150, 'chọn tất cả giấy tờ').catch(() => log.push('⚠ Chưa thấy các dòng giấy tờ được chọn – vẫn bấm Cập nhật'));
        }
      }
      // 5. Cập nhật – MỘT lần
      const cap = must(qa('#btnUpdateAttactFile', m).find(vis) || btnOne(m, /^cap nhat$/), 'nút Cập nhật');
      const lim = Math.max(120000, 12000 * a.docs.length);
      const nhap = () => { const rs = rowsOf(); return rs.length > 0 && rs.every((r) => /Nhập thông tin/.test(r.textContent)); };
      const nhap0 = nhap();
      const notices = [];
      const seen = new Set(toastEls());
      click(cap);
      const t0 = Date.now(); let ok = '';
      while (!ok) {
        await sleep(500);
        const j = openJc();
        if (j) {
          const i = jcInfo(j); const f = fold(i.title + ' ' + i.text);
          if (KY_SO.test(f)) await kySo(j, 'khi Cập nhật');
          notices.push(i);
          const one = jcSole(j);
          if (one && /thanh cong/.test(f) && !ERR_W.test(f)) { click(one); await waitFor(() => !openJc(), 8000, 100, 'đóng hộp thành công').catch(() => null); ok = 'hộp thành công'; break; }
          if (isErrorNotice(i) || ERR_W.test(f)) throw new Error(`Cập nhật Giấy tờ đính kèm: hệ thống báo "${i.title} – ${i.text}"${errHint(i)} (app không bấm lại)`);
          throw new Error(`Cập nhật Giấy tờ đính kèm: trang hiện hộp lạ "${i.title} – ${i.text}" – app không bấm, kiểm tra tay`);
        }
        for (const x of newToasts(seen)) {
          notices.push(x);
          if (toastBad(x)) throw new Error(`Cập nhật Giấy tờ đính kèm: trang báo "${x.text}" (app không bấm lại)`);
          if (toastOk(x) && /cap nhat thanh cong/.test(fold(x.text))) ok = '«Cập nhật thành công!»';
        }
        if (ok) break;
        if (!nhap0 && vis(m) && !busy(m) && nhap()) { ok = 'các dòng đã có «Nhập thông tin»'; break; }   // dấu hiệu đã lưu kiểu Việt Yên
        if (!vis(m) && !busy(document)) throw new Error('Cửa sổ Giấy tờ đính kèm đã đóng mà chưa thấy «Cập nhật thành công!» – kiểm tra tay (app không bấm lại)');
        if (Date.now() - t0 > lim) throw new Error(`Hết thời gian chờ: ${Math.round(lim / 60000)} phút chưa thấy «Cập nhật thành công!» Giấy tờ đính kèm – xem trên VBDLIS (app không bấm lại)`);
      }
      log.push(`Cập nhật giấy tờ – ${ok}` + (notices.length ? ' – ' + notices.map((n) => (n.title ? n.title + ': ' : '') + String(n.text || '').slice(0, 120)).join(' | ') : ''));
      if (vis(m)) {
        await waitIdle(m, 'sau Cập nhật');
        const miss = a.docs.filter((d) => !fileOf(rowByName(d.name))).map((d) => d.name);
        if (miss.length) throw new Error('Sau Cập nhật giấy tờ chưa có tệp: ' + miss.join(', '));
      }
      return { notices, ticks: await finish() };
    },

    // ================= Giai đoạn 2: Chuyên viên hoàn tất hồ sơ (bước 4) =================
    // Ô «Đã xử lý» của 1 tác vụ trong Quy trình xử lý (để không bấm lại tác vụ đã làm, vd Kết ISO)
    async QT_ticked(a, log) {
      const m = await waitFor(() => { const x = q(QT); return vis(x) ? x : null; }, 15000, 200, 'popup Quy trình xử lý');
      const cb = q(`input[type="checkbox"][data-actioncode="${a.code}"]`, m);
      return { found: !!cb, checked: !!(cb && cb.checked) };
    },

    // CHỈ ĐỌC màn hình đang mở (chạy lẻ theo màn hình như tiện ích): Quy trình xử lý (mã + ô Đã xử lý, đọc 2 lần cách
    // 0,7 giây cho chắc đã tải xong), cửa sổ tác vụ đang mở trên Quy trình, dòng hồ sơ đang chọn trong danh sách.
    async SCR_detect(a, log) {
      const R = '#mdlRemoteForm';
      const readQt = () => {
        const m = q(QT);
        if (!vis(m)) return null;
        return qa('input[type="checkbox"][data-actioncode]', m).map((cb) => {
          const tr = cb.closest('tr');
          return { code: cb.getAttribute('data-actioncode') || '', name: norm(tr && tr.cells[1] && tr.cells[1].textContent).slice(0, 120), checked: !!cb.checked };
        });
      };
      let t1 = readQt(), settled = false;
      for (let i = 0; i < 8 && t1; i++) {
        await sleep(700);
        const t2 = readQt();
        if (t2 && JSON.stringify(t1) === JSON.stringify(t2)) { settled = true; break; }
        t1 = t2;
      }
      const out = { url: location.href, qt: t1 ? { tasks: t1, settled } : null, win: '', winTitle: '', maDon: '',
                    row: null, selCount: 0, rowCount: 0, jc: null, busy: busy() };
      const r = q(R);
      if (vis(r)) {
        const has = (s) => vis(q(s, r));
        const tt0 = qa('.modal-title, .modal-header h4, .modal-header h3', r).find(vis);
        const lk = has('#btnAddHoSoQuet') || (!!q('#btnAddHoSoQuet', r) && /lưu kho hồ sơ quét/i.test(norm(tt0 && tt0.textContent)));
        out.win = has('#btnCapNhatDuLieuPhapLy') ? 'CapNhatDuLieuPhapLy' : lk ? 'LuuKhoHoSoQuet'
          : has('#btnLuuKetISO') ? 'KetISO' : has('#btnLuuTraHoSo') ? 'TraHoSo'
          : (has('#btnThemTaiSan') && q('input[name="maDon"]', r)) ? 'NhapDangKy'
          : (has('#txtFileName') && has('#btnNewFile')) ? 'GiayToDinhKem' : 'khac';
        const tt = qa('.modal-title, .modal-header h4, .modal-header h3', r).find(vis);
        out.winTitle = norm(tt && tt.textContent).slice(0, 120);
        const md = q('input[name="maDon"]', r);
        out.maDon = md ? norm(md.value) : '';
      }
      const t = q('#tblTraCuuHoSoTiepNhan');
      if (t) {
        const trs = qa('tbody tr', t).filter((x) => x.cells.length > 1);
        out.rowCount = trs.length;
        const sel = trs.filter((x) => x.classList.contains('selected'));
        out.selCount = sel.length;
        if (sel.length === 1) {
          let d = null;
          try { const $ = J(); if ($ && $.fn.dataTable && $.fn.dataTable.isDataTable(t)) d = $(t).DataTable().row(sel[0]).data(); } catch (e) { d = null; }
          out.row = { soBN: norm(d && d.soBienNhan), state: norm((d && (d.StateName || (d.state && d.state.State))) || ''),
                      stateTitle: norm(d && d.state && d.state.Title), text: norm(sel[0].textContent).slice(0, 600), data: flatData(d) };
        }
      }
      // trang Cập nhật hồ sơ (sau Lưu hồ sơ ở Tiếp nhận): số biên nhận nằm trong ô của trang
      { const sb = q('input[name="soBienNhan"]'); out.pageSBN = (/CapNhatHoSo/i.test(location.href) && sb) ? norm(sb.value).replace(/\D/g, '') : ''; }
      const j = openJc(); if (j) out.jc = jcInfo(j);
      return out;
    },

    // Đóng cửa sổ tác vụ đang mở (không lưu) – về lại Quy trình xử lý. Hiện hộp hỏi → để người dùng trả lời.
    async W_closeRemote(a, log) {
      const R = q('#mdlRemoteForm');
      if (!vis(R)) return { closed: false };
      const btn = byText(R, 'button, a.btn', 'Đóng') || qa('.close, [data-dismiss="modal"]', R).find(vis);
      click(must(btn, 'nút Đóng cửa sổ tác vụ'));
      await waitFor(() => !vis(q('#mdlRemoteForm')) || openJc(), 15000, 200, 'đóng cửa sổ tác vụ');
      const j = openJc();
      if (j) { const i = jcInfo(j); throw new Error(`Đóng cửa sổ tác vụ hiện hộp "${i.title} – ${i.text}" – trả lời tay rồi bấm lại`); }
      await sleep(DELAY);
      log.push('Đã đóng cửa sổ tác vụ');
      return { closed: true };
    },

    async HT_openTask(a, log) {
      const m = must(q(QT), 'popup Quy trình xử lý');
      // tiện ích 1.22.3 / video «Bước 4»: tác vụ pháp lý, lưu kho tích «Đã xử lý» TRƯỚC rồi mới «Xử lý tác vụ» (Kết ISO thì không)
      if (a.tickFirst) await ensureTicks([a.code], log);
      click(must(q(`a.btnXuLyTacVu[data-actioncode="${a.code}"]`, m), 'Xử lý tác vụ ' + a.code));
      const R = '#mdlRemoteForm';
      const marker = { CapNhatDuLieuPhapLy: '#btnCapNhatDuLieuPhapLy', LuuKhoHoSoQuet: '#btnAddHoSoQuet', KetISO: '#btnLuuKetISO', TraHoSo: '#btnLuuTraHoSo' }[a.code];
      const ready = a.code === 'LuuKhoHoSoQuet'
        ? () => vis(q(R)) && (!!q(marker, q(R)) || !!q('#lstDonDangKy', q(R)))
        : () => vis(q(R)) && vis(q(marker, q(R)));
      await waitFor(ready, 30000, 300, 'popup ' + a.code);
      await waitIdle(q(R), 'tải popup ' + a.code);
      await sleep(DELAY);
      return {};
    },

    // Cập nhật dữ liệu pháp lý (như tiện ích 1.22.3): Thực hiện → Đồng ý câu hỏi → chờ tới 180 giây báo thành công / cửa sổ đóng.
    // Trang báo "Không thể cập nhật dữ liệu pháp lý" / "chưa đáp ứng nhóm N" / "không có … để cập nhật" bằng hộp 1 nút
    // → Đồng ý, đóng cửa sổ, tích Đã xử lý, ghi chú rồi làm tiếp (plNone của tiện ích)
    async HT_phapLy(a, log) {
      const m = must(q('#mdlRemoteForm'), 'popup Cập nhật dữ liệu pháp lý');
      const ngay = q('input[name="ngayGioCapNhatDuLieuPhapLy"]', m);
      if (ngay && !ngay.value) throw new Error('Ô Ngày giờ cập nhật dữ liệu pháp lý đang trống');
      const PL_HOAN = /khong the cap nhat du lieu phap ly|chua dap ung nhom \d|khong co .{0,40}(de|can) cap nhat/;
      const BAD = /loi|khong thanh cong|that bai|vui long|chua chon|khong the|khong duoc|khong co/;
      const jcAll = (j) => { const i = jcInfo(j); return fold(i.title + ' ' + i.text); };
      const why = (f) => {
        const g = f.match(/chua dap ung nhom (\d+)/);
        if (g) return 'chưa đáp ứng nhóm ' + g[1];
        if (/ma dinh danh/.test(f)) return 'không có mã định danh cá nhân';
        if (/khong co .{0,40}(de|can) cap nhat/.test(f)) return 'không có gì để cập nhật';
        return 'không thể cập nhật';
      };
      const notices = [];
      const stray = (where) => { const j = openJc(); if (!j) return; const i = jcInfo(j); throw new Error(`Cập nhật dữ liệu pháp lý: ${where} trang hiện hộp lạ "${i.title} – ${i.text}" – kiểm tra tay`); };
      const plNothing = async (j) => {
        const f = jcAll(j);
        const one = jcSole(j);
        if (!one) throw new Error('Cập nhật dữ liệu pháp lý: trang báo không cập nhật được nhưng hộp có câu hỏi / nhiều nút – kiểm tra tay');
        click(one);
        await waitFor(() => !openJc(), 8000, 100, 'đóng hộp thoại');
        await sleep(DELAY);
        if (vis(m)) {
          const x = byText(m, 'button, a.btn', 'Đóng') || byText(m, 'button, a.btn', 'Thoát') ||
            qa('.close, [data-dismiss="modal"]', m).find(vis) || qa('button, a', m).find((b) => vis(b) && /^[×x]$/.test(norm(b.textContent)));
          let shut = false;
          if (x) { click(x); shut = await waitFor(() => !vis(m) || openJc(), 15000, 200, '').then(() => true, () => false); }
          stray('khi đóng cửa sổ,');
          if (!shut && vis(m)) throw new Error('Cập nhật dữ liệu pháp lý: trang báo không cập nhật được, đã Đồng ý nhưng chưa đóng được cửa sổ – '
            + 'bạn bấm «Đóng» giúp, tích «Đã xử lý» tác vụ này rồi chọn «Đã kiểm»');
        }
        await waitFor(() => (!vis(m) && vis(q(QT))) || openJc(), 15000, 200, 'quay về Quy trình xử lý');
        stray('khi về Quy trình xử lý,');
        await sleep(600);
        const ticks = await ensureTicks(['CapNhatDuLieuPhapLy'], log);
        // không chép chữ của hộp (có thể có họ tên, số giấy tờ) – chỉ ghi lý do chung
        const note = `Cập nhật dữ liệu pháp lý: trang báo "Không thể cập nhật" (${why(f)}) – đã Đồng ý, đóng cửa sổ, tích Đã xử lý, làm tiếp`;
        log.push(note);
        return { notices: [], ticks, nothing: true, note };
      };
      { const j0 = openJc(); if (j0) { if (PL_HOAN.test(jcAll(j0))) return await plNothing(j0); stray('trước khi bấm Thực hiện,'); } }
      const seen = new Set(toastEls());
      click(must(q('#btnCapNhatDuLieuPhapLy', m), 'nút Thực hiện'));
      const t0 = Date.now();
      let answered = false, okToast = false, done = false;
      while (Date.now() - t0 < 180000) {
        const j = openJc();
        if (j) {
          const info = jcInfo(j); const f = fold(info.title + ' ' + info.text); const bad = BAD.test(f);
          if (PL_HOAN.test(f)) return await plNothing(j);
          const yes = jcBtns(j).find((b) => /^dong y$/.test(fold(b.textContent)));
          if (!answered && yes && !bad && (/phap ly|cap nhat/.test(f) || /\?/.test(info.title + ' ' + info.text))) {
            notices.push(info); click(yes); answered = true; await sleep(800); continue;
          }
          const one = jcSole(j);
          if (one && !bad && /thanh cong/.test(f)) {
            notices.push(info); click(one);
            await waitFor(() => !openJc(), 8000, 100, 'đóng hộp thoại').catch(() => null);
            okToast = true; done = true; break;
          }
          if (answered && !bad) { await sleep(500); continue; }
          notices.push(info);
          if (bad || isErrorNotice(info)) { await jcClick(j, 'ok').catch(() => {}); throw new Error(`Cập nhật dữ liệu pháp lý: hệ thống báo "${info.title} – ${info.text}"${errHint(info)}`); }
          throw new Error(`Cập nhật dữ liệu pháp lý: trang hiện hộp lạ "${info.title} – ${info.text}" – tool không bấm, kiểm tra tay`);
        }
        for (const x of newToasts(seen)) {
          notices.push(x);
          if (toastBad(x)) throw new Error(`Cập nhật dữ liệu pháp lý: trang báo "${x.text}"${errHint({ title: '', text: x.text })}`);
          if (toastOk(x) && /phap ly/.test(fold(x.text))) okToast = true;
        }
        if (okToast) { done = true; break; }
        if (!vis(m) && vis(q(QT)) && !busy(document) && Date.now() - t0 > 1500) { done = true; break; }
        await sleep(400);
      }
      if (!done) {
        const jx = openJc(); const ix = jx && jcInfo(jx);
        throw new Error('Hết thời gian chờ: Cập nhật dữ liệu pháp lý (180 giây chưa thấy báo thành công)'
          + (ix ? ` – trang đang hiện hộp "${ix.title} – ${String(ix.text || '').slice(0, 150)}"` : '') + ' – xem trên VBDLIS');
      }
      const back = await waitFor(() => !vis(m) && vis(q(QT)), 20000, 300, '').then(() => true, () => false);
      if (!back) {
        stray('sau khi cập nhật,');
        const x = vis(m) && (byText(m, 'button, a.btn', 'Đóng') || qa('.close, [data-dismiss="modal"]', m).find(vis));
        if (x) click(x);
        await waitFor(() => (!vis(m) && vis(q(QT))) || openJc(), 15000, 200, 'quay về Quy trình xử lý');
        stray('khi đóng cửa sổ,');
      }
      notices.forEach((n) => log.push('Thông báo: ' + n.title + ' – ' + String(n.text || '').slice(0, 150)));
      await sleep(600);
      return { notices, ticks: await ensureTicks(['CapNhatDuLieuPhapLy'], log), ok: okToast };
    },

    // Lưu kho hồ sơ quét (video «Bước 4», tiện ích 1.22.3): chọn đơn đúng số biên nhận (như Việt Yên) → Lưu kho đã có hồ sơ quét thì:
    // ô «Đã xử lý» đã tích TỪ TRƯỚC lần mở này (a.wasTicked) → coi là xong, chỉ Đóng; chưa tích → dừng (không thêm hồ sơ quét thứ hai).
    // Chưa có: «+» → «Chọn tập tin» → tích đúng các dòng ĐƠN ĐĂNG KÝ / GIẤY TỜ / THÔNG BÁO THỬA còn thiếu → «Chọn» → «Chỉnh sửa» từng
    // dòng đặt Loại giấy tờ (không ghi đè Mô tả / Tên giấy tờ) → Lưu → «Cập nhật» MỘT lần → chờ hồ sơ quét mới / «Cập nhật thành công!»
    // → đóng các cửa sổ (con trước) → tích «Đã xử lý».
    async HT_luuKho(a, log) {
      const m = must(q('#mdlRemoteForm'), 'popup Lưu kho hồ sơ quét');
      const modalOf = (sel) => { const x = qa(sel).find(vis); const w = x && x.closest('.modal'); return w && w !== m && vis(w) ? w : null; };
      const hsqWin = () => topModal('mdlAddHoSoQuet-') || modalOf('#btnCapNhatHoSoQuet');
      const chonWin = () => topModal('mdlChonFileHoSoQuet-') || modalOf('#btnChonFileHoSoQuet');
      const ttWin = () => topModal('mdlChiTietHoSoQuet-') || modalOf('#btnLuuHoSoQuet');
      const recs = () => qa('#lstHoSoQuet .hosoquet-item', m).length;
      const reEsc = (s) => s.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
      // dòng của giấy tờ: ô ghi đúng tên dòng (ĐƠN ĐĂNG KÝ …) hoặc tên tập tin đã tải lên (DDK.pdf, DDK_signed.pdf …)
      const stemRe = a.docs.map((d) => { const s = fold(d.stem || ''); return s.length >= 2 ? new RegExp('^' + reEsc(s) + '([_. -]|$)') : null; });
      const wordIn = (t, n) => new RegExp('(^|[^a-z0-9_])' + reEsc(fold(n)) + '($|[^a-z0-9_])').test(t);
      // bảng «Danh sách tập tin» của cửa sổ Hồ sơ quét: { tr, vals (chữ các ô trừ Loại / Chức năng), loai (null: không có cột), edit }
      const hsqRows = () => {
        const w = hsqWin();
        if (!w) return null;
        const g = gridOf(w, /^loai ho so quet\b/) || gridOf(w, /^(mo ta|ten giay to)\b/);
        const trs = g ? g.rows : qa('#tbDanhSachFile tbody tr', w).filter((r) => vis(r) && r.cells.length > 3);
        const iLoai = g ? g.col(/^loai ho so quet\b/) : -1;
        const iFn = g ? g.col(/^chuc nang\b/) : -1;
        return trs.map((tr) => {
          const cs = [...tr.cells];
          const vals = cs.filter((_, i) => i !== iLoai && i !== iFn).map(cellVal).filter(Boolean);
          const lc = iLoai >= 0 ? cs[iLoai] : null;
          const sl = lc && q('select', lc);
          const loai = !lc ? null : sl ? norm((sl.options[sl.selectedIndex] || {}).text || '') : cellVal(lc);
          return { tr, vals, txt: fold(vals.join(' | ')), loai, edit: btnOne(tr, /^chinh sua$/) };
        });
      };
      const docsOfRow = (r) => {
        let ds = a.docs.filter((d, k) => r.vals.some((v) => sameName(v, d.name) || (stemRe[k] && stemRe[k].test(fold(v)))));
        if (!ds.length) ds = a.docs.filter((d) => wordIn(r.txt, d.name));
        return ds;
      };
      const rowsFor = (d) => (hsqRows() || []).filter((r) => docsOfRow(r).includes(d));
      const loaiOk = (r, d) => r.loai === null || sameName(r.loai, d.loai);
      // cửa sổ «Chọn file hồ sơ quét»: { tr, name (Tên giấy tờ), chk (ô chọn của dòng) }
      const chonRows = () => {
        const w = chonWin();
        if (!w) return null;
        const g = gridOf(w, /^ten (giay to|tai lieu)\b/);
        if (!g) return qa('tbody tr', w).filter((x) => vis(x) && x.cells.length > 2 && q('input[type="checkbox"]', x)).map((tr) => ({ tr, name: cellVal(tr.cells[1]), chk: q('input[type="checkbox"]', tr) }));
        const iName = g.col(/^ten (giay to|tai lieu)\b/);
        const iKy = g.col(/^da ky so\b/);
        const iSel = g.hc.findIndex((h) => !!q('input[type="checkbox"]', h));
        return g.rows.map((tr) => {
          const cs = [...tr.cells];
          let chk = iSel >= 0 && cs[iSel] ? q('input[type="checkbox"]', cs[iSel]) : null;
          if (!chk) chk = cs.map((td, i) => (i !== iKy && i !== iName ? q('input[type="checkbox"]', td) : null)).find(Boolean) || null;
          return { tr, name: cellVal(cs[iName]), chk };
        });
      };
      const noDlg = (what) => { const j = openJc(); if (j) { const i = jcInfo(j); throw new Error(`Lưu kho hồ sơ quét: trang đang hiện hộp "${i.title} – ${i.text}" – app không bấm ${what}`); } };
      const finish = async () => {
        for (const [fn, what] of [[ttWin, 'cửa sổ Thông tin hồ sơ quét'], [chonWin, 'cửa sổ Chọn file hồ sơ quét'], [hsqWin, 'cửa sổ Hồ sơ quét'], [() => m, 'cửa sổ Lưu kho hồ sơ quét']]) {
          const w = fn();
          if (w && vis(w)) await closeWin(w, what);
        }
        await waitFor(() => !vis(m) && vis(q(QT)), 15000, 200, 'quay về Quy trình xử lý');
        await sleep(500);
        return await ensureTicks(['LuuKhoHoSoQuet'], log);
      };
      await waitIdle(m, 'tải Lưu kho hồ sơ quét');
      let recs0 = recs();
      if (hsqWin()) {
        log.push('Cửa sổ Hồ sơ quét đang mở sẵn – làm tiếp trên cửa sổ đó');
      } else {
        // 1. chọn đơn đăng ký đúng số biên nhận (như Việt Yên)
        const items = () => qa('#lstDonDangKy .dondangky-item', m).filter(vis);
        await waitFor(() => items().length > 0, 15000, 300, '').catch(() => null);
        const mine = items().filter((x) => hasSoBN(norm(x.textContent), a.soBN));
        if (items().length && !mine.length) throw new Error(`Danh sách đơn đăng ký của Lưu kho (${items().length} đơn) không có đơn số ${a.soBN} – kiểm tra tay`);
        if (mine.length > 1) throw new Error(`Danh sách đơn đăng ký của Lưu kho có ${mine.length} đơn số ${a.soBN} – app không đoán`);
        if (mine.length === 1 && !mine[0].classList.contains('selected')) {
          click(mine[0]);
          await waitFor(() => mine[0].classList.contains('selected'), 8000, 150, 'chọn đơn đăng ký');
          await waitIdle(m, 'tải thông tin đăng ký');
          await sleep(DELAY);
        }
        // 2. hồ sơ quét đã có (đọc tới khi 2 lần liền giống nhau)
        {
          const t0 = Date.now(); let prev = '';
          for (;;) {
            const list = q('#lstHoSoQuet', m); const tree = q('#treeThongTinDangKy', m);
            const ready = !!list && !!q('.empty, .hosoquet-item', list) && !(tree && q('.jstree-loading', tree)) && !busy(m);
            const sg = ready ? recs() + '#' + norm(list.textContent).length : '';
            if (sg && sg === prev) break;
            prev = sg;
            if (Date.now() - t0 > 30000) throw new Error('Hết thời gian chờ: cửa sổ Lưu kho hồ sơ quét chưa tải xong danh sách hồ sơ quét – chờ trang tải xong rồi chạy lại');
            await sleep(500);
          }
        }
        recs0 = recs();
        if (recs0 > 0) {
          const cb = q('input[type="checkbox"][data-actioncode="LuuKhoHoSoQuet"]', q(QT));
          const was = a.wasTicked != null ? !!a.wasTicked : !!(cb && cb.checked);
          if (was) {
            log.push(`Lưu kho đã có ${recs0} hồ sơ quét, ô «Đã xử lý» đã tích từ trước – coi là xong, chỉ Đóng`);
            return { already: true, ticks: await finish() };
          }
          throw new Error(`Lưu kho đã có ${recs0} hồ sơ quét mà ô «Đã xử lý» chưa tích trước khi app mở tác vụ – app không thêm hồ sơ quét thứ hai; `
            + 'bạn xem: đúng hồ sơ quét của TB thì để ô «Đã xử lý» đang tích (app vừa tích theo thứ tự video) rồi chạy lại; sai thì xoá tay hồ sơ quét đó, bỏ tích rồi chạy lại');
        }
        // 3. phải có thửa đất (như Việt Yên)
        const thua = () => qa('#treeThongTinDangKy li.jstree-node', m).map((l) => norm((l.querySelector(':scope > a') || l).textContent)).filter((t) => /^Thửa đất\s/.test(t));
        try { await waitFor(() => thua().length > 0, 15000, 300, 'thửa đất trong Thông tin đăng ký'); }
        catch (e) { return { noParcel: true }; }
        log.push('Thửa đất: ' + thua().map((t) => t.slice(0, 60)).join(' | '));
        // 4. «+» thêm hồ sơ quét (Lưu kho còn tải thông tin đăng ký → chờ nút hiện, tối đa 60 giây)
        const donList = () => { const it = items(); return `Danh sách đơn đăng ký: ${it.length} đơn, ${it.filter((x) => x.classList.contains('selected')).length} đang chọn`; };
        const plus = await waitFor(() => { const b = qa('#btnAddHoSoQuet', m).find(vis) || qa('#btnAddHoSoQuet').find(vis); return b || null; }, 60000, 300, '')
          .catch(() => { throw new Error(`Không thấy nút «+» của khung Thông tin hồ sơ quét sau 60 giây (${donList()}${q('#btnAddHoSoQuet') ? '; nút có mà đang ẩn' : ''})`); });
        noDlg('«+»');
        click(plus);
        await waitFor(() => hsqWin(), 40000, 200, 'cửa sổ Hồ sơ quét sau khi bấm «+» (' + donList() + ')');
        await waitIdle(hsqWin(), 'tải cửa sổ Hồ sơ quét');
        await sleep(DELAY);
        log.push('Bấm «+» – mở cửa sổ Hồ sơ quét');
      }
      // 5. cửa sổ «Thông tin hồ sơ quét» còn mở từ lần trước → đóng (không lưu), làm theo bảng
      if (ttWin()) { await closeWin(ttWin(), 'cửa sổ Thông tin hồ sơ quét'); log.push('Đóng cửa sổ Thông tin hồ sơ quét còn mở (không lưu)'); }
      // 6. «Chọn tập tin» → tích ĐÚNG các dòng còn thiếu (bỏ tích dòng khác) → «Chọn»
      for (const d of a.docs) { const n = rowsFor(d).length; if (n > 1) throw new Error(`Danh sách tập tin có ${n} dòng «${d.name}» – app không đoán, bạn xem`); }
      const miss = a.docs.filter((d) => !rowsFor(d).length);
      if (!miss.length) {
        if (chonWin()) await closeWin(chonWin(), 'cửa sổ Chọn file hồ sơ quét');
      } else {
        if (!chonWin()) {
          const w = hsqWin();
          const b = (w && qa('#btnOpenFormChonFileHoSoQuet', w).find(vis)) || btnOne(w, /^chon tap tin$/);
          noDlg('«Chọn tập tin»');
          click(must(b, 'nút «Chọn tập tin» của cửa sổ Hồ sơ quét'));
          await waitFor(() => chonWin(), 20000, 200, 'cửa sổ Chọn file hồ sơ quét');
        }
        await waitIdle(chonWin(), 'tải danh sách file');
        let rows = null;
        {
          const t0 = Date.now(); let prev = null;
          for (;;) {
            const rs = chonRows() || [];
            const sg = rs.length + '#' + rs.map((r) => fold(r.name) + ':' + (r.chk ? (r.chk.checked ? 1 : 0) : '-')).join('|');
            if (rs.length && sg === prev) { rows = rs; break; }
            prev = sg;
            if (Date.now() - t0 > 15000) { rows = rs; break; }
            await sleep(500);
          }
        }
        for (const d of miss) {
          const n = rows.filter((r) => sameName(r.name, d.name)).length;
          if (n !== 1) throw new Error(n ? `Cửa sổ Chọn file hồ sơ quét có ${n} dòng «${d.name}» – app không đoán, bạn xem`
            : `Cửa sổ Chọn file hồ sơ quét không có dòng «${d.name}» (Giấy tờ đính kèm chưa có dòng này?) – bạn xem`);
        }
        const on = (r) => miss.some((d) => sameName(r.name, d.name));
        for (const r of rows) {
          if (!r.chk) { if (on(r)) throw new Error(`Dòng «${r.name}» của cửa sổ Chọn file hồ sơ quét không có ô chọn`); continue; }
          if (r.chk.checked === on(r)) continue;
          if (r.chk.disabled) { if (on(r)) throw new Error(`Ô chọn của dòng «${r.name}» đang bị khoá`); continue; }
          click(r.chk);
        }
        await sleep(400);
        const wrong = (chonRows() || []).filter((r) => r.chk && !r.chk.disabled && r.chk.checked !== on(r));
        if (wrong.length) throw new Error('Chưa tích / bỏ tích được đúng các dòng ở cửa sổ Chọn file hồ sơ quét');
        const go = qa('#btnChonFileHoSoQuet', chonWin()).find(vis) || btnOne(chonWin(), /^chon$/);
        noDlg('«Chọn»');
        click(must(go, 'nút «Chọn» của cửa sổ Chọn file hồ sơ quét'));
        const rr = await waitFor(() => {
          const al = takeAlert(); if (al) return { al };
          const j = openJc(); if (j) return { j };
          return !chonWin() && miss.every((d) => rowsFor(d).length === 1) ? { ok: true } : null;
        }, 15000, 200, 'Danh sách tập tin có đủ dòng sau khi bấm «Chọn»');
        if (rr.al) throw new Error(`Bấm «Chọn», trang báo: ${rr.al}`);
        if (rr.j) { const i = jcInfo(rr.j); throw new Error(`Bấm «Chọn» (Chọn file hồ sơ quét), trang báo "${i.title} – ${i.text}" – kiểm tra tay`); }
        await waitIdle(hsqWin(), 'sau khi chọn tập tin');
        log.push('Chọn tập tin: ' + miss.map((d) => d.name).join(', '));
      }
      // 7. mỗi dòng: «Chỉnh sửa» → Loại giấy tờ (đúng rồi thì bỏ qua) → Lưu
      for (const d of a.docs) {
        const rs = rowsFor(d);
        if (rs.length !== 1) throw new Error(rs.length ? `Danh sách tập tin có ${rs.length} dòng «${d.name}» – app không đoán, bạn xem` : `Danh sách tập tin chưa có dòng «${d.name}»`);
        if (loaiOk(rs[0], d)) continue;
        noDlg('«Chỉnh sửa»');
        click(must(rs[0].edit, `nút «Chỉnh sửa» dòng «${d.name}»`));
        const w = await waitFor(() => ttWin(), 15000, 200, 'cửa sổ Thông tin hồ sơ quét');
        await waitIdle(w, 'tải Thông tin hồ sơ quét');
        await sleep(400);
        const sl = qa('select[name="loaiHoSoQuet"]', w).find((x) => vis(x) || (x.nextElementSibling && vis(x.nextElementSibling)))
          || qa('select', w).find((s) => [...s.options].some((o) => sameName(o.text, d.loai)));
        must(sl, 'ô Loại giấy tờ của cửa sổ Thông tin hồ sơ quét');
        if (!isOpt(sl, d.loai)) await sel2(sl, d.loai);
        await sleep(300);
        if (!isOpt(sl, d.loai)) throw new Error(`Chưa chọn được Loại giấy tờ «${d.loai}» cho dòng «${d.name}»`);
        const save = qa('#btnLuuHoSoQuet', w).find(vis) || btnOne(w, /^luu$/);
        click(must(save, 'nút Lưu của cửa sổ Thông tin hồ sơ quét'));
        const sv = await waitFor(() => { const al = takeAlert(); if (al) return { al }; const j = openJc(); if (j) return { j }; return !ttWin() ? { ok: true } : null; }, 15000, 200, 'đóng cửa sổ Thông tin hồ sơ quét sau Lưu');
        if (sv.al) throw new Error(`Lưu Thông tin hồ sơ quét (${d.name}), trang báo: ${sv.al}`);
        if (sv.j) { const i = jcInfo(sv.j); throw new Error(`Lưu Thông tin hồ sơ quét (${d.name}), trang báo "${i.title} – ${i.text}" – kiểm tra tay`); }
        await waitFor(() => { const x = rowsFor(d); return x.length === 1 && loaiOk(x[0], d); }, 10000, 200, `Loại giấy tờ «${d.loai}» ở dòng «${d.name}»`);
        log.push(`Loại giấy tờ: ${d.name} → ${d.loai}`);
      }
      // 8. kiểm bảng rồi «Cập nhật» MỘT lần
      await waitIdle(hsqWin(), 'trước khi Cập nhật hồ sơ quét');
      await sleep(DELAY);
      const rows = hsqRows() || [];
      const lack = a.docs.filter((d) => rowsFor(d).length !== 1).map((d) => d.name);
      if (lack.length) throw new Error(`Danh sách tập tin chưa đúng (${lack.join(', ')}) – app không bấm «Cập nhật»`);
      const odd = rows.filter((r) => docsOfRow(r).length !== 1);
      if (odd.length) throw new Error(`Danh sách tập tin có ${odd.length} dòng không phải giấy tờ bước 4 của TB – app không bấm «Cập nhật», bạn xem`);
      if (a.docs.some((d) => !loaiOk(rowsFor(d)[0], d))) throw new Error('Còn dòng chưa đúng Loại giấy tờ – app không bấm «Cập nhật»');
      // dòng còn hiện «Chọn tập tin» / «Tải lên» (chưa có file) → Giấy tờ đính kèm chưa có file của dòng đó
      const empty = a.docs.filter((d) => qa('[id="btnSelectFile"], [id="btnUploadFile"]', rowsFor(d)[0].tr).some(vis)).map((d) => d.name);
      if (empty.length) throw new Error(`Dòng ${empty.join(', ')} của Danh sách tập tin chưa có tập tin – app không bấm «Cập nhật», bạn xem Giấy tờ đính kèm`);
      noDlg('«Cập nhật»');
      const h = hsqWin();
      const cap = must(h && (qa('#btnCapNhatHoSoQuet', h).find(vis) || btnOne(h, /^cap nhat$/)), 'nút «Cập nhật» của cửa sổ Hồ sơ quét');
      const lim = Math.max(150000, 12000 * a.docs.length);
      const notices = [];
      const seen = new Set(toastEls());
      click(cap);
      const t0 = Date.now(); let okAt = 0, goneAt = 0;
      for (;;) {
        await sleep(500);
        const j = openJc();
        if (j) {
          const i = jcInfo(j); const f = fold(i.title + ' ' + i.text);
          notices.push(i);
          if (KY_SO.test(f)) throw new Error('Trang báo tập tin chưa được ký số khi Cập nhật hồ sơ quét – bạn xem (app không bấm lại)');
          const one = jcSole(j);
          if (one && /thanh cong/.test(f) && !ERR_W.test(f)) { click(one); okAt = okAt || Date.now(); await waitFor(() => !openJc(), 8000, 100, 'đóng hộp thành công').catch(() => null); continue; }
          if (isErrorNotice(i) || ERR_W.test(f)) throw new Error(`Cập nhật hồ sơ quét: hệ thống báo "${i.title} – ${i.text}"${errHint(i)} (app không bấm lại)`);
          throw new Error(`Cập nhật hồ sơ quét: trang hiện hộp lạ "${i.title} – ${i.text}" – app không bấm, kiểm tra tay`);
        }
        for (const x of newToasts(seen)) {
          notices.push(x);
          if (toastBad(x)) throw new Error(`Cập nhật hồ sơ quét: trang báo "${x.text}" (app không bấm lại)`);
          if (toastOk(x) && /cap nhat thanh cong/.test(fold(x.text))) okAt = okAt || Date.now();
        }
        const open = !!hsqWin();
        if (!open && (recs() > recs0 || okAt)) break;
        if (open && okAt && Date.now() - okAt > 5000) { await closeWin(hsqWin(), 'cửa sổ Hồ sơ quét'); continue; }   // báo thành công mà chưa tự đóng
        if (!open && !busy(document)) {
          if (!goneAt) goneAt = Date.now();
          if (Date.now() - goneAt > 10000) throw new Error('Cửa sổ Hồ sơ quét đã đóng mà chưa thấy hồ sơ quét mới trong Lưu kho – kiểm tra tay (app không bấm lại)');
        } else goneAt = 0;
        if (Date.now() - t0 > lim) throw new Error(`Hết thời gian chờ: ${Math.round(lim / 60000)} phút chưa thấy hồ sơ quét được lưu – xem trên VBDLIS (app không bấm lại)`);
      }
      await waitIdle(m, 'sau Cập nhật hồ sơ quét').catch(() => null);
      log.push(`Cập nhật hồ sơ quét – ${okAt ? '«Cập nhật thành công!»' : 'Lưu kho có hồ sơ quét mới'}`
        + (notices.length ? ' – ' + notices.map((n) => (n.title ? n.title + ': ' : '') + String(n.text || '').slice(0, 120)).join(' | ') : ''));
      return { notices, ticks: await finish() };
    },

    // ---------- Lưu kho hồ sơ quét – luồng Việt Yên mới (v44, thay HT_luuKho) ----------
    // Python: HT_openTask LuuKhoHoSoQuet → HT_lkOpen → HT_lkFile từng giấy tờ (Đơn, các Thông báo …) → HT_lkSave.
    // Lỗi trước khi bấm «Cập nhật» → «CHUA_LUU: …» (chưa lưu gì; đã đóng cửa sổ con nếu đóng được);
    // captcha → «CAPTCHA: …» (không đóng gì – người dùng giải trên trang rồi app làm tiếp).

    // Mở Lưu kho: chọn đơn (mục duy nhất / mục đúng số biên nhận) → có thửa đất → Lưu kho chưa có hồ sơ quét thì «+» mở
    // cửa sổ Hồ sơ quét → {opened, rows}. Đã có hồ sơ quét đủ tên giấy tờ → đóng, tích «Đã xử lý» → {already}; có mà không
    // đủ → dừng (không thêm hồ sơ quét thứ hai). Cửa sổ Hồ sơ quét đang mở sẵn (sau captcha / chạy lại) → làm tiếp trên đó.
    async HT_lkOpen(a, log) {
      try {
        const names = (a.names || []).map(norm).filter(Boolean);
        if (!names.length) throw new Error('Không có tên giấy tờ nào để lưu kho – kiểm tra hồ sơ quét của TB rồi chạy lại');
        const rowsNow = () => (lkRows() || []).map(lkBrief);
        if (lkHsqWin()) {
          await waitIdle(lkHsqWin(), 'tải cửa sổ Hồ sơ quét');
          const rows = rowsNow();
          log.push(`Cửa sổ Hồ sơ quét đang mở sẵn (${rows.length} dòng) – làm tiếp trên cửa sổ đó, không bấm «+»`);
          return { opened: true, resumed: true, rows };
        }
        const m = lkWin();
        if (!m || !vis(m) || !(q('#lstDonDangKy', m) || q('#btnAddHoSoQuet', m))) {
          throw new Error('Không thấy cửa sổ Lưu kho hồ sơ quét – mở lại tác vụ Lưu kho rồi chạy lại');
        }
        await waitIdle(m, 'tải Lưu kho hồ sơ quét');
        // 1. chọn đơn đăng ký: mục duy nhất, hoặc mục có đúng số biên nhận
        const items = () => qa('#lstDonDangKy .dondangky-item', m).filter(vis);
        await waitFor(() => items().length > 0, 15000, 300, '').catch(() => null);
        const its = items();
        let pick = null;
        if (its.length === 1) {
          pick = its[0];
          if (a.soBN && !hasSoBN(norm(pick.textContent), a.soBN)) log.push(`Lưu kho chỉ có 1 đơn đăng ký (chữ của mục không ghi số ${a.soBN}) – chọn đơn đó`);
        } else if (its.length > 1) {
          const mine = a.soBN ? its.filter((x) => hasSoBN(norm(x.textContent), a.soBN)) : [];
          if (mine.length !== 1) {
            throw new Error(mine.length
              ? `Lưu kho có ${mine.length} đơn đăng ký số ${a.soBN} – app không đoán; kiểm tra tay rồi chạy lại`
              : `Lưu kho có ${its.length} đơn đăng ký mà không đơn nào ghi số ${a.soBN || '(trống)'} – kiểm tra tay rồi chạy lại`);
          }
          pick = mine[0];
        }
        if (pick && !pick.classList.contains('selected')) {
          click(pick);
          await waitFor(() => pick.classList.contains('selected'), 8000, 150, 'chọn đơn đăng ký trong Lưu kho');
          await waitIdle(m, 'tải thông tin đăng ký');
          await sleep(DELAY);
        }
        await lkSettled(m);
        // 2. phải có thửa đất (như Việt Yên)
        const thua = () => qa('#treeThongTinDangKy li.jstree-node', m).map((l) => norm((l.querySelector(':scope > a') || l).textContent)).filter((t) => /^Thửa đất\s/.test(t));
        const hasThua = await waitFor(() => thua().length > 0, 15000, 300, '').then(() => true, () => false);
        if (!hasThua) { log.push('Lưu kho: Thông tin đăng ký chưa có thửa đất'); return { noParcel: true }; }
        log.push('Thửa đất: ' + thua().map((t) => t.slice(0, 60)).join(' | '));
        // 3. hồ sơ quét đã lưu: có đủ mọi tên giấy tờ → đã xong; có mà không đủ → dừng
        const recs = lkRecs(m);
        if (recs.length) {
          const txt = fold(recs.map(txtSp).join(' | '));
          const miss = names.filter((n) => !lkWordIn(txt, n));
          if (!miss.length) {
            log.push(`Lưu kho đã có ${recs.length} hồ sơ quét đủ ${names.length} giấy tờ – chỉ đóng và tích «Đã xử lý»`);
            await closeWin(m, 'cửa sổ Lưu kho hồ sơ quét');
            await waitFor(() => !vis(m) && vis(q(QT)), 15000, 200, 'quay về Quy trình xử lý');
            await sleep(500);
            return { already: true, ticks: await ensureTicks(['LuuKhoHoSoQuet'], log) };
          }
          await closeWin(m, 'cửa sổ Lưu kho hồ sơ quét').catch(() => null);
          throw new Error(`Lưu kho đã có ${recs.length} hồ sơ quét nhưng không nhận ra đủ giấy tờ (thiếu: ${miss.join(', ')}) – `
            + 'app không thêm hồ sơ quét thứ hai; kiểm tay trên VBDLIS rồi tích «Đã xử lý»');
        }
        // 4. «+» thêm hồ sơ quét (Lưu kho còn tải thông tin đăng ký → chờ nút hiện, tối đa 60 giây)
        const donList = () => { const it = items(); return `danh sách đơn đăng ký: ${it.length} đơn, ${it.filter((x) => x.classList.contains('selected')).length} đang chọn`; };
        const plus = await waitFor(() => qa('#btnAddHoSoQuet', m).find(vis) || qa('#btnAddHoSoQuet').find(vis) || null, 60000, 300, '')
          .catch(() => { throw new Error(`Không thấy nút «+» của khung Thông tin hồ sơ quét sau 60 giây (${donList()}${q('#btnAddHoSoQuet') ? '; nút có mà đang ẩn' : ''}) – chờ trang tải xong rồi chạy lại`); });
        lkNoDlg('«+»');
        window.__vbdBlLkSaveAt = 0; window.__vbdBlLkPre = null;   // cửa sổ Hồ sơ quét mới: chưa bấm «Cập nhật» lần nào
        click(plus);
        const r = await waitFor(() => {
          const al = takeAlert(); if (al) return { al };
          const j = openJc(); if (j) return { j };
          const w = lkHsqWin();
          return w && (qa('#btnAddFileHoSoQuet', w).some(vis) || qa('#tbDanhSachFile', w).some(vis)) ? { w } : null;
        }, 20000, 200, '').catch(() => { throw new Error(`Bấm «+» mà 20 giây chưa thấy cửa sổ Hồ sơ quét (${donList()}) – chạy lại TB này`); });
        if (r.al) throw new Error(`Bấm «+», trang báo: ${r.al}`);
        if (r.j) { const i = jcInfo(r.j); const err = lkDlgErr(i, 'Bấm «+» (thêm hồ sơ quét)'); if (!/^CAPTCHA:/.test(err.message) && isErrorNotice(i)) await lkAck(r.j); throw err; }
        await waitIdle(r.w, 'tải cửa sổ Hồ sơ quét');
        await sleep(DELAY);
        const rows = rowsNow();
        log.push(`Bấm «+» – mở cửa sổ Hồ sơ quét (${rows.length} dòng sẵn có)`);
        return { opened: true, rows };
      } catch (e) { throw await lkFail(e, log); }
    },

    // Một giấy tờ (1 tập tin / lần gọi): chưa có dòng «Tên giấy tờ» = a.ten → «Thêm tập tin» → Loại / Mô tả / Tên giấy tờ →
    // «Lưu»; dòng chưa có tập tin → «Tải lên» tập tin đó; dòng đã có tập tin → {skipped} (chạy lại sau captcha / lỗi).
    async HT_lkFile(a, log) {
      try {
        const ten = norm(a.ten);
        if (!ten) throw new Error('Thiếu tên giấy tờ của tập tin – kiểm tra hồ sơ quét của TB rồi chạy lại');
        if (!lkHsqWin()) throw new Error('Cửa sổ Hồ sơ quét chưa mở – chạy lại TB này');
        if (capVis()) throw new Error('CAPTCHA: trang đang hiện ô «Tôi không phải là người máy» – bạn giải rồi bấm Tiếp tục');
        lkNoDlg(`«Thêm tập tin» / «Tải lên» (${ten})`);
        if (lkTtWin()) { await closeWin(lkTtWin(), 'cửa sổ Thông tin hồ sơ quét'); log.push('Đóng cửa sổ Thông tin hồ sơ quét còn mở (không lưu)'); }
        await waitIdle(lkHsqWin(), 'tải cửa sổ Hồ sơ quét');
        const mine = () => (lkRows() || []).filter((x) => sameName(x.ten, ten));
        let rs = mine();
        if (rs.length > 1) throw new Error(`Danh sách tập tin có ${rs.length} dòng «${ten}» – app không tự xoá dòng, không lưu gì; chạy lại TB này`);
        if (!rs.length) {
          await lkAddRow(a, ten, log);
          rs = mine();
          if (rs.length !== 1) throw new Error(`Sau khi Lưu, Danh sách tập tin có ${rs.length} dòng «${ten}» – app không lưu gì; chạy lại TB này`);
        }
        if (rs[0].uploaded) { log.push(`Dòng «${ten}» đã có tập tin – bỏ qua`); return { skipped: true, ten }; }
        await lkUpload(rs[0], a, ten, log);
        return { uploaded: true, ten };
      } catch (e) { throw await lkFail(e, log); }
    },

    // Kiểm Danh sách tập tin (đủ đúng tên, không thừa / trùng, đã tải tập tin, đúng loại) → captcha đang hiện thì {captcha}
    // (không bấm) → «Cập nhật» MỘT lần → chờ báo thành công / cửa sổ đóng → Lưu kho có đủ giấy tờ → đóng, tích «Đã xử lý».
    // Gọi lại (sau captcha) mà Lưu kho đã có đủ giấy tờ → coi là đã lưu → {saved, late} (không bấm lại).
    async HT_lkSave(a, log) {
      let clicked = false, hard = false;
      try {
        const names = (a.names || []).map(norm).filter(Boolean);
        if (!names.length) throw new Error('Không có tên giấy tờ nào để lưu kho – kiểm tra hồ sơ quét của TB rồi chạy lại');
        const loaiOf = a.loaiOf || {};
        const m = lkWin();
        const listHasAll = () => { const t = fold(lkRecs(m).map(txtSp).join(' | ')); return names.every((n) => lkWordIn(t, n)); };
        const done = async (late, extra = {}) => {
          if (m && vis(m)) await closeWin(m, 'cửa sổ Lưu kho hồ sơ quét');
          await waitFor(() => !vis(m) && vis(q(QT)), 15000, 200, 'quay về Quy trình xử lý');
          await sleep(500);
          return { saved: true, count: names.length, ...(late ? { late: true } : {}), ...extra, ticks: await ensureTicks(['LuuKhoHoSoQuet'], log) };
        };
        // lần bấm «Cập nhật» trước (lúc có captcha) đã được trang báo «… thành công» (hộp đã đóng – window.__vbdBlOk;
        // không tính hộp / thông báo của chính captcha «Xác thực thành công», cũng không tính «Tải tập tin / Tải lên thành công»)
        const okAfterSave = () => { const at = Number(window.__vbdBlLkSaveAt) || 0; return at > 0 && (window.__vbdBlOk || []).some((x) => x.t >= at && !/xac thuc|captcha|nguoi may|tai (tap tin|len)|upload/.test(fold(x.title + ' ' + x.text))); };
        // cửa sổ Hồ sơ quét đã đóng: lần gọi trước (hoặc người dùng) đã «Cập nhật» → kiểm Lưu kho
        if (!lkHsqWin()) {
          hard = true;
          if (!m || !vis(m)) throw new Error('Không thấy cửa sổ Hồ sơ quét lẫn cửa sổ Lưu kho – app không biết hồ sơ quét đã lưu chưa; kiểm tay trên VBDLIS rồi tích «Đã xử lý»');
          await lkSettled(m, 15000);
          if (!lkRecs(m).length && a.again && okAfterSave()) await waitFor(() => lkRecs(m).length > 0, 20000, 500, '').catch(() => null);
          if (listHasAll()) { log.push(`Cửa sổ Hồ sơ quét đã đóng, Lưu kho đã có đủ ${names.length} giấy tờ – coi là đã lưu, không bấm lại`); return await done(true); }
          if (!lkRecs(m).length && okAfterSave()) throw new Error('Trang đã báo thành công cho lần bấm «Cập nhật» trước, cửa sổ Hồ sơ quét đã đóng mà Lưu kho chưa hiện hồ sơ quét – app không bấm lại; kiểm tay trên VBDLIS rồi tích «Đã xử lý»');
          if (!lkRecs(m).length) { hard = false; throw new Error('Cửa sổ Hồ sơ quét đã đóng mà chưa lưu (Lưu kho chưa có hồ sơ quét) – chạy lại TB này'); }
          throw new Error(`Cửa sổ Hồ sơ quét đã đóng, Lưu kho có ${lkRecs(m).length} hồ sơ quét nhưng không nhận ra đủ giấy tờ – kiểm tay trên VBDLIS rồi tích «Đã xử lý»`);
        }
        // gọi lại sau captcha (a.again): lần bấm «Cập nhật» trước (lúc có captcha) mà sau đó trang báo «… thành công» → trang
        // đã lưu: KHÔNG bấm lại; đóng cửa sổ Hồ sơ quét, chờ Lưu kho hiện hồ sơ quét
        if (a.again && m && vis(m)) {
          await lkSettled(m, 15000).catch(() => null);
          if (okAfterSave() && !lkRecs(m).length) {
            hard = true;
            if (lkHsqWin()) { await closeWin(lkHsqWin(), 'cửa sổ Hồ sơ quét'); log.push('Sau captcha trang đã báo thành công cho lần bấm «Cập nhật» trước – đóng cửa sổ Hồ sơ quét, không bấm lại'); }
            await waitIdle(m, 'tải lại Lưu kho').catch(() => null);
            await lkSettled(m, 20000).catch(() => null);
            const got = await waitFor(() => lkRecs(m).length > 0, 20000, 500, '').then(() => true, () => false);
            if (!got) throw new Error('Sau captcha trang đã báo thành công cho lần bấm «Cập nhật» trước mà Lưu kho chưa hiện hồ sơ quét – app không bấm lại; kiểm tay trên VBDLIS rồi tích «Đã xử lý»');
            if (listHasAll()) { log.push(`Lưu kho đã có đủ ${names.length} giấy tờ – coi là đã lưu (lần bấm trước), không bấm lại`); return await done(true); }
            throw new Error(`Sau captcha Lưu kho có ${lkRecs(m).length} hồ sơ quét nhưng không nhận ra đủ giấy tờ – app không bấm lại; kiểm tay trên VBDLIS rồi tích «Đã xử lý»`);
          }
        }
        // cửa sổ Hồ sơ quét còn mở mà Lưu kho đã có hồ sơ quét (HT_lkOpen chỉ bấm «+» khi Lưu kho chưa có) → lần gọi trước
        // đã «Cập nhật» xong mà trang chưa đóng cửa sổ → không bấm lại
        const recsNow = lkRecs(m).length;
        if (recsNow > 0) {
          hard = true;
          if (listHasAll()) {
            await closeWin(lkHsqWin(), 'cửa sổ Hồ sơ quét');
            log.push(`Lưu kho đã có đủ ${names.length} giấy tờ – đóng cửa sổ Hồ sơ quét, không bấm «Cập nhật» lại`);
            return await done(true);
          }
          throw new Error(`Lưu kho đã có ${recsNow} hồ sơ quét trong khi cửa sổ Hồ sơ quét còn mở – app không bấm «Cập nhật» thêm lần nữa; kiểm tay trên VBDLIS rồi tích «Đã xử lý»`);
        }
        if (lkTtWin()) { await closeWin(lkTtWin(), 'cửa sổ Thông tin hồ sơ quét'); log.push('Đóng cửa sổ Thông tin hồ sơ quét còn mở (không lưu)'); }
        await waitIdle(lkHsqWin(), 'trước khi Cập nhật hồ sơ quét');
        // 1. kiểm bảng
        const rows = lkRows() || [];
        const isMine = (r) => names.some((n) => sameName(r.ten, n));
        const bad = [];
        const lack = names.filter((n) => !rows.some((r) => sameName(r.ten, n)));
        if (lack.length) bad.push('thiếu ' + lack.map((n) => `«${n}»`).join(', '));
        const dup = names.filter((n) => rows.filter((r) => sameName(r.ten, n)).length > 1);
        if (dup.length) bad.push('trùng ' + dup.map((n) => `«${n}»`).join(', '));
        const extra = rows.filter((r) => !isMine(r));
        if (extra.length) bad.push('dòng lạ ' + extra.map((r) => `«${r.ten || '(trống)'}»`).join(', '));
        const noFile = rows.filter((r) => isMine(r) && !r.uploaded);
        if (noFile.length) bad.push('chưa tải tập tin ' + noFile.map((r) => `«${r.ten}»`).join(', '));
        const loaiWant = (ten) => { const k = Object.keys(loaiOf).find((x) => sameName(x, ten)); return k ? norm(loaiOf[k]) : ''; };
        const wrong = rows.filter((r) => { const w = loaiWant(r.ten); return !!w && r.loai !== null && !sameName(r.loai, w) && !fold(r.loai).startsWith(fold(w)); });
        if (wrong.length) bad.push('sai loại ' + wrong.map((r) => `«${r.ten}» (${r.loai || 'trống'})`).join(', '));
        if (bad.length) throw new Error(`Danh sách tập tin chưa đúng (${bad.join('; ')}) – app không bấm «Cập nhật»; chạy lại TB này`);
        // 2. captcha đang hiện → không bấm, Python chờ người dùng rồi gọi lại
        if (capVis()) { log.push('Trang đang hiện ô «Tôi không phải là người máy» – chưa bấm «Cập nhật», chờ bạn giải'); return { captcha: true }; }
        // 3. «Cập nhật» MỘT lần
        lkNoDlg('«Cập nhật»');
        const h = lkHsqWin();
        const cap = must(qa('#btnCapNhatHoSoQuet', h).find(vis) || btnOne(h, /^cap nhat$/), 'nút «Cập nhật» của cửa sổ Hồ sơ quét');
        const recs0 = lkRecs(m).length;
        const lim = Math.min(240000, Math.max(150000, 12000 * names.length));
        const notices = [];
        const seen = new Set(toastEls());
        window.__vbdBlLkPre = new Set(seen);     // thông báo nổi đã có TRƯỚC khi bấm: CAP_after không tính là «đã lưu»
        window.__vbdBlLkSaveAt = Date.now();
        click(cap); clicked = true;
        log.push(`Bấm «Cập nhật» – ${names.length} giấy tờ: ${names.join(', ')}`);
        const t0 = Date.now(); let okAt = 0, goneAt = 0;
        for (;;) {
          await sleep(500);
          const al = takeAlert(); if (al) throw new Error(`Cập nhật hồ sơ quét, trang báo: ${al} – xem trên VBDLIS (app không bấm lại)`);
          const j = openJc();
          if (j) {
            const i = jcInfo(j); const f = fold(i.title + ' ' + i.text);
            notices.push(i);
            if (CAP_TXT.test(f)) throw new Error(`CAPTCHA: sau khi bấm «Cập nhật» trang hỏi "${i.title} – ${i.text}" – bạn xác nhận rồi bấm Tiếp tục (app sẽ kiểm / bấm lại)`);
            if (KY_SO.test(f)) throw new Error('Trang báo tập tin chưa được ký số khi Cập nhật hồ sơ quét – xem trên VBDLIS (app không bấm lại)');
            const one = jcSole(j);
            if (one && /thanh cong/.test(f) && !ERR_W.test(f)) { okNote(i); click(one); okAt = okAt || Date.now(); await waitFor(() => !openJc(), 8000, 100, 'đóng hộp thành công').catch(() => null); continue; }
            if (isErrorNotice(i) || ERR_W.test(f)) throw new Error(`Cập nhật hồ sơ quét: hệ thống báo "${i.title} – ${i.text}"${errHint(i)} – xem trên VBDLIS (app không bấm lại)`);
            throw new Error(`Cập nhật hồ sơ quét: trang hiện hộp lạ "${i.title} – ${i.text}" – app không bấm, xem trên VBDLIS`);
          }
          if (capVis()) throw new Error('CAPTCHA: sau khi bấm «Cập nhật» trang hiện ô «Tôi không phải là người máy» – bạn giải rồi bấm Tiếp tục (app sẽ kiểm / bấm lại)');
          for (const x of newToasts(seen)) {
            notices.push(x);
            if (toastBad(x)) throw new Error(`Cập nhật hồ sơ quét: trang báo "${x.text}" – xem trên VBDLIS (app không bấm lại)`);
            if (toastOk(x) && /cap nhat thanh cong/.test(fold(x.text))) { okNote(x); okAt = okAt || Date.now(); }
          }
          const open = !!lkHsqWin();
          if (!open && (okAt || lkRecs(m).length > recs0)) break;
          if (open && okAt && Date.now() - okAt > 5000) { await closeWin(lkHsqWin(), 'cửa sổ Hồ sơ quét'); continue; }   // báo thành công mà chưa tự đóng
          if (!open && !busy(document)) {
            if (!goneAt) goneAt = Date.now();
            if (Date.now() - goneAt > 10000) throw new Error('Cửa sổ Hồ sơ quét đã đóng mà chưa thấy báo thành công / hồ sơ quét mới trong Lưu kho – xem trên VBDLIS (app không bấm lại)');
          } else goneAt = 0;
          if (Date.now() - t0 > lim) throw new Error(`Hết thời gian chờ: ${Math.round(lim / 1000)} giây chưa thấy hồ sơ quét được lưu – xem trên VBDLIS (app không bấm lại)`);
        }
        // 4. Lưu kho phải có đủ giấy tờ
        await waitIdle(m, 'sau Cập nhật hồ sơ quét').catch(() => null);
        await lkSettled(m, 20000).catch(() => null);
        let ok = listHasAll();
        if (!ok) { await sleep(2000); ok = listHasAll(); }
        const recs1 = lkRecs(m).length;
        if (!ok && recs1 <= recs0) {
          throw new Error(`Đã bấm «Cập nhật»${okAt ? ' (trang báo thành công)' : ''} nhưng Lưu kho chưa có hồ sơ quét mới – xem trên VBDLIS rồi tích «Đã xử lý» (app không bấm lại)`);
        }
        if (!ok) log.push(`Lưu kho có thêm ${recs1 - recs0} hồ sơ quét nhưng chữ của mục không ghi đủ tên giấy tờ – app coi là đã lưu, bạn xem lại trên VBDLIS`);
        log.push(`Cập nhật hồ sơ quét – ${okAt ? '«Cập nhật thành công!»' : 'Lưu kho có hồ sơ quét mới'}`
          + (notices.length ? ' – ' + notices.map((n) => (n.title ? n.title + ': ' : '') + String(n.text || '').slice(0, 120)).join(' | ') : ''));
        return await done(false, ok ? { notices } : { notices, unverified: true });
      } catch (e) {
        if (clicked || hard) throw e;
        throw await lkFail(e, log);
      }
    },

    // Kết ISO (như tiện ích 1.22.3): Trạng thái 0 (Đã kết ISO thành công), không tick "Bỏ qua kiểm tra" → Thực hiện →
    // Đồng ý "Xác nhận Kết ISO" và cảnh báo "liên kết 3 khối … tiếp tục" (mỗi hộp 1 lần) → báo thành công / cửa sổ đóng.
    // Trang TỰ tích "Đã xử lý" của Kết ISO – tool không tự tích; chưa tự tích thì ghi chú (bước Chuyển tiếp sẽ dừng)
    async HT_ketISO(a, log) {
      const m = must(q('#mdlRemoteForm'), 'popup Kết ISO');
      const r0 = must(q('input[type="radio"][name="trangThai"][value="0"]', m), 'Trạng thái Đã kết ISO thành công');
      if (!r0.checked) { click(r0); await waitFor(() => r0.checked, 3000, 100, 'chọn Đã kết ISO thành công'); }
      const skip = qa('input[type="checkbox"]', m).find((x) => /Bỏ qua kiểm tra/i.test(norm((x.closest('label, div') || {}).textContent)));
      if (skip && skip.checked) { click(skip); await sleep(200); }
      const ISO_Q = /^(?!.*(vui long|khong the|khong duoc|that bai|khong thanh cong|(co|bi|gap|xay ra) loi|chua nhap|chua chon|bat buoc|khong co quyen|xoa)).*(xac nhan|ban co|co chac|chac chan|that su|co muon).*(ket iso|thuc hien)/;
      const notices = [];
      if (openJc()) { const i = jcInfo(openJc()); throw new Error(`Kết ISO: trang đang hiện hộp "${i.title} – ${i.text}" – tool không bấm Thực hiện`); }
      const seen = new Set(toastEls());
      click(must(q('#btnLuuKetISO', m), 'nút Thực hiện Kết ISO'));
      const t0 = Date.now();
      let lk3 = false, confirmed = false, good = false, closedAt = 0, done = false;
      while (Date.now() - t0 < 90000) {
        for (const x of newToasts(seen)) {
          notices.push(x);
          if (toastBad(x)) throw new Error(`Kết ISO: trang báo "${x.text}" (tool không bấm lại)`);
          if (toastOk(x)) good = true;
        }
        const j = openJc();
        if (j) {
          const info = jcInfo(j); const f = fold(info.title + ' ' + info.text);
          notices.push(info);
          if (!lk3 && /lien ket 3 khoi/.test(f) && /tiep tuc/.test(f) && await jcYes(j)) { lk3 = true; log.push('Cảnh báo "chưa đáp ứng liên kết 3 khối" – Đồng ý, làm tiếp'); continue; }
          if (!confirmed && ISO_Q.test(f) && await jcYes(j, /^(dong y|co|ok|xac nhan)$/)) { confirmed = true; log.push('Xác nhận Kết ISO – Đồng ý'); continue; }
          const one = jcSole(j);
          if (one && /thanh cong|da ket iso/.test(f) && !ERR_W.test(f)) {
            click(one);
            await waitFor(() => !openJc(), 8000, 100, 'đóng hộp thoại').catch(() => null);
            good = true; continue;
          }
          if (isErrorNotice(info)) { await jcClick(j, 'ok').catch(() => {}); throw new Error(`Kết ISO: hệ thống báo "${info.title} – ${info.text}"${errHint(info)} (tool không bấm lại)`); }
          throw new Error(`Kết ISO: trang hiện hộp lạ "${info.title} – ${info.text}" – tool không bấm, kiểm tra tay`);
        }
        if (!vis(m)) {
          if (!closedAt) closedAt = Date.now();
          if (good || Date.now() - closedAt > 2500) { done = true; break; }
        }
        await sleep(300);
      }
      if (!done) throw new Error('Hết thời gian chờ: 90 giây cửa sổ Kết ISO chưa đóng – xem trên VBDLIS (tool không bấm lại)');
      await waitFor(() => vis(q(QT)), 20000, 300, 'quay về Quy trình xử lý');
      notices.forEach((n) => log.push('Thông báo: ' + n.title + ' – ' + String(n.text || '').slice(0, 150)));
      const autoTick = await waitFor(() => { const cb = q('input[type="checkbox"][data-actioncode="KetISO"]', q(QT)); return !!(cb && cb.checked); }, 20000, 300, '')
        .then(() => true, () => false);
      const note = autoTick ? '' : '⚠ Kết ISO xong mà ô «Đã xử lý» của Kết ISO chưa tự tích – xem trên VBDLIS';
      if (note) log.push(note);
      return { notices, autoTick, good, note };
    },

    // Trả hồ sơ (bước 5): Thực hiện → ĐỒNG Ý → mọi popup tự đóng, hồ sơ rời danh sách
    async HT_traHoSo(a, log) {
      const m = must(q('#mdlRemoteForm'), 'popup Trả hồ sơ');
      const notices = [];
      // Trang thật: sau Đồng ý trang hiện "Đang xử lý..." có khi vài phút → chờ tới 5 phút
      const working = () => !!qa('.blockUI, .blockOverlay, .loading, .dataTables_processing, div, span').find((x) =>
        vis(x) && /^(Đang xử lý|Đang tải|Loading)/i.test(norm(x.textContent)) && norm(x.textContent).length < 40 && ['fixed', 'absolute'].includes(getComputedStyle(x).position));
      click(must(q('#btnLuuTraHoSo', m), 'nút Thực hiện Trả hồ sơ'));
      const t0 = Date.now(); let quietAt = 0;
      while (Date.now() - t0 < 300000) {
        const j = openJc();
        if (j) {
          const info = jcInfo(j); notices.push(info);
          if (isErrorNotice(info)) throw new Error(`Trả hồ sơ: hệ thống báo "${info.title} – ${info.text}"`);
          // chỉ Đồng ý đúng hộp hỏi trả hồ sơ, hoặc Đóng hộp báo thành công; hộp lạ (vd. "Hồ sơ chưa được ký số") → dừng
          if (!/trả hồ sơ|thành công/i.test(info.title + ' ' + info.text)) throw new Error(`Trả hồ sơ: hộp lạ "${info.title} – ${info.text}" – kiểm tra tay`);
          await jcClick(j, 'ok'); quietAt = 0; continue;
        }
        if (!vis(m) && !working()) { if (!quietAt) quietAt = Date.now(); else if (Date.now() - quietAt > 2000) break; }
        else quietAt = 0;
        await sleep(300);
      }
      if (vis(m) || working()) throw new Error('Trả hồ sơ: quá 5 phút trang vẫn đang xử lý – kiểm tra trên VBDLIS');
      notices.forEach((n) => log.push('Thông báo: ' + n.title + ' – ' + n.text));
      await sleep(DELAY);
      if (vis(q(QT))) {
        const cb = q('input[type="checkbox"][data-actioncode="TraHoSo"]', q(QT));
        log.push('Quy trình xử lý vẫn mở – Trả hồ sơ ' + (cb && cb.checked ? 'đã tick' : 'CHƯA tick'));
      }
      return {};
    },

    async HT_ticks() {
      const m = must(q(QT), 'popup Quy trình xử lý');
      return Object.fromEntries(qa('input[type="checkbox"][data-actioncode]', m).map((x) => [x.getAttribute('data-actioncode'), x.checked]));
    },

    async B_ensureTicks(a, log) { return { ticks: await ensureTicks(a.codes, log) }; },

    // ================= Xã Bắc Lũng – Tiếp nhận theo video «Nhập bước 1» (app Python) =================
    // Phường/Xã + Quy trình (không điền Số biên nhận – hệ thống tự cấp khi Lưu hồ sơ)
    async A_quyTrinhBL(a, log) {
      await waitFor(() => q('select[name="xaId"]') && q('select[name="quytrinh"]') && q('#hoTenNguoiNopHoSo'), 30000, 200, 'form Tiếp nhận hồ sơ');
      await sleep(500);
      const xa = q('select[name="xaId"]');
      if (!isOpt(xa, a.xaId)) { await sel2(xa, a.xaId); log.push('Chọn phường/xã ' + a.xaId); await sleep(800); }
      if (!isOpt(xa, a.xaId)) throw new Error('Không chọn được Phường/Xã ' + a.xaId);
      const hasRow = () => qa('#tblDanhSachQuyTrinh tbody tr').some((r) => r.cells.length > 2 && !/Vui lòng/i.test(r.textContent));
      if (!hasRow()) {
        await sel2(q('select[name="quytrinh"]'), a.quyTrinh, { verify: hasRow });
        log.push('Chọn quy trình ' + a.quyTrinh);
      }
      await waitIdle(document.body, 'tải quy trình');
      const n = qa('#tblDanhSachQuyTrinh tbody tr').filter((r) => r.cells.length > 2).length;
      if (n !== 1) throw new Error('Bảng quy trình có ' + n + ' dòng (mong đợi 1)');
      const start = q('#tblDanhSachQuyTrinh input.chkIsStartFirst');
      if (start && !start.checked) click(start);
      const opt = xa.selectedOptions && xa.selectedOptions[0];
      return { xa: norm(opt && opt.text) };
    },

    async A_nguoiNopBL(a, log) {
      const el = must(q('#hoTenNguoiNopHoSo'), 'ô Họ tên người nộp');
      setVal(el, a.hoTen);
      if (a.giayChungMinh) { const g = q('input[name="giayChungMinh"]'); if (g) await fill(g, a.giayChungMinh, { label: 'Số giấy tờ người nộp' }); }
      if (a.diaChi) { const d = q('input[name="diachi"]'); if (d) setVal(d, a.diaChi); }
      await sleep(300);
      if (norm(el.value) !== norm(a.hoTen)) throw new Error('Không ghi được Họ tên người nộp');
      log.push('Người nộp: ' + a.hoTen);
      return {};
    },

    // Giấy tờ: gõ «Tên tài liệu muốn thêm» → nút + → dòng mới → Tải lên PDF → tick «Đã ký số»
    async A_giayToBL(a, log) {
      const nameInp = q('#txtFileName') ||
        qa('input[type="text"], input:not([type])').filter(vis).find((x) => /tên tài liệu/i.test(x.placeholder || '')) ||
        inputByLabel(document, /tên tài liệu/i);
      must(nameInp, 'ô «Tên tài liệu muốn thêm»');
      const tables = () => qa('table').filter((t) => /Đã ký số/i.test(norm((t.tHead || t).textContent)) && /Tên giấy tờ/i.test(norm((t.tHead || t).textContent)));
      const tbl = () => tables().find(vis) || tables()[0] || null;
      const rowsOf = () => qa('tbody tr', tbl()).filter((r) => r.cells.length > 4);
      const cellTxt = (c) => norm(c.textContent) || qa('input[type="text"], textarea', c).map((x) => norm(x.value)).join(' ');
      const rowByName = (nm) => rowsOf().find((r) => [...r.cells].slice(0, 4).some((c) => low(cellTxt(c)) === low(nm)));
      must(tbl(), 'bảng Giấy tờ (cột «Đã ký số»)');
      let r = rowByName(a.name);
      if (!r) {
        setVal(nameInp, a.name, { blur: false });
        await sleep(400);
        let plus = q('#btnNewFile');
        for (let c = nameInp.parentElement, i = 0; c && i < 4 && !plus; c = c.parentElement, i++) {
          plus = qa('button, a.btn', c).filter(vis).find((x) => x !== nameInp && (q('.fa-plus, .glyphicon-plus', x) || /^\+$/.test(norm(x.textContent)) || /btn-(success|green)/.test(x.className)));
        }
        click(must(plus, 'nút + thêm giấy tờ'));
        const rr = await waitFor(() => { const al = takeAlert(); if (al) return { al }; const x = rowByName(a.name); return x ? { x } : null; }, 15000, 200, 'dòng giấy tờ ' + a.name);
        if (rr.al) throw new Error(`Trang báo lỗi khi thêm giấy tờ ${a.name}: ${rr.al}`);
        r = rr.x;
        await sleep(600);
        log.push('Thêm giấy tờ ' + a.name);
      }
      const stem = norm(a.fileName).replace(/\.pdf$/i, '');
      const hasFile = () => {
        const x = rowByName(a.name); if (!x) return false;
        const hid = q('input[name="tepDinhKem"]', x);
        if (hid && hid.value) return true;
        const t = norm(x.textContent);
        return !!stem && t.includes(stem);
      };
      if (!hasFile()) {
        const row = rowByName(a.name);
        const btn = qa('button, a.btn, label', row).filter(vis).find((x) => /tải lên/i.test(norm(x.textContent)));
        const how = await pickFileVia(btn || null, b64File(a), () => q('input[type="file"]', rowByName(a.name)));
        const up = await waitFor(() => { const al = takeAlert(); if (al) return { al }; const j = openJc(); if (j) return { j }; return hasFile() ? { ok: true } : null; }, 120000, 400, 'tải lên ' + a.fileName);
        if (up.al) throw new Error(`Trang báo lỗi khi tải ${a.fileName}: ${up.al}`);
        if (up.j) {
          const i = jcInfo(up.j);
          if (isErrorNotice(i)) throw new Error(`Tải lên ${a.fileName}: ${i.title} – ${i.text}`);
          log.push(`Thông báo khi tải ${a.name}: ${i.title} – ${i.text}`);
          await jcClick(up.j, 'ok');
          await waitFor(hasFile, 60000, 400, 'tải lên ' + a.fileName);
        }
        log.push(`Đã tải lên ${a.fileName} (${how === 'button' ? 'nút Tải lên' : 'ô file'})`);
        await sleep(500);
      }
      if (a.daKySo) {
        const heads = qa('thead th, thead td', tbl());
        const idx = heads.findIndex((h) => /Đã ký số/i.test(norm(h.textContent)));
        const row = rowByName(a.name);
        let cb = idx >= 0 && row.cells[idx] ? q('input[type="checkbox"]', row.cells[idx]) : null;
        if (!cb) cb = qa('input[type="checkbox"]', row).find((x) => /ky ?so|kyso|daky/i.test((x.name || '') + ' ' + (x.id || '')));
        must(cb, 'ô «Đã ký số» của ' + a.name);
        if (!cb.checked) { click(cb); await waitFor(() => cb.checked, 3000, 100, 'tick Đã ký số'); }
        log.push('Đã tick «Đã ký số»');
      }
      // «Giấy tờ gửi về một cửa» (tiện ích 1.22.3 bước 6, video «Nhập bước 1»): tích đúng dòng giấy tờ này, đọc lại
      if (a.motCua) {
        const heads = qa('thead th, thead td', tbl());
        const idx = heads.findIndex((h) => /gửi về một cửa|một cửa/i.test(norm(h.textContent)));
        const cbOf = () => {
          const row = rowByName(a.name); if (!row) return null;
          let x = idx >= 0 && row.cells[idx] ? q('input[type="checkbox"]', row.cells[idx]) : null;
          return x || q('input[name="dongBoLenMotCua"]', row) ||
            qa('input[type="checkbox"]', row).find((y) => /motcua|mot_cua/i.test((y.name || '') + ' ' + (y.id || ''))) || null;
        };
        must(cbOf(), 'ô «Giấy tờ gửi về một cửa» của ' + a.name);
        if (!cbOf().checked) {
          click(cbOf());
          await waitFor(() => { const x = cbOf(); return x && x.checked; }, 3000, 100, 'tick Giấy tờ gửi về một cửa');
        }
        log.push('Đã tick «Giấy tờ gửi về một cửa»');
      }
      return { file: hasFile() };
    },

    // Sau «Lưu hồ sơ → ĐỒNG Ý»: trang chuyển sang CapNhatHoSo?id=…, ô Số biên nhận có số do hệ thống cấp
    async A_readSBN(a, log) {
      const r = await waitFor(() => {
        const j = openJc();
        if (j) { const i = jcInfo(j); if (isErrorNotice(i)) return { err: i }; }
        const s = q('input[name="soBienNhan"]');
        const v = s ? norm(s.value).replace(/\D/g, '') : '';
        if (/CapNhatHoSo/i.test(location.href) && v.length >= 10) return { v };
        return null;
      }, 60000, 300, 'Số biên nhận sau khi Lưu hồ sơ');
      if (r.err) throw new Error(`Lưu hồ sơ: hệ thống báo "${r.err.title} – ${r.err.text}"`);
      const j = openJc();
      if (j && /thành công/i.test(jcInfo(j).title + ' ' + jcInfo(j).text)) await jcClick(j, 'ok').catch(() => {});
      log.push('Số biên nhận: ' + r.v);
      return { soBN: r.v, url: location.href };
    },

    async notices() { return collectNotices(); },

    // Sau khi người dùng giải captcha: chờ captcha tắt hẳn (tới a.capMs, mặc định 15 giây) → chờ trang yên
    // (không bận, không hộp, 1,5 giây liền; tối đa a.maxMs, mặc định 20 giây). Hộp chỉ báo «… thành công» (vd. trang tự
    // lưu / tải lên sau captcha) → bấm đóng, ghi lại; hộp khác (hỏi / báo lỗi) → để nguyên, KHÔNG bấm (bước sau tự báo).
    // Không bấm nút nào khác. Trả về trang đang ở đâu để app ghi nhật ký rồi chạy tiếp đúng bước.
    async CAP_after(a, log) {
      const pending = () => capVis() || jcCap(openJc());
      const closed = [];
      const capMs = Math.max(0, Number(a.capMs) || 15000), maxMs = Math.max(2000, Number(a.maxMs) || 20000), quiet = 1500;
      const t0 = Date.now();
      while (pending() && Date.now() - t0 < capMs) await sleep(300);
      if (pending()) return { captcha: true, closed, here: pageWhere() };
      const seenT = new Set(); let dlg = null;
      // thông báo nổi còn sót từ TRƯỚC lần bấm «Cập nhật» (vd. «Tải tập tin thành công» chưa tắt) → không ghi là «đã lưu»
      const pre = window.__vbdBlLkPre instanceof Set ? window.__vbdBlLkPre : null;
      const t1 = Date.now(); let calm = Date.now();
      while (Date.now() - t1 < maxMs) {
        if (pending()) return { captcha: true, closed, here: pageWhere() };
        for (const t of toastEls()) {
          if (seenT.has(t)) continue;
          seenT.add(t);
          const x = toastInfo(t);
          if (toastOk(x) && /thanh cong/.test(fold(x.text)) && !(pre && pre.has(t))) { okNote(x); log.push('Trang báo: ' + x.text.slice(0, 120)); }
        }
        const j = openJc();
        if (j) {
          const c = await jcOkClose(j, log);
          if (c) { closed.push(c); calm = Date.now(); continue; }
          const i = jcInfo(j); dlg = { title: i.title, text: i.text.slice(0, 200) };
          break;
        }
        if (busy(document)) calm = Date.now();
        else if (Date.now() - calm >= quiet) break;
        await sleep(250);
      }
      return { captcha: false, closed, dlg, here: pageWhere() };
    },
  };

  window.__vbdBl = {
    version: VERSION,
    async run(step, args) {
      const log = [];
      // đọc màn hình / sau captcha: tuyệt đối không bấm hộp «đã được sử dụng» (bước chạy lại sau đó tự bắt)
      const NODUP = step === 'SCR_detect' || step === 'CAP_after';
      // chỉ đọc, hoặc CAP_after (tự lo hộp / captcha): không chờ người dùng, không xét hộp / captcha mở sẵn
      const READONLY = new Set(['ping', 'whoAmI', 'SCR_detect', 'HT_ticks', 'notices', 'LD_list', 'L_rows', 'B_treeState', 'B_checkChu', 'B_checkTree', 'A_checkThua', 'CAP_after']);
      if (args && args.__delay != null) DELAY = Number(args.__delay) || 0;
      takeAlert(); hookAlert(true);
      try {
        if (!STEPS[step]) throw new Error('Bước không tồn tại: ' + step);
        if (!NODUP) { const d = await dupSoBN(0); if (d) throw new Error(d); }
        if (!READONLY.has(step)) {
          // người dùng vừa bấm / gõ trên trang → chờ họ ngừng 3 giây (tối đa 2 phút) rồi mới làm
          const t0 = Date.now(); let said = false;
          while (Date.now() - (window.__vbdBlUserAt || 0) < 3000 && Date.now() - t0 < 120000) { if (!said) { log.push('Bạn đang thao tác trên trang – chờ bạn ngừng 3 giây'); said = true; } await sleep(300); }
          // hộp thông báo lạ đang mở từ trước (không phải bước này tạo ra) → không làm gì trên trang
          if (!['A_addThua', 'A_save', 'A_fill', 'A_readSBN', 'B_soThuTu'].includes(step)) {
            const j = openJc();
            if (j) { const i = jcInfo(j); throw lkPreDlg(step, i, new Error(`Trang đang hiện hộp "${i.title} – ${i.text}" – trả lời / đóng hộp đó trước`)); }
          }
        }
        const data = await STEPS[step](args || {}, log);
        if (!NODUP) { const d = await dupSoBN(/^A_/.test(step) && step !== 'A_save' ? 800 : 0); if (d) throw new Error(d); }
        const al = takeAlert(); if (al) log.push('CẢNH BÁO – trang hiện alert: ' + al);
        return { ok: true, data, log };
      } catch (e) {
        if (!NODUP && !/^TRÙNG:/.test(String((e && e.message) || e))) {
          try { const d = await dupSoBN(0); if (d) e = new Error(d); } catch (x) {}
        }
        let notices = [];
        try { notices = collectNotices(); } catch (x) {}
        const al = takeAlert(); if (al) notices.push({ title: 'alert', text: al });
        return { ok: false, error: String((e && e.message) || e), log, notices };
      } finally { hookAlert(false); }
    },
  };
})();
'''
"""

# ==============================================================================
# MODULE: vbdlis_auto.engine (engine.py)
# ==============================================================================
_SOURCES['vbdlis_auto.engine'] = r'''"""Bộ chạy nhiều luồng: hàng đợi TB dùng chung, mỗi luồng = 1 Chrome / 1 phiên / 1 tab.

Luồng làm việc KHÔNG chạm vào widget tkinter: mọi thay đổi gửi qua `events` (queue.Queue),
giao diện đọc hàng đợi bằng after() trên luồng chính.

Sự kiện: ("tb", tb, snapshot) · ("worker", n, {...}) · ("log", mức, chữ) · ("done", None, tổng kết)
"""
from __future__ import annotations

import queue
import random
import threading
import time
from contextlib import contextmanager
from datetime import datetime

from . import catalog, config
from .journal import RunJournal, diagnostic_text
from .models import (ST_CHAYTHU, ST_CHO, ST_CHUA, ST_CHUYENLD, ST_DANG, ST_KIEMTAY, ST_LOI,
                     ST_TIEPNHAN, ST_XONG, WARN, Dataset, HoSo, Issue)

STAGE_STATUS = {"A": ST_TIEPNHAN, "B": ST_CHUYENLD, "C": ST_XONG}
STAGE_NAME = {"A": "Tiếp nhận", "B": "Nhập đơn", "C": "Hoàn tất"}
DONE_LEVEL = {ST_TIEPNHAN: 1, ST_CHUYENLD: 2, ST_XONG: 3}
STAGE_LEVEL = {"A": 1, "B": 2, "C": 3}
PAGE_BATCH_SIZE = 4
# Giai đoạn C (Quy trình 5 tác vụ): bước ⚠ → mã tác vụ; ô «Đã xử lý» đã tích thì bỏ qua bước đó (precheck).
# Từ v44 (nghiệp vụ Việt Yên) plan C chỉ còn Pháp lý / Lưu kho / Kết ISO; «Lưu lại Nhập đơn» và «Giấy tờ đính kèm»
# không dùng nữa (Chuyển tiếp tích bù ô «Đã xử lý») – giữ lại trong bảng cho chạy ở màn hình đang mở / tương thích.
QT_CODE_C = {"⚠ Lưu lại Nhập đơn": "NhapDangKy", "⚠ Cập nhật dữ liệu pháp lý": "CapNhatDuLieuPhapLy",
             "⚠ Giấy tờ đính kèm": "GiayToDinhKem", "⚠ Lưu kho hồ sơ quét": "LuuKhoHoSoQuet", "⚠ Kết ISO": "KetISO"}
REQUEUE_CODES = {"S-DANGXUAT", "K-CRASH"}
# TB thiếu file / chưa tới lượt: tạm hoãn nhưng không tính vào cầu dao 5 TB lỗi liền (W-5TB-LIEN)
NO_BREAKER = {"W-THIEUFILE", "W-KHONGTHAYHS"}
# Chạy lẻ ở màn hình đang mở (như tiện ích): Quy trình xử lý → giai đoạn; cửa sổ tác vụ đang mở → chỉ làm tác vụ đó
C5_CODES = frozenset(QT_CODE_C.values())
# ds = danh sách, app tự bấm Xử lý hồ sơ; tra = Quy trình còn Kết ISO + Trả hồ sơ (sau Thực thi → Trả kết quả)
VARIANT_STAGE = {"tn": "A", "cv": "B", "kq": "C", "ds": "C", "tra": "C"}
VARIANT_NAME = {"tn": "Tiếp nhận hồ sơ", "cv": "Chuyên viên – 2 tác vụ (Nhập đơn)",
                "kq": "Chuyên viên – 5 tác vụ (Hoàn tất)", "tra": "Trả hồ sơ",
                "ds": "Danh sách Xử lý công việc – app bấm «Xử lý hồ sơ» rồi làm 5 tác vụ", "la": "Quy trình lạ", "": "(không có)"}
WIN_NAME = {"NhapDangKy": "Nhập đơn đăng ký", "GiayToDinhKem": "Giấy tờ đính kèm",
            "CapNhatDuLieuPhapLy": "Cập nhật dữ liệu pháp lý", "LuuKhoHoSoQuet": "Lưu kho hồ sơ quét",
            "KetISO": "Kết ISO", "TraHoSo": "Trả hồ sơ", "khac": "cửa sổ app không nhận ra", "": ""}


class StepError(Exception):
    # safe=True: lỗi sau khi đã bấm nhưng trang KHÔNG lưu gì (vd. Giấy tờ đính kèm báo tập tin chưa ký số, app đã đóng cửa sổ)
    # → không khoá TB (M-), gỡ dấu «đã bấm» để lượt sau làm lại bước này
    def __init__(self, code: str, detail: str = "", safe: bool = False, operation: str = ""):
        detail = diagnostic_text(detail)
        super().__init__(f"{code} {detail}".strip())
        self.code, self.detail, self.safe = code, detail, safe
        self.operation = operation


STEP_DA_CO_SBN = "Đã có Số biên nhận – bỏ qua Tiếp nhận"
STEP_MO_LAI_HS = "Mở lại hồ sơ đã lưu"
STEP_HERE = "Kiểm hồ sơ đang mở trên màn hình"
STEP_DOICHIEU = "Đối chiếu chủ sử dụng, số thửa (Nhập đăng ký – chỉ xem)"
STEP_SO_THU_TU = "⚠ Lấy Số thứ tự hồ sơ"
STEP_THUCTHI_KQ = "⚠ Thực thi → Trả kết quả"
STEP_MO_LAI_TRA = "Mở lại hồ sơ – Trả hồ sơ"
STEP_TRA = "⚠ Trả hồ sơ"
# Lưu kho hồ sơ quét: «Tên giấy tờ» = «Mô tả» của từng dòng (Thông báo thửa: «TBT <tờ>_<thửa>»; file tên
# «KH 2959.07498.<tờ>.<thửa>….DDK/.TBXN.pdf»: tên file bỏ «.pdf» – xem scan_docs)
TEN_DON = "Đơn đăng ký"
TEN_TBXN = "Thông báo xác nhận kết quả đăng ký"    # TBXN dự phòng: 1 thông báo cho cả hồ sơ (như Việt Yên)


def qt_variant(codes) -> str:
    """Loại cửa sổ Quy trình xử lý theo các mã tác vụ (như qtVariant của tiện ích)."""
    c = {str(x) for x in codes if x}
    if not c:
        return ""
    if c == C5_CODES:
        return "kq"
    if c == {"NhapDangKy", "GiayToDinhKem"}:
        return "cv"
    if "TiepNhan" in c:
        return "tn"
    if "TraHoSo" in c:
        return "tra"
    return "la"


def read_screen(sc: dict) -> dict:
    """Kết quả SCR_detect → {variant, stage, win, sbn, maDon, row, tasks, problem}. problem ≠ "" = không chạy được."""
    from . import parsing as P
    sc = sc or {}
    qt = sc.get("qt") or {}
    tasks = list(qt.get("tasks") or [])
    variant = qt_variant(t.get("code") for t in tasks)
    win = str(sc.get("win") or "")
    row = sc.get("row") or {}
    sbn = P.norm(row.get("soBN", "")) if sc.get("selCount") == 1 and row else ""
    if not sbn and not sc.get("rowCount"):
        sbn = P.norm(sc.get("pageSBN") or "")       # trang Cập nhật hồ sơ (sau Lưu Tiếp nhận), không có danh sách
    if not sc.get("qt") and not win and sc.get("selCount") == 1 and sbn:
        variant = "ds"                              # chỉ chọn dòng ở danh sách → app tự bấm Xử lý hồ sơ (5 tác vụ)
    out = {"variant": variant, "stage": VARIANT_STAGE.get(variant, ""), "win": win, "sbn": sbn,
           "maDon": str(sc.get("maDon") or ""), "row": row, "tasks": tasks, "problem": ""}
    jc = sc.get("jc") or {}
    if jc:
        why = (f"Trang đang hiện hộp «{jc.get('title', '')} – {str(jc.get('text', ''))[:120]}» – "
               "trả lời / đóng hộp đó rồi bấm lại")
    elif variant == "ds":
        why = ""
    elif not sc.get("qt"):
        why = ("Chưa mở cửa sổ Quy trình xử lý – trong danh sách Xử lý công việc chọn hồ sơ, bấm Xử lý hồ sơ "
               "(có thể mở thêm 1 tác vụ) rồi bấm lại")
    elif not qt.get("settled"):
        why = "Cửa sổ Quy trình xử lý đang tải – chờ xong rồi bấm lại"
    elif not out["stage"]:
        codes = ", ".join(str(t.get("code", "")) for t in tasks) or "trống"
        why = (f"Quy trình xử lý có tác vụ app không làm ({codes}) – app làm Tiếp nhận, "
               "Nhập đơn (2 tác vụ), Hoàn tất (5 tác vụ), Trả hồ sơ")
    elif win == "khac":
        why = "Đang mở 1 cửa sổ app không nhận ra – đóng nó (để lại Quy trình xử lý) rồi bấm lại"
    elif not sbn:
        why = (f"Không thấy đúng 1 dòng hồ sơ đang chọn (đang chọn {sc.get('selCount', 0)}) – mở Quy trình từ "
               "danh sách Xử lý công việc để app biết hồ sơ nào")
    else:
        why = ""
    out["problem"] = why
    return out


def here_plan(h: HoSo, stage: str, win: str = "", ticked=(), variant: str = "") -> list[tuple[str, str | None]]:
    """Các bước khi chạy ở màn hình đang mở. Có cửa sổ tác vụ → chỉ làm tác vụ đó (không chuyển bước);
    chỉ có Quy trình xử lý → làm hết giai đoạn (bỏ bước tìm hồ sơ). Không làm được → ValueError(lý do).
    ticked = mã tác vụ đã tích «Đã xử lý» trên Quy trình: Nhập đăng ký đã tích → không nhập lại (trùng chủ/thửa).
    variant = loại Quy trình (read_screen): «tra» (còn Kết ISO + Trả hồ sơ) → chỉ bước «⚠ Trả hồ sơ»."""
    first = [(STEP_HERE, None)]
    ticked = set(ticked or ())
    wname = WIN_NAME.get(win, win)
    if stage == "C" and variant == "tra":
        if win in ("", "TraHoSo"):
            return first + [(STEP_TRA, "M-TRAHOSO")]
        raise ValueError(f"Quy trình đang ở bước Trả hồ sơ – app chỉ làm «Trả hồ sơ»; đóng cửa sổ «{wname}» "
                         "(để lại Quy trình xử lý) rồi bấm lại")
    if stage == "C":
        full = plan_steps(h, "C")
        if win:
            st = [(x, m) for x, m in full if QT_CODE_C.get(x) == win]
            if not st:
                raise ValueError(f"Cửa sổ «{wname}» không thuộc tác vụ app làm (Cập nhật dữ liệu pháp lý, Lưu kho hồ sơ "
                                 "quét, Kết ISO) – đóng nó (để lại Quy trình xử lý) rồi bấm lại")
            return first + st
        return first + [(STEP_DOICHIEU, None)] + full[1:]
    if stage == "B":
        full = plan_steps(h, "B")
        if "NhapDangKy" in ticked:
            if win:
                raise ValueError("Nhập đăng ký đã tích «Đã xử lý» – app không nhập lại (tránh trùng chủ / thửa). "
                                 "Đóng cửa sổ tác vụ (để lại Quy trình xử lý) nếu chỉ cần chuyển Lãnh đạo")
            return first + [(x, m) for x, m in full if x.startswith(("Chuyển tiếp", "⚠ Thực thi"))]
        if win == "NhapDangKy":
            i = next(k for k, (x, _) in enumerate(full) if x.startswith("Mở Nhập đơn"))
            j = next(k for k, (x, _) in enumerate(full) if x.startswith("⚠ Lưu đơn"))
            return first + full[i:j + 1]
        if win:
            raise ValueError(f"App chưa làm tác vụ «{wname}» ở bước 2 tác vụ – đóng cửa sổ đó (để lại Quy trình "
                             "xử lý: app nhập đơn rồi chuyển Lãnh đạo) hoặc mở Nhập đơn đăng ký")
        return first + full[1:]
    if stage == "A":
        if win:
            raise ValueError(f"Tiếp nhận không có tác vụ «{wname}» – đóng cửa sổ đó rồi bấm lại")
        if not h.so_bien_nhan:
            raise ValueError("Tiếp nhận: chưa biết số biên nhận của hồ sơ đang mở")
        return first + plan_steps(h, "A", sau_luu=True)[1:]
    raise ValueError("Quy trình đang mở không phải bước app làm được")


def plan_steps(h: HoSo, stage: str, sau_luu: bool = False,
               sau_thuc_thi: bool = False) -> list[tuple[str, str | None]]:
    """Các bước của 1 giai đoạn – nghiệp vụ Việt Yên trên trang Xã Bắc Lũng (từ v44; khác Việt Yên ở Lưu kho:
    1 dòng Đơn đăng ký + N dòng Thông báo, mỗi thửa 1 dòng).

    Phần tử 2 = mã khóa M- nếu là nút ⚠ không hoàn tác được (chạy thử dừng trước bước đó).
    A – Tiếp nhận: Phường/Xã + Quy trình → thêm thửa đầu (kiểm thửa, địa chỉ tài sản) → người nộp → Lưu (VBDLIS tự
        cấp Số biên nhận) → Xử lý hồ sơ (tích «Đã xử lý» Tiếp nhận) → Chuyển tiếp «2. Chuyên viên».
        Không đính kèm giấy tờ nữa (bước «Đính kèm giấy tờ» cũ không dùng từ v44 – giữ code).
    B – Nhập đơn (tiện ích 1.22.3): tìm theo Số biên nhận → Nhập đăng ký (kiểm Mã đơn, «…» lấy Số thứ tự hồ sơ,
        thông tin đơn, mọi chủ «Thêm → Cá nhân», mọi thửa) → Lưu → Hoàn tất → tích 2 ô «Đã xử lý» → Chuyển tiếp
        «3. Lãnh đạo».
    C – Hoàn tất & Trả hồ sơ: Cập nhật dữ liệu pháp lý → Lưu kho hồ sơ quét (Đơn + Thông báo từng thửa) → Kết ISO
        → Chuyển tiếp «5. Trả kết quả» (tích bù các ô «Đã xử lý» còn thiếu) → mở lại hồ sơ → Trả hồ sơ.

    sau_luu: lần trước app đã Lưu hồ sơ (VBDLIS đã cấp Số biên nhận) nhưng Tiếp nhận chưa xong → chỉ còn mở lại
    hồ sơ, Chuyển tiếp, Thực thi (không Lưu lần nữa, cũng không nhảy sang Nhập đơn khi hồ sơ còn ở Tiếp nhận).
    sau_thuc_thi: lần trước đã xác nhận «⚠ Thực thi → Trả kết quả» mà chưa Trả hồ sơ → chỉ còn mở lại + Trả hồ sơ.
    """
    thua = [f"{t.get('so_to')}.{t.get('so_thua')}" for t in h.thua]
    if stage == "A":
        if h.so_bien_nhan and sau_luu:
            return [(STEP_MO_LAI_HS, None), ("Chuyển tiếp → Chuyên viên", None),
                    ("⚠ Thực thi → Chuyên viên", "M-THUCTHI")]
        if h.so_bien_nhan:
            return [(STEP_DA_CO_SBN, None)]
        return ([("Mở Tiếp nhận hồ sơ", None), ("Điền Phường/Xã, Quy trình", None)]
                + [(f"Thêm thửa {p}", None) for p in thua[:1]]
                + [("Điền người nộp", None), ("⚠ Lưu hồ sơ", "M-LUUHOSO"), ("Mở Xử lý hồ sơ", None),
                   ("Chuyển tiếp → Chuyên viên", None), ("⚠ Thực thi → Chuyên viên", "M-THUCTHI")])
    if stage == "B":
        return ([("Tìm hồ sơ", None), ("Mở Nhập đơn đăng ký – kiểm Mã đơn", None),
                 (STEP_SO_THU_TU, "M-SOTHUTU"), ("Thông tin đơn", None)]
                + [(f"Chủ {i}", None) for i in range(1, len(h.chu) + 1)]
                + [(f"Thửa {p}", None) for p in thua]
                + [("Đối chiếu", None), ("⚠ Lưu đơn – Hoàn tất", "M-LUUHOSO"),
                   ("Chuyển tiếp → Lãnh đạo", None), ("⚠ Thực thi → Lãnh đạo", "M-THUCTHI")])
    if stage == "C":
        tra = [(STEP_MO_LAI_TRA, None), (STEP_TRA, "M-TRAHOSO")]
        if sau_thuc_thi:
            return tra
        return [("Tìm hồ sơ thụ lý", None), ("⚠ Cập nhật dữ liệu pháp lý", "M-PHAPLY"),
                ("⚠ Lưu kho hồ sơ quét", "M-LUUKHO"), ("⚠ Kết ISO", "M-KETISO"),
                ("Chuyển tiếp → Trả kết quả", None), (STEP_THUCTHI_KQ, "M-THUCTHI")] + tra
    return []


def ordered_scan_files(h: HoSo) -> list[dict]:
    """File của TB theo thứ tự đẩy lên Lưu kho hồ sơ quét (từ v44): Đơn đăng ký rồi Thông báo từng thửa (TBT, theo
    thứ tự thửa); có «KH ….TBXN.pdf» gộp mọi thửa (kiểu 03/12/2026) hoặc không có TBT nào khớp thửa mà có TBXN → TBXN
    (1 thông báo cả hồ sơ, như Việt Yên; nhóm bản tách giống hệt nhau chỉ đẩy 1 bản).
    Mỗi chỗ lấy 1 file (ưu tiên bản ký số – theo parsing.chon_file). KHÔNG bao giờ đẩy Giấy tờ (GT) hay file khác."""
    from . import parsing as P
    pick = P.chon_file(h.files, h.thua)
    tbs = [pick["tb"][k] for k in (f"{t.get('so_to')}.{t.get('so_thua')}" for t in h.thua) if k in pick["tb"]]
    want = [pick["ddk"]] + (tbs or [pick.get("tbxn", "")])
    out, seen = [], set()
    for path in want:
        if not path or path in seen:
            continue
        f = next((x for x in h.files if x.get("path") == path), None)
        if f is not None:
            out.append(f)
            seen.add(path)
    return out


def _so(x) -> str:
    """«018» → «18» (số tờ / số thửa không số 0 đầu); không phải số thì giữ nguyên (bỏ khoảng trắng)."""
    s = str(x if x is not None else "").strip()
    return str(int(s)) if s.isdigit() else s


def scan_docs(h: HoSo, s) -> list[dict]:
    """Các dòng Lưu kho hồ sơ quét theo đúng thứ tự ordered_scan_files: [{path, kind, ten, moTa, loai}].
    Đơn đăng ký → «Đơn đăng ký»; Thông báo thửa → «TBT <tờ>_<thửa>»; TBXN dự phòng → «Thông báo xác nhận kết quả
    đăng ký». File tên kiểu 03/12/2026 «KH 2959.07498.<tờ>.<thửa>[-…].DDK/.TBXN.pdf» → tên file bỏ «.pdf» (đặt theo
    tờ/thửa; bản tách thì là tên của bản được đẩy). Tên giấy tờ = Mô tả (JS phân biệt các dòng bằng Tên giấy tờ)."""
    from . import parsing as P
    loai_don = str(getattr(s, "loai_hsq_don", "") or TEN_DON)
    loai_tb = str(getattr(s, "loai_hsq_thong_bao", "") or TEN_TBXN)
    out = []
    for f in ordered_scan_files(h):
        kind = f.get("kind")
        ki = P.kh_info(f.get("path", "")) if kind in ("DDK", "TBXN") else None
        if ki and ki["kind"] == kind:
            ten, loai = ki["stem"], (loai_don if kind == "DDK" else loai_tb)
        elif kind == "DDK":
            ten, loai = TEN_DON, loai_don
        elif kind == "TBT":
            ten, loai = f"TBT {_so(f.get('to'))}_{_so(f.get('thua'))}", loai_tb
        elif kind == "TBXN":
            ten, loai = TEN_TBXN, loai_tb
        else:
            continue
        out.append({"path": f.get("path", ""), "kind": kind, "ten": ten, "moTa": ten, "loai": loai})
    return out


# ------------------------------------------------------------------ runners

class DemoRunner:
    """Mô phỏng: không mở trang nào, chỉ ngủ và tung lỗi giả theo bảng lỗi thật."""
    FAULTS = [  # (mã, giai đoạn, tiền tố tên bước)
        ("W-THUA-TONTAI", "A", "Thêm thửa"),
        ("K-TIMEOUT", "A", "Điền người nộp"),
        ("M-LUUHOSO", "A", "⚠ Lưu hồ sơ"),
        ("W-CHONNGUOI", "A", "Chuyển tiếp"),
        ("W-MADON", "B", "Mở Nhập đơn"),
        ("W-GTTT-TONTAI", "B", "Chủ"),
        ("W-TONTAI-MOITHUA", "B", "Thửa"),
        ("W-DOICHIEU", "B", "Đối chiếu"),
        ("M-PHAPLY", "C", "⚠ Cập nhật dữ liệu pháp lý"),
        ("K-TIMEOUT", "C", "⚠ Lưu kho"),
        ("W-KETISO-LK3", "C", "⚠ Kết ISO"),
        ("M-TRAHOSO", "C", "⚠ Trả hồ sơ"),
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

    def after_captcha(self) -> dict | None:
        return None

    def do(self, h: HoSo, stage: str, step: str, attempt: int) -> dict | None:
        time.sleep(random.uniform(0.15, 0.5) * self.s.demo_toc_do)
        f = self.fault
        if stage == "A" and step.startswith("⚠ Lưu hồ sơ") and not (f and f[1] == "A" and step.startswith(f[2])):
            digits = "".join(c for c in h.tb if c.isdigit()) or "0"
            return {"so_bien_nhan": f"749812026{int(digits) % 1000000:06d}"}   # VBDLIS tự cấp – giả lập
        if stage == "C" and step == "⚠ Kết ISO" and not getattr(self.s, "tu_ket_iso", True):
            raise StepError("W-KETISO-TAY", f"(mô phỏng) {step}", safe=True)   # dừng TRƯỚC khi bấm – không khoá
        if f and f[1] == stage and step.startswith(f[2]):
            if f[0] == "K-TIMEOUT" and attempt > 0:
                return  # lần thử lại thành công
            if f[0] not in ("K-TIMEOUT",):
                self.fault = None if catalog.action_of(f[0]) in ("warn", "skip_thua") else f
            # lỗi thử lại / cảnh báo ở bước ⚠ (vd. K-TIMEOUT ở Lưu kho) xảy ra TRƯỚC khi bấm → không khoá M
            safe = f[0][:2] == "K-" or catalog.action_of(f[0]) in ("warn", "skip_thua")
            raise StepError(f[0], f"(mô phỏng) {step}", safe=safe)

    def screenshot(self, path: str) -> str:
        return ""

    def close(self) -> None:
        pass


class RealRunner:
    """Gắn vào Chrome đã đăng nhập của luồng. Các bước VBDLIS chưa port → K-CHUAPORT."""
    # Nhập đơn xong → hồ sơ nằm ở Lãnh đạo tới khi ký: cùng lượt chạy không làm tiếp 5 tác vụ (lượt sau làm)
    CHO_LD = True

    def __init__(self, n: int, settings, run_seed: int = 0):
        from .chrome import Session
        self.n, self.s = n, settings
        self.sess = Session(n, settings)
        self.ghi = None                  # ghi_mau.Recorder khi bật «Ghi mẫu cho web giả lập» (Engine gắn vào)

    def open(self) -> str:
        try:
            self.sess.attach()
            ok, msg = self.sess.check_login()
        except StepError:
            raise
        except Exception as e:  # chromedriver / Chrome không chạy
            reason = str(e).partition("Stacktrace:")[0].strip()
            raise StepError("K-CRASH", f"Không gắn được vào Chrome luồng {self.n}: {type(e).__name__} · {reason}") from e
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
        rec = getattr(self, "ghi", None)
        got = []
        if rec is not None:
            self._ghi_chup("CAPTCHA", "hien")
            try:
                def _cb(png, info, _rec=rec):
                    got.append(1)
                    _rec.captcha(png, info)
                self.sess.on_captcha = _cb
            except Exception:
                rec = None
        try:
            return bool(fn())
        except Exception:
            return False
        finally:
            if rec is not None:
                try:
                    self.sess.on_captcha = None
                    if not got:          # AI không chạy (thiếu gói / không thấy slider) → vẫn giữ ảnh để thử sau
                        rec.captcha(self.sess.captcha_png(), {"ket_qua": "chua-giai"})
                except Exception:
                    rec.errors += 1

    def after_captcha(self) -> dict | None:
        """Sau khi người dùng giải CAPTCHA: JS CAP_after chờ captcha tắt hẳn, đóng hộp chỉ báo
        «… thành công» còn mở (vd. trang tự tải / lưu xong sau captcha) và cho biết trang đang ở đâu → engine ghi
        nhật ký rồi làm tiếp đúng bước đang dở. Không bấm nút nào khác; hộp hỏi / báo lỗi để nguyên cho bước sau."""
        sess = getattr(self, "sess", None)
        if sess is None or getattr(sess, "driver", None) is None:
            return None
        return self._js("CAP_after", {}, timeout=90)

    def upload_scan_files(self, h: HoSo, upload_fn, wait_captcha=None) -> list[str]:
        """Đẩy lần lượt từng file theo ordered_scan_files (Đơn đăng ký, Giấy tờ, Thông báo từng thửa, TBXN).
        Nếu phát hiện CAPTCHA: engine thử AI kéo slider trước; không được thì đưa Chrome lên,
        báo «Vui lòng giải CAPTCHA» và chờ tới khi xác nhận CAPTCHA đã biến mất,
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

    # ---- chạy thật: gọi các bước của np_lib (thư viện của tiện ích Bắc Lũng) trong trang VBDLIS
    def _driver(self):
        d = getattr(self.sess, "driver", None)
        if d is None:
            raise StepError("K-CRASH", "chưa gắn Chrome")
        return d

    def _url(self, path: str) -> str:
        base = self.s.base_url if self.s.base_url.endswith("/") else self.s.base_url + "/"
        return base + path

    def _goto(self, path: str) -> None:
        d = self._driver()
        try:
            d.get(self._url(path))
        except Exception as e:
            raise StepError("K-TIMEOUT", f"mở {path}: {type(e).__name__}") from e

    def _js(self, step: str, args: dict | None = None, timeout: int = 300) -> dict:
        from . import np_lib
        d = self._driver()
        a = dict(args or {})
        a["__delay"] = int(getattr(self.s, "tre_thao_tac_ms", 1500) or 0)
        if getattr(self, "ghi", None) is not None:
            self.ghi.set_step(step)
        try:
            ver = None
            for _ in range(20):          # trang vừa chuyển → chờ có jQuery / document sẵn sàng
                try:
                    ver = d.execute_script("return document.readyState === 'complete' ? "
                                           "(window.__vbdBl ? window.__vbdBl.version : 0) : null")
                except Exception:
                    ver = None
                if ver is not None:
                    break
                time.sleep(0.5)
            if ver != np_lib.VERSION:
                d.execute_script(np_lib.JS)
            d.set_script_timeout(timeout)
            r = d.execute_async_script(
                "var cb = arguments[arguments.length - 1];"
                "const route = () => /^https?:$/.test(location.protocol) ? location.origin + location.pathname : location.protocol;"
                "const start = route();"
                "const finish = r => cb(Object.assign({}, r, {routes: [start, route()]}));"
                "window.__vbdBl.run(arguments[0], arguments[1]).then(finish, function (e) {"
                "  finish({ok: false, error: String((e && e.message) || e), log: []}); });", step, a)
        except StepError:
            raise
        except Exception as e:
            name = type(e).__name__
            reason = str(e).partition("Stacktrace:")[0].strip()
            self._ghi_chup(step, "K-TIMEOUT" if "Timeout" in name else "K-TRANG-LAI")
            raise StepError("K-TIMEOUT" if "Timeout" in name else "K-TRANG-LAI",
                            f"{name}: {reason}", operation=step) from e
        if not isinstance(r, dict):
            raise StepError("K-TRANG-LAI", f"{step}: trang không trả kết quả")
        if getattr(self, "ghi", None) is not None:
            self._ghi_chup(step, "ok" if r.get("ok") else self._code_of(str(r.get("error") or "")))
        self.last_log = list(r.get("log") or [])
        report = getattr(self, "report_page", None)
        if report:
            for route in r.get("routes", ()):
                if route and route != getattr(self, "_last_route", ""):
                    report(step, f"Trang thực tế: {route}")
                    self._last_route = route
            for line in self.last_log:
                report(step, str(line))
        if not r.get("ok"):
            err = str(r.get("error") or "lỗi không rõ")
            if err.startswith("CHUA_LUU:"):          # JS báo: trang không lưu gì, cửa sổ đã đóng → không khoá TB
                msg = err[len("CHUA_LUU:"):].strip()
                raise StepError(self._code_of(msg), msg, safe=True, operation=step)
            raise StepError(self._code_of(err), err, operation=step)
        return r.get("data") or {}

    def _ghi_chup(self, step: str, outcome: str) -> None:
        """Ghi mẫu: chụp trang sau bước (chỉ đọc DOM đang có, không gửi gì lên VBDLIS). Lỗi bỏ qua."""
        rec = getattr(self, "ghi", None)
        if rec is None:
            return
        try:
            rec.snapshot(getattr(self.sess, "driver", None), step, outcome)
        except Exception:
            rec.errors += 1

    @staticmethod
    def _code_of(err: str) -> str:
        if err.startswith("CAPTCHA:"):           # JS Lưu kho (v44) thấy CAPTCHA: cửa sổ để nguyên, engine chờ rồi làm tiếp
            return "S-CAPTCHA"
        e = err.lower()
        if err.startswith(("TRÙNG:", "TRÙNG_DLG")) or "đã được sử dụng" in e:
            return "W-SBN-DUNG"
        if "mã đơn" in e:
            return "W-MADON"
        if "tài khoản" in e or "chưa chọn người nhận" in e or "bước tiếp theo là" in e:
            return "W-CHONNGUOI"
        if "chưa được ký số" in e:
            return "W-KYSO"
        if "hết thời gian" in e or "quá " in e and "giây" in e:
            return "K-TIMEOUT"
        if "không tìm thấy" in e or "không thấy" in e:
            return "K-KHONGTHAY"
        if "trang đang hiện hộp" in e or "hộp lạ" in e or "hộp thoại không mong đợi" in e:
            return "W-HOPLA"
        return "W-TOAST-LOI"

    def _need_sbn(self, h: HoSo) -> str:
        if not h.so_bien_nhan:
            # chưa bấm gì trên VBDLIS → an toàn (không khoá M kể cả khi gặp ở bước ⚠); engine bỏ qua TB
            raise StepError("W-SBN-THIEU", "chưa có Số biên nhận (chạy Tiếp nhận trước hoặc ghi vào Excel)", safe=True)
        return h.so_bien_nhan

    @staticmethod
    def _b64(path: str) -> dict:
        import base64
        import os
        if not path or not os.path.isfile(path):
            raise StepError("W-THIEUFILE", f"không thấy file {path or '(chưa gán)'}")
        with open(path, "rb") as f:
            data = base64.b64encode(f.read()).decode("ascii")
        return {"b64": data, "fileName": os.path.basename(path), "mime": "application/pdf"}

    @staticmethod
    def _thon(*addrs: str) -> str:
        import re
        for a in addrs:
            s = str(a or "").split(",")[0]
            s = re.sub(r"^\s*(thôn|tổ dân phố|tdp|xóm|khu phố|làng)\s+", "", s, flags=re.I)
            s = re.sub(r"\s+", " ", s).strip()
            if s:
                return s
        return ""

    @staticmethod
    def _person(p: dict) -> dict:
        import re
        return {"hoTen": p.get("ho_ten", ""), "namSinh": str(p.get("nam_sinh") or ""), "ngaySinh": "",
                "gioiTinhNam": p.get("gioi_tinh") == "Nam", "cccd": re.sub(r"\D", "", str(p.get("so_giay_to") or ""))}

    def _rule(self, t: dict) -> dict:
        from . import parsing as P
        if (t.get("mdsd") or "").split("+")[0].strip().upper() in ("ONT", "ODT"):   # «ONT+CLN» → đất ở
            th = t.get("thoi_han") or self.s.thoi_han_dat_o
            ng = t.get("nguon_goc") or ""
            ng = self.s.nguon_goc_dat_o if ng in ("", P.NGUON_GOC_DAT_O) else ng
        else:
            th = t.get("thoi_han") or ""
            th = self.s.thoi_han_nn if th in ("", P.THOI_HAN_MAC_DINH) else th
            ng = t.get("nguon_goc") or ""
            ng = self.s.nguon_goc_nn if ng in ("", P.NGUON_GOC_MAC_DINH) else ng
        return {"thoiHan": th, "nguonGoc": ng}

    def rows_xu_ly(self) -> tuple[list[dict], int]:
        """CHỈ ĐỌC danh sách «Xử lý công việc» của tài khoản đang đăng nhập (mọi trang) – để dò Số biên nhận."""
        self._goto("dc/Home/XuLyCongViec")
        data = self._js("L_rows", {}, timeout=300)
        rows = list(data.get("rows") or [])
        return rows, int(data.get("total") or len(rows))

    def detect_screen(self) -> dict:
        """CHỈ ĐỌC màn hình đang mở (Quy trình xử lý, cửa sổ tác vụ, dòng hồ sơ đang chọn) – không bấm gì."""
        return self._js("SCR_detect", {}, timeout=60)

    def screen_summary(self) -> str:
        """Chỉ đọc vị trí và tiêu đề hộp đang mở, kể cả khi WebDriver vừa báo lỗi."""
        from urllib.parse import urlsplit
        from . import cdp, chrome
        label = "Không đọc được màn hình Chrome"
        try:
            tabs = chrome.devtools_tabs(config.port_of(self.n), timeout=0.5)
            if not tabs:
                return "Không đọc được tab Chrome"
            urls = (urlsplit(t.get("url", "")) for t in tabs)
            paths = [(u.path[:160] or "/") if u.scheme in ("http", "https") else u.scheme for u in urls]
            label = f"{len(tabs)} tab · đường dẫn: " + ", ".join(paths[:6])
            if len(tabs) == 1:
                with cdp.CDP(tabs[0]["webSocketDebuggerUrl"], timeout=0.6) as page:
                    dialogs = page.eval("""Array.from(document.querySelectorAll(
                        '.modal-title,.k-window-title,.jconfirm-title,[role=dialog] h2'
                    )).filter(e => e.getClientRects().length).slice(0,4).map(e=>e.innerText.slice(0,90))""")
                if dialogs:
                    label += " · hộp đang mở: " + ", ".join(dialogs)
            return label
        except Exception:
            return label

    def _check_here(self, h: HoSo, stage: str) -> None:
        """Chạy ở màn hình đang mở: màn hình vẫn đúng hồ sơ / Quy trình / cửa sổ như lúc người dùng bấm."""
        from . import parsing as P
        here = getattr(self, "here", None)
        if not isinstance(here, dict):
            raise StepError("K-CHUAPORT", STEP_HERE)
        win = str(here.get("win") or "")
        rs = read_screen(self.detect_screen())
        files_ok = False
        if here.get("ds") and rs["variant"] == "ds" and not rs["problem"]:
            if rs["sbn"] != P.norm(h.so_bien_nhan):
                raise StepError("W-MANHINH", f"dòng đang chọn là {rs['sbn']}, không phải {h.so_bien_nhan} của TB {h.tb}")
            self._check_files(h)             # thiếu file → dừng trước khi bấm «Xử lý hồ sơ»
            files_ok = True
            self._js("L_openWorkflow", {"soBN": h.so_bien_nhan, "waitCode": "CapNhatDuLieuPhapLy"})
            rs = read_screen(self.detect_screen())
        if rs["problem"]:
            why = rs["problem"]
        elif rs["stage"] != stage:
            why = f"Quy trình đang mở là «{VARIANT_NAME.get(rs['variant'], rs['variant'])}», khác lúc bấm"
        elif (here.get("variant") == "tra") != (rs["variant"] == "tra"):
            why = (f"Quy trình đang mở là «{VARIANT_NAME.get(rs['variant'], rs['variant'])}», khác lúc bấm "
                   f"«{VARIANT_NAME.get(str(here.get('variant') or ''), here.get('variant'))}»")
        elif rs["win"] != win:
            why = (f"cửa sổ đang mở là «{WIN_NAME.get(rs['win'], rs['win']) or 'chỉ Quy trình'}», "
                   f"khác lúc bấm «{WIN_NAME.get(win, win) or 'chỉ Quy trình'}»")
        elif rs["sbn"] != P.norm(h.so_bien_nhan):
            why = f"hồ sơ đang mở là {rs['sbn']}, không phải {h.so_bien_nhan} của TB {h.tb}"
        elif stage == "B" and not here.get("nd_ticked") and any(
                t.get("code") == "NhapDangKy" and t.get("checked") for t in rs["tasks"]):
            why = "Nhập đăng ký đã tích «Đã xử lý» – app không nhập lại (tránh trùng chủ / thửa)"
        else:
            why = ""
        if why:
            raise StepError("W-MANHINH", why)
        here["maDon"], here["used"] = rs["maDon"], False
        if stage == "C" and not files_ok and here.get("variant") != "tra" and win in ("", "LuuKhoHoSoQuet"):
            self._check_files(h)             # thiếu file Lưu kho → dừng trước khi bấm gì
        # Tiếp nhận ở màn hình đang mở: chỉ Chuyển tiếp + Thực thi (ô «Đã xử lý» Tiếp nhận tích ở «Mở Xử lý hồ sơ»)

    def _check_files(self, h: HoSo) -> list[dict]:
        """File cho Lưu kho hồ sơ quét (từ v44): Đơn đăng ký + Thông báo từng thửa (không có TBT thì TBXN) – đủ và có
        trên đĩa, trước khi bấm gì. Thiếu → W-THIEUFILE (safe: chưa mở / bấm gì trên trang – kể cả khi file bị xoá
        giữa chừng và lỗi xảy ra ở đầu bước «⚠ Lưu kho» → không khoá M-LUUKHO). Trả scan_docs (đúng thứ tự đẩy)."""
        import os
        from . import parsing as P
        pick = P.chon_file(h.files, h.thua)
        if pick["thieu"]:
            raise StepError("W-THIEUFILE", "; ".join(pick["thieu"]), safe=True)
        docs = scan_docs(h, self.s)
        if not docs:
            raise StepError("W-THIEUFILE", "không có file Đơn đăng ký / Thông báo nào cho Lưu kho hồ sơ quét", safe=True)
        lost = [d["path"] for d in docs if not os.path.isfile(d["path"])]
        if lost:
            raise StepError("W-THIEUFILE", "không thấy file " + "; ".join(lost)[:250], safe=True)
        return docs

    def _them_thua_a(self, h: HoSo) -> dict | None:
        """Tiếp nhận (Việt Yên): chỉ thêm thửa đầu (Nhập đơn thêm các thửa sau) → kiểm bảng thửa → Địa chỉ tài sản.
        «Thửa đất đã tồn tại» → ghi chú W-THUA-TONTAI rồi làm tiếp (Nhập đơn thêm thửa sau)."""
        if not h.thua:
            raise StepError("W-TOAST-LOI", f"TB {h.tb} không có thửa để thêm ở Tiếp nhận")
        t = h.thua[0]
        chu1 = h.chu[0] if h.chu else {}
        thua, to = str(t.get("so_thua") or ""), str(t.get("so_to") or "")
        dc = str(t.get("dia_chi") or chu1.get("dia_chi") or h.dia_chi or "")   # địa chỉ thửa, trống thì địa chỉ chủ
        r = self._js("A_addThua", {"thua": thua, "to": to,
                                   "dienTich": str(t.get("dien_tich") or t.get("dien_tich_raw") or ""),
                                   "diaChi": dc}) or {}
        out = None
        if r.get("dupParcel"):
            n = r.get("notice") or {}
            msg = (f"thửa {to}.{thua}: {n.get('title', '')} – {n.get('text', '')} – bỏ qua thêm thửa ở Tiếp nhận, "
                   "Nhập đơn thêm sau")
            out = {"note": msg, "warn": msg, "warn_code": "W-THUA-TONTAI"}
        self._js("A_checkThua", {"parcels": [{"thua": thua, "to": to}]})   # không có thửa lạ / thửa thêm 2 lần
        ts = next((str(x.get("dia_chi")) for x in h.thua if x.get("dia_chi")), "") or dc
        if ts:
            self._js("A_taiSanAddr", {"diaChi": ts})                     # trang không có ô → JS bỏ qua
        return out

    def _nguoi_nop(self, h: HoSo) -> dict:
        """Người nộp (Việt Yên): dòng người nộp, không có thì chủ 1. Không ghi số giấy tờ mà trùng họ tên một chủ
        → lấy số giấy tờ của chủ đó. Không có địa chỉ → địa chỉ chủ 1 / địa chỉ chung của TB."""
        import re
        import unicodedata

        def ten(x) -> str:
            return " ".join(unicodedata.normalize("NFC", str(x or "")).split()).casefold()

        chu1 = h.chu[0] if h.chu else {}
        nn = h.nguoi_nop or chu1
        ho_ten = str(nn.get("ho_ten") or "").strip()
        if not ho_ten:
            raise StepError("W-TOAST-LOI", f"TB {h.tb}: không có họ tên người nộp")
        so = re.sub(r"\D", "", str(nn.get("so_giay_to") or ""))
        if not so:
            p = next((c for c in h.chu if ten(c.get("ho_ten")) == ten(ho_ten) and c.get("so_giay_to")), None)
            so = re.sub(r"\D", "", str(p.get("so_giay_to") or "")) if p else ""
        dc = str(nn.get("dia_chi") or chu1.get("dia_chi") or h.dia_chi or "")
        return {"hoTen": ho_ten, "giayChungMinh": so, "diaChi": dc}

    def _doi_chieu_nd(self, h: HoSo, sbn: str) -> dict:
        """Mở Nhập đăng ký (CHỈ XEM): chủ sử dụng + số thửa (đúng tờ/thửa) trên đơn khớp dữ liệu mới làm tiếp 5 tác vụ.
        Lệch → W-DOICHIEU (chưa bấm nút ⚠ nào). Khớp → đóng cửa sổ Nhập đăng ký (từ v44 không «Lưu lại Nhập đơn»;
        ô «Đã xử lý» của nó tích bù ở bước Chuyển tiếp)."""
        from . import parsing as P
        rs = read_screen(self.detect_screen())
        if rs["problem"] or rs["stage"] != "C":
            raise StepError("W-MANHINH", rs["problem"] or "không còn ở Quy trình xử lý 5 tác vụ")
        if rs["sbn"] != P.norm(sbn):
            raise StepError("W-MANHINH", f"hồ sơ đang mở là {rs['sbn']}, không phải {sbn} của TB {h.tb}")
        if rs["win"] == "NhapDangKy":
            if P.norm(rs["maDon"]) != P.norm(sbn):
                raise StepError("W-MADON", f"Mã đơn «{rs['maDon'] or 'trống'}» trên cửa sổ đang mở khác số biên nhận {sbn}")
        elif rs["win"]:
            raise StepError("W-MANHINH", f"đang mở cửa sổ «{WIN_NAME.get(rs['win'], rs['win'])}» – đóng nó rồi bấm lại")
        else:
            self._js("B_openTask", {"code": "NhapDangKy", "soBN": sbn}, timeout=150)
        r1 = self._js("B_checkChu", {"people": [self._person(p) for p in h.chu]})
        r2 = self._js("B_checkTree", {"parcels": [
            {"thua": str(t.get("so_thua")), "to": str(t.get("so_to")),
             "dienTich": str(t.get("dien_tich") or t.get("dien_tich_raw") or "")} for t in h.thua]})
        bad, warn = [], list(r1.get("nameWarn") or [])
        for p in r1.get("problems") or []:
            (bad if p.startswith("thiếu ") or p.endswith(" lần") else warn).append(p)
        for p in r2.get("problems") or []:
            (bad if p.startswith(("thiếu thửa", "thừa thửa", "trùng thửa")) else warn).append(p)
        cnt = int(r2.get("count") or 0)
        if cnt != len(h.thua):
            bad.insert(0, f"đơn trên VBDLIS có {cnt} thửa, dữ liệu TB {h.tb} có {len(h.thua)} thửa")
        if bad:
            raise StepError("W-DOICHIEU", "; ".join(bad)[:300])
        self._js("W_closeRemote")            # chỉ xem – không lưu lại Nhập đơn (không dùng từ v44)
        return {"note": f"đối chiếu khớp: {len(h.chu)} chủ sử dụng, {cnt} thửa"
                        + (" – lưu ý: " + "; ".join(warn)[:200] if warn else "")}

    def _open_task(self, js_step: str, code: str, timeout: int = 300, **args) -> dict:
        """Mở 1 tác vụ trong Quy trình xử lý – trừ khi người dùng đã mở sẵn đúng cửa sổ đó (chạy ở màn hình đang mở)."""
        here = getattr(self, "here", None)
        if isinstance(here, dict) and here.get("win") == code and not here.get("used"):
            here["used"] = True
            sbn = args.get("soBN")
            if code == "NhapDangKy" and sbn:
                from . import parsing as P
                md = str(here.get("maDon") or "")
                if P.norm(md) != P.norm(sbn):
                    raise StepError("W-MADON", f"Mã đơn «{md or 'trống'}» trên cửa sổ đang mở khác số biên nhận {sbn}")
            return {"here": True}
        return self._js(js_step, {"code": code, **args}, timeout=timeout)

    def _tim_ho_so(self, h: HoSo, wait_code: str) -> None:
        sbn = self._need_sbn(h)
        self._goto("dc/Home/XuLyCongViec")
        r = self._js("L_search", {"soBN": sbn})
        if not r.get("found"):
            raise StepError("W-KHONGTHAYHS", f"không thấy hồ sơ {sbn} trong Xử lý công việc")
        self._js("L_openWorkflow", {"soBN": sbn, "waitCode": wait_code})

    def _chuyen(self, user: str, expect: str) -> None:
        if not (user or "").strip():     # ô trống sẽ khớp dòng có ô rỗng → không bao giờ chuyển khi chưa điền tài khoản
            raise StepError("W-CHONNGUOI", f"Chưa điền tài khoản nhận cho bước «{expect}» ở tab Cài đặt – tool không chuyển")
        self._js("W_chuyenTiep", {"username": user, "expectActivity": expect})

    def _docs_giay_to(self, h: HoSo) -> list[dict]:
        """Giấy tờ đính kèm / Lưu kho (video Bước 4): ĐƠN ĐĂNG KÝ, GIẤY TỜ, THÔNG BÁO THỬA tờ_thửa."""
        from . import parsing as P
        pick = P.chon_file(h.files, h.thua)
        if pick["thieu"]:
            raise StepError("W-THIEUFILE", "; ".join(pick["thieu"]))
        out = [("ĐƠN ĐĂNG KÝ", pick["ddk"], self.s.loai_hsq_don)]
        if pick["gt"]:                   # không có file Giấy tờ (đợt 2) → bỏ qua chỗ này
            out.append(("GIẤY TỜ", pick["gt"], self.s.loai_hsq_giay_to))
        for t in h.thua:
            k = f"{t.get('so_to')}.{t.get('so_thua')}"
            out.append((f"THÔNG BÁO THỬA {t.get('so_to')}_{t.get('so_thua')}", pick["tb"][k], self.s.loai_hsq_thong_bao))
        return [{"name": n, "path": p, "loai": loai} for n, p, loai in out]

    def precheck(self, h: HoSo, stage: str, step: str) -> bool:
        """Trước khi bấm nút ⚠ (chưa đánh dấu «đã bấm»): True = việc đã làm trước đó → bỏ qua bước.
        Lỗi ở đây không khoá TB (chưa bấm gì trên VBDLIS)."""
        if stage == "B" and step == STEP_SO_THU_TU:
            # ô đã có số (lần trước / làm tay) → không bấm «…» (mỗi lần bấm VBDLIS cấp số mới); thiếu ô / nút → lỗi chưa khoá
            r = self._js("B_soThuTu", {"read": True}, timeout=60)
            if not r.get("found"):
                raise StepError("K-KHONGTHAY", "Không thấy ô «Số thứ tự hồ sơ thủ tục đăng ký» trong cửa sổ Nhập đơn đăng ký")
            if any(ch.isdigit() for ch in str(r.get("value") or "")):
                return True
            if not r.get("btn"):
                raise StepError("K-KHONGTHAY", "Không thấy nút «…» cạnh ô Số thứ tự hồ sơ")
            return False
        if stage == "B" and step.startswith("⚠ Lưu đơn"):
            # Mã đơn ≠ Số biên nhận → W-MADON trước khi đánh dấu «đã bấm» (không khoá TB vì chưa bấm Lưu)
            self._js("B_finishDK", {"soBN": self._need_sbn(h), "checkOnly": True}, timeout=60)
            return False
        code = QT_CODE_C.get(step) if stage == "C" else None
        if not code:
            return False
        self._qt_was = {}
        here = getattr(self, "here", None)
        if isinstance(here, dict) and here.get("win") == code and not here.get("used"):
            return False                     # người dùng đã mở sẵn cửa sổ tác vụ này (thường đã tích trước, như video) → làm
        r = self._js("QT_ticked", {"code": code})
        if not r.get("found"):
            raise StepError("K-KHONGTHAY", f"Không thấy tác vụ {step.lstrip('⚠ ')} trong cửa sổ Quy trình xử lý")
        self._qt_was = {code: bool(r.get("checked"))}
        if code == "GiayToDinhKem":
            # (không dùng từ v44 – giữ lại) luồng cũ tích «Đã xử lý» TRƯỚC khi mở → đã tích chưa chắc đã làm xong: mở xem
            return False
        if code == "KetISO" and not r.get("checked") and not getattr(self.s, "tu_ket_iso", True):
            # Cài đặt bỏ «Tự Kết ISO»: dừng TB TRƯỚC khi bấm gì (không khoá M); Kết ISO tay xong → lượt sau bỏ qua bước này
            raise StepError("W-KETISO-TAY", "Kết ISO chưa tích «Đã xử lý» – Cài đặt đang để Kết ISO làm tay", safe=True)
        # từ v44 (nghiệp vụ Việt Yên): app không tích trước khi mở → đã tích «Đã xử lý» (lần chạy trước / làm tay) là
        # việc đã xong → không làm lại (Pháp lý, Lưu kho hồ sơ quét, Kết ISO), như tiện ích
        return bool(r.get("checked"))

    def do(self, h: HoSo, stage: str, step: str, attempt: int) -> dict | None:
        s = self.s
        if stage == "A":
            if step == STEP_DA_CO_SBN:
                return None
            if step == STEP_HERE:
                self._check_here(h, "A")
                return None
            if step == "Mở Tiếp nhận hồ sơ":
                self._goto("dc/TiepNhanHoSo")
            elif step.startswith("Điền Phường/Xã"):
                self._js("A_quyTrinhBL", {"xaId": s.phuong_xa, "quyTrinh": s.quy_trinh})
            elif step.startswith("Thêm thửa"):     # Việt Yên: chỉ thêm thửa đầu ở Tiếp nhận (Nhập đơn thêm các thửa sau)
                return self._them_thua_a(h)
            elif step == "Điền người nộp":
                self._js("A_nguoiNopBL", self._nguoi_nop(h))
            elif step == "Đính kèm giấy tờ":      # (không dùng từ v44 – giữ lại) luồng cũ «Đơn đăng ký+GT»
                from . import parsing as P
                f = self._b64(P.chon_file(h.files, h.thua)["tiep_nhan"])
                self._js("A_giayToBL", {"name": s.ten_giay_to_tn, "daKySo": True, "motCua": True, **f}, timeout=300)
            elif step == "⚠ Lưu hồ sơ":
                self._js("A_save")
                d = self._driver()
                t0 = time.time()
                while time.time() - t0 < 60:     # trang chuyển sang CapNhatHoSo?id=…
                    try:
                        if "CapNhatHoSo" in (d.current_url or ""):
                            break
                    except Exception:
                        pass
                    time.sleep(0.5)
                r = self._js("A_readSBN", timeout=120)
                return {"so_bien_nhan": r.get("soBN", "")}
            elif step == "Mở Xử lý hồ sơ":    # Việt Yên: tích «Đã xử lý» tác vụ Tiếp nhận hồ sơ rồi mới Chuyển tiếp
                self._js("A_openWorkflow")
                self._js("B_ensureTicks", {"codes": ["TiepNhan"]})
            elif step == STEP_MO_LAI_HS:     # chạy lại sau lỗi: tìm theo Số biên nhận → Quy trình xử lý → tích Tiếp nhận
                self._tim_ho_so(h, "TiepNhan")
                self._js("B_ensureTicks", {"codes": ["TiepNhan"]})
            elif step.startswith("Chuyển tiếp"):
                self._chuyen(s.tk_chuyen_vien, "Chuyên viên")
            elif step.startswith("⚠ Thực thi"):
                self._js("W_execute")
            else:
                raise StepError("K-CHUAPORT", step)
            return None

        if stage == "B":
            if step == STEP_HERE:
                self._check_here(h, "B")
            elif step == "Tìm hồ sơ":
                self._tim_ho_so(h, "NhapDangKy")
            elif step.startswith("Mở Nhập đơn"):
                self._open_task("B_openTask", "NhapDangKy", timeout=150, soBN=self._need_sbn(h))
            elif step == STEP_SO_THU_TU:       # «…» → Đồng ý → ô có số (bấm đúng 1 lần, tiện ích 1.22.3)
                r = self._js("B_soThuTu", timeout=90)
                if r.get("value"):
                    return {"note": f"Số thứ tự hồ sơ: {r['value']}"}
            elif step == "Thông tin đơn":
                self._js("B_donInfo", {"dieuKienCapGiay": s.dieu_kien_cap_giay})
            elif step.startswith("Chủ "):
                i = int(step.split()[1]) - 1
                p = h.chu[i]
                a = self._person(p)
                # Việt Yên (từ v44): MỌI chủ, kể cả chủ 1 = Thêm → Cá nhân (Tổ dân phố theo thôn); đã có trong cây
                # (cùng số giấy tờ) thì JS bỏ qua. Luồng cũ chủ 1 = Hộ gia đình (B_addHGD) không dùng từ v44 – JS giữ lại.
                a["thon"] = self._thon(p.get("dia_chi"), h.dia_chi)
                r = self._js("B_addCoOwner", a)
                if not r.get("skipped"):
                    self._js("B_saveCoOwner", a)
            elif step.startswith("Thửa "):
                key = step.split(" ", 1)[1]
                t = next(x for x in h.thua if f"{x.get('so_to')}.{x.get('so_thua')}" == key)
                rule = self._rule(t)
                r = self._js("B_addParcel", {
                    "thua": str(t.get("so_thua")), "to": str(t.get("so_to")),
                    "dienTich": str(t.get("dien_tich") or t.get("dien_tich_raw") or ""),
                    "loaiDat": t.get("mdsd") or "", "mdsdMap": {},
                    "nhomDat": {"nongNghiep": ["LUC", "LUK", "LUN", "BHK", "NHK", "HNK", "CLN", "RSX", "RPH",
                                               "RDD", "NTS", "NKH", "LMU"], "datO": ["ONT", "ODT"]},
                    "quyTac": {"nongNghiep": rule, "datO": rule},
                    "thon": self._thon(t.get("dia_chi"), h.dia_chi), "dismiss": True})
                if r.get("duplicate"):
                    n = r.get("notice") or {}
                    raise StepError("W-TONTAI-MOITHUA", f"thửa {key}: {n.get('title', '')} – {n.get('text', '')}")
            elif step == "Đối chiếu":
                problems = []
                bo = {(i.where or "").split(" ", 1)[1] for i in h.issues     # thửa đã bỏ vì «đã tồn tại»
                      if i.code == "W-TONTAI-MOITHUA" and (i.where or "").startswith("Thửa ")}
                r1 = self._js("B_checkTree", {"parcels": [
                    {"thua": str(t.get("so_thua")), "to": str(t.get("so_to")),
                     "dienTich": str(t.get("dien_tich") or t.get("dien_tich_raw") or "")} for t in h.thua
                    if f"{t.get('so_to')}.{t.get('so_thua')}" not in bo]})
                problems += r1.get("problems") or []
                r2 = self._js("B_checkChu", {"people": [self._person(p) for p in h.chu]})
                problems += r2.get("problems") or []
                if problems:
                    raise StepError("W-DOICHIEU", "; ".join(problems)[:300])
            elif step.startswith("⚠ Lưu đơn"):
                self._js("B_finishDK", {"soBN": self._need_sbn(h)}, timeout=150)
            elif step.startswith("Chuyển tiếp"):
                # Việt Yên: tích «Đã xử lý» cả Nhập đăng ký lẫn Giấy tờ đính kèm rồi mới chuyển Lãnh đạo
                # (chưa điền tài khoản Lãnh đạo → _chuyen báo W-CHONNGUOI, không tích gì)
                if (s.tk_lanh_dao or "").strip():
                    self._js("B_ensureTicks", {"codes": ["NhapDangKy", "GiayToDinhKem"]})
                self._chuyen(s.tk_lanh_dao, "Lãnh đạo")
            elif step.startswith("⚠ Thực thi"):
                self._js("W_execute")
            else:
                raise StepError("K-CHUAPORT", step)
            return None

        if stage == "C":
            sbn = self._need_sbn(h)
            if step == STEP_HERE:
                self._check_here(h, "C")
            elif step == STEP_DOICHIEU:
                return self._doi_chieu_nd(h, sbn)
            elif step == "Tìm hồ sơ thụ lý":
                self._check_files(h)             # thiếu file Lưu kho (Đơn + Thông báo) → dừng trước khi bấm gì
                self._tim_ho_so(h, "CapNhatDuLieuPhapLy")
            elif step.startswith("⚠ Lưu lại Nhập đơn"):
                self._open_task("B_openTask", "NhapDangKy", timeout=150, soBN=sbn)
                self._js("C_donTask", {"soBN": sbn, "dieuKienCapGiay": s.dieu_kien_cap_giay,
                                       "parcels": [{"thua": str(t.get("so_thua") or ""), "to": str(t.get("so_to") or "")}
                                                   for t in h.thua]}, timeout=240)
            elif step == "⚠ Cập nhật dữ liệu pháp lý":
                # Việt Yên (từ v44): mở tác vụ KHÔNG tích «Đã xử lý» trước (trang tự tích khi xong; Chuyển tiếp tích bù)
                self._open_task("HT_openTask", "CapNhatDuLieuPhapLy")
                r = self._js("HT_phapLy", {"soBN": sbn}, timeout=260) or {}
                if r.get("note"):             # trang báo "Không thể cập nhật" → đã Đồng ý, tích, làm tiếp (như tiện ích)
                    return {"note": r["note"], "warn": r["note"], "warn_code": "W-PHAPLY"}
            elif step == "⚠ Giấy tờ đính kèm":
                # video «Bước 4»: tích «Đã xử lý» rồi mở; thêm dòng ĐƠN ĐĂNG KÝ / GIẤY TỜ / THÔNG BÁO THỬA bằng «Tên tài liệu» + «+»
                docs = [{"name": d["name"], "motCua": True, **self._b64(d["path"])} for d in self._docs_giay_to(h)]
                r0 = self._open_task("B_openTask", "GiayToDinhKem", tickFirst=True) or {}
                self._js("B_giayTo", {"docs": docs, "fresh": not r0.get("here")}, timeout=600 + 30 * len(docs))
            elif step == "⚠ Lưu kho hồ sơ quét":
                # từ v44: 1 hồ sơ quét = Đơn đăng ký + Thông báo từng thửa (HT_lkOpen / HT_lkFile / HT_lkSave);
                # luồng cũ HT_luuKho (Đơn + Giấy tờ + Thông báo, tích trước) giữ ở _luu_kho_cu – không gọi
                return self._luu_kho(h, sbn)
            elif step == "⚠ Kết ISO":           # đã tick sẵn thì precheck() bỏ qua bước này trước khi tới đây
                if not getattr(s, "tu_ket_iso", True):
                    # Cài đặt bỏ «Tự Kết ISO» (kể cả khi người dùng mở sẵn cửa sổ Kết ISO): không bấm gì, dừng TB
                    raise StepError("W-KETISO-TAY", "Cài đặt đang để Kết ISO làm tay – app không bấm Kết ISO", safe=True)
                self._open_task("HT_openTask", "KetISO")
                r = self._js("HT_ketISO", timeout=150) or {}
                if r and not r.get("autoTick"):  # không tự tích thay trang – bước Chuyển tiếp sẽ dừng (M-KETISO)
                    note = r.get("note") or "Kết ISO xong mà ô «Đã xử lý» của Kết ISO chưa tự tích – xem trên VBDLIS"
                    return {"note": note, "warn": note, "warn_code": "W-KETISO-TICK"}
            elif step.startswith("Chuyển tiếp"):
                t = self._js("HT_ticks") or {}
                # Việt Yên: tích bù ô «Đã xử lý» còn thiếu của 5 tác vụ (Nhập đăng ký, Giấy tờ đính kèm… app không mở)
                # TRỪ Kết ISO (trang tự tích khi Kết ISO xong) rồi mới chuyển
                need = [c for c, v in t.items() if c != "KetISO" and c in C5_CODES and not v]
                if need:
                    self._js("B_ensureTicks", {"codes": need})
                if t and "KetISO" in t and not t["KetISO"]:
                    raise StepError("M-KETISO", "Kết ISO: trang chưa tự tích «Đã xử lý» – xem trên VBDLIS; "
                                                "đã Kết ISO thật thì tích tay rồi chạy lại")
                self._chuyen(s.tk_chuyen_vien, "Trả kết quả")   # cùng 1 chuyên viên
            elif step.startswith("⚠ Thực thi"):    # «⚠ Thực thi → Trả kết quả»
                self._js("W_execute")
            elif step == STEP_MO_LAI_TRA:          # hồ sơ về lại «Xử lý công việc» ở bước Trả kết quả
                self._tim_ho_so(h, "TraHoSo")
            elif step == STEP_TRA:
                self._open_task("HT_openTask", "TraHoSo")
                self._js("HT_traHoSo", {}, timeout=360)    # JS chờ tới 5 phút «Đang xử lý…»
            else:
                raise StepError("K-CHUAPORT", step)
            return None
        raise StepError("K-CHUAPORT", step)

    def _luu_kho(self, h: HoSo, sbn: str) -> dict:
        """⚠ Lưu kho hồ sơ quét (từ v44, DESIGN §3–4): mở tác vụ → HT_lkOpen → đẩy từng file (Đơn đăng ký, Thông báo
        từng thửa) bằng upload_scan_files (CAPTCHA: AI / người dùng giải rồi đẩy tiếp) → HT_lkSave («Cập nhật» 1 lần).
        Mọi lỗi TRƯỚC khi bấm «Cập nhật» là an toàn (safe=True → không khoá M-LUUKHO; cửa sổ Hồ sơ quét để nguyên
        khi gặp CAPTCHA → lần thử sau làm tiếp trên cửa sổ đó, không mở lại tác vụ)."""
        docs = self._check_files(h)
        names = [d["ten"] for d in docs]
        was = (getattr(self, "_qt_was", None) or {}).get("LuuKhoHoSoQuet")   # ô «Đã xử lý» lúc precheck (chỉ để JS ghi log)
        waiter = getattr(self, "_wait_captcha", None)
        resume = getattr(self, "_lk_resume", None) == h.tb
        self._lk_resume = None

        def safe(e: StepError) -> StepError:
            if e.code == "S-CAPTCHA":
                self._lk_resume = h.tb           # cửa sổ Hồ sơ quét còn mở → lần sau làm tiếp trên đó
            return e if e.safe else StepError(e.code, e.detail, safe=True)

        try:
            if not (resume and read_screen(self.detect_screen()).get("win") == "LuuKhoHoSoQuet"):
                self._open_task("HT_openTask", "LuuKhoHoSoQuet")
            r = self._js("HT_lkOpen", {"soBN": sbn, "names": names, "wasTicked": was}, timeout=240) or {}
        except StepError as e:
            raise safe(e) from e
        if r.get("noParcel"):
            raise StepError("W-TOAST-LOI", "Lưu kho: Thông tin đăng ký chưa có thửa đất", safe=True)
        if r.get("already"):
            return {"note": "Lưu kho: đã đủ hồ sơ quét từ trước – chỉ tích «Đã xử lý»"}
        by_path = {d["path"]: d for d in docs}

        def up(f: dict) -> dict:
            d = by_path.get(f.get("path"))
            if d is None:                        # không xảy ra: upload_scan_files lặp đúng ordered_scan_files như scan_docs
                raise StepError("W-THIEUFILE", f"file {f.get('path')} không thuộc danh sách Lưu kho")
            return self._js("HT_lkFile", {"ten": d["ten"], "moTa": d["moTa"], "loai": d["loai"],
                                          **self._b64(d["path"])}, timeout=300)

        try:
            ok = self.upload_scan_files(h, upload_fn=up, wait_captcha=waiter)
        except StepError as e:
            raise safe(e) from e
        if len(ok) < len(docs):                  # người dùng bấm Dừng khi đang chờ CAPTCHA – chưa bấm «Cập nhật»
            self._lk_resume = h.tb
            raise StepError("S-CAPTCHA", "Lưu kho: dừng khi chờ CAPTCHA", safe=True)
        loai_of = {d["ten"]: d["loai"] for d in docs}
        t_save = max(300, 120 + min(240, 12 * len(names)))   # JS chờ «Cập nhật» tới min(240, max(150, 12·n)) giây
        # sau = 1 lần gọi HT_lkSave TRƯỚC đã bấm «Cập nhật» (báo «CAPTCHA: sau khi bấm …»). JS chỉ biết lần gọi của nó:
        # gọi lại mà gặp hộp hỏi / ô CAPTCHA / lỗi «CHUA_LUU:» thì với bước này vẫn là SAU khi bấm → dừng = khoá M-LUUKHO
        sau = False
        # again = gọi lại sau khi chờ CAPTCHA: JS kiểm trang đã báo «… thành công» cho lần bấm «Cập nhật» trước chưa
        # (window.__vbdBlOk) → đã lưu thì đóng cửa sổ Hồ sơ quét, chờ Lưu kho hiện hồ sơ quét, KHÔNG bấm lại
        again = resume
        while True:
            try:
                r = self._js("HT_lkSave", {"names": names, "loaiOf": loai_of, "again": again}, timeout=t_save) or {}
            except StepError as e:
                if e.code != "S-CAPTCHA":
                    if sau and e.safe:           # «CHUA_LUU:» đúng cho riêng lần gọi này – lần trước đã bấm «Cập nhật»
                        raise StepError(e.code, e.detail) from e
                    raise                        # trước «Cập nhật» JS báo CHUA_LUU: (safe); sau khi bấm → khoá M-LUUKHO
                self._lk_resume = h.tb           # cửa sổ còn mở → lần thử sau không mở lại tác vụ
                # JS: «CAPTCHA: sau khi bấm «Cập nhật» …» = đã bấm; CAPTCHA khác (hộp hỏi xác thực đang mở) = chưa bấm
                sau = sau or (not e.safe and "sau khi bấm" in str(e.detail or ""))
                what = "sau khi bấm «Cập nhật»" if sau else "trước khi bấm «Cập nhật»"
                if waiter is not None and waiter(f"Lưu kho: CAPTCHA {what}"):
                    again = True
                    continue                     # gọi lại: JS nhận ra đã lưu → late; chưa lưu → kiểm rồi bấm
                if sau:                          # đã bấm «Cập nhật» mà dừng / không chờ được → engine khoá M-LUUKHO
                    raise StepError(e.code, e.detail) from e
                raise StepError("S-CAPTCHA", f"Lưu kho: CAPTCHA {what}", safe=True) from e
            if r.get("captcha"):                 # CAPTCHA TRƯỚC khi bấm «Cập nhật» của lần gọi này (JS chưa bấm)
                self._lk_resume = h.tb
                if waiter is not None and waiter("Lưu kho: CAPTCHA " + ("sau khi bấm «Cập nhật»" if sau
                                                                       else "trước khi Cập nhật")):
                    again = True
                    continue
                if sau:
                    raise StepError("S-CAPTCHA", "Lưu kho: CAPTCHA – lần gọi trước đã bấm «Cập nhật», dừng khi chờ")
                raise StepError("S-CAPTCHA", "Lưu kho: CAPTCHA trước khi Cập nhật – chưa bấm «Cập nhật»", safe=True)
            break
        self._lk_resume = None
        n_tb = sum(1 for d in docs if d["kind"] != "DDK")
        return {"note": f"Lưu kho: {TEN_DON} + {n_tb} Thông báo"
                        + (" (đã lưu trong lúc chờ CAPTCHA)" if r.get("late") else "")}

    def _luu_kho_cu(self, h: HoSo, sbn: str) -> None:
        """(không dùng từ v44 – giữ lại) Lưu kho kiểu cũ HT_luuKho: Đơn + Giấy tờ + Thông báo, tích «Đã xử lý» trước."""
        import os
        docs = [{"name": d["name"], "loai": d["loai"], "stem": os.path.splitext(os.path.basename(d["path"]))[0]}
                for d in self._docs_giay_to(h)]          # như tiện ích: Đơn + Giấy tờ (nếu có) + từng TB
        was = (getattr(self, "_qt_was", None) or {}).get("LuuKhoHoSoQuet")   # ô «Đã xử lý» TRƯỚC khi app tích
        self._open_task("HT_openTask", "LuuKhoHoSoQuet", tickFirst=True)
        r = self._js("HT_luuKho", {"soBN": sbn, "docs": docs, "wasTicked": was}, timeout=600 + 30 * len(docs))
        if r.get("noParcel"):
            raise StepError("W-TOAST-LOI", "Lưu kho: Thông tin đăng ký chưa có thửa đất")

    def screenshot(self, path: str) -> str:
        return path if self.sess.screenshot(path) else ""

    def close(self) -> None:
        self.sess.detach()


# ------------------------------------------------------------------ engine

class Engine:
    def __init__(self, ds: Dataset, settings, events: queue.Queue, store, runner_cls=None, shot_dir: str = "",
                 only: set[str] | None = None, here: dict | None = None):
        self.ds, self.s, self.events, self.store = ds, settings, events, store
        self.journal = None
        self._context = threading.local()
        self._journal_failed = False
        self.only = set(only) if only else None   # chỉ chạy các TB này (chạy riêng / chạy dòng đã chọn)
        # chạy ở màn hình đang mở: {n, tb, stage, win, sbn} – 1 TB, 1 luồng, làm đúng bước trên màn hình
        self.here = dict(here) if here else None
        if self.here:
            self.only = {self.here["tb"]}
        self.runner_cls = runner_cls or (DemoRunner if settings.mode == "demo" else RealRunner)
        self.shot_dir = shot_dir
        self.q: queue.Queue = queue.Queue()
        self._pause = threading.Event()
        self._pause.set()
        self._stop = threading.Event()
        self._page_changed = threading.Condition()
        self._page_requested = 0
        self._page_finished = 0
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
        self._sbn_lock = threading.Lock()
        self._sbn_rows: dict[int, tuple[list[dict], int]] = {}   # luồng → danh sách «Xử lý công việc» đã đọc
        self.ghi = None                  # ghi_mau.Session của lượt (chỉ chạy thật + bật Ghi mẫu)

    # ---- điều khiển (gọi từ luồng giao diện)
    def eligible(self) -> list[HoSo]:
        out = []
        last = STAGE_LEVEL[self.s.stages[-1]] if self.s.stages else 0
        for h in self.ds.hoso:
            if h.blocked or (self.only is not None and h.tb not in self.only):
                continue
            if h.status == ST_KIEMTAY or self.store.pending_marks(h.tb):
                continue
            if self.here is None and self.store.get(h.tb).get("hoan"):
                continue                 # ⏸ Tạm hoãn (người dùng đặt) – không chạy tới khi đổi trạng thái
            if self.here is None and DONE_LEVEL.get(self._base_status(h), 0) >= last:
                continue
            out.append(h)
        # TB chưa làm bước nào chạy trước, TB đã qua một phần (○, ◐) chạy sau – không làm lẫn lộn.
        # sort ổn định: trong cùng nhóm vẫn giữ thứ tự hàng Excel.
        out.sort(key=lambda h: DONE_LEVEL.get(self._base_status(h), 0))
        return out

    def start(self) -> int:
        jobs = self.eligible()
        self.run_order = {h.tb: i for i, h in enumerate(jobs, 1)}
        for h in jobs:
            h.status, h.step, h.worker = ST_CHO, "", ""
            self._emit_tb(h)
            self.q.put(h)
        self.total = len(jobs)
        ids = config.parse_luong(getattr(self.s, "chi_luong", ""), self.s.workers)[0] or [1]
        if self.here:
            ids = [int(self.here["n"])]
        ids = ids[:len(jobs)]
        n = len(ids)
        self.alive = n
        self.ghi = None
        if n and isinstance(self.runner_cls, type) and issubclass(self.runner_cls, RealRunner) and getattr(self.s, "ghi_mau", "tat") in ("mot", "tatca"):
            try:
                from .ghi_mau import Session as GhiMau
                self.ghi = GhiMau(self.ds, self.s, ids)
                self.events.put(("log", "ℹ", f"Ghi mẫu cho web giả lập: luồng {', '.join(map(str, sorted(self.ghi.lanes)))}"
                                 f" → {self.ghi.dir}"))
            except Exception as exc:
                self.ghi = None
                self.events.put(("log", "⚠", f"Không bật được Ghi mẫu: {type(exc).__name__}: {exc}"))
        if n:
            self.journal = RunJournal(self.ds.path)
            mode = "Mô phỏng" if self.s.mode == "demo" else "Chrome thật"
            self._log("ℹ", f"{mode} · {len(jobs)} TB · giai đoạn {', '.join(self.s.stages)}"
                      + (" · chạy thử" if self.s.dry_run else ""))
        for i in ids:
            t = threading.Thread(target=self._worker, args=(i,), name=f"luong-{i}", daemon=True)
            self.threads.append(t)
            t.start()
        if not n:
            self.events.put(("done", None, {"msg": "Không có TB nào cần chạy", **self.counts}))
        return len(jobs)

    def pause(self):
        with self._page_changed:
            self._pause.clear()

    def resume(self):
        with self._page_changed:
            self._pause.set()
            self._page_changed.notify_all()

    def stop(self):
        with self._page_changed:
            self._stop.set()
            self._pause.set()
            self._page_changed.notify_all()
        self.resume_captcha()

    @contextmanager
    def _page_turn(self, h: HoSo, step: str):
        """Mỗi nhóm tối đa 4 yêu cầu, theo thứ tự tới. Nhóm sau chờ cả nhóm trước xong."""
        if step in (STEP_DA_CO_SBN, "Điền người nộp", "Đối chiếu"):
            self._pause.wait()
            yield not self._stop.is_set()
            return

        with self._page_changed:
            group = self._page_requested // PAGE_BATCH_SIZE
            self._page_requested += 1

            def ready():
                return self._stop.is_set() or (self._pause.is_set() and
                                               group == self._page_finished // PAGE_BATCH_SIZE)

            if not ready():
                previous_step = h.step
                self._set(h, step=f"Chờ nhóm tải {group + 1} · {step}")
                self._page_changed.wait_for(ready)
                self._set(h, step=previous_step)
            admitted = not self._stop.is_set()
        try:
            yield admitted
        finally:
            if admitted:
                with self._page_changed:
                    self._page_finished += 1
                    if self._page_finished % PAGE_BATCH_SIZE == 0:
                        self._page_changed.notify_all()

    def resume_captcha(self, n: int | None = None) -> list[int]:
        """Người dùng bấm «Tiếp tục» sau khi giải CAPTCHA trên Chrome. Trả về các luồng đã nhận yêu cầu kiểm tra lại."""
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

    def wait_for_captcha(self, n: int, runner, h: HoSo, step: str = "", detail: str = "",
                         *, manual_only: bool = False) -> bool:
        """Phát hiện CAPTCHA → thử AI kéo slider. Không được thì đưa Chrome lên trước,
        báo «Vui lòng giải CAPTCHA», chờ tới khi đã kiểm tra CAPTCHA biến mất. Nút «Tiếp tục» yêu cầu kiểm tra ngay.
        Trả về False nếu bị Dừng."""
        ready = getattr(getattr(runner, "sess", None), "manual_input_ready", None)
        has_fn = getattr(runner, "has_captcha", None)

        def page_clear():
            try:
                if callable(ready):
                    return ready() is True
                return callable(has_fn) and has_fn() is False
            except Exception:
                return False

        if not manual_only and self._try_ai_captcha(n, runner, h, detail or step) and (not callable(ready) or page_clear()):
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
        try:                              # console cp1252 / pythonw (không có stdout) → bỏ qua, không làm chết luồng
            print(f"[L{n} TB {h.tb}] {msg}", flush=True)
        except (UnicodeEncodeError, OSError, AttributeError, ValueError):
            pass
        self._log("⚠", f"L{n} TB {h.tb}: {msg}")
        self._w(n, "captcha", msg, h.tb)
        self._set(h, step=f"⚠ {msg}")
        ev = threading.Event()
        with self._lock:
            self._captcha_ev[n] = ev
        try:
            while not self._stop.is_set():
                ev.wait(timeout=self.captcha_poll)
                ev.clear()
                if self._stop.is_set():
                    break
                if not page_clear():
                    continue
                result = self._after_captcha(n, runner, h, ctx)
                if not (isinstance(result, dict) and result.get("captcha")) and page_clear():
                    break
                self._set(h, step=f"⚠ {msg}")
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

    def _after_captcha(self, n: int, runner, h: HoSo, ctx: str = "") -> dict | None:
        """Sau khi qua CAPTCHA: hỏi trang đang ở bước nào (runner.after_captcha → JS CAP_after), đóng hộp chỉ báo
        «… thành công» còn mở, ghi nhật ký. Bước đang dở được chạy tiếp / gọi lại bởi nơi gọi (bước nào cũng tự kiểm
        trang trước khi làm, Lưu kho kiểm «đã lưu chưa» → không bấm «Cập nhật» lần hai). Lỗi ở đây không chặn luồng."""
        fn = getattr(runner, "after_captcha", None)
        if not callable(fn):
            return None
        who = f"L{n} TB {h.tb}"
        self._set(h, step="Kiểm trang sau CAPTCHA")
        try:
            r = fn()
        except Exception as e:
            why = e.detail if isinstance(e, StepError) else type(e).__name__
            self._log("⚠", f"{who}: không kiểm được trang sau CAPTCHA ({why}) – vẫn làm tiếp {ctx}".rstrip())
            r = None
        if not isinstance(r, dict):
            self._set(h, step=f"Làm tiếp sau CAPTCHA{(' – ' + ctx) if ctx else ''}")
            return None
        for c in r.get("closed") or []:
            t = " – ".join(x for x in (str(c.get("title") or "").strip(), str(c.get("text") or "").strip()) if x)
            self._log("ℹ", f"{who}: sau CAPTCHA đóng hộp «{t[:160]}»")
        here = str((r.get("here") or {}).get("text") or "").strip()
        if here:
            self._log("ℹ", f"{who}: sau CAPTCHA trang đang ở: {here[:300]}")
        if r.get("captcha"):
            self._log("⚠", f"{who}: CAPTCHA vẫn còn hiện sau khi chờ – làm tiếp, bước sau gặp lại sẽ chờ bạn giải")
        dlg = r.get("dlg") or {}
        if dlg:
            t = " – ".join(x for x in (str(dlg.get("title") or "").strip(), str(dlg.get("text") or "").strip()) if x)
            self._log("⚠", f"{who}: trang đang hiện hộp «{t[:160]}» – app không bấm, bước tiếp theo sẽ xét")
        self._set(h, step=f"Làm tiếp sau CAPTCHA{(' – ' + ctx) if ctx else ''}")
        return r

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
        msg = diagnostic_text(msg)
        try:
            if self.journal is not None:
                self.journal.write(level, msg, *getattr(self._context, "step", ()))
        except OSError as exc:
            if not self._journal_failed:
                self.events.put(("log", "⚠", f"Không ghi được nhật ký bước: {exc}"))
                self._journal_failed = True
        self.events.put(("log", level, f"{datetime.now():%H:%M:%S} {msg}"))

    def _worker(self, n: int) -> None:
        runner = None
        try:
            try:
                runner = self.runner_cls(n, self.s, self.seed)
                me = runner.open()
                self._w(n, "chạy", f"Phiên {me}")
                if self.ghi is not None and hasattr(runner, "ghi"):
                    try:
                        runner.ghi = self.ghi.recorder(n)
                    except Exception:
                        runner.ghi = None
            except StepError as e:
                self._w(n, "lỗi", catalog.describe(e.code) + (f" ({e.detail})" if e.detail else ""))
                self._log("⛔", f"Luồng {n}: Không bắt đầu được · {catalog.describe(e.code)} · {e.detail}")
                return
            except Exception as exc:
                detail = f"Không khởi tạo được luồng · {type(exc).__name__}: {exc}"
                self._w(n, "lỗi", detail)
                self._log("⛔", f"Luồng {n}: {detail}")
                return
            fails = 0
            while not self._stop.is_set():
                try:
                    h = self.q.get_nowait()
                except queue.Empty:
                    break
                self._w(n, "chạy", f"TB {h.tb}", h.tb)
                self._context.step = ("", "Kiểm phiên", 1)
                try:
                    res = self._run_tb(n, runner, h)
                except StepError as exc:
                    res = self._handle(n, h, exc, h.step, runner)
                except Exception as exc:
                    import traceback
                    from os.path import basename
                    frame = traceback.extract_tb(exc.__traceback__)[-1]
                    detail = f"{type(exc).__name__} tại {basename(frame.filename)}:{frame.lineno} ({frame.name}): {exc}"
                    marks = self.store.pending_marks(h.tb)
                    code = "M-CHUARO" if marks else "K-NGOAILE"
                    res = self._handle(n, h, StepError(code, detail), h.step, runner)
                self._context.step = ()
                if res in ("ok", "fail", "fail_soft", "lock", "skip", "fail_stop"):  # R8: include fail_stop
                    with self._lock:
                        self.finished += 1
                        done = self.finished
                    self.events.put(("progress", None, {"done": done, "total": self.total}))
                if res in ("fail", "lock", "fail_stop"):        # R7
                    fails += 1
                elif res != "fail_soft":                     # thiếu file / chưa tới lượt: không tính, không xoá chuỗi
                    fails = 0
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
            rec = getattr(runner, "ghi", None)
            if rec is not None:
                try:
                    rec.close()
                except Exception:
                    pass
            try:
                runner.close()
            except Exception:
                pass
            with self._lock:
                self.alive -= 1
                last = self.alive == 0
            if last:
                if self.ghi is not None:
                    try:
                        self.events.put(("log", "ℹ", self.ghi.summary()))
                    except Exception:
                        pass
                if self.journal is not None:
                    try:
                        self.journal.close()
                    except OSError as exc:
                        self.events.put(("log", "⚠", f"Không đóng được file nhật ký bước: {exc}"))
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

    def _done_after(self, h: HoSo, stage: str) -> str:
        """Giai đoạn đã xong sau khi làm xong `stage` – không hạ mức đã ghi (chạy lẻ 1 giai đoạn trước đó)."""
        cur = self._base_status(h)
        return cur if DONE_LEVEL.get(cur, 0) > STAGE_LEVEL[stage] else STAGE_STATUS[stage]

    def _sau_thuc_thi(self, h: HoSo) -> bool:
        """Lần trước đã xác nhận «⚠ Thực thi → Trả kết quả» (mốc 'xacnhan', kể cả đã chuyển vào lịch sử khi Đã kiểm)
        mà TB chưa ✓ Xong → giai đoạn C chỉ còn mở lại hồ sơ + Trả hồ sơ (như sau_luu của Tiếp nhận).
        Chỉ xét mốc «⚠ Thực thi …» CUỐI CÙNG (vd. sau đó lại có «⚠ Thực thi → Lãnh đạo» thì không tính)."""
        fn = getattr(self.store, "mark_names", None)
        if not callable(fn):
            return False
        xs = [x for x in fn(h.tb, "xacnhan") if str(x).startswith("⚠ Thực thi")]
        return bool(xs) and xs[-1] == STEP_THUCTHI_KQ

    def _fail(self, n: int, h: HoSo, code: str, detail: str, status: str, step: str) -> None:
        msg = catalog.describe(code) + (f" ({detail})" if detail else "")
        h.errors.append(f"{code} – {msg.split(' – ', 1)[-1]}")
        self._set(h, status=status, step=step,
                  finished_at=f"{datetime.now():%d/%m/%Y %H:%M:%S}")
        self.store.update(h.tb, status=status, step=step, errors=h.errors[-5:], worker=f"L{n}",
                          finished_at=h.finished_at, screenshot=h.screenshot)
        self._log("⛔" if status != ST_KIEMTAY else "⚠",
                  f"L{n} TB {h.tb}: {status} ở bước «{step}» · {msg}"
                  + (f" · Ảnh lỗi: {h.screenshot}" if h.screenshot else ""))

    def _skip(self, n: int, h: HoSo, code: str, issue: str, msg: str) -> str:
        h.issues.append(Issue(code, WARN, issue, tb=h.tb))
        self._set(h, status=self._base_status(h), step="")
        with self._lock:
            self.counts["skip"] = self.counts.get("skip", 0) + 1
        self._log("⚠", f"L{n} TB {h.tb}: {code} · {msg}")
        return "skip"

    def _do_sbn(self, n: int, runner, h: HoSo) -> str:
        """Dữ liệu cũ (đã qua 2 bước, Excel không có Số biên nhận): đọc danh sách «Xử lý công việc» (CHỈ ĐỌC)
        và ghép theo họ tên chủ / người nộp + số tờ_thửa. Chỉ nhận khi đúng 1 dòng chắc chắn – không đoán.
        Trả "" nếu đã gán được Số biên nhận, ngược lại là lý do bỏ qua TB."""
        fn = getattr(runner, "rows_xu_ly", None)
        if not callable(fn):
            return "chạy Tiếp nhận trước hoặc ghi vào Excel"
        from . import parsing as P
        from . import sbn_match
        with self._sbn_lock:             # các luồng không nhận trùng 1 dòng
            got = self._sbn_rows.get(n)
            if got is None:
                self._log("ℹ", f"L{n}: đọc danh sách «Xử lý công việc» để dò Số biên nhận (chỉ đọc)…")
                got = self._sbn_rows[n] = fn()
                self._log("ℹ", f"L{n}: đọc {len(got[0])}/{got[1]} hồ sơ trong «Xử lý công việc»")
            rows, total = got
            if total > len(rows):
                return f"chỉ đọc được {len(rows)}/{total} hồ sơ trong «Xử lý công việc», không chắc"
            taken, cands = {}, []
            for x in self.ds.hoso:
                v = x.so_bien_nhan or str(self.store.get(x.tb).get("so_bien_nhan") or "")
                if v and x.tb != h.tb:
                    taken[P.norm(v)] = x.tb      # TB đã có số: giữ dòng của nó, không tranh dòng khác
                else:
                    cands.append(x)
            m = next((m for m in sbn_match.match(cands, rows, taken) if m.tb == h.tb), None)
            if m is None or m.result != sbn_match.SURE or not m.sbn:
                res = m.result if m else sbn_match.NONE
                return f"dò trong «Xử lý công việc»: {res}" + (f" – {m.note}" if m and m.note else "")
            h.so_bien_nhan = str(m.row.get("soBN") or m.sbn) if m.row else m.sbn
        self.store.update(h.tb, so_bien_nhan=h.so_bien_nhan)
        self._emit_tb(h)
        self._log("✓", f"L{n} TB {h.tb}: dò được Số biên nhận {h.so_bien_nhan} "
                       f"({sbn_match.row_label(m.row)[:140] if m.row else ''})" + (f" – {m.note}" if m.note else ""))
        return ""

    def _run_tb(self, n: int, runner, h: HoSo) -> str:
        h.errors = []
        h.finished_at = h.screenshot = ""
        if isinstance(runner, RealRunner):
            runner._last_route = ""
            people = list(h.chu) + [h.nguoi_nop or {}]
            private = {str(p.get(k) or "").strip() for p in people
                       for k in ("ho_ten", "dia_chi", "so_giay_to", "ngay_sinh")}
            private.add(h.dia_chi or "")
            masks = sorted((v for v in private if len(v) >= 4), key=len, reverse=True)

            def report_page(operation, line):
                for value in masks:
                    line = line.replace(value, "[ẩn]")
                level = "⚠" if "cảnh báo" in line.lower() or "⚠" in line else "ℹ"
                self._log(level, f"L{n} TB {h.tb}: {operation} · {line}")
            runner.report_page = report_page
        h.issues = [i for i in h.issues if i.code[:2] not in ("W-", "K-", "S-", "M-")]
        self._set(h, status=ST_DANG, worker=f"L{n}", step="Kiểm phiên")
        sbn_app = str(self.store.get(h.tb).get("so_bien_nhan") or "")   # số app đọc được sau Lưu hồ sơ
        if not h.so_bien_nhan:           # Số biên nhận VBDLIS đã cấp ở lần chạy trước (Excel để trống)
            h.so_bien_nhan = sbn_app
        here = self.here
        self._log("ℹ", f"L{n} TB {h.tb}: " + (
            f"Chạy từ màn hình đang mở · giai đoạn {here['stage']} · tác vụ {here.get('win') or 'quy trình'}"
            f" · đã tích: {', '.join(here.get('ticked') or []) or 'chưa có'}" if here else "Bắt đầu theo quy trình"))
        if here:
            if not h.so_bien_nhan and here.get("sbn"):    # số đọc trên màn hình (người dùng đã xác nhận)
                h.so_bien_nhan = str(here["sbn"])
                self.store.update(h.tb, so_bien_nhan=h.so_bien_nhan)
                self._emit_tb(h)
            runner.here = {"win": str(here.get("win") or ""),
                           "nd_ticked": "NhapDangKy" in (here.get("ticked") or ()),
                           "ds": here.get("variant") == "ds", "variant": str(here.get("variant") or "")}
        try:
            runner.begin_tb(h)
        except StepError as e:
            return self._handle(n, h, e, "Kiểm phiên", runner)
        level = DONE_LEVEL.get(self._base_status(h), 0)
        if here:
            try:
                plans = [(here["stage"], here_plan(h, here["stage"], str(here.get("win") or ""),
                                                   here.get("ticked") or (), variant=str(here.get("variant") or "")))]
            except ValueError as e:
                return self._handle(n, h, StepError("W-MANHINH", str(e)), STEP_HERE, None)
        else:
            plans = None
        if not here and "C" in self.s.stages and level == STAGE_LEVEL["C"] - 1 and not h.so_bien_nhan:
            try:
                with self._page_turn(h, "Dò số biên nhận") as admitted:
                    if not admitted:
                        self._set(h, status=self._base_status(h), step="Dừng trước «Dò số biên nhận»")
                        return "stopped"
                    why = self._do_sbn(n, runner, h)
            except StepError as e:
                return self._handle(n, h, e, "Dò số biên nhận", None)
            if why:
                return self._skip(n, h, "W-SBN-THIEU", f"TB {h.tb}: chưa có Số biên nhận – {why}",
                                  f"bỏ qua – chưa có Số biên nhận ({why}); dùng «Dò số biên nhận» để chọn tay")
        if plans is None:
            plans = [(st, None) for st in self.s.stages]
        ran_b = False
        for stage, steps in plans:
            idx = STAGE_LEVEL[stage]
            self._context.step = (stage, "", None)
            if stage == "C" and ran_b and not here and getattr(runner, "CHO_LD", False):
                # vừa chuyển Lãnh đạo: hồ sơ chưa về «Xử lý công việc» → dừng ở ◐, lượt sau tự làm 5 tác vụ
                self._log("ℹ", f"L{n} TB {h.tb}: đã chuyển Lãnh đạo – chờ ký, lượt chạy sau làm 5 tác vụ")
                break
            if here:
                pass                     # người dùng đã mở đúng bước trên VBDLIS → không xét giai đoạn đã xong / còn thiếu
            elif level >= idx:
                self._log("ℹ", f"L{n} TB {h.tb}: Bỏ qua {STAGE_NAME[stage]} · đã hoàn thành ở lượt trước")
                continue
            elif level < idx - 1:
                prev = STAGE_NAME.get('ABC'[idx - 2], '')
                if stage == "B" and not h.so_bien_nhan:
                    # chỉ chọn Nhập đơn mà TB chưa qua Tiếp nhận (chưa có Số biên nhận): không tạo hồ sơ mới
                    return self._skip(n, h, "W-SBN-THIEU", f"TB {h.tb}: chưa có Số biên nhận – chưa qua {prev}",
                                      f"bỏ qua – chưa có Số biên nhận (chưa qua {prev}); chỉ chạy Nhập đơn thì app "
                                      "không tạo hồ sơ mới – chọn cả Tiếp nhận, hoặc ghi Số biên nhận (15 số) vào "
                                      "Excel và đặt Trạng thái")
                return self._skip(n, h, "W-THIEUBUOC", f"TB {h.tb}: chưa qua giai đoạn trước {prev}",
                                  f"bỏ qua – chưa qua {prev} (đã làm trên VBDLIS thì đặt Trạng thái ở ô «Hồ sơ đang chọn»)")
            sau_luu = stage == "A" and bool(sbn_app) and h.so_bien_nhan == sbn_app
            sau_tt = stage == "C" and not here and self._sau_thuc_thi(h)
            if sau_tt:
                self._log("ℹ", f"L{n} TB {h.tb}: đã Thực thi → Trả kết quả ở lần trước – chỉ còn Trả hồ sơ")
            for step, mcode in (steps if steps is not None else plan_steps(h, stage, sau_luu, sau_thuc_thi=sau_tt)):
                self._context.step = (stage, step, 1)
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
                pre = getattr(runner, "precheck", None)
                ready = getattr(getattr(runner, "sess", None), "manual_input_ready", None)
                wait_for_hand = False
                while True:
                    if wait_for_hand:
                        if not self.wait_for_captcha(n, runner, h, step, manual_only=True):
                            return "stopped"
                        self._set(h, step=f"{STAGE_NAME[stage]}: {step}")
                        wait_for_hand = False
                    pressed = False
                    self._context.step = (stage, step, attempt + 1)
                    try:
                        with self._page_turn(h, step) as admitted:
                            if not admitted:
                                self._set(h, status=self._base_status(h), step=f"Dừng trước «{step}»")
                                return "stopped"
                            if callable(ready) and ready() is not True:
                                wait_for_hand = True
                                continue
                            began = time.monotonic()
                            self._log("ℹ", f"L{n} TB {h.tb}: {stage} · {step} · bắt đầu lần {attempt + 1}")
                            if mcode and callable(pre) and pre(h, stage, step):
                                self._log("✓", f"L{n} TB {h.tb}: «{step}» đã làm trước đó – bỏ qua")
                                break
                            if mcode:
                                self.store.mark(h.tb, "bam", step)
                                pressed = True
                            res = runner.do(h, stage, step, attempt)
                        sbn = res.get("so_bien_nhan") if isinstance(res, dict) else None
                        if sbn:                  # Bắc Lũng: VBDLIS cấp Số biên nhận lúc Lưu hồ sơ → ghi lại ngay
                            h.so_bien_nhan = str(sbn)
                            self.store.update(h.tb, so_bien_nhan=h.so_bien_nhan)
                            self._emit_tb(h)
                            self._log("✓", f"L{n} TB {h.tb}: Số biên nhận {h.so_bien_nhan}")
                        note = res.get("note") if isinstance(res, dict) else None
                        if note:
                            self._log("ℹ", f"L{n} TB {h.tb}: {note}")
                        warn = res.get("warn") if isinstance(res, dict) else None
                        if warn:                 # ghi chú vào TB (cột lỗi/ghi chú) rồi làm tiếp
                            h.issues.append(Issue(res.get("warn_code") or "W-GHICHU", WARN, warn, tb=h.tb, where=step))
                            self._emit_tb(h)
                        if mcode:
                            self.store.mark(h.tb, "xacnhan", step)
                        self._log("✓", f"L{n} TB {h.tb}: {step} · hoàn thành sau {time.monotonic() - began:.2f} s")
                        if self._stop.is_set():
                            return "stopped"
                        break
                    except StepError as e:
                        self.events.put(("step_issue", n, (h.tb, h.step, e.code)))
                        screen = runner.screen_summary() if isinstance(runner, RealRunner) else ""
                        evidence = " · ".join(x for x in (e.operation, e.detail, screen) if x)
                        self._log("⚠", f"L{n} TB {h.tb}: {stage} · {step} · lần {attempt + 1} · "
                                  f"{e.code} sau {time.monotonic() - began:.2f} s · {evidence}")
                        if mcode and pressed and getattr(e, "safe", False):   # trang không lưu gì, cửa sổ đã đóng → không khoá M
                            self.store.drop_bam(h.tb, step, e.code)
                            pressed = False
                        if mcode and pressed and e.code[:2] != "M-":   # lỗi trước khi bấm → không khoá M
                            e = StepError(mcode, f"{e.code} sau khi bấm «{step}» · {evidence}")
                        act = catalog.action_of(e.code)
                        if act == "wait_captcha" and self._stop.is_set():
                            # đã bấm Dừng khi đang chờ CAPTCHA (vd. Lưu kho, chưa bấm «Cập nhật»): dừng luôn, không gọi
                            # AI giải lại; mốc «đã bấm» đã gỡ (safe) → lượt sau làm lại bước này
                            self._set(h, status=self._base_status(h), step=f"Dừng khi chờ CAPTCHA ({step})")
                            return "stopped"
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
                            h.issues.append(Issue(e.code, WARN, f"{catalog.describe(e.code)} · {e.detail}", tb=h.tb, where=step))
                            self._emit_tb(h)
                            self._log("⚠", f"L{n} TB {h.tb}: {e.code} – {catalog.ACTION_VI[act].lower()}")
                            break
                        if e.code == "W-KETISO-TAY" and not pressed:
                            # Cài đặt để Kết ISO làm tay: dừng TB TRƯỚC khi bấm Kết ISO, giữ trạng thái (không lỗi, không
                            # khoá); Kết ISO tay xong (ô «Đã xử lý» tích) → lượt sau precheck bỏ qua bước này, làm tiếp
                            return self._skip(n, h, "W-KETISO-TAY",
                                              f"TB {h.tb}: {catalog.describe('W-KETISO-TAY')}",
                                              "bỏ qua – Kết ISO làm tay (Cài đặt bỏ «Tự Kết ISO»): Kết ISO trên VBDLIS "
                                              "rồi chạy lại, app tự bỏ qua bước đã tích")
                        if e.code == "W-SBN-THIEU" and not pressed:
                            return self._skip(n, h, "W-SBN-THIEU",
                                              f"TB {h.tb}: chưa có Số biên nhận – {e.detail or 'chưa qua Tiếp nhận'}",
                                              "bỏ qua – chưa có Số biên nhận: chạy Tiếp nhận trước hoặc ghi Số biên "
                                              "nhận (15 số) vào Excel")
                        if stage == "C" and not here and e.code == "W-KHONGTHAYHS" and step == STEP_MO_LAI_TRA:
                            # đã Thực thi → Trả kết quả mà không thấy hồ sơ để Trả: có thể đã trả (tay / lần trước) →
                            # không tính lỗi, người dùng kiểm trên VBDLIS
                            return self._skip(n, h, "W-KHONGTHAYHS",
                                              f"TB {h.tb}: không thấy hồ sơ ở «Xử lý công việc» để Trả hồ sơ – có thể "
                                              "đã trả rồi; kiểm trên VBDLIS, đã trả thì đặt Trạng thái ✓ Xong",
                                              "bỏ qua – không thấy hồ sơ để Trả hồ sơ (có thể đã trả) – kiểm trên VBDLIS")
                        if stage == "C" and not here and e.code == "W-KHONGTHAYHS":
                            # chưa thấy hồ sơ ở «Xử lý công việc»: thường là Lãnh đạo chưa ký / chưa chuyển về →
                            # giữ ◐, không tính lỗi, lượt sau tự thử lại
                            return self._skip(n, h, "W-CHOHOSO-LD",
                                              f"TB {h.tb}: chưa thấy hồ sơ ở «Xử lý công việc» – có thể Lãnh đạo chưa "
                                              "ký / chưa chuyển về, hoặc sai Số biên nhận",
                                              "bỏ qua – chưa thấy hồ sơ ở «Xử lý công việc» (đang chờ Lãnh đạo ký?)")
                        return self._handle(n, h, e, step, runner)
            if here and here.get("win"):
                # chỉ làm 1 tác vụ đang mở → giai đoạn chưa xong, không ghi «đã xong»
                self.store.update(h.tb, status=self._base_status(h), step="", worker=f"L{n}")
                self._log("✓", f"L{n} TB {h.tb}: xong tác vụ «{WIN_NAME.get(here['win'], here['win'])}» "
                               "trên màn hình đang mở")
                continue
            level = max(level, idx)
            ran_b = ran_b or stage == "B"
            self.store.update(h.tb, status=STAGE_STATUS[stage], done=self._done_after(h, stage), step="", worker=f"L{n}")
            if stage != plans[-1][0]:  # R9: only emit for intermediate stages; last stage uses line below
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
            try:
                h.screenshot = runner.screenshot(os.path.join(self.shot_dir, f"TB{h.tb}_{datetime.now():%Y%m%d_%H%M%S_%f}.png"))
            except Exception as exc:
                h.screenshot = ""
                self._log("⚠", f"L{n} TB {h.tb}: Không chụp được ảnh ở «{step}» ({type(exc).__name__})")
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
                self._log("⛔", f"L{n} TB {h.tb}: {e.code} ở «{step}» · {e.detail} · trả lại hàng đợi")
                return "stop_worker"
            else:
                self._fail(n, h, e.code, e.detail, ST_LOI, step)
                with self._lock:  # R7: count the permanent fail
                    self.counts["fail"] += 1
                return "fail_stop"  # R8: distinct code so _worker includes TB in finished
        self._fail(n, h, e.code, e.detail, ST_LOI, step)
        with self._lock:
            self.counts["fail"] += 1
        return "fail_soft" if e.code in NO_BREAKER else "fail"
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
_SOURCES['vbdlis_auto.ui'] = r'''"""Giao diện tkinter – một cửa sổ, đi theo 4 bước cố định: 1 Cài đặt → 2 Dữ liệu → 3 Chạy → 4 Kết quả.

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
'''

# MODULE: vbdlis_auto.journal
_SOURCES['vbdlis_auto.journal'] = r'''
"""Nhật ký bước chạy theo file dữ liệu, ghi nối tiếp và đọc tuần tự khi xuất Excel."""
import json
import os
import re
import threading
from collections import deque
from datetime import datetime
from uuid import uuid4

from . import config
from .state import _key


def diagnostic_text(value):
    """Bỏ thông tin xác thực khỏi thông báo kỹ thuật của trang hoặc driver."""
    text = re.sub(r"(?i)(https?://[^\s?#]+)[?#][^\s]*", r"\1", str(value))
    text = re.sub(r"(?i)\b(password|mật khẩu|otp|access_token|refresh_token|cookie|authorization)"
                  r"(['\"]?\s*[:=]\s*['\"]?)(?:Bearer\s+)?[^\s,;\"']+", r"\1\2[ẩn]", text)
    return re.sub(r"(?i)data:[\w.+/-]+;base64,[a-z0-9+/=]+", "[tệp]", text)


def history_path(source):
    return os.path.join(config.data_dir(), "logs", f"buoc_{_key(source)}.jsonl")


def records(source):
    try:
        stream = open(history_path(source), encoding="utf-8")
    except FileNotFoundError:
        return
    with stream:
        for line in stream:
            try:
                row = json.loads(line)
            except ValueError:  # lần trước mất điện giữa bản ghi
                continue
            if isinstance(row, list) and len(row) == 9:
                yield row


def tb_tail(source, tb, offset):
    """Chỉ đọc phần mới. Một dòng đang được ghi sẽ được đọc ở lượt tiếp."""
    lines = deque(maxlen=2000)
    try:
        stream = open(history_path(source), "rb")
    except FileNotFoundError:
        return 0, lines
    with stream:
        size = os.fstat(stream.fileno()).st_size
        stream.seek(offset if offset <= size else 0)
        while stream.tell() < size:
            start = stream.tell()
            raw = stream.readline()
            if not raw.endswith(b"\n"):
                return start, lines
            try:
                row = json.loads(raw)
            except (UnicodeError, ValueError):
                continue
            if isinstance(row, list) and len(row) == 9 and row[3] == tb:
                lines.append(f"{row[0]}  {row[7]}  L{row[2]}  {row[8]}")
        return stream.tell(), lines


class RunJournal:
    def __init__(self, source):
        self.path = history_path(source)
        self.run = uuid4().hex[:10]
        self.lock = threading.Lock()
        self.stream = None

    def write(self, level, message, stage="", step="", attempt=None):
        # Cùng cấu trúc thông điệp với bảng hoạt động. TB là một trường riêng trong file.
        match = re.match(r"(?:L|Luồng )(\d+)(?: TB ([^:]+))?:\s*", message)
        worker, tb = match.groups(default="") if match else ("", "")
        row = [datetime.now().isoformat(sep=" ", timespec="milliseconds"), self.run, worker, tb,
               stage, step, attempt, level, message[match.end():] if match else message]
        with self.lock:
            if self.stream is None:
                self.stream = open(self.path, "a", encoding="utf-8")
            self.stream.write(json.dumps(row, ensure_ascii=False) + "\n")
            self.stream.flush()

    def close(self):
        with self.lock:
            if self.stream:
                self.stream.close()
                self.stream = None
'''

# ==============================================================================
# MODULE: vbdlis_auto.ghi_mau (ghi_mau.py)
# ==============================================================================
_SOURCES['vbdlis_auto.ghi_mau'] = r'''"""Ghi mẫu trang VBDLIS trong lúc chạy thật → dữ liệu cho web giả lập (xem phat_lai_mau.py).

Nguyên tắc:
- KHÔNG gửi thêm yêu cầu nào lên VBDLIS. Phản hồi mạng lấy bằng CDP Network.getResponseBody – đọc từ bộ nhớ
  của Chrome cho chính lượt tải trang vừa làm; ảnh chụp trang đọc DOM đang có bằng Selenium.
- KHÔNG làm hỏng lượt chạy: mọi lỗi của phần ghi bị nuốt; hết hạn mức thì tự ngừng nghe mạng.
- KHÔNG lưu dữ liệu thật: họ tên, số giấy tờ, địa chỉ, số biên nhận, tài khoản, mã phiên… được thay bằng dữ liệu
  giả NGAY trước khi ghi xuống đĩa (khoá thay đổi theo từng lượt, chỉ nằm trong bộ nhớ). Không lưu cookie / tiêu đề
  yêu cầu / thân yêu cầu POST. Trang đăng nhập SSO / OTP không ghi. Tài liệu nhị phân (PDF…) không ghi.
- 32 luồng: mặc định chỉ 1 luồng ghi; chế độ «mọi luồng» thì mỗi luồng ghi thư mục L<n> riêng, hạn mức
  (số mẫu mỗi loại, dung lượng tổng) dùng chung qua Quota có khoá → không ghi trùng 32 lần.

Thư mục một lượt: <data_dir>/ghi-mau/<yyyymmdd-hhmmss>/L<n>/{chi_muc.jsonl, trang/, mang/, tainguyen/}
"""
from __future__ import annotations

import base64
import hashlib
import json
import os
import re
import secrets
import threading
import time
import unicodedata
from urllib.parse import parse_qsl, urlencode, urlsplit, urlunsplit

MODES = ("tat", "mot", "tatca")
MODE_LABELS = {"tat": "Tắt", "mot": "1 luồng (luồng đầu)", "tatca": "Mọi luồng"}

DOC_TYPES = {"Document", "XHR", "Fetch"}                      # có thể chứa dữ liệu người dân → ẩn danh
ASSET_TYPES = {"Script", "Stylesheet", "Font", "Image"}       # tệp tĩnh công khai → giữ nguyên, ghi 1 lần/URL
MAX_BODY = 10 * 1024 * 1024
MAX_ASSET_IMAGE = 2 * 1024 * 1024
MAX_SNAPSHOT = 8 * 1024 * 1024
# đường dẫn nhạy cảm (đăng nhập, mã, phiên) – không ghi tài liệu / XHR của chúng
SKIP_URL = re.compile(r"(login|logout|signin|signout|connect/|oauth|token|otp|authenticat|/account/|sso)", re.I)
SECRET_PARAMS = re.compile(r"^(token|access_token|id_token|refresh_token|code|state|session|sid|ticket|"
                           r"__requestverificationtoken|password|matkhau|otp)$", re.I)


def ghi_mau_root() -> str:
    from . import config
    return os.path.join(config.data_dir(), "ghi-mau")


def _nfc(s: str) -> str:
    return unicodedata.normalize("NFC", s)


def _fold(s: str) -> str:
    s = unicodedata.normalize("NFD", s)
    s = "".join(c for c in s if unicodedata.category(c) != "Mn")
    return s.replace("đ", "d").replace("Đ", "D").lower()


# ------------------------------------------------------------------ ẩn danh
HO = tuple(dict.fromkeys(
    "NGUYỄN TRẦN LÊ PHẠM HOÀNG HUỲNH PHAN VŨ VÕ ĐẶNG BÙI ĐỖ HỒ NGÔ DƯƠNG LÝ ĐÀO ĐINH LƯƠNG TRỊNH MAI TÔ "
    "HÀ LẠI CAO CHU LƯU TẠ THÂN NGHIÊM GIÁP KIỀU QUÁCH TRIỆU VƯƠNG DIỆP LÃ ÔNG KHỔNG MẠC NÔNG LÂM "
    "LỤC TĂNG PHÙNG TỐNG KHÚC VI ĐOÀN THÁI DOÃN HÀN LA".split()))
# âm tiết hay gặp trong chữ của giao diện → cụm có chữ này không coi là tên người
UI_WORDS = set(("SƠ QUÉT ĐƠN ĐĂNG KÝ THÔNG BÁO TIN TỆP TẬP ĐẤT THỬA XÃ PHƯỜNG HUYỆN TỈNH THÀNH PHỐ GIẤY TỜ "
                "CHỨNG NHẬN QUYỀN SỬ DỤNG HỒ KHO LƯU CẬP CHỈNH SỬA XỬ LÝ TRÌNH QUY CHỌN FILE KẾT QUẢ TRẢ "
                "NGÀY THÁNG NĂM SỐ TỜ DIỆN TÍCH MỤC ĐÍCH NGUỒN GỐC THỜI HẠN BẢN ĐỒ ĐIỀU KIỆN CẤP LẦN ĐẦU "
                "DANH SÁCH TÌM KIẾM LỌC XEM THÊM XOÁ XÓA ĐÓNG HUỶ HỦY GỬI CHUYỂN TIẾP THỰC THI LÃNH ĐẠO "
                "CHUYÊN VIÊN UBND NHÂN DÂN ỦY BAN UỶ CÔNG VIỆC TÁC VỤ HỆ THỐNG VBDLIS NỘI DUNG GHI CHÚ "
                "NAM NỮ ÔNG BÀ HỘ GIA ĐÌNH CÁ NHÂN TỔ CHỨC ĐỊA CHỈ MẪU TRANG CHỦ ĐĂNG XUẤT NHẬP MỚI").split())
_HO_UP = "|".join(sorted(map(re.escape, HO), key=len, reverse=True))
_HO_TI = "|".join(sorted((re.escape(h.title()) for h in HO), key=len, reverse=True))
_UP = "A-ZÀÁẢÃẠĂẰẮẲẴẶÂẦẤẨẪẬĐÈÉẺẼẸÊỀẾỂỄỆÌÍỈĨỊÒÓỎÕỌÔỒỐỔỖỘƠỜỚỞỠỢÙÚỦŨỤƯỪỨỬỮỰỲÝỶỸỴ"
_LO = "a-zàáảãạăằắẳẵặâầấẩẫậđèéẻẽẹêềếểễệìíỉĩịòóỏõọôồốổỗộơờớởỡợùúủũụưừứửữựỳýỷỹỵ"
NAME_RE = re.compile(rf"(?<![\w])(?:(?:{_HO_UP})(?:[ \t]+[{_UP}]+){{1,4}}|(?:{_HO_TI})(?:[ \t]+[{_UP}][{_LO}]*){{1,4}})(?![\w])")
DIGITS_RE = re.compile(r"(?<!\d)\d{9,15}(?!\d)")
EMAIL_RE = re.compile(r"[\w.+-]+@[\w-]+(?:\.[\w-]+)+")
JWT_RE = re.compile(r"eyJ[\w-]{6,}\.[\w-]{6,}\.[\w-]{6,}")
TOKEN_INPUT_RE = re.compile(r"(name=[\"']__RequestVerificationToken[\"'][^>]*?value=[\"'])([^\"']*)", re.I)
TOKEN_INPUT_RE2 = re.compile(r"(value=[\"'])([^\"']*)([\"'][^>]*?name=[\"']__RequestVerificationToken)", re.I)
TOKEN_META_RE = re.compile(r"(name=[\"'][^\"']*(?:RequestVerificationToken|csrf|xsrf)[^\"']*[\"'][^>]*?content=[\"'])([^\"']*)", re.I)
TOKEN_META_RE2 = re.compile(r"(content=[\"'])([^\"']*)([\"'][^>]*?name=[\"'][^\"']*(?:RequestVerificationToken|csrf|xsrf))", re.I)
# số giấy tờ / điện thoại viết tách nhóm: "024 090 000 123", "024.090.000.123", "0901-234-567"
SPACED_DIGITS_RE = re.compile(r"(?<![\d.\-])\d{2,4}([ .\-])\d{2,4}(?:\1\d{2,4}){1,3}(?![\d.\-]?\d)")
TOKEN_KEYS = ("token", "antiforgery", "csrf", "xsrf", "password", "matkhau", "secret", "sessionid", "cookie")
PII_KEYS = ("hoten", "hovaten", "tenchu", "chusudung", "nguoinop", "nguoidangky", "diachi", "sogiayto",
            "cmnd", "cccd", "socmnd", "socccd", "dienthoai", "sodienthoai", "email", "nguoiky", "tennguoi",
            "sogcn", "sohokhau", "fullname", "username", "tendangnhap", "taikhoan")


class AnDanh:
    """Thay dữ liệu thật bằng dữ liệu giả, tất định trong 1 lượt (cùng giá trị thật → cùng giá trị giả ở mọi tệp,
    nên các trang phát lại vẫn khớp nhau). Khoá nằm trong bộ nhớ, không ghi xuống đĩa."""

    def __init__(self, ds=None, settings=None, salt: bytes | None = None):
        self.salt = salt or secrets.token_bytes(16)
        self.known: dict[str, str] = {}
        if ds is not None:
            for h in getattr(ds, "hoso", ()) or ():
                self._add(getattr(h, "so_bien_nhan", ""), "so")
                self._add(getattr(h, "so_bien_nhan_raw", ""), "so")
                self._add(getattr(h, "dia_chi", ""), "dc")
                self._add(getattr(h, "nguoi_nop_raw", ""), "raw")
                for p in [getattr(h, "nguoi_nop", None) or {}] + list(getattr(h, "chu", None) or []):
                    if not isinstance(p, dict):
                        continue
                    self._add(p.get("ho_ten", ""), "ten")
                    self._add(p.get("so_giay_to", ""), "so")
                    self._add(p.get("dia_chi", ""), "dc")
                    self._add(p.get("dien_thoai", "") or p.get("sdt", ""), "so")
                    self._add(p.get("email", ""), "email")
        if settings is not None:
            for k in ("tai_khoan", "tk_chuyen_vien", "tk_lanh_dao"):
                self._add(getattr(settings, k, ""), "tk")
        self._known_re = None
        if self.known:
            keys = sorted(self.known, key=len, reverse=True)
            self._known_re = re.compile("|".join(re.escape(k) for k in keys))

    def _h(self, s: str, n: int = 8) -> str:
        return hashlib.sha256(self.salt + s.encode("utf-8")).hexdigest()[:n]

    def digits(self, s: str) -> str:
        """Dãy số → dãy số giả cùng độ dài (giữ số 0 đầu)."""
        h = int(hashlib.sha256(self.salt + b"#" + s.encode()).hexdigest(), 16)
        out = str(h)[:len(s)].rjust(len(s), "7")
        return ("0" + out[1:]) if s.startswith("0") else out

    def _digit_runs(self, s: str, n: int = 4) -> str:
        return re.sub(r"\d{%d,}" % n, lambda m: self.digits(m.group()), s)

    def name(self, s: str) -> str:
        h = int(self._h(_fold(" ".join(s.split())), 6), 16)
        ho = HO[h % len(HO)]
        dem = ("VĂN", "THỊ", "ĐỨC", "MINH")[(h >> 4) % 4]
        a = chr(65 + (h >> 8) % 26) + chr(65 + (h >> 13) % 26)
        out = f"{ho} {dem} MẪU {a}"
        return out if s.isupper() else out.title()

    def _fake(self, s: str, kind: str) -> str:
        if kind == "so":
            return self._digit_runs(s, 3) if re.search(r"\d{3,}", s) else f"MẪU-{self._h(s, 6)}"
        if kind == "ten":
            return self.name(s)
        if kind == "dc":
            return f"Địa chỉ mẫu {self._h(_fold(s), 4)}"
        if kind == "tk":
            return f"taikhoan_mau_{self._h(s, 4)}"
        if kind == "email":
            return f"mau{self._h(s, 4)}@example.invalid"
        return f"MẪU-{self._h(s, 6)}"

    def _add(self, v, kind: str) -> None:
        v = _nfc(str(v or "")).strip()
        if len(v) < 4:
            return
        if kind == "so" and DIGITS_RE.fullmatch(v):
            return                       # dãy số dài: luật chung DIGITS_RE đã thay, giữ thống nhất giữa HTML / JSON
        if kind == "ten":
            for f in {v, v.upper(), v.title()}:
                self.known.setdefault(f, self.name(f))
                ent = f.encode("ascii", "xmlcharrefreplace").decode()    # dạng &#7877; trong HTML máy chủ trả
                if ent != f:
                    self.known.setdefault(ent, self.name(f))
            return
        forms = {v} if kind in ("so", "tk", "email") else {v, v.upper(), v.title()}
        fake = self._fake(v, kind)
        for f in forms:
            self.known.setdefault(f, fake)

    # ---- áp dụng
    def text(self, s: str) -> str:
        if not s:
            return s
        s = _nfc(s)
        if self._known_re is not None:
            s = self._known_re.sub(lambda m: self.known[m.group()], s)
        s = TOKEN_INPUT_RE.sub(lambda m: m.group(1) + "MAU", s)
        s = TOKEN_INPUT_RE2.sub(lambda m: m.group(1) + "MAU" + m.group(3), s)
        s = TOKEN_META_RE.sub(lambda m: m.group(1) + "MAU", s)
        s = TOKEN_META_RE2.sub(lambda m: m.group(1) + "MAU" + m.group(3), s)
        s = JWT_RE.sub("JWT_MAU", s)
        s = EMAIL_RE.sub(lambda m: f"mau{self._h(m.group(), 4)}@example.invalid", s)
        s = DIGITS_RE.sub(lambda m: self.digits(m.group()), s)
        s = SPACED_DIGITS_RE.sub(self._spaced_match, s)
        s = NAME_RE.sub(self._name_match, s)
        return s

    def _spaced_match(self, m) -> str:
        g = m.group()
        if len(re.sub(r"\D", "", g)) < 9:      # ngày tháng, số nhỏ… giữ nguyên
            return g
        return re.sub(r"\d+", lambda d: self.digits(d.group()), g)

    def _name_match(self, m) -> str:
        words = m.group().upper().split()
        if any(w in UI_WORDS for w in words[1:]):
            return m.group()
        return self.name(m.group())

    def _walk(self, v, key: str = ""):
        if isinstance(v, dict):
            return {k: self._walk(x, str(k)) for k, x in v.items()}
        if isinstance(v, list):
            return [self._walk(x, key) for x in v]
        if isinstance(v, str) and v.strip():
            k = re.sub(r"[^a-z]", "", _fold(key))
            if any(p in k for p in TOKEN_KEYS):
                return "MAU"
            if any(p in k for p in PII_KEYS):
                t = v.strip()
                if re.fullmatch(r"[\d .\-/+]+", t):
                    return self._digit_runs(v, 3)
                if "email" in k:
                    return f"mau{self._h(t, 4)}@example.invalid"
                if "diachi" in k:
                    return f"Địa chỉ mẫu {self._h(_fold(t), 4)}"
                if any(x in k for x in ("username", "tendangnhap", "taikhoan")):
                    return f"taikhoan_mau_{self._h(t, 4)}"
                return self.name(t) if len(t.split()) >= 2 else f"MẪU-{self._h(t, 6)}"
            return self.text(v)
        if isinstance(v, (int,)) and not isinstance(v, bool) and len(str(abs(v))) >= 9:
            return int(self.digits(str(abs(v))))
        return v

    def json_text(self, s: str) -> str:
        try:
            v = json.loads(s)
        except (ValueError, TypeError):
            return self.text(s)
        return json.dumps(self._walk(v), ensure_ascii=False)

    def url(self, u: str) -> str:
        try:
            p = urlsplit(u)
            q = parse_qsl(p.query, keep_blank_values=True)
        except ValueError:
            return self.text(u)
        q = [(k, "MAU" if SECRET_PARAMS.match(k) else self.text(v)) for k, v in q]
        return urlunsplit((p.scheme, p.netloc, self.text(p.path), urlencode(q), ""))


# ------------------------------------------------------------------ hạn mức dùng chung
class Quota:
    """Dùng chung cho mọi luồng ghi của 1 lượt: tối đa `per_key` mẫu mỗi loại, tổng `max_mb`, tệp tĩnh 1 lần/URL."""

    def __init__(self, per_key: int = 3, max_mb: int = 300):
        self.per_key = max(1, int(per_key or 1))
        self.max_bytes = max(1, int(max_mb or 1)) * 1024 * 1024
        self.used = 0
        self._counts: dict[str, int] = {}
        self._hashes: set[str] = set()
        self._lock = threading.Lock()

    @property
    def full(self) -> bool:
        return self.used >= self.max_bytes

    def wants(self, key: str, limit: int | None = None) -> bool:
        with self._lock:
            return (self.used < self.max_bytes
                    and self._counts.get(key, 0) < (self.per_key if limit is None else limit))

    def claim(self, key: str, size: int, digest: str = "", limit: int | None = None) -> bool:
        with self._lock:
            if self.used + size > self.max_bytes:
                return False
            if digest and digest in self._hashes:
                return False
            if self._counts.get(key, 0) >= (self.per_key if limit is None else limit):
                return False
            self._counts[key] = self._counts.get(key, 0) + 1
            if digest:
                self._hashes.add(digest)
            self.used += size
            return True


def endpoint_key(method: str, url: str) -> str:
    """Loại yêu cầu: phương thức + đường dẫn (số / mã GUID trong đường dẫn gộp lại), bỏ tham số."""
    p = urlsplit(url)
    path = re.sub(r"/\d+(?=/|$)", "/{so}", p.path)
    path = re.sub(r"/[0-9a-fA-F]{8}-[0-9a-fA-F-]{27,}(?=/|$)", "/{id}", path)
    return f"{method.upper()} {path}"


def _slug(s: str, n: int = 40) -> str:
    return re.sub(r"[^A-Za-z0-9_.-]+", "_", _fold(s or ""))[:n].strip("_") or "x"


SNAP_JS = r"""
try {
  const vis = el => !!(el && (el.offsetWidth || el.offsetHeight || el.getClientRects().length));
  const modals = Array.from(document.querySelectorAll('.modal')).filter(vis).map(m => m.id || m.className).slice(0, 20);
  const jc = Array.from(document.querySelectorAll('.jconfirm')).filter(vis).map(j => (j.innerText || '').slice(0, 300));
  const html = document.documentElement ? document.documentElement.outerHTML : '';
  return {url: location.href, title: document.title, modals: modals, jc: jc,
          html: html.length > arguments[0] ? '' : '<!DOCTYPE html>\n' + html, len: html.length};
} catch (e) { return {error: String(e)}; }
"""


# ------------------------------------------------------------------ bộ ghi của 1 luồng
class Recorder:
    def __init__(self, n: int, settings, session_dir: str, quota: Quota, an: AnDanh, connect=None):
        self.n, self.s, self.quota, self.an = n, settings, quota, an
        self.dir = os.path.join(session_dir, f"L{n}")
        for sub in ("trang", "mang", "tainguyen"):
            os.makedirs(os.path.join(self.dir, sub), exist_ok=True)
        self.base = urlsplit(getattr(settings, "base_url", "") or "").netloc
        self.step = ""
        self._connect = connect          # test: hàm trả về đối tượng ws giả
        self._seq = 0
        self._idx_lock = threading.Lock()
        self._stop = threading.Event()
        self._thread: threading.Thread | None = None
        self._ws = None
        self.listening = False
        self.errors = 0
        self.counts = {"trang": 0, "mang": 0, "tainguyen": 0, "captcha": 0}
        try:
            self.captcha_limit = max(0, int(getattr(settings, "ghi_mau_captcha", 30)))
        except (TypeError, ValueError):
            self.captcha_limit = 30

    # ---- nghe mạng: 1 luồng nền sở hữu websocket riêng (không dùng chung kết nối với Selenium / luồng chạy)
    def start(self) -> bool:
        try:
            self._ws = self._open_ws()
        except Exception:
            self._ws = None
            return False
        self.listening = True
        self._thread = threading.Thread(target=self._loop, name=f"ghi-mau-{self.n}", daemon=True)
        self._thread.start()
        return True

    def _open_ws(self):
        if self._connect is not None:
            return self._connect()
        import websocket
        from . import cdp, config
        t = cdp.main_page(config.port_of(self.n), self.s.base_url)
        if not t or not t.get("webSocketDebuggerUrl"):
            raise RuntimeError("không có tab VBDLIS")
        return websocket.create_connection(t["webSocketDebuggerUrl"], timeout=5, suppress_origin=True)

    def _send(self, i: int, method: str, **params) -> None:
        self._ws.send(json.dumps({"id": i, "method": method, "params": params}))

    def _loop(self) -> None:
        reqs: dict[str, dict] = {}
        waiting: dict[int, str] = {}
        ids = iter(range(1, 1 << 30))
        try:
            self._ws.settimeout(0.5)
        except Exception:
            pass
        try:
            self._send(next(ids), "Network.enable", maxTotalBufferSize=64 * 1024 * 1024,
                       maxResourceBufferSize=MAX_BODY)
            while not self._stop.is_set() and not self.quota.full:
                try:
                    raw = self._ws.recv()
                except Exception as e:
                    if "timed out" in str(e).lower() or type(e).__name__.endswith("TimeoutException"):
                        continue
                    break                # tab đóng / Chrome tắt
                try:
                    self._on_msg(json.loads(raw), reqs, waiting, ids)
                except Exception:
                    self.errors += 1
                if len(reqs) > 4000:     # yêu cầu treo không bao giờ xong → không phình bộ nhớ
                    for k in list(reqs)[:2000]:
                        reqs.pop(k, None)
                if len(waiting) > 500:
                    waiting.clear()
        except Exception:
            self.errors += 1
        finally:
            self.listening = False
            self._close_ws()

    def _on_msg(self, msg: dict, reqs: dict, waiting: dict, ids) -> None:
        if "id" in msg:
            rid = waiting.pop(msg["id"], None)
            info = reqs.pop(rid, None) if rid else None
            if info is not None and "result" in msg:
                self._save_net(info, msg["result"])
            return
        m, p = msg.get("method"), msg.get("params") or {}
        if m == "Network.requestWillBeSent":
            r = p.get("request") or {}
            url = r.get("url", "")
            if url.startswith(("http://", "https://")):
                reqs[p.get("requestId")] = {"method": r.get("method", "GET"), "url": url,
                                            "type": p.get("type", ""), "step": self.step}
        elif m == "Network.responseReceived":
            info = reqs.get(p.get("requestId"))
            if info is not None:
                resp = p.get("response") or {}
                info.update(status=resp.get("status"), mime=resp.get("mimeType", ""),
                            type=p.get("type") or info["type"])
        elif m == "Network.loadingFinished":
            rid = p.get("requestId")
            info = reqs.get(rid)
            if info is None or not self._want(info, p.get("encodedDataLength") or 0):
                reqs.pop(rid, None)
                return
            i = next(ids)
            waiting[i] = rid
            self._send(i, "Network.getResponseBody", requestId=rid)
        elif m == "Network.loadingFailed":
            reqs.pop(p.get("requestId"), None)

    def _want(self, info: dict, size: int) -> bool:
        t, url = info.get("type", ""), info["url"]
        if size > MAX_BODY or not (200 <= int(info.get("status") or 0) < 400 or t in DOC_TYPES):
            return False
        if t in ASSET_TYPES:
            if t == "Image" and size > MAX_ASSET_IMAGE:
                return False
            return self.quota.wants(*self._asset_key(url))
        if t in DOC_TYPES:
            sp = urlsplit(url)
            if sp.netloc != self.base or SKIP_URL.search(sp.path):
                return False
            return self.quota.wants(endpoint_key(info["method"], url))
        return False

    def _asset_key(self, url: str) -> tuple[str, int]:
        """Tệp tĩnh: 1 lần/URL. Ảnh CAPTCHA (URL đổi mỗi lần) gộp chung 1 hạn mức để không chiếm hết dung lượng."""
        url = url.split("#")[0]
        if "captcha" in url.lower():
            return "TN captcha", self.captcha_limit
        return "TN " + url, 1

    def _save_net(self, info: dict, result: dict) -> None:
        body = result.get("body", "")
        b64 = bool(result.get("base64Encoded"))
        t = info.get("type", "")
        if t in ASSET_TYPES:
            data = base64.b64decode(body) if b64 else body.encode("utf-8")
            if len(data) > MAX_BODY:
                return
            url = info["url"].split("#")[0]
            key, lim = self._asset_key(url)
            if not self.quota.claim(key, len(data), limit=lim):
                return
            ext = re.sub(r"[^A-Za-z0-9.]", "", os.path.splitext(urlsplit(url).path)[1])[:8] or ".bin"
            name = hashlib.sha1(url.encode()).hexdigest()[:16] + ext
            self._write(os.path.join("tainguyen", name), data)
            self._index({"loai": "tainguyen", "tep": f"tainguyen/{name}", "url": url,
                         "mime": info.get("mime", ""), "kieu": t, "co": len(data)})
            self.counts["tainguyen"] += 1
            return
        if b64:
            try:
                body = base64.b64decode(body).decode("utf-8")
            except (ValueError, UnicodeDecodeError):
                return                   # tài liệu nhị phân (PDF…) có thể chứa dữ liệu thật → bỏ
        mime = info.get("mime", "")
        clean = self.an.json_text(body) if ("json" in mime or body.lstrip()[:1] in ("[", "{")) else self.an.text(body)
        data = clean.encode("utf-8")
        if len(data) > MAX_BODY:
            return
        key = endpoint_key(info["method"], info["url"])
        digest = hashlib.sha1(key.encode() + b"\n" + data).hexdigest()
        if not self.quota.claim(key, len(data), digest):
            return
        url = self.an.url(info["url"])
        name = f"{self._next():05d}_{_slug(urlsplit(url).path.rsplit('/', 1)[-1] or 'goc')}.txt"
        self._write(os.path.join("mang", name), data)
        self._index({"loai": "mang", "tep": f"mang/{name}", "method": info["method"].upper(), "url": url,
                     "khoa": key, "status": info.get("status"), "mime": mime, "kieu": t,
                     "buoc": info.get("step", ""), "co": len(data)})
        self.counts["mang"] += 1

    # ---- ảnh chụp trang sau mỗi bước (gọi từ luồng chạy, qua Selenium của chính luồng đó)
    def set_step(self, step: str) -> None:
        self.step = step or ""

    def snapshot(self, driver, step: str, outcome: str) -> bool:
        key = f"TRANG {step} {outcome}"
        if driver is None or not self.quota.wants(key):
            return False
        r = driver.execute_script(SNAP_JS, MAX_SNAPSHOT)
        if not isinstance(r, dict) or not r.get("html"):
            return False
        url = r.get("url", "")
        sp = urlsplit(url)
        if sp.netloc != self.base or SKIP_URL.search(sp.path):
            return False
        data = self.an.text(r["html"]).encode("utf-8")
        if not self.quota.claim(key, len(data), hashlib.sha1(data).hexdigest()):
            return False
        name = f"{self._next():05d}_{_slug(step)}_{_slug(outcome, 20)}.html"
        self._write(os.path.join("trang", name), data)
        self._index({"loai": "trang", "tep": f"trang/{name}", "buoc": step, "ket_qua": outcome,
                     "url": self.an.url(url), "tieu_de": self.an.text(r.get("title", "")),
                     "modal": r.get("modals") or [], "hop": [self.an.text(x) for x in (r.get("jc") or [])],
                     "co": len(data)})
        self.counts["trang"] += 1
        return True

    # ---- mẫu CAPTCHA slider: đúng ảnh AI nhận + khoảng cách AI tính + kết quả kéo (gọi từ chrome.solve_captcha)
    def captcha(self, png: bytes, info: dict | None = None) -> bool:
        """Ảnh nền canvas CAPTCHA (không chứa dữ liệu người dân). ket_qua: ok | lech | khong-dung | loi | chua-giai.
        Mẫu «ok» có khoảng cách đã kéo qua được → dùng làm đáp án khi thử lại bộ giải trên máy."""
        if not png or len(png) > MAX_ASSET_IMAGE or self.captcha_limit <= 0:
            return False
        info = dict(info or {})
        kq = re.sub(r"[^a-z0-9-]+", "-", _fold(str(info.get("ket_qua") or "")).lower()).strip("-")[:16] or "x"
        if not self.quota.claim("CAPTCHA", len(png), "cap:" + hashlib.sha1(png).hexdigest(), limit=self.captcha_limit):
            return False
        os.makedirs(os.path.join(self.dir, "captcha"), exist_ok=True)
        name = f"{self._next():05d}_{kq}.png"
        self._write(os.path.join("captcha", name), png)
        rec = {"loai": "captcha", "tep": f"captcha/{name}", "buoc": self.step, "ket_qua": kq, "co": len(png)}
        for k in ("khoang_cach", "rong_anh", "rong_css", "lan"):
            v = info.get(k)
            if isinstance(v, (int, float)) and not isinstance(v, bool):
                rec[k] = round(float(v), 1)
        self._index(rec)
        self.counts["captcha"] += 1
        return True

    # ---- tệp
    def _next(self) -> int:
        with self._idx_lock:
            self._seq += 1
            return self._seq

    def _write(self, rel: str, data: bytes) -> None:
        path = os.path.join(self.dir, rel)
        tmp = path + ".tmp"
        with open(tmp, "wb") as f:
            f.write(data)
        os.replace(tmp, path)

    def _index(self, rec: dict) -> None:
        line = json.dumps({"luong": self.n, "luc": time.strftime("%Y-%m-%d %H:%M:%S"), **rec}, ensure_ascii=False)
        with self._idx_lock:
            with open(os.path.join(self.dir, "chi_muc.jsonl"), "a", encoding="utf-8") as f:
                f.write(line + "\n")

    def _close_ws(self) -> None:
        ws, self._ws = self._ws, None
        if ws is not None:
            try:
                ws.close()
            except Exception:
                pass

    def close(self) -> None:
        self._stop.set()
        self._close_ws()                 # recv() đang chờ sẽ thoát ngay → luồng đọc kết thúc nhanh
        t = self._thread
        if t is not None and t is not threading.current_thread():
            t.join(timeout=3)


# ------------------------------------------------------------------ cả lượt
class Session:
    """Một lượt ghi: thư mục, ẩn danh, hạn mức dùng chung, chọn luồng ghi."""

    README = ("Bản ghi trang VBDLIS cho web giả lập – CHỈ để trên máy này, KHÔNG đưa vào git / gửi đi.\n"
              "Dữ liệu người dân đã được thay bằng dữ liệu giả theo khả năng tốt nhất (tên, số giấy tờ, địa chỉ,\n"
              "số biên nhận, tài khoản, mã phiên) nhưng vẫn có thể sót – kiểm tra trước khi chia sẻ.\n"
              "Phát lại: python -m vbdlis_auto.phat_lai_mau \"<thư mục này>\"\n")

    def __init__(self, ds, settings, ids, root: str | None = None, stamp: str | None = None):
        self.s = settings
        mode = getattr(settings, "ghi_mau", "tat")
        ids = list(ids)
        self.lanes = set(ids[:1]) if mode == "mot" else set(ids) if mode == "tatca" else set()
        base = root or ghi_mau_root()
        stamp = stamp or time.strftime("%Y%m%d-%H%M%S")
        self.dir = os.path.join(base, stamp)
        k = 1
        while os.path.exists(self.dir):          # 2 lượt trong cùng 1 giây
            k += 1
            self.dir = os.path.join(base, f"{stamp}-{k}")
        os.makedirs(self.dir)
        sp = urlsplit(settings.base_url)
        with open(os.path.join(self.dir, "DOC_TRUOC.txt"), "w", encoding="utf-8") as f:
            f.write(self.README + f"Gốc: {sp.scheme}://{sp.netloc}\n")
        self.quota = Quota(getattr(settings, "ghi_mau_moi_loai", 3), getattr(settings, "ghi_mau_toi_da_mb", 300))
        self.an = AnDanh(ds, settings)
        self.recorders: dict[int, Recorder] = {}
        self._lock = threading.Lock()

    def recorder(self, n: int, connect=None) -> Recorder | None:
        if n not in self.lanes:
            return None
        try:
            rec = Recorder(n, self.s, self.dir, self.quota, self.an, connect=connect)
        except OSError:
            return None
        rec.start()                      # không nghe được mạng vẫn chụp trang được
        with self._lock:
            self.recorders[n] = rec
        return rec

    def summary(self) -> str:
        tot = {"trang": 0, "mang": 0, "tainguyen": 0, "captcha": 0}
        with self._lock:
            recs = list(self.recorders.values())
        for r in recs:
            for k in tot:
                tot[k] += r.counts[k]
        mb = self.quota.used / 1024 / 1024
        full = " · đã đầy hạn mức" if self.quota.full else ""
        cap = f", {tot['captcha']} CAPTCHA" if tot["captcha"] else ""
        return (f"Ghi mẫu: {tot['trang']} trang, {tot['mang']} phản hồi, {tot['tainguyen']} tệp tĩnh{cap} "
                f"({mb:.1f} MB{full}) → {self.dir}")
'''

# ==============================================================================
# MODULE: vbdlis_auto.phat_lai_mau (phat_lai_mau.py)
# ==============================================================================
_SOURCES['vbdlis_auto.phat_lai_mau'] = r'''"""Web giả lập từ bản ghi mẫu (ghi_mau.py) – chạy hoàn toàn trên máy, không nối tới VBDLIS.

    python -m vbdlis_auto.phat_lai_mau "<thư mục ghi mẫu>" [--port 8766] [--mo]

- Chỉ nghe 127.0.0.1.
- Trang chủ "/" liệt kê các ảnh chụp trang theo bước / kết quả; mở một ảnh → trang hiện ở ĐÚNG đường dẫn gốc
  (thêm ?__mau=<số>) để CSS / JS / AJAX tương đối vẫn trỏ đúng.
- Yêu cầu khác: tìm theo phương thức + đường dẫn + tham số → phương thức + đường dẫn → loại (số trong đường
  dẫn gộp lại). Không có → trả 404 JSON và ghi vào thieu.txt (danh sách cần ghi thêm ở lượt chạy thật sau).
- Địa chỉ tuyệt đối tới VBDLIS trong nội dung được đổi thành tương đối → trình duyệt không gọi ra ngoài.
- Mẫu CAPTCHA slider (ảnh nền AI nhận + khoảng cách + kết quả kéo) hiện ở cuối trang chủ, ảnh tại /__captcha/<số>.
  Thử lại bộ giải trên máy, không gọi VBDLIS:  python -m vbdlis_auto.phat_lai_mau --thu-captcha
"""
from __future__ import annotations

import argparse
import html
import json
import mimetypes
import os
import re
import threading
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from urllib.parse import parse_qsl, urlencode, urlsplit

from .ghi_mau import endpoint_key

TEXT_MIME = ("text/", "application/javascript", "application/json", "application/x-javascript", "image/svg")


def _pq(url: str, drop: tuple[str, ...] = ("__mau", "_")) -> tuple[str, str]:
    p = urlsplit(url)
    q = sorted((k, v) for k, v in parse_qsl(p.query, keep_blank_values=True) if k not in drop)
    return p.path or "/", urlencode(q)


class Kho:
    """Chỉ mục của một thư mục ghi mẫu (một lượt hoặc nhiều lượt bên trong)."""

    def __init__(self, root: str):
        self.root = os.path.abspath(root)
        self.trang: list[dict] = []
        self.exact: dict[tuple[str, str, str], dict] = {}
        self.by_path: dict[tuple[str, str], dict] = {}
        self.by_key: dict[str, dict] = {}
        self.origins: set[str] = set()
        self.thieu: list[str] = []
        self.captcha: list[dict] = []
        self._thieu_set: set[str] = set()
        self._lock = threading.Lock()
        for dirpath, _dirs, files in os.walk(self.root):
            if "chi_muc.jsonl" in files:
                self._load(dirpath)
        self.trang.sort(key=lambda r: (r.get("buoc", ""), r.get("ket_qua", ""), r.get("luc", "")))
        self.captcha.sort(key=lambda r: (r.get("luc", ""), r["_path"]))

    def _load(self, d: str) -> None:
        with open(os.path.join(d, "chi_muc.jsonl"), encoding="utf-8") as f:
            for line in f:
                try:
                    r = json.loads(line)
                except ValueError:
                    continue
                path = self._safe(d, r.get("tep", ""))
                if not path:
                    continue
                r["_path"] = path
                url = r.get("url", "")
                sp = urlsplit(url)
                if sp.scheme and sp.netloc:
                    self.origins.add(f"{sp.scheme}://{sp.netloc}")
                loai = r.get("loai")
                if loai == "captcha":
                    self.captcha.append(r)
                    continue
                if loai == "trang":
                    self.trang.append(r)
                    continue
                method = (r.get("method") or "GET").upper()
                p, q = _pq(url)
                self.exact.setdefault((method, p, q), r)
                self.by_path.setdefault((method, p), r)
                if loai == "mang":
                    self.by_key.setdefault(endpoint_key(method, url), r)

    def _safe(self, d: str, rel: str) -> str:
        if not rel:
            return ""
        path = os.path.abspath(os.path.join(d, rel))
        if not path.startswith(self.root + os.sep) or not os.path.isfile(path):
            return ""
        return path

    def find(self, method: str, url: str) -> dict | None:
        method = method.upper()
        p, q = _pq(url)
        return (self.exact.get((method, p, q)) or self.by_path.get((method, p))
                or self.by_key.get(endpoint_key(method, url))
                or (self.by_path.get(("GET", p)) if method == "HEAD" else None))

    def page_for(self, path: str) -> dict | None:
        for r in reversed(self.trang):
            if _pq(r.get("url", ""))[0] == path:
                return r
        return None

    def miss(self, method: str, url: str) -> None:
        line = f"{method.upper()} {url}"
        with self._lock:
            if line in self._thieu_set:
                return
            self._thieu_set.add(line)
            self.thieu.append(line)
            try:
                with open(os.path.join(self.root, "thieu.txt"), "a", encoding="utf-8") as f:
                    f.write(line + "\n")
            except OSError:
                pass

    def relink(self, data: bytes) -> bytes:
        """Đổi https://<VBDLIS>/… thành /… để trình duyệt chỉ gọi web giả lập."""
        for o in sorted(self.origins, key=len, reverse=True):
            host = o.split("://", 1)[1]
            for pat in (o, "//" + host):
                data = data.replace(pat.encode(), b"")
                data = data.replace(pat.replace("/", "\\/").encode(), b"")   # dạng https:\/\/… trong JSON
        return data


def _mime(r: dict) -> str:
    m = r.get("mime") or ""
    if not m:
        m = mimetypes.guess_type(r["_path"])[0] or "application/octet-stream"
    if m.startswith(TEXT_MIME) and "charset" not in m:
        m += "; charset=utf-8"
    return m


def index_html(kho: Kho) -> bytes:
    rows = []
    for i, r in enumerate(kho.trang):
        p, q = _pq(r.get("url", ""))
        q = (q + "&" if q else "") + f"__mau={i}"
        hop = " · ".join(r.get("hop") or [])[:160]
        rows.append(f"<tr><td>{html.escape(r.get('buoc', ''))}</td><td>{html.escape(str(r.get('ket_qua', '')))}</td>"
                    f"<td><a href='{html.escape(p + '?' + q)}'>{html.escape(p)}</a></td>"
                    f"<td>{html.escape(', '.join(r.get('modal') or []))}</td><td>{html.escape(hop)}</td>"
                    f"<td>L{html.escape(str(r.get('luong', '')))}</td></tr>")
    cap_rows = []
    for i, r in enumerate(kho.captcha):
        kc = r.get("khoang_cach")
        cap_rows.append(f"<tr><td><img src='/__captcha/{i}' style='max-width:340px'></td>"
                        f"<td>{html.escape(str(r.get('ket_qua', '')))}</td>"
                        f"<td>{'' if kc is None else html.escape(str(kc))}</td>"
                        f"<td>{html.escape(str(r.get('buoc', '')))}</td>"
                        f"<td>L{html.escape(str(r.get('luong', '')))}</td></tr>")
    cap = ("<h3>Mẫu CAPTCHA slider</h3><p>«ok» = AI kéo đúng khoảng cách này và qua được → dùng làm đáp án. "
           "Thử lại bộ giải: <code>python -m vbdlis_auto.phat_lai_mau --thu-captcha</code></p>"
           "<table><tr><th>Ảnh AI nhận</th><th>Kết quả</th><th>Khoảng cách (px)</th><th>Bước</th><th>Luồng</th></tr>"
           + "".join(cap_rows) + "</table>") if cap_rows else ""
    net = len(kho.by_key)
    thieu = "".join(f"<li>{html.escape(x)}</li>" for x in kho.thieu[-200:]) or "<li>(chưa có)</li>"
    body = f"""<!DOCTYPE html><html lang="vi"><head><meta charset="utf-8"><title>Web giả lập VBDLIS</title>
<style>body{{font:14px system-ui,sans-serif;margin:20px}}table{{border-collapse:collapse;width:100%}}
td,th{{border:1px solid #ccc;padding:4px 6px;text-align:left;vertical-align:top}}th{{background:#eef}}</style></head>
<body><h2>Web giả lập VBDLIS – bản ghi mẫu</h2>
<p>{len(kho.trang)} ảnh trang · {net} loại phản hồi · thư mục <code>{html.escape(kho.root)}</code></p>
<table><tr><th>Bước</th><th>Kết quả</th><th>Trang</th><th>Cửa sổ mở</th><th>Hộp thông báo</th><th>Luồng</th></tr>
{''.join(rows)}</table>
{cap}
<h3>Yêu cầu chưa có mẫu (thieu.txt)</h3><ul>{thieu}</ul></body></html>"""
    return body.encode("utf-8")


def make_handler(kho: Kho):
    class H(BaseHTTPRequestHandler):
        server_version = "VbdlisGiaLap/1"

        def log_message(self, fmt, *args):     # yên lặng; xem thieu.txt
            pass

        def _send(self, code: int, data: bytes, ctype: str) -> None:
            self.send_response(code)
            self.send_header("Content-Type", ctype)
            self.send_header("Content-Length", str(len(data)))
            self.send_header("Cache-Control", "no-store")
            self.end_headers()
            if self.command != "HEAD":
                self.wfile.write(data)

        def _file(self, r: dict, code: int = 200) -> None:
            with open(r["_path"], "rb") as f:
                data = f.read()
            ctype = _mime(r)
            if ctype.startswith(TEXT_MIME):
                data = kho.relink(data)
            self._send(code, data, ctype)

        def _handle(self) -> None:
            try:
                n = max(0, int(self.headers.get("Content-Length") or 0))
            except ValueError:
                n = 0
            if n:
                self.rfile.read(min(n, 50 * 1024 * 1024))     # bỏ thân yêu cầu
            sp = urlsplit(self.path)
            if sp.path in ("/", "/__mau") and not sp.query:
                return self._send(200, index_html(kho), "text/html; charset=utf-8")
            if sp.path.startswith("/__captcha/"):
                try:
                    i = int(sp.path.rsplit("/", 1)[1])
                    if i < 0:
                        raise IndexError(i)
                    r = kho.captcha[i]
                except (ValueError, IndexError):
                    return self._send(404, b"khong co mau captcha", "text/plain; charset=utf-8")
                return self._file({**r, "mime": "image/png"})
            q = dict(parse_qsl(sp.query))
            if "__mau" in q:
                try:
                    i = int(q["__mau"])
                    if i < 0:
                        raise IndexError(i)
                    r = kho.trang[i]
                except (ValueError, IndexError):
                    return self._send(404, b"khong co anh trang", "text/plain; charset=utf-8")
                return self._file({**r, "mime": "text/html"})
            r = kho.find(self.command, self.path)
            if r is None and self.command in ("GET", "HEAD"):
                r = kho.page_for(sp.path)
                if r is not None:
                    r = {**r, "mime": "text/html"}
            if r is None:
                kho.miss(self.command, self.path)
                return self._send(404, json.dumps({"ok": False, "mau": "thieu", "url": self.path}).encode(),
                                  "application/json; charset=utf-8")
            st = r.get("status")
            self._file(r, st if isinstance(st, int) and 200 <= st < 600 and st not in (204, 304) else 200)

        do_GET = do_POST = do_PUT = do_DELETE = do_HEAD = _handle

    return H


def serve(root: str, port: int = 8766) -> ThreadingHTTPServer:
    kho = Kho(root)
    srv = ThreadingHTTPServer(("127.0.0.1", port), make_handler(kho))
    srv.daemon_threads = True
    srv.kho = kho
    return srv


def thu_captcha(root: str, solve=None, out=print) -> dict:
    """Chạy lại bộ giải trên các mẫu CAPTCHA đã ghi (không mở Chrome, không gọi VBDLIS).

    solve(path) → khoảng cách theo pixel ẢNH (mặc định: chrome._sider_distance – cùng hàm luồng chạy thật dùng).
    Đổi sang pixel CSS như solve_captcha rồi so với khoảng cách đã kéo ở mẫu «ok» (đã qua được = đáp án)."""
    kho = Kho(root)
    if solve is None:
        from . import chrome
        chrome._load_session_tools()
        solve = chrome._sider_distance
    res = {"tong": len(kho.captcha), "co_dap_an": 0, "trong_5px": 0, "loi": 0, "lech_tb": None}
    diffs = []
    for i, r in enumerate(kho.captcha):
        try:
            d = float(solve(r["_path"]))
        except Exception as e:
            res["loi"] += 1
            out(f"#{i:<3} {r.get('ket_qua', ''):<10} lỗi bộ giải: {type(e).__name__}: {e}")
            continue
        iw, cw = r.get("rong_anh") or 0, r.get("rong_css") or 0
        if iw and cw and abs(iw - cw) > 2:
            d = d * (cw / iw)
        ref = r.get("khoang_cach") if r.get("ket_qua") == "ok" else None
        line = f"#{i:<3} {r.get('ket_qua', ''):<10} AI={d:7.1f}px"
        if isinstance(ref, (int, float)):
            diff = abs(d - ref)
            diffs.append(diff)
            res["co_dap_an"] += 1
            res["trong_5px"] += diff <= 5
            line += f"  đáp án={ref:7.1f}px  lệch={diff:5.1f}px"
        out(line)
    if diffs:
        res["lech_tb"] = round(sum(diffs) / len(diffs), 2)
    out(f"Tổng {res['tong']} mẫu · {res['co_dap_an']} mẫu có đáp án · trong 5px: {res['trong_5px']} · "
        f"lệch TB: {res['lech_tb']} · lỗi: {res['loi']}")
    return res


def main(argv=None) -> int:
    ap = argparse.ArgumentParser(description="Web giả lập VBDLIS từ bản ghi mẫu")
    ap.add_argument("thu_muc", nargs="?", help="thư mục ghi mẫu (mặc định: lượt mới nhất)")
    ap.add_argument("--port", type=int, default=8766)
    ap.add_argument("--mo", action="store_true", help="mở trình duyệt")
    ap.add_argument("--thu-captcha", action="store_true", help="chạy lại AI giải CAPTCHA trên các mẫu đã ghi rồi thoát")
    a = ap.parse_args(argv)
    root = a.thu_muc
    if not root:
        from .ghi_mau import ghi_mau_root
        base = ghi_mau_root()
        runs = sorted(d for d in os.listdir(base) if os.path.isdir(os.path.join(base, d))) if os.path.isdir(base) else []
        if not runs:
            print(f"Chưa có bản ghi nào trong {base}")
            return 1
        root = os.path.join(base, runs[-1])
    if a.thu_captcha:
        r = thu_captcha(root)
        return 0 if r["tong"] and not r["loi"] else 1
    srv = serve(root, a.port)
    url = f"http://127.0.0.1:{a.port}/"
    print(f"Web giả lập: {url}  ({len(srv.kho.trang)} ảnh trang, {len(srv.kho.by_key)} loại phản hồi) – Ctrl+C để dừng")
    if a.mo:
        import webbrowser
        webbrowser.open(url)
    try:
        srv.serve_forever()
    except KeyboardInterrupt:
        pass
    finally:
        srv.server_close()
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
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
