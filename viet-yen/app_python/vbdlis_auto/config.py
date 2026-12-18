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
