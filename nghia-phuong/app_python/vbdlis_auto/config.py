"""Thư mục dữ liệu và cài đặt (settings.json). Không lưu mật khẩu / mã OTP."""
from __future__ import annotations

import json
import os
import threading
from dataclasses import asdict, dataclass, field

APP_NAME = "VbdlisAutoNghiaPhuong"
SHARED_PROFILES_APP = "VbdlisAuto"          # Dùng chung thư mục hồ sơ Chrome cũ (w1..w32), không tạo mới
BASE_URL = "https://bgi.mplis.gov.vn/"
BASE_PORT = 9221            # luồng N dùng cổng 9221+N
MAX_WORKERS = 32          # cổng 9222…9253; mỗi luồng 1 hồ sơ Chrome riêng, khoảng 300–500 MB RAM/luồng
LOGIN_MODES = ("manual", "auto")   # manual = Đăng nhập thủ công | auto = Tự động đăng nhập
NGHIEP_VU = "nghia_phuong"
NP_PHUONG_XA = "7486"                       # Xã Nghĩa Phương
NP_QUY_TRINH = "BNI_XA_KH2959_DK_KCG"       # XA_KH2959: Đăng ký đất đai … lần đầu (Thực hiện KH 2959)
_DOI_NGHIEP_VU = ("phuong_xa", "quy_trinh", "thoi_han_nn", "nguon_goc_nn", "dieu_kien_cap_giay")
NHE_CHAN_MAC_DINH = ("*.png *.jpg *.jpeg *.gif *.webp *.bmp *.ico *.woff *.woff2 *.ttf *.otf *.eot "
                     "*google-analytics.com* *googletagmanager.com*")


def data_dir() -> str:
    root = os.environ.get("VBDLIS_AUTO_HOME") or os.path.join(
        os.environ.get("LOCALAPPDATA") or os.path.expanduser("~"), APP_NAME)
    for sub in ("logs", "anh-loi", "state"):
        os.makedirs(os.path.join(root, sub), exist_ok=True)
    return root


def _legacy_data_dir() -> str:
    if os.environ.get("VBDLIS_AUTO_HOME"):
        return os.environ["VBDLIS_AUTO_HOME"]
    return os.path.join(os.environ.get("LOCALAPPDATA") or os.path.expanduser("~"), SHARED_PROFILES_APP)


def _normalize_profiles_root(path: str) -> str:
    """Chống chọn nhầm sâu 1 cấp vào thư mục con w1 (vd. ...\\profiles\\w1 → ...\\profiles)."""
    import re
    p = os.path.normpath(os.path.abspath(path))
    base = os.path.basename(p)
    if re.fullmatch(r"w\d+", base, re.I) and os.path.isdir(os.path.join(p, "Default")):
        return os.path.dirname(p)
    return p


def _legacy_profiles_dir() -> str:
    """Ưu tiên thư mục hồ sơ Chrome cũ từ VbdlisAuto (tự sửa nếu bị trỏ nhầm vào ...\\profiles\\w1)."""
    legacy = _legacy_data_dir()
    try:
        with open(os.path.join(legacy, "settings.json"), encoding="utf-8") as f:
            old = json.load(f)
        p = str(old.get("profiles_dir") or "").strip().strip("\"'")
        if p and os.path.isdir(p):
            return _normalize_profiles_root(p)
    except (OSError, ValueError):
        pass
    return os.path.join(legacy, "profiles")


def profiles_root(settings: "Settings | None" = None) -> str:
    """Thư mục gốc chứa các hồ sơ phiên Chrome (w1, w2, …). Trống → dùng lại hồ sơ Chrome cũ của VbdlisAuto."""
    custom = str(getattr(settings, "profiles_dir", "") or "").strip() if settings is not None else ""
    while len(custom) >= 2 and custom[0] == custom[-1] and custom[0] in ("\"", "'"):
        custom = custom[1:-1].strip()
    root = _normalize_profiles_root(custom) if custom else _legacy_profiles_dir()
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
                       "điền ô Tài khoản chuyên viên ở Cài đặt")
    me = ns[0]
    if acc and me != acc:
        return False, f"W-TAIKHOAN – đang đăng nhập {me}, khác tài khoản cài đặt {acc}"
    return True, me


@dataclass
class Settings:
    base_url: str = BASE_URL
    chrome_path: str = ""
    chromedriver_path: str = ""
    profiles_dir: str = ""
    login_mode: str = "manual"
    workers: int = 2
    chi_luong: str = ""
    mode: str = "demo"
    dry_run: bool = True
    only_valid: bool = False
    stage_a: bool = True
    stage_b: bool = True
    stage_c: bool = False
    tai_khoan: str = ""
    nghiep_vu: str = NGHIEP_VU
    phuong_xa: str = NP_PHUONG_XA
    quy_trinh: str = NP_QUY_TRINH
    dieu_kien_cap_giay: str = "3"
    dang_ky_lan_dau: bool = True
    ten_giay_to_tn: str = ""
    tk_chuyen_vien: str = ""
    tk_lanh_dao: str = ""
    thoi_han_nn: str = "năm 2076"
    nguon_goc_nn: str = "3"
    thoi_han_dat_o: str = "Lâu dài"
    nguon_goc_dat_o: str = "2"
    loai_hsq_don: str = "Đơn đăng ký"
    loai_hsq_giay_to: str = "Giấy tờ hồ sơ"
    loai_hsq_thong_bao: str = "Thông báo xác nhận kết quả đăng ký"
    tu_tra_ho_so: bool = True
    tre_thao_tac_ms: int = 1500
    noi_cap: str = "Cục Cảnh sát Quản lý hành chính về TTXH"
    demo_loi_pct: int = 15
    demo_toc_do: float = 1.0
    scan_dir: str = ""
    hide_chrome: bool = False
    chrome_app_mode: bool = True
    chrome_scale: float = 0.75
    che_do_nhe: bool = False
    nhe_chan: str = NHE_CHAN_MAC_DINH
    nhe_an: str = ""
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
        # Lần đầu chạy Nghĩa Phương: kế thừa sẵn cấu hình Chrome/tài khoản từ bản VbdlisAuto cũ
        try:
            with open(os.path.join(_legacy_data_dir(), "settings.json"), encoding="utf-8") as f:
                old = json.load(f)
            for k in ("profiles_dir", "chrome_path", "chromedriver_path", "workers", "chrome_app_mode",
                      "chrome_scale", "tai_khoan", "tk_chuyen_vien", "tk_lanh_dao", "hide_chrome", "che_do_nhe"):
                if k in old and hasattr(s, k):
                    setattr(s, k, old[k])
        except (OSError, ValueError):
            pass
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
    try:
        s.tre_thao_tac_ms = max(0, min(10000, int(s.tre_thao_tac_ms)))
    except (TypeError, ValueError):
        s.tre_thao_tac_ms = 1500
    try:
        s.chrome_scale = max(0.45, min(1.0, float(s.chrome_scale)))
    except (TypeError, ValueError):
        s.chrome_scale = 0.75
    return s


def save_settings(s: Settings) -> None:
    with _lock:
        tmp = settings_path() + ".tmp"
        with open(tmp, "w", encoding="utf-8") as f:
            json.dump(asdict(s), f, ensure_ascii=False, indent=2)
        os.replace(tmp, settings_path())
