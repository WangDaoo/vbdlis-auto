"""Thư mục dữ liệu và cài đặt (settings.json). Không lưu mật khẩu / mã OTP."""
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
