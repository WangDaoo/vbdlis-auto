"""Ghi mẫu trang VBDLIS trong lúc chạy thật → dữ liệu cho web giả lập (xem phat_lai_mau.py).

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
