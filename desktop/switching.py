"""Đổi phiên trên đúng tab Chrome của luồng. Không chép cookie hay lưu OTP."""
from __future__ import annotations

import json
import os
import time
from urllib.parse import urlsplit


def origin(url):
    parsed = urlsplit(url)
    host = parsed.hostname
    if not host or parsed.username is not None or parsed.password is not None or "\\" in url:
        raise ValueError("Địa chỉ đăng nhập không hợp lệ.")
    if parsed.scheme != "https" and not (parsed.scheme == "http" and host in ("127.0.0.1", "localhost")):
        raise ValueError("Địa chỉ đăng nhập phải dùng HTTPS.")
    port = parsed.port
    default = 443 if parsed.scheme == "https" else 80
    return f"{parsed.scheme}://{host}" + (f":{port}" if port and port != default else "")


def _protect(data, binding, decrypt=False):
    """DPAPI trong phạm vi người dùng Windows, ràng buộc địa bàn, tài khoản và trang."""
    if os.name != "nt":
        raise ValueError("Chỉ hỗ trợ ghi nhớ trên Windows.")
    import ctypes as ct
    from ctypes.wintypes import DWORD

    class Blob(ct.Structure):
        _fields_ = [("size", DWORD), ("ptr", ct.c_void_p)]

        @classmethod
        def create(cls, value):
            return cls(len(value), ct.cast(ct.create_string_buffer(value), ct.c_void_p))

    src, key, dest = Blob.create(data), Blob.create(binding), Blob()
    lib = ct.windll.crypt32
    func = lib.CryptUnprotectData if decrypt else lib.CryptProtectData
    if not func(ct.byref(src), None, ct.byref(key), None, None, 1, ct.byref(dest)):
        raise ValueError("Windows không thể đọc hoặc ghi mật khẩu cho địa bàn này.")
    try:
        return ct.string_at(dest.ptr, dest.size)
    finally:
        ct.memset(dest.ptr, 0, dest.size)
        ct.windll.kernel32.LocalFree(ct.c_void_p(dest.ptr))


class SwitchSecret:
    def __init__(self, root, key):
        self.key = key
        self.path = root / (key + ".dpapi")
        self._binding = None
        self._value = None

    def binding(self, settings):
        return json.dumps([self.key, settings.tai_khoan.strip().casefold(), settings.base_url,
                           settings.extra.get("switch_sso", "")]).encode()

    def read(self, settings):
        binding = self.binding(settings)
        if binding != self._binding:
            self._binding, self._value = binding, None
            try:
                self._value = _protect(self.path.read_bytes(), binding, decrypt=True).decode()
            except (OSError, ValueError):
                pass
        return self._value

    def set(self, settings, password, remember=False):
        binding = self.binding(settings)
        if password:
            if not settings.tai_khoan.strip() or not isinstance(password, str):
                raise ValueError("Điền tên tài khoản trước khi đặt mật khẩu chuyển địa bàn.")
            origin(settings.base_url)
        if password and remember:
            tmp = self.path.with_suffix(".tmp")
            tmp.write_bytes(_protect(password.encode(), binding))
            tmp.replace(self.path)
        else:
            self.path.unlink(missing_ok=True)
        self._binding, self._value = binding, password or None


# Chỉ bấm mục đăng xuất mang nhãn rõ ràng. Không đoán URL hay bấm nút xác nhận chung.
_LOGOUT = r"""
if (location.origin !== args.origin || pw() || captcha() || names().length !== 1 ||
    names()[0] !== args.oldUser) return 'changed';
const norm = s => (s || '').normalize('NFD').replace(/[\u0300-\u036f]/g, '')
  .toLowerCase().replace(/đ/g,'d').replace(/\s+/g,' ').trim();
const label = el => norm((el.innerText || '').trim() || el.value || el.getAttribute('aria-label') || el.title);
const buttons = [...document.querySelectorAll('button,a,[role=menuitem],[role=button],input[type=submit]')];
const signOut = buttons.filter(b => vis(b) && !b.disabled &&
  /^(dang xuat( khoi he thong)?|thoat he thong|sign out|log ?out)$/.test(label(b)));
if (signOut.length === 1) { signOut[0].click(); return 'clicked'; }
if (signOut.length > 1 || !args.open) return 'missing';
const menu = [...document.querySelectorAll('.dropdown-user .dropdown-toggle, .user-menu .dropdown-toggle,' +
  'header [aria-haspopup], nav [aria-haspopup], .navbar .dropdown-toggle, .user-info [data-toggle=dropdown],' +
  'header [data-bs-toggle=dropdown], header [data-toggle=dropdown], .top-menu .dropdown-toggle')]
  .filter(b => vis(b) && norm(b.textContent).includes(args.oldUser));
if (menu.length !== 1) return 'missing';
menu[0].click();
return 'opened';
"""

_CONFIRM = r"""
if (location.origin !== args.origin) return false;
for (const box of document.querySelectorAll('[role=dialog],.modal,.swal2-popup,.sweet-alert,.bootbox')) {
  if (!vis(box) || !/đăng xuất|log ?out|sign out/i.test(box.innerText)) continue;
  const yes = [...box.querySelectorAll('button')].filter(el => vis(el) && !el.disabled &&
      /^(đăng xuất|đồng ý|có|ok|yes|log ?out|sign out)$/i.test(el.innerText.trim()));
  if (yes.length === 1) { yes[0].click(); return true; }
}
return false;
"""

# Kiểm tra trang, hai ô đăng nhập và điểm gửi trong cùng lần thực thi trên cùng trang.
_LOGIN = r"""
if (!args.allowed.includes(location.origin) || captcha()) return false;
const u = userBox(), p = pw(), b = p && submitBtn(p);
if (!u || !p || !b || p.disabled || p.readOnly || u.form !== p.form ||
    inputs().filter(el => el.type === 'password').length !== 1 ||
    !/đăng nhập|dang nhap|log ?in|sign in|tiếp tục|continue/i.test(b.innerText || b.value || b.title) ||
    (b.form && b.form !== p.form)) return false;
const destination = b.getAttribute('formaction') || p.form?.getAttribute('action') || location.href;
if (!args.allowed.includes(new URL(destination, location.href).origin)) return false;
const set = (el, value) => {
  Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, 'value').set.call(el, value);
  for (const event of ['input','change']) el.dispatchEvent(new Event(event, {bubbles:true}));
};
set(u, args.user);
if (u.value !== args.user || !p.isConnected || !b.isConnected || captcha()) return false;
set(p, args.password);
if (p.value !== args.password || b.disabled || captcha() || !b.isConnected) return false;
b.click();
return true;
"""


def _eval(page, lib, script, **args):
    return page.c.eval("(() => {const args=" + json.dumps(args) + ";\n" + lib + script + "})()")


def switch_account(tab, n, settings, password, current, timeout=35):
    """Một lần đổi, một lần gửi. Dừng nếu chuyển tab, bị yêu cầu xác thực hoặc không rõ tài khoản."""
    cdp = tab.module.cdp
    home = origin(settings.base_url)
    allowed = [home]
    if settings.extra.get("switch_sso"):
        allowed.append(origin(settings.extra["switch_sso"]))
    expected = settings.tai_khoan.strip()
    if not password or not expected or not current():
        return "cancelled", ""
    page = cdp.LoginPage(n, settings)
    try:
        state = page.state()
        if origin(state["url"]) not in allowed:
            return "switch_failed", "Trang đăng nhập chưa được cho phép trong Cài đặt."
        if state.get("captcha"):
            return "challenge", "Cần xác thực CAPTCHA trên Chrome."
        if state.get("otp") and not state.get("pw") and not state.get("names"):
            return "otp", "Chờ xác thực OTP trên Chrome."
        if not state.get("pw"):
            users = state.get("names") or []
            if origin(state["url"]) != home or len(users) != 1:
                return "switch_failed", "Không xác định duy nhất một tài khoản để đăng xuất."
            if users[0].casefold() == expected.casefold():
                return "ok", "Đã đúng tài khoản."
            if not current():
                return "cancelled", ""
            result = _eval(page, cdp.LOGIN_LIB, _LOGOUT, origin=home, oldUser=users[0], open=True)
            if result == "opened":
                for _ in range(12):
                    time.sleep(.15)
                    if not current():
                        return "cancelled", ""
                    result = _eval(page, cdp.LOGIN_LIB, _LOGOUT, origin=home, oldUser=users[0], open=False)
                    if result != "missing":
                        break
            if result != "clicked":
                return "switch_failed", "Không tìm thấy đúng nút Đăng xuất. Đã giữ phiên cũ."

        submitted = confirmed = False
        deadline = time.monotonic() + timeout
        while current() and time.monotonic() < deadline:
            time.sleep(.25)
            try:
                state = page.state()
            except Exception:
                continue  # Chrome có thể hủy ngữ cảnh JS khi trang vừa chuyển.
            url = state.get("url", "")
            if not url or url == "about:blank" or state.get("ready") == "loading":
                continue
            if origin(url) not in allowed:
                return "switch_failed", "Trang đăng nhập khác địa chỉ đã cho phép. Kiểm tra SSO trong Cài đặt."
            if not current():
                return "cancelled", ""
            if state.get("captcha"):
                return "challenge", "Cần xác thực CAPTCHA trên Chrome."
            if state.get("pw"):
                if submitted:
                    if state.get("err"):
                        return "switch_failed", "Trang từ chối đăng nhập. Kiểm tra tài khoản và mật khẩu."
                    continue
                if not state.get("user"):
                    continue
                if not _eval(page, cdp.LOGIN_LIB, _LOGIN, allowed=allowed, user=expected, password=password):
                    return "switch_failed", "Không xác nhận được biểu mẫu đăng nhập."
                submitted = True
            elif state.get("otp") and not state.get("names"):
                return "otp", "Chờ mã OTP của tài khoản mới."
            elif origin(url) == home and state.get("names") == [expected.casefold()]:
                return "ok", "Đã đổi tài khoản."
            elif not confirmed and not submitted and origin(url) == home:
                confirmed = _eval(page, cdp.LOGIN_LIB, _CONFIRM, origin=home)
        if not current():
            return "cancelled", ""
        return "switch_failed", "Chưa xác nhận được tài khoản mới. Đã dừng để tránh gửi lặp."
    finally:
        page.close()
