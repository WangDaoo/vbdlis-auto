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
