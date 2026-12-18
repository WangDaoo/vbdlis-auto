"""Nói chuyện thẳng với Chrome qua cổng DevTools (không cần chromedriver)."""
from __future__ import annotations

import base64
import hashlib
import itertools
import json
import os
import random
import tempfile
import time
import urllib.request

from . import config


class CDPError(Exception):
    pass


class CDP:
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


def set_window(n: int, settings, left=None, top=None, width=None, height=None, front: bool = False) -> None:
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


def _worker_pids(ns: list[int]) -> set[int]:
    """Lấy tập PID các tiến trình Chrome đang mở cổng DevTools của các luồng `ns` (Windows)."""
    if os.name != "nt" or not ns:
        return set()
    try:
        import ctypes
        import ctypes.wintypes as wt
        import struct
        ports = {config.port_of(int(n)) for n in ns}
        ip = ctypes.WinDLL("iphlpapi")
        size = wt.DWORD(0)
        ip.GetExtendedTcpTable(None, ctypes.byref(size), False, 2, 3, 0)
        if not size.value:
            return set()
        buf = ctypes.create_string_buffer(size.value)
        if ip.GetExtendedTcpTable(buf, ctypes.byref(size), False, 2, 3, 0) != 0:
            return set()
        raw = buf.raw
        cnt = struct.unpack_from("<I", raw, 0)[0]
        pids: set[int] = set()
        for i in range(cnt):
            off = 4 + i * 24
            if off + 24 > len(raw):
                break
            _, _, lp, _, _, pid = struct.unpack_from("<6I", raw, off)
            port = ((lp & 0xFF) << 8) | ((lp >> 8) & 0xFF)
            if port in ports and pid:
                pids.add(int(pid))
        return pids
    except Exception:
        return set()


def raise_windows(ns: list[int], focus: bool = False) -> int:
    """Đưa các cửa sổ Chrome thật của luồng `ns` nổi lên trước trên Windows (vượt chặn focus)."""
    if os.name != "nt" or not ns:
        return 0
    pids = _worker_pids(ns)
    if not pids:
        return 0
    try:
        import ctypes
        import ctypes.wintypes as wt
        u = ctypes.WinDLL("user32")
        CB = ctypes.WINFUNCTYPE(wt.BOOL, wt.HWND, wt.LPARAM)
        u.EnumWindows.argtypes = [CB, wt.LPARAM]
        u.EnumWindows.restype = wt.BOOL
        u.IsWindowVisible.argtypes = [wt.HWND]
        u.IsIconic.argtypes = [wt.HWND]
        u.GetClassNameW.argtypes = [wt.HWND, wt.LPWSTR, ctypes.c_int]
        u.GetWindowThreadProcessId.argtypes = [wt.HWND, ctypes.POINTER(wt.DWORD)]
        u.ShowWindow.argtypes = [wt.HWND, ctypes.c_int]
        u.SetWindowPos.argtypes = [wt.HWND, wt.HWND, ctypes.c_int, ctypes.c_int,
                                   ctypes.c_int, ctypes.c_int, ctypes.c_uint]
        u.SetForegroundWindow.argtypes = [wt.HWND]

        hwnds: list[int] = []

        def cb(hwnd, _lparam):
            pid = wt.DWORD()
            u.GetWindowThreadProcessId(hwnd, ctypes.byref(pid))
            if pid.value not in pids:
                return 1
            if not u.IsWindowVisible(hwnd) and not u.IsIconic(hwnd):
                return 1
            cls = ctypes.create_unicode_buffer(64)
            u.GetClassNameW(hwnd, cls, 64)
            if cls.value == "Chrome_WidgetWin_1":
                hwnds.append(int(hwnd))
            return 1

        u.EnumWindows(CB(cb), 0)
        SWP_FLAGS = 0x0001 | 0x0002 | 0x0010  # NOSIZE | NOMOVE | NOACTIVATE
        for hwnd in hwnds:
            if u.IsIconic(hwnd):
                u.ShowWindow(hwnd, 9)  # SW_RESTORE
            u.SetWindowPos(hwnd, -1, 0, 0, 0, 0, SWP_FLAGS)  # HWND_TOPMOST
            u.SetWindowPos(hwnd, -2, 0, 0, 0, 0, SWP_FLAGS)  # HWND_NOTOPMOST
        if focus and hwnds:
            try:
                u.SetForegroundWindow(hwnds[-1])
            except Exception:
                pass
        return len(hwnds)
    except Exception:
        return 0


def show(n: int, settings) -> None:
    k = (n - 1) % 12
    set_window(n, settings, left=40 + 30 * k, top=40 + 30 * k, front=True)
    raise_windows([n], focus=True)


def close_browser(n: int) -> bool:
    try:
        with browser_conn(n) as b:
            b.call("Browser.close")
        return True
    except Exception:
        return False


MIN_W, MIN_H = 520, 260


def grid(count: int, area: tuple[int, int, int, int], cols: int = 0,
         min_w: int = MIN_W, min_h: int = MIN_H) -> list[tuple[int, int, int, int]]:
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
    x, y, w, h = area
    cw, ch = max(500, w * 2 // 3), max(400, h * 2 // 3)
    k = max(1, min(count, (h - ch) // step + 1, (w - cw) // step + 1))
    return [(x + step * (i % k), y + step * (i % k), cw, ch) for i in range(count)]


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
    c, _ = page_conn(n, settings, timeout=3)
    with c:
        c.eval(HUD_JS % (json.dumps(text), json.dumps(color), json.dumps(tag or f"[L{n}]")))


CAPTCHA_DETECT_JS = r"""
(() => {
  const vis = el => { if (!el) return false; const r = el.getBoundingClientRect(), s = getComputedStyle(el);
    return r.width > 0 && r.height > 0 && s.visibility !== 'hidden' && s.display !== 'none'; };
  const RE = /captcha|recaptcha|hcaptcha|geetest|turnstile|g-recaptcha|vbd-ajax/i;
  for (const box of document.querySelectorAll('#vbd-ajax-recaptcha')) {
    if (!vis(box)) continue;
    const r = box.getBoundingClientRect();
    if (r.width < 60 || r.height < 30) continue;
    if (!box.querySelector('canvas, img, .sliderbg, .btn_slide, [class*=slide]')) continue;
    return true;
  }
  return [...document.querySelectorAll('[id*=captcha i],[class*=captcha i],[data-sitekey],img[src*=captcha i],iframe')]
    .some(el => {
      if (el.closest('#vbdlis-auto-hud') || !vis(el)) return false;
      if (el.tagName === 'IFRAME') {
        return RE.test([el.src, el.title, el.name, el.id, el.getAttribute('class') || ''].join(' '));
      }
      if (el.tagName === 'IMG') return true;
      return RE.test([el.id, el.getAttribute('class') || '', el.getAttribute('name') || ''].join(' '));
    });
})()
"""


def has_captcha(n: int, settings, timeout: float = 3) -> bool:
    try:
        c, _ = page_conn(n, settings, timeout=timeout)
        with c:
            return bool(c.eval(CAPTCHA_DETECT_JS))
    except Exception:
        return False


SLIDER_STATE_JS = r"""
(() => {
  const vis = el => { if (!el) return false; const r = el.getBoundingClientRect(), s = getComputedStyle(el);
    return r.width > 0 && r.height > 0 && s.visibility !== 'hidden' && s.display !== 'none'; };
  const box = [...document.querySelectorAll('#vbd-ajax-recaptcha')].find(b => {
    if (!vis(b)) return false;
    const r = b.getBoundingClientRect();
    return r.width >= 60 && r.height >= 30 && b.querySelector('canvas, img, .sliderbg, .btn_slide, [class*=slide]');
  });
  if (!box) return {box: false};
  let img = null, area = 0;
  for (const el of box.querySelectorAll('canvas, img')) {
    if (!vis(el)) continue;
    const r = el.getBoundingClientRect(), a = r.width * r.height;
    if (a > area) { img = el; area = a; }
  }
  if (img) {
    const r0 = img.getBoundingClientRect();
    if (r0.top < 0 || r0.left < 0 || r0.bottom > innerHeight || r0.right > innerWidth) {
      img.scrollIntoView({block: 'center', inline: 'center'});
    }
  }
  let handle = null, fallback = null;
  for (const css of ['.sliderbg', '.btn_slide', '.slider-btn', '.slider', '[class*=slide]']) {
    for (const el of box.querySelectorAll(css)) {
      if (!vis(el)) continue;
      const w = el.getBoundingClientRect().width;
      if (!fallback) fallback = el;
      if (w >= 8 && w <= 90) { handle = el; break; }
    }
    if (handle) break;
  }
  handle = handle || fallback;
  const rect = el => { const r = el.getBoundingClientRect();
    return {x: r.left, y: r.top, w: r.width, h: r.height}; };
  return {box: true, img: img ? rect(img) : null, handle: handle ? rect(handle) : null,
          sx: window.scrollX || 0, sy: window.scrollY || 0};
})()
"""

SLIDER_TRIES = 4
SLIDER_WAIT = 4.0


def _slider_ready() -> bool:
    for name in ("solve", "CaptchaPredictor"):
        try:
            mod = __import__("sider_captcha_solver", fromlist=[name])
            if getattr(mod, name, None) is not None:
                return True
        except Exception:
            continue
    return False


def _slider_ai(path: str) -> float:
    result, last = None, None
    try:
        from sider_captcha_solver import solve as _solve
    except Exception:
        _solve = None
    if _solve is not None:
        try:
            result = _solve(path, detailed=True)
        except TypeError:
            try:
                result = _solve(path)
            except Exception as e:
                last = e
        except Exception as e:
            last = e
    if result is None:
        try:
            from sider_captcha_solver import CaptchaPredictor
        except Exception:
            CaptchaPredictor = None
        pred = None
        if CaptchaPredictor is not None:
            for kw in ({"model_path": "best", "device": "auto"}, {"model_path": "best.pt"}, {}):
                try:
                    pred = CaptchaPredictor(**kw)
                    break
                except Exception as e:
                    last = e
            for meth in ("predict", "solve", "run"):
                fn = getattr(pred, meth, None) if pred is not None else None
                if not callable(fn):
                    continue
                try:
                    result = fn(path)
                    break
                except Exception as e:
                    last = e
    if result is None:
        raise CDPError(f"AI khong tra ket qua: {last}")
    if isinstance(result, bool):
        raise CDPError("AI tra true/false")
    if isinstance(result, (int, float)):
        return float(result)
    if isinstance(result, dict):
        for k in ("distance", "sliding_distance", "slide_distance", "offset"):
            if result.get(k) is not None:
                return float(result[k])
        gx, sx = result.get("gap_x"), result.get("slider_x")
        if gx is not None and sx is not None:
            return float(gx) - float(sx)
        raise CDPError("AI khong tra khoang cach")
    for attr in ("distance", "sliding_distance"):
        v = getattr(result, attr, None)
        if v is not None:
            return float(v)
    raise CDPError(f"AI tra {type(result).__name__}")


def _png_size(data: bytes) -> tuple[int, int]:
    import struct
    if len(data) >= 24 and data[:8] == b"\x89PNG\r\n\x1a\n":
        return struct.unpack(">II", data[16:24])
    return 0, 0


def _slider_state(c: CDP) -> dict:
    try:
        return c.eval(SLIDER_STATE_JS) or {"box": False}
    except CDPError:
        return {"box": False}


def _shot(c: CDP, r: dict, off: tuple = (0.0, 0.0)) -> bytes:
    clip = {"x": float(r["x"]) + float(off[0]), "y": float(r["y"]) + float(off[1]),
            "width": max(1.0, float(r["w"])), "height": max(1.0, float(r["h"])), "scale": 1}
    try:
        res = c.call("Page.captureScreenshot", format="png", clip=clip, captureBeyondViewport=True)
    except Exception:
        clip["x"] -= float(off[0])
        clip["y"] -= float(off[1])
        res = c.call("Page.captureScreenshot", format="png", clip=clip)
    return base64.b64decode(res.get("data") or "")


def _drag(c: CDP, h: dict, distance: float) -> None:
    x0 = float(h["x"]) + float(h["w"]) / 2
    y0 = float(h["y"]) + float(h["h"]) / 2
    c.call("Input.dispatchMouseEvent", type="mouseMoved", x=x0, y=y0, button="none", buttons=0)
    time.sleep(random.uniform(0.05, 0.12))
    c.call("Input.dispatchMouseEvent", type="mousePressed", x=x0, y=y0, button="left",
           buttons=1, clickCount=1)
    time.sleep(random.uniform(0.08, 0.16))
    total = max(4.0, float(distance))
    for f0, f1, n in ((0.0, 0.55, 9), (0.55, 0.88, 7), (0.88, 1.0, 5)):
        for i in range(1, n + 1):
            x = x0 + total * (f0 + (f1 - f0) * i / n)
            jy = random.choice((-1, 0, 0, 0, 1)) if random.random() < 0.2 else 0
            c.call("Input.dispatchMouseEvent", type="mouseMoved", x=x, y=y0 + jy,
                   button="left", buttons=1)
            time.sleep(random.uniform(0.012, 0.03))
    if total >= 18:
        c.call("Input.dispatchMouseEvent", type="mouseMoved",
               x=x0 + total + random.uniform(1.5, 4.0), y=y0, button="left", buttons=1)
        time.sleep(random.uniform(0.12, 0.22))
    c.call("Input.dispatchMouseEvent", type="mouseMoved", x=x0 + total, y=y0, button="left", buttons=1)
    time.sleep(random.uniform(0.15, 0.3))
    c.call("Input.dispatchMouseEvent", type="mouseReleased", x=x0 + total, y=y0, button="left",
           buttons=0, clickCount=1)


def _slider_refresh(c: CDP) -> None:
    try:
        c.eval("""(() => {
          const box = [...document.querySelectorAll('#vbd-ajax-recaptcha')]
            .find(b => b.getBoundingClientRect().width > 0);
          if (!box) return false;
          for (const css of ['.captcha-refresh', '.refresh', '[class*=refresh]']) {
            const el = [...box.querySelectorAll(css)].find(e => e.getBoundingClientRect().width > 0);
            if (el) { el.click(); return true; }
          }
          return false;
        })()""")
    except Exception:
        pass


def solve_slider(n: int, settings, tries: int = SLIDER_TRIES, wait: float = SLIDER_WAIT) -> bool:
    if not _slider_ready():
        raise CDPError("chua cai sider-captcha-solver")
    c, _t = page_conn(n, settings, timeout=10)
    with c:
        try:
            c.call("Page.bringToFront")
        except Exception:
            pass
        prev_sig = ""
        for attempt in range(1, tries + 1):
            st = _slider_state(c)
            if not st.get("box"):
                return True
            r_img, r_h = st.get("img"), st.get("handle")
            if not r_img or not r_h:
                return False
            off = (st.get("sx") or 0.0, st.get("sy") or 0.0)
            png = _shot(c, r_img, off)
            if not png:
                return False
            sig = hashlib.md5(png).hexdigest()
            if attempt > 1:
                _slider_refresh(c)
                time.sleep(0.4)
                st = _slider_state(c)
                if not st.get("box"):
                    return True
                r_img = st.get("img") or r_img
                r_h = st.get("handle") or r_h
                off = (st.get("sx") or 0.0, st.get("sy") or 0.0)
                png = _shot(c, r_img, off) or png
                sig = hashlib.md5(png).hexdigest()
            jitter = random.uniform(-2.5, 2.5) if (attempt > 1 and sig == prev_sig) else 0.0
            prev_sig = sig
            tmp_path = ""
            try:
                with tempfile.NamedTemporaryFile(delete=False, suffix=".png") as tmp:
                    tmp.write(png)
                    tmp_path = tmp.name
                dist = _slider_ai(tmp_path)
                iw, _ih = _png_size(png)
                css_w = float(r_img.get("w") or 0)
                if iw and css_w and abs(iw - css_w) > 1.5:
                    dist = dist * (css_w / iw)
                dist += jitter
                if css_w:
                    dist = max(3.0, min(dist, css_w - 2))
                if not (3 <= dist <= 900):
                    continue
                _drag(c, r_h, dist)
            finally:
                if tmp_path and os.path.exists(tmp_path):
                    try:
                        os.remove(tmp_path)
                    except OSError:
                        pass
            deadline = time.time() + wait
            while time.time() < deadline:
                time.sleep(0.25)
                st2 = _slider_state(c)
                if not st2.get("box"):
                    return True
                if st2.get("img"):
                    off2 = (st2.get("sx") or 0.0, st2.get("sy") or 0.0)
                    new = _shot(c, st2["img"], off2)
                    if new and hashlib.md5(new).hexdigest() != sig:
                        break
        return False


LOGIN_LIB = r"""
const vis = el => { if (!el) return false; const r = el.getBoundingClientRect(), s = getComputedStyle(el);
  return r.width > 0 && r.height > 0 && s.visibility !== 'hidden' && s.display !== 'none'; };
const attrs = el => [el.name, el.id, el.placeholder, el.getAttribute('aria-label'), el.getAttribute('autocomplete'),
  el.getAttribute('formcontrolname'), el.className].join(' ');
const labelOf = el => { let t = '';
  if (el.id) { const l = document.querySelector('label[for="' + CSS.escape(el.id) + '"]'); if (l) t += l.textContent; }
  const c = el.closest('label'); if (c) t += ' ' + c.textContent;
  if (!t.trim() && el.parentElement) t = el.parentElement.textContent; return t.replace(/\s+/g, ' ').trim(); };
const bodyText = () => { const h = document.getElementById('vbdlis-auto-hud');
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
        self.c.call("Input.insertText", text=text)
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
    t0, st = time.time(), {}
    while time.time() - t0 < timeout:
        time.sleep(0.4)
        try:
            st = p.state()
        except Exception:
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


def _auto_slider(n: int, settings) -> bool:
    try:
        return bool(solve_slider(n, settings))
    except Exception:
        return False


def login_password(n: int, settings, user: str, password: str, remember: bool = True,
                   timeout: float = 40) -> tuple[str, str]:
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
                if _auto_slider(n, settings):
                    time.sleep(0.6)
                    continue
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
                if k2 == "captcha" and _auto_slider(n, settings):
                    k2, st2 = _wait_change(p, base, "captcha", 20, st2.get("err") or "")
                if k2 == "pw" and st2.get("err"):
                    return "err", "Sai tài khoản / mật khẩu? Trang báo: " + st2["err"]
                continue
            if not nav and time.time() - t0 > 8:
                p.goto(base)
                nav = True
            time.sleep(0.5)
        return "err", "Hết giờ chờ trang đăng nhập"
    finally:
        p.close()


def login_otp(n: int, settings, code: str, remember: bool = True, timeout: float = 20) -> tuple[str, str]:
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
        if k2 == "captcha" and _auto_slider(n, settings):
            k2, st2 = _wait_change(p, base, "captcha", 20, st2.get("err") or "")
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


PEEK_JS = r"""
(() => {
  const vis = el => { if (!el) return false; const r = el.getBoundingClientRect(), s = getComputedStyle(el);
    return r.width > 0 && r.height > 0 && s.visibility !== 'hidden' && s.display !== 'none'; };
  const norm = s => String(s || '').replace(/\s+/g, ' ').trim();
  const jc = [...document.querySelectorAll('.jconfirm.jconfirm-open')].filter(vis).pop();
  const dialog = jc ? norm(((jc.querySelector('.jconfirm-title') || {}).textContent || '') + ' - '
    + ((jc.querySelector('.jconfirm-content') || jc).textContent || '')).slice(0, 140) : '';
  const toastEl = [...document.querySelectorAll('.jq-toast-single,.toast,.noty_bar,.swal2-popup,.alert-danger')].filter(vis).pop();
  const toast = toastEl ? norm(toastEl.textContent).slice(0, 120) : '';
  const pw = !![...document.querySelectorAll('input[type=password]')].find(vis);
  const cap = !![...document.querySelectorAll('#vbd-ajax-recaptcha,[id*=captcha i]')].find(vis);
  const path = location.pathname.replace(/^\/+/, '').slice(0, 48) || '/';
  return {url: location.href, path, title: norm(document.title).slice(0, 60), dialog, toast, pw, cap};
})()
"""


def peek_page(n: int, settings, timeout: float = 2.5) -> dict:
    """Đọc siêu nhẹ trạng thái DOM thật của luồng n (chỉ vài trăm byte JSON, không chụp ảnh)."""
    c, _ = page_conn(n, settings, timeout=timeout)
    with c:
        return c.eval(PEEK_JS) or {}


def capture_jpeg(n: int, settings, quality: int = 38, timeout: float = 3.0) -> str:
    """Chụp ảnh JPEG nén nhẹ qua DevTools cho Lưới Giám sát (Wall). Trả data URL hoặc ''."""
    c, _ = page_conn(n, settings, timeout=timeout)
    with c:
        res = c.call("Page.captureScreenshot", format="jpeg", quality=max(15, min(80, int(quality))))
        b64 = res.get("data") or ""
        return f"data:image/jpeg;base64,{b64}" if b64 else ""
