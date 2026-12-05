"""Web giả lập từ bản ghi mẫu (ghi_mau.py) – chạy hoàn toàn trên máy, không nối tới VBDLIS.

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
