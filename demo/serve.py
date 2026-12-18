"""Phục vụ trang giả lập Bắc Lũng trên máy này. Chạy python demo/serve.py."""
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
from urllib.parse import urlsplit

ROOT = Path(__file__).resolve().parent / "bac-lung"
TYPES = {".html": "text/html", ".css": "text/css", ".js": "text/javascript"}


class Handler(BaseHTTPRequestHandler):
    def do_GET(self):
        path = urlsplit(self.path).path
        if path.startswith("/dc/"):
            path = path[3:]
        if path in ("/", "/TiepNhanHoSo", "/mock-bac-lung.html"):
            path = "/index.html"
        file = self.server.assets.get(path)
        if not file:
            self.send_error(404)
            return
        self.send_response(200)
        self.send_header("Content-Type", TYPES[file.suffix] + "; charset=utf-8")
        self.send_header("Content-Length", str(file.stat().st_size))
        self.send_header("X-Content-Type-Options", "nosniff")
        self.end_headers()
        self.wfile.write(file.read_bytes())

    def log_message(self, *args):
        pass


class LocalServer(ThreadingHTTPServer):
    request_queue_size = 128


def local_server(port):
    files = [f for d in (ROOT, ROOT / "lib") for f in d.iterdir()
             if f.suffix in TYPES and f.is_file() and f.resolve().is_relative_to(ROOT)]
    server = LocalServer(("127.0.0.1", port), Handler)
    server.assets = {"/" + f.relative_to(ROOT).as_posix(): f for f in files}
    return server


if __name__ == "__main__":
    with local_server(8765) as server:
        print(f"Bắc Lũng · http://127.0.0.1:{server.server_port}/   (Ctrl+C để dừng)")
        try:
            server.serve_forever()
        except KeyboardInterrupt:
            pass
