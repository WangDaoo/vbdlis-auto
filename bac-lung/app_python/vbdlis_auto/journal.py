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
