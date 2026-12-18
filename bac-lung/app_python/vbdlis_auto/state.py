"""Tiến độ bền vững theo từng file Excel (README §8.3): chạy lại không làm lại TB đã xong,
không tự chạy lại TB đã bấm nút ⚠ mà chưa thấy xác nhận (khóa M-).

Chỉ lưu số TB, trạng thái, bước, mã lỗi, mốc thời gian — không lưu họ tên / số giấy tờ.
"""
from __future__ import annotations

import hashlib
import json
import os
import threading
from datetime import datetime

from . import config


def _key(path: str) -> str:
    return hashlib.sha1(os.path.abspath(path).lower().encode("utf-8")).hexdigest()[:16]


class StateStore:
    def __init__(self, src_path: str):
        self.path = os.path.join(config.data_dir(), "state", _key(src_path) + ".json")
        self._lock = threading.Lock()
        self.data: dict = {"src": os.path.basename(src_path), "tb": {}}
        try:
            with open(self.path, encoding="utf-8") as f:
                self.data = json.load(f)
        except (OSError, ValueError):
            pass

    def get(self, tb: str) -> dict:
        with self._lock:
            return dict(self.data["tb"].get(tb, {}))

    def update(self, tb: str, **kw) -> None:
        with self._lock:
            rec = self.data["tb"].setdefault(tb, {"marks": []})
            rec.update(kw)
            self._save()

    def mark(self, tb: str, kind: str, name: str) -> None:
        """kind = 'bam' (vừa bấm nút không hoàn tác) / 'xacnhan' (đã thấy trang xác nhận)."""
        with self._lock:
            rec = self.data["tb"].setdefault(tb, {"marks": []})
            rec.setdefault("marks", []).append(f"{kind}:{name}@{datetime.now():%Y-%m-%d %H:%M:%S}")
            self._save()

    def pending_marks(self, tb: str) -> list[str]:
        """Nút đã bấm mà chưa có xác nhận → TB phải kiểm tra tay."""
        marks = self.get(tb).get("marks", [])
        bam = [m.split("@")[0][4:] for m in marks if m.startswith("bam:")]
        ok = {m.split("@")[0][8:] for m in marks if m.startswith("xacnhan:")}
        return [b for b in bam if b not in ok]

    def mark_names(self, tb: str, kind: str) -> list[str]:
        """Tên các mốc `kind` ('bam' / 'xacnhan' / …) theo thứ tự ghi: lịch sử ('marks_done') rồi mốc hiện tại.
        Dùng để biết bước nào đã xác nhận xong kể cả khi người dùng đã gỡ mốc (Đã kiểm tay)."""
        rec = self.get(tb)
        out = []
        for m in list(rec.get("marks_done") or []) + list(rec.get("marks") or []):
            head = str(m).split("@")[0]
            if head.startswith(kind + ":"):
                out.append(head[len(kind) + 1:])
        return out

    def drop_bam(self, tb: str, name: str, note: str) -> None:
        """Bấm rồi nhưng trang không lưu gì (app đã đóng cửa sổ) → gỡ dấu 'bam' cuối của nút đó, ghi lại vào 'marks_done'."""
        with self._lock:
            rec = self.data["tb"].setdefault(tb, {"marks": []})
            marks = rec.setdefault("marks", [])
            for i in range(len(marks) - 1, -1, -1):
                if marks[i].split("@")[0] == f"bam:{name}":
                    rec.setdefault("marks_done", []).append(marks.pop(i))
                    rec["marks_done"].append(f"boqua:{name}:{note}@{datetime.now():%Y-%m-%d %H:%M:%S}")
                    break
            self._save()

    def resolve_marks(self, tb: str, note: str) -> list[str]:
        """Người dùng đã kiểm tay trên VBDLIS: chuyển mọi mốc sang 'marks_done' (giữ lịch sử, kèm ghi chú)
        để lần bấm sau vẫn phát hiện được nút treo. Trả về tên các nút đang treo vừa gỡ."""
        with self._lock:
            rec = self.data["tb"].setdefault(tb, {"marks": []})
            marks = rec.get("marks", [])
            bam = [m.split("@")[0][4:] for m in marks if m.startswith("bam:")]
            ok = {m.split("@")[0][8:] for m in marks if m.startswith("xacnhan:")}
            pending = [b for b in bam if b not in ok]
            if marks:
                rec.setdefault("marks_done", []).extend(marks)
                rec["marks_done"].append(f"kiemtay:{note}@{datetime.now():%Y-%m-%d %H:%M:%S}")
            rec["marks"] = []
            self._save()
            return pending

    def forget(self) -> None:
        with self._lock:
            self.data["tb"] = {}
            self._save()

    def _save(self) -> None:
        tmp = self.path + ".tmp"
        with open(tmp, "w", encoding="utf-8") as f:
            json.dump(self.data, f, ensure_ascii=False, indent=1)
        os.replace(tmp, self.path)
