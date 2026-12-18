"""Tiến độ bền vững theo từng file Excel."""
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
        with self._lock:
            rec = self.data["tb"].setdefault(tb, {"marks": []})
            rec.setdefault("marks", []).append(f"{kind}:{name}@{datetime.now():%Y-%m-%d %H:%M:%S}")
            self._save()

    def pending_marks(self, tb: str) -> list[str]:
        marks = self.get(tb).get("marks", [])
        bam = [m.split("@")[0][4:] for m in marks if m.startswith("bam:")]
        ok = {m.split("@")[0][8:] for m in marks if m.startswith("xacnhan:")}
        return [b for b in bam if b not in ok]

    def resolve_marks(self, tb: str, note: str) -> list[str]:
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
        import time
        tmp = self.path + ".tmp"
        with open(tmp, "w", encoding="utf-8") as f:
            json.dump(self.data, f, ensure_ascii=False, indent=1)
            f.flush()
            os.fsync(f.fileno())
        for i in range(16):
            try:
                os.replace(tmp, self.path)
                return
            except PermissionError:
                if i == 15:
                    raise
                time.sleep(min(0.025 * 2**i, 0.6))
