import os
import queue
import tempfile
import threading
import unittest
from unittest.mock import patch

from vbdlis_auto import config, engine
from vbdlis_auto.models import Dataset, HoSo
from vbdlis_auto.state import StateStore


class TestPageBatches(unittest.TestCase):
    def setUp(self):
        tmp = self.enterContext(tempfile.TemporaryDirectory())
        self.enterContext(patch.dict(os.environ, VBDLIS_AUTO_HOME=tmp))
        self.changes = threading.Condition()
        self.started = []
        self.filled = set()
        self.release = {n: threading.Event() for n in range(1, 9)}
        case = self
        barrier = threading.Barrier(8)

        class Runner:
            def __init__(self, n, settings, seed):
                self.n = n

            def open(self):
                return "Test"

            def begin_tb(self, h):
                barrier.wait(5)

            def do(self, h, stage, step, attempt):
                with case.changes:
                    if step == "Điền người nộp":
                        case.filled.add(self.n)
                        case.changes.notify_all()
                        return
                    case.started.append(self.n)
                    case.changes.notify_all()
                if not case.release[self.n].wait(6):
                    raise AssertionError("Test worker was not released")

            def close(self):
                pass

        ds = Dataset(os.path.join(tmp, "batch.xlsx"), hoso=[HoSo(str(n), n) for n in range(1, 9)])
        def plan(h, *args, **kwargs):
            load = "Mở Tiếp nhận hồ sơ" if h.row % 2 else "Điền Phường/Xã, Quy trình"
            return [(load, None), ("Điền người nộp", None), ("⚠ Lưu hồ sơ", "M-LUUHOSO")]

        self.enterContext(patch.object(engine, "plan_steps", plan))
        s = config.Settings(workers=8, mode="real", dry_run=True, stage_a=True, stage_b=False, stage_c=False)
        self.runner = engine.Engine(ds, s, queue.Queue(), StateStore(ds.path), runner_cls=Runner)
        self.addCleanup(self.finish)

    def finish(self):
        self.runner.stop()
        for release in self.release.values():
            release.set()
        for t in self.runner.threads:
            t.join(5)
            self.assertFalse(t.is_alive())

    def first_group(self):
        self.runner.start()
        with self.changes:
            self.assertTrue(self.changes.wait_for(lambda: len(self.started) >= 4, 5))
            self.assertFalse(self.changes.wait_for(lambda: len(self.started) > 4, .2))
            return list(self.started)

    def test_fourth_worker_must_finish_before_next_group(self):
        first = self.first_group()
        for n in first[:3]:
            self.release[n].set()
        with self.changes:
            self.assertTrue(self.changes.wait_for(lambda: len(self.filled) == 3, 3))
            self.assertFalse(self.changes.wait_for(lambda: len(self.started) > 4, .2))
        self.runner.pause()
        self.release[first[3]].set()
        with self.changes:
            self.assertFalse(self.changes.wait_for(lambda: len(self.started) > 4, .2))
        self.runner.resume()
        with self.changes:
            self.assertTrue(self.changes.wait_for(lambda: len(self.started) == 8, 3))
        for r in self.release.values():
            r.set()
        for t in self.runner.threads:
            t.join(5)
        self.assertEqual(self.runner.counts["ok"], 8)

    def test_stop_cancels_waiting_group(self):
        first = self.first_group()
        self.runner.stop()
        for n in first:
            self.release[n].set()
        for t in self.runner.threads:
            t.join(5)
            self.assertFalse(t.is_alive())
        self.assertEqual(self.started, first)
        self.assertFalse(any(self.runner.store.pending_marks(h.tb) for h in self.runner.ds.hoso))

    def test_failed_step_releases_turn_and_partial_group_runs(self):
        h = self.runner.ds.hoso[0]
        with self.assertRaisesRegex(RuntimeError, "network"):
            with self.runner._page_turn(h, "Mở Tiếp nhận hồ sơ") as admitted:
                self.assertTrue(admitted)
                raise RuntimeError("network")

        completed = []
        def run_steps():
            for _ in range(4):
                with self.runner._page_turn(h, "Điền Phường/Xã, Quy trình") as admitted:
                    if admitted:
                        completed.append(True)

        worker = threading.Thread(target=run_steps, daemon=True)
        worker.start()
        try:
            worker.join(3)
            self.assertFalse(worker.is_alive())
            self.assertEqual(len(completed), 4)
        finally:
            self.runner.stop()
            worker.join(3)
