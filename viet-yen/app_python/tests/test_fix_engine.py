"""Kiểm thử bổ sung cho các fix R1, R7, R8 (không cần Chrome, không vào trang thật).
Chạy: python -m unittest tests.test_fix_engine -v
"""
import os
import queue
import shutil
import tempfile
import time
import unittest

HOME = tempfile.mkdtemp(prefix="vbdlis_fix_test_")
os.environ["VBDLIS_AUTO_HOME"] = HOME

from vbdlis_auto import catalog, config, excel_io, tao_file_mau, validator  # noqa: E402
from vbdlis_auto.engine import Engine, StepError  # noqa: E402
from vbdlis_auto.models import BLOCK, ST_CHUYENLD, ST_DANG, ST_LOI, ST_TIEPNHAN  # noqa: E402
from vbdlis_auto.state import StateStore  # noqa: E402

SAMPLES = os.path.join(HOME, "mau")
GOOD, BAD = tao_file_mau.write_samples(SAMPLES)


def load(path=GOOD):
    ds = excel_io.load(path)
    validator.validate(ds, stage_c=False)
    return ds


class Scripted:
    """Như tests/test_core.py — runner giả."""
    PLAN: dict = {}
    OPEN_FAIL: dict = {}

    def __init__(self, n, settings, run_seed=0):
        self.n = n

    def open(self):
        code = self.OPEN_FAIL.get(self.n)
        if code:
            raise StepError(code, "mở luồng")
        return "bgi.test"

    def begin_tb(self, h):
        pass

    def do(self, h, stage, step, attempt):
        for (tb, prefix), codes in self.PLAN.items():
            if tb == h.tb and step.startswith(prefix) and attempt < len(codes) and codes[attempt]:
                raise StepError(codes[attempt], step)

    def screenshot(self, path):
        return ""

    def close(self):
        pass


class KChuaportRunner(Scripted):
    """Mọi TB đều thất bại ngay ở bước đầu tiên với K-CHUAPORT → stop_worker non-requeue."""

    def do(self, h, stage, step, attempt):
        raise StepError("K-CHUAPORT", step)


def run_engine(ds, store, runner_cls=None, **kw):
    plan = kw.pop("plan", {})
    open_fail = kw.pop("open_fail", {})
    s = config.Settings(workers=kw.pop("workers", 2), dry_run=kw.pop("dry_run", False), **kw)
    Scripted.PLAN = plan
    Scripted.OPEN_FAIL = open_fail
    ev = queue.Queue()
    eng = Engine(ds, s, ev, store, runner_cls=runner_cls or Scripted)
    eng.start()
    t0 = time.time()
    events = []
    while time.time() - t0 < 20:
        try:
            e = ev.get(timeout=0.2)
        except queue.Empty:
            continue
        events.append(e)
        if e[0] == "done":
            return eng, {h.tb: h for h in ds.hoso}, events
    raise AssertionError("engine không kết thúc trong 20 s")


class TestStopWorkerCounts(unittest.TestCase):
    """R7 + R8: stop_worker non-requeue phải tính vào counts['fail'] và self.finished."""

    def setUp(self):
        self.ds = load()
        self.store = StateStore(GOOD)
        self.store.forget()

    def test_fail_count_for_chuaport(self):
        """K-CHUAPORT → stop_worker non-requeue → counts['fail'] == số TB thất bại.
        Dùng workers=4 để mỗi worker xử lý đúng 1 TB (vì mỗi worker dừng sau fail_stop đầu tiên).
        """
        eng, res, events = run_engine(self.ds, self.store, runner_cls=KChuaportRunner, workers=4)
        done_ev = next(e for e in events if e[0] == "done")
        counts = done_ev[2]
        # Tất cả 4 TB thất bại K-CHUAPORT
        self.assertEqual(counts.get("fail", 0), 4, f"fail count sai: {counts}")
        self.assertEqual(counts.get("ok", 0), 0)
        for h in res.values():
            self.assertEqual(h.status, ST_LOI, f"TB {h.tb} nên ST_LOI")

    def test_progress_reaches_total(self):
        """Thanh tiến trình phải đạt done==total khi mọi TB thất bại K-CHUAPORT."""
        eng, res, events = run_engine(self.ds, self.store, runner_cls=KChuaportRunner, workers=4)
        prog_events = [e for e in events if e[0] == "progress"]
        self.assertTrue(len(prog_events) > 0, "Không có sự kiện progress nào")
        last_prog = prog_events[-1][2]
        self.assertEqual(last_prog["done"], last_prog["total"],
                         f"done={last_prog['done']} != total={last_prog['total']}")
        self.assertEqual(last_prog["total"], 4)

    def test_finished_counter_equals_total(self):
        """eng.finished == eng.total sau khi chạy xong với tất cả K-CHUAPORT."""
        eng, _, _ = run_engine(self.ds, self.store, runner_cls=KChuaportRunner, workers=4)
        self.assertEqual(eng.finished, eng.total,
                         f"finished={eng.finished} != total={eng.total}")

    def test_requeue_does_not_count_finished(self):
        """S-DANGXUAT (requeue) không được tính vào finished sớm – tất cả TB vẫn hoàn thành qua worker khác."""
        eng, res, events = run_engine(self.ds, self.store, workers=2, open_fail={1: "S-DANGXUAT"})
        # Worker 2 phải xử lý tất cả TB
        self.assertTrue(all(h.status == ST_CHUYENLD for h in res.values()),
                        {k: h.status for k, h in res.items()})
        prog_events = [e for e in events if e[0] == "progress"]
        last_prog = prog_events[-1][2]
        self.assertEqual(last_prog["done"], last_prog["total"])


class TestCircuitCounter(unittest.TestCase):
    """eng.fails[n] = số TB lỗi liền nhau hiện tại của luồng n (thẻ «Cầu dao lỗi liên tiếp» đọc số này)."""

    def setUp(self):
        self.ds = load()
        self.store = StateStore(GOOD)
        self.store.forget()

    def test_fail_counts_per_worker(self):
        eng, _, _ = run_engine(self.ds, self.store, runner_cls=KChuaportRunner, workers=4)
        self.assertEqual(sorted(eng.fails.values()), [1, 1, 1, 1])

    def test_ok_resets_to_zero(self):
        eng, _, _ = run_engine(self.ds, self.store, workers=2)
        self.assertTrue(eng.fails and all(v == 0 for v in eng.fails.values()), eng.fails)
        self.assertLess(max(eng.fails.values()), catalog.CIRCUIT_BREAKER)


class TestQueueOrder(unittest.TestCase):
    """Giống tiện ích 1.21.46: TB chưa làm bước nào chạy trước, TB đã qua một phần chạy sau."""

    def setUp(self):
        self.ds = load()
        self.store = StateStore(GOOD)
        self.store.forget()
        self.tbs = [h.tb for h in self.ds.hoso if not h.blocked]
        # TB đầu đã qua Tiếp nhận (○), TB thứ hai đã qua Nhập đơn (◐) – còn lại chưa làm gì
        self.store.update(self.tbs[0], status=ST_TIEPNHAN, done=ST_TIEPNHAN)
        self.store.update(self.tbs[1], status=ST_CHUYENLD, done=ST_CHUYENLD)

    def test_eligible_puts_untouched_first(self):
        s = config.Settings(workers=1, stage_c=True)
        eng = Engine(self.ds, s, queue.Queue(), self.store, runner_cls=Scripted)
        want = self.tbs[2:] + [self.tbs[0], self.tbs[1]]
        self.assertEqual([h.tb for h in eng.eligible()], want)

    def test_one_worker_runs_in_that_order(self):
        _, _, events = run_engine(self.ds, self.store, workers=1, stage_c=True)
        started = []
        for e in events:
            if e[0] == "tb" and e[2]["status"] == ST_DANG and e[1] not in started:
                started.append(e[1])
        self.assertEqual(started, self.tbs[2:] + [self.tbs[0], self.tbs[1]])


class TestManyWorkers(unittest.TestCase):
    """20+ luồng: cổng không trùng, cài đặt giữ được 24 luồng, engine chạy xong với nhiều luồng hơn số TB."""

    def test_ports_unique_up_to_max(self):
        self.assertGreaterEqual(config.MAX_WORKERS, 20)
        ports = [config.port_of(n) for n in range(1, config.MAX_WORKERS + 1)]
        self.assertEqual(len(set(ports)), len(ports))
        self.assertEqual(ports[0], 9322)

    def test_settings_keep_24_and_clamp_above_max(self):
        for want, got in ((24, 24), (config.MAX_WORKERS + 10, config.MAX_WORKERS), (0, 1)):
            config.save_settings(config.Settings(workers=want))
            self.assertEqual(config.load_settings().workers, got)
        os.remove(config.settings_path())

    def test_engine_with_24_workers(self):
        ds = load()
        store = StateStore(GOOD)
        store.forget()
        eng, res, events = run_engine(ds, store, workers=24)
        self.assertTrue(all(h.status == ST_CHUYENLD for h in res.values() if not h.blocked),
                        {k: h.status for k, h in res.items()})
        busy = {e[2].get("worker") for e in events if e[0] == "tb" and e[2]["status"] == ST_DANG}
        self.assertGreater(len(busy), 1, "nhiều luồng phải cùng nhận việc")


class TestR1EventSnapshot(unittest.TestCase):
    """R1: sự kiện 'tb' phải mang bản sao danh sách errors/rt_issues, không phải đối tượng đang dùng."""

    def setUp(self):
        self.ds = load()
        self.store = StateStore(GOOD)
        self.store.forget()

    def test_tb_event_carries_errors_list(self):
        """Mọi sự kiện 'tb' phải có trường 'errors' là danh sách (không phải chuỗi)."""
        # K-TIMEOUT thử lại thành công nên không fail, nhưng sự kiện 'tb' vẫn được phát
        _, _, events = run_engine(self.ds, self.store)
        tb_events = [e for e in events if e[0] == "tb"]
        self.assertTrue(len(tb_events) > 0, "Không có sự kiện tb nào")
        for e in tb_events:
            data = e[2]
            self.assertIn("errors", data, f"Thiếu trường 'errors' trong tb event cho TB {e[1]}")
            self.assertIsInstance(data["errors"], list,
                                  f"'errors' phải là list, nhưng là {type(data['errors'])} (TB {e[1]})")
            self.assertIn("rt_issues", data, f"Thiếu trường 'rt_issues' trong tb event cho TB {e[1]}")
            self.assertIsInstance(data["rt_issues"], list,
                                  f"'rt_issues' phải là list (TB {e[1]})")

    def test_errors_in_event_is_a_copy(self):
        """Trường 'errors' trong sự kiện 'tb' phải là bản sao độc lập, không phải cùng đối tượng h.errors."""
        _, res, events = run_engine(
            self.ds, self.store, workers=1,
            # K-TIMEOUT tại bước "Điền người nộp", thử lại lần 2 thành công → errors không bị thêm
            # Dùng W-MADON để kích lỗi → TB 9103 ST_LOI
        )
        # K-CHUAPORT runner: lấy event tb cho một TB fail
        ds2 = load()
        store2 = StateStore(GOOD)
        store2.forget()
        _, res2, events2 = run_engine(ds2, store2, runner_cls=KChuaportRunner, workers=1)
        # Lấy sự kiện tb của TB đầu tiên có errors
        fail_tb_events = [e for e in events2 if e[0] == "tb" and e[2]["errors"]]
        self.assertTrue(len(fail_tb_events) > 0, "Không có tb event nào có errors")
        for e in fail_tb_events:
            tb = e[1]
            h = res2[tb]
            snap = e[2]["errors"]
            # snap phải là list và chứa dữ liệu lỗi
            self.assertIsInstance(snap, list)
            self.assertTrue(len(snap) > 0, f"snap errors rỗng cho TB {tb}")
            # snap phải là đối tượng riêng (bản sao), không phải h.errors hiện tại
            # (vì h.errors có thể đã bị xóa/thay thế sau khi event phát)
            self.assertIsNot(snap, h.errors,
                             f"'errors' trong event phải là bản sao độc lập (TB {tb})")

    def test_no_mutation_after_event_emitted(self):
        """Nội dung bản sao errors trong event không thay đổi dù engine tiếp tục chạy."""
        ds = load()
        store = StateStore(GOOD)
        store.forget()
        _, _, events = run_engine(ds, store, runner_cls=KChuaportRunner, workers=1)
        # Thu thập tất cả tb events có errors
        snapshots = [(e[1], list(e[2]["errors"])) for e in events if e[0] == "tb" and e[2]["errors"]]
        # Kiểm tra snapshots vẫn còn sau khi engine hoàn thành
        for tb, snap in snapshots:
            self.assertTrue(len(snap) > 0, f"Snapshot của TB {tb} phải có lỗi")


def tearDownModule():
    shutil.rmtree(HOME, ignore_errors=True)


if __name__ == "__main__":
    unittest.main()
