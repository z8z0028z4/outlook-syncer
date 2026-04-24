import threading
import time
import unittest

from outlook_monitor import MirrorCore


class SlowMirrorCore(MirrorCore):
    SYNC_INTERVAL_SECONDS = 1
    STOP_JOIN_TIMEOUT_SECONDS = 1

    def __init__(self):
        self.logs = []
        super().__init__(log_callback=self.logs.append)
        self.entered = threading.Event()
        self.release = threading.Event()
        self.body_lock = threading.Lock()
        self.active_count = 0
        self.max_active_count = 0
        self.body_calls = 0

    def log(self, message):
        self.logs.append(message)

    def _run_sync_body(self, local_root, account_email, stop_event):
        with self.body_lock:
            self.active_count += 1
            self.body_calls += 1
            self.max_active_count = max(self.max_active_count, self.active_count)

        self.entered.set()
        deadline = time.time() + 0.5
        while not stop_event.is_set() and not self.release.is_set() and time.time() < deadline:
            time.sleep(0.01)

        with self.body_lock:
            self.active_count -= 1

        return not stop_event.is_set()


class HealthCheckedMirrorCore(MirrorCore):
    def __init__(self, health_ok):
        super().__init__()
        self.health_ok = health_ok
        self.entered_com_body = False

    def check_mapi_health(self):
        return self.health_ok

    def process_outlook_folder(self, outlook_folder, local_parent_path, namespace=None, stop_event=None):
        self.entered_com_body = True
        return True


class MirrorCoreLifecycleTests(unittest.TestCase):
    def test_manual_sync_once_skips_when_manual_sync_is_active(self):
        core = SlowMirrorCore()
        config = {"mirror_local_path": "tmp", "mirror_account_email": "user@example.com"}

        self.assertTrue(core.sync_once(config))
        self.assertTrue(core.entered.wait(timeout=1))
        self.assertFalse(core.sync_once(config))

        core.release.set()
        core.sync_thread.join(timeout=1)

        self.assertFalse(core.sync_thread.is_alive())
        self.assertEqual(core.body_calls, 1)
        self.assertEqual(core.max_active_count, 1)

    def test_manual_sync_during_auto_sync_does_not_overlap(self):
        core = SlowMirrorCore()
        config = {"mirror_local_path": "tmp", "mirror_account_email": "user@example.com"}

        self.assertTrue(core.start_auto_sync(config))
        self.assertTrue(core.entered.wait(timeout=1))
        self.assertTrue(core.sync_once(config))
        core.sync_thread.join(timeout=1)

        self.assertEqual(core.body_calls, 1)
        self.assertEqual(core.max_active_count, 1)
        self.assertTrue(any("Sync already running" in message for message in core.logs))

        core.release.set()
        self.assertTrue(core.stop_auto_sync())

    def test_start_auto_sync_is_idempotent(self):
        core = SlowMirrorCore()
        config = {"mirror_local_path": "tmp", "mirror_account_email": "user@example.com"}

        self.assertTrue(core.start_auto_sync(config))
        self.assertFalse(core.start_auto_sync(config))

        core.release.set()
        self.assertTrue(core.stop_auto_sync())
        self.assertFalse(core.is_auto_sync_running())

    def test_unhealthy_mapi_probe_skips_com_sync(self):
        core = HealthCheckedMirrorCore(health_ok=False)

        self.assertFalse(core._run_sync_body("tmp", "user@example.com", threading.Event()))
        self.assertFalse(core.entered_com_body)

    def test_resource_snapshot_formatter_handles_unavailable_stats(self):
        core = MirrorCore()

        self.assertEqual(core.format_resource_snapshot(None), "unavailable")
        self.assertIn("error=boom", core.format_resource_snapshot({"error": "boom"}))

    def test_resource_snapshot_formatter_includes_core_metrics(self):
        core = MirrorCore()

        formatted = core.format_resource_snapshot({"handles": 12, "memory_mb": 34.5, "threads": 6})

        self.assertIn("handles=12", formatted)
        self.assertIn("memory=34.5MB", formatted)
        self.assertIn("threads=6", formatted)


if __name__ == "__main__":
    unittest.main()
