import json
import tempfile
import unittest
from pathlib import Path

from mismatch_snapshot_store import MismatchSnapshotStore


class MismatchSnapshotStoreTests(unittest.TestCase):
    def setUp(self):
        self.temp_dir = tempfile.TemporaryDirectory()
        self.store = MismatchSnapshotStore(Path(self.temp_dir.name) / "state.json")
        self.mismatch = {
            "employee_id": "EMP-1",
            "attendance_date": "2026-12-03",
            "mismatch_fields": ["IN"],
            "mismatch_types": ["in_punch_time_difference"],
            "lumax_in": "08:00:00",
            "lumax_out": "",
            "mantra_in": "08:05:00",
            "mantra_out": "",
            "has_def_records": False
        }

    def tearDown(self):
        self.temp_dir.cleanup()

    def test_first_run_seeds_old_history_and_shows_today(self):
        old = dict(self.mismatch, attendance_date="2026-12-02")
        today, baseline = self.store.identify_new(
            "PLANT-A|1|2", [old, self.mismatch], [old, self.mismatch], "2026-12-03"
        )
        self.assertTrue(baseline)
        self.assertEqual(today, [self.mismatch])

    def test_next_run_only_shows_unseen_or_changed_mismatch(self):
        self.store.identify_new(
            "PLANT-A|1|2", [self.mismatch], [self.mismatch], "2026-12-03"
        )
        same, baseline = self.store.identify_new(
            "PLANT-A|1|2", [self.mismatch], [self.mismatch], "2026-12-03"
        )
        changed = dict(self.mismatch, mantra_in="08:10:00")
        new, _ = self.store.identify_new(
            "PLANT-A|1|2", [self.mismatch, changed], [self.mismatch, changed], "2026-12-03"
        )
        self.assertFalse(baseline)
        self.assertEqual(same, [])
        self.assertEqual(new, [changed])

    def test_state_file_contains_hashes_not_employee_or_punch_values(self):
        self.store.identify_new(
            "PLANT-A|1|2", [self.mismatch], [self.mismatch], "2026-12-03"
        )
        content = self.store.path.read_text(encoding="utf-8")
        self.assertNotIn("EMP-1", content)
        self.assertNotIn("08:05:00", content)

    def test_unmark_allows_bedrock_failure_to_retry_on_next_poll(self):
        self.store.identify_new(
            "PLANT-A|1|2", [self.mismatch], [self.mismatch], "2026-12-03"
        )
        changed = dict(self.mismatch, mantra_in="08:12:00")
        first, _ = self.store.identify_new(
            "PLANT-A|1|2", [self.mismatch, changed],
            [self.mismatch, changed], "2026-12-03"
        )
        self.assertEqual(first, [changed])
        self.store.unmark("PLANT-A|1|2", first)
        retry, _ = self.store.identify_new(
            "PLANT-A|1|2", [self.mismatch, changed],
            [self.mismatch, changed], "2026-12-03"
        )
        self.assertEqual(retry, [changed])


if __name__ == "__main__":
    unittest.main()
