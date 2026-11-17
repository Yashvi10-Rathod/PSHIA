"""
Unit tests for Autonomous Roster File Watcher & Ingestion Daemon.
"""

import json
from pathlib import Path
import shutil
import tempfile
import unittest

from src.core.watcher import RosterWatcher
from src.cli import run_autonomous_data_pipeline, find_latest_roster_file


class TestRosterWatcher(unittest.TestCase):
    """Test suite for automated background file watcher and autonomous pipeline."""

    def setUp(self):
        self.temp_dir = Path(tempfile.mkdtemp(prefix="test_watcher_"))
        self.watch_dir = self.temp_dir / "incoming"
        self.watch_dir.mkdir(parents=True, exist_ok=True)
        self.processed_file = self.temp_dir / "processed_files.json"

    def tearDown(self):
        shutil.rmtree(self.temp_dir, ignore_errors=True)

    def test_watcher_detection_and_processing(self):
        """Verifies that watcher detects new files in incoming folder and tracks them."""
        watcher = RosterWatcher(watch_dir=self.watch_dir, processed_file=self.processed_file)

        # Place a mock shift file into watch directory
        test_file = self.watch_dir / "shift_incoming.txt"
        test_file.write_text(
            "HANDOVER LOG - 2026-10-30\n"
            "Officer Davis to handle perimeter patrol on Main St. High priority.\n"
            "Officer Miller to inspect armory inventory by 16:00.",
            encoding="utf-8",
        )

        candidates = watcher.scan_for_new_files()
        self.assertEqual(len(candidates), 1)
        self.assertEqual(candidates[0].name, "shift_incoming.txt")

        # Run single pass processing
        processed_count = watcher.check_once()
        self.assertEqual(processed_count, 1)

        # Verify processed record was written to index file
        self.assertTrue(self.processed_file.exists())
        with open(self.processed_file, "r", encoding="utf-8") as f:
            records = json.load(f)
        self.assertIn(str(test_file.resolve()), records)
        self.assertEqual(records[str(test_file.resolve())]["file_name"], "shift_incoming.txt")

    def test_watcher_skips_unmodified_files(self):
        """Verifies that previously processed files are not re-triggered."""
        watcher = RosterWatcher(watch_dir=self.watch_dir, processed_file=self.processed_file)
        test_file = self.watch_dir / "shift_duplicate.txt"
        test_file.write_text("Officer Davis on traffic duty.", encoding="utf-8")

        # Process once
        first_count = watcher.check_once()
        self.assertEqual(first_count, 1)

        # Immediately scan again without modifications
        second_candidates = watcher.scan_for_new_files()
        self.assertEqual(len(second_candidates), 0)

        second_count = watcher.check_once()
        self.assertEqual(second_count, 0)

    def test_autonomous_data_pipeline_execution(self):
        """Verifies run_autonomous_data_pipeline executes end-to-end without interactive prompts."""
        sample_path = Path("data/samples/shift_day_sample.txt")
        report = run_autonomous_data_pipeline(str(sample_path), skip_export=True)
        self.assertIsNotNone(report)
        self.assertGreater(len(report.tasks), 0)

    def test_find_latest_roster_file(self):
        """Verifies find_latest_roster_file identifies a valid existing roster file."""
        roster_path = find_latest_roster_file()
        self.assertTrue(roster_path.exists())


if __name__ == "__main__":
    unittest.main()
