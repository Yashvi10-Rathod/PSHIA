"""
Unit tests for automated task dispatcher and delegation engine.
"""

from pathlib import Path
import tempfile
import unittest
from unittest.mock import patch

from src.core.dispatcher import TaskDispatcher
from src.core.models import HandoverTask, ShiftHandoverReport, ShiftMetadata, TaskStatus, UrgencyLevel


class TestTaskDispatcher(unittest.TestCase):
    """Verifies batch task distribution, officer file generation, and manifest tracking."""

    def setUp(self):
        self.report = ShiftHandoverReport(
            report_id="SHR-DISPATCH-TEST",
            metadata=ShiftMetadata(
                handover_date="2026-10-29",
                shift_name="Night Watch",
                outgoing_officer="Insp. V. K. Jadeja",
                station_precinct="Sector 1",
            ),
            summary="Dispatch test handover",
            tasks=[
                HandoverTask(
                    task_id="TASK-001",
                    description="Submit impound report",
                    assigned_to="Officer Davis",
                    deadline="17:00 hrs",
                    urgency=UrgencyLevel.ROUTINE,
                ),
                HandoverTask(
                    task_id="TASK-002",
                    description="Log fingerprint evidence",
                    assigned_to="Det. Reynolds",
                    deadline="16:30 hours",
                    urgency=UrgencyLevel.HIGH,
                ),
                HandoverTask(
                    task_id="TASK-003",
                    description="Conduct witness interview",
                    assigned_to="Officer Davis",
                    deadline="18:00 hrs",
                    urgency=UrgencyLevel.HIGH,
                ),
                HandoverTask(
                    task_id="TASK-004",
                    description="Unassigned noise complaint follow-up",
                    assigned_to="Not specified",
                    deadline="Not specified",
                    urgency=UrgencyLevel.ROUTINE,
                ),
            ],
        )

    def test_get_assigned_officers(self):
        """Verifies distinct officers discovery without including 'Not specified'."""
        officers = TaskDispatcher.get_assigned_officers(self.report)
        self.assertEqual(len(officers), 2)
        self.assertIn("Officer Davis", officers)
        self.assertIn("Det. Reynolds", officers)

    @patch("src.core.notifier.has_smtp_configured", return_value=False)
    def test_auto_dispatch_all_generates_briefings_and_manifest(self, mock_has_smtp):
        """Verifies automated slicing, individual JSON/Excel generation, and central manifest."""
        with tempfile.TemporaryDirectory() as tmp_dir:
            out_path = Path(tmp_dir)
            manifest = TaskDispatcher.auto_dispatch_all(self.report, output_dir=out_path, deconflict_duties=False)

            self.assertEqual(manifest["total_officers_dispatched"], 2)
            self.assertEqual(manifest["total_tasks_dispatched"], 3)
            self.assertEqual(manifest["unassigned_tasks_count"], 1)

            # Check individual files generated
            davis_json = out_path / "Officer_Davis_duty_briefing.json"
            davis_excel = out_path / "Officer_Davis_duty_slip.xlsx"
            reynolds_json = out_path / "Det__Reynolds_duty_briefing.json"
            manifest_file = out_path / "dispatch_manifest.json"

            self.assertTrue(davis_json.exists())
            self.assertTrue(davis_excel.exists())
            self.assertTrue(reynolds_json.exists())
            self.assertTrue(manifest_file.exists())

    @patch("src.core.notifier.has_smtp_configured", return_value=False)
    def test_auto_dispatch_with_priority_deconfliction(self, mock_has_smtp):
        """Verifies same-day duplicate duties retain only higher priority task (HIGH > ROUTINE)."""
        with tempfile.TemporaryDirectory() as tmp_dir:
            out_path = Path(tmp_dir)
            manifest = TaskDispatcher.auto_dispatch_all(self.report, output_dir=out_path, deconflict_duties=True)

            # Officer Davis had TASK-001 (Routine) and TASK-003 (High)
            # Davis retains only TASK-003; TASK-001 moved to unassigned
            self.assertEqual(manifest["total_officers_dispatched"], 2)
            self.assertEqual(manifest["total_tasks_dispatched"], 2)
            self.assertEqual(manifest["unassigned_tasks_count"], 2)
            self.assertEqual(len(manifest["deconflicted_duties"]), 1)
            self.assertEqual(manifest["deconflicted_duties"][0]["officer_name"], "Officer Davis")
            self.assertEqual(manifest["deconflicted_duties"][0]["retained_task_id"], "TASK-003")


if __name__ == "__main__":
    unittest.main()
