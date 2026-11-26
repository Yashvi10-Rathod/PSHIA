"""
Unit tests for Gujarat Police duty rules:
1. Post-24-hour duty mandatory next-day rest/holiday rule.
2. Same-day concurrent duty priority resolution rule ("jo prior hai wohi duty aaye").
"""

from pathlib import Path
import tempfile
import unittest
from unittest.mock import patch

from src.core.dispatcher import TaskDispatcher
from src.core.models import HandoverTask, ShiftHandoverReport, ShiftMetadata, TaskStatus, UrgencyLevel
from src.storage.task_registry import TaskStatusRegistry


class TestDutyRules(unittest.TestCase):
    """Verifies operational rest rules and same-day priority de-confliction."""

    def setUp(self):
        # Clear duty history in task status registry cache before each test
        registry = TaskStatusRegistry.load()
        registry["duty_history"] = {}
        TaskStatusRegistry.save()

    def test_is_24_hour_duty_detection(self):
        """Verifies detection of 24-hour shift indicators in Gujarati and English."""
        # Gujarati 24-hour phrases
        self.assertTrue(TaskDispatcher.is_24_hour_duty("કંટ્રોલ રૂમ ૨૪ કલાક ફરજ"))
        self.assertTrue(TaskDispatcher.is_24_hour_duty("24 કલાક સતત પહેરો અને સુરક્ષા"))
        self.assertTrue(TaskDispatcher.is_24_hour_duty("બંદોબસ્ત સમય: ૦૮:૦૦ થી ૦૮:૦૦ (૨૪ કલાક)"))
        self.assertTrue(TaskDispatcher.is_24_hour_duty("૨૪ કલાકની ડ્યુટી"))

        # English 24-hour phrases
        self.assertTrue(TaskDispatcher.is_24_hour_duty("24 hours control room watch"))
        self.assertTrue(TaskDispatcher.is_24_hour_duty("24 hrs continuous security detail"))
        self.assertTrue(TaskDispatcher.is_24_hour_duty("24-hour command post watch"))
        self.assertTrue(TaskDispatcher.is_24_hour_duty("Shift: 08:00 to 08:00"))

        # Standard non-24h shifts
        self.assertFalse(TaskDispatcher.is_24_hour_duty("સવારની શિફ્ટ ૦૮:૦૦ થી ૧૨:૦૦"))
        self.assertFalse(TaskDispatcher.is_24_hour_duty("જનરલ ડે શિફ્ટ ૧૦:૩૦ થી ૧૮:૦૦"))
        self.assertFalse(TaskDispatcher.is_24_hour_duty("નાઇટ પેટ્રોલિંગ ૨૦:૦૦ થી ૦૮:૦૦"))

    def test_same_day_concurrent_duty_prioritization(self):
        """
        Rule 2: If an officer has multiple duties on the same day,
        only the higher priority duty is retained for that officer.
        Secondary conflicting duties are moved to the unassigned pool.
        """
        report = ShiftHandoverReport(
            report_id="SHR-PRIORITY-TEST",
            metadata=ShiftMetadata(
                handover_date="2026-11-26",
                shift_name="Day Watch",
                outgoing_officer="Insp. Jadeja",
            ),
            summary="Duplicate duty test",
            tasks=[
                HandoverTask(
                    task_id="TASK-LOW-01",
                    description="Routine station grocery store inventory check",
                    assigned_to="PC - ૧૦૧ - અશોકભાઈ પટેલ",
                    urgency=UrgencyLevel.ROUTINE,
                ),
                HandoverTask(
                    task_id="TASK-HIGH-01",
                    description="VIP Bandobast security picket at Assembly entrance",
                    assigned_to="PC - ૧૦૧ - અશોકભાઈ પટેલ",
                    urgency=UrgencyLevel.HIGH,
                ),
                HandoverTask(
                    task_id="TASK-OTHER-01",
                    description="Traffic junction patrol",
                    assigned_to="PC - ૨૦૨ - સુરેશભાઈ રાવલ",
                    urgency=UrgencyLevel.ROUTINE,
                ),
            ],
        )

        with tempfile.TemporaryDirectory() as tmp_dir:
            manifest = TaskDispatcher.auto_dispatch_all(
                report, output_dir=Path(tmp_dir), deconflict_duties=True, send_email_reminders=False
            )

            # Ashokbhai should have ONLY 1 task (TASK-HIGH-01)
            # TASK-LOW-01 should be de-conflicted and unassigned
            self.assertEqual(len(manifest["deconflicted_duties"]), 1)
            deconf = manifest["deconflicted_duties"][0]
            self.assertEqual(deconf["retained_task_id"], "TASK-HIGH-01")
            self.assertEqual(deconf["deconflicted_task_id"], "TASK-LOW-01")

            # In dispatched roster, Ashokbhai has 1 task
            ashok_entry = next(o for o in manifest["dispatched_roster"] if "અશોકભાઈ" in o["officer_name"])
            self.assertEqual(ashok_entry["task_count"], 1)

            # Unassigned pool contains TASK-LOW-01
            unassigned_ids = [u["task_id"] for u in manifest["unassigned_tasks"]]
            self.assertIn("TASK-LOW-01", unassigned_ids)

    def test_post_24hr_mandatory_next_day_rest_rule(self):
        """
        Rule 1: If an officer completes a 24-hour duty on Day D (e.g. 2026-11-25),
        the next calendar day D+1 (2026-11-26) is mandatory holiday/rest.
        If a Day D+1 roster attempts to assign them duty, active duty is suppressed
        and reallocated to Unassigned Pool.
        """
        officer_name = "HC - ૫૫૫ - રમેશભાઈ ચૌધરી"

        # 1. Day 1 (2026-11-25): Officer assigned 24-hour duty
        day1_report = ShiftHandoverReport(
            report_id="SHR-DAY1-24HR",
            metadata=ShiftMetadata(
                handover_date="2026-11-25",
                shift_name="Emergency 24hr Control Watch",
            ),
            summary="24hr shift",
            tasks=[
                HandoverTask(
                    task_id="TASK-24H-01",
                    description="DCP કંટ્રોલ રૂમ ૨૪ કલાક સતત મોનિટરિંગ ફરજ (08:00 to 08:00)",
                    assigned_to=officer_name,
                    urgency=UrgencyLevel.HIGH,
                ),
            ],
        )

        with tempfile.TemporaryDirectory() as tmp_dir:
            TaskDispatcher.auto_dispatch_all(
                day1_report, output_dir=Path(tmp_dir), deconflict_duties=True, send_email_reminders=False
            )

        # Verify 24-hr duty was logged and next day is flagged as mandatory rest
        is_resting, rest_rec = TaskStatusRegistry.is_officer_on_mandatory_rest(officer_name, "2026-11-26")
        self.assertTrue(is_resting)
        self.assertEqual(rest_rec["duty_date"], "2026-11-25")
        self.assertEqual(rest_rec["mandatory_rest_date"], "2026-11-26")

        # 2. Day 2 (2026-11-26): New roster mistakenly attempts to assign Ramesh duty
        day2_report = ShiftHandoverReport(
            report_id="SHR-DAY2-NEXTDAY",
            metadata=ShiftMetadata(
                handover_date="2026-11-26",
                shift_name="General Day Shift",
            ),
            summary="Next day roster",
            tasks=[
                HandoverTask(
                    task_id="TASK-DAY2-01",
                    description="સી-શાખા કચેરી સુરક્ષા બંદોબસ્ત ફરજ",
                    assigned_to=officer_name,
                    urgency=UrgencyLevel.ROUTINE,
                ),
            ],
        )

        with tempfile.TemporaryDirectory() as tmp_dir:
            manifest = TaskDispatcher.auto_dispatch_all(
                day2_report, output_dir=Path(tmp_dir), deconflict_duties=True, send_email_reminders=False
            )

            # Ramesh must NOT be assigned active duty today (Mandatory Rest Day)
            # TASK-DAY2-01 must be moved to unassigned tasks
            self.assertEqual(manifest["total_officers_dispatched"], 0)
            self.assertEqual(manifest["unassigned_tasks_count"], 1)
            self.assertEqual(manifest["unassigned_tasks"][0]["task_id"], "TASK-DAY2-01")

            # Manifest records Ramesh in mandatory_rest_officers
            self.assertEqual(len(manifest["mandatory_rest_officers"]), 1)
            self.assertIn("રમેશભાઈ", manifest["mandatory_rest_officers"][0]["officer_name"])

        # 3. Day 3 (2026-11-27): Rest is over, Ramesh can be assigned duty normally
        is_resting_day3, _ = TaskStatusRegistry.is_officer_on_mandatory_rest(officer_name, "2026-11-27")
        self.assertFalse(is_resting_day3)


if __name__ == "__main__":
    unittest.main()
