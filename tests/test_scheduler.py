"""
Unit Tests for the ShiftScheduler and Staggered Anti-Block Dispatch Engine.
"""

import unittest
from pathlib import Path
import tempfile
import shutil

from src.core.models import HandoverTask, ShiftHandoverReport, ShiftMetadata, TaskStatus, UrgencyLevel
from src.core.dispatcher import TaskDispatcher
from src.core.scheduler import ShiftScheduler


class TestShiftScheduler(unittest.TestCase):
    """Verifies shift partitioning, anti-spam scheduling, and staggered batch generation."""

    def setUp(self):
        self.test_dir = Path(tempfile.mkdtemp())
        self.metadata = ShiftMetadata(
            handover_date="03-11-2026",
            shift_name="મલ્ટીપલ શિફ્ટ રોસ્ટર",
            station_precinct="અમદાવાદ શહેર પોલીસ મુખ્યાલય — એફ-૧૨ કંપની",
            outgoing_officer="શ્રી આર જે યોગી સાહેબ",
        )
        # Create 3 officers representing the 3 distinct shifts
        self.t_morning = HandoverTask(
            task_id="TASK-MORN-01",
            description="સવારની શિફ્ટ ટ્રાફિક અને પેટ્રોલિંગ વ્યવસ્થા",
            assigned_to="WPC - ૧૨૩ - ગીતાબેન",
            deadline="૦૮:૦૦ થી ૧૪:૦૦ (Morning Shift)",
            urgency=UrgencyLevel.ROUTINE,
            status=TaskStatus.PENDING,
        )
        self.t_noon = HandoverTask(
            task_id="TASK-NOON-01",
            description="સી-શાખા ફાઇલ નિકાલ અને કોર્ટ કેસ સમરી",
            assigned_to="AHC - ૪૫૬ - મહેશભાઈ",
            deadline="૧૦:૩૦ થી ૧૮:૦૦ (General Day)",
            urgency=UrgencyLevel.ROUTINE,
            status=TaskStatus.PENDING,
        )
        self.t_night = HandoverTask(
            task_id="TASK-NGHT-01",
            description="મેટ્રો સ્ટેશન સુરક્ષા બંદોબસ્ત અને નાઇટ પેટ્રોલિંગ",
            assigned_to="ASI - ૭૮૯ - રમેશસિંહ",
            deadline="૨૦:૦૦ થી ૦૮:૦૦ (Night Watch)",
            urgency=UrgencyLevel.HIGH,
            status=TaskStatus.PENDING,
        )
        self.report = ShiftHandoverReport(
            report_id="SHR-TEST-SCHEDULER",
            metadata=self.metadata,
            summary="Scheduler Test Summary",
            tasks=[self.t_morning, self.t_noon, self.t_night],
        )

    def tearDown(self):
        if self.test_dir.exists():
            shutil.rmtree(self.test_dir, ignore_errors=True)

    def test_normalize_shift_category(self):
        """Tests that aliases map to canonical shift keys."""
        self.assertEqual(TaskDispatcher.normalize_shift_category("morning"), "morning")
        self.assertEqual(TaskDispatcher.normalize_shift_category("સવાર"), "morning")
        self.assertEqual(TaskDispatcher.normalize_shift_category("noon"), "noon_day")
        self.assertEqual(TaskDispatcher.normalize_shift_category("day"), "noon_day")
        self.assertEqual(TaskDispatcher.normalize_shift_category("જનરલ"), "noon_day")
        self.assertEqual(TaskDispatcher.normalize_shift_category("night"), "night_bandobast")
        self.assertEqual(TaskDispatcher.normalize_shift_category("bandobast"), "night_bandobast")
        self.assertEqual(TaskDispatcher.normalize_shift_category("બંદોબસ્ત"), "night_bandobast")
        self.assertEqual(TaskDispatcher.normalize_shift_category("all"), "all")
        suggested = ShiftScheduler.get_current_suggested_shift()
        self.assertEqual(TaskDispatcher.normalize_shift_category(None), suggested)
        self.assertEqual(TaskDispatcher.normalize_shift_category("auto"), suggested)

    def test_classify_shift_category(self):
        """Tests automatic classification of task descriptions and deadlines."""
        self.assertEqual(TaskDispatcher.classify_shift_category("સવારની શિફ્ટ ૦૮:૦૦ થી ૧૪:૦૦"), "morning")
        self.assertEqual(TaskDispatcher.classify_shift_category("જનરલ ડે શિફ્ટ ૧૦:૩૦ થી ૧૮:૦૦"), "noon_day")
        self.assertEqual(TaskDispatcher.classify_shift_category("રાત્રિ શિફ્ટ ૨૦:૦૦ થી સવાર"), "night_bandobast")
        self.assertEqual(TaskDispatcher.classify_shift_category("બંદોબસ્ત સુરક્ષા વ્યવસ્થા"), "night_bandobast")

    def test_get_current_suggested_shift(self):
        """Verifies suggested shift is a valid window code."""
        suggested = ShiftScheduler.get_current_suggested_shift()
        self.assertIn(suggested, ["morning", "noon_day", "night_bandobast"])

    def test_render_schedule_table(self):
        """Tests that schedule timetable renders with headers and window descriptions."""
        table_en = ShiftScheduler.render_schedule_table(lang="en")
        self.assertIn("Morning Shift", table_en)
        self.assertIn("Noon / General Day Shift", table_en)
        self.assertIn("Night Watch & Bandobast", table_en)

        table_gu = ShiftScheduler.render_schedule_table(lang="gu")
        self.assertIn("સવારની શિફ્ટ", table_gu)
        self.assertIn("જનરલ ડે", table_gu)

    def test_staggered_dispatch_morning_only(self):
        """Tests that morning filter only dispatches the morning officer."""
        manifest = TaskDispatcher.auto_dispatch_all(
            report=self.report,
            output_dir=self.test_dir,
            send_email_reminders=False,
            shift_filter="morning",
        )
        self.assertEqual(manifest["total_officers_dispatched"], 1)
        dispatched_names = [o["officer_name"] for o in manifest["dispatched_roster"]]
        self.assertIn("WPC - ૧૨૩ - ગીતાબેન", dispatched_names)
        self.assertNotIn("AHC - ૪૫૬ - મહેશભાઈ", dispatched_names)
        self.assertNotIn("ASI - ૭૮૯ - રમેશસિંહ", dispatched_names)

    def test_staggered_dispatch_noon_only(self):
        """Tests that noon_day filter only dispatches the noon/day officer."""
        manifest = TaskDispatcher.auto_dispatch_all(
            report=self.report,
            output_dir=self.test_dir,
            send_email_reminders=False,
            shift_filter="noon_day",
        )
        self.assertEqual(manifest["total_officers_dispatched"], 1)
        dispatched_names = [o["officer_name"] for o in manifest["dispatched_roster"]]
        self.assertIn("AHC - ૪૫૬ - મહેશભાઈ", dispatched_names)
        self.assertNotIn("WPC - ૧૨૩ - ગીતાબેન", dispatched_names)

    def test_staggered_dispatch_night_only(self):
        """Tests that night_bandobast filter only dispatches the night officer."""
        manifest = TaskDispatcher.auto_dispatch_all(
            report=self.report,
            output_dir=self.test_dir,
            send_email_reminders=False,
            shift_filter="night_bandobast",
        )
        self.assertEqual(manifest["total_officers_dispatched"], 1)
        dispatched_names = [o["officer_name"] for o in manifest["dispatched_roster"]]
        self.assertIn("ASI - ૭૮૯ - રમેશસિંહ", dispatched_names)
        self.assertNotIn("WPC - ૧૨૩ - ગીતાબેન", dispatched_names)

    def test_staggered_dispatch_all(self):
        """Tests that 'all' filter dispatches all 3 officers."""
        manifest = TaskDispatcher.auto_dispatch_all(
            report=self.report,
            output_dir=self.test_dir,
            send_email_reminders=False,
            shift_filter="all",
        )
        self.assertEqual(manifest["total_officers_dispatched"], 3)


if __name__ == "__main__":
    unittest.main()
