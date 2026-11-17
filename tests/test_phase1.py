"""
Automated unit & integration test suite for Phase 1.
Tests core data contracts, parser, validator, heuristic extractor, and ambiguity detection.
"""

import unittest
from pathlib import Path

from src.core.models import (
    HandoverTask,
    ShiftHandoverReport,
    ShiftMetadata,
    TaskStatus,
    UrgencyLevel,
)
from src.core.parser import NoteParser
from src.core.validator import validate_raw_notes, sanitize_input, ValidationError
from src.extractors.rule_based import RuleBasedExtractor
from src.config import SAMPLES_DIR


class TestPhase1Core(unittest.TestCase):
    """Unit tests for Phase 1 components."""

    def setUp(self):
        self.extractor = RuleBasedExtractor()

    def test_models_defaults_and_strict_negatives(self):
        """Verifies that missing fields default strictly to 'Not specified'."""
        task = HandoverTask(task_id="TASK-001", description="Review log")
        self.assertEqual(task.assigned_to, "Not specified")
        self.assertEqual(task.deadline, "Not specified")
        self.assertEqual(task.status, TaskStatus.PENDING)
        self.assertEqual(task.urgency, UrgencyLevel.ROUTINE)

        meta = ShiftMetadata()
        self.assertEqual(meta.handover_date, "Not specified")
        self.assertEqual(meta.outgoing_officer, "Not specified")

    def test_validator_rejects_empty_and_whitespace(self):
        """Verifies rejection of invalid or empty inputs."""
        valid, msg = validate_raw_notes("")
        self.assertFalse(valid)
        self.assertIn("cannot be empty", msg)

        valid, msg = validate_raw_notes("   \n\t  ")
        self.assertFalse(valid)
        self.assertIn("whitespace", msg)

        valid, msg = validate_raw_notes("Brief")
        self.assertFalse(valid)
        self.assertIn("too brief", msg)

        valid, msg = validate_raw_notes("Shift proceeded normally with no major incidents.")
        self.assertTrue(valid)

    def test_parser_extracts_implicit_metadata(self):
        """Verifies parsing of header cues in handover logs."""
        sample_header = (
            "Date: 2026-10-29\n"
            "Shift: Afternoon Watch\n"
            "Outgoing Officer: Sgt. Miller #402\n"
            "Station: Sector 2 Precinct\n"
            "Log notes continue..."
        )
        meta = NoteParser.extract_implicit_metadata(sample_header)
        self.assertEqual(meta.handover_date, "2026-10-29")
        self.assertEqual(meta.shift_name, "Afternoon Watch")
        self.assertEqual(meta.outgoing_officer, "Sgt. Miller #402")
        self.assertEqual(meta.station_precinct, "Sector 2 Precinct")

    def test_rule_based_task_and_role_extraction(self):
        """Verifies that explicit roles and action verbs are correctly paired."""
        notes = (
            "Officer Davis needs to complete and submit the impound inventory report by 17:00 hrs.\n"
            "Station supplies were restocked earlier today."
        )
        report = self.extractor.analyze(notes)
        self.assertEqual(len(report.tasks), 1)
        task = report.tasks[0]
        self.assertEqual(task.assigned_to, "Officer Davis")
        self.assertIn("17:00", task.deadline)
        self.assertEqual(task.status, TaskStatus.PENDING)

    def test_rule_based_high_urgency_detection(self):
        """Verifies high urgency keywords trigger UrgencyLevel.HIGH."""
        notes = (
            "URGENT: Immediate callback required on Case 104. Det. Reynolds must review file ASAP."
        )
        report = self.extractor.analyze(notes)
        self.assertGreaterEqual(len(report.tasks), 1)
        self.assertEqual(report.tasks[0].urgency, UrgencyLevel.HIGH)

    def test_ambiguity_and_missing_owner_detection(self):
        """Verifies that tasks without explicit officers are flagged for ambiguity."""
        notes = (
            "Someone should follow up on the neighborhood watch complaint as soon as possible."
        )
        report = self.extractor.analyze(notes)
        
        # Check task was created
        self.assertEqual(len(report.tasks), 1)
        self.assertEqual(report.tasks[0].assigned_to, "Not specified")
        
        # Check ambiguities were flagged
        issue_types = [a.issue_type for a in report.ambiguities]
        self.assertIn("Missing Responsible Role/Person", issue_types)
        self.assertIn("Ambiguous Instruction", issue_types)

    def test_human_verification_flag_always_active(self):
        """Ensures all generated reports mandate human operational sign-off."""
        report = self.extractor.analyze("Officer Smith must file the arrest report by 15:00 hrs.")
        self.assertTrue(report.human_verification_required)
        self.assertEqual(report.verified_by, "AWAITING HUMAN REVIEW")

    def test_sample_files_ingestion_end_to_end(self):
        """Integration test: validates end-to-end processing of day shift sample."""
        sample_path = SAMPLES_DIR / "shift_day_sample.txt"
        self.assertTrue(sample_path.exists())
        
        content = NoteParser.read_from_file(sample_path)
        meta = NoteParser.extract_implicit_metadata(content)
        report = self.extractor.analyze(content, metadata=meta)

        self.assertEqual(report.metadata.handover_date, "2026-10-29")
        self.assertIn("Day Watch", report.metadata.shift_name)
        self.assertGreaterEqual(len(report.tasks), 3)

        # Confirm non-hallucination: no fake roles or empty task IDs
        for task in report.tasks:
            self.assertTrue(task.task_id.startswith("TASK-"))
            self.assertTrue(len(task.description) > 0)


if __name__ == "__main__":
    unittest.main()
