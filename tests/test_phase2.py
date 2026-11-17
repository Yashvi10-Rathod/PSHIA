"""
Test suite for Phase 2: Gemini AI Integration & Intelligent Extraction.
Tests structured JSON parsing, strict non-hallucination defaults,
source traceability, and automatic fallback resiliency.
"""

import io
import json
import unittest
from contextlib import redirect_stdout
from unittest.mock import MagicMock, patch

from src.core.models import (
    HandoverTask,
    ShiftHandoverReport,
    ShiftMetadata,
    TaskStatus,
    UrgencyLevel,
)
from src.extractors.gemini_ai import GeminiAIExtractor
from src.extractors.rule_based import RuleBasedExtractor


class TestPhase2GeminiAI(unittest.TestCase):
    """Unit tests for Phase 2 AI extractor and JSON validation logic."""

    def setUp(self):
        self.extractor = GeminiAIExtractor(api_key="mock_test_key", model="gemini-2.5-flash")

    def test_json_parsing_and_schema_validation(self):
        """Verifies structured JSON mapping from Gemini API output."""
        mock_ai_json = json.dumps({
            "metadata": {
                "handover_date": "2026-10-29",
                "shift_name": "Evening Watch",
                "outgoing_officer": "Lt. Ramirez",
                "incoming_officer": "Lt. Adams",
                "station_precinct": "North Precinct"
            },
            "summary": "Evening shift experienced residential alarm and stolen vehicle recovery.",
            "tasks": [
                {
                    "task_id": "TASK-001",
                    "description": "Submit supplemental burglary report for Oak Ridge Lane",
                    "assigned_to": "Officer Thompson",
                    "deadline": "23:00 hrs",
                    "status": "Pending",
                    "urgency": "High",
                    "source_excerpt": "A formal supplemental incident report must be drafted and submitted to records by Officer Thompson prior to 23:00 hrs."
                }
            ],
            "ambiguities": [
                {
                    "issue_type": "Missing Responsible Role/Person",
                    "detail": "Taser certifications require audit, but 'someone in training' is unspecified.",
                    "recommendation": "Assign designated training coordinator."
                }
            ]
        })

        raw_notes = "Sample raw notes text..."
        report = self.extractor.parse_json_response(mock_ai_json, raw_notes)

        self.assertIsInstance(report, ShiftHandoverReport)
        self.assertEqual(report.metadata.shift_name, "Evening Watch")
        self.assertEqual(len(report.tasks), 1)

        task = report.tasks[0]
        self.assertEqual(task.task_id, "TASK-001")
        self.assertEqual(task.assigned_to, "Officer Thompson")
        self.assertEqual(task.deadline, "23:00 hrs")
        self.assertEqual(task.urgency, UrgencyLevel.HIGH)
        self.assertEqual(task.status, TaskStatus.PENDING)
        self.assertIn("Officer Thompson prior to 23:00 hrs", task.source_excerpt)

        self.assertEqual(len(report.ambiguities), 1)
        self.assertEqual(report.ambiguities[0].issue_type, "Missing Responsible Role/Person")

    def test_strict_negative_constraints_and_defaults(self):
        """Ensures missing fields in AI JSON default strictly to 'Not specified'."""
        mock_ai_json = json.dumps({
            "metadata": {},
            "summary": "Shift summary",
            "tasks": [
                {
                    "task_id": "TASK-001",
                    "description": "Perimeter check needed",
                    "assigned_to": "",
                    "deadline": None,
                    "status": "Pending",
                    "urgency": "Routine",
                    "source_excerpt": "Check perimeter lights"
                }
            ],
            "ambiguities": []
        })

        report = self.extractor.parse_json_response(mock_ai_json, "Raw notes")
        task = report.tasks[0]
        self.assertEqual(task.assigned_to, "Not specified")
        self.assertEqual(task.deadline, "Not specified")

    def test_fallback_when_api_key_missing(self):
        """Verifies graceful fallback to RuleBasedExtractor when API key is missing."""
        offline_extractor = GeminiAIExtractor(api_key="")
        raw_notes = (
            "Officer Davis needs to complete the impound inventory report by 17:00 hrs."
        )
        with redirect_stdout(io.StringIO()):
            report = offline_extractor.analyze(raw_notes)

        self.assertIsInstance(report, ShiftHandoverReport)
        self.assertEqual(len(report.tasks), 1)
        self.assertEqual(report.tasks[0].assigned_to, "Officer Davis")

    @patch("src.extractors.gemini_ai.GeminiAIExtractor._call_gemini_api")
    def test_fallback_on_api_network_failure(self, mock_call):
        """Verifies that network/connection exceptions trigger safe rule-based fallback."""
        mock_call.side_effect = RuntimeError("Network connection timed out (getaddrinfo failed)")

        raw_notes = (
            "Sgt. Miller designated Officer Chen to conduct follow-up interview before 18:00 hrs."
        )
        with redirect_stdout(io.StringIO()):
            report = self.extractor.analyze(raw_notes)

        self.assertIsInstance(report, ShiftHandoverReport)
        self.assertEqual(len(report.tasks), 1)
        self.assertEqual(report.tasks[0].assigned_to, "Sgt. Miller")


if __name__ == "__main__":
    unittest.main()
