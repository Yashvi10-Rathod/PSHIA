"""
Test suite for Phase 3: Reporting, Storage, Security, and Finalization.
Tests JSON and Excel exports, duplicate detection, history registry, and audit logging.
"""

import json
from pathlib import Path
import tempfile
import unittest

from openpyxl import load_workbook

from src.core.models import (
    AmbiguityFlag,
    HandoverTask,
    ShiftHandoverReport,
    ShiftMetadata,
    TaskStatus,
    UrgencyLevel,
)
from src.core.security import log_audit_event, AUDIT_LOG_FILE, _sanitize_audit_dict
from src.reporting.excel_exporter import ExcelExporter
from src.reporting.json_exporter import JsonExporter
from src.storage.report_history import ReportHistoryManager


class TestPhase3StorageAndReporting(unittest.TestCase):
    """Unit and integration tests for Phase 3 components."""

    def setUp(self):
        self.sample_report = ShiftHandoverReport(
            report_id="SHR-TEST-20261029",
            metadata=ShiftMetadata(
                handover_date="2026-10-29",
                shift_name="Day Watch",
                outgoing_officer="Sgt. Miller",
                incoming_officer="Sgt. Jenkins",
                station_precinct="Sector 4",
            ),
            summary="Test handover summary for Phase 3 verification.",
            tasks=[
                HandoverTask(
                    task_id="TASK-001",
                    description="Submit impound report",
                    assigned_to="Officer Davis",
                    deadline="17:00 hrs",
                    status=TaskStatus.PENDING,
                    urgency=UrgencyLevel.HIGH,
                    source_excerpt="Officer Davis must complete report by 17:00 hrs.",
                )
            ],
            ambiguities=[
                AmbiguityFlag(
                    issue_type="Missing Responsible Role/Person",
                    detail="Evidence bag lacks assigned officer.",
                    recommendation="Assign evidence officer.",
                )
            ],
        )

    def test_json_export_structure_and_roundtrip(self):
        """Verifies that the JSON exporter writes a valid JSON file matching the report."""
        with tempfile.TemporaryDirectory() as tmp_dir:
            tmp_path = Path(tmp_dir)
            exported_file = JsonExporter.export(self.sample_report, output_dir=tmp_path)

            self.assertTrue(exported_file.exists())
            self.assertEqual(exported_file.name, "SHR-TEST-20261029.json")

            with open(exported_file, "r", encoding="utf-8") as f:
                data = json.load(f)

            self.assertEqual(data["report_id"], "SHR-TEST-20261029")
            self.assertEqual(data["metadata"]["outgoing_officer"], "Sgt. Miller")
            self.assertEqual(len(data["tasks"]), 1)
            self.assertEqual(data["tasks"][0]["urgency"], "High")

    def test_excel_export_creates_multi_sheet_workbook(self):
        """Verifies that the Excel exporter produces a valid .xlsx file with proper sheets."""
        with tempfile.TemporaryDirectory() as tmp_dir:
            tmp_path = Path(tmp_dir)
            exported_file = ExcelExporter.export(self.sample_report, output_dir=tmp_path)

            self.assertTrue(exported_file.exists())
            self.assertEqual(exported_file.name, "SHR-TEST-20261029.xlsx")

            wb = load_workbook(exported_file)
            sheet_names = wb.sheetnames

            self.assertIn("Overview & Summary", sheet_names)
            self.assertIn("Action Items & Tasks", sheet_names)
            self.assertIn("Ambiguities & Alerts", sheet_names)

            # Check task sheet row values
            ws_tasks = wb["Action Items & Tasks"]
            self.assertEqual(ws_tasks.cell(row=2, column=1).value, "TASK-001")
            self.assertEqual(ws_tasks.cell(row=2, column=2).value, "High")
            self.assertEqual(ws_tasks.cell(row=2, column=5).value, "Officer Davis")

    def test_duplicate_detection_logic(self):
        """Verifies SHA-256 content hashing detects duplicate shift notes."""
        note_original = "Officer Davis needs to complete impound report by 17:00 hrs."
        note_duplicate_whitespace = "  Officer  Davis needs to complete impound report by 17:00 hrs. \n"

        hash1 = ReportHistoryManager.compute_content_hash(note_original)
        hash2 = ReportHistoryManager.compute_content_hash(note_duplicate_whitespace)
        self.assertEqual(hash1, hash2)

    def test_audit_logging_and_credential_sanitization(self):
        """Verifies audit events are logged and credentials/secrets are scrubbed."""
        test_payload = {
            "user": "Officer Test",
            "api_key": "AIzaSySecretKeyShouldNeverBeLogged",
            "action": "Unit test audit event",
        }
        sanitized = _sanitize_audit_dict(test_payload)
        self.assertEqual(sanitized["api_key"], "[REDACTED_SECRET]")

        # Test writing audit event
        log_audit_event("PHASE3_UNIT_TEST", {"status": "success"})
        self.assertTrue(AUDIT_LOG_FILE.exists())


if __name__ == "__main__":
    unittest.main()
