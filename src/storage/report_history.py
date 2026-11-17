"""
Report History & Duplicate Detection Registry.
Persists metadata of generated handover reports and detects duplicate submissions
using cryptographic SHA-256 content hashing.
"""

from datetime import datetime
import hashlib
import json
from pathlib import Path
from typing import Any, Dict, List, Optional

from src.config import REPORTS_DIR
from src.core.models import ShiftHandoverReport, TaskStatus, UrgencyLevel
from src.core.security import log_audit_event


HISTORY_INDEX_FILE = REPORTS_DIR / "history_index.json"


class ReportHistoryManager:
    """Manages the persistent history index and performs duplicate detection."""

    @staticmethod
    def compute_content_hash(raw_notes: str) -> str:
        """Computes deterministic SHA-256 hash of normalized handover text."""
        # Normalize whitespace and lowercase to detect duplicate contents
        normalized = " ".join(raw_notes.strip().lower().split())
        return hashlib.sha256(normalized.encode("utf-8")).hexdigest()

    @classmethod
    def load_index(cls) -> List[Dict[str, Any]]:
        """Loads existing report records from the history index file."""
        if not HISTORY_INDEX_FILE.exists():
            return []
        try:
            with open(HISTORY_INDEX_FILE, "r", encoding="utf-8") as f:
                data = json.load(f)
                return data if isinstance(data, list) else []
        except Exception as err:
            print(f"[!] Warning: Could not read report history index: {err}")
            return []

    @classmethod
    def save_index(cls, records: List[Dict[str, Any]]) -> None:
        """Saves report records to the history index file."""
        REPORTS_DIR.mkdir(parents=True, exist_ok=True)
        try:
            with open(HISTORY_INDEX_FILE, "w", encoding="utf-8") as f:
                json.dump(records, f, indent=2)
        except Exception as err:
            print(f"[!] Warning: Could not write report history index: {err}")

    @classmethod
    def check_duplicate(cls, raw_notes: str) -> Optional[Dict[str, Any]]:
        """
        Checks if notes matching this content hash were previously processed.
        Returns the existing report record if found, else None.
        """
        content_hash = cls.compute_content_hash(raw_notes)
        records = cls.load_index()
        for rec in records:
            if rec.get("content_hash") == content_hash:
                log_audit_event(
                    "DUPLICATE_NOTE_SUBMISSION_DETECTED",
                    {"matched_report_id": rec.get("report_id"), "content_hash": content_hash},
                )
                return rec
        return None

    @classmethod
    def record_report(
        cls,
        report: ShiftHandoverReport,
        raw_notes: str,
        json_path: str = "",
        excel_path: str = "",
    ) -> None:
        """Appends a new handover report entry to the persistent history index."""
        content_hash = cls.compute_content_hash(raw_notes)
        records = cls.load_index()

        pending_tasks = len([t for t in report.tasks if t.status == TaskStatus.PENDING])
        high_urgency = len([t for t in report.tasks if t.urgency == UrgencyLevel.HIGH])

        entry = {
            "report_id": report.report_id,
            "created_at": report.generated_at,
            "content_hash": content_hash,
            "handover_date": report.metadata.handover_date,
            "shift_name": report.metadata.shift_name,
            "outgoing_officer": report.metadata.outgoing_officer,
            "incoming_officer": report.metadata.incoming_officer,
            "station_precinct": report.metadata.station_precinct,
            "total_tasks": len(report.tasks),
            "pending_tasks": pending_tasks,
            "high_urgency_tasks": high_urgency,
            "ambiguities_count": len(report.ambiguities),
            "verification_status": report.verified_by,
            "json_path": json_path,
            "excel_path": excel_path,
        }

        # Keep latest records at top
        records.insert(0, entry)
        cls.save_index(records)

        log_audit_event(
            "HANDOVER_REPORT_RECORDED",
            {
                "report_id": report.report_id,
                "total_tasks": len(report.tasks),
                "high_urgency": high_urgency,
                "json_path": json_path,
                "excel_path": excel_path,
            },
        )

    @classmethod
    def get_history(cls, limit: int = 15) -> List[Dict[str, Any]]:
        """Returns the most recent handover reports from the index."""
        records = cls.load_index()
        return records[:limit]
