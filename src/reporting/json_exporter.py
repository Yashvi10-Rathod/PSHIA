"""
JSON Exporter for Police Shift Handover Agent.
Exports structured ShiftHandoverReport objects to standard JSON files.
"""

from dataclasses import asdict
import json
from pathlib import Path
from typing import Optional

from src.config import REPORTS_DIR
from src.core.models import ShiftHandoverReport
from src.core.security import log_audit_event


class JsonExporter:
    """Exports structured handover reports to normalized JSON files."""

    @classmethod
    def export(cls, report: ShiftHandoverReport, output_dir: Optional[Path] = None) -> Path:
        """
        Saves report as a formatted JSON document.
        Returns the resolved Path to the saved file.
        """
        dest_dir = output_dir or REPORTS_DIR
        dest_dir.mkdir(parents=True, exist_ok=True)

        filename = f"{report.report_id}.json"
        target_path = dest_dir / filename

        report_dict = asdict(report)

        # Convert Enum types to strings
        for task in report_dict.get("tasks", []):
            if "status" in task and hasattr(task["status"], "value"):
                task["status"] = task["status"].value
            if "urgency" in task and hasattr(task["urgency"], "value"):
                task["urgency"] = task["urgency"].value

        with open(target_path, "w", encoding="utf-8") as f:
            json.dump(report_dict, f, indent=2, ensure_ascii=False)

        log_audit_event("JSON_REPORT_EXPORTED", {"report_id": report.report_id, "file_path": str(target_path)})
        return target_path.resolve()
