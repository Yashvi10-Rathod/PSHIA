"""
Task & Attendance Status Registry for Gujarat Police Shift Operations.
Maintains persistent, accountable operational status across shift lifecycles:
- PENDING     : Duty assigned in roster, awaiting shift start / reporting.
- IN_PROGRESS : Officer reported for duty / attendance confirmed by supervisor, duty actively underway.
- COMPLETED   : Shift concluded, tasks executed and officially signed off by Lead Officer.

Zero False Auto-Completions: Ensures status only advances through verified operational reporting.
"""

from datetime import datetime
import json
from pathlib import Path
from typing import Any, Dict, List, Optional

from src.config import DATA_DIR
from src.core.models import ShiftHandoverReport, TaskStatus
from src.core.security import log_audit_event

STATUS_REGISTRY_FILE = DATA_DIR / "task_status_registry.json"


class TaskStatusRegistry:
    """Manages persistent officer duty statuses and supervisor attendance confirmations."""

    _cache: Optional[Dict[str, Any]] = None

    @classmethod
    def load(cls) -> Dict[str, Any]:
        """Loads the registry from disk, initializing if not present."""
        if cls._cache is not None:
            return cls._cache

        if not STATUS_REGISTRY_FILE.exists():
            cls._cache = {"tasks": {}, "officers": {}}
            cls.save()
            return cls._cache

        try:
            with open(STATUS_REGISTRY_FILE, "r", encoding="utf-8") as f:
                data = json.load(f)
                if not isinstance(data, dict):
                    data = {"tasks": {}, "officers": {}}
                cls._cache = data
                return cls._cache
        except Exception:
            cls._cache = {"tasks": {}, "officers": {}}
            return cls._cache

    @classmethod
    def save(cls) -> None:
        """Persists the status registry to disk safely."""
        if cls._cache is None:
            cls._cache = {"tasks": {}, "officers": {}}
        try:
            STATUS_REGISTRY_FILE.parent.mkdir(parents=True, exist_ok=True)
            with open(STATUS_REGISTRY_FILE, "w", encoding="utf-8") as f:
                json.dump(cls._cache, f, indent=2, ensure_ascii=False)
        except Exception as err:
            print(f"[!] Warning: Could not save task status registry: {err}")

    @classmethod
    def get_task_status(cls, task_id: str, default: TaskStatus = TaskStatus.PENDING) -> TaskStatus:
        """Retrieves verified status for a specific task."""
        data = cls.load()
        task_info = data.get("tasks", {}).get(task_id)
        if not task_info:
            return default
        try:
            return TaskStatus(task_info.get("status", default.value))
        except ValueError:
            return default

    @classmethod
    def get_officer_status(cls, officer_name: str) -> Dict[str, Any]:
        """Retrieves attendance and operational status for an officer."""
        data = cls.load()
        return data.get("officers", {}).get(officer_name, {
            "officer_name": officer_name,
            "attended": False,
            "status": "Pending",
        })

    @classmethod
    def update_task_status(
        cls,
        task_id: str,
        new_status: TaskStatus,
        updated_by: str = "Lead Supervisor",
        remarks: str = "",
    ) -> bool:
        """Updates the status of a specific task with timestamp and audit logging."""
        data = cls.load()
        timestamp = datetime.now().strftime("%Y-%m-%d %H:%M:%S")

        if "tasks" not in data:
            data["tasks"] = {}

        data["tasks"][task_id] = {
            "task_id": task_id,
            "status": new_status.value,
            "updated_by": updated_by,
            "updated_at": timestamp,
            "remarks": remarks,
        }
        cls.save()

        log_audit_event("TASK_STATUS_UPDATED", {
            "task_id": task_id,
            "new_status": new_status.value,
            "updated_by": updated_by,
            "remarks": remarks,
        })
        return True

    @classmethod
    def record_attendance(
        cls,
        officer_name: str,
        attended: bool = True,
        updated_by: str = "Lead Supervisor",
        reporting_time: str = "",
    ) -> Dict[str, Any]:
        """
        Records officer roll call / reporting attendance.
        Automatically updates active tasks from PENDING to IN_PROGRESS upon check-in.
        """
        data = cls.load()
        timestamp = datetime.now().strftime("%Y-%m-%d %H:%M:%S")

        if "officers" not in data:
            data["officers"] = {}

        officer_entry = {
            "officer_name": officer_name,
            "attended": attended,
            "status": "On Duty (In Progress)" if attended else "Absent / Pending",
            "reporting_time": reporting_time or timestamp,
            "verified_by": updated_by,
            "updated_at": timestamp,
        }
        data["officers"][officer_name] = officer_entry
        cls.save()

        log_audit_event("OFFICER_ATTENDANCE_RECORDED", officer_entry)
        return officer_entry

    @classmethod
    def apply_to_report(cls, report: ShiftHandoverReport) -> None:
        """
        Overlays verified supervisor statuses onto the report's tasks,
        ensuring human-verified operational status is never overwritten by default rules.
        """
        data = cls.load()
        task_records = data.get("tasks", {})
        officer_records = data.get("officers", {})

        for task in report.tasks:
            # 1. Check direct task override
            if task.task_id in task_records:
                st_val = task_records[task.task_id].get("status")
                try:
                    task.status = TaskStatus(st_val)
                    continue
                except ValueError:
                    pass

            # 2. Check officer attendance status
            if task.assigned_to in officer_records:
                off_info = officer_records[task.assigned_to]
                if off_info.get("attended"):
                    # Only advance PENDING to IN_PROGRESS upon confirmed attendance
                    if task.status == TaskStatus.PENDING:
                        task.status = TaskStatus.IN_PROGRESS
