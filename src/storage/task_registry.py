"""
Task & Attendance Status Registry for Gujarat Police Shift Operations.
Maintains persistent, accountable operational status across shift lifecycles:
- PENDING     : Duty assigned in roster, awaiting shift start / reporting.
- IN_PROGRESS : Officer reported for duty / attendance confirmed by supervisor, duty actively underway.
- COMPLETED   : Shift concluded, tasks executed and officially signed off by Lead Officer.

Zero False Auto-Completions: Ensures status only advances through verified operational reporting.
"""

from datetime import date, datetime, timedelta
import json
from pathlib import Path
import re
from typing import Any, Dict, List, Optional, Tuple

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
            cls._cache = {"tasks": {}, "officers": {}, "duty_history": {}}
            cls.save()
            return cls._cache

        try:
            with open(STATUS_REGISTRY_FILE, "r", encoding="utf-8") as f:
                data = json.load(f)
                if not isinstance(data, dict):
                    data = {"tasks": {}, "officers": {}, "duty_history": {}}
                if "duty_history" not in data:
                    data["duty_history"] = {}
                cls._cache = data
                return cls._cache
        except Exception:
            cls._cache = {"tasks": {}, "officers": {}, "duty_history": {}}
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

    @staticmethod
    def normalize_date(date_val: Any) -> Optional[date]:
        """
        Robustly parses date strings in formats: YYYY-MM-DD, DD-MM-YYYY, DD/MM/YYYY,
        DD_MM_YYYY, or Gujarati numbers into canonical datetime.date.
        """
        if not date_val:
            return None
        if isinstance(date_val, datetime):
            return date_val.date()
        if isinstance(date_val, date):
            return date_val

        raw = str(date_val).strip()
        if not raw or raw.lower() in ("not specified", "unknown", "none", ""):
            return None

        # Convert Gujarati numerals to ASCII digits
        clean = raw.translate(str.maketrans("૦૧૨૩૪૫૬૭૮૯", "0123456789"))

        # Match YYYY-MM-DD or YYYY/MM/DD or YYYY.MM.DD
        m_ymd = re.search(r"(\d{4})[-/._](\d{1,2})[-/._](\d{1,2})", clean)
        if m_ymd:
            try:
                return date(int(m_ymd.group(1)), int(m_ymd.group(2)), int(m_ymd.group(3)))
            except ValueError:
                pass

        # Match DD-MM-YYYY or DD/MM/YYYY or DD_MM_YYYY
        m_dmy = re.search(r"(\d{1,2})[-/._](\d{1,2})[-/._](\d{4})", clean)
        if m_dmy:
            try:
                return date(int(m_dmy.group(3)), int(m_dmy.group(2)), int(m_dmy.group(1)))
            except ValueError:
                pass

        # Match DD-MM-YY
        m_dmy2 = re.search(r"(\d{1,2})[-/._](\d{1,2})[-/._](\d{2})", clean)
        if m_dmy2:
            try:
                y = 2000 + int(m_dmy2.group(3))
                return date(y, int(m_dmy2.group(2)), int(m_dmy2.group(1)))
            except ValueError:
                pass

        return None

    @classmethod
    def record_duty_shift(
        cls,
        officer_name: str,
        duty_date_str: str,
        shift_name: str = "",
        is_24hr: bool = False,
        task_id: str = "",
        duty_location: str = "",
    ) -> Optional[Dict[str, Any]]:
        """
        Records an officer's duty assignment date and shift duration.
        If is_24hr is True, flags the subsequent calendar day as mandatory rest/holiday.
        """
        clean_name = officer_name.strip()
        if not clean_name or clean_name.lower() == "not specified":
            return None

        canonical_date = cls.normalize_date(duty_date_str)
        if not canonical_date:
            canonical_date = date.today()

        d_str = canonical_date.strftime("%Y-%m-%d")
        rest_date = (canonical_date + timedelta(days=1)).strftime("%Y-%m-%d") if is_24hr else ""

        data = cls.load()
        if "duty_history" not in data:
            data["duty_history"] = {}

        if clean_name not in data["duty_history"]:
            data["duty_history"][clean_name] = []

        entry = {
            "duty_date": d_str,
            "shift_name": shift_name,
            "is_24hr": bool(is_24hr),
            "mandatory_rest_date": rest_date,
            "task_id": task_id,
            "duty_location": duty_location,
            "recorded_at": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        }

        # Avoid exact duplicate entries for same officer on same date & task
        existing = [
            i for i in data["duty_history"][clean_name]
            if i.get("duty_date") == d_str and i.get("task_id") == task_id
        ]
        if not existing:
            data["duty_history"][clean_name].append(entry)
            cls.save()

        if is_24hr:
            log_audit_event("24HR_DUTY_RECORDED", {
                "officer_name": clean_name,
                "duty_date": d_str,
                "mandatory_rest_date": rest_date,
                "task_id": task_id,
            })

        return entry

    @classmethod
    def is_officer_on_mandatory_rest(
        cls,
        officer_name: str,
        target_date_str: str,
    ) -> Tuple[bool, Optional[Dict[str, Any]]]:
        """
        Checks whether an officer is on mandatory rest/holiday on target_date_str
        due to completing a 24-hour duty on the prior calendar day.
        Returns: (True, 24hr_duty_record) or (False, None).
        """
        clean_name = officer_name.strip()
        if not clean_name or clean_name.lower() == "not specified":
            return (False, None)

        target_date = cls.normalize_date(target_date_str)
        if not target_date:
            target_date = date.today()

        target_str = target_date.strftime("%Y-%m-%d")
        data = cls.load()
        history = data.get("duty_history", {}).get(clean_name, [])

        for record in history:
            if not record.get("is_24hr"):
                continue

            rest_date_str = record.get("mandatory_rest_date")
            duty_date_str = record.get("duty_date")

            if rest_date_str == target_str:
                return (True, record)

            # Also check if target_date is exactly 1 calendar day after duty_date
            duty_date = cls.normalize_date(duty_date_str)
            if duty_date and (target_date - duty_date).days == 1:
                return (True, record)

        return (False, None)

    @classmethod
    def get_officers_on_mandatory_rest(cls, target_date_str: str) -> List[Dict[str, Any]]:
        """Returns all officers who have mandatory rest on target_date_str."""
        target_date = cls.normalize_date(target_date_str)
        if not target_date:
            target_date = date.today()

        target_str = target_date.strftime("%Y-%m-%d")
        data = cls.load()
        duty_hist = data.get("duty_history", {})
        resting = []

        for off_name, records in duty_hist.items():
            for rec in records:
                if rec.get("is_24hr") and (
                    rec.get("mandatory_rest_date") == target_str or
                    (cls.normalize_date(rec.get("duty_date")) and
                     (target_date - cls.normalize_date(rec.get("duty_date"))).days == 1)
                ):
                    resting.append({
                        "officer_name": off_name,
                        "rest_date": target_str,
                        "prior_duty_date": rec.get("duty_date"),
                        "prior_duty_location": rec.get("duty_location"),
                        "prior_task_id": rec.get("task_id"),
                    })
                    break
        return resting
