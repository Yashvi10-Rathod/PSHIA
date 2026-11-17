"""
Data contracts and models for the Police Shift Handover AI Agent.
Enforces typed schemas, strict negative constraints, and human verification flags.
"""

from dataclasses import dataclass, field
from datetime import datetime
from enum import Enum
from typing import List, Optional


class UrgencyLevel(str, Enum):
    HIGH = "High"
    MEDIUM = "Medium"
    ROUTINE = "Routine"


class TaskStatus(str, Enum):
    PENDING = "Pending"
    IN_PROGRESS = "In Progress"
    COMPLETED = "Completed"
    UNKNOWN = "Unknown"


@dataclass
class HandoverTask:
    """Represents an extracted administrative follow-up action or pending task."""
    task_id: str
    description: str
    assigned_to: str = "Not specified"  # Strict rule: never fabricate names or roles
    deadline: str = "Not specified"     # Strict rule: never invent dates or times
    status: TaskStatus = TaskStatus.PENDING
    urgency: UrgencyLevel = UrgencyLevel.ROUTINE
    source_excerpt: str = ""             # For audit chain & traceability


@dataclass
class AmbiguityFlag:
    """Represents missing, ambiguous, or incomplete information requiring attention."""
    issue_type: str                     # e.g., "Missing Owner", "Ambiguous Deadline"
    detail: str
    recommendation: str = "Clarify with outgoing shift supervisor before shift start."


@dataclass
class ShiftMetadata:
    """Administrative context for the shift transition."""
    handover_date: str = "Not specified"
    shift_name: str = "Not specified"
    outgoing_officer: str = "Not specified"
    incoming_officer: str = "Not specified"
    station_precinct: str = "Not specified"


@dataclass
class ShiftHandoverReport:
    """Complete structured shift handover report."""
    report_id: str
    metadata: ShiftMetadata
    summary: str
    tasks: List[HandoverTask] = field(default_factory=list)
    ambiguities: List[AmbiguityFlag] = field(default_factory=list)
    human_verification_required: bool = True
    verified_by: str = "AWAITING HUMAN REVIEW"
    generated_at: str = field(
        default_factory=lambda: datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    )
    raw_notes_length: int = 0

    def get_tasks_for_officer(self, officer_query: str) -> List[HandoverTask]:
        """
        Filters tasks assigned specifically to a given officer name or surname.
        Prevents common rank prefixes ('officer', 'det', 'sgt') from causing false matches.
        """
        query_raw = officer_query.strip().lower()
        if not query_raw:
            return []

        # Common police rank prefixes to exclude from generic name token matching
        RANK_PREFIXES = {
            "officer", "off", "det", "detective", "sgt", "sergeant",
            "insp", "inspector", "wpc", "wlr", "ahc", "asi", "constable", "lt", "lieutenant"
        }

        # Extract distinct non-rank tokens from query (e.g. 'Davis' from 'Officer Davis')
        name_tokens = [
            t.strip(".,#") for t in query_raw.split()
            if t.strip(".,#") not in RANK_PREFIXES and len(t.strip(".,#")) >= 2
        ]

        # If user searched ONLY for a rank (e.g. 'Detective'), fallback to that word
        if not name_tokens:
            name_tokens = [t.strip(".,#") for t in query_raw.split() if len(t.strip(".,#")) >= 2]

        matched = []
        for task in self.tasks:
            assigned = task.assigned_to.strip().lower()
            if assigned == "not specified":
                continue

            # Every specific name token must be present in the assigned field
            if all(token in assigned for token in name_tokens):
                matched.append(task)

        return matched
