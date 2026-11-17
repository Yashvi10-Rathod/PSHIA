"""
Rule-Based Heuristic Extractor for Phase 1.
Extracts tasks, explicit roles, deadlines, and flags ambiguities without external AI.
Strictly adheres to non-hallucination rules: absent fields become 'Not specified'.
"""

import hashlib
from datetime import datetime
import re
from typing import List, Optional, Tuple

from src.core.models import (
    AmbiguityFlag,
    HandoverTask,
    ShiftHandoverReport,
    ShiftMetadata,
    TaskStatus,
    UrgencyLevel,
)
from src.core.i18n import build_localized_summary, get_language
from src.extractors.base import BaseExtractor


class RuleBasedExtractor(BaseExtractor):
    """
    Deterministic rule-based extractor using regular expressions, keyword lexicon,
    and syntactic cues to identify follow-ups and detect missing information.
    """

    # Keyword indicators for follow-up actions and administrative duties (English & Gujarati)
    ACTION_KEYWORDS = [
        r"\bfollow[\s-]?up\b",
        r"\bpending\b",
        r"\bcall[\s-]?back\b",
        r"\bcontact\b",
        r"\bsubmit\b",
        r"\blog\b",
        r"\bimpound\b",
        r"\binterview\b",
        r"\breview\b",
        r"\bverify\b",
        r"\bcomplete\b",
        r"\btransport\b",
        r"\bwarrant\b",
        r"\bevidence\b",
        r"\bcustody\b",
        r"\bcheck\b",
        r"\bdeliver\b",
        r"\bfile\b",
        r"\bnotify\b",
        r"\bneed(?:s|ed)?\s+to\b",
        r"\bmust\s+be\b",
        r"\brequires?\b",
        # Gujarati Police Duty & Action Keywords
        r"બંદોબસ્ત",
        r"ગાર્ડ",
        r"ડ્યુટી",
        r"ફરજ",
        r"શાખા",
        r"કંટ્રોલ",
        r"ઓર્ડલી",
        r"ક્રાઇમ",
        r"સાઇબર",
        r"CCTV",
        r"ગ્રોસરી",
        r"વેલ્ફેર",
        r"એસ્કોર્ટ",
        r"સેશન્સકોર્ટ",
        r"કલેક્ટર",
        r"GPO",
        r"RBI",
        r"SOG",
        r"બેન્ક",
        r"ચૂંટણી",
        r"વેરિફિકેશન",
        r"મેજર",
        r"રાયટર",
        r"લિવ",
        r"રજા",
        r"ગેર\s*હાજર",
        r"ગેરહાજર",
        r"ડોક્યુમેંટ",
    ]

    # Explicit officer rank / role matchers (English & Gujarat Police Ranks)
    ROLE_PATTERNS = [
        r"\b(?:Officer|Off\.|Det\.|Detective|Sgt\.|Sergeant|Lt\.|Lieutenant|Cpl\.|Corporal|Evidence Tech|Dispatcher)\s+[A-Z][a-z]+(?:\s+[A-Z][a-z]+)?\b",
        r"\b(?:Desk Sergeant|Evidence Custodian|Day Shift Supervisor|Night Shift Supervisor|Watch Commander|Booking Officer|Records Clerk)\b",
        # Gujarat Police Ranks (WPC, ASI, AHC, WLR, ALR, PSI, PI, श्री) followed by optional badge & Name
        r"\b(?:WPC|ASI|AHC|WLR|ALR|PC|HC|PSI|PI)\s*(?:[-–—]\s*)?(?:[૦-૯0-9]+)?\s*(?:[-–—]\s*)?[\u0A80-\u0AFF]+(?:\s+[\u0A80-\u0AFF]+)*",
        r"શ્રી\s+[\u0A80-\u0AFF\s]+",
    ]

    # Stated urgency keywords
    HIGH_URGENCY_KEYWORDS = [
        r"\burgent\b",
        r"\bimmediate(?:ly)?\b",
        r"\basap\b",
        r"\bcritical\b",
        r"\bpriority\b",
        r"\bhigh\s+priority\b",
        r"\bstat\b",
        r"\bemergency\b",
        r"ગેર\s*હાજર\s*વર્ધી",
        r"રજા\s*થી\s*ગેરહાજર",
    ]

    MEDIUM_URGENCY_KEYWORDS = [
        r"\btoday\b",
        r"\bend\s+of\s+shift\b",
        r"\bbefore\s+leaving\b",
        r"\bneeded\b",
        r"\bpromptly\b",
        r"નાઈટ\s*હાજર",
        r"બપોર\s*શિફ્ટ",
    ]

    # Explicit deadline / time patterns (English & Gujarati)
    DEADLINE_PATTERNS = [
        r"\b(?:by|before|prior to|at|until)\s+([01]?[0-9]|2[0-3]):([0-5][0-9])\s*(?:am|pm|hrs|hours)?\b",
        r"\b([01]?[0-9]|2[0-3]):([0-5][0-9])\s*(?:am|pm|hrs|hours)\b",
        r"\b(?:by|before)\s+(?:end of shift|noon|midnight|close of business|cob)\b",
        r"\b(?:by|before)\s+(?:tomorrow|tonight|[0-9]{1,2}/[0-9]{1,2}(?:/[0-9]{2,4})?)\b",
        # Gujarati Time Patterns
        r"[૦-૯0-9]{1,2}(?::[૦-૯0-9]{2})?\s*(?:થી|to)\s*[૦-૯0-9]{1,2}(?::[૦-૯0-9]{2})?",
        r"[૦-૯0-9]{1,2}\s*થી\s*[૦-૯0-9]{1,2}\s*/\s*નાઈટ",
        r"૧૪:૦૦થી\s*૨૧:૦૦",
        r"નાઈટ\s*હાજર",
    ]

    # Vague language patterns signaling ambiguity
    VAGUE_PATTERNS = [
        (r"\bsomeone\s+should\b", "Unclear ownership: instruction uses 'someone should' without designating an officer."),
        (r"\bas\s+soon\s+as\s+possible\b", "Vague timeframe: 'as soon as possible' lacks an operational deadline."),
        (r"\bif\s+possible\b", "Conditional directive: 'if possible' lacks definitive operational urgency."),
        (r"\bsometime\s+(?:later|today)\b", "Indefinite schedule: 'sometime' lacks a specific target time."),
    ]

    def analyze(
        self,
        raw_notes: str,
        metadata: Optional[ShiftMetadata] = None,
        language: Optional[str] = None,
    ) -> ShiftHandoverReport:
        """Runs the rule-based extraction pipeline over raw handover notes."""
        target_lang = language or get_language()
        if metadata is None:
            metadata = ShiftMetadata()

        # Split notes into distinct log sentences or bullet points
        lines_and_sentences = self._segment_notes(raw_notes)

        tasks: List[HandoverTask] = []
        ambiguities: List[AmbiguityFlag] = []
        task_counter = 1

        for segment in lines_and_sentences:
            if not segment.strip():
                continue

            # Check if segment contains action / follow-up cues
            if self._is_action_item(segment):
                task = self._extract_task(segment, task_counter)
                tasks.append(task)
                task_counter += 1

                # Check for missing owners or deadlines on detected tasks
                if task.assigned_to == "Not specified":
                    ambiguities.append(
                        AmbiguityFlag(
                            issue_type="Missing Responsible Role/Person",
                            detail=f"Task [{task.task_id}] '{task.description}' requires follow-up, but no officer or role was explicitly assigned.",
                            recommendation="Incoming supervisor should explicitly assign an officer.",
                        )
                    )

                if task.deadline == "Not specified":
                    ambiguities.append(
                        AmbiguityFlag(
                            issue_type="Unspecified Deadline",
                            detail=f"Task [{task.task_id}] '{task.description}' has no explicit time limit stated in notes.",
                            recommendation="Confirm target completion time with outgoing shift.",
                        )
                    )

            # Check for ambiguous phrasing regardless of task detection
            for pattern, explanation in self.VAGUE_PATTERNS:
                if re.search(pattern, segment, re.IGNORECASE):
                    ambiguities.append(
                        AmbiguityFlag(
                            issue_type="Ambiguous Instruction",
                            detail=f"Excerpt: \"{segment.strip()}\" -- {explanation}",
                            recommendation="Verify exact requirements with the reporting officer.",
                        )
                    )

        # Generate non-fabricated shift summary
        summary = self._generate_summary(raw_notes, lines_and_sentences, tasks, ambiguities, language=target_lang)

        # Generate reproducible unique Report ID
        report_hash = hashlib.sha256(raw_notes.encode("utf-8")).hexdigest()[:8].upper()
        date_stamp = datetime.now().strftime("%Y%m%d")
        report_id = f"SHR-{date_stamp}-{report_hash}"

        return ShiftHandoverReport(
            report_id=report_id,
            metadata=metadata,
            summary=summary,
            tasks=tasks,
            ambiguities=ambiguities,
            human_verification_required=True,
            verified_by="AWAITING HUMAN REVIEW",
            raw_notes_length=len(raw_notes),
        )

    HEADER_PREFIXES = (
        "date:",
        "shift:",
        "watch:",
        "station:",
        "precinct:",
        "outgoing:",
        "incoming:",
        "handover date:",
        "handover log",
        "operational updates:",
        "shift notes:",
        "અ.નં",
        "હોદ્દો",
        "ક્રમ",
        "sr. no",
        "task id",
        "અમદાવાદ શહેર પોલીસ",
        "પોલીસ કર્મચારીઓનું દૈનિક",
    )

    def _segment_notes(self, raw_notes: str) -> List[str]:
        """Splits raw text into lines and bullet points, filtering out metadata headers."""
        segments = []
        for line in raw_notes.splitlines():
            line_str = line.strip()
            # Remove bullet prefixes like '-', '*', '•', '1.', '(1)'
            cleaned_line = re.sub(r"^(?:[\s*\-•]+|[0-9]+[.)]\s*|\([0-9]+\)\s*)", "", line_str).strip()
            if not cleaned_line:
                continue

            # Skip metadata headers from being treated as operational action segments
            lower_clean = cleaned_line.lower()
            if any(lower_clean.startswith(prefix) or lower_clean == prefix.rstrip(":") for prefix in self.HEADER_PREFIXES):
                continue

            segments.append(cleaned_line)
        return segments

    def _is_action_item(self, text: str) -> bool:
        """Determines if a segment contains follow-up or administrative action verbs."""
        for pattern in self.ACTION_KEYWORDS:
            if re.search(pattern, text, re.IGNORECASE):
                return True
        return False

    def _extract_task(self, text: str, index: int) -> HandoverTask:
        """Extracts task attributes while enforcing strict non-fabrication rules."""
        # Clean task description
        desc = text.strip()

        # Extract explicit role or personnel
        assigned_to = "Not specified"
        for role_pat in self.ROLE_PATTERNS:
            match = re.search(role_pat, text)
            if match:
                assigned_to = match.group(0).strip()
                break

        # Extract explicit deadline or time
        deadline = "Not specified"
        for d_pat in self.DEADLINE_PATTERNS:
            match = re.search(d_pat, text, re.IGNORECASE)
            if match:
                deadline = match.group(0).strip()
                break

        # Determine stated urgency
        urgency = UrgencyLevel.ROUTINE
        for u_pat in self.HIGH_URGENCY_KEYWORDS:
            if re.search(u_pat, text, re.IGNORECASE):
                urgency = UrgencyLevel.HIGH
                break

        if urgency == UrgencyLevel.ROUTINE:
            for u_pat in self.MEDIUM_URGENCY_KEYWORDS:
                if re.search(u_pat, text, re.IGNORECASE):
                    urgency = UrgencyLevel.MEDIUM
                    break

        # Determine status strictly without premature auto-completion:
        # All newly scheduled shift duty assignments MUST start as PENDING to prevent
        # misleading the Lead Officer into believing an operational duty is already finished.
        status = TaskStatus.PENDING
        if re.search(r"\b(?:in[\s-]progress|ongoing|underway)\b", text, re.IGNORECASE):
            status = TaskStatus.IN_PROGRESS
        elif re.search(r"\b(?:resolved\s+and\s+closed|incident\s+cleared|case\s+closed)\b", text, re.IGNORECASE):
            status = TaskStatus.COMPLETED

        return HandoverTask(
            task_id=f"TASK-{index:03d}",
            description=desc,
            assigned_to=assigned_to,
            deadline=deadline,
            status=status,
            urgency=urgency,
            source_excerpt=text.strip(),
        )

    def _generate_summary(
        self,
        raw_notes: str,
        segments: List[str],
        tasks: List[HandoverTask],
        ambiguities: List[AmbiguityFlag],
        language: Optional[str] = None,
    ) -> str:
        """Generates a truthful, rule-based summary localized to the specified language."""
        total_items = len(segments)
        pending_count = len([t for t in tasks if t.status == TaskStatus.PENDING])
        high_urgency_count = len([t for t in tasks if t.urgency == UrgencyLevel.HIGH])
        
        return build_localized_summary(
            total_segments=total_items,
            total_tasks=len(tasks),
            pending_tasks=pending_count,
            high_urgency=high_urgency_count,
            ambiguities_count=len(ambiguities),
            lang=language,
        )
