"""
Gemini AI Extractor for Phase 2.
Leverages the official Google GenAI SDK to perform semantic shift note analysis,
task extraction, ambiguity detection, and source traceability.
Includes automatic fallback to the Phase 1 Rule-Based engine if offline or unconfigured.
"""

import json
import hashlib
from datetime import datetime
import os
import re
from typing import Optional, List, Dict, Any

from src.config import GEMINI_API_KEY, GEMINI_MODEL, AI_TEMPERATURE, has_gemini_key
from src.core.models import (
    AmbiguityFlag,
    HandoverTask,
    ShiftHandoverReport,
    ShiftMetadata,
    TaskStatus,
    UrgencyLevel,
)
from src.core.i18n import get_language
from src.extractors.base import BaseExtractor
from src.extractors.rule_based import RuleBasedExtractor


SYSTEM_INSTRUCTION = """You are a specialized Law Enforcement Shift Handover Administrative Assistant.
Your task is to analyze police shift transition notes and extract structured administrative handover data.

CRITICAL OPERATIONAL & SAFETY RULES:
1. STRICT NON-HALLUCINATION: Do NOT invent, assume, or hallucinate names, badge numbers, dates, deadlines, case numbers, or events.
2. ABSENT FIELDS: If a person/role is not explicitly stated for a task, set assigned_to strictly to "Not specified".
3. ABSENT DEADLINES: If a specific time or deadline is not stated, set deadline strictly to "Not specified".
4. SOURCE TRACEABILITY: Every extracted task MUST include the exact source text excerpt from the notes in "source_excerpt".
5. AMBIGUITY DETECTION:
   - If a task has no assigned officer, add an entry to ambiguities with issue_type "Missing Responsible Role/Person".
   - If a task has no deadline, add an entry to ambiguities with issue_type "Unspecified Deadline".
   - If notes contain vague instructions (e.g. "someone should", "as soon as possible", "if possible", "sometime later"), add an entry with issue_type "Ambiguous Instruction".
6. URGENCY CLASSIFICATION:
   - High: Urgent, immediate, ASAP, officer safety, active statutory/custody deadline.
   - Medium: Needed during next shift, end of shift, prompt follow-up.
   - Routine: Standard administrative logging, equipment checks.
7. HUMAN IN THE LOOP: Never treat this output as finalized fact; this is an administrative draft requiring human sign-off.

You MUST respond strictly with valid JSON conforming to the requested schema. No markdown formatting outside the JSON, no backticks, no prose preamble."""

JSON_SCHEMA: Dict[str, Any] = {
    "type": "object",
    "properties": {
        "metadata": {
            "type": "object",
            "properties": {
                "handover_date": {"type": "string"},
                "shift_name": {"type": "string"},
                "outgoing_officer": {"type": "string"},
                "incoming_officer": {"type": "string"},
                "station_precinct": {"type": "string"},
            },
            "required": ["handover_date", "shift_name", "outgoing_officer"],
        },
        "summary": {"type": "string"},
        "tasks": {
            "type": "array",
            "items": {
                "type": "object",
                "properties": {
                    "task_id": {"type": "string"},
                    "description": {"type": "string"},
                    "assigned_to": {"type": "string"},
                    "deadline": {"type": "string"},
                    "status": {"type": "string", "enum": ["Pending", "In Progress", "Completed", "Unknown"]},
                    "urgency": {"type": "string", "enum": ["High", "Medium", "Routine"]},
                    "source_excerpt": {"type": "string"},
                },
                "required": ["task_id", "description", "assigned_to", "deadline", "status", "urgency", "source_excerpt"],
            },
        },
        "ambiguities": {
            "type": "array",
            "items": {
                "type": "object",
                "properties": {
                    "issue_type": {"type": "string"},
                    "detail": {"type": "string"},
                    "recommendation": {"type": "string"},
                },
                "required": ["issue_type", "detail", "recommendation"],
            },
        },
    },
    "required": ["metadata", "summary", "tasks", "ambiguities"],
}


class GeminiAIExtractor(BaseExtractor):
    """
    AI-powered handover analyzer using the official Google GenAI SDK.
    Features robust error recovery and automatic fallback to rule-based analysis.
    """

    def __init__(self, api_key: Optional[str] = None, model: Optional[str] = None):
        self.api_key = api_key or GEMINI_API_KEY
        self.model = model or GEMINI_MODEL
        self._fallback_extractor = RuleBasedExtractor()

    def analyze(
        self,
        raw_notes: str,
        metadata: Optional[ShiftMetadata] = None,
        language: Optional[str] = None,
    ) -> ShiftHandoverReport:
        """
        Analyzes handover notes via Gemini API.
        Falls back seamlessly to RuleBasedExtractor if the API is offline or unconfigured.
        """
        target_lang = language or get_language()
        if not self.api_key:
            print("\n[!] Notice: GEMINI_API_KEY not found in environment or .env file.")
            print("[*] Engaging Rule-Based Heuristic Extractor fallback (100% offline).")
            return self._fallback_extractor.analyze(raw_notes, metadata, language=target_lang)

        try:
            return self._call_gemini_api(raw_notes, metadata, language=target_lang)
        except Exception as err:
            print(f"\n[!] Warning: Gemini API call failed ({type(err).__name__}: {err})")
            print("[*] Automatically falling back to Rule-Based Extractor to preserve operation.")
            return self._fallback_extractor.analyze(raw_notes, metadata, language=target_lang)

    def _call_gemini_api(
        self,
        raw_notes: str,
        metadata: Optional[ShiftMetadata] = None,
        language: Optional[str] = None,
    ) -> ShiftHandoverReport:
        """Invokes the Gemini client with strict JSON schema and parses response."""
        from google import genai
        from google.genai import types

        client = genai.Client(api_key=self.api_key)
        target_lang = language or get_language()

        lang_instruction = ""
        if target_lang == "gu":
            lang_instruction = "\nLANGUAGE REQUIREMENT: Generate the executive summary, task descriptions, and ambiguity recommendations in Gujarati (ગુજરાતી)."
        elif target_lang == "hi":
            lang_instruction = "\nLANGUAGE REQUIREMENT: Generate the executive summary, task descriptions, and ambiguity recommendations in Hindi (हिन्दी)."

        prompt_text = f"""Please analyze the following police shift handover notes and extract all administrative tasks, deadlines, assigned personnel, and ambiguities according to your instructions:{lang_instruction}

=== RAW SHIFT NOTES BEGIN ===
{raw_notes}
=== RAW SHIFT NOTES END ===
"""

        # Provide implicit metadata context if provided
        if metadata:
            prompt_text += f"\nKnown Metadata: Date={metadata.handover_date}, Shift={metadata.shift_name}, Outgoing={metadata.outgoing_officer}, Incoming={metadata.incoming_officer}, Station={metadata.station_precinct}"

        response = client.models.generate_content(
            model=self.model,
            contents=prompt_text,
            config=types.GenerateContentConfig(
                system_instruction=SYSTEM_INSTRUCTION,
                temperature=AI_TEMPERATURE,
                response_mime_type="application/json",
                response_schema=JSON_SCHEMA,
            ),
        )

        response_text = response.text
        if not response_text:
            raise ValueError("Empty response received from Gemini API.")

        return self.parse_json_response(response_text, raw_notes, metadata)

    def parse_json_response(
        self,
        json_str: str,
        raw_notes: str,
        initial_metadata: Optional[ShiftMetadata] = None
    ) -> ShiftHandoverReport:
        """
        Parses and validates the JSON payload returned by Gemini.
        Public method to allow testing with mocked LLM outputs.
        """
        # Clean any accidental outer markdown backticks if present
        clean_json = re.sub(r"^```(?:json)?\s*", "", json_str.strip())
        clean_json = re.sub(r"\s*```$", "", clean_json)

        data = json.loads(clean_json)

        # 1. Parse Metadata
        meta_dict = data.get("metadata", {})
        parsed_metadata = ShiftMetadata(
            handover_date=meta_dict.get("handover_date") or (initial_metadata.handover_date if initial_metadata else "Not specified"),
            shift_name=meta_dict.get("shift_name") or (initial_metadata.shift_name if initial_metadata else "Not specified"),
            outgoing_officer=meta_dict.get("outgoing_officer") or (initial_metadata.outgoing_officer if initial_metadata else "Not specified"),
            incoming_officer=meta_dict.get("incoming_officer") or (initial_metadata.incoming_officer if initial_metadata else "Not specified"),
            station_precinct=meta_dict.get("station_precinct") or (initial_metadata.station_precinct if initial_metadata else "Not specified"),
        )

        # 2. Parse Tasks
        tasks: List[HandoverTask] = []
        for idx, t in enumerate(data.get("tasks", []), 1):
            status_val = t.get("status", "Pending")
            try:
                task_status = TaskStatus(status_val)
            except ValueError:
                task_status = TaskStatus.PENDING

            urgency_val = t.get("urgency", "Routine")
            try:
                task_urgency = UrgencyLevel(urgency_val)
            except ValueError:
                task_urgency = UrgencyLevel.ROUTINE

            tasks.append(
                HandoverTask(
                    task_id=t.get("task_id", f"TASK-{idx:03d}"),
                    description=t.get("description", "Not specified"),
                    assigned_to=t.get("assigned_to", "Not specified") or "Not specified",
                    deadline=t.get("deadline", "Not specified") or "Not specified",
                    status=task_status,
                    urgency=task_urgency,
                    source_excerpt=t.get("source_excerpt", "").strip(),
                )
            )

        # 3. Parse Ambiguities
        ambiguities: List[AmbiguityFlag] = []
        for a in data.get("ambiguities", []):
            ambiguities.append(
                AmbiguityFlag(
                    issue_type=a.get("issue_type", "Ambiguity Flagged"),
                    detail=a.get("detail", "Incomplete information in shift log."),
                    recommendation=a.get("recommendation", "Incoming supervisor must verify before acceptance."),
                )
            )

        # Generate unique Report ID
        report_hash = hashlib.sha256(raw_notes.encode("utf-8")).hexdigest()[:8].upper()
        date_stamp = datetime.now().strftime("%Y%m%d")
        report_id = f"SHR-AI-{date_stamp}-{report_hash}"

        return ShiftHandoverReport(
            report_id=report_id,
            metadata=parsed_metadata,
            summary=data.get("summary", "AI handover summary generated."),
            tasks=tasks,
            ambiguities=ambiguities,
            human_verification_required=True,
            verified_by="AWAITING HUMAN REVIEW",
            raw_notes_length=len(raw_notes),
        )
