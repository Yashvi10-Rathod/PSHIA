"""
Automated Officer Task Dispatcher & Delegation Engine.
Allows the Lead Inspector / Supervisor to automatically slice a master handover report
and dispatch individualized, private task briefings to every respective officer.
"""

from datetime import datetime
import json
from pathlib import Path
import re
from typing import Any, Dict, List, Optional, Tuple

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from src.config import DATA_DIR
from src.core.models import AmbiguityFlag, HandoverTask, ShiftHandoverReport, ShiftMetadata, TaskStatus, UrgencyLevel
from src.core.security import log_audit_event
from src.storage.task_registry import TaskStatusRegistry


DISPATCH_DIR = DATA_DIR / "officer_briefings"
MANIFEST_FILE = DISPATCH_DIR / "dispatch_manifest.json"


class TaskDispatcher:
    """Automates extraction, slicing, and generation of individualized officer duty briefings."""

    @classmethod
    def get_assigned_officers(cls, report: ShiftHandoverReport) -> List[str]:
        """Extracts unique list of all explicitly assigned officers from a report."""
        officers = set()
        for task in report.tasks:
            assigned = task.assigned_to.strip()
            if assigned and assigned.lower() != "not specified":
                officers.add(assigned)
        return sorted(list(officers))

    @classmethod
    def is_24_hour_duty(cls, text_content: str) -> bool:
        """
        Detects if a duty assignment corresponds to a 24-hour continuous watch/shift.
        Recognizes Gujarati & English keywords and 24-hour timing spans (e.g. 08:00 to 08:00).
        """
        text = str(text_content).lower()
        patterns = [
            r"૨૪\s*કલાક",
            r"24\s*કલાક",
            r"24\s*(?:hrs?|hours?|hr)\b",
            r"૨૪\s*(?:કલાકે|કલાકની|કલાકનો)",
            r"24-?hour",
            r"24-?hr",
            r"૨૪\s*કલાક\s*ફરજ",
            r"08:00\s*(?:થી|to|-)\s*08:00",
            r"૦૮:૦૦\s*(?:થી|to|-)\s*૦૮:૦૦",
            r"09:00\s*(?:થી|to|-)\s*09:00",
            r"૦૯:૦૦\s*(?:થી|to|-)\s*૦૯:૦૦",
            r"20:00\s*(?:થી|to|-)\s*20:00",
            r"૨૦:૦૦\s*(?:થી|to|-)\s*૨૦:૦૦",
        ]
        return any(re.search(pat, text) for pat in patterns)

    @classmethod
    def calculate_task_priority(cls, task: HandoverTask) -> Tuple[int, int]:
        """
        Calculates priority score for a task to resolve same-day concurrent duty conflicts.
        Returns: (urgency_score, operational_importance_score)
        Higher score takes priority:
        1. Urgency: HIGH (3) > MEDIUM (2) > ROUTINE (1)
        2. Operational Importance:
           - VIP Bandobast / Emergency / Crime / 112 / Critical Security (3)
           - Sector Patrol / Checkpoint / Branch Duty (2)
           - General Desk / Routine / Grocery / Leave (1)
        """
        urgency_scores = {
            UrgencyLevel.HIGH: 3,
            UrgencyLevel.MEDIUM: 2,
            UrgencyLevel.ROUTINE: 1,
        }
        urg_score = urgency_scores.get(task.urgency, 1)

        desc = task.description.lower()
        if any(k in desc for k in ["vip", "બંદોબસ્ત", "bandobast", "emergency", "૧૧૨", "112", "crime", "ક્રાઇમ", "તાકીદ", "urgent", "critical"]):
            imp_score = 3
        elif any(k in desc for k in ["પેટ્રોલિંગ", "patrol", "ચોકી", "શાખા", "સુરક્ષા", "security", "guard", "ગાર્ડ", "ટ્રાફિક", "traffic"]):
            imp_score = 2
        else:
            imp_score = 1

        return (urg_score, imp_score)

    @classmethod
    def deconflict_report_duties(
        cls,
        report: ShiftHandoverReport,
        apply_rest_rule: bool = True,
        apply_priority_rule: bool = True,
    ) -> Dict[str, Any]:
        """
        Core Operational De-confliction Engine:
        Rule 1: Post-24-Hour Duty Mandatory Next-Day Rest/Holiday:
                - Detects 24-hr duties and registers them in task registry.
                - If an officer worked a 24-hr duty on the prior calendar day, they are on mandatory
                  holiday/rest today. Their active duty is suppressed and returned to Unassigned Pool.
        Rule 2: Same-Day Multiple Duty Prioritization:
                - If an officer has > 1 task assigned on the same day, retains ONLY the single
                  highest priority task. Secondary conflicting tasks are de-conflicted and returned to Unassigned Pool.
        """
        handover_date = report.metadata.handover_date
        canonical_date = TaskStatusRegistry.normalize_date(handover_date)
        date_str = canonical_date.strftime("%Y-%m-%d") if canonical_date else handover_date

        rest_conflicts = []
        priority_conflicts = []
        identified_24hr_duties = []

        # Step 1: Detect and register any 24-hour duties in this report
        for task in report.tasks:
            assigned = task.assigned_to.strip()
            if not assigned or assigned.lower() == "not specified":
                continue

            full_desc = f"{task.description} {task.deadline}"
            if cls.is_24_hour_duty(full_desc):
                clean_name = cls.clean_officer_name(assigned)
                TaskStatusRegistry.record_duty_shift(
                    officer_name=clean_name,
                    duty_date_str=date_str,
                    shift_name="૨૪ કલાક ફરજ (24-Hour Duty)",
                    is_24hr=True,
                    task_id=task.task_id,
                    duty_location=task.description[:50],
                )
                identified_24hr_duties.append({
                    "officer_name": clean_name,
                    "task_id": task.task_id,
                    "date": date_str,
                })

        # Step 2: Enforce Rule 1 - Post-24hr Mandatory Rest Rule
        if apply_rest_rule:
            for task in report.tasks:
                assigned = task.assigned_to.strip()
                if not assigned or assigned.lower() == "not specified":
                    continue

                clean_name = cls.clean_officer_name(assigned)
                is_on_rest, rest_record = TaskStatusRegistry.is_officer_on_mandatory_rest(clean_name, date_str)
                if is_on_rest:
                    prior_date = rest_record.get("duty_date", "previous day")
                    # Suppress active assignment for resting officer
                    task.assigned_to = "Not specified"
                    orig_desc = task.description
                    task.description = f"[REST-DAY CONFLICT: 24HR POST-DUTY] {clean_name} completed 24-hr duty on {prior_date}. On mandatory rest/holiday on {date_str}. Task reallocated to Unassigned Pool. Original Duty: {orig_desc}"

                    rest_conflicts.append({
                        "officer_name": clean_name,
                        "task_id": task.task_id,
                        "prior_duty_date": prior_date,
                        "rest_date": date_str,
                        "original_duty": orig_desc,
                    })

                    report.ambiguities.append(
                        AmbiguityFlag(
                            issue_type="Mandatory Rest Day Conflict",
                            detail=f"Officer {clean_name} is on mandatory rest/holiday on {date_str} following a 24-hour shift on {prior_date}. Task [{task.task_id}] moved to unassigned pool.",
                            recommendation="Assign an alternate available officer from the active roster.",
                        )
                    )

        # Step 3: Enforce Rule 2 - Same-Day Concurrent Duty Prioritization
        if apply_priority_rule:
            # Group tasks by assigned officer
            officer_tasks_map: Dict[str, List[HandoverTask]] = {}
            for task in report.tasks:
                assigned = task.assigned_to.strip()
                if not assigned or assigned.lower() == "not specified":
                    continue
                clean_name = cls.clean_officer_name(assigned)
                if clean_name not in officer_tasks_map:
                    officer_tasks_map[clean_name] = []
                officer_tasks_map[clean_name].append(task)

            for clean_name, t_list in officer_tasks_map.items():
                if len(t_list) > 1:
                    # Sort tasks by priority descending (highest priority first)
                    sorted_tasks = sorted(t_list, key=cls.calculate_task_priority, reverse=True)
                    retained_task = sorted_tasks[0]
                    deconflicted = sorted_tasks[1:]

                    for sec_task in deconflicted:
                        orig_desc = sec_task.description
                        sec_task.assigned_to = "Not specified"
                        sec_task.description = f"[DE-CONFLICTED] {clean_name} allocated to higher-priority duty [{retained_task.task_id}] ({retained_task.urgency.value}). Reallocated to Unassigned Pool. Original Duty: {orig_desc}"

                        priority_conflicts.append({
                            "officer_name": clean_name,
                            "retained_task_id": retained_task.task_id,
                            "retained_urgency": retained_task.urgency.value,
                            "deconflicted_task_id": sec_task.task_id,
                            "original_duty": orig_desc,
                        })

                        report.ambiguities.append(
                            AmbiguityFlag(
                                issue_type="Concurrent Duty De-confliction",
                                detail=f"Officer {clean_name} had duplicate duties on {date_str}. Priority duty [{retained_task.task_id}] ({retained_task.urgency.value}) retained. Secondary duty [{sec_task.task_id}] moved to unassigned pool.",
                                recommendation="Supervisor must allocate the de-conflicted duty to another officer.",
                            )
                        )

        summary = {
            "handover_date": date_str,
            "identified_24hr_duties": identified_24hr_duties,
            "rest_conflicts": rest_conflicts,
            "priority_conflicts": priority_conflicts,
        }

        if rest_conflicts or priority_conflicts or identified_24hr_duties:
            log_audit_event("ROSTER_DUTY_DECONFLICTED", {
                "report_id": report.report_id,
                "date": date_str,
                "rest_conflicts_count": len(rest_conflicts),
                "priority_conflicts_count": len(priority_conflicts),
                "identified_24hr_count": len(identified_24hr_duties),
            })

        return summary

    @classmethod
    def auto_dispatch_all(
        cls,
        report: ShiftHandoverReport,
        output_dir: Optional[Path] = None,
        send_email_reminders: bool = True,
        lang: Optional[str] = None,
        shift_filter: Optional[str] = None,
        generate_excel_slips: bool = True,
        deconflict_duties: bool = True,
    ) -> Dict[str, Any]:
        """
        AUTOMATION CORE:
        1. De-conflicts officer tasks:
           - Post-24hr mandatory rest enforcement (Day D 24-hr duty -> Day D+1 holiday/off).
           - Same-day concurrent duty prioritization (highest urgency/importance retained).
        2. Slices master report tasks by assigned officer.
        3. Supports Shift-Wise Staggered Partitioning (Morning / Noon / Night).
        4. Automatically generates individualized Excel and JSON duty files for each officer.
        5. Identifies unassigned tasks requiring supervisor assignment.
        6. Automatically dispatches email reminders to each respective officer.
        7. Writes a central dispatch manifest for the Lead Inspector.
        """
        dest_dir = output_dir or DISPATCH_DIR
        dest_dir.mkdir(parents=True, exist_ok=True)

        # Apply operational de-confliction & post-24hr rest rules
        deconflict_summary = {}
        if deconflict_duties:
            deconflict_summary = cls.deconflict_report_duties(report)

        filter_cat = cls.normalize_shift_category(shift_filter)
        officers = cls.get_assigned_officers(report)
        dispatched_officers = []
        batch_email_officers = []
        unassigned_tasks = [t for t in report.tasks if t.assigned_to.strip().lower() == "not specified"]

        timestamp = datetime.now().strftime("%Y-%m-%d %H:%M:%S")

        for officer in officers:
            officer_tasks = report.get_tasks_for_officer(officer)
            if not officer_tasks:
                continue

            clean_name = cls.clean_officer_name(officer)
            slug = re.sub(r"[^\w\-_]", "_", officer.strip()).strip("_")
            primary_op = cls.extract_operational_duty_details(officer_tasks[0], clean_name, report.metadata)

            # Classify officer's operational shift window
            combined_info = f"{primary_op['shift_name']} {primary_op['shift_timing']} {officer_tasks[0].description}"
            officer_shift_cat = cls.classify_shift_category(combined_info)

            # 1. Generate Individual Officer JSON briefing (for all rostered personnel)
            json_file = dest_dir / f"{slug}_duty_briefing.json"
            officer_data = {
                "officer_name": clean_name,
                "is_senior": cls.is_senior_officer(clean_name),
                "shift_category": officer_shift_cat,
                "report_id": report.report_id,
                "dispatched_at": timestamp,
                "handover_date": primary_op["date"],
                "shift_name": primary_op["shift_name"],
                "shift_timing": primary_op["shift_timing"],
                "reporting_time": primary_op["reporting_time"],
                "duty_location": primary_op["duty_location"],
                "lead_supervisor": primary_op["report_to_lead"],
                "duty_type": primary_op["duty_type"],
                "station_precinct": report.metadata.station_precinct,
                "total_tasks": len(officer_tasks),
                "tasks": [
                    {
                        "task_id": t.task_id,
                        "instructions": cls.extract_operational_duty_details(t, clean_name, report.metadata)["instructions"],
                        "urgency": t.urgency.value,
                        "status": t.status.value,
                        "source_excerpt": t.source_excerpt,
                    }
                    for t in officer_tasks
                ],
            }
            with open(json_file, "w", encoding="utf-8") as f:
                json.dump(officer_data, f, indent=2, ensure_ascii=False)

            # 2. Individual Officer Excel duty slip (Only generated if explicitly enabled; email body contains full briefing)
            excel_path_str = ""
            if generate_excel_slips:
                try:
                    excel_file = dest_dir / f"{slug}_duty_slip.xlsx"
                    cls._generate_officer_excel_slip(clean_name, report, officer_tasks, excel_file)
                    excel_path_str = str(excel_file.resolve())
                except Exception as err:
                    print(f"[!] Warning: Could not generate individual Excel slip for {clean_name}: {err}")

            officer_entry = {
                "officer_name": officer,
                "shift_category": officer_shift_cat,
                "task_count": len(officer_tasks),
                "high_urgency_count": len([t for t in officer_tasks if t.urgency == UrgencyLevel.HIGH]),
                "json_briefing": str(json_file.resolve()),
                "excel_duty_slip": excel_path_str,
            }
            dispatched_officers.append(officer_entry)

            # Filter for active email dispatch window (prevents email burst/spam blocks)
            if filter_cat == "all" or officer_shift_cat == filter_cat:
                batch_email_officers.append(officer_entry)

        # 3. Create Automated Dispatch Manifest for Lead Inspector
        manifest = {
            "dispatch_timestamp": timestamp,
            "report_id": report.report_id,
            "handover_date": report.metadata.handover_date,
            "shift_name": report.metadata.shift_name,
            "shift_batch": filter_cat,
            "shift_batch_display": cls.get_shift_category_display(filter_cat, lang=lang or "en"),
            "lead_supervisor": report.metadata.outgoing_officer,
            "total_roster_officers": len(dispatched_officers),
            "total_officers_dispatched": len(batch_email_officers),
            "total_tasks_dispatched": sum(o["task_count"] for o in batch_email_officers),
            "unassigned_tasks_count": len(unassigned_tasks),
            "mandatory_rest_officers": deconflict_summary.get("rest_conflicts", []),
            "deconflicted_duties": deconflict_summary.get("priority_conflicts", []),
            "identified_24hr_duties": deconflict_summary.get("identified_24hr_duties", []),
            "dispatched_roster": batch_email_officers,
            "full_roster": dispatched_officers,
            "unassigned_tasks": [
                {"task_id": t.task_id, "description": t.description, "urgency": t.urgency.value}
                for t in unassigned_tasks
            ],
        }

        # 4. Trigger automated email reminders with attached Excel duty slip to officers in active batch
        if send_email_reminders and batch_email_officers:
            try:
                from src.core.notifier import EmailNotifier
                email_summary = EmailNotifier.dispatch_all_reminders(
                    report=report,
                    dispatched_officers=batch_email_officers,
                    lang=lang,
                )
                manifest["email_notifications"] = {
                    "total_dispatched": email_summary["total_dispatched"],
                    "sent_live": email_summary["sent_live"],
                    "staged_outbox": email_summary["staged_outbox"],
                    "failed": email_summary["failed"],
                    "outbox_dir": email_summary["outbox_dir"],
                }
            except Exception as err:
                print(f"[!] Warning: Email reminder dispatch encountered an error: {err}")

        manifest_path = dest_dir / "dispatch_manifest.json"
        with open(manifest_path, "w", encoding="utf-8") as f:
            json.dump(manifest, f, indent=2, ensure_ascii=False)

        log_audit_event(
            "BATCH_TASKS_AUTOMATED_DISPATCH",
            {
                "report_id": report.report_id,
                "shift_batch": filter_cat,
                "officers_count": len(dispatched_officers),
                "tasks_count": manifest["total_tasks_dispatched"],
                "unassigned_count": len(unassigned_tasks),
                "emails_dispatched": manifest.get("email_notifications", {}).get("total_dispatched", 0),
            },
        )

        return manifest

    @classmethod
    def load_officer_briefing(cls, officer_query: str) -> Optional[Dict[str, Any]]:
        """Loads the pre-generated automated duty briefing for a specific officer."""
        if not DISPATCH_DIR.exists():
            return None

        # Search for matching officer JSON files
        query_slug = re.sub(r"[^\w\-_]", "_", officer_query.strip().lower()).strip("_")
        
        for file in DISPATCH_DIR.glob("*_duty_briefing.json"):
            if file.name == "dispatch_manifest.json":
                continue
            with open(file, "r", encoding="utf-8") as f:
                data = json.load(f)
                name = data.get("officer_name", "").lower()
                if officer_query.lower() in name or query_slug in file.name.lower():
                    return data
        return None

    @classmethod
    def is_senior_officer(cls, name_or_rank: str) -> bool:
        """
        Determines if an officer holds a senior/gazetted/commanding rank entitled to 'સાહેબ' (Saheb).
        Senior Ranks (સાહેબ): CP, Joint CP, Addl CP, DCP, ACP, DySP, PI, PSI, Company Commander.
        Subordinate Ranks (NO સાહેબ): PC, WPC, HC, AHC, ASI, LR, WLR, ALR, Constable, Writer, Major.
        """
        senior_patterns = [
            r"\b(?:CP|Jt\.?\s*CP|Addl\.?\s*CP|DCP|ACP|DySP|PI|PSI)\b",
            r"(?:પોલીસ\s*કમિશનર|નાયબ\s*પોલીસ\s*કમિશનર|ઇન્સ્પેક્ટર|સબ[-\s]*ઇન્સ્પેક્ટર|કમાન્ડર|Commander|Inspector|Superintendent)",
            r"(?:યોગી\s*સાહેબ|Yogi)",
        ]
        subordinate_patterns = [
            r"\b(?:WPC|PC|HC|AHC|ASI|WLR|ALR|LR)\b",
            r"(?:કોન્સ્ટેબલ|હેડ\s*કોન્સ્ટેબલ|પો\.?\s*કો\.?|લોકરક્ષક|રાયટર|મેજર)",
        ]
        for sub in subordinate_patterns:
            if re.search(sub, name_or_rank, re.IGNORECASE):
                return False
        for sen in senior_patterns:
            if re.search(sen, name_or_rank, re.IGNORECASE):
                return True
        return False

    @classmethod
    def clean_officer_name(cls, officer_name: str) -> str:
        """
        Ensures 'સાહેબ' is strictly reserved for senior officers (DCP, ACP, PI, PSI, Commander).
        Strips accidental or misplaced 'સાહેબ' from constables/subordinates.
        """
        cleaned = officer_name.strip()
        if not cls.is_senior_officer(cleaned):
            cleaned = re.sub(r"\s*(?:સાહેબ|saheb)\s*(?:શ્રી)?", "", cleaned, flags=re.IGNORECASE).strip()
        return cleaned

    @classmethod
    def normalize_shift_category(cls, category: Optional[str]) -> str:
        """Standardizes shift category aliases into canonical identifiers ('morning', 'noon_day', 'night_bandobast', 'all')."""
        if not category or category.strip().lower() in ("auto", "automatic", "current", "suggested", "smart"):
            from src.core.scheduler import ShiftScheduler
            return ShiftScheduler.get_current_suggested_shift()
        c = category.strip().lower()
        if c in ("all", "full", "combined", "everyone"):
            return "all"
        if c in ("morning", "mor", "સવાર", "1"):
            return "morning"
        if c in ("noon", "noon_day", "day", "afternoon", "બપોર", "જનરલ", "2"):
            return "noon_day"
        if c in ("night", "night_bandobast", "bandobast", "રાત્રિ", "નાઇટ", "બંદોબસ્ત", "3"):
            return "night_bandobast"
        return "all"

    @classmethod
    def classify_shift_category(cls, task_desc_or_timing: str) -> str:
        """
        Classifies an operational task into one of the 3 staggered daily dispatch windows:
        1. 'night_bandobast'  : Night Patrol & Bandobast (Dispatched at noon)
        2. 'morning'          : Morning Watch / Early Shift / Split (Dispatched previous day evening)
        3. 'noon_day'         : Noon / General Day Shift (Dispatched early morning)
        """
        text = str(task_desc_or_timing).lower()

        # 1. Pure Night & Bandobast: (20:00, ૨૦:૦૦, 21:00, 22:00, night, નાઈટ, રાત્રિ, બંદોબસ્ત)
        if any(w in text for w in ["૨૦:", "20:", "૨૧:", "21:", "૨૨:", "22:", "બંદોબસ્ત", "bandobast", "નાઈટ", "નાઇટ", "રાત્રિ", "night"]) and "day watch" not in text:
            if "સ્પ્લિટ" not in text and "૮ થી" not in text and "૮થી" not in text and "08:00 થી" not in text and "૦૮:૦૦ થી" not in text:
                return "night_bandobast"

        # 2. Morning Shift: Early starts (07:00, 08:00, ૮ થી ૧૨, morning, સવાર).
        # Notification must reach them 1 day prior in the evening so they can report on time.
        if any(w in text for w in ["૮ થી", "૮થી", "08:", "૦૮:", "07:", "૦૭:", "morning"]) or ("સવાર" in text and "જનરલ" not in text):
            return "morning"

        # 3. Default is Noon & General Day Shift (10:30 - 18:00, 12:00 - 20:00, જનરલ ડે, બપોર)
        # Dispatched early morning on shift day.
        return "noon_day"

    @classmethod
    def get_shift_category_display(cls, category: str, lang: str = "en") -> str:
        """Returns localized, human-friendly display name with dispatch timing instruction."""
        cat = cls.normalize_shift_category(category)
        if lang == "gu":
            mapping = {
                "morning": "સવારની શિફ્ટ (Morning Shift — આગલા દિવસે સાંજે ૧૯:૦૦ વાગ્યે મોકલો)",
                "noon_day": "બપોર / જનરલ ડે શિફ્ટ (Noon & Day Shift — વહેલી સવારે ૦૬:૩૦ વાગ્યે મોકલો)",
                "night_bandobast": "રાત્રિ / બંદોબસ્ત શિફ્ટ (Night & Bandobast Shift — બપોરે ૧૨:૩૦ વાગ્યે મોકલો)",
                "all": "તમામ શિફ્ટ એકસાથે (All Shifts Combined Batch)",
            }
        elif lang == "hi":
            mapping = {
                "morning": "सुबह की शिफ्ट (Morning Shift — एक दिन पहले शाम 19:00 बजे)",
                "noon_day": "दोपहर / जनरल डे शिफ्ट (Noon & Day Shift — सुबह जल्दी 06:30 बजे)",
                "night_bandobast": "रात्रि / बंदोबस्त शिफ्ट (Night & Bandobast Shift — दोपहर 12:30 बजे)",
                "all": "सभी शिफ्ट एक साथ (All Shifts Combined Batch)",
            }
        else:
            mapping = {
                "morning": "Morning Shift (Dispatched 1 Day Prior in Evening at 19:00)",
                "noon_day": "Noon & General Day Shift (Dispatched Early Morning at 06:30)",
                "night_bandobast": "Night & Bandobast Shift (Dispatched at Noon at 12:30)",
                "all": "All Shifts Combined (Full Roster Batch)",
            }
        return mapping.get(cat, cat)

    @classmethod
    def extract_operational_duty_details(
        cls,
        task: Optional[HandoverTask],
        officer_name: str = "",
        metadata: Optional[ShiftMetadata] = None,
        lang: str = "gu",
    ) -> Dict[str, str]:
        """
        Parses and standardizes exact operational briefing parameters for any task:
        - Date / તારીખ / तारीख
        - Shift / શિફ્ટ / शिफ्ट
        - Shift Timing / શિફ્ટ સમયગાળો / शिफ्ट समय
        - Reporting Time / રિપોર્ટિંગ સમય (calculated: strictly 15 minutes prior to shift start)
        - Duty Location / ફરજ સ્થળ / ચોકી / ड्यूटी स्थल
        - Report to Lead Officer / કોને રિપોર્ટ કરવો / किसे रिपोर्ट करें
        - Duty Type / Category / ફરજનો પ્રકાર / ड्यूटी प्रकार
        - Specific Instructions / સોંપાયેલ કામગીરી વિગત / आवंटित निर्देश
        """
        desc = task.description.strip() if task else ""

        # 1. Date
        if metadata and metadata.handover_date and metadata.handover_date != "Not specified":
            date_str = metadata.handover_date
        else:
            m_date = re.search(r"(\d{1,2}[-/.]\d{1,2}[-/.]\d{2,4}|[૦-૯]{1,2}[-/.]?[૦-૯]{1,2}[-/.]?[૦-૯]{2,4})", desc)
            if m_date:
                date_str = m_date.group(1).strip()
            else:
                date_str = datetime.now().strftime("%d-%m-%Y")

        # 2. Shift Timing & Start Time Parsing
        if task and task.deadline and task.deadline != "Not specified" and not task.deadline.lower().startswith("not"):
            raw_timing = task.deadline.strip()
        else:
            m_time = re.search(r"([0-9૦-૯]{1,2}(?::[0-9૦-૯]{2})?\s*(?:થી|to|-)\s*[0-9૦-૯]{1,2}(?::[0-9૦-૯]{2})?)", desc)
            if m_time:
                raw_timing = m_time.group(1).strip()
            elif "નાઇટ" in desc or "નાઈટ" in desc or "night" in desc.lower():
                raw_timing = "૨૦:૦૦ થી ૦૮:૦૦"
            elif "બંદોબસ્ત સમય" in desc or "બંદોબસ્ત" in desc:
                raw_timing = "૦૮:૦૦ થી ૨૦:૦૦"
            else:
                raw_timing = "૧૦:૩૦ થી ૧૮:૦૦"

        timing_ascii = raw_timing.translate(str.maketrans("૦૧૨૩૪૫૬૭૮૯", "0123456789"))

        # Match range (e.g. "12 થી 20", "12:00 થી 20:00", "10:30 થી 18:00", "8 થી 12", "8થી12")
        m_range = re.search(r"(\d{1,2}(?::\d{2})?)\s*(?:થી|to|-)\s*(\d{1,2}(?::\d{2})?)", timing_ascii)
        if m_range:
            start_str = m_range.group(1).strip()
            end_str = m_range.group(2).strip()
            sh, sm = (map(int, start_str.split(":"))) if ":" in start_str else (int(start_str), 0)
            eh, em = (map(int, end_str.split(":"))) if ":" in end_str else (int(end_str), 0)
        elif "નાઇટ" in raw_timing or "નાઈટ" in raw_timing or "નાઇટ" in desc or "નાઈટ" in desc or "night" in desc.lower():
            sh, sm, eh, em = 20, 0, 8, 0
        elif "બંદોબસ્ત" in raw_timing or "બંદોબસ્ત" in desc:
            sh, sm, eh, em = 8, 0, 20, 0
        else:
            m_single = re.search(r"(\d{1,2}(?::\d{2})?)", timing_ascii)
            if m_single:
                s_str = m_single.group(1).strip()
                sh, sm = (map(int, s_str.split(":"))) if ":" in s_str else (int(s_str), 0)
                eh, em = (sh + 8) % 24, sm
            else:
                sh, sm, eh, em = 10, 30, 18, 0

        # Calculate exact reporting time: strictly 15 minutes before shift start
        m_explicit_rep = re.search(r"([0-9]{1,2}[:.][0-9]{2})\s*(?:કલાકે\s*રિપોર્ટ|વાગે\s*હાજર|hrs?\s*report)", desc, re.IGNORECASE)
        if m_explicit_rep:
            parts = re.split(r"[:.]", m_explicit_rep.group(1))
            rep_h, rep_m = int(parts[0]), int(parts[1])
        else:
            rep_m = sm - 15
            rep_h = sh
            if rep_m < 0:
                rep_m += 60
                rep_h -= 1
            if rep_h < 0:
                rep_h += 24

        # 3. Format localized Shift Timing & Reporting Time
        if lang == "hi":
            reporting_time = f"{rep_h:02d}:{rep_m:02d} बजे (15 मिनट पूर्व उपस्थिति / रोल कॉल)"
            shift_timing = f"{sh:02d}:{sm:02d} से {eh:02d}:{em:02d}"
        elif lang == "en":
            reporting_time = f"{rep_h:02d}:{rep_m:02d} hrs (Report 15 mins prior for Roll Call / Briefing)"
            shift_timing = f"{sh:02d}:{sm:02d} to {eh:02d}:{em:02d}"
        else:
            reporting_time = f"{rep_h:02d}:{rep_m:02d} કલાકે (૧૫ મિનિટ વહેલા હાજરી / રોલ કોલ)"
            shift_timing = f"{sh:02d}:{sm:02d} થી {eh:02d}:{em:02d}"

        # 4. Shift Name
        if "બંદોબસ્ત" in desc or "bandobast" in desc.lower():
            shift_name = "બંદોબસ્ત પહેરો (Bandobast Watch)" if lang == "gu" else ("बंदोबस्त ड्यूटी (Bandobast Watch)" if lang == "hi" else "Bandobast Security Watch")
        elif "નાઇટ" in desc or "નાઈટ" in desc or "night" in desc.lower() or sh == 20:
            shift_name = "નાઇટ પેટ્રોલિંગ શિફ્ટ (Night Watch)" if lang == "gu" else ("नाईट पेट्रोलिंग शिफ्ट (Night Watch)" if lang == "hi" else "Night Patrol Watch")
        elif sh == 8 and eh == 12:
            shift_name = "સવારની શિફ્ટ (Morning Shift)" if lang == "gu" else ("सुबह की शिफ्ट (Morning Shift)" if lang == "hi" else "Morning Shift")
        elif sh == 12:
            shift_name = "બપોર શિફ્ટ (Noon Shift)" if lang == "gu" else ("दोपहर की शिफ्ट (Noon Shift)" if lang == "hi" else "Noon Shift")
        elif metadata and metadata.shift_name and metadata.shift_name != "Not specified" and not metadata.shift_name.startswith("દૈનિક"):
            shift_name = metadata.shift_name
        else:
            shift_name = "જનરલ ડે શિફ્ટ (General Day Shift)" if lang == "gu" else ("जनरल डे शिफ्ट (General Day Shift)" if lang == "hi" else "General Day Shift")

        # 5. Duty Location
        if "મેટ્રો બંદોબસ્ત" in desc or "મેટ્રો" in desc:
            duty_location = "મેટ્રો સ્ટેશન - બંદોબસ્ત સુરક્ષા ચોકી" if lang == "gu" else ("मेट्रो स्टेशन - सुरक्षा चौकी" if lang == "hi" else "Metro Station Security Post")
        elif "સી-શાખા" in desc:
            duty_location = "સી-શાખા, પોલીસ કમિશનર કચેરી (CP Office)" if lang == "gu" else ("सी-शाखा, पुलिस कमिश्नर कार्यालय (CP Office)" if lang == "hi" else "C-Branch, Police Commissioner Office (CP Office)")
        elif "આઇ-શાખા" in desc:
            duty_location = "આઇ-શાખા, મુખ્યાલય (I-Branch HQ)" if lang == "gu" else ("आई-शाखा, पुलिस मुख्यालय (I-Branch HQ)" if lang == "hi" else "I-Branch, Police Headquarters")
        elif "MPF શાખા" in desc:
            duty_location = "MPF શાખા, પોલીસ કમિશનર કચેરી" if lang == "gu" else ("MPF शाखा, पुलिस कमिश्नर कार्यालय" if lang == "hi" else "MPF Branch, Police Commissioner Office")
        elif "કંટ્રોલ રૂમ" in desc and "૧૧૨" in desc:
            duty_location = "૧૧૨ ઇમરજન્સી કંટ્રોલ સેન્ટર / DCP કંટ્રોલ" if lang == "gu" else ("112 आपातकालीन कंट्रोल सेंटर / DCP कंट्रोल" if lang == "hi" else "112 Emergency Control Center / DCP Control")
        elif "કંટ્રોલ રૂમ" in desc:
            duty_location = "કંટ્રોલ રૂમ, સી.પી.ઓફિસ" if lang == "gu" else ("कंट्रोल रूम, सीपी कार्यालय" if lang == "hi" else "Control Room, CP Office")
        elif "CCTV" in desc:
            duty_location = "CCTV કંટ્રોલ એન્ડ કમાન્ડ સેન્ટર, સી.પી.ઓફિસ" if lang == "gu" else ("CCTV कंट्रोल एवं कमांड सेंटर, सीपी कार्यालय" if lang == "hi" else "CCTV Command & Control Center, CP Office")
        elif "સાઇબર ક્રાઇમ" in desc:
            duty_location = "સાઇબર ક્રાઇમ બ્રાન્ચ કચેરી" if lang == "gu" else ("साइबर क्राइम ब्रांच कार्यालय" if lang == "hi" else "Cyber Crime Branch Office")
        elif "ક્રાઇમ બ્રાન્ચ" in desc:
            duty_location = "ક્રાઇમ બ્રાન્ચ મુખ્યાલય" if lang == "gu" else ("क्राइम ब्रांच मुख्यालय" if lang == "hi" else "Crime Branch Headquarters")
        elif "ગ્રોસરી સ્ટોર" in desc:
            duty_location = "પોલીસ હેડક્વાર્ટર ગ્રોસરી સ્ટોર શાખા" if lang == "gu" else ("पुलिस मुख्यालय ग्रोसरी स्टोर शाखा" if lang == "hi" else "Police HQ Grocery Store Branch")
        elif any(k in desc.lower() for k in ["shri om infotech", "om infotech", "માન રેસિડેન્સી", "maan residency", "૩૦૮", "308", "ગોપાલ પેલેસ", "gopal palace", "gopal place", "ઝાંસી", "jhansi", "jhanshi", "આંબાવાડી", "ambawadi"]):
            duty_location = "શ્રી ઓમ ઇન્ફોટેક, ગોપાલ પેલેસ, બી-વિંગ, ૩૦૮-૩૦૯, ઝાંસી કી રાણી BRTS પાસે, નહેરુનગર, આંબાવાડી" if lang == "gu" else ("श्री ओम इन्फोटेक, गोपाल पैलेस, विंग-बी 308-309, झांसी की रानी BRTS, नेहरू नगर, आंबावाड़ी" if lang == "hi" else "Shri Om Infotech, Gopal Palace, Wing-B 308-309, Nr Jhansi ki Rani BRTS, Nehru Nagar, Ambawadi")
        elif "DCP" in desc:
            duty_location = "નાયબ પોલીસ કમિશનર (DCP) સાહેબ કચેરી" if lang == "gu" else ("पुलिस उपायुक्त (DCP) साहेब कार्यालय" if lang == "hi" else "Deputy Commissioner of Police (DCP) Office")
        elif "કમાન્ડર" in desc or "કંપની મેજર" in desc or "રાયટર" in desc:
            duty_location = "એફ-૧૨ કંપની કચેરી, મુખ્યાલય" if lang == "gu" else ("एफ-12 कंपनी कार्यालय, पुलिस मुख्यालय" if lang == "hi" else "F-12 Company Office, Police HQ")
        else:
            duty_location = "પોલીસ મુખ્યાલય, અમદાવાદ શહેર" if lang == "gu" else ("पुलिस मुख्यालय, अहमदाबाद शहर" if lang == "hi" else "Police Headquarters, Ahmedabad City")

        # 6. Report to Lead Officer / Superior (Respect hierarchy: 'સાહેબ' strictly for senior ranks)
        if "યોગી" in officer_name or "yogi" in officer_name.lower():
            report_to_lead = "નાયબ પોલીસ કમિશનર (DCP) સાહેબ શ્રી / CP કચેરી" if lang == "gu" else ("पुलिस उपायुक्त (DCP) साहेब / पुलिस कमिश्नर कार्यालय" if lang == "hi" else "Deputy Commissioner of Police (DCP) / CP Office")
        elif "કંપની રાયટર" in desc:
            report_to_lead = "WPC વંદના જસુભાઇ (કંપની મેજર)" if lang == "gu" else ("WPC वंदना जसुभाई (कंपनी मेजर)" if lang == "hi" else "WPC Vandana Jasubhai (Company Major)")
        elif metadata and metadata.outgoing_officer and metadata.outgoing_officer != "Not specified" and metadata.outgoing_officer != officer_name:
            report_to_lead = metadata.outgoing_officer
        else:
            report_to_lead = "શ્રી આર જે યોગી સાહેબ (કંપની કમાન્ડરશ્રી, એફ-૧૨ કંપની)" if lang == "gu" else ("श्री आर जे योगी साहेब (कंपनी कमांडर, एफ-12 कंपनी)" if lang == "hi" else "Shri R. J. Yogi Saheb (Company Commander, F-12 Company)")

        # 7. Duty Type / Category
        if "બંદોબસ્ત" in desc or "bandobast" in desc.lower():
            duty_type = "બંદોબસ્ત સુરક્ષા વ્યવસ્થા (Bandobast Duty)" if lang == "gu" else ("बंदोबस्त सुरक्षा व्यवस्था (Bandobast Duty)" if lang == "hi" else "Bandobast Security Duty")
        elif "CCTV" in desc:
            duty_type = "CCTV કમાન્ડ સર્વેલન્સ (CCTV Surveillance)" if lang == "gu" else ("CCTV कमांड निगरानी (CCTV Surveillance)" if lang == "hi" else "CCTV Command Surveillance")
        elif "ઓર્ડલી" in desc:
            duty_type = "ઓર્ડલી / અંગત સુરક્ષા (Orderly Duty)" if lang == "gu" else ("अर्दली / सुरक्षा ड्यूटी (Orderly Duty)" if lang == "hi" else "Orderly / Security Escort")
        elif "શાખા" in desc:
            duty_type = "શાખા / વહીવટી ફરજ (Branch Duty)" if lang == "gu" else ("शाखा / प्रशासनिक ड्यूटी (Branch Duty)" if lang == "hi" else "Branch / Administrative Duty")
        elif "૧૧૨" in desc or "કંટ્રોલ" in desc:
            duty_type = "કંટ્રોલ રૂમ સંકલન (Control Room Duty)" if lang == "gu" else ("कंट्रोल रूम समन्वय (Control Room Duty)" if lang == "hi" else "Control Room Coordination")
        elif "સાઇબર" in desc or "ક્રાઇમ" in desc:
            duty_type = "ક્રાઇમ ઇન્વેસ્ટિગેશન (Crime Branch)" if lang == "gu" else ("अपराध अनुसंधान (Crime Branch)" if lang == "hi" else "Crime Investigation Branch")
        elif "કંપની મેજર" in desc or "રાયટર" in desc or "કમાન્ડર" in desc:
            duty_type = "કંપની વહીવટ / રોલ કોલ (HQ Administration)" if lang == "gu" else ("कंपनी प्रशासन / रोल कॉल (HQ Administration)" if lang == "hi" else "HQ Company Administration")
        elif "રજા" in desc or "Leave" in desc:
            duty_type = "હક્ક / કેઝ્યુઅલ રજા (On Leave)" if lang == "gu" else ("स्वीकृत अवकाश (On Leave)" if lang == "hi" else "Approved Official Leave (On Leave)")
        else:
            duty_type = "સામાન્ય પોલીસ ફરજ (General Police Duty)" if lang == "gu" else ("सामान्य पुलिस ड्यूटी (General Police Duty)" if lang == "hi" else "General Police Duty")

        # 8. Actionable Instructions
        if "રજા" in desc or "Leave" in desc:
            instructions = "મંજૂર રજા સમયગાળો પૂર્ણ થતાં નિયત સમયે મુખ્યાલય ખાતે હાજરી નોંધાવવી." if lang == "gu" else ("स्वीकृत अवकाश अवधि पूर्ण होने पर नियत समय पर मुख्यालय में उपस्थिति दर्ज कराएं।" if lang == "hi" else "Report for duty at Police HQ immediately upon expiration of authorized leave.")
        elif "બંદોબસ્ત" in desc:
            instructions = "નિયત બંદોબસ્ત પોઇન્ટ પર સમયસર હાજર રહી કાયદો-વ્યવસ્થા, ટ્રાફિક વ્યવસ્થા અને સામાન્ય જનતાની સુરક્ષા સુનિશ્ચિત કરવી." if lang == "gu" else ("नियत बंदोबस्त पॉइंट पर समय पर उपस्थित होकर कानून-व्यवस्था, यातायात एवं सुरक्षा सुनिश्चित करें।" if lang == "hi" else "Report on time to assigned security post; ensure law & order, public safety, and vigilant monitoring.")
        elif "CCTV" in desc:
            instructions = "CCTV કંટ્રોલ રૂમ ખાતે હાજર રહી મોનિટરિંગ કરવું અને સંદિગ્ધ હિલચાલ તાત્કાલિક કંટ્રોલ રૂમને જાણ કરવી." if lang == "gu" else ("CCTV कंट्रोल रूम में उपस्थित होकर निरंतर निगरानी रखें एवं संदिग्ध गतिविधि की तत्काल सूचना दें।" if lang == "hi" else "Maintain continuous CCTV surveillance at Command Center; immediately report suspicious activities.")
        elif "ઓર્ડલી" in desc:
            instructions = "અધિકારીશ્રી સાથે હાજર રહી સત્તાવાર પ્રોટોકોલ તથા કચેરી સંકલન વ્યવસ્થા જાળવવી." if lang == "gu" else ("अधिकारी महोदय के साथ उपस्थित रहकर प्रोटोकॉल एवं कार्यालय समन्वय बनाए रखें।" if lang == "hi" else "Accompany supervising officer; maintain official security protocol and office coordination.")
        elif "સાઇબર ક્રાઇમ" in desc or "ક્રાઇમ બ્રાન્ચ" in desc:
            instructions = "શાખાના કેસ ઇન્વેસ્ટિગેશન તથા દૈનિક તપાસ ડાયરીની કાગળ કાર્યવાહી સમયસર પૂર્ણ કરવી." if lang == "gu" else ("केस इन्वेस्टिगेशन एवं दैनिक जांच डायरी की कागजी कार्रवाई समय पर पूर्ण करें।" if lang == "hi" else "Complete case investigation proceedings and daily investigation diary on schedule.")
        elif "શાખા" in desc:
            instructions = "દૈનિક પત્રવ્યવહાર, ફાઇલિંગ અને સત્તાવાર શાખા વહીવટી કામગીરી સમયસર પૂર્ણ કરવી." if lang == "gu" else ("दैनिक पत्राचार, फाइलिंग एवं शाखा के प्रशासनिक कार्य समय पर पूर्ण करें।" if lang == "hi" else "Execute daily departmental correspondence, filing, and branch administrative duties on schedule.")
        elif "૧૧૨" in desc:
            instructions = "૧૧૨ ઇમરજન્સી કોલ્સ નોંધી તાત્કાલિક ફિલ્ડ વાનને રવાના કરવી તથા લોગ બુક અપડેટ રાખવી." if lang == "gu" else ("112 आपातकालीन कॉल दर्ज कर तत्काल फील्ड वाहन रवाना करें एवं लॉग बुक अपडेट रखें।" if lang == "hi" else "Log 112 emergency dispatch calls, direct mobile patrol units, and maintain real-time logs.")
        elif "ગ્રોસરી સ્ટોર" in desc:
            instructions = "પોલીસ સ્ટોર ઇન્વેન્ટરી અને વિતરણ રજિસ્ટર યોગ્ય રીતે નિભાવવું." if lang == "gu" else ("पुलिस स्टोर इन्वेंट्री एवं वितरण रजिस्टर का विधिवत रखरखाव करें।" if lang == "hi" else "Maintain police department store inventory and distribution ledgers accurately.")
        elif "traffic" in desc.lower() or "collision" in desc.lower():
            instructions = "Complete and submit the impound inventory report and clear traffic flow."
        elif "evidence" in desc.lower() or "burglary" in desc.lower():
            instructions = "Review and log chain of custody evidence before the specified deadline."
        elif "interview" in desc.lower() or "witness" in desc.lower():
            instructions = "Conduct follow-up witness interview regarding incident report."
        else:
            cleaned_desc = re.sub(r"^\s*[\d૧-૯]+\s*-\s*", "", desc)
            if officer_name:
                cleaned_desc = cleaned_desc.replace(officer_name, "").strip(" -")
            instructions = cleaned_desc or desc

        return {
            "date": date_str,
            "shift_name": shift_name,
            "shift_timing": shift_timing,
            "reporting_time": reporting_time,
            "duty_location": duty_location,
            "report_to_lead": report_to_lead,
            "duty_type": duty_type,
            "instructions": instructions,
        }

    @classmethod
    def extract_duty_location(cls, description: str, officer_name: str = "", station: str = "") -> str:
        """
        Extracts explicit Duty Location / Posting / Branch / Point from task description.
        Handles both Gujarati rosters and English shift notes.
        """
        cleaned = description.strip()
        cleaned = re.sub(r"^\s*[\d૧-૯]+\s*-\s*", "", cleaned)

        if officer_name and officer_name.strip() in cleaned:
            cleaned = cleaned.replace(officer_name.strip(), "").strip(" -")

        parts = [p.strip() for p in cleaned.split(" - ") if p.strip()]

        ignore_patterns = [
            r"શિફ્ટ", r"Shift", r"\d+:\d+", r"હાજર", r"Duty", r"રજા", r"Leave",
            r"ગેરહાજર", r"Absent", r"^(WPC|PC|HC|AHC|ASI)$", r"^[\d૧-૯]+$",
            r"હક્ક રજા", r"જનરલ ડે", r"Day Watch", r"Night Watch", r"On Duty"
        ]

        valid_locations = []
        for p in parts:
            if not any(re.search(pat, p, re.IGNORECASE) for pat in ignore_patterns):
                valid_locations.append(p)

        if valid_locations:
            return " - ".join(valid_locations)

        loc_match = re.search(
            r"\b(?:at|on|near|in|sector)\s+([A-Z0-9][a-zA-Z0-9\s#\-]+?(?:St|Street|Ave|Road|Lot|Locker|Precinct|Sector\s*\d+|Room))\b",
            description,
            re.IGNORECASE,
        )
        if loc_match:
            return loc_match.group(1).strip()

        return station or "અમદાવાદ શહેર પોલીસ મુખ્યાલય — એફ-૧૨ કંપની"

    @classmethod
    def _generate_officer_excel_slip(
        cls,
        officer: str,
        report: ShiftHandoverReport,
        tasks: List[HandoverTask],
        output_file: Path,
    ) -> None:
        """
        Creates a clean, non-repetitive, mobile-optimized Excel duty slip.
        - 6-Box Operational Briefing Summary Grid (Date, Shift, Reporting Time, Location, Superior, Duty Type).
        - Action Items Table contains ONLY Task ID, Specific Instructions, Priority, Status (No duplicated columns!).
        - Strict rank protocol: 'સાહેબ' strictly reserved for senior officers.
        """
        wb = Workbook()
        ws = wb.active
        ws.title = "My Shift Duties"
        ws.views.sheetView[0].showGridLines = True

        NAVY = "1B365D"
        SLATE = "1E293B"
        WHITE = "FFFFFF"
        TEXT_DARK = "0F172A"
        TEXT_MUTED = "475569"
        BG_LIGHT = "F8FAFC"
        BORDER_DARK = "94A3B8"

        thin_dark_border = Border(
            left=Side(style="thin", color=BORDER_DARK),
            right=Side(style="thin", color=BORDER_DARK),
            top=Side(style="thin", color=BORDER_DARK),
            bottom=Side(style="thin", color=BORDER_DARK),
        )

        clean_officer = cls.clean_officer_name(officer)
        primary_op = cls.extract_operational_duty_details(
            tasks[0] if tasks else None,
            officer_name=clean_officer,
            metadata=report.metadata,
        )

        # 1. Main Header Banner (Rows 1-2 across columns A to F)
        ws.merge_cells("A1:F1")
        b1 = ws["A1"]
        b1.value = "GUJARAT POLICE -- OFFICIAL INDIVIDUAL SHIFT DUTY SLIP"
        b1.font = Font(name="Segoe UI", size=13, bold=True, color=WHITE)
        b1.fill = PatternFill(start_color=NAVY, end_color=NAVY, fill_type="solid")
        b1.alignment = Alignment(horizontal="center", vertical="center")
        ws.row_dimensions[1].height = 32

        ws.merge_cells("A2:F2")
        b2 = ws["A2"]
        b2.value = f"પોલીસ વિભાગ વ્યક્તિગત ફરજ ફાળવણી પત્રક -- {report.metadata.station_precinct}"
        b2.font = Font(name="Segoe UI", size=10, italic=True, color="E2E8F0")
        b2.fill = PatternFill(start_color="274060", end_color="274060", fill_type="solid")
        b2.alignment = Alignment(horizontal="center", vertical="center")
        ws.row_dimensions[2].height = 24

        ws.row_dimensions[3].height = 10  # blank space

        # 2. PROMINENT 6-BOX OPERATIONAL BRIEFING GRID (Rows 4-7 across A to F)
        # Row 4: Headers Box 1, 2, 3
        ws.merge_cells("A4:B4")
        h_date = ws["A4"]
        h_date.value = "🗓️ DATE / તારીખ"
        h_date.font = Font(name="Segoe UI", size=10, bold=True, color=TEXT_MUTED)
        h_date.fill = PatternFill(start_color="F1F5F9", end_color="F1F5F9", fill_type="solid")
        h_date.alignment = Alignment(horizontal="center", vertical="center")
        h_date.border = thin_dark_border
        ws["B4"].border = thin_dark_border

        ws.merge_cells("C4:D4")
        h_shift = ws["C4"]
        h_shift.value = "⏰ SHIFT & TIME / શિફ્ટ અને સમય"
        h_shift.font = Font(name="Segoe UI", size=10, bold=True, color=TEXT_MUTED)
        h_shift.fill = PatternFill(start_color="F1F5F9", end_color="F1F5F9", fill_type="solid")
        h_shift.alignment = Alignment(horizontal="center", vertical="center")
        h_shift.border = thin_dark_border
        ws["D4"].border = thin_dark_border

        ws.merge_cells("E4:F4")
        h_rep = ws["E4"]
        h_rep.value = "🚨 REPORTING TIME / રિપોર્ટિંગ સમય"
        h_rep.font = Font(name="Segoe UI", size=10, bold=True, color="92400E")
        h_rep.fill = PatternFill(start_color="FEF3C7", end_color="FEF3C7", fill_type="solid")
        h_rep.alignment = Alignment(horizontal="center", vertical="center")
        h_rep.border = thin_dark_border
        ws["F4"].border = thin_dark_border
        ws.row_dimensions[4].height = 24

        # Row 5: Values Box 1, 2, 3
        ws.merge_cells("A5:B5")
        v_date = ws["A5"]
        v_date.value = primary_op["date"]
        v_date.font = Font(name="Segoe UI", size=11, bold=True, color=TEXT_DARK)
        v_date.fill = PatternFill(start_color="FFFFFF", end_color="FFFFFF", fill_type="solid")
        v_date.alignment = Alignment(horizontal="center", vertical="center")
        v_date.border = thin_dark_border
        ws["B5"].border = thin_dark_border

        ws.merge_cells("C5:D5")
        v_shift = ws["C5"]
        v_shift.value = f"{primary_op['shift_name']} ({primary_op['shift_timing']})"
        v_shift.font = Font(name="Segoe UI", size=11, bold=True, color=TEXT_DARK)
        v_shift.fill = PatternFill(start_color="FFFFFF", end_color="FFFFFF", fill_type="solid")
        v_shift.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        v_shift.border = thin_dark_border
        ws["D5"].border = thin_dark_border

        ws.merge_cells("E5:F5")
        v_rep = ws["E5"]
        v_rep.value = primary_op["reporting_time"]
        v_rep.font = Font(name="Segoe UI", size=11, bold=True, color="B45309")
        v_rep.fill = PatternFill(start_color="FFFBEB", end_color="FFFBEB", fill_type="solid")
        v_rep.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        v_rep.border = thin_dark_border
        ws["F5"].border = thin_dark_border
        ws.row_dimensions[5].height = 34

        # Row 6: Headers Box 4, 5, 6
        ws.merge_cells("A6:B6")
        h_loc = ws["A6"]
        h_loc.value = "📍 ASSIGNED DUTY LOCATION / ફરજ સ્થળ"
        h_loc.font = Font(name="Segoe UI", size=10, bold=True, color="065F46")
        h_loc.fill = PatternFill(start_color="D1FAE5", end_color="D1FAE5", fill_type="solid")
        h_loc.alignment = Alignment(horizontal="center", vertical="center")
        h_loc.border = thin_dark_border
        ws["B6"].border = thin_dark_border

        ws.merge_cells("C6:D6")
        h_lead = ws["C6"]
        h_lead.value = "👮 REPORT TO SUPERIOR / કોને રિપોર્ટ કરવો"
        h_lead.font = Font(name="Segoe UI", size=10, bold=True, color="1E40AF")
        h_lead.fill = PatternFill(start_color="DBEAFE", end_color="DBEAFE", fill_type="solid")
        h_lead.alignment = Alignment(horizontal="center", vertical="center")
        h_lead.border = thin_dark_border
        ws["D6"].border = thin_dark_border

        ws.merge_cells("E6:F6")
        h_dtype = ws["E6"]
        h_dtype.value = "🎖️ DUTY TYPE / પ્રકાર"
        h_dtype.font = Font(name="Segoe UI", size=10, bold=True, color="5B21B6")
        h_dtype.fill = PatternFill(start_color="EDE9FE", end_color="EDE9FE", fill_type="solid")
        h_dtype.alignment = Alignment(horizontal="center", vertical="center")
        h_dtype.border = thin_dark_border
        ws["F6"].border = thin_dark_border
        ws.row_dimensions[6].height = 24

        # Row 7: Values Box 4, 5, 6
        ws.merge_cells("A7:B7")
        v_loc = ws["A7"]
        v_loc.value = f"📍 {primary_op['duty_location']}"
        v_loc.font = Font(name="Segoe UI", size=11, bold=True, color="065F46")
        v_loc.fill = PatternFill(start_color="ECFDF5", end_color="ECFDF5", fill_type="solid")
        v_loc.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        v_loc.border = thin_dark_border
        ws["B7"].border = thin_dark_border

        ws.merge_cells("C7:D7")
        v_lead = ws["C7"]
        v_lead.value = f"👮 {primary_op['report_to_lead']}"
        v_lead.font = Font(name="Segoe UI", size=11, bold=True, color="1E40AF")
        v_lead.fill = PatternFill(start_color="EFF6FF", end_color="EFF6FF", fill_type="solid")
        v_lead.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        v_lead.border = thin_dark_border
        ws["D7"].border = thin_dark_border

        ws.merge_cells("E7:F7")
        v_dtype = ws["E7"]
        v_dtype.value = f"🎖️ {primary_op['duty_type']}"
        v_dtype.font = Font(name="Segoe UI", size=11, bold=True, color="5B21B6")
        v_dtype.fill = PatternFill(start_color="F5F3FF", end_color="F5F3FF", fill_type="solid")
        v_dtype.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        v_dtype.border = thin_dark_border
        ws["F7"].border = thin_dark_border
        ws.row_dimensions[7].height = 36

        ws.row_dimensions[8].height = 12  # blank space

        # 3. Action Items Table (Row 9+) -- NO REPEATED COLUMNS!
        # Col A: Sr (8)
        # Col B: Task ID (14)
        # Col C: Instructions (width: 58)
        # Col D: Priority (width: 16)
        # Col E: Status (width: 18)
        ws.column_dimensions["A"].width = 8
        ws.column_dimensions["B"].width = 14
        ws.column_dimensions["C"].width = 30
        ws.column_dimensions["D"].width = 32
        ws.column_dimensions["E"].width = 16
        ws.column_dimensions["F"].width = 18

        header_row = 9
        ws.row_dimensions[header_row].height = 30

        # Header Col A: Sr.
        c_h1 = ws.cell(row=header_row, column=1, value="Sr.")
        c_h1.font = Font(name="Segoe UI", size=10, bold=True, color=WHITE)
        c_h1.fill = PatternFill(start_color=SLATE, end_color=SLATE, fill_type="solid")
        c_h1.alignment = Alignment(horizontal="center", vertical="center")
        c_h1.border = thin_dark_border

        # Header Col B: Task ID
        c_h2 = ws.cell(row=header_row, column=2, value="Task ID")
        c_h2.font = Font(name="Segoe UI", size=10, bold=True, color=WHITE)
        c_h2.fill = PatternFill(start_color=SLATE, end_color=SLATE, fill_type="solid")
        c_h2.alignment = Alignment(horizontal="center", vertical="center")
        c_h2.border = thin_dark_border

        # Header Col C-D: Instructions
        ws.merge_cells("C9:D9")
        c_h3 = ws.cell(row=header_row, column=3, value="સોંપાયેલ કામગીરી અને ચોક્કસ સૂચના (Assigned Operational Tasks & Instructions)")
        c_h3.font = Font(name="Segoe UI", size=10, bold=True, color=WHITE)
        c_h3.fill = PatternFill(start_color=SLATE, end_color=SLATE, fill_type="solid")
        c_h3.alignment = Alignment(horizontal="center", vertical="center")
        c_h3.border = thin_dark_border
        ws["D9"].border = thin_dark_border

        # Header Col E: Priority
        c_h4 = ws.cell(row=header_row, column=5, value="અગ્રતા (Priority)")
        c_h4.font = Font(name="Segoe UI", size=10, bold=True, color=WHITE)
        c_h4.fill = PatternFill(start_color=SLATE, end_color=SLATE, fill_type="solid")
        c_h4.alignment = Alignment(horizontal="center", vertical="center")
        c_h4.border = thin_dark_border

        # Header Col F: Status
        c_h5 = ws.cell(row=header_row, column=6, value="સ્થિતિ (Status)")
        c_h5.font = Font(name="Segoe UI", size=10, bold=True, color=WHITE)
        c_h5.fill = PatternFill(start_color=SLATE, end_color=SLATE, fill_type="solid")
        c_h5.alignment = Alignment(horizontal="center", vertical="center")
        c_h5.border = thin_dark_border

        curr_row = 10
        zebra_fill = PatternFill(start_color="F8FAFC", end_color="F8FAFC", fill_type="solid")
        white_fill = PatternFill(start_color="FFFFFF", end_color="FFFFFF", fill_type="solid")

        for idx, t in enumerate(tasks, 1):
            task_op = cls.extract_operational_duty_details(t, officer_name=clean_officer, metadata=report.metadata)
            line_count = max(1, len(task_op["instructions"]) // 40 + 1)
            ws.row_dimensions[curr_row].height = max(38, line_count * 20)
            row_fill = zebra_fill if idx % 2 == 0 else white_fill

            # Col 1: Sr No
            c1 = ws.cell(row=curr_row, column=1, value=idx)
            c1.alignment = Alignment(horizontal="center", vertical="center")
            c1.border = thin_dark_border
            c1.fill = row_fill

            # Col 2: Task ID
            c2 = ws.cell(row=curr_row, column=2, value=t.task_id)
            c2.font = Font(name="Segoe UI", size=10, bold=True, color="334155")
            c2.alignment = Alignment(horizontal="center", vertical="center")
            c2.border = thin_dark_border
            c2.fill = row_fill

            # Col 3-4 (merged): Specific Instructions
            ws.merge_cells(start_row=curr_row, start_column=3, end_row=curr_row, end_column=4)
            c3 = ws.cell(row=curr_row, column=3, value=task_op["instructions"])
            c3.font = Font(name="Segoe UI", size=10, color="0F172A")
            c3.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
            c3.border = thin_dark_border
            c3.fill = row_fill
            ws.cell(row=curr_row, column=4).border = thin_dark_border
            ws.cell(row=curr_row, column=4).fill = row_fill

            # Col 5: Priority Badge
            c5 = ws.cell(row=curr_row, column=5, value=t.urgency.value.upper())
            c5.alignment = Alignment(horizontal="center", vertical="center")
            c5.border = thin_dark_border
            if t.urgency == UrgencyLevel.HIGH:
                c5.fill = PatternFill(start_color="FEE2E2", end_color="FEE2E2", fill_type="solid")
                c5.font = Font(name="Segoe UI", size=10, bold=True, color="991B1B")
            elif t.urgency == UrgencyLevel.MEDIUM:
                c5.fill = PatternFill(start_color="FEF3C7", end_color="FEF3C7", fill_type="solid")
                c5.font = Font(name="Segoe UI", size=10, bold=True, color="92400E")
            else:
                c5.fill = PatternFill(start_color="F0FDF4", end_color="F0FDF4", fill_type="solid")
                c5.font = Font(name="Segoe UI", size=10, bold=True, color="166534")

            # Col 6: Status Badge
            stat_str = t.status.value
            c6 = ws.cell(row=curr_row, column=6, value=stat_str)
            c6.alignment = Alignment(horizontal="center", vertical="center")
            c6.border = thin_dark_border
            if "હાજર" in stat_str or "Complete" in stat_str or "On Duty" in stat_str:
                c6.fill = PatternFill(start_color="D1FAE5", end_color="D1FAE5", fill_type="solid")
                c6.font = Font(name="Segoe UI", size=10, bold=True, color="065F46")
            elif "રજા" in stat_str or "Leave" in stat_str:
                c6.fill = PatternFill(start_color="E2E8F0", end_color="E2E8F0", fill_type="solid")
                c6.font = Font(name="Segoe UI", size=10, bold=True, color="475569")
            else:
                c6.fill = PatternFill(start_color="FEF3C7", end_color="FEF3C7", fill_type="solid")
                c6.font = Font(name="Segoe UI", size=10, bold=True, color="92400E")

            curr_row += 1

        # 4. Officer Acknowledgment Signature Card (Bottom across A to F)
        curr_row += 1
        ws.merge_cells(start_row=curr_row, start_column=1, end_row=curr_row, end_column=6)
        ws.row_dimensions[curr_row].height = 24
        ack_hdr = ws.cell(row=curr_row, column=1, value="OFFICER ACKNOWLEDGMENT & COMPLIANCE / કર્મચારી સ્વીકૃતિ અને બાંહેધરી:")
        ack_hdr.font = Font(name="Segoe UI", size=10, bold=True, color=NAVY)
        ack_hdr.fill = PatternFill(start_color="E2E8F0", end_color="E2E8F0", fill_type="solid")
        ack_hdr.border = thin_dark_border
        for cx in range(2, 7):
            ws.cell(row=curr_row, column=cx).border = thin_dark_border

        curr_row += 1
        ws.merge_cells(start_row=curr_row, start_column=1, end_row=curr_row, end_column=6)
        ws.row_dimensions[curr_row].height = 38
        ack_val = ws.cell(
            row=curr_row,
            column=1,
            value=f"I hereby confirm receipt of my official duty assignment for {primary_op['date']}.\nI will report to {primary_op['report_to_lead']} at {primary_op['duty_location']} by {primary_op['reporting_time']}.\nSignature of {clean_officer}: ___________________________     Date: _____________  Time: _______",
        )
        ack_val.font = Font(name="Segoe UI", size=10, italic=True, color=TEXT_DARK)
        ack_val.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
        ack_val.border = thin_dark_border
        for cx in range(2, 7):
            ws.cell(row=curr_row, column=cx).border = thin_dark_border

        output_file.parent.mkdir(parents=True, exist_ok=True)
        wb.save(str(output_file))
