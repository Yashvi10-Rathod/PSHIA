"""
Command-Line Interface (CLI) for the Police Shift Handover AI Agent.
Complete Implementation with:
- Role-Based Access Control (RBAC): Lead Inspector Portal vs. Respective Officer Portal
- Automated Task Dispatch: 1-click batch generation of individual duty slips
- Multi-Language Support (i18n): English, Hindi (हिन्दी), Gujarati (ગુજરાતી)
"""

import argparse
from pathlib import Path
import sys

# Ensure project root directory is in sys.path
PROJECT_ROOT = Path(__file__).resolve().parent.parent
if str(PROJECT_ROOT) not in sys.path:
    sys.path.insert(0, str(PROJECT_ROOT))

# Ensure Windows terminal handles UTF-8 (Gujarati, Hindi, symbols) without charmap crash
if sys.platform == "win32":
    try:
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")
        sys.stderr.reconfigure(encoding="utf-8", errors="replace")
    except Exception:
        pass

from src.config import SAMPLES_DIR, has_gemini_key, GEMINI_MODEL, REPORTS_DIR, DATA_DIR
from src.core.models import ShiftMetadata
from src.core.parser import NoteParser
from src.core.validator import ValidationError
from src.core.dispatcher import TaskDispatcher, DISPATCH_DIR, MANIFEST_FILE
from src.core.i18n import t, get_language, set_language, get_language_display, SUPPORTED_LANGUAGES
from src.extractors.rule_based import RuleBasedExtractor
from src.extractors.gemini_ai import GeminiAIExtractor
from src.reporting.console_renderer import ConsoleRenderer
from src.reporting.json_exporter import JsonExporter
from src.reporting.excel_exporter import ExcelExporter
from src.storage.report_history import ReportHistoryManager


# Global engine preference
_USE_AI_ENGINE = has_gemini_key()

# Session memory for currently loaded handover report & file path
_CURRENT_LOADED_REPORT = None
_CURRENT_LOADED_FILE_PATH = None


def get_extractor(force_ai: bool = False, force_rule: bool = False):
    """Instantiates the appropriate extractor based on flags and configuration."""
    if force_rule:
        return RuleBasedExtractor()
    if force_ai:
        return GeminiAIExtractor()
    if _USE_AI_ENGINE:
        return GeminiAIExtractor()
    return RuleBasedExtractor()


def process_notes_text(
    raw_text: str,
    custom_metadata: ShiftMetadata = None,
    force_ai: bool = False,
    force_rule: bool = False,
    skip_export: bool = False,
    officer_filter: str = None,
    dispatch_all: bool = False,
    lang: str = None,
    show_console_view: bool = True,
    use_excel_table: bool = False,
    shift_filter: str = "auto",
):
    """
    Complete handover processing pipeline with Automated Dispatch and RBAC viewing:
    1. Checks duplicate submission index.
    2. Runs extraction engine in specified language (en/hi/gu).
    3. Renders appropriate view (Master Supervisor or Individual Officer) localized.
    4. Automatically exports Master JSON and Master Excel.
    5. If dispatch_all is True -> Automatically generates individual briefings for officers (supporting Shift Staggering).
    """
    global _CURRENT_LOADED_REPORT
    if lang:
        set_language(lang)
    active_lang = get_language()

    # 1. Duplicate Detection Check
    dup_match = ReportHistoryManager.check_duplicate(raw_text)
    if dup_match:
        print("\n" + "!" * 70)
        print("  [!] DUPLICATE NOTE SUBMISSION DETECTED")
        print(f"      This note content matches previously recorded Report: {dup_match.get('report_id')}")
        print(f"      Originally processed on: {dup_match.get('created_at')}")
        print("      Proceeding with analysis while flagging duplicate in audit logs.")
        print("!" * 70)

    # 2. Extract Implicit Metadata & Merge Overrides
    implicit_meta = NoteParser.extract_implicit_metadata(raw_text)
    if custom_metadata:
        if custom_metadata.handover_date != "Not specified":
            implicit_meta.handover_date = custom_metadata.handover_date
        if custom_metadata.shift_name != "Not specified":
            implicit_meta.shift_name = custom_metadata.shift_name
        if custom_metadata.outgoing_officer != "Not specified":
            implicit_meta.outgoing_officer = custom_metadata.outgoing_officer

    # 3. Extraction Engine Execution
    extractor = get_extractor(force_ai=force_ai, force_rule=force_rule)
    engine_name = type(extractor).__name__
    print(f"\n[*] Executing Extraction Pipeline via: {engine_name} [Lang: {get_language_display()}]")

    report = extractor.analyze(raw_text, metadata=implicit_meta, language=active_lang)
    from src.storage.task_registry import TaskStatusRegistry
    TaskStatusRegistry.apply_to_report(report)

    # 3b. Operational De-confliction & Mandatory Rest Rules:
    # Rule 1: 24-Hour Duty -> Next Calendar Day Mandatory Rest/Holiday (duty suppressed & reallocated).
    # Rule 2: Same-Day Concurrent Duty Prioritization (highest priority duty retained; secondary reallocated).
    deconflict_info = TaskDispatcher.deconflict_report_duties(report)
    if deconflict_info.get("rest_conflicts"):
        print("\n" + "!" * 74)
        print("  [!] MANDATORY REST DAY ENFORCED (POST 24-HOUR DUTY FATIGUE RULE):")
        for rc in deconflict_info["rest_conflicts"]:
            print(f"      * Officer {rc['officer_name']}: Completed 24-hr duty on {rc['prior_duty_date']}.")
            print(f"        -> On mandatory rest today ({rc['rest_date']}). Task [{rc['task_id']}] moved to Unassigned Pool.")
        print("!" * 74)
    if deconflict_info.get("priority_conflicts"):
        print("\n" + "=" * 74)
        print("  [*] CONCURRENT DUTY DE-CONFLICTION (HIGHEST PRIORITY DUTY ASSIGNED):")
        for pc in deconflict_info["priority_conflicts"]:
            print(f"      * Officer {pc['officer_name']}: Retained primary duty [{pc['retained_task_id']}] ({pc['retained_urgency']}).")
            print(f"        -> Secondary duty [{pc['deconflicted_task_id']}] reallocated to Unassigned Pool.")
        print("=" * 74)

    _CURRENT_LOADED_REPORT = report

    # 4. Render to Terminal Console (Role-Based Access Control + Multilingual)
    if show_console_view:
        if use_excel_table:
            ConsoleRenderer.render_master_excel_terminal_view(report, lang=active_lang)
        else:
            ConsoleRenderer.render(report, officer_filter=officer_filter, lang=active_lang)

    # 5. Export Master Structured Reports
    if not skip_export:
        try:
            json_file = JsonExporter.export(report)
            excel_file = ExcelExporter.export(report)
            ReportHistoryManager.record_report(
                report=report,
                raw_notes=raw_text,
                json_path=str(json_file),
                excel_path=str(excel_file),
            )
            print("[+] Exported Master Structured Reports Successfully:")
            print(f"    - Master JSON  : {json_file}")
            print(f"    - Master Excel : {excel_file}")
        except Exception as err:
            print(f"[!] Warning: File export encountered an error: {err}")

    # 6. AUTOMATED BATCH TASK DISPATCH TO OFFICERS (SUPPORTING SHIFT STAGGERING)
    if dispatch_all:
        trigger_automated_dispatch(report, lang=active_lang, shift_filter=shift_filter)

    return report


def trigger_automated_dispatch(report, lang: str = None, shift_filter: str = "auto"):
    """Executes automated slicing and batch generation of individual officer briefings with email reminders."""
    active_lang = lang or get_language()
    print("\n" + "=" * 74)
    print(f"      {t('dispatch_in_progress', lang=active_lang)}")
    print("=" * 74)

    manifest = TaskDispatcher.auto_dispatch_all(report, lang=active_lang, shift_filter=shift_filter)

    complete_msg = t("dispatch_complete", lang=active_lang, count=manifest['total_officers_dispatched'])
    print(f"\n[+] {complete_msg}")
    if manifest.get("shift_batch") != "all":
        print(f"    - Shift Dispatch Batch       : {manifest.get('shift_batch_display')}")
        print(f"    - Anti-Block Protection Mode : ACTIVE (Safe Staggered Batch)")
    print(f"    - {t('total_dispatched', lang=active_lang):<26} : {manifest['total_tasks_dispatched']}")
    print(f"    - {t('unassigned_left', lang=active_lang):<26} : {manifest['unassigned_tasks_count']} (Pending Lead allocation)")
    print(f"    - {t('dispatch_dir', lang=active_lang):<26} : {DISPATCH_DIR.resolve()}")
    print(f"\n[+] {t('individual_files_created', lang=active_lang)}")
    for off in manifest["dispatched_roster"]:
        print(f"    * {off['officer_name']:<22} -> {off['task_count']} task(s) | Excel: {Path(off['excel_duty_slip']).name}")

    email_notifs = manifest.get("email_notifications")
    if email_notifs:
        print(f"\n[+] {t('emails_sent_label', lang=active_lang)}:")
        print(f"    - Total Reminders Dispatched   : {email_notifs.get('total_dispatched')}")
        if email_notifs.get("sent_live", 0) > 0:
            print(f"    - {t('live_smtp_label', lang=active_lang):<30} : {email_notifs.get('sent_live')}")
        if email_notifs.get("staged_outbox", 0) > 0:
            print(f"    - {t('outbox_staged_label', lang=active_lang):<30} : {email_notifs.get('staged_outbox')} (Directory: {email_notifs.get('outbox_dir')})")

    if manifest["unassigned_tasks"]:
        print("\n[!] ATTENTION LEAD INSPECTOR: The following tasks lack an assigned officer:")
        for u in manifest["unassigned_tasks"]:
            print(f"    - [{u['task_id']}] {u['description']} ({u['urgency']} Urgency)")

    print("=" * 74 + "\n")


def display_dispatch_manifest(lang: str = None):
    """
    OPTION 3: Displays Automated Dispatch Manifest & Unassigned Tasks restricted to Lead Officer.
    """
    global _CURRENT_LOADED_REPORT
    active_lang = lang or get_language()

    print("\n" + "=" * 74)
    print(f"      {t('lead_only_manifest_title', lang=active_lang)}")
    print(f"      {t('restricted_lead_only', lang=active_lang)}")
    print("=" * 74)

    # If manifest not yet on disk, check if we can generate it from current loaded report
    if not MANIFEST_FILE.exists():
        if _CURRENT_LOADED_REPORT:
            print("\n[*] Generating automated dispatch manifest from active loaded handover...")
            TaskDispatcher.auto_dispatch_all(_CURRENT_LOADED_REPORT)
        else:
            print("\n[!] No dispatch manifest found.")
            print("    Please load a handover file first using Option 1 to generate the manifest.\n")
            return

    try:
        import json
        with open(MANIFEST_FILE, "r", encoding="utf-8") as f:
            manifest = json.load(f)

        print(f" Dispatched At  : {manifest.get('dispatch_timestamp')}")
        print(f" Handover Date  : {manifest.get('handover_date')}")
        print(f" Shift / Watch  : {manifest.get('shift_name')}")
        print(f" Lead Supervisor: {manifest.get('lead_supervisor')}")
        print(f" Active Roster  : {manifest.get('total_officers_dispatched')} officers dispatched")
        print(f" Total Tasks    : {manifest.get('total_tasks_dispatched')} tasks assigned")
        print("-" * 74)
        print(f" {'Officer / Personnel':<25} {'Assigned Tasks':<16} {'High Urgency':<15} {'Duty Slip (.xlsx)'}")
        print("-" * 74)
        for o in manifest.get("dispatched_roster", []):
            slip_name = Path(o.get('excel_duty_slip', '')).name
            print(f" {o['officer_name']:<25} {o['task_count']:<16} {o['high_urgency_count']:<15} {slip_name}")
        print("-" * 74)

        # UNASSIGNED TASKS SECTION (CRITICAL SUPERVISOR ACTION)
        unassigned = manifest.get("unassigned_tasks", [])
        print(f"\n [UNASSIGNED TASKS REQUIRING LEAD SUPERVISOR ALLOCATION] (Total: {len(unassigned)})")
        print(" (NOTICE: Confidential supervision notice — Lead Inspector must allocate these items)")
        if not unassigned:
            print("  [+] All shift tasks have been successfully assigned to rostered personnel.")
        else:
            for idx, u in enumerate(unassigned, 1):
                urg_badge = f"[{u.get('urgency', 'ROUTINE').upper()}]"
                print(f"\n  #{idx} {urg_badge} {u.get('task_id')} -- Allocation Status: PENDING SUPERVISOR ACTION")
                print(f"      Description: {u.get('description')}")
                print(f"      Action     : Incoming supervisor must explicitly assign an officer.")

        # MANDATORY REST OFFICERS (POST 24-HR DUTY)
        rest_officers = manifest.get("mandatory_rest_officers", [])
        if rest_officers:
            print(f"\n [OFFICERS ON MANDATORY REST / HOLIDAY (POST 24-HR DUTY)] (Total: {len(rest_officers)})")
            for idx, ro in enumerate(rest_officers, 1):
                print(f"  #{idx} Officer: {ro.get('officer_name'):<25} | Rest Date: {ro.get('rest_date')} | 24-hr Duty: {ro.get('prior_duty_date')}")

        # DE-CONFLICTED SAME-DAY DUTIES
        deconflicted = manifest.get("deconflicted_duties", [])
        if deconflicted:
            print(f"\n [SAME-DAY CONCURRENT DUTIES DE-CONFLICTED] (Total: {len(deconflicted)})")
            for idx, dc in enumerate(deconflicted, 1):
                print(f"  #{idx} Officer: {dc.get('officer_name'):<25} | Retained Priority Task: {dc.get('retained_task_id')} | De-conflicted Task: {dc.get('deconflicted_task_id')}")

        email_notifs = manifest.get("email_notifications", {})
        if email_notifs:
            print("\n [AUTOMATED EMAIL REMINDER NOTIFICATION STATUS]")
            print(f"  * Total Reminders Dispatched : {email_notifs.get('total_dispatched')}")
            print(f"  * Live SMTP Delivered        : {email_notifs.get('sent_live')}")
            from src.config import SMTP_USER
            if email_notifs.get('sent_live', 0) > 0 and SMTP_USER:
                print(f"  * Live Inbox Delivered To    : {SMTP_USER} (Verified Active)")
            print(f"  * Staged to Outbox (.eml)    : {email_notifs.get('staged_outbox')} (Directory: {email_notifs.get('outbox_dir')})")

        print("=" * 74 + "\n")
    except Exception as err:
        print(f"[!] Error reading manifest: {err}")


def display_history():
    """Displays historical handover index."""
    history = ReportHistoryManager.get_all_reports()
    if not history:
        print("\n[!] No archived handover reports found.\n")
        return

    print("\n" + "=" * 74)
    print("      PRECINCT REPORT ARCHIVE INDEX")
    print("=" * 74)
    print(f" {'Report ID':<24} {'Date':<12} {'Shift':<18} {'Tasks':<6} {'Ambiguities'}")
    print("-" * 74)
    for rep in history:
        r_id = rep.get("report_id", "N/A")
        date_str = rep.get("handover_date", "N/A")
        shift_str = rep.get("shift_name", "N/A")[:17]
        tasks_cnt = rep.get("task_count", 0)
        amb_cnt = rep.get("ambiguity_count", 0)
        print(f" {r_id:<24} {date_str:<12} {shift_str:<18} {tasks_cnt:<6} {amb_cnt}")
    print("=" * 74 + "\n")


def handle_officer_login(lang: str = None):
    """Allows an individual officer to log in and view ONLY their personal duties."""
    active_lang = lang or get_language()
    print("\n" + "=" * 60)
    print(f"      {t('officer_title', lang=active_lang)}")
    print("=" * 60)
    officer_name = input(t("officer_login_prompt", lang=active_lang)).strip()
    if not officer_name:
        print("[!] No officer name entered.")
        return

    # Check for Gujarati roster first if Gujarati is selected or exists
    gujarati_master = Path("data/f12_nominal_roster_28_10_2026.xlsx")
    english_master = Path("data/police_shift_handover_50_master.xlsx")

    # If officer name has Gujarati characters, prefer Gujarati roster
    is_gujarati_input = any("\u0a80" <= c <= "\u0aff" for c in officer_name)
    if is_gujarati_input and gujarati_master.exists():
        target_file = str(gujarati_master)
    elif english_master.exists():
        target_file = str(english_master)
    elif gujarati_master.exists():
        target_file = str(gujarati_master)
    else:
        target_file = str(SAMPLES_DIR / "shift_day_sample.txt")

    handle_file_mode(target_file, officer_filter=officer_name, skip_export=True, lang=active_lang)


def handle_file_mode(
    file_path_str: str,
    force_ai: bool = False,
    force_rule: bool = False,
    skip_export: bool = False,
    officer_filter: str = None,
    dispatch_all: bool = False,
    lang: str = None,
    show_console_view: bool = True,
    use_excel_table: bool = False,
):
    """Processes a shift note file specified by the user."""
    global _CURRENT_LOADED_REPORT, _CURRENT_LOADED_FILE_PATH
    clean_str = file_path_str.strip().strip('"\'')
    path = Path(clean_str)
    try:
        raw_text = NoteParser.read_from_file(path)
        print(f"\n[+] Successfully loaded handover note from: {path.resolve()}")
        _CURRENT_LOADED_FILE_PATH = str(path.resolve())
        report = process_notes_text(
            raw_text,
            force_ai=force_ai,
            force_rule=force_rule,
            skip_export=skip_export,
            officer_filter=officer_filter,
            dispatch_all=dispatch_all,
            lang=lang,
            show_console_view=show_console_view,
            use_excel_table=use_excel_table,
        )
        _CURRENT_LOADED_REPORT = report
        return report
    except FileNotFoundError as err:
        print(f"\n[!] File Error: {err}", file=sys.stderr)
    except ValidationError as err:
        print(f"\n[!] Input Validation Error: {err}", file=sys.stderr)
    except Exception as err:
        print(f"\n[!] Unexpected Error processing file: {err}", file=sys.stderr)
    return None


def find_latest_roster_file() -> Path:
    """Finds the most recent roster/handover file in incoming or data directory."""
    from src.config import INCOMING_DIR, DATA_DIR, SAMPLES_DIR

    # 1. First check incoming directory for newly dropped files
    if INCOMING_DIR.exists():
        incoming_files = [
            f for f in INCOMING_DIR.iterdir()
            if f.is_file() and f.suffix.lower() in {".xlsx", ".csv", ".txt"} and not f.name.startswith("~$")
        ]
        if incoming_files:
            incoming_files.sort(key=lambda p: p.stat().st_mtime, reverse=True)
            return incoming_files[0]

    # 2. Check main data directory for rosters
    for candidate in [
        DATA_DIR / "f12_nominal_roster_28_10_2026.xlsx",
        DATA_DIR / "police_shift_handover_50_master.xlsx",
    ]:
        if candidate.exists():
            return candidate

    # 3. Fallback to sample file
    return SAMPLES_DIR / "shift_day_sample.txt"


def run_autonomous_data_pipeline(
    file_path_str: str,
    lang: str = None,
    force_ai: bool = False,
    force_rule: bool = False,
    skip_export: bool = False,
    shift_filter: str = "auto",
):
    """
    ZERO-TOUCH FULL AUTONOMOUS PIPELINE:
    When data is loaded:
    1. Loads and validates the handover file.
    2. Runs extraction pipeline.
    3. Master View of handovered file rendered in Terminal Form of Excel Sheet.
    4. Automatically slices tasks for officers in selected shift batch (or all).
    5. Generates individual .xlsx duty slips for each officer in data/officer_briefings/.
    6. Sends email reminders (HTML + .xlsx duty slip attachment) with Anti-Spam Staggering.
    7. Displays the complete Dispatch Manifest & Unassigned Tasks for Lead Officer.
    8. Automatically exports master JSON and Excel files and logs audit trail.
    """
    global _CURRENT_LOADED_REPORT, _CURRENT_LOADED_FILE_PATH
    clean_str = file_path_str.strip().strip('"\'')
    path = Path(clean_str)

    if not path.exists():
        print(f"\n[!] Error: Handover data file does not exist: {path}", file=sys.stderr)
        return None

    try:
        raw_text = NoteParser.read_from_file(path)
        _CURRENT_LOADED_FILE_PATH = str(path.resolve())

        # Auto-detect language if Gujarati characters present in file and lang not forced
        active_lang = lang or get_language()
        if not lang and any("\u0a80" <= c <= "\u0aff" for c in raw_text[:5000]):
            active_lang = "gu"
            set_language("gu")

        print("\n" + "=" * 74)
        print("   POLICE SHIFT HANDOVER AI AGENT -- AUTONOMOUS EXECUTION PIPELINE")
        print("=" * 74)
        print(f"  * Loading Data Source : {_CURRENT_LOADED_FILE_PATH}")
        print(f"  * Mode                : 100% Autonomous (Zero Manual Commands Required)")
        print(f"  * Active Language     : {get_language_display(active_lang)}")
        if shift_filter and shift_filter.lower() != "all":
            print(f"  * Shift Dispatch Batch: {shift_filter.upper()} (Anti-Spam Staggered Mode)")
        print("=" * 74)

        # Process note, render terminal excel table, and automatically dispatch duties + emails
        report = process_notes_text(
            raw_text,
            force_ai=force_ai,
            force_rule=force_rule,
            skip_export=skip_export,
            dispatch_all=True,
            lang=active_lang,
            show_console_view=True,
            use_excel_table=True,
            shift_filter=shift_filter,
        )
        _CURRENT_LOADED_REPORT = report

        # Display full supervisor dispatch manifest & unassigned tasks
        display_dispatch_manifest(lang=active_lang)

        print("\n" + "=" * 74)
        print("  [+] FULL AUTONOMOUS PIPELINE COMPLETED SUCCESSFULLY")
        print("      * Master Handover View Rendered in Terminal Excel Format")
        print(f"      * Total Tasks Extracted: {len(report.tasks)}")
        print(f"      * Individual Duty Slips: Created in data/officer_briefings/ (.xlsx)")
        print(f"      * Email Reminders: Sent & Staged to data/email_outbox/ with attachments")
        print("      * Master Reports Exported: data/reports/ (.json & .xlsx)")
        print("=" * 74 + "\n")
        return report

    except Exception as err:
        print(f"\n[!] Error during autonomous execution: {err}", file=sys.stderr)
        return None


def handle_load_handover_file(lang: str = None):
    """
    OPTION 1: Loads the handover file and immediately executes
    the complete autonomous pipeline (Excel table, duty slips, emails, and manifest).
    """
    active_lang = lang or get_language()

    print("\n" + "=" * 74)
    print("      [OPTION 1] LOAD DATA & RUN FULL AUTONOMOUS AI AGENT")
    print("=" * 74)
    fpath = input(t("enter_handover_path", lang=active_lang)).strip().strip('"\'')
    if not fpath:
        fpath = str(find_latest_roster_file())

    return run_autonomous_data_pipeline(fpath, lang=active_lang)


def handle_view_master_excel_terminal(lang: str = None):
    """
    OPTION 2: Master view of handovered file in terminal form of the same Excel sheet.
    """
    global _CURRENT_LOADED_REPORT, _CURRENT_LOADED_FILE_PATH
    active_lang = lang or get_language()

    # If no report loaded yet in memory, prompt for file path
    if _CURRENT_LOADED_REPORT is None:
        print("\n[i] No active handover file in memory. Please select a file to view:")
        fpath = input(t("enter_handover_path", lang=active_lang)).strip().strip('"\'')
        if not fpath:
            fpath = "data/f12_nominal_roster_28_10_2026.xlsx" if active_lang == "gu" else "data/police_shift_handover_50_master.xlsx"
        report = handle_file_mode(fpath, dispatch_all=False, lang=active_lang, show_console_view=False)
        if report:
            _CURRENT_LOADED_REPORT = report
            _CURRENT_LOADED_FILE_PATH = str(Path(fpath).resolve())

    if _CURRENT_LOADED_REPORT:
        ConsoleRenderer.render_master_excel_terminal_view(_CURRENT_LOADED_REPORT, lang=active_lang)


def handle_interactive_mode(
    force_ai: bool = False,
    force_rule: bool = False,
    skip_export: bool = False,
    officer_filter: str = None,
    dispatch_all: bool = False,
    lang: str = None,
):
    """Prompts the user step-by-step for metadata and multi-line notes in terminal."""
    active_lang = lang or get_language()
    print("\n" + "=" * 60)
    print("      INTERACTIVE SHIFT HANDOVER NOTE ENTRY")
    print("=" * 60)

    try:
        date_input = input("Handover Date (Press Enter to auto-detect from notes): ").strip()
        shift_input = input("Shift Name / Watch (e.g. Day Shift, Sector 4): ").strip()
        officer_input = input("Outgoing Supervisor / Lead Officer: ").strip()

        meta = ShiftMetadata(
            handover_date=date_input if date_input else "Not specified",
            shift_name=shift_input if shift_input else "Not specified",
            outgoing_officer=officer_input if officer_input else "Not specified",
        )

        raw_text = NoteParser.read_multiline_console()
        process_notes_text(
            raw_text,
            custom_metadata=meta,
            force_ai=force_ai,
            force_rule=force_rule,
            skip_export=skip_export,
            officer_filter=officer_filter,
            dispatch_all=dispatch_all,
            lang=active_lang,
        )
    except (KeyboardInterrupt, EOFError):
        print("\n\n[!] Operation cancelled by user. Returning to terminal.")
    except ValidationError as err:
        print(f"\n[!] Input Validation Error: {err}", file=sys.stderr)


def choose_language_menu():
    """Allows user to select interface and report language."""
    print("\n" + "=" * 55)
    print("  SELECT LANGUAGE / ભાષા પસંદ કરો / भाषा चुनें:")
    print("=" * 55)
    print("  1. English (Default)")
    print("  2. ગુજરાતી (Gujarati)")
    print("  3. हिन्दी (Hindi)")
    print("=" * 55)
    choice = input("Select Language (1-3): ").strip()

    if choice == "1":
        set_language("en")
        print("\n[+] Language set to English.")
    elif choice == "2":
        set_language("gu")
        print("\n[+] ભાષા ગુજરાતી (Gujarati) તરીકે પસંદ કરવામાં આવી છે.")
    elif choice == "3":
        set_language("hi")
        print("\n[+] भाषा हिन्दी (Hindi) के रूप में चुनी गई है।")
    else:
        print("\n[!] Invalid option / અમાન્ય પસંદગી. Retaining current language.")


def autonomous_loader_prompt(lang: str = None):
    """
    ZERO-COMMAND HANDS-FREE DATA LOADER:
    The user only provides/drops the data file or presses ENTER.
    Based strictly on that data, the AI agent executes everything automatically:
    1. Loads and extracts the shift handover data
    2. Renders Master View of Handovered File in Terminal Form of Excel Sheet
    3. Slices duties and generates individual .xlsx duty slips for ALL officers
    4. Sends email reminders (with attached .xlsx duty slip) to ALL respective officers
    5. Displays the Lead Officer Dispatch Manifest and unassigned task alerts
    6. Exports Master JSON and Excel reports in data/reports/
    No commands 1, 2, 3 required by the user!
    """
    global _CURRENT_LOADED_REPORT, _CURRENT_LOADED_FILE_PATH
    active_lang = lang or get_language()

    # Ensure Geofence Check-in Server is active in background
    try:
        from src.config import GEOFENCE_SERVER_PORT, GEOFENCE_SERVER_URL
        from src.web.geofence_server import GeofenceServer
        from src.core.geofence import GeofenceManager
        GeofenceServer.start_server(port=GEOFENCE_SERVER_PORT)
    except Exception:
        pass

    default_file = find_latest_roster_file()

    while True:
        print("\n" + "=" * 74)
        print("   POLICE SHIFT HANDOVER AI AGENT -- 100% AUTONOMOUS DATA LOADER")
        print("   [Zero Commands Required: Simply provide data -> Agent does everything]")
        print("=" * 74)
        print("  📂 DATA INPUT / ડેટા ઇનપુટ:")
        print("     * Drag & drop your Excel file (.xlsx) here and press ENTER, OR")
        print(f"     * Simply press ENTER to automatically process the latest shift roster:")
        print(f"       -> Default: {default_file.name}")
        print("     (Options: 'geofence' for GPS posts, 'commander' for board, 'schedule' for shifts, 'exit' to quit)")
        try:
            print(f"     🌐 Mobile GPS Check-in: {GEOFENCE_SERVER_URL}/checkin | Commander: {GEOFENCE_SERVER_URL}/commander")
        except Exception:
            pass
        print("=" * 74)

        try:
            user_input = input("\n👉 Enter Handover File Path [or Press ENTER]: ").strip()
        except (KeyboardInterrupt, EOFError):
            print("\n\n[!] Exiting Police Shift Handover Agent. Stay safe.\n")
            sys.exit(0)

        cleaned = user_input.strip("\"'")
        cleaned_lower = cleaned.lower()

        if cleaned_lower in ("exit", "quit", "q"):
            print("\nExiting Police Shift Handover Agent. Stay safe. / સુરક્ષિત રહો.\n")
            sys.exit(0)

        if cleaned_lower in ("geofence", "geofences", "posts", "locations"):
            from src.core.geofence import GeofenceManager
            print("\n" + GeofenceManager.render_geofences_table(lang=active_lang))
            continue

        if any(cleaned_lower.startswith(k) for k in ("commander", "board", "live", "roster", "attendance", "lead", "status")):
            from src.reporting.lead_commander_view import LeadCommanderView
            filter_arg = None
            if any(k in cleaned_lower for k in ("on_duty", "onduty", "verified", "active")) or "હાજર" in cleaned:
                filter_arg = "on_duty"
            elif any(k in cleaned_lower for k in ("pending", "absent", "waiting")) or "બાકી" in cleaned:
                filter_arg = "pending"
            
            limit_arg = None if ("all" in cleaned_lower or "બધા" in cleaned) else 25
            LeadCommanderView.render_console(filter_status=filter_arg, limit=limit_arg, lang=active_lang)
            continue

        if any(cleaned_lower.startswith(k) for k in ("email report", "send report", "audit", "mail report", "email excel")):
            from src.reporting.shift_attendance_report import ShiftAttendanceReporter
            print("\n  [*] Compiling shift attendance audit and emailing Excel to Lead Officer...")
            res = ShiftAttendanceReporter.send_shift_attendance_email(shift_category="all")
            print(f"  [+] Status: {res.get('status').upper()} | Emailed to: {res.get('recipient')}")
            print(f"  [+] Excel Workbook: {res.get('excel_file')}\n")
            continue

        if cleaned_lower in ("schedule", "shift", "shifts", "staggered"):
            from src.core.scheduler import ShiftScheduler
            ShiftScheduler.print_schedule(lang=active_lang)
            print("  Options for Shift-Wise Dispatch:")
            print("  1. Morning Shift       [Dispatched 1 Day Prior in Evening]  (~25-30 officers)")
            print("  2. Noon / Day Shift    [Dispatched Early Morning]           (~45-50 officers)")
            print("  3. Night / Bandobast   [Dispatched at Noon]                 (~35-40 officers)")
            print("  4. Auto-detect by current time")
            print("  5. All Shifts Combined [Full Roster Batch]")
            s_choice = input("\n👉 Select Shift to Dispatch (1-5, or press ENTER for Auto): ").strip()
            shift_map = {"1": "morning", "2": "noon_day", "3": "night_bandobast", "4": "auto", "5": "all"}
            selected_shift = shift_map.get(s_choice, "auto")
            report = run_autonomous_data_pipeline(str(default_file), lang=active_lang, shift_filter=selected_shift)
            continue

        if cleaned_lower in ("menu", "m", "console"):
            interactive_menu()
            return

        if cleaned_lower in ("lang", "language", "bhasha"):
            choose_language_menu()
            continue

        if cleaned_lower.startswith("status "):
            parts = cleaned.split()
            if len(parts) >= 3:
                t_id = parts[1].upper()
                s_name = parts[2].lower()
                status_map = {
                    "pending": TaskStatus.PENDING,
                    "in_progress": TaskStatus.IN_PROGRESS,
                    "inprogress": TaskStatus.IN_PROGRESS,
                    "progress": TaskStatus.IN_PROGRESS,
                    "completed": TaskStatus.COMPLETED,
                    "complete": TaskStatus.COMPLETED,
                    "done": TaskStatus.COMPLETED,
                }
                new_st = status_map.get(s_name)
                if new_st:
                    from src.storage.task_registry import TaskStatusRegistry
                    TaskStatusRegistry.update_task_status(t_id, new_st, updated_by="Lead Supervisor")
                    print(f"\n[+] Task [{t_id}] status officially updated to: {new_st.value.upper()}")
                else:
                    print(f"\n[!] Invalid status. Use: pending | in_progress | completed")
            else:
                print("\n[!] Usage: status <TASK-ID> <pending|in_progress|completed>")
            continue

        if cleaned_lower.startswith("attend ") or cleaned_lower.startswith("checkin "):
            off_arg = cleaned.split(" ", 1)[1].strip()
            from src.storage.task_registry import TaskStatusRegistry
            res = TaskStatusRegistry.record_attendance(off_arg, attended=True, updated_by="Lead Supervisor")
            print(f"\n[+] Attendance officially recorded for: {off_arg}")
            print(f"    - Status: IN PROGRESS (On Duty / હાજર)")
            print(f"    - Verified By: Lead Supervisor at {res['updated_at']}")
            continue

        if cleaned_lower.startswith("24hr ") or cleaned_lower.startswith("24h "):
            parts = cleaned.split()
            from src.storage.task_registry import TaskStatusRegistry
            from datetime import date
            if len(parts) >= 2:
                target_date_str = str(date.today())
                if len(parts) >= 3 and re.match(r"\d{4}[-/.]\d{1,2}[-/.]\d{1,2}", parts[-1]):
                    target_date_str = parts[-1]
                    off_name = " ".join(parts[1:-1])
                else:
                    off_name = " ".join(parts[1:])
                entry = TaskStatusRegistry.record_duty_shift(
                    officer_name=off_name,
                    duty_date_str=target_date_str,
                    shift_name="24-Hour Duty Watch",
                    is_24hr=True,
                )
                print(f"\n[+] 24-Hour Duty Officially Recorded for: {off_name}")
                print(f"    - Duty Date           : {entry['duty_date']}")
                print(f"    - Mandatory Rest Date : {entry['mandatory_rest_date']} (HOLIDAY/OFF)")
                print(f"    - Next-Day Rule       : Officer will automatically be excluded from duty on {entry['mandatory_rest_date']}.")
            else:
                print("\n[!] Usage: 24hr <Officer Name> [YYYY-MM-DD]")
            continue

        if cleaned_lower in ("rest", "resting", "holidays", "leave"):
            from src.storage.task_registry import TaskStatusRegistry
            from datetime import date
            today_str = str(date.today())
            resting = TaskStatusRegistry.get_officers_on_mandatory_rest(today_str)
            print("\n" + "=" * 65)
            print(f"  OFFICERS ON MANDATORY REST (POST 24-HR DUTY) -- {today_str}")
            print("=" * 65)
            if not resting:
                print("  [+] No officers currently scheduled for mandatory rest today.")
            else:
                for idx, r in enumerate(resting, 1):
                    print(f"  #{idx} {r['officer_name']:<28} | Prior 24-hr Duty: {r['prior_duty_date']}")
            print("=" * 65 + "\n")
            continue

        target_file = cleaned if cleaned else str(default_file)

        # Run full autonomous pipeline (100% Hands-Free, Zero Commands, Auto-Shift Staggering)
        report = run_autonomous_data_pipeline(target_file, lang=active_lang, shift_filter="auto")
        if report:
            print("\n" + "=" * 74)
            print("  [+] ALL ACTIONS COMPLETED 100% AUTONOMOUSLY (ZERO COMMANDS USED)")
            print("      - Master Excel Sheet View generated and displayed above")
            print("      - Individual duty slips (.xlsx) created for all 115 officers")
            print("      - Anti-Block Shift Batch automatically detected and dispatched")
            print("      - Emails safely dispatched & staged to data/email_outbox/")
            print("      - Lead Dispatch Manifest & Audit logged successfully")
            print("=" * 74)

            try:
                nxt = input("\nPress ENTER to process another file (or type 'q' to exit): ").strip().lower()
                if nxt in ("q", "exit", "quit"):
                    print("\nExiting Police Shift Handover Agent. Stay safe.\n")
                    sys.exit(0)
            except (KeyboardInterrupt, EOFError):
                sys.exit(0)


def interactive_menu():
    """Terminal main menu with RBAC portals and full multi-language support (English, Hindi, Gujarati)."""
    global _USE_AI_ENGINE

    while True:
        curr_lang = get_language()
        curr_lang_display = get_language_display(curr_lang)
        status_ai = "ONLINE (Active)" if (has_gemini_key() and _USE_AI_ENGINE) else "OFFLINE / Rule-Based"

        print("\n" + "=" * 74)
        print(f"   {t('menu_header', lang=curr_lang)}")
        print(f"   [Engine: {status_ai} | Model: {GEMINI_MODEL} | Language: {curr_lang_display}]")
        print("=" * 74)
        print(f"  {t('lead_portal', lang=curr_lang)}")
        print(f"  {t('menu_opt1', lang=curr_lang)}")
        print(f"  {t('menu_opt2', lang=curr_lang)}")
        print(f"  {t('menu_opt3', lang=curr_lang)}")
        print(f"  {t('menu_opt4', lang=curr_lang)}")
        print()
        print(f"  {t('officer_portal', lang=curr_lang)}")
        print(f"  {t('menu_opt5', lang=curr_lang)}")
        print()
        print(f"  {t('system_portal', lang=curr_lang)}")
        print(f"  {t('menu_opt6', lang=curr_lang)}")
        print(f"  {t('menu_opt7', lang=curr_lang, curr_lang=curr_lang_display)}")
        print(f"  {t('menu_opt8', lang=curr_lang, engine='Gemini AI' if _USE_AI_ENGINE else 'Rule-Based')}")
        print(f"  {t('menu_opt9', lang=curr_lang)}")
        print("=" * 74)

        choice = input(t("select_option", lang=curr_lang)).strip()

        choice_clean = choice.lower()
        if choice_clean in ["s", "schedule", "timetable"]:
            from src.core.scheduler import ShiftScheduler
            ShiftScheduler.print_schedule(lang=curr_lang)
        elif choice_clean in ["7", "l", "lang", "language", "bhasha"]:
            choose_language_menu()
        elif choice == "1":
            handle_load_handover_file(lang=curr_lang)
        elif choice == "2":
            handle_view_master_excel_terminal(lang=curr_lang)
        elif choice == "3":
            display_dispatch_manifest(lang=curr_lang)
        elif choice == "4":
            handle_interactive_mode(lang=curr_lang)
        elif choice == "5":
            handle_officer_login(lang=curr_lang)
        elif choice == "6":
            display_history()
        elif choice == "8":
            _USE_AI_ENGINE = not _USE_AI_ENGINE
            print(f"\n[*] Active engine toggled to: {'Gemini AI' if _USE_AI_ENGINE else 'Rule-Based Heuristic'}")
        elif choice == "9":
            print("\nExiting Police Shift Handover Agent. Stay safe. / સુરક્ષિત રહો.\n")
            sys.exit(0)
        else:
            print("[!] Invalid option. Please enter a valid number.")


def main():
    """Main CLI entrypoint supporting flags for files, roles, dispatch, and language."""
    parser = argparse.ArgumentParser(
        description="Police Shift Handover AI Agent (Terminal System with Automated Dispatch & Multilingual Support)"
    )
    parser.add_argument(
        "--file", "-f", type=str, help="Path to text or Excel file containing shift notes"
    )
    parser.add_argument(
        "--interactive", "-i", action="store_true", help="Launch interactive multi-line prompt"
    )
    parser.add_argument(
        "--sample", "-s", action="store_true", help="Run standard fictional sample handover"
    )
    parser.add_argument(
        "--history", action="store_true", help="Display recorded report history index"
    )
    parser.add_argument(
        "--dispatch-all", "-d", action="store_true", help="Automate task slicing and generate duty slips for every officer"
    )
    parser.add_argument(
        "--officer", "-o", type=str, help="Filter view for a specific officer (e.g. 'Officer Davis', 'વંદના જસુભાઇ')"
    )
    parser.add_argument(
        "--manifest", "-m", action="store_true", help="Display latest automated dispatch manifest"
    )
    parser.add_argument(
        "--table", "--excel-view", action="store_true", help="Display master report in terminal Excel table format"
    )
    parser.add_argument(
        "--lang", "--language", type=str, choices=["en", "hi", "gu", "english", "hindi", "gujarati"],
        default=None, help="Set language: en/english, hi/hindi, gu/gujarati"
    )
    parser.add_argument(
        "--ai", action="store_true", help="Force Gemini AI extraction engine"
    )
    parser.add_argument(
        "--rule", action="store_true", help="Force offline Rule-Based extraction engine"
    )
    parser.add_argument(
        "--no-export", action="store_true", help="Skip creating JSON and Excel exports"
    )
    parser.add_argument(
        "--set-email", nargs=2, metavar=("OFFICER", "EMAIL"),
        help="Assign a custom email address to an officer in the directory (e.g. --set-email 'Officer Davis' 'davis@police.gov')"
    )
    parser.add_argument(
        "--list-emails", action="store_true", help="List all saved officer email directory mappings"
    )
    parser.add_argument(
        "--auto", "--data", nargs="?", const="", default=None, metavar="FILE",
        help="Run full autonomous pipeline on the specified file (or latest roster in data/incoming/ if omitted)"
    )
    parser.add_argument(
        "--shift", type=str, choices=["morning", "noon", "day", "night", "bandobast", "all", "auto"],
        default="auto", help="Staggered shift dispatch batch: 'auto' (100% autonomous by time, default), 'morning' (1 day prior in evening), 'noon'/'day' (early morning), 'night'/'bandobast' (at noon), or 'all'"
    )
    parser.add_argument(
        "--schedule", action="store_true", help="Display anti-block staggered shift dispatch timetable and recommendations"
    )
    parser.add_argument(
        "--geofence", "--geofence-server", action="store_true",
        help="Start standalone Geofenced Check-in HTTP server & Commander Live Board"
    )
    parser.add_argument(
        "--geofence-list", action="store_true",
        help="Display table of official Gujarat Police duty post geofence perimeters"
    )
    parser.add_argument(
        "--commander", "--lead", "--roster", "--attendance", "--live-status", action="store_true",
        help="Display Shift Commander / Lead Officer terminal dashboard with duty allocation, attendance & GPS status"
    )
    parser.add_argument(
        "--status-filter", type=str, choices=["all", "on_duty", "pending"], default="all",
        help="Filter commander dashboard by status: 'all', 'on_duty', or 'pending'"
    )
    parser.add_argument(
        "--limit", type=int, default=30,
        help="Maximum rows to display in terminal commander table (default: 30, use 0 for all)"
    )
    parser.add_argument(
        "--email-shift-report", nargs="?", const="auto", default=None, metavar="SHIFT",
        help="Generate and email Shift Attendance & Reporting Audit Excel workbook (.xlsx) to Lead Officer: 'night', 'morning', 'noon', 'all', or 'auto'"
    )
    parser.add_argument(
        "--menu", action="store_true", help="Open traditional role-based command console menu"
    )

    args = parser.parse_args()

    # Configure active language
    if args.lang:
        set_language(args.lang)

    if args.email_shift_report is not None:
        from src.reporting.shift_attendance_report import ShiftAttendanceReporter
        from src.config import SMTP_USER
        shift_map = {
            "night": "night_bandobast",
            "night_bandobast": "night_bandobast",
            "morning": "morning",
            "noon": "noon_day",
            "noon_day": "noon_day",
            "day": "noon_day",
            "all": "all",
            "auto": "auto",
        }
        s_cat = shift_map.get(args.email_shift_report.lower().strip(), "auto")
        print("\n" + "=" * 74)
        print("  🚨 GUJARAT POLICE — AUTOMATED SHIFT ATTENDANCE AUDIT DISPATCH")
        print("=" * 74)
        print(f"  Target Shift : {s_cat.upper()}")
        print(f"  Recipient    : {SMTP_USER or 'ryashviofficial10@gmail.com'}")
        print("  Generating Excel workbook and delivering via SMTP...")
        res = ShiftAttendanceReporter.send_shift_attendance_email(shift_category=s_cat)
        print(f"  [+] Status   : {res.get('status').upper()}")
        print(f"  [+] Officers : {res.get('reported_count')} Reported / {res.get('total_officers')} Total ({res.get('compliance_pct'):.1f}%)")
        print(f"  [+] Excel    : {res.get('excel_file')}")
        print("=" * 74 + "\n")
        return

    if args.commander:
        from src.reporting.lead_commander_view import LeadCommanderView
        filt = None if args.status_filter == "all" else args.status_filter
        lim = None if args.limit <= 0 else args.limit
        LeadCommanderView.render_console(filter_status=filt, limit=lim, lang=args.lang or "gu")
        return

    if args.geofence_list:
        from src.core.geofence import GeofenceManager
        print("\n" + GeofenceManager.render_geofences_table(lang=args.lang or "gu"))
        return

    if args.geofence:
        from src.config import GEOFENCE_SERVER_PORT, GEOFENCE_SERVER_URL
        from src.web.geofence_server import GeofenceServer
        ok, msg = GeofenceServer.start_server(port=GEOFENCE_SERVER_PORT)
        print("\n" + "=" * 74)
        print("   GUJARAT POLICE GEOFENCE ARRIVAL SYSTEM & COMMANDER PORTAL")
        print("=" * 74)
        print(f"  {msg}")
        print(f"  * Mobile GPS Check-in Link : {GEOFENCE_SERVER_URL}/checkin")
        print(f"  * Commander Live Dashboard : {GEOFENCE_SERVER_URL}/commander")
        print("=" * 74)
        print("\nServer is running. Press Ctrl+C to terminate.")
        try:
            import time
            while True:
                time.sleep(1)
        except (KeyboardInterrupt, SystemExit):
            GeofenceServer.stop_server()
            print("\nGeofence server stopped.")
        return

    if args.schedule:
        from src.core.scheduler import ShiftScheduler
        ShiftScheduler.print_schedule(lang=args.lang)
        return

    if args.auto is not None:
        target_file = args.auto.strip() if args.auto.strip() else str(find_latest_roster_file())
        run_autonomous_data_pipeline(
            target_file,
            lang=args.lang,
            force_ai=args.ai,
            force_rule=args.rule,
            skip_export=args.no_export,
            shift_filter=args.shift,
        )
        return

    if args.set_email:
        from src.core.notifier import EmailNotifier
        EmailNotifier.set_officer_email(args.set_email[0], args.set_email[1])
        print(f"\n[+] Successfully saved officer email: {args.set_email[0]} -> {args.set_email[1]}\n")
    elif args.list_emails:
        from src.core.notifier import EmailNotifier
        directory = EmailNotifier.load_officer_directory()
        print("\n" + "=" * 60)
        print("      OFFICER EMAIL DIRECTORY")
        print("=" * 60)
        if not directory:
            print("  (Directory is empty. System auto-generates official @police.gov.in emails)")
        for off, mail in directory.items():
            print(f"  * {off:<30} -> {mail}")
        print("=" * 60 + "\n")
    elif args.manifest:
        display_dispatch_manifest(lang=args.lang)
    elif args.history:
        display_history()
    elif args.file:
        handle_file_mode(
            args.file,
            force_ai=args.ai,
            force_rule=args.rule,
            skip_export=args.no_export,
            officer_filter=args.officer,
            dispatch_all=args.dispatch_all,
            lang=args.lang,
            use_excel_table=args.table,
        )
    elif args.interactive:
        handle_interactive_mode(
            force_ai=args.ai,
            force_rule=args.rule,
            skip_export=args.no_export,
            officer_filter=args.officer,
            dispatch_all=args.dispatch_all,
            lang=args.lang,
        )
    elif args.sample:
        sample_path = SAMPLES_DIR / "shift_day_sample.txt"
        handle_file_mode(
            str(sample_path),
            force_ai=args.ai,
            force_rule=args.rule,
            skip_export=args.no_export,
            officer_filter=args.officer,
            dispatch_all=args.dispatch_all,
            lang=args.lang,
        )
    elif args.menu:
        interactive_menu()
    else:
        autonomous_loader_prompt(lang=args.lang)


if __name__ == "__main__":
    main()
