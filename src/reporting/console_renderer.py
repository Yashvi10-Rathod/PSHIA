"""
Console renderer for displaying structured shift handover reports.
Supports Role-Based Access Control (RBAC) and Multi-Language Localization (English, Hindi, Gujarati).
ALWAYS renders shift rosters and officer duty slips in proper, clean Excel spreadsheet table form in the terminal.
"""

import sys
import textwrap
from typing import List, Optional
from src.core.models import ShiftHandoverReport, UrgencyLevel, TaskStatus
from src.core.i18n import t, get_language, set_language

# Ensure Windows terminal safely encodes Indic scripts (Gujarati, Hindi) without charmap crash
if sys.platform == "win32":
    try:
        if hasattr(sys.stdout, "reconfigure"):
            sys.stdout.reconfigure(encoding="utf-8", errors="replace")
        if hasattr(sys.stderr, "reconfigure"):
            sys.stderr.reconfigure(encoding="utf-8", errors="replace")
    except Exception:
        pass


class ConsoleRenderer:
    """Renders structured reports directly to the command-line console in proper Excel table format."""

    WIDTH = 130

    @classmethod
    def _translate_status(cls, status: TaskStatus, lang: str) -> str:
        if status == TaskStatus.COMPLETED:
            return t("status_completed", lang=lang)
        elif status == TaskStatus.IN_PROGRESS:
            return t("status_in_progress", lang=lang)
        return t("status_pending", lang=lang)

    @classmethod
    def _translate_urgency(cls, urgency: UrgencyLevel, lang: str) -> str:
        if urgency == UrgencyLevel.HIGH:
            return t("urgency_high", lang=lang)
        elif urgency == UrgencyLevel.MEDIUM:
            return t("urgency_medium", lang=lang)
        return t("urgency_routine", lang=lang)

    @classmethod
    def _print_excel_grid(cls, headers: List[str], rows: List[List[str]], widths: List[int]) -> None:
        """Prints a clean, aligned ASCII Excel spreadsheet table grid in terminal with multiline cell wrapping."""
        sep = "+-" + "-+-".join("-" * w for w in widths) + "-+"

        def _print_row(cells):
            wrapped = [textwrap.wrap(str(c), w) or [""] for c, w in zip(cells, widths)]
            max_lines = max(len(w) for w in wrapped)
            for line_idx in range(max_lines):
                line_parts = []
                for col_idx, w in enumerate(widths):
                    txt = wrapped[col_idx][line_idx] if line_idx < len(wrapped[col_idx]) else ""
                    pad = " " * max(0, w - len(txt))
                    line_parts.append(txt + pad)
                print("| " + " | ".join(line_parts) + " |")

        print(sep)
        _print_row(headers)
        print(sep)
        for row in rows:
            _print_row(row)
            print(sep)

    @classmethod
    def render(cls, report: ShiftHandoverReport, officer_filter: Optional[str] = None, lang: Optional[str] = None) -> None:
        """
        Renders report according to viewer role and selected language:
        If officer_filter is provided -> renders individual officer briefing in Excel form.
        Otherwise -> renders master lead supervisor report in Excel form.
        """
        active_lang = lang or get_language()
        if officer_filter and officer_filter.strip().lower() not in ["lead", "supervisor", "all"]:
            cls.render_officer_task_view(report, officer_filter.strip(), lang=active_lang)
        else:
            cls.render_master_excel_terminal_view(report, lang=active_lang)

    @classmethod
    def render_lead_supervisor_view(cls, report: ShiftHandoverReport, lang: Optional[str] = None) -> None:
        """
        SUPERVISOR VIEW (Lead Inspector / Shift Lead):
        Always renders in proper Excel spreadsheet format in terminal.
        """
        cls.render_master_excel_terminal_view(report, lang=lang)

    @classmethod
    def render_master_excel_terminal_view(cls, report: ShiftHandoverReport, lang: Optional[str] = None) -> None:
        """
        MASTER TERMINAL EXCEL VIEW:
        Renders the complete handover report in a structured spreadsheet/table format
        matching the master Excel workbook (.xlsx) across all languages.
        """
        target_lang = lang or get_language()
        table_width = cls.WIDTH

        print()
        print("=" * table_width)
        print(f"    {t('terminal_excel_title', lang=target_lang)}")
        print(f"    {t('master_role_subtitle', lang=target_lang)}")
        print("=" * table_width)

        # Administrative Metadata
        print(f" {t('report_id', lang=target_lang):<15} : {report.report_id}")
        print(f" {t('generated_at', lang=target_lang):<15} : {report.generated_at}")
        print(f" {t('handover_date', lang=target_lang):<15} : {report.metadata.handover_date}")
        print(f" {t('shift_watch', lang=target_lang):<15} : {report.metadata.shift_name}")
        print(f" {t('outgoing_lead', lang=target_lang):<15} : {report.metadata.outgoing_officer}")
        print(f" {t('incoming_lead', lang=target_lang):<15} : {report.metadata.incoming_officer}")
        print(f" {t('station_sector', lang=target_lang):<15} : {report.metadata.station_precinct}")
        print("-" * table_width)

        # Executive Summary
        print(f" {t('executive_summary_title', lang=target_lang)}")
        print(f" {report.summary}")
        print("-" * table_width)

        # Tabular Excel View of Action Items & Personnel Allocation
        print(f" {t('excel_worksheet_label', lang=target_lang)} (Total: {len(report.tasks)} tasks)")
        
        widths = [9, 11, 12, 45, 22, 17]
        headers = [
            t("table_task_id", lang=target_lang),
            t("table_urgency", lang=target_lang),
            t("table_status", lang=target_lang),
            t("table_desc", lang=target_lang),
            t("table_assigned", lang=target_lang),
            t("table_deadline", lang=target_lang),
        ]

        if not report.tasks:
            sep = "+-" + "-+-".join("-" * w for w in widths) + "-+"
            print(sep)
            print(f"| {t('no_tasks_lead', lang=target_lang):<{table_width - 4}} |")
            print(sep)
        else:
            rows = [
                [
                    task.task_id,
                    cls._translate_urgency(task.urgency, target_lang),
                    cls._translate_status(task.status, target_lang),
                    task.description,
                    task.assigned_to,
                    task.deadline,
                ]
                for task in report.tasks
            ]
            cls._print_excel_grid(headers, rows, widths)

        # Supervisor Ambiguity & Operational Alerts (Only visible to Lead)
        print()
        print(f" {t('supervisor_alerts_title', lang=target_lang)} (Total: {len(report.ambiguities)})")
        print(t("confidential_alert_notice", lang=target_lang))
        if not report.ambiguities:
            print(t("no_alerts", lang=target_lang))
        else:
            for idx, flag in enumerate(report.ambiguities, 1):
                print(f"\n  ! {t('alert_label', lang=target_lang)} #{idx} [{flag.issue_type}]")
                print(f"    {t('detail_label', lang=target_lang):<15} : {flag.detail}")
                print(f"    {t('recommendation_label', lang=target_lang):<15} : {flag.recommendation}")

        print("-" * table_width)

        # Mandatory Human Verification Notice
        print(f" {t('lead_signoff_title', lang=target_lang)}")
        print(t("lead_signoff_notice", lang=target_lang))
        print()
        print(f"  {t('verification_status', lang=target_lang)} : {report.verified_by}")
        print(t("lead_signature_line", lang=target_lang))
        print("=" * table_width)
        print()

    @classmethod
    def render_officer_task_view(cls, report: ShiftHandoverReport, officer_name: str, lang: Optional[str] = None) -> None:
        """
        FIELD OFFICER VIEW (Respective Officer / Personnel):
        Always renders in proper Excel spreadsheet format in terminal.
        Displays ONLY tasks assigned to the specific officer in the selected language.
        Hides administrative ambiguity alerts and other officers' duties.
        """
        target_lang = lang or get_language()
        officer_tasks = report.get_tasks_for_officer(officer_name)
        table_width = cls.WIDTH

        print()
        print("=" * table_width)
        print(f"      {t('officer_title', lang=target_lang)}")
        print(f"      {t('officer_role_subtitle', lang=target_lang)}")
        print("=" * table_width)
        print(f" {t('officer_name_label', lang=target_lang):<19} : {officer_name}")
        print(f" {t('handover_date', lang=target_lang):<19} : {report.metadata.handover_date}")
        print(f" {t('shift_watch', lang=target_lang):<19} : {report.metadata.shift_name}")
        print(f" {t('supervising_lead', lang=target_lang):<19} : {report.metadata.outgoing_officer}")
        print(f" {t('station_sector', lang=target_lang):<19} : {report.metadata.station_precinct}")
        print("-" * table_width)

        print(f" {t('officer_excel_worksheet_label', lang=target_lang)} (Total: {len(officer_tasks)} task(s))")
        if not officer_tasks:
            print(t("no_tasks_officer", lang=target_lang, name=officer_name))
        else:
            widths = [9, 11, 12, 60, 20]
            headers = [
                t("table_task_id", lang=target_lang),
                t("table_urgency", lang=target_lang),
                t("table_status", lang=target_lang),
                t("table_officer_duty", lang=target_lang),
                t("table_due_by", lang=target_lang),
            ]
            rows = [
                [
                    task.task_id,
                    cls._translate_urgency(task.urgency, target_lang),
                    cls._translate_status(task.status, target_lang),
                    task.description,
                    task.deadline,
                ]
                for task in officer_tasks
            ]
            cls._print_excel_grid(headers, rows, widths)

        print("-" * table_width)
        print(f" {t('officer_acknowledgment_title', lang=target_lang)}")
        print(t("officer_acknowledgment_text", lang=target_lang))
        print()
        print(t("officer_signature_line", lang=target_lang, name=officer_name))
        print("=" * table_width)
        print()
