"""
Excel Exporter for Police Shift Handover Agent.
Generates multi-sheet styled Excel workbooks (.xlsx) using openpyxl.
Includes summary metrics, action item tables with urgency highlights, and supervisor sign-off blocks.
"""

from pathlib import Path
from typing import Optional

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from src.config import REPORTS_DIR
from src.core.models import ShiftHandoverReport, TaskStatus, UrgencyLevel
from src.core.security import log_audit_event


class ExcelExporter:
    """Produces structured and formatted Excel spreadsheets for police shift handovers."""

    # Color palette
    NAVY_HEADER = "1B365D"
    SLATE_HEADER = "2C3E50"
    AMBER_HEADER = "8A6D3B"
    URGENT_FILL = "FADBD8"    # Soft red for High urgency
    MEDIUM_FILL = "FCF3CF"    # Soft yellow for Medium urgency
    LIGHT_GRAY = "F4F6F6"
    WHITE = "FFFFFF"

    @classmethod
    def export(cls, report: ShiftHandoverReport, output_dir: Optional[Path] = None) -> Path:
        """
        Creates a multi-sheet formatted Excel workbook.
        Returns the resolved Path to the generated .xlsx file.
        """
        dest_dir = output_dir or REPORTS_DIR
        dest_dir.mkdir(parents=True, exist_ok=True)

        filename = f"{report.report_id}.xlsx"
        target_path = dest_dir / filename

        wb = Workbook()

        # Build Sheet 1: Overview
        ws_overview = wb.active
        ws_overview.title = "Overview & Summary"
        cls._build_overview_sheet(ws_overview, report)

        # Build Sheet 2: Tasks
        ws_tasks = wb.create_sheet(title="Action Items & Tasks")
        cls._build_tasks_sheet(ws_tasks, report)

        # Build Sheet 3: Ambiguities
        ws_ambiguities = wb.create_sheet(title="Ambiguities & Alerts")
        cls._build_ambiguities_sheet(ws_ambiguities, report)

        wb.save(target_path)
        log_audit_event("EXCEL_REPORT_EXPORTED", {"report_id": report.report_id, "file_path": str(target_path)})
        return target_path.resolve()

    @classmethod
    def _build_overview_sheet(cls, ws, report: ShiftHandoverReport):
        """Constructs the administrative overview and executive summary sheet."""
        ws.views.sheetView[0].showGridLines = True

        # Main Title Banner
        ws.merge_cells("A1:G1")
        title_cell = ws["A1"]
        title_cell.value = "POLICE DEPARTMENT — ADMINISTRATIVE SHIFT HANDOVER REPORT"
        title_cell.font = Font(name="Calibri", size=14, bold=True, color=cls.WHITE)
        title_cell.fill = PatternFill(start_color=cls.NAVY_HEADER, end_color=cls.NAVY_HEADER, fill_type="solid")
        title_cell.alignment = Alignment(horizontal="center", vertical="center")
        ws.row_dimensions[1].height = 35

        # Metadata Section Header
        ws["A3"] = "SHIFT ADMINISTRATIVE METADATA"
        ws["A3"].font = Font(name="Calibri", size=11, bold=True, color=cls.SLATE_HEADER)

        meta_rows = [
            ("Report ID:", report.report_id, "Generated At:", report.generated_at),
            ("Handover Date:", report.metadata.handover_date, "Shift / Watch:", report.metadata.shift_name),
            ("Outgoing Supervisor:", report.metadata.outgoing_officer, "Incoming Supervisor:", report.metadata.incoming_officer),
            ("Station / Precinct:", report.metadata.station_precinct, "Verification Status:", report.verified_by),
        ]

        thin_border = Border(
            left=Side(style="thin", color="D3D3D3"),
            right=Side(style="thin", color="D3D3D3"),
            top=Side(style="thin", color="D3D3D3"),
            bottom=Side(style="thin", color="D3D3D3"),
        )

        curr_row = 4
        for lbl1, val1, lbl2, val2 in meta_rows:
            ws.cell(row=curr_row, column=1, value=lbl1).font = Font(bold=True)
            ws.cell(row=curr_row, column=2, value=val1)
            ws.cell(row=curr_row, column=4, value=lbl2).font = Font(bold=True)
            ws.cell(row=curr_row, column=5, value=val2)
            for c in [1, 2, 4, 5]:
                ws.cell(row=curr_row, column=c).border = thin_border
            curr_row += 1

        # Summary Metrics
        curr_row += 1
        ws.cell(row=curr_row, column=1, value="KEY METRICS").font = Font(bold=True, color=cls.SLATE_HEADER)
        curr_row += 1

        pending_count = len([t for t in report.tasks if t.status == TaskStatus.PENDING])
        high_urgency = len([t for t in report.tasks if t.urgency == UrgencyLevel.HIGH])

        metrics = [
            ("Total Extracted Tasks", len(report.tasks)),
            ("Pending Tasks", pending_count),
            ("High Urgency Items", high_urgency),
            ("Flagged Ambiguities", len(report.ambiguities)),
        ]

        for col_idx, (m_lbl, m_val) in enumerate(metrics, start=1):
            cell_lbl = ws.cell(row=curr_row, column=col_idx, value=m_lbl)
            cell_lbl.font = Font(size=9, bold=True, color="555555")
            cell_lbl.alignment = Alignment(horizontal="center")
            cell_lbl.fill = PatternFill(start_color=cls.LIGHT_GRAY, end_color=cls.LIGHT_GRAY, fill_type="solid")

            cell_val = ws.cell(row=curr_row + 1, column=col_idx, value=m_val)
            cell_val.font = Font(size=14, bold=True, color="000000")
            cell_val.alignment = Alignment(horizontal="center")
            cell_val.fill = PatternFill(start_color=cls.LIGHT_GRAY, end_color=cls.LIGHT_GRAY, fill_type="solid")

        curr_row += 3

        # Executive Summary Box
        ws.cell(row=curr_row, column=1, value="EXECUTIVE SUMMARY").font = Font(bold=True, color=cls.SLATE_HEADER)
        curr_row += 1
        ws.merge_cells(start_row=curr_row, start_column=1, end_row=curr_row + 3, end_column=7)
        sum_cell = ws.cell(row=curr_row, column=1, value=report.summary)
        sum_cell.alignment = Alignment(wrap_text=True, vertical="top")
        sum_cell.fill = PatternFill(start_color="F9FAFB", end_color="F9FAFB", fill_type="solid")

        curr_row += 5

        # Sign-off box
        ws.cell(row=curr_row, column=1, value="OPERATIONAL SIGN-OFF & HUMAN VERIFICATION").font = Font(bold=True, color=cls.SLATE_HEADER)
        curr_row += 1
        ws.cell(row=curr_row, column=1, value="Incoming Shift Supervisor Signature: ___________________________    Date: ______________").font = Font(italic=True)

        cls._auto_fit_columns(ws)

    @classmethod
    def _build_tasks_sheet(cls, ws, report: ShiftHandoverReport):
        """Constructs the tabular action items sheet with urgency highlights."""
        ws.views.sheetView[0].showGridLines = True

        headers = ["Task ID", "Urgency", "Status", "Description", "Assigned To", "Deadline", "Source Excerpt"]
        ws.row_dimensions[1].height = 25

        for col_idx, header in enumerate(headers, start=1):
            cell = ws.cell(row=1, column=col_idx, value=header)
            cell.font = Font(name="Calibri", bold=True, color=cls.WHITE)
            cell.fill = PatternFill(start_color=cls.SLATE_HEADER, end_color=cls.SLATE_HEADER, fill_type="solid")
            cell.alignment = Alignment(horizontal="center", vertical="center")

        thin_border = Border(
            left=Side(style="thin", color="E0E0E0"),
            right=Side(style="thin", color="E0E0E0"),
            top=Side(style="thin", color="E0E0E0"),
            bottom=Side(style="thin", color="E0E0E0"),
        )

        for row_idx, task in enumerate(report.tasks, start=2):
            ws.cell(row=row_idx, column=1, value=task.task_id).alignment = Alignment(horizontal="center")
            
            urgency_cell = ws.cell(row=row_idx, column=2, value=task.urgency.value)
            urgency_cell.alignment = Alignment(horizontal="center")
            if task.urgency == UrgencyLevel.HIGH:
                urgency_cell.fill = PatternFill(start_color=cls.URGENT_FILL, end_color=cls.URGENT_FILL, fill_type="solid")
                urgency_cell.font = Font(bold=True, color="900C3F")
            elif task.urgency == UrgencyLevel.MEDIUM:
                urgency_cell.fill = PatternFill(start_color=cls.MEDIUM_FILL, end_color=cls.MEDIUM_FILL, fill_type="solid")

            ws.cell(row=row_idx, column=3, value=task.status.value).alignment = Alignment(horizontal="center")
            ws.cell(row=row_idx, column=4, value=task.description).alignment = Alignment(wrap_text=True)
            ws.cell(row=row_idx, column=5, value=task.assigned_to)
            ws.cell(row=row_idx, column=6, value=task.deadline)
            ws.cell(row=row_idx, column=7, value=task.source_excerpt).alignment = Alignment(wrap_text=True)

            for c in range(1, 8):
                ws.cell(row=row_idx, column=c).border = thin_border

        cls._auto_fit_columns(ws)

    @classmethod
    def _build_ambiguities_sheet(cls, ws, report: ShiftHandoverReport):
        """Constructs the sheet listing missing owners, unclear deadlines, and alerts."""
        ws.views.sheetView[0].showGridLines = True

        headers = ["Alert #", "Issue Type", "Detail", "Recommended Action"]
        ws.row_dimensions[1].height = 25

        for col_idx, header in enumerate(headers, start=1):
            cell = ws.cell(row=1, column=col_idx, value=header)
            cell.font = Font(name="Calibri", bold=True, color=cls.WHITE)
            cell.fill = PatternFill(start_color=cls.AMBER_HEADER, end_color=cls.AMBER_HEADER, fill_type="solid")
            cell.alignment = Alignment(horizontal="center", vertical="center")

        thin_border = Border(
            left=Side(style="thin", color="E0E0E0"),
            right=Side(style="thin", color="E0E0E0"),
            top=Side(style="thin", color="E0E0E0"),
            bottom=Side(style="thin", color="E0E0E0"),
        )

        for row_idx, flag in enumerate(report.ambiguities, start=2):
            ws.cell(row=row_idx, column=1, value=row_idx - 1).alignment = Alignment(horizontal="center")
            ws.cell(row=row_idx, column=2, value=flag.issue_type).font = Font(bold=True)
            ws.cell(row=row_idx, column=3, value=flag.detail).alignment = Alignment(wrap_text=True)
            ws.cell(row=row_idx, column=4, value=flag.recommendation).alignment = Alignment(wrap_text=True)

            for c in range(1, 5):
                ws.cell(row=row_idx, column=c).border = thin_border

        cls._auto_fit_columns(ws)

    @staticmethod
    def _auto_fit_columns(ws):
        """Adjusts column widths based on cell text lengths with sensible bounds."""
        for col in ws.columns:
            max_len = 0
            col_letter = get_column_letter(col[0].column)
            for cell in col:
                val = cell.value
                if val:
                    first_line = str(val).split("\n")[0]
                    max_len = max(max_len, len(first_line))
            # Bound width between 12 and 50 characters
            ws.column_dimensions[col_letter].width = min(max(max_len + 3, 12), 50)
