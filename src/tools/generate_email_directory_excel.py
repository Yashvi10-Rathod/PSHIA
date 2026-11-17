"""
Generates the Master Officer Email Directory Excel file:
data/officer_email_directory.xlsx
Includes all 115+ officers, maps the user's test email ryashviofficial10@gmail.com,
and syncs with data/officer_directory.json.
"""

import json
from pathlib import Path
import re
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from src.config import DATA_DIR, OFFICER_DIRECTORY_FILE
from src.core.notifier import EmailNotifier


EXCEL_DIRECTORY_PATH = DATA_DIR / "officer_email_directory.xlsx"
MANIFEST_PATH = DATA_DIR / "officer_briefings" / "dispatch_manifest.json"
USER_TEST_EMAIL = "ryashviofficial10@gmail.com"


def build_officer_email_directory():
    # 1. Collect all officers from the master Gujarati roster
    from src.core.parser import NoteParser
    from src.extractors.rule_based import RuleBasedExtractor
    from src.core.dispatcher import TaskDispatcher

    officers = []
    f12_path = DATA_DIR / "f12_nominal_roster_28_10_2026.xlsx"
    if f12_path.exists():
        try:
            raw_text = NoteParser.read_from_file(f12_path)
            extractor = RuleBasedExtractor()
            report = extractor.analyze(raw_text, language="gu")
            officers = TaskDispatcher.get_assigned_officers(report)
        except Exception as e:
            print(f"[!] Warning reading roster: {e}")

    # Fallback/Additional core officers
    core_officers = [
        "Yashvi (Shift Testing Supervisor)",
        "શ્રી આર જે યોગી સાહેબ",
        "Officer Davis",
        "Det. Reynolds",
        "Sgt. Miller",
        "Officer Chen",
        "Officer Rodriguez",
        "Officer Jenkins",
        "Lead Supervisor",
    ]

    all_officers = []
    seen = set()

    # Prioritize user test entry and core lead
    priority_entries = [
        {
            "name": "Yashvi (Testing Supervisor)",
            "badge": "ADMIN-01",
            "email": USER_TEST_EMAIL,
            "unit": "Police Shift Command / Testing",
            "is_user": True,
        },
        {
            "name": "શ્રી આર જે યોગી સાહેબ",
            "badge": "CMD-01",
            "email": USER_TEST_EMAIL,  # Mapped to user for testing live Gujarati roster
            "unit": "એફ - ૧૨ કંપની કમાન્ડરશ્રી (Company Commander)",
            "is_user": True,
        },
        {
            "name": "Officer Davis",
            "badge": "BADGE-401",
            "email": "officer.davis@police.gov.in",
            "unit": "Patrol Division / Traffic Sector",
            "is_user": False,
        },
    ]

    for p in priority_entries:
        all_officers.append(p)
        seen.add(p["name"])

    # Add other officers
    for name in core_officers:
        if name not in seen:
            all_officers.append({
                "name": name,
                "badge": extract_badge(name),
                "email": EmailNotifier.get_officer_email(name),
                "unit": "General Precinct Command",
                "is_user": False,
            })
            seen.add(name)

    for name in officers:
        if name not in seen:
            all_officers.append({
                "name": name,
                "badge": extract_badge(name),
                "email": EmailNotifier.get_officer_email(name),
                "unit": "અમદાવાદ શહેર પોલીસ મુખ્યાલય — એફ-૧૨ કંપની",
                "is_user": False,
            })
            seen.add(name)

    # 2. Build openpyxl Workbook
    wb = Workbook()
    ws = wb.active
    ws.title = "Officer Email Directory"

    # Title block
    ws.merge_cells("A1:E1")
    title_cell = ws["A1"]
    title_cell.value = "POLICE SHIFT HANDOVER -- OFFICIAL OFFICER EMAIL DIRECTORY"
    title_cell.font = Font(name="Calibri", size=14, bold=True, color="FFFFFF")
    title_cell.fill = PatternFill(start_color="1F4E79", end_color="1F4E79", fill_type="solid")
    title_cell.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[1].height = 35

    ws.merge_cells("A2:E2")
    sub_cell = ws["A2"]
    sub_cell.value = f"Automated Email Dispatch Directory | User Test Email: {USER_TEST_EMAIL} (Highlighted Below)"
    sub_cell.font = Font(name="Calibri", size=10, italic=True, color="FFFFFF")
    sub_cell.fill = PatternFill(start_color="2F5597", end_color="2F5597", fill_type="solid")
    sub_cell.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[2].height = 22

    # Headers
    headers = [
        ("Sr No.", 8),
        ("Officer Name / Designation", 38),
        ("Badge / Buckle No.", 22),
        ("Assigned Email ID", 38),
        ("Unit / Company / Role", 45),
    ]

    header_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    header_fill = PatternFill(start_color="1B365D", end_color="1B365D", fill_type="solid")
    center_align = Alignment(horizontal="center", vertical="center", wrap_text=True)
    left_align = Alignment(horizontal="left", vertical="center", wrap_text=True)

    thin_border = Border(
        left=Side(style="thin", color="D9D9D9"),
        right=Side(style="thin", color="D9D9D9"),
        top=Side(style="thin", color="D9D9D9"),
        bottom=Side(style="thin", color="D9D9D9"),
    )

    ws.row_dimensions[4].height = 28
    for col_idx, (h_title, col_width) in enumerate(headers, 1):
        c = ws.cell(row=4, column=col_idx, value=h_title)
        c.font = header_font
        c.fill = header_fill
        c.alignment = center_align
        c.border = thin_border
        col_letter = get_column_letter(col_idx)
        ws.column_dimensions[col_letter].width = col_width

    # Data rows
    user_highlight_fill = PatternFill(start_color="E2EFDA", end_color="E2EFDA", fill_type="solid")
    user_highlight_font = Font(name="Calibri", size=11, bold=True, color="276A3C")
    zebra_fill = PatternFill(start_color="F9FAFB", end_color="F9FAFB", fill_type="solid")

    row_idx = 5
    json_directory = {}

    for i, officer in enumerate(all_officers, 1):
        ws.row_dimensions[row_idx].height = 22
        is_user = officer["is_user"]

        c_sr = ws.cell(row=row_idx, column=1, value=i)
        c_name = ws.cell(row=row_idx, column=2, value=officer["name"])
        c_badge = ws.cell(row=row_idx, column=3, value=officer["badge"])
        c_email = ws.cell(row=row_idx, column=4, value=officer["email"])
        c_unit = ws.cell(row=row_idx, column=5, value=officer["unit"])

        c_sr.alignment = center_align
        c_name.alignment = left_align
        c_badge.alignment = center_align
        c_email.alignment = left_align
        c_unit.alignment = left_align

        for cell in (c_sr, c_name, c_badge, c_email, c_unit):
            cell.border = thin_border
            if is_user:
                cell.fill = user_highlight_fill
                cell.font = user_highlight_font
            elif row_idx % 2 == 0:
                cell.fill = zebra_fill

        # Save to json directory
        json_directory[officer["name"]] = officer["email"]
        row_idx += 1

    wb.save(str(EXCEL_DIRECTORY_PATH))
    print(f"[+] Successfully generated Excel Directory: {EXCEL_DIRECTORY_PATH}")

    # Also update officer_directory.json
    with open(OFFICER_DIRECTORY_FILE, "w", encoding="utf-8") as f:
        json.dump(json_directory, f, indent=2, ensure_ascii=False)
    print(f"[+] Updated JSON Directory with {len(json_directory)} mappings: {OFFICER_DIRECTORY_FILE}")


def extract_badge(name: str) -> str:
    nums = re.findall(r"\d+", name)
    if nums:
        return f"BCK-{nums[0]}"
    if "યોગી" in name or "Yogi" in name:
        return "CMD-01"
    if "Davis" in name:
        return "BADGE-401"
    if "Reynolds" in name:
        return "DET-210"
    if "Miller" in name:
        return "SGT-402"
    return "N/A"


if __name__ == "__main__":
    build_officer_email_directory()
