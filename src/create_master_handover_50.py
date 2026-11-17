# -*- coding: utf-8 -*-
"""
Script to generate a comprehensive 50+ item Police Shift Handover Excel workbook.
Includes administrative metadata headers and 52 realistic operational police tasks.
"""

from pathlib import Path
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

# 52 realistic operational police handover tasks with diverse urgency, roles, deadlines, and deliberate ambiguities
TASKS_DATA = [
    # 1-10: Crime Investigation & Forensic Follow-ups
    (
        "TASK-001",
        "Commercial Burglary",
        "Case #24-1001",
        "Det. Reynolds must review and log latent fingerprint lifts secured from 440 Main St before 16:30 hours.",
        "Det. Reynolds",
        "before 16:30 hours",
        "Routine",
        "Pending",
        "Latent cards in Evidence Locker 4",
    ),
    (
        "TASK-002",
        "Residential Robbery",
        "Case #24-1002",
        "URGENT: High priority follow-up needed on silver sedan spotted at Oak Ridge. Sgt. Miller designated Officer Chen to conduct witness interview before 18:00 hrs.",
        "Sgt. Miller",
        "before 18:00 hrs",
        "High",
        "Pending",
        "Critical witness callback",
    ),
    (
        "TASK-003",
        "Narcotics Seizure",
        "Case #24-1003",
        "Officer Davis needs to complete and submit the chemical evidence submission form to state crime lab by 19:00 hrs.",
        "Officer Davis",
        "by 19:00 hrs",
        "Routine",
        "Pending",
        "Tamper-proof bag #9921",
    ),
    (
        "TASK-004",
        "Aggravated Assault",
        "Case #24-1004",
        "Det. Kowalski needs to contact the hospital emergency room physician for formal injury certificate before 20:00 hrs.",
        "Det. Kowalski",
        "before 20:00 hrs",
        "Medium",
        "Pending",
        "Victim admitted in Trauma Ward",
    ),
    (
        "TASK-005",
        "Hit and Run",
        "Case #24-1005",
        "Someone should follow up with nearby gas station for CCTV surveillance footage as soon as possible.",
        "Not specified",
        "Not specified",
        "Routine",
        "Pending",
        "Ambiguity: Missing owner and deadline",
    ),
    (
        "TASK-006",
        "Cyber Financial Fraud",
        "Case #24-1006",
        "WPC Vandana needs to submit the bank transaction freeze notice to the cyber cell supervisor prior to 17:30 hrs.",
        "WPC Vandana",
        "prior to 17:30 hrs",
        "High",
        "Pending",
        "Statutory 24-hr freeze rule",
    ),
    (
        "TASK-007",
        "Vehicle Theft",
        "Case #24-1007",
        "Patrol unit recovered stolen white pickup on 8th Ave. Officer Thompson must file supplemental recovery report before 21:00 hrs.",
        "Officer Thompson",
        "before 21:00 hrs",
        "Routine",
        "In Progress",
        "Owner notified by phone",
    ),
    (
        "TASK-008",
        "Vandalism & Property Damage",
        "Case #24-1008",
        "Surveillance video from municipal park needs review and log entry promptly.",
        "Not specified",
        "Not specified",
        "Medium",
        "Pending",
        "Ambiguity: Missing assigned officer",
    ),
    (
        "TASK-009",
        "Missing Juvenile",
        "Case #24-1009",
        "CRITICAL: Immediate welfare check required at Grand Bus Terminal. Sgt. Jenkins assigned Officer Wilson to coordinate with station security before 17:00 hrs.",
        "Sgt. Jenkins",
        "before 17:00 hrs",
        "High",
        "Pending",
        "Broadcast sent to all field units",
    ),
    (
        "TASK-010",
        "Shoplifting & Custody",
        "Case #24-1010",
        "Det. Sharma needs to verify surveillance video and submit arrest paperwork to desk sergeant before 19:30 hours.",
        "Det. Sharma",
        "before 19:30 hours",
        "Routine",
        "Pending",
        "Suspect held in holding cell 2",
    ),

    # 11-20: Traffic, Impound & Vehicle Management
    (
        "TASK-011",
        "Fatal Traffic Collision",
        "Case #24-1011",
        "Officer Davis needs to complete and submit the impound inventory report for blue sedan by 17:00 hrs.",
        "Officer Davis",
        "by 17:00 hrs",
        "Routine",
        "Pending",
        "Vehicle towed to City Lot B",
    ),
    (
        "TASK-012",
        "DUI Checkpoint",
        "Case #24-1012",
        "Breathalyzer calibration logs need to be verified and signed by someone before the start of next watch.",
        "Not specified",
        "Not specified",
        "Medium",
        "Pending",
        "Ambiguity: Missing officer name",
    ),
    (
        "TASK-013",
        "Abandoned Vehicle",
        "Case #24-1013",
        "Officer Martinez must inspect the commercial van parked on West Bypass and file 72-hour impound notice before 18:30 hrs.",
        "Officer Martinez",
        "before 18:30 hrs",
        "Routine",
        "Pending",
        "No plates attached",
    ),
    (
        "TASK-014",
        "Traffic Signal Outage",
        "Case #24-1014",
        "Traffic division completed manual signal override at 5th & Broadway. Power restored at 14:15 hrs.",
        "Not specified",
        "Not specified",
        "Routine",
        "Completed",
        "Signal technician confirmed clear",
    ),
    (
        "TASK-015",
        "Emergency Escort",
        "Case #24-1015",
        "Officer Chen completed medical organ transport escort from airport to general hospital.",
        "Officer Chen",
        "Not specified",
        "Routine",
        "Completed",
        "Hospital security signed custody transfer",
    ),
    (
        "TASK-016",
        "Commercial Overload Impound",
        "Case #24-1016",
        "Heavy cargo truck impounded at weigh station. Officer Baker must submit weight violation citation by 20:00 hrs.",
        "Officer Baker",
        "by 20:00 hrs",
        "Routine",
        "Pending",
        "Overweight by 4,200 kg",
    ),
    (
        "TASK-017",
        "Stolen Motorbike",
        "Case #24-1017",
        "Stolen red motorcycle found abandoned in alley. Officer Davis needs to complete impound paperwork before 22:00 hrs.",
        "Officer Davis",
        "before 22:00 hrs",
        "Routine",
        "Pending",
        "VIN verified in CAD system",
    ),
    (
        "TASK-018",
        "Parking Violation Tow",
        "Case #24-1018",
        "Fire hydrant zone blockage cleared. Routine tow log completed.",
        "Not specified",
        "Not specified",
        "Routine",
        "Completed",
        "Vehicle at private tow yard",
    ),
    (
        "TASK-019",
        "Highway Speeding Pursuit",
        "Case #24-1019",
        "Pursuit dashcam footage must be downloaded and archived to evidence server by Officer Baker before end of shift.",
        "Officer Baker",
        "before end of shift",
        "Medium",
        "Pending",
        "Dashcam unit #08",
    ),
    (
        "TASK-020",
        "School Zone Enforcement",
        "Case #24-1020",
        "Morning speed enforcement radar data logged and closed by Officer Patel.",
        "Officer Patel",
        "Not specified",
        "Routine",
        "Completed",
        "Zero incidents reported",
    ),

    # 21-30: Court Warrants, Summons & Legal Compliance
    (
        "TASK-021",
        "Arrest Warrant Service",
        "Case #24-1021",
        "URGENT: Outstanding non-bailable warrant for suspect at Elm Terrace. Sgt. Miller designated Det. Reynolds to execute warrant before 21:00 hrs.",
        "Sgt. Miller",
        "before 21:00 hrs",
        "High",
        "Pending",
        "Court file #W-8812",
    ),
    (
        "TASK-022",
        "Judicial Subpoena Delivery",
        "Case #24-1022",
        "Officer Thompson must deliver key witness summons to Dr. Mehta at medical center before 17:30 hours.",
        "Officer Thompson",
        "before 17:30 hours",
        "Routine",
        "In Progress",
        "Court date set for tomorrow morning",
    ),
    (
        "TASK-023",
        "Bail Verification",
        "Case #24-1023",
        "Pending warrant paperwork needs review and follow-up promptly.",
        "Not specified",
        "Not specified",
        "Medium",
        "Pending",
        "Ambiguity: Missing owner and time",
    ),
    (
        "TASK-024",
        "Extradition Transport",
        "Case #24-1024",
        "Det. Kowalski needs to coordinate inter-state prisoner transfer paperwork with county sheriff before 18:00 hrs.",
        "Det. Kowalski",
        "before 18:00 hrs",
        "Medium",
        "Pending",
        "Transfer order signed by magistrate",
    ),
    (
        "TASK-025",
        "Search Warrant Execution",
        "Case #24-1025",
        "Search warrant return and seized property inventory must be submitted to magistrate court by Det. Reynolds before 16:00 hrs.",
        "Det. Reynolds",
        "before 16:00 hrs",
        "High",
        "Pending",
        "Seizure memo signed by witnesses",
    ),
    (
        "TASK-026",
        "Restraining Order Service",
        "Case #24-1026",
        "Emergency civil protection notice needs to be served to respondent on Pine St sometime tonight.",
        "Not specified",
        "Not specified",
        "Medium",
        "Pending",
        "Ambiguity: Vague 'sometime tonight'",
    ),
    (
        "TASK-027",
        "Juvenile Court Filing",
        "Case #24-1027",
        "WPC Vandana completed and filed social background assessment with Juvenile Justice Board.",
        "WPC Vandana",
        "Not specified",
        "Routine",
        "Completed",
        "Board acknowledgment stamped",
    ),
    (
        "TASK-028",
        "Court Property Production",
        "Case #24-1028",
        "Officer Davis must transport seized firearms from property room to Sessions Court #3 before 09:30 AM tomorrow.",
        "Officer Davis",
        "before 09:30 AM",
        "High",
        "Pending",
        "Evidence custodian seal intact",
    ),
    (
        "TASK-029",
        "Parole Compliance Check",
        "Case #24-1029",
        "Routine monthly parole residency audit completed for Sector 1 jurisdiction.",
        "Not specified",
        "Not specified",
        "Routine",
        "Completed",
        "12 probationers verified",
    ),
    (
        "TASK-030",
        "Forensic Ballistics Request",
        "Case #24-1030",
        "Det. Sharma needs to deliver ballistic bullet casing samples to State FSL Laboratory by 18:00 hrs.",
        "Det. Sharma",
        "by 18:00 hrs",
        "Medium",
        "Pending",
        "FSL requisition memo #441",
    ),

    # 31-40: Bandobast, VIP Escort & Perimeter Security
    (
        "TASK-031",
        "Substation Security Alert",
        "Case #24-1031",
        "CRITICAL: Suspicious person reported near power transformer yard. Watch commander must dispatch extra patrol sweeps around regional substations every two hours.",
        "Watch commander",
        "Not specified",
        "High",
        "Pending",
        "Heightened electrical infrastructure security",
    ),
    (
        "TASK-032",
        "Metro Rail Bandobast",
        "Case #24-1032",
        "Day watch foot patrol completed by WPC Radhika and team across Metro Stations 1 through 6.",
        "WPC Radhika",
        "Not specified",
        "Routine",
        "Completed",
        "No unattended bags located",
    ),
    (
        "TASK-033",
        "RBI Currency Vault Security",
        "Case #24-1033",
        "Armed static guard handover completed at RBI Bank main gate and staff perimeter.",
        "Not specified",
        "Not specified",
        "Routine",
        "Completed",
        "Relieving detachment on duty",
    ),
    (
        "TASK-034",
        "High Court Protection",
        "Case #24-1034",
        "Special security deployment for sensitive hearing completed under Sgt. Miller.",
        "Sgt. Miller",
        "Not specified",
        "Routine",
        "Completed",
        "Court adjourned without incident",
    ),
    (
        "TASK-035",
        "VIP Dignitary Movement",
        "Case #24-1035",
        "Officer Chen needs to verify route clearance and pilot vehicle emergency radio before 19:00 hrs.",
        "Officer Chen",
        "before 19:00 hrs",
        "High",
        "Pending",
        "Convoy departure at 19:30 hrs",
    ),
    (
        "TASK-036",
        "Public Rally / Gathering",
        "Case #24-1036",
        "Patrol unit needs to check crowd perimeter barricades around city stadium if possible.",
        "Not specified",
        "Not specified",
        "Routine",
        "Pending",
        "Ambiguity: 'if possible' lacks directive",
    ),
    (
        "TASK-037",
        "Night Sector Foot Patrol",
        "Case #24-1037",
        "Officer Thompson and partner assigned to commercial market foot patrol from 22:00 to 02:00 hrs.",
        "Officer Thompson",
        "by 22:00 hrs",
        "Routine",
        "Pending",
        "Jewelry shop shutter checks",
    ),
    (
        "TASK-038",
        "Hospital Guard Post",
        "Case #24-1038",
        "Guard roster at civil hospital prisoner ward verified by Desk Sergeant.",
        "Desk Sergeant",
        "Not specified",
        "Routine",
        "Completed",
        "2 armed constables on shift",
    ),
    (
        "TASK-039",
        "Government Press Security",
        "Case #24-1039",
        "Confidential document printing guard completed by armed detachment.",
        "Not specified",
        "Not specified",
        "Routine",
        "Completed",
        "All delivery gates sealed",
    ),
    (
        "TASK-040",
        "Bridge Riverfront Patrol",
        "Case #24-1040",
        "Boat patrol unit conducted water rescue readiness check along river walkway.",
        "Not specified",
        "Not specified",
        "Routine",
        "Completed",
        "Life preservers and ropes inspected",
    ),

    # 41-52: Administrative, Armory, Evidence & Station Maintenance
    (
        "TASK-041",
        "Armory Weapons Audit",
        "Case #24-1041",
        "Armory custodian must verify serial numbers for all 9mm service pistols and Glock sidearms before 23:00 hrs.",
        "Armory custodian",
        "before 23:00 hrs",
        "High",
        "Pending",
        "Mandatory shift armory handover count",
    ),
    (
        "TASK-042",
        "Body-Worn Camera Upload",
        "Case #24-1042",
        "All outgoing day patrol officers must dock body-worn cameras and verify video upload to server before leaving.",
        "Not specified",
        "before leaving",
        "Medium",
        "Pending",
        "18 camera docks in charging station",
    ),
    (
        "TASK-043",
        "Patrol Cruiser Maintenance",
        "Case #24-1043",
        "Patrol cruiser #14 scheduled for radio maintenance and brake inspection tomorrow morning.",
        "Not specified",
        "Not specified",
        "Routine",
        "Completed",
        "Workshop work order #884",
    ),
    (
        "TASK-044",
        "Evidence Room Custody Audit",
        "Case #24-1044",
        "Evidence Custodian must complete the biometric access log audit for narcotics locker by 17:00 hrs.",
        "Evidence Custodian",
        "by 17:00 hrs",
        "Medium",
        "Pending",
        "Quarterly state audit compliance",
    ),
    (
        "TASK-045",
        "Lockup Cell Sanitation Check",
        "Case #24-1045",
        "Station lockup cells 1 through 4 inspected and cleaned. Custody meals served at 13:00 hrs.",
        "Not specified",
        "Not specified",
        "Routine",
        "Completed",
        "3 detainees in custody, medically cleared",
    ),
    (
        "TASK-046",
        "Emergency Generator Fuel",
        "Case #24-1046",
        "Backup diesel generator tested. Fuel reservoir topped up to 95% capacity.",
        "Not specified",
        "Not specified",
        "Routine",
        "Completed",
        "Automatic switch operational",
    ),
    (
        "TASK-047",
        "CCTV Control Room Log",
        "Case #24-1047",
        "WPC Vandana completed CCTV review of central sector traffic cameras.",
        "WPC Vandana",
        "Not specified",
        "Routine",
        "Completed",
        "42 cameras online, 1 camera repair logged",
    ),
    (
        "TASK-048",
        "Taser Battery Certification",
        "Case #24-1048",
        "Taser battery certifications for Sector 1 patrol officers need to be audited by someone in training division before the end of the month.",
        "Not specified",
        "before the end of the month",
        "Routine",
        "Pending",
        "Ambiguity: Unassigned officer",
    ),
    (
        "TASK-049",
        "Breathalyzer Mouthpiece Restock",
        "Case #24-1049",
        "Medical supply requisition for 200 breathalyzer sterile mouthpieces submitted to quartermaster.",
        "Not specified",
        "Not specified",
        "Routine",
        "Completed",
        "Delivery expected Thursday",
    ),
    (
        "TASK-050",
        "Emergency 911 / 112 Dispatch Line",
        "Case #24-1050",
        "Dispatch console audio recording backup verified by telecom technician.",
        "Not specified",
        "Not specified",
        "Routine",
        "Completed",
        "Zero dropped emergency calls",
    ),
    (
        "TASK-051",
        "First Aid & Narcan Restock",
        "Case #24-1051",
        "Officer Davis must verify Narcan nasal spray expiration dates in patrol emergency kits before 18:00 hrs.",
        "Officer Davis",
        "before 18:00 hrs",
        "Medium",
        "Pending",
        "Patrol units 1 through 10",
    ),
    (
        "TASK-052",
        "Daily Station Diary Closing",
        "Case #24-1052",
        "Sgt. Miller must review and sign the general station diary entry log prior to 23:30 hrs.",
        "Sgt. Miller",
        "prior to 23:30 hrs",
        "High",
        "Pending",
        "Official shift turnover signature requirement",
    ),
]


def build_master_handover_workbook(output_path: Path):
    """Constructs the 50+ item Police Shift Handover Excel workbook with metadata and formatted tables."""
    wb = openpyxl.Workbook()

    # Sheet 1: Master Handover Sheet
    ws = wb.active
    ws.title = "Shift Handover Log (50+ Tasks)"
    ws.views.sheetView[0].showGridLines = True

    # Styling colors
    NAVY = "1B365D"
    SLATE = "2C3E50"
    WHITE = "FFFFFF"
    BORDER_CLR = "D0D5DD"
    URGENT_FILL = "FADBD8"
    MEDIUM_FILL = "FCF3CF"
    LIGHT_GRAY = "F8F9FA"

    # Main Banner
    ws.merge_cells("A1:I1")
    t1 = ws["A1"]
    t1.value = "METROPOLITAN POLICE DEPARTMENT — OFFICIAL SHIFT HANDOVER LOG"
    t1.font = Font(name="Calibri", size=15, bold=True, color=WHITE)
    t1.fill = PatternFill(start_color=NAVY, end_color=NAVY, fill_type="solid")
    t1.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[1].height = 32

    # Administrative Header block (Individual lines so NoteParser extracts all metadata cleanly)
    meta_info = [
        "Date: 2026-10-29",
        "Shift: Evening Watch (15:00 - 23:30)",
        "Outgoing Lead: Insp. V. K. Jadeja #108",
        "Incoming Lead: Insp. R. M. Patel #214",
        "Station: Sector 1 - Central Precinct & Crime Branch",
    ]

    thin_border = Border(
        left=Side(style="thin", color=BORDER_CLR),
        right=Side(style="thin", color=BORDER_CLR),
        top=Side(style="thin", color=BORDER_CLR),
        bottom=Side(style="thin", color=BORDER_CLR),
    )

    curr_row = 3
    for header_line in meta_info:
        ws.merge_cells(start_row=curr_row, start_column=1, end_row=curr_row, end_column=9)
        c = ws.cell(row=curr_row, column=1, value=header_line)
        c.font = Font(name="Calibri", size=11, bold=True, color=SLATE)
        c.fill = PatternFill(start_color=LIGHT_GRAY, end_color=LIGHT_GRAY, fill_type="solid")
        c.alignment = Alignment(vertical="center")
        for col in range(1, 10):
            ws.cell(row=curr_row, column=col).border = thin_border
        ws.row_dimensions[curr_row].height = 20
        curr_row += 1

    curr_row += 1

    # Table Column Headers
    headers = [
        "Task ID",
        "Incident Category",
        "Case / Entry Ref",
        "Detailed Shift Note & Action Required",
        "Assigned Officer / Role",
        "Operational Deadline",
        "Stated Urgency",
        "Current Status",
        "Supervisory Remarks",
    ]

    ws.row_dimensions[curr_row].height = 30
    for col_idx, h in enumerate(headers, start=1):
        cell = ws.cell(row=curr_row, column=col_idx, value=h)
        cell.font = Font(name="Calibri", size=10, bold=True, color=WHITE)
        cell.fill = PatternFill(start_color="34495E", end_color="34495E", fill_type="solid")
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = thin_border

    curr_row += 1

    # Insert all 52 tasks
    for item in TASKS_DATA:
        t_id, cat, ref, note, officer, deadline, urgency, status, remarks = item

        ws.cell(row=curr_row, column=1, value=t_id).alignment = Alignment(horizontal="center")
        ws.cell(row=curr_row, column=2, value=cat)
        ws.cell(row=curr_row, column=3, value=ref).alignment = Alignment(horizontal="center")
        ws.cell(row=curr_row, column=4, value=note).alignment = Alignment(wrap_text=True)
        ws.cell(row=curr_row, column=5, value=officer)
        ws.cell(row=curr_row, column=6, value=deadline).alignment = Alignment(horizontal="center")

        u_cell = ws.cell(row=curr_row, column=7, value=urgency)
        u_cell.alignment = Alignment(horizontal="center")
        if urgency == "High":
            u_cell.fill = PatternFill(start_color=URGENT_FILL, end_color=URGENT_FILL, fill_type="solid")
            u_cell.font = Font(bold=True, color="922B21")
        elif urgency == "Medium":
            u_cell.fill = PatternFill(start_color=MEDIUM_FILL, end_color=MEDIUM_FILL, fill_type="solid")
            u_cell.font = Font(bold=True, color="B7950B")

        ws.cell(row=curr_row, column=8, value=status).alignment = Alignment(horizontal="center")
        ws.cell(row=curr_row, column=9, value=remarks)

        for c in range(1, 10):
            ws.cell(row=curr_row, column=c).border = thin_border

        ws.row_dimensions[curr_row].height = 24
        curr_row += 1

    # Auto-adjust column widths
    ws.column_dimensions["A"].width = 12
    ws.column_dimensions["B"].width = 24
    ws.column_dimensions["C"].width = 16
    ws.column_dimensions["D"].width = 55
    ws.column_dimensions["E"].width = 22
    ws.column_dimensions["F"].width = 22
    ws.column_dimensions["G"].width = 16
    ws.column_dimensions["H"].width = 16
    ws.column_dimensions["I"].width = 30

    output_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(output_path)
    print(f"[+] Successfully generated 50+ item Police Handover Excel workbook at:\n    {output_path.resolve()}")


if __name__ == "__main__":
    target = Path(r"c:\Users\DELL\Desktop\12\data\police_shift_handover_50_master.xlsx")
    build_master_handover_workbook(target)

    # Also place a copy in samples
    sample_target = Path(r"c:\Users\DELL\Desktop\12\data\samples\police_shift_handover_50_master.xlsx")
    build_master_handover_workbook(sample_target)
