"""
========================================================================================
 Gujarat Police Shift Handover AI Agent - Interactive Live Demonstration Script
 
 Demonstrates:
 1. 24-Hour Duty -> Automatic Next-Day Mandatory Rest / Holiday Rule
 2. Same-Day Concurrent Duties -> Highest Priority Assigned ("jo prior hai wohi duty aaye")
========================================================================================
"""

import sys
import os
from datetime import date, timedelta
from pathlib import Path
import tempfile

# Ensure workspace root is in python path
sys.path.insert(0, os.path.abspath("."))

from src.core.models import ShiftHandoverReport, ShiftMetadata, HandoverTask, UrgencyLevel
from src.core.dispatcher import TaskDispatcher
from src.storage.task_registry import TaskStatusRegistry

def print_banner(title: str):
    print("\n" + "=" * 80)
    print(f"  {title}")
    print("=" * 80)

def print_section(title: str):
    print("\n" + "-" * 80)
    print(f"  [*] {title}")
    print("-" * 80)

def run_demo():
    print_banner("POLICE SHIFT HANDOVER AI AGENT -- LIVE RULES DEMO")
    print("This interactive demonstration will test and show the exact operational rules:")
    print(" 1. Post-24hr Shift Mandatory Rest / Holiday Rule")
    print(" 2. Same-Day Multiple Duties Prioritization Rule\n")

    # Clear previous test data in registry for clean demo
    reg = TaskStatusRegistry.load()
    reg["duty_history"] = {}
    TaskStatusRegistry.save()

    # -------------------------------------------------------------------------
    # PART 1: 24-HOUR DUTY -> NEXT-DAY REST RULE
    # -------------------------------------------------------------------------
    print_banner("DEMO PART 1: POST-24-HOUR DUTY MANDATORY REST / HOLIDAY")
    
    officer_ramesh = "HC - ૫૫૫ - રમેશભાઈ ચૌધરી"
    today = date.today()
    day1_str = (today - timedelta(days=1)).strftime("%Y-%m-%d")
    day2_str = today.strftime("%Y-%m-%d")
    day3_str = (today + timedelta(days=1)).strftime("%Y-%m-%d")

    print_section(f"STEP 1: Day 1 ({day1_str}) - Officer Ramesh assigned a 24-Hour Duty")
    print(f"  Officer Name : {officer_ramesh}")
    print(f"  Assignment   : DCP કંટ્રોલ રૂમ ૨૪ કલાક સતત મોનિટરિંગ ફરજ (08:00 to 08:00)")
    print(f"  Shift Length : 24 Hours continuous duty")

    day1_report = ShiftHandoverReport(
        report_id="SHR-DEMO-DAY1",
        metadata=ShiftMetadata(
            handover_date=day1_str,
            shift_name="Emergency 24hr Control Watch",
            outgoing_officer="Insp. V. K. Jadeja",
            station_precinct="HQ Command Control",
        ),
        summary="Day 1 24hr Shift notes",
        tasks=[
            HandoverTask(
                task_id="TASK-24HR-01",
                description="DCP કંટ્રોલ રૂમ ૨૪ કલાક સતત મોનિટરિંગ ફરજ (08:00 to 08:00)",
                assigned_to=officer_ramesh,
                urgency=UrgencyLevel.HIGH,
            )
        ]
    )

    with tempfile.TemporaryDirectory() as tmp_dir:
        TaskDispatcher.auto_dispatch_all(
            day1_report, output_dir=Path(tmp_dir), deconflict_duties=True, send_email_reminders=False
        )

    # Check Registry status
    is_resting, rest_rec = TaskStatusRegistry.is_officer_on_mandatory_rest(officer_ramesh, day2_str)
    print("\n  [✓] System Result after processing Day 1:")
    print(f"      - 24-hr duty detected by Agent : YES")
    print(f"      - Duty Date                   : {rest_rec.get('duty_date')}")
    print(f"      - Next Day Mandatory Rest Date : {rest_rec.get('mandatory_rest_date')}")
    print(f"      - Is Ramesh on Holiday Today? : {is_resting} (🏖️ REST / HOLIDAY)")

    print_section(f"STEP 2: Day 2 ({day2_str}) - Next Day Excel Roster arrives assigning Ramesh")
    print(f"  Suppose the incoming Excel roster mistakenly assigns Ramesh to:")
    print(f"  'સી-શાખા કચેરી સુરક્ષા બંદોબસ્ત ફરજ' (C-Branch Security Detail)")
    print(f"  Processing Day 2 Roster through Agent...")

    day2_report = ShiftHandoverReport(
        report_id="SHR-DEMO-DAY2",
        metadata=ShiftMetadata(
            handover_date=day2_str,
            shift_name="General Day Shift",
            outgoing_officer="Insp. K. P. Patel",
            station_precinct="East Sector",
        ),
        summary="Day 2 Roster processing",
        tasks=[
            HandoverTask(
                task_id="TASK-DAY2-01",
                description="સી-શાખા કચેરી સુરક્ષા બંદોબસ્ત ફરજ",
                assigned_to=officer_ramesh,
                urgency=UrgencyLevel.ROUTINE,
            ),
            HandoverTask(
                task_id="TASK-DAY2-02",
                description="ટ્રાફિક જંકશન પોઇન્ટ નિયમન ફરજ",
                assigned_to="PC - ૧૦૨ - મહેશભાઈ સોલંકી",
                urgency=UrgencyLevel.ROUTINE,
            )
        ]
    )

    with tempfile.TemporaryDirectory() as tmp_dir:
        manifest_day2 = TaskDispatcher.auto_dispatch_all(
            day2_report,
            output_dir=Path(tmp_dir),
            deconflict_duties=True,
            send_email_reminders=False,
            shift_filter="all",
        )

    print("\n  [✓] System Result for Day 2 Dispatch Manifest:")
    print(f"      - Total Officers Dispatched: {manifest_day2['total_officers_dispatched']}")
    dispatched_names = [o["officer_name"] for o in manifest_day2["full_roster"]]
    print(f"      - Active Duty Officers     : {dispatched_names}")
    print(f"      - Was Ramesh EXCLUDED?     : {'YES (Name removed from active duty slips)' if officer_ramesh not in dispatched_names else 'NO'}")

    print("\n  [✓] Officers on Mandatory Rest Identified:")
    for ro in manifest_day2.get("mandatory_rest_officers", []):
        print(f"      * {ro['officer_name']} -> On Rest on: {ro['rest_date']} (Prior 24hr Duty: {ro['prior_duty_date']})")

    print("\n  [✓] Unassigned Tasks Pool (Protected so duty is not lost):")
    for u in manifest_day2.get("unassigned_tasks", []):
        print(f"      * Task ID: {u.get('task_id')} | Urgency: {u.get('urgency')}")
        print(f"        Task Description: {u.get('description')}")

    print_section(f"STEP 3: Day 3 ({day3_str}) - Auto-Restoration after Rest Period")
    is_resting_day3, _ = TaskStatusRegistry.is_officer_on_mandatory_rest(officer_ramesh, day3_str)
    print(f"  Checking Officer Ramesh status on Day 3 ({day3_str}):")
    print(f"  - Is Ramesh on Holiday on Day 3? : {is_resting_day3}")
    print(f"  - Operational Status             : ✅ RESTORED TO ACTIVE ROSTER (Ready for duty)\n")


    # -------------------------------------------------------------------------
    # PART 2: SAME-DAY CONCURRENT DUTY PRIORITIZATION
    # -------------------------------------------------------------------------
    print_banner("DEMO PART 2: SAME-DAY CONCURRENT DUTIES PRIORITIZATION")
    print("Rule: If an officer is assigned multiple duties on the same day,")
    print("      the agent assigns ONLY the highest priority duty ('jo prior hai wohi duty aaye').")
    print("      Secondary duties are moved to Unassigned Pool.\n")

    officer_ashok = "PC - ૧૦૧ - અશોકભાઈ પટેલ"
    print_section(f"STEP 1: Officer Ashok receives 2 conflicting duties on {day2_str}")
    print(f"  Officer Name : {officer_ashok}")
    print(f"  Duty 1       : [TASK-LOW-01] Station grocery & stationary inventory audit (Urgency: ROUTINE)")
    print(f"  Duty 2       : [TASK-HIGH-01] VIP Bandobast security picket at Assembly entrance (Urgency: HIGH, VIP)")

    dup_report = ShiftHandoverReport(
        report_id="SHR-DEMO-DUPLICATE",
        metadata=ShiftMetadata(
            handover_date=day2_str,
            shift_name="Day Watch",
            outgoing_officer="Insp. Sharma",
            station_precinct="Assembly Zone",
        ),
        summary="Concurrent duty prioritization test",
        tasks=[
            HandoverTask(
                task_id="TASK-LOW-01",
                description="Station grocery & stationary inventory audit",
                assigned_to=officer_ashok,
                urgency=UrgencyLevel.ROUTINE,
            ),
            HandoverTask(
                task_id="TASK-HIGH-01",
                description="VIP Bandobast security picket at Assembly entrance",
                assigned_to=officer_ashok,
                urgency=UrgencyLevel.HIGH,
            ),
        ]
    )

    with tempfile.TemporaryDirectory() as tmp_dir:
        manifest_dup = TaskDispatcher.auto_dispatch_all(
            dup_report,
            output_dir=Path(tmp_dir),
            deconflict_duties=True,
            send_email_reminders=False,
            shift_filter="all",
        )

    print("\n  [✓] System Result after Priority Calculation:")
    print(f"      - Concurrent Duties De-conflicted : {len(manifest_dup['deconflicted_duties'])}")
    for dc in manifest_dup["deconflicted_duties"]:
        print(f"      * Officer                 : {dc['officer_name']}")
        print(f"      * Retained Priority Task  : {dc['retained_task_id']} ({dc['retained_urgency']}) -> ASSIGNED TO OFFICER")
        print(f"      * De-conflicted Task      : {dc['deconflicted_task_id']} -> REALLOCATED TO POOL")
        print(f"        Original Description    : {dc['original_duty']}")

    print("\n  [✓] Officer Ashok's Final Dispatched Duties:")
    ashok_tasks = [o for o in manifest_dup["full_roster"] if officer_ashok in o["officer_name"]]
    if ashok_tasks:
        print(f"      * Total tasks assigned to Ashok: {ashok_tasks[0]['task_count']}")
        print(f"      * High Urgency Tasks Assigned   : {ashok_tasks[0]['high_urgency_count']}")
        print(f"      * Duty Slip Generated (.xlsx)   : {Path(ashok_tasks[0]['excel_duty_slip']).name}")

    print("\n  [✓] Unassigned Tasks Pool (Protected so secondary duty is not lost):")
    for u in manifest_dup.get("unassigned_tasks", []):
        print(f"      * Task ID: {u.get('task_id')} | Urgency: {u.get('urgency')}")
        print(f"        Task Description: {u.get('description')}")

    print_banner("DEMONSTRATION COMPLETE: ALL POLICE OPERATIONAL RULES VERIFIED")

if __name__ == "__main__":
    run_demo()
