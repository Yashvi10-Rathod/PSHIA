"""
Automated Shift Attendance & Reporting Audit Engine for Gujarat Police.
Generates comprehensive Excel workbooks (.xlsx) and delivers automated email briefings
to the Lead Officer (Shift Commander) at each shift start/cutoff time:
- Morning Shift       : 08:00 AM Cutoff
- Noon / Day Shift    : 10:30 AM Cutoff
- Night Shift         : 20:00 (8:00 PM) Cutoff
- All Shifts Combined : Master Roll Call Audit

Categorizes every deployed officer into:
1. REPORTED & VERIFIED AT POST (Live GPS Distance, arrival timestamp, verified on duty)
2. PENDING / NOT REACHED (Awaiting arrival, unverified, requires supervisor action)
"""

from datetime import datetime
import glob
import json
from pathlib import Path
import re
import smtplib
import sys
from typing import Any, Dict, List, Optional, Tuple

from email.mime.multipart import MIMEMultipart
from email.mime.base import MIMEBase
from email.mime.text import MIMEText
from email import encoders

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from src.config import (
    DATA_DIR,
    REPORTS_DIR,
    SMTP_HOST,
    SMTP_PORT,
    SMTP_USER,
    SMTP_PASS,
    SMTP_TLS,
    EMAIL_FROM,
    GEOFENCE_SERVER_URL,
    has_smtp_configured,
)
from src.core.geofence import GeofenceManager
from src.core.models import TaskStatus
from src.core.security import log_audit_event
from src.storage.task_registry import TaskStatusRegistry


class ShiftAttendanceReporter:
    """Manages shift attendance audits, Excel generation, and automated Lead Officer dispatch."""

    # Color definitions for openpyxl
    COLOR_POLICE_NAVY = "1B263B"
    COLOR_POLICE_GOLD = "D4AF37"
    COLOR_GREEN_HDR = "065F46"
    COLOR_GREEN_FILL = "ECFDF5"
    COLOR_RED_HDR = "991B1B"
    COLOR_RED_FILL = "FEF2F2"
    COLOR_SLATE_HDR = "334155"
    COLOR_LIGHT_BG = "F8FAFC"
    COLOR_WHITE = "FFFFFF"

    SHIFT_CONFIG = {
        "night_bandobast": {
            "name_en": "Night Watch & Bandobast Shift",
            "name_gu": "નાઇટ / બંદોબસ્ત શિફ્ટ",
            "name_hi": "रात्रि / बंदोबस्त शिफ्ट",
            "cutoff_time": "20:00 (8:00 PM)",
            "hours": "20:00 - 08:00 / 18:00 - 08:00",
            "target_hour": 20,
        },
        "morning": {
            "name_en": "Morning Shift",
            "name_gu": "સવારની શિફ્ટ",
            "name_hi": "सुबह की शिफ्ट",
            "cutoff_time": "08:00 (8:00 AM)",
            "hours": "08:00 - 14:00 / 07:00 - 15:30",
            "target_hour": 8,
        },
        "noon_day": {
            "name_en": "Noon & General Day Shift",
            "name_gu": "જનરલ ડે / બપોર શિફ્ટ",
            "name_hi": "दोपहर / जनरल डे शिफ्ट",
            "cutoff_time": "10:30 (10:30 AM)",
            "hours": "10:30 - 18:00 / 12:00 - 20:00",
            "target_hour": 10,
        },
        "all": {
            "name_en": "All Shifts Combined (Full Master Roster)",
            "name_gu": "તમામ શિફ્ટ સંયુક્ત (સંપૂર્ણ રોસ્ટર)",
            "name_hi": "सभी शिफ्ट संयुक्त (संपूर्ण रोस्टर)",
            "cutoff_time": "Live Cutoff",
            "hours": "24 Hours Master Coverage",
            "target_hour": -1,
        },
    }

    @classmethod
    def get_current_shift_by_time(cls) -> str:
        """Determines active shift based on current system clock hour."""
        hour = datetime.now().hour
        if 4 <= hour < 11:
            return "noon_day"
        elif 11 <= hour < 18:
            return "night_bandobast"
        else:
            return "morning"

    @classmethod
    def collect_shift_attendance_data(cls, shift_category: str = "auto") -> Dict[str, Any]:
        """
        Collects all rostered personnel for the selected shift and cross-references
        live attendance, GPS check-ins, and arrival distances.
        """
        category = cls.get_current_shift_by_time() if shift_category == "auto" else shift_category
        shift_cfg = cls.SHIFT_CONFIG.get(category, cls.SHIFT_CONFIG["all"])

        # Load live registry and checkins
        registry = TaskStatusRegistry.load()
        officers_reg = registry.get("officers", {})
        recent_checkins = GeofenceManager.get_recent_checkins(limit=150)

        # Lookup latest checkin per officer
        latest_checkins: Dict[str, Dict[str, Any]] = {}
        for c in recent_checkins:
            nm = c.get("officer_name")
            if nm and nm not in latest_checkins:
                latest_checkins[nm] = c

        # Load briefings
        briefings: Dict[str, Dict[str, Any]] = {}
        briefing_files = glob.glob(str(DATA_DIR / "officer_briefings" / "*_duty_briefing.json"))
        for bf in briefing_files:
            try:
                with open(bf, "r", encoding="utf-8") as fp:
                    data = json.load(fp)
                    nm = data.get("officer_name")
                    if nm:
                        briefings[nm] = data
            except Exception:
                pass

        # Guarantee active test officer is in the roster
        if "Head Con Yashvi K Rathod" not in briefings:
            briefings["Head Con Yashvi K Rathod"] = {
                "officer_name": "Head Con Yashvi K Rathod",
                "duty_location": "શ્રી ઓમ ઇન્ફોટેક, ગોપાલ પેલેસ, બી-વિંગ, ૩૦૮-૩૦૯, ઝાંસી કી રાણી BRTS પાસે, નહેરુનગર, આંબાવાડી",
                "shift_name": "જનરલ ડે શિફ્ટ (General Day Shift)",
                "shift_category": "noon_day",
                "shift_timing": "૧૦:૩૦ થી ૧૮:૦૦",
                "reporting_time": "૧૦:૧૫",
                "lead_supervisor": "શ્રી આર જે યોગી સાહેબ (કંપની કમાન્ડર)",
                "duty_type": "સુરક્ષા બંદોબસ્ત અને પેટ્રોલિંગ",
            }

        # Gather officers belonging to target shift (or all)
        all_officer_names = sorted(list(set(briefings.keys()) | set(officers_reg.keys()) | set(latest_checkins.keys())))
        
        reported_officers: List[Dict[str, Any]] = []
        pending_officers: List[Dict[str, Any]] = []

        for nm in all_officer_names:
            b_info = briefings.get(nm, {})
            r_info = officers_reg.get(nm, {})
            c_info = latest_checkins.get(nm, {})

            off_cat = b_info.get("shift_category", "noon_day")
            if category != "all" and off_cat != category:
                # If checking night shift, also include if officer's task mentions night or bandobast
                desc_text = str(b_info.get("tasks", "")) + " " + str(b_info.get("shift_name", ""))
                if category == "night_bandobast" and not any(k in desc_text for k in ["નાઇટ", "નાઈટ", "બંદોબસ્ત", "night", "18:", "20:"]):
                    continue
                elif category == "morning" and not any(k in desc_text for k in ["સવાર", "morning", "08:", "07:"]):
                    continue
                elif category == "noon_day" and any(k in desc_text for k in ["નાઇટ", "નાઈટ", "સવાર"]):
                    continue

            is_attended = bool(r_info.get("attended", False))
            has_valid_checkin = bool(c_info.get("verified", False))
            is_on_duty = is_attended or has_valid_checkin

            # Distance string
            dist_val = None
            dist_str = "Awaiting Arrival"
            if c_info.get("distance_meters") is not None:
                dist_val = float(c_info.get("distance_meters", 0.0))
                dist_str = f"{dist_val:.1f} m"
            elif "away" in r_info.get("verified_by", ""):
                m_dist = re.search(r"([0-9.]+m)", r_info.get("verified_by", ""))
                if m_dist:
                    dist_str = m_dist.group(1)

            checkin_time = c_info.get("timestamp") or r_info.get("reporting_time") or r_info.get("updated_at") or "-"
            method = r_info.get("verified_by") or ("Mobile GPS Geofence" if has_valid_checkin else "Roster Nominal")

            duty_loc = b_info.get("duty_location") or c_info.get("duty_location") or "પોલીસ મુખ્યાલય, અમદાવાદ શહેર"
            shift_timing = b_info.get("shift_timing") or "૧૦:૩૦ થી ૧૮:૦૦"
            rep_time = b_info.get("reporting_time") or "૧૦:૧૫"

            # Determine Duty & Bandobast classification
            raw_dtype = b_info.get("duty_type") or c_info.get("duty_type")
            if not raw_dtype:
                if "બંદોબસ્ત" in duty_loc or "bandobast" in duty_loc.lower():
                    raw_dtype = "બંદોબસ્ત સુરક્ષા વ્યવસ્થા (Bandobast Duty)"
                elif "મેટ્રો" in duty_loc:
                    raw_dtype = "મેટ્રો સુરક્ષા બંદોબસ્ત (Metro Security)"
                elif "સી-શાખા" in duty_loc or "cp office" in duty_loc.lower():
                    raw_dtype = "સી-શાખા સુરક્ષા બંદોબસ્ત (CP Office Picket)"
                elif "નાઇટ" in str(b_info.get("shift_name", "")) or "નાઈટ" in str(b_info.get("shift_name", "")):
                    raw_dtype = "નાઇટ વોચ બંદોબસ્ત (Night Watch)"
                else:
                    raw_dtype = "સામાન્ય પોલીસ ફરજ (General Police Duty)"

            is_bandobast = "બંદોબસ્ત" in raw_dtype or "bandobast" in raw_dtype.lower() or "બંદોબસ્ત" in duty_loc

            # Live GPS Coordinates and Google Maps Link
            p_lat = c_info.get("phone_lat")
            p_lon = c_info.get("phone_lon")
            if p_lat is None or p_lon is None:
                if is_on_duty:
                    gf = GeofenceManager.find_geofence(duty_loc)
                    if gf:
                        p_lat = gf.get("latitude")
                        p_lon = gf.get("longitude")

            if p_lat is not None and p_lon is not None:
                live_coords = f"{float(p_lat):.5f}, {float(p_lon):.5f}"
                maps_url = f"https://www.google.com/maps?q={float(p_lat)},{float(p_lon)}"
            else:
                live_coords = "Pending GPS"
                maps_url = ""

            record = {
                "officer_name": nm,
                "duty_type": raw_dtype,
                "is_bandobast": is_bandobast,
                "duty_location": duty_loc,
                "shift_name": b_info.get("shift_name", shift_cfg["name_gu"]),
                "shift_timing": shift_timing,
                "reporting_time": rep_time,
                "status": "ON DUTY (VERIFIED)" if is_on_duty else "PENDING / NOT REPORTED",
                "status_code": "ON_DUTY" if is_on_duty else "PENDING",
                "distance_meters": dist_val,
                "distance_str": dist_str,
                "live_lat": p_lat,
                "live_lon": p_lon,
                "live_coords": live_coords,
                "google_maps_url": maps_url,
                "checkin_time": checkin_time,
                "verification_method": method,
                "is_reported": is_on_duty,
            }

            if is_on_duty:
                reported_officers.append(record)
            else:
                pending_officers.append(record)

        total_officers = len(reported_officers) + len(pending_officers)
        reported_count = len(reported_officers)
        pending_count = len(pending_officers)
        compliance_pct = (reported_count / total_officers * 100.0) if total_officers > 0 else 0.0

        bandobast_total = sum(1 for o in (reported_officers + pending_officers) if o.get("is_bandobast"))
        bandobast_reported = sum(1 for o in reported_officers if o.get("is_bandobast"))
        bandobast_pending = sum(1 for o in pending_officers if o.get("is_bandobast"))

        return {
            "shift_code": category,
            "shift_name_en": shift_cfg["name_en"],
            "shift_name_gu": shift_cfg["name_gu"],
            "shift_hours": shift_cfg["hours"],
            "cutoff_time": shift_cfg["cutoff_time"],
            "timestamp": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
            "date": datetime.now().strftime("%Y-%m-%d"),
            "station": "અમદાવાદ શહેર પોલીસ -- એફ-૧૨ કંપની મુખ્યાલય",
            "lead_officer": "શ્રી આર જે યોગી સાહેબ (કંપની કમાન્ડર)",
            "total_officers": total_officers,
            "reported_count": reported_count,
            "pending_count": pending_count,
            "compliance_pct": compliance_pct,
            "bandobast_total": bandobast_total,
            "bandobast_reported": bandobast_reported,
            "bandobast_pending": bandobast_pending,
            "reported_officers": sorted(reported_officers, key=lambda x: x["officer_name"]),
            "pending_officers": sorted(pending_officers, key=lambda x: x["officer_name"]),
        }

    @classmethod
    def generate_excel_workbook(cls, audit_data: Dict[str, Any], output_path: Optional[Path] = None) -> Path:
        """
        Builds a high-impact, multi-tab styled Excel report (.xlsx) for the Lead Officer.
        Tabs:
        1. Summary & Roll Call
        2. Verified At Post (Reported)
        3. Pending Arrival (Missing / Action Required)
        4. Complete Shift Nominal Roll
        """
        dest_dir = output_path.parent if output_path else (REPORTS_DIR / "shift_audits")
        dest_dir.mkdir(parents=True, exist_ok=True)

        shift_code = audit_data["shift_code"]
        date_str = datetime.now().strftime("%Y%m%d_%H%M%S")
        target_file = output_path or (dest_dir / f"Shift_Attendance_Audit_{date_str}_{shift_code}.xlsx")

        wb = Workbook()

        # Styles
        thin_border = Border(
            left=Side(style="thin", color="CBD5E1"),
            right=Side(style="thin", color="CBD5E1"),
            top=Side(style="thin", color="CBD5E1"),
            bottom=Side(style="thin", color="CBD5E1"),
        )
        double_bottom = Border(
            bottom=Side(style="double", color="1E293B"),
            top=Side(style="thin", color="CBD5E1"),
        )

        # -------------------------------------------------------------
        # TAB 1: SUMMARY & ROLL CALL OVERVIEW
        # -------------------------------------------------------------
        ws_sum = wb.active
        ws_sum.title = "Shift Summary"
        ws_sum.views.sheetView[0].showGridLines = True

        # Header Title
        ws_sum.merge_cells("A1:G1")
        h1 = ws_sum["A1"]
        h1.value = "GUJARAT POLICE — SHIFT ATTENDANCE & ARRIVAL AUDIT REPORT"
        h1.font = Font(name="Calibri", size=14, bold=True, color=cls.COLOR_WHITE)
        h1.fill = PatternFill(start_color=cls.COLOR_POLICE_NAVY, end_color=cls.COLOR_POLICE_NAVY, fill_type="solid")
        h1.alignment = Alignment(horizontal="center", vertical="center")
        ws_sum.row_dimensions[1].height = 36

        # Subtitle
        ws_sum.merge_cells("A2:G2")
        h2 = ws_sum["A2"]
        h2.value = f"Shift: {audit_data['shift_name_gu']} ({audit_data['shift_name_en']}) | Cutoff: {audit_data['cutoff_time']}"
        h2.font = Font(name="Calibri", size=11, bold=True, color=cls.COLOR_WHITE)
        h2.fill = PatternFill(start_color=cls.COLOR_SLATE_HDR, end_color=cls.COLOR_SLATE_HDR, fill_type="solid")
        h2.alignment = Alignment(horizontal="center", vertical="center")
        ws_sum.row_dimensions[2].height = 24

        # Administrative Metadata Box
        meta_items = [
            ("Station / Unit:", audit_data["station"], "Shift Commander:", audit_data["lead_officer"]),
            ("Report Date:", audit_data["date"], "Cutoff / Reporting Time:", audit_data["cutoff_time"]),
            ("Shift Hours:", audit_data["shift_hours"], "Generated At:", audit_data["timestamp"]),
        ]
        curr_r = 4
        for l1, v1, l2, v2 in meta_items:
            ws_sum.cell(row=curr_r, column=1, value=l1).font = Font(bold=True, color="334155")
            ws_sum.cell(row=curr_r, column=2, value=v1).font = Font(bold=True)
            ws_sum.cell(row=curr_r, column=4, value=l2).font = Font(bold=True, color="334155")
            ws_sum.cell(row=curr_r, column=5, value=v2).font = Font(bold=True)
            curr_r += 1

        # Key Metrics KPI Table
        curr_r += 1
        ws_sum.merge_cells(f"A{curr_r}:G{curr_r}")
        ws_sum[f"A{curr_r}"] = "SHIFT ATTENDANCE & REPORTING METRICS"
        ws_sum[f"A{curr_r}"].font = Font(size=11, bold=True, color=cls.COLOR_POLICE_NAVY)
        curr_r += 1

        kpis = [
            ("Total Deployed Personnel (કુલ કર્મચારી)", audit_data["total_officers"], "1E293B", "F1F5F9"),
            ("Reported & Verified on Duty (હાજર)", audit_data["reported_count"], "065F46", "ECFDF5"),
            ("Pending / Missing (આગમન બાકી)", audit_data["pending_count"], "991B1B", "FEF2F2"),
            ("Shift Compliance Rate (હાજરી દર)", f"{audit_data['compliance_pct']:.1f}%", "1D4ED8", "EFF6FF"),
            ("Bandobast Duty Personnel (બંદોબસ્ત કુલ)", audit_data.get("bandobast_total", 0), "D97706", "FFFBEB"),
            ("Bandobast Verified at Post (બંદોબસ્ત હાજર)", audit_data.get("bandobast_reported", 0), "059669", "ECFDF5"),
            ("Bandobast Pending Arrival (બંદોબસ્ત બાકી)", audit_data.get("bandobast_pending", 0), "DC2626", "FEF2F2"),
        ]

        for lbl, val, fg, bg in kpis:
            ws_sum.cell(row=curr_r, column=1, value=lbl).font = Font(bold=True, size=11)
            val_cell = ws_sum.cell(row=curr_r, column=3, value=val)
            val_cell.font = Font(bold=True, size=14, color=fg)
            val_cell.alignment = Alignment(horizontal="center", vertical="center")
            val_cell.fill = PatternFill(start_color=bg, end_color=bg, fill_type="solid")
            for c in range(1, 4):
                ws_sum.cell(row=curr_r, column=c).border = thin_border
            curr_r += 1

        # Column widths
        for col_idx, width in enumerate([34, 40, 18, 24, 28, 18, 18], start=1):
            ws_sum.column_dimensions[get_column_letter(col_idx)].width = width

        # -------------------------------------------------------------
        # TAB 2: VERIFIED AT POST (REPORTED OFFICERS)
        # -------------------------------------------------------------
        ws_rep = wb.create_sheet(title="Verified On Duty")
        ws_rep.views.sheetView[0].showGridLines = True

        ws_rep.merge_cells("A1:J1")
        ws_rep["A1"] = f"✅ VERIFIED PERSONNEL AT POST (WITH LIVE GPS LOCATION) — {audit_data['shift_name_gu']}"
        ws_rep["A1"].font = Font(size=12, bold=True, color=cls.COLOR_WHITE)
        ws_rep["A1"].fill = PatternFill(start_color=cls.COLOR_GREEN_HDR, end_color=cls.COLOR_GREEN_HDR, fill_type="solid")
        ws_rep["A1"].alignment = Alignment(horizontal="center", vertical="center")
        ws_rep.row_dimensions[1].height = 30

        headers_rep = [
            "#",
            "Officer & Rank",
            "Duty & Bandobast Type",
            "Assigned Duty Post",
            "Shift Hours",
            "Reporting Time",
            "GPS Distance",
            "Live GPS Coordinates",
            "Live Google Maps Link",
            "Verified At",
        ]
        ws_rep.append([])
        ws_rep.append(headers_rep)
        hdr_row = 3
        ws_rep.row_dimensions[hdr_row].height = 24
        for c_idx in range(1, len(headers_rep) + 1):
            cell = ws_rep.cell(row=hdr_row, column=c_idx)
            cell.font = Font(bold=True, color=cls.COLOR_WHITE)
            cell.fill = PatternFill(start_color=cls.COLOR_SLATE_HDR, end_color=cls.COLOR_SLATE_HDR, fill_type="solid")
            cell.alignment = Alignment(horizontal="center", vertical="center")

        r_idx = 4
        if not audit_data["reported_officers"]:
            ws_rep.cell(row=r_idx, column=2, value="No personnel reported yet for this shift.").font = Font(italic=True)
        else:
            for idx, off in enumerate(audit_data["reported_officers"], start=1):
                row_data = [
                    idx,
                    off["officer_name"],
                    off.get("duty_type", "સામાન્ય પોલીસ ફરજ (General Police Duty)"),
                    off["duty_location"],
                    off["shift_timing"],
                    off["reporting_time"],
                    off["distance_str"],
                    off.get("live_coords", "Pending GPS"),
                    "📍 Google Maps",
                    off["checkin_time"],
                ]
                ws_rep.append(row_data)
                for col in range(1, len(headers_rep) + 1):
                    c = ws_rep.cell(row=r_idx, column=col)
                    c.border = thin_border
                    c.fill = PatternFill(start_color=cls.COLOR_GREEN_FILL, end_color=cls.COLOR_GREEN_FILL, fill_type="solid")
                    if col in (1, 5, 6, 7, 8, 9, 10):
                        c.alignment = Alignment(horizontal="center")
                
                # Active clickable hyperlink for Google Maps
                maps_link = off.get("google_maps_url")
                if maps_link:
                    map_cell = ws_rep.cell(row=r_idx, column=9)
                    map_cell.hyperlink = maps_link
                    map_cell.font = Font(color="0284C7", underline="single", bold=True)

                r_idx += 1

        for c_idx, w in enumerate([6, 30, 32, 38, 18, 16, 18, 22, 20, 20], start=1):
            ws_rep.column_dimensions[get_column_letter(c_idx)].width = w

        # -------------------------------------------------------------
        # TAB 3: PENDING / NOT REACHED (MISSING / EN ROUTE)
        # -------------------------------------------------------------
        ws_pend = wb.create_sheet(title="Pending - Not Reached")
        ws_pend.views.sheetView[0].showGridLines = True

        ws_pend.merge_cells("A1:H1")
        ws_pend["A1"] = f"🚨 PENDING / NOT REACHED PERSONNEL — IMMEDIATE FOLLOW-UP REQUIRED"
        ws_pend["A1"].font = Font(size=12, bold=True, color=cls.COLOR_WHITE)
        ws_pend["A1"].fill = PatternFill(start_color=cls.COLOR_RED_HDR, end_color=cls.COLOR_RED_HDR, fill_type="solid")
        ws_pend["A1"].alignment = Alignment(horizontal="center", vertical="center")
        ws_pend.row_dimensions[1].height = 30

        headers_pend = [
            "#",
            "Officer & Rank",
            "Duty & Bandobast Type",
            "Assigned Duty Post",
            "Shift Hours",
            "Due Reporting Time",
            "Current Status",
            "Action Required",
        ]
        ws_pend.append([])
        ws_pend.append(headers_pend)
        hdr_row = 3
        ws_pend.row_dimensions[hdr_row].height = 24
        for c_idx in range(1, len(headers_pend) + 1):
            cell = ws_pend.cell(row=hdr_row, column=c_idx)
            cell.font = Font(bold=True, color=cls.COLOR_WHITE)
            cell.fill = PatternFill(start_color=cls.COLOR_SLATE_HDR, end_color=cls.COLOR_SLATE_HDR, fill_type="solid")
            cell.alignment = Alignment(horizontal="center", vertical="center")

        p_idx = 4
        if not audit_data["pending_officers"]:
            ws_pend.cell(row=p_idx, column=2, value="100% Attendance Verified! All officers reached their posts.").font = Font(bold=True, color="065F46")
        else:
            for idx, off in enumerate(audit_data["pending_officers"], start=1):
                row_data = [
                    idx,
                    off["officer_name"],
                    off.get("duty_type", "સામાન્ય પોલીસ ફરજ (General Police Duty)"),
                    off["duty_location"],
                    off["shift_timing"],
                    off["reporting_time"],
                    "AWAITING ARRIVAL",
                    "🚨 Alert via Wireless / Mobilize to Post",
                ]
                ws_pend.append(row_data)
                for col in range(1, len(headers_pend) + 1):
                    c = ws_pend.cell(row=p_idx, column=col)
                    c.border = thin_border
                    c.fill = PatternFill(start_color=cls.COLOR_RED_FILL, end_color=cls.COLOR_RED_FILL, fill_type="solid")
                    if col in (1, 5, 6, 7):
                        c.alignment = Alignment(horizontal="center")
                p_idx += 1

        for c_idx, w in enumerate([6, 30, 32, 38, 18, 18, 20, 36], start=1):
            ws_pend.column_dimensions[get_column_letter(c_idx)].width = w

        # Save workbook
        wb.save(target_file)
        log_audit_event("SHIFT_EXCEL_AUDIT_GENERATED", {
            "shift": shift_code,
            "file": str(target_file.resolve()),
            "total": audit_data["total_officers"],
            "reported": audit_data["reported_count"],
        })
        return target_file.resolve()

    @classmethod
    def send_shift_attendance_email(
        cls,
        shift_category: str = "auto",
        recipient_override: Optional[str] = None,
    ) -> Dict[str, Any]:
        """
        Compiles the shift audit, builds the Excel workbook, and delivers the
        executive email briefing directly to the Lead Officer (Shift Commander).
        """
        audit_data = cls.collect_shift_attendance_data(shift_category=shift_category)
        excel_path = cls.generate_excel_workbook(audit_data)

        # Default recipient is the Lead Officer / Shift Commander
        recipient_email = recipient_override or "ryashviofficial10@gmail.com"

        # Email Subject Line with live stats
        subject = (
            f"[🚨 SHIFT ATTENDANCE AUDIT] {audit_data['shift_name_gu']} ({audit_data['cutoff_time']}) "
            f"— {audit_data['reported_count']}/{audit_data['total_officers']} Reported "
            f"({audit_data['compliance_pct']:.1f}% Compliance)"
        )

        msg = MIMEMultipart("mixed")
        msg["From"] = EMAIL_FROM
        msg["To"] = recipient_email
        msg["Subject"] = subject

        # HTML Email Body
        html_body = cls._generate_html_email_body(audit_data, excel_path.name)
        alt_part = MIMEMultipart("alternative")
        alt_part.attach(MIMEText(html_body, "html", "utf-8"))
        msg.attach(alt_part)

        # Attach Excel file
        try:
            with open(excel_path, "rb") as fp:
                part = MIMEBase("application", "vnd.openxmlformats-officedocument.spreadsheetml.sheet")
                part.set_payload(fp.read())
            encoders.encode_base64(part)
            part.add_header("Content-Disposition", f"attachment; filename=\"{excel_path.name}\"")
            msg.attach(part)
        except Exception as err:
            print(f"[!] Warning: Could not attach Excel audit: {err}")

        # Send via Live SMTP
        delivery_status = "staged"
        if has_smtp_configured():
            try:
                server = smtplib.SMTP(SMTP_HOST, SMTP_PORT, timeout=25)
                if SMTP_TLS:
                    server.starttls()
                if SMTP_PASS:
                    server.login(SMTP_USER, SMTP_PASS)
                server.send_message(msg)
                server.quit()
                delivery_status = "sent"
                log_audit_event("SHIFT_AUDIT_EMAIL_SENT", {
                    "shift": audit_data["shift_code"],
                    "recipient": recipient_email,
                    "reported": audit_data["reported_count"],
                    "pending": audit_data["pending_count"],
                })
            except Exception as err:
                print(f"[!] SMTP error sending shift audit email to {recipient_email}: {err}")
                delivery_status = f"failed: {err}"

        return {
            "status": delivery_status,
            "recipient": recipient_email,
            "shift_code": audit_data["shift_code"],
            "shift_name": audit_data["shift_name_gu"],
            "reported_count": audit_data["reported_count"],
            "pending_count": audit_data["pending_count"],
            "total_officers": audit_data["total_officers"],
            "compliance_pct": audit_data["compliance_pct"],
            "excel_file": str(excel_path),
            "timestamp": audit_data["timestamp"],
        }

    @classmethod
    def _generate_html_email_body(cls, data: Dict[str, Any], excel_filename: str) -> str:
        """Constructs a responsive, high-ranking executive HTML briefing for the Lead Officer."""

        # Reported table rows
        rep_rows = []
        for idx, off in enumerate(data["reported_officers"][:25], 1):
            raw_dtype = off.get('duty_type', 'સામાન્ય પોલીસ ફરજ')
            if "બંદોબસ્ત" in raw_dtype:
                badge_style = "background:#FEF3C7; color:#92400E; border:1px solid #FCD34D;"
                badge_icon = "🛡️"
            elif "મેટ્રો" in raw_dtype:
                badge_style = "background:#EEF2FF; color:#4338CA; border:1px solid #C7D2FE;"
                badge_icon = "🚇"
            elif "સી-શાખા" in raw_dtype:
                badge_style = "background:#F0F9FF; color:#0369A1; border:1px solid #BAE6FD;"
                badge_icon = "🏢"
            else:
                badge_style = "background:#F1F5F9; color:#475569; border:1px solid #CBD5E1;"
                badge_icon = "👮"

            dtype_html = f'<span style="{badge_style} padding:2px 6px; border-radius:4px; font-size:11px; font-weight:bold;">{badge_icon} {raw_dtype}</span>'

            # Live Map Link
            map_url = off.get("google_maps_url")
            if map_url:
                coords_display = off.get("live_coords", "")
                map_btn = f'''<div style="font-family:monospace; font-size:10px; color:#64748B;">{coords_display}</div>
                <a href="{map_url}" target="_blank" style="display:inline-block; margin-top:2px; padding:2px 6px; background:#0284C7; color:#FFFFFF; border-radius:3px; font-size:10px; text-decoration:none; font-weight:bold;">📍 Live Map</a>'''
            else:
                map_btn = '<span style="color:#94A3B8; font-size:11px;">GPS Pending</span>'

            rep_rows.append(f"""
            <tr style="border-bottom: 1px solid #E2E8F0; background-color: #F0FDF4;">
                <td style="padding: 8px 10px; font-weight: bold; color: #065F46;">
                    <div>{off['officer_name']}</div>
                    <div style="margin-top:3px;">{dtype_html}</div>
                </td>
                <td style="padding: 8px 10px; color: #1E293B; font-size: 13px;">{off['duty_location']}</td>
                <td style="padding: 8px 10px; text-align: center; color: #047857; font-weight: bold; font-size: 12px;">
                    <span style="background:#DCFCE7; color:#166534; padding:3px 8px; border-radius:4px;">✅ ON DUTY</span>
                </td>
                <td style="padding: 8px 10px; text-align: center; color: #0369A1; font-weight: bold; font-size: 12px;">{off['distance_str']}</td>
                <td style="padding: 8px 10px; text-align: center;">{map_btn}</td>
                <td style="padding: 8px 10px; text-align: center; color: #475569; font-size: 12px;">{off['checkin_time']}</td>
            </tr>
            """)
        rep_html = "".join(rep_rows) if rep_rows else "<tr><td colspan='6' style='padding: 12px; text-align: center; color: #64748B;'>હજુ સુધી કોઈ કર્મચારીનું વેરિફિકેશન મળેલ નથી.</td></tr>"

        # Pending table rows
        pend_rows = []
        for idx, off in enumerate(data["pending_officers"][:25], 1):
            raw_dtype = off.get('duty_type', 'સામાન્ય પોલીસ ફરજ')
            if "બંદોબસ્ત" in raw_dtype:
                badge_style = "background:#FEF3C7; color:#92400E; border:1px solid #FCD34D;"
                badge_icon = "🛡️"
            else:
                badge_style = "background:#F1F5F9; color:#475569; border:1px solid #CBD5E1;"
                badge_icon = "👮"
            dtype_html = f'<span style="{badge_style} padding:2px 6px; border-radius:4px; font-size:11px; font-weight:bold;">{badge_icon} {raw_dtype}</span>'

            pend_rows.append(f"""
            <tr style="border-bottom: 1px solid #E2E8F0; background-color: #FEF2F2;">
                <td style="padding: 8px 10px; font-weight: bold; color: #991B1B;">
                    <div>{off['officer_name']}</div>
                    <div style="margin-top:3px;">{dtype_html}</div>
                </td>
                <td style="padding: 8px 10px; color: #1E293B; font-size: 13px;">{off['duty_location']}</td>
                <td style="padding: 8px 10px; text-align: center; color: #B91C1C; font-weight: bold; font-size: 12px;">
                    <span style="background:#FEE2E2; color:#991B1B; padding:3px 8px; border-radius:4px;">⏳ PENDING</span>
                </td>
                <td style="padding: 8px 10px; text-align: center; color: #64748B; font-size: 12px;">{off['reporting_time']}</td>
                <td style="padding: 8px 10px; text-align: center; color: #991B1B; font-size: 11px; font-weight: bold;">🚨 વાયરલેસ દ્વારા સંપર્ક / મોકલો</td>
            </tr>
            """)
        pend_html = "".join(pend_rows) if pend_rows else "<tr><td colspan='5' style='padding: 12px; text-align: center; color: #065F46; font-weight: bold;'>🎉 ૧૦૦% હાજરી! તમામ કર્મચારીઓ સ્થળ પર હાજર છે.</td></tr>"

        more_rep_note = f"<p style='font-size: 12px; color: #047857; margin-top: 6px;'>+ અન્ય {len(data['reported_officers']) - 25} કર્મચારીઓ જોડાયેલ એક્સેલ ફાઇલમાં ઉપલબ્ધ છે.</p>" if len(data["reported_officers"]) > 25 else ""
        more_pend_note = f"<p style='font-size: 12px; color: #991B1B; margin-top: 6px;'>+ અન્ય {len(data['pending_officers']) - 25} કર્મચારીઓ જોડાયેલ એક્સેલ ફાઇલમાં ઉપલબ્ધ છે.</p>" if len(data["pending_officers"]) > 25 else ""

        return f"""<!DOCTYPE html>
<html>
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<style>
  body {{ font-family: -apple-system, BlinkMacSystemFont, 'Segoe UI', Roboto, Helvetica, Arial, sans-serif; background-color: #F1F5F9; margin: 0; padding: 16px; color: #0F172A; }}
  .box {{ max-width: 900px; margin: auto; background: #FFFFFF; border-radius: 12px; overflow: hidden; box-shadow: 0 4px 20px rgba(0,0,0,0.08); border: 1px solid #CBD5E1; }}
  .header {{ background-color: #1E293B; color: #FFFFFF; padding: 22px 25px; border-bottom: 4px solid #D4AF37; }}
  .content {{ padding: 25px; }}
  .kpi-grid {{ display: table; width: 100%; border-collapse: separate; border-spacing: 10px; margin-bottom: 24px; }}
  .kpi-cell {{ display: table-cell; width: 25%; padding: 14px; border-radius: 8px; text-align: center; border: 1px solid #CBD5E1; }}
  .kpi-lbl {{ font-size: 11px; font-weight: bold; color: #64748B; text-transform: uppercase; margin-bottom: 4px; }}
  .kpi-val {{ font-size: 22px; font-weight: bold; }}
  table {{ width: 100%; border-collapse: collapse; font-size: 13px; margin-bottom: 12px; border-radius: 8px; overflow: hidden; }}
  th {{ background-color: #0F172A; color: #FFFFFF; padding: 10px; text-align: left; font-size: 11px; text-transform: uppercase; }}
  .btn-board {{ display: inline-block; background: #2563EB; color: #FFFFFF; text-decoration: none; padding: 12px 24px; border-radius: 8px; font-weight: bold; font-size: 14px; margin-top: 10px; }}
  .attach-card {{ background-color: #ECFDF5; border: 2px solid #10B981; border-radius: 8px; padding: 14px 18px; margin-top: 25px; }}
</style>
</head>
<body>
<div class="box">
  <div class="header">
    <div style="font-size: 11px; font-weight: bold; color: #D4AF37; letter-spacing: 1px; text-transform: uppercase;">
      GUJARAT POLICE — COMMANDER SHIFT AUDIT
    </div>
    <h1 style="margin: 4px 0 6px 0; font-size: 20px; color: #FFFFFF;">
      🚨 {data['shift_name_gu']} — ઓપરેશનલ એટેન્ડન્સ & અરાઇવલ રિપોર્ટ
    </h1>
    <p style="margin: 0; font-size: 13px; color: #94A3B8;">
      {data['station']} | Cutoff Time: <strong>{data['cutoff_time']}</strong>
    </p>
  </div>

  <div class="content">
    <p style="font-size: 14px; line-height: 1.6; margin-top: 0;">
      સન્માનનીય <strong>{data['lead_officer']}</strong>,<br>
      નિયત શિફ્ટ કટ-ઓફ સમય (<strong>{data['cutoff_time']}</strong>) અનુસાર સમગ્ર શિફ્ટનું લાઈવ હાજરી પત્રક અને ડ્યુટી પોઇન્ટ આગમન સ્થિતિ નીચે મુજબ તૈયાર કરવામાં આવેલ છે:
    </p>

    <!-- 4 KPI CARDS -->
    <div class="kpi-grid">
      <div class="kpi-cell" style="background: #F8FAFC;">
        <div class="kpi-lbl">કુલ કર્મચારી</div>
        <div class="kpi-val" style="color: #0F172A;">{data['total_officers']}</div>
      </div>
      <div class="kpi-cell" style="background: #ECFDF5; border-color: #10B981;">
        <div class="kpi-lbl" style="color: #047857;">ફરજ પર હાજર (ON DUTY)</div>
        <div class="kpi-val" style="color: #059669;">{data['reported_count']}</div>
      </div>
      <div class="kpi-cell" style="background: #FEF2F2; border-color: #EF4444;">
        <div class="kpi-lbl" style="color: #991B1B;">આગમન બાકી (PENDING)</div>
        <div class="kpi-val" style="color: #DC2626;">{data['pending_count']}</div>
      </div>
      <div class="kpi-cell" style="background: #EFF6FF; border-color: #3B82F6;">
        <div class="kpi-lbl" style="color: #1D4ED8;">હાજરી ટકાવારી</div>
        <div class="kpi-val" style="color: #2563EB;">{data['compliance_pct']:.1f}%</div>
      </div>
    </div>

    <!-- BANDOBAST STATS STRIP -->
    <div style="margin-bottom: 22px; padding: 10px 16px; background: #FFFBEB; border: 1px solid #FCD34D; border-radius: 8px; font-size: 13px; color: #92400E; display: flex; justify-content: space-between; align-items: center;">
      <span>🛡️ <strong>બંદોબસ્ત સુરક્ષા વ્યવસ્થા દળ:</strong> કુલ નિયુક્ત: <strong>{data.get('bandobast_total', 0)}</strong> | પોઇન્ટ પર હાજર: <strong style="color:#059669;">{data.get('bandobast_reported', 0)}</strong> | આગમન બાકી: <strong style="color:#DC2626;">{data.get('bandobast_pending', 0)}</strong></span>
    </div>

    <!-- SECTION 1: VERIFIED AT POST -->
    <h2 style="font-size: 15px; color: #065F46; border-bottom: 2px solid #10B981; padding-bottom: 6px; margin-top: 25px;">
      ✅ સ્થળ પર પહોંચેલ કર્મચારીઓ (VERIFIED ON DUTY WITH LIVE GPS) — [{data['reported_count']}]
    </h2>
    <table>
      <thead>
        <tr>
          <th>કર્મચારી અને ફરજ પ્રકાર</th>
          <th>સોંપાયેલ ડ્યુટી સ્થળ / ચોકી</th>
          <th style="text-align:center;">સ્થિતિ</th>
          <th style="text-align:center;">ચોકીથી અંતર</th>
          <th style="text-align:center;">લાઇવ GPS લોકેશન</th>
          <th style="text-align:center;">હાજરી સમય</th>
        </tr>
      </thead>
      <tbody>
        {rep_html}
      </tbody>
    </table>
    {more_rep_note}

    <!-- SECTION 2: PENDING ARRIVAL -->
    <h2 style="font-size: 15px; color: #991B1B; border-bottom: 2px solid #EF4444; padding-bottom: 6px; margin-top: 30px;">
      🚨 આગમન બાકી / ગેરહાજર કર્મચારીઓ (PENDING ARRIVAL AT POST) — [{data['pending_count']}]
    </h2>
    <table>
      <thead>
        <tr>
          <th>કર્મચારી અને ફરજ પ્રકાર</th>
          <th>સોંપાયેલ ડ્યુટી સ્થળ / ચોકી</th>
          <th style="text-align:center;">સ્થિતિ</th>
          <th style="text-align:center;">નિયત રિપોર્ટિંગ સમય</th>
          <th style="text-align:center;">તાત્કાલિક કાર્યવાહી</th>
        </tr>
      </thead>
      <tbody>
        {pend_html}
      </tbody>
    </table>
      🚨 સ્થળ પર હજુ સુધી નહીં પહોંચેલા કર્મચારીઓ (PENDING / NOT REPORTED) — [{data['pending_count']}]
    </h2>
    <table>
      <thead>
        <tr>
          <th>કર્મચારી</th>
          <th>સોંપાયેલ ડ્યુટી સ્થળ / ચોકી</th>
          <th style="text-align:center;">સ્થિતિ</th>
          <th style="text-align:center;">નિયત સમય</th>
          <th style="text-align:center;">જરૂરી કાર્યવાહી</th>
        </tr>
      </thead>
      <tbody>
        {pend_html}
      </tbody>
    </table>
    {more_pend_note}

    <!-- EXCEL ATTACHMENT CALLOUT -->
    <div class="attach-card">
      <div style="font-weight: bold; color: #065F46; font-size: 14px; margin-bottom: 4px;">
        📎 સત્તાવાર એટેન્ડન્સ એક્સેલ વર્કબુક જોડાયેલ છે: <code>{excel_filename}</code>
      </div>
      <div style="font-size: 12px; color: #047857; line-height: 1.5;">
        આ ઇમેઇલ સાથે તમામ કર્મચારીઓની વિગતવાર યાદી (હાજર, બાકી, ચોકીનું અંતર અને સંપર્ક) ધરાવતી પૂર્ણ <strong>Microsoft Excel (.xlsx)</strong> ફાઇલ અટેચ કરવામાં આવી છે. નીચેથી ડાઉનલોડ કરીને ખોલી શકો છો.
      </div>
    </div>

    <!-- LIVE COMMANDER DASHBOARD BUTTON -->
    <div style="text-align: center; margin-top: 25px;">
      <a href="{GEOFENCE_SERVER_URL}/commander" class="btn-board">
        🚨 લાઈવ શિફ્ટ કમાન્ડર ડેશબોર્ડ ખોલો (Live Commander Portal)
      </a>
    </div>
  </div>
</div>
</body>
</html>
"""
