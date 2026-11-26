"""
Lead Officer / Shift Commander Operational Attendance & Duty Dashboard.
Provides a comprehensive, unified command center view inside the terminal / AI Agent:
- Officers' assigned duty posts & locations
- Shift timings & mandatory reporting times
- Live operational status (IN PROGRESS / ON DUTY vs PENDING)
- Live Geofence GPS Arrival Verification (distance in meters, verified timestamp)
- Executive shift overview metrics & attendance compliance rate
"""

from datetime import datetime
import glob
import json
from pathlib import Path
import re
import sys
import textwrap
from typing import Any, Dict, List, Optional, Tuple

# Ensure UTF-8 output on Windows terminal
if sys.platform == "win32":
    try:
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")
        sys.stderr.reconfigure(encoding="utf-8", errors="replace")
    except Exception:
        pass

from src.config import DATA_DIR
from src.core.geofence import GeofenceManager
from src.core.i18n import get_language, t
from src.storage.task_registry import TaskStatusRegistry


class LeadCommanderView:
    """Centralized Shift Commander Terminal View for real-time duty tracking & attendance."""

    WIDTH = 136

    @classmethod
    def get_roster_data(cls, filter_status: Optional[str] = None) -> Dict[str, Any]:
        """
        Aggregates operational roster data from TaskStatusRegistry, GeofenceManager,
        and individual duty briefings into a single unified dataset.
        """
        registry = TaskStatusRegistry.load()
        officers_reg = registry.get("officers", {})
        recent_checkins = GeofenceManager.get_recent_checkins(limit=100)

        # Build latest checkin lookup map per officer
        latest_checkins = {}
        for c in recent_checkins:
            name = c.get("officer_name")
            if name and name not in latest_checkins:
                latest_checkins[name] = c

        # Load all nominal duty briefings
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

        # Guarantee active field test officers are included in the roster
        if "Head Con Yashvi K Rathod" not in briefings:
            briefings["Head Con Yashvi K Rathod"] = {
                "officer_name": "Head Con Yashvi K Rathod",
                "duty_location": "શ્રી ઓમ ઇન્ફોટેક, ગોપાલ પેલેસ, બી-વિંગ, ૩૦૮-૩૦૯, ઝાંસી કી રાણી BRTS પાસે, નહેરુનગર, આંબાવાડી",
                "shift_name": "જનરલ ડે શિફ્ટ (General Day Shift)",
                "shift_timing": "૧૦:૩૦ થી ૧૮:૦૦",
                "reporting_time": "૧૦:૧૫",
                "lead_supervisor": "શ્રી આર જે યોગી સાહેબ (કંપની કમાન્ડર)",
                "duty_type": "સુરક્ષા બંદોબસ્ત અને પેટ્રોલિંગ",
            }

        # Combine all officer identifiers
        all_officer_names = sorted(list(set(briefings.keys()) | set(officers_reg.keys()) | set(latest_checkins.keys())))
        roster_rows: List[Dict[str, Any]] = []

        for nm in all_officer_names:
            b_info = briefings.get(nm, {})
            r_info = officers_reg.get(nm, {})
            c_info = latest_checkins.get(nm, {})

            # Check if verified on duty
            is_attended = bool(r_info.get("attended", False))
            has_valid_checkin = bool(c_info.get("verified", False))
            is_on_duty = is_attended or has_valid_checkin

            # Distance calculation & display
            dist_str = "Awaiting Check-in"
            if c_info.get("distance_meters") is not None:
                d_val = float(c_info.get("distance_meters", 0.0))
                if c_info.get("verified"):
                    dist_str = f"{d_val:.1f}m (VERIFIED)"
                else:
                    dist_str = f"{d_val:.1f}m (MISMATCH)"
            elif "away" in r_info.get("verified_by", ""):
                m_dist = re.search(r"([0-9.]+m)", r_info.get("verified_by", ""))
                if m_dist:
                    dist_str = f"{m_dist.group(1)} (VERIFIED)"

            # Timestamp & Verification method
            verif_time = c_info.get("timestamp") or r_info.get("reporting_time") or r_info.get("updated_at") or "Pending"
            verif_method = r_info.get("verified_by") or ("Mobile GPS Geofence" if has_valid_checkin else "Roster Dispatch")

            # Duty location & Shift Timing
            duty_loc = b_info.get("duty_location") or c_info.get("duty_location") or "પોલીસ મુખ્યાલય, અમદાવાદ શહેર"
            shift_timing = b_info.get("shift_timing") or "૧૦:૩૦ થી ૧૮:૦૦"
            rep_time = b_info.get("reporting_time") or "૧૦:૧૫"
            shift_display = f"{shift_timing} (Rep: {rep_time})"

            # Duty / Bandobast classification
            raw_dtype = b_info.get("duty_type") or c_info.get("duty_type")
            if not raw_dtype:
                if "બંદોબસ્ત" in duty_loc or "bandobast" in duty_loc.lower():
                    raw_dtype = "બંદોબસ્ત સુરક્ષા વ્યવસ્થા (Bandobast Duty)"
                elif "મેટ્રો" in duty_loc:
                    raw_dtype = "મેટ્રો સુરક્ષા બંદોબસ્ત (Metro Security)"
                elif "સી-શાખા" in duty_loc or "cp office" in duty_loc.lower():
                    raw_dtype = "સી-શાખા સુરક્ષા બંદોબસ્ત (CP Office Picket)"
                else:
                    raw_dtype = "સામાન્ય પોલીસ ફરજ (General Duty)"

            # Live GPS Coordinates
            p_lat = c_info.get("phone_lat")
            p_lon = c_info.get("phone_lon")
            if p_lat is None or p_lon is None:
                if is_on_duty:
                    gf = GeofenceManager.find_geofence(duty_loc)
                    if gf:
                        p_lat = gf.get("latitude")
                        p_lon = gf.get("longitude")

            live_gps = f"{float(p_lat):.4f}, {float(p_lon):.4f}" if (p_lat is not None and p_lon is not None) else "Pending"

            today_str = datetime.now().strftime("%Y-%m-%d")
            is_resting, rest_rec = TaskStatusRegistry.is_officer_on_mandatory_rest(nm, today_str)

            if is_resting:
                status_display = "🏖️ REST / HOLIDAY"
                status_tag = "rest_holiday"
                dist_str = f"Post-24h Rest ({rest_rec.get('duty_date')})"
            else:
                status_display = "✅ ON DUTY" if is_on_duty else "⏳ PENDING"
                status_tag = "on_duty" if is_on_duty else "pending"

            # Filter if requested
            if filter_status:
                filt_clean = filter_status.strip().lower()
                if filt_clean in ("on_duty", "onduty", "verified", "active") and status_tag != "on_duty":
                    continue
                if filt_clean in ("pending", "absent", "waiting") and status_tag != "pending":
                    continue
                if filt_clean in ("rest", "holiday", "off") and status_tag != "rest_holiday":
                    continue
                if filt_clean in ("bandobast", "bandobust", "security") and "બંદોબસ્ત" not in raw_dtype:
                    continue

            roster_rows.append({
                "officer_name": nm,
                "duty_type": raw_dtype,
                "duty_location": duty_loc,
                "shift_display": shift_display,
                "shift_timing": shift_timing,
                "reporting_time": rep_time,
                "status_display": status_display,
                "status_tag": status_tag,
                "is_on_duty": is_on_duty,
                "dist_display": dist_str,
                "live_gps": live_gps,
                "verification_time": verif_time,
                "verification_method": verif_method,
            })

        # Sort: On Duty verified officers ALWAYS top priority, then alphabetically
        roster_rows.sort(key=lambda x: (not x["is_on_duty"], x["officer_name"]))

        total_officers = len(all_officer_names)
        on_duty_count = sum(1 for r in roster_rows if r["is_on_duty"])
        pending_count = total_officers - on_duty_count
        compliance_pct = (on_duty_count / total_officers * 100.0) if total_officers > 0 else 0.0

        return {
            "total_officers": total_officers,
            "on_duty_count": on_duty_count,
            "pending_count": pending_count,
            "compliance_pct": compliance_pct,
            "rows": roster_rows,
            "recent_checkins": recent_checkins,
            "timestamp": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        }

    @classmethod
    def _print_excel_grid(cls, headers: List[str], rows: List[List[str]], widths: List[int]) -> None:
        """Prints a clean ASCII grid in terminal with text wrapping per cell."""
        sep = "+-" + "-+-".join("-" * w for w in widths) + "-+"

        def _print_row(cells):
            wrapped = [textwrap.wrap(str(c), w) or [""] for c, w in zip(cells, widths)]
            max_lines = max(len(w) for w in wrapped)
            for line_idx in range(max_lines):
                parts = []
                for col_idx, w in enumerate(widths):
                    txt = wrapped[col_idx][line_idx] if line_idx < len(wrapped[col_idx]) else ""
                    pad = " " * max(0, w - len(txt))
                    parts.append(txt + pad)
                print("| " + " | ".join(parts) + " |")

        print(sep)
        _print_row(headers)
        print(sep)
        for row in rows:
            _print_row(row)
            print(sep)

    @classmethod
    def render_console(
        cls,
        filter_status: Optional[str] = None,
        limit: Optional[int] = None,
        lang: str = "gu",
    ) -> None:
        """Renders full Lead Commander Dashboard into terminal stdout."""
        data = cls.get_roster_data(filter_status=filter_status)
        w = cls.WIDTH

        print("\n" + "=" * w)
        if lang == "gu":
            print("   🚨 અમદાવાદ શહેર પોલીસ મુખ્યાલય -- શિફ્ટ કમાન્ડર લાઈવ ઓપરેશનલ એટેન્ડન્સ અને ડ્યુટી બોર્ડ")
            print("   [ROLE: SHIFT COMMANDER / LEAD INSPECTOR -- RESTRICTED ACCESS CONSOLE]")
        elif lang == "hi":
            print("   🚨 अहमदाबाद शहर पुलिस मुख्यालय -- शिफ्ट कमांडर लाइव ऑपरेशनल अटेंडेंस एवं ड्यूटी बोर्ड")
            print("   [ROLE: SHIFT COMMANDER / LEAD INSPECTOR -- RESTRICTED ACCESS CONSOLE]")
        else:
            print("   🚨 AHMEDABAD CITY POLICE HQ -- SHIFT COMMANDER LIVE ATTENDANCE & DUTY CONSOLE")
            print("   [ROLE: SHIFT COMMANDER / LEAD INSPECTOR -- RESTRICTED ACCESS CONSOLE]")
        print("=" * w)

        lead_name = "શ્રી આર જે યોગી સાહેબ (કંપની કમાન્ડરશ્રી, એફ-૧૨ કંપની)"
        station_name = "અમદાવાદ શહેર પોલીસ -- એફ-૧૨ કંપની મુખ્યાલય"

        print(f" {'હેડક્વાર્ટર / HQ':<18} : {station_name}")
        print(f" {'શિફ્ટ કમાન્ડર':<18} : {lead_name}")
        print(f" {'લાઈવ મોનિટરિંગ સમય':<18} : {data['timestamp']}")
        print("-" * w)

        # Executive Metrics Cards Bar
        print(
            f" [📊 સમરી] કુલ કર્મચારી: {data['total_officers']:<3} | "
            f"✅ હાજર (ON DUTY): {data['on_duty_count']:<3} | "
            f"⏳ આવવાના બાકી (PENDING): {data['pending_count']:<3} | "
            f"📈 હાજરી દર: {data['compliance_pct']:.1f}%"
        )
        print("-" * w)

        WIDTH = 150
        w = WIDTH

        # Tabular View
        headers = [
            "પોલીસ કર્મચારી (OFFICER)",
            "ફરજ પ્રકાર / બંદોબસ્ત",
            "સોંપાયેલ ડ્યુટી પોઇન્ટ (POST)",
            "શિફ્ટ / સમય",
            "હાજરી (STATUS)",
            "ચોકીથી અંતર",
            "લાઇવ GPS લોકેશન",
        ]
        widths = [26, 28, 30, 18, 14, 16, 18]

        rows_to_display = data["rows"]
        if limit and limit > 0:
            rows_to_display = rows_to_display[:limit]

        grid_rows = []
        for r in rows_to_display:
            grid_rows.append([
                r["officer_name"],
                r.get("duty_type", "સામાન્ય પોલીસ ફરજ"),
                r["duty_location"],
                r["shift_display"],
                r["status_display"],
                r["dist_display"],
                r.get("live_gps", "Pending"),
            ])

        cls._print_excel_grid(headers, grid_rows, widths)

        if limit and len(data["rows"]) > limit:
            remaining = len(data["rows"]) - limit
            print(f"  [+] દર્શાવેલ: {limit} / {len(data['rows'])} કર્મચારીઓ. અન્ય {remaining} કર્મચારીઓ જોવા માટે 'roster all' ટાઈપ કરો.")

        # Real-time Recent Mobile Check-in Feed
        print("\n" + "-" * w)
        print("  📍 તાજેતરના લાઈવ GPS ચેક-ઇન લોગ્સ (REAL-TIME ARRIVAL AUDIT TRAIL):")
        recent = data.get("recent_checkins", [])[:5]
        if not recent:
            print("  કોઈ લાઈવ ચેક-ઇન પ્રાપ્ત થયા નથી.")
        else:
            for idx, c in enumerate(recent, 1):
                icon = "✅" if c.get("verified") else "❌"
                print(
                    f"  {idx}. {icon} {c.get('officer_name')} @ {c.get('duty_location')} "
                    f"| અંતર: {c.get('distance_meters', 0):.1f}m | સમય: {c.get('timestamp')}"
                )
        print("=" * w + "\n")
