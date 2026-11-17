"""
Automated Shift Attendance Daemon for Gujarat Police.
Continuously monitors the system clock and automatically dispatches shift-wise
attendance audit Excel reports to the Lead Officer (Shift Commander) at exact cutoffs:
1. Morning Shift Cutoff    : 08:00 AM
2. Noon / Day Shift Cutoff : 10:30 AM
3. Night Shift Cutoff      : 20:00 (8:00 PM)

Ensures zero duplicate dispatches per day per shift window.
"""

from datetime import datetime
import json
from pathlib import Path
import sys
import time
from typing import Any, Dict, List, Optional

PROJECT_ROOT = Path(__file__).resolve().parent.parent.parent
if str(PROJECT_ROOT) not in sys.path:
    sys.path.insert(0, str(PROJECT_ROOT))

if sys.platform == "win32":
    try:
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")
        sys.stderr.reconfigure(encoding="utf-8", errors="replace")
    except Exception:
        pass

from src.config import DATA_DIR, SMTP_USER
from src.core.security import log_audit_event
from src.reporting.shift_attendance_report import ShiftAttendanceReporter

STATE_FILE = DATA_DIR / "shift_daemon_state.json"


class ShiftAuditDaemon:
    """Background service for clock-triggered shift attendance audit reports."""

    SCHEDULE = [
        {"code": "morning", "hour": 8, "minute": 0, "name": "Morning Shift (08:00 AM)"},
        {"code": "noon_day", "hour": 10, "minute": 30, "name": "Noon & Day Shift (10:30 AM)"},
        {"code": "night_bandobast", "hour": 20, "minute": 0, "name": "Night Watch & Bandobast (8:00 PM)"},
    ]

    @classmethod
    def load_state(cls) -> Dict[str, Any]:
        if not STATE_FILE.exists():
            return {}
        try:
            with open(STATE_FILE, "r", encoding="utf-8") as f:
                return json.load(f)
        except Exception:
            return {}

    @classmethod
    def save_state(cls, state: Dict[str, Any]) -> None:
        STATE_FILE.parent.mkdir(parents=True, exist_ok=True)
        try:
            with open(STATE_FILE, "w", encoding="utf-8") as f:
                json.dump(state, f, indent=2)
        except Exception as err:
            print(f"[!] Warning: Could not save daemon state: {err}")

    @classmethod
    def run_check_cycle(cls) -> None:
        """Checks if current time matches any shift cutoff window."""
        now = datetime.now()
        today_str = now.strftime("%Y-%m-%d")
        curr_hour = now.hour
        curr_minute = now.minute

        state = cls.load_state()

        for item in cls.SCHEDULE:
            code = item["code"]
            t_hour = item["hour"]
            t_min = item["minute"]

            # Key for today's dispatch
            key = f"{today_str}_{code}"
            if state.get(key):
                continue  # Already dispatched for today

            # Check if within 5-minute trigger window
            diff_minutes = (curr_hour * 60 + curr_minute) - (t_hour * 60 + t_min)
            if 0 <= diff_minutes <= 10:
                print(f"[*] Triggering automated shift attendance audit for: {item['name']}...")
                res = ShiftAttendanceReporter.send_shift_attendance_email(shift_category=code)
                print(f"[+] Delivered {code} audit to {res.get('recipient')} — Status: {res.get('status')}")

                state[key] = {
                    "dispatched_at": now.strftime("%Y-%m-%d %H:%M:%S"),
                    "status": res.get("status"),
                    "reported": res.get("reported_count"),
                    "total": res.get("total_officers"),
                    "excel": res.get("excel_file"),
                }
                cls.save_state(state)

    @classmethod
    def start_loop(cls, poll_interval_seconds: int = 30) -> None:
        """Starts the persistent daemon loop."""
        print("=" * 74)
        print("  🚨 GUJARAT POLICE — AUTOMATED SHIFT ATTENDANCE DAEMON ACTIVE")
        print("=" * 74)
        print("  Scheduled Shift Cutoffs:")
        print("  - Morning Shift       : 08:00 AM")
        print("  - Noon / Day Shift    : 10:30 AM")
        print("  - Night Watch Shift   : 20:00 (8:00 PM)")
        print(f"  Lead Officer Email    : {SMTP_USER or 'ryashviofficial10@gmail.com'}")
        print("=" * 74)
        print("Daemon is running in background. Checking every 30 seconds...\n")

        try:
            while True:
                cls.run_check_cycle()
                time.sleep(poll_interval_seconds)
        except (KeyboardInterrupt, SystemExit):
            print("\n[*] Shift Audit Daemon stopped.")


if __name__ == "__main__":
    ShiftAuditDaemon.start_loop()
