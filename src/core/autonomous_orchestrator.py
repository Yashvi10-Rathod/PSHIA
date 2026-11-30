"""
========================================================================================
 Gujarat Police Shift Handover AI Agent -- Master Autonomous Orchestrator
 
 Runs 100% autonomously with zero manual console commands required:
 1. 24/7 Directory Watcher: Continuously monitors data/incoming/ for new or modified
    shift roster files (.xlsx, .csv, .txt), parses them, applies fatigue/priority rules,
    generates individual Excel duty slips, and dispatches email briefings.
 2. Scheduled Shift Attendance Audit Daemon: Clock-triggered cutoffs at 08:00 AM,
    10:30 AM, and 20:00 (Night cutoff) to deliver audit Excel reports to commanders.
 3. Live Geofence & Commander Web Portal: Serves the live web dashboard on port 8080.
 4. Initial Startup Boot Run: Automatically processes the latest available shift roster
    upon launch so all duty slips and manifests are generated immediately.
========================================================================================
"""

from datetime import datetime
import os
from pathlib import Path
import sys
import threading
import time
from typing import Optional

# Ensure project root is in sys.path
PROJECT_ROOT = Path(__file__).resolve().parent.parent.parent
if str(PROJECT_ROOT) not in sys.path:
    sys.path.insert(0, str(PROJECT_ROOT))

if sys.platform == "win32":
    try:
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")
        sys.stderr.reconfigure(encoding="utf-8", errors="replace")
    except Exception:
        pass

from src.config import DATA_DIR, INCOMING_DIR, REPORTS_DIR, OUTBOX_DIR
from src.core.dispatcher import DISPATCH_DIR
from src.core.security import log_audit_event
from src.core.watcher import RosterWatcher
from src.core.shift_audit_daemon import ShiftAuditDaemon
from src.web.geofence_server import GeofenceServer


class AutonomousOrchestrator:
    """Central daemon coordinating all automated background services for Gujarat Police."""

    def __init__(self, watch_dir: Optional[Path] = None, poll_interval: float = 2.0):
        self.watch_dir = Path(watch_dir) if watch_dir else INCOMING_DIR
        self.watch_dir.mkdir(parents=True, exist_ok=True)
        self.poll_interval = poll_interval
        self.watcher = RosterWatcher(watch_dir=self.watch_dir, shift_filter="all")
        self.running = False
        self._threads = []

    def print_master_banner(self) -> None:
        print("\n" + "=" * 80)
        print("   GUJARAT POLICE SHIFT HANDOVER AI AGENT -- 100% AUTONOMOUS ENGINE")
        print("   અમદાવાદ શહેર પોલીસ મુખ્યાલય -- એફ-૧૨ કંપની | સ્વાયત્ત સંચાલન પ્રણાલી")
        print("=" * 80)
        print(f"  * Mode                  : 100% Autonomous (Zero Manual Commands Required)")
        print(f"  * Watch Directory       : {self.watch_dir.resolve()}")
        print(f"  * Supported Formats     : Excel (.xlsx), CSV (.csv), Text (.txt)")
        print(f"  * Attendance Audit Cut  : 08:00 AM (Morning), 10:30 AM (Noon), 20:00 (Night)")
        print(f"  * Officer Excel Slips   : {DISPATCH_DIR.resolve()}")
        print(f"  * Master Excel Reports  : {REPORTS_DIR.resolve()}")
        print(f"  * Commander Web Portal  : http://localhost:8080/commander")
        print(f"  * Mobile GPS Check-in   : http://localhost:8080/checkin")
        print("=" * 80 + "\n")

    def run_initial_boot_pipeline(self) -> None:
        """
        On startup, automatically processes any pending files in data/incoming/.
        If empty, runs the latest default master roster so that all duty slips (.xlsx)
        and commander rosters are populated immediately without waiting.
        """
        print("[*] Running initial boot check...")
        new_files = self.watcher.scan_for_new_files()
        if new_files:
            print(f"[+] Found {len(new_files)} pending roster file(s) in {self.watch_dir.name}/. Processing...")
            for f in new_files:
                self.watcher.process_file_automatically(f)
            return

        # If incoming is empty, check if we need an initial run with sample/master roster
        from src.storage.task_registry import TaskStatusRegistry
        reg = TaskStatusRegistry.load()
        if not reg.get("officers") or not (DISPATCH_DIR / "dispatch_manifest.json").exists():
            default_roster = DATA_DIR / "samples" / "f12_nominal_roster_28_10_2026.xlsx"
            if default_roster.exists():
                print(f"[+] Ingesting baseline master roster: {default_roster.name}")
                from src.cli import run_autonomous_data_pipeline
                run_autonomous_data_pipeline(str(default_roster), shift_filter="all")
            else:
                print("[*] Baseline duty data already initialized.")
        else:
            print("[OK] Active shift roster and duty manifests are up to date.")

    def start_web_server(self) -> None:
        """Starts background web portal on port 8080 if not already running."""
        try:
            started, msg = GeofenceServer.start_server(port=8080)
            if started:
                print("[+] Commander Web Portal & Geofence Server running on port 8080.")
            else:
                print(f"[*] Web Server status: {msg}")
        except Exception as err:
            print(f"[!] Warning: Could not start web server: {err}")

    def _watcher_worker(self) -> None:
        """Background thread polling incoming folder for new Excel/text files."""
        while self.running:
            try:
                new_files = self.watcher.scan_for_new_files()
                for f in new_files:
                    self.watcher.process_file_automatically(f)
            except Exception as err:
                print(f"[!] File watcher loop error: {err}")
            time.sleep(self.poll_interval)

    def _audit_daemon_worker(self) -> None:
        """Background thread checking shift cutoff windows every 60 seconds."""
        while self.running:
            try:
                ShiftAuditDaemon.run_check_cycle()
            except Exception as err:
                print(f"[!] Shift audit daemon loop error: {err}")
            time.sleep(60.0)

    def start(self) -> None:
        """Starts the full autonomous engine."""
        self.running = True
        self.print_master_banner()

        # 1. Start Web Server
        self.start_web_server()

        # 2. Run Initial Ingestion Pass
        self.run_initial_boot_pipeline()

        # 3. Start Background Watcher Thread
        watcher_thread = threading.Thread(target=self._watcher_worker, daemon=True, name="IncomingWatcher")
        watcher_thread.start()
        self._threads.append(watcher_thread)
        print(f"[+] 24/7 Roster Watcher active on: {self.watch_dir.resolve()}")

        # 4. Start Background Shift Attendance Audit Daemon Thread
        audit_thread = threading.Thread(target=self._audit_daemon_worker, daemon=True, name="ShiftAuditDaemon")
        audit_thread.start()
        self._threads.append(audit_thread)
        print("[+] Scheduled Shift Attendance Audit Daemon active (08:00, 10:30, 20:00).")

        print("\n" + "#" * 80)
        print("  ⚡ 100% AUTONOMOUS ENGINE IS NOW LIVE AND MONITORING!")
        print("  - Drop any Excel file (.xlsx) into data/incoming/ -> AI Agent does everything.")
        print("  - Open http://localhost:8080/commander in your browser to monitor operations.")
        print("  - Press Ctrl+C at any time to gracefully stop.")
        print("#" * 80 + "\n")

        # 5. Heartbeat loop (periodic health log every 60s)
        try:
            heartbeat_count = 0
            while self.running:
                time.sleep(10.0)
                heartbeat_count += 1
                if heartbeat_count % 6 == 0:  # Every 60s
                    now_str = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
                    print(f"[{now_str}] ⚡ Autonomous Engine Heartbeat: ACTIVE | Server: Port 8080 | Watching: {self.watch_dir.name}/")
        except KeyboardInterrupt:
            print("\n[*] Stopping Autonomous Orchestrator...")
            self.stop()

    def stop(self) -> None:
        """Stops the orchestrator and all background threads."""
        self.running = False
        try:
            GeofenceServer.stop_server()
        except Exception:
            pass
        print("[+] Autonomous Orchestrator stopped cleanly. Stay safe.")


def main():
    orchestrator = AutonomousOrchestrator()
    orchestrator.start()


if __name__ == "__main__":
    main()
