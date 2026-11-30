"""
Autonomous File Watcher & Ingestion Daemon.
Monitors the incoming data directory (data/incoming/) for new or modified
shift roster files (.xlsx, .csv, .txt), and automatically triggers:
1. Extraction & parsing
2. Master terminal Excel spreadsheet rendering
3. Slicing & generation of individual officer Excel duty slips
4. Automated email reminders to all respective officers
5. Supervisor dispatch manifest & unassigned task alerts
Zero manual console commands required by the user.
"""

from datetime import datetime
import hashlib
import json
import os
from pathlib import Path
import time
from typing import Dict, List, Optional

from src.config import DATA_DIR, INCOMING_DIR, LOGS_DIR
from src.core.security import log_audit_event


PROCESSED_INDEX_FILE = LOGS_DIR / "processed_files.json"


class RosterWatcher:
    """Monitors incoming directories and automatically triggers autonomous processing."""

    def __init__(
        self,
        watch_dir: Optional[Path] = None,
        processed_file: Optional[Path] = None,
        shift_filter: str = "all",
    ):
        self.watch_dir = Path(watch_dir) if watch_dir else INCOMING_DIR
        self.watch_dir.mkdir(parents=True, exist_ok=True)
        self.processed_file = Path(processed_file) if processed_file else PROCESSED_INDEX_FILE
        self.processed_records: Dict[str, Dict] = self._load_processed_records()
        self.shift_filter = shift_filter

    def _load_processed_records(self) -> Dict[str, Dict]:
        """Loads index of previously processed files to prevent duplicate executions."""
        if self.processed_file.exists():
            try:
                with open(self.processed_file, "r", encoding="utf-8") as f:
                    return json.load(f)
            except Exception:
                return {}
        return {}

    def _save_processed_records(self) -> None:
        """Persists processed files index to disk."""
        try:
            self.processed_file.parent.mkdir(parents=True, exist_ok=True)
            with open(self.processed_file, "w", encoding="utf-8") as f:
                json.dump(self.processed_records, f, indent=2, ensure_ascii=False)
        except Exception as err:
            print(f"[!] Warning: Could not save processed index: {err}")

    @staticmethod
    def calculate_file_hash(path: Path) -> str:
        """Calculates SHA-256 hash of a file for change detection."""
        hasher = hashlib.sha256()
        with open(path, "rb") as f:
            while chunk := f.read(65536):
                hasher.update(chunk)
        return hasher.hexdigest()

    def scan_for_new_files(self) -> List[Path]:
        """
        Scans watch directory for any .xlsx, .csv, or .txt files
        that have not been processed yet or have been modified.
        """
        valid_extensions = {".xlsx", ".csv", ".txt"}
        candidates: List[Path] = []

        if not self.watch_dir.exists():
            return candidates

        for item in self.watch_dir.iterdir():
            if item.is_file() and item.suffix.lower() in valid_extensions:
                # Ignore temporary office lock files like ~$roster.xlsx
                if item.name.startswith("~$") or item.name.startswith("."):
                    continue

                abs_path_str = str(item.resolve())
                try:
                    current_hash = self.calculate_file_hash(item)
                    record = self.processed_records.get(abs_path_str)
                    if not record or record.get("hash") != current_hash:
                        candidates.append(item)
                except (PermissionError, OSError):
                    # File may be mid-write or locked by Excel, wait for next tick
                    continue

        return candidates

    def process_file_automatically(self, file_path: Path, lang: Optional[str] = None) -> bool:
        """
        Executes the full end-to-end autonomous pipeline for a detected file.
        """
        from src.cli import run_autonomous_data_pipeline

        print("\n" + "=" * 74)
        print("  [AUTONOMOUS AGENT] NEW SHIFT DATA FILE DETECTED")
        print(f"  * File Path : {file_path.resolve()}")
        print(f"  * Detected  : {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}")
        print("  * Action    : Triggering Zero-Touch Automated Handover Pipeline...")
        print("=" * 74 + "\n")

        try:
            report = run_autonomous_data_pipeline(str(file_path), lang=lang, shift_filter=self.shift_filter)
            if report:
                file_hash = self.calculate_file_hash(file_path)
                abs_path_str = str(file_path.resolve())
                self.processed_records[abs_path_str] = {
                    "file_name": file_path.name,
                    "processed_at": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                    "hash": file_hash,
                    "report_id": report.report_id,
                    "tasks_extracted": len(report.tasks),
                }
                self._save_processed_records()

                log_audit_event(
                    "AUTONOMOUS_FILE_INGESTED",
                    {"file": file_path.name, "report_id": report.report_id, "tasks": len(report.tasks)},
                )
                return True
        except Exception as err:
            print(f"[!] Autonomous processing error for {file_path.name}: {err}")
        return False

    def check_once(self, lang: Optional[str] = None) -> int:
        """Runs a single pass scan and processes any pending files. Returns count processed."""
        new_files = self.scan_for_new_files()
        processed_count = 0
        for f in new_files:
            if self.process_file_automatically(f, lang=lang):
                processed_count += 1
        return processed_count

    def run_daemon(self, poll_interval: float = 2.0, lang: Optional[str] = None) -> None:
        """
        Continuously polls the watch directory for incoming handover files.
        Runs autonomously in background until interrupted.
        """
        print("\n" + "=" * 74)
        print("   POLICE SHIFT HANDOVER AI AGENT -- 24/7 AUTONOMOUS INCOMING WATCHER")
        print("=" * 74)
        print(f"  * Watching Directory : {self.watch_dir.resolve()}")
        print(f"  * Polling Interval   : Every {poll_interval}s")
        print(f"  * Supported Formats  : .xlsx, .csv, .txt")
        print("  * Instructions       : Drop any shift roster/handover file into the folder.")
        print("                         The AI agent handles all parsing, duty slicing,")
        print("                         and officer email reminders automatically!")
        print("  (Press Ctrl+C at any time to exit the watcher)\n")
        print("[*] Watcher active. Waiting for incoming data files...")

        try:
            while True:
                new_files = self.scan_for_new_files()
                for f in new_files:
                    self.process_file_automatically(f, lang=lang)
                time.sleep(poll_interval)
        except KeyboardInterrupt:
            print("\n\n[*] Watcher terminated by user. Exiting cleanly.")


def main():
    """CLI entry point for running the watcher standalone."""
    import argparse
    parser = argparse.ArgumentParser(description="Autonomous Roster File Watcher")
    parser.add_argument("--dir", default=None, help="Custom directory to watch (default: data/incoming/)")
    parser.add_argument("--interval", type=float, default=2.0, help="Poll interval in seconds (default: 2.0)")
    parser.add_argument("--lang", default=None, choices=["en", "hi", "gu"], help="Force specific language")
    parser.add_argument("--once", action="store_true", help="Run a single check and exit")

    args = parser.parse_args()
    watcher = RosterWatcher(watch_dir=Path(args.dir) if args.dir else None)

    if args.once:
        count = watcher.check_once(lang=args.lang)
        print(f"Single pass check finished. Files processed: {count}")
    else:
        watcher.run_daemon(poll_interval=args.interval, lang=args.lang)


if __name__ == "__main__":
    main()
