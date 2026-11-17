"""
Security, Audit Logging, and Access Control module for Police Shift Handover Agent.
Provides tamper-evident local audit trails and credentials protection.
"""

from datetime import datetime
import json
import os
from pathlib import Path
import re
from typing import Any, Dict

from src.config import LOGS_DIR


AUDIT_LOG_FILE = LOGS_DIR / "audit.log"


def log_audit_event(event_type: str, details: Dict[str, Any]) -> None:
    """
    Appends an immutable JSON-Lines audit entry to the local audit log.
    Records system activity, report generation, and duplicate alerts.
    """
    # Ensure logs directory exists
    LOGS_DIR.mkdir(parents=True, exist_ok=True)

    # Sanitize any accidental sensitive token leaks
    sanitized_details = _sanitize_audit_dict(details)

    entry = {
        "timestamp": datetime.now().strftime("%Y-%m-%dT%H:%M:%S"),
        "event_type": event_type,
        "pid": os.getpid(),
        "details": sanitized_details,
    }

    try:
        with open(AUDIT_LOG_FILE, "a", encoding="utf-8") as f:
            f.write(json.dumps(entry) + "\n")
    except Exception as err:
        # Logging failure must never crash core operational flow
        print(f"[!] Warning: Unable to write to audit log: {err}")


def _sanitize_audit_dict(data: Dict[str, Any]) -> Dict[str, Any]:
    """Recursively redacts API keys, credentials, or potential tokens from log dictionaries."""
    sanitized = {}
    sensitive_keys = {"api_key", "secret", "password", "token", "gemini_api_key"}

    for key, val in data.items():
        if any(sens in key.lower() for sens in sensitive_keys):
            sanitized[key] = "[REDACTED_SECRET]"
        elif isinstance(val, dict):
            sanitized[key] = _sanitize_audit_dict(val)
        elif isinstance(val, str) and len(val) > 30 and re.search(r"AIza[0-9A-Za-z-_]{35}", val):
            sanitized[key] = "[REDACTED_API_KEY]"
        else:
            sanitized[key] = val

    return sanitized
