"""
Configuration module for the Police Shift Handover AI Agent.
Handles filesystem paths, environment settings, and Gemini API keys.
"""

from pathlib import Path
import os
from dotenv import load_dotenv

# Root directory of the project
ROOT_DIR = Path(__file__).resolve().parent.parent

# Load local .env file if present
ENV_PATH = ROOT_DIR / ".env"
if ENV_PATH.exists():
    load_dotenv(dotenv_path=ENV_PATH)
else:
    # Also attempt standard dotenv discovery
    load_dotenv()

# Data paths
DATA_DIR = ROOT_DIR / "data"
SAMPLES_DIR = DATA_DIR / "samples"
REPORTS_DIR = DATA_DIR / "reports"
LOGS_DIR = DATA_DIR / "logs"
OUTBOX_DIR = DATA_DIR / "email_outbox"
INCOMING_DIR = DATA_DIR / "incoming"
OFFICER_DIRECTORY_FILE = DATA_DIR / "officer_directory.json"

# Ensure runtime directories exist
SAMPLES_DIR.mkdir(parents=True, exist_ok=True)
REPORTS_DIR.mkdir(parents=True, exist_ok=True)
LOGS_DIR.mkdir(parents=True, exist_ok=True)
OUTBOX_DIR.mkdir(parents=True, exist_ok=True)
INCOMING_DIR.mkdir(parents=True, exist_ok=True)

# Default configuration values
DEFAULT_STATION = os.getenv("DEFAULT_STATION", "Station Alpha - Central Precinct")
DEFAULT_SHIFT = "Not specified"
ENVIRONMENT = os.getenv("ENVIRONMENT", "development")

# SMTP & Automated Email Notification Settings
SMTP_HOST = os.getenv("SMTP_HOST", "").strip()
SMTP_PORT = int(os.getenv("SMTP_PORT", "587"))
SMTP_USER = os.getenv("SMTP_USER", "").strip()
SMTP_PASS = os.getenv("SMTP_PASS", "").replace(" ", "").strip()
SMTP_TLS = os.getenv("SMTP_TLS", "true").lower() in ("true", "1", "yes")
EMAIL_FROM = os.getenv("EMAIL_FROM", "dispatch@police.gov.in")
POLICE_EMAIL_DOMAIN = os.getenv("POLICE_EMAIL_DOMAIN", "police.gov.in")

# Geofenced Arrival Check-in Settings
GEOFENCE_SERVER_PORT = int(os.getenv("GEOFENCE_SERVER_PORT", "8080"))
GEOFENCE_SERVER_URL = os.getenv("GEOFENCE_SERVER_URL", f"http://localhost:{GEOFENCE_SERVER_PORT}").rstrip("/")



def has_smtp_configured() -> bool:
    """Returns True if live SMTP host and credentials are provided in .env."""
    return bool(SMTP_HOST and SMTP_USER)

# Gemini AI Settings
GEMINI_API_KEY = os.getenv("GEMINI_API_KEY", "").strip()
GEMINI_MODEL = os.getenv("GEMINI_MODEL", "gemini-2.5-flash")
AI_TEMPERATURE = float(os.getenv("AI_TEMPERATURE", "0.1"))


def has_gemini_key() -> bool:
    """Returns True if a non-empty Gemini API key is configured."""
    return bool(GEMINI_API_KEY)
