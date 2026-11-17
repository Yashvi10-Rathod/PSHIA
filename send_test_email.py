"""
Script to send live operational test email to Officer Head Con Yashvi K Rathod
with direct Mobile Geofence Check-in Link button and live attachment.
"""
import sys
from pathlib import Path
from datetime import datetime

PROJECT_ROOT = Path(__file__).resolve().parent
if str(PROJECT_ROOT) not in sys.path:
    sys.path.insert(0, str(PROJECT_ROOT))

if sys.platform == "win32":
    try:
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")
        sys.stderr.reconfigure(encoding="utf-8", errors="replace")
    except Exception:
        pass

from src.core.models import ShiftMetadata, HandoverTask, UrgencyLevel, TaskStatus
from src.core.notifier import EmailNotifier

def send_test():
    print("[*] Preparing live test duty assignment email...")
    
    officer_name = "Head Con Yashvi K Rathod"
    recipient_email = "ryashviofficial10@gmail.com"
    today_str = datetime.now().strftime("%Y-%m-%d")
    
    metadata = ShiftMetadata(
        handover_date=today_str,
        shift_name="જનરલ ડે શિફ્ટ (General Day Shift)",
        outgoing_officer="શ્રી આર જે યોગી સાહેબ (કંપની કમાન્ડર)",
        incoming_officer=officer_name,
        station_precinct="અમદાવાદ શહેર પોલીસ -- એફ-૧૨ કંપની મુખ્યાલય",
    )
    
    task = HandoverTask(
        task_id="TASK-BAND-01",
        description="ગોપાલ પેલેસ બી-વિંગ, ૩૦૮-૩૦૯ (Shri Om Infotech) પાસે ઝાંસી કી રાણી BRTS અને નહેરુનગર આંબાવાડી વિસ્તાર સુરક્ષા પેટ્રોલિંગ અને બંદોબસ્ત ફરજ સમય ૧૦:૩૦ થી ૧૮:૦૦. ફરજ પોઇન્ટ પર પહોંચ્યા બાદ નીચે આપેલ GPS Check-in બટન દબાવી હાજરી નોંધાવવી.",
        assigned_to=officer_name,
        deadline="૧૦:૧૫ વાગે રિપોર્ટિંગ",
        urgency=UrgencyLevel.HIGH,
        status=TaskStatus.PENDING,
        source_excerpt="લાઇવ ડ્યુટી ફાળવણી આદેશ",
    )
    
    print(f"[*] Sending to: {recipient_email} for officer: {officer_name}...")
    res = EmailNotifier.send_officer_reminder(
        officer_name=officer_name,
        metadata=metadata,
        tasks=[task],
        recipient_override=recipient_email,
        lang="all",
    )
    
    print(f"[+] Result status: {res.get('status')}")
    print(f"[+] Mode         : {res.get('mode')}")
    print(f"[+] Recipient    : {res.get('recipient')}")
    if res.get('status') == 'sent':
        print("[SUCCESS] Email delivered successfully to Gmail SMTP!")
    else:
        print("[NOTICE] Email staged to outbox (check logs).")

if __name__ == "__main__":
    send_test()
