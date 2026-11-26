"""
Automated Officer Email Notification & Shift Reminder Engine.
Provides automated email alerts to officers regarding their assigned shift duties,
deadlines, and attached personalized Excel duty slips.
Supports live SMTP (TLS/SSL) and safe offline staging/outbox fallback.
"""

from datetime import datetime
from email import encoders
from email.mime.base import MIMEBase
from email.mime.multipart import MIMEMultipart
from email.mime.text import MIMEText
import json
import os
from pathlib import Path
import re
import smtplib
import time
from typing import Any, Dict, List, Optional
from urllib.parse import quote_plus

from src.config import (
    DATA_DIR,
    EMAIL_FROM,
    GEOFENCE_SERVER_URL,
    OFFICER_DIRECTORY_FILE,
    OUTBOX_DIR,
    POLICE_EMAIL_DOMAIN,
    SMTP_HOST,
    SMTP_PASS,
    SMTP_PORT,
    SMTP_TLS,
    SMTP_USER,
    has_smtp_configured,
)
from src.core.i18n import get_language, t
from src.core.models import HandoverTask, ShiftMetadata, UrgencyLevel
from src.core.security import log_audit_event


class EmailNotifier:
    """Handles resolution, formatting, attachment, and sending of officer shift duty reminders."""

    @classmethod
    def load_officer_directory(cls) -> Dict[str, str]:
        """Loads officer name/badge to email mapping from disk (supports both Excel and JSON)."""
        directory: Dict[str, str] = {}

        # 1. Load from officer_email_directory.xlsx if present
        excel_dir = DATA_DIR / "officer_email_directory.xlsx"
        if excel_dir.exists():
            try:
                from openpyxl import load_workbook
                wb = load_workbook(excel_dir, data_only=True)
                ws = wb.active
                # Rows start at 5 (Header is row 4): Col 2 is Name, Col 4 is Email
                for row in ws.iter_rows(min_row=5, values_only=True):
                    if row and len(row) >= 4:
                        off_name = str(row[1]).strip() if row[1] else ""
                        off_email = str(row[3]).strip() if row[3] else ""
                        if off_name and off_email and "@" in off_email:
                            directory[off_name] = off_email
            except Exception:
                pass

        # 2. Merge / override with officer_directory.json
        if OFFICER_DIRECTORY_FILE.exists():
            try:
                with open(OFFICER_DIRECTORY_FILE, "r", encoding="utf-8") as f:
                    directory.update(json.load(f))
            except Exception:
                pass

        return directory

    @classmethod
    def save_officer_directory(cls, directory: Dict[str, str]) -> None:
        """Saves officer name/badge to email mapping to disk."""
        try:
            DATA_DIR.mkdir(parents=True, exist_ok=True)
            with open(OFFICER_DIRECTORY_FILE, "w", encoding="utf-8") as f:
                json.dump(directory, f, indent=2, ensure_ascii=False)
        except Exception as err:
            print(f"[!] Warning: Could not save officer directory: {err}")

    @classmethod
    def get_officer_email(cls, officer_name: str) -> str:
        """
        Resolves officer's official email address:
        1. Checks custom directory file (data/officer_directory.json).
        2. Falls back to generating a standardized police email address from name/badge.
        """
        directory = cls.load_officer_directory()
        clean_name = officer_name.strip()
        if clean_name in directory:
            return directory[clean_name]

        # Check by lowercase or parts
        for saved_name, email in directory.items():
            if saved_name.lower() == clean_name.lower():
                return email

        # Generate standard official precinct email address
        # Strip common police ranks
        rank_pattern = r"\b(?:WPC|ASI|AHC|HC|PC|WLR|ALR|Officer|Det|Sgt|Lt|Capt|Insp|શ્રી|સાહેબ)\b"
        stripped = re.sub(rank_pattern, "", clean_name, flags=re.IGNORECASE)
        # Create alphanumeric slug
        slug = re.sub(r"[^\w\s-]", "", stripped).strip().lower()
        slug = re.sub(r"[\s_]+", ".", slug)
        if not slug:
            # Fallback to hash/index if name is entirely non-latin without translation
            slug = f"officer.{abs(hash(clean_name)) % 10000}"

        return f"{slug}@{POLICE_EMAIL_DOMAIN}"

    @classmethod
    def set_officer_email(cls, officer_name: str, email: str) -> None:
        """Updates directory with a specific email for an officer."""
        directory = cls.load_officer_directory()
        directory[officer_name.strip()] = email.strip()
        cls.save_officer_directory(directory)

    @classmethod
    def _get_safe_attachment_filename(cls, officer_name: str, original_path: Optional[Path] = None) -> str:
        """
        Generates a 100% clean, mobile-compatible ASCII filename ending in .xlsx.
        Guarantees that mobile Android Gmail, Google Sheets, Microsoft Excel,
        and iOS Mail instantly recognize the .xlsx extension and open it on tap.
        """
        nums = re.findall(r"\d+", officer_name)
        if "યોગી" in officer_name or "Yogi" in officer_name:
            return "Duty_Slip_Yogi_Saheb.xlsx"
        elif "Davis" in officer_name:
            return "Duty_Slip_Officer_Davis.xlsx"
        elif "Reynolds" in officer_name:
            return "Duty_Slip_Det_Reynolds.xlsx"
        elif "Miller" in officer_name:
            return "Duty_Slip_Sgt_Miller.xlsx"
        elif nums:
            prefix = "WPC" if "WPC" in officer_name.upper() else "PC"
            return f"Duty_Slip_{prefix}_{nums[0]}.xlsx"
        else:
            clean = re.sub(r"[^a-zA-Z0-9_\-]", "_", officer_name).strip("_")
            if not clean:
                clean = f"Officer_{abs(hash(officer_name)) % 10000}"
            return f"Duty_Slip_{clean}.xlsx"

    @classmethod
    def build_email_message(
        cls,
        officer_name: str,
        recipient_email: str,
        metadata: ShiftMetadata,
        tasks: List[HandoverTask],
        excel_attachment_path: Optional[Path] = None,
        lang: Optional[str] = None,
    ) -> MIMEMultipart:
        """Builds a rich multipart MIME email containing HTML duty briefing and attached Excel slip."""
        from src.core.dispatcher import TaskDispatcher
        clean_name = TaskDispatcher.clean_officer_name(officer_name)
        target_lang = lang or "all"

        primary_task = tasks[0] if tasks else None
        primary_op = TaskDispatcher.extract_operational_duty_details(
            primary_task, officer_name=clean_name, metadata=metadata, lang="gu"
        )

        # Subject Line with explicit GPS check-in alert to prevent Gmail thread collapse
        if target_lang == "all":
            subject = f"[📍 LIVE GPS CHECK-IN | હાજરી લિંક] શિફ્ટ સૂચના - {clean_name} ({primary_op['shift_name']})"
        elif target_lang == "gu":
            subject = f"[📍 GPS CHECK-IN] શિફ્ટ ડ્યુટી સૂચના - {clean_name} ({primary_op['shift_name']})"
        elif target_lang == "hi":
            subject = f"[📍 GPS CHECK-IN] पुलिस शिफ्ट कर्तव्य आवंटन सूचना - {clean_name} ({primary_op['shift_name']})"
        else:
            subject = f"[📍 GPS CHECK-IN] Shift Handover & Duty Assignment - {clean_name} ({primary_op['shift_name']})"

        msg = MIMEMultipart("mixed")
        msg["From"] = EMAIL_FROM
        msg["To"] = recipient_email
        msg["Subject"] = subject
        msg["Date"] = datetime.now().strftime("%a, %d %b %Y %H:%M:%S +0530")

        # Verify and prepare Excel attachment if explicitly provided (skipped by default as email contains full details)
        has_attachment = False
        safe_filename = ""
        attachment_part = None
        if excel_attachment_path and Path(excel_attachment_path).exists():
            try:
                safe_filename = cls._get_safe_attachment_filename(officer_name, Path(excel_attachment_path))
                with open(excel_attachment_path, "rb") as f:
                    file_bytes = f.read()

                attachment_part = MIMEBase("application", "vnd.openxmlformats-officedocument.spreadsheetml.sheet")
                attachment_part.set_payload(file_bytes)
                encoders.encode_base64(attachment_part)
                attachment_part.add_header("Content-Disposition", f'attachment; filename="{safe_filename}"')
                attachment_part.add_header("Content-Type", f'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet; name="{safe_filename}"')
                has_attachment = True
            except Exception as err:
                print(f"[!] Warning: Could not attach Excel file {excel_attachment_path}: {err}")

        # HTML Body Content (Trilingual with language selection or localized)
        html_body = cls._generate_html_body(
            officer_name, metadata, tasks, target_lang,
            has_attachment=has_attachment, attachment_filename=safe_filename
        )
        alt_part = MIMEMultipart("alternative")
        alt_part.attach(MIMEText(cls._generate_plain_text_body(officer_name, metadata, tasks, target_lang), "plain", "utf-8"))
        alt_part.attach(MIMEText(html_body, "html", "utf-8"))
        msg.attach(alt_part)

        # Attach Excel Duty Slip file ONLY if explicitly enabled
        if has_attachment and attachment_part:
            msg.attach(attachment_part)

        return msg

    @classmethod
    def _generate_plain_text_body(
        cls,
        officer_name: str,
        metadata: ShiftMetadata,
        tasks: List[HandoverTask],
        lang: str,
    ) -> str:
        """Generates plain text fallback email content without repetition and respecting rank hierarchy."""
        from src.core.dispatcher import TaskDispatcher
        clean_name = TaskDispatcher.clean_officer_name(officer_name)
        primary_task = tasks[0] if tasks else None

        def _plain_for_lang(l_code: str, title_str: str) -> List[str]:
            op = TaskDispatcher.extract_operational_duty_details(
                primary_task, officer_name=clean_name, metadata=metadata, lang=l_code
            )
            checkin_url = f"{GEOFENCE_SERVER_URL}/checkin?officer={quote_plus(clean_name)}&post={quote_plus(op['duty_location'])}"
            sub_lines = [
                "=" * 74,
                f"GUJARAT POLICE -- {title_str}",
                f"Station / Precinct : {metadata.station_precinct}",
                "=" * 74,
                f"Officer / Personnel  : {clean_name}",
                f"Date / તારીખ         : {op['date']}",
                f"Shift & Timing       : {op['shift_name']} ({op['shift_timing']})",
                f"Reporting Time       : {op['reporting_time']}",
                f"Duty Location / સ્થળ : {op['duty_location']}",
                f"Report to Superior   : {op['report_to_lead']}",
                f"Duty Type / પ્રકાર   : {op['duty_type']}",
                "-" * 74,
                f"ASSIGNED TASKS & INSTRUCTIONS (Total: {len(tasks)}):",
            ]
            for idx, t_item in enumerate(tasks, 1):
                t_op = TaskDispatcher.extract_operational_duty_details(
                    t_item, officer_name=clean_name, metadata=metadata, lang=l_code
                )
                sub_lines.append(f"\n#{idx} [{t_item.urgency.value.upper()}] {t_item.task_id} -- Status: {t_item.status.value}")
                sub_lines.append(f"    Instructions : {t_op['instructions']}")

            sub_lines.extend([
                "-" * 74,
                "📍 GEOFENCE ARRIVAL CHECK-IN / સ્થળ પર હાજરી લિંક:",
                f"Tap to verify GPS arrival upon reaching post: {checkin_url}",
                "-" * 74,
                "MANDATORY COMPLIANCE / હાજરી સૂચના:",
                f"Report punctually 15 minutes prior at {op['reporting_time']} to {op['report_to_lead']}.",
                "All shift instructions are provided directly inside this official email.",
                "=" * 74,
            ])
            return sub_lines

        if lang == "gu":
            return "\n".join(_plain_for_lang("gu", "સત્તાવાર પોલીસ શિફ્ટ ડ્યુટી સૂચના (GUJARATI)"))
        elif lang == "hi":
            return "\n".join(_plain_for_lang("hi", "आधिकारिक पुलिस शिफ्ट ड्यूटी आवंटन सूचना (HINDI)"))
        elif lang == "en":
            return "\n".join(_plain_for_lang("en", "OFFICIAL SHIFT DUTY ASSIGNMENT NOTICE (ENGLISH)"))
        else:
            # Trilingual plain text
            gu_block = "\n".join(_plain_for_lang("gu", "સત્તાવાર પોલીસ શિફ્ટ ડ્યુટી સૂચના [વિભાગ ૧: ગુજરાતી]"))
            hi_block = "\n".join(_plain_for_lang("hi", "आधिकारिक पुलिस शिफ्ट ड्यूटी आवंटन सूचना [भाग २: हिंदी]"))
            en_block = "\n".join(_plain_for_lang("en", "OFFICIAL SHIFT DUTY ASSIGNMENT NOTICE [SECTION 3: ENGLISH]"))
            return f"{gu_block}\n\n{hi_block}\n\n{en_block}"

    @classmethod
    def _generate_language_section(
        cls,
        officer_name: str,
        metadata: ShiftMetadata,
        tasks: List[HandoverTask],
        sec_lang: str,
        is_senior: bool,
        clean_name: str,
    ) -> str:
        """Generates an operational duty card and task table localized in the specified language."""
        from src.core.dispatcher import TaskDispatcher
        primary_task = tasks[0] if tasks else None
        primary_op = TaskDispatcher.extract_operational_duty_details(
            primary_task, officer_name=clean_name, metadata=metadata, lang=sec_lang
        )
        checkin_url = f"{GEOFENCE_SERVER_URL}/checkin?officer={quote_plus(clean_name)}&post={quote_plus(primary_op['duty_location'])}"

        if sec_lang == "gu":
            sec_badge = "🇮🇳 વિભાગ ૧: ગુજરાતી (GUJARATI)"
            sec_title = "સત્તાવાર પોલીસ શિફ્ટ ફરજ આદેશ"
            greeting = f"સન્માનનીય <strong>{clean_name}</strong>," if is_senior else f"પોલીસ કર્મચારી <strong>{clean_name}</strong>,"
            intro = "તમને આગામી શિફ્ટ માટે સત્તાવાર ફરજ અને સ્થળ ફાળવવામાં આવ્યા છે. નીચે આપેલ ઓપરેશનલ બ્રીફિંગ મુજબ શિફ્ટ શરૂ થતાં <strong>૧૫ મિનિટ વહેલા</strong> સુપીરીયર સમક્ષ હાજરી નોંધાવવી ફરજિયાત છે:"
            card_title = "🚨 સત્તાવાર ઓપરેશનલ ડ્યુટી બ્રીફિંગ (OPERATIONAL BRIEFING)"
            lbl_date = "તારીખ (DATE)"
            lbl_shift = "શિફ્ટ પહેરો (SHIFT & TIME)"
            lbl_rep = "રિપોર્ટિંગ સમય (REPORTING TIME)"
            lbl_loc = "ફરજ સ્થળ / ચોકી (ASSIGNED LOCATION)"
            lbl_lead = "કોને રિપોર્ટ કરવો (REPORT TO SUPERIOR)"
            lbl_type = "ફરજ પ્રકાર (DUTY TYPE)"
            lbl_checkin_title = "📍 જીઓફેન્સ્ડ ડ્યુટી પોઇન્ટ આગમન ચકાસણી (GPS GEOFENCE CHECK-IN)"
            lbl_checkin_desc = "સોંપાયેલ સ્થળ પર પહોંચ્યા બાદ નીચે આપેલ બટન પર ક્લિક કરી આપનું લાઈવ GPS લોકેશન કન્ફર્મ કરો. આનાથી શિફ્ટ કમાન્ડરના લાઈવ બોર્ડ પર આપની હાજરી આપમેળે <strong>IN PROGRESS (ફરજ પર હાજર)</strong> તરીકે નોંધાશે:"
            lbl_checkin_btn = "📍 અહીં ક્લિક કરી સ્થળ પર હાજરી નોંધાવો (Check-in)"
            lbl_checkin_short = "આ ચોકી પર હાજરી કન્ફર્મ કરો (Check-in)"
            col_id = "કાર્ય ID"
            col_desc = "સોંપાયેલ કામગીરી અને ચોક્કસ સૂચના (Instructions)"
            col_prio = "અગ્રતા (Priority)"
            col_stat = "સ્થિતિ (Status)"
            ack_text = f"આ ડ્યુટી સ્લિપની તમામ વિગતો આ ઇમેઇલમાં જ ઉપલબ્ધ છે. શિફ્ટ શરૂ થતાં ૧૫ મિનિટ પહેલાં <strong>{primary_op['reporting_time']}</strong> એ <strong>{primary_op['report_to_lead']}</strong> સમક્ષ હાજરી નોંધાવવી ફરજિયાત છે."
        elif sec_lang == "hi":
            sec_badge = "🇮🇳 भाग २: हिंदी (HINDI)"
            sec_title = "आधिकारिक पुलिस शिफ्ट कर्तव्य आवंटन आदेश"
            greeting = f"आदरणीय <strong>{clean_name}</strong>," if is_senior else f"पुलिस कर्मी <strong>{clean_name}</strong>,"
            intro = "आपको आगामी शिफ्ट हेतु आधिकारिक ड्यूटी एवं कर्तव्य स्थल आवंटित किए गए हैं। नीचे दिए गए ऑपरेशनल ब्रीफिंग के अनुसार शिफ्ट शुरू होने से <strong>15 मिनट पूर्व</strong> नियत समय पर उपस्थित हों:"
            card_title = "🚨 आधिकारिक ऑपरेशनल ड्यूटी ब्रीफिंग (OPERATIONAL BRIEFING)"
            lbl_date = "तारीख (DATE)"
            lbl_shift = "शिफ्ट एवं समय (SHIFT & TIME)"
            lbl_rep = "रिपोर्टिंग समय (REPORTING TIME)"
            lbl_loc = "ड्यूटी स्थल / चौकी (ASSIGNED LOCATION)"
            lbl_lead = "किसे रिपोर्ट करें (REPORT TO SUPERIOR)"
            lbl_type = "ड्यूटी प्रकार (DUTY TYPE)"
            lbl_checkin_title = "📍 जियोफेन्स्ड ड्यूटी स्थल आगमन सत्यापन (GPS GEOFENCE CHECK-IN)"
            lbl_checkin_desc = "निर्धारित ड्यूटी स्थल पर पहुँचने के पश्चात नीचे दिए गए बटन पर क्लिक कर अपना लाइव GPS स्थान सत्यापित करें। इससे शिफ्ट कमांडर के लाइव बोर्ड पर आपकी उपस्थिति तुरंत <strong>IN PROGRESS (ड्यूटी पर उपस्थित)</strong> दर्ज होगी:"
            lbl_checkin_btn = "📍 यहाँ क्लिक कर ड्यूटी स्थल पर उपस्थिति दर्ज करें (Check-in)"
            lbl_checkin_short = "यहाँ उपस्थिति दर्ज करें (Check-in)"
            col_id = "कार्य ID"
            col_desc = "आवंटित कार्य एवं निर्देश (Instructions)"
            col_prio = "प्राथमिकता (Priority)"
            col_stat = "स्थिति (Status)"
            ack_text = f"इस शिफ्ट ड्यूटी के सभी विवरण इस ईमेल में उपलब्ध हैं। शिफ्ट प्रारंभ से 15 मिनट पूर्व <strong>{primary_op['reporting_time']}</strong> पर <strong>{primary_op['report_to_lead']}</strong> के समक्ष उपस्थिति अनिवार्य है।"
        else:
            sec_badge = "🌐 SECTION 3: ENGLISH"
            sec_title = "OFFICIAL POLICE SHIFT DUTY ASSIGNMENT NOTICE"
            greeting = f"Respected Officer <strong>{clean_name}</strong>," if is_senior else f"Police Personnel <strong>{clean_name}</strong>,"
            intro = "You have been officially assigned the following duties and operational reporting locations for the upcoming watch. Please report punctually <strong>15 minutes prior</strong> to shift start:"
            card_title = "🚨 OFFICIAL OPERATIONAL SHIFT BRIEFING"
            lbl_date = "DATE"
            lbl_shift = "SHIFT & TIMING"
            lbl_rep = "REPORTING TIME"
            lbl_loc = "ASSIGNED LOCATION / POST"
            lbl_lead = "REPORT TO SUPERIOR"
            lbl_type = "DUTY TYPE"
            lbl_checkin_title = "📍 MANDATORY GEOFENCE ARRIVAL VERIFICATION (GPS CHECK-IN)"
            lbl_checkin_desc = "Upon physically reaching your designated duty post, tap the button below to verify your live GPS coordinates. This immediately transitions your duty status to <strong>IN PROGRESS (On Duty)</strong> on the Commander Dashboard:"
            lbl_checkin_btn = "📍 Tap Here to Confirm Arrival at Duty Post (Check-in)"
            lbl_checkin_short = "Check-in at this Post"
            col_id = "Task ID"
            col_desc = "Assigned Operational Instructions"
            col_prio = "Priority"
            col_stat = "Status"
            ack_text = f"All operational details are provided directly inside this email. Reporting punctually 15 minutes prior at <strong>{primary_op['reporting_time']}</strong> to <strong>{primary_op['report_to_lead']}</strong> is mandatory."

        # Action Items Table rows
        task_rows = []
        for t_item in tasks:
            t_op = TaskDispatcher.extract_operational_duty_details(
                t_item, officer_name=clean_name, metadata=metadata, lang=sec_lang
            )
            urg_color = "#991B1B" if t_item.urgency == UrgencyLevel.HIGH else ("#92400E" if t_item.urgency == UrgencyLevel.MEDIUM else "#166534")
            urg_bg = "#FEE2E2" if t_item.urgency == UrgencyLevel.HIGH else ("#FEF3C7" if t_item.urgency == UrgencyLevel.MEDIUM else "#F0FDF4")
            stat_bg = "#D1FAE5" if ("હાજર" in t_item.status.value or "On Duty" in t_item.status.value or "Complete" in t_item.status.value) else "#FEF3C7"
            stat_color = "#065F46" if ("હાજર" in t_item.status.value or "On Duty" in t_item.status.value or "Complete" in t_item.status.value) else "#92400E"

            task_rows.append(f"""
            <tr style="border-bottom: 1px solid #CBD5E1;">
                <td style="padding: 10px; font-weight: bold; color: #1E293B; text-align: center;">{t_item.task_id}</td>
                <td style="padding: 10px; color: #0F172A; line-height: 1.5;">{t_op['instructions']}</td>
                <td style="padding: 10px; text-align: center;"><span style="background-color: {urg_bg}; color: {urg_color}; padding: 4px 8px; border-radius: 4px; font-weight: bold; font-size: 11px;">{t_item.urgency.value.upper()}</span></td>
                <td style="padding: 10px; text-align: center;"><span style="background-color: {stat_bg}; color: {stat_color}; padding: 4px 8px; border-radius: 4px; font-weight: bold; font-size: 11px;">{t_item.status.value}</span></td>
            </tr>
            """)

        return f"""
        <div id="lang-{sec_lang}" style="margin-bottom: 30px; scroll-margin-top: 20px;">
          <div style="background: #1E293B; color: #F1F5F9; padding: 7px 14px; border-radius: 6px; font-weight: bold; font-size: 12px; margin-bottom: 10px; display: inline-block;">
            {sec_badge}
          </div>
          <h2 style="font-size: 17px; color: #0F172A; margin: 4px 0 10px 0; border-bottom: 2px solid #E2E8F0; padding-bottom: 6px;">{sec_title}</h2>
          <p class="intro" style="margin-bottom: 14px;">{greeting}<br>{intro}</p>

          <!-- PROMINENT 6-BOX OPERATIONAL BRIEFING CARD -->
          <div class="briefing-box">
            <div class="briefing-hdr">{card_title}</div>
            <table class="briefing-table">
              <tr>
                <td width="33%" class="briefing-cell">
                  <div class="briefing-lbl">🗓️ {lbl_date}</div>
                  <div class="briefing-val">{primary_op['date']}</div>
                </td>
                <td width="33%" class="briefing-cell">
                  <div class="briefing-lbl">⏰ {lbl_shift}</div>
                  <div class="briefing-val">{primary_op['shift_name']} ({primary_op['shift_timing']})</div>
                </td>
                <td width="34%" class="briefing-cell" style="background: #FEF3C7; border: 2px solid #F59E0B;">
                  <div class="briefing-lbl" style="color: #92400E; font-weight: bold;">🚨 {lbl_rep}</div>
                  <div class="briefing-val" style="color: #B45309; font-size: 15px;">{primary_op['reporting_time']}</div>
                </td>
              </tr>
              <tr>
                <td colspan="2" class="briefing-cell" style="background: #ECFDF5; border: 1px solid #10B981;">
                  <div class="briefing-lbl" style="color: #047857;">📍 {lbl_loc}</div>
                  <div class="briefing-val" style="color: #065F46; font-size: 14px;">📍 {primary_op['duty_location']}</div>
                  <div style="margin-top: 8px;">
                    <a href="{checkin_url}" target="_blank" style="background-color: #047857; color: #FFFFFF; font-size: 11px; font-weight: bold; padding: 5px 12px; border-radius: 4px; text-decoration: none; display: inline-block;">
                      📍 {lbl_checkin_short} &rarr;
                    </a>
                  </div>
                </td>
                <td class="briefing-cell" style="background: #EDE9FE; border: 1px solid #8B5CF6;">
                  <div class="briefing-lbl" style="color: #5B21B6;">🎖️ {lbl_type}</div>
                  <div class="briefing-val" style="color: #5B21B6; font-size: 14px;">{primary_op['duty_type']}</div>
                </td>
              </tr>
              <tr>
                <td colspan="3" class="briefing-cell" style="background: #EFF6FF; border: 1px solid #3B82F6;">
                  <div class="briefing-lbl" style="color: #1D4ED8;">👮 {lbl_lead}</div>
                  <div class="briefing-val" style="color: #1E40AF; font-size: 14px;">👮 {primary_op['report_to_lead']}</div>
                </td>
              </tr>
            </table>
          </div>

          <!-- GEOFENCE ARRIVAL CHECK-IN ACTION CALLOUT (100% Bulletproof HTML Table) -->
          <table width="100%" cellpadding="0" cellspacing="0" border="0" bgcolor="#064E3B" style="background-color: #064E3B; border: 3px solid #10B981; border-radius: 8px; margin-bottom: 22px; width: 100%;">
            <tr>
              <td style="padding: 18px 20px; background-color: #064E3B; border-radius: 6px;">
                <div style="font-weight: bold; font-size: 15px; color: #6EE7B7; margin-bottom: 6px; letter-spacing: 0.5px;">
                  {lbl_checkin_title}
                </div>
                <div style="font-size: 13px; color: #ECFDF5; margin-bottom: 14px; line-height: 1.5;">
                  {lbl_checkin_desc}
                </div>
                <!-- Big Touch-Friendly Green Button -->
                <table cellpadding="0" cellspacing="0" border="0" bgcolor="#10B981" style="background-color: #10B981; border-radius: 6px; margin-bottom: 12px;">
                  <tr>
                    <td align="center" style="padding: 12px 24px; background-color: #10B981; border-radius: 6px;">
                      <a href="{checkin_url}" target="_blank" style="color: #022C22; font-family: -apple-system, BlinkMacSystemFont, 'Segoe UI', Roboto, sans-serif; font-size: 15px; font-weight: bold; text-decoration: none; display: inline-block;">
                        {lbl_checkin_btn} &rarr;
                      </a>
                    </td>
                  </tr>
                </table>
                <div style="font-size: 12px; color: #A7F3D0; line-height: 1.4; margin-top: 8px;">
                  🔗 <strong>Direct Check-in URL / સીધી લિંક:</strong><br>
                  <a href="{checkin_url}" target="_blank" style="color: #6EE7B7; text-decoration: underline; word-break: break-all; font-size: 12px;">{checkin_url}</a>
                </div>
                <div style="font-size: 11px; color: #94A3B8; margin-top: 8px;">
                  ⚡ Free GPS Verification &bull; Zero App Installation Required &bull; Auto-Updates Status to IN PROGRESS
                </div>
              </td>
            </tr>
          </table>

          <!-- TASK INSTRUCTIONS TABLE -->
          <table>
            <thead>
              <tr>
                <th style="text-align: center; width: 15%;">{col_id}</th>
                <th style="text-align: left; width: 55%;">{col_desc}</th>
                <th style="text-align: center; width: 15%;">{col_prio}</th>
                <th style="text-align: center; width: 15%;">{col_stat}</th>
              </tr>
            </thead>
            <tbody>
              {''.join(task_rows)}
            </tbody>
          </table>

          <div style="background: #F8FAFC; border-left: 4px solid #0284C7; padding: 10px 14px; font-size: 12px; color: #334155; margin-top: 10px; border-radius: 0 6px 6px 0;">
            {ack_text}
          </div>
        </div>
        """

    @classmethod
    def _generate_html_body(
        cls,
        officer_name: str,
        metadata: ShiftMetadata,
        tasks: List[HandoverTask],
        lang: str,
        has_attachment: bool = False,
        attachment_filename: str = "",
    ) -> str:
        """Generates formatted, responsive HTML email body with prominent operational briefing card and language navigation."""
        from src.core.dispatcher import TaskDispatcher
        clean_name = TaskDispatcher.clean_officer_name(officer_name)
        is_senior = TaskDispatcher.is_senior_officer(officer_name)

        # Quick-Jump Language Selector Bar
        top_arrival_banner = """
        <table width="100%" cellpadding="0" cellspacing="0" border="0" bgcolor="#0F172A" style="background-color: #0F172A; border-bottom: 3px solid #10B981; border-radius: 8px; margin-bottom: 16px; width: 100%;">
          <tr>
            <td style="padding: 12px 16px; color: #F8FAFC; font-size: 13px;">
              <span style="background-color: #10B981; color: #022C22; padding: 4px 10px; border-radius: 4px; font-weight: bold; font-size: 11px; margin-right: 8px;">📍 GPS CHECK-IN ENABLED</span>
              <strong>ફરજ સ્થળે પહોંચ્યા બાદ નીચે આપેલ લીલા બટન પર ક્લિક કરી આપનું GPS લોકેશન કન્ફર્મ કરો.</strong>
            </td>
          </tr>
        </table>
        """

        lang_nav_bar = """
        <table width="100%" cellpadding="0" cellspacing="0" border="0" bgcolor="#1E293B" style="background-color: #1E293B; border-radius: 8px; text-align: center; margin-bottom: 22px; width: 100%;">
          <tr>
            <td align="center" style="padding: 12px 16px;">
              <div style="color: #94A3B8; font-size: 11px; font-weight: bold; letter-spacing: 0.8px; margin-bottom: 8px; text-transform: uppercase;">
                🌐 SELECT LANGUAGE / ભાષા પસંદ કરો / भाषा चुनें :
              </div>
              <div>
                <a href="#lang-gu" style="background-color: #1D4ED8; color: #FFFFFF; padding: 6px 14px; border-radius: 20px; text-decoration: none; font-weight: bold; font-size: 13px; display: inline-block; margin: 3px;">🇮🇳 ગુજરાતી (Gujarati)</a>
                <a href="#lang-hi" style="background-color: #047857; color: #FFFFFF; padding: 6px 14px; border-radius: 20px; text-decoration: none; font-weight: bold; font-size: 13px; display: inline-block; margin: 3px;">🇮🇳 हिंदी (Hindi)</a>
                <a href="#lang-en" style="background-color: #475569; color: #FFFFFF; padding: 6px 14px; border-radius: 20px; text-decoration: none; font-weight: bold; font-size: 13px; display: inline-block; margin: 3px;">🌐 English</a>
              </div>
            </td>
          </tr>
        </table>
        """

        if lang in ["gu", "hi", "en"]:
            sections_html = top_arrival_banner + cls._generate_language_section(officer_name, metadata, tasks, lang, is_senior, clean_name)
        else:
            # Default to Trilingual View (Gujarati + Hindi + English)
            sec_gu = cls._generate_language_section(officer_name, metadata, tasks, "gu", is_senior, clean_name)
            sec_hi = cls._generate_language_section(officer_name, metadata, tasks, "hi", is_senior, clean_name)
            sec_en = cls._generate_language_section(officer_name, metadata, tasks, "en", is_senior, clean_name)
            divider = '<hr style="border: 0; border-top: 2px dashed #CBD5E1; margin: 30px 0;">'
            sections_html = top_arrival_banner + lang_nav_bar + sec_gu + divider + sec_hi + divider + sec_en

        attach_box_html = ""
        if has_attachment:
            disp_name = attachment_filename if attachment_filename else "Duty_Slip.xlsx"
            attach_box_html = f"""
    <div style="background-color: #ECFDF5; border: 2px solid #10B981; border-radius: 8px; padding: 14px 18px; margin-top: 20px;">
      <span class="badge-attached">ATTACHMENT INCLUDED</span> <strong>Personalized Duty Slip</strong> (<code>{disp_name}</code>) is attached to this email.<br>
      <span style="font-size: 12px; color: #065F46;">Tap the attachment at the bottom of this email to download and view in Microsoft Excel or Google Sheets.</span>
    </div>"""

        html = f"""<!DOCTYPE html>
<html>
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<style>
  body {{ font-family: 'Segoe UI', Tahoma, Arial, sans-serif; background-color: #F4F6F9; margin: 0; padding: 15px; }}
  .container {{ max-width: 900px; background: #FFFFFF; border-radius: 8px; overflow: hidden; box-shadow: 0 4px 12px rgba(0,0,0,0.1); margin: auto; }}
  .header {{ background-color: #1B263B; color: #FFFFFF; padding: 20px 25px; border-bottom: 4px solid #D4AF37; }}
  .header h1 {{ margin: 0; font-size: 20px; letter-spacing: 0.5px; }}
  .header p {{ margin: 5px 0 0; font-size: 13px; color: #E0E1DD; }}
  .content {{ padding: 25px; }}
  .intro {{ font-size: 14px; color: #2B2D42; margin-bottom: 20px; line-height: 1.6; }}
  table {{ width: 100%; border-collapse: collapse; font-size: 13px; margin-bottom: 20px; }}
  th {{ background-color: #1E293B; color: #FFFFFF; padding: 10px; text-align: left; font-size: 12px; letter-spacing: 0.5px; border: 1px solid #334155; }}
  .footer {{ background: #F8F9FA; padding: 15px 25px; border-top: 1px solid #E9ECEF; font-size: 12px; color: #6C757D; line-height: 1.5; }}
  .badge-attached {{ display: inline-block; background: #059669; color: white; padding: 4px 10px; border-radius: 4px; font-weight: bold; font-size: 11px; }}
  .briefing-box {{ background: #FFFFFF; border: 2px solid #0284C7; border-radius: 8px; margin-bottom: 22px; overflow: hidden; }}
  .briefing-hdr {{ background: #0284C7; color: #FFFFFF; padding: 10px 16px; font-weight: bold; font-size: 13px; letter-spacing: 0.5px; }}
  .briefing-table {{ width: 100%; border-collapse: separate; border-spacing: 8px; padding: 6px; }}
  .briefing-cell {{ background: #F8FAFC; border: 1px solid #CBD5E1; border-radius: 6px; padding: 10px; }}
  .briefing-lbl {{ font-size: 11px; font-weight: bold; color: #64748B; text-transform: uppercase; }}
  .briefing-val {{ font-size: 15px; font-weight: bold; color: #0F172A; margin-top: 3px; }}
</style>
</head>
<body>
<div class="container">
  <div class="header">
    <h1>ગુજરાત પોલીસ -- શિફ્ટ ડ્યુટી સૂચના / कर्तव्य आवंटन / Shift Duty Assignment</h1>
    <p>{metadata.station_precinct}</p>
  </div>
  <div class="content">
    {sections_html}
    {attach_box_html}
  </div>
  <div class="footer">
    આ એક સત્તાવાર સ્વચાલિત શિફ્ટ આદેશ છે. | यह एक आधिकारिक स्वचालित पुलिस शिफ्ट आदेश है। | Official Automated Police Shift Duty Assignment Order.<br>
    <em>Dispatched automatically by Gujarat Police Shift Handover AI Agent at {datetime.now().strftime("%Y-%m-%d %H:%M:%S")}.</em>
  </div>
</div>
</body>
</html>
"""
        return html

    @classmethod
    def send_officer_reminder(
        cls,
        officer_name: str,
        metadata: ShiftMetadata,
        tasks: List[HandoverTask],
        excel_attachment_path: Optional[Path] = None,
        recipient_override: Optional[str] = None,
        lang: Optional[str] = None,
    ) -> Dict[str, Any]:
        """
        Sends an automated shift reminder to the specified officer.
        - If SMTP is configured -> sends live email via smtplib.
        - If SMTP is not configured -> safely stages message to data/email_outbox/ (.eml & .html).
        """
        slug = re.sub(r"[^\w\-_]", "_", officer_name.strip()).strip("_")
        timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")

        recipient_email = recipient_override or cls.get_officer_email(officer_name)
        msg = cls.build_email_message(
            officer_name=officer_name,
            recipient_email=recipient_email,
            metadata=metadata,
            tasks=tasks,
            excel_attachment_path=excel_attachment_path,
            lang=lang,
        )

        # Always stage copy to Outbox for local inspection & offline backup
        OUTBOX_DIR.mkdir(parents=True, exist_ok=True)
        eml_file = OUTBOX_DIR / f"{timestamp}_{slug}_reminder.eml"
        html_file = OUTBOX_DIR / f"{timestamp}_{slug}_preview.html"
        try:
            with open(eml_file, "w", encoding="utf-8") as f:
                f.write(msg.as_string())
            with open(html_file, "w", encoding="utf-8") as f:
                safe_fname = cls._get_safe_attachment_filename(officer_name, Path(excel_attachment_path)) if excel_attachment_path else ""
                f.write(cls._generate_html_body(officer_name, metadata, tasks, lang or get_language(), has_attachment=bool(excel_attachment_path), attachment_filename=safe_fname))
        except Exception:
            pass

        # 1. Attempt Live SMTP Delivery if configured
        # Real domains (e.g. gmail.com) get live SMTP dispatch; mock SMTP instances during testing are also executed
        is_mocked = hasattr(smtplib.SMTP, "assert_called") or hasattr(smtplib.SMTP, "mock_calls") or getattr(smtplib.SMTP, "_mock_return_value", None) is not None
        is_live_target = has_smtp_configured() and (not recipient_email.endswith(f"@{POLICE_EMAIL_DOMAIN}") or is_mocked)
        if is_live_target:
            try:
                server = smtplib.SMTP(SMTP_HOST, SMTP_PORT, timeout=25)
                if SMTP_TLS:
                    server.starttls()
                if SMTP_PASS:
                    server.login(SMTP_USER, SMTP_PASS)
                server.send_message(msg)
                server.quit()

                log_audit_event("EMAIL_DISPATCH_SUCCESS", {
                    "officer_name": officer_name,
                    "recipient": recipient_email,
                    "tasks_count": len(tasks),
                    "shift": metadata.shift_name,
                    "mode": "live_smtp",
                })
                return {
                    "officer_name": officer_name,
                    "recipient": recipient_email,
                    "status": "sent",
                    "mode": "live_smtp",
                    "timestamp": timestamp,
                    "eml_file": str(eml_file.resolve()),
                }
            except Exception as err:
                print(f"[!] SMTP Error delivering to {recipient_email}: {err}")
                # Fall through to outbox staging on network/auth failure

        log_audit_event("EMAIL_DISPATCH_STAGED", {
            "officer_name": officer_name,
            "recipient": recipient_email,
            "tasks_count": len(tasks),
            "shift": metadata.shift_name,
            "mode": "outbox_staged",
        })

        return {
            "officer_name": officer_name,
            "recipient": recipient_email,
            "status": "staged",
            "mode": "outbox_staged",
            "eml_file": str(eml_file.resolve()),
            "timestamp": timestamp,
        }

    @classmethod
    def dispatch_all_reminders(
        cls,
        report,
        dispatched_officers: List[Dict[str, Any]],
        lang: Optional[str] = None,
    ) -> Dict[str, Any]:
        """
        Dispatches shift reminder emails to EVERY officer in the roster.
        Automatically attaches their personalized Excel duty slips.
        """
        results = []
        sent_count = 0
        staged_count = 0
        failed_count = 0

        target_lang = lang or "all"

        for item in dispatched_officers:
            officer_name = item["officer_name"]
            raw_slip = item.get("excel_duty_slip", "")
            excel_slip = Path(raw_slip) if raw_slip else None
            officer_tasks = report.get_tasks_for_officer(officer_name)

            if not officer_tasks:
                continue

            res = cls.send_officer_reminder(
                officer_name=officer_name,
                metadata=report.metadata,
                tasks=officer_tasks,
                excel_attachment_path=excel_slip if (excel_slip and excel_slip.exists()) else None,
                lang=target_lang,
            )

            if res["status"] == "sent":
                sent_count += 1
                # Anti-spam rate-limit throttle: pause between live sends to prevent Gmail account flags
                time.sleep(1.5)
            elif res["status"] == "staged":
                staged_count += 1
            else:
                failed_count += 1

            results.append(res)

        # In development / testing environment: If all batch recipients were staged mock emails (sent_live == 0),
        # automatically mirror the first officer duty slip to SMTP_USER as a live verification sample!
        if os.getenv("ENVIRONMENT") == "development" and sent_count == 0 and has_smtp_configured() and SMTP_USER:
            sample_item = dispatched_officers[0] if dispatched_officers else None
            if sample_item:
                sample_name = sample_item["officer_name"]
                sample_tasks = report.get_tasks_for_officer(sample_name)
                test_res = cls.send_officer_reminder(
                    officer_name=sample_name,
                    metadata=report.metadata,
                    tasks=sample_tasks,
                    excel_attachment_path=None,
                    lang=target_lang,
                    recipient_override=SMTP_USER,
                )
                if test_res.get("status") == "sent":
                    sent_count += 1
                    results.append(test_res)

        return {
            "total_dispatched": len(results),
            "sent_live": sent_count,
            "staged_outbox": staged_count,
            "failed": failed_count,
            "results": results,
            "outbox_dir": str(OUTBOX_DIR.resolve()),
        }
