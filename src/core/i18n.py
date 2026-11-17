"""
Internationalization (i18n) module for Police Shift Handover AI Agent.
Provides native support for:
- English ('en')
- Hindi ('hi' / हिन्दी)
- Gujarati ('gu' / ગુજરાતી)
"""

from typing import Dict, Any

SUPPORTED_LANGUAGES = {
    "en": "English",
    "hi": "Hindi (हिन्दी)",
    "gu": "Gujarati (ગુજરાતી)",
}

_CURRENT_LANGUAGE = "en"


def set_language(lang_code: str) -> str:
    """Sets the active system language. Defaults to 'en' if invalid."""
    global _CURRENT_LANGUAGE
    code = (lang_code or "").strip().lower()
    if code in ["gu", "gujarati", "guj"]:
        _CURRENT_LANGUAGE = "gu"
    elif code in ["hi", "hindi", "hin"]:
        _CURRENT_LANGUAGE = "hi"
    else:
        _CURRENT_LANGUAGE = "en"
    return _CURRENT_LANGUAGE


def get_language() -> str:
    """Returns the current active language code ('en', 'hi', or 'gu')."""
    return _CURRENT_LANGUAGE


def get_language_display(lang_code: str = None) -> str:
    """Returns human-readable display name for language code."""
    code = lang_code or _CURRENT_LANGUAGE
    return SUPPORTED_LANGUAGES.get(code, "English")


TRANSLATIONS: Dict[str, Dict[str, str]] = {
    # Main Console & Headers
    "master_title": {
        "en": "POLICE PRECINCT MASTER SHIFT HANDOVER -- LEAD SUPERVISOR REPORT",
        "hi": "पुलिस थाना मास्टर शिफ्ट हैंडओवर -- मुख्य पर्यवेक्षक रिपोर्ट",
        "gu": "પોલીસ સ્ટેશન માસ્ટર શિફ્ટ હેન્ડઓવર -- મુખ્ય સુપરવાઇઝર રિપોર્ટ",
    },
    "master_role_subtitle": {
        "en": "[ROLE: LEAD INSPECTOR / SHIFT COMMANDER -- RESTRICTED ACCESS]",
        "hi": "[भूमिका: मुख्य निरीक्षक / शिफ्ट कमांडर -- गोपनीय एवं सीमित पहुंच]",
        "gu": "[ભૂમિકા: મુખ્ય નિરીક્ષક / શિફ્ટ કમાન્ડર -- અધિકૃત અને ગોપનીય]",
    },
    "officer_title": {
        "en": "POLICE DEPARTMENT -- INDIVIDUAL OFFICER SHIFT BRIEFING",
        "hi": "पुलिस विभाग -- व्यक्तिगत अधिकारी शिफ्ट ब्रीफिंग",
        "gu": "પોલીસ વિભાગ -- વ્યક્તિગત પોલીસ કર્મચારી શિફ્ટ બ્રીફિંગ",
    },
    "officer_role_subtitle": {
        "en": "[ROLE: ASSIGNED FIELD OFFICER / RESPECTIVE OFFICER VIEW]",
        "hi": "[भूमिका: संबंधित फील्ड अधिकारी / व्यक्तिगत कार्य दृश्य]",
        "gu": "[ભૂમિકા: સંબંધિત ફિલ્ડ પોલીસ કર્મચારી / વ્યક્તિગત ડ્યુટી સ્લિપ]",
    },
    # Metadata labels
    "report_id": {
        "en": "Report ID",
        "hi": "रिपोर्ट आईडी",
        "gu": "રિપોર્ટ આઈડી",
    },
    "generated_at": {
        "en": "Generated At",
        "hi": "उत्पन्न समय",
        "gu": "બનાવ્યા તારીખ/સમય",
    },
    "handover_date": {
        "en": "Handover Date",
        "hi": "हैंडओवर दिनांक",
        "gu": "હેન્ડઓવર તારીખ",
    },
    "shift_watch": {
        "en": "Shift / Watch",
        "hi": "शिफ्ट / पहरा",
        "gu": "શિફ્ટ / પહેરો",
    },
    "outgoing_lead": {
        "en": "Outgoing Lead",
        "hi": "निवर्तमान अधिकारी",
        "gu": "રવાના થતા અધિકારી",
    },
    "incoming_lead": {
        "en": "Incoming Lead",
        "hi": "आगामी अधिकारी",
        "gu": "નવા આવતા અધિકારી",
    },
    "supervising_lead": {
        "en": "Supervising Lead",
        "hi": "पर्यवेक्षण अधिकारी",
        "gu": "સુપરવાઇઝિંગ અધિકારી",
    },
    "station_sector": {
        "en": "Station/Sector",
        "hi": "थाना / सेक्टर",
        "gu": "પોલીસ મથક / સેક્ટર",
    },
    "officer_name_label": {
        "en": "Officer / Personnel",
        "hi": "अधिकारी / कार्मिक",
        "gu": "પોલીસ કર્મચારી / નામ",
    },
    # Section Headers
    "executive_summary_title": {
        "en": "[EXECUTIVE SHIFT SUMMARY]",
        "hi": "[कार्यकारी शिफ्ट सारांश]",
        "gu": "[મુખ્ય શિફ્ટ સારાંશ]",
    },
    "all_tasks_title": {
        "en": "[ALL ASSIGNED ACTION ITEMS & PENDING TASKS]",
        "hi": "[सभी आवंटित कार्य एवं लंबित कार्य]",
        "gu": "[તમામ સોંપાયેલા કાર્યો અને બાકી કામગીરી]",
    },
    "officer_tasks_title": {
        "en": "[YOUR ASSIGNED ACTION ITEMS]",
        "hi": "[आपके आवंटित कार्य]",
        "gu": "[તમને સોંપવામાં આવેલી ફરજો / કામગીરી]",
    },
    "no_tasks_lead": {
        "en": "  (No pending follow-ups or action items detected in provided notes)",
        "hi": "  (प्रदान किए गए नोट्स में कोई लंबित कार्य या फॉलो-अप नहीं मिला)",
        "gu": "  (આપેલી નોંધોમાં કોઈ બાકી કામગીરી કે ફોલો-અપ મળ્યા નથી)",
    },
    "no_tasks_officer": {
        "en": "  [i] No pending action items or specific tasks assigned to '{name}' for this shift.\n      Report to your squad sergeant or lead inspector for general assignment.",
        "hi": "  [i] इस शिफ्ट के लिए '{name}' को कोई लंबित कार्य आवंटित नहीं है।\n      सामान्य कार्य आवंटन के लिए अपने सार्जेंट या मुख्य निरीक्षक से संपर्क करें।",
        "gu": "  [i] આ શિફ્ટ માટે '{name}' ને કોઈ બાકી ફરજ કે કાર્ય સોંપાયેલ નથી.\n      સામાન્ય ફરજ માટે તમારા કંપની મેજર અથવા મુખ્ય નિરીક્ષકનો સંપર્ક કરો.",
    },
    # Task item labels
    "task_label": {
        "en": "TASK",
        "hi": "कार्य",
        "gu": "કાર્ય",
    },
    "status_label": {
        "en": "Status",
        "hi": "स्थिति",
        "gu": "સ્થિતિ",
    },
    "description_label": {
        "en": "Description",
        "hi": "विवरण",
        "gu": "વિગત / ફરજ",
    },
    "action_item_label": {
        "en": "Action Item",
        "hi": "कार्य विवरण",
        "gu": "કામગીરી વિગત",
    },
    "assigned_to_label": {
        "en": "Assigned To",
        "hi": "आवंटित अधिकारी",
        "gu": "સોંપાયેલ કર્મચારી",
    },
    "deadline_label": {
        "en": "Deadline",
        "hi": "समय सीमा",
        "gu": "સમય મર્યાદા",
    },
    "due_by_label": {
        "en": "Due By",
        "hi": "पूर्ण करने का समय",
        "gu": "પૂર્ણ કરવાનો સમય",
    },
    "source_note_label": {
        "en": "Source Note",
        "hi": "मूल नोट",
        "gu": "મૂળ નોંધ",
    },
    # Urgency & Status
    "urgency_high": {
        "en": "HIGH",
        "hi": "उच्च प्राथमिकता",
        "gu": "તાકીદનું / HIGH",
    },
    "urgency_medium": {
        "en": "MEDIUM",
        "hi": "मध्यम",
        "gu": "મધ્યમ",
    },
    "urgency_routine": {
        "en": "ROUTINE",
        "hi": "सामान्य",
        "gu": "સામાન્ય",
    },
    "status_pending": {
        "en": "Pending",
        "hi": "लंबित",
        "gu": "બાકી (Pending)",
    },
    "status_in_progress": {
        "en": "In Progress",
        "hi": "प्रगति पर",
        "gu": "ચાલુ (In Progress)",
    },
    "status_completed": {
        "en": "Completed",
        "hi": "पूर्ण",
        "gu": "પૂર્ણ (Completed)",
    },
    # Alerts Section
    "supervisor_alerts_title": {
        "en": "[SUPERVISOR AUDIT ALERTS & AMBIGUITIES]",
        "hi": "[पर्यवेक्षक ऑडिट अलर्ट एवं अस्पष्टताएं]",
        "gu": "[સુપરવાઇઝર ઓડિટ એલર્ટ અને અસ્પષ્ટતાઓ]",
    },
    "confidential_alert_notice": {
        "en": " (NOTICE: Confidential supervision alerts — visible to Lead Inspector only)",
        "hi": " (सूचना: गोपनीय पर्यवेक्षण अलर्ट — केवल मुख्य निरीक्षक को दृश्यमान)",
        "gu": " (સૂચના: ગુપ્ત સુપરવિઝન એલર્ટ — ફક્ત મુખ્ય નિરીક્ષક માટે જ)",
    },
    "no_alerts": {
        "en": "  (None flagged - all detected tasks have explicit context)",
        "hi": "  (कोई अलर्ट नहीं - सभी पहचाने गए कार्यों में स्पष्ट विवरण मौजूद है)",
        "gu": "  (કોઈ એલર્ટ નથી - તમામ કાર્યોમાં સ્પષ્ટ વિગતો ઉપલબ્ધ છે)",
    },
    "alert_label": {
        "en": "Alert",
        "hi": "अलर्ट",
        "gu": "એલર્ટ",
    },
    "detail_label": {
        "en": "Detail",
        "hi": "विवरण",
        "gu": "વિગત",
    },
    "recommendation_label": {
        "en": "Recommendation",
        "hi": "सिफारिश / निर्देश",
        "gu": "ભલામણ / સૂચના",
    },
    # Sign-offs
    "lead_signoff_title": {
        "en": "[MANDATORY LEAD SUPERVISOR OPERATIONAL SIGN-OFF]",
        "hi": "[अनिवार्य मुख्य पर्यवेक्षक परिचालन हस्ताक्षर]",
        "gu": "[મુખ્ય સુપરવાઇઝર સત્તાવાર સહી અને મંજૂરી]",
    },
    "lead_signoff_notice": {
        "en": "  NOTICE: This report is an AI-assisted administrative draft.\n  Incoming Lead Supervisor must verify all items prior to operational acceptance.",
        "hi": "  सूचना: यह रिपोर्ट एआई-सहायता प्राप्त प्रशासनिक ड्राफ्ट है।\n  परिचालन स्वीकृति से पहले मुख्य पर्यवेक्षक द्वारा सभी मदों का सत्यापन अनिवार्य है।",
        "gu": "  સૂચના: આ અહેવાલ એઆઈ-સહાયિત વહીવટી ડ્રાફ્ટ છે.\n  કામગીરી સ્વીકારતા પહેલાં નવા આવતા મુખ્ય સુપરવાઇઝરે તમામ બાબતોની ચકાસણી કરવી ફરજિયાત છે.",
    },
    "verification_status": {
        "en": "Verification Status",
        "hi": "सत्यापन स्थिति",
        "gu": "ચકાસણી સ્થિતિ",
    },
    "lead_signature_line": {
        "en": "  Lead Inspector Signature: _______________________ Date: _________ Time: _____",
        "hi": "  मुख्य निरीक्षक हस्ताक्षर: _______________________ दिनांक: _________ समय: _____",
        "gu": "  મુખ્ય નિરીક્ષક સહી: _______________________ તારીખ: _________ સમય: _____",
    },
    "officer_acknowledgment_title": {
        "en": "[OFFICER DUTY ACKNOWLEDGMENT]",
        "hi": "[अधिकारी कर्तव्य अभिस्वीकृति]",
        "gu": "[પોલીસ કર્મચારી ફરજ સ્વીકૃતિ]",
    },
    "officer_acknowledgment_text": {
        "en": "  I acknowledge receipt of my assigned shift duties and operational deadlines.",
        "hi": "  मैं अपने आवंटित शिफ्ट कर्तव्यों और परिचालन समय सीमाओं की प्राप्ति स्वीकार करता/करती हूँ।",
        "gu": "  હું મારી સોંપાયેલી શિફ્ટ ફરજો અને સમય મર્યાદાની પ્રાપ્તિ સ્વીકારું છું.",
    },
    "officer_signature_line": {
        "en": "  Officer Signature ({name}): _____________________  Time: _________",
        "hi": "  अधिकारी हस्ताक्षर ({name}): _____________________  समय: _________",
        "gu": "  કર્મચારીની સહી ({name}): _____________________  સમય: _________",
    },
    # Automated Dispatch
    "dispatch_in_progress": {
        "en": "AUTOMATED TASK DISPATCH & BATCH DELEGATION IN PROGRESS...",
        "hi": "स्वचालित कार्य प्रेषण एवं बैच वितरण जारी है...",
        "gu": "સ્વચાલિત કાર્ય વિતરણ અને બેચ ડિસ્પેચ પ્રક્રિયા શરૂ છે...",
    },
    "dispatch_complete": {
        "en": "AUTOMATION COMPLETE: Dispatched duties for {count} officers!",
        "hi": "स्वचालन पूर्ण: {count} अधिकारियों के लिए कार्य प्रेषित किए गए!",
        "gu": "પ્રક્રિયા પૂર્ણ: {count} પોલીસ કર્મચારીઓ માટે ડ્યુટી સ્લિપ તૈયાર!",
    },
    "total_dispatched": {
        "en": "Total Tasks Dispatched",
        "hi": "कुल प्रेषित कार्य",
        "gu": "કુલ ફાળવાયેલ કાર્યો",
    },
    "unassigned_left": {
        "en": "Unassigned Tasks Left",
        "hi": "अनावंटित शेष कार्य",
        "gu": "બાકી રહેલા અસાઇન વગરના કાર્યો",
    },
    "dispatch_dir": {
        "en": "Dispatch Directory",
        "hi": "प्रेषण निर्देशिका",
        "gu": "ડિસ્પેચ ડિરેક્ટરી",
    },
    "individual_files_created": {
        "en": "Individual Officer Duty Files Created:",
        "hi": "व्यक्तिगत अधिकारी ड्यूटी फाइलें बनाई गईं:",
        "gu": "તૈયાર થયેલી વ્યક્તિગત પોલીસ ડ્યુટી સ્લિપ ફાઇલો:",
    },
    # Interactive Menu
    "menu_header": {
        "en": "POLICE SHIFT HANDOVER AI AGENT -- ROLE-BASED COMMAND CONSOLE",
        "hi": "पुलिस शिफ्ट हैंडओवर एआई एजेंट -- रोल-आधारित कमांड कंसोल",
        "gu": "પોલીસ શિફ્ટ હેન્ડઓવર એઆઈ એજન્ટ -- ભૂમિકા આધારિત કમાન્ડ કન્સોલ",
    },
    "lead_portal": {
        "en": "--- [A] LEAD INSPECTOR / SUPERVISOR PORTAL ---",
        "hi": "--- [A] मुख्य निरीक्षक / पर्यवेक्षक पोर्टल ---",
        "gu": "--- [A] મુખ્ય નિરીક્ષક / સુપરવાઇઝર પોર્ટલ ---",
    },
    "menu_opt1": {
        "en": "1. Load Handover File & Run Full Autonomous Agent (Excel Table + Email All Officers + Manifest)",
        "hi": "1. हैंडओवर फाइल लोड करें और पूर्ण स्वचालित AI एजेंट चलाएं (एक्सेल टेबल + सभी अधिकारियों को ईमेल + मैनिफेस्ट)",
        "gu": "૧. હેન્ડઓવર ફાઇલ લોડ કરો અને સંપૂર્ણ ઓટોમેટેડ AI એજન્ટ ચલાવો (Excel ટેબલ + તમામ અધિકારીઓને ઇમેઇલ + મેનિફેસ્ટ)",
    },
    "menu_opt2": {
        "en": "2. Master View of Handovered File (Terminal Form of Excel Sheet)",
        "hi": "2. हैंडओवर फाइल का मास्टर व्यू (एक्सेल अनुसार टर्मिनल टेबल)",
        "gu": "૨. હેન્ડઓવર થયેલ ફાઇલનો માસ્ટર વ્યુ (એક્સેલ શીટ મુજબ ટર્મિનલ વ્યુ)",
    },
    "menu_opt3": {
        "en": "3. View Automated Dispatch Manifest & Unassigned Tasks (Lead Officer Only)",
        "hi": "3. स्वचालित प्रेषण घोषणापत्र एवं अनावंटित कार्य (केवल मुख्य अधिकारी हेतु)",
        "gu": "૩. ઓટોમેટેડ ડિસ્પેચ યાદી અને બાકી કાર્યો (ફક્ત મુખ્ય લીડ અધિકારી માટે)",
    },
    "terminal_excel_title": {
        "en": "POLICE MASTER SHIFT HANDOVER ROSTER -- TERMINAL EXCEL VIEW",
        "hi": "पुलिस मास्टर शिफ्ट हैंडओवर रोस्टर -- टर्मिनल एक्सेल व्यू",
        "gu": "પોલીસ માસ્ટર શિફ્ટ હેન્ડઓવર રોસ્ટર -- ટર્મિનલ એક્સેલ વ્યુ",
    },
    "table_task_id": {
        "en": "Task ID",
        "hi": "कार्य आईडी",
        "gu": "કાર્ય ID",
    },
    "table_urgency": {
        "en": "Urgency",
        "hi": "प्राथमिकता",
        "gu": "અગ્રતા",
    },
    "table_status": {
        "en": "Status",
        "hi": "स्थिति",
        "gu": "સ્થિતિ",
    },
    "table_desc": {
        "en": "Assignment & Duty Description",
        "hi": "कार्य एवं ड्यूटी विवरण",
        "gu": "સોંપાયેલ ફરજ / વિગત",
    },
    "table_assigned": {
        "en": "Assigned Personnel",
        "hi": "आवंटित कार्मिक",
        "gu": "પોલીસ કર્મચારી",
    },
    "table_deadline": {
        "en": "Deadline / Shift",
        "hi": "समय सीमा / शिफ्ट",
        "gu": "સમય મર્યાદા / શિફ્ટ",
    },
    "table_officer_duty": {
        "en": "Your Assigned Duty / Action Item",
        "hi": "आपके लिए निर्धारित कार्य / ड्यूटी",
        "gu": "તમને સોંપવામાં આવેલી ફરજ / કામગીરી",
    },
    "table_due_by": {
        "en": "Due By / Shift Time",
        "hi": "पूर्ण करने की समय सीमा",
        "gu": "પૂર્ણ કરવાનો સમય / શિફ્ટ",
    },
    "excel_worksheet_label": {
        "en": "[EXCEL ROSTER WORKSHEET: ACTION ITEMS & PERSONNEL ALLOCATION]",
        "hi": "[एक्सेल रोस्टर वर्कशीट: कार्य एवं पुलिस कार्मिक ड्यूटी आवंटन]",
        "gu": "[એક્સેલ રોસ્ટર વર્કશીટ: કાર્યો અને કર્મચારી ડ્યુટી ફાળવણી]",
    },
    "officer_excel_worksheet_label": {
        "en": "[INDIVIDUAL OFFICER EXCEL DUTY SHEET]",
        "hi": "[व्यक्तिगत अधिकारी एक्सेल ड्यूटी शीट]",
        "gu": "[વ્યક્તિગત પોલીસ કર્મચારી એક્સેલ ડ્યુટી સ્લિપ]",
    },
    "lead_only_manifest_title": {
        "en": "LEAD INSPECTOR / SUPERVISOR PORTAL -- DISPATCH MANIFEST & AUDIT",
        "hi": "मुख्य निरीक्षक / पर्यवेक्षक पोर्टल -- प्रेषण घोषणापत्र एवं ऑडिट",
        "gu": "મુખ્ય નિરીક્ષક / સુપરવાઇઝર પોર્ટલ -- ડિસ્પેચ યાદી અને ઓડિટ",
    },
    "restricted_lead_only": {
        "en": "[RESTRICTED ACCESS: LEAD SUPERVISOR ONLY]",
        "hi": "[गोपनीय एवं सीमित पहुंच: केवल मुख्य पर्यवेक्षक हेतु]",
        "gu": "[ગોપનીય અને મર્યાદિત પ્રવેશ: ફક્ત મુખ્ય સુપરવાઇઝર માટે]",
    },
    "file_loaded_success": {
        "en": "[+] Master Handover File successfully loaded and active in system memory!",
        "hi": "[+] मास्टर हैंडओवर फाइल सफलतापूर्वक लोड होकर सिस्टम मेमोरी में सक्रिय है!",
        "gu": "[+] માસ્ટર હેન્ડઓવર ફાઇલ સફળતાપૂર્વક લોડ થઈ સિસ્ટમ મેમરીમાં સક્રિય છે!",
    },
    "emails_sent_label": {
        "en": "Automated Email Reminders Dispatched",
        "hi": "स्वचालित ईमेल स्मरण पत्र प्रेषित",
        "gu": "સ્વચાલિત ઇમેઇલ રીમાઇન્ડર મોકલાયા",
    },
    "live_smtp_label": {
        "en": "Live SMTP Emails Delivered",
        "hi": "लाइव एसएमटीपी ईमेल डिलीवर",
        "gu": "લાઈવ SMTP ઇમેઇલ ડિલિવર",
    },
    "outbox_staged_label": {
        "en": "Staged to Email Outbox (.eml)",
        "hi": "ईमेल आउटबॉक्स में सुरक्षित (.eml)",
        "gu": "ઇમેઇલ આઉટબોક્સમાં સેવ (.eml)",
    },
    "menu_opt4": {
        "en": "4. Enter / Paste New Shift Notes Directly (Interactive)",
        "hi": "4. सीधे नए शिफ्ट नोट्स दर्ज / पेस्ट करें (इंटरएक्टिव)",
        "gu": "૪. નવી શિફ્ટ નોંધો સીધી ટાઈપ / પેસ્ટ કરો (ઇન્ટરેક્ટિવ)",
    },
    "officer_portal": {
        "en": "--- [B] RESPECTIVE FIELD OFFICER PORTAL ---",
        "hi": "--- [B] संबंधित फील्ड अधिकारी पोर्टल ---",
        "gu": "--- [B] સંબંધિત ફિલ્ડ પોલીસ કર્મચારી પોર્ટલ ---",
    },
    "menu_opt5": {
        "en": "5. Officer Duty Login (View My Personal Assigned Tasks & Deadlines)",
        "hi": "5. अधिकारी ड्यूटी लॉगिन (केवल अपने व्यक्तिगत कार्य और समय सीमा देखें)",
        "gu": "૫. કર્મચારી ડ્યુટી લોગિન (માત્ર પોતાની સોંપાયેલ ફરજો અને સમય મર્યાદા જુઓ)",
    },
    "system_portal": {
        "en": "--- [C] SYSTEM, LANGUAGE & SETTINGS ---",
        "hi": "--- [C] सिस्टम, भाषा एवं सेटिंग्स ---",
        "gu": "--- [C] સિસ્ટમ, ભાષા અને સેટિંગ્સ ---",
    },
    "menu_opt6": {
        "en": "6. View Past Handover Report History & Master Exports",
        "hi": "6. पिछला हैंडओवर रिपोर्ट इतिहास एवं मास्टर निर्यात देखें",
        "gu": "૬. અગાઉના હેન્ડઓવર રિપોર્ટ ઇતિહાસ અને માસ્ટર નિકાસ જુઓ",
    },
    "menu_opt7": {
        "en": "7. Change Language (English / Gujarati / Hindi) [Current: {curr_lang}]",
        "hi": "7. भाषा बदलें (Change Language) [वर्तमान: {curr_lang}]",
        "gu": "૭. ભાષા બદલો (Change Language) [હાલની ભાષા: {curr_lang}]",
    },
    "menu_opt8": {
        "en": "8. Switch Engine Mode (Current: {engine})",
        "hi": "8. इंजन मोड बदलें (वर्तमान: {engine})",
        "gu": "૮. એન્જિન મોડ બદલો (હાલનું: {engine})",
    },
    "menu_opt9": {
        "en": "9. Exit",
        "hi": "9. बाहर निकलें",
        "gu": "૯. બહાર નીકળો (Exit)",
    },
    "select_option": {
        "en": "Select an option (1-9): ",
        "hi": "विकल्प चुनें (1-9): ",
        "gu": "વિકલ્પ પસંદ કરો (૧-૯): ",
    },
    "officer_login_prompt": {
        "en": "Enter your Name or Badge (e.g. 'વંદના જસુભાઇ', 'Officer Davis', '2307'): ",
        "hi": "अपना नाम या बैच / बकल नंबर दर्ज करें (उदा. 'Officer Davis', '2307'): ",
        "gu": "તમારું નામ અથવા બકલ નંબર દાખલ કરો (દા.ત. 'વંદના જસુભાઇ', '૨૩૦૭'): ",
    },
    "enter_handover_path": {
        "en": "\nEnter path to handover file (Press Enter for default master): ",
        "hi": "\nहैंडओवर फाइल का पथ दर्ज करें (डिफ़ॉल्ट मास्टर के लिए एंटर दबाएं): ",
        "gu": "\nહેન્ડઓવર ફાઇલનો પાથ દાખલ કરો (ડિફોલ્ટ માસ્ટર ફાઇલ માટે Enter દબાવો): ",
    },
}


def t(key: str, lang: str = None, **kwargs: Any) -> str:
    """
    Translates a translation key to the requested or active language.
    Falls back to English if the translation key or target language is missing.
    """
    target_lang = lang or _CURRENT_LANGUAGE
    translations_for_key = TRANSLATIONS.get(key, {})

    text = translations_for_key.get(target_lang) or translations_for_key.get("en", key)

    if kwargs:
        try:
            return text.format(**kwargs)
        except Exception:
            return text
    return text


def build_localized_summary(
    total_segments: int,
    total_tasks: int,
    pending_tasks: int,
    high_urgency: int,
    ambiguities_count: int,
    lang: str = None,
) -> str:
    """Builds a grammatically fluent executive shift summary in the chosen language."""
    target_lang = lang or _CURRENT_LANGUAGE

    if target_lang == "gu":
        summary = (
            f"હેન્ડઓવર નોંધો પ્રોસેસ થઈ ({total_segments} લોગ સેગમેન્ટનું વિશ્લેષણ કર્યું). "
            f"કુલ {total_tasks} વહીવટી કાર્યો મળ્યા, જેમાં {pending_tasks} બાકી કાર્યો છે."
        )
        if high_urgency > 0:
            summary += f" ચેતવણી: {high_urgency} કાર્યો તાકીદના (HIGH Urgency) છે."
        if ambiguities_count > 0:
            summary += f" ધ્યાન આપો: {ambiguities_count} બાબતોમાં અસ્પષ્ટતા કે જવાબદાર વ્યક્તિ/સમય મર્યાદા ખૂટે છે."
        else:
            summary += " તમામ બાબતો નિયમાનુસાર અને સ્પષ્ટ છે."
        return summary

    elif target_lang == "hi":
        summary = (
            f"हैंडओवर नोट्स विश्लेषित ({total_segments} लॉग सेगमेंट जांचे गए)। "
            f"{total_tasks} प्रशासनिक कार्य पहचाने गए, जिनमें {pending_tasks} लंबित कार्य शामिल हैं।"
        )
        if high_urgency > 0:
            summary += f" चेतावनी: {high_urgency} कार्यों को उच्च प्राथमिकता (HIGH Urgency) पर चिह्नित किया गया है।"
        if ambiguities_count > 0:
            summary += f" ध्यान दें: {ambiguities_count} मामलों में अस्पष्टता या जिम्मेदारी की कमी है।"
        else:
            summary += " सभी कार्य स्पष्ट और निर्धारित हैं।"
        return summary

    else:  # Default English
        summary = (
            f"Handover notes processed ({total_segments} log segment(s) analyzed). "
            f"Identified {total_tasks} administrative action item(s), including {pending_tasks} pending task(s)."
        )
        if high_urgency > 0:
            summary += f" WARNING: {high_urgency} task(s) flagged with HIGH urgency."
        if ambiguities_count > 0:
            summary += f" ATTENTION: {ambiguities_count} item(s) flagged for ambiguity or missing owner/deadline."
        else:
            summary += " No explicit procedural ambiguities detected in notes."
        return summary
