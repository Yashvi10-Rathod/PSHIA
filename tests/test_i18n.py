"""
Unit tests for Multi-Language Support (English, Hindi, Gujarati).
Verifies i18n dictionary, translation resolution, summary generator, and localized rendering.
"""

import io
import sys
import unittest
from contextlib import redirect_stdout
from src.core.i18n import (
    set_language,
    get_language,
    get_language_display,
    t,
    build_localized_summary,
    SUPPORTED_LANGUAGES,
)
from src.core.models import (
    ShiftHandoverReport,
    ShiftMetadata,
    HandoverTask,
    AmbiguityFlag,
    TaskStatus,
    UrgencyLevel,
)
from src.reporting.console_renderer import ConsoleRenderer
from src.extractors.rule_based import RuleBasedExtractor


class TestMultiLanguage(unittest.TestCase):
    """Tests multi-language functionality across the application."""

    def setUp(self):
        # Reset to default English before each test
        set_language("en")

    def test_language_switching(self):
        """Verifies language switcher correctly sets and returns supported languages."""
        self.assertEqual(set_language("gu"), "gu")
        self.assertEqual(get_language(), "gu")
        self.assertIn("ગુજરાતી", get_language_display("gu"))

        self.assertEqual(set_language("hi"), "hi")
        self.assertEqual(get_language(), "hi")
        self.assertIn("हिन्दी", get_language_display("hi"))

        self.assertEqual(set_language("en"), "en")
        self.assertEqual(get_language(), "en")
        self.assertEqual(get_language_display("en"), "English")

    def test_translation_keys_exist(self):
        """Verifies core keys have translations in English, Hindi, and Gujarati."""
        keys_to_test = [
            "master_title",
            "officer_title",
            "executive_summary_title",
            "all_tasks_title",
            "officer_tasks_title",
            "supervisor_alerts_title",
            "officer_acknowledgment_title",
            "urgency_high",
            "urgency_routine",
            "status_pending",
            "status_completed",
        ]
        for key in keys_to_test:
            for lang in ["en", "hi", "gu"]:
                val = t(key, lang=lang)
                self.assertTrue(len(val) > 0, f"Key '{key}' missing translation for {lang}")

    def test_localized_summary_generation(self):
        """Verifies executive shift summary builds correctly in English, Hindi, and Gujarati."""
        # English
        sum_en = build_localized_summary(10, 4, 3, 1, 2, lang="en")
        self.assertIn("Handover notes processed", sum_en)
        self.assertIn("Identified 4 administrative", sum_en)
        self.assertIn("HIGH urgency", sum_en)

        # Gujarati
        sum_gu = build_localized_summary(10, 4, 3, 1, 2, lang="gu")
        self.assertIn("હેન્ડઓવર નોંધો પ્રોસેસ થઈ", sum_gu)
        self.assertIn("કુલ 4 વહીવટી કાર્યો મળ્યા", sum_gu)
        self.assertIn("HIGH Urgency", sum_gu)

        # Hindi
        sum_hi = build_localized_summary(10, 4, 3, 1, 2, lang="hi")
        self.assertIn("हैंडओवर नोट्स विश्लेषित", sum_hi)
        self.assertIn("4 प्रशासनिक कार्य पहचाने गए", sum_hi)
        self.assertIn("उच्च प्राथमिकता", sum_hi)

    def test_rule_based_extractor_language(self):
        """Verifies RuleBasedExtractor produces localized summary based on language argument."""
        extractor = RuleBasedExtractor()
        sample_note = "Officer Davis needs to submit the report by 17:00 hrs."
        
        # In Gujarati
        report_gu = extractor.analyze(sample_note, language="gu")
        self.assertIn("હેન્ડઓવર નોંધો પ્રોસેસ થઈ", report_gu.summary)

        # In Hindi
        report_hi = extractor.analyze(sample_note, language="hi")
        self.assertIn("हैंडओवर नोट्स विश्लेषित", report_hi.summary)

        # In English
        report_en = extractor.analyze(sample_note, language="en")
        self.assertIn("Handover notes processed", report_en.summary)

    def test_console_renderer_localized_execution(self):
        """Verifies ConsoleRenderer renders without exception for all three languages."""
        meta = ShiftMetadata(
            handover_date="2026-10-29",
            shift_name="Day Watch",
            outgoing_officer="Sgt. Miller",
            station_precinct="Sector 4",
        )
        task = HandoverTask(
            task_id="TASK-001",
            description="Complete vehicle inspection",
            assigned_to="Officer Davis",
            deadline="17:00",
            status=TaskStatus.PENDING,
            urgency=UrgencyLevel.HIGH,
            source_excerpt="Complete vehicle inspection",
        )
        report = ShiftHandoverReport(
            report_id="SHR-TEST-001",
            metadata=meta,
            summary="Test summary",
            tasks=[task],
            ambiguities=[],
        )

        for lang in ["en", "hi", "gu"]:
            buf = io.StringIO()
            with redirect_stdout(buf):
                # Test supervisor master view
                ConsoleRenderer.render_lead_supervisor_view(report, lang=lang)
                # Test individual officer view
                ConsoleRenderer.render_officer_task_view(report, "Officer Davis", lang=lang)

            output = buf.getvalue()
            self.assertTrue(len(output) > 100)
            if lang == "gu":
                self.assertIn("પોલીસ", output)
            elif lang == "hi":
                self.assertIn("पुलिस", output)
            elif lang == "en":
                self.assertIn("POLICE", output)


if __name__ == "__main__":
    unittest.main()
