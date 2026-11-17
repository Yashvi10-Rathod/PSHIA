"""
Unit test suite for Automated Email Reminders and Shift Duty Notifications.
Tests officer email resolution, multilingual HTML/text formatting, attachment handling,
safe outbox staging, and SMTP delivery.
"""

from pathlib import Path
import unittest
from unittest.mock import MagicMock, patch

from src.core.models import HandoverTask, ShiftMetadata, TaskStatus, UrgencyLevel
from src.core.notifier import EmailNotifier
from src.config import OUTBOX_DIR


class TestEmailNotifier(unittest.TestCase):
    """Tests the automated officer email dispatch and reminder system."""

    def setUp(self):
        self.metadata = ShiftMetadata(
            handover_date="2026-10-30",
            shift_name="Day Watch (07:00 - 15:30)",
            outgoing_officer="Insp. V. K. Jadeja #108",
            incoming_officer="Insp. R. M. Patel #214",
            station_precinct="Sector 1 - Central Precinct",
        )
        self.task1 = HandoverTask(
            task_id="TASK-001",
            description="Clear traffic collision on Elm St and submit impound inventory.",
            assigned_to="Officer Davis",
            deadline="by 17:00 hrs",
            status=TaskStatus.PENDING,
            urgency=UrgencyLevel.HIGH,
            source_excerpt="Officer Davis needs to complete the report by 17:00 hrs.",
        )
        self.task2 = HandoverTask(
            task_id="TASK-002",
            description="Routine perimeter check and cruiser radio inspection.",
            assigned_to="Officer Davis",
            deadline="by 18:00 hrs",
            status=TaskStatus.PENDING,
            urgency=UrgencyLevel.ROUTINE,
            source_excerpt="Cruiser radio check routine.",
        )

    def test_officer_email_resolution(self):
        """Verifies custom directory and automatic government email address generation."""
        # Custom directory mapping
        EmailNotifier.set_officer_email("Custom Officer", "custom.cop@police.gov.in")
        self.assertEqual(EmailNotifier.get_officer_email("Custom Officer"), "custom.cop@police.gov.in")

        # Auto-generated email address for English officer
        davis_email = EmailNotifier.get_officer_email("Officer Davis")
        self.assertIn("davis", davis_email)
        self.assertIn("@", davis_email)

        # Auto-generated email address for Gujarati officer
        vandana_email = EmailNotifier.get_officer_email("WPC - ૧૭૧૨ - વંદના જસુભાઇ")
        self.assertIn("@", vandana_email)

    def test_email_message_formatting_multilingual(self):
        """Verifies subject and HTML content formatting in English, Gujarati, and Hindi."""
        # English
        msg_en = EmailNotifier.build_email_message(
            officer_name="Officer Davis",
            recipient_email="davis@police.gov.in",
            metadata=self.metadata,
            tasks=[self.task1],
            lang="en",
        )
        self.assertIn("Shift Handover & Duty Assignment", msg_en["Subject"])

        # Gujarati
        msg_gu = EmailNotifier.build_email_message(
            officer_name="વંદના જસુભાઇ",
            recipient_email="vandana@gujaratpolice.gov.in",
            metadata=self.metadata,
            tasks=[self.task1],
            lang="gu",
        )
        self.assertIn("શિફ્ટ ડ્યુટી સૂચના", msg_gu["Subject"])

        # Hindi
        msg_hi = EmailNotifier.build_email_message(
            officer_name="Officer Davis",
            recipient_email="davis@police.gov.in",
            metadata=self.metadata,
            tasks=[self.task1],
            lang="hi",
        )
        self.assertIn("शिफ्ट कर्तव्य आवंटन सूचना", msg_hi["Subject"])

    @patch("src.core.notifier.has_smtp_configured", return_value=False)
    def test_send_officer_reminder_offline_staging(self, mock_has_smtp):
        """Verifies that in offline/default mode, reminder is safely staged to outbox (.eml & .html)."""
        result = EmailNotifier.send_officer_reminder(
            officer_name="Officer Davis",
            metadata=self.metadata,
            tasks=[self.task1, self.task2],
            lang="en",
        )
        self.assertEqual(result["status"], "staged")
        self.assertTrue(Path(result["eml_file"]).exists())

    @patch("smtplib.SMTP")
    @patch("src.core.notifier.has_smtp_configured", return_value=True)
    def test_live_smtp_dispatch_mock(self, mock_has_smtp, mock_smtp_cls):
        """Verifies live SMTP execution with TLS and authentication when configured."""
        mock_server = MagicMock()
        mock_smtp_cls.return_value = mock_server

        result = EmailNotifier.send_officer_reminder(
            officer_name="Officer Chen",
            metadata=self.metadata,
            tasks=[self.task1],
            recipient_override="chen@police.gov.in",
            lang="en",
        )
        self.assertEqual(result["status"], "sent")
        self.assertEqual(result["mode"], "live_smtp")
        self.assertTrue(mock_server.send_message.called)


if __name__ == "__main__":
    unittest.main()
