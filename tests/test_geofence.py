"""
Unit tests for Geofenced Arrival Check-in Engine and Commander Portal.
Tests GPS Haversine calculation, post matching, perimeter verification,
anti-spoofing accuracy thresholds, and Task Status lifecycle integration.
"""

import json
from pathlib import Path
import tempfile
import unittest

from src.core.geofence import GeofenceManager, haversine_distance_meters
from src.core.models import HandoverTask, ShiftHandoverReport, ShiftMetadata, TaskStatus, UrgencyLevel
from src.storage.task_registry import TaskStatusRegistry
from src.web.geofence_server import GeofenceHTTPRequestHandler


class TestGeofenceEngine(unittest.TestCase):
    """Test suite for Geofence calculations, boundary matching, and attendance."""

    def test_haversine_distance_zero(self):
        """Zero distance between identical coordinates."""
        dist = haversine_distance_meters(23.0338, 72.5850, 23.0338, 72.5850)
        self.assertAlmostEqual(dist, 0.0, places=1)

    def test_haversine_distance_known_offset(self):
        """Verifies distance calculation on a known ~111 meter latitude delta (0.001 deg)."""
        dist = haversine_distance_meters(23.0000, 72.0000, 23.0010, 72.0000)
        # 0.001 degree of latitude is approximately 111.19 meters
        self.assertGreater(dist, 100.0)
        self.assertLess(dist, 125.0)

    def test_find_geofence_exact_and_alias(self):
        """Tests fuzzy and alias matching of police posts."""
        # CP Office alias
        g1 = GeofenceManager.find_geofence("સી-શાખા, પોલીસ કમિશનર કચેરી (CP Office)")
        self.assertEqual(g1["id"], "c_branch")

        # Metro station alias
        g2 = GeofenceManager.find_geofence("મેટ્રો સ્ટેશન બંદોબસ્ત")
        self.assertEqual(g2["id"], "metro_station")

        # English alias
        g3 = GeofenceManager.find_geofence("Cyber Crime Branch")
        self.assertEqual(g3["id"], "cyber_crime")

        # Unknown location falls back to default HQ
        g_fallback = GeofenceManager.find_geofence("Unknown Sector 99 Gate")
        self.assertEqual(g_fallback["id"], "default_hq")

    def setUp(self):
        """Preserve production checkin log state before test run."""
        self._orig_checkins = None
        from src.core import geofence
        if geofence.CHECKIN_AUDIT_LOG.exists():
            try:
                with open(geofence.CHECKIN_AUDIT_LOG, "r", encoding="utf-8") as f:
                    self._orig_checkins = f.read()
            except Exception:
                pass

    def tearDown(self):
        """Restore production checkin log state after test run."""
        from src.core import geofence
        if self._orig_checkins is not None:
            try:
                with open(geofence.CHECKIN_AUDIT_LOG, "w", encoding="utf-8") as f:
                    f.write(self._orig_checkins)
            except Exception:
                pass

    def test_verify_arrival_within_perimeter(self):
        """Officer GPS within allowable radius (< 60m) must be verified and marked IN_PROGRESS."""
        # C-Branch is at lat 23.0338, lon 72.5850 (radius: 60m)
        # Officer at 23.03385, 72.58505 (~7.6m away)
        result = GeofenceManager.verify_arrival(
            officer_name="PC - ૧૮૪૨ - મહેશભાઈ રબારી (બકલ નં. ૧૮૪૨)",
            duty_location="સી-શાખા, પોલીસ કમિશનર કચેરી (CP Office)",
            phone_lat=23.03385,
            phone_lon=72.58505,
            accuracy_meters=8.0,
            lang="gu",
        )
        self.assertTrue(result["verified"])
        self.assertEqual(result["status"], "VERIFIED_ON_DUTY")
        self.assertLess(result["distance_meters"], 60.0)
        self.assertIn("હાજરી સફળતાપૂર્વક કન્ફર્મ થઈ", result["message"])

        # Check that persistent status registry was updated
        status = TaskStatusRegistry.get_officer_status("PC - ૧૮૪૨ - મહેશભાઈ રબારી (બકલ નં. ૧૮૪૨)")
        self.assertTrue(status["attended"])

    def test_verify_arrival_out_of_bounds(self):
        """Officer GPS outside allowable radius (> 1km) must be rejected."""
        result = GeofenceManager.verify_arrival(
            officer_name="PC - ૨૧૦૫ - સુરેશભાઈ પટેલ (બકલ નં. ૨૧૦૫)",
            duty_location="સી-શાખા, પોલીસ કમિશનર કચેરી (CP Office)",
            phone_lat=23.0500,
            phone_lon=72.6000,
            accuracy_meters=10.0,
            lang="en",
        )
        self.assertFalse(result["verified"])
        self.assertEqual(result["status"], "LOCATION_MISMATCH")
        self.assertGreater(result["distance_meters"], 500.0)
        self.assertIn("Location Mismatch", result["message"])

    def test_verify_arrival_poor_gps_accuracy(self):
        """GPS accuracy > 8000m (possible spoofing or completely broken positioning) must be flagged."""
        result = GeofenceManager.verify_arrival(
            officer_name="PC - ૯૯૯૯ - પ્રવિણસિંહ વાઘેલા",
            duty_location="મેટ્રો સ્ટેશન",
            phone_lat=23.0225,
            phone_lon=72.5714,
            accuracy_meters=10000.0,  # absurd accuracy > 8km
            lang="hi",
        )
        self.assertFalse(result["verified"])
        self.assertEqual(result["status"], "GPS_ACCURACY_POOR")
        self.assertIn("GPS / नेटवर्क सिग्नल बहुत कमजोर है", result["message"])

    def test_task_registry_lifecycle_and_apply_to_report(self):
        """Tests that TaskStatusRegistry overlays confirmed statuses without being overwritten."""
        registry = TaskStatusRegistry.load()
        self.assertIsInstance(registry, dict)

        # 1. Update task manually to IN_PROGRESS
        TaskStatusRegistry.update_task_status("TASK-999", TaskStatus.IN_PROGRESS, updated_by="Commander Test")
        status_val = TaskStatusRegistry.get_task_status("TASK-999")
        self.assertEqual(status_val, TaskStatus.IN_PROGRESS)

        # 2. Build sample report with TASK-999 currently marked PENDING by AI
        sample_task = HandoverTask(
            task_id="TASK-999",
            description="પેટ્રોલિંગ ફરજ",
            urgency=UrgencyLevel.ROUTINE,
            assigned_to="Officer Test",
            deadline="18:00",
            status=TaskStatus.PENDING,
        )
        report = ShiftHandoverReport(
            report_id="SHR-TEST-001",
            metadata=ShiftMetadata(handover_date="2026-11-16", shift_name="Day Shift"),
            summary="Test",
            tasks=[sample_task],
            ambiguities=[],
        )

        # 3. Apply registry overlay -> should update TASK-999 to IN_PROGRESS
        TaskStatusRegistry.apply_to_report(report)
        self.assertEqual(report.tasks[0].status, TaskStatus.IN_PROGRESS)

    def test_commander_board_and_checkin_html_generation(self):
        """Tests that web server helper methods render valid HTML without exceptions."""
        handler = object.__new__(GeofenceHTTPRequestHandler)
        
        # Test mobile check-in HTML rendering
        checkin_html = handler._render_mobile_checkin_page(
            officer_name="WPC વંદના જસુભાઇ",
            duty_post="સી-શાખા, પોલીસ કમિશનર કચેરી (CP Office)"
        )
        self.assertIn("WPC વંદના જસુભાઇ", checkin_html)
        self.assertIn("startGeofenceCheckin", checkin_html)
        self.assertIn("navigator.geolocation", checkin_html)

        # Test commander board HTML rendering
        commander_html = handler._render_commander_board()
        self.assertIn("શિફ્ટ કમાન્ડર લાઈવ જીઓફેન્સ એટેન્ડન્સ બોર્ડ", commander_html)
        self.assertIn("Auto-refreshing", commander_html)


if __name__ == "__main__":
    unittest.main()
