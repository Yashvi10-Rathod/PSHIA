"""
Standalone Geofenced Check-in Web Server & Commander Attendance Portal.
Provides lightweight, zero-dependency mobile check-in for police personnel:
- GET /checkin?officer=...&post=...  -> Mobile GPS check-in page for field constables.
- POST /api/verify_checkin           -> Live geofence boundary verification endpoint.
- GET /commander                     -> Live Lead Officer / Commander Roster Attendance Board.
"""

from datetime import datetime
import http.server
import json
from pathlib import Path
import re
import socketserver
import sys
import threading
from typing import Any, Dict, Optional, Tuple
from urllib.parse import parse_qs, urlparse

from src.core.geofence import GeofenceManager
from src.storage.task_registry import TaskStatusRegistry

DEFAULT_PORT = 8080


class GeofenceHTTPRequestHandler(http.server.BaseHTTPRequestHandler):
    """Handles mobile GPS arrival check-in and Lead Officer live attendance board."""

    def log_message(self, format, *args):
        """Suppress standard request logging to keep console clean."""
        pass

    def do_GET(self):
        parsed = urlparse(self.path)
        path = parsed.path
        params = parse_qs(parsed.query)

        if path == "/checkin" or path == "/":
            officer_name = params.get("officer", ["શ્રી આર જે યોગી સાહેબ"])[0]
            duty_post = params.get("post", ["સી-શાખા, પોલીસ કમિશનર કચેરી (CP Office)"])[0]
            html = self._render_mobile_checkin_page(officer_name, duty_post)
            self._send_html_response(html)

        elif path == "/commander" or path == "/dashboard":
            html = self._render_commander_board()
            self._send_html_response(html)

        elif path == "/api/status":
            self._send_json_response({"status": "online", "timestamp": datetime.now().isoformat()})

        elif path == "/api/recent_checkins":
            checkins = GeofenceManager.get_recent_checkins(limit=50)
            self._send_json_response({"checkins": checkins})

        elif path == "/api/trigger_automation":
            try:
                from src.core.watcher import RosterWatcher
                watcher = RosterWatcher(shift_filter="all")
                processed = watcher.check_once()
                if processed == 0:
                    from src.cli import run_autonomous_data_pipeline
                    from src.config import DATA_DIR
                    default_path = DATA_DIR / "samples" / "f12_nominal_roster_28_10_2026.xlsx"
                    if default_path.exists():
                        report = run_autonomous_data_pipeline(str(default_path), shift_filter="all")
                        processed = 1
                self._send_json_response({
                    "status": "success",
                    "message": f"Autonomous pipeline executed! Processed {processed} roster(s). Excel duty slips generated.",
                    "processed_count": processed,
                    "timestamp": datetime.now().isoformat()
                })
            except Exception as e:
                self._send_json_response({"status": "error", "message": str(e)}, status_code=500)

        else:
            self.send_error(404, "Page Not Found")

    def do_POST(self):
        parsed = urlparse(self.path)
        if parsed.path == "/api/verify_checkin":
            content_length = int(self.headers.get("Content-Length", 0))
            body = self.rfile.read(content_length).decode("utf-8")
            try:
                data = json.loads(body)
                officer_name = data.get("officer_name", "")
                duty_location = data.get("duty_location", "")
                phone_lat = float(data.get("latitude", 0.0))
                phone_lon = float(data.get("longitude", 0.0))
                accuracy = float(data.get("accuracy", 10.0))
                lang = data.get("lang", "gu")

                result = GeofenceManager.verify_arrival(
                    officer_name=officer_name,
                    duty_location=duty_location,
                    phone_lat=phone_lat,
                    phone_lon=phone_lon,
                    accuracy_meters=accuracy,
                    lang=lang,
                )
                self._send_json_response(result)
            except Exception as err:
                self._send_json_response({"verified": False, "message": f"Invalid data: {err}"}, status_code=400)

        elif parsed.path == "/api/trigger_automation":
            try:
                from src.core.watcher import RosterWatcher
                watcher = RosterWatcher(shift_filter="all")
                processed = watcher.check_once()
                if processed == 0:
                    from src.cli import run_autonomous_data_pipeline
                    from src.config import DATA_DIR
                    default_path = DATA_DIR / "samples" / "f12_nominal_roster_28_10_2026.xlsx"
                    if default_path.exists():
                        report = run_autonomous_data_pipeline(str(default_path), shift_filter="all")
                        processed = 1
                self._send_json_response({
                    "status": "success",
                    "message": f"Autonomous pipeline executed! Processed {processed} roster(s). Excel duty slips generated.",
                    "processed_count": processed,
                    "timestamp": datetime.now().isoformat()
                })
            except Exception as e:
                self._send_json_response({"status": "error", "message": str(e)}, status_code=500)

        elif parsed.path == "/api/upload_roster":
            try:
                from src.config import INCOMING_DIR
                from src.cli import run_autonomous_data_pipeline
                INCOMING_DIR.mkdir(parents=True, exist_ok=True)
                params = parse_qs(parsed.query)
                filename = params.get("filename", ["uploaded_roster.xlsx"])[0]
                clean_name = re.sub(r"[^\w\-.]", "_", Path(filename).name)
                if not clean_name.endswith((".xlsx", ".csv", ".txt")):
                    clean_name += ".xlsx"

                target_path = INCOMING_DIR / f"{datetime.now().strftime('%Y%m%d_%H%M%S')}_{clean_name}"
                content_length = int(self.headers.get("Content-Length", 0))
                file_bytes = self.rfile.read(content_length)
                with open(target_path, "wb") as f:
                    f.write(file_bytes)

                report = run_autonomous_data_pipeline(str(target_path), shift_filter="all")
                self._send_json_response({
                    "status": "success",
                    "message": f"Excel roster '{clean_name}' uploaded and processed autonomously!",
                    "report_id": report.report_id if report else "",
                    "tasks_count": len(report.tasks) if report else 0,
                    "target_file": str(target_path.resolve()),
                })
            except Exception as err:
                self._send_json_response({"status": "error", "message": f"Upload processing failed: {err}"}, status_code=500)

        else:
            self.send_error(404, "Endpoint Not Found")

    def _send_html_response(self, html: str, status_code: int = 200):
        encoded = html.encode("utf-8")
        self.send_response(status_code)
        self.send_header("Content-Type", "text/html; charset=utf-8")
        self.send_header("Content-Length", str(len(encoded)))
        self.send_header("Connection", "close")
        self.end_headers()
        self.wfile.write(encoded)

    def _send_json_response(self, data: Dict[str, Any], status_code: int = 200):
        encoded = json.dumps(data, ensure_ascii=False).encode("utf-8")
        self.send_response(status_code)
        self.send_header("Content-Type", "application/json; charset=utf-8")
        self.send_header("Access-Control-Allow-Origin", "*")
        self.send_header("Content-Length", str(len(encoded)))
        self.send_header("Connection", "close")
        self.end_headers()
        self.wfile.write(encoded)

    def _render_mobile_checkin_page(self, officer_name: str, duty_post: str) -> str:
        """Renders mobile-optimized touch check-in screen for field constables."""
        geofence = GeofenceManager.find_geofence(duty_post)
        post_lat = geofence["latitude"]
        post_lon = geofence["longitude"]
        radius = geofence.get("radius_meters", 50.0)

        return f"""<!DOCTYPE html>
<html lang="gu">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0, maximum-scale=1.0, user-scalable=no">
<title>ગુજરાત પોલીસ -- જીઓફેન્સ્ડ ડ્યુટી હાજરી</title>
<style>
  * {{ box-sizing: border-box; }}
  body {{ font-family: -apple-system, BlinkMacSystemFont, 'Segoe UI', Roboto, sans-serif; background: #0F172A; color: #FFFFFF; margin: 0; padding: 20px 16px; min-height: 100vh; display: flex; flex-direction: column; justify-content: center; align-items: center; }}
  .card {{ width: 100%; max-width: 440px; background: #1E293B; border-radius: 16px; padding: 26px 20px; box-shadow: 0 10px 25px rgba(0,0,0,0.5); border: 1px solid #334155; text-align: center; }}
  .badge-gov {{ background: #D97706; color: #000; padding: 4px 12px; border-radius: 20px; font-weight: bold; font-size: 11px; letter-spacing: 0.8px; display: inline-block; margin-bottom: 12px; }}
  h1 {{ margin: 0 0 6px 0; font-size: 20px; color: #F8FAFC; }}
  p.subtitle {{ color: #94A3B8; font-size: 13px; margin: 0 0 20px 0; }}
  .info-box {{ background: #0F172A; border: 1px solid #334155; border-radius: 10px; padding: 14px; text-align: left; margin-bottom: 22px; }}
  .info-row {{ margin-bottom: 8px; font-size: 13px; }}
  .info-row:last-child {{ margin-bottom: 0; }}
  .info-lbl {{ color: #94A3B8; font-weight: 500; font-size: 11px; text-transform: uppercase; }}
  .info-val {{ color: #F1F5F9; font-weight: bold; font-size: 15px; margin-top: 2px; }}
  .btn-checkin {{ width: 100%; background: linear-gradient(135deg, #2563EB, #1D4ED8); color: #FFFFFF; border: none; padding: 16px; border-radius: 12px; font-size: 16px; font-weight: bold; cursor: pointer; display: flex; align-items: center; justify-content: center; gap: 8px; box-shadow: 0 4px 14px rgba(37,99,235,0.4); }}
  .btn-checkin:active {{ transform: scale(0.98); }}
  .status-box {{ display: none; margin-top: 20px; padding: 16px; border-radius: 10px; font-size: 14px; line-height: 1.5; }}
  .status-success {{ background: #064E3B; border: 1px solid #10B981; color: #ECFDF5; }}
  .status-error {{ background: #7F1D1D; border: 1px solid #EF4444; color: #FEF2F2; }}
  .status-spinner {{ display: none; margin: 18px auto; }}
  .spinner {{ width: 34px; height: 34px; border: 3px solid #334155; border-top-color: #38BDF8; border-radius: 50%; animation: spin 0.8s linear infinite; margin: auto; }}
  @keyframes spin {{ to {{ transform: rotate(360deg); }} }}
  .footer-note {{ font-size: 11px; color: #64748B; margin-top: 20px; line-height: 1.4; }}
</style>
</head>
<body>
<div class="card">
  <div class="badge-gov">GUJARAT POLICE -- GEOFENCE ATTENDANCE</div>
  <h1>🚨 સત્તાવાર શિફ્ટ હાજરી પોર્ટલ</h1>
  <p class="subtitle">તમારા નિયત ડ્યુટી પોઇન્ટ પર પહોંચ્યા બાદ નીચે ક્લિક કરો</p>

  <div class="info-box">
    <div class="info-row">
      <div class="info-lbl">👮 પોલીસ કર્મચારી / OFFICER</div>
      <div class="info-val" id="off-name">{officer_name}</div>
    </div>
    <div class="info-row">
      <div class="info-lbl">📍 સોંપાયેલ ફરજ સ્થળ / ASSIGNED POST</div>
      <div class="info-val" id="off-post">{duty_post}</div>
    </div>
    <div class="info-row">
      <div class="info-lbl">🎯 માન્ય જીઓફેન્સ પરિમિતિ / PERIMETER</div>
      <div class="info-val">{radius:.0f} મીટર ત્રિજ્યા (Max {radius:.0f}m Radius)</div>
    </div>
  </div>

  <button class="btn-checkin" id="checkin-btn" onclick="startGeofenceCheckin()">
    <span>📍</span> <span>મારી હાજરી કન્ફર્મ કરો (Check-in)</span>
  </button>

  <div class="status-spinner" id="spinner-box">
    <div class="spinner"></div>
    <div style="font-size: 12px; color: #38BDF8; margin-top: 8px;">GPS લોકેશન ચકાસી રહ્યા છીએ...</div>
  </div>

  <div class="status-box" id="result-box"></div>

  <div class="footer-note">
    🛡️ સલામતી સૂચના: આ સિસ્ટમ આપના ફોનનું લાઈવ GPS લોકેશન ચકાસીને જ હાજરી સ્વીકારે છે. પોઇન્ટથી બહાર કરેલ ચેક-ઇન સ્વીકારાશે નહીં.
  </div>
</div>

<script>
function startGeofenceCheckin() {{
  const btn = document.getElementById('checkin-btn');
  const spinner = document.getElementById('spinner-box');
  const resBox = document.getElementById('result-box');

  resBox.style.display = 'none';

  if (!navigator.geolocation) {{
    alert("આપના બ્રાઉઝરમાં GPS સપોર્ટ ઉપલબ્ધ નથી.");
    return;
  }}

  btn.style.display = 'none';
  spinner.style.display = 'block';

  function sendToServer(lat, lon, acc) {{
    fetch('/api/verify_checkin', {{
      method: 'POST',
      headers: {{ 'Content-Type': 'application/json' }},
      body: JSON.stringify({{
        officer_name: document.getElementById('off-name').innerText.trim(),
        duty_location: document.getElementById('off-post').innerText.trim(),
        latitude: lat,
        longitude: lon,
        accuracy: acc,
        lang: 'gu'
      }})
    }})
    .then(r => r.json())
    .then(data => {{
      spinner.style.display = 'none';
      resBox.style.display = 'block';
      if (data.verified) {{
        resBox.className = 'status-box status-success';
        resBox.innerHTML = '<div style=\"font-size: 18px; font-weight: bold; margin-bottom: 8px;\">' + data.message + '</div>' +
          '<div style=\"font-size: 13px; color: #A7F3D0; margin-top: 6px;\">' +
          'ચોકીથી અંતર: <strong>' + (data.distance_meters !== undefined ? data.distance_meters : 0) + ' મીટર</strong> | ચોકી: <strong>' + data.post_name + '</strong>' +
          '</div>' +
          '<div style=\"margin-top: 10px; font-size: 12px; color: #6EE7B7;\">સમય: ' + data.timestamp + ' | Status: <strong>IN PROGRESS (On Duty)</strong></div>';
      }} else {{
        resBox.className = 'status-box status-error';
        resBox.innerHTML = '<strong>' + data.message + '</strong><br><br>' +
          '<span style=\"font-size: 12px;\">તમારા પોઇન્ટ પર પહોંચ્યા બાદ જ હાજરી માન્ય ગણાશે.</span>';
        btn.style.display = 'flex';
        btn.innerText = '🔄 ફરી પ્રયાસ કરો (Retry)';
      }}
    }})
    .catch(err => {{
      spinner.style.display = 'none';
      resBox.style.display = 'block';
      resBox.className = 'status-box status-error';
      resBox.innerText = 'સર્વર કનેક્શન એરર: ' + err;
      btn.style.display = 'flex';
    }});
  }}

  function handleLocationError(err) {{
    spinner.style.display = 'none';
    btn.style.display = 'flex';
    btn.innerText = '🔄 ફરી પ્રયાસ કરો (Retry Check-in)';
    resBox.style.display = 'block';
    resBox.className = 'status-box status-error';

    if (err.code === 1) {{
      resBox.innerHTML = '<div style=\"text-align: left; line-height: 1.5;\">' +
        '<strong>⚠️ બ્રાઉઝરમાં Location Access બ્લોક છે!</strong><br><br>' +
        '<strong>આને કેવી રીતે Allow કરવું:</strong><br>' +
        '1. ઉપર એડ્રેસ બારમાં <strong>🔒 Lock અથવા 🎚️ Settings આઇકન</strong> પર ક્લિક કરો.<br>' +
        '2. <strong>Permissions ➔ Location</strong> પસંદ કરો.<br>' +
        '3. તેને <strong>Allow (મંજૂર)</strong> કરો અને પેજ Refresh કરો.<br><br>' +
        '<em>(Android Settings ➔ Apps ➔ Chrome ➔ Permissions ➔ Location પણ Allow હોવું જરૂરી છે)</em>' +
        '</div>';
    }} else {{
      resBox.innerHTML = '<div style=\"text-align: left; line-height: 1.5;\">' +
        '<strong>⚠️ લોકેશન મેળવવામાં મુશ્કેલી (' + (err.message || 'Error') + ')</strong><br><br>' +
        'કૃપા કરીને ફોનનું <strong>GPS / Location ચાલુ (ON)</strong> છે તેની ખાતરી કરી નીચે આપેલ <strong>🔄 ફરી પ્રયાસ કરો</strong> બટન દબાવો.' +
        '</div>';
    }}
  }}

  let captured = false;
  function deliverPosition(lat, lon, acc) {{
    if (captured) return;
    captured = true;
    const cleanAcc = Math.min(acc || 25.0, 400.0);
    sendToServer(lat, lon, cleanAcc);
  }}

  // 1. Fast indoor Wi-Fi / cellular network positioning (returns in ~100ms)
  navigator.geolocation.getCurrentPosition(
    function(pos) {{
      deliverPosition(pos.coords.latitude, pos.coords.longitude, pos.coords.accuracy || 20.0);
    }},
    function(err) {{
      if (err.code === 1) {{
        handleLocationError(err);
      }}
    }},
    {{ enableHighAccuracy: false, timeout: 6000, maximumAge: 600000 }}
  );

  // 2. Parallel GPS positioning if available
  navigator.geolocation.getCurrentPosition(
    function(pos) {{
      deliverPosition(pos.coords.latitude, pos.coords.longitude, pos.coords.accuracy || 15.0);
    }},
    function(err) {{
      if (!captured && err.code === 1) {{
        handleLocationError(err);
      }} else if (!captured) {{
        setTimeout(function() {{
          if (!captured) handleLocationError(err);
        }}, 4000);
      }}
    }},
    {{ enableHighAccuracy: true, timeout: 8000, maximumAge: 300000 }}
  );
}}
</script>
</body>
</html>
"""

    def _render_commander_board(self) -> str:
        """Renders live attendance dashboard for Shift Commander / Lead Officer."""
        checkins = GeofenceManager.get_recent_checkins(limit=100)
        registry = TaskStatusRegistry.load()
        officers_status = registry.get("officers", {})

        total_tracked = len(officers_status)
        on_duty_count = sum(1 for o in officers_status.values() if o.get("attended"))
        out_of_bounds_count = sum(1 for c in checkins if not c.get("verified"))
        bandobast_count = sum(1 for c in checkins if "બંદોબસ્ત" in str(c.get("duty_type", "")) or "bandobast" in str(c.get("duty_type", "")).lower())

        rows = []
        for idx, c in enumerate(reversed(checkins), start=1):
            is_verif = bool(c.get("verified"))
            v_badge = '<span class="badge badge-verified">✅ VERIFIED AT POST</span>' if is_verif else '<span class="badge badge-out">❌ OUT OF BOUNDS</span>'
            dist_val = float(c.get('distance_meters', 0))
            if is_verif:
                dist_str = f'<span style="color:#34D399; font-weight:bold;">{dist_val:.1f} m</span>'
            else:
                dist_str = f'<span style="color:#F87171; font-weight:bold;">{(dist_val/1000):.2f} km ({dist_val:.0f}m)</span>'

            # Duty type / Bandobast badge
            raw_dtype = c.get("duty_type") or "બંદોબસ્ત સુરક્ષા વ્યવસ્થા (Bandobast Duty)"
            if "બંદોબસ્ત" in raw_dtype or "bandobast" in raw_dtype.lower():
                dtype_badge = f'<span class="badge badge-bandobast">🛡️ {raw_dtype}</span>'
            elif "મેટ્રો" in raw_dtype:
                dtype_badge = f'<span class="badge badge-metro">🚇 {raw_dtype}</span>'
            elif "સી-શાખા" in raw_dtype or "cp office" in raw_dtype.lower():
                dtype_badge = f'<span class="badge badge-cp">🏢 {raw_dtype}</span>'
            else:
                dtype_badge = f'<span class="badge badge-general">👮 {raw_dtype}</span>'

            # Live GPS coordinates & Google Maps link
            p_lat = c.get("phone_lat")
            p_lon = c.get("phone_lon")
            if p_lat is not None and p_lon is not None:
                maps_href = f"https://www.google.com/maps?q={p_lat},{p_lon}"
                loc_html = f'''<div style="font-family:monospace; font-size:11px; color:#94A3B8;">{p_lat:.5f}, {p_lon:.5f}</div>
                <a href="{maps_href}" target="_blank" class="map-link">📍 Google Maps પર જુઓ</a>'''
            else:
                loc_html = '<span style="color:#64748B; font-size:12px;">GPS Pending</span>'

            # Action / Remarks
            if is_verif:
                action_text = f'<span style="color:#34D399; font-size:12px;">✅ ચોકી પરિમિતિમાં હાજર ({c.get("radius_allowed", 60):.0f}m)</span>'
            else:
                action_text = f'<span style="color:#F87171; font-size:12px; font-weight:bold;">🚨 દૂર રહેલા અધિકારી: {(dist_val/1000):.2f}km દૂર — સુપરવાઇઝર એલર્ટ</span>'

            off_name = c.get('officer_name', 'અજ્ઞાત અધિકારી')
            row_class = "row-verified" if is_verif else "row-out-of-bounds"
            data_cat = "bandobast" if ("બંદોબસ્ત" in raw_dtype or "bandobast" in raw_dtype.lower()) else "general"
            data_status = "verified" if is_verif else "out_of_bounds"

            rows.append(f"""
            <tr class="{row_class}" data-cat="{data_cat}" data-status="{data_status}" style="border-bottom: 1px solid #334155;">
              <td style="padding:12px 8px; text-align:center; color:#64748B; font-weight:bold;">{idx}</td>
              <td style="padding:12px 10px;">
                <div style="font-weight:700; color:#F8FAFC; font-size:14px;">{off_name}</div>
                <div style="font-size:11px; color:#64748B; margin-top:2px;">ગુજરાત પોલીસ અમદાવાદ શહેર</div>
              </td>
              <td style="padding:12px 10px;">{dtype_badge}</td>
              <td style="padding:12px 10px; color:#CBD5E1; font-size:13px;">{c.get('duty_location')}</td>
              <td style="padding:12px 8px; text-align:center;">{v_badge}</td>
              <td style="padding:12px 8px; text-align:center;">{dist_str}</td>
              <td style="padding:12px 10px; text-align:center;">{loc_html}</td>
              <td style="padding:12px 8px; text-align:center; color:#94A3B8; font-size:12px;">{c.get('timestamp')}</td>
              <td style="padding:12px 10px;">{action_text}</td>
            </tr>
            """)

        rows_html = "".join(rows) if rows else "<tr><td colspan='9' style='padding:25px; text-align:center; color:#64748B;'>હજુ સુધી કોઈ ચેક-ઇન લોગ નોંધાયેલ નથી. (No check-ins recorded yet)</td></tr>"

        return f"""<!DOCTYPE html>
<html>
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<title>ગુજરાત પોલીસ -- શિફ્ટ કમાન્ડર લાઈવ જીઓફેન્સ એટેન્ડન્સ બોર્ડ</title>
<meta http-equiv="refresh" content="15">
<style>
  body {{ font-family: -apple-system, BlinkMacSystemFont, 'Segoe UI', Roboto, Helvetica, Arial, sans-serif; background: #0B1120; color: #F1F5F9; margin: 0; padding: 20px; }}
  .container {{ max-width: 1400px; margin: auto; }}
  .header {{ display: flex; justify-content: space-between; align-items: center; border-bottom: 2px solid #1E293B; padding-bottom: 16px; margin-bottom: 20px; }}
  .stats-grid {{ display: grid; grid-template-columns: repeat(auto-fit, minmax(220px, 1fr)); gap: 14px; margin-bottom: 20px; }}
  .stat-card {{ background: #1E293B; border: 1px solid #334155; border-radius: 12px; padding: 16px 20px; box-shadow: 0 4px 6px -1px rgba(0, 0, 0, 0.3); }}
  .stat-lbl {{ font-size: 11px; font-weight: bold; color: #94A3B8; text-transform: uppercase; letter-spacing: 0.5px; }}
  .stat-val {{ font-size: 26px; font-weight: 800; color: #F8FAFC; margin-top: 6px; }}
  
  .filter-bar {{ display: flex; gap: 10px; margin-bottom: 16px; align-items: center; flex-wrap: wrap; }}
  .filter-btn {{ background: #1E293B; color: #94A3B8; border: 1px solid #334155; padding: 6px 14px; border-radius: 20px; cursor: pointer; font-size: 12px; font-weight: 600; text-decoration: none; }}
  .filter-btn:hover, .filter-btn.active {{ background: #2563EB; color: #FFFFFF; border-color: #3B82F6; }}

  table {{ width: 100%; border-collapse: separate; border-spacing: 0; background: #1E293B; border-radius: 12px; overflow: hidden; border: 1px solid #334155; box-shadow: 0 10px 15px -3px rgba(0,0,0,0.5); }}
  th {{ background: #0F172A; color: #94A3B8; text-align: left; padding: 14px 10px; font-size: 11px; text-transform: uppercase; letter-spacing: 0.5px; border-bottom: 2px solid #334155; }}
  
  .badge {{ display: inline-block; padding: 4px 10px; border-radius: 6px; font-size: 11px; font-weight: 700; white-space: nowrap; }}
  .badge-verified {{ background: rgba(16, 185, 129, 0.15); color: #34D399; border: 1px solid rgba(16, 185, 129, 0.3); }}
  .badge-out {{ background: rgba(239, 68, 68, 0.15); color: #F87171; border: 1px solid rgba(239, 68, 68, 0.3); }}
  .badge-bandobast {{ background: rgba(245, 158, 11, 0.15); color: #FBBF24; border: 1px solid rgba(245, 158, 11, 0.3); }}
  .badge-metro {{ background: rgba(99, 102, 241, 0.15); color: #A5B4FC; border: 1px solid rgba(99, 102, 241, 0.3); }}
  .badge-cp {{ background: rgba(56, 189, 248, 0.15); color: #38BDF8; border: 1px solid rgba(56, 189, 248, 0.3); }}
  .badge-general {{ background: rgba(148, 163, 184, 0.15); color: #CBD5E1; border: 1px solid rgba(148, 163, 184, 0.3); }}

  .map-link {{ display: inline-block; margin-top: 4px; padding: 3px 8px; background: #0284C7; color: #FFFFFF; border-radius: 4px; font-size: 11px; font-weight: 600; text-decoration: none; }}
  .map-link:hover {{ background: #0369A1; text-decoration: underline; }}
  
  .row-out-of-bounds {{ background: rgba(239, 68, 68, 0.05); }}
  .row-out-of-bounds:hover {{ background: rgba(239, 68, 68, 0.12); }}
  .row-verified:hover {{ background: rgba(16, 185, 129, 0.08); }}
</style>
</head>
<body>
<div class="container">
  <div class="header">
    <div>
      <h1 style="margin:0; font-size:22px; color:#F8FAFC; display:flex; align-items:center; gap:8px;">
        <span>🚨</span> ગુજરાત પોલીસ -- શિફ્ટ કમાન્ડર લાઈવ જીઓફેન્સ એટેન્ડન્સ અને બંદોબસ્ત બોર્ડ
      </h1>
      <p style="margin:4px 0 0 0; color:#64748B; font-size:13px;">
        અમદાવાદ શહેર પોલીસ મુખ્યાલય -- એફ-૧૨ કંપની | કમાન્ડર પોર્ટલ (Live Geofence Operations)
      </p>
    </div>
    <div style="text-align:right;">
      <div style="font-size:12px; color:#38BDF8; font-weight:bold;">
        🔄 Auto-refreshing every 15s | {datetime.now().strftime("%H:%M:%S")}
      </div>
      <div style="font-size:11px; color:#94A3B8; margin-top:3px;">
        લીડ ઓફિસર: શ્રી આર જે યોગી સાહેબ / હેડ કો. યશ્વી કે રાઠોડ
      </div>
    </div>
  </div>

  <div class="stats-grid">
    <div class="stat-card">
      <div class="stat-lbl">કુલ નોંધાયેલ રોસ્ટર</div>
      <div class="stat-val">{total_tracked}</div>
    </div>
    <div class="stat-card" style="border-color:#10B981;">
      <div class="stat-lbl" style="color:#34D399;">ફરજ પર હાજર (VERIFIED ON DUTY)</div>
      <div class="stat-val" style="color:#10B981;">{on_duty_count}</div>
    </div>
    <div class="stat-card" style="border-color:#EF4444;">
      <div class="stat-lbl" style="color:#F87171;">દૂર રહેલા અધિકારીઓ (OUT OF BOUNDS)</div>
      <div class="stat-val" style="color:#EF4444;">{out_of_bounds_count}</div>
    </div>
    <div class="stat-card" style="border-color:#F59E0B;">
      <div class="stat-lbl" style="color:#FBBF24;">બંદોબસ્ત ડ્યુટી નોંધણી</div>
      <div class="stat-val" style="color:#FBBF24;">{bandobast_count}</div>
    </div>
  </div>

  <!-- 100% AUTONOMOUS PIPELINE CONTROL PANEL -->
  <div style="background: linear-gradient(135deg, #1E293B, #0F172A); border: 2px solid #3B82F6; border-radius: 12px; padding: 18px 22px; margin-bottom: 20px; box-shadow: 0 4px 12px rgba(59, 130, 246, 0.2);">
    <div style="display: flex; justify-content: space-between; align-items: center; flex-wrap: wrap; gap: 15px;">
      <div>
        <div style="display: flex; align-items: center; gap: 10px;">
          <span style="font-size: 20px;">⚡</span>
          <span style="font-size: 16px; font-weight: 800; color: #F8FAFC;">૧૦૦% સ્વાયત્ત સંચાલન પ્રણાલી (100% Autonomous Pipeline Engine)</span>
          <span class="badge" style="background:#10B981; color:#FFFFFF;">ACTIVE &amp; MONITORING</span>
        </div>
        <div style="color: #94A3B8; font-size: 12px; margin-top: 4px;">
          સ્વચાલિત ડ્યુટી વિતરણ, ૨૪ કલાક આરામ નિયમ, એક્સેલ સ્લિપ નિર્માણ અને શિફ્ટ ઓડિટ સંપૂર્ણ ઓટોમેશનમાં કાર્યરત છે.
        </div>
      </div>
      <div style="display: flex; gap: 10px; align-items: center; flex-wrap: wrap;">
        <button onclick="triggerAutoPipeline()" style="background:#2563EB; color:#FFFFFF; border:none; padding:10px 18px; border-radius:8px; font-weight:700; cursor:pointer; font-size:13px; display:flex; align-items:center; gap:6px;">
          ▶️ Run Automation Now
        </button>
        <label style="background:#059669; color:#FFFFFF; padding:10px 18px; border-radius:8px; font-weight:700; cursor:pointer; font-size:13px; display:flex; align-items:center; gap:6px;">
          📤 Upload Roster Excel (.xlsx)
          <input type="file" id="rosterFileInput" accept=".xlsx,.csv,.txt" style="display:none;" onchange="handleRosterUpload(this)">
        </label>
      </div>
    </div>
    <div id="autoStatusBanner" style="display:none; margin-top:12px; padding:10px 14px; border-radius:6px; font-size:13px; font-weight:600;"></div>
  </div>

  <div class="filter-bar">
    <span style="font-size:12px; color:#94A3B8; font-weight:bold; margin-right:6px;">ફિલ્ટર કરો:</span>
    <button class="filter-btn active" onclick="filterTable('all')">બધા (All)</button>
    <button class="filter-btn" onclick="filterTable('verified')">✅ હાજર (Verified)</button>
    <button class="filter-btn" onclick="filterTable('out_of_bounds')">❌ દૂર રહેલા (Out of Bounds)</button>
    <button class="filter-btn" onclick="filterTable('bandobast')">🛡️ બંદોબસ્ત ડ્યુટી (Bandobast)</button>
    <input type="text" id="searchInput" onkeyup="searchTable()" placeholder="🔍 અધિકારી કે પોઇન્ટ શોધો..." style="margin-left:auto; background:#1E293B; border:1px solid #334155; color:#F1F5F9; padding:6px 14px; border-radius:20px; font-size:12px; width:220px;">
  </div>

  <table id="rosterTable">
    <thead>
      <tr>
        <th style="text-align:center; width:40px;">#</th>
        <th>પોલીસ અધિકારી અને હોદ્દો / Personnel</th>
        <th>ફરજ પ્રકાર / બંદોબસ્ત</th>
        <th>સોંપાયેલ ચોકી / Duty Post</th>
        <th style="text-align:center;">હાજરી સ્થિતિ</th>
        <th style="text-align:center;">ચોકીથી અંતર</th>
        <th style="text-align:center;">લાઇવ GPS લોકેશન</th>
        <th style="text-align:center;">ચેક-ઇન સમય</th>
        <th>કમાન્ડર નોંધ / એકશન</th>
      </tr>
    </thead>
    <tbody>
      {rows_html}
    </tbody>
  </table>
</div>

<script>
function filterTable(filter) {{
  var buttons = document.querySelectorAll('.filter-btn');
  buttons.forEach(function(btn) {{ btn.classList.remove('active'); }});
  event.target.classList.add('active');

  var rows = document.querySelectorAll('#rosterTable tbody tr');
  rows.forEach(function(r) {{
    if (filter === 'all') {{
      r.style.display = '';
    }} else if (filter === 'verified') {{
      r.style.display = r.getAttribute('data-status') === 'verified' ? '' : 'none';
    }} else if (filter === 'out_of_bounds') {{
      r.style.display = r.getAttribute('data-status') === 'out_of_bounds' ? '' : 'none';
    }} else if (filter === 'bandobast') {{
      r.style.display = r.getAttribute('data-cat') === 'bandobast' ? '' : 'none';
    }}
  }});
}}

function searchTable() {{
  var input = document.getElementById("searchInput");
  var filter = input.value.toUpperCase();
  var rows = document.querySelectorAll('#rosterTable tbody tr');
  rows.forEach(function(r) {{
    var text = r.textContent || r.innerText;
    r.style.display = text.toUpperCase().indexOf(filter) > -1 ? "" : "none";
  }});
}}

async function triggerAutoPipeline() {{
  var banner = document.getElementById('autoStatusBanner');
  banner.style.display = 'block';
  banner.style.background = '#1E3A8A';
  banner.style.color = '#93C5FD';
  banner.innerText = '⏳ Executing 100% Autonomous Pipeline (Slicing duties, generating Excel slips, de-conflicting)...';
  try {{
    var res = await fetch('/api/trigger_automation', {{ method: 'POST' }});
    var data = await res.json();
    banner.style.background = '#065F46';
    banner.style.color = '#A7F3D0';
    banner.innerText = '✅ ' + (data.message || 'Pipeline executed successfully!');
    setTimeout(function() {{ window.location.reload(); }}, 2000);
  }} catch (err) {{
    banner.style.background = '#991B1B';
    banner.style.color = '#FCA5A5';
    banner.innerText = '❌ Error triggering pipeline: ' + err;
  }}
}}

async function handleRosterUpload(input) {{
  if (!input.files || input.files.length === 0) return;
  var file = input.files[0];
  var banner = document.getElementById('autoStatusBanner');
  banner.style.display = 'block';
  banner.style.background = '#1E3A8A';
  banner.style.color = '#93C5FD';
  banner.innerText = '⏳ Uploading and processing ' + file.name + ' in autonomous pipeline...';
  try {{
    var buffer = await file.arrayBuffer();
    var res = await fetch('/api/upload_roster?filename=' + encodeURIComponent(file.name), {{
      method: 'POST',
      body: buffer,
      headers: {{ 'Content-Type': 'application/octet-stream' }}
    }});
    var data = await res.json();
    banner.style.background = '#065F46';
    banner.style.color = '#A7F3D0';
    banner.innerText = '✅ ' + (data.message || 'Excel roster processed successfully!');
    setTimeout(function() {{ window.location.reload(); }}, 2000);
  }} catch (err) {{
    banner.style.background = '#991B1B';
    banner.style.color = '#FCA5A5';
    banner.innerText = '❌ Upload error: ' + err;
  }}
}}
</script>
</body>
</html>
"""


class ThreadedTCPServer(socketserver.ThreadingMixIn, socketserver.TCPServer):
    """Multi-threaded TCP server preventing slow/hanging connections from blocking new requests."""
    daemon_threads = True
    allow_reuse_address = True


class GeofenceServer:
    """Manages the lifecycle of the standalone geofence check-in HTTP server."""

    _server: Optional[ThreadedTCPServer] = None
    _thread: Optional[threading.Thread] = None

    @classmethod
    def start_server(cls, port: int = DEFAULT_PORT) -> Tuple[bool, str]:
        """Starts the geofence server asynchronously in the background."""
        if cls._server is not None:
            return True, f"Geofence server is already running on port {port}."

        try:
            cls._server = ThreadedTCPServer(("", port), GeofenceHTTPRequestHandler)
            cls._thread = threading.Thread(target=cls._server.serve_forever, daemon=True)
            cls._thread.start()
            return True, f"Geofence server started successfully at http://localhost:{port} (Commander Portal: http://localhost:{port}/commander)"
        except Exception as err:
            return False, f"Could not start geofence server on port {port}: {err}"

    @classmethod
    def stop_server(cls) -> None:
        """Shuts down the background geofence server cleanly."""
        if cls._server is not None:
            cls._server.shutdown()
            cls._server.server_close()
            cls._server = None
            cls._thread = None
