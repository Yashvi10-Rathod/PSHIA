"""
Standalone runner for the Gujarat Police Geofence Server.
Serves on port 8080 in foreground until terminated.
"""
import sys
from pathlib import Path

# Add project root to sys.path
PROJECT_ROOT = Path(__file__).resolve().parent.parent.parent
if str(PROJECT_ROOT) not in sys.path:
    sys.path.insert(0, str(PROJECT_ROOT))

if sys.platform == "win32":
    try:
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")
        sys.stderr.reconfigure(encoding="utf-8", errors="replace")
    except Exception:
        pass

from src.web.geofence_server import ThreadedTCPServer, GeofenceHTTPRequestHandler
from src.config import GEOFENCE_SERVER_PORT

PORT = GEOFENCE_SERVER_PORT or 8080

def main():
    print(f"[*] Starting Gujarat Police Geofence Server on 0.0.0.0:{PORT}...")
    server = ThreadedTCPServer(("", PORT), GeofenceHTTPRequestHandler)
    print(f"[+] Server listening on port {PORT}. Press Ctrl+C to terminate.")
    try:
        server.serve_forever()
    except (KeyboardInterrupt, SystemExit):
        print("\n[*] Shutting down server...")
        server.shutdown()
        server.server_close()
        print("[+] Server stopped.")

if __name__ == "__main__":
    main()
