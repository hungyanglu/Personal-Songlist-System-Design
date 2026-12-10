"""
====================================================================================================
Public Read-Only Music Analytics Dashboard Server (dashboard_app_public.py)
====================================================================================================
Read-only public server serving ONLY Tabs 1–6 (`dashboard_ui_public.html`).
Strictly excludes Tab 7 (Data Entry & Staging), Tab 8 (Data Entry Log),
all /api/staging/* endpoints, and data_entry_log file downloads.
"""

import json
import math
import os
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from urllib.parse import parse_qs, quote, urlparse

import plotly

from dashboard_data_engine import DashboardEngine


def _sanitize_json(obj):
    if isinstance(obj, float):
        return None if (math.isnan(obj) or math.isinf(obj)) else obj
    if isinstance(obj, dict):
        return {k: _sanitize_json(v) for k, v in obj.items()}
    if isinstance(obj, list):
        return [_sanitize_json(v) for v in obj]
    return obj

PLOTLY_JS_PATH = os.path.join(os.path.dirname(plotly.__file__), "package_data", "plotly.min.js")
ENGINE = None

PUBLIC_DOWNLOAD_FILES = {
    "singer_score_each_month": ("singer score each month.xlsx", "singer score each month.xlsx"),
    "song_info": ("song_info.xlsx", "song_info.xlsx"),
    "year_distribution": ("year_distribution.xlsx", "year_distribution.xlsx"),
}


class PublicDashboardHandler(BaseHTTPRequestHandler):
    def _send_json(self, obj, code=200):
        clean_obj = _sanitize_json(obj)
        data = json.dumps(clean_obj, ensure_ascii=False, allow_nan=False, default=str).encode("utf-8")
        self.send_response(code)
        self.send_header("Content-Type", "application/json; charset=utf-8")
        self.send_header("Content-Length", str(len(data)))
        self.send_header("Access-Control-Allow-Origin", "*")
        self.end_headers()
        self.wfile.write(data)

    def _send_file(self, path, content_type, download_name=None):
        if not os.path.exists(path):
            return self._send_json({"error": "File not found"}, code=404)
        with open(path, "rb") as f:
            data = f.read()
        self.send_response(200)
        self.send_header("Content-Type", content_type)
        self.send_header("Content-Length", str(len(data)))
        if download_name:
            self.send_header("Content-Disposition", f"attachment; filename*=UTF-8''{quote(download_name)}")
        self.end_headers()
        self.wfile.write(data)

    def do_GET(self):
        parsed = urlparse(self.path)
        params = {k: v[0] for k, v in parse_qs(parsed.query).items()}
        try:
            if parsed.path == "/":
                return self._send_file("dashboard_ui_public.html", "text/html; charset=utf-8")
            if parsed.path == "/plotly.min.js":
                return self._send_file(PLOTLY_JS_PATH, "application/javascript; charset=utf-8")
            if parsed.path == "/api/bootstrap":
                return self._send_json(ENGINE.get_bootstrap_payload())
            if parsed.path == "/api/main-dashboard":
                return self._send_json(ENGINE.get_main_dashboard(params.get("target_month"), params))
            if parsed.path == "/api/historical-trends":
                return self._send_json(ENGINE.get_historical_trends(params))
            if parsed.path == "/api/advanced-stats":
                return self._send_json(ENGINE.get_advanced_stats(params))
            if parsed.path == "/api/song-summary":
                return self._send_json(ENGINE.get_song_summary(params))
            if parsed.path == "/api/song-summary-lower":
                return self._send_json(ENGINE.get_song_summary_lower(params.get("target_month")))
            if parsed.path == "/api/supplementary-info":
                return self._send_json(ENGINE.get_supplementary_info(params))
            if parsed.path == "/api/download-file":
                key = params.get("name", "")
                if key not in PUBLIC_DOWNLOAD_FILES:
                    return self._send_json({"error": "Not available in public version"}, code=404)
                fpath, dname = PUBLIC_DOWNLOAD_FILES[key]
                return self._send_file(fpath, "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", download_name=dname)
        except Exception as e:
            return self._send_json({"error": str(e)}, code=500)
        self.send_error(404, "Not Found")

    def log_message(self, format, *args):
        pass


def main():
    global ENGINE
    print("Initializing Public Read-Only Music Analytics Dashboard Engine...")
    ENGINE = DashboardEngine()
    host, port = "127.0.0.1", 8502
    server = ThreadingHTTPServer((host, port), PublicDashboardHandler)
    print(f"[READY] Public Dashboard server running at http://{host}:{port} ({ENGINE.data_source})")
    server.serve_forever()


if __name__ == "__main__":
    main()
