"""Fonction serverless Vercel : POST /api/analyze.

Réutilise ``analyzer.py`` (même logique que le serveur local).
"""
from __future__ import annotations

import json
import os
import sys
from http.server import BaseHTTPRequestHandler
from urllib.parse import unquote

# Le module analyzer.py vit à la racine du dépôt.
ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
if ROOT not in sys.path:
    sys.path.insert(0, ROOT)

from analyzer import MAX_UPLOAD, analyze_upload  # noqa: E402


class handler(BaseHTTPRequestHandler):
    """Handler Vercel (BaseHTTPRequestHandler)."""

    def _send(self, status, payload):
        body = json.dumps(payload, ensure_ascii=False, separators=(",", ":")).encode("utf-8")
        self.send_response(status)
        self.send_header("Content-Type", "application/json; charset=utf-8")
        self.send_header("Content-Length", str(len(body)))
        self.send_header("Cache-Control", "no-store")
        self.send_header("X-Content-Type-Options", "nosniff")
        self.send_header("Referrer-Policy", "no-referrer")
        self.end_headers()
        self.wfile.write(body)

    def do_GET(self):
        return self._send(200, {"ok": True, "service": "DBApp analyze"})

    def do_OPTIONS(self):
        self.send_response(204)
        self.send_header("Allow", "POST, OPTIONS")
        self.send_header("Content-Length", "0")
        self.end_headers()

    def do_POST(self):
        try:
            length = int(self.headers.get("Content-Length", "0"))
        except (TypeError, ValueError):
            length = 0
        if length <= 0:
            return self._send(400, {"error": "Le fichier reçu est vide."})
        if length > MAX_UPLOAD:
            return self._send(413, {"error": "Le fichier dépasse la limite de 12 Mo."})

        content = self.rfile.read(length)
        raw_name = self.headers.get("X-File-Name", "classeur.xlsx") or "classeur.xlsx"
        try:
            filename = unquote(raw_name)
        except Exception:
            filename = raw_name
        status, payload = analyze_upload(filename, content)
        return self._send(status, payload)
