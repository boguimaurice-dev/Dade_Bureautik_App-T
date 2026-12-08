"""Serveur local du prototype DBApp Studio.

La logique d'analyse vit dans ``analyzer.py``, partagée avec la fonction
serverless déployée sur Vercel (``api/analyze.py``).
"""
from __future__ import annotations

import json
import os
from http.server import SimpleHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
from urllib.parse import unquote, urlsplit

from analyzer import MAX_UPLOAD, analyze_upload

ROOT = Path(__file__).resolve().parent
INDEX_FILE = ROOT / "index.html"

STATIC_SUFFIXES = {
    ".html", ".css", ".js", ".mjs", ".json", ".map",
    ".svg", ".png", ".jpg", ".jpeg", ".webp", ".gif", ".ico",
    ".woff", ".woff2", ".ttf",
}
CONTENT_TYPES = {
    ".html": "text/html; charset=utf-8",
    ".css": "text/css; charset=utf-8",
    ".js": "text/javascript; charset=utf-8",
    ".mjs": "text/javascript; charset=utf-8",
    ".json": "application/json; charset=utf-8",
    ".map": "application/json; charset=utf-8",
    ".svg": "image/svg+xml",
    ".png": "image/png",
    ".jpg": "image/jpeg",
    ".jpeg": "image/jpeg",
    ".webp": "image/webp",
    ".gif": "image/gif",
    ".ico": "image/x-icon",
    ".woff": "font/woff",
    ".woff2": "font/woff2",
    ".ttf": "font/ttf",
}


class Handler(SimpleHTTPRequestHandler):
    server_version = "DBApp/1.1"

    def __init__(self, *args, **kwargs):
        super().__init__(*args, directory=str(ROOT), **kwargs)

    # ---------- helpers ----------
    def _security_headers(self, content_type):
        self.send_header("Content-Type", content_type)
        self.send_header("X-Content-Type-Options", "nosniff")
        self.send_header("Referrer-Policy", "no-referrer")
        self.send_header("Cross-Origin-Resource-Policy", "same-origin")

    def _send_json(self, status, payload):
        body = json.dumps(payload, ensure_ascii=False, separators=(",", ":")).encode("utf-8")
        self.send_response(status)
        self._security_headers("application/json; charset=utf-8")
        self.send_header("Content-Length", str(len(body)))
        self.send_header("Cache-Control", "no-store")
        self.end_headers()
        try:
            self.wfile.write(body)
        except (BrokenPipeError, ConnectionResetError):
            pass

    def _resolve_static(self, path):
        """Return a safe file path inside ROOT, or None."""
        if path in ("", "/"):
            return INDEX_FILE
        raw = unquote(path)
        if "\x00" in raw:
            return None
        segments = [segment for segment in raw.split("/") if segment]
        if not segments or any(segment.startswith(".") for segment in segments):
            return None
        candidate = (ROOT / Path(*segments)).resolve()
        try:
            candidate.relative_to(ROOT)
        except ValueError:
            return None
        if not candidate.is_file():
            return None
        if candidate.suffix.lower() not in STATIC_SUFFIXES:
            return None
        return candidate

    def _serve_static(self, head_only=False):
        path = urlsplit(self.path).path
        target = self._resolve_static(path)
        if target is None:
            return self._send_json(404, {"error": "Ressource introuvable."})
        try:
            body = target.read_bytes()
        except OSError:
            return self._send_json(404, {"error": "Ressource introuvable."})
        content_type = CONTENT_TYPES.get(target.suffix.lower(), "application/octet-stream")
        self.send_response(200)
        self._security_headers(content_type)
        self.send_header("Content-Length", str(len(body)))
        self.send_header("Cache-Control", "no-cache")
        self.end_headers()
        if not head_only:
            try:
                self.wfile.write(body)
            except (BrokenPipeError, ConnectionResetError):
                pass

    # ---------- HTTP methods ----------
    def do_GET(self):
        path = urlsplit(self.path).path
        if path == "/health":
            return self._send_json(200, {"ok": True, "service": "DBApp prototype"})
        if path.startswith("/api/"):
            return self._send_json(404, {"error": "Route introuvable."})
        return self._serve_static()

    def do_HEAD(self):
        path = urlsplit(self.path).path
        if path.startswith("/api/") or path == "/health":
            self.send_response(405)
            self.send_header("Allow", "GET, POST")
            self.send_header("Content-Length", "0")
            self.end_headers()
            return
        return self._serve_static(head_only=True)

    def do_OPTIONS(self):
        path = urlsplit(self.path).path
        if path == "/api/analyze":
            self.send_response(204)
            self.send_header("Allow", "POST, OPTIONS")
            self.send_header("Content-Length", "0")
            self.end_headers()
            return
        self.send_response(404)
        self.send_header("Content-Length", "0")
        self.end_headers()

    def do_POST(self):
        path = urlsplit(self.path).path
        if path != "/api/analyze":
            return self._send_json(404, {"error": "Route introuvable."})

        try:
            length = int(self.headers.get("Content-Length", "0"))
        except (TypeError, ValueError):
            length = 0
        if length <= 0:
            return self._send_json(400, {"error": "Le fichier reçu est vide."})
        if length > MAX_UPLOAD:
            return self._send_json(413, {"error": "Le fichier dépasse la limite de 12 Mo."})

        try:
            content = self.rfile.read(length)
        except (ConnectionError, OSError):
            return self._send_json(400, {"error": "Le fichier n’a pas pu être reçu."})
        if len(content) != length:
            return self._send_json(400, {"error": "Le fichier reçu est incomplet."})

        raw_name = self.headers.get("X-File-Name", "classeur.xlsx") or "classeur.xlsx"
        try:
            decoded_name = unquote(raw_name)
        except Exception:
            decoded_name = raw_name
        status, payload = analyze_upload(decoded_name, content)
        return self._send_json(status, payload)

    def log_message(self, format, *args):
        # Keep the prototype quiet and avoid logging user file names or content.
        return


def main():
    port = int(os.environ.get("PORT", "8000"))
    server = ThreadingHTTPServer(("0.0.0.0", port), Handler)
    print(f"DBApp prototype listening on 0.0.0.0:{port}", flush=True)
    try:
        server.serve_forever()
    except KeyboardInterrupt:
        pass
    finally:
        server.server_close()


if __name__ == "__main__":
    main()
