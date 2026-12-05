from __future__ import annotations

import csv
import io
import json
import math
import os
import re
from datetime import date, datetime, time
from http.server import SimpleHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
from urllib.parse import unquote, urlsplit

from openpyxl import load_workbook

ROOT = Path(__file__).resolve().parent
MAX_UPLOAD = 12 * 1024 * 1024
MAX_SHEETS = 6
MAX_ROWS = 2000
MAX_COLS = 40


def is_blank(value):
    return value is None or (isinstance(value, str) and not value.strip())


def normalize_cell(value):
    if value is None:
        return ""
    if isinstance(value, datetime):
        return value.isoformat(timespec="minutes")
    if isinstance(value, date):
        return value.isoformat()
    if isinstance(value, time):
        return value.isoformat(timespec="minutes")
    if isinstance(value, bool):
        return value
    if isinstance(value, (int, float)):
        if isinstance(value, float) and (math.isnan(value) or math.isinf(value)):
            return ""
        return value
    return str(value).strip()


def coerce_csv_value(value):
    value = (value or "").strip()
    if not value:
        return ""
    lowered = value.lower()
    if lowered in {"true", "vrai", "yes", "oui"}:
        return True
    if lowered in {"false", "faux", "no", "non"}:
        return False
    candidate = value.replace("\u00a0", "").replace(" ", "")
    if re.fullmatch(r"[-+]?\d+", candidate):
        try:
            return int(candidate)
        except ValueError:
            pass
    numeric = candidate
    if "," in numeric and "." not in numeric:
        numeric = numeric.replace(",", ".")
    if re.fullmatch(r"[-+]?(?:\d+\.\d*|\d*\.\d+|\d+)(?:[eE][-+]?\d+)?", numeric):
        try:
            result = float(numeric)
            if math.isfinite(result):
                return int(result) if result.is_integer() else result
        except ValueError:
            pass
    return value


def looks_like_date(value):
    if isinstance(value, (datetime, date)):
        return True
    if not isinstance(value, str):
        return False
    text = value.strip()
    if not text:
        return False
    try:
        datetime.fromisoformat(text.replace("Z", "+00:00"))
        return True
    except ValueError:
        pass
    for fmt in ("%d/%m/%Y", "%d-%m-%Y", "%m/%d/%Y", "%Y/%m/%d", "%d/%m/%y"):
        try:
            datetime.strptime(text, fmt)
            return True
        except ValueError:
            continue
    return False


def infer_type(label, values):
    present = [v for v in values if not is_blank(v)]
    if not present:
        return "text"
    date_ratio = sum(1 for v in present if looks_like_date(v)) / len(present)
    if date_ratio >= 0.65:
        return "date"
    bool_ratio = sum(1 for v in present if isinstance(v, bool)) / len(present)
    if bool_ratio >= 0.7:
        return "boolean"
    num_ratio = sum(1 for v in present if isinstance(v, (int, float)) and not isinstance(v, bool)) / len(present)
    if num_ratio >= 0.7:
        return "number"
    unique_count = len({str(v).strip().lower() for v in present})
    if unique_count <= min(12, max(4, round(len(present) * 0.35))):
        return "category"
    return "text"


def build_sheet(name, matrix, truncated=False):
    # Ignore leading and trailing blank rows, but keep empty cells within a table.
    rows = [list(row) for row in matrix]
    while rows and all(is_blank(cell) for cell in rows[0]):
        rows.pop(0)
    while rows and all(is_blank(cell) for cell in rows[-1]):
        rows.pop()
    if not rows:
        return None

    width = max((i + 1 for row in rows for i, value in enumerate(row) if not is_blank(value)), default=0)
    if width == 0:
        return None
    rows = [row[:width] + [None] * max(0, width - len(row)) for row in rows]

    raw_headers = rows[0]
    labels = []
    used = {}
    for i, value in enumerate(raw_headers):
        label = str(normalize_cell(value)).strip() if not is_blank(value) else f"Colonne {i + 1}"
        label = label[:100]
        count = used.get(label.lower(), 0) + 1
        used[label.lower()] = count
        if count > 1:
            label = f"{label} ({count})"
        labels.append(label)

    keys = [f"c{i}" for i in range(len(labels))]
    data_rows = []
    for raw in rows[1:]:
        values = [normalize_cell(v) for v in raw[:len(labels)]]
        if all(is_blank(v) for v in values):
            continue
        data_rows.append({keys[i]: values[i] if i < len(values) else "" for i in range(len(keys))})

    headers = []
    for index, label in enumerate(labels):
        sample = [row[keys[index]] for row in data_rows[:100]]
        headers.append({"key": keys[index], "label": label, "type": infer_type(label, sample)})

    return {
        "name": str(name)[:100],
        "headers": headers,
        "rows": data_rows,
        "rowCount": len(data_rows),
        "mode": "dashboard" if len(data_rows) >= 3 else "form",
        "truncated": bool(truncated),
    }


def parse_xlsx(content):
    workbook = load_workbook(io.BytesIO(content), read_only=True, data_only=True)
    sheets = []
    warnings = []
    try:
        for worksheet in workbook.worksheets[:MAX_SHEETS]:
            max_row = min(worksheet.max_row or 0, MAX_ROWS + 1)
            max_col = min(worksheet.max_column or 0, MAX_COLS)
            if max_row < 1 or max_col < 1:
                continue
            matrix = [list(row) for row in worksheet.iter_rows(
                min_row=1,
                max_row=max_row,
                max_col=max_col,
                values_only=True,
            )]
            truncated = (worksheet.max_row or 0) > MAX_ROWS + 1 or (worksheet.max_column or 0) > MAX_COLS
            sheet = build_sheet(worksheet.title, matrix, truncated=truncated)
            if sheet and sheet["headers"]:
                sheets.append(sheet)
        if len(workbook.worksheets) > MAX_SHEETS:
            warnings.append(f"Seules les {MAX_SHEETS} premières feuilles sont proposées dans cet aperçu.")
    finally:
        workbook.close()

    if not sheets:
        raise ValueError("Aucun tableau exploitable n’a été trouvé dans ce classeur.")
    if any(sheet["truncated"] for sheet in sheets):
        warnings.append(f"L’aperçu est limité à {MAX_ROWS} lignes et {MAX_COLS} colonnes par feuille.")
    return sheets, warnings


def parse_csv(content):
    text = None
    for encoding in ("utf-8-sig", "utf-8", "cp1252", "latin-1"):
        try:
            text = content.decode(encoding)
            break
        except UnicodeDecodeError:
            continue
    if text is None:
        raise ValueError("Impossible de lire l’encodage de ce fichier CSV.")

    sample = text[:8192]
    try:
        dialect = csv.Sniffer().sniff(sample, delimiters=",;\t|")
    except csv.Error:
        delimiter = ";" if sample.count(";") > sample.count(",") else ","
        dialect = csv.excel
        dialect.delimiter = delimiter

    matrix = []
    reader = csv.reader(io.StringIO(text), dialect)
    for row in reader:
        matrix.append([coerce_csv_value(value) for value in row[:MAX_COLS]])
        if len(matrix) >= MAX_ROWS + 1:
            break
    sheet = build_sheet("Données", matrix, truncated=(len(matrix) >= MAX_ROWS + 1))
    if not sheet or not sheet["headers"]:
        raise ValueError("Aucun tableau exploitable n’a été trouvé dans ce CSV.")
    warnings = []
    if sheet["truncated"]:
        warnings.append(f"L’aperçu est limité à {MAX_ROWS} lignes et {MAX_COLS} colonnes.")
    return [sheet], warnings


class Handler(SimpleHTTPRequestHandler):
    def __init__(self, *args, **kwargs):
        super().__init__(*args, directory=str(ROOT), **kwargs)

    def _send_json(self, status, payload):
        body = json.dumps(payload, ensure_ascii=False, separators=(",", ":")).encode("utf-8")
        self.send_response(status)
        self.send_header("Content-Type", "application/json; charset=utf-8")
        self.send_header("Content-Length", str(len(body)))
        self.send_header("Cache-Control", "no-store")
        self.end_headers()
        self.wfile.write(body)

    def do_GET(self):
        path = urlsplit(self.path).path
        if path == "/health":
            return self._send_json(200, {"ok": True, "service": "DBApp prototype"})
        return super().do_GET()

    def do_POST(self):
        path = urlsplit(self.path).path
        if path != "/api/analyze":
            return self._send_json(404, {"error": "Route introuvable."})

        try:
            length = int(self.headers.get("Content-Length", "0"))
        except ValueError:
            length = 0
        if length <= 0:
            return self._send_json(400, {"error": "Le fichier reçu est vide."})
        if length > MAX_UPLOAD:
            return self._send_json(413, {"error": "Le fichier dépasse la limite de 12 Mo."})

        content = self.rfile.read(length)
        filename = Path(unquote(self.headers.get("X-File-Name", "classeur.xlsx"))).name
        suffix = Path(filename).suffix.lower()
        try:
            if suffix == ".xlsx":
                sheets, warnings = parse_xlsx(content)
            elif suffix == ".csv":
                sheets, warnings = parse_csv(content)
            else:
                return self._send_json(415, {"error": "Format non pris en charge. Utilisez un fichier .xlsx ou .csv."})
        except Exception as exc:
            # Do not log or persist imported file contents.
            message = str(exc) if isinstance(exc, (ValueError,)) else "Le fichier n’a pas pu être analysé. Vérifiez qu’il s’agit d’un classeur valide."
            return self._send_json(422, {"error": message})

        return self._send_json(200, {
            "fileName": filename,
            "format": suffix[1:].upper(),
            "sheets": sheets,
            "warnings": warnings,
        })

    def log_message(self, format, *args):
        # Keep the prototype quiet and avoid logging user file names or content.
        return


if __name__ == "__main__":
    port = int(os.environ.get("PORT", "8000"))
    server = ThreadingHTTPServer(("0.0.0.0", port), Handler)
    print(f"DBApp prototype listening on 0.0.0.0:{port}", flush=True)
    server.serve_forever()
