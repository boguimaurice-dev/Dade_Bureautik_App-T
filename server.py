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
INDEX_FILE = ROOT / "index.html"
MAX_UPLOAD = 12 * 1024 * 1024
MAX_SHEETS = 6
MAX_ROWS = 2000
MAX_COLS = 40
MAX_CELL_CHARS = 5000
MAX_HEADER_SCAN = 8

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

CATEGORY_HINTS = re.compile(
    r"(statut|status|état|etat|type|catégorie|categorie|région|region|ville|pays|"
    r"service|département|departement|équipe|equipe|secteur|canal|source|mode|niveau|"
    r"state|country|city|category|priority|priorité|segment|famille|groupe|zone)",
    re.IGNORECASE,
)

DATE_FORMATS = (
    "%d/%m/%Y %H:%M",
    "%d/%m/%Y",
    "%d-%m-%Y",
    "%d.%m.%Y",
    "%Y/%m/%d",
    "%Y-%m-%d %H:%M",
    "%Y-%m-%d",
    "%d/%m/%y",
    "%d-%m-%y",
    "%m/%d/%Y",
)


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
    text = str(value).strip()
    if len(text) > MAX_CELL_CHARS:
        return text[:MAX_CELL_CHARS] + "…"
    return text


CURRENCY_PATTERN = re.compile(
    r"(?i)\s*(?:fcfa|xof|xaf|cfa|eur|usd|€|\$|£|f\s*cfa|frs?)\s*$"
)


def coerce_csv_value(value):
    """Convert obvious CSV numbers without damaging identifiers.

    Leading-zero values (phone numbers, postal codes, references) stay text,
    and thousands separators or decimal commas are handled for FR/EN exports.
    """
    text = (value or "").strip()
    if not text or len(text) > 32:
        return text
    # Amounts exported with a currency suffix: "1 500 FCFA", "12,50 €".
    stripped = CURRENCY_PATTERN.sub("", text).strip()
    if stripped and stripped != text:
        inner = coerce_csv_value(stripped)
        if isinstance(inner, (int, float)) and not isinstance(inner, bool):
            return inner
    compact = text.replace("\u00a0", " ").replace("\u202f", " ").strip()
    candidate = compact.replace(" ", "")

    # Integer without leading zero.
    if re.fullmatch(r"[-+]?\d+", candidate):
        digits = candidate.lstrip("+-")
        if len(digits) <= 15 and (digits == "0" or not digits.startswith("0")):
            try:
                return int(candidate)
            except ValueError:
                pass
        return text

    # Thousands separators: 1 200,50 / 1.234,56 / 1,234.56
    if re.fullmatch(r"[-+]?\d{1,3}(\.\d{3})+,\d+", candidate):
        candidate = candidate.replace(".", "").replace(",", ".")
    elif re.fullmatch(r"[-+]?\d{1,3}(,\d{3})+\.\d+", candidate):
        candidate = candidate.replace(",", "")
    elif re.fullmatch(r"[-+]?(0|[1-9]\d{0,14}),\d+", candidate):
        candidate = candidate.replace(",", ".")

    if re.fullmatch(r"[-+]?(0|[1-9]\d{0,14})\.\d+", candidate):
        try:
            number = float(candidate)
        except ValueError:
            return text
        if math.isfinite(number):
            return number
    return text


def looks_like_date(value):
    if isinstance(value, (datetime, date)):
        return True
    if not isinstance(value, str):
        return False
    text = value.strip()
    if not text or len(text) > 32:
        return False
    try:
        datetime.fromisoformat(text.replace("Z", "+00:00"))
        return True
    except ValueError:
        pass
    for fmt in DATE_FORMATS:
        try:
            datetime.strptime(text, fmt)
            return True
        except ValueError:
            continue
    return False


def cell_kind(value):
    if is_blank(value):
        return "blank"
    if isinstance(value, (datetime, date)):
        return "date"
    if isinstance(value, bool):
        return "bool"
    if isinstance(value, (int, float)):
        return "number"
    if looks_like_date(value):
        return "date"
    return "text"


def infer_type(label, values):
    present = [v for v in values if not is_blank(v)]
    if not present:
        return "text"

    ratio_base = len(present)
    bool_ratio = sum(1 for v in present if isinstance(v, bool)) / ratio_base
    if bool_ratio >= 0.8:
        return "boolean"

    date_ratio = sum(1 for v in present if looks_like_date(v)) / ratio_base
    if date_ratio >= 0.75:
        return "date"

    num_ratio = sum(
        1 for v in present if isinstance(v, (int, float)) and not isinstance(v, bool)
    ) / ratio_base
    if num_ratio >= 0.75:
        return "number"

    unique = {str(v).strip().lower() for v in present}
    unique_count = len(unique)
    has_duplicates = unique_count < len(present)
    limit = min(12, max(4, round(len(present) * 0.35)))
    if unique_count <= limit and (has_duplicates or CATEGORY_HINTS.search(label or "")):
        return "category"
    return "text"


def row_is_data_like(row):
    """True when every filled cell of the row looks like a data value."""
    filled = [v for v in row if not is_blank(v)]
    if not filled:
        return False
    kinds = [cell_kind(v) for v in filled]
    return all(kind in ("number", "date", "bool") for kind in kinds)


def pick_header_row(rows):
    """Locate the most plausible header row (handles title rows above tables).

    The table usually starts at the first row with at least two filled cells.
    A merged title row only fills one cell, so it is skipped. If that first
    table row is made only of values, the next text row is used instead.
    """
    if not rows:
        return 0
    start = None
    single = None
    for index in range(min(len(rows), MAX_HEADER_SCAN)):
        filled = sum(1 for value in rows[index] if not is_blank(value))
        if filled >= 2:
            start = index
            break
        if filled == 1 and single is None:
            single = index
    if start is None:
        return single if single is not None else 0

    if row_is_data_like(rows[start]):
        for index in range(start + 1, min(len(rows), start + 3)):
            if not row_is_data_like(rows[index]):
                return index
    return start


def coerce_csv_matrix(matrix):
    """Convert CSV text to numbers, except for identifier columns.

    A whole column of phone numbers, postal codes or references stays text so
    leading zeros (``0102030405``) and long digit runs are not damaged.
    """
    width = max((len(row) for row in matrix), default=0)
    # Coerce first so the header row can be recognised next to numeric data.
    coerced_rows = [
        [coerce_csv_value(str(value)) for value in row] for row in matrix
    ]
    header_index = pick_header_row(coerced_rows)

    identifier_columns = set()
    for column in range(width):
        sample = [
            row[column]
            for row in matrix[header_index + 1:header_index + 201]
            if column < len(row) and not is_blank(row[column])
        ]
        if len(sample) < 2:
            continue
        # Every value is a pure digit string that looks like an identifier.
        texts = [
            "" if value is None else str(value).strip().replace(" ", "").replace("\u00a0", "")
            for value in sample
        ]
        texts = [text for text in texts if text]
        if texts and all(text.isdigit() for text in texts) and any(
            len(text) >= 10 or (len(text) > 1 and text.startswith("0")) for text in texts
        ):
            identifier_columns.add(column)

    coerced = []
    for row in matrix:
        new_row = []
        for column, value in enumerate(row):
            if column in identifier_columns:
                new_row.append("" if value is None else str(value).strip())
            else:
                new_row.append(coerce_csv_value("" if value is None else str(value)))
        coerced.append(new_row)
    return coerced


def build_sheet(name, matrix, truncated=False, columns_truncated=False):
    # Ignore leading and trailing blank rows, but keep empty cells within a table.
    rows = [list(row) for row in matrix]
    while rows and all(is_blank(cell) for cell in rows[0]):
        rows.pop(0)
    while rows and all(is_blank(cell) for cell in rows[-1]):
        rows.pop()
    if not rows:
        return None

    header_index = pick_header_row(rows)
    width = max(
        (
            i + 1
            for row in rows[header_index:]
            for i, value in enumerate(row)
            if not is_blank(value)
        ),
        default=0,
    )
    width = max(
        width,
        max(
            (
                i + 1
                for i, value in enumerate(rows[header_index])
                if not is_blank(value)
            ),
            default=0,
        ),
    )
    if width == 0:
        return None
    rows = [row[:width] + [None] * max(0, width - len(row)) for row in rows]

    raw_headers = rows[header_index]
    labels = []
    used = {}
    for i, value in enumerate(raw_headers):
        label = (
            str(normalize_cell(value)).strip()
            if not is_blank(value)
            else f"Colonne {i + 1}"
        )
        label = label[:100]
        base = label
        count = used.get(base.lower(), 0) + 1
        used[base.lower()] = count
        if count > 1:
            label = f"{base} ({count})"
        labels.append(label)

    keys = [f"c{i}" for i in range(len(labels))]
    data_rows = []
    row_truncated = False
    for raw in rows[header_index + 1:]:
        values = [normalize_cell(v) for v in raw[: len(labels)]]
        if all(is_blank(v) for v in values):
            continue
        if len(data_rows) >= MAX_ROWS:
            row_truncated = True
            break
        data_rows.append(
            {keys[i]: values[i] if i < len(values) else "" for i in range(len(keys))}
        )

    headers = []
    for index, label in enumerate(labels):
        key = keys[index]
        sample = [row[key] for row in data_rows[:200]]
        header_type = infer_type(label, sample)
        if header_type == "text":
            # Mixed sheets often store amounts as "1 500 FCFA": convert the
            # column when most values are currency/number strings.
            converted = []
            numeric_like = 0
            for value in sample:
                if is_blank(value):
                    converted.append(value)
                    continue
                candidate = coerce_csv_value(value) if isinstance(value, str) else value
                converted.append(candidate)
                if isinstance(candidate, (int, float)) and not isinstance(candidate, bool):
                    numeric_like += 1
            present = sum(1 for value in sample if not is_blank(value))
            if present and numeric_like / present >= 0.75:
                for row in data_rows:
                    original = row[key]
                    if isinstance(original, str) and original.strip():
                        row[key] = coerce_csv_value(original)
                header_type = "number"
        headers.append({"key": key, "label": label, "type": header_type})

    return {
        "name": str(name)[:100],
        "headers": headers,
        "rows": data_rows,
        "rowCount": len(data_rows),
        "mode": "dashboard" if len(data_rows) >= 3 else "form",
        "truncated": bool(truncated or row_truncated or columns_truncated),
        "columnsTruncated": bool(columns_truncated),
        "headerRow": header_index + 1,
    }


def read_worksheet(worksheet):
    max_row = min(worksheet.max_row or 0, MAX_ROWS + MAX_HEADER_SCAN)
    max_col = min(worksheet.max_column or 0, MAX_COLS)
    if max_row < 1 or max_col < 1:
        return None, False, False
    matrix = [
        list(row)
        for row in worksheet.iter_rows(
            min_row=1,
            max_row=max_row,
            max_col=max_col,
            values_only=True,
        )
    ]
    columns_truncated = (worksheet.max_column or 0) > MAX_COLS
    return matrix, max_row, columns_truncated


def parse_xlsx(content):
    workbook = load_workbook(io.BytesIO(content), read_only=True, data_only=True)
    sheets = []
    warnings = []
    hidden_skipped = False
    try:
        worksheets = list(workbook.worksheets)
        visible = [ws for ws in worksheets if getattr(ws, "sheet_state", "visible") == "visible"]
        if visible:
            hidden_skipped = len(visible) < len(worksheets)
            worksheets = visible
        for worksheet in worksheets[:MAX_SHEETS]:
            matrix, max_row, columns_truncated = read_worksheet(worksheet)
            if not matrix:
                continue
            sheet = build_sheet(
                worksheet.title,
                matrix,
                columns_truncated=columns_truncated,
            )
            if not sheet or not sheet["headers"]:
                continue
            available_rows = (worksheet.max_row or 0) - sheet["headerRow"]
            sheet["truncated"] = bool(
                sheet["truncated"] or available_rows > MAX_ROWS
            )
            sheets.append(sheet)
        if len(worksheets) > MAX_SHEETS:
            warnings.append(
                f"Seules les {MAX_SHEETS} premières feuilles sont proposées dans cet aperçu."
            )
        if hidden_skipped:
            warnings.append("Les feuilles masquées du classeur ne sont pas proposées.")
    finally:
        workbook.close()

    if not sheets:
        # No cached values at all: the file may only contain formulas.
        fallback = parse_xlsx_keep_formulas(content)
        if fallback:
            return fallback
        raise ValueError("Aucun tableau exploitable n’a été trouvé dans ce classeur.")
    if any_empty_cells(sheets) and count_formulas(content):
        # Empty cells may be formulas whose result was never cached.
        fallback = parse_xlsx_keep_formulas(content)
        if fallback:
            sheets, warnings = fallback
    if any(sheet["truncated"] for sheet in sheets):
        warnings.append(
            f"L’aperçu est limité à {MAX_ROWS} lignes et {MAX_COLS} colonnes par feuille."
        )
    return sheets, warnings


def any_empty_cells(sheets):
    for sheet in sheets:
        for row in sheet["rows"]:
            if any(is_blank(value) for value in row.values()):
                return True
    return False


def count_formulas(content):
    """Count formula cells that have no cached value (typical of generated files)."""
    try:
        workbook = load_workbook(io.BytesIO(content), read_only=True, data_only=False)
    except Exception:
        return 0
    total = 0
    try:
        for worksheet in workbook.worksheets[:MAX_SHEETS]:
            max_row = min(worksheet.max_row or 0, MAX_ROWS + MAX_HEADER_SCAN)
            max_col = min(worksheet.max_column or 0, MAX_COLS)
            if max_row < 1 or max_col < 1:
                continue
            for row in worksheet.iter_rows(
                min_row=1, max_row=max_row, max_col=max_col, values_only=True
            ):
                for value in row:
                    if isinstance(value, str) and value.startswith("="):
                        total += 1
                    if total > 0:
                        return total
    except Exception:
        return 0
    finally:
        workbook.close()
    return total


def parse_xlsx_keep_formulas(content):
    """Re-parse with formulas kept when cached results are missing.

    Cells that already have a cached value keep it; formula-only cells display
    the formula text instead of an empty cell, so the preview stays readable.
    """
    try:
        cached_wb = load_workbook(io.BytesIO(content), read_only=True, data_only=True)
    except Exception:
        return None
    try:
        formula_wb = load_workbook(io.BytesIO(content), read_only=True, data_only=False)
    except Exception:
        cached_wb.close()
        return None

    sheets = []
    try:
        for cached_ws, formula_ws in zip(cached_wb.worksheets, formula_wb.worksheets):
            if getattr(cached_ws, "sheet_state", "visible") != "visible":
                continue
            if len(sheets) >= MAX_SHEETS:
                break
            cached_matrix, _max_row, columns_truncated = read_worksheet(cached_ws)
            if not cached_matrix:
                continue
            formula_matrix, _max_row_f, _ = read_worksheet(formula_ws)
            merged = []
            for row_index, cached_row in enumerate(cached_matrix):
                formula_row = (
                    formula_matrix[row_index]
                    if formula_matrix and row_index < len(formula_matrix)
                    else []
                )
                cells = []
                for col_index, value in enumerate(cached_row):
                    if (
                        is_blank(value)
                        and col_index < len(formula_row)
                        and isinstance(formula_row[col_index], str)
                        and formula_row[col_index].startswith("=")
                    ):
                        cells.append(formula_row[col_index])
                    else:
                        cells.append(value)
                merged.append(cells)
            sheet = build_sheet(
                cached_ws.title, merged, columns_truncated=columns_truncated
            )
            if sheet and sheet["headers"]:
                sheets.append(sheet)
    finally:
        cached_wb.close()
        formula_wb.close()

    if not sheets:
        return None
    warnings = [
        "Certaines cellules contiennent des formules sans résultat enregistré : "
        "la formule est affichée à la place de la valeur. Ouvrez puis enregistrez le fichier "
        "dans Excel ou LibreOffice pour obtenir les calculs."
    ]
    if any(sheet["truncated"] for sheet in sheets):
        warnings.append(
            f"L’aperçu est limité à {MAX_ROWS} lignes et {MAX_COLS} colonnes par feuille."
        )
    return sheets, warnings


def decode_csv(content):
    if content.startswith(b"\xff\xfe") or content.startswith(b"\xfe\xff"):
        try:
            return content.decode("utf-16")
        except UnicodeDecodeError:
            pass
    for encoding in ("utf-8-sig", "utf-8", "cp1252", "latin-1"):
        try:
            return content.decode(encoding)
        except UnicodeDecodeError:
            continue
    raise ValueError("Impossible de lire l’encodage de ce fichier CSV.")


DELIMITERS = (",", ";", "\t", "|")


def count_outside_quotes(line, char):
    total = 0
    quoted = False
    for symbol in line:
        if symbol == '"':
            quoted = not quoted
        elif symbol == char and not quoted:
            total += 1
    return total


def detect_delimiter(sample):
    """Pick the delimiter that yields a consistent number of columns.

    Decimal commas ("12,50 €") break ``csv.Sniffer`` on single-column files, so
    every candidate is scored on how stable its column count is across lines.
    """
    lines = [line for line in sample.splitlines() if line.strip()][:40]
    if not lines:
        return None
    best = None
    best_score = 0.0  # nothing above 0 means "no delimiter": a single-column file
    for delimiter in DELIMITERS:
        counts = [count_outside_quotes(line, delimiter) for line in lines]
        present = [count for count in counts if count > 0]
        if not present:
            continue
        # A title line ("Ventes 2026") can precede the table: ignore up to 20%.
        if len(present) / len(counts) < 0.8:
            continue
        average = sum(present) / len(present)
        variance = sum((count - average) ** 2 for count in present) / len(present)
        # Consistent column counts win; ragged lines lose.
        score = len(present) * (average * 3 - variance * 6)
        if score > best_score:
            best_score = score
            best = delimiter
    return best


def parse_csv(content):
    text = decode_csv(content)
    if not text.strip():
        raise ValueError("Aucun tableau exploitable n’a été trouvé dans ce CSV.")

    sample = text[:8192]
    delimiter = detect_delimiter(sample)
    if delimiter is None:
        # Single-column CSV: keep every line whole (decimal commas stay intact).
        delimiter = "\x00"
    dialect = csv.excel
    dialect.delimiter = delimiter
    try:
        dialect.quotechar = csv.Sniffer().sniff(sample, delimiters=delimiter).quotechar
    except csv.Error:
        dialect.quotechar = '"'

    matrix = []
    columns_truncated = False
    extra_rows = 0
    reader = csv.reader(io.StringIO(text, newline=""), dialect)
    try:
        for row in reader:
            if len(row) > MAX_COLS:
                columns_truncated = True
            matrix.append([str(value) for value in row[:MAX_COLS]])
            if len(matrix) > MAX_ROWS + MAX_HEADER_SCAN:
                extra_rows += 1
                break
    except csv.Error as exc:
        raise ValueError(f"Le fichier CSV n’a pas pu être lu : {exc}") from exc

    if not matrix:
        raise ValueError("Aucun tableau exploitable n’a été trouvé dans ce CSV.")

    if len(matrix) > MAX_ROWS + MAX_HEADER_SCAN:
        matrix = matrix[: MAX_ROWS + MAX_HEADER_SCAN]

    matrix = coerce_csv_matrix(matrix)

    # Detect the header on the whole (bounded) matrix, then enforce the row cap.
    probe = build_sheet("Données", matrix)
    if not probe or not probe["headers"]:
        raise ValueError("Aucun tableau exploitable n’a été trouvé dans ce CSV.")
    header_row = probe["headerRow"]  # 1-based
    allowed = header_row + MAX_ROWS
    truncated = bool(extra_rows) or len(matrix) > allowed
    if len(matrix) > allowed:
        matrix = matrix[:allowed]
    sheet = build_sheet(
        "Données", matrix, truncated=truncated, columns_truncated=columns_truncated
    )
    if not sheet or not sheet["headers"]:
        raise ValueError("Aucun tableau exploitable n’a été trouvé dans ce CSV.")
    warnings = []
    if sheet["truncated"]:
        warnings.append(
            f"L’aperçu est limité à {MAX_ROWS} lignes et {MAX_COLS} colonnes par feuille."
        )
    return [sheet], warnings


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
        content_type = CONTENT_TYPES.get(
            target.suffix.lower(), "application/octet-stream"
        )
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
        if not content:
            return self._send_json(400, {"error": "Le fichier reçu est vide."})

        raw_name = self.headers.get("X-File-Name", "classeur.xlsx") or "classeur.xlsx"
        try:
            decoded_name = unquote(raw_name)
        except Exception:
            decoded_name = raw_name
        filename = Path(decoded_name).name[:180] or "classeur.xlsx"
        suffix = Path(filename).suffix.lower()
        try:
            if suffix == ".xlsx":
                sheets, warnings = parse_xlsx(content)
            elif suffix == ".csv":
                sheets, warnings = parse_csv(content)
            else:
                return self._send_json(
                    415,
                    {"error": "Format non pris en charge. Utilisez un fichier .xlsx ou .csv."},
                )
        except ValueError as exc:
            # Do not log or persist imported file contents.
            return self._send_json(422, {"error": str(exc)})
        except Exception:
            return self._send_json(
                422,
                {
                    "error": (
                        "Le fichier n’a pas pu être analysé. "
                        "Vérifiez qu’il s’agit d’un classeur valide."
                    )
                },
            )

        if not sheets:
            return self._send_json(422, {"error": "Aucun tableau exploitable n’a été trouvé."})
        return self._send_json(
            200,
            {
                "fileName": filename,
                "format": suffix[1:].upper(),
                "sheets": sheets,
                "warnings": warnings,
            },
        )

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
