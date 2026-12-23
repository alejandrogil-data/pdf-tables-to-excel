"""Core of pdf-tables-to-excel.

Pipeline per PDF:
  1. open with pdfplumber, page by page;
  2. pull every table the page layout exposes (ruled tables first, then the
     text-alignment strategy as a fallback);
  3. normalise the header (trim, collapse spaces, title-case) and the cells
     (numbers with thousands separators, currency signs, negatives in
     parentheses, percentages);
  4. group rows by table "signature" (the normalised header) so that the same
     table coming from 200 invoices lands on one sheet;
  5. pick key fields (invoice number, date, total, ...) from the page text
     with regular expressions you can extend;
  6. run checks: a printed total is compared with the sum of the amount
     column, and files without any text are reported as "needs OCR".

Nothing is sent anywhere: everything runs locally.
"""
from __future__ import annotations

import os
import re
from collections import OrderedDict
from dataclasses import dataclass, field
from typing import Iterable

import pdfplumber
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

# Key fields pulled from the page text. (name, regex with one group, kind)
DEFAULT_FIELDS = [
    ("invoice_number", r"invoice\s*(?:(?:no\.?|number|num\.?|#)\s*[:#]?|[:#])\s*([A-Z0-9][A-Z0-9\-/]*\d[A-Z0-9\-/]*)", "text"),
    ("date", r"(?:invoice\s+)?date\s*[:]?\s*(\d{1,2}[\/\-.]\d{1,2}[\/\-.]\d{2,4}|\d{4}-\d{2}-\d{2}|[A-Z][a-z]{2,8}\.? \d{1,2}, \d{4})", "text"),
    ("due_date", r"due\s+date\s*[:]?\s*(\d{1,2}[\/\-.]\d{1,2}[\/\-.]\d{2,4}|\d{4}-\d{2}-\d{2}|[A-Z][a-z]{2,8}\.? \d{1,2}, \d{4})", "text"),
    ("total", r"(?:grand\s+total|total\s+due|amount\s+due|total)\s*[:]?\s*(?:USD|EUR|GBP|\$|€|£)?\s*(\(?-?[\d.,]+\)?)", "number"),
    ("vendor", r"^(?:from|vendor|seller|supplier)\s*[:]\s*(.+)$", "text"),
    ("customer", r"^(?:bill\s+to|customer|client|to)\s*[:]\s*(.+)$", "text"),
]

NUMBER_RE = re.compile(r"^\(?[-+]?(?:USD|EUR|GBP|\$|€|£)?\s?\d{1,3}(?:[.,]\d{3})*(?:[.,]\d+)?\s?%?\)?$")


@dataclass
class ExtractedTable:
    source: str
    page: int
    header: list[str]
    rows: list[list]

    @property
    def signature(self) -> str:
        return " | ".join(self.header)


@dataclass
class ExtractionResult:
    tables: list[ExtractedTable] = field(default_factory=list)
    fields: list[dict] = field(default_factory=list)      # one dict per file
    checks: list[dict] = field(default_factory=list)      # one dict per finding
    log: list[dict] = field(default_factory=list)         # one dict per file


# --------------------------------------------------------------------------- cells
def clean_text(value) -> str:
    if value is None:
        return ""
    text = str(value).replace("\n", " ")
    return re.sub(r"\s+", " ", text).strip()


def parse_number(text: str):
    """'1,234.50' -> 1234.5 ; '(45.00)' -> -45.0 ; '12,5 %' -> 12.5 ; else None."""
    raw = clean_text(text)
    if not raw or not NUMBER_RE.match(raw):
        return None
    negative = raw.startswith("(") and raw.endswith(")")
    s = raw.strip("()").replace("USD", "").replace("EUR", "").replace("GBP", "")
    s = s.replace("$", "").replace("€", "").replace("£", "").replace("%", "").replace(" ", "")
    if s.startswith("-"):
        negative, s = True, s[1:]
    s = s.lstrip("+")
    # Decide which of . and , is the decimal separator.
    if "," in s and "." in s:
        if s.rfind(",") > s.rfind("."):
            s = s.replace(".", "").replace(",", ".")
        else:
            s = s.replace(",", "")
    elif "," in s:
        head, _, tail = s.rpartition(",")
        s = s.replace(",", "") if len(tail) == 3 and head else s.replace(",", ".")
    try:
        value = float(s)
    except ValueError:
        return None
    if "." not in s and value.is_integer():
        value = int(value)  # a quantity stays an integer; amounts keep their decimals
    return -value if negative else value


def clean_cell(value):
    text = clean_text(value)
    number = parse_number(text)
    return number if number is not None else text


def normalise_header(cells: Iterable) -> list[str]:
    out = []
    for i, c in enumerate(cells):
        name = clean_text(c)
        name = re.sub(r"[^\w %/.-]+", " ", name).strip()
        name = re.sub(r"\s+", " ", name)
        out.append(name.title() if name else f"Column {i + 1}")
    # de-duplicate
    seen: dict[str, int] = {}
    for i, name in enumerate(out):
        if name in seen:
            seen[name] += 1
            out[i] = f"{name} {seen[name]}"
        else:
            seen[name] = 1
    return out


def looks_like_header(row: list) -> bool:
    cells = [clean_text(c) for c in row]
    filled = [c for c in cells if c]
    if len(filled) < 2:
        return False
    numeric = sum(1 for c in filled if parse_number(c) is not None)
    return numeric <= len(filled) // 3


# --------------------------------------------------------------------------- pages
def tables_from_page(page) -> list[list[list]]:
    """Ruled tables first; if none, the text-alignment strategy."""
    found = page.extract_tables() or []
    found = [t for t in found if t and len(t) >= 2 and max(len(r) for r in t) >= 2]
    if found:
        return found
    settings = {"vertical_strategy": "text", "horizontal_strategy": "text",
                "snap_tolerance": 3, "intersection_tolerance": 5}
    found = page.extract_tables(settings) or []
    return [t for t in found if t and len(t) >= 2 and max(len(r) for r in t) >= 2]


def extract_fields(text: str, patterns=DEFAULT_FIELDS) -> dict:
    out: dict = {}
    for name, pattern, kind in patterns:
        m = re.search(pattern, text, flags=re.IGNORECASE | re.MULTILINE)
        if not m:
            continue
        value = clean_text(m.group(1))
        out[name] = parse_number(value) if kind == "number" else value
    return out


def extract_pdf(path: str, patterns=DEFAULT_FIELDS, pages: Iterable[int] | None = None) -> ExtractionResult:
    result = ExtractionResult()
    name = os.path.basename(path)
    all_text = []
    n_tables = 0
    with pdfplumber.open(path) as pdf:
        wanted = set(pages) if pages else None
        for page in pdf.pages:
            if wanted and page.page_number not in wanted:
                continue
            text = page.extract_text() or ""
            all_text.append(text)
            for raw in tables_from_page(page):
                width = max(len(r) for r in raw)
                raw = [list(r) + [None] * (width - len(r)) for r in raw]
                if looks_like_header(raw[0]):
                    header, body = normalise_header(raw[0]), raw[1:]
                else:
                    header, body = [f"Column {i + 1}" for i in range(width)], raw
                rows = []
                for r in body:
                    cells = [clean_cell(c) for c in r]
                    if any(c != "" for c in cells):
                        rows.append(cells)
                if rows:
                    result.tables.append(ExtractedTable(name, page.page_number, header, rows))
                    n_tables += 1
    text = "\n".join(all_text)
    fields = {"file": name, **extract_fields(text, patterns)}
    result.fields.append(fields)
    if not text.strip():
        result.checks.append({"file": name, "check": "text", "status": "needs OCR",
                              "detail": "No text layer: this PDF is a scan; run OCR first."})
    result.log.append({"file": name, "pages": len(all_text), "tables": n_tables,
                       "characters": len(text), "fields_found": len(fields) - 1})
    result.checks.extend(total_checks(name, result.tables, fields))
    return result


AMOUNT_WORDS = ("amount", "total", "line total", "subtotal", "net", "price", "value")


def total_checks(name: str, tables: list[ExtractedTable], fields: dict) -> list[dict]:
    """Compare the printed total with the sum of the most plausible amount column."""
    printed = fields.get("total")
    if printed is None:
        return []
    best = None
    for t in tables:
        if t.source != name:
            continue
        for j, col in enumerate(t.header):
            if not any(w in col.lower() for w in AMOUNT_WORDS):
                continue
            values = [r[j] for r in t.rows if j < len(r) and isinstance(r[j], (int, float))]
            if len(values) < 2:
                continue
            # drop a trailing row that is itself the total
            body = values[:-1] if abs(values[-1] - sum(values[:-1])) < 0.01 else values
            s = round(sum(body), 2)
            if best is None or abs(s - printed) < abs(best[0] - printed):
                best = (s, f"{t.signature} / {col} (page {t.page})")
    if best is None:
        return [{"file": name, "check": "total", "status": "no amount column",
                 "detail": f"Printed total {printed}; no numeric amount column to compare."}]
    ok = abs(best[0] - printed) < 0.01
    return [{"file": name, "check": "total", "status": "ok" if ok else "MISMATCH",
             "detail": f"Printed total {printed:,.2f} vs sum of {best[1]} = {best[0]:,.2f}"}]


def extract_folder(folder: str, patterns=DEFAULT_FIELDS, pages=None) -> ExtractionResult:
    merged = ExtractionResult()
    for fn in sorted(os.listdir(folder)):
        if not fn.lower().endswith(".pdf"):
            continue
        try:
            r = extract_pdf(os.path.join(folder, fn), patterns, pages)
        except Exception as e:  # keep going: one broken file must not stop the batch
            merged.log.append({"file": fn, "pages": 0, "tables": 0, "characters": 0, "fields_found": 0,
                               "error": f"{type(e).__name__}: {e}"})
            merged.checks.append({"file": fn, "check": "open", "status": "ERROR", "detail": str(e)})
            continue
        merged.tables.extend(r.tables)
        merged.fields.extend(r.fields)
        merged.checks.extend(r.checks)
        merged.log.extend(r.log)
    return merged


# --------------------------------------------------------------------------- excel
HEADER_FILL = PatternFill("solid", fgColor="1F3A5F")
HEADER_FONT = Font(bold=True, color="FFFFFF")


def _sheet_title(signature: str, used: set[str]) -> str:
    base = re.sub(r"[\[\]:*?/\\]", " ", signature)[:28].strip() or "Table"
    title, n = base, 2
    while title in used:
        title = f"{base[:25]} {n}"
        n += 1
    used.add(title)
    return title


def _write_sheet(ws, header: list[str], rows: list[list]):
    ws.append(header)
    for c in ws[1]:
        c.fill, c.font, c.alignment = HEADER_FILL, HEADER_FONT, Alignment(vertical="center")
    for r in rows:
        ws.append(r)
    for row in ws.iter_rows(min_row=2):
        for cell in row:
            if isinstance(cell.value, float):
                cell.number_format = "#,##0.00"
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions
    # Print setup: one page wide, landscape (also what LibreOffice uses to export a PDF).
    ws.page_setup.orientation = "landscape"
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    for i, name in enumerate(header, start=1):
        width = max([len(str(name))] + [len(str(r[i - 1])) for r in rows[:200] if i - 1 < len(r)])
        ws.column_dimensions[get_column_letter(i)].width = min(max(10, width + 2), 50)


def write_workbook(result: ExtractionResult, out_path: str):
    wb = Workbook()
    used: set[str] = set()
    # Fields
    ws = wb.active
    ws.title = "Fields"
    used.add("Fields")
    keys: list[str] = ["file"]
    for f in result.fields:
        for k in f:
            if k not in keys:
                keys.append(k)
    _write_sheet(ws, [k.replace("_", " ").title() for k in keys], [[f.get(k, "") for k in keys] for f in result.fields])
    # One sheet per table signature
    groups: "OrderedDict[str, list[ExtractedTable]]" = OrderedDict()
    for t in result.tables:
        groups.setdefault(t.signature, []).append(t)
    for signature, tables in groups.items():
        ws = wb.create_sheet(_sheet_title(signature, used))
        header = ["Source File", "Page"] + tables[0].header
        rows = [[t.source, t.page] + r for t in tables for r in t.rows]
        _write_sheet(ws, header, rows)
    # Checks and Log
    ws = wb.create_sheet("Checks")
    _write_sheet(ws, ["File", "Check", "Status", "Detail"],
                 [[c["file"], c["check"], c["status"], c["detail"]] for c in result.checks])
    ws = wb.create_sheet("Log")
    cols = ["file", "pages", "tables", "characters", "fields_found", "error"]
    _write_sheet(ws, [c.replace("_", " ").title() for c in cols], [[l.get(c, "") for c in cols] for l in result.log])
    wb.save(out_path)
    return out_path
