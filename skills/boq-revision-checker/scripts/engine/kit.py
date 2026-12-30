"""Shared runtime of the ALMECO agents: files in, charge once per result, tables and Excel report out."""
from __future__ import annotations

import datetime as dt
import io
import re
from dataclasses import dataclass, field
from pathlib import PurePosixPath
from typing import Any

import openpyxl
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.properties import PageSetupProperties

from .boqdiff import InputError, _grid, _norm, to_number  # noqa: F401  (re-exported for the agents)

MAX_BYTES = 20 * 1024 * 1024
SEVERITY = {"high": 0, "medium": 1, "low": 2}
FILL = {"high": "F8D7DA", "medium": "FFF3CD", "low": "E7F1FF"}


@dataclass
class Output:
    summary: dict
    findings: list[dict]
    tables: dict[str, list[dict]] = field(default_factory=dict)  # extra report sheets
    report: bytes | None = None


def finding(severity: str, type_: str, message: str, **extra: Any) -> dict:
    return {"severity": severity, "type": type_, "message": message, **extra}


def order(findings: list[dict]) -> list[dict]:
    return sorted(findings, key=lambda f: SEVERITY[f["severity"]])


def map_header(cells: list[Any], headers: dict[str, list[str]]) -> dict[str, int]:
    """Best column for each field; a column is used once."""
    hits = []
    for idx, cell in enumerate(cells):
        text = _norm(cell)
        if not text or len(text) > 60:
            continue
        for key, words in headers.items():
            for rank, word in enumerate(words):
                score = 300 - rank if text == word else 200 - rank if text.startswith(word + " ") else \
                    100 - rank if f" {word} " in f" {text} " else 0
                if score:
                    hits.append((score, -idx, key))
    out: dict[str, int] = {}
    for _, neg, key in sorted(hits, reverse=True):
        if key not in out and -neg not in out.values():
            out[key] = -neg
    return out


def read_table(data: bytes, filename: str, headers: dict[str, list[str]], required: tuple[str, ...]) -> tuple[list[dict], dict]:
    """Find the header row on any sheet and return the rows below it as dictionaries."""
    best = None
    for title, grid in _grid(data, filename):
        for i, cells in enumerate(grid[:40]):
            cols = map_header(cells, headers)
            if all(k in cols for k in required):
                size = len(grid) - i
                if best is None or size > best[0]:
                    best = (size, title, i, cols, grid)
                break
    if best is None:
        raise InputError(f"{filename}: no header row with these columns was found: {', '.join(required)}.")
    _, title, head, cols, grid = best
    rows = []
    for n, r in enumerate(grid[head + 1:], start=head + 2):
        row = {k: (r[i] if i < len(r) else None) for k, i in cols.items()}
        if any(v not in (None, "") for v in row.values()):
            rows.append({"line": n, **row})
    if not rows:
        raise InputError(f"{filename}: the table is empty.")
    return rows, {"file": filename, "sheet": title, "header_row": head + 1, "rows": len(rows), "columns": sorted(cols)}


def to_date(value: Any, day_first: bool = True) -> dt.date | None:
    if isinstance(value, dt.datetime):
        return value.date()
    if isinstance(value, dt.date):
        return value
    s = str(value or "").strip()
    s = re.sub(r"^(mon|tue|wed|thu|fri|sat|sun|пн|вт|ср|чт|пт|сб|вс)[a-zа-я]*\.?,?\s+", "", s, flags=re.I)
    m = re.match(r"(\d{4})[-/.](\d{1,2})[-/.](\d{1,2})", s)
    if m:
        y, mo, d = map(int, m.groups())
    else:
        m = re.match(r"(\d{1,2})[-/.](\d{1,2})[-/.](\d{2,4})", s)
        if not m:
            return None
        a, b, y = map(int, m.groups())
        d, mo = (a, b) if day_first else (b, a)
        y += 2000 if y < 100 else 0
    try:
        return dt.date(y, mo, d)
    except ValueError:
        return None


def _cell(value: Any) -> Any:
    if isinstance(value, (dt.date, dt.datetime)):
        return value.isoformat()
    if isinstance(value, (list, tuple, dict)):
        value = "; ".join(f"{k}: {v}" for k, v in value.items()) if isinstance(value, dict) else ", ".join(map(str, value))
    if isinstance(value, str):
        value = re.sub(r"[\x00-\x08\x0b\x0c\x0e-\x1f]", "", value)[:32000]
        return "'" + value if value[:1] in "=+-@" else value  # no live formulas from input files
    return value


def build_report(title: str, note: str, out: Output) -> bytes:
    wb = openpyxl.Workbook()
    s = wb.active
    s.title = "Summary"
    s.append([title])
    s["A1"].font = Font(name="Calibri", bold=True, size=14)
    for k, v in out.summary.items():
        s.append([k.replace("_", " ").capitalize(), _cell(v)])
        s.cell(s.max_row, 2).alignment = Alignment(horizontal="left", vertical="top", wrap_text=True)
        if isinstance(v, float):
            s.cell(s.max_row, 2).number_format = "#,##0.00"
    s.append([])
    s.append([note])
    s.merge_cells(start_row=s.max_row, start_column=1, end_row=s.max_row, end_column=2)
    s.cell(s.max_row, 1).alignment = Alignment(wrap_text=True, vertical="top")
    s.row_dimensions[s.max_row].height = 48
    s.column_dimensions["A"].width, s.column_dimensions["B"].width = 34, 64
    s.page_setup.fitToWidth, s.page_setup.fitToHeight = 1, 0
    s.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)
    for name, rows in {"Findings": out.findings, **out.tables}.items():
        ws = wb.create_sheet(name[:31])
        cols = list(dict.fromkeys(k for r in rows for k in r)) or ["result"]
        ws.append([c.replace("_", " ").capitalize() for c in cols])
        for r in rows:
            ws.append([_cell(r.get(c)) for c in cols])
            if r.get("severity") in FILL:
                ws.cell(ws.max_row, cols.index("severity") + 1).fill = PatternFill("solid", fgColor=FILL[r["severity"]])
        if not rows:
            ws.append(["Nothing found"])
        for c in ws[1]:
            c.font = Font(name="Calibri", bold=True, color="FFFFFF")
            c.fill = PatternFill("solid", fgColor="1F3A5F")
        for i, c in enumerate(cols, 1):
            longest = max([len(str(c))] + [len(str(r.get(c) if r.get(c) is not None else "")) for r in rows[:300]])
            ws.column_dimensions[get_column_letter(i)].width = min(max(longest + 3, 10), 56)
        for row in ws.iter_rows():
            for c in row:
                c.alignment = Alignment(wrap_text=True, vertical="top")
                if isinstance(c.value, float):
                    c.number_format = "#,##0.00"
        ws.freeze_panes = "A2"
        ws.auto_filter.ref = ws.dimensions
        ws.page_setup.orientation = "landscape"
        ws.page_setup.fitToWidth, ws.page_setup.fitToHeight = 1, 0
        ws.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()
