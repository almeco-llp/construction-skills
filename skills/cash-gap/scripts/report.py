"""Shared helper: read a JSON case, print a short summary, write an Excel report."""
import json
import sys
from datetime import date, timedelta

import openpyxl
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter


class CaseError(Exception):
    pass


def number(case, key, low=None, high=None, default=None):
    v = case.get(key, default)
    if v is None:
        raise CaseError(f"'{key}' is missing. Ask the user for it. Do not guess.")
    if isinstance(v, bool) or not isinstance(v, (int, float)):
        raise CaseError(f"'{key}' must be a number.")
    if low is not None and v < low or high is not None and v > high:
        raise CaseError(f"'{key}' must be between {low} and {high}.")
    return v


def day(text, key="date"):
    try:
        return date.fromisoformat(str(text))
    except ValueError:
        raise CaseError(f"'{key}' must be a date such as 2027-03-15, got {text!r}.") from None


def write(path, title, summary, sheets, note):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Summary"
    ws.append([title])
    ws["A1"].font = Font(bold=True, size=14)
    for k, v in summary.items():
        ws.append([k, v if isinstance(v, (int, float, str)) or v is None else str(v)])
        ws.cell(ws.max_row, 2).alignment = Alignment(horizontal="left", wrap_text=True, vertical="top")
        if isinstance(v, float):
            ws.cell(ws.max_row, 2).number_format = "#,##0.00"
        elif isinstance(v, int) and not isinstance(v, bool):
            ws.cell(ws.max_row, 2).number_format = "#,##0"
    ws.append([])
    ws.append([note])
    ws.merge_cells(start_row=ws.max_row, start_column=1, end_row=ws.max_row, end_column=2)
    ws.cell(ws.max_row, 1).alignment = Alignment(wrap_text=True, vertical="top")
    ws.row_dimensions[ws.max_row].height = 60
    ws.column_dimensions["A"].width, ws.column_dimensions["B"].width = 44, 56
    for name, rows in sheets.items():
        s = wb.create_sheet(name[:31])
        cols = list(dict.fromkeys(k for r in rows for k in r)) or ["Result"]
        s.append(cols)
        for r in rows:
            s.append([r.get(c) for c in cols])
        if not rows:
            s.append(["Nothing found"])
        for c in s[1]:
            c.font, c.fill = Font(bold=True, color="FFFFFF"), PatternFill("solid", fgColor="1F3A5F")
        for i, c in enumerate(cols, 1):
            width = max([len(c)] + [len(f"{r.get(c):,.2f}" if isinstance(r.get(c), float) else str(r.get(c) or "")) for r in rows[:300]])
            s.column_dimensions[get_column_letter(i)].width = min(max(width + 3, 11), 60)
        for row in s.iter_rows(min_row=1):
            for c in row:
                c.alignment = Alignment(wrap_text=True, vertical="top")
                if isinstance(c.value, float):
                    c.number_format = "#,##0.00"
                elif isinstance(c.value, date):
                    c.number_format = "yyyy-mm-dd"
        s.freeze_panes = "A2"
        s.auto_filter.ref = s.dimensions
    for s in wb:
        s.page_setup.orientation, s.page_setup.fitToWidth, s.page_setup.fitToHeight = "landscape", 1, 0
        s.sheet_properties.pageSetUpPr = openpyxl.worksheet.properties.PageSetupProperties(fitToPage=True)
    wb.save(path)


def main(run, title, note):
    args = sys.argv[1:]
    if not args or args[0] in ("-h", "--help"):
        print(f"{title}\nUse: python {sys.argv[0]} case.json [report.xlsx]")
        return 2
    try:
        with open(args[0], encoding="utf-8") as f:
            case = json.load(f)
        summary, sheets = run(case)
    except (CaseError, OSError, json.JSONDecodeError) as exc:
        print(f"STOPPED: {exc}")
        return 1
    print(json.dumps(summary, indent=2, ensure_ascii=False, default=str))
    out = args[1] if len(args) > 1 else "report.xlsx"
    write(out, title, summary, sheets, note)
    print(f"Report: {out}")
    return 0
