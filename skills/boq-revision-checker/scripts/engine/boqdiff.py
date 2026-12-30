"""Deterministic comparison of two revisions of a bill of quantities.

No language model is used: the same two files always give the same answer.
Works with Russian and English headers in .xlsx and .csv files.
"""
from __future__ import annotations

import csv
import io
import re
from dataclasses import dataclass, field, asdict
from typing import Any

import openpyxl
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

try:
    from rapidfuzz import fuzz
    from rapidfuzz.distance import Levenshtein
except ImportError:
    from .textmatch import Levenshtein, fuzz

HEADERS = {
    "code": ["шифр", "код", "code", "item code", "ref", "обоснование", "артикул", "item no", "item ref"],
    "name": ["наименование", "описание", "description", "work item", "name", "item description", "вид работ"],
    "unit": ["ед изм", "ед", "единица", "единица измерения", "unit", "uom", "units"],
    "qty": ["кол во", "количество", "объем", "qty", "quantity", "объем работ"],
    "price": ["цена", "цена за ед", "расценка", "rate", "unit price", "unit rate", "price", "стоимость единицы"],
    "total": ["сумма", "стоимость", "всего", "amount", "total", "общая стоимость", "итого"],
}

# unit -> (dimension, factor to the base unit)
UNITS = {
    "м": ("length", 1), "m": ("length", 1), "пм": ("length", 1), "мп": ("length", 1), "lm": ("length", 1),
    "км": ("length", 1000), "km": ("length", 1000), "мм": ("length", 0.001), "mm": ("length", 0.001),
    "м2": ("area", 1), "m2": ("area", 1), "sqm": ("area", 1), "квм": ("area", 1),
    "га": ("area", 10000), "ha": ("area", 10000), "100м2": ("area", 100), "100m2": ("area", 100),
    "м3": ("volume", 1), "m3": ("volume", 1), "cum": ("volume", 1), "кубм": ("volume", 1),
    "100м3": ("volume", 100), "1000м3": ("volume", 1000), "100m3": ("volume", 100), "1000m3": ("volume", 1000),
    "л": ("volume", 0.001), "l": ("volume", 0.001),
    "кг": ("mass", 1), "kg": ("mass", 1), "т": ("mass", 1000), "t": ("mass", 1000), "тн": ("mass", 1000),
    "ton": ("mass", 1000), "tonne": ("mass", 1000), "г": ("mass", 0.001),
    "шт": ("count", 1), "pcs": ("count", 1), "pc": ("count", 1), "ea": ("count", 1), "nr": ("count", 1),
    "no": ("count", 1), "компл": ("set", 1), "комплект": ("set", 1), "к-т": ("set", 1), "set": ("set", 1),
}
TOTAL_WORDS = re.compile(r"^\s*(итого|всего|в том числе|total|subtotal|sub-total|grand total|ндс|vat)\b", re.I)


class InputError(ValueError):
    """The file cannot be compared; the message is safe to show to the user."""


@dataclass
class Row:
    line: int
    code: str
    name: str
    unit: str
    qty: float | None
    price: float | None
    total: float | None


@dataclass
class Finding:
    type: str
    severity: str
    message: str
    code: str = ""
    name: str = ""
    old_line: int | None = None
    new_line: int | None = None
    old: Any = None
    new: Any = None
    cost_effect: float | None = None
    match: float | None = None


@dataclass
class Result:
    summary: dict = field(default_factory=dict)
    findings: list[Finding] = field(default_factory=list)

    def as_dict(self) -> dict:
        return {"summary": self.summary, "findings": [asdict(f) for f in self.findings]}


def _norm(text: Any) -> str:
    text = str(text if text is not None else "").lower().replace("ё", "е")
    text = text.replace("²", "2").replace("³", "3")
    text = re.sub(r"[^\w\s]", " ", text, flags=re.U)
    return re.sub(r"\s+", " ", text).strip()


def norm_unit(text: Any) -> str:
    return re.sub(r"[\s.,/^]", "", str(text or "").lower().replace("²", "2").replace("³", "3"))


def to_number(value: Any) -> float | None:
    """Read 1 234,56 / 1,234.56 / 1.234,56 without guessing silently."""
    if value is None or isinstance(value, bool):
        return None
    if isinstance(value, (int, float)):
        return float(value)
    s = re.sub(r"[\s\u00a0\u202f']", "", str(value))
    s = re.sub(r"(тг|тенге|kzt|usd|eur|₸|\$|€)\.?$", "", s, flags=re.I)
    if not re.fullmatch(r"-?[\d.,]+", s or ""):
        return None
    if "," in s and "." in s:
        s = s.replace(",", "") if s.rfind(".") > s.rfind(",") else s.replace(".", "").replace(",", ".")
    elif "," in s:
        s = s.replace(",", ".") if s.count(",") == 1 else s.replace(",", "")
    elif s.count(".") > 1:
        s = s.replace(".", "")
    try:
        return float(s)
    except ValueError:
        return None


def _map_header(cells: list[Any]) -> dict[str, int]:
    found: dict[str, tuple[int, int]] = {}
    for idx, cell in enumerate(cells):
        text = _norm(cell)
        if not text or len(text) > 60:
            continue
        for key, words in HEADERS.items():
            for word in words:
                score = 3 if text == word else 2 if text.startswith(word + " ") else 0
                if score and score > found.get(key, (0, 0))[0]:
                    found[key] = (score, idx)
    used: dict[int, tuple[int, str]] = {}
    for key, (score, idx) in found.items():
        if idx not in used or score > used[idx][0]:
            used[idx] = (score, key)
    return {key: idx for idx, (_, key) in used.items()}


def _grid(data: bytes, filename: str) -> list[tuple[str, list[list[Any]]]]:
    if data[:2] == b"PK":
        try:
            wb = openpyxl.load_workbook(io.BytesIO(data), data_only=True, read_only=True)
        except Exception as exc:
            raise InputError(f"{filename}: the workbook cannot be opened ({type(exc).__name__}).") from exc
        return [(ws.title, [list(r) for r in ws.iter_rows(values_only=True)]) for ws in wb.worksheets]
    if data[:4] == b"\xd0\xcf\x11\xe0":
        raise InputError(f"{filename}: old .xls format or a password-protected file. Save it as .xlsx.")
    if data[:4] == b"%PDF":
        raise InputError(f"{filename}: PDF is not supported. Export the table to .xlsx or .csv.")
    for enc in ("utf-8-sig", "cp1251"):
        try:
            text = data.decode(enc)
            break
        except UnicodeDecodeError:
            continue
    else:
        raise InputError(f"{filename}: text encoding is not recognised.")
    first = "\n".join(text.splitlines()[:20])
    delim = max(";\t,", key=first.count)
    return [("csv", [r for r in csv.reader(io.StringIO(text), delimiter=delim)])]


def read_boq(data: bytes, filename: str, sheet: str | None = None) -> tuple[list[Row], dict]:
    best: tuple[int, str, int, dict, list] | None = None
    for title, grid in _grid(data, filename):
        if sheet and title != sheet:
            continue
        for i, cells in enumerate(grid[:40]):
            cols = _map_header(cells)
            if "name" in cols and "qty" in cols:
                body = sum(1 for r in grid[i + 1:] if len(r) > cols["qty"] and to_number(r[cols["qty"]]) is not None)
                if best is None or body > best[0]:
                    best = (body, title, i, cols, grid)
                break
    if best is None:
        raise InputError(f"{filename}: no header row with a description and a quantity column was found.")
    _, title, head, cols, grid = best
    rows, skipped = [], 0

    def cell(r: list[Any], key: str) -> Any:
        i = cols.get(key)
        return r[i] if i is not None and i < len(r) else None

    for i, r in enumerate(grid[head + 1:], start=head + 2):
        name = str(cell(r, "name") or "").strip()
        qty = to_number(cell(r, "qty"))
        if not name or TOTAL_WORDS.match(name) or re.fullmatch(r"\d{1,2}", name):
            continue  # totals and the "1 2 3 4" row under the header
        raw_qty = cell(r, "qty")
        if qty is None and to_number(cell(r, "total")) is None and raw_qty in (None, ""):
            continue  # section heading
        if qty is None:
            skipped += 1
        rows.append(Row(i, str(cell(r, "code") or "").strip(), name, str(cell(r, "unit") or "").strip(),
                        qty, to_number(cell(r, "price")), to_number(cell(r, "total"))))
    if not rows:
        raise InputError(f"{filename}: the table has a header but no priced or measured rows.")
    return rows, {"file": filename, "sheet": title, "header_row": head + 1, "rows": len(rows),
                  "unreadable_quantities": skipped, "columns": sorted(cols)}


def _numbers(text: str) -> list[str]:
    return sorted(re.findall(r"\d+(?:[.,]\d+)?", text.replace(",", ".")))


def _similarity(a: Row, b: Row) -> float:
    """Text similarity, cut hard when grades or sizes differ (C25 vs C30, d12 vs d16)."""
    na, nb = _norm(a.name), _norm(b.name)
    score = max(fuzz.token_sort_ratio(na, nb), 100 * Levenshtein.normalized_similarity(na, nb))
    if _numbers(a.name) != _numbers(b.name):
        score = min(score, 100) - 12
    ua, ub = UNITS.get(norm_unit(a.unit)), UNITS.get(norm_unit(b.unit))
    if ua and ub and ua[0] != ub[0]:
        score -= 6
    return max(score, 0)


def _match(old: list[Row], new: list[Row], threshold: float) -> tuple[list[tuple[Row, Row, float]], list[Row], list[Row]]:
    pairs, used_new, used_old = [], set(), set()

    def take(i: int, j: int, s: float) -> None:
        used_old.add(i); used_new.add(j); pairs.append((old[i], new[j], s))

    # 1. same code and close text; 2. identical text; 3. best remaining text
    exact: dict[tuple[str, str], list[int]] = {}
    for j, r in enumerate(new):
        exact.setdefault((_norm(r.code), _norm(r.name)), []).append(j)
    for i, r in enumerate(old):
        for j in exact.get((_norm(r.code), _norm(r.name)), []):
            if j not in used_new:
                take(i, j, 100.0)
                break
    cand = []
    for i, a in enumerate(old):
        if i in used_old:
            continue
        for j, b in enumerate(new):
            if j in used_new:
                continue
            s = _similarity(a, b)
            ca, cb = _norm(a.code), _norm(b.code)
            same_code = bool(ca) and ca == cb
            if ca and cb and ca != cb and _numbers(a.name) != _numbers(b.name):
                continue  # other code and other size: report as removed + added, not as one changed item
            if (same_code and s >= 45) or s >= threshold:
                cand.append((s + (25 if same_code else 0), -abs(i - j), i, j, s))
    for _, _, i, j, s in sorted(cand, reverse=True):
        if i not in used_old and j not in used_new:
            take(i, j, round(s, 1))
    return (sorted(pairs, key=lambda p: p[1].line), [r for i, r in enumerate(old) if i not in used_old],
            [r for j, r in enumerate(new) if j not in used_new])


def _close(a: float | None, b: float | None, rel: float = 1e-6) -> bool:
    if a is None or b is None:
        return a is b
    return abs(a - b) <= max(rel * max(abs(a), abs(b)), 1e-9)


def _amount(r: Row) -> float | None:
    if r.total is not None:
        return r.total
    return r.qty * r.price if r.qty is not None and r.price is not None else None


def _row_checks(rows: list[Row], out: list[Finding]) -> None:
    seen: dict[tuple[str, str, str], Row] = {}
    for r in rows:
        if r.qty is None:
            out.append(Finding("unreadable_quantity", "high", "Quantity is not a number and was not compared.",
                               r.code, r.name, None, r.line))
        elif r.qty <= 0:
            out.append(Finding("non_positive_quantity", "medium", "Quantity is zero or negative.",
                               r.code, r.name, None, r.line, None, r.qty))
        if r.qty is not None and r.price is not None and r.total is not None:
            calc = r.qty * r.price
            if abs(calc - r.total) > max(1.0, abs(calc) * 0.001):
                out.append(Finding("arithmetic_error", "high", "Quantity × rate does not equal the stated amount.",
                                   r.code, r.name, None, r.line, round(calc, 2), r.total, round(r.total - calc, 2)))
        key = (_norm(r.code), _norm(r.name), norm_unit(r.unit))
        if key in seen:
            out.append(Finding("possible_duplicate", "medium", f"Same item already appears in line {seen[key].line}.",
                               r.code, r.name, seen[key].line, r.line))
        else:
            seen[key] = r


def compare(old_rows: list[Row], new_rows: list[Row], *, qty_tolerance_pct: float = 0.0,
            threshold: float = 82.0) -> Result:
    out: list[Finding] = []
    pairs, removed, added = _match(old_rows, new_rows, threshold)
    tol = max(qty_tolerance_pct, 0) / 100
    for a, b, s in pairs:
        base = dict(code=b.code or a.code, name=b.name, old_line=a.line, new_line=b.line, match=s)
        before, after = _amount(a), _amount(b)
        effect = round(after - before, 2) if before is not None and after is not None else None
        if _norm(a.name) != _norm(b.name):
            numbers = _numbers(a.name) != _numbers(b.name)
            out.append(Finding("specification_changed" if numbers else "wording_changed", "high" if numbers else "low",
                               "Grade, size or another number in the description changed." if numbers
                               else "Description was reworded. Check that the scope is the same.",
                               old=a.name, new=b.name, cost_effect=effect if numbers else None, **base))
        factor = 1.0
        if norm_unit(a.unit) != norm_unit(b.unit):
            ua, ub = UNITS.get(norm_unit(a.unit)), UNITS.get(norm_unit(b.unit))
            if ua and ub and ua == ub:
                pass  # same unit, other spelling
            elif ua and ub and ua[0] == ub[0]:
                factor = ub[1] / ua[1]
                same = a.qty is not None and b.qty is not None and _close(a.qty, b.qty * factor, 1e-3)
                out.append(Finding("unit_rescaled", "low" if same else "high",
                                   "Unit scale changed; the converted quantity is the same." if same
                                   else "Unit scale changed and the converted quantity differs.",
                                   old=f"{a.qty:g} {a.unit}" if a.qty is not None else a.unit,
                                   new=f"{b.qty:g} {b.unit}" if b.qty is not None else b.unit, **base))
            else:
                factor = 0.0
                out.append(Finding("unit_changed", "high", "Units are not comparable. Quantities need a manual check.",
                                   old=f"{a.qty:g} {a.unit}" if a.qty is not None else a.unit,
                                   new=f"{b.qty:g} {b.unit}" if b.qty is not None else b.unit, **base))
        if factor and a.qty is not None and b.qty is not None:
            nb = b.qty * factor
            if abs(nb - a.qty) > max(abs(a.qty) * max(tol, 1e-6 if factor == 1 else 1e-3), 1e-9):
                pct = (nb - a.qty) / a.qty * 100 if a.qty else None
                sev = "high" if pct is None or abs(pct) >= 10 else "medium"
                price = b.price if b.price is not None else a.price
                out.append(Finding("quantity_changed", sev,
                                   f"Quantity changed by {pct:+.1f}%." if pct is not None else "Quantity was zero before.",
                                   old=a.qty, new=b.qty,
                                   cost_effect=round((b.qty - a.qty / factor) * price, 2) if price is not None else None,
                                   **base))
        if a.price is not None and b.price is not None and factor:
            pa = a.price * factor
            if not _close(pa, b.price, 1e-3 if factor != 1 else 1e-6):
                pct = (b.price - pa) / pa * 100 if pa else None
                out.append(Finding("rate_changed", "high" if pct is None or abs(pct) >= 10 else "medium",
                                   f"Rate changed by {pct:+.1f}%." if pct is not None else "Rate was zero before.",
                                   old=a.price, new=b.price,
                                   cost_effect=round((b.price - pa) * (a.qty / factor), 2) if a.qty is not None else None,
                                   **base))
        elif a.price is not None and b.price is None:
            out.append(Finding("rate_missing", "high", "The new revision has no rate for this item.", old=a.price, **base))
    for r in removed:
        amt = _amount(r)
        out.append(Finding("item_removed", "high", "Item is missing from the new revision.", r.code, r.name, r.line, None,
                           r.qty, None, round(-amt, 2) if amt is not None else None))
    for r in added:
        amt = _amount(r)
        out.append(Finding("item_added", "high", "Item is new. Check that it was priced and approved.", r.code, r.name,
                           None, r.line, None, r.qty, round(amt, 2) if amt is not None else None))
    _row_checks(new_rows, out)
    order = {"high": 0, "medium": 1, "low": 2}
    out.sort(key=lambda f: (order[f.severity], f.new_line or f.old_line or 0))
    ta = [_amount(r) for r in old_rows]
    tb = [_amount(r) for r in new_rows]
    counts: dict[str, int] = {}
    for f in out:
        counts[f.type] = counts.get(f.type, 0) + 1
    old_sum = round(sum(x for x in ta if x is not None), 2) if any(x is not None for x in ta) else None
    new_sum = round(sum(x for x in tb if x is not None), 2) if any(x is not None for x in tb) else None
    return Result({"matched": len(pairs), "added": len(added), "removed": len(removed), "findings": len(out),
                   "high": sum(f.severity == "high" for f in out), "by_type": counts,
                   "old_amount": old_sum, "new_amount": new_sum,
                   "amount_change": round(new_sum - old_sum, 2) if old_sum is not None and new_sum is not None else None,
                   "rows_without_amount": sum(x is None for x in tb)}, out)


LABELS = {
    "en": {"title": "BOQ revision check", "f": "Findings", "s": "Summary",
           "cols": ["No", "Severity", "Type", "Code", "Item", "Old line", "New line", "Old", "New", "Cost effect", "What to check"]},
    "ru": {"title": "Сверка редакций ведомости", "f": "Замечания", "s": "Сводка",
           "cols": ["№", "Важность", "Тип", "Шифр", "Позиция", "Строка было", "Строка стало", "Было", "Стало", "Влияние на сумму", "Что проверить"]},
}
RU_TYPE = {
    "item_removed": "Позиция исчезла", "item_added": "Новая позиция", "quantity_changed": "Изменён объём",
    "rate_changed": "Изменена цена", "rate_missing": "Нет цены", "unit_changed": "Единицы несопоставимы",
    "unit_rescaled": "Изменён масштаб единицы", "specification_changed": "Изменена марка или размер",
    "wording_changed": "Изменён текст", "arithmetic_error": "Ошибка умножения",
    "possible_duplicate": "Возможный дубль", "unreadable_quantity": "Объём не читается",
    "non_positive_quantity": "Нулевой или отрицательный объём"}
RU_MSG = {
    "item_removed": "Позиции нет в новой редакции. Подтвердить исключение.", "item_added": "Проверить, что позиция согласована и оценена.",
    "quantity_changed": "Подтвердить новый объём по чертежам.", "rate_changed": "Запросить основание для новой цены.",
    "rate_missing": "В новой редакции цена не указана.", "unit_changed": "Пересчитать вручную: единицы разной природы.",
    "unit_rescaled": "Сверить пересчёт единиц.", "specification_changed": "Проверить марку, класс или размер.",
    "wording_changed": "Убедиться, что состав работ тот же.", "arithmetic_error": "Объём × цена не равно сумме в строке.",
    "possible_duplicate": "Такая позиция уже есть выше.", "unreadable_quantity": "Объём не число, строка не сравнивалась.",
    "non_positive_quantity": "Проверить знак и значение объёма."}
RU_SEV = {"high": "высокая", "medium": "средняя", "low": "низкая"}


def _safe(value: Any) -> Any:
    """Stop spreadsheet formulas that came from the input files."""
    return "'" + value if isinstance(value, str) and value[:1] in "=+-@" else value


def to_xlsx(result: Result, meta: dict, lang: str = "en") -> bytes:
    lab, ru = LABELS["ru" if lang == "ru" else "en"], lang == "ru"
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = lab["f"]
    ws.append(lab["cols"])
    fills = {"high": "F8D7DA", "medium": "FFF3CD", "low": "E7F1FF"}
    for n, f in enumerate(result.findings, 1):
        ws.append([n, RU_SEV[f.severity] if ru else f.severity, RU_TYPE[f.type] if ru else f.type.replace("_", " "),
                   _safe(f.code), _safe(f.name), f.old_line, f.new_line, _safe(f.old), _safe(f.new), f.cost_effect,
                   RU_MSG[f.type] if ru else f.message])
        ws.cell(ws.max_row, 2).fill = PatternFill("solid", fgColor=fills[f.severity])
    for c in ws[1]:
        c.font = Font(name="Calibri", bold=True, color="FFFFFF")
        c.fill = PatternFill("solid", fgColor="1F3A5F")
    for i, w in enumerate([5, 13, 26, 14, 46, 10, 10, 24, 24, 18, 46], 1):
        ws.column_dimensions[get_column_letter(i)].width = w
    for row in ws.iter_rows(min_row=1):
        for c in row:
            c.alignment = Alignment(wrap_text=True, vertical="top")
    for row in ws.iter_rows(min_row=2, min_col=8, max_col=9):
        for c in row:
            c.alignment = Alignment(horizontal="left", wrap_text=True, vertical="top")
            c.number_format = "#,##0.##" if isinstance(c.value, float) and c.value % 1 else "#,##0"
    for row in ws.iter_rows(min_row=2, min_col=10, max_col=10):
        row[0].number_format = '#,##0.00;[Red]-#,##0.00'
    ws.freeze_panes = "A2"
    ws.page_setup.orientation = "landscape"
    ws.page_setup.fitToWidth, ws.page_setup.fitToHeight = 1, 0
    ws.sheet_properties.pageSetUpPr = openpyxl.worksheet.properties.PageSetupProperties(fitToPage=True)
    ws.auto_filter.ref = ws.dimensions
    s = wb.create_sheet(lab["s"], 0)
    k = result.summary
    lines = [(lab["title"], None),
             ("Старая редакция" if ru else "Old revision", f"{meta['old']['file']} / {meta['old']['sheet']}, {'строк' if ru else 'rows'}: {meta['old']['rows']}"),
             ("Новая редакция" if ru else "New revision", f"{meta['new']['file']} / {meta['new']['sheet']}, {'строк' if ru else 'rows'}: {meta['new']['rows']}"),
             ("Сопоставлено позиций" if ru else "Matched items", k["matched"]), ("Добавлено" if ru else "Added", k["added"]),
             ("Удалено" if ru else "Removed", k["removed"]), ("Замечаний" if ru else "Findings", k["findings"]),
             ("Из них важных" if ru else "High severity", k["high"]),
             ("Сумма, было" if ru else "Old amount", k["old_amount"]), ("Сумма, стало" if ru else "New amount", k["new_amount"]),
             ("Изменение суммы" if ru else "Amount change", k["amount_change"]),
             ("Строк без суммы" if ru else "Rows without amount", k["rows_without_amount"]),
             (None, None),
             ("Автоматическая сверка без ИИ-модели. Не проверяет чертежи, нормы и рыночные цены. Решение принимает инженер." if ru else
              "Automated rule-based check. It does not verify drawings, codes or market prices. An engineer makes the decision.", None)]
    for line in lines:
        s.append([_safe(x) for x in line])
    s["A1"].font = Font(name="Calibri", bold=True, size=14)
    s.page_setup.fitToWidth, s.page_setup.fitToHeight = 1, 0
    s.sheet_properties.pageSetUpPr = openpyxl.worksheet.properties.PageSetupProperties(fitToPage=True)
    s.column_dimensions["A"].width = 34
    s.column_dimensions["B"].width = 60
    for r in (9, 10, 11):
        s.cell(r, 2).number_format = "#,##0.00"
    for r in range(2, 13):
        s.cell(r, 2).alignment = Alignment(horizontal="left", wrap_text=True)
    s.merge_cells("A14:B14")
    s["A14"].alignment = Alignment(wrap_text=True, vertical="top")
    s.row_dimensions[14].height = 34
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


def run(old: bytes, new: bytes, old_name: str = "old", new_name: str = "new", *, qty_tolerance_pct: float = 0.0,
        lang: str = "en", old_sheet: str | None = None, new_sheet: str | None = None) -> tuple[Result, dict, bytes]:
    a, ma = read_boq(old, old_name, old_sheet)
    b, mb = read_boq(new, new_name, new_sheet)
    res = compare(a, b, qty_tolerance_pct=qty_tolerance_pct)
    meta = {"old": ma, "new": mb}
    return res, meta, to_xlsx(res, meta, lang)
