"""what changed between two revisions of a bill of quantities."""
from dataclasses import asdict

from . import boqdiff
from .kit import InputError, Output

TITLE = "BOQ revision check"
NOTE = "Rule-based comparison of two tables."
FILES = [("oldFile", "Old revision", True, False), ("newFile", "New revision", True, False)]


def run(files, params):
    a, ma = boqdiff.read_boq(*files["oldFile"], params.get("oldSheet") or None)
    b, mb = boqdiff.read_boq(*files["newFile"], params.get("newSheet") or None)
    if max(len(a), len(b)) > 5000:
        raise InputError("More than 5,000 rows in one file. Split the bill by section.")
    res = boqdiff.compare(a, b, qty_tolerance_pct=float(params.get("quantityTolerancePercent") or 0))
    meta = {"old": ma, "new": mb}
    report = boqdiff.to_xlsx(res, meta, "ru" if params.get("language") == "ru" else "en")
    return Output({**res.summary, "old_file": ma["file"], "new_file": mb["file"]}, [asdict(f) for f in res.findings], {}, report)
