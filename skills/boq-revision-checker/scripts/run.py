"""Compares two revisions of a bill of quantities and shows what changed in quantity, unit, rate and scope. Runs on your own computer or in the assistant's workspace. No internet access, no AI model.

  python run.py oldFile=RevA.xlsx newFile=RevB.xlsx -o report.xlsx
  python run.py --example        run the sample files in the examples folder

Needs Python 3.10 or newer and openpyxl. PDF files also need pypdf.
"""
import json, pathlib, sys
HERE = pathlib.Path(__file__).resolve().parent
sys.path.insert(0, str(HERE))
from engine import boq_revision_checker as tool, kit

EXAMPLE = [('oldFile', 'BOQ rev A.xlsx'), ('newFile', 'BOQ rev B.xlsx')]


def value(v):
    try:
        return json.loads(v)
    except ValueError:
        return v


def main(argv):
    keys = {k: (need, many) for k, _, need, many in tool.FILES}
    if not argv or argv[0] in ("-h", "--help"):
        print(__doc__)
        for k, label, need, many in tool.FILES:
            print(f"  {k}=<path>   {label}" + ("" if need else " (optional)") + (", repeat for each file" if many else ""))
        return 0
    out, files, params, i = "report.xlsx", {}, {}, 0
    if argv[0] == "--example":
        argv = [f"{k}={HERE.parent / 'examples' / n}" for k, n in EXAMPLE] + argv[1:]
    while i < len(argv):
        if argv[i] in ("-o", "--set"):
            if i + 1 == len(argv):
                print("A value is missing after", argv[i]); return 2
            if argv[i] == "-o":
                out = argv[i + 1]
            else:
                k, _, v = argv[i + 1].partition("="); params[k] = value(v)
            i += 2; continue
        k, sep, path = argv[i].partition("="); i += 1
        if not sep or k not in keys:
            print("Unknown argument:", k, "| Files:", ", ".join(keys)); return 2
        p = pathlib.Path(path)
        if not p.is_file():
            print("File not found:", path); return 2
        if keys[k][1]:
            files.setdefault(k, []).append((p.read_bytes(), p.name))
        else:
            files[k] = (p.read_bytes(), p.name)
    missing = [k for k, (need, _) in keys.items() if need and k not in files]
    if missing:
        print("Missing file:", ", ".join(missing)); return 2
    try:
        res = tool.run(files, params)
    except kit.InputError as e:
        print("Cannot read the input:", e); return 1
    pathlib.Path(out).write_bytes(res.report or kit.build_report(tool.TITLE, tool.NOTE, res))
    print(json.dumps(res.summary, ensure_ascii=False, indent=1, default=str))
    for f in res.findings[:60]:
        rest = "; ".join(f"{k}: {str(v)[:160]}" for k, v in f.items() if k not in ("severity", "type", "message") and v not in (None, "", []))
        print(f"[{f['severity']}] {f['type']}: {f['message']}" + (f" ({rest})" if rest else ""))
    if len(res.findings) > 60:
        print("... and", len(res.findings) - 60, "more in", out)
    print("Report:", out)
    return 0


if __name__ == "__main__":
    sys.exit(main(sys.argv[1:]))
