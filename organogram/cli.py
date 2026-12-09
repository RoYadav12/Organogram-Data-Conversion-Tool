"""Command line use:  python -m organogram.cli raw.xlsx -o Final.xlsx [--reference Previous_Final.xlsx]"""
from __future__ import annotations

import argparse
from pathlib import Path

from .pipeline import convert_file


def main(argv: list[str] | None = None) -> int:
    ap = argparse.ArgumentParser(description="Convert a raw organogram workbook into the structured Final workbook.")
    ap.add_argument("raw", help="raw .xlsx / .csv file")
    ap.add_argument("-o", "--output", default="Final.xlsx")
    ap.add_argument("--report", default=None, help="validation report path (default: <output>_validation.xlsx)")
    ap.add_argument("--reference", default=None, help="optional previously curated Final workbook")
    ap.add_argument("--map-departments", action="store_true",
                    help="first map departments from job titles into the 7 departments (the Department Mapper), then separate")
    ap.add_argument("--replace-departments", action="store_true",
                    help="with --map-departments: also replace departments that are already filled in")
    args = ap.parse_args(argv)

    raw = Path(args.raw)
    ref = Path(args.reference).read_bytes() if args.reference else None
    rules = None
    if args.map_departments:
        from departments.classifier import load_custom_rules
        rules = load_custom_rules(Path(__file__).resolve().parent.parent / "departments" / "custom_rules.csv")
    res = convert_file(raw.read_bytes(), raw.name, ref, map_departments=args.map_departments,
                       replace_departments=args.replace_departments, custom_rules=rules)
    out = Path(args.output)
    out.write_bytes(res.final_workbook())
    rep = Path(args.report) if args.report else out.with_name(out.stem + "_validation.xlsx")
    rep.write_bytes(res.report_workbook())
    rows = sum(len(d) for d in res.asm.sheets.values())
    print(f"Wrote {out} ({len(res.asm.sheets)} sheets, {rows} rows) and {rep}")
    print("Validation:", ", ".join(f"{k}: {v}" for k, v in res.summary.items()))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
