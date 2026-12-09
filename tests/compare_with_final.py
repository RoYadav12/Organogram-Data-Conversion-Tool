"""Regenerate the Vertiv Final from the raw CSV and compare it with the reference Final workbook.

Run:  python tests/compare_with_final.py [--reference]
Without --reference the tool works from the raw file only (the real test of the rules).
"""
from __future__ import annotations

import io
import sys
from pathlib import Path

import openpyxl

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))

from organogram import convert_file                      # noqa: E402
from organogram.cleaning import fix_mojibake, norm_key    # noqa: E402

RAW = ROOT / "samples" / "Vertiv_Raw_Data.csv"
FINAL = ROOT / "samples" / "Vertiv_Final_Reference.xlsx"
COLS = ["Name", "Phone", "Email", "Designation", "Department", "Location", "ReportsToName", "PhotoUrl",
        "DetailifAny", "PersonaUserId", "LinkedinUrl"]
DERIVABLE = ["Name", "Phone", "Email", "Designation", "Department", "Location", "DetailifAny", "PersonaUserId", "LinkedinUrl"]


def read_book(data: bytes) -> dict[str, list[dict]]:
    wb = openpyxl.load_workbook(io.BytesIO(data), data_only=True)
    out = {}
    for ws in wb.worksheets:
        head = [c.value for c in ws[1]]
        rows = []
        for r in ws.iter_rows(min_row=2, values_only=True):
            if r[0] in (None, ""):
                continue
            rows.append({h: ("" if v is None else str(v)) for h, v in zip(head, r)})
        out[ws.title] = rows
    return out


def key(r):
    return norm_key(r["Name"]), r["LinkedinUrl"].strip().lower().split("?")[0].rstrip("/")


def main() -> int:
    use_ref = "--reference" in sys.argv
    ref_bytes = FINAL.read_bytes() if use_ref else None
    res = convert_file(RAW.read_bytes(), RAW.name, ref_bytes)
    got = read_book(res.final_workbook())
    exp = read_book(FINAL.read_bytes())
    print(f"mode: {'WITH reference workbook' if use_ref else 'raw file only'}")
    print(f"sheets expected: {list(exp)}")
    print(f"sheets produced: {list(got)}\n")
    ok_all = True
    print(f"{'sheet':24}{'exp':>5}{'got':>5}{'same people':>13}{'only exp':>10}{'only got':>10}{'order ok':>10}{'field diffs':>13}")
    detail = []
    for sh in exp:
        e, g = exp[sh], got.get(sh, [])
        ek = [key(r) for r in e]; gk = [key(r) for r in g]
        both = [k for k in ek if k in set(gk)]
        only_e = [r["Name"] for r in e if key(r) not in set(gk)]
        only_g = [r["Name"] for r in g if key(r) not in set(ek)]
        order_ok = [k for k in ek if k in set(gk)] == [k for k in gk if k in set(ek)]
        gmap = {key(r): r for r in g}
        diffs = 0
        for r in e:
            x = gmap.get(key(r))
            if not x:
                continue
            for c in DERIVABLE:
                a, b = fix_mojibake(r[c]), x[c]
                if a != b:
                    diffs += 1
                    detail.append((sh, r["Name"], c, a, b))
        print(f"{sh:24}{len(e):>5}{len(g):>5}{len(both):>13}{len(only_e):>10}{len(only_g):>10}{str(order_ok):>10}{diffs:>13}")
        if only_e: print(f"   only in Final : {only_e}")
        if only_g: print(f"   only in output: {only_g}")
        ok_all &= (not only_e and not only_g and diffs == 0)
    if detail:
        print("\nField differences on rows present in both (Final value -> output value):")
        for d in detail[:40]:
            print("  ", d)
    # reporting lines / photos
    def filled(book, col):
        return sum(1 for rows in book.values() for r in rows if r[col].strip())
    print(f"\nReportsToName filled: Final {filled(exp,'ReportsToName')} | output {filled(got,'ReportsToName')}")
    print(f"PhotoUrl filled     : Final {filled(exp,'PhotoUrl')} | output {filled(got,'PhotoUrl')}")
    print("validation summary:", res.summary)
    return 0 if ok_all else 1


if __name__ == "__main__":
    raise SystemExit(main())
