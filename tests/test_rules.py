"""Unit tests for the transformation rules (run: python -m pytest tests -q)."""
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))

import pandas as pd                                           # noqa: E402

from organogram import ProcessOptions, convert_file            # noqa: E402
from organogram.cleaning import fix_mojibake, split_designation  # noqa: E402


# --- Designation | Department split (every case below occurs in the Vertiv Final) -------------
def test_split_simple():
    assert split_designation("Chief Financial Officer, Finance, Asia Region", "Finance & Accounting")[:2] == \
        ("Chief Financial Officer", "Finance, Asia Region")


def test_split_keeps_pure_title_segments_together():
    assert split_designation("Senior Vice President, Managing Director, Middle East & EMEA Service", "Operations")[:2] == \
        ("Senior Vice President, Managing Director", "Middle East & EMEA Service")


def test_split_does_not_swallow_function_after_title():
    assert split_designation("Vice President, Business Leader, Thermal Management - Americas", "Operations")[:2] == \
        ("Vice President", "Business Leader, Thermal Management - Americas")


def test_split_preserves_source_spacing():
    assert split_designation("Director , Treasury EMEA", "x")[:2] == ("Director ", "Treasury EMEA")
    assert split_designation("Executive Vice President , Manufacturing, Logistics", "x")[:2] == ("Executive Vice President ", "Manufacturing, Logistics")


def test_no_delimiter_takes_department_from_source():
    assert split_designation("Director", "Board Of Directors")[:2] == ("Director", "Board Of Directors")


def test_fix_mojibake():
    assert fix_mojibake("KasumoviÄ‡") == "Kasumović"
    assert fix_mojibake("Plain Name") == "Plain Name"


# --- end-to-end on a tiny, different organisation (proves nothing is Vertiv-specific) --------
def _tiny_csv() -> bytes:
    rows = [
        "Full Name,Job Title,Function,Phone,E-mail,Location,Profile URL",
        "Ann Lee,Chief Executive Officer,EM,,,Paris,https://www.linkedin.com/in/ann",
        "Bo Chen,\"Chief Financial Officer, Finance\",Finance,+1 555,bo@acme.com,Berlin,https://www.linkedin.com/in/bo",
        "Cy Diaz,\"Director, Treasury\",Finance,,,Madrid,https://www.linkedin.com/in/cy",
        "Di Evans,\"Director, Payables\",Finance,,,Rome,https://www.linkedin.com/in/di",
        "Di Evans,\"Director, Payables\",Finance,,,Rome,https://www.linkedin.com/in/di",
    ]
    return "\n".join(rows).encode()


def test_other_org_headers_and_routing():
    res = convert_file(_tiny_csv(), "acme.csv", options=ProcessOptions(skip_rows_before_anchor=False))
    sheets = res.asm.sheets
    assert "Finance Org" in sheets and EXEC in sheets
    fin = sheets["Finance Org"]
    assert fin.loc[fin.Name == "Bo Chen", "Phone"].iloc[0] == "+1 555"          # real values kept
    assert fin.loc[fin.Name == "Cy Diaz", "Phone"].iloc[0] == "N/A"             # empty -> N/A
    assert fin.loc[fin.Name == "Cy Diaz", "Designation"].iloc[0] == "Director"
    assert fin.loc[fin.Name == "Cy Diaz", "Department"].iloc[0] == "Treasury"
    assert fin.loc[fin.Name == "Cy Diaz", "ReportsToName"].iloc[0] == ""        # never guessed
    assert (fin["DetailifAny"] == "N/A").all() and (fin["PersonaUserId"] == "N/A").all()


def test_duplicates_are_flagged():
    res = convert_file(_tiny_csv(), "acme.csv", options=ProcessOptions(skip_rows_before_anchor=False))
    dup = res.issues[res.issues["Category"] == "Duplicate"]
    assert (dup["Severity"] == "Error").any()


def test_missing_mandatory_field_is_an_error():
    csv = b"Name,Designation,Department\n,\"Director, Treasury\",Finance\nZed,,Finance\n"
    res = convert_file(csv, "x.csv", options=ProcessOptions(skip_rows_before_anchor=False))
    err = res.issues[(res.issues["Severity"] == "Error") & (res.issues["Category"] == "Missing data")]
    assert set(err["Field"]) >= {"Name", "Designation"} or len(err) >= 2


def test_workbook_bytes_open_with_openpyxl():
    import io, openpyxl
    res = convert_file(_tiny_csv(), "acme.csv", options=ProcessOptions(skip_rows_before_anchor=False))
    wb = openpyxl.load_workbook(io.BytesIO(res.final_workbook()))
    base = ["Name", "Phone", "Email", "Designation", "Department", "Location", "ReportsToName", "PhotoUrl",
            "DetailifAny", "PersonaUserId", "LinkedinUrl"]
    # the 11 reference columns keep their positions; HierarchyLevel is appended as the 12th
    assert [c.value for c in wb["Finance Org"][1]] == base + ["HierarchyLevel"]
    # with the new column switched off the output is exactly the original 11-column layout
    off = convert_file(_tiny_csv(), "acme.csv", options=ProcessOptions(skip_rows_before_anchor=False, add_level_column=False))
    wb2 = openpyxl.load_workbook(io.BytesIO(off.final_workbook()))
    assert [c.value for c in wb2["Finance Org"][1]] == base


# --- Vertiv regression: the rules must keep reproducing the reference Final ------------------
def test_vertiv_regression_exact_sheets():
    from tests.compare_with_final import DERIVABLE, FINAL, RAW, key, read_book
    # the original behaviour is fully preserved when the two new options are switched off
    res = convert_file(RAW.read_bytes(), RAW.name, options=ProcessOptions(add_level_column=False, sort_by_hierarchy=False))
    got, exp = read_book(res.final_workbook()), read_book(FINAL.read_bytes())
    assert list(got) == list(exp)                                   # same sheets, same order
    for sh in ("Board Of Directors", "Marketing Org", "Sales Org", "Finance Org", "HR Org"):
        assert [key(r) for r in got[sh]] == [key(r) for r in exp[sh]], sh     # same people, same order
        gmap = {key(r): r for r in got[sh]}
        for r in exp[sh]:
            for c in DERIVABLE:
                assert fix_mojibake(r[c]) == gmap[key(r)][c], (sh, r["Name"], c)


EXEC = "Executive Management"


# --- robustness: different file shapes -------------------------------------------------------
def _vertiv_as_xlsx(title_rows: int = 0, split_sheets: bool = False) -> bytes:
    import csv, io, openpyxl
    from tests.compare_with_final import RAW
    rows = list(csv.reader(io.StringIO(RAW.read_text(encoding="utf-8-sig"), newline="")))
    wb = openpyxl.Workbook(); ws = wb.active; ws.title = "Raw"
    for i in range(title_rows):
        ws.append([f"Export generated for review {i}"])
    for r in rows:
        ws.append(r)
    out = io.BytesIO(); wb.save(out); return out.getvalue()


def test_xlsx_with_title_rows_gives_same_result_as_csv():
    from tests.compare_with_final import RAW
    a = convert_file(RAW.read_bytes(), "x.csv")
    b = convert_file(_vertiv_as_xlsx(title_rows=3), "x.xlsx")
    assert {k: len(v) for k, v in a.asm.sheets.items()} == {k: len(v) for k, v in b.asm.sheets.items()}
    assert a.asm.sheets["Finance Org"].equals(b.asm.sheets["Finance Org"])


def test_reports_to_column_in_source_is_used_and_checked():
    csv = ("Name,Designation,Department,ReportsTo\n"
           "Ann,Chief Executive Officer,EM,\n"
           "Bo,\"Chief Financial Officer, Finance\",Finance,Ann\n"
           "Cy,\"Director, Treasury\",Finance,Bo\n"
           "Di,\"Director, Payables\",Finance,Nobody Known\n").encode()
    res = convert_file(csv, "x.csv", options=ProcessOptions(skip_rows_before_anchor=False))
    fin = res.asm.sheets["Finance Org"].set_index("Name")
    assert fin.at["Cy", "ReportsToName"] == "Bo"
    assert fin.at["Di", "ReportsToName"] == "Nobody Known"                          # kept, not invented...
    assert ((res.issues["Category"] == "Reporting line") & (res.issues["Severity"] == "Warning")).any()   # ...but flagged
