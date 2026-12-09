"""Tests for the combined workflow: Department Mapper (stage) -> Separator -> Final Excel."""
import io
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))

import openpyxl                                                          # noqa: E402
import pandas as pd                                                      # noqa: E402

from departments.classifier import DEPARTMENTS                           # noqa: E402
from departments.stage import (                                          # noqa: E402
    apply_edits, map_raw_departments, mapping_report_workbook, mapping_summary, overrides_from,
)
from organogram import HierarchyConfig, HierarchyEntry, ProcessOptions, convert_file   # noqa: E402
from organogram.ingest import combine_tables, read_raw                   # noqa: E402
from organogram.pipeline import build_prepared, run                      # noqa: E402

SAMPLE = ROOT / "samples" / "Vertiv_Raw_Data.csv"


def _raw(rows):
    """rows: (name, designation, department[, company]) -> the canonical raw table the stage works on."""
    head = "Name,Designation,Department,Company Name\n"
    body = "".join(",".join(f'"{c}"' for c in (list(r) + [""] * (4 - len(r)))) + "\n" for r in rows)
    return combine_tables(read_raw((head + body).encode(), "x.csv"))


def test_board_members_are_never_reclassified():
    people = map_raw_departments(_raw([("A", "Director", "Board Of Directors")]), [], keep_existing=False)   # even with replace ON
    assert people[0].kept and people[0].department == "Board Of Directors"


def test_known_departments_are_kept_as_written():
    raw = _raw([("A", "Vice President, Sales", "Sales & BD"), ("B", "Director", "Finance & Accounting"), ("C", "CTO", "EM")])
    people = map_raw_departments(raw, [], keep_existing=True)
    assert all(p.kept for p in people)
    assert [p.department for p in people] == ["Sales & BD", "Finance & Accounting", "EM"]        # untouched text
    assert overrides_from(people) == {}


def test_blank_unknown_and_generic_departments_are_mapped_to_the_seven():
    raw = _raw([("A", "Chief Financial Officer", ""), ("B", "Director of Continuous Improvement", "Generic"),
                ("C", "Director", "Skilled Trades"), ("D", "VP, Human Resources", "Legal, Risk & Compliance")])
    people = map_raw_departments(raw, [], keep_existing=True)
    assert [p.department for p in people] == ["Finance", "Operations", "Operations", "Human Resources"]
    assert all(p.department in DEPARTMENTS and not p.kept for p in people)
    assert "Generic" in people[1].reason and "Skilled Trades" in people[2].reason          # says what was replaced
    assert "generic" not in " ".join(p.status for p in people).lower()


def test_replace_switch_reclassifies_known_departments_except_board():
    raw = _raw([("A", "Chief Financial Officer", "Operations"), ("B", "Director", "Board Of Directors")])
    keep = map_raw_departments(raw, [], keep_existing=True)
    repl = map_raw_departments(raw, [], keep_existing=False)
    assert keep[0].department == "Operations" and keep[0].kept
    assert repl[0].department == "Finance" and not repl[0].kept
    assert repl[1].kept


def test_people_without_designation_are_left_alone():
    assert map_raw_departments(_raw([("A", "", "Generic")]), [], True) == []


def test_overrides_edits_and_summary_and_report():
    raw = _raw([("A", "Director", ""), ("B", "CFO", ""), ("C", "Head of Fleet", "")])
    people = map_raw_departments(raw, [], True)
    s = mapping_summary(people)
    assert (s["people"], s["mapped"], s["kept"]) == (3, 3, 0)
    assert s["check"] == 1 and s["operations_default"] == 1                                 # only "Director" had no function
    edited = apply_edits(people, {("x.csv", people[0].row): "Marketing"})
    assert edited[0].department == "Marketing" and edited[0].status == "Edited by you"
    assert overrides_from(edited)[("x.csv", people[0].row)] == "Marketing"
    ws = openpyxl.load_workbook(io.BytesIO(mapping_report_workbook(edited))).active
    assert [c.value for c in ws[1]][:2] == ["Sheet", "Row"] and ws.max_row == 4


def test_mapped_departments_route_rows_to_the_right_sheets():
    csv = ("Name,Designation,Department\n"
           "Ann,Chief Executive Officer,EM\n"
           "Bo,\"Vice President, Finance\",\n"
           "Cy,\"Director, Sales\",Generic\n"
           "Di,\"Director, Sales\",Business Development\n"
           "Ed,Director of Maintenance,Skilled Trades\n"
           "Flo,Head of Fleet,Skilled Trades\n").encode()
    res = convert_file(csv, "x.csv", options=ProcessOptions(skip_rows_before_anchor=False), map_departments=True)
    sheets = {s: list(d["Name"]) for s, d in res.asm.sheets.items()}
    assert "Generic Org" not in sheets and not any("Generic" in s for s in sheets)
    assert sheets["Finance Org"] == ["Bo"] and sheets["Sales Org"] == ["Cy", "Di"] and sheets["Operations Org"] == ["Ed", "Flo"]
    # and the names of the sheets are only the known ones (no "Business Development Org", "Skilled Trades Org" ...)
    assert set(sheets) <= {"Board Of Directors", "Executive Management", "Marketing Org", "Operations Org", "Sales Org",
                           "Finance Org", "HR Org", "IT Org"}


def test_without_mapping_unknown_departments_still_make_their_own_sheet():
    csv = ("Name,Designation,Department\nAnn,CEO,EM\nBo,\"Director, X\",Consulting\nCy,\"Director, Y\",Consulting\n").encode()
    res = convert_file(csv, "x.csv", options=ProcessOptions(skip_rows_before_anchor=False))
    assert "Consulting Org" in res.asm.sheets                                              # the original separator behaviour


def test_whole_workflow_with_a_custom_hierarchy():
    csv = ("Name,Designation,Department\n"
           "Ann,Chief Executive Officer,\n"
           "Bo,\"Senior Vice President, Finance\",Generic\n"
           "Cy,\"Vice President, Finance\",\n"
           "Di,\"Director, Finance\",\n").encode()
    default = convert_file(csv, "x.csv", options=ProcessOptions(skip_rows_before_anchor=False), map_departments=True)
    fin = default.asm.sheets["Finance Org"]
    assert list(fin["Name"]) == ["Bo", "Cy", "Di"] and list(fin["HierarchyLevel"]) == [4, 5, 6]
    assert list(default.asm.sheets["Executive Management"]["Name"]) == ["Ann"]
    cfg = HierarchyConfig(entries=[HierarchyEntry("Chief", 1), HierarchyEntry("Director", 2),
                                   HierarchyEntry("Vice President", 3), HierarchyEntry("Senior Vice President", 4)])
    custom = convert_file(csv, "x.csv", options=ProcessOptions(skip_rows_before_anchor=False, hierarchy=cfg), map_departments=True)
    fin = custom.asm.sheets["Finance Org"]
    assert list(fin["Name"]) == ["Di", "Cy", "Bo"] and list(fin["HierarchyLevel"]) == [2, 3, 4]


def test_file_layout_is_judged_on_the_files_own_departments():
    """Vertiv: the first 89 rows are an unplaced list. Mapping gives some of them a department (a Managing Director becomes
    Operations) - that must NOT move the 'first Board/Executive row', or the block would leak into the output."""
    raw = SAMPLE.read_bytes()
    on = convert_file(raw, SAMPLE.name, map_departments=True)
    off = convert_file(raw, SAMPLE.name)
    assert on.asm.prep.anchor_source_row == off.asm.prep.anchor_source_row
    assert int((~on.asm.people["InScope"]).sum()) == int((~off.asm.people["InScope"]).sum()) == 89
    names_on = {(s, n) for s, d in on.asm.sheets.items() for n in d["Name"]}
    names_off = {(s, n) for s, d in off.asm.sheets.items() for n in d["Name"]}
    assert names_on - names_off == {("Operations Org", "Stephanie Gill")}                  # the "Legal" executive finally has a sheet
    assert names_off <= names_on


def test_mapping_changes_nothing_else_on_the_vertiv_sample():
    raw = SAMPLE.read_bytes()
    tables = read_raw(raw, SAMPLE.name)
    people = map_raw_departments(combine_tables(tables), [], True)
    kept = sum(p.kept for p in people)
    assert kept == 250 and len(people) == 306 and all(p.department in DEPARTMENTS for p in people if not p.kept)
    a = run(build_prepared(tables, ProcessOptions()))
    b = run(build_prepared(tables, ProcessOptions(), department_overrides=overrides_from(people)))
    for sheet in a.asm.sheets:                               # every sheet keeps every person it had (the only addition is below)
        assert set(a.asm.sheets[sheet]["Name"]) <= set(b.asm.sheets[sheet]["Name"]), sheet
    assert pd.Series({s: len(d) for s, d in b.asm.sheets.items()}).sum() - pd.Series({s: len(d) for s, d in a.asm.sheets.items()}).sum() == 1


def test_cli_map_departments(tmp_path):
    from organogram.cli import main
    out = tmp_path / "Final.xlsx"
    assert main([str(SAMPLE), "-o", str(out), "--map-departments"]) == 0
    wb = openpyxl.load_workbook(out)
    assert wb.sheetnames[:2] == ["Board Of Directors", "Executive Management"]
    assert [c.value for c in wb["Finance Org"][1]][-1] == "HierarchyLevel"


def test_executive_management_in_the_file_is_not_kept_for_an_unclear_title():
    import pandas as pd
    raw = pd.DataFrame([
        dict(name="A", designation="Managing Director", department="Executive Management", company="", __source_sheet__="S", __source_row__=2),
        dict(name="B", designation="Chief Executive Officer", department="Executive Management", company="", __source_sheet__="S", __source_row__=3),
        dict(name="C", designation="Managing Director, Finance", department="Executive Management", company="", __source_sheet__="S", __source_row__=4),
    ])
    got = {p.name: (p.department, p.kept) for p in map_raw_departments(raw, [], True)}
    assert got == {"A": ("Operations", False), "B": ("Executive Management", True), "C": ("Executive Management", True)}
