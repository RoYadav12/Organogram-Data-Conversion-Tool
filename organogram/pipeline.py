"""
Orchestration: raw file(s) -> Result (output frames + issues) -> Excel bytes.

Typical use:

    tables = read_raw(file_bytes, "raw.xlsx")
    prep   = build_prepared(tables)                     # transform + scope
    result = run(prep)                                  # assemble + validate
    final_xlsx  = result.final_workbook()
    report_xlsx = result.report_workbook()
"""
from __future__ import annotations

from dataclasses import dataclass

import pandas as pd

from .config import ProcessOptions
from .export import build_report, build_workbook
from .ingest import RawTable, combine_tables
from .reference import Reference, load_reference
from .structure import Assembled, Decisions, Prepared, assemble, prepare
from .validation import summarise, validate

RULES = [
    "Name, Location (from Country) and LinkedinUrl (from LinkedIn) are copied from the source unchanged.",
    "Designation is split at the FIRST ', ' into Designation | Department. Following comma-segments that are pure job titles "
    "(e.g. 'Managing Director') stay in Designation. If there is no ', ', Department is taken from the source Department column.",
    "The source Department column is used only to route rows to output sheets; it is not copied to the Department column (when a split exists).",
    "Phone and Email are filled with 'N/A' when empty. DetailifAny and PersonaUserId are always 'N/A'. Company is not exported.",
    "Sheets: Board Of Directors first, Executive Management second, then one sheet per department in order of first appearance. "
    "Rows keep their source order unless 'Order rows by hierarchy level' is on (the default - see the hierarchy rules below).",
    "Source rows that come before the first Board/Executive row are treated as a separate list and are not exported (listed in this report).",
    "A person may appear on several sheets (executives who lead a function appear on Executive Management and on their function sheet).",
    "ReportsToName is only filled from: the review screen, a reference workbook, a ReportsTo column in the source, or the Board rule "
    "(all directors report to the single Chairman). Otherwise it is left blank and flagged - it is never guessed.",
    "ReportsToName is blank when the manager is not on that sheet, unless 'add missing managers' is on, in which case the manager is added to the top of the sheet (one level).",
    "Executive Management members are suggested from executive titles (C-level, President, EVP) and flagged for confirmation; with a reference workbook its membership is used instead.",
    "PhotoUrl is only filled from a PhotoUrl column in the source, a reference workbook or the review screen.",
    "Text is preserved exactly (including odd spacing) unless a cleaning option is switched on. Encoding damage in a reference workbook is not copied.",
    "HierarchyLevel (last column) comes from the user's Hierarchy Configuration (1 = most senior). The Designation is matched on whole words, "
    "abbreviations are understood (EVP, SVP, VP, CFO ...) and the most specific title wins ('Senior Vice President' is never read as 'Vice President'). "
    "If a title holds several roles, the most senior level is used.",
    "A title that is not in the Hierarchy Configuration - or that has an extra rank word the configuration does not define ('Senior Director' when only "
    "'Director' is configured) - gets a blank HierarchyLevel and is flagged for review. A level is never guessed.",
    "Rows on each sheet are ordered by HierarchyLevel (same level and unmatched titles keep their source order; unmatched titles come last). "
    "A sheet taken from a reference workbook keeps the reference order.",
]


@dataclass
class Result:
    asm: Assembled
    issues: pd.DataFrame
    summary: dict[str, int]
    column_mapping: dict[str, str | None]
    source_name: str = ""

    def final_workbook(self) -> bytes:
        return build_workbook(self.asm.sheets)

    def report_workbook(self) -> bytes:
        return build_report(self.asm, self.issues, self.summary, self.column_mapping, RULES, self.source_name)


def build_prepared(tables: list[RawTable], options: ProcessOptions | None = None,
                   mappings: dict[str, dict[str, str | None]] | None = None,
                   reference: Reference | bytes | None = None,
                   department_overrides: dict[tuple[str, int], str] | None = None) -> Prepared:
    """department_overrides: (source sheet, source row) -> Department decided by the department-mapping stage.
    It replaces the source Department of those rows, which is what routes each row to an output sheet."""
    if isinstance(reference, (bytes, bytearray)):
        reference = load_reference(bytes(reference))
    raw = combine_tables(tables, mappings)
    if department_overrides:
        raw["__source_department__"] = raw["department"]           # the file's own Department: it still defines the file layout
        keys = zip(raw["__source_sheet__"], raw["__source_row__"].astype(int))
        raw["department"] = [department_overrides.get((s, r), d) for (s, r), d in zip(keys, raw["department"])]
    return prepare(raw, options, reference)


def run(prep: Prepared, decisions: Decisions | None = None, column_mapping: dict[str, str | None] | None = None,
        source_name: str = "") -> Result:
    asm = assemble(prep, decisions)
    issues = validate(asm)
    return Result(asm=asm, issues=issues, summary=summarise(issues), column_mapping=column_mapping or {}, source_name=source_name)


def convert_file(raw_bytes: bytes, filename: str, reference_bytes: bytes | None = None,
                 options: ProcessOptions | None = None, map_departments: bool = False,
                 replace_departments: bool = False, custom_rules=None) -> Result:
    """One-call convenience used by the CLI and the tests.

    map_departments=True runs the Department Mapper first (7 departments) and uses its result to route the rows -
    the same thing the app does in its 'Department mapping' step."""
    from .ingest import read_raw
    tables = read_raw(raw_bytes, filename)
    overrides = None
    if map_departments:
        from departments.stage import map_raw_departments, overrides_from
        people = map_raw_departments(combine_tables(tables), custom_rules, keep_existing=not replace_departments)
        overrides = overrides_from(people)
    prep = build_prepared(tables, options, reference=reference_bytes, department_overrides=overrides)
    return run(prep, column_mapping=tables[0].mapping, source_name=filename)
