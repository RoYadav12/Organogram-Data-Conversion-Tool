"""
Department mapping as a STAGE of the combined pipeline.

The separator sends every row to a sheet according to its source Department. This stage decides that Department
first, using the Department Mapper's classifier (the seven approved departments only), so the two tools work as one:

    raw table  ->  map_raw_departments()  ->  (user reviews / edits)  ->  overrides  ->  separator pipeline

Rules (the same ones as the standalone mapper, adapted to a table instead of an Excel layout):
  * A person with no designation is left alone.
  * Board members (source Department = Board Of Directors) always stay on the Board sheet; they are never re-classified.
  * "Keep existing" (default): a Department that is already one of the known departments (Marketing, Sales & BD, Finance &
    Accounting, HR, IT, Executive Management ...) is kept exactly as written, so nothing that already works changes.
  * Everything else - blank, unknown, or "Generic" - is classified from the job title into one of the seven departments.
    There is no "Generic" department: a title with no function goes to Operations (and is flagged for review).
  * Executive Management is reserved for titles that clearly say it (CEO, President, Chairman, Founder ...). A Managing
    Director with no function stated goes to Operations - also when the file itself says Executive Management.
"""
from __future__ import annotations

import io
from dataclasses import dataclass, replace

import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Font

from organogram.config import BOARD_SHEET, EXEC_SHEET, SHEET_ALIASES

from .classifier import CHECK, EXEC_DEFAULT_REASON, OPS, approved, classify

KEPT = "Kept existing"
EDITED = "Edited by you"


@dataclass
class MappedPerson:
    sheet: str                  # source sheet the row came from
    row: int                    # source row number
    name: str
    designation: str
    existing: str               # the Department that was in the file ("" if none)
    department: str             # the Department used to route the row (one of the seven, unless kept / Board)
    status: str                 # Matched / Please check / Kept existing / Edited by you
    reason: str
    kept: bool                  # True = the file's own Department is used as it is


def _route(text: str) -> str:
    return " ".join((text or "").split()).lower()


def map_raw_departments(raw: pd.DataFrame, custom_rules=None, keep_existing: bool = True) -> list[MappedPerson]:
    """raw = the combined table from organogram.ingest.combine_tables (canonical columns + __source_sheet__/__source_row__)."""
    people: list[MappedPerson] = []
    for rec in raw.to_dict("records"):
        title = str(rec.get("designation") or "").strip()
        existing = str(rec.get("department") or "").strip()
        if not title:
            continue
        base = dict(sheet=str(rec["__source_sheet__"]), row=int(rec["__source_row__"]), name=str(rec.get("name") or "").strip(),
                    designation=title, existing=existing)
        key = _route(existing)
        target = SHEET_ALIASES.get(key)
        if target == BOARD_SHEET:
            people.append(MappedPerson(**base, department=existing, status=KEPT, kept=True,
                                       reason="Board member: stays on the Board Of Directors sheet"))
            continue
        res = None
        if keep_existing and target == EXEC_SHEET:
            # "Executive Management" is only right when the title clearly says so. A Managing Director with no stated
            # function belongs to Operations, even if the file says Executive Management.
            res = classify(title, custom_rules, str(rec.get("company") or ""))
            if res.reason.startswith(EXEC_DEFAULT_REASON):
                people.append(MappedPerson(**base, department=res.department, status=res.status, kept=False,
                                           reason=res.reason + f"; replaced '{existing}'"))
                continue
        if keep_existing and target and key != "generic":
            people.append(MappedPerson(**base, department=existing, status=KEPT, kept=True,
                                       reason=f"Department already filled in ('{existing}')"))
            continue
        res = res or classify(title, custom_rules, str(rec.get("company") or ""))
        reason = res.reason
        if existing:
            why = "Generic is not a department" if key == "generic" else (
                "not one of the seven departments" if not approved(existing) and not target else "replacing it is switched on")
            reason += f"; replaced '{existing}' ({why})"
        people.append(MappedPerson(**base, department=res.department, status=res.status, reason=reason, kept=False))
    return people


def overrides_from(people: list[MappedPerson]) -> dict[tuple[str, int], str]:
    """(source sheet, source row) -> Department to use. Only the rows the mapper decided; kept rows are untouched."""
    return {(p.sheet, p.row): p.department for p in people if not p.kept}


def apply_edits(people: list[MappedPerson], edits: dict[tuple[str, int], str]) -> list[MappedPerson]:
    out = []
    for p in people:
        new = edits.get((p.sheet, p.row))
        if new and not p.kept and new != p.department:
            p = replace(p, department=new, status=EDITED, reason="Changed in the app")
        out.append(p)
    return out


def mapping_summary(people: list[MappedPerson]) -> dict[str, int]:
    mapped = [p for p in people if not p.kept]
    return {
        "people": len(people),
        "kept": len(people) - len(mapped),
        "mapped": len(mapped),
        "check": sum(p.status == CHECK for p in mapped),
        "operations_default": sum("so Operations was used" in p.reason for p in mapped),
    }


def ignored_custom_rules(custom_rules) -> list[str]:
    """custom_rules.csv lines that name a department other than the seven (they are ignored and reported)."""
    return [f"'{phrase}' → '{dept}'" for phrase, dept in custom_rules if not approved(dept)]


def mapping_report_workbook(people: list[MappedPerson]) -> bytes:
    wb = Workbook()
    ws = wb.active
    ws.title = "Department mapping"
    ws.append(["Sheet", "Row", "Name", "Designation", "Existing Department", "Department used", "Status", "Why"])
    for p in people:
        ws.append([p.sheet, p.row, p.name, p.designation, p.existing, p.department, p.status, p.reason])
        for cell in ws[ws.max_row]:
            if isinstance(cell.value, str):
                cell.data_type = "s"                   # never let text from a file run as a formula
    for cell in ws[1]:
        cell.font = Font(bold=True)
    for col, width in zip("ABCDEFGH", (16, 7, 28, 60, 24, 26, 24, 70)):
        ws.column_dimensions[col].width = width
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions
    out = io.BytesIO()
    wb.save(out)
    return out.getvalue()
