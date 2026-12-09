"""Read an org chart file, fill column C with departments, and keep everything else as it was."""
from __future__ import annotations

import csv
import io
import re
import zipfile
from copy import copy
from dataclasses import dataclass

from openpyxl import Workbook, load_workbook
from openpyxl.cell.cell import MergedCell
from openpyxl.styles import Font
from openpyxl.utils import get_column_letter

from .classifier import CHECK, DEPARTMENTS, OPS, approved, classify

NAME_COL, TITLE_COL, DEPT_COL = 1, 2, 3
HEADER_SCAN_ROWS = 15
TITLE_HEADER = re.compile(r"^\s*(?:executive\s+|current\s+|job\s+)?(?:designation|job title|title|position|role)s?"
                          r"(?:\s*/\s*(?:designation|job title|title|position|role))?\s*$", re.I)
DEPT_HEADER = re.compile(r"depart|dept|function", re.I)


@dataclass
class SheetInfo:
    name: str
    header_row: int | None
    people: int
    ok: bool
    message: str


@dataclass
class Row:
    sheet: str
    row: int
    name: str
    title: str
    department: str
    status: str
    reason: str


def _text(value) -> str:
    return "" if value is None else str(value).strip()


# ---------------------------------------------------------------- loading
def _csv_to_workbook(data: bytes) -> Workbook:
    for encoding in ("utf-8-sig", "cp1252", "latin-1"):
        try:
            text = data.decode(encoding)
            break
        except UnicodeDecodeError:
            continue
    wb = Workbook()
    ws = wb.active
    ws.title = "Org Chart"
    for r, record in enumerate(csv.reader(io.StringIO(text, newline="")), start=1):
        for c, value in enumerate(record, start=1):
            if value != "":
                cell = ws.cell(r, c, re.sub(r"[\x00-\x08\x0b\x0c\x0e-\x1f]", "", value))
                cell.data_type = "s"  # never run text from a file as a formula
    for cell in ws[1]:
        cell.font = Font(bold=True)
    ws.freeze_panes = "A2"
    for col in range(1, ws.max_column + 1):
        longest = max((len(_text(ws.cell(r, col).value)) for r in range(1, ws.max_row + 1)), default=0)
        ws.column_dimensions[get_column_letter(col)].width = min(max(longest + 2, 14), 60)
    return wb


def _load(data: bytes, filename: str, values_only: bool = False):
    ext = filename.lower().rsplit(".", 1)[-1]
    if ext == "csv":
        return _csv_to_workbook(data)
    if ext not in ("xlsx", "xlsm"):
        raise ValueError("Please upload an .xlsx, .xlsm or .csv file. "
                         "For an old .xls file, open it in Excel and use Save As > Excel Workbook (.xlsx).")
    try:
        return load_workbook(io.BytesIO(data), data_only=values_only, keep_vba=(ext == "xlsm" and not values_only))
    except Exception as exc:
        raise ValueError("This file could not be opened. Check that it is a real Excel file "
                         "and is not password protected.") from exc


def has_drawings(data: bytes, filename: str) -> bool:
    """Shapes and charts may not survive being re-saved, so the app warns about them."""
    if filename.lower().endswith(".csv"):
        return False
    try:
        with zipfile.ZipFile(io.BytesIO(data)) as z:
            return any(n.startswith("xl/drawings/") and n.endswith(".xml") for n in z.namelist())
    except zipfile.BadZipFile:
        return False


# ---------------------------------------------------------------- inspection
def _header_row(ws) -> int | None:
    for r in range(1, min(ws.max_row, HEADER_SCAN_ROWS) + 1):
        if TITLE_HEADER.match(_text(ws.cell(r, TITLE_COL).value)):
            return r
    return None


def inspect(data: bytes, filename: str) -> list[SheetInfo]:
    wb = _load(data, filename, values_only=True)
    result = []
    for ws in wb.worksheets:
        header = _header_row(ws)
        start = header + 1 if header else 2
        people = sum(1 for r in range(start, ws.max_row + 1) if _text(ws.cell(r, TITLE_COL).value))
        if header is None:
            result.append(SheetInfo(ws.title, None, people, False,
                                    "No 'Designation' / 'Job Title' heading found in column B"))
            continue
        c_header = _text(ws.cell(header, DEPT_COL).value)
        c_used = any(_text(ws.cell(r, DEPT_COL).value) for r in range(start, ws.max_row + 1))
        if c_header and not DEPT_HEADER.search(c_header):
            result.append(SheetInfo(ws.title, header, people, False,
                                    f"Column C is headed '{c_header}', not 'Department', so it will not be touched"))
        elif not c_header and c_used:
            result.append(SheetInfo(ws.title, header, people, False,
                                    "Column C has data but no 'Department' heading, so it will not be touched"))
        else:
            result.append(SheetInfo(ws.title, header, people, people > 0,
                                    f"{people} executives found" if people else "No designations found"))
    return result


# ---------------------------------------------------------------- mapping
def map_rows(data: bytes, filename: str, sheets: list[str], custom_rules=None,
             keep_existing: bool = True) -> list[Row]:
    wb = _load(data, filename, values_only=True)
    infos = {s.name: s for s in inspect(data, filename)}
    rows = []
    for sheet in sheets:
        info = infos[sheet]
        if not info.ok:
            continue
        ws = wb[sheet]
        # an optional "Company Name" column helps recognise titles such as "Managing Director, Acme"
        company_col = next((c for c in range(4, ws.max_column + 1)
                            if "company" in _text(ws.cell(info.header_row, c).value).lower()), None)
        for r in range(info.header_row + 1, ws.max_row + 1):
            title = _text(ws.cell(r, TITLE_COL).value)
            existing = _text(ws.cell(r, DEPT_COL).value)
            name = _text(ws.cell(r, NAME_COL).value)
            if TITLE_HEADER.match(title):
                continue
            if not title:
                # no designation: leave blank, but never let an unapproved value through
                if existing and existing != approved(existing):
                    fixed = approved(existing)
                    rows.append(Row(sheet, r, name, title, fixed or OPS, "Kept existing" if fixed else CHECK,
                                    f"No designation; column C previously said '{existing}'"))
                continue
            company = _text(ws.cell(r, company_col).value) if company_col else ""
            if approved(existing) and keep_existing:
                department, status, reason = approved(existing), "Kept existing", "Column C was already filled in"
            else:
                res = classify(title, custom_rules, company)
                department, status, reason = res.department, res.status, res.reason
                if existing and not approved(existing):
                    reason += f"; replaced '{existing}', which is not an approved department"
            rows.append(Row(sheet, r, name, title, department, status, reason))
    return rows


# ---------------------------------------------------------------- writing
def build_output(data: bytes, filename: str, rows: list[Row], add_notes_sheet: bool = False) -> bytes:
    """Return the original workbook with only column C filled in."""
    wb = _load(data, filename)
    headers = {s.name: s.header_row for s in inspect(data, filename)}
    for sheet in {row.sheet for row in rows}:
        ws = wb[sheet]
        header = ws.cell(headers[sheet], DEPT_COL)
        if not isinstance(header, MergedCell) and not _text(header.value):
            header.value = "Department"
            _copy_style(ws.cell(headers[sheet], TITLE_COL), header)
        sheet_rows = [r for r in rows if r.sheet == sheet]
        for row in sheet_rows:
            cell = ws.cell(row.row, DEPT_COL)
            if isinstance(cell, MergedCell) or row.status == "Kept existing" and cell.value is not None \
                    and _text(cell.value) == row.department:
                continue
            if not cell.has_style:
                _copy_style(ws.cell(row.row, TITLE_COL), cell)
            cell.value = row.department
            cell.data_type = "s"
        # widen column C only if the department names would be cut off
        needed = max((len(r.department) for r in sheet_rows), default=0) + 3
        if ws.column_dimensions["C"].width < needed:
            ws.column_dimensions["C"].width = needed

    validate(wb, {sheet: headers[sheet] for sheet in {row.sheet for row in rows}})

    if add_notes_sheet:
        title, n = "Mapping Notes", 2
        while title in wb.sheetnames:
            title, n = f"Mapping Notes {n}", n + 1
        ws = wb.create_sheet(title)
        ws.append(["Sheet", "Row", "Executive Name", "Designation", "Department", "Status", "Why"])
        for r in rows:
            ws.append([r.sheet, r.row, r.name, r.title, r.department, r.status, r.reason])
            for cell in ws[ws.max_row]:
                if isinstance(cell.value, str):
                    cell.data_type = "s"
        for cell in ws[1]:
            cell.font = Font(bold=True)
        for col, width in zip("ABCDEFG", (16, 7, 28, 60, 26, 24, 60)):
            ws.column_dimensions[col].width = width
        ws.freeze_panes = "A2"
        ws.auto_filter.ref = ws.dimensions

    out = io.BytesIO()
    wb.save(out)
    return out.getvalue()


def validate(wb, header_rows: dict[str, int]) -> None:
    """Final check: refuse to produce a file if column C holds anything but the seven departments."""
    bad = []
    for sheet, header in header_rows.items():
        for r in range(header + 1, wb[sheet].max_row + 1):
            value = wb[sheet].cell(r, DEPT_COL).value
            blank_title = not _text(wb[sheet].cell(r, TITLE_COL).value)
            if value in DEPARTMENTS or (value in (None, "") and blank_title):
                continue
            bad.append(f"{sheet}!C{r} = {value!r}")
    if bad:
        raise ValueError("Column C failed the final check (only the seven approved departments are allowed): "
                         + ", ".join(bad[:10]))


def _copy_style(source, target) -> None:
    if source.has_style:
        for attr in ("font", "border", "fill", "alignment", "protection"):
            setattr(target, attr, copy(getattr(source, attr)))


def output_name(filename: str) -> str:
    stem, ext = filename.rsplit(".", 1)
    return f"{stem}_departments_mapped.{'xlsm' if ext.lower() == 'xlsm' else 'xlsx'}"
