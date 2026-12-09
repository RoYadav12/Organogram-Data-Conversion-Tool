"""
Excel generation.

* build_workbook(): the Final workbook - same sheets/columns/format as the reference
  (Calibri, plain header, no filters or freeze panes, 18.5pt rows).
* build_report(): a separate validation report (summary, issues, excluded rows,
  column mapping and the transformation rules that were applied).
"""
from __future__ import annotations

import io
from datetime import datetime

import pandas as pd
from openpyxl import Workbook
from openpyxl.cell.cell import ILLEGAL_CHARACTERS_RE
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

from .config import FIELD_LABELS, LEVEL_COLUMN, OUTPUT_COLUMNS
from .hierarchy import HierarchyConfig
from .structure import Assembled

_BODY_FONT = Font(name="Calibri", size=11)
_HEAD_FONT = Font(name="Calibri", size=11)          # the reference header is not bold
_ROW_HEIGHT = 18.5
_FIXED_WIDTH = {"PhotoUrl": 14, "DetailifAny": 14, "PersonaUserId": 14, "LinkedinUrl": 14, LEVEL_COLUMN: 15}


def _cell_value(v):
    if v is None or (isinstance(v, float) and pd.isna(v)):
        return None
    s = str(v)
    if s == "":
        return None
    return ILLEGAL_CHARACTERS_RE.sub("", s)


def _set(cell, value):
    cell.value = value
    if isinstance(value, str) and value[:1] in "=+-@":      # never let text become a formula
        cell.data_type = "s"


def build_workbook(sheets: dict[str, pd.DataFrame]) -> bytes:
    wb = Workbook()
    wb.remove(wb.active)
    for name, df in sheets.items():
        # the 11 reference columns, plus HierarchyLevel as a 12th column when it is switched on
        columns = OUTPUT_COLUMNS + ([LEVEL_COLUMN] if LEVEL_COLUMN in df.columns else [])
        ws = wb.create_sheet(title=name)
        ws.append(columns)
        for c in ws[1]:
            c.font = _HEAD_FONT
        for rec in df[columns].itertuples(index=False):
            ws.append([None] * len(columns))
            r = ws.max_row
            for j, v in enumerate(rec, start=1):
                cell = ws.cell(row=r, column=j)
                if columns[j - 1] == LEVEL_COLUMN:
                    cell.value = None if pd.isna(v) else int(v)          # a real number so Excel can sort/filter on it
                else:
                    _set(cell, _cell_value(v))
                cell.font = _BODY_FONT
            ws.row_dimensions[r].height = _ROW_HEIGHT
        for j, col in enumerate(columns, start=1):
            letter = get_column_letter(j)
            if col in _FIXED_WIDTH:
                ws.column_dimensions[letter].width = _FIXED_WIDTH[col]
                continue
            longest = max([len(col)] + [max((len(p) for p in str(v).split("\n")), default=0) for v in df[col] if v not in (None, "")] or [0])
            ws.column_dimensions[letter].width = min(max(longest + 2, 8), 70)
        ws.sheet_view.zoomScale = 70
    wb.properties.title = "Organogram - Final Data"
    wb.properties.creator = "Organogram Conversion Tool"
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


# --------------------------------------------------------------------------
# Validation report
# --------------------------------------------------------------------------
_SEV_FILL = {"Error": "F8CBAD", "Warning": "FFE699", "Review": "BDD7EE", "Info": "EDEDED"}


def _write_frame(ws, df: pd.DataFrame, widths: dict[str, int] | None = None, severity_col: str | None = None):
    ws.append(list(df.columns))
    head_fill = PatternFill("solid", fgColor="1F3864")
    for c in ws[1]:
        c.font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
        c.fill = head_fill
        c.alignment = Alignment(vertical="center")
    for rec in df.itertuples(index=False):
        ws.append([_cell_value(v) if not isinstance(v, (int, float)) or isinstance(v, bool) else (None if pd.isna(v) else v) for v in rec])
    for row in ws.iter_rows(min_row=2):
        for c in row:
            c.alignment = Alignment(vertical="top", wrap_text=True)
            if isinstance(c.value, str) and c.value[:1] in "=+-@":
                c.data_type = "s"
    if severity_col and severity_col in df.columns:
        j = list(df.columns).index(severity_col) + 1
        for r in range(2, ws.max_row + 1):
            cell = ws.cell(row=r, column=j)
            if cell.value in _SEV_FILL:
                cell.fill = PatternFill("solid", fgColor=_SEV_FILL[cell.value])
    for j, col in enumerate(df.columns, start=1):
        ws.column_dimensions[get_column_letter(j)].width = (widths or {}).get(col, min(max(len(str(col)) + 4, 12), 40))
    ws.freeze_panes = "A2"
    if ws.max_row > 1:
        ws.auto_filter.ref = ws.dimensions


def build_report(asm: Assembled, issues: pd.DataFrame, summary: dict[str, int], column_mapping: dict[str, str | None],
                 rules: list[str], source_name: str = "") -> bytes:
    wb = Workbook()
    ws = wb.active
    ws.title = "Summary"
    bold = Font(name="Calibri", size=11, bold=True)
    rows = [("Organogram conversion - validation report", ""), ("Source file", source_name),
            ("Generated", datetime.now().strftime("%Y-%m-%d %H:%M")), ("", "")]
    rows += [("Source records read", len(asm.people)), ("Records in scope", int(asm.people["InScope"].sum())),
             ("Records excluded", len(asm.excluded)), ("Output sheets", len(asm.sheets)),
             ("Output rows (all sheets)", sum(len(d) for d in asm.sheets.values())), ("", "")]
    rows += [(f"{k}s", v) for k, v in summary.items()]
    rows += [("", ""), ("Rows per sheet", "")] + [(n, len(d)) for n, d in asm.sheets.items()]
    for r in rows:
        ws.append(list(r))
    ws["A1"].font = Font(name="Calibri", size=14, bold=True)
    for r in (ws.max_row,):
        pass
    for cell in ws["A"]:
        if cell.value in ("Rows per sheet",):
            cell.font = bold
    ws.column_dimensions["A"].width = 34
    ws.column_dimensions["B"].width = 40

    iw = wb.create_sheet("Issues")
    _write_frame(iw, issues if len(issues) else pd.DataFrame(columns=issues.columns),
                 widths={"Severity": 10, "Category": 16, "Sheet": 22, "Row": 6, "Name": 26, "Field": 14, "Issue": 80,
                         "Suggested action": 48, "SourceRow": 10}, severity_col="Severity")

    ex = asm.excluded[["SourceRow", "Name", "Designation", "Department", "RawDepartment", "Location", "LinkedinUrl", "Reason"]].copy()
    ew = wb.create_sheet("Excluded rows")
    _write_frame(ew, ex, widths={"SourceRow": 10, "Name": 26, "Designation": 40, "Department": 36, "RawDepartment": 24,
                                 "Location": 20, "LinkedinUrl": 40, "Reason": 50})

    mp = pd.DataFrame([(FIELD_LABELS[k], v or "(not found in source)") for k, v in column_mapping.items()],
                      columns=["Output field", "Source column"])
    mw = wb.create_sheet("Column mapping")
    _write_frame(mw, mp, widths={"Output field": 22, "Source column": 36})

    rw = wb.create_sheet("Rules applied")
    rw.append(["Transformation rules applied"])
    rw["A1"].font = bold
    for r in rules:
        rw.append([r])
        rw.cell(row=rw.max_row, column=1).alignment = Alignment(wrap_text=True, vertical="top")
    rw.column_dimensions["A"].width = 130

    # the exact hierarchy this output was built with, so a result can always be explained later
    cfg = asm.prep.options.hierarchy or HierarchyConfig.default()
    hw = wb.create_sheet("Hierarchy used")
    hdf = cfg.to_frame().rename(columns={"Level": "Level (1 = most senior)"})
    hdf["Level (1 = most senior)"] = hdf["Level (1 = most senior)"].astype(int)
    _write_frame(hw, hdf, widths={"Level (1 = most senior)": 24, "Title": 34, "Also matches": 50})
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()
