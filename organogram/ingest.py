"""
Reading raw files (CSV / Excel), detecting the header row, and mapping the raw
columns onto the canonical fields. No business rules here: only "get a clean,
all-text table with a traceable source row number".
"""
from __future__ import annotations

import csv
import difflib
import io
import re
from dataclasses import dataclass, field
from typing import BinaryIO

import pandas as pd

from .config import FIELD_SYNONYMS, REQUIRED_SOURCE_FIELDS


@dataclass
class RawTable:
    name: str                                   # sheet name (or file name for CSV)
    df: pd.DataFrame                            # all text, original header names, original row order
    header_row: int                             # 1-based row number of the header in the source
    encoding: str | None = None                 # CSV only
    mapping: dict[str, str | None] = field(default_factory=dict)       # canonical -> source column
    scores: dict[str, float] = field(default_factory=dict)             # confidence per mapping
    notes: list[str] = field(default_factory=list)


def _norm_header(value: object) -> str:
    return re.sub(r"[^a-z0-9]", "", str(value).lower())


# --------------------------------------------------------------------------
# Low-level readers -> grid (list of rows, each a list of str)
# --------------------------------------------------------------------------
def _decode_csv(data: bytes) -> tuple[str, str]:
    for enc in ("utf-8-sig", "cp1252", "latin-1"):
        try:
            return data.decode(enc), enc
        except UnicodeDecodeError:
            continue
    return data.decode("latin-1", errors="replace"), "latin-1"


def _read_csv_grid(data: bytes) -> tuple[list[list[str]], str]:
    text, enc = _decode_csv(data)
    rows = list(csv.reader(io.StringIO(text, newline="")))
    return rows, enc


def _read_xlsx_grids(data: bytes) -> tuple[dict[str, list[list[str]]], list[str]]:
    """Read every sheet with openpyxl. Hyperlink targets replace display text such
    as "View profile" so LinkedIn URLs are not lost."""
    import openpyxl

    wb = openpyxl.load_workbook(io.BytesIO(data), data_only=True)
    grids: dict[str, list[list[str]]] = {}
    notes: list[str] = []
    used_targets = 0
    for ws in wb.worksheets:
        rows: list[list[str]] = []
        for row in ws.iter_rows():
            out: list[str] = []
            for c in row:
                v = c.value
                if v is None:
                    out.append("")
                    continue
                text = v if isinstance(v, str) else (str(v.date()) if hasattr(v, "date") and not isinstance(v, (int, float)) else str(v))
                if c.hyperlink is not None and c.hyperlink.target:
                    tgt = str(c.hyperlink.target)
                    if tgt.lower().startswith(("http://", "https://")) and not text.lower().startswith(("http", "www.", "linkedin.com")):
                        text = tgt
                        used_targets += 1
                out.append(text)
            rows.append(out)
        grids[ws.title] = rows
    if used_targets:
        notes.append(f"{used_targets} hyperlink target(s) were used in place of display text.")
    return grids, notes


# --------------------------------------------------------------------------
# Header detection + column mapping
# --------------------------------------------------------------------------
_ALL_SYNONYMS = {s for syns in FIELD_SYNONYMS.values() for s in syns}


def detect_header_row(grid: list[list[str]], scan: int = 15) -> tuple[int, bool]:
    """Return (0-based index of header row, recognised?)."""
    best_idx, best_hits = 0, 0
    for i, row in enumerate(grid[:scan]):
        hits = sum(1 for cell in row if _norm_header(cell) in _ALL_SYNONYMS)
        if hits > best_hits:
            best_idx, best_hits = i, hits
    return (best_idx, best_hits >= 2)


def map_columns(columns: list[str]) -> tuple[dict[str, str | None], dict[str, float]]:
    """Map canonical fields to source columns. Exact synonym match scores 1.0;
    otherwise the best fuzzy match >= 0.8 is used. A column is never used twice."""
    normed = {c: _norm_header(c) for c in columns}
    mapping: dict[str, str | None] = {k: None for k in FIELD_SYNONYMS}
    scores: dict[str, float] = {k: 0.0 for k in FIELD_SYNONYMS}
    taken: set[str] = set()

    candidates: list[tuple[float, int, str, str]] = []   # (score, synonym priority, field, column)
    for fld, syns in FIELD_SYNONYMS.items():
        for col, n in normed.items():
            if not n:
                continue
            for pri, syn in enumerate(syns):
                if n == syn:
                    candidates.append((1.0, -pri, fld, col))
                else:
                    ratio = difflib.SequenceMatcher(None, n, syn).ratio()
                    if ratio >= 0.8:
                        candidates.append((round(ratio * 0.95, 3), -pri, fld, col))
    for score, _pri, fld, col in sorted(candidates, reverse=True):
        if mapping[fld] is None and col not in taken:
            mapping[fld] = col
            scores[fld] = score
            taken.add(col)
    return mapping, scores


def _grid_to_table(name: str, grid: list[list[str]], encoding: str | None = None) -> RawTable | None:
    grid = [r for r in grid]
    if not grid or not any(any(c.strip() for c in r) for r in grid):
        return None
    h_idx, recognised = detect_header_row(grid)
    header = [str(c).strip() for c in grid[h_idx]]
    # de-duplicate / name blank headers
    seen: dict[str, int] = {}
    cols: list[str] = []
    for i, h in enumerate(header):
        h = h or f"Column {i + 1}"
        if h in seen:
            seen[h] += 1
            h = f"{h} ({seen[h]})"
        else:
            seen[h] = 1
        cols.append(h)
    body = grid[h_idx + 1:]
    width = len(cols)
    records, src_rows = [], []
    for offset, r in enumerate(body):
        r = list(r) + [""] * (width - len(r))
        r = r[:width]
        if not any(c.strip() for c in r):
            continue
        if [_norm_header(c) for c in r] == [_norm_header(c) for c in cols]:   # repeated header
            continue
        records.append(r)
        src_rows.append(h_idx + 2 + offset)
    df = pd.DataFrame(records, columns=cols, dtype=str)
    df["__source_row__"] = src_rows
    mapping, scores = map_columns(cols)
    notes: list[str] = []
    if not recognised:
        notes.append("Header row was not recognised confidently; first non-empty row was assumed. Check the column mapping.")
    if h_idx > 0:
        notes.append(f"Header found on row {h_idx + 1} (rows above were ignored).")
    return RawTable(name=name, df=df, header_row=h_idx + 1, encoding=encoding,
                    mapping=mapping, scores=scores, notes=notes)


# --------------------------------------------------------------------------
# Public API
# --------------------------------------------------------------------------
def read_raw(file: BinaryIO | bytes, filename: str) -> list[RawTable]:
    """Read an uploaded raw file into one RawTable per usable sheet."""
    data = file if isinstance(file, (bytes, bytearray)) else file.read()
    lower = filename.lower()
    tables: list[RawTable] = []
    if lower.endswith((".csv", ".txt")):
        grid, enc = _read_csv_grid(bytes(data))
        t = _grid_to_table(filename, grid, encoding=enc)
        if t:
            if enc != "utf-8-sig":
                t.notes.append(f"File is not UTF-8; decoded as {enc}. Accented characters may need review.")
            tables.append(t)
    elif lower.endswith((".xlsx", ".xlsm")):
        grids, notes = _read_xlsx_grids(bytes(data))
        for sheet, grid in grids.items():
            t = _grid_to_table(sheet, grid)
            if t:
                t.notes.extend(notes)
                tables.append(t)
    else:
        raise ValueError("Unsupported file type. Please upload .xlsx, .xlsm or .csv "
                         "(for .xls, open it in Excel and Save As .xlsx first).")
    if not tables:
        raise ValueError("No data could be read from the file.")
    return tables


def is_usable(table: RawTable) -> bool:
    return all(table.mapping.get(f) for f in REQUIRED_SOURCE_FIELDS)


def combine_tables(tables: list[RawTable], mappings: dict[str, dict[str, str | None]] | None = None) -> pd.DataFrame:
    """Stack the selected tables into one frame with canonical column names.

    Output columns: name, designation, department, company, phone, email, location,
    linkedin, reports_to, photo (empty string when not mapped) + __source_sheet__,
    __source_row__. Original order is preserved.
    """
    frames = []
    for t in tables:
        mp = (mappings or {}).get(t.name, t.mapping)
        out = pd.DataFrame({"__source_sheet__": t.name, "__source_row__": t.df["__source_row__"].values})
        for fld in FIELD_SYNONYMS:
            col = mp.get(fld)
            out[fld] = t.df[col].values if col and col in t.df.columns else ""
        frames.append(out)
    df = pd.concat(frames, ignore_index=True)
    for c in df.columns:
        if c != "__source_row__":
            df[c] = df[c].fillna("").astype(str)
    return df
