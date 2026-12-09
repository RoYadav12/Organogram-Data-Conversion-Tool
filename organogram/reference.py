"""
Optional *reference workbook* support.

A reference is a previously curated Final workbook (same 11-column layout) for the
same organisation. It is the only place the tool can learn things the raw data
does not contain: ReportsToName, PhotoUrl, which people sit on which sheet
(including Executive Management) and the curated row order.

Reference values never overwrite raw-derived values (Name, Designation, ...);
differences are reported in the validation report instead.
"""
from __future__ import annotations

import io
from dataclasses import dataclass, field

import openpyxl
import pandas as pd

from .cleaning import fix_mojibake, norm_key, url_key
from .config import OUTPUT_COLUMNS


@dataclass
class RefRow:
    sheet: str
    order: int
    excel_row: int
    name: str
    designation: str
    department: str
    location: str
    reports_to: str
    photo: str
    url: str


@dataclass
class Reference:
    rows: list[RefRow] = field(default_factory=list)
    sheet_order: list[str] = field(default_factory=list)

    @property
    def sheets(self) -> list[str]:
        return list(self.sheet_order)


def _s(v) -> str:
    return "" if v is None else str(v)


def load_reference(data: bytes) -> Reference:
    wb = openpyxl.load_workbook(io.BytesIO(data), data_only=True)
    ref = Reference()
    for ws in wb.worksheets:
        header = [_s(c.value).strip() for c in ws[1]] if ws.max_row >= 1 else []
        if "Name" not in header or "Designation" not in header:
            continue
        idx = {h: i for i, h in enumerate(header)}
        get = lambda row, col: _s(row[idx[col]].value) if col in idx and idx[col] < len(row) else ""
        order = 0
        for r_i, row in enumerate(ws.iter_rows(min_row=2), start=2):
            name = get(row, "Name")
            if not name.strip():
                continue
            rt = get(row, "ReportsToName")
            ref.rows.append(RefRow(
                sheet=ws.title, order=order, excel_row=r_i, name=name,
                designation=get(row, "Designation"), department=get(row, "Department"),
                location=get(row, "Location"), reports_to=rt, photo=get(row, "PhotoUrl"),
                url=get(row, "LinkedinUrl"),
            ))
            order += 1
        if order:
            ref.sheet_order.append(ws.title)
    if not ref.rows:
        raise ValueError("The reference workbook has no sheets with the expected 'Name' / 'Designation' headers.")
    return ref


def match_reference(ref: Reference, people: pd.DataFrame) -> tuple[dict[int, list[RefRow]], list[RefRow]]:
    """Match every reference row to a raw record (id).

    Tiers: exact name+URL -> normalised name+URL -> URL (unique) -> normalised name (unique).
    Encoding damage in the reference (e.g. 'KasumoviÄ‡') is repaired before comparing.
    A raw record may match several reference rows (one per sheet it appears on).
    """
    by_exact: dict[tuple[str, str], list[int]] = {}
    by_nk_uk: dict[tuple[str, str], list[int]] = {}
    by_uk: dict[str, list[int]] = {}
    by_nk: dict[str, list[int]] = {}
    for rid, name, url, nk, uk in zip(people["id"], people["Name"], people["LinkedinUrl"], people["NameKey"], people["UrlKey"]):
        by_exact.setdefault((name, url.strip()), []).append(rid)
        by_nk_uk.setdefault((nk, uk), []).append(rid)
        if uk:
            by_uk.setdefault(uk, []).append(rid)
        by_nk.setdefault(nk, []).append(rid)

    hits: dict[int, list[RefRow]] = {}
    claimed: set[tuple[str, int]] = set()
    unmatched: list[RefRow] = []

    def pick(cands: list[int], sheet: str) -> int | None:
        free = [c for c in cands if (sheet, c) not in claimed]
        return free[0] if free else None

    for row in ref.rows:
        nm = fix_mojibake(row.name)
        nk, uk = norm_key(row.name), url_key(row.url)
        rid = None
        for cands in (
            by_exact.get((nm, row.url.strip()), []),
            by_nk_uk.get((nk, uk), []),
            by_uk.get(uk, []) if uk and len(by_uk.get(uk, [])) == 1 else [],
            by_nk.get(nk, []) if len(by_nk.get(nk, [])) == 1 else [],
        ):
            rid = pick(cands, row.sheet)
            if rid is not None:
                break
        if rid is None:
            unmatched.append(row)
            continue
        claimed.add((row.sheet, rid))
        hits.setdefault(rid, []).append(row)
    return hits, unmatched
