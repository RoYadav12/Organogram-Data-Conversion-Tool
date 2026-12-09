"""
Organisational structure: scope, sheet routing, Executive Management membership,
reporting lines, manager closure and ordering.

Design principle: derive only what the data supports. Everything that cannot be
derived (ReportsToName, PhotoUrl, who is on the executive team) is either taken
from an explicit source (a raw column, a reference workbook, the user's review
edits, the Board rule) or left blank and flagged.
"""
from __future__ import annotations

import re
from dataclasses import dataclass, field

import pandas as pd

from .cleaning import norm_key, transform_record, url_key
from .config import (
    ANCHOR_SHEETS, BOARD_SHEET, CEO_PATTERN, CHAIR_PATTERN, CROSS_LIST_PATTERN, CROSS_LIST_SHEET,
    EXCEL_SHEETNAME_MAX, EXEC_SHEET, EXEC_TITLE_PATTERNS, KNOWN_SHEET_ORDER, LEVEL_COLUMN, OUTPUT_COLUMNS,
    SHEET_ALIASES, SHEET_SUFFIX, ProcessOptions,
)
from .hierarchy import HierarchyConfig
from .reference import Reference, RefRow, match_reference


# --------------------------------------------------------------------------
# Data classes
# --------------------------------------------------------------------------
@dataclass
class Prepared:
    people: pd.DataFrame
    options: ProcessOptions
    reference: Reference | None = None
    ref_hits: dict[int, list[RefRow]] = field(default_factory=dict)
    ref_unmatched: list[RefRow] = field(default_factory=list)
    anchor_source_row: int | None = None


@dataclass
class Decisions:
    """User review decisions. Empty = pure automatic behaviour."""
    dept_map: dict[str, str] = field(default_factory=dict)            # route key -> sheet ('' = no sheet)
    exec_ids: set[int] | None = None                                   # None = automatic suggestion
    exclude_ids: set[int] = field(default_factory=set)
    rt_edits: dict[tuple[str, int], str] = field(default_factory=dict)      # (sheet, id) -> manager ('' = none)
    photo_edits: dict[tuple[str, int], str] = field(default_factory=dict)   # (sheet, id) -> url


@dataclass
class Assembled:
    sheets: dict[str, pd.DataFrame]          # output frames (OUTPUT_COLUMNS)
    meta: dict[str, pd.DataFrame]            # aligned provenance per output row
    people: pd.DataFrame
    dept_map: dict[str, str]
    auto_named: set[str]
    unassigned: dict[str, int]
    default_exec_ids: set[int]
    suggested_exec_ids: set[int]
    exec_ids: set[int]
    added_managers: list[tuple[str, int, int]]   # (sheet, manager id, first subordinate id)
    excluded: pd.DataFrame
    prep: Prepared
    cross_listed: list[tuple[str, int]] = field(default_factory=list)   # (sheet, id) listed by convention


# --------------------------------------------------------------------------
# Helpers
# --------------------------------------------------------------------------
def route_key(text: str) -> str:
    return re.sub(r"\s+", " ", (text or "").strip().lower())


def safe_sheet_name(name: str, taken: set[str] | None = None) -> str:
    n = re.sub(r"[\[\]\:\*\?\/\\]", " ", name or "").strip().strip("'")
    n = re.sub(r"\s+", " ", n)[:EXCEL_SHEETNAME_MAX].strip() or "Sheet"
    if taken:
        base, i = n, 2
        while n.lower() in {t.lower() for t in taken}:
            suffix = f" {i}"
            n = base[: EXCEL_SHEETNAME_MAX - len(suffix)] + suffix
            i += 1
    return n


def is_exec_candidate(designation: str) -> bool:
    return any(p.search((designation or "").strip()) for p in EXEC_TITLE_PATTERNS)


def surname_key(name: str) -> tuple[str, str]:
    base = re.sub(r"\(.*?\)", "", (name or "").split(",")[0]).strip()
    toks = base.split()
    return (toks[-1].lower() if toks else "", base.lower())


def _unique(seq):
    seen, out = set(), []
    for x in seq:
        if x not in seen:
            seen.add(x)
            out.append(x)
    return out


# --------------------------------------------------------------------------
# Step 1: prepare (transform every raw record, detect scope, match reference)
# --------------------------------------------------------------------------
def prepare(raw: pd.DataFrame, options: ProcessOptions | None = None,
            reference: Reference | None = None) -> Prepared:
    opts = options or ProcessOptions()
    matcher = (opts.hierarchy or HierarchyConfig.default()).matcher()    # raises a readable error if the config is invalid
    rows = []
    for i, r in enumerate(raw.to_dict("records")):
        t = transform_record(r, opts.clean, matcher)
        t.update(id=i, SourceSheet=r.get("__source_sheet__", ""), SourceRow=r.get("__source_row__", i + 2))
        rows.append(t)
    people = pd.DataFrame(rows)
    people["NameKey"] = people["Name"].map(norm_key)
    people["UrlKey"] = people["LinkedinUrl"].map(url_key)
    people["Route"] = [route_key(rd) or route_key(d) for rd, d in zip(people["RawDepartment"], people["Department"])]

    ref_hits, ref_unmatched = ({}, [])
    if reference is not None:
        ref_hits, ref_unmatched = match_reference(reference, people)

    # Scope: rows before the first Board/Executive row are a separate list (see README).
    in_scope = [True] * len(people)
    anchor_idx = None
    anchor_routes = people["Route"]
    if "__source_department__" in raw.columns:
        # departments were mapped from titles: the layout of the FILE (where its Board/Executive block starts) is judged on the
        # Department the file itself had, not on the mapped one
        anchor_routes = [route_key(o) or route_key(d) for o, d in zip(raw["__source_department__"], people["Department"])]
    for i, route in enumerate(anchor_routes):
        if SHEET_ALIASES.get(route) in ANCHOR_SHEETS:
            anchor_idx = i
            break
    if opts.skip_rows_before_anchor and anchor_idx is not None:
        for i in range(anchor_idx):
            in_scope[i] = False
    for rid in ref_hits:                     # a reference match always brings the record into scope
        in_scope[rid] = True
    people["InScope"] = in_scope
    anchor_row = int(people.loc[anchor_idx, "SourceRow"]) if anchor_idx is not None else None
    return Prepared(people=people, options=opts, reference=reference, ref_hits=ref_hits,
                    ref_unmatched=ref_unmatched, anchor_source_row=anchor_row)


# --------------------------------------------------------------------------
# Step 2: department -> sheet map
# --------------------------------------------------------------------------
def default_dept_map(scope: pd.DataFrame, opts: ProcessOptions):
    """Route key -> sheet. Known aliases first; new departments with enough people get
    '<Department> Org'; tiny departments get no sheet (flagged for review)."""
    dmap: dict[str, str] = {}
    auto_named: set[str] = set()
    unassigned: dict[str, int] = {}
    counts = scope["Route"].value_counts().to_dict()
    first_text: dict[str, str] = {}
    for route, raw in zip(scope["Route"], scope["RawDepartment"].where(scope["RawDepartment"].str.strip() != "", scope["Department"])):
        first_text.setdefault(route, raw.strip())
    taken: set[str] = set(SHEET_ALIASES.values())
    for route in counts:
        if not route:
            continue
        if route in SHEET_ALIASES:
            dmap[route] = SHEET_ALIASES[route]
        elif counts[route] >= opts.min_rows_for_sheet:
            name = safe_sheet_name(f"{first_text[route]}{SHEET_SUFFIX}", taken)
            taken.add(name)
            dmap[route] = name
            auto_named.add(route)
        else:
            dmap[route] = ""
            unassigned[route] = counts[route]
    return dmap, auto_named, unassigned


# --------------------------------------------------------------------------
# Step 3: assemble sheets
# --------------------------------------------------------------------------
def assemble(prep: Prepared, dec: Decisions | None = None) -> Assembled:
    dec = dec or Decisions()
    opts = prep.options
    P = prep.people
    names = P["Name"].tolist()
    nkeys = P["NameKey"].tolist()

    in_play = [rid for rid in P["id"] if P.at[rid, "InScope"] and rid not in dec.exclude_ids]
    scope = P.loc[in_play]

    dmap_default, auto_named, unassigned = default_dept_map(scope, opts)
    dmap = {**dmap_default, **dec.dept_map}
    unassigned = {k: v for k, v in unassigned.items() if not dmap.get(k)}

    # ---- sheets per record ------------------------------------------------
    base: dict[int, list[str]] = {}
    default_exec: set[int] = set()
    suggested: set[int] = set()
    for rid in in_play:
        hits = prep.ref_hits.get(rid)
        if hits:
            shs = _unique(h.sheet for h in hits)
        else:
            s = dmap.get(P.at[rid, "Route"], "")
            shs = [s] if s else []
        if EXEC_SHEET in shs:
            default_exec.add(rid)
            shs = [x for x in shs if x != EXEC_SHEET]
        base[rid] = shs
        if (not hits and opts.suggest_exec_members and BOARD_SHEET not in shs
                and is_exec_candidate(P.at[rid, "Designation"])):
            default_exec.add(rid)
            suggested.add(rid)
    exec_ids = {i for i in (dec.exec_ids if dec.exec_ids is not None else default_exec) if i in base}

    # Convention from the Final: Presidents are also listed (first) on the Operations sheet.
    cross: set[tuple[str, int]] = set()
    if opts.cross_list_presidents and CROSS_LIST_SHEET in dmap.values():
        for rid in in_play:
            if (not prep.ref_hits.get(rid) and CROSS_LIST_PATTERN.search(P.at[rid, "Designation"].strip())
                    and CROSS_LIST_SHEET not in base[rid] and BOARD_SHEET not in base[rid]):
                base[rid] = base[rid] + [CROSS_LIST_SHEET]
                cross.add((CROSS_LIST_SHEET, rid))

    sheets_of = {rid: base[rid] + ([EXEC_SHEET] if rid in exec_ids else []) for rid in in_play}
    all_sheets = _unique(s for rid in in_play for s in sheets_of[rid])

    # ---- sheet order ------------------------------------------------------
    order: list[str] = []
    for fixed in (BOARD_SHEET, EXEC_SHEET):
        if fixed in all_sheets:
            order.append(fixed)
    if prep.reference:
        order += [s for s in prep.reference.sheet_order if s in all_sheets and s not in order]
    order += [s for s in KNOWN_SHEET_ORDER if s in all_sheets and s not in order]
    order += [s for s in all_sheets if s not in order]

    ref_rank: dict[str, dict[int, int]] = {}
    ref_row: dict[tuple[str, int], RefRow] = {}
    for rid, hits in prep.ref_hits.items():
        for h in hits:
            ref_row[(h.sheet, rid)] = h
            ref_rank.setdefault(h.sheet, {})[rid] = h.order

    # ---- membership + order ----------------------------------------------
    def level_of(rid: int) -> float:
        v = P.at[rid, "Level"]
        return float("inf") if pd.isna(v) else float(v)                  # titles without a level go last

    def by_level(ids: list[int]) -> list[int]:
        # stable: people on the same level (and unmatched titles) keep their source order
        return sorted(ids, key=level_of) if opts.sort_by_hierarchy else ids

    members: dict[str, list[int]] = {}
    for s in order:
        ids = [rid for rid in in_play if s in sheets_of[rid]]            # raw order
        if s in ref_rank:
            ids = _merge_order(ids, ref_rank[s])                         # a curated reference order is never re-sorted
        elif any((s, r) in cross for r in ids):
            ids = by_level([r for r in ids if (s, r) in cross]) + by_level([r for r in ids if (s, r) not in cross])
        elif s == EXEC_SHEET:
            ids = sorted(ids, key=lambda r: ((level_of(r) if opts.sort_by_hierarchy else 0),
                                             not CEO_PATTERN.search(P.at[r, "Designation"].strip())) + surname_key(names[r]))
        else:
            ids = by_level(ids)
        members[s] = ids

    # ---- reporting lines --------------------------------------------------
    chair_of: dict[str, int | None] = {}
    if opts.apply_board_rule:
        for s in order:
            if s == BOARD_SHEET:
                chairs = [r for r in members[s] if CHAIR_PATTERN.search(P.at[r, "TitleBeforeSplit"])]
                chair_of[s] = chairs[0] if len(chairs) == 1 else None

    def rt_for(sheet: str, rid: int) -> tuple[str, str]:
        if (sheet, rid) in dec.rt_edits:
            return dec.rt_edits[(sheet, rid)], "review edit"
        h = ref_row.get((sheet, rid))
        if h is not None:
            return h.reports_to, "reference workbook"
        src = P.at[rid, "ReportsToName"]
        if str(src).strip():
            return str(src), "source column"
        chair = chair_of.get(sheet)
        if chair is not None and chair != rid:
            return names[chair], "board rule"
        return "", ""

    by_nk: dict[str, list[int]] = {}
    for rid in in_play:
        by_nk.setdefault(nkeys[rid], []).append(rid)

    def find_on_sheet(sheet: str, text: str, ids: list[int]) -> int | None:
        k = norm_key(text)
        hit = [r for r in ids if nkeys[r] == k]
        return hit[0] if hit else None

    added: list[tuple[str, int, int]] = []
    if opts.add_missing_managers:
        for s in order:
            ids = members[s]
            have = set(ids)
            extra: list[int] = []
            for rid in list(ids):
                text, _ = rt_for(s, rid)
                if not text.strip() or find_on_sheet(s, text, ids + extra) is not None:
                    continue
                cands = [c for c in by_nk.get(norm_key(text), []) if c not in have]
                if not cands:
                    continue
                # prefer the record that sits on Executive Management, else the earliest
                cands.sort(key=lambda c: (c not in exec_ids, c))
                mgr = cands[0]
                extra.append(mgr)
                have.add(mgr)
                added.append((s, mgr, rid))
            if extra:
                members[s] = sorted(extra) + ids

    # ---- build output frames ---------------------------------------------
    sheets: dict[str, pd.DataFrame] = {}
    metas: dict[str, pd.DataFrame] = {}
    added_set = {(s, m) for s, m, _ in added}
    for s in order:
        ids = members[s]
        rows, meta = [], []
        for rid in ids:
            rec = P.loc[rid]
            text, rt_src = rt_for(s, rid)
            if text.strip():
                m = find_on_sheet(s, text, ids)
                if m is not None:
                    text = names[m]                       # canonical spelling of the manager's name
            photo, photo_src = "", ""
            if (s, rid) in dec.photo_edits:
                photo, photo_src = dec.photo_edits[(s, rid)], "review edit"
            elif (s, rid) in ref_row and ref_row[(s, rid)].photo.strip():
                photo, photo_src = ref_row[(s, rid)].photo, "reference workbook"
            elif str(rec["PhotoUrl"]).strip():
                photo, photo_src = rec["PhotoUrl"], "source column"
            row = {c: rec[c] for c in OUTPUT_COLUMNS}
            row["ReportsToName"] = text
            row["PhotoUrl"] = photo
            if opts.add_level_column:
                row[LEVEL_COLUMN] = rec["Level"]
            rows.append(row)
            meta.append({
                "id": rid, "SourceRow": rec["SourceRow"], "SourceSheet": rec["SourceSheet"],
                "RtSource": rt_src, "PhotoSource": photo_src, "Level": rec["Level"],
                "LevelLabel": rec["LevelLabel"], "LevelStatus": rec["LevelStatus"], "LevelNote": rec["LevelNote"],
                "ManagerAdded": (s, rid) in added_set,
                "ExecSuggested": s == EXEC_SHEET and rid in suggested,
                "InReference": (s, rid) in ref_row,
            })
        out_cols = OUTPUT_COLUMNS + ([LEVEL_COLUMN] if opts.add_level_column else [])
        frame = pd.DataFrame(rows, columns=out_cols)
        if opts.add_level_column:
            frame[LEVEL_COLUMN] = pd.to_numeric(frame[LEVEL_COLUMN], errors="coerce").astype("Int64")
        sheets[s] = frame
        metas[s] = pd.DataFrame(meta)

    excluded = P[~P["InScope"] | P["id"].isin(dec.exclude_ids)].copy()
    excluded["Reason"] = pd.Series(
        ["Excluded in review" if rid in dec.exclude_ids else "Appears before the first Board/Executive row (separate list)"
         for rid in excluded["id"]], index=excluded.index, dtype=object)
    return Assembled(sheets=sheets, meta=metas, people=P, dept_map=dmap, auto_named=auto_named,
                     unassigned=unassigned, default_exec_ids=default_exec, suggested_exec_ids=suggested,
                     exec_ids=exec_ids, added_managers=added, excluded=excluded, prep=prep,
                     cross_listed=sorted(cross, key=lambda t: t[1]))


def _merge_order(native: list[int], rank: dict[int, int]) -> list[int]:
    """Reference order wins for known people; unknown people are slotted after their
    nearest preceding neighbour in raw order."""
    known = sorted([i for i in native if i in rank], key=lambda i: rank[i])
    out = list(known)
    placed = set(out)
    for pos, u in enumerate(native):
        if u in placed:
            continue
        prev = next((x for x in reversed(native[:pos]) if x in placed), None)
        out.insert(out.index(prev) + 1 if prev is not None else 0, u)
        placed.add(u)
    return out
