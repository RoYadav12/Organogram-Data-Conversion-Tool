"""
Validation: missing mandatory fields, duplicates, mapping / scope decisions that
need review, formatting and encoding problems, reporting-line consistency, and
(optionally) differences against a reference workbook.

Severity:  Error   - the output is wrong or unusable as it stands
           Warning - probably wrong, should be looked at
           Review  - an automatic decision / missing information that a human should confirm
           Info    - informational (kept as in the source)
"""
from __future__ import annotations

import re
from collections import defaultdict

import pandas as pd

from .cleaning import fix_mojibake, is_linkedin_profile, looks_mojibake, norm_key
from .config import (
    BOARD_SHEET, COUNTRY_SYNONYMS, EXEC_SHEET, EXPECTED_FIELDS, LEVEL_COLUMN, MANDATORY_FIELDS, NA, PURE_TITLE_PATTERN,
)
from .hierarchy import PARTIAL, UNMATCHED, most_common_spelling, title_key
from .structure import Assembled

SEVERITY_ORDER = ["Error", "Warning", "Review", "Info"]
ISSUE_COLUMNS = ["Severity", "Category", "Sheet", "Row", "Name", "Field", "Issue", "Suggested action", "SourceRow"]
_EMAIL = re.compile(r"^[^@\s]+@[^@\s]+\.[^@\s]+$")
_TEXT_FIELDS = ["Name", "Designation", "Department", "Location", "LinkedinUrl"]


class _Issues:
    def __init__(self) -> None:
        self.rows: list[dict] = []

    def add(self, sev, cat, issue, *, sheet="", row=None, name="", field="", action="", src=None):
        self.rows.append({"Severity": sev, "Category": cat, "Sheet": sheet, "Row": row, "Name": name,
                          "Field": field, "Issue": issue, "Suggested action": action, "SourceRow": src})

    def frame(self) -> pd.DataFrame:
        df = pd.DataFrame(self.rows, columns=ISSUE_COLUMNS)
        if df.empty:
            return df
        df["_s"] = df["Severity"].map({s: i for i, s in enumerate(SEVERITY_ORDER)})
        df = df.sort_values(["_s", "Category", "Sheet", "Row"], kind="stable", na_position="last").drop(columns="_s")
        return df.reset_index(drop=True)


def _fmt_names(names: list[str], limit: int = 6) -> str:
    shown = ", ".join(names[:limit])
    return shown + (f" … (+{len(names) - limit} more)" if len(names) > limit else "")


def validate(asm: Assembled) -> pd.DataFrame:
    I = _Issues()
    P = asm.people
    prep = asm.prep

    # ------------------------------------------------------------------ scope / mapping
    excl_scope = asm.excluded[asm.excluded["Reason"].astype(str).str.startswith("Appears before")]
    if len(excl_scope):
        rows = excl_scope["SourceRow"].tolist()
        I.add("Review", "Scope",
              f"{len(excl_scope)} source row(s) (source rows {min(rows)}–{max(rows)}) come before the first Board/Executive row "
              f"(source row {prep.anchor_source_row}) and were treated as a separate list: not included in the workbook.",
              action="Listed on the 'Excluded rows' tab of the validation report. Untick 'Skip rows before the first Board/Executive row' to include them.")
    user_excl = asm.excluded[asm.excluded["Reason"] == "Excluded in review"]
    if len(user_excl):
        I.add("Info", "Scope", f"{len(user_excl)} row(s) excluded during review: {_fmt_names(user_excl['Name'].tolist())}.")
    for route, n in asm.unassigned.items():
        who = P[(P["Route"] == route) & P["InScope"]]["Name"].tolist()
        I.add("Review", "Mapping", f"Department '{route}' has only {n} record(s) and no output sheet: {_fmt_names(who)}.",
              action="Assign it to a sheet in the Review tab, or leave it off (it still appears on Executive Management if selected there).")
    for route in sorted(asm.auto_named):
        I.add("Review", "Mapping", f"Department '{route}' is new: sheet '{asm.dept_map[route]}' was generated automatically.",
              action="Rename it in the Review tab (Department → Sheet table) if needed.")

    # ------------------------------------------------------------------ executive management
    if EXEC_SHEET in asm.sheets:
        meta = asm.meta[EXEC_SHEET]
        sug = [asm.people.at[i, "Name"] for i in meta["id"] if i in asm.suggested_exec_ids]
        if prep.reference is not None and not sug:
            I.add("Info", "Structure", "Executive Management membership was taken from the reference workbook.")
        else:
            I.add("Review", "Structure",
                  "Executive Management membership cannot be derived from raw data. Members were pre-selected from executive titles "
                  f"(C-level, President, EVP){' – ' + _fmt_names(sug, 8) if sug else ''}.",
                  sheet=EXEC_SHEET, action="Confirm or change the member list in the Review tab.")

    if asm.cross_listed:
        who = [asm.people.at[r, "Name"] for _, r in asm.cross_listed]
        I.add("Review", "Structure",
              f"By the convention seen in the reference Final, President-level executives are also listed first on '{asm.cross_listed[0][0]}': {_fmt_names(who)}.",
              sheet=asm.cross_listed[0][0], action="Switch off 'List Presidents on Operations Org' in the options if this does not apply to this organisation.")

    # ------------------------------------------------------------------ per-row checks
    names_seen: dict[str, list[tuple[str, int, int]]] = defaultdict(list)
    multi_sheet: dict[int, list[str]] = defaultdict(list)
    no_delim_by_sheet: dict[str, list[str]] = defaultdict(list)
    loc_variants: dict[str, dict[str, int]] = defaultdict(lambda: defaultdict(int))

    for sheet, df in asm.sheets.items():
        meta = asm.meta[sheet]
        for i, (rec, m) in enumerate(zip(df.to_dict("records"), meta.to_dict("records"))):
            row, rid, name = i + 2, m["id"], rec["Name"]
            src = m["SourceRow"]
            multi_sheet[rid].append(sheet)
            names_seen[sheet].append((norm_key(name), row, rid))

            for f in MANDATORY_FIELDS:
                if not str(rec[f]).strip():
                    I.add("Error", "Missing data", f"Mandatory field '{f}' is empty.", sheet=sheet, row=row, name=name, field=f,
                          action="Complete it in the source file and re-run.", src=src)
            for f in EXPECTED_FIELDS:
                if not str(rec[f]).strip():
                    I.add("Warning", "Missing data", f"'{f}' is empty.", sheet=sheet, row=row, name=name, field=f, src=src)

            for f in _TEXT_FIELDS:
                v = str(rec[f])
                if not v:
                    continue
                if re.search(r"[\r\n]", v):
                    I.add("Warning", "Formatting", "Contains a line break.", sheet=sheet, row=row, name=name, field=f,
                          action="Enable 'Trim whitespace' to remove it.", src=src)
                elif v != v.strip():
                    I.add("Info", "Formatting", "Leading/trailing space (kept as in source).", sheet=sheet, row=row, name=name, field=f,
                          action="Enable 'Trim whitespace' to remove it.", src=src)
                if re.search(r" {2,}", v.strip()):
                    I.add("Info", "Formatting", "Repeated spaces inside the text.", sheet=sheet, row=row, name=name, field=f,
                          action="Enable 'Collapse repeated spaces' to tidy.", src=src)
                if f != "LinkedinUrl":
                    if "�" in v or "?" in v:
                        I.add("Warning", "Encoding", "Contains '?' / replacement character - a special character was probably lost in the source.",
                              sheet=sheet, row=row, name=name, field=f, action="Correct the text in the source file.", src=src)
                    if looks_mojibake(v):
                        I.add("Warning", "Encoding", f"Looks like garbled encoding (should be '{fix_mojibake(v)}').",
                              sheet=sheet, row=row, name=name, field=f, action="Correct the text in the source file.", src=src)

            url = str(rec["LinkedinUrl"]).strip()
            if url:
                if "licdn.com/dms/image" in url.lower() or re.search(r"\.(jpe?g|png|gif|webp)(\?|$)", url, re.I):
                    I.add("Warning", "Formatting", "LinkedinUrl points to an image, not a profile.", sheet=sheet, row=row, name=name,
                          field="LinkedinUrl", action="Replace with the person's profile URL (and use the image as PhotoUrl).", src=src)
                elif not is_linkedin_profile(url):
                    I.add("Warning", "Formatting", "LinkedinUrl is not a LinkedIn profile URL (company/other page).", sheet=sheet, row=row,
                          name=name, field="LinkedinUrl", action="Check the link.", src=src)
                elif not re.match(r"^https?://", url, re.I):
                    I.add("Info", "Formatting", "LinkedinUrl has no https:// prefix.", sheet=sheet, row=row, name=name, field="LinkedinUrl",
                          action="Enable 'Normalise LinkedIn URLs'.", src=src)
                if re.search(r"\?(isSelfProfile|originalSubdomain|trk)=", url, re.I):
                    I.add("Info", "Formatting", "LinkedinUrl contains a tracking query string.", sheet=sheet, row=row, name=name,
                          field="LinkedinUrl", action="Enable 'Normalise LinkedIn URLs' to strip it.", src=src)
            email = str(rec["Email"]).strip()
            if email and email != NA and not _EMAIL.match(email):
                I.add("Warning", "Formatting", "Email does not look valid.", sheet=sheet, row=row, name=name, field="Email", src=src)

            loc = str(rec["Location"]).strip()
            if loc:
                tail = loc.rsplit(",", 1)[-1].strip().lower()
                canon = COUNTRY_SYNONYMS.get(tail, tail)
                loc_variants[canon][loc.rsplit(",", 1)[-1].strip()] += 1

            # a title that is not in the user's hierarchy gets NO level; it is flagged, never guessed
            if m["LevelStatus"] in (PARTIAL, UNMATCHED):
                I.add("Review", "Hierarchy",
                      f"No hierarchy level assigned to '{str(P.at[rid, 'TitleBeforeSplit']).strip()}': {m['LevelNote']}.",
                      sheet=sheet, row=row, name=name, field="Designation",
                      action="Add this title to the Hierarchy Configuration (or use 'Titles without a hierarchy level' in the Review tab) "
                             "and press Process Data again.", src=src)

            notes = P.at[rid, "SplitNotes"]
            if "comma_no_space" in notes:
                I.add("Review", "Transformation", "Designation has a comma without a following space, so it was NOT split into Designation | Department.",
                      sheet=sheet, row=row, name=name, field="Designation", action="Check the source value.", src=src)
            if "first_segment_not_title" in notes:
                I.add("Review", "Transformation", "Text before the first ', ' does not look like a job title; it was still used as the Designation.",
                      sheet=sheet, row=row, name=name, field="Designation", action="Check the split.", src=src)
            if "multi_title" in notes and "combined_titles_split" not in notes:
                I.add("Info", "Transformation", "Several consecutive titles were kept together in Designation.", sheet=sheet, row=row,
                      name=name, field="Designation", src=src)
            if "combined_titles_split" in notes:
                I.add("Info", "Transformation", f"Several titles were combined in one designation ('{rec['Designation']}' + additions in Department); "
                      "the first title stays in Designation and the others were added to Department.", sheet=sheet, row=row, name=name,
                      field="Designation", src=src)
            if "no_delimiter" in notes:
                no_delim_by_sheet[sheet].append(name)
                if rec["Designation"].strip() and not PURE_TITLE_PATTERN.match(rec["Designation"]):
                    I.add("Review", "Transformation",
                          "Designation is not a plain title and has no ', ' separator, so it was not split; Department comes from the source Department column.",
                          sheet=sheet, row=row, name=name, field="Designation", action="Check whether a function is embedded in the title.", src=src)

    # one summary line listing each distinct title that has no level (same title in different spellings = one entry)
    unlevelled: dict[tuple, list[str]] = defaultdict(list)
    seen_ids: set[int] = set()
    for sheet, df in asm.sheets.items():
        for rec, m in zip(df.to_dict("records"), asm.meta[sheet].to_dict("records")):
            if m["LevelStatus"] in (PARTIAL, UNMATCHED) and m["id"] not in seen_ids:
                seen_ids.add(m["id"])
                full = str(P.at[m["id"], "TitleBeforeSplit"])      # the title as written, before it was separated
                unlevelled[title_key(full)].append(full.strip())
    if unlevelled:
        parts = [f"'{most_common_spelling(titles)}' ×{len(titles)}" for titles in sorted(unlevelled.values(), key=lambda t: -len(t))]
        I.add("Review", "Hierarchy",
              f"{len(seen_ids)} person(s) have a title that is not in the Hierarchy Configuration, so their {LEVEL_COLUMN} is blank: "
              f"{_fmt_names(parts, 10)}.",
              action="Give these titles a level in the Hierarchy Configuration and press Process Data again.")

    for sheet, who in no_delim_by_sheet.items():
        I.add("Info", "Transformation", f"{len(who)} row(s) had no ', ' in Designation, so Department was taken from the source Department column: {_fmt_names(who)}.",
              sheet=sheet)

    # location naming consistency
    for canon, variants in loc_variants.items():
        if len(variants) > 1:
            txt = "; ".join(f"'{k}' ×{v}" for k, v in sorted(variants.items(), key=lambda kv: -kv[1]))
            I.add("Info", "Formatting", f"Country written in different ways: {txt}.",
                  action="Enable 'Standardise country names' if you want one form.")

    # ------------------------------------------------------------------ duplicates
    for sheet, items in names_seen.items():
        groups: dict[str, list[tuple[int, int]]] = defaultdict(list)
        for nk, row, rid in items:
            groups[nk].append((row, rid))
        for nk, lst in groups.items():
            if len(lst) > 1:
                rows = [r for r, _ in lst]
                df = asm.sheets[sheet]
                identical = len({tuple(df.iloc[r - 2][["Name", "Designation", "Department", "LinkedinUrl"]]) for r in rows}) == 1
                I.add("Error" if identical else "Warning", "Duplicate",
                      ("Exact duplicate rows" if identical else "Same name appears more than once") + f" on this sheet (rows {', '.join(map(str, rows))}).",
                      sheet=sheet, row=rows[0], name=df.iloc[rows[0] - 2]["Name"], field="Name",
                      action="Remove the extra row(s) in the source." if identical else "Check if these are the same person.")
    scope = P[P["InScope"]]
    for (nk, uk), grp in scope.groupby(["NameKey", "UrlKey"]):
        if len(grp) > 1 and nk:
            I.add("Info", "Duplicate", f"Same person appears in {len(grp)} source rows (source rows {', '.join(map(str, grp['SourceRow']))}): "
                  f"{_fmt_names(grp['Designation'].str.strip().tolist())}. Kept as separate records.", name=grp.iloc[0]["Name"])
    for uk, grp in scope[scope["UrlKey"] != ""].groupby("UrlKey"):
        if grp["NameKey"].nunique() > 1:
            profile = is_linkedin_profile(grp.iloc[0]["LinkedinUrl"])
            I.add("Warning" if profile else "Info", "Duplicate",
                  f"The same {'LinkedIn profile' if profile else 'non-profile'} URL is used by {grp['NameKey'].nunique()} different people: {_fmt_names(grp['Name'].tolist())}.",
                  field="LinkedinUrl", action="Check the links." if profile else "")
    multi = {rid: s for rid, s in multi_sheet.items() if len(s) > 1}
    if multi:
        I.add("Info", "Structure", f"{len(multi)} people are listed on more than one sheet (normal for executives who lead a function): "
              f"{_fmt_names([P.at[r, 'Name'] for r in multi], 8)}.")

    # ------------------------------------------------------------------ reporting lines
    for sheet, df in asm.sheets.items():
        meta = asm.meta[sheet]
        names = df["Name"].tolist()
        index = {norm_key(n): i for i, n in enumerate(names)}
        parent: dict[int, int | None] = {}
        blank = 0
        for i, rec in enumerate(df.to_dict("records")):
            rt = str(rec["ReportsToName"]).strip()
            if not rt:
                blank += 1
                parent[i] = None
                continue
            j = index.get(norm_key(rt))
            parent[i] = j
            if j is None:
                I.add("Warning", "Reporting line", f"Manager '{rt}' is not on this sheet or in the data.", sheet=sheet, row=i + 2,
                      name=rec["Name"], field="ReportsToName", action="Check the spelling or add the manager.", src=meta.at[i, "SourceRow"])
            elif j == i:
                I.add("Error", "Reporting line", "Reports to themselves.", sheet=sheet, row=i + 2, name=rec["Name"], field="ReportsToName",
                      src=meta.at[i, "SourceRow"])
            else:
                lr, lm = meta.at[i, "Level"], meta.at[j, "Level"]
                if pd.notna(lr) and pd.notna(lm) and lm > lr:
                    I.add("Warning", "Reporting line",
                          f"Manager '{names[j]}' ({meta.at[j, 'LevelLabel']}) is less senior than the report ({meta.at[i, 'LevelLabel']}).",
                          sheet=sheet, row=i + 2, name=rec["Name"], field="ReportsToName", action="Check the reporting line.", src=meta.at[i, "SourceRow"])
        for i in range(len(df)):                                   # cycles
            seen, cur = set(), i
            while cur is not None and cur not in seen:
                seen.add(cur)
                cur = parent.get(cur)
            if cur is not None and cur == i:
                I.add("Error", "Reporting line", "Reporting loop: this person is their own (indirect) manager.", sheet=sheet, row=i + 2,
                      name=names[i], field="ReportsToName")
        n = len(df)
        if n:
            src_kinds = sorted({s for s in meta["RtSource"] if s})
            if blank == n and not src_kinds:
                I.add("Review", "Reporting line", f"No reporting lines available for any of the {n} rows (the source has no ReportsTo information).",
                      sheet=sheet, action="Fill ReportsToName in the Review tab or provide a reference workbook.")
            elif blank:
                I.add("Review", "Reporting line",
                      f"{blank} of {n} row(s) have no ReportsToName (normal for top-of-sheet rows; otherwise missing information).",
                      sheet=sheet, action="Complete in the Review tab if needed.")
    for sheet, mgr, rid in asm.added_managers:
        I.add("Info", "Reporting line", f"'{P.at[mgr, 'Name']}' was added to this sheet because '{P.at[rid, 'Name']}' reports to them.", sheet=sheet,
              name=P.at[mgr, "Name"])

    # ------------------------------------------------------------------ reference comparison
    if prep.reference is not None:
        ref_by = {(h.sheet, rid): h for rid, hs in prep.ref_hits.items() for h in hs}
        pairs = [("Name", "name"), ("Designation", "designation"), ("Department", "department"), ("Location", "location"), ("LinkedinUrl", "url")]
        for sheet, df in asm.sheets.items():
            meta = asm.meta[sheet]
            for i, rec in enumerate(df.to_dict("records")):
                h = ref_by.get((sheet, meta.at[i, "id"]))
                if not h:
                    continue
                for col, attr in pairs:
                    out_v, ref_v = str(rec[col]), str(getattr(h, attr))
                    if out_v != ref_v:
                        dmg = looks_mojibake(ref_v) and fix_mojibake(ref_v) == out_v
                        I.add("Info", "Reference", ("Reference value has garbled encoding; output keeps the correct text." if dmg
                                                    else "Source value differs from the reference workbook (reference may have been edited by hand).")
                              + f" source='{out_v}' | reference='{ref_v}'", sheet=sheet, row=i + 2, name=rec["Name"], field=col,
                              src=meta.at[i, "SourceRow"])
        new = [P.at[rid, "Name"] for rid in P["id"] if P.at[rid, "InScope"] and rid not in prep.ref_hits and rid not in asm.excluded["id"].values]
        if new:
            I.add("Info", "Reference", f"{len(new)} in-scope record(s) are not in the reference workbook and were placed by rule: {_fmt_names(new)}.")
        if prep.ref_unmatched:
            I.add("Review", "Reference", f"{len(prep.ref_unmatched)} reference row(s) could not be matched to any raw record: "
                  f"{_fmt_names([r.name for r in prep.ref_unmatched])}.", action="They are not in the output.")

    return I.frame()


def summarise(issues: pd.DataFrame) -> dict[str, int]:
    out = {s: 0 for s in SEVERITY_ORDER}
    if len(issues):
        for k, v in issues["Severity"].value_counts().items():
            out[k] = int(v)
    return out
