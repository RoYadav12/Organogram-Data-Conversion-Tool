"""
Full pipeline page: raw data -> department mapping -> hierarchy levels -> department sheets -> Final Excel.

Workflow:  Upload raw Excel/CSV -> Department mapping (7 departments) -> Process Data -> Preview + Validation
           -> (optional) Review & edit -> Download Final Excel
"""
from __future__ import annotations

import hashlib
from pathlib import Path

import pandas as pd
import streamlit as st

import _bootstrap  # noqa: F401  (makes the organogram/ and departments/ packages importable)
from departments.classifier import CHECK, DEPARTMENTS, load_custom_rules
from departments.stage import (
    MappedPerson, apply_edits, mapping_report_workbook, mapping_summary, overrides_from, ignored_custom_rules, map_raw_departments,
)
from organogram.config import (
    EXEC_SHEET, FIELD_LABELS, CleanOptions, ProcessOptions,
)
from organogram.hierarchy import PARTIAL, UNMATCHED, HierarchyConfig, append_titles, unlevelled_table
from organogram.ingest import combine_tables, is_usable, read_raw
from organogram.pipeline import RULES, Result, build_prepared, run
from organogram.structure import Decisions

APP_DIR = Path(__file__).resolve().parent
SAMPLE_RAW = APP_DIR / "samples" / "Vertiv_Raw_Data.csv"
HIER_FILE = APP_DIR / "hierarchy_config.json"      # "Save as my default" writes here
CUSTOM_RULES_FILE = APP_DIR / "departments" / "custom_rules.csv"

st.markdown(
    """
    <style>
      .block-container {padding-top: 2rem; max-width: 1400px;}
      .step {font-size: .78rem; letter-spacing: .08em; text-transform: uppercase; color: #6b7280; margin-bottom: .1rem;}
      div[data-testid="stMetric"] {background: rgba(128,128,128,.08); border-radius: 10px; padding: .6rem .9rem;}
      .small-note {color: #6b7280; font-size: .85rem;}
    </style>
    """,
    unsafe_allow_html=True,
)

SEV_ICON = {"Error": "🔴", "Warning": "🟠", "Review": "🔵", "Info": "⚪"}


# --------------------------------------------------------------------------
# Session helpers
# --------------------------------------------------------------------------
def _ss(key, default=None):
    return st.session_state.get(key, default)


def _fingerprint(*parts) -> str:
    h = hashlib.md5()
    for p in parts:
        h.update(repr(p).encode("utf-8", "ignore"))
    return h.hexdigest()


@st.cache_data(show_spinner=False)
def _read(raw: bytes, name: str):
    return read_raw(raw, name)


# --------------------------------------------------------------------------
# Header
# --------------------------------------------------------------------------
st.title("Organogram Tool")
st.caption("Upload raw organogram data → map departments (7 departments) → apply the hierarchy → check the validation summary → "
           "download the structured Final workbook. One upload, one result.")

# --------------------------------------------------------------------------
# Hierarchy Configuration (user-defined seniority order - nothing is hard-coded)
# --------------------------------------------------------------------------
def _initial_hierarchy() -> HierarchyConfig:
    """The user's saved configuration if there is one, otherwise the built-in starting point."""
    if HIER_FILE.exists():
        try:
            return HierarchyConfig.load(HIER_FILE)
        except Exception:               # noqa: BLE001 - a damaged file must never stop the tool from starting
            pass
    return HierarchyConfig.default()


def _set_hierarchy(cfg: HierarchyConfig) -> None:
    """Replace what the editor shows. Only called from button callbacks (before the editor is drawn)."""
    st.session_state["hier_frame"] = cfg.to_frame()
    st.session_state["hier_allow_shared"] = cfg.allow_shared_levels
    st.session_state["hier_ver"] = st.session_state.get("hier_ver", 0) + 1     # new key = editor starts from the new table


def _cb_reset() -> None:
    _set_hierarchy(HierarchyConfig.default())
    st.session_state["hier_msg"] = ("info", "Reset to the built-in starting point. Press **Save as my default** to keep it.")


def _cb_upload() -> None:
    f = st.session_state.get("hier_upload")
    if f is None:
        return
    try:
        _set_hierarchy(HierarchyConfig.from_json(f.getvalue()))
        st.session_state["hier_msg"] = ("success", f"Loaded **{f.name}**.")
    except ValueError as exc:
        st.session_state["hier_msg"] = ("error", str(exc))


def _cb_add_titles() -> None:
    add, cur = st.session_state.get("hier_add_df"), st.session_state.get("hier_current_frame")
    if add is None or cur is None:
        return
    table, n = append_titles(cur, add)
    if n:
        st.session_state["hier_frame"] = table
        st.session_state["hier_ver"] = st.session_state.get("hier_ver", 0) + 1
        st.session_state["hier_msg"] = ("success", f"Added {n} title(s) to the Hierarchy Configuration. "
                                                   "Press **Process Data** again to apply them.")


if "hier_frame" not in st.session_state:
    _cfg0 = _initial_hierarchy()
    st.session_state.update(hier_frame=_cfg0.to_frame(), hier_allow_shared=_cfg0.allow_shared_levels, hier_ver=0)

with st.expander("⚙️ Hierarchy Configuration - set the seniority order (1 = most senior)", expanded=False):
    st.caption(
        "Each row is a title and its level number. Edit a cell, add a row at the bottom, or select a row and press Delete to remove it. "
        "Abbreviations are understood automatically (EVP, SVP, VP, CFO ...), and the longest title wins "
        "('Senior Vice President' is never read as 'Vice President'). Use **Also matches** for other spellings of the same level, "
        "separated by commas. Titles not listed here get no level and are flagged for review.")
    _kind, _msg = st.session_state.pop("hier_msg", (None, None))
    if _kind:
        getattr(st, _kind)(_msg)
    hier_table = st.data_editor(
        st.session_state["hier_frame"], key=f"hier_ed_{st.session_state['hier_ver']}", num_rows="dynamic",
        hide_index=True, width="stretch",
        column_config={
            "Level": st.column_config.NumberColumn("Level (1 = most senior)", min_value=1, step=1, format="%d", width="medium"),
            "Title": st.column_config.TextColumn("Title", width="medium"),
            "Also matches": st.column_config.TextColumn("Also matches (optional, comma-separated)", width="large"),
        })
    st.checkbox("Allow several titles to share the same level number", key="hier_allow_shared",
                help="Off: every level number can be used once, which catches typing mistakes. "
                     "Switch it on when two different titles really sit on the same level.")
    hier_cfg, hier_problems = HierarchyConfig.from_frame(hier_table, st.session_state["hier_allow_shared"])
    st.session_state["hier_current_frame"] = hier_table
    if hier_problems:
        st.error("**Please fix the hierarchy before processing:**\n\n" + "\n".join(f"- {p}" for p in hier_problems))
    else:
        st.success(f"Hierarchy is valid: {len(hier_cfg.entries)} title(s) across "
                   f"{len({e.level for e in hier_cfg.entries})} level(s).")
    b1, b2, b3 = st.columns(3)
    if b1.button("💾 Save as my default", width="stretch", disabled=bool(hier_problems),
                 help="Used automatically for every future upload. On a hosted app the file lives with the app, so "
                      "also use Download to keep your own copy."):
        try:
            hier_cfg.save(HIER_FILE)
            st.success("Saved. This hierarchy will be loaded automatically next time.")
        except OSError as exc:
            st.error(f"Could not save on this server ({exc}). Use **Download** instead and load the file next time.")
    b2.download_button("⬇ Download configuration", hier_cfg.to_json() if not hier_problems else "{}",
                       file_name="hierarchy_config.json", mime="application/json", width="stretch", disabled=bool(hier_problems))
    b3.button("↺ Reset to starting point", width="stretch", on_click=_cb_reset)
    st.file_uploader("Load a saved configuration (.json)", type=["json"], key="hier_upload", on_change=_cb_upload)

if hier_problems:
    st.error("The Hierarchy Configuration needs fixing before the data can be processed (open the section above).")

# --------------------------------------------------------------------------
# Sidebar: options
# --------------------------------------------------------------------------
with st.sidebar:
    st.header("Options")
    st.caption("Defaults reproduce the reference Final workbook (source text is kept exactly as it is).")
    st.subheader("Scope & structure")
    skip_before = st.checkbox("Skip rows before the first Board / Executive row", value=True,
                              help="In the Vertiv file the first 89 rows are a separate, unplaced Senior-Director list. They are left out of the workbook but listed in the validation report.")
    cross_pres = st.checkbox("List Presidents on Operations Org", value=True,
                             help="Convention seen in the reference Final: all Presidents head the Operations sheet.")
    board_rule = st.checkbox("Board members report to the Chairman", value=True)
    suggest_exec = st.checkbox("Suggest Executive Management from titles", value=True,
                               help="C-level, President and EVP titles are pre-selected. You confirm or change them in the Review tab.")
    add_mgr = st.checkbox("Add a named manager who is missing from a sheet", value=True,
                          help="Only applies when the source (or a reference workbook) names a manager.")
    min_rows = st.number_input("Minimum people for a new department sheet", 1, 20, 2)
    st.subheader("Hierarchy levels")
    add_level = st.checkbox("Add a HierarchyLevel column to the output", value=True,
                            help="Written as the last column, so every existing column keeps its position. "
                                 "Switch off to get exactly the original 11 columns.")
    sort_level = st.checkbox("Order rows by hierarchy level", value=True,
                             help="Most senior first. People on the same level, and titles without a level, keep their source order "
                                  "(titles without a level come last). A sheet taken from a reference workbook keeps the reference order.")
    st.subheader("Optional text clean-up")
    trim = st.checkbox("Trim spaces and line breaks", value=False)
    collapse = st.checkbox("Collapse repeated spaces", value=False)
    norm_urls = st.checkbox("Normalise LinkedIn URLs", value=False, help="Adds https:// and removes tracking parameters.")
    std_country = st.checkbox("Standardise country names (USA → United States)", value=False)
    split_titles = st.checkbox("Separate combined titles", value=True,
                               help="'SVP - Head of Wealth Mgmt' → Designation 'Senior Vice President', Department 'Sales, Head of Wealth Mgmt'. "
                                    "The first title stays in Designation; the other titles are added to Department. Nothing is lost.")
    st.subheader("Advanced")
    ref_file = st.file_uploader("Reference Final workbook (optional)", type=["xlsx", "xlsm"],
                                help="A previously curated Final for the same organisation. It supplies reporting lines, photos and "
                                     "executive membership that the raw data does not contain.")

options = ProcessOptions(
    clean=CleanOptions(trim_whitespace=trim, collapse_spaces=collapse, normalise_urls=norm_urls, standardise_countries=std_country,
                      split_combined_titles=split_titles),
    skip_rows_before_anchor=skip_before, min_rows_for_sheet=int(min_rows), suggest_exec_members=suggest_exec,
    add_missing_managers=add_mgr, apply_board_rule=board_rule, cross_list_presidents=cross_pres,
    hierarchy=None if hier_problems else hier_cfg, add_level_column=add_level, sort_by_hierarchy=sort_level,
)

# --------------------------------------------------------------------------
# Step 1: upload
# --------------------------------------------------------------------------
st.markdown('<div class="step">Step 1</div>', unsafe_allow_html=True)
st.subheader("Raw data upload")
up_col, sample_col = st.columns([3, 1])
with up_col:
    upload = st.file_uploader("Raw organogram workbook (.xlsx, .xlsm) or CSV", type=["xlsx", "xlsm", "csv"], label_visibility="collapsed")
with sample_col:
    if SAMPLE_RAW.exists() and st.button("Try the Vertiv sample", width="stretch"):
        st.session_state["use_sample"] = True
    if upload is not None:
        st.session_state["use_sample"] = False

raw_bytes, raw_name = None, None
if upload is not None:
    raw_bytes, raw_name = upload.getvalue(), upload.name
elif _ss("use_sample") and SAMPLE_RAW.exists():
    raw_bytes, raw_name = SAMPLE_RAW.read_bytes(), SAMPLE_RAW.name

if raw_bytes is None:
    st.info("Upload a raw organogram file to begin. Expected columns (names are matched automatically): "
            "Name, Designation, Department, Contact Number, Email, Country, LinkedIn.")
    st.stop()

try:
    tables = _read(raw_bytes, raw_name)
except Exception as exc:            # noqa: BLE001 - show any read problem to the user
    st.error(f"Could not read the file: {exc}")
    st.stop()

usable = [t for t in tables if is_usable(t)]
st.success(f"**{raw_name}** loaded - {sum(len(t.df) for t in tables)} row(s) in {len(tables)} sheet(s).")
for t in tables:
    for n in t.notes:
        st.caption(f"ℹ️ {t.name}: {n}")

chosen_names = [t.name for t in (usable or tables)]
if len(tables) > 1:
    chosen_names = st.multiselect("Sheets to include", [t.name for t in tables], default=[t.name for t in usable] or [tables[0].name])
selected = [t for t in tables if t.name in chosen_names]
if not selected:
    st.warning("Select at least one sheet.")
    st.stop()

mappings: dict[str, dict] = {}
with st.expander("Column mapping (detected automatically - change if a column was mis-detected)"):
    for t in selected:
        st.markdown(f"**{t.name}**")
        cols = ["(none)"] + [c for c in t.df.columns if c != "__source_row__"]
        mp: dict[str, str | None] = {}
        grid = st.columns(5)
        for i, (fld, label) in enumerate(FIELD_LABELS.items()):
            cur = t.mapping.get(fld)
            choice = grid[i % 5].selectbox(label, cols, index=cols.index(cur) if cur in cols else 0, key=f"map_{t.name}_{fld}")
            mp[fld] = None if choice == "(none)" else choice
        mappings[t.name] = mp
        if not (mp["name"] and mp["designation"]):
            st.error("Name and Designation columns are required.")

if any(not (m["name"] and m["designation"]) for m in mappings.values()):
    st.stop()

# --------------------------------------------------------------------------
# Step 2: department mapping (the Department Mapper, run on this upload)
# --------------------------------------------------------------------------
st.markdown('<div class="step">Step 2</div>', unsafe_allow_html=True)
st.subheader("Department mapping")
map_on = st.checkbox("Map departments from job titles (7 departments: Executive Management, Marketing, Operations, Sales, "
                     "Finance, Human Resources, Information Technology)", value=True, key="map_on",
                     help="Turn off to use the Department column of your file exactly as it is.")
mapped_people: list[MappedPerson] = []
dept_overrides: dict[tuple[str, int], str] = {}
if map_on:
    replace_existing = st.checkbox("Also replace departments that are already filled in", value=False, key="map_replace",
                                   help="Off (default): a Department that is already a known department is kept as written. "
                                        "Blank, unknown or 'Generic' departments are always mapped. Board members always stay on the Board sheet.")
    custom_rules = load_custom_rules(CUSTOM_RULES_FILE)
    ignored = ignored_custom_rules(custom_rules)
    if ignored:
        st.warning("These lines in departments/custom_rules.csv are ignored because the department is not one of the seven: " + "; ".join(ignored))
    raw_table = combine_tables(selected, mappings)
    mapped_people = map_raw_departments(raw_table, custom_rules, keep_existing=not replace_existing)
    ms = mapping_summary(mapped_people)
    k1, k2, k3, k4 = st.columns(4)
    k1.metric("People with a designation", ms["people"])
    k2.metric("Department mapped from title", ms["mapped"])
    k3.metric("Please check", ms["check"])
    k4.metric("Placed in Operations (no function stated)", ms["operations_default"])
    if ms["kept"]:
        st.caption(f"{ms['kept']} person(s) keep the Department already in the file (known department, or Board of Directors).")
    to_edit = [p for p in mapped_people if not p.kept]
    if to_edit:
        with st.expander(f"Review the {len(to_edit)} mapped department(s) - change any of them before processing", expanded=ms["check"] > 0):
            st.caption("Click the **Status** heading to group the rows marked 'Please check'. Rows marked 'Please check' are the least certain.")
            map_key = _fingerprint(raw_name, len(raw_bytes), chosen_names, mappings, replace_existing, custom_rules)
            tbl = pd.DataFrame([{"Sheet": p.sheet, "Row": p.row, "Name": p.name, "Designation": p.designation, "Existing": p.existing,
                                 "Department": p.department, "Status": p.status, "Why": p.reason} for p in to_edit])
            tbl = tbl.sort_values("Status", key=lambda c: c.ne(CHECK), kind="stable", ignore_index=True)
            edited_map = st.data_editor(
                tbl, key=f"map_editor_{map_key}", hide_index=True, width="stretch", height=420,
                disabled=["Sheet", "Row", "Name", "Designation", "Existing", "Status", "Why"],
                column_config={"Department": st.column_config.SelectboxColumn(options=DEPARTMENTS, required=True),
                               "Row": st.column_config.NumberColumn(width="small"),
                               "Why": st.column_config.TextColumn(width="large")})
            edits = {(r["Sheet"], int(r["Row"])): r["Department"] for r in edited_map.to_dict("records")}
            mapped_people = apply_edits(mapped_people, edits)
    dept_overrides = overrides_from(mapped_people)
else:
    st.caption("Departments are taken from the Department column of your file, exactly as it is.")

# --------------------------------------------------------------------------
# Step 3: process
# --------------------------------------------------------------------------
st.markdown('<div class="step">Step 3</div>', unsafe_allow_html=True)
st.subheader("Process")
ref_bytes = ref_file.getvalue() if ref_file is not None else None
signature = _fingerprint(raw_name, len(raw_bytes), chosen_names, mappings, options, ref_bytes and len(ref_bytes),
                         sorted(dept_overrides.items()))

go = st.button("Process Data", type="primary", disabled=bool(hier_problems))
if go:
    st.session_state.pop("decisions_signature", None)
    with st.status("Processing…", expanded=True) as status:
        try:
            st.write("① Reading and analysing the raw data…")
            prep = build_prepared(selected, options, mappings, ref_bytes, department_overrides=dept_overrides)
            st.write("② Applying transformation rules (title split, N/A fill, sheet routing)…")
            decisions = Decisions()
            st.write("③ Structuring sheets and validating…")
            res = run(prep, decisions, column_mapping=mappings[selected[0].name], source_name=raw_name)
            st.session_state.update(prep=prep, decisions=decisions, result=res, signature=signature,
                                    final_bytes=None, report_bytes=None,
                                    mapping_bytes=mapping_report_workbook(mapped_people) if mapped_people else None)
            status.update(label=f"Done - {sum(len(d) for d in res.asm.sheets.values())} rows on {len(res.asm.sheets)} sheets.", state="complete")
        except Exception as exc:        # noqa: BLE001
            status.update(label="Processing failed", state="error")
            st.exception(exc)
            st.stop()

res: Result | None = _ss("result")
if res is None:
    st.caption("Press **Process Data** to convert the file.")
    st.stop()
if _ss("signature") != signature:
    st.warning("The file, column mapping, department mapping, options or Hierarchy Configuration changed since the last run. "
               "Press **Process Data** again to refresh the results below.")

prep = st.session_state["prep"]
decisions: Decisions = st.session_state["decisions"]
asm = res.asm


def _rerun_with(dec: Decisions) -> None:
    st.session_state["decisions"] = dec
    st.session_state["result"] = run(prep, dec, column_mapping=res.column_mapping, source_name=res.source_name)
    st.session_state["final_bytes"] = st.session_state["report_bytes"] = None


# --------------------------------------------------------------------------
# Downloads (always visible once processed)
# --------------------------------------------------------------------------
if _ss("final_bytes") is None:
    st.session_state["final_bytes"] = res.final_workbook()
    st.session_state["report_bytes"] = res.report_workbook()
base_name = Path(raw_name).stem
total_rows = sum(len(d) for d in asm.sheets.values())

st.markdown('<div class="step">Result</div>', unsafe_allow_html=True)
m1, m2, m3, m4, m5, m6 = st.columns(6)
m1.metric("Source rows read", len(asm.people))
m2.metric("Sheets", len(asm.sheets))
m3.metric("Output rows", total_rows)
m4.metric("🔴 Errors", res.summary["Error"])
m5.metric("🟠 Warnings", res.summary["Warning"])
m6.metric("🔵 To review", res.summary["Review"])

d1, d2, d3, _sp = st.columns([1.3, 1.3, 1.5, 2])
d1.download_button("⬇ Download Final Excel", st.session_state["final_bytes"], file_name=f"{base_name}_Final.xlsx",
                   mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", type="primary", width="stretch")
d2.download_button("⬇ Validation report", st.session_state["report_bytes"], file_name=f"{base_name}_Validation.xlsx",
                   mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", width="stretch")
if _ss("mapping_bytes"):
    d3.download_button("⬇ Department mapping", st.session_state["mapping_bytes"], file_name=f"{base_name}_Department_Mapping.xlsx",
                       mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", width="stretch",
                       help="What department each person was given, and why (the mapping used for this result).")
if res.summary["Error"]:
    st.error("There are validation errors. The workbook can still be downloaded, but please check the Validation tab first.")

# people on the output sheets whose title is not in the hierarchy (no level assigned - flagged, never guessed)
_on_sheets = sorted({int(i) for m in asm.meta.values() for i in m["id"]})
_unlevelled = asm.people.loc[_on_sheets]
_unlevelled = _unlevelled[_unlevelled["LevelStatus"].isin([PARTIAL, UNMATCHED])]
if len(_unlevelled):
    st.warning(f"**{len(_unlevelled)} person(s)** have a title that is not in the Hierarchy Configuration, so their HierarchyLevel is blank. "
               "Assign a level in **Review & edit → 5 · Titles without a hierarchy level**, or edit the Hierarchy Configuration, "
               "then press **Process Data** again.")

tab_prev, tab_val, tab_rev, tab_excl, tab_rules = st.tabs(
    ["📄 Preview", "✅ Validation summary", "🛠 Review & edit", "🚫 Excluded rows", "📐 Rules & mapping"])

# ---------------------------------------------------------------- Preview
with tab_prev:
    sheet = st.selectbox("Sheet", list(asm.sheets), format_func=lambda s: f"{s}  ({len(asm.sheets[s])} rows)")
    df = asm.sheets[sheet].copy()
    st.dataframe(df, width="stretch", height=min(640, 38 + 35 * len(df)), hide_index=True)
    st.caption("Exactly what is written to the sheet. Blank cells stay blank - nothing is invented. "
               "ReportsToName and PhotoUrl are only filled when the source, the Board rule, a reference workbook or your review supplies them.")

# ---------------------------------------------------------------- Validation
with tab_val:
    issues = res.issues
    if issues.empty:
        st.success("No issues found.")
    else:
        c1, c2, c3 = st.columns(3)
        sev = c1.multiselect("Severity", ["Error", "Warning", "Review", "Info"], default=["Error", "Warning", "Review"])
        cats = c2.multiselect("Category", sorted(issues["Category"].unique()))
        shs = c3.multiselect("Sheet", sorted(s for s in issues["Sheet"].unique() if s))
        view = issues[issues["Severity"].isin(sev)]
        if cats:
            view = view[view["Category"].isin(cats)]
        if shs:
            view = view[view["Sheet"].isin(shs)]
        summary_df = (issues.groupby(["Category", "Severity"]).size().unstack(fill_value=0)
                      .reindex(columns=["Error", "Warning", "Review", "Info"], fill_value=0))
        with st.expander("Summary by category", expanded=True):
            st.dataframe(summary_df, width="stretch")
        st.markdown(f"**{len(view)}** issue(s) shown")
        show = view.copy()
        show.insert(0, " ", show["Severity"].map(SEV_ICON))
        st.dataframe(show, width="stretch", hide_index=True, height=480,
                     column_config={"Issue": st.column_config.TextColumn(width="large"),
                                    "Suggested action": st.column_config.TextColumn(width="medium")})
        st.caption("Severity: 🔴 Error = output wrong or unusable · 🟠 Warning = probably wrong · 🔵 Review = automatic decision or missing "
                   "information a person should confirm · ⚪ Info = kept as in the source.")

# ---------------------------------------------------------------- Review & edit
with tab_rev:
    st.markdown("Some things cannot be derived from raw data. Decide them here and press **Apply changes**; everything is re-validated.")
    P = asm.people
    in_scope = P[P["InScope"]]
    label = {int(r.id): f"{r.Name} - {str(r.Designation).strip()} (source row {r.SourceRow})" for r in in_scope.itertuples()}

    with st.expander("1 · Department → sheet", expanded=False):
        counts = in_scope["Route"].value_counts()
        dm = pd.DataFrame({"Source department": list(counts.index), "People": list(counts.values),
                           "Sheet (blank = no sheet)": [asm.dept_map.get(k, "") for k in counts.index]})
        edited_dm = st.data_editor(dm, hide_index=True, width="stretch", disabled=["Source department", "People"], key="ed_dm")

    with st.expander("2 · Executive Management members", expanded=True):
        st.caption("Membership is a management decision; the tool pre-selects C-level, President and EVP titles.")
        exec_now = sorted(asm.exec_ids)
        exec_sel = st.multiselect("Members", list(label), default=[i for i in exec_now if i in label], format_func=lambda i: label[i], key="ms_exec")

    with st.expander("3 · Exclude people", expanded=False):
        excl_sel = st.multiselect("Remove from the workbook", list(label), default=sorted(decisions.exclude_ids & set(label)),
                                  format_func=lambda i: label[i], key="ms_excl")

    with st.expander("4 · Reporting lines & photos", expanded=False):
        st.caption("Optional: the raw file has no manager data, so ReportsToName is blank unless you fill it here.")
        rs = st.selectbox("Sheet", list(asm.sheets), key="rt_sheet")
        sdf, smeta = asm.sheets[rs], asm.meta[rs]
        existing = [x for x in sdf["ReportsToName"].tolist() if str(x).strip()]
        options_rt = [""] + sorted(set(sdf["Name"]) | set(existing))
        grid = pd.DataFrame({"Name": sdf["Name"], "Designation": sdf["Designation"],
                             "ReportsToName": sdf["ReportsToName"], "PhotoUrl": sdf["PhotoUrl"]})
        edited_rt = st.data_editor(
            grid, hide_index=True, width="stretch", disabled=["Name", "Designation"], key=f"ed_rt_{rs}",
            column_config={"ReportsToName": st.column_config.SelectboxColumn(options=options_rt),
                           "PhotoUrl": st.column_config.TextColumn()})

    with st.expander("5 · Titles without a hierarchy level", expanded=bool(len(_unlevelled))):
        if not len(_unlevelled):
            st.success("Every title is covered by the Hierarchy Configuration.")
        else:
            st.caption("These titles are not in your hierarchy (or have an extra rank word, such as 'Senior', that the hierarchy does not define). "
                       "Type a level number next to each title you want to add, then press **Add to Hierarchy Configuration**. "
                       "Leave a row blank to skip it. If the number is already used, tick 'Allow several titles to share the same level number'.")
            add_tbl = unlevelled_table(P.loc[_unlevelled.index])
            add_edit = st.data_editor(
                add_tbl, hide_index=True, width="stretch", key="ed_hier_add", disabled=["Title (as written)", "People", "Why"],
                column_config={"Level": st.column_config.NumberColumn("Level", min_value=1, step=1, format="%d"),
                               "Why": st.column_config.TextColumn(width="large")})
            st.session_state["hier_add_df"] = add_edit
            st.button("Add to Hierarchy Configuration", on_click=_cb_add_titles, disabled=not add_edit["Level"].notna().any())

    if st.button("Apply changes", type="primary"):
        new = Decisions(dept_map=dict(decisions.dept_map), exec_ids=set(exec_sel), exclude_ids=set(excl_sel),
                        rt_edits=dict(decisions.rt_edits), photo_edits=dict(decisions.photo_edits))
        for r in edited_dm.itertuples(index=False):
            key, sheet_name = r[0], str(r[2] or "").strip()
            if sheet_name != asm.dept_map.get(key, ""):
                new.dept_map[key] = sheet_name
        for i in range(len(grid)):
            rid = int(smeta.at[i, "id"])
            old_rt, new_rt = str(grid.at[i, "ReportsToName"] or ""), str(edited_rt.at[i, "ReportsToName"] or "")
            if old_rt != new_rt:
                new.rt_edits[(rs, rid)] = new_rt
            old_ph, new_ph = str(grid.at[i, "PhotoUrl"] or ""), str(edited_rt.at[i, "PhotoUrl"] or "")
            if old_ph != new_ph:
                new.photo_edits[(rs, rid)] = new_ph
        _rerun_with(new)
        st.rerun()

    if st.button("Reset all review changes"):
        _rerun_with(Decisions())
        st.rerun()

# ---------------------------------------------------------------- Excluded rows
with tab_excl:
    ex = asm.excluded
    if ex.empty:
        st.success("No rows were excluded.")
    else:
        st.markdown(f"**{len(ex)}** source row(s) are not in the workbook (nothing is deleted - they are also listed in the validation report).")
        st.dataframe(ex[["SourceRow", "Name", "Designation", "RawDepartment", "Location", "LinkedinUrl", "Reason"]],
                     width="stretch", hide_index=True, height=480)

# ---------------------------------------------------------------- Rules & mapping
with tab_rules:
    c1, c2 = st.columns([1.3, 1])
    with c1:
        st.markdown("**Transformation rules applied**")
        for r in RULES:
            st.markdown(f"- {r}")
    with c2:
        st.markdown("**Column mapping**")
        st.dataframe(pd.DataFrame([(FIELD_LABELS[k], v or "(not in source)") for k, v in res.column_mapping.items()],
                                  columns=["Output field", "Source column"]), hide_index=True, width="stretch")
        st.markdown("**Hierarchy used (1 = most senior)**")
        _hdf = (prep.options.hierarchy or HierarchyConfig.default()).to_frame()
        _hdf["Level"] = _hdf["Level"].astype(int)
        st.dataframe(_hdf, hide_index=True, width="stretch")
        st.markdown("**Where ReportsToName came from**")
        rt_src = pd.concat([m["RtSource"].replace("", "(blank)") for m in asm.meta.values()]).value_counts()
        st.dataframe(rt_src.rename_axis("Source").reset_index(name="Rows"), hide_index=True, width="stretch")
