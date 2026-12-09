"""Tests for the user-configurable hierarchy (run: python -m pytest tests -q)."""
import io
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))

import openpyxl                                                    # noqa: E402
import pandas as pd                                                # noqa: E402
import pytest                                                      # noqa: E402

from organogram import HierarchyConfig, HierarchyEntry, ProcessOptions, convert_file   # noqa: E402
from organogram.hierarchy import MATCHED, PARTIAL, UNMATCHED       # noqa: E402

DEFAULT = HierarchyConfig.default().matcher()


# --------------------------------------------------------------------------- matching
@pytest.mark.parametrize("title,level", [
    ("Chief Executive Officer", 1), ("CEO", 1), ("CFO", 1), ("Chief Product and Technology Officer", 1), ("Chairman", 1),
    ("President", 2), ("Group President", 2), ("Regional President", 2),
    ("Executive Vice President", 3), ("EVP", 3), ("Exec. VP", 3), ("EVP, Sales", 3),
    ("Senior Vice President", 4), ("SVP", 4), ("Sr. Vice-President", 4), ("Sr VP", 4),
    ("Vice President", 5), ("VP", 5), ("V.P.", 5), ("Vice-President", 5), ("Global Vice President", 5),
    ("Director", 6), ("Global Director", 6), ("Director -", 6), ("DIRECTOR", 6),
    ("Senior Manager", 7), ("Sr Mgr", 7), ("Manager", 8), ("Product Manager", 8),
    ("President & CEO", 1), ("CEO and President", 1),                              # several roles: most senior
    ("Senior Vice President, Managing Director", 4), ("Vice President & General Manager", 5),
])
def test_default_levels(title, level):
    m = DEFAULT.match(title)
    assert (m.level, m.status) == (level, MATCHED), m


def test_longer_title_is_never_read_as_a_shorter_one():
    assert DEFAULT.match("Senior Vice President").level == 4          # not 5 (Vice President) or 2 (President)
    assert DEFAULT.match("Executive Vice President").level == 3
    assert DEFAULT.match("Vice President").level == 5                 # not 2 (President)


@pytest.mark.parametrize("title", ["Executive Assistant to the CEO", "Chief of Staff", "Chief of Staff to the CEO", "Head of Marketing",
                                   "Board Member", "Analyst"])
def test_unknown_titles_are_flagged_not_guessed(title):
    m = DEFAULT.match(title)
    assert m.level is None and m.status == UNMATCHED


@pytest.mark.parametrize("title", ["Senior Director", "Senior Global Director", "Global Senior Director", "Associate Vice President",
                                   "Managing Director", "Executive Director", "General Manager", "Assistant Manager",
                                   "Deputy Chief Financial Officer", "Vice Chairman"])
def test_unconfigured_rank_words_are_flagged_not_ignored(title):
    m = DEFAULT.match(title)
    assert m.level is None and m.status == PARTIAL and "rank word" in m.note


def test_blank_title():
    assert DEFAULT.match("  ").status == "No title"


# --------------------------------------------------------------------------- the configuration drives everything
def test_user_can_add_edit_delete_and_renumber():
    cfg = HierarchyConfig.default()
    cfg.entries.append(HierarchyEntry("Senior Director", 7))                       # add
    cfg.entries = [e for e in cfg.entries if e.title != "Senior Manager"]          # delete
    cfg.entries[1].level = 20                                                      # renumber President
    for e in cfg.entries:
        if e.title == "Manager":
            e.title, e.level = "Team Lead / Manager", 9                            # edit
    cfg.entries.append(HierarchyEntry("Senior Manager", 8))
    m = cfg.matcher()
    assert m.match("Senior Director").level == 7
    assert m.match("President").level == 20
    assert m.match("Manager").level == 9
    assert m.match("Team Lead").level == 9
    assert m.match("Senior Manager").level == 8


def test_changing_the_configuration_changes_the_output_order_and_levels():
    csv = ("Name,Designation,Department\n"
           "Ann,Chief Executive Officer,EM\n"
           "Bo,\"President, Americas\",Operations\n"
           "Cy,\"Vice President, Sales\",Operations\n"
           "Di,\"Director, Sales\",Operations\n"
           "Ed,\"Senior Director, Sales\",Operations\n").encode()
    opts = dict(skip_rows_before_anchor=False, cross_list_presidents=False)

    a = convert_file(csv, "x.csv", options=ProcessOptions(**opts))
    ops = a.asm.sheets["Operations Org"]
    assert list(ops["Name"]) == ["Ann"] * 0 + ["Bo", "Cy", "Di", "Ed"]                  # Ann is on EM only
    assert list(ops["HierarchyLevel"].astype("Int64").astype(object).where(ops["HierarchyLevel"].notna(), None)) == [2, 5, 6, None]

    # the user re-ranks: Director above Vice President, adds Senior Director above both
    cfg = HierarchyConfig(entries=[
        HierarchyEntry("Chief", 1), HierarchyEntry("Senior Director", 2), HierarchyEntry("Director", 3),
        HierarchyEntry("Vice President", 4), HierarchyEntry("President", 5)])
    b = convert_file(csv, "x.csv", options=ProcessOptions(hierarchy=cfg, **opts))
    ops = b.asm.sheets["Operations Org"]
    assert list(ops["Name"]) == ["Ed", "Di", "Cy", "Bo"]
    assert list(ops["HierarchyLevel"]) == [2, 3, 4, 5]
    assert b.issues[b.issues["Category"] == "Hierarchy"].empty                          # everything is now covered


def test_unmatched_titles_have_blank_level_go_last_and_are_flagged():
    csv = ("Name,Designation,Department\n"
           "Ann,Chief Executive Officer,EM\n"
           "Bo,\"Head of Sales, Americas\",Operations\n"
           "Cy,\"Director, Sales\",Operations\n").encode()
    res = convert_file(csv, "x.csv", options=ProcessOptions(skip_rows_before_anchor=False))
    ops = res.asm.sheets["Operations Org"]
    assert list(ops["Name"]) == ["Cy", "Bo"]                                            # unmatched last
    assert pd.isna(ops.loc[ops.Name == "Bo", "HierarchyLevel"].iloc[0])
    flagged = res.issues[res.issues["Category"] == "Hierarchy"]
    assert (flagged["Severity"] == "Review").all() and len(flagged) == 2                # the row + one summary line
    assert any("Head of Sales" in t for t in flagged["Issue"])
    # and in the workbook the cell is truly empty, the others are real numbers
    ws = openpyxl.load_workbook(io.BytesIO(res.final_workbook()))["Operations Org"]
    assert ws["L1"].value == "HierarchyLevel" and ws["L2"].value == 6 and ws["L3"].value is None


def test_sorting_can_be_switched_off_and_keeps_source_order():
    csv = ("Name,Designation,Department\n"
           "Ann,Chief Executive Officer,EM\n"
           "Bo,\"Manager, Sales\",Sales\n"
           "Cy,\"Vice President, Sales\",Sales\n").encode()
    on = convert_file(csv, "x.csv", options=ProcessOptions(skip_rows_before_anchor=False))
    off = convert_file(csv, "x.csv", options=ProcessOptions(skip_rows_before_anchor=False, sort_by_hierarchy=False))
    assert list(on.asm.sheets["Sales Org"]["Name"]) == ["Cy", "Bo"]
    assert list(off.asm.sheets["Sales Org"]["Name"]) == ["Bo", "Cy"]


def test_levels_are_ordered_on_every_vertiv_sheet():
    from tests.compare_with_final import RAW
    res = convert_file(RAW.read_bytes(), RAW.name)
    for name, df in res.asm.sheets.items():
        lv = [float("inf") if pd.isna(v) else v for v in df["HierarchyLevel"]]
        meta = res.asm.meta[name]
        # added managers and the Presidents-first convention sit above the ordered block; the rest must be non-decreasing
        body = [v for v, added in zip(lv, meta["ManagerAdded"]) if not added]
        if name == "Operations Org":
            body = body[3:]                                                              # the three cross-listed Presidents
        assert body == sorted(body), name


def test_reference_workbook_order_is_not_resorted():
    from tests.compare_with_final import FINAL, RAW
    a = convert_file(RAW.read_bytes(), RAW.name, FINAL.read_bytes(), ProcessOptions(sort_by_hierarchy=True))
    b = convert_file(RAW.read_bytes(), RAW.name, FINAL.read_bytes(), ProcessOptions(sort_by_hierarchy=False))
    for sh in b.asm.sheets:
        assert list(a.asm.sheets[sh]["Name"]) == list(b.asm.sheets[sh]["Name"]), sh


def test_other_columns_are_unchanged_by_the_hierarchy_feature():
    from tests.compare_with_final import COLS, RAW
    on = convert_file(RAW.read_bytes(), RAW.name)
    off = convert_file(RAW.read_bytes(), RAW.name, options=ProcessOptions(add_level_column=False, sort_by_hierarchy=False))
    assert list(off.asm.sheets["Finance Org"].columns) == COLS
    for sh, df in off.asm.sheets.items():          # same people, same values; only the order may differ
        key = ["Name", "LinkedinUrl", "Designation"]
        a = on.asm.sheets[sh][COLS].sort_values(key).reset_index(drop=True)
        b = df[COLS].sort_values(key).reset_index(drop=True)
        pd.testing.assert_frame_equal(a, b)


# --------------------------------------------------------------------------- validation of the configuration
def _cfg(*rows, allow=False):
    return HierarchyConfig(entries=[HierarchyEntry(*r) for r in rows], allow_shared_levels=allow)


def test_default_config_is_valid():
    assert HierarchyConfig.default().validate() == []


def test_duplicate_level_is_rejected_unless_allowed():
    errs = _cfg(("Chief", 1), ("President", 1)).validate()
    assert errs and "Level 1" in errs[0]
    assert _cfg(("Chief", 1), ("President", 1), allow=True).validate() == []


def test_shared_level_works_in_matching():
    m = _cfg(("Vice President", 5), ("Director", 5), ("Manager", 6), allow=True).matcher()
    assert m.match("Director").level == m.match("VP").level == 5


@pytest.mark.parametrize("bad", [[("", 1)], [("Chief", 0)], [("Chief", -3)], [("Group", 1)]])
def test_invalid_rows_are_rejected(bad):
    assert _cfg(*bad).validate()


def test_same_title_twice_is_rejected_even_if_spelled_differently():
    errs = _cfg(("Vice President", 5), ("VP", 6)).validate()
    assert any("reads the same" in e for e in errs)
    assert _cfg(("Director", 6), ("Global Director", 7)).validate()               # 'Global' is ignored, so these are the same title


def test_empty_config_is_rejected_and_matcher_refuses_to_run():
    assert HierarchyConfig(entries=[]).validate()
    with pytest.raises(ValueError):
        HierarchyConfig(entries=[]).matcher()
    with pytest.raises(ValueError):
        convert_file(b"Name,Designation,Department\nA,CEO,EM\n", "x.csv", options=ProcessOptions(hierarchy=HierarchyConfig(entries=[])))


# --------------------------------------------------------------------------- the editor table
def test_from_frame_ignores_blank_rows_and_reports_problems():
    df = pd.DataFrame({"Level": [1.0, float("nan"), 2.5, 3.0, float("nan")],
                       "Title": ["Chief", None, "President", "", "Manager"],
                       "Also matches": ["", None, "", "", ""]})
    cfg, problems = HierarchyConfig.from_frame(df)
    assert [e.title for e in cfg.entries] == ["Chief"]
    joined = " ".join(problems)
    assert "whole number" in joined and "title is empty" in joined and "enter a level" in joined


def test_frame_roundtrip():
    cfg = HierarchyConfig.default()
    back, problems = HierarchyConfig.from_frame(cfg.to_frame())
    assert problems == [] and back.to_dict() == cfg.to_dict()


def test_aliases_and_slash_and_brackets_in_titles():
    m = _cfg(("Chief Executive Officer / Chief", 1), ("Executive Vice President (EVP)", 3),
             ("Manager", 8, "Team Lead, Supervisor")).matcher()
    assert m.match("CTO").level == 1 and m.match("EVP").level == 3
    assert m.match("Supervisor").level == 8 and m.match("Team Lead").level == 8


# --------------------------------------------------------------------------- save / load
def test_save_and_reload(tmp_path):
    cfg = _cfg(("Chief", 1), ("Principal", 2, "Principal Consultant"), allow=True)
    cfg.save(tmp_path / "h.json")
    back = HierarchyConfig.load(tmp_path / "h.json")
    assert back.to_dict() == cfg.to_dict() and back.allow_shared_levels


def test_reloaded_config_gives_identical_output(tmp_path):
    csv = b"Name,Designation,Department\nA,\"Principal, Sales\",Sales\nB,\"Director, Sales\",Sales\n"
    cfg = _cfg(("Director", 2), ("Principal", 1))
    cfg.save(tmp_path / "h.json")
    one = convert_file(csv, "x.csv", options=ProcessOptions(skip_rows_before_anchor=False, hierarchy=cfg))
    two = convert_file(csv, "x.csv", options=ProcessOptions(skip_rows_before_anchor=False, hierarchy=HierarchyConfig.load(tmp_path / "h.json")))
    assert one.asm.sheets["Sales Org"].equals(two.asm.sheets["Sales Org"])
    assert list(one.asm.sheets["Sales Org"]["Name"]) == ["A", "B"]


@pytest.mark.parametrize("junk", [b"not json", b"[]", b'{"levels": [{"title": "x"}]}', b'{"levels": [{"title": "x", "level": "abc"}]}'])
def test_bad_config_files_give_a_readable_error(junk):
    with pytest.raises(ValueError):
        HierarchyConfig.from_json(junk)


# --------------------------------------------------------------------------- 'Generic' never becomes a department sheet
def test_generic_department_goes_to_operations_org():
    csv = ("Name,Designation,Department\n"
           "A,Chief Executive Officer,EM\n"
           "B,\"Director, Plant\",Generic\n"
           "C,\"Director, Fleet\",Generic\n").encode()
    res = convert_file(csv, "x.csv", options=ProcessOptions(skip_rows_before_anchor=False))
    assert "Generic Org" not in res.asm.sheets
    assert set(res.asm.sheets["Operations Org"]["Name"]) == {"B", "C"}


# --------------------------------------------------------------------------- "Titles without a hierarchy level" helper
def test_unlevelled_table_groups_spellings_and_add_titles_fixes_the_flags():
    from organogram.hierarchy import append_titles, unlevelled_table
    from tests.compare_with_final import RAW
    res = convert_file(RAW.read_bytes(), RAW.name)
    tbl = unlevelled_table(res.asm.people.loc[sorted({int(i) for m in res.asm.meta.values() for i in m["id"]})])
    titles = dict(zip(tbl["Title (as written)"], tbl["People"]))
    assert titles == {"Senior Director": 27, "Associate Vice President": 1}              # spelling variants collapse into one row
    assert tbl["Level"].isna().all()

    tbl.loc[tbl["Title (as written)"] == "Senior Director", "Level"] = 7.0       # user only fills in one of them
    cfg0 = HierarchyConfig.default()
    frame, added = append_titles(cfg0.to_frame(), tbl)
    assert added == 1
    cfg, problems = HierarchyConfig.from_frame(frame, allow_shared_levels=True)           # 7 is shared with Senior Manager
    assert problems == []
    again = convert_file(RAW.read_bytes(), RAW.name, options=ProcessOptions(hierarchy=cfg))
    left = {r["Designation"].strip() for r in again.asm.people.to_dict("records") if r["LevelStatus"] != "Matched" and r["InScope"]}
    assert "Senior Global Director" not in left and "Senior Director" not in left          # now matched
    assert (again.asm.people["Designation"].str.contains("Associate Vice President") & again.asm.people["Level"].isna()).any()


def test_unique_levels_rule_catches_a_clash_when_adding_titles():
    from organogram.hierarchy import append_titles
    add = pd.DataFrame({"Title (as written)": ["Senior Director"], "People": [3], "Why": [""], "Level": [6.0]})
    frame, _ = append_titles(HierarchyConfig.default().to_frame(), add)
    _, problems = HierarchyConfig.from_frame(frame, allow_shared_levels=False)
    assert any("Level 6" in p for p in problems)
