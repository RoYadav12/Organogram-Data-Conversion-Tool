"""Separate multiple titles written in one Designation: first title stays, the others go to Department."""
import io

import pandas as pd
import pytest

from organogram.cleaning import split_combined_titles
from organogram.config import CleanOptions, ProcessOptions
from organogram.pipeline import convert_file


@pytest.mark.parametrize("title,dept,want", [
    ("SVP - Head of Wealth Mgmt Business Development", "Sales", ("Senior Vice President", "Sales, Head of Wealth Mgmt Business Development")),
    ("Senior Vice President- Head of DC Intermediary Sales", "Sales", ("Senior Vice President", "Sales, Head of DC Intermediary Sales")),
    ("Senior Vice President - National Accounts", "Sales", ("Senior Vice President", "Sales, National Accounts")),
    ("Chief Financial Officer – Americas – EMEA", "", ("Chief Financial Officer", "Americas, EMEA")),
    ("Senior Vice President - Sales", "Sales", ("Senior Vice President", "Sales")),            # nothing repeated
])
def test_titles_are_separated_and_nothing_is_lost(title, dept, want):
    assert split_combined_titles(title, dept)[:2] == want


@pytest.mark.parametrize("title", ["Vice-President", "Co-Founder", "Non-Executive Director", "Americas - Finance", "Director -",
                                   "Senior Vice President", "Vice President, Sales"])
def test_nothing_else_is_touched(title):
    assert split_combined_titles(title, "Sales") == (title, "Sales", False)


def _raw():
    rows = [("Board Member", "Board Of Directors", "Chairman"),
            ("Stephen Dane", "Sales", "SVP - Head of Wealth Mgmt Business Development"),
            ("Tony Fiore", "Sales", "Senior Vice President- Head of DC Intermediary Sales"),
            ("Eric Kim", "Sales", "Senior Vice President - National Accounts"),
            ]
    df = pd.DataFrame(rows, columns=["Name", "Department", "Designation"])
    df["Location"] = "United States"
    buf = io.BytesIO(); df.to_excel(buf, index=False)
    return buf.getvalue()


def _sales(res):
    df = res.asm.sheets["Sales Org"]
    return {r.Name: (r.Designation, r.Department, r.HierarchyLevel) for r in df.itertuples()}


def test_end_to_end_and_switch_off():
    on = _sales(convert_file(_raw(), "t.xlsx"))
    assert on["Stephen Dane"] == ("Senior Vice President", "Sales, Head of Wealth Mgmt Business Development", 4)
    assert on["Tony Fiore"][:2] == ("Senior Vice President", "Sales, Head of DC Intermediary Sales")
    assert on["Eric Kim"][:2] == ("Senior Vice President", "Sales, National Accounts")
    off = _sales(convert_file(_raw(), "t.xlsx", options=ProcessOptions(clean=CleanOptions(split_combined_titles=False))))
    assert off["Eric Kim"][:2] == ("Senior Vice President - National Accounts", "Sales")
    assert {k: v[2] for k, v in on.items()} == {k: v[2] for k, v in off.items()}               # hierarchy levels identical


@pytest.mark.parametrize("title,dept,want", [
    ("Managing Director, Director", "x", ("Managing Director", "Director, x")),
    ("Managing Director - Asia", "Operations", ("Managing Director", "Operations, Asia")),
    ("President - EMEA", "Sales", ("President", "Sales, EMEA")),
])
def test_comma_joined_and_other_title_words(title, dept, want):
    assert split_combined_titles(title, dept, dept_first=False)[:2] == want


def test_comma_joined_titles_keep_the_written_order():
    assert split_combined_titles("Senior Vice President, Managing Director", "Middle East & EMEA Service", dept_first=False)[:2] == \
        ("Senior Vice President", "Managing Director, Middle East & EMEA Service")
    assert split_combined_titles("Director, Chairman", "Board Of Directors", dept_first=False)[:2] == ("Director", "Chairman, Board Of Directors")


@pytest.mark.parametrize("title,dept,dept_first,want", [
    ("Head of Sales - Americas", "Sales", True, ("Head", "Sales, Americas")),
    ("Head of Sales", "", True, ("Head", "Sales")),
    ("Director of Marketing", "EMEA", False, ("Director", "Marketing, EMEA")),          # EMEA came from the text after the comma
    ("Global Head of Secure Software Engineering", "Engineering", True, ("Global Head", "Engineering, Secure Software Engineering")),
    ("VP of Sales", "Sales", True, ("Vice President", "Sales")),
    ("Vice President of Finance & Accounting", "", True, ("Vice President", "Finance & Accounting")),
])
def test_title_of_function_is_separated(title, dept, dept_first, want):
    assert split_combined_titles(title, dept, dept_first)[:2] == want


def test_fixed_titles_with_of_are_not_split():
    assert split_combined_titles("Chief of Staff", "Operations")[2] is False


def test_chairman_is_still_found_after_the_split():
    """The Board chairman is detected from the full original title, so moving 'Chairman' to Department changes no reporting line."""
    rows = [("Ann", "Board Of Directors", "Director, Chairman"), ("Bob", "Board Of Directors", "Director")]
    df = pd.DataFrame(rows, columns=["Name", "Department", "Designation"]); df["Location"] = "US"
    buf = io.BytesIO(); df.to_excel(buf, index=False)
    on = convert_file(buf.getvalue(), "b.xlsx")
    off = convert_file(buf.getvalue(), "b.xlsx", options=ProcessOptions(clean=CleanOptions(split_combined_titles=False)))
    g = lambda r: {x.Name: x.ReportsToName for x in r.asm.sheets["Board Of Directors"].itertuples()}
    assert g(on) == g(off)
