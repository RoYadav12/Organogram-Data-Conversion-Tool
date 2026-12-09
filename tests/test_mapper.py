import io

import pytest
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill

from departments.classifier import APPROVED_FOR, DEPARTMENTS, classify
from departments.excel_io import build_output, inspect, map_rows

# the examples in the brief, plus titles where one keyword or seniority would mislead
CASES = {
    'CEO': 'Executive Management',
    'President': 'Executive Management',
    'Managing Director': 'Operations',
    'Chairman': 'Executive Management',
    'Executive Chairman': 'Executive Management',
    'Group CEO': 'Executive Management',
    'Group President': 'Executive Management',
    'Chief Executive Officer': 'Executive Management',
    'President & CEO': 'Executive Management',
    'Managing Director, Head of Asia Pacific': 'Operations',
    'Chief Marketing Officer (CMO)': 'Marketing',
    'SVP of Marketing': 'Marketing',
    'EVP Marketing': 'Marketing',
    'Head of Marketing': 'Marketing',
    'Director of Digital Marketing': 'Marketing',
    'Brand Management': 'Marketing',
    'Product Marketing': 'Marketing',
    'Marketing Communications': 'Marketing',
    'Chief Operating Officer (COO)': 'Operations',
    'SVP of Operations': 'Operations',
    'Head of Operations': 'Operations',
    'VP – Manufacturing': 'Operations',
    'VP – Supply Chain': 'Operations',
    'Head of Procurement': 'Operations',
    'Logistics Director': 'Operations',
    'Quality Management': 'Operations',
    'Business Operations': 'Operations',
    'Facilities Management': 'Operations',
    'General Counsel': 'Operations',
    'VP – Customer Experience': 'Operations',
    'Director': 'Operations',
    'Vice President': 'Operations',
    'Executive Director': 'Operations',
    'Head Of Financial Institutions': 'Operations',
    'Executive Assistant to the CEO': 'Operations',
    'VP Mechanical Engineering': 'Operations',
    'Chief Revenue Officer (CRO)': 'Sales',
    'Chief Sales Officer (CSO)': 'Sales',
    'SVP of Sales': 'Sales',
    'Head of Sales': 'Sales',
    'Business Development': 'Sales',
    'Account Management': 'Sales',
    'Global Sales': 'Sales',
    'Chief Commercial Officer': 'Sales',
    'Chief Financial Officer (CFO)': 'Finance',
    'VP of Finance': 'Finance',
    'Controller': 'Finance',
    'Accounting': 'Finance',
    'Financial Planning & Analysis': 'Finance',
    'Treasury': 'Finance',
    'Taxation': 'Finance',
    'Financial Operations': 'Finance',
    'Chief Investment Officer': 'Finance',
    'Chief Risk Officer (CRO)': 'Finance',
    'Managing Director, Private Credit': 'Finance',
    'Chief Human Resources Officer (CHRO)': 'Human Resources',
    'Chief People Officer (CPO)': 'Human Resources',
    'VP of Human Resources': 'Human Resources',
    'Head of HR': 'Human Resources',
    'Talent Acquisition': 'Human Resources',
    'Talent Management': 'Human Resources',
    'Learning & Development': 'Human Resources',
    'People & Culture': 'Human Resources',
    'Global Head of Human Resoures': 'Human Resources',
    'Chief Information Officer (CIO)': 'Information Technology',
    'Chief Technology Officer (CTO)': 'Information Technology',
    'Chief Information Security Officer (CISO)': 'Information Technology',
    'Chief Data Officer (CDO)': 'Information Technology',
    'Chief Digital Officer (CDO)': 'Information Technology',
    'SVP of IT': 'Information Technology',
    'Head of Technology': 'Information Technology',
    'Cybersecurity': 'Information Technology',
    'Infrastructure': 'Information Technology',
    'Enterprise Applications': 'Information Technology',
    'Data & Analytics': 'Information Technology',
    'Software Engineering': 'Information Technology',
    'Digital Transformation': 'Information Technology',
    'VP – Engineering': 'Information Technology',
    'Head of Marketing Technology': 'Information Technology',
}


@pytest.mark.parametrize("title,expected", CASES.items())
def test_title(title, expected):
    assert classify(title).department == expected


def test_blank_title_stays_blank():
    assert classify("  ").department == ""


def test_any_title_gets_a_department():
    for title in ("Wizard of Light Bulb Moments", "???", "123", "Chief", "Officer"):
        assert classify(title).department == "Operations"


def test_only_seven_departments_possible():
    assert set(APPROVED_FOR.values()) == set(DEPARTMENTS) and len(DEPARTMENTS) == 7


def test_unapproved_custom_rule_is_ignored():
    assert classify("Head of Agriculture", [("Head of Agriculture", "Farming")]).department == "Operations"


def test_unapproved_existing_value_is_replaced():
    data = b"Executive Name,Designation,Department\nA,CFO,Treasury Team\nB,CEO,finance\nC,,Legal\n"
    rows = map_rows(data, "x.csv", ["Org Chart"])
    assert [r.department for r in rows] == ["Finance", "Finance", "Operations"]
    ws = load_workbook(io.BytesIO(build_output(data, "x.csv", rows))).active
    assert [ws[f"C{i}"].value for i in (2, 3, 4)] == ["Finance", "Finance", "Operations"]


def test_final_check_blocks_other_values():
    data = make_book()
    rows = map_rows(data, "x.xlsx", ["Sheet"])
    rows[0].department = "Legal"
    with pytest.raises(ValueError):
        build_output(data, "x.xlsx", rows)


def test_custom_rule_wins():
    assert classify("Head of Agriculture", [("Head of Agriculture", "Finance")]).department \
        == "Finance"


def make_book():
    wb = Workbook()
    ws = wb.active
    ws.append(["Executive Name", "Designation", "Department", "Email"])
    ws.append(["A", "CFO", None, "a@example.com"])
    ws.append(["B", None, None, None])
    ws.append(["C", "VP – Engineering", "Sales", "=1+1"])
    ws["A1"].font = Font(bold=True)
    ws["B2"].fill = PatternFill("solid", fgColor="FFFF00")
    wb.create_sheet("Notes").append(["just", "some", "notes"])
    out = io.BytesIO()
    wb.save(out)
    return out.getvalue()


def test_only_column_c_changes():
    data = make_book()
    assert [s.ok for s in inspect(data, "x.xlsx")] == [True, False]
    rows = map_rows(data, "x.xlsx", ["Sheet"])
    result = load_workbook(io.BytesIO(build_output(data, "x.xlsx", rows)))
    before = load_workbook(io.BytesIO(data))
    for name in before.sheetnames:
        for row in before[name].iter_rows():
            for cell in row:
                if not (name == "Sheet" and cell.column == 3):
                    assert result[name][cell.coordinate].value == cell.value
    ws = result["Sheet"]
    assert [ws["C2"].value, ws["C3"].value, ws["C4"].value] == ["Finance", None, "Sales"]
    assert ws["A1"].font.bold and ws["B2"].fill.fgColor.rgb.endswith("FFFF00")


def test_overwrite_option():
    data = make_book()
    rows = map_rows(data, "x.xlsx", ["Sheet"], keep_existing=False)
    assert [r.department for r in rows] == ["Finance", "Information Technology"]


def test_csv_input_and_formula_text_is_not_executed():
    data = "Executive Name,Designation,Department\n=HYPERLINK(1),CTO,\n".encode()
    rows = map_rows(data, "x.csv", ["Org Chart"])
    ws = load_workbook(io.BytesIO(build_output(data, "x.csv", rows, add_notes_sheet=True)))["Org Chart"]
    assert ws["C2"].value == "Information Technology"
    assert ws["A2"].data_type == "s"


def test_other_data_in_column_c_is_protected():
    data = b"Executive Name,Designation,Company Name\nA,CTO,Acme\n"
    assert not inspect(data, "x.csv")[0].ok


# ---------------------------------------------------------------- "Generic" no longer exists
RANK_ONLY = ["Director", "Vice President", "Executive Director", "Senior Vice President", "Vice President, Global", "Head",
             "Managing Director", "Senior Manager", "Global Director"]


@pytest.mark.parametrize("title", RANK_ONLY)
def test_rank_only_titles_go_to_operations_or_executive_never_generic(title):
    res = classify(title)
    assert res.department in ("Operations", "Executive Management")
    assert "generic" not in (res.status + res.department + res.reason).lower()


@pytest.mark.parametrize("title", ["Director", "Vice President", "Executive Director", "Senior Vice President", "Global Director"])
def test_rank_only_titles_become_operations_and_are_flagged_for_review(title):
    res = classify(title)
    assert (res.department, res.status) == ("Operations", "Please check")
    assert "Operations was used" in res.reason


def test_top_of_the_organisation_stays_executive_management():
    for title in ("President", "Group President", "Chairman", "Founder"):
        assert (classify(title).department, classify(title).status) == ("Executive Management", "Matched")


def test_managing_director_without_a_function_is_operations_not_executive_management():
    for title in ("Managing Director", "Group Managing Director", "Managing Partner", "Managing Director, Asia Pacific",
                  "Senior Vice President, Managing Director, Middle East"):
        assert classify(title).department == "Operations", title
    # a stated function or a clear top-of-company word still wins
    assert classify("Managing Director, Finance").department == "Finance"
    assert classify("Managing Director & CEO").department == "Executive Management"


def test_status_labels_never_include_generic():
    from departments.classifier import MATCHED, CHECK
    statuses = {classify(t).status for t in list(CASES) + RANK_ONLY + ["Wizard of Light Bulb Moments", "Retired CEO"]}
    assert statuses <= {MATCHED, CHECK}
    import departments.classifier as classifier
    assert not hasattr(classifier, "GENERIC")


@pytest.mark.parametrize("title", [
    "Director of Continuous Improvement", "VP Operational Excellence", "Head of Lean Transformation", "Six Sigma Black Belt Leader",
    "Head of Fleet", "VP Transportation", "Director of Maintenance", "Head of Field Services", "Head of Program Management",
    "Director, Business Excellence", "Process Improvement Director", "Chief Operating Officer", "VP Plant Operations",
])
def test_operational_responsibilities_are_recognised_as_operations(title):
    res = classify(title)
    assert (res.department, res.status) == ("Operations", "Matched"), res


def test_operational_rules_do_not_steal_other_functions():
    assert classify("VP of Finance").department == "Finance"
    assert classify("Head of Marketing Operations").department == "Marketing"
    assert classify("CTO").department == "Information Technology"
    assert classify("Director of Lean Manufacturing").department == "Operations"
    assert classify("Real Estate Finance").department != "Information Technology"


def test_existing_generic_in_column_c_is_replaced():
    data = b"Executive Name,Designation,Department\nA,Director,Generic\nB,CFO,generic\nC,Head of Fleet,Generic\n"
    for keep in (True, False):
        rows = map_rows(data, "x.csv", ["Org Chart"], keep_existing=keep)
        assert [r.department for r in rows] == ["Operations", "Finance", "Operations"]
        assert all("Generic" in r.reason or "generic" in r.reason for r in rows)         # the reason says what was replaced
    ws = load_workbook(io.BytesIO(build_output(data, "x.csv", rows))).active
    assert [ws[f"C{i}"].value for i in (2, 3, 4)] == ["Operations", "Finance", "Operations"]


def test_every_output_is_one_of_the_seven_departments():
    seven = {"Executive Management", "Marketing", "Operations", "Sales", "Finance", "Human Resources", "Information Technology"}
    titles = list(CASES) + RANK_ONLY + ["???", "Wizard", "Chief", "Retired Partner", "Board Member", "Honorary Fellow"]
    assert {classify(t).department for t in titles} <= seven
