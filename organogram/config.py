"""
Central configuration for the Organogram Conversion Tool.

Everything that is *convention* rather than *logic* lives here, so the engine
itself stays organisation-neutral. The values below were derived by comparing
the Vertiv raw data against the Vertiv Final workbook (see README, "Rules").
"""
from __future__ import annotations

import re
from dataclasses import dataclass, field

from .hierarchy import HierarchyConfig

# --------------------------------------------------------------------------
# Output schema (identical, in this order, on every output sheet)
# --------------------------------------------------------------------------
OUTPUT_COLUMNS = [
    "Name", "Phone", "Email", "Designation", "Department", "Location",
    "ReportsToName", "PhotoUrl", "DetailifAny", "PersonaUserId", "LinkedinUrl",
]
NA = "N/A"                        # placeholder the Final uses for "no data"
CONSTANT_NA_COLUMNS = ["DetailifAny", "PersonaUserId"]   # always "N/A" in the Final
FILL_NA_COLUMNS = ["Phone", "Email"]                     # "N/A" only when empty in source

# Fields that must be present for a row to be considered complete.
MANDATORY_FIELDS = ["Name", "Designation", "Department"]
# Fields that are expected but whose absence is only a warning.
EXPECTED_FIELDS = ["Location", "LinkedinUrl"]

# --------------------------------------------------------------------------
# Raw column auto-mapping: canonical field -> accepted header names
# (compared after lower-casing and removing every non-alphanumeric char)
# --------------------------------------------------------------------------
FIELD_SYNONYMS: dict[str, list[str]] = {
    "name": ["name", "fullname", "executivename", "personname", "contactname", "employeename"],
    "designation": ["designation", "title", "jobtitle", "position", "role", "currenttitle"],
    "department": ["department", "dept", "function", "businessunit", "team", "group"],
    "company": ["companyname", "company", "organization", "organisation", "employer"],
    "phone": ["contactnumber", "phone", "phonenumber", "mobile", "telephone", "tel", "contactno"],
    "email": ["email", "emailaddress", "mail", "emailid"],
    "location": ["country", "location", "region", "city", "geography"],
    "linkedin": ["linkedin", "linkedinurl", "linkedinprofile", "profileurl", "linkedinlink", "profile"],
    "reports_to": ["reportstoname", "reportsto", "manager", "managername", "supervisor",
                   "reportingto", "reportingmanager"],
    "photo": ["photourl", "photo", "imageurl", "image", "picture", "headshot"],
}
FIELD_LABELS = {
    "name": "Name", "designation": "Designation", "department": "Department",
    "company": "Company", "phone": "Phone", "email": "Email", "location": "Location",
    "linkedin": "LinkedinUrl", "reports_to": "ReportsToName", "photo": "PhotoUrl",
}
REQUIRED_SOURCE_FIELDS = ["name", "designation"]

# --------------------------------------------------------------------------
# Sheet naming (raw Department value -> output sheet). Derived from the Final.
# Keys are compared lower-cased with whitespace collapsed.
# --------------------------------------------------------------------------
BOARD_SHEET = "Board Of Directors"
EXEC_SHEET = "Executive Management"

SHEET_ALIASES: dict[str, str] = {
    "board of directors": BOARD_SHEET,
    "board": BOARD_SHEET,
    "em": EXEC_SHEET,
    "executive management": EXEC_SHEET,
    "executive team": EXEC_SHEET,
    "marketing": "Marketing Org",
    "operations": "Operations Org",
    "sales & bd": "Sales Org",
    "sales and bd": "Sales Org",
    "sales": "Sales Org",
    "finance & accounting": "Finance Org",
    "finance": "Finance Org",
    "human resources": "HR Org",
    "hr": "HR Org",
    "information technology": "IT Org",
    "it": "IT Org",
    # "Generic" is not a department: anything still labelled that way belongs to Operations
    "generic": "Operations Org",
}
# Order in which the known sheets are written (Final: Marketing, Operations, Sales, Finance, HR, IT).
KNOWN_SHEET_ORDER: list[str] = [BOARD_SHEET, EXEC_SHEET]
for _s in SHEET_ALIASES.values():
    if _s not in KNOWN_SHEET_ORDER:
        KNOWN_SHEET_ORDER.append(_s)

# Convention seen in the Final: the regional Presidents are listed first on "Operations Org"
# (all three), even when their source Department is Sales & BD. Switchable in the options.
CROSS_LIST_SHEET = "Operations Org"
CROSS_LIST_PATTERN = re.compile(r"^president\b", re.I)

SHEET_SUFFIX = " Org"          # used when a new department needs an auto-generated sheet name
MIN_ROWS_FOR_AUTO_SHEET = 2    # a one-person department does not get its own sheet (flagged instead)

# Sheets that mark "the top of the organisation". Raw rows that appear *before*
# the first such row are treated as a separate list (see README) and excluded
# from the main workbook (but kept in the validation report).
ANCHOR_SHEETS = {BOARD_SHEET, EXEC_SHEET}

# --------------------------------------------------------------------------
# Titles / seniority
# --------------------------------------------------------------------------
DESIGNATION_DELIMITER = ", "    # first occurrence splits Designation | Department (as in the Final)

# A comma-separated segment that is *only* a job title keeps belonging to the
# Designation (e.g. "Senior Vice President, Managing Director, Middle East & EMEA Service").
PURE_TITLE_PATTERN = re.compile(
    r"""^\s*(?:(?:global|senior|sr\.?|executive|managing|associate|assistant|deputy|
        regional|group|vice|principal|co-?)\s+)*
        (?:vice\s+president|president|director|general\s+manager|managing\s+director|
           chairman|chairperson|chair|partner|ceo|cfo|coo|cto|cio|ciso|cmo|chro|
           chief\s+[\w&/\- ]+?\s+officer)\s*$""",
    re.IGNORECASE | re.VERBOSE,
)
# Words that make a first segment "look like" a job title (used only to raise review flags).
TITLE_KEYWORDS = re.compile(
    r"(director|president|chief|officer|manager|head|chair|vp\b|lead|controller|counsel|"
    r"engineer|architect|analyst|specialist|consultant|executive|partner|founder|principal)",
    re.IGNORECASE,
)

# Seniority (hierarchy) levels are NOT defined here any more: the order of titles is a user setting
# (see organogram/hierarchy.py and the "Hierarchy Configuration" section of the app).
LEVEL_COLUMN = "HierarchyLevel"   # optional last output column: 1 = most senior; blank = title not in the hierarchy

# Titles that suggest a seat on the executive team. Used to *suggest* Executive
# Management members; membership itself is not derivable from raw data.
EXEC_TITLE_PATTERNS = [
    re.compile(r"^chief\s.+\sofficer", re.I),
    re.compile(r"^(ceo|cfo|coo|cto|cio|ciso|cmo|chro)\b", re.I),
    re.compile(r"^president\b", re.I),
    re.compile(r"^executive\s+vice\s+president", re.I),
]
CEO_PATTERN = re.compile(r"^(chief\s+executive\s+officer|ceo)\b", re.I)
CHAIR_PATTERN = re.compile(r"\bchair(man|woman|person)?\b", re.I)

# --------------------------------------------------------------------------
# Optional standardisation helpers (all OFF by default: the Final keeps raw text)
# --------------------------------------------------------------------------
COUNTRY_SYNONYMS = {
    "usa": "United States", "us": "United States", "u.s.": "United States", "u.s.a.": "United States",
    "uk": "United Kingdom", "u.k.": "United Kingdom", "uae": "United Arab Emirates",
}
TRACKING_QUERY_KEYS = {"isselfprofile", "originalsubdomain", "trk", "utm_source", "utm_medium", "utm_campaign"}

EXCEL_SHEETNAME_MAX = 31


@dataclass
class CleanOptions:
    """Cleaning switches. Defaults reproduce the reference Final (raw text preserved)."""
    trim_whitespace: bool = False       # strip leading/trailing spaces & line breaks
    collapse_spaces: bool = False       # collapse repeated inner spaces
    normalise_urls: bool = False        # add https://, drop tracking query strings
    standardise_countries: bool = False # USA -> United States, etc.
    split_combined_titles: bool = True  # "SVP - Head of X" -> Designation "Senior Vice President" | Department "<dept>, Head of X"


@dataclass
class ProcessOptions:
    clean: CleanOptions = field(default_factory=CleanOptions)
    skip_rows_before_anchor: bool = True    # see ANCHOR_SHEETS
    min_rows_for_sheet: int = MIN_ROWS_FOR_AUTO_SHEET
    suggest_exec_members: bool = True       # pre-select rule-based Executive Management candidates
    add_missing_managers: bool = True       # a named manager who is not on the sheet is added (1 hop)
    apply_board_rule: bool = True           # Board members report to the single Chairman
    cross_list_presidents: bool = True      # Presidents are also listed first on "Operations Org" (Final convention)
    hierarchy: HierarchyConfig | None = None  # user-defined seniority order; None = the built-in starting point
    add_level_column: bool = True           # write HierarchyLevel as the last column of every sheet
    sort_by_hierarchy: bool = True          # order rows on each sheet by hierarchy level (unmatched titles last)
