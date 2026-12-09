"""
Row-level transformation rules (derived from the reference Final workbook):

  * Designation "Title, Function"  ->  Designation | Department  (split on the first ", ")
  * Designation "Title - Another title" -> first title stays in Designation, the others are added to Department (comma-separated)
  * Phone / Email empty            ->  "N/A"
  * DetailifAny / PersonaUserId    ->  "N/A"
  * Country                        ->  Location, LinkedIn -> LinkedinUrl (unchanged)

Anything not covered by those rules is left untouched; optional standardisation
(whitespace, URLs, country names) is opt-in via CleanOptions.
"""
from __future__ import annotations

import re
from urllib.parse import parse_qsl, urlencode, urlsplit, urlunsplit

from .config import (
    COUNTRY_SYNONYMS, DESIGNATION_DELIMITER, NA, PURE_TITLE_PATTERN,
    TITLE_KEYWORDS, TRACKING_QUERY_KEYS, CleanOptions,
)
from .hierarchy import HierarchyMatcher, Match, default_matcher

# --------------------------------------------------------------------------
# Text helpers
# --------------------------------------------------------------------------
_MOJIBAKE_MARKERS = re.compile(r"[ÃÂÄÅ][^\x00-\x7f]|â€")


def fix_mojibake(text: str) -> str:
    """Repair UTF-8 text that was mistakenly decoded as Windows-1252 (e.g. 'KasumoviÄ‡' -> 'Kasumović').
    Returns the input unchanged if it does not look like mojibake."""
    if not text or not _MOJIBAKE_MARKERS.search(text):
        return text
    buf = bytearray()
    for ch in text:
        try:
            buf += ch.encode("cp1252")
        except UnicodeEncodeError:
            if ord(ch) < 256:           # C1 control chars that cp1252 leaves undefined
                buf.append(ord(ch))
            else:
                return text
    try:
        return buf.decode("utf-8")
    except UnicodeDecodeError:
        return text


def looks_mojibake(text: str) -> bool:
    return fix_mojibake(text) != text


def norm_key(text: str) -> str:
    """Matching key for names: mojibake repaired, whitespace collapsed, case-insensitive."""
    return re.sub(r"\s+", " ", fix_mojibake(text or "")).strip().lower()


def url_key(url: str) -> str:
    u = (url or "").strip().lower()
    u = u.split("?")[0].split("#")[0].rstrip("/")
    return re.sub(r"^https?://(www\.)?", "", u)


def is_linkedin_profile(url: str) -> bool:
    return bool(re.match(r"^(https?://)?([a-z]{2,3}\.)?(www\.)?linkedin\.com/(in|pub)/", (url or "").strip(), re.I))


def clean_text(value: str, opts: CleanOptions, *, collapse: bool = False) -> str:
    v = value if isinstance(value, str) else ("" if value is None else str(value))
    if opts.trim_whitespace:
        v = re.sub(r"[\r\n\t]+", " ", v).strip()
    if collapse and opts.collapse_spaces:
        v = re.sub(r" {2,}", " ", v)
    return v


def normalise_url(url: str) -> str:
    u = (url or "").strip()
    if not u:
        return u
    if not re.match(r"^[a-z][a-z0-9+.-]*://", u, re.I):
        u = "https://" + (u[2:] if u.startswith("//") else u)
    parts = urlsplit(u)
    q = [(k, v) for k, v in parse_qsl(parts.query, keep_blank_values=True) if k.lower() not in TRACKING_QUERY_KEYS]
    return urlunsplit((parts.scheme, parts.netloc, parts.path, urlencode(q), ""))


def standardise_country(value: str) -> str:
    v = (value or "").strip()
    if not v:
        return value
    # only the last comma-separated token is a country ("Ohio, USA" -> "Ohio, United States")
    head, sep, tail = v.rpartition(",")
    token = tail.strip()
    repl = COUNTRY_SYNONYMS.get(token.lower())
    if repl is None:
        return value
    return f"{head}{sep} {repl}" if sep else repl


# --------------------------------------------------------------------------
# Designation split
# --------------------------------------------------------------------------
def split_designation(designation: str, raw_department: str) -> tuple[str, str, list[str]]:
    """Return (Designation, Department, notes).

    Rule (verified on all 217 in-scope Vertiv rows): split at the first ", ".
    Following comma-segments that are *pure titles* stay in the Designation. If
    there is no ", " the raw Department column supplies the Department.
    """
    d = designation or ""
    notes: list[str] = []
    if DESIGNATION_DELIMITER not in d:
        if "," in d:
            notes.append("comma_no_space")
        return d, raw_department or "", notes + ["no_delimiter"]

    parts = d.split(DESIGNATION_DELIMITER)
    title = parts[0]
    i = 1
    while i < len(parts) - 1 and PURE_TITLE_PATTERN.match(parts[i]):
        title += DESIGNATION_DELIMITER + parts[i]
        i += 1
        if "multi_title" not in notes:
            notes.append("multi_title")
    dept = DESIGNATION_DELIMITER.join(parts[i:])
    if not dept.strip():
        dept = raw_department or ""
        notes.append("empty_remainder")
    if not TITLE_KEYWORDS.search(title):
        notes.append("first_segment_not_title")
    return title, dept, notes


# Separators that join several titles inside ONE designation: a dash with a space on at least one side
# ("SVP - National Accounts", "Senior Vice President- Head of Sales"), a spaced pipe or a spaced slash.
# A dash with no space ("Vice-President", "Co-Founder", "Non-Executive") is part of the word and is never split.
_COMBINED_SEP = re.compile(r"\s+[-\u2013\u2014]\s*|[-\u2013\u2014]\s+|\s+\|\s+|\s+/\s+")
_RANK_ABBREVIATIONS = {"svp": "Senior Vice President", "evp": "Executive Vice President", "vp": "Vice President"}


# "<Title> of <Function>": Head of Sales -> Head | Sales.  Only these leadership titles are split; "Chief of Staff" and similar fixed
# titles are not in the list, so they stay whole.
_TITLE_OF_FUNCTION = re.compile(
    r"""^\s*(?P<title>(?:(?:global|group|regional|senior|sr\.?|executive|managing|deputy|associate|assistant|interim|acting|vice|co-?)\s+)*
        (?:head|director|vice\s+president|president|vp|svp|evp|general\s+manager|manager|lead|partner))
        \s+of\s+(?P<function>\S.*?)\s*$""",
    re.IGNORECASE | re.VERBOSE,
)


def split_combined_titles(title: str, dept: str, dept_first: bool = True) -> tuple[str, str, bool]:
    """Separate a designation that holds more than a title. The title stays in Designation, everything else is added to
    the Department, separated by commas. Nothing is dropped. Returns (Designation, Department, changed).

      "SVP - Head of Wealth Mgmt Business Development" | "Sales"
            -> "Senior Vice President"  | "Sales, Head of Wealth Mgmt Business Development"
      "Senior Vice President, Managing Director"       | "Middle East & EMEA Service"
            -> "Senior Vice President"  | "Managing Director, Middle East & EMEA Service"
      "Head of Sales - Americas"                       | "Sales"
            -> "Head"                   | "Sales, Americas"

    dept_first: the Department came from the source Department column, so it is listed first. When it came from the text
    after the comma in the designation, the function in the title ("Director of Marketing, EMEA") comes first, as written.

    Only applied when the first part really looks like a job title, so a text such as "Americas - Finance" is left as it is."""
    original_title, original_dept = title, dept
    title, dept = title or "", dept or ""
    lead_extras: list[str] = []
    # titles joined with a comma (the ones split_designation kept together because each is a plain title)
    if DESIGNATION_DELIMITER in title:
        head, *rest = title.split(DESIGNATION_DELIMITER)
        if head.strip() and TITLE_KEYWORDS.search(head) and all(PURE_TITLE_PATTERN.match(r) for r in rest):
            title, lead_extras = head, [r.strip() for r in rest if r.strip()]
    # titles joined with a dash / pipe / slash
    parts = [p.strip() for p in _COMBINED_SEP.split(title)]
    dash_extras: list[str] = []
    if len(parts) > 1 and parts[0] and TITLE_KEYWORDS.search(parts[0]):
        title, dash_extras = parts[0], [p for p in parts[1:] if p]
    # "<Title> of <Function>"
    function = ""
    m = _TITLE_OF_FUNCTION.match(title)
    if m:
        title, function = m.group("title").strip(), m.group("function").strip()
    if not (lead_extras or dash_extras or function):
        return original_title, original_dept, False

    title = _RANK_ABBREVIATIONS.get(title.replace(".", "").lower(), title.strip() if (dash_extras or function) else title)
    dept_piece = [dept] if dept.strip() else []
    func_piece = [function] if function else []
    pieces = (dept_piece + func_piece if dept_first else func_piece + lead_extras + dept_piece) + \
             (lead_extras if dept_first else []) + dash_extras
    have: set[str] = set()
    out: list[str] = []
    for piece in pieces:
        # skip a piece that only repeats something already there ("Sales" twice), never anything else
        keys = {re.sub(r"\s+", " ", x).strip().lower() for x in piece.split(",") if x.strip()}
        if keys and keys <= have:
            continue
        have |= keys
        out.append(piece)
    return title, ", ".join(out), True


def title_level(designation: str, matcher: HierarchyMatcher | None = None) -> Match:
    """Hierarchy level of a title according to the user's hierarchy configuration
    (1 = most senior). level is None when the title is not in the hierarchy: it is flagged, never guessed."""
    return (matcher or default_matcher()).match(designation)


# --------------------------------------------------------------------------
# Whole-record transform
# --------------------------------------------------------------------------
def transform_record(rec: dict, opts: CleanOptions, matcher: HierarchyMatcher | None = None) -> dict:
    """rec has the canonical raw fields; returns the output fields + routing/meta."""
    g = lambda k: rec.get(k, "") or ""
    name = clean_text(g("name"), opts, collapse=True)
    designation_raw = clean_text(g("designation"), opts)
    raw_dept = clean_text(g("department"), opts)
    title, dept, notes = split_designation(designation_raw, raw_dept)
    full_title = title                      # the hierarchy level is always read from the full title, exactly as before
    if opts.split_combined_titles:
        title, dept, changed = split_combined_titles(title, dept, dept_first="no_delimiter" in notes)
        if changed:
            notes = notes + ["combined_titles_split"]

    phone = clean_text(g("phone"), opts)
    email = clean_text(g("email"), opts)
    location = clean_text(g("location"), opts)
    if opts.standardise_countries:
        location = standardise_country(location)
    url = clean_text(g("linkedin"), opts)
    if opts.normalise_urls:
        url = normalise_url(url)
    photo = clean_text(g("photo"), opts)
    reports_to = clean_text(g("reports_to"), opts, collapse=True)

    lvl = title_level(full_title, matcher)
    return {
        "TitleBeforeSplit": full_title,
        "Name": name,
        "Phone": phone if phone.strip() else NA,
        "Email": email if email.strip() else NA,
        "Designation": title,
        "Department": dept,
        "Location": location,
        "ReportsToName": reports_to,
        "PhotoUrl": photo,
        "DetailifAny": NA,
        "PersonaUserId": NA,
        "LinkedinUrl": url,
        # meta (never exported to the workbook)
        "RawDesignation": designation_raw,
        "RawDepartment": raw_dept,
        "Level": lvl.level,
        "LevelLabel": lvl.label,
        "LevelStatus": lvl.status,
        "LevelNote": lvl.note,
        "SplitNotes": notes,
    }
