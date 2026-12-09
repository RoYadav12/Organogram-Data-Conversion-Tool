"""Rule-based department classifier for executive job titles.

Free, offline and repeatable: the same title always gets the same department.

How a title is read (first step that finds an answer wins):
  1. Your own rules in custom_rules.csv
  2. Assistants / chief of staff (supporting roles, not heads of that function)
  3. "Chief ... Officer" written in full
  4. C-suite abbreviations (CFO, CTO, ...)
  5. Functional words ("Marketing", "Risk", "Technology" ...)
  6. Investment / asset-class words ("Equity", "Private Credit", "Lending" ...)
  7. Nothing functional found -> Executive Management only for the clear top of the organisation (CEO / President /
     Chairman / Founder / Owner / Board member). Anything else - including "Managing Director" - goes to Operations
     (there is no "Generic" department)

The rules first recognise the detailed function (Legal, Supply Chain, Investment ...),
then APPROVED_FOR folds it into one of the seven approved departments.
"""
from __future__ import annotations

import csv
import re
from dataclasses import dataclass
from pathlib import Path

# ---------------------------------------------------------------- departments
OPS = "Operations"
IT = "Information Technology"
SEC = "Information Security"
FIN = "Finance"
HR = "Human Resources"
MKT = "Marketing"
COMMS = "Corporate Communications"
SALES = "Sales"
CX = "Customer Experience"
LEGAL = "Legal"
COMPL = "Compliance"
RISK = "Risk Management"
AUDIT = "Internal Audit"
DATA = "Data & Analytics"
ENG = "Engineering"
PRODUCT = "Product Management"
STRAT = "Strategy"
INV = "Investment Management"
RES = "Research"
CREDIT = "Credit & Underwriting"
VAL = "Valuation"
SUST = "Sustainability"
GOV = "Government Affairs"
ADMIN = "Administration"
SUPPLY = "Supply Chain"
PROC = "Procurement"
MFG = "Manufacturing"
QUAL = "Quality"
RND = "Research & Development"
EHS = "Health & Safety"
MERCH = "Merchandising"
CONSTR = "Construction"

# ---------------------------------------------------------------- the only permitted outputs
EXEC = "Executive Management"
DEPARTMENTS = [EXEC, MKT, OPS, SALES, FIN, HR, IT]

# detailed function -> approved department. Change a line here to move a whole function.
APPROVED_FOR = {
    EXEC: EXEC, MKT: MKT, OPS: OPS, SALES: SALES, FIN: FIN, HR: HR, IT: IT,
    SEC: IT, DATA: IT, ENG: IT,
    COMMS: MKT, PRODUCT: MKT, MERCH: MKT,
    INV: FIN, RES: FIN, CREDIT: FIN, VAL: FIN, RISK: FIN, AUDIT: FIN,
    CX: OPS, LEGAL: OPS, COMPL: OPS, STRAT: OPS, SUST: OPS, GOV: OPS, ADMIN: OPS,
    SUPPLY: OPS, PROC: OPS, MFG: OPS, QUAL: OPS, RND: OPS, EHS: OPS, CONSTR: OPS,
}

# overall enterprise leadership ("Vice President" is rank only, so it does not count)
TOP_LEVEL = (r"\bchief executive\b|\bCEO\b|(?<!vice )(?<!vice-)\bpresident\b|\bmanaging (?:director|partner)\b|"
             r"\bchair(?:man|woman|person)?\b|\bfounder\b|\bowner\b|\bboard (?:member|director)\b")

# Only these say "Executive Management" by themselves. "Managing Director / Partner" is a rank, not a function, so it is
# NOT in this list: with no function stated it goes to Operations.
EXEC_ONLY = (r"\bchief executive\b|\bCEO\b|(?<!vice )(?<!vice-)\bpresident\b|"
             r"\bchair(?:man|woman|person)?\b|\bfounder\b|\bowner\b|\bboard (?:member|director)\b")
EXEC_DEFAULT_REASON = "Leadership title with no function stated, so Operations was used"

# Status shown to the user
MATCHED = "Matched"
CHECK = "Please check"


@dataclass
class Result:
    department: str
    status: str
    reason: str


# ---------------------------------------------------------------- rules
# Functional words. These describe what a person actually does.
STRONG_RULES: list[tuple[str, str]] = [
    # longer phrases that would otherwise be misread
    (SEC, r"information security|cyber[\s-]?security|\bcyber\b|\binfosec\b|\bit security"),
    (SUPPLY, r"distribution (?:and|&) logistics|logistics (?:and|&) distribution"),
    (QUAL, r"food safety"),
    (RISK, r"loss prevention"),
    (SALES, r"\be-?commerce\b|account (?:management|manager|director)|relationship (?:management|manager)|"
            r"client (?:relations(?:hips?)?|management|success)|customer (?:relations(?:hips?)?|success)"),
    (MKT, r"market research|consumer insights|product marketing"),
    (RND, r"(?:clinical|scientific|laboratory) research"),
    (MFG, r"(?:mechanical|civil|electrical|chemical|process|industrial|plant|field|maintenance) engineer(?:ing|s)?"),
    (IT, r"(?:enterprise|business) applications|^infrastructure\b(?! (?:debt|equity|invest\w*|finance|fund))"),
    (RND, r"research (?:and|&) development|\br ?& ?d\b"),
    (EHS, r"health(?:,| and| &)? safety|\behs\b|\bhse\b"),
    (SALES, r"sales (?:operations|enablement|engineering|strategy)|pre-?sales|revenue operations"),
    (FIN, r"revenue cycle|investor relations"),
    (MKT, r"marketing communications?|customer acquisition"),
    (HR, r"talent (?:acquisition|sourcing|management|development)"),
    # technology and data
    (IT, r"information technology|\btechnology\b|\btechnologies\b|information systems|business systems|"
         r"information officer|digital transformation|\bdevops\b|\bcloud\b|\bapplications?\b(?= (?:development|support|delivery))|"
         r"(?:enterprise|solutions?|cloud) architect\w*|^applications\b|(?-i:\bSAP\b|\bERP\b)|\bit infrastructure|\bnetwork(?:s)? (?:operations|engineering|infrastructure)"),
    (IT, r"(?-i:\bIT\b)"),
    (DATA, r"\bdata\b|\banalytics\b|business intelligence|artificial intelligence|(?-i:\bAI\b)|machine learning"),
    (ENG, r"\bengineering\b|\bengineers?\b|software development"),
    # people
    (HR, r"human resour?ces?|(?-i:\bHR\b)|\btalent\b|\brecruit\w*|\bpeople\b|total rewards|\bcompensation\b|"
         r"learning (?:and|&) development|\bdiversity\b|\binclusion\b|\bculture\b|employee relations"),
    # control functions
    (LEGAL, r"\blegal\b|\bcounsel\b|\battorney\b|\blitigation\b|(?:company|corporate) secretary"),
    (COMPL, r"\bcompliance\b|regulatory affairs|anti[\s-]money|\bethics\b"),
    (RISK, r"\brisks?\b"),
    (AUDIT, r"\baudit\w*"),
    # finance. "Leveraged Finance", "Real Estate Finance" etc. are investment businesses, not the finance team
    (FIN, r"(?<!leveraged )(?<!structured )(?<!estate )(?<!agricultural )(?<!project )\bfinance\b|"
          r"financial (?:officer|planning|controller|control|reporting|operations|analysis)|\bcontroller\b|\bcontrolling\b|"
          r"\btreasur\w+|\baccounting\b|\baccountant\b|\baccounts (?:payable|receivable)|\bfp ?& ?a\b|\btax(?:ation)?\b"),
    # go-to-market
    (MKT, r"\bmarketing\b|\bbrand(?:ing)?\b|\bcreative\b|\bcontent\b|\bevents\b|\bsponsorships?\b|demand generation|advertising"),
    (COMMS, r"\bcommunications?\b|public relations|media relations|corporate affairs"),
    (SALES, r"\bsales\b|business development|national accounts|(?:key|strategic) accounts|account executive|"
            r"\brevenue\b|\bcommercial\b(?! (?:real estate|lending|bank\w*|mortgage|credit))|\bintermediary\b|\bwholesal\w+|"
            r"(?<!supply )\bdistribution\b(?! cent)|consultant relations|client solutions|\brfps?\b|channel partners?"),
    (CX, r"client (?:experience|services?|support)|customer (?:experience|services?|support|care)|"
         r"contact cent(?:er|re)|call cent(?:er|re)"),
    (GOV, r"government(?:al)? (?:affairs|relations)|public (?:affairs|policy)"),
    # supply side
    (SUPPLY, r"supply chain|\blogistics\b|\bwarehous\w+|distribution cent(?:er|re)|\bfulfil?lment\b"),
    (PROC, r"\bprocurement\b|\bpurchasing\b|\bsourcing\b"),
    (MFG, r"\bmanufacturing\b|\bplant (?:manager|director|operations|head)|production (?:manager|operations|planning|director)|^production$"),
    (QUAL, r"quality (?:assurance|control|management|officer)|^quality\b"),
    (MERCH, r"\bmerchandis\w+"),
    (CONSTR, r"\bconstruction\b(?! (?:lending|loans?|finance))"),
    # product, strategy
    (PRODUCT, r"^product\b(?! marketing)|\bproducts? (?:development|management|pricing|strategy|business management|owner|manager|officer)"),
    (STRAT, r"(?:corporate|business|enterprise|company|group) (?:strategy|development)|strategy officer|strategic (?:planning|initiatives)|"
            r"^strategy\b|\bm ?& ?a\b|mergers"),
    # investment businesses
    (INV, r"portfolio (?:manag\w+|analysis|analyst|specialist|strateg\w+|construction)|investment officer|"
          r"asset management|investment management|\btrading\b|\btrader\b|fund manager|wealth management"),
    (RES, r"\bresearch\b|\beconomi(?:st|sts|cs|c)\b|quantitative modell?ing"),
    (CREDIT, r"\bunderwrit\w+|credit officer|\boriginations?\b|(?:loan|special) servicing|credit (?:analysis|administration)"),
    (VAL, r"\bapprais\w+|\bvaluations?\b"),
    (SUST, r"\bsustainab\w+|(?-i:\bESG\b)|corporate (?:social )?responsibility"),
    # support
    (ADMIN, r"\bfacilit(?:y|ies)\b|\badministration\b|\badministrative\b|office manager|\bworkplace\b|corporate services|"
            r"(?:physical|corporate) security"),
    # general operations: titles that describe running the business, delivering, improving or maintaining it
    (OPS, r"\boperations\b|\boperating\b|\boperational\b|project management|program(?:me)? management|(?-i:\bPMO\b)|"
          r"(?:operational|business|process) excellence|continuous improvement|process improvement|\blean\b|six sigma|"
          r"\bfleet\b|\btransportation\b|\bmaintenance\b|field services?"),
]

# Investment / asset-class words. Used only when no functional word is present.
WEAK_RULES: list[tuple[str, str]] = [
    (INV, r"\binvest(?:ment|ments|ing)\b|\bequit(?:y|ies)\b|fixed income|\bcredit\b|\bdebt\b|\bbonds?\b|\bsecurities\b|"
          r"high yield|\blending\b|leveraged finance|structured finance|capital markets|\bportfolio\b|"
          r"\b(?:core|debt|investment|trading) strateg(?:y|ies)\b|\balternatives\b|\bacquisitions\b|\btransactions\b|\bhedge fund"),
    (SALES, r"\bclient group\b"),
]

# When one of these directly follows a function it belongs to that function:
# "Marketing Operations" is Marketing, "HR Strategy" is Human Resources.
SUFFIX_WORDS = r"(?:operations|operating|strategy|administration)"

# "Chief X Officer" where X alone is not covered by the rules above
CHIEF_WORDS = {
    "information": IT, "information security": SEC, "financial": FIN, "finance": FIN,
    "marketing": MKT, "human resources": HR, "people": HR, "operating": OPS, "operations": OPS,
    "revenue": SALES, "commercial": SALES, "sales": SALES, "growth": SALES, "legal": LEGAL,
    "data": DATA, "analytics": DATA, "investment": INV, "credit": CREDIT, "strategy": STRAT,
    "product": PRODUCT, "digital": IT, "customer": CX, "client": CX, "experience": CX,
    "administrative": ADMIN, "communications": COMMS, "supply chain": SUPPLY,
    "executive": EXEC, "business": OPS, "security": SEC, "sustainability": SUST, "medical": RND,
    "scientific": RND, "innovation": STRAT, "merchandising": MERCH,
}

# abbreviation -> (department, needs checking, note)
ACRONYMS = {
    "CEO": (EXEC, False, ""),
    "COO": (OPS, False, ""),
    "CFO": (FIN, False, ""),
    "CTO": (IT, False, ""),
    "CIO": (IT, True, "CIO can also mean Chief Investment Officer"),
    "CISO": (SEC, False, ""),
    "CHRO": (HR, False, ""),
    "CMO": (MKT, True, "CMO can also mean Chief Medical Officer"),
    "CRO": (SALES, True, "CRO can also mean Chief Risk Officer"),
    "CLO": (LEGAL, False, ""),
    "CDO": (DATA, False, ""),
    "CCO": (OPS, True, "CCO is ambiguous (Compliance, Commercial, Credit, Customer, Communications)"),
    "CSO": (SALES, True, "CSO can also mean Chief Strategy or Security Officer"),
    "CPO": (HR, True, "CPO can also mean Chief Product or Procurement Officer"),
    "CAO": (OPS, True, "CAO is ambiguous (Administrative, Accounting, Analytics)"),
}

# Words that only describe rank or place; a title made of these alone is "generic"
FILLER = set("""
chief officer president vice vp svp evp avp director directors managing manager head lead leader senior sr jr junior executive
deputy assistant associate principal partner chair chairman chairwoman chairperson chair vice board member founder co owner
global regional group international national corporate company general country area division divisional region
of the and for at in to a an
north south east west western eastern northern southern central northeast southeast northwest southwest mid atlantic
asia pacific europe european emea apac americas america latin africa middle us u s usa uk eu non
canada japan korea china india france germany austria netherlands australia singapore hong kong mexico taiwan ireland
luxembourg italy spain brazil switzerland retired former
""".split())


# ---------------------------------------------------------------- helpers
def normalise(title: str) -> str:
    t = str(title).replace("\u2013", "-").replace("\u2014", "-").replace("\u00a0", " ")
    t = re.sub(r"[®™©]", "", t)
    t = re.sub(r"\bresou?r?c?es\b", "Resources", t, flags=re.I)
    t = re.sub(r"\bportolio\b", "Portfolio", t, flags=re.I)
    t = re.sub(r"\bmgmt\b\.?", "Management", t, flags=re.I)
    t = re.sub(r"\bmgr\b\.?", "Manager", t, flags=re.I)
    t = re.sub(r"\bops\b", "Operations", t, flags=re.I)
    t = re.sub(r"\btech\b", "Technology", t, flags=re.I)
    t = re.sub(r"\bdev\b\.?", "Development", t, flags=re.I)
    return re.sub(r"\s+", " ", t).strip()


def _segments(title: str) -> list[str]:
    parts = re.split(r"\s*(?:,|\||/|;|:|\(|\)|\s-|-\s|\bat\b)\s*", title, flags=re.I)
    return [p.strip() for p in parts if p and p.strip()]


_LEAD = re.compile(
    r"^(?:(?:global|group|regional|senior|sr\.?|executive|managing|deputy|interim|acting|associate|assistant|co[\s-]?|"
    r"vice[\s-]president|president|vp|svp|evp|avp|director|head|manager|lead|principal|partner|officer|chief|"
    r"u\.?s\.?|emea|apac|european)(?=[\s,]|-|$)[\s-]*(?:and |& )?(?:of |for )?(?:the )?)+", re.I)


def _core(segment: str) -> str:
    """Segment with leading rank words removed: 'Head of Product' -> 'Product'."""
    return _LEAD.sub("", segment).strip()


def _find(text: str, rules) -> list[tuple[int, int, str, str]]:
    hits = []
    for dept, pattern in rules:
        for m in re.finditer(pattern, text, flags=re.I):
            hits.append((m.start(), m.end(), dept, m.group(0)))
    # drop hits that overlap an earlier-listed or longer one
    hits.sort(key=lambda h: (h[0], -(h[1] - h[0])))
    kept = []
    for h in hits:
        if kept and h[0] < kept[-1][1]:
            continue
        kept.append(h)
    return kept


def _pick(text: str, hits) -> tuple[int, int, str, str]:
    """Choose the main function when a phrase contains several.

    'Technology and Operations'  -> the first one listed
    'Marketing Technology'       -> the last word is what the person runs
    'Marketing Operations'       -> operations of the marketing team -> Marketing
    """
    chosen = hits[0]
    for nxt in hits[1:]:
        gap = text[chosen[1]:nxt[0]]
        if re.search(r"\band\b|&|\+", gap):
            # 'Product and Marketing Technology' is still a technology role
            if re.search(r"(?:marketing|research|client) technology$", text, re.I):
                return hits[-1]
            return chosen
        if not gap.strip(" -") and re.fullmatch(SUFFIX_WORDS, nxt[3], re.I):
            continue
        chosen = nxt
    return chosen


def _evaluate(segment: str, rules):
    core = _core(segment)
    if not core:
        return None
    # "Technology for Real Estate": what comes before "for" is the function
    before_for = re.split(r"\s+for\s+", core, flags=re.I)[0]
    for text in (before_for, core):
        hits = _find(text, rules)
        if hits:
            return _pick(text, hits), hits
    return None


def _chief_officer(title: str):
    """Handle 'Chief <something> Officer'. Returns (department, phrase) or None."""
    m = re.search(r"\bchief\s+((?:[\w&.'-]+\s+){0,5}?)officer\b", title, re.I)
    if not m:
        return None
    inner = re.sub(r"\s+", " ", m.group(1)).strip()
    phrase = m.group(0)
    if not inner:
        return None
    for text in (phrase, inner):
        hits = _find(text, STRONG_RULES)
        # "operating" etc. inside a chief title are handled below
        if hits:
            dept = _pick(text, hits)[2]
            first = re.split(r"\s+(?:and|&)\s+", inner)[0].lower()
            if first in CHIEF_WORDS and re.search(r"\band\b|&", inner):
                dept = CHIEF_WORDS[first]
            return dept, phrase
    words = inner.lower()
    first = re.split(r"\s+(?:and|&)\s+", words)[0]
    for key in (first, first.split()[-1], first.split()[0]):
        if key in CHIEF_WORDS:
            return CHIEF_WORDS[key], phrase
    return None


def _is_generic(title: str, company: str = "") -> bool:
    words = re.findall(r"[a-z]+", title.lower())
    ignore = FILLER | set(re.findall(r"[a-z]+", company.lower()))
    return all(w in ignore for w in words)


def approved(value: str) -> str | None:
    """The approved spelling of a department name, or None if it is not one of the seven."""
    wanted = " ".join(str(value or "").split()).lower()
    return next((d for d in DEPARTMENTS if d.lower() == wanted), None)


def load_custom_rules(path: str | Path = "custom_rules.csv") -> list[tuple[str, str]]:
    path = Path(path)
    if not path.exists():
        return []
    rules = []
    with path.open(encoding="utf-8-sig", newline="") as fh:
        for row in csv.DictReader(fh):
            phrase = (row.get("Title contains") or "").strip()
            dept = (row.get("Department") or "").strip()
            if phrase and dept:
                # a rule naming any other department is kept here so the app can report it
                rules.append((phrase, approved(dept) or dept))
    return sorted(rules, key=lambda r: -len(r[0]))


# ---------------------------------------------------------------- main entry
def classify(title: str, custom_rules: list[tuple[str, str]] | None = None, company: str = "") -> Result:
    if title is None or not str(title).strip():
        return Result("", "", "No designation")
    t = normalise(title)
    retired = bool(re.search(r"\bretired\b|\bformer(?:ly)?\b|^ex-", t, re.I))

    def done(function, status, reason):
        dept = APPROVED_FOR[function]
        if function == ENG and not re.search(r"software|platform|cloud|data|application|systems|devops", t, re.I):
            status, reason = CHECK, reason + "; change to Operations if this is not software engineering"
        if function == RES and not re.search(r"invest|equit|credit|bond|econom|portfolio|securit|macro|quant", t, re.I):
            status, reason = CHECK, reason + "; research with no investment context"
        if function in (INV, RES, CREDIT, VAL):
            reason += " (investment-type role, counted as Finance)"
        if retired:
            return Result(dept, CHECK, reason + "; title says retired/former")
        return Result(dept, status, reason)

    # 1. user's own rules
    for phrase, dept in custom_rules or []:
        if approved(dept) and re.search(r"(?<!\w)" + re.escape(normalise(phrase)) + r"(?!\w)", t, re.I):
            return done(approved(dept), MATCHED, f"Your rule: '{phrase}'")

    # 2. supporting roles
    if re.search(r"\b(?:executive|personal|administrative) assistant\b|(?-i:\bEA\b) to\b|\bsecretary to\b", t, re.I):
        return done(ADMIN, CHECK, "Assistant role (supports a leader, does not head that function)")
    if re.search(r"\bchief of staff\b", t, re.I):
        return done(OPS, CHECK, "Chief of Staff")

    # 3. Chief ... Officer written in full
    chief = _chief_officer(t)
    if chief:
        return done(chief[0], MATCHED, f"'{chief[1]}'")

    # 4. abbreviations
    found = []
    for acr, info in ACRONYMS.items():
        m = re.search(rf"\b{acr}\b", t)
        if not m:
            continue
        # "Head of CLO Trading" is a loan product, not a Chief Legal Officer
        if acr in ("CLO", "CDO") and (re.search(r"\bof $", t[:m.start()]) or
                                      re.match(r"\s+(?:trading|portfolio|manage\w+|invest\w+)", t[m.end():], re.I)):
            continue
        found.append((m.start(), acr, info))
    if found:
        _, acr, (dept, needs_check, note) = min(found)
        return done(dept, CHECK if needs_check else MATCHED, f"'{acr}'" + (f" - {note}" if note else ""))

    segments = _segments(t)
    # the part saying "Head of / VP of / Director of ..." is the clearest statement of the job
    ordered = sorted(segments, key=lambda s: 0 if re.search(r"\bhead\b|\b(?:director|vp|president) of\b", s, re.I) else 1)

    # 5. functional words, then 6. investment words
    for rules, kind in ((STRONG_RULES, "function"), (WEAK_RULES, "investment area")):
        for seg in ordered:
            res = _evaluate(seg, rules)
            if not res:
                continue
            (_, _, dept, word), _hits = res
            others = []
            for s in segments:
                for h in _find(s, STRONG_RULES):
                    other = APPROVED_FOR[h[2]]
                    if other not in (APPROVED_FOR[dept], OPS) and other not in others:
                        others.append(other)
            reason = f"{kind.capitalize()}: '{word}'"
            if others:
                return done(dept, CHECK, reason + f"; title also mentions {', '.join(others)}")
            return done(dept, MATCHED, reason)

    # 7. no function stated. Nothing here is ever labelled "Generic": a title with no function goes to Operations.
    if re.search(TOP_LEVEL, t, re.I):
        if re.search(EXEC_ONLY, t, re.I):
            # CEO / President / Chairman / Founder are clearly the top of the organisation.
            if _is_generic(t, company):
                return done(EXEC, MATCHED, "Enterprise leadership title with no function stated")
            return done(EXEC, CHECK, "Enterprise leadership title; the other words are not a recognised function")
        # "Managing Director / Partner" does not clearly name a department, so it defaults to Operations.
        return done(OPS, MATCHED, EXEC_DEFAULT_REASON)
    if _is_generic(t, company):
        return done(OPS, CHECK, "Rank only, no function stated, so Operations was used")
    return done(OPS, CHECK, "No recognised function, so Operations was used")
