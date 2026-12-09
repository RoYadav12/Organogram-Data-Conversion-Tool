"""
User-configurable seniority hierarchy.

Nothing about the order of titles is hard-coded in the engine: the engine only
reads a ``HierarchyConfig`` (a list of "title -> level number" rows that the user
edits in the app, saves, and reuses). ``HierarchyConfig.default()`` is merely the
starting point shown the first time.

How a Designation is matched (see ``HierarchyMatcher.match``):

  1. The title is normalised: lower-cased, punctuation removed, abbreviations
     expanded (EVP -> executive vice president, Sr -> senior, CFO -> chief ... officer)
     and pure "scope" words ignored (Global, Regional, Group ...).
  2. Every configured title / alias is searched for as a whole-word phrase.
  3. The most specific phrase wins: "Senior Vice President" beats "Vice President",
     which beats "President", so a longer title is never read as a shorter one.
  4. If a title holds several distinct roles ("President & CEO") the most senior
     level (lowest number) is used.
  5. A rank word in front of the match that the configuration does not know
     ("Senior Director" when only "Director" is configured, "Assistant Manager",
     "Executive Director") is NOT silently ignored: the row gets no level and is
     flagged for review.
  6. No match at all -> no level, flagged for review. A level is never guessed.
"""
from __future__ import annotations

import json
import re
from dataclasses import dataclass, field
from pathlib import Path

import pandas as pd

CONFIG_VERSION = 1

# Status of one title against the configuration
MATCHED = "Matched"
PARTIAL = "Partial match"
UNMATCHED = "Not in hierarchy"
BLANK = "No title"

FRAME_COLUMNS = ["Level", "Title", "Also matches"]

# Words that say *where* someone works, not *how senior* they are. Ignored when matching.
SCOPE_WORDS = frozenset("global regional group worldwide international corporate divisional national area country".split())

# Words that change the rank of the title that follows them. If one stands directly in front of
# a matched title and the configuration does not know the combination, the row is flagged.
RANK_QUALIFIERS = frozenset(
    "senior junior assistant associate deputy executive managing general principal staff vice".split())

# Words that mean "this person supports/advises the title that follows": "Assistant to the CEO"
# is not a CEO. Matching stops before the "to".
SUPPORT_WORDS = frozenset("assistant secretary advisor adviser aide liaison representative staff".split())

# abbreviation -> words
_C_SUITE = {
    "ceo": "executive", "cfo": "financial", "coo": "operating", "cto": "technology", "cio": "information",
    "ciso": "information security", "cmo": "marketing", "chro": "human resources", "cdo": "data",
    "cro": "revenue", "cco": "commercial", "cso": "strategy", "cpo": "product", "clo": "legal",
    "cao": "accounting", "cbo": "business", "cxo": "x", "cdao": "data analytics", "cno": "network",
}
ABBREVIATIONS: dict[str, list[str]] = {
    "evp": ["executive", "vice", "president"], "svp": ["senior", "vice", "president"],
    "avp": ["assistant", "vice", "president"], "vp": ["vice", "president"],
    "pres": ["president"], "sr": ["senior"], "snr": ["senior"], "jr": ["junior"], "exec": ["executive"],
    "asst": ["assistant"], "assoc": ["assistant"], "associate": ["assistant"], "dir": ["director"],
    "mgr": ["manager"], "mngr": ["manager"], "gm": ["general", "manager"], "md": ["managing", "director"],
    "chairperson": ["chairman"], "chairwoman": ["chairman"], "chair": ["chairman"],
}
for _abbr, _mid in _C_SUITE.items():
    ABBREVIATIONS[_abbr] = ["chief", *_mid.split(), "officer"]

_CHIEF_GENERIC = {("chief",), ("c", "suite"), ("c", "level")}


# --------------------------------------------------------------------------
# Text normalisation
# --------------------------------------------------------------------------
def tokens(text: str) -> list[str]:
    """Lower-case words of a title with abbreviations expanded and scope words removed."""
    t = (text or "").lower().replace("&", " and ").replace("’", "'")
    t = re.sub(r"vice\s*-?\s*pres(?:ident)?\b", "vice president", t)        # vice-president, vicepresident
    t = t.replace(".", "")                                                  # V.P., Sr.
    out: list[str] = []
    for word in re.findall(r"[a-z0-9]+", t):
        out.extend(ABBREVIATIONS.get(word, [word]))
    return [w for w in out if w not in SCOPE_WORDS]


def _split(text: str, commas: bool) -> list[str]:
    """'Chief Executive Officer / Chief' -> two phrases; 'Executive Vice President (EVP)' -> two phrases."""
    parts: list[str] = []
    seps = r"[;/|,]" if commas else r"[;/|]"
    for part in re.split(seps, text or ""):
        inner = re.findall(r"\(([^)]*)\)", part)
        main = re.sub(r"\([^)]*\)", " ", part)
        parts.extend([main, *inner])
    return [p.strip() for p in parts if p and p.strip()]


# --------------------------------------------------------------------------
# Configuration
# --------------------------------------------------------------------------
@dataclass
class HierarchyEntry:
    title: str
    level: int
    aliases: str = ""            # comma-separated, exactly as typed by the user

    def phrase_pairs(self) -> list[tuple[str, tuple[str, ...]]]:
        """(text as typed, normalised words) for the title and every alias."""
        raw = _split(self.title, commas=False) + _split(self.aliases, commas=True)
        return [(r, tuple(tokens(r))) for r in raw]


@dataclass
class Match:
    level: int | None
    label: str                   # the configured title that matched ("" when none)
    status: str                  # MATCHED / PARTIAL / UNMATCHED / BLANK
    note: str = ""


@dataclass
class HierarchyConfig:
    entries: list[HierarchyEntry] = field(default_factory=list)
    allow_shared_levels: bool = False       # several titles may use the same level number

    # ---------------------------------------------------------------- defaults
    @classmethod
    def default(cls) -> "HierarchyConfig":
        return cls(entries=[
            HierarchyEntry("Chief", 1, "Chairman, Executive Chairman"),
            HierarchyEntry("President", 2),
            HierarchyEntry("Executive Vice President", 3, "EVP"),
            HierarchyEntry("Senior Vice President", 4, "SVP"),
            HierarchyEntry("Vice President", 5, "VP"),
            HierarchyEntry("Director", 6),
            HierarchyEntry("Senior Manager", 7),
            HierarchyEntry("Manager", 8),
        ])

    # ---------------------------------------------------------------- validation
    def validate(self) -> list[str]:
        """Plain-English problems that must be fixed before the configuration can be used."""
        errors: list[str] = []
        if not self.entries:
            return ["The hierarchy is empty. Add at least one title and level."]
        seen: dict[tuple[str, ...], tuple[str, str]] = {}
        for n, e in enumerate(self.entries, 1):
            name = e.title.strip() or f"row {n}"
            if not e.title.strip():
                errors.append(f"Row {n}: the title is empty.")
            if isinstance(e.level, bool) or not isinstance(e.level, int) or e.level < 1:
                errors.append(f"'{name}': the level must be a whole number, 1 or more.")
            for raw, words in e.phrase_pairs():
                if not words:
                    errors.append(f"'{raw}' ({name}) has no usable words. "
                                  "Words like Global, Regional and Group are ignored when matching.")
                elif words in seen and seen[words][0] != name:
                    errors.append(f"'{raw}' ({name}) reads the same as '{seen[words][1]}' ({seen[words][0]}). "
                                  "Each title can only belong to one level.")
                else:
                    seen.setdefault(words, (name, raw))
        if not self.allow_shared_levels:
            by_level: dict[int, list[str]] = {}
            for e in self.entries:
                if isinstance(e.level, int) and not isinstance(e.level, bool):
                    by_level.setdefault(e.level, []).append(e.title.strip() or "(blank)")
            for level, names in sorted(by_level.items()):
                if len(names) > 1:
                    errors.append(f"Level {level} is used by {', '.join(repr(x) for x in names)}. Give each title its own "
                                  "number, or tick 'Allow several titles to share the same level'.")
        return errors

    def matcher(self) -> "HierarchyMatcher":
        errors = self.validate()
        if errors:
            raise ValueError("The hierarchy configuration is not valid: " + " ".join(errors))
        return HierarchyMatcher(self)

    # ---------------------------------------------------------------- save / load
    def to_dict(self) -> dict:
        return {"version": CONFIG_VERSION, "allow_shared_levels": self.allow_shared_levels,
                "levels": [{"level": e.level, "title": e.title, "aliases": e.aliases}
                           for e in sorted(self.entries, key=lambda x: (x.level if isinstance(x.level, int) else 10**9))]}

    def to_json(self) -> str:
        return json.dumps(self.to_dict(), indent=2, ensure_ascii=False)

    @classmethod
    def from_dict(cls, data: dict) -> "HierarchyConfig":
        try:
            rows = data["levels"]
            entries = []
            for r in rows:
                aliases = r.get("aliases", "")
                if isinstance(aliases, (list, tuple)):
                    aliases = ", ".join(str(a) for a in aliases)
                entries.append(HierarchyEntry(str(r["title"]).strip(), int(r["level"]), str(aliases or "").strip()))
            return cls(entries=entries, allow_shared_levels=bool(data.get("allow_shared_levels", False)))
        except (KeyError, TypeError, ValueError, AttributeError) as exc:
            raise ValueError("This is not a valid hierarchy configuration file "
                             "(expected a list of levels with 'level' and 'title').") from exc

    @classmethod
    def from_json(cls, text: str | bytes) -> "HierarchyConfig":
        try:
            data = json.loads(text)
        except (json.JSONDecodeError, UnicodeDecodeError) as exc:
            raise ValueError("This file is not a readable hierarchy configuration (.json).") from exc
        return cls.from_dict(data)

    def save(self, path: str | Path) -> None:
        Path(path).write_text(self.to_json(), encoding="utf-8")

    @classmethod
    def load(cls, path: str | Path) -> "HierarchyConfig":
        return cls.from_json(Path(path).read_bytes())

    # ---------------------------------------------------------------- table <-> config (for the editor)
    def to_frame(self) -> pd.DataFrame:
        rows = sorted(self.entries, key=lambda e: (e.level if isinstance(e.level, int) else 10**9))
        return pd.DataFrame({"Level": [float(e.level) for e in rows], "Title": [e.title for e in rows],
                             "Also matches": [e.aliases for e in rows]}, columns=FRAME_COLUMNS)

    @classmethod
    def from_frame(cls, frame: pd.DataFrame, allow_shared_levels: bool = False) -> tuple["HierarchyConfig", list[str]]:
        """Build a configuration from the editor table. Returns (config, problems); problems == [] means usable."""
        problems: list[str] = []
        entries: list[HierarchyEntry] = []

        def text(v) -> str:
            return "" if v is None or (isinstance(v, float) and pd.isna(v)) or v is pd.NA else str(v).strip()

        for n, rec in enumerate(frame.to_dict("records"), 1):
            title, aliases, level = text(rec.get("Title")), text(rec.get("Also matches")), rec.get("Level")
            blank_level = level is None or level is pd.NA or (isinstance(level, float) and pd.isna(level)) or text(level) == ""
            if not title and not aliases and blank_level:
                continue                                           # an empty row is simply ignored
            if not title:
                problems.append(f"Row {n}: the title is empty.")
                continue
            if blank_level:
                problems.append(f"'{title}': enter a level number.")
                continue
            try:
                number = float(level)
            except (TypeError, ValueError):
                problems.append(f"'{title}': '{level}' is not a number.")
                continue
            if number != int(number) or number < 1:
                problems.append(f"'{title}': the level must be a whole number, 1 or more (got {level}).")
                continue
            entries.append(HierarchyEntry(title, int(number), aliases))
        cfg = cls(entries=entries, allow_shared_levels=allow_shared_levels)
        problems.extend(cfg.validate())
        return cfg, problems


# --------------------------------------------------------------------------
# Matching
# --------------------------------------------------------------------------
@dataclass
class _Cand:
    start: int
    end: int
    entry: int
    spec: int          # how specific the configured phrase is (number of words)


class HierarchyMatcher:
    def __init__(self, config: HierarchyConfig):
        self.config = config
        self._phrases: list[tuple[tuple[str, ...], int, bool]] = []     # (words, entry index, is generic 'chief')
        for i, e in enumerate(config.entries):
            for _raw, words in e.phrase_pairs():
                if words:
                    self._phrases.append((words, i, words in _CHIEF_GENERIC))

    # ------------------------------------------------------------------
    def _candidates(self, toks: list[str]) -> list[_Cand]:
        found: dict[tuple[int, int, int], _Cand] = {}
        for words, idx, generic in self._phrases:
            if generic:
                for i, w in enumerate(toks):
                    if w != "chief":
                        continue
                    end = None
                    for j in range(i + 1, min(len(toks), i + 9)):
                        if toks[j] == "chief":
                            break
                        if toks[j] == "officer":
                            end = j
                            break
                    if end is None and i + 1 < len(toks) and toks[i + 1] == "executive":
                        end = i + 1                                   # "Chief Executive"
                    if end is not None:
                        found[(i, end, idx)] = _Cand(i, end, idx, 2)
            else:
                n = len(words)
                for i in range(len(toks) - n + 1):
                    if tuple(toks[i:i + n]) == words:
                        found[(i, i + n - 1, idx)] = _Cand(i, i + n - 1, idx, n)
        return list(found.values())

    @staticmethod
    def _most_specific(cands: list[_Cand]) -> list[_Cand]:
        """Drop a match that sits inside a longer one ('president' inside 'vice president')."""
        def length(c): return c.end - c.start

        keep = []
        for a in cands:
            dominated = any(
                b is not a and b.start <= a.start and a.end <= b.end
                and (length(b) > length(a) or (length(b) == length(a) and (b.spec, -b.entry) > (a.spec, -a.entry)))
                for b in cands)
            if not dominated:
                keep.append(a)
        return keep

    def match(self, designation: str) -> Match:
        toks = tokens(designation)
        if not toks:
            return Match(None, "", BLANK, "No designation")
        # "Executive Assistant to the CEO" / "Chief of Staff to the President": only the part before "to" describes the person
        for i, w in enumerate(toks):
            if w == "to" and any(p in SUPPORT_WORDS for p in toks[max(0, i - 3):i]):
                toks = toks[:i]
                break
        cands = self._most_specific(self._candidates(toks))
        if not cands:
            return Match(None, "", UNMATCHED, "No configured title found in this designation")

        entries = self.config.entries
        valid, tainted = [], []
        for c in cands:
            q = toks[c.start - 1] if c.start > 0 and toks[c.start - 1] in RANK_QUALIFIERS else None
            (tainted if q else valid).append((c, q))
        if valid:
            c, _ = min(valid, key=lambda cq: (entries[cq[0].entry].level, cq[0].start))
            e = entries[c.entry]
            return Match(e.level, e.title, MATCHED, "")
        c, q = min(tainted, key=lambda cq: (entries[cq[0].entry].level, cq[0].start))
        e = entries[c.entry]
        q = "assistant/associate" if q == "assistant" else q          # the two are treated as one word
        return Match(None, "", PARTIAL,
                     f"Looks like '{e.title}' but with the rank word '{q}', which is not defined in the hierarchy")


_DEFAULT_MATCHER: HierarchyMatcher | None = None


def default_matcher() -> HierarchyMatcher:
    global _DEFAULT_MATCHER
    if _DEFAULT_MATCHER is None:
        _DEFAULT_MATCHER = HierarchyConfig.default().matcher()
    return _DEFAULT_MATCHER


def title_key(designation: str) -> tuple[str, ...]:
    """Spelling-independent key used to group the same title written in different ways."""
    return tuple(tokens(designation))


def most_common_spelling(writings: list[str]) -> str:
    """The spelling used most often (shortest wins a tie)."""
    clean = [w.strip() for w in writings]
    return sorted(set(clean), key=lambda w: (-clean.count(w), len(w), w))[0]


# --------------------------------------------------------------------------
# Helpers for the "Titles without a hierarchy level" screen
# --------------------------------------------------------------------------
def unlevelled_table(people: pd.DataFrame) -> pd.DataFrame:
    """One row per distinct title (spelling variants and 'Global/Regional' prefixes count as one) that has no level.
    Columns: Title (as written), People, Why, Level (empty - the user fills it in)."""
    bad = people[people["LevelStatus"].isin([PARTIAL, UNMATCHED])]
    # the level is read from the title as written (before combined titles were separated), so list that one
    col = "TitleBeforeSplit" if "TitleBeforeSplit" in people.columns else "Designation"
    groups: dict[tuple, list[int]] = {}
    for idx, designation in zip(bad.index, bad[col]):
        groups.setdefault(title_key(designation), []).append(idx)
    rows = []
    for idxs in groups.values():
        best = most_common_spelling([str(people.at[i, col]) for i in idxs])
        rows.append({"Title (as written)": best, "People": len(idxs), "Why": people.at[idxs[0], "LevelNote"], "Level": float("nan")})
    out = pd.DataFrame(rows, columns=["Title (as written)", "People", "Why", "Level"])
    return out.sort_values("People", ascending=False, ignore_index=True, kind="stable")


def append_titles(current: pd.DataFrame, additions: pd.DataFrame) -> tuple[pd.DataFrame, int]:
    """Add the rows of `additions` that have a Level to the hierarchy table. Returns (new table, rows added)."""
    chosen = additions[additions["Level"].notna()]
    new = pd.DataFrame({"Level": chosen["Level"].astype(float).values,
                        "Title": chosen["Title (as written)"].astype(str).values, "Also matches": ""})
    return pd.concat([current, new], ignore_index=True)[FRAME_COLUMNS], len(new)
