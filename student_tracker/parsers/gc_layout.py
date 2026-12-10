"""Which Grade Centre columns hold each assessment's submission.

Shared by the Engagement Report and the Student Tracker so they read a
gradebook the same way.

Gradebooks come in two layouts:

* Older: one "Assessment N ..." column per assessment (or an "Assessment N
  collated total" next to its parts), plus "Assessment N Resubmission".
* Summer 2026 on: each assessment has "Submission link for Assessment N: ..."
  and "Resubmission link for Assessment N: ..." columns (a Score one and a
  Satisfactory/Unsatisfactory one), and "Assessment N Max of all
  submissions/RePS" columns calculated from them.

A calculated column ("[Total Pts: up to X ...]") holds a value for every
student whether or not they did anything - 0.00 or Unsatisfactory before they
start - so a value there is not a submission. Only a positive score or
Satisfactory/Complete counts. The "Max of all submissions/RePS" columns just
echo the submission links, so they are never read when anything else is there.
"""

from __future__ import annotations

import re
from dataclasses import dataclass, field

NUM_RE = re.compile(r"\bassessment\s*(\d+)", re.IGNORECASE)
TOTAL_PTS_RE = re.compile(r"\[Total Pts:\s*([^\]]*)\]", re.IGNORECASE)
ECHO_RE = re.compile(r"\breps\b|max of all submissions", re.IGNORECASE)
DONE_TEXT = {"satisfactory", "complete"}


@dataclass
class Column:
    index: int
    name: str          # header text before "[Total Pts ...]"
    type_str: str      # text inside "[Total Pts: ...]", e.g. "up to 1 Score"

    @property
    def calculated(self) -> bool:
        return self.type_str.lower().startswith("up to")

    @property
    def max_points(self) -> float | None:
        m = re.search(r"(\d+(?:\.\d+)?)", self.type_str)
        return float(m.group(1)) if m else None


@dataclass
class Assessment:
    num: str
    name: str                                            # e.g. "Assessment 2: Learning Contract"
    original: list[Column] = field(default_factory=list)
    resubmit: list[Column] = field(default_factory=list)
    links: bool = False                                  # read from submission-link columns


def split_header(header: str) -> tuple[str, str]:
    """("Assessment 2: Learning Contract", "1 Score") from a raw header."""
    h = header.strip().strip('"')
    m = TOTAL_PTS_RE.search(h)
    type_str = m.group(1).strip() if m else ""
    name = h.split("[")[0].strip() if "[" in h else h.split("|")[0].strip()
    return name, type_str


def plan(headers: list[str]) -> list[Assessment]:
    """One entry per assessment number, in number order."""
    links: dict[str, list[Column]] = {}
    resubs: dict[str, list[Column]] = {}
    primary: dict[str, list[Column]] = {}
    link_names: dict[str, str] = {}
    for i, h in enumerate(headers):
        name, type_str = split_header(h)
        low = name.lower()
        m = NUM_RE.search(name)
        if not m:
            continue
        num = m.group(1)
        col = Column(i, name, type_str)
        if "resubmi" in low:
            if low.startswith(("assessment", "resubmission")):
                resubs.setdefault(num, []).append(col)
        elif low.startswith("submission"):
            links.setdefault(num, []).append(col)
            link_names.setdefault(num, name[low.index("assessment"):])
        elif low.startswith("assessment"):
            primary.setdefault(num, []).append(col)

    out = []
    for num in sorted(set(links) | set(primary), key=int):
        cands = primary.get(num, [])
        own = [c for c in cands if not ECHO_RE.search(c.name)]
        # Submission links are read when the only "Assessment N" columns are
        # echoes of them; a gradebook with its own assessment column keeps it.
        if num in links and not own:
            out.append(Assessment(num, link_names[num], links[num], resubs.get(num, []), links=True))
            continue
        own = own or cands
        collated = [c for c in own if _is_collated(c.name)]
        pick = (collated or own)[0]
        out.append(Assessment(num, pick.name, [pick], resubs.get(num, [])))
    return out


def _is_collated(name: str) -> bool:
    low = name.lower()
    return "collated" in low or "total" in low.split("assessment")[-1].split(":")[0]


def cell_value(col: Column, raw: str) -> str:
    """The value as a submission: '' when the cell says nothing was done."""
    v = (raw or "").strip().strip('"')
    if not v or not col.calculated:
        return v
    low = v.lower()
    if low in DONE_TEXT:
        return v
    try:
        return v if float(v) > 0 else ""
    except ValueError:
        return ""


def _rank(v: str) -> int:
    low = v.lower()
    if low == "satisfactory":
        return 5
    if low == "unsatisfactory":
        return 4
    if low.startswith("needs"):
        return 2
    return 3 if _num(v) is not None else 1


def _num(v: str) -> float | None:
    try:
        return float(v)
    except ValueError:
        return None


def _link_value(col: Column, v: str) -> str:
    """A score in a submission link reads as Satisfactory at 50% of its points."""
    n, mx = _num(v), col.max_points
    if n is None or not mx:
        return v
    return "Satisfactory" if n / mx >= 0.5 else "Unsatisfactory"


def combine(cols: list[Column], row: list[str], links: bool) -> str:
    """One value for a set of columns: the most decided one wins
    (Satisfactory > Unsatisfactory > a score > Needs Grading)."""
    best = ""
    for c in cols:
        v = cell_value(c, row[c.index] if c.index < len(row) else "")
        if not v:
            continue
        if links:
            v = _link_value(c, v)
        if not best or _rank(v) > _rank(best):
            best = v
    return best


def row_values(a: Assessment, row: list[str]) -> tuple[str, str]:
    """(original, resubmit) for one student's row."""
    return combine(a.original, row, a.links), combine(a.resubmit, row, a.links)
