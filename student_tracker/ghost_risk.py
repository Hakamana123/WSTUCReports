"""
Ghost Risk Checkpoints
======================

At each checkpoint in a semester, list the students at risk of *ghosting* a
block (a block result of F with a zero mark: enrolled, no participation, no
submissions), each with a risk tier, the reasons they were flagged and a
suggested action.

The rules are the simple, transparent indicators from the APPLT paper *Ghost
Students: Early Warning Indicators, Spring 2026* - no model, no scoring:

  Before Week 1      ghosted any block last semester            High
                     failed (U) last semester's prep subject    High
  Week 2 of Block k  failed Block k-1 + zero prep hits W1-2     High
                     failed Block k-1 only                      Medium
                     zero prep hits in weeks 1-2 only           Low
  End of W4          AS1 Unsatisfactory or no submission        High
  End of W8          AS2 no submission                          High
  After any ghost    ghosted the block just finished            High

Block k runs teaching weeks 4k-3 .. 4k (Block 1 = W1-W4 ... Block 4 =
W13-W16), the same in Autumn and Spring.

Inputs (all uploads; nothing is stored):

  * the re-reg / progression workbook (``Query1``), mid-semester or
    end-of-semester layout - loaded with ``rereg_merged.load_progression_file``;
  * optionally the prep Class Reports written by the Engagement Report page;
  * optionally the previous semester's end-of-semester re-reg workbook;
  * optionally a results extract with marks - the only way to tell a ghost
    (F / FNS with mark 0) from an ordinary fail, since the re-reg file carries
    the letter grade only.

Grade handling reuses ``rereg_merged._block_passed``. Agreed with Josiah
(2026-12-01):

  * a block cell holding several results (``"F, C"``) counts as its *worst*
    result, so one fail flags the block;
  * W counts as a fail (not a ghost);
  * E is a fail with a mark (D is a pass);
  * on the Class Reports, ``Resub Fail`` reads as Unsatisfactory, ``Needs
    Grading`` as submitted and ``Satisfactory (via Resubmit)`` as Satisfactory;
  * in the results extract, the later grade/mark pair is used, falling back
    to the original pair where the later one is blank (prep S/U sits there).

Pure functions only - no Streamlit calls. The page is
pages/11_Ghost_Risk_Checkpoints.py.
"""

from __future__ import annotations

import io
import re
from dataclasses import dataclass, field
from datetime import date

import pandas as pd

from student_tracker import rereg_merged as rm

# --------------------------------------------------------------------------- #
# Tiers, checkpoints and the rules table                                      #
# --------------------------------------------------------------------------- #
HIGH = "High"
MEDIUM = "Medium"
LOW = "Low"
NOT_VISIBLE = "Not visible in prep data"
NO_FLAG = "No flag"
TIER_ORDER = (HIGH, MEDIUM, LOW, NOT_VISIBLE, NO_FLAG)
FLAG_TIERS = (HIGH, MEDIUM, LOW)
_TIER_RANK = {t: i for i, t in enumerate(TIER_ORDER)}

BEFORE_W1 = "Before Week 1"
AS1_CP = "End of W4 (AS1)"
AS2_CP = "End of W8 (AS2)"


def week2(k: int) -> str:
    """The Week 2 checkpoint name for Block ``k``."""
    return f"Week 2 of Block {k}"


CHECKPOINTS = (BEFORE_W1, week2(1), week2(2), week2(3), week2(4), AS1_CP, AS2_CP)
_WEEK2_RE = re.compile(r"^Week 2 of Block ([1-4])$")


def week2_block(checkpoint: str) -> int | None:
    """``3`` for ``"Week 2 of Block 3"``; ``None`` for any other checkpoint."""
    m = _WEEK2_RE.match(checkpoint)
    return int(m.group(1)) if m else None


def block_weeks(k: int) -> tuple[int, int]:
    """First and last teaching week of Block ``k`` (Block 2 -> (5, 8))."""
    return 4 * k - 3, 4 * k


@dataclass(frozen=True)
class Indicator:
    checkpoint: str
    rule: str
    tier: str
    action: str
    reference: str


GHOSTED_LAST_SEM = "ghosted_last_sem"
PREP_U_LAST_SEM = "prep_u_last_sem"
FAIL_AND_ZERO = "fail_and_zero"
FAIL_ONLY = "fail_only"
ZERO_ONLY = "zero_only"
AS1_FLAG = "as1"
AS2_FLAG = "as2"
AFTER_GHOST = "after_ghost"

INDICATORS: dict[str, Indicator] = {
    GHOSTED_LAST_SEM: Indicator(
        BEFORE_W1, "Ghosted any block last semester", HIGH,
        "Personal contact before enrolment is confirmed (load, pause, alternatives)",
        "80.8% ghosted again"),
    PREP_U_LAST_SEM: Indicator(
        BEFORE_W1, "Failed (U) last semester's prep subject", HIGH,
        "Contact in Week 1", "48.5% ghosted"),
    FAIL_AND_ZERO: Indicator(
        "Week 2 of Block k", "Failed Block k-1 and zero prep hits in weeks 1-2 of Block k", HIGH,
        "Personal outreach by Student Success Coach", "40.5% ghosted Block k"),
    FAIL_ONLY: Indicator(
        "Week 2 of Block k", "Failed Block k-1 only", MEDIUM,
        "Personal contact", "13.3% ghosted Block k"),
    ZERO_ONLY: Indicator(
        "Week 2 of Block k", "Zero prep hits in weeks 1-2 of Block k only", LOW,
        "Automated message or tutor check-in", "5.6% ghosted Block k"),
    AS1_FLAG: Indicator(
        "End of W4", "AS1 Unsatisfactory or no submission", HIGH,
        "Contact before Block 2 starts", "44.3% ghosted a later block"),
    AS2_FLAG: Indicator(
        "End of W8", "AS2 no submission", HIGH,
        "Contact before Block 3 starts", "42.0% ghosted Block 3 or 4"),
    AFTER_GHOST: Indicator(
        "After any ghost", "Student ghosted the block just finished", HIGH,
        "Contact before the next block; review the enrolment rather than continue it automatically",
        "86% ghost the next block"),
}
# Students not in the prep Class Report get this action when nothing else flags them.
NOT_VISIBLE_ACTION = "Check the prep enrolment and Class Report - engagement can't be seen"


def rules_table() -> pd.DataFrame:
    """The rules as a table, for the page's explainer and the Summary sheet."""
    return pd.DataFrame(
        [(i.checkpoint, i.rule, i.tier, i.action, i.reference) for i in INDICATORS.values()],
        columns=["Checkpoint", "Indicator", "Tier", "Suggested action", "Spring 2026 rate (reference)"],
    )


# --------------------------------------------------------------------------- #
# Semesters and result terms                                                  #
# --------------------------------------------------------------------------- #
AUT, SPR, SUM = "AUT", "SPR", "SUM"
_SEASON_NAMES = {AUT: "Autumn", SPR: "Spring"}


@dataclass(frozen=True)
class Semester:
    year: int
    season: str  # AUT or SPR

    @property
    def label(self) -> str:
        return f"{_SEASON_NAMES[self.season]} {self.year}"

    def previous(self) -> "Semester":
        return Semester(self.year, AUT) if self.season == SPR else Semester(self.year - 1, SPR)

    def next(self) -> "Semester":
        return Semester(self.year, SPR) if self.season == AUT else Semester(self.year + 1, AUT)


_TERM_RE = re.compile(r"^\s*(\d{4})\s+([A-Z]{2,3})(\d?)\s*$")
_TERM_SEASON = {"AB": AUT, "SB": SPR, "SU": SUM, "AUT": AUT, "SPR": SPR, "SUM": SUM}


def parse_term(term) -> tuple[int, str, int] | None:
    """``"2026 SB3"`` -> ``(2026, "SPR", 3)``; ``"2026 AUT"`` (the semester-long
    prep term) -> ``(2026, "AUT", 0)``; Summer terms come back as ``"SUM"``.
    ``None`` when the text isn't a term label."""
    m = _TERM_RE.match(_clean(term).upper())
    if not m:
        return None
    year, code, digit = m.groups()
    season = _TERM_SEASON.get(code)
    if season is None:
        return None
    if digit and code not in ("AB", "SB", "SU"):
        return None
    return int(year), season, int(digit) if digit else 0


def guess_semester(filename: str = "", today: date | None = None) -> Semester:
    """The semester a re-reg file most likely belongs to, from the
    ``YYYYMMDD`` date in its name (Jan-Jul -> Autumn, Aug-Dec -> Spring), or
    from ``today`` when the name has no date."""
    m = re.search(r"(20\d{2})(\d{2})\d{2}", filename or "")
    if m:
        year, month = int(m.group(1)), int(m.group(2))
    else:
        today = today or date.today()
        year, month = today.year, today.month
    return Semester(year, AUT if month <= 7 else SPR)


# --------------------------------------------------------------------------- #
# Small helpers                                                               #
# --------------------------------------------------------------------------- #
def _clean(value) -> str:
    """``value`` as stripped text; ``""`` for None / NaN."""
    if value is None:
        return ""
    try:
        if pd.isna(value):
            return ""
    except (TypeError, ValueError):
        pass
    return str(value).strip()


def norm_sid(value) -> str:
    """A student ID as plain text: ``12345678.0`` and ``" 12345678"`` both
    become ``"12345678"``."""
    if isinstance(value, float) and not pd.isna(value) and value.is_integer():
        value = int(value)
    text = _clean(value)
    return re.sub(r"^(\d+)\.0+$", r"\1", text)


def _first_text(values) -> str:
    return next((t for t in map(_clean, values) if t), "")


def _join_unique(values) -> str:
    seen = []
    for t in map(_clean, values):
        if t and t not in seen:
            seen.append(t)
    return ", ".join(seen)


# --------------------------------------------------------------------------- #
# Block outcomes                                                              #
# --------------------------------------------------------------------------- #
GHOST = "ghost"
FAIL_OR_GHOST = "fail or ghost"  # F / FNS with no mark to tell them apart
FAIL = "fail"
PENDING = "pending"
PASS = "pass"
NONE = "none"
_STATUS_RANK = {GHOST: 0, FAIL_OR_GHOST: 1, FAIL: 2, PENDING: 3, PASS: 4, NONE: 5}
FAILED = (FAIL, FAIL_OR_GHOST)
_GHOSTABLE = {"F", "FNS"}


def worst_status(statuses) -> str:
    """The most serious of ``statuses`` (ghost > fail > pending > pass > none)."""
    statuses = list(statuses)
    return min(statuses, key=_STATUS_RANK.__getitem__) if statuses else NONE


def split_results(cell) -> list[str]:
    """``", F"`` -> ``["F"]``; ``"F, C"`` -> ``["F", "C"]``; ``", "`` -> ``[]``."""
    return [p.strip().upper() for p in _clean(cell).split(",") if p.strip()]


def grade_status(grades: list[str]) -> str:
    """How a re-reg result cell went, taking its *worst* grade: ``pass`` when
    every grade is a pass (``rereg_merged._block_passed``), ``fail or ghost``
    when an F / FNS is among the fails (the letter can't separate the two),
    ``fail`` for any other non-pass (E, W), ``pending`` with no grade yet."""
    if not grades:
        return PENDING
    fails = [g for g in grades if not rm._block_passed(g)]
    if not fails:
        return PASS
    return FAIL_OR_GHOST if any(g in _GHOSTABLE for g in fails) else FAIL


# --------------------------------------------------------------------------- #
# Re-reg workbook                                                             #
# --------------------------------------------------------------------------- #
MID, END = "mid-semester", "end of semester"


def rereg_layout(df: pd.DataFrame) -> str:
    """Mid-semester (Blocks 1-2 results, Blocks 3-4 registrations) or end of
    semester (Block 1-4 results, ``PROGRESSION_STATUS``), from the headers."""
    if "PROGRESSION_STATUS" in df.columns or {"Block 3 Result", "Block 4 Result"} <= set(df.columns):
        return END
    return MID


def load_rereg(source) -> pd.DataFrame:
    """Read a re-reg workbook (sheet ``Query1``; extra sheets are ignored) and
    return one row per student (:func:`prepare_rereg`)."""
    return prepare_rereg(rm.load_progression_file(source))


def _block_registered(row: dict, k: int) -> bool:
    if not rm._SUBJECT_CODE_RE.search(_clean(row.get(f"Block {k} code"))):
        return False
    reg = _clean(row.get(f"Block {k} Registration"))
    # No registration column (or cell) -> the code is the enrolment. A cell of
    # just "Drop - Medical Reasons" means the subject was dropped.
    return not reg or "REGISTERED" in reg.upper()


def _block_status(row: dict, k: int) -> str:
    if not rm._SUBJECT_CODE_RE.search(_clean(row.get(f"Block {k} code"))):
        return NONE
    return grade_status(split_results(row.get(f"Block {k} Result")))


def _prep_enrolled(row: dict) -> bool:
    if rm._SUBJECT_CODE_RE.search(_clean(row.get("Prep Subject code"))):
        return True
    if "REGISTERED" in _clean(row.get("Prep Registration")).upper():
        return True
    return any("CURRENTLY REGISTERED" in _clean(row.get(c)).upper() for c in rm.v2.PREP_SLOTS)


def prepare_rereg(df: pd.DataFrame) -> pd.DataFrame:
    """One row per student from a re-reg frame. A student listed under two
    programs is merged: programs joined, each block taking its worst result.

    Columns: ``sid``, the contact fields, ``b{k}_status`` / ``b{k}_text`` /
    ``b{k}_registered`` for k = 1..4, ``prep_enrolled`` and ``prep_u``. The
    layout is in ``.attrs["layout"]``, and ``.attrs["result_blocks"]`` lists
    the blocks the file carries a Result column for."""
    df = rm.v2.normalise_columns(df)
    layout = rereg_layout(df)
    result_blocks = [k for k in range(1, 5) if f"Block {k} Result" in df.columns]
    prep_result_col = "Prep Subject result"
    # Only the columns used here - the end-of-semester file has ~175.
    keep = ["STUDENT_ID", "FIRST_NAME", "LAST_NAME", "PREFERRED_NAME", "INSTITUTION_EMAIL_ADDRESS",
            "Coach", "PROGRAM_CD", "CAMP_CODE", "Prep Subject code", "Prep Registration",
            prep_result_col, *rm.v2.PREP_SLOTS]
    for k in range(1, 5):
        keep += [f"Block {k} code", f"Block {k} Result", f"Block {k} Registration"]
    df = df[[c for c in keep if c in df.columns]]
    rows_k = df.to_dict("records")
    per_row = pd.DataFrame({"sid": [norm_sid(r.get("STUDENT_ID")) for r in rows_k]})
    for k in range(1, 5):
        per_row[f"b{k}_status"] = [_block_status(r, k) for r in rows_k]
        per_row[f"b{k}_text"] = [", ".join(split_results(r.get(f"Block {k} Result"))) for r in rows_k]
        per_row[f"b{k}_registered"] = [_block_registered(r, k) for r in rows_k]
    per_row["prep_enrolled"] = [_prep_enrolled(r) for r in rows_k]
    per_row["prep_u"] = ["U" in split_results(r.get(prep_result_col)) for r in rows_k]
    contact = {"First name": "FIRST_NAME", "Last name": "LAST_NAME", "Preferred name": "PREFERRED_NAME",
               "Email": "INSTITUTION_EMAIL_ADDRESS", "Coach": "Coach"}
    for name, src in contact.items():
        per_row[name] = [_clean(r.get(src)) for r in rows_k]
    per_row["Program"] = [_clean(r.get("PROGRAM_CD")) for r in rows_k]
    per_row["Campus"] = [_clean(r.get("CAMP_CODE")) for r in rows_k]
    per_row = per_row[per_row["sid"].ne("")]

    agg = {name: _first_text for name in contact}
    agg.update({"Program": _join_unique, "Campus": _join_unique,
                "prep_enrolled": "any", "prep_u": "any"})
    for k in range(1, 5):
        agg.update({f"b{k}_status": worst_status, f"b{k}_text": _first_text, f"b{k}_registered": "any"})
    # Most students have one row; only a dual-program student needs merging.
    dup = per_row["sid"].duplicated(keep=False)
    merged = per_row[dup].groupby("sid", sort=False).agg(agg).reset_index()
    out = pd.concat([per_row[~dup], merged], ignore_index=True)
    if out.empty:
        raise ValueError("No students with a STUDENT_ID found in the re-reg file.")
    out = out.set_index("sid", drop=False)
    out.attrs["layout"] = layout
    out.attrs["result_blocks"] = result_blocks
    return out


# --------------------------------------------------------------------------- #
# Results extract (marks)                                                     #
# --------------------------------------------------------------------------- #
RESULT_FIELDS = ("student_id", "term", "subject", "grade", "mark", "grade_type", "final_grade", "final_mark")
REQUIRED_RESULT_FIELDS = ("student_id", "term", "grade", "mark")
RESULT_FIELD_LABELS = {
    "student_id": "Student ID",
    "term": "Term / block (e.g. 2026 SB1)",
    "subject": "Subject code",
    "grade": "Grade",
    "mark": "Mark",
    "grade_type": "Grade type (G = ghost), optional",
    "final_grade": "Later / final grade, optional",
    "final_mark": "Later / final mark, optional",
}
# The headerless Banner results export (19 columns): A term, B subject,
# C student ID, F grade, G mark, J grade type (P / F / G / Unf), K-L the
# later grade and mark (filled in after an extension or re-mark).
HEADERLESS_POSITIONS = {"term": 0, "subject": 1, "student_id": 2, "grade": 5, "mark": 6,
                        "grade_type": 9, "final_grade": 10, "final_mark": 11}
_HEADER_HINTS = {
    "student_id": ("studentid", "stuid", "studentnumber", "studentno", "id"),
    "term": ("term", "termcode", "session", "block", "period"),
    "subject": ("subject", "subjectcode", "subjcode", "unit", "unitcode", "course", "coursecode"),
    "grade": ("grade", "result", "finalresult"),
    "mark": ("mark", "marks", "score", "finalmark"),
    "grade_type": ("gradetype", "gtype", "resulttype"),
    "final_grade": ("finalgrade", "latergrade", "newgrade", "updatedgrade"),
    "final_mark": ("finalmark", "latermark", "newmark", "updatedmark"),
}


def _col_letter(i: int) -> str:
    s = ""
    i += 1
    while i:
        i, r = divmod(i - 1, 26)
        s = chr(65 + r) + s
    return s


def read_results_file(source) -> tuple[pd.DataFrame, bool]:
    """Read a results extract (first sheet). Returns ``(frame, has_header)``.
    A file whose first row already holds a term label (``2026 SB1``) has no
    header row; its columns are named ``Column A``, ``Column B``, ..."""
    raw = pd.read_excel(source, sheet_name=0, header=None, dtype=object)
    raw = raw.dropna(how="all")
    if raw.empty:
        raise ValueError("The results file is empty.")
    first = raw.iloc[0].tolist()
    has_header = not any(parse_term(v) for v in first)
    if has_header:
        header = [_clean(v) or f"Column {_col_letter(i)}" for i, v in enumerate(first)]
        df = raw.iloc[1:].copy()
        df.columns = header
    else:
        df = raw.copy()
        df.columns = [f"Column {_col_letter(i)}" for i in range(raw.shape[1])]
    return df.reset_index(drop=True), has_header


def _squash(text: str) -> str:
    return re.sub(r"[^a-z0-9]", "", text.lower())


def guess_results_mapping(df: pd.DataFrame, has_header: bool) -> dict[str, str | None]:
    """Best guess at which column holds each of :data:`RESULT_FIELDS`
    (``None`` where nothing fits). Headerless files are matched by position
    to the Banner layout when its term column lines up."""
    cols = list(df.columns)
    mapping: dict[str, str | None] = {f: None for f in RESULT_FIELDS}
    if not has_header:
        term_col = cols[HEADERLESS_POSITIONS["term"]] if cols else None
        if term_col is not None and df[term_col].map(parse_term).notna().mean() > 0.9:
            for f, pos in HEADERLESS_POSITIONS.items():
                if pos < len(cols):
                    mapping[f] = cols[pos]
        else:  # at least find the term column by its content
            for c in cols:
                if df[c].map(parse_term).notna().mean() > 0.9:
                    mapping["term"] = c
                    break
        return mapping
    squashed = {c: _squash(str(c)) for c in cols}
    taken: set[str] = set()
    # Specific fields first so "Final grade" isn't claimed as plain "grade".
    for f in ("grade_type", "final_grade", "final_mark", "student_id", "term", "subject", "grade", "mark"):
        hints = _HEADER_HINTS[f]
        exact = [c for c in cols if c not in taken and squashed[c] in hints]
        loose = [c for c in cols if c not in taken and any(h in squashed[c] for h in hints if len(h) > 2)]
        pick = (exact or loose or [None])[0]
        if pick is not None:
            mapping[f] = pick
            taken.add(pick)
    return mapping


def standardise_results(df: pd.DataFrame, mapping: dict[str, str | None]) -> pd.DataFrame:
    """The extract reduced to ``sid, year, season, block, subject, grade,
    mark, status`` - one row per student x subject x term, Summer and
    unrecognised terms dropped. ``block`` is 0 for the semester-long prep term.

    The later grade/mark pair is used where it has anything in it, otherwise
    the original pair. Status: ``ghost`` when the grade is F / FNS with mark 0
    or the grade type is G; ``pending`` with no grade; prep ``S`` is a pass and
    ``U`` a fail; any other grade goes through ``rereg_merged._block_passed``."""
    missing = [RESULT_FIELD_LABELS[f] for f in REQUIRED_RESULT_FIELDS if not mapping.get(f)]
    if missing:
        raise ValueError("Pick a column for: " + ", ".join(missing))

    def col(f):
        c = mapping.get(f)
        return df[c] if c else pd.Series([None] * len(df), index=df.index)

    grade = col("grade").map(_clean).str.upper()
    mark = pd.to_numeric(col("mark"), errors="coerce")
    if mapping.get("final_grade") or mapping.get("final_mark"):
        fgrade = col("final_grade").map(_clean).str.upper()
        fmark = pd.to_numeric(col("final_mark"), errors="coerce")
        use_final = fgrade.ne("") | fmark.notna()
        grade = fgrade.where(use_final, grade)
        mark = fmark.where(use_final, mark)
    gtype = col("grade_type").map(_clean).str.upper()
    terms = col("term").map(parse_term)

    out = pd.DataFrame({
        "sid": col("student_id").map(norm_sid),
        "subject": col("subject").map(_clean),
        "grade": grade,
        "mark": mark,
    })
    out["year"] = terms.map(lambda t: t[0] if t else None)
    out["season"] = terms.map(lambda t: t[1] if t else None)
    out["block"] = terms.map(lambda t: t[2] if t else None)

    ghost = (grade.isin(_GHOSTABLE) & mark.eq(0)) | gtype.eq("G")

    def status(g: str, is_ghost: bool) -> str:
        if is_ghost:
            return GHOST
        if not g:
            return PENDING
        if g == "S":
            return PASS
        if g == "U":
            return FAIL
        return PASS if rm._block_passed(g) else FAIL

    out["status"] = [status(g, gh) for g, gh in zip(grade, ghost)]
    out = out[out.sid.ne("") & out.season.isin([AUT, SPR])]
    out["year"] = out["year"].astype(int)
    out["block"] = out["block"].astype(int)
    return out.reset_index(drop=True)


@dataclass
class Marks:
    """Worst status per (sid, year, season, block); block 0 is the prep term."""
    status: dict[tuple[str, int, str, int], str]

    @classmethod
    def from_results(cls, std: pd.DataFrame) -> "Marks":
        status: dict = {}
        for key, grp in std.groupby(["sid", "year", "season", "block"]):
            status[tuple(key)] = worst_status(grp["status"])
        return cls(status)

    def get(self, sid: str, sem: Semester, block: int) -> str | None:
        return self.status.get((sid, sem.year, sem.season, block))

    def has_semester(self, sem: Semester, blocks=(1, 2, 3, 4)) -> bool:
        return any(k[1] == sem.year and k[2] == sem.season and k[3] in blocks for k in self.status)


# --------------------------------------------------------------------------- #
# Prep Class Reports                                                          #
# --------------------------------------------------------------------------- #
CLASS_REPORT_SKIP = {"Summary", "Assessment Detail", "Class Index"}
AS_COLS = ("AS1", "AS2", "AS3")
AS_SAT, AS_UNSAT, AS_NOSUB, AS_PENDING = "Satisfactory", "Unsatisfactory", "No Submission", "Needs Grading"
_AS_RANK = {AS_NOSUB: 0, AS_UNSAT: 1, AS_PENDING: 2, AS_SAT: 3, "": 4}
_WEEK_COL_RE = re.compile(r"^W(-?\d+)$")


def normalise_as(value) -> str:
    """A Class Report AS cell as one of Satisfactory / Unsatisfactory /
    No Submission / Needs Grading / blank (``Resub Fail`` -> Unsatisfactory,
    ``Satisfactory (via Resubmit)`` -> Satisfactory)."""
    text = _clean(value).lower()
    if not text:
        return ""
    if text.startswith("no sub") or text in ("missing", "not submitted"):
        return AS_NOSUB
    if text.startswith("unsat") or "fail" in text:
        return AS_UNSAT
    if text.startswith("needs grading"):
        return AS_PENDING
    if text.startswith("satisfactory"):
        return AS_SAT
    return ""


def _worst_as(values) -> str:
    return min((normalise_as(v) for v in values), key=_AS_RANK.__getitem__, default="")


def _report_week(filename: str, columns) -> int | None:
    m = re.search(r"_W(\d+)(?:_|\.|$)", filename or "")
    if m:
        return int(m.group(1))
    weeks = [int(m.group(1)) for c in columns if (m := _WEEK_COL_RE.match(str(c)))]
    return max(weeks) if weeks else None


def read_class_report(source, filename: str = "") -> pd.DataFrame:
    """Every class sheet of a prep Class Report (header on row 5; the
    Summary, Assessment Detail and Class Index sheets, and any sheet without a
    ``Student ID`` header, are skipped) stacked into one frame with a ``sid``
    column. The prep subject and report week (from the file name, else the
    last week column) are in ``.attrs``."""
    sheets = pd.read_excel(source, sheet_name=None, header=4)
    frames = [d for name, d in sheets.items()
              if name not in CLASS_REPORT_SKIP and "Student ID" in d.columns]
    if not frames:
        raise ValueError(
            f"{filename or 'This file'}: no class sheets with a 'Student ID' header on row 5 - "
            "is it a Class Report from the Engagement Report page?")
    df = pd.concat(frames, ignore_index=True)
    df["sid"] = df["Student ID"].map(norm_sid)
    df = df[df.sid.ne("")].drop_duplicates("sid").reset_index(drop=True)
    m = re.search(r"([A-Z]{4}\d{4})", filename or "")
    df.attrs["subject"] = m.group(1) if m else (filename or "prep")
    df.attrs["week"] = _report_week(filename, df.columns)
    return df


@dataclass
class PrepReports:
    hits: pd.DataFrame          # index sid, one int column per week label (W-1, W0, W1 ...)
    as_values: pd.DataFrame     # index sid, AS1-AS3 (worst across subjects)
    info: pd.DataFrame          # index sid, First name / Last name / Email / Program
    subjects: dict[str, list[str]]
    covered_week: int | None    # the lowest report week across the files
    files: list[str] = field(default_factory=list)

    @classmethod
    def combine(cls, reports: list[pd.DataFrame]) -> "PrepReports":
        """Several Class Reports (GEDU0016 and GEDU0017) as one: a student in
        both has their hits added together and their worst AS result kept."""
        if not reports:
            raise ValueError("No Class Reports given.")
        week_cols = []
        for r in reports:
            for c in r.columns:
                if _WEEK_COL_RE.match(str(c)) and c not in week_cols:
                    week_cols.append(c)
        hit_frames, as_frames, info_frames = [], [], []
        subjects: dict[str, list[str]] = {}
        for r in reports:
            h = r.set_index("sid").reindex(columns=week_cols)
            hit_frames.append(h.apply(pd.to_numeric, errors="coerce").fillna(0))
            as_frames.append(r.set_index("sid").reindex(columns=list(AS_COLS)))
            info_frames.append(pd.DataFrame({
                "First name": r.get("First Name"), "Last name": r.get("Surname"),
                "Email": r.get("Email"), "Program": r.get("Course"),
            }, index=r.index).set_axis(r["sid"]))
            for sid in r["sid"]:
                subjects.setdefault(sid, []).append(r.attrs.get("subject", "prep"))
        hits = pd.concat(hit_frames).groupby(level=0).sum().astype(int)
        as_all = pd.concat(as_frames)
        as_values = as_all.groupby(level=0).agg(_worst_as) if not as_all.empty else as_all
        info = pd.concat(info_frames)
        info = info[~info.index.duplicated()]
        weeks = [r.attrs.get("week") for r in reports]
        covered = min(weeks) if weeks and all(w is not None for w in weeks) else None
        files = [f"{r.attrs.get('subject', 'prep')} Class Report (W{r.attrs.get('week', '?')}, "
                 f"{len(r)} students)" for r in reports]
        return cls(hits, as_values, info, subjects, covered, files)

    def has(self, sid: str) -> bool:
        return sid in self.hits.index

    def covers(self, week: int) -> bool:
        return self.covered_week is not None and self.covered_week >= week

    def hits_between(self, sid: str, first: int, last: int) -> int:
        cols = [f"W{w}" for w in range(first, last + 1) if f"W{w}" in self.hits.columns]
        return int(self.hits.loc[sid, cols].sum()) if cols else 0

    def as_value(self, sid: str, col: str) -> str:
        if col not in self.as_values.columns or sid not in self.as_values.index:
            return ""
        return _clean(self.as_values.at[sid, col])

    def as_present(self, col: str) -> bool:
        return col in self.as_values.columns and self.as_values[col].map(_clean).ne("").any()


# --------------------------------------------------------------------------- #
# Running a checkpoint                                                        #
# --------------------------------------------------------------------------- #
@dataclass
class Inputs:
    rereg: pd.DataFrame                      # prepare_rereg output (required)
    semester: Semester                       # the semester being checked
    reports: PrepReports | None = None
    prev_rereg: pd.DataFrame | None = None   # prepare_rereg output, previous semester
    marks: Marks | None = None


@dataclass
class CheckpointResult:
    checkpoint: str
    semester: Semester
    table: pd.DataFrame          # one row per student checked, flagged or not
    warnings: list[str]
    inputs_used: list[str]
    hits_label: str | None       # the prep-hits column name, when there is one

    @property
    def flagged(self) -> pd.DataFrame:
        return self.table[self.table["Tier"].ne(NO_FLAG)]


OUTPUT_COLS = ["Student ID", "Name", "Preferred name", "Email", "Coach", "Program", "Campus",
               "Tier", "Reasons", "Suggested action", "Block results"]
_NOT_IN_REREG = "(not in re-reg file)"


@dataclass
class _Flags:
    hits: list[tuple[str, str]] = field(default_factory=list)  # (indicator key or tier, reason)
    not_visible: str = ""

    def add(self, key: str, reason: str) -> None:
        self.hits.append((key, reason))

    def tier_reasons_action(self) -> tuple[str, str, str]:
        tiers = [INDICATORS[k].tier for k, _ in self.hits]
        reasons = [r for _, r in self.hits]
        if self.not_visible:
            reasons.append(self.not_visible)
        if tiers:
            tier = min(tiers, key=_TIER_RANK.__getitem__)
            action = next(INDICATORS[k].action for k, _ in self.hits if INDICATORS[k].tier == tier)
        elif self.not_visible:
            tier, action = NOT_VISIBLE, NOT_VISIBLE_ACTION
        else:
            tier, action = NO_FLAG, ""
        return tier, "; ".join(reasons), action


def _block_results_text(stu: pd.Series | None, sid: str, inputs: Inputs, upto: int) -> str:
    """``"B1 C · B2 F (ghost)"`` - this semester's results so far."""
    if stu is None:
        return ""
    parts = []
    for k in range(1, upto + 1):
        if stu[f"b{k}_status"] == NONE and not (inputs.marks and inputs.marks.get(sid, inputs.semester, k)):
            continue
        text = stu[f"b{k}_text"] or "no grade yet"
        if inputs.marks and inputs.marks.get(sid, inputs.semester, k) == GHOST:
            text += " (ghost)"
        parts.append(f"B{k} {text}")
    return " · ".join(parts)


def _cur_status(stu: pd.Series, sid: str, k: int, inputs: Inputs, marks_cur: bool) -> str:
    if marks_cur:
        s = inputs.marks.get(sid, inputs.semester, k)
        if s is not None:
            return s
    return stu[f"b{k}_status"]


def _not_visible_reason(stu: pd.Series | None) -> str:
    if stu is not None and not stu["prep_enrolled"]:
        return "Not visible in prep data (no prep enrolment in the re-reg file)"
    return "Not visible in prep data (not in the prep Class Report)"


def _base_row(sid: str, stu: pd.Series | None, reports: PrepReports | None) -> dict:
    if stu is not None:
        first, last = stu["First name"], stu["Last name"]
        return {"Student ID": sid, "Name": f"{first} {last}".strip(),
                "Preferred name": stu["Preferred name"], "Email": stu["Email"],
                "Coach": stu["Coach"], "Program": stu["Program"], "Campus": stu["Campus"]}
    info = reports.info.loc[sid] if reports is not None and sid in reports.info.index else {}
    name = f"{_clean(info.get('First name'))} {_clean(info.get('Last name'))}".strip()
    return {"Student ID": sid, "Name": name, "Preferred name": "", "Email": _clean(info.get("Email")),
            "Coach": _NOT_IN_REREG, "Program": _clean(info.get("Program")), "Campus": ""}


def run_checkpoint(checkpoint: str, inputs: Inputs) -> CheckpointResult:
    """Apply the rules for ``checkpoint`` and return one row per student
    checked, with tier, reasons and suggested action."""
    if checkpoint not in CHECKPOINTS:
        raise ValueError(f"Unknown checkpoint: {checkpoint}")
    sem = inputs.semester
    rereg = inputs.rereg
    reports = inputs.reports
    warnings: list[str] = []
    used = [f"Re-reg file ({rereg.attrs.get('layout', '?')} layout, {len(rereg)} students)"]
    if reports is not None:
        used += reports.files
    if inputs.prev_rereg is not None:
        used.append(f"Previous semester re-reg file ({len(inputs.prev_rereg)} students)")
    marks_cur = inputs.marks is not None and inputs.marks.has_semester(sem)
    marks_prev = inputs.marks is not None and inputs.marks.has_semester(sem.previous(), (0, 1, 2, 3, 4))
    if inputs.marks is not None:
        used.append("Results extract with marks"
                    + ("" if marks_cur or marks_prev else f" (no rows for {sem.label} or {sem.previous().label})"))

    rows: list[dict] = []
    hits_label = None
    k = week2_block(checkpoint)

    if checkpoint == BEFORE_W1:
        prev = sem.previous()
        if not marks_prev:
            warnings.append(
                f"No results with marks for {prev.label}: 'Ghosted any block last semester' and "
                f"'Failed (U) last semester's prep' can't be checked (ghosts and prep U aren't in the "
                "re-reg file). Upload a results extract that covers last semester.")
        for sid, stu in rereg.iterrows():
            flags = _Flags()
            if marks_prev:
                ghosted = [b for b in range(1, 5) if inputs.marks.get(sid, prev, b) == GHOST]
                if ghosted:
                    flags.add(GHOSTED_LAST_SEM, f"Ghosted Block {', '.join(map(str, ghosted))} in {prev.label}")
                if inputs.marks.get(sid, prev, 0) == FAIL:
                    flags.add(PREP_U_LAST_SEM, f"Failed (U) the prep subject in {prev.label}")
            if not any(key == PREP_U_LAST_SEM for key, _ in flags.hits):
                p = inputs.prev_rereg
                if p is not None and sid in p.index and p.at[sid, "prep_u"]:
                    flags.add(PREP_U_LAST_SEM, f"Failed (U) the prep subject in {prev.label}")
            tier, reasons, action = flags.tier_reasons_action()
            rows.append({**_base_row(sid, stu, reports), "Tier": tier, "Reasons": reasons,
                         "Suggested action": action, "Block results": ""})

    elif k is not None:
        first_wk = block_weeks(k)[0]
        hits_weeks = (first_wk, first_wk + 1)
        hits_label = f"Prep hits W{hits_weeks[0]}-W{hits_weeks[1]}"
        use_hits = reports is not None and reports.covers(hits_weeks[1])
        if reports is None:
            warnings.append(
                "No prep Class Report: only 'Failed Block k-1' (Medium) and 'After any ghost' are "
                f"checked. Re-run with a Class Report covering W{hits_weeks[1]} to add the zero-hits tiers.")
        elif not use_hits:
            warnings.append(
                f"The Class Report only covers up to W{reports.covered_week}; weeks 1-2 of Block {k} are "
                f"W{hits_weeks[0]}-W{hits_weeks[1]}, so the zero-hits tiers aren't computed. "
                f"Re-run with a report from W{hits_weeks[1]} or later.")
        if not marks_cur:
            warnings.append(
                "No results with marks for this semester: an F / FNS can't be told apart from a ghost, "
                "so every F / FNS counts as 'Failed Block k-1 (ghost or fail not distinguished)', and "
                "'After any ghost' isn't checked. Tiers are less precise.")

        # Where Block k-1's result comes from.
        if k > 1:
            prev_label = f"Block {k - 1}"
            if (k - 1) not in rereg.attrs.get("result_blocks", []) and not marks_cur:
                warnings.append(f"This re-reg file has no Block {k - 1} Result column - upload a later "
                                f"re-reg file (or a results extract) to check Block {k - 1} fails.")
        else:
            prev_label = f"Block 4 of {sem.previous().label}"
            prev_marks4 = inputs.marks is not None and inputs.marks.has_semester(sem.previous(), (4,))
            if not prev_marks4 and inputs.prev_rereg is None:
                warnings.append(
                    f"Week 2 of Block 1 needs last semester's Block 4 results: upload the previous "
                    f"semester's end-of-semester re-reg file or a results extract covering {sem.previous().label}.")

        def prev_status(sid: str, stu: pd.Series) -> str:
            if k > 1:
                return _cur_status(stu, sid, k - 1, inputs, marks_cur)
            if inputs.marks is not None and inputs.marks.has_semester(sem.previous(), (4,)):
                s = inputs.marks.get(sid, sem.previous(), 4)
                if s is not None:
                    return s
            p = inputs.prev_rereg
            if p is not None and sid in p.index:
                return p.at[sid, "b4_status"]
            return NONE

        for sid, stu in rereg.iterrows():
            if not stu[f"b{k}_registered"]:
                continue
            flags = _Flags()
            last = prev_status(sid, stu)
            earlier_ghosts = [j for j in range(1, k - 1) if _cur_status(stu, sid, j, inputs, marks_cur) == GHOST]
            if last == GHOST:
                flags.add(AFTER_GHOST, f"Ghosted {prev_label} (the block just finished)")
            if earlier_ghosts:
                flags.add(AFTER_GHOST, "Already ghosted Block "
                          + ", ".join(map(str, earlier_ghosts)) + " this semester")
            visible = reports is not None and reports.has(sid)
            hits = reports.hits_between(sid, *hits_weeks) if visible and use_hits else None
            if reports is not None and not visible:
                flags.not_visible = _not_visible_reason(stu)
            if not flags.hits:  # the Week 2 tiers are for students who haven't ghosted
                failed = last in FAILED
                fail_text = (f"Failed {prev_label}" + (" (ghost or fail not distinguished)"
                                                      if last == FAIL_OR_GHOST else ""))
                zero = hits == 0
                zero_text = f"Zero prep hits in W{hits_weeks[0]}-W{hits_weeks[1]}"
                if failed and zero:
                    flags.add(FAIL_AND_ZERO, f"{fail_text} and {zero_text.lower()}")
                elif failed:
                    flags.add(FAIL_ONLY, fail_text)
                elif zero:
                    flags.add(ZERO_ONLY, zero_text)
            tier, reasons, action = flags.tier_reasons_action()
            rows.append({**_base_row(sid, stu, reports), "Tier": tier, "Reasons": reasons,
                         "Suggested action": action,
                         "Block results": _block_results_text(stu, sid, inputs, max(k - 1, 0)),
                         hits_label: "" if hits is None else hits})

    else:  # AS1 / AS2
        as_col, as_week, key = ("AS1", 4, AS1_FLAG) if checkpoint == AS1_CP else ("AS2", 8, AS2_FLAG)
        hits_label = "Prep hits W1-W4" if as_col == "AS1" else "Prep hits W5-W8"
        hit_range = (1, 4) if as_col == "AS1" else (5, 8)
        if reports is None:
            warnings.append(f"{checkpoint} needs the prep Class Report(s) - {as_col} results come from there.")
        else:
            if not reports.covers(as_week):
                warnings.append(f"The Class Report only covers up to W{reports.covered_week}; {as_col} is "
                                f"due at the end of W{as_week}. Results may be incomplete.")
            if not reports.as_present(as_col):
                warnings.append(f"The Class Report has no {as_col} results - was the Grade Centre file "
                                "included when the report was built?")
        sids = list(rereg.index)
        if reports is not None:
            sids += [s for s in reports.hits.index if s not in rereg.index]
        for sid in sids:
            stu = rereg.loc[sid] if sid in rereg.index else None
            flags = _Flags()
            visible = reports is not None and reports.has(sid)
            if reports is not None and not visible:
                flags.not_visible = _not_visible_reason(stu)
            value = reports.as_value(sid, as_col) if visible else ""
            if as_col == "AS1" and value in (AS_UNSAT, AS_NOSUB):
                flags.add(key, f"AS1 {value}")
            elif as_col == "AS2" and value == AS_NOSUB:
                flags.add(key, "AS2 No Submission")
            tier, reasons, action = flags.tier_reasons_action()
            covered = visible and reports.covers(hit_range[1])
            rows.append({**_base_row(sid, stu, reports), "Tier": tier, "Reasons": reasons,
                         "Suggested action": action,
                         "Block results": _block_results_text(stu, sid, inputs, 1 if as_col == "AS1" else 2),
                         hits_label: reports.hits_between(sid, *hit_range) if covered else ""})

    cols = OUTPUT_COLS + ([hits_label] if hits_label else [])
    if checkpoint in (AS1_CP, AS2_CP) or k is not None:
        cols += ["AS1", "AS2"]
    table = pd.DataFrame(rows).reindex(columns=cols)
    if "AS1" in cols:
        table["AS1"] = [reports.as_value(s, "AS1") if reports is not None else "" for s in table["Student ID"]]
        table["AS2"] = [reports.as_value(s, "AS2") if reports is not None else "" for s in table["Student ID"]]
    if checkpoint == BEFORE_W1:
        table = table.drop(columns=["Block results"])
    text_cols = [c for c in table.columns if c != hits_label]
    table[text_cols] = table[text_cols].fillna("")
    if hits_label:  # whole numbers, blank (not 0) where the student isn't in the report
        table[hits_label] = pd.to_numeric(table[hits_label].replace("", None), errors="coerce").astype("Int64")
    table["_rank"] = table["Tier"].map(_TIER_RANK)
    table = table.sort_values(["_rank", "Coach", "Name"]).drop(columns="_rank").reset_index(drop=True)
    return CheckpointResult(checkpoint, sem, table, warnings, used, hits_label)


def available_checkpoints(inputs: Inputs) -> list[str]:
    """The checkpoints the page offers: Week 2 of Block 1 only when last
    semester's Block 4 results are uploaded (previous re-reg file or marks)."""
    prev4 = inputs.prev_rereg is not None or (
        inputs.marks is not None and inputs.marks.has_semester(inputs.semester.previous(), (4,)))
    return [c for c in CHECKPOINTS if c != week2(1) or prev4]


# --------------------------------------------------------------------------- #
# Summaries and the Excel download                                            #
# --------------------------------------------------------------------------- #
def tier_counts(table: pd.DataFrame) -> pd.DataFrame:
    counts = table["Tier"].value_counts()
    return pd.DataFrame({"Tier": list(TIER_ORDER),
                         "Students": [int(counts.get(t, 0)) for t in TIER_ORDER]})


def coach_counts(table: pd.DataFrame) -> pd.DataFrame:
    """Coach x tier counts for flagged students (High / Medium / Low / Not visible)."""
    flagged = table[table["Tier"].ne(NO_FLAG)].copy()
    flagged["Coach"] = flagged["Coach"].replace("", "(no coach)")
    tiers = [t for t in TIER_ORDER if t != NO_FLAG]
    if flagged.empty:
        return pd.DataFrame(columns=["Coach", *tiers, "Total"])
    pivot = flagged.pivot_table(index="Coach", columns="Tier", values="Student ID",
                                aggfunc="count", fill_value=0)
    pivot = pivot.reindex(columns=tiers, fill_value=0)
    pivot["Total"] = pivot.sum(axis=1)
    return pivot.sort_values("Total", ascending=False).reset_index()


def output_filename(checkpoint: str, run_date: date | None = None) -> str:
    """``Ghost_Risk_Week_2_of_Block_3_20261201.xlsx``"""
    slug = re.sub(r"[^A-Za-z0-9]+", "_", checkpoint).strip("_")
    return f"Ghost_Risk_{slug}_{(run_date or date.today()):%Y%m%d}.xlsx"


NOT_VISIBLE_SHEET = "Not visible in prep"
_TIER_FILLS = {HIGH: "F8CBAD", MEDIUM: "FFE699", LOW: "DDEBF7", NOT_VISIBLE: "E7E6E6"}
_HEADER_FILL = "1F4E78"


def build_workbook(result: CheckpointResult, run_date: date | None = None) -> bytes:
    """Summary sheet, one sheet per tier (High / Medium / Low) and a
    ``Not visible in prep`` sheet."""
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    run_date = run_date or date.today()
    table = result.table
    bold = Font(bold=True)
    head_font = Font(bold=True, color="FFFFFF")
    head_fill = PatternFill("solid", start_color=_HEADER_FILL)

    def write_table(ws, frame: pd.DataFrame, start_row: int, tier_col: bool = True) -> int:
        for c, name in enumerate(frame.columns, 1):
            cell = ws.cell(start_row, c, name)
            cell.font, cell.fill = head_font, head_fill
        for r, values in enumerate(frame.itertuples(index=False), start_row + 1):
            for c, v in enumerate(values, 1):
                cell = ws.cell(r, c, None if v is pd.NA else v)
                if tier_col and frame.columns[c - 1] == "Tier" and v in _TIER_FILLS:
                    cell.fill = PatternFill("solid", start_color=_TIER_FILLS[v])
        return start_row + len(frame) + 2

    wb = Workbook()
    ws = wb.active
    ws.title = "Summary"
    ws.cell(1, 1, f"Ghost Risk Checkpoints - {result.checkpoint}, {result.semester.label}").font = Font(bold=True, size=14)
    ws.cell(2, 1, f"Run {run_date:%d %b %Y}. Rules from 'Ghost Students: Early Warning Indicators, Spring 2026'.")
    row = 4
    ws.cell(row, 1, "Inputs used").font = bold
    for line in result.inputs_used:
        row += 1
        ws.cell(row, 1, line)
    row += 2
    ws.cell(row, 1, "Warnings").font = bold
    for line in result.warnings or ["None"]:
        row += 1
        ws.cell(row, 1, line).alignment = Alignment(wrap_text=False)
    row += 2
    ws.cell(row, 1, "Students per tier").font = bold
    row = write_table(ws, tier_counts(table), row + 1)
    ws.cell(row, 1, "Flagged students per coach").font = bold
    row = write_table(ws, coach_counts(table), row + 1, tier_col=False)
    ws.cell(row, 1, "How the tiers work").font = bold
    write_table(ws, rules_table(), row + 1)
    ws.column_dimensions["A"].width = 34
    for col in "BCDEF":
        ws.column_dimensions[col].width = 22

    widths = {"Student ID": 12, "Name": 26, "Preferred name": 16, "Email": 34, "Coach": 22,
              "Program": 12, "Campus": 9, "Tier": 22, "Reasons": 60, "Suggested action": 50,
              "Block results": 26}
    sheets = [(t, table[table["Tier"].eq(t)]) for t in FLAG_TIERS]
    sheets.append((NOT_VISIBLE_SHEET, table[table["Reasons"].str.contains("Not visible in prep data", regex=False)]))
    for name, frame in sheets:
        ws_t = wb.create_sheet(name)
        write_table(ws_t, frame, 1)
        for c, col in enumerate(frame.columns, 1):
            ws_t.column_dimensions[get_column_letter(c)].width = widths.get(col, 14)
        ws_t.freeze_panes = "B2"
        if len(frame):
            ws_t.auto_filter.ref = f"A1:{get_column_letter(len(frame.columns))}{len(frame) + 1}"

    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()
