"""
Re-registration advice — Grant's calculator picks the subjects, v2 wraps it
==========================================================================

This is the v2 tool (student_tracker/rereg_advice) with Grant's testing
calculator (student_tracker/rereg_calc) slotted in as the subject picker.
v2 is not replaced — its progression-standing rules, its Coach View, and its
rule-tree all still run; the calculator just supplies the raw Prep / Block
1-4 picks where it has them.

Per student:

  1. Exclusion  ->  no advice (v2 rule), whichever engine.
  2. Ask Grant's calculator for this planning session's Prep / Block 1-4
     picks + Earliest Completion. The calculator already handles the
     per-session offering pattern (e.g. 7197 not running position 4 in
     26 AUT), the timetable clash between position N and N+4 (cohort
     subject kept, the other pushed to Summer), the "positions 1 & 2 run
     every Summer" rule, and elective placement.
  3. Apply v2's standing wrapper to the calculator's ordered picks:
       - Conditional Enrolment: 30cp cap -> keep the first 3 block picks,
         defer the rest; the prep subject (15cp) moves to Summer.
       - At Risk / Good Standing / blank: full load, all 4 picks kept.
  4. If the calculator has no row for this student — a session it doesn't
     cover (Spring, and anything past 26 AUT / 25 SUM), an unported program
     (9034 Policing), or a status combination Grant's own tool returns
     "Not Found" for — fall back to the v2 rule-tree and say so in the
     'Advice Source' column.

Output: the same workbook back with 'Block N Registration Advice',
'Earliest Completion', 'Advice Reason' and 'Advice Source' columns added,
plus the readable 'Coach View' sheet from v2.
"""

from __future__ import annotations

import itertools
import json
import re
from pathlib import Path

import pandas as pd

from student_tracker import rereg_advice as v2
from student_tracker import rereg_calc as calc
from student_tracker import rereg_sessions as rs

# Same five advice columns as v2, plus two of our own.
ADVICE_COLS = v2.ADVICE_COLS
COMPLETION_COL = "Earliest Completion"
REASON_COL = v2.REASON_COL           # "Advice Reason"
SOURCE_COL = "Advice Source"
PRINCIPLE_COL = "Rereg Principle"
TEMPLATE_COL = "Messaging Template"
WITHDRAWAL_COL = "Withdrawal Flag"
STUDY_STATUS_COL = "Study Status"
OTHER_ENROL_COL = "Other Enrolment"
# Mid-semester only: what the student is actually registered in for the blocks
# still to come (shown beside that block's advice in the Coach View), and
# whether it matches the advice.
REG_CHECK_COL = "Registration Check"
REGISTERED_COLS = {3: "Block 3 Registered", 4: "Block 4 Registered"}
REG_OK = "OK"

# Deferred / Leave of Absence are the "are you studying with us?" group:
# enrolled on paper, paused in practice, so the subject advice on their row is
# provisional until they confirm they're coming back. The raw STUDY_PATH_STATUS
# column carries this straight from the extract - no relabelling needed.
STUDY_PATH_COL = "STUDY_PATH_STATUS"
ACTIVE_STATUS = "Active Study Path"
_PAUSED_TAB = "Paused - check enrolment"
_COMMENCING_TAB = "Commencing"
# Excluded students get no advice, so they're taken off the Coach View / template
# tabs and listed on a tab of their own (the full sheet still has everyone).
_EXCLUDED_TAB = "Excluded"


def _is_excluded(cv: pd.DataFrame) -> pd.Series:
    """Coach View rows whose Progression Outcome is Exclusion."""
    if STUDY_STATUS_COL not in cv.columns:
        return pd.Series(False, index=cv.index)
    return cv[STUDY_STATUS_COL].astype(str).str.strip().isin(v2.STANDING_NO_ADVICE)

# Progression Outcome is blank for ~a quarter of a mid-semester file. A
# commencing student legitimately has no decision yet; anyone older should have
# one, so they are called out for review rather than defaulted to Good Standing.
NOT_ASSESSED = "Not yet assessed (commencing)"
NOT_ASSESSED_PAUSED = "Not assessed (paused)"
NO_OUTCOME = "No outcome recorded - review"
_PASS_GRADE_LETTERS = set("ABCDHP")  # first letter of a pass grade (A/B/C/C+/D/H/P)
_WITHDRAW_TEXT = "ADVISE WITHDRAWAL"
_CHECK_ENROL_TEXT = "CHECK ENROLMENT"
_AWAITING_TEXT = "AWAITING GRADE"
_SRC_WITHDRAW = "mid-semester withdrawal (commencing student, failed Blocks 1-2)"
_PAUSED_NO_WITHDRAW_NOTE = (
    "No Block 1-2 passes, but paused - no withdrawal advice (not sent to paused students)"
)
_EARLY_FLAG_NOTES = {
    "later": ("CHECK ENROLMENT: not enrolled in Blocks 1-2 but registered later this "
              "session - confirm the enrolment is right (not a withdrawal case)"),
    "nothing": ("CHECK ENROLMENT: no Block 1-2 pass and no later registration this "
                "session - nothing to withdraw from; check they are still studying"),
    _AWAITING_TEXT: ("AWAITING GRADE: no Block 1-2 pass yet but a grade is still to come - "
                     "recheck before any withdrawal advice"),
}


def _block_passed(result) -> bool:
    """True when a ``Block N Result`` cell shows a pass. A block can carry more
    than one comma-separated grade (a student in two subjects that block); the
    block counts as passed if *any* part is a pass grade. Everything else -
    F / FNS / W / E and a blank (no grade recorded) - is 'not passed'."""
    return any(
        part.strip()[:1].upper() in _PASS_GRADE_LETTERS
        for part in str(result or "").split(",")
        if part.strip()
    )


def _block_outcome(row: pd.Series, block: int) -> str:
    """How one already-run block went: ``"pass"``, ``"fail"`` (a grade is
    recorded and none of it is a pass), ``"pending"`` (enrolled, no grade yet)
    or ``"none"`` (not enrolled in that block)."""
    if not _SUBJECT_CODE_RE.search(str(row.get(f"Block {block} code", "") or "")):
        return "none"
    raw = row.get(f"Block {block} Result")
    raw = "" if raw is None or pd.isna(raw) else str(raw)
    if _block_passed(raw):
        return "pass"
    return "fail" if raw.replace(",", "").strip() else "pending"


def _early_block_flag(row: pd.Series, from_block: int) -> str:
    """Mid-session check on a commencing student with no pass so far this
    session. Returns the Withdrawal Flag value, or ``""`` when nothing is wrong.

    Agreed with the coaching team (2026-09-28) - withdrawal only makes sense
    when there is something to withdraw from and something actually failed:

    - any block passed                           -> ``""``
    - a block still waiting on its grade          -> AWAITING GRADE
    - at least one fail, registered in a later block -> ADVISE WITHDRAWAL
      (a fail plus a block they weren't enrolled in counts)
    - otherwise - never enrolled in the early blocks, or nothing left to
      withdraw from                                -> CHECK ENROLMENT
    """
    if from_block < 2:
        return ""
    outcomes = [_block_outcome(row, b) for b in range(1, from_block)]
    if "pass" in outcomes:
        return ""
    if "pending" in outcomes:
        return _AWAITING_TEXT
    later = any(
        _SUBJECT_CODE_RE.search(str(row.get(f"Block {b} code", "") or ""))
        for b in range(from_block, 5)
    )
    if "fail" in outcomes and later:
        return _WITHDRAW_TEXT
    return _CHECK_ENROL_TEXT


def _failed_in_blocks(row: pd.Series, blocks) -> list[tuple[str, int]]:
    """``[(code, block), ...]`` - the subjects with a non-pass grade in each
    of ``blocks`` this session (a block can hold more than one subject; if
    its grades don't line up with its codes, the block's overall result
    applies to every subject in it)."""
    out = []
    for b in blocks:
        codes = _SUBJECT_CODE_RE.findall(str(row.get(f"Block {b} code", "") or ""))
        raw = row.get(f"Block {b} Result")
        raw = "" if raw is None or pd.isna(raw) else str(raw)
        grades = raw.split(",") if raw.strip() else []
        if len(grades) == len(codes):
            out += [(c, b) for c, g in zip(codes, grades) if _result_mark(g) == RESULT_FAIL]
        elif _result_mark(raw) == RESULT_FAIL:
            out += [(c, b) for c in codes]
    return out


def _failed_subjects(row: pd.Series, from_block: int) -> list[str]:
    """``["GEDU1001 (Block 1)", ...]`` - the early-block subjects with a
    non-pass grade, for the withdrawal reason text."""
    return [f"{c} (Block {b})" for c, b in _failed_in_blocks(row, range(1, from_block))]


RESULT_PASS = "✓"
RESULT_FAIL = "✗"
NOT_ENROLLED = "0"


def _result_mark(grade: str) -> str:
    """``✓`` for a pass grade, ``✗`` for any other recorded grade (F / FNS / E /
    W), ``""`` when no grade is recorded yet."""
    grade = grade.strip()
    if not grade:
        return ""
    return RESULT_PASS if _block_passed(grade) else RESULT_FAIL


def _earlier_block_cell(row: pd.Series, block: int) -> str:
    """The greyed advice cell for a block that has already run this session:
    what the student was enrolled in, each subject tagged with its result
    (``GEDU1001 ✓``, ``EDUC1012 ✗``), or ``0`` when they weren't enrolled in
    that block at all - so "didn't take it" and "took it and failed" read
    differently (agreed with the coaching team, 2026-09-28).

    A block can hold more than one subject; its ``Block N Result`` is then a
    comma list in the same order. If the two lists don't line up, the block's
    overall result goes on the end instead of per subject."""
    codes = _SUBJECT_CODE_RE.findall(str(row.get(f"Block {block} code", "") or ""))
    if not codes:
        return _GREY + NOT_ENROLLED
    raw = row.get(f"Block {block} Result")
    raw = "" if raw is None or pd.isna(raw) else str(raw)
    grades = raw.split(",") if raw.strip() else []
    if len(grades) == len(codes):
        parts = [f"{c} {_result_mark(g)}".rstrip() for c, g in zip(codes, grades)]
    else:
        parts = [f"{', '.join(codes)} {_result_mark(raw)}".rstrip()]
    return _GREY + ", ".join(parts)


def _mark_earlier_blocks(out: dict, row: pd.Series, from_block: int) -> None:
    """Mid-semester target: overwrite the advice cells for Blocks
    1..from_block-1 (already started, nothing to register) with what the
    student took there and how it went."""
    for b in range(1, from_block):
        out[ADVICE_COLS[b]] = _earlier_block_cell(row, b)


def _enrolled_earlier_codes(row: pd.Series, from_block: int) -> list[str]:
    """Every subject code the student was enrolled in across Blocks
    1..from_block-1 this session (a block can hold more than one)."""
    return [
        code for b in range(1, from_block)
        for code in _SUBJECT_CODE_RE.findall(str(row.get(f"Block {b} code", "") or ""))
    ]


def _enrolled_earlier_blocks(row: pd.Series, from_block: int) -> dict[str, int]:
    """``{subject_code: block}`` for subjects the student is already enrolled in
    this session, in the blocks before ``from_block`` (the file's ``Block N code``
    columns)."""
    out: dict[str, int] = {}
    for b in range(1, from_block):
        for code in _SUBJECT_CODE_RE.findall(str(row.get(f"Block {b} code", "") or "")):
            out.setdefault(code, b)
    return out


def _commenced_this_session(row: pd.Series, base: str) -> bool:
    """True when the student started their course in the session being advised
    for. The mid-semester withdrawal rule (Grant, 2026-09-09) is for commencing
    students only - a continuing student who fails two blocks in a row is
    advised to re-take, not withdraw."""
    return calc.start_semester(row.get("COMMENCEMENT_PERIOD")) == base

# Target sessions the page offers, in cycle order. Grant's calculator has
# offering patterns for 26 AUT + 25 SUM; every other target runs the v2
# rule-tree with the cohort clock advanced to that session.
PLANNING_SESSIONS = rs.NAMED_TARGETS
DEFAULT_PLANNING_SESSION = rs.DEFAULT_TARGET

_SRC_CALC = "Grant calculator"
_SRC_CALC_CE = "Grant calculator + CE 30cp cap"
_SRC_POSITIONAL = "position-based (fail pattern not in calculator)"
_SRC_V2 = "v2 rule-tree ({})"
_SRC_EXCLUDED = "standing: Exclusion (no advice)"


def _passed_count(row: pd.Series, n_positions: int) -> int:
    return sum(
        str(row.get(f"Subject {p} Status", "")).strip().endswith("Completed")
        for p in range(1, n_positions + 1)
    )


# Electives are not offered in Blocks 1 & 2 (Josiah 2026-09-02) - only 3 & 4.
_ELECTIVE_BLOCKS = (2, 3)


def _electives_to_b34(blocks: list[str]) -> list[str]:
    """Move any elective sitting in Block 1/2 to an empty Block 3/4; if there's
    no room it is dropped (and surfaces in "still to pass")."""
    for i in (0, 1):
        if blocks[i] == "+1 elective":
            blocks[i] = ""
            for j in _ELECTIVE_BLOCKS:
                if not blocks[j]:
                    blocks[j] = "+1 elective"
                    break
    return blocks


def _positional_fallback(row: pd.Series, program: str, is_nursing: bool, session: str) -> tuple[list[str], str]:
    """Advice for a fail pattern Grant's calculator has no row for.

    Diploma: each outstanding subject goes in the block it runs in (position P
    -> block ``((P - 1) % 4) + 1``); a block clash is won by the cohort (higher)
    position when the student has passed >= 2 subjects, else by the lower
    (restart). Nursing: the 8 subjects run strictly in sequence, so the first
    four outstanding ones fill Blocks 1-4 in number order. Electives fill empty
    Blocks 3 & 4 only. Prep 1 before prep 2.
    """
    prog_ref = calc._ref().get(program, {})
    subj = calc.subjects_for(program, session)
    n_pos = 8 if is_nursing else 6

    out_positions = [
        p for p in range(1, n_pos + 1)
        if calc._is_outstanding(row.get(f"Subject {p} Status"))
    ]
    blocks = ["", "", "", ""]
    if is_nursing:
        for i, p in enumerate(out_positions[:4]):
            blocks[i] = subj.get(str(p), "")
    else:
        cohort = _passed_count(row, n_pos) >= 2
        for b in range(4):
            contenders = sorted((p for p in out_positions if (p - 1) % 4 == b), reverse=cohort)
            if contenders:
                blocks[b] = subj.get(str(contenders[0]), "")

    elec_need = calc._elective_count(row)
    placed = 0
    for i in _ELECTIVE_BLOCKS:
        if not blocks[i] and placed < elec_need:
            blocks[i] = "+1 elective"
            placed += 1

    prep_pick = ""
    if not is_nursing:
        preps = [
            prog_ref.get(k) for slot, k in (("Prep 1 Status", "prep1"), ("Prep 2 Status", "prep2"))
            if calc._is_outstanding(row.get(slot))
        ]
        if preps:
            prep_pick = preps[0]
    return blocks, prep_pick


CE_CAP_CP = 30  # Conditional Enrolment credit-point cap
# Conditional Enrolment in Summer: one subject - a modular subject or elective,
# never two. WSU caps it at 10cp in Summer with no rule waiver to go over. The
# 15cp prep is allowed only when it's the last thing they owe (Josiah,
# 2026-12-04; it counted as the one subject from 2026-11-03).
CE_SUMMER_SUBJECTS = 1
SUMMER_CAP_CP = 25  # most a student can take across Summer (SU1 + SU2 + prep)
# Up to this needs no approval (two program subjects). A prep + one subject or
# elective is over it, so the PC approves it - no rule waiver (Despina, 2026-11-01).
SUMMER_NO_APPROVAL_CP = 20
# Rounds 2-3 (Josiah, 2026-11-20): Round 2 advises up to two block subjects and
# Round 3 adds the prep on top, up to 35cp. Over SUMMER_CAP_CP needs a rule
# waiver (not the PC files); 21-25cp stays a PC approval. Round 1 keeps 25cp.
SUMMER_WAIVER_CAP_CP = 35
_CP_MODULAR = 10
_CP_PREP = 15


def _split_prep(prep_pick: str) -> list[str]:
    """``"GEDU0016 and GEDU0017"`` -> ``["GEDU0016", "GEDU0017"]``."""
    if not prep_pick or prep_pick == calc.NO_REGISTRATION:
        return []
    return [p.strip() for p in prep_pick.replace(" and ", ",").split(",") if p.strip()]


def _preps_in_progress(row: pd.Series, program: str) -> list[str]:
    """The program's prep codes the student is enrolled in right now (a
    ``Prep N Status`` of ``"… Currently Registered"``)."""
    ref = calc._ref().get(program, {})
    return [
        ref[key] for slot, key in (("Prep 1 Status", "prep1"), ("Prep 2 Status", "prep2"))
        if ref.get(key) and "Currently Registered" in str(row.get(slot) or "")
    ]


def _ce_fill(
    positioned: list[str], prep_pick: str, elec_need: int, cp_start: int = 0
) -> tuple[list[str], list[str], str, str, int]:
    """Conditional Enrolment: fill the 30cp cap in order **modular subjects ->
    electives -> prep** (Josiah 2026-09-02). Modular = elective = 10cp, prep =
    15cp. Modular picks keep their block position; anything over the cap is
    deferred / sent to Summer. ``cp_start`` is credit already used this
    session outside the picks (a prep the student is enrolled in now).

    Returns ``(blocks, modular_deferred, prep_now, prep_summer, electives_now)``.
    """
    cp = cp_start
    blocks = ["" for _ in positioned]
    modular_deferred: list[str] = []
    for i, b in enumerate(positioned):
        if b and b != "+1 elective":
            if cp + _CP_MODULAR <= CE_CAP_CP:
                blocks[i] = b
                cp += _CP_MODULAR
            else:
                modular_deferred.append(b)

    electives_now = 0
    for i in _ELECTIVE_BLOCKS:  # electives only in Blocks 3 & 4
        if not blocks[i] and electives_now < elec_need and cp + _CP_MODULAR <= CE_CAP_CP:
            blocks[i] = "+1 elective"
            cp += _CP_MODULAR
            electives_now += 1

    prep_now: list[str] = []
    prep_summer: list[str] = []
    for pc in _split_prep(prep_pick):
        if cp + _CP_PREP <= CE_CAP_CP:
            prep_now.append(pc)
            cp += _CP_PREP
        else:
            prep_summer.append(pc)

    return blocks, modular_deferred, " and ".join(prep_now), " and ".join(prep_summer), electives_now


def _is_owed(row: pd.Series, program: str, code: str, session: str) -> bool:
    """Is ``code`` a subject / prep this student still needs to pass?"""
    ref = calc._ref().get(program, {})
    for pos, c in calc.subjects_for(program, session).items():
        if c == code:
            return calc._is_outstanding(row.get(f"Subject {pos} Status"))
    if code == ref.get("prep1"):
        return calc._is_outstanding(row.get("Prep 1 Status"))
    if code == ref.get("prep2"):
        return calc._is_outstanding(row.get("Prep 2 Status"))
    return False


_SRC_SUMMER = "Summer"
GREY_MARK = "~"  # advice-cell prefix -> styled grey (for reference, not registered now)
_GREY = GREY_MARK


def strip_grey(df: pd.DataFrame) -> pd.DataFrame:
    """A display copy with the grey marker turned into ``(brackets)``."""
    return df.replace(r"^~(.+)$", r"(\1)", regex=True)


def _grey_cell(value) -> str:
    """Mark one advice cell for-reference-only. Idempotent; leaves a blank and
    the "no registration needed" sentinel alone - neither is a pick to action."""
    text = "" if pd.isna(value) else str(value).strip()
    if not text or text.startswith(GREY_MARK) or text == calc.NO_REGISTRATION:
        return text
    return GREY_MARK + text


def _normalize_summer_offering(summer) -> dict | None:
    """A Summer offering as ``{code: {"blocks": {block: campuses}, "campuses": set}}``,
    or None.

    ``blocks`` maps each Summer block the subject runs in (``"SU1"`` / ``"SU2"``,
    or ``""`` when the list names none) to the campuses it runs at in that
    block, so a subject can run in both blocks with different campuses;
    ``campuses`` is their union. Accepts the dict from
    :func:`read_summer_offering_campus`, an older ``{code: {"campuses",
    "block"}}`` or ``{code: campuses}`` dict, a plain set of codes (all
    campuses, no block), or ``None`` (no list uploaded).
    """
    if summer is None:
        return None
    items = summer.items() if isinstance(summer, dict) else ((c, None) for c in summer)
    norm = {}
    for code, v in items:
        if isinstance(v, dict) and "blocks" in v:
            blocks = {b: set(c or KNOWN_CAMPUSES) for b, c in v["blocks"].items()}
        elif isinstance(v, dict):
            blocks = {v.get("block", ""): set(v.get("campuses") or KNOWN_CAMPUSES)}
        else:
            blocks = {"": set(v) if v else set(KNOWN_CAMPUSES)}
        norm[code] = {"blocks": blocks, "campuses": set().union(*blocks.values())}
    return norm


def _pc_hold(plan: dict) -> list[str]:
    """What a Summer plan holds back for approval: everything but the (first)
    prep, when the whole Summer (SU1 + SU2 + prep) is over the no-approval
    limit - the PC's call up to ``SUMMER_CAP_CP``, a rule waiver above it.
    Empty if the plan needs no approval."""
    if plan["cp"] <= SUMMER_NO_APPROVAL_CP:
        return []
    return [*plan["prep"][1:], *plan["SU1"], *plan["SU2"], *plan[""]]


def _needs_waiver(plan: dict) -> bool:
    """Over the 25cp Summer limit: a rule waiver, not a PC approval."""
    return plan["cp"] > SUMMER_CAP_CP


def _summer_advice(
    out: dict, row: pd.Series, program: str, is_nursing: bool, session: str, outcome: str,
    summer_subjects=None, file_row: pd.Series | None = None, slot_map: dict | None = None,
    offerings: dict | None = None, allow_prep: bool = True,
    cp_cap: int = SUMMER_CAP_CP, prep_after: bool = False, ce_keep_subject: bool = False,
    smallest: bool = True,
) -> dict:
    """Summer advice.

    ``cp_cap`` is the Summer limit (Round 3: ``SUMMER_WAIVER_CAP_CP``). One
    prep is placed first; a second owed prep only when no block subject is
    advised beside it. ``prep_after`` (Round 2): no prep is advised, but if
    the block subjects only bring the finish forward with the prep added in
    Round 3, they're still advised and ``plan["prep_needed"]`` names that prep.

    Only given when Summer **materially helps**: students move to the
    University at the end of a semester, so Summer is advised only if it brings
    that transition forward - they finish in Summer, or their completion lands
    a semester earlier (:func:`_summer_helps`). Otherwise the row gets no
    Summer advice: the subjects are greyed and the reason says why. Subjects
    the student is enrolled in now count as passed (``row`` / ``file_row``
    come from :func:`_assume_enrolled_pass`). ``row`` is in this session's
    position order, ``file_row`` in the file's own; ``out["_summer"]`` carries
    the plan for :func:`summer_early_advice`.

    Preps always run in Summer (diplomas only); every other subject runs only if
    it's on the uploaded offering list, **at the student's campus**, and is
    placed in a Summer block (SU1 / SU2) the list runs it in there - at most one
    subject per Summer block. An outstanding elective takes a block the subjects
    leave free. The picks register as many subjects as the blocks
    (and the cap) allow, so a subject that runs in both blocks takes whichever
    one the others leave free. A subject that's offered but can't fit, or that
    isn't offered at their campus, is greyed for reference (take next Autumn). With no list uploaded, only prep + Subjects 1 & 2 are
    assumed to run. Everyone is held to the Summer limit (``SUMMER_CAP_CP``,
    25cp - tighter than the Conditional Enrolment 30cp cap). A plan over
    ``SUMMER_NO_APPROVAL_CP`` needs the PC's approval: the prep goes ahead and
    the rest is greyed until they reply (:func:`_pc_hold`). A subject that
    only runs at another campus goes in ``plan["other_campus"]``: that needs a
    rule waiver. Conditional Enrolment gets ``CE_SUMMER_SUBJECTS``: a block
    subject or elective, or the prep only when it's the last thing they owe. ``allow_prep`` off (Round 2)
    leaves preps out of the picks; what's owed is still in ``plan["prep_owed"]``.
    ``smallest`` off keeps the full picks, as the rounds before 2026-12-04 did
    (Round 3 uses it to work out what Round 2 told the student).
    """
    offering = _normalize_summer_offering(summer_subjects)
    assumed = offering is None
    campus = "" if pd.isna(row.get("CAMP_CODE")) else str(row.get("CAMP_CODE")).strip()
    prog_ref = calc._ref().get(program, {})
    subj = calc.subjects_for(program, session)
    capped = outcome in v2.STANDING_MAX_BLOCKS

    def offered_blocks(pos: int) -> list[str]:
        """The Summer blocks the subject at ``pos`` runs in at this student's
        campus, SU1 first (``[""]`` if the list names no block; ``[]`` if not
        offered). With no list uploaded, fall back to 'Subjects 1 & 2 run'."""
        code = subj.get(str(pos))
        if not code:
            return []
        if offering is None:
            return [""] if pos in (1, 2) else []
        entry = offering.get(code)
        if not entry:
            return []
        return sorted(b for b, camps in entry["blocks"].items() if campus in camps)

    # a prep first (always runs in Summer, diplomas only); a second owed prep
    # waits until we know no block subject goes beside it
    prep_avail = [prog_ref[key] for slot, key in (("Prep 1 Status", "prep1"), ("Prep 2 Status", "prep2"))
                  if allow_prep and not is_nursing and prog_ref.get(key)
                  and calc._is_outstanding(row.get(slot))]
    # Conditional Enrolment: the 15cp prep is over their 10cp Summer limit, so
    # it's allowed only when it's the last thing they owe (Josiah, 2026-12-04).
    # Otherwise their one Summer subject is a block subject or elective and the
    # prep waits for Autumn.
    if capped and prep_avail and not (
            len(prep_avail) == 1
            and not any(subj.get(str(p)) and calc._is_outstanding(row.get(f"Subject {p} Status"))
                        for p in range(1, 9))
            and (program in v2.NO_ELECTIVE_PROGRAMS or not calc._elective_count(row))):
        prep_avail = []
    prep_now, cp = [], 0
    if prep_avail and _CP_PREP <= cp_cap:
        prep_now.append(prep_avail[0])
        cp += _CP_PREP

    blocks = ["", "", "", ""]
    grey = [False, False, False, False]
    btag = ["", "", "", ""]
    deferred = [False, False, False, False]  # greyed because offered but Summer block full / cap
    register: list[str] = []
    # per pattern block: the outstanding positions, and every (code, Summer
    # block) it could register as, in preference order
    cands_by: list[list[int]] = []
    options: list[list[tuple[str, str]]] = []
    for bi in range(4):
        cands = [
            p for p in (bi + 1, bi + 5)
            if subj.get(str(p)) and calc._is_outstanding(row.get(f"Subject {p} Status"))
        ]
        cands_by.append(cands)
        options.append([(subj[str(p)], blk) for p in cands for blk in offered_blocks(p)])
    def pick(room: int) -> list[int]:
        """Try every combination (at most 5^4): register as many subjects as
        fit - at most one per Summer block, ``room`` in all - and among equals
        fill the earliest pattern blocks, then take each one's first choice
        (SU1 before SU2). Returns the option index per pattern block."""
        best_key, choice = None, [len(o) for o in options]
        for combo in itertools.product(*[range(len(o) + 1) for o in options]):
            picked = [options[bi][c] for bi, c in enumerate(combo) if c < len(options[bi])]
            named = [blk for _, blk in picked if blk]
            if len(picked) > room or len(named) != len(set(named)):
                continue
            key = (-len(picked), tuple(c >= len(o) for c, o in zip(combo, options)), combo)
            if best_key is None or key < best_key:
                best_key, choice = key, list(combo)
        return choice

    room = (cp_cap - cp) // _CP_MODULAR
    if capped:
        room = min(room, CE_SUMMER_SUBJECTS - len(prep_now))
    choice = pick(room)
    for bi, cands in enumerate(cands_by):
        if not cands:
            continue
        if choice[bi] < len(options[bi]):
            code, blk = options[bi][choice[bi]]
            blocks[bi] = code
            btag[bi] = blk
            register.append(code)
            cp += _CP_MODULAR
        else:
            blocks[bi] = subj[str(cands[0])]
            grey[bi] = True
            deferred[bi] = bool(options[bi])  # runs at their campus, just can't fit now

    # Outstanding electives go in a Summer block the subjects left free, within
    # the cap - shown in an empty advice column (latest first), e.g.
    # "+1 elective (SU2)". Not with the assumed offering: no blocks are known.
    elec_need = 0 if program in v2.NO_ELECTIVE_PROGRAMS else calc._elective_count(row)
    elec_blocks: list[str] = []
    if not assumed:
        used = {t for t, g in zip(btag, grey) if t and not g}
        free = [b for b in EARLY_CATCHUP_COLS if b not in used]
        elec_room = (cp_cap - cp) // _CP_MODULAR
        if capped:
            elec_room = min(elec_room, CE_SUMMER_SUBJECTS - len(prep_now) - len(register))
        elec_blocks = free[:max(0, min(elec_need, len(free), elec_room))]
        cp += _CP_MODULAR * len(elec_blocks)
    # the second prep: only when no block subject is advised beside the first
    if len(prep_avail) > 1 and not register and not elec_blocks and not capped \
            and cp + _CP_PREP <= cp_cap:
        prep_now.append(prep_avail[1])
        cp += _CP_PREP
    prep_owed = [] if is_nursing else [
        prog_ref[key] for slot, key in (("Prep 1 Status", "prep1"), ("Prep 2 Status", "prep2"))
        if prog_ref.get(key) and calc._is_outstanding(row.get(slot))
    ]

    def tally():
        """What the current picks leave: ``(still, elec_left, greyed, work)``."""
        scheduled = set(prep_now) | set(register)
        # outstanding items with no block shown at all (a lost 1-vs-5 clash, a
        # second prep) -> next Autumn
        still: list[str] = []
        for pos in range(1, 9):
            code = subj.get(str(pos))
            if code and calc._is_outstanding(row.get(f"Subject {pos} Status")) \
                    and code not in scheduled and code not in blocks:
                still.append(code)
        still += [code for code in prep_owed if code not in scheduled]
        elec_left = elec_need - len(elec_blocks)
        if elec_left:
            still.append(f"+{elec_left} elective")
        greyed = [b for b, g in zip(blocks, grey) if g]
        # what's left after this Summer
        work = len(greyed) + sum(1 for s in still if not s.startswith("+")) + elec_left
        return still, elec_left, greyed, work

    still, elec_left, greyed, work = tally()
    core_owed = [
        subj[str(pos)] for pos in range(1, 9)
        if subj.get(str(pos)) and calc._is_outstanding(row.get(f"Subject {pos} Status"))
    ]
    owed = [*prep_owed, *core_owed] + ([f"+{elec_need} elective"] if elec_need else [])

    # Does Summer bring their transition to the University forward?
    summer_items = bool(prep_now or register or elec_blocks)
    fr = file_row if file_row is not None else row
    owed_n = len(owed) - (1 if elec_need else 0) + elec_need
    helps = _summer_helps(
        fr, program, session, capped, slot_map or {}, offerings or {}, register, prep_now,
        len(elec_blocks), left=work, owed_n=owed_n,
    ) if summer_items else None
    # The smallest plan that gets the earliest finish: the picks above fill
    # every Summer block they can, so try each smaller plan and drop what
    # doesn't move the finish (Josiah, 2026-12-04: a prep that alone brings the
    # finish forward is advised alone, not on top of the Round 2 block
    # subjects). A smaller plan can even finish earlier than the full one, or
    # help where the full one doesn't, so every smaller plan is tried. Among
    # plans with the earliest finish: fewest items, then one with the prep
    # (the prep round), then the fewest CP, then the earliest picks.
    not_needed: list[str] = []

    def item_cp(it) -> int:
        return _CP_PREP if it[0] == "prep" else _CP_MODULAR

    def shrink(extra: list[str]) -> bool:
        """Swap the picks for the smallest plan with the earliest finish, with
        ``extra`` (a Round 3 prep, in Round 2) always counted. True if a
        smaller plan was taken."""
        nonlocal helps, cp, still, elec_left, greyed, work
        items = ([("prep", p) for p in prep_now]
                 + [("block", bi) for bi in range(4) if blocks[bi] and not grey[bi]]
                 + [("elec", blk) for blk in elec_blocks])
        found = []
        for k in range(1, len(items)):
            for combo in sorted(itertools.combinations(items, k),
                                key=lambda c: (not any(t == "prep" for t, _ in c),
                                               sum(map(item_cp, c)))):
                h = _summer_helps(
                    fr, program, session, capped, slot_map or {}, offerings or {},
                    [blocks[v] for t, v in combo if t == "block"],
                    [*(v for t, v in combo if t == "prep"), *extra],
                    sum(1 for t, _ in combo if t == "elec"),
                    left=owed_n - k - len(extra), owed_n=owed_n, o_without=helps["o_without"],
                )
                if h["material"]:
                    found.append((_term_ord(h["with"]), combo, h))
        if not found:
            return False
        best = min(o for o, _, _ in found)
        if helps["material"] and _term_ord(helps["with"]) < best:
            return False  # only the full plan gets the earliest finish
        _, combo, helps = next(f for f in found if f[0] == best)  # first = smallest, preferred
        for kind, v in items:
            if (kind, v) in combo:
                continue
            if kind == "prep":
                prep_now.remove(v)
                not_needed.append(v)
                cp -= _CP_PREP
            elif kind == "block":
                register.remove(blocks[v])
                not_needed.append(blocks[v])
                grey[v] = deferred[v] = True
                cp -= _CP_MODULAR
            else:
                elec_blocks.remove(v)
                cp -= _CP_MODULAR
        n_drop_elec = sum(1 for t, _ in items if t == "elec") - len(elec_blocks)
        if n_drop_elec:
            not_needed.append(f"+{n_drop_elec} elective")
        still, elec_left, greyed, work = tally()
        work -= len(extra)
        return True

    if smallest and helps and work:
        shrink([])
    # Round 2: block subjects that only bring the finish forward once Round 3
    # adds the prep (up to SUMMER_WAIVER_CAP_CP) are still advised, with a note
    prep_needed = ""
    if prep_after and helps and not helps["material"] and prep_owed and not capped \
            and (register or elec_blocks) \
            and cp + _CP_PREP <= SUMMER_WAIVER_CAP_CP:
        with_prep = _summer_helps(
            fr, program, session, capped, slot_map or {}, offerings or {}, register,
            [prep_owed[0]], len(elec_blocks), left=work - 1, owed_n=owed_n,
            o_without=helps["o_without"],
        )
        if with_prep["material"]:
            helps, prep_needed, work = with_prep, prep_owed[0], work - 1
            if smallest and work:
                shrink([prep_needed])

    empty_cols = sorted(i for i in range(3, -1, -1) if not blocks[i])[-len(elec_blocks):] \
        if elec_blocks else []
    # split the greyed reference subjects: some run in Summer but couldn't fit
    # (their block/cap is full), the rest simply aren't offered at their campus;
    # the ones dropped as not needed are said separately
    deferred_full = [b for b, g, d in zip(blocks, grey, deferred) if g and d and b not in not_needed]
    not_offered = [b for b, g, d in zip(blocks, grey, deferred) if g and not d]
    # not at their campus but running elsewhere: a campus rule waiver, not a PC call
    other_campus = {
        c: sorted(offering[c]["campuses"] - {campus}) for c in not_offered
        if offering and c in offering and offering[c]["campuses"] - {campus}
    }
    plan = {"helps": bool(helps and helps["material"]), "not_needed": not_needed,
            "finishes": work == 0, "prep_needed": prep_needed,
            "without": helps["without"] if helps else "", "with": helps["with"] if helps else "",
            "SU1": [], "SU2": [], "": [], "prep": list(prep_now), "prep_owed": list(prep_owed),
            "owed": owed, "cp": cp, "other_campus": other_campus, "alt": ""}

    # Conditional Enrolment took the prep as its one subject: offer their best
    # subject (or an elective) instead, with when they'd finish. If the prep
    # doesn't bring their finish forward but a subject would, swap the two.
    # In Round 3 (``ce_keep_subject``) the Round 2 subject stands whenever it
    # brings the finish forward, so Round 3 never contradicts Round 2 (Josiah,
    # 2026-11-20) - the prep becomes the "or instead".
    if capped and prep_now:
        if allow_prep and (ce_keep_subject or not plan["helps"]):
            swapped = _summer_advice(out, row, program, is_nursing, session, outcome, summer_subjects,
                                     file_row, slot_map, offerings, allow_prep=False, cp_cap=cp_cap,
                                     smallest=smallest)
            if swapped["_summer"]["helps"]:
                prep_txt = " and ".join(prep_now)
                swapped["_summer"]["alt"] = (
                    f"{prep_txt} - finish ~{plan['with']}" if plan["helps"]
                    else f"{prep_txt} - doesn't bring their finish forward")
                swapped[REASON_COL] += (f" | Conditional Enrolment: one Summer subject - or instead "
                                        f"{swapped['_summer']['alt']}")
                return swapped
        alt_choice = pick(CE_SUMMER_SUBJECTS)
        alt = next((options[bi][c] for bi, c in enumerate(alt_choice) if c < len(options[bi])), None)
        alt_codes, alt_elec, alt_item = [], 0, ""
        if alt:
            alt_codes, alt_item = [alt[0]], f"{alt[0]} ({alt[1]})" if alt[1] else alt[0]
        elif elec_need and not assumed:
            alt_elec, alt_item = 1, f"{_ELECTIVE} ({next(iter(EARLY_CATCHUP_COLS))})"
        if alt_item:
            ah = _summer_helps(fr, program, session, capped, slot_map or {}, offerings or {},
                               alt_codes, [], alt_elec, left=work, owed_n=owed_n)
            plan["alt"] = f"{alt_item} - finish ~{ah['with']}"
    for i, b in enumerate(blocks):
        if b and not grey[i]:
            plan[btag[i]].append(b)
    for blk in elec_blocks:
        plan[blk].append(_ELECTIVE)
    out["_summer"] = plan
    src = _SRC_SUMMER + (" (assumed offering)" if assumed else " (uploaded offering)")

    if summer_items and not plan["helps"]:
        # Summer wouldn't move their transition: no Summer advice, everything
        # they owe is for next Autumn.
        out[ADVICE_COLS[0]] = ""
        for col, val in zip(ADVICE_COLS[1:], blocks):
            out[col] = _GREY + val if val else ""
        nxt = [*prep_now, *(b for b in blocks if b), *(x for x in still if not x.startswith("+"))]
        if elec_need:
            nxt.append(f"+{elec_need} elective")
        out[COMPLETION_COL] = f"{helps['without']} (est.)"
        out[REASON_COL] = (
            f"No Summer advice - Summer doesn't bring their transition forward "
            f"(finish ~{helps['without']} either way) | Next Autumn: " + ", ".join(nxt)
        )
        out[SOURCE_COL] = src + " - no benefit, not advised"
        return out

    held = _pc_hold(plan)
    hold_mark = _GREY if held else ""
    out[ADVICE_COLS[0]] = " and ".join(prep_now)
    for col, val, g, tag in zip(ADVICE_COLS[1:], blocks, grey, btag):
        if not val:
            out[col] = ""
        elif g:
            out[col] = _GREY + val
        else:
            out[col] = hold_mark + (f"{val} ({tag})" if tag else val)
    for i, blk in zip(empty_cols, elec_blocks):
        out[ADVICE_COLS[i + 1]] = f"{hold_mark}{_ELECTIVE} ({blk})"

    # registered subjects with their Summer block, in SU1-then-SU2 order
    reg_by_block = [(btag[i], b) for i, b in enumerate(blocks) if b and not grey[i]]
    reg_by_block += [(blk, _ELECTIVE) for blk in elec_blocks]
    reg_display = [f"{code} ({blk})" if blk else code
                   for blk, code in sorted(reg_by_block, key=lambda x: x[0])]

    bits = []
    if helps:
        bits.append(f"Finishes this Summer instead of ~{helps['without']}" if work == 0 else
                    f"Summer brings their transition forward: ~{helps['without']} -> ~{helps['with']}")
    if prep_needed:
        bits.append(f"Finish depends on adding {prep_needed} in Round 3 (after Spring results)")
    if prep_now:
        bits.append("Prep: " + " and ".join(prep_now))
    if reg_display:
        approver = "a rule waiver" if _needs_waiver(plan) else "PC approval"
        bits.append((f"Awaiting {approver} ({cp}cp) - don't register yet: " if held
                     else "Register: ") + ", ".join(reg_display))
    if plan["alt"]:
        bits.append(f"Conditional Enrolment: one Summer subject - or instead {plan['alt']}")
    if not summer_items:
        bits.append(f"Nothing confirmed for this student runs in {session}")
    if deferred_full:
        bits.append(("Conditional Enrolment: one Summer subject only - take later: " if capped
                     else "Runs in Summer but only one subject per block fits - take later: ")
                    + ", ".join(deferred_full))
    if not_needed:
        bits.append("Not needed in Summer - the rest of the plan gets the same finish; "
                    "take next Autumn: " + ", ".join(not_needed))
    if not_offered:
        bits.append("Grey = not offered in Summer at their campus - take next Autumn: "
                    + ", ".join(not_offered))
    for code, camps in other_campus.items():
        bits.append(f"{code} runs at {', '.join(camps)} - campus rule waiver needed")
    if assumed and (greyed or register):
        bits.append("ASSUMED: only prep + Subjects 1 & 2 run in Summer - upload the Summer offering list for real advice")
    if still:
        bits.append(f"Also still to pass: " + ", ".join(still))

    if helps:
        out[COMPLETION_COL] = f"{helps['with']} (est.)"
    elif work:
        # nothing runs for them this Summer: rough estimate from next Autumn at
        # 4 (3 for CE) a session
        est = rs.advance(session, min(8, -(-work // (3 if capped else 4))))
        out[COMPLETION_COL] = f"{est} (est.)"
        bits.append(f"Earliest completion ~{est}")

    out[REASON_COL] = " | ".join(bits)
    out[SOURCE_COL] = src + f" + Summer {cp_cap}cp cap"
    return out


# --------------------------------------------------------------------------- #
# Does Summer help? - the transition test                                       #
# --------------------------------------------------------------------------- #
# Students move to the University at the end of a semester, so Summer only
# matters if it moves that point earlier. Completion is worked out by the normal
# Autumn engine, run on the 26 AUT offering as a stand-in for the Autumn after
# the Summer (Josiah, 2026-09-30: "assume AUT 26 runs into AUT 27").
_STAND_IN_AUTUMN = "26 AUT"
_TERMS = ("AUT", "SPR", "SUM")


def _term_ord(label) -> int | None:
    """``"2026 SPR"`` / ``"27 AUT (est.)"`` -> a sortable number (AUT < SPR <
    SUM within a year), or None if the text has no session in it."""
    m = re.search(r"(\d{2,4})\s*(AUT|SPR|SUM)", str(label or ""))
    return None if not m else (int(m.group(1)) % 100) * 3 + _TERMS.index(m.group(2))


def _ord_label(o: int) -> str:
    return f"{o // 3:02d} {_TERMS[o % 3]}"


def _file_slot(program: str, code: str, slot_map: dict) -> str | None:
    """The file's ``Subject N Status`` column that holds ``code`` for this
    program (the inverse of :func:`calc.remap_statuses`)."""
    file_slots = next(
        (slots for key, slots in slot_map.items() if str(key).split(".")[0] == program), {}
    )
    for label, c in file_slots.items():
        if c == code and label.startswith("Subject "):
            return label
    for pos, c in calc._ref().get(program, {}).get("subjects", {}).items():
        if c == code:
            return f"Subject {pos} Status"
    return None


def _assume_enrolled_pass(row: pd.Series, program: str, session: str, slot_map: dict,
                          blocks: bool = True) -> pd.Series:
    """Copy of ``row`` with everything the student is enrolled in now marked
    passed: a "Currently Registered" status, a program subject or prep
    registered in Blocks 3-4, and electives registered there (taken off
    ``Electives Needed``). Summer is judged on that basis (Josiah, 2026-09-30).
    ``blocks`` off (Rounds 2-3, after SB4 results) takes Blocks 3-4 as the
    file has them: a result stands (a fail isn't assumed passed), and only a
    subject with no result yet - still registered, grade not released -
    counts as in progress (Matt McDonald's 22243025, 20 Nov 2026: an SB4
    elective with no grade left her owing an elective she's sitting)."""
    out = row.copy()
    for col in [*(f"Subject {p} Status" for p in range(1, 9)), "Prep 1 Status", "Prep 2 Status"]:
        v = out.get(col)
        if isinstance(v, str) and "Currently Registered" in v:
            out[col] = v.replace("Currently Registered", "Completed")
    pending_only = not blocks
    ref = calc._ref().get(program, {})
    prep_slot = {ref.get("prep1"): "Prep 1 Status", ref.get("prep2"): "Prep 2 Status"}
    for code in _block_codes_in_progress(row, pending_only):
        slot = prep_slot.get(code) or _file_slot(program, code, slot_map)
        if slot:
            out[slot] = f"{code} Completed"
    if program not in v2.NO_ELECTIVE_PROGRAMS:
        taking = _electives_in_progress(row, program, session, pending_only)
        if taking:
            out["Electives Needed"] = max(0, calc._elective_count(row) - taking)
    return out


def _mark_passed(row: pd.Series, program: str, slot_map: dict, codes, preps, electives: int) -> pd.Series:
    """Copy of ``row`` (file order) with the Summer picks marked passed."""
    out = row.copy()
    for code in codes:
        slot = _file_slot(program, code, slot_map)
        if slot:
            out[slot] = f"{code} Completed"
    ref = calc._ref().get(program, {})
    for slot, key in (("Prep 1 Status", "prep1"), ("Prep 2 Status", "prep2")):
        if ref.get(key) and ref[key] in preps:
            out[slot] = f"{ref[key]} Completed"
    if electives:
        out["Electives Needed"] = max(0, calc._elective_count(row) - electives)
    return out


def _sb4_pick(row: pd.Series, adj: pd.Series, program: str, session: str,
              slot_map: dict, outcome: str) -> str:
    """What the student can still register in Block 4 of the Spring semester
    before this Summer: one subject, and only if Block 4 has no registration
    now (Summer advice goes out in SB3, while SB4 is still open). ``adj`` is
    the row with current enrolments passed (:func:`_assume_enrolled_pass`).

    An outstanding program subject that runs in Block 4 (pattern position 4 or
    8 in the Spring order) comes first - it's tied to that block - then an
    elective. Paused students and a Conditional Enrolment student already at
    the 30cp cap this semester get nothing. Returns a code, ``_ELECTIVE``, or ``""``."""
    if _registered_codes(row, 4) or is_paused(row.get(STUDY_PATH_COL)):
        return ""
    if outcome in v2.STANDING_MAX_BLOCKS:  # Conditional Enrolment: 30cp a semester
        cp = (_CP_MODULAR * (len(_enrolled_earlier_codes(row, 3)) + len(_registered_codes(row, 3)))
              + _CP_PREP * len(_preps_in_progress(row, program)))
        if cp + _CP_MODULAR > 30:
            return ""
    spring = f"{rs.parse_target(session)[0] % 100:02d} SPR"
    srow = calc.remap_statuses(adj, program, spring, slot_map)
    subj = calc.subjects_for(program, spring)
    not_offered = set(v2.load_offerings()["programs"].get(program, {}).get("not_offered_slots", []))
    for pos in (4, 8):
        code = subj.get(str(pos))
        slot = _file_slot(program, code, slot_map) if code else None
        if code and calc._is_outstanding(srow.get(f"Subject {pos} Status")) \
                and not (slot and int(slot.split()[1]) in not_offered):
            return code
    if program not in v2.NO_ELECTIVE_PROGRAMS and calc._elective_count(adj):
        return _ELECTIVE
    return ""


def _note_sb4(out: dict, sb4: str, spring: str) -> None:
    """Put the SB4 pick on a Summer advice row. If it clears everything they
    owe, they finish this Spring: no Summer advice at all."""
    plan = out["_summer"]
    plan["sb4"] = sb4
    if not plan["owed"]:
        plan["helps"] = False
        out[COMPLETION_COL] = f"{spring} (est.)"
        out[REASON_COL] = f"Register {sb4} in SB4 - finishes {spring}, no Summer needed"
        out[SOURCE_COL] = _SRC_SUMMER + " - SB4 finishes them"
    else:
        out[REASON_COL] = f"SB4 ({spring}): register {sb4} | {out[REASON_COL]}"


def _summer_helps(
    file_row: pd.Series, program: str, session: str, capped: bool, slot_map: dict,
    offerings: dict, codes, preps, electives: int, left: int, owed_n: int,
    o_without: int | None = None,
) -> dict:
    """Does taking ``codes`` / ``preps`` / ``electives`` this Summer bring the
    student's transition forward? ``left`` is what they'd still owe after it.

    Runs the Autumn engine (on the ``_STAND_IN_AUTUMN`` offering) without and
    with the Summer picks passed and compares completions. Where the engine
    gives no usable completion, falls back to a rough count: ``owed_n`` /
    ``left`` subjects at 4 a semester (3 for Conditional Enrolment). Returns
    ``{"material", "without", "with"}`` with real session labels, plus
    ``o_without`` - pass it back in to skip re-running the engine without
    Summer when testing several plans for one student.
    """
    def engine(r) -> int | None:
        return _term_ord(advise_student_merged(r, slot_map, offerings, _STAND_IN_AUTUMN)[COMPLETION_COL])

    floor = _term_ord(_STAND_IN_AUTUMN)
    if o_without is None:
        o_without = engine(file_row)
    raw_without = o_without  # the engine's own answer, before any fallback
    o_with = engine(_mark_passed(file_row, program, slot_map, codes, preps, electives)) if left else None
    if o_without is None or o_without < floor or (left and (o_with is None or o_with < floor)):
        load = 3 if capped else 4
        o_without = _term_ord(rs.advance(_STAND_IN_AUTUMN, max(0, -(-owed_n // load) - 1)))
        o_with = _term_ord(rs.advance(_STAND_IN_AUTUMN, -(-left // load) - 1)) if left else None
    # engine labels are relative to the stand-in Autumn; shift them to the
    # Autumn straight after this Summer
    shift = 3 * ((rs.parse_target(session)[0] % 100 + 1) - floor // 3)
    return {
        "material": left == 0 or o_with < o_without,
        "without": _ord_label(o_without + shift),
        "with": _ord_label(o_with + shift) if left else rs.advance(session, 0),
        "o_without": raw_without,
    }


# Summer advice goes out in three rounds, one per set of coaching templates
# (2026 SB4 to Summer Re-Registration Templates; meeting 2026-11-16):
#   Round 1 - mid-SB3, early and broad, on the latest extract. Current
#             enrolments count as passed and a free SB4 slot as used. Who's
#             listed is judged on the whole Summer (SU1 + SU2); SU1 + prep are
#             advised, SU2 picks are shown as "after SB4 results".
#             Templates 1a (shortlist) and 1b (one GEDU subject left).
#   Round 2 - after SB4 results: actual results, no SB4 assumption. SU1 is
#             reconfirmed and SU2 advised, core subjects only - the Spring prep
#             result isn't in yet, so preps wait for Round 3. Students Summer
#             brings forward get template 2a; students who failed and need
#             Autumn get 2b (come back in Autumn).
#   Round 3 - after Spring results: the prep (GEDU0016 / GEDU0017) advice,
#             template 3a, laid over what the student has registered.
ROUND_1, ROUND_2, ROUND_3 = "R1", "R2", "R3"
SUMMER_ROUNDS = (ROUND_1, ROUND_2, ROUND_3)
ROUND_LABELS = {
    ROUND_1: "Round 1 — mid-SB3 early advice (templates 1a, 1b)",
    ROUND_2: "Round 2 — after SB4 results (templates 2a, 2b)",
    ROUND_3: "Round 3 — after Spring results (template 3a)",
}


def advise_student_merged(
    row: pd.Series, slot_map: dict, offerings: dict, session: str,
    summer_subjects: set[str] | None = None, summer_round: str = "",
    smallest: bool = True,
) -> dict:
    program = str(row["PROGRAM_CD"]).split(".")[0]
    outcome = str(row.get("Progression Outcome", "") or "").strip()

    is_nursing = program in calc.NURSING_PROGRAMS
    in_ref = bool(calc._ref().get(program, {}).get("subjects"))
    principle, template = calc.classify(row, is_nursing)
    # statuses in the position order the program runs in for this session
    srow = calc.remap_statuses(row, program, session, slot_map)

    out = {c: "" for c in ADVICE_COLS}
    out[COMPLETION_COL] = ""
    out[REASON_COL] = ""
    out[SOURCE_COL] = ""
    out[PRINCIPLE_COL] = principle
    out[TEMPLATE_COL] = template
    out[WITHDRAWAL_COL] = ""

    # 1. Exclusion -> no advice, whichever engine would have run.
    if outcome in v2.STANDING_NO_ADVICE:
        out[REASON_COL] = f"{outcome} - not eligible to re-register; refer to coach."
        out[SOURCE_COL] = _SRC_EXCLUDED
        return out

    # 1b. Summer target -> preps + whatever the Summer offering list says runs
    #     (or just Subjects 1 & 2 when no list has been uploaded).
    tgt = rs.parse_target(session)
    if tgt and tgt[1] == "SUM":
        post_sb4 = summer_round in (ROUND_2, ROUND_3)
        adj = _assume_enrolled_pass(row, program, session, slot_map, blocks=not post_sb4)
        # Before SB4 results, SB4 is still open: whatever the student can
        # register there counts as done before Summer is weighed.
        sb4 = "" if post_sb4 else _sb4_pick(row, adj, program, session, slot_map, outcome)
        if sb4:
            adj = _mark_passed(adj, program, slot_map, [] if sb4 == _ELECTIVE else [sb4], [],
                               1 if sb4 == _ELECTIVE else 0)
        # Round 2 advises block subjects only (the Spring prep result isn't in
        # yet), judged as if Round 3 adds the prep; Round 3 adds it on top, up
        # to SUMMER_WAIVER_CAP_CP. Round 1 keeps the 25cp limit.
        out = _summer_advice(out, calc.remap_statuses(adj, program, session, slot_map), program,
                             is_nursing, session, outcome, summer_subjects,
                             file_row=adj, slot_map=slot_map, offerings=offerings,
                             allow_prep=summer_round != ROUND_2,
                             cp_cap=SUMMER_WAIVER_CAP_CP if summer_round == ROUND_3 else SUMMER_CAP_CP,
                             prep_after=summer_round == ROUND_2,
                             ce_keep_subject=summer_round == ROUND_3, smallest=smallest)
        if sb4:
            _note_sb4(out, sb4, f"{tgt[0] % 100:02d} SPR")
        plan = out["_summer"]
        if summer_round == ROUND_1 and plan["helps"] and plan["SU2"]:
            out[REASON_COL] += (" | SU2 (" + ", ".join(plan["SU2"])
                                + "): don't register yet - confirmed in the SU2 round after SB4 results")
        return out

    # A part-way target ("26 AUT Block 3") uses the whole-session engines - the
    # picks are already locked to the block each subject runs in - and only
    # Blocks <from_block>..4 are actually registered now.
    base = rs.base_session(session)
    from_block = rs.target_block(session)

    # Mid-semester check (Stage 1): a *commencing* student with no pass in the
    # blocks run so far this session (see _early_block_flag). ADVISE WITHDRAWAL
    # -> no subject advice, just flag them for the coach. CHECK ENROLMENT /
    # AWAITING GRADE -> flagged, but the normal advice below still runs. A
    # continuing student who fails two blocks in a row is advised to re-take,
    # not withdraw.
    #
    # UPPAP (program 9034) is excluded: its pattern doesn't start at Block 1, so
    # "hasn't cleared Block 1/2" doesn't mean the same thing - those students are
    # not registered in Blocks 1/2 by design, not because they failed to.
    #
    # A paused (Deferred / Leave of Absence) student is never flagged
    # (coaching team, 2026-09-28): they have no Block 1-2 passes because they
    # stepped away, not because they failed. They fall through to the normal
    # (greyed, provisional) advice with a note for the coach.
    early_flag = (
        _early_block_flag(row, from_block)
        if program not in calc.UNSUPPORTED_PROGRAMS and _commenced_this_session(row, base)
        else ""
    )
    paused_no_withdraw = bool(early_flag) and is_paused(row.get(STUDY_PATH_COL))
    early_note = ""
    if paused_no_withdraw:
        early_flag = ""
    elif early_flag == _WITHDRAW_TEXT:
        _mark_earlier_blocks(out, row, from_block)
        failed = ", ".join(_failed_subjects(row, from_block))
        out[WITHDRAWAL_COL] = _WITHDRAW_TEXT
        out[REASON_COL] = (
            f"** {_WITHDRAW_TEXT} ** - commencing student, no pass in Block(s) "
            f"1-{from_block - 1} this session (failed: {failed}). Drop Block "
            f"{from_block}-4 registrations; restart next semester as a commencing student."
        )
        out[SOURCE_COL] = _SRC_WITHDRAW
        return out
    elif early_flag == _AWAITING_TEXT:
        early_note = _EARLY_FLAG_NOTES[_AWAITING_TEXT]
    elif early_flag == _CHECK_ENROL_TEXT:
        registered_later = any(
            _SUBJECT_CODE_RE.search(str(row.get(f"Block {b} code", "") or ""))
            for b in range(from_block, 5)
        )
        early_note = _EARLY_FLAG_NOTES["later" if registered_later else "nothing"]

    # 2. Grant's calculator - only for the sessions it has offering patterns for.
    if rs.uses_calculator(session):
        c = calc.advise_row(srow, base)
    else:
        c = {"ok": False, "miss": f"{session} not covered by the calculator"}

    carried = ""
    if c["ok"]:
        # 3a. Calculator answered. Keep its block positions; only cap the count.
        prep_pick = c[ADVICE_COLS[0]]
        prep_pick = "" if prep_pick == calc.NO_REGISTRATION else prep_pick
        positioned = ["" if c[col] == calc.NO_REGISTRATION else c[col] for col in ADVICE_COLS[1:]]
        completion = c[COMPLETION_COL]
        carried = c.get("carried_from", "")
        source_base = _SRC_CALC
    elif rs.uses_calculator(session) and in_ref:
        # 3b. Calculator covers this session but not this fail pattern - place
        #     each outstanding subject in its own block directly.
        positioned, prep_pick = _positional_fallback(srow, program, is_nursing, session)
        completion = ""
        source_base = _SRC_POSITIONAL
    else:
        # 4. Part-way target, program 9034, or program not in the reference
        #    data -> v2 rule-tree.
        adv = v2.advise_student(row, slot_map, offerings, target=session)
        out[ADVICE_COLS[0]] = adv.prep
        for col, val in zip(ADVICE_COLS[1:], adv.blocks):
            out[col] = val
        _mark_earlier_blocks(out, row, from_block)
        out[REASON_COL] = adv.reason
        if paused_no_withdraw:
            out[REASON_COL] += f" | {_PAUSED_NO_WITHDRAW_NOTE}"
        if early_note:
            out[WITHDRAWAL_COL] = early_flag
            out[REASON_COL] = f"{early_note} | {out[REASON_COL]}"
        out[SOURCE_COL] = _SRC_V2.format(c["miss"])
        return out

    capped = outcome in v2.STANDING_MAX_BLOCKS  # Conditional Enrolment
    elec_need = calc._elective_count(row)

    # One prep per Autumn / Spring semester (Josiah, 2026-09-30): the calculator
    # can pick both, so keep the first; the other is for a later session. Mid-
    # semester, a student already taking a prep ("Currently Registered") gets no
    # other prep this semester.
    prep_taking = _preps_in_progress(row, program) if from_block > 1 else []
    prep_pick = "" if prep_taking else (_split_prep(prep_pick) or [""])[0]
    # ...and for Conditional Enrolment that prep is part of this session's
    # load: it counts 15cp toward the cap, and isn't sent to Summer.
    prep_enrolled = prep_taking if capped else []

    # Mid-semester, Blocks 1..from_block-1 have already run: the cap counts what
    # the student was actually enrolled in there (10cp a subject, passed or
    # failed - coaching team, 2026-09-28), not the pattern's picks for those
    # blocks, and applies for the rest of this semester. The early picks are
    # kept out of the fill and put back afterwards, for the "still owes" text.
    early_cp = 0
    early_picks: list[str] = []
    if capped and from_block > 1:
        early_cp = _CP_MODULAR * len(_enrolled_earlier_codes(row, from_block))
        early_picks = [b if b != "+1 elective" else "" for b in positioned[:from_block - 1]]
        positioned = [""] * (from_block - 1) + list(positioned[from_block - 1:])
    session_cp = _CP_PREP * len(prep_enrolled) + early_cp  # already used this session

    if capped:
        kept, deferred, prep_now, prep_summer, elec_now = _ce_fill(
            positioned, prep_pick, elec_need, cp_start=session_cp)
        kept[:len(early_picks)] = early_picks
    else:
        kept, deferred = list(positioned), []
        prep_now, prep_summer = prep_pick, ""
        elec_now = kept.count("+1 elective")

    # electives are not offered in Blocks 1 & 2 (applies to Grant's picks too)
    kept = _electives_to_b34(kept)
    elec_now = kept.count("+1 elective")

    # Part-way target: only Blocks >= from_block are registered now. Force each
    # remaining block to hold its own outstanding subject (the calculator
    # sometimes leaves a backlog subject unplaced), then keep the earlier
    # blocks displayed - the subjects that belong there. For a Conditional
    # Enrolment student the 30cp cap still binds: the in-progress Blocks
    # 1..from_block-1 already eat into it, so only fill a remaining block that
    # _ce_fill left empty while there is room left (an overwrite of an existing
    # pick is credit-neutral). Anything skipped falls through to "still to pass".
    prog_subj = calc.subjects_for(program, session)
    # A subject already being taken in Blocks 1..from_block-1 this session is
    # never advised again in a later block (e.g. a transition session where the
    # same subject runs in two blocks).
    taking = _enrolled_earlier_blocks(row, from_block)
    in_progress: list[tuple[int, str]] = []
    if from_block > 1:
        cp_used = 0
        if capped:
            cp_used = session_cp + _CP_PREP * len(_split_prep(prep_now))
            cp_used += _CP_MODULAR * sum(1 for b in kept[from_block - 1:] if b)
        for bi in range(from_block - 1, 4):
            forced = next(
                (prog_subj[str(pos)] for pos in (bi + 1, bi + 5)
                 if prog_subj.get(str(pos))
                 and prog_subj[str(pos)] not in taking
                 and calc._is_outstanding(srow.get(f"Subject {pos} Status"))),
                None,
            )
            if forced is None:
                continue
            if capped and not kept[bi]:
                if cp_used + _CP_MODULAR > CE_CAP_CP:
                    continue  # cap reached - leave this block empty
                cp_used += _CP_MODULAR
            kept[bi] = forced
        for bi in range(from_block - 1, 4):
            if kept[bi] in taking:
                in_progress.append((taking[kept[bi]], kept[bi]))
                kept[bi] = ""
        # A remaining block left empty (its pattern subject is already being
        # taken) takes an elective the student still needs - electives already
        # taken in Blocks 1..from_block-1 this session count - within the cap.
        ref = calc._ref().get(program, {})
        own_codes = set(prog_subj.values()) | {ref.get("prep1"), ref.get("prep2")}
        elec_want = (elec_need - kept.count("+1 elective")
                     - sum(1 for c in _enrolled_earlier_codes(row, from_block) if c not in own_codes))
        for bi in range(from_block - 1, 4):
            if elec_want <= 0:
                break
            if kept[bi]:
                continue
            if capped:
                if cp_used + _CP_MODULAR > CE_CAP_CP:
                    break
                cp_used += _CP_MODULAR
            kept[bi] = "+1 elective"
            elec_want -= 1
        elec_now = kept.count("+1 elective")
    named_all = [(i + 1, b) for i, b in enumerate(kept) if b]
    if from_block > 1:
        named = [(n, b) for n, b in named_all if n >= from_block]
        partway_carry = [
            b for n, b in named_all
            if n < from_block and b != "+1 elective" and _is_owed(srow, program, b, session)
        ]
    else:
        named = named_all
        partway_carry = []

    # For a mid-semester target the earlier blocks have already started, so their
    # advice cells show the subject the student actually took in that block and
    # its result (greyed, for reference), not a pattern subject they can no longer
    # register in. What they still owe from those blocks is in the reason text.
    out[ADVICE_COLS[0]] = prep_now
    for col, val in zip(ADVICE_COLS[1:], kept):
        out[col] = val
    _mark_earlier_blocks(out, row, from_block)
    # a carried-forward pattern's completion estimate is stale (see rereg_calc)
    out[COMPLETION_COL] = "" if completion in ("", "Not Found") or carried else completion

    nothing = not named and not prep_now and not prep_summer

    bits: list[str] = []
    if from_block > 1:
        bits.append(f"Advising from Block {from_block} - register Blocks {from_block}-4 only")
    if capped and not nothing:
        bits.append(f"{outcome}: 30cp cap - failed subjects first, then electives, then prep")
    elif outcome == "At Risk" and not nothing:
        bits.append("At Risk (full load allowed - monitor)")
    if prep_enrolled:
        bits.append(f"Prep in progress: {' and '.join(prep_enrolled)} (counted in the 30cp cap)")
    if session_cp:
        parts = ([f"prep {_CP_PREP * len(prep_enrolled)}cp"] if prep_enrolled else []) + (
            [f"Blocks 1-{from_block - 1} {early_cp}cp"] if early_cp else [])
        bits.append(f"Already enrolled this session: {session_cp}cp of 30 ({', '.join(parts)})")
    if prep_now:
        bits.append(f"Prep: {prep_now}")
    if prep_summer:
        bits.append(f"Prep in Summer: {prep_summer}")
    if named:
        bits.append("Register: " + ", ".join(f"Block {n} {b}" for n, b in named))
    if in_progress:
        bits.append(
            "Already enrolled this session (not re-advised): "
            + ", ".join(f"{code} (Block {blk})" for blk, code in sorted(in_progress))
        )
    if partway_carry:
        bits.append(
            f"Blocks 1-{from_block - 1} already in progress; still owes "
            + ", ".join(partway_carry) + " (take next Autumn)"
        )
    if deferred:
        bits.append("Defer to a later session: " + ", ".join(deferred))

    # Everything still outstanding that this session's advice doesn't touch -
    # the calculator only plans four blocks, so a coach needs the rest spelled
    # out (failed subjects that didn't fit, a second prep, unplaced electives).
    prog_ref = calc._ref().get(program, {})
    accounted = ({b for _, b in named} | set(deferred) | set(partway_carry)
                 | {code for _, code in in_progress} | {prep_now, prep_summer}
                 | set(prep_taking))
    still: list[str] = []
    for pos in range(1, 9):
        code = prog_subj.get(str(pos))
        if code and calc._is_outstanding(srow.get(f"Subject {pos} Status")) and code not in accounted:
            still.append(code)
    for pslot, pkey in (("Prep 1 Status", "prep1"), ("Prep 2 Status", "prep2")):
        pcode = prog_ref.get(pkey)
        if (pcode and calc._is_outstanding(row.get(pslot))
                and pcode not in accounted
                and pcode not in str(prep_now) and pcode not in str(prep_summer)
                and pcode not in still):
            still.append(pcode)
    elec_more = max(0, elec_need - elec_now)
    if elec_more:
        still.append(f"+{elec_more} elective")
    if still:
        bits.append("Still to pass (later session): " + ", ".join(still))
    not_offered = c.get("total_needed", 0) - len(in_progress)
    if nothing and session_cp + _CP_MODULAR > CE_CAP_CP:
        bits.append(f"Nothing more to register in {session} - {outcome} 30cp cap reached")
    elif nothing and not_offered > 0:
        bits.append(
            f"Nothing to register in {session} - {not_offered} subject(s) "
            "still to pass are not offered this session"
        )
    elif nothing:
        bits.append("Nothing to register this session")

    # Earliest completion: Grant's own date for 26 AUT; a rough projection
    # (this session + ceil(work left / load) more sessions) for everything else.
    mod_out = sum(calc._is_outstanding(srow.get(f"Subject {i} Status")) for i in range(1, 9))
    prep_out = sum(calc._is_outstanding(row.get(f"Prep {i} Status")) for i in (1, 2))
    sched_mod = sum(1 for _, b in named if b != "+1 elective")
    load = 3 if capped else 4
    mod_left = max(0, (mod_out - sched_mod) + (elec_need - elec_now))
    prep_left = max(0, prep_out - len(_split_prep(prep_now)) - len(prep_taking))
    sessions_after = min(8, max(-(-mod_left // load), prep_left))
    estimate = rs.advance(session, sessions_after)

    if out[COMPLETION_COL]:  # Grant's real date (26 AUT)
        pushed = " (full-load estimate; deferrals push this out)" if (deferred or prep_summer) else ""
        bits.append(f"Earliest completion {out[COMPLETION_COL]}{pushed}")
    elif estimate and not nothing:
        out[COMPLETION_COL] = f"{estimate} (est.)"
        bits.append(
            f"Earliest completion ~{estimate}"
            + (f" ({sessions_after} more session(s) after this)" if sessions_after else " (this session)")
        )
    elif estimate and nothing and mod_left == 0 and prep_left == 0:
        out[COMPLETION_COL] = f"{session} (est.)"
    status = str(row.get("STUDY_PATH_STATUS", "") or "")
    if status and status != "Active Study Path":
        bits.append(f"NOTE: {status} - confirm the student is returning before acting")
    if paused_no_withdraw:
        bits.append(_PAUSED_NO_WITHDRAW_NOTE)
    if early_note:
        out[WITHDRAWAL_COL] = early_flag
        bits.insert(0, early_note)

    if carried:
        bits.append(
            f"ASSUMED: {carried} offering pattern used for {session} - "
            "sanity-check the subjects run that session; no completion estimate"
        )
    out[REASON_COL] = " | ".join(bits)

    src = source_base
    if source_base == _SRC_CALC and capped:
        src = _SRC_CALC_CE
    if capped and source_base == _SRC_POSITIONAL:
        src = source_base + " + CE 30cp cap"
    if carried:
        src += f" ({carried} pattern assumed)"
    out[SOURCE_COL] = src
    return out


# --------------------------------------------------------------------------- #
# Whole-file entry points                                                     #
# --------------------------------------------------------------------------- #
def load_progression_file(source) -> pd.DataFrame:
    """v2's loader, with exact duplicate rows dropped.

    A student listed twice under the SAME program with every column identical is
    an extract artefact, not a dual enrolment: advising them twice double-counts
    them and puts the same row on a coach's tab twice. Rows that differ anywhere
    - a genuine second program - are kept, because those are two real study
    paths needing separate advice.

    The number dropped is recorded in ``df.attrs["duplicates_dropped"]``.
    """
    df = v2.load_progression_file(source)
    deduped = df.drop_duplicates().reset_index(drop=True)
    deduped.attrs["duplicates_dropped"] = len(df) - len(deduped)
    deduped.attrs["renamed_columns"] = df.attrs.get("renamed_columns", {})
    return deduped
COACH_VIEW_SHEET = v2.COACH_VIEW_SHEET
SHEET_NAME = v2.SHEET_NAME


def _style_advice_sheet(ws) -> None:
    """Apply the two bits of styling the advice output uses to one worksheet:
    an advice-block cell prefixed with the grey marker becomes grey italic text
    (for-reference, not registered) with the marker stripped, a row flagged
    ``ADVISE WITHDRAWAL`` gets its flag + reason cells in red bold, and a
    ``CHECK ENROLMENT`` flag is amber bold."""
    from openpyxl.styles import Font

    grey_font = Font(color="808080", italic=True)
    red_font = Font(color="C00000", bold=True)
    header = list(next(ws.iter_rows(max_row=1, values_only=True)))
    block_cols = {i for i, c in enumerate(header, 1) if c in ADVICE_COLS}
    flag_col = next((i for i, c in enumerate(header, 1) if c == WITHDRAWAL_COL), None)
    red_cols = {i for i, c in enumerate(header, 1) if c in (WITHDRAWAL_COL, REASON_COL)}
    amber_font = Font(color="C65911", bold=True)
    for rowcells in ws.iter_rows(min_row=2):
        flag = str(rowcells[flag_col - 1].value or "").strip() if flag_col else ""
        for cell in rowcells:
            if cell.column in block_cols and isinstance(cell.value, str) and cell.value.startswith(_GREY):
                cell.value = cell.value[len(_GREY):]
                cell.font = grey_font
            elif flag == _WITHDRAW_TEXT and cell.column in red_cols:
                cell.font = red_font
            elif flag == _CHECK_ENROL_TEXT and cell.column == flag_col:
                cell.font = amber_font


def to_workbook_bytes(df: pd.DataFrame, coach_view: pd.DataFrame | None = None) -> bytes:
    """Same as v2's, plus two bits of styling: an advice-block cell prefixed
    with the grey marker is written as grey italic text (for-reference, not
    registered), and a row flagged ``ADVISE WITHDRAWAL`` gets its flag and
    reason cells in red bold. Excluded students move from the Coach View to an
    ``Excluded`` sheet after it; the full sheet keeps every row."""
    import io

    buffer = io.BytesIO()
    with pd.ExcelWriter(buffer, engine="openpyxl") as writer:
        sheets = []
        if coach_view is not None:
            excl = _is_excluded(coach_view)
            coach_view[~excl].to_excel(writer, sheet_name=COACH_VIEW_SHEET, index=False)
            sheets.append(COACH_VIEW_SHEET)
            if excl.any():
                coach_view[excl].to_excel(writer, sheet_name=_EXCLUDED_TAB, index=False)
                sheets.append(_EXCLUDED_TAB)
        df.to_excel(writer, sheet_name=SHEET_NAME, index=False)
        sheets.append(SHEET_NAME)

        for name in sheets:
            _style_advice_sheet(writer.sheets[name])
    return buffer.getvalue()


# --------------------------------------------------------------------------- #
# Split the Coach View: one file per success coach, one tab per template       #
# --------------------------------------------------------------------------- #
COACH_COL = "Coach"
_NO_COACH = "(no coach)"
_NO_TEMPLATE = "(no template)"
_BAD_SHEET_CHARS = re.compile(r"[\[\]:*?/\\]")
_SUBJECT_CODE_RE = re.compile(r"\b[A-Z]{4}\d{4}\b")
_SUBJECT_NAMES_PATH = Path(__file__).with_name("subject_names.json")


def load_subject_names(path: Path | None = None) -> dict[str, str]:
    """``{subject_code: subject_name}`` from ``subject_names.json`` (``_comment``
    key dropped). Empty dict if the file is missing."""
    try:
        raw = json.loads((path or _SUBJECT_NAMES_PATH).read_text(encoding="utf-8"))
    except FileNotFoundError:
        return {}
    return {k: v for k, v in raw.items() if not k.startswith("_")}


def _name_subject_codes(text: str, names: dict[str, str]) -> str:
    """Rewrite every ``ABCD1234`` token in ``text`` to ``ABCD1234 — Name``.

    Leaves the grey marker prefix, ``+N elective`` placeholders, the ``and`` /
    ``,`` joiners and anything not in ``names`` untouched.
    """
    if not text or not names:
        return text
    return _SUBJECT_CODE_RE.sub(
        lambda m: f"{m.group(0)} — {names[m.group(0)]}" if m.group(0) in names else m.group(0),
        text,
    )


def _add_subject_names(cv: pd.DataFrame, names: dict[str, str] | None = None) -> pd.DataFrame:
    """Copy of ``cv`` with subject names appended to the codes in the five advice
    columns. No-op if the name list is empty."""
    names = load_subject_names() if names is None else names
    cv = cv.copy()
    if not names:
        return cv
    for col in [*ADVICE_COLS, *REGISTERED_COLS.values()]:
        if col in cv.columns:
            cv[col] = cv[col].map(lambda v: _name_subject_codes(v, names) if isinstance(v, str) else v)
    return cv


def _safe_filename(name: str) -> str:
    return re.sub(r"[^A-Za-z0-9_-]+", "_", str(name)).strip("_") or "unnamed"


def _safe_sheet_name(name: str) -> str:
    return _BAD_SHEET_CHARS.sub("_", str(name)).strip()[:31] or "Sheet"


def split_coach_view_by_coach(coach_view: pd.DataFrame) -> dict[str, bytes]:
    """One ``.xlsx`` per success coach (the ``Coach`` column), and inside each
    one worksheet per ``Messaging Template`` the coach actually has students on.

    Coach View columns only, styled like the main workbook. A blank coach lands
    in a ``no_coach.xlsx`` file; a blank template in a ``(no template)`` sheet,
    so no student is silently dropped. The advice columns carry the subject name
    beside each code (from ``subject_names.json``). Returns ``{filename: xlsx_bytes}``.
    """
    import io

    if COACH_COL not in coach_view.columns:
        raise ValueError(f"No '{COACH_COL}' column in the Coach View — nothing to split by.")

    cv = _add_subject_names(coach_view)
    cv["_coach"] = cv[COACH_COL].fillna("").astype(str).str.strip().replace("", _NO_COACH)
    if TEMPLATE_COL in cv.columns:
        cv["_tmpl"] = cv[TEMPLATE_COL].fillna("").astype(str).str.strip().replace("", _NO_TEMPLATE)
    else:
        cv["_tmpl"] = _NO_TEMPLATE

    # Excluded students (no advice) leave every other tab, the Paused one
    # included, for a tab of their own.
    excl = _is_excluded(cv)
    cv.loc[excl, "_tmpl"] = _EXCLUDED_TAB

    # Paused students go on the "are you studying with us?" tab - the
    # check-enrolment worklist - instead of being scattered across the template
    # tabs with only a note at the tail of the reason text to tell them apart.
    #
    # Commencing paused students are a special case: the Commencing tab keeps the
    # whole intake (paused or not), so they STAY there and are ALSO repeated on
    # the Paused tab, which is the coach's complete outreach list. Every other
    # paused student is simply moved onto the Paused tab.
    if STUDY_PATH_COL in cv.columns:
        paused = cv[STUDY_PATH_COL].map(is_paused) & ~excl
        commencing_paused = paused & cv["_tmpl"].eq(_COMMENCING_TAB)
        # a copy of each paused commencing student for the Paused tab
        dup = cv[commencing_paused].copy()
        dup["_tmpl"] = _PAUSED_TAB
        # everyone else paused just moves onto the Paused tab
        cv.loc[paused & ~commencing_paused, "_tmpl"] = _PAUSED_TAB
        cv = pd.concat([cv, dup], ignore_index=True)

    out: dict[str, bytes] = {}
    used_files: dict[str, int] = {}
    for coach, group in cv.groupby("_coach", sort=True):
        fname = _safe_filename(coach)
        if fname in used_files:
            used_files[fname] += 1
            fname = f"{fname}_{used_files[fname]}"
        else:
            used_files[fname] = 1

        buffer = io.BytesIO()
        with pd.ExcelWriter(buffer, engine="openpyxl") as writer:
            used_sheets: set[str] = set()
            tabs = dict(tuple(group.groupby("_tmpl")))
            # Every coach file gets a Commencing tab, empty (headers only) if the
            # coach has no commencing students, so the files all look the same.
            if TEMPLATE_COL in cv.columns and _COMMENCING_TAB not in tabs:
                tabs[_COMMENCING_TAB] = group.iloc[0:0]
            # Commencing always opens the file, Excluded closes it; the rest
            # follow alphabetically.
            for tmpl in sorted(tabs, key=lambda t: (t != _COMMENCING_TAB, t == _EXCLUDED_TAB, t)):
                sub = tabs[tmpl]
                sheet = _safe_sheet_name(tmpl)
                base, n = sheet, 1
                while sheet.lower() in used_sheets:
                    n += 1
                    sheet = f"{base[:28]}_{n}"
                used_sheets.add(sheet.lower())
                sub.drop(columns=["_coach", "_tmpl"]).to_excel(writer, sheet_name=sheet, index=False)
                _style_advice_sheet(writer.sheets[sheet])
        out[f"{fname}.xlsx"] = buffer.getvalue()
    return out


def split_coach_view_zip_bytes(coach_view: pd.DataFrame) -> bytes:
    """``split_coach_view_by_coach`` packed into a single ``.zip``."""
    import io
    import zipfile

    zip_buf = io.BytesIO()
    with zipfile.ZipFile(zip_buf, "w", zipfile.ZIP_DEFLATED) as zf:
        for name, data in sorted(split_coach_view_by_coach(coach_view).items()):
            zf.writestr(name, data)
    return zip_buf.getvalue()


# --------------------------------------------------------------------------- #
# Split the Coach View by coach ACTION (mid-semester runs only)                #
# --------------------------------------------------------------------------- #
# A second way to hand out the mid-semester Coach View: instead of a tab per
# Messaging Template, a tab per thing the success coach has to do, read off the
# Registration Check (Blocks from_block..4 + prep, registered vs advised). Each
# student sits on ONE tab - the highest-priority action they need - and the
# Action detail column lists every to-do (Josiah, 2026-09-30).
ACTION_COL = "Action"
ACTION_DETAIL_COL = "Action detail"
ACTION_WITHDRAW = "Withdraw & restart"
ACTION_PAUSED = "Confirm returning"
ACTION_CHANGE = "Change"
ACTION_CHECK_IN = "Check in"
ACTION_DROP = "Drop"
ACTION_REGISTER = "Register"
ACTION_TRANSITION = "Transition"
ACTION_REVIEW = "Review record"
ACTION_OK = "A-OK"
ACTIONS = (ACTION_WITHDRAW, ACTION_PAUSED, ACTION_CHANGE, ACTION_CHECK_IN, ACTION_DROP,
           ACTION_REGISTER, ACTION_TRANSITION, ACTION_REVIEW, ACTION_OK)
_TODO_PREFIX = re.compile(r"^(?:B\d|Prep):\s*")


def coach_action(row: pd.Series, session: str = "") -> tuple[str, str]:
    """``(action, detail)`` for one Coach View row of a mid-semester run.

    Priority: Withdraw & restart (ADVISE WITHDRAWAL) > Confirm returning
    (paused) > Change (registered in something other than the advice, incl. a
    course subject where an elective was advised) > Check in (failed a Block
    1-2 subject this session and nothing is advised for the blocks left, e.g.
    over the Conditional Enrolment cap) > Drop (registered where nothing is
    advised, incl. an excluded student registered in anything) > Register
    (advised but not registered, prep included) > Transition (nothing to fix
    and their earliest completion is this semester - they move to the
    University once what they're taking now is passed, so don't advise more
    subjects) > Review record (nothing to fix, but the record needs an admin
    look: excluded, a second program, or no Progression Outcome) > A-OK. A
    CHECK ENROLMENT flag counts as Check in; AWAITING GRADE doesn't change the
    action. A-OK is only "registered as advised, no action needed", so each
    tab can be mail-merged as one message.
    """
    check = "" if pd.isna(row.get(REG_CHECK_COL)) else str(row.get(REG_CHECK_COL)).strip()
    if str(row.get(WITHDRAWAL_COL) or "").strip() == _WITHDRAW_TEXT:
        regs = ", ".join(_SUBJECT_CODE_RE.findall(check))
        return ACTION_WITHDRAW, ("Withdraw and restart next semester as a commencing student"
                                 + (f"; drop {regs}" if regs else ""))
    if is_paused(row.get(STUDY_PATH_COL)):
        return ACTION_PAUSED, (f"{str(row.get(STUDY_PATH_COL)).strip()} - confirm they're "
                               "returning before acting on the advice")
    if check.startswith("Excluded"):
        regs = _SUBJECT_CODE_RE.findall(check)
        return (ACTION_DROP, f"Excluded - drop {', '.join(regs)}") if regs else             (ACTION_REVIEW, "Excluded - not registered; refer (not eligible to re-register)")
    todos = [] if check == REG_OK else [_TODO_PREFIX.sub("", t.strip()) for t in check.split(";") if t.strip()]
    if any(t.startswith("check") for t in todos):
        return ACTION_CHANGE, check

    # Check in: failed a Block 1-2 subject this session, nothing advised for the
    # blocks still to come (those cells are the ones without a result mark)
    cells = ["" if pd.isna(row.get(c)) else str(row.get(c)) for c in ADVICE_COLS[1:]]
    failed = [_SUBJECT_CODE_RE.findall(c)[0] for c in cells
              if RESULT_FAIL in c and _SUBJECT_CODE_RE.search(c)]
    ahead = [c for c in cells if not (RESULT_PASS in c or RESULT_FAIL in c or c.endswith(NOT_ENROLLED))]
    if str(row.get(WITHDRAWAL_COL) or "").strip() == _CHECK_ENROL_TEXT:
        return ACTION_CHECK_IN, ("CHECK ENROLMENT - not enrolled in the early blocks this session; "
                                 "confirm the enrolment is right" + (f"; {check}" if todos else ""))
    if failed and not any(c and not c.startswith(_GREY) for c in ahead):
        why = " (over the Conditional Enrolment cap)" if "Conditional" in str(row.get(STUDY_STATUS_COL) or "") else ""
        return ACTION_CHECK_IN, (f"Failed {', '.join(failed)} this session; nothing advised for the "
                                 f"blocks left{why} - check in"
                                 + (f"; {check}" if todos else ""))

    for action, prefix in ((ACTION_DROP, "drop"), (ACTION_REGISTER, "register")):
        if any(t.startswith(prefix) for t in todos):
            return action, check
    done_at = _term_ord(row.get(COMPLETION_COL))
    if session and done_at is not None and done_at == _term_ord(session):
        return ACTION_TRANSITION, (f"Finishes this semester ({rs.base_session(session)}) once what "
                                   "they're taking now is passed - talk transition to the "
                                   "University, not next subjects")
    review = []
    if str(row.get(OTHER_ENROL_COL) or "").strip():
        review.append(str(row.get(OTHER_ENROL_COL)).strip())
    if str(row.get(STUDY_STATUS_COL) or "").strip() == NO_OUTCOME:
        review.append("no Progression Outcome recorded")
    if review:
        return ACTION_REVIEW, "Registered as advised, but check: " + "; ".join(review)
    return ACTION_OK, check or REG_OK


def split_coach_view_by_action(coach_view: pd.DataFrame, session: str = "") -> dict[str, bytes]:
    """One ``.xlsx`` per success coach, one worksheet per coach action (empty
    actions left out), in priority order. Coach View columns plus ``Action``
    and ``Action detail``, styled and with subject names like the template
    split. A blank coach lands in ``no_coach.xlsx``. Mid-semester runs only -
    needs the Registration Check column. Returns ``{filename: xlsx_bytes}``."""
    import io

    if COACH_COL not in coach_view.columns:
        raise ValueError(f"No '{COACH_COL}' column in the Coach View — nothing to split by.")
    if REG_CHECK_COL not in coach_view.columns:
        raise ValueError("No Registration Check — the action split is for mid-semester runs only.")

    acts = [coach_action(r, session) for _, r in coach_view.iterrows()]
    cv = _add_subject_names(coach_view)
    at = list(cv.columns).index(COACH_COL) + 1
    cv.insert(at, ACTION_COL, [a for a, _ in acts])
    cv.insert(at + 1, ACTION_DETAIL_COL, [d for _, d in acts])
    cv["_coach"] = cv[COACH_COL].fillna("").astype(str).str.strip().replace("", _NO_COACH)

    out: dict[str, bytes] = {}
    used_files: dict[str, int] = {}
    for coach, group in cv.groupby("_coach", sort=True):
        fname = _safe_filename(coach)
        if fname in used_files:
            used_files[fname] += 1
            fname = f"{fname}_{used_files[fname]}"
        else:
            used_files[fname] = 1
        buffer = io.BytesIO()
        with pd.ExcelWriter(buffer, engine="openpyxl") as writer:
            for action in ACTIONS:
                sub = group[group[ACTION_COL] == action]
                if len(sub):
                    sheet = _safe_sheet_name(action)
                    sub.drop(columns=["_coach"]).to_excel(writer, sheet_name=sheet, index=False)
                    _style_advice_sheet(writer.sheets[sheet])
        out[f"{fname}.xlsx"] = buffer.getvalue()
    return out


def split_coach_view_by_action_zip_bytes(coach_view: pd.DataFrame, session: str = "") -> bytes:
    """``split_coach_view_by_action`` packed into a single ``.zip``."""
    import io
    import zipfile

    zip_buf = io.BytesIO()
    with zipfile.ZipFile(zip_buf, "w", zipfile.ZIP_DEFLATED) as zf:
        for name, data in sorted(split_coach_view_by_action(coach_view, session).items()):
            zf.writestr(name, data)
    return zip_buf.getvalue()


def read_summer_offering(source) -> set[str]:
    """Parse an uploaded Summer offering list -> the set of subject codes that
    run. Accepts .xlsx or .csv; any column whose cells look like subject codes
    (4 letters + 4 digits) is used."""
    import io
    import re as _re

    raw = source if hasattr(source, "read") else source
    try:
        frames = [pd.read_excel(io.BytesIO(raw.getvalue()) if hasattr(raw, "getvalue") else raw,
                                sheet_name=None)]
        cells = pd.concat(frames[0].values(), ignore_index=True).astype(str).values.ravel()
    except Exception:
        cells = pd.read_csv(raw).astype(str).values.ravel()
    return {c.strip().upper() for c in cells if _re.fullmatch(r"[A-Za-z]{4}\d{4}", c.strip())}


# Campus codes the College uses; a Summer offering row lists the campuses a
# subject runs at with these. Anything not one of these isn't read as a campus.
KNOWN_CAMPUSES = {"BK", "CA", "KW", "PC", "LP", "ON", "BL"}


def _offering_frame(source) -> pd.DataFrame:
    """Every sheet of an uploaded .xlsx (or a .csv) stacked into one frame."""
    import io

    try:
        sheets = pd.read_excel(io.BytesIO(source.getvalue()) if hasattr(source, "getvalue") else source,
                               sheet_name=None)
        return pd.concat(sheets.values(), ignore_index=True)
    except Exception:
        if hasattr(source, "seek"):
            source.seek(0)
        return pd.read_csv(source)


def read_summer_offering_campus(source) -> dict[str, dict]:
    """Parse uploaded Summer offering list(s) -> ``{code: {"blocks", "campuses"}}``
    (the shape :func:`_normalize_summer_offering` describes).

    ``source`` is one file or a list of them (e.g. the SU1 and SU2 timetable
    exports). Each row is scanned leniently: every subject code (4 letters + 4
    digits) in it runs in the Summer block(s) the row names (``SU1`` / ``SU2``
    / "Summer block 1" -> ``"SU1"``), at the campus codes in the row. Cells are
    split on spaces, commas and ``_`` / ``-``, so either the offering template
    ("GEDU1001 | SU1 | BK CA KW") or a timetable export's class code
    ("GEDU1001_27-SU2_BK_1") works. Campus codes must be upper case, so "on" in
    a subject name isn't read as Online. A subject with no campus codes runs
    **everywhere** (all ``KNOWN_CAMPUSES``); one with no block named gets
    ``""``. So a bare code list still works.
    """
    import re as _re

    sources = source if isinstance(source, (list, tuple)) else [source]
    found: dict[str, dict[str, set[str]]] = {}
    for src in sources:
        for _, row in _offering_frame(src).astype(str).iterrows():
            tokens = [t for cell in row.values for t in _re.split(r"[\s,;/_\-]+", str(cell)) if t]
            codes = {t.upper() for t in tokens if _re.fullmatch(r"[A-Za-z]{4}\d{4}", t)}
            if not codes:
                continue
            camps = {t for t in tokens if t in KNOWN_CAMPUSES}
            blks = {t.upper() for t in tokens if _re.fullmatch(r"su[12]", t, _re.I)}
            if not blks:
                bm = _re.search(r"summer\s*(?:block\s*)?([12])\b", " ".join(row.values), _re.I)
                blks = {f"SU{bm.group(1)}"} if bm else {""}
            for code in codes:
                for blk in blks:
                    found.setdefault(code, {}).setdefault(blk, set()).update(camps)

    out = {}
    for code, blocks in found.items():
        blocks = {b: (c or set(KNOWN_CAMPUSES)) for b, c in blocks.items()}
        # a row with no block alongside rows that name one: fold its campuses in
        if "" in blocks and len(blocks) > 1:
            loose = blocks.pop("")
            for b in blocks:
                blocks[b] |= loose
        out[code] = {"blocks": blocks, "campuses": set().union(*blocks.values())}
    return out


# --------------------------------------------------------------------------- #
# Summer early advice - a targeting list, built on the full Summer engine      #
# --------------------------------------------------------------------------- #
# An "early indicator" (out in SB3, before Summer results are final): the
# students Summer materially helps - it brings their transition to the
# University forward (they finish in Summer, or a semester earlier). Same test
# and same picks as the full advice (_summer_advice / _summer_helps).
EARLY_GROUP_FINISH = "Finish in Summer"
EARLY_GROUP_EARLIER = "Finish a semester earlier"
# Excluded students still match on subjects but aren't eligible to re-register,
# so they're kept off the contact list and put on a tab of their own.
EARLY_GROUP_EXCLUDED = "Excluded - no advice"
EARLY_GROUPS = (EARLY_GROUP_FINISH, EARLY_GROUP_EARLIER, EARLY_GROUP_EXCLUDED)
EARLY_OUTCOME_COL = "Progression Outcome"
EARLY_GROUP_COL = "Group"
# What to take, one column per Summer block (an outstanding elective goes in a
# free block as "+1 elective"). A subject whose row in the offering list names
# no block goes in a third column, added only if needed. Preps run in every
# Summer outside the SU1/SU2 blocks, so they get a column of their own.
EARLY_CATCHUP_COLS = {"SU1": "SU1 catch-up", "SU2": "SU2 catch-up"}
# SB4 is still open when this goes out, so what the student can register there
# (_sb4_pick) counts as done before Summer is weighed - not shown, the list is
# about Summer. A student SB4 finishes is off the list.
# The extract can be weeks old: an active student with nothing registered in
# SB3 or SB4 may have enrolled since, so the coach checks before advising.
EARLY_REG_CHECK_COL = "Registration check"
# An active student with nothing in SB3/SB4 still gets the advice (Josiah,
# 2026-11-16: if they're active and Summer helps, advise them); the flag is so
# the coach checks they're still studying.
EARLY_REG_CHECK = ("No SB3/SB4 registration in the file - check they're still studying; "
                   "the Summer advice stands if they are")
# the date of the progression extract the advice is built on
EARLY_AS_AT_COL = "Registrations as at"
EARLY_CATCHUP_NOBLOCK_COL = "Summer catch-up (block not listed)"
# SU1 round: SU2 picks are shown but not advised yet - that's the SU2 round
EARLY_SU2_LATER_COL = "SU2 (don't register yet - after SB4 results)"
EARLY_PREP_COL = "Summer prep"
EARLY_OUTSTANDING_COL = "Outstanding subjects"
EARLY_WITHOUT_COL = "Finish without Summer"
EARLY_WITH_COL = "Finish with Summer"
# Deferred / Leave of Absence students stay on the list (Summer would help
# them too) but are flagged: confirm they're coming back before advising.
EARLY_PAUSED_COL = "Enrolment check"
# Whole-Summer load, and the approval a plan over SUMMER_NO_APPROVAL_CP needs
EARLY_CP_COL = "Summer CP"
EARLY_APPROVAL_COL = "PC approval"
# Conditional Enrolment's other choice for its one Summer subject; added only if needed
EARLY_ALT_COL = "Or instead (Conditional Enrolment)"
# Subjects that only run at another campus (a rule waiver, not a PC approval);
# added only if needed
EARLY_OTHER_CAMPUS_COL = "Runs at another campus (rule waiver)"
# what the PC fills in on their program's file
PC_DECISION_COL = "PC decision"
PC_COMMENTS_COL = "PC comments"
PC_DECISIONS = ("Approve", "Prep only", "Subject only")
# Round 1b: students one GEDU subject from finishing, on results alone. The
# extract has no CP total, so it's worked out from a diploma of 110CP: 2 preps
# (15cp) + 6 subjects + 2 electives (10cp). One prep left = 95CP completed.
ROUND_1B_CP = 95
_DIPLOMA_CP = 110
EARLY_LAST_GEDU_COL = "Last GEDU subject"
EARLY_CP_DONE_COL = "CP completed"
_ELECTIVE = "+1 elective"
# Round 2: SU1 is reconfirmed and SU2 advised; the prep waits for Round 3
# (Spring results), so what's owed is shown but not advised.
EARLY_SU1_RECONFIRM_COL = "SU1 (reconfirm)"
# An advice cell with nothing to register says so, rather than sitting blank
# beside the others (Josiah, 2026-11-17).
NO_ADVICE_TEXT = "No subject advised"
EARLY_PREP_LATER_COL = "Owes prep (advised after Spring results)"
# What the student has already registered in Summer, from the extract's Summer
# registration columns, and what the coach does about it (Action / Action
# detail, as the mid-semester split uses them). Advice is worked out from
# results alone - an existing registration never changes it (meeting
# 2026-11-16) - and shown beside it so the coach can see the difference.
R2_REG_COLS = {"prep": "Registered: Summer prep", "SU1": "Registered: SU1",
               "SU2": "Registered: SU2"}
# Round 2b: come back in Autumn. Failed in SB3/SB4 and either Summer never
# brought their finish forward, or it would have had they passed (what Round 1
# assumed), so the Round 1 advice no longer holds.
EARLY_GROUP_COME_BACK = "Come back in Autumn"
COME_BACK_FAILED_COL = "Failed in SB3/SB4"
COME_BACK_WHY_COL = "Why Autumn"
COME_BACK_PROJECTED = ("Round 1 advice no longer holds - Summer would have brought their finish "
                       "forward had they passed SB3/SB4; they failed instead")
COME_BACK_NEEDS_AUTUMN = "Needs Autumn to progress - Summer doesn't bring their finish forward"
# Round 3: the prep advice, after Spring results. The prep goes beside the
# Round 2 block subjects it still needs, up to SUMMER_WAIVER_CAP_CP (Josiah,
# 2026-11-20); over 25cp is a rule waiver. A block subject the finish no longer
# needs once the prep is in is dropped (EARLY_NOT_NEEDED_COL, 2026-12-04). Both preps are advised only when no block
# subject goes beside them; otherwise one, and the other is flagged.
EARLY_BOTH_PREPS_COL = "Both preps owed"
# Every round: what the Summer picks could have included but the finish doesn't
# need - the smallest plan that gets the same finish is advised.
EARLY_NOT_NEEDED_COL = "Not needed in Summer"
# Round 3, 3b: what Round 2 advised (worked out again from this extract with
# the Round 2 rules of the time), beside the changed advice
R2_WAS_COL = "Round 2 advised"
R2_WAS_NOTHING = "No Summer advice"
BOTH_PREPS_NOTE = ("Owes GEDU0016 and GEDU0017 - one advised beside the block subjects; "
                   "the other waits for Autumn")
# Round 2: block subjects whose early finish relies on the prep Round 3 adds
EARLY_PREP_DEPENDS_COL = "Finish needs the prep"
# Round 3: a plan over SUMMER_CAP_CP - a rule waiver, not in the PC files
EARLY_WAIVER_COL = "Rule waiver"
# Workbook tab names, by round
ROUND_2_TABS = {"2a": "2a Study in Summer", "2b": "2b Come back in Autumn"}
# 3b: no prep advised, but the advice differs from what Round 2 said - a
# subject the finish doesn't need, or Summer advice Round 2 missed (Josiah,
# 2026-12-04)
ROUND_3_TABS = {"3a": "3a Prep in Summer", "3b": "3b Round 2 change"}
README_TAB = "Read me"


def _registered_codes(row: pd.Series, block: int) -> list[str]:
    """Subject codes the student is registered in for ``block`` right now.

    ``Block N Registration`` lists a status per code in ``Block N code``
    ("Registered - Web, Drop - Medical Reasons"); a code counts when any of
    its entries is a registration. If the two lists don't line up, every code
    counts as long as the block has a registration at all."""
    return _registered_in(row, f"Block {block} code", f"Block {block} Registration")


def _registered_in(row: pd.Series, code_col: str, status_col: str) -> list[str]:
    """The codes in ``code_col`` that ``status_col`` shows as registered. An
    extract with no ``status_col`` at all (the 17 Nov SB4 file has Block 3-4
    codes and results but no Registration columns) takes every code as
    registered."""
    raw_codes = row.get(code_col)
    codes = _SUBJECT_CODE_RE.findall("" if raw_codes is None or pd.isna(raw_codes) else str(raw_codes))
    if status_col not in row.index:
        return list(dict.fromkeys(codes))
    raw = row.get(status_col)
    statuses = [] if raw is None or pd.isna(raw) else [t.strip() for t in str(raw).split(",")]
    if len(statuses) != len(codes):
        return codes if any(t.startswith("Registered") for t in statuses) else []
    return list(dict.fromkeys(c for c, t in zip(codes, statuses) if t.startswith("Registered")))


def _block_result_pending(row: pd.Series, block: int) -> bool:
    """True when ``Block N Result`` has no grade in it yet (blank, or only
    separators) - the subject is still running or its grade isn't released."""
    v = row.get(f"Block {block} Result")
    return v is None or pd.isna(v) or not str(v).replace(",", "").strip()


def _block_codes_in_progress(row: pd.Series, pending_only: bool = False) -> set[str]:
    """Codes registered in Blocks 3-4; with ``pending_only``, only a block
    whose result isn't in yet."""
    return {c for b in (3, 4) if not pending_only or _block_result_pending(row, b)
            for c in _registered_codes(row, b)}


def _electives_in_progress(row: pd.Series, program: str, session: str,
                           pending_only: bool = False) -> int:
    """How many electives the student is enrolled in now (Blocks 3-4, no
    result yet): a registered subject that isn't one of the program's own
    subjects or preps is taken to be an elective, as the Registration Check
    does. ``Electives Needed`` doesn't count these, so early advice (which
    assumes current enrolments pass) takes them off. ``pending_only`` (after
    SB4 results) counts only a block whose result isn't in yet."""
    ref = calc._ref().get(program, {})
    own = set(calc.subjects_for(program, session).values()) | {ref.get("prep1"), ref.get("prep2")}
    return len({c for c in _block_codes_in_progress(row, pending_only) if c not in own})


def _owed_with_sb4(owed: list[str], sb4: str) -> list[str]:
    """Everything still owed before SB4: ``owed`` (what's left after it) with
    the SB4 pick put back - an elective adds to the "+N elective" count."""
    if not sb4:
        return owed
    if sb4 != _ELECTIVE:
        return [sb4, *owed]
    n = 1 + sum(int(re.match(r"\+(\d+)", x).group(1)) for x in owed if x.startswith("+"))
    return [x for x in owed if not x.startswith("+")] + [f"+{n} elective"]


def _other_enrolment_notes(df: pd.DataFrame) -> dict[tuple, str]:
    """``{(STUDENT_ID, program): note}`` for a student with more than one row
    in the extract - each row's note names the other program(s), with when it
    commences, the standing and the coach, e.g. "Also enrolled: program 7198
    (commences 27 - Autumn Block 1, no outcome, Kasturika Bhattacharjee)".
    The Summer lists flag these rather than merge them (Josiah, 2026-11-19):
    each row is advised on its own program, so the coaches compare the two -
    a program change, or a Conditional Enrolment standing on the other row."""
    def text(v) -> str:
        return "" if v is None or pd.isna(v) else str(v).strip()

    rows = [(r["STUDENT_ID"], str(r["PROGRAM_CD"]).split(".")[0], text(r.get("COMMENCEMENT_PERIOD")),
             text(r.get("Progression Outcome")), text(r.get(COACH_COL)))
            for _, r in df.iterrows()]
    by_id: dict = {}
    for sid, prog, *_ in rows:
        by_id.setdefault(sid, []).append(prog)
    notes = {}
    for sid, prog, *_ in rows:
        if len(set(by_id[sid])) < 2:
            continue
        others = [f"program {p} (commences {c or '?'}, {o or 'no outcome'}"
                  + (f", {coach})" if coach else ")")
                  for s, p, c, o, coach in rows if s == sid and p != prog]
        notes[(sid, prog)] = "Also enrolled: " + "; ".join(dict.fromkeys(others))
    return notes


def _summer_registered(row: pd.Series) -> tuple[list[str], dict[str, list[str]]]:
    """``(prep codes, {"SU1": codes, "SU2": codes})`` the student is registered
    in for Summer, from a row with the headers squeezed."""
    return (_registered_in(row, *_REG_PREP_COLS),
            {b: _registered_in(row, *cols) for b, cols in _REG_BLOCK_COLS.items()})


def _summer_action(plan: dict, program: str, session: str, outcome: str,
                   reg_prep: list[str], reg_blocks: dict[str, list[str]],
                   preps_now: list[str] = (), summer_round: str = ROUND_2) -> tuple[str, str]:
    """Rounds 2 and 3: what the coach does about the student's Summer
    registrations given the advice - ``(action, detail)``. *Register* when
    nothing is registered; *A-OK* when every advised item is registered in
    its block and nothing else is; otherwise *Change*, with the detail listing
    each block to register, drop or query. An elective is satisfied by any
    registered subject that isn't one of the program's own.

    Preps: in Round 2 none is advised - a registered one is noted for Round 3
    if owed or if they're in it this Spring (``preps_now``), queried if
    neither. In Round 3 the advised prep is to register (the other owed prep
    registered instead counts) on top of the block subjects; a registered
    block subject past the ``SUMMER_WAIVER_CAP_CP`` limit with it is to drop.
    Over the Summer limits (``SUMMER_WAIVER_CAP_CP``, ``CE_SUMMER_SUBJECTS``)
    is a Change; over ``SUMMER_CAP_CP`` is a note (rule waiver), over
    ``SUMMER_NO_APPROVAL_CP`` a note (PC approval)."""
    ref = calc._ref().get(program, {})
    own = set(calc.subjects_for(program, session).values()) | {ref.get("prep1"), ref.get("prep2")}
    reg = {b: list(codes) for b, codes in reg_blocks.items()}
    n_block = sum(len(codes) for codes in reg_blocks.values())
    limit = SUMMER_WAIVER_CAP_CP
    # with the advised prep, what's registered in the blocks can't all stay
    over_with_prep = (summer_round == ROUND_3 and plan["prep"]
                      and _CP_PREP * len(plan["prep"]) + _CP_MODULAR * n_block > limit)
    todo, notes = [], []
    # over the no-approval limit: everything but the first prep waits for the
    # PC (up to 25cp) or a rule waiver (above)
    held = set(_pc_hold(plan))
    # left out of the advice because the rest gets the same finish
    dropped = set(plan.get("not_needed", ()))
    dropped_elective = any(x.endswith("elective") for x in dropped)
    approved ="the rule waiver is approved" if _needs_waiver(plan) else "the PC approves"

    def want(item: str, blk: str = "", what: str = "") -> None:
        where = f"{blk}: " if blk else ""
        if item in held:
            notes.append(f"{where}{what}{item} - register only once {approved} ({plan['cp']}cp)")
        else:
            todo.append(f"{where}register {what}{item}")

    # advised with no block named: any Summer block will do
    for item in plan[""]:
        blk = next((b for b, codes in reg.items() if item in codes), None)
        if blk:
            reg[blk].remove(item)
        else:
            want(item)
    for blk in EARLY_CATCHUP_COLS:
        for item in plan[blk]:
            hit = (next((c for c in reg[blk] if c not in own), None) if item == _ELECTIVE
                   else item if item in reg[blk] else None)
            if hit:
                reg[blk].remove(hit)
            else:
                want(item, blk)
        for extra in reg[blk]:
            if extra in dropped or (extra not in own and dropped_elective):
                todo.append(f"{blk}: drop {extra} - not needed, the advice gets the same finish "
                            "without it")
            else:
                todo.append(f"{blk}: drop {extra} - over the {limit}cp limit with the prep"
                            if over_with_prep
                            else f"{blk}: registered {extra} - not advised, check")
    reg_p = list(reg_prep)
    for code in plan["prep"]:
        if code in reg_p:
            reg_p.remove(code)
            continue
        other = next((c for c in reg_p if c in plan["prep_owed"] and c not in plan["prep"]), None)
        if other:
            reg_p.remove(other)
            notes.append(f"prep {other} registered instead of {code} - both owed, either first")
        else:
            want(code, what="prep ")
    for code in reg_p:
        if code in dropped and summer_round == ROUND_3:
            todo.append(f"prep {code} registered - not needed in Summer, the advice gets the "
                        "same finish without it; drop it (take it next Autumn)")
        elif code in plan["prep_owed"] and outcome in v2.STANDING_MAX_BLOCKS \
                and plan["owed"] != [code]:
            todo.append(f"prep {code} registered - Conditional Enrolment: a prep in Summer only "
                        "when it's the last thing they owe; drop it (take it next Autumn)")
        elif code in plan["prep_owed"]:
            if summer_round == ROUND_3:
                todo.append(f"second prep {code} registered - two preps only when no block "
                            "subject is advised; drop it")
            else:
                notes.append(f"prep {code} registered - confirm in Round 3 (Spring results)")
        elif code in preps_now:
            notes.append(f"prep {code} registered for Summer but they're in it this Spring - "
                         "only needed if they fail; confirm in Round 3")
        else:
            todo.append(f"prep {code} registered but not owed - check")
    cp = _CP_PREP * len(reg_prep) + _CP_MODULAR * n_block
    if outcome in v2.STANDING_MAX_BLOCKS and len(reg_prep) + n_block > CE_SUMMER_SUBJECTS:
        todo.append(f"Conditional Enrolment: {CE_SUMMER_SUBJECTS} Summer subject only ({cp}cp registered)")
    elif cp > limit and not over_with_prep:
        todo.append(f"over the {limit}cp limit ({cp}cp registered)")
    elif cp > SUMMER_CAP_CP:
        notes.append(f"{cp}cp registered - needs a rule waiver")
    elif cp > SUMMER_NO_APPROVAL_CP:
        notes.append(f"{cp}cp registered - needs PC approval")
    elif summer_round == ROUND_3 and plan["cp"] > SUMMER_NO_APPROVAL_CP and not held:
        notes.append(f"{plan['cp']}cp with the prep - needs "
                     + ("a rule waiver" if _needs_waiver(plan) else "PC approval"))
    detail = "; ".join(todo + notes)
    if not reg_prep and not n_block:
        return ACTION_REGISTER, detail
    return (ACTION_CHANGE if todo else ACTION_OK), detail


def _plan_items(plan: dict) -> list[str]:
    """A Summer plan's block subjects / electives, SU1 then SU2 then any block
    - what Round 2 advises."""
    return [f"{c} ({b})" if b else c for b in (*EARLY_CATCHUP_COLS, "") for c in plan.get(b, [])]


def summer_early_advice(
    df: pd.DataFrame, offering: dict[str, set[str]], session: str = "26 SUM",
    as_at: str = "", summer_round: str = ROUND_1,
) -> pd.DataFrame:
    """Shortlist of students Summer materially helps, for one advice round
    (``SUMMER_ROUNDS``). **Round 1** (mid-SB3): listed on the whole Summer,
    SU1 + prep advised, SU2 picks in *SU2 (don't register yet - after SB4
    results)*. **Round 2** (on the end-of-SB4 extract): actual results, SU1
    reconfirmed and SU2 advised, no preps (owed ones shown in *Owes prep*),
    and - when the extract has the Summer registration columns - what they've
    registered beside the advice with an *Action* (:func:`_summer_action`).

    Runs the full Summer engine on each student (``offering`` from
    :func:`read_summer_offering_campus`) and keeps those whose transition to the
    University it brings forward: *Finish in Summer* (nothing left after it) or
    *Finish a semester earlier* (or more). Same picks as the full advice - the
    SU1 / SU2 columns show each subject in the one block it's advised in, an
    elective as "+1 elective", preps in their own column - plus when they'd
    finish without and with Summer. In Round 1 subjects they're enrolled in now
    count as passed, and so does what they can still register in SB4
    (:func:`_sb4_pick`) - a student SB4 finishes isn't listed. An active
    student with no SB3/SB4 registration in the file gets a *Registration
    check* flag but keeps the advice; ``as_at`` (the extract's date)
    goes in a first column when given. A student whose Progression Outcome is Exclusion goes in the
    *Excluded* group - listed for the coach, not advised. Each row carries the
    outcome (blanks labelled as in the Coach View's Study Status). A paused
    (Deferred / Leave of Absence) student stays in their group with an
    *Enrolment check* flag. A plan over ``SUMMER_NO_APPROVAL_CP`` says what's
    held in *PC approval* (:func:`summer_pc_by_program_zip` builds the files).
    Returns one row per candidate; empty frame if none.
    """
    names = load_subject_names()
    offerings = v2.load_offerings()
    df = _squeeze_headers(df)
    slot_map = v2.derive_slot_map(df)
    with_regs = summer_round in (ROUND_2, ROUND_3) and has_summer_registrations(df)
    other_enrol = _other_enrolment_notes(df)

    def label(code: str) -> str:
        return f"{code} — {names[code]}" if code in names else code

    rows = []
    for _, r in df.iterrows():
        outcome = "" if pd.isna(r.get("Progression Outcome")) else str(r.get("Progression Outcome")).strip()
        excluded = outcome in v2.STANDING_NO_ADVICE
        rr = r.copy()
        if excluded:  # judge them like anyone else; they're only listed, not advised
            rr["Progression Outcome"] = ""
        plan = advise_student_merged(rr, slot_map, offerings, session, offering,
                                     summer_round).get("_summer")
        if not plan or not plan["helps"]:
            continue
        r2_was = ""
        if summer_round == ROUND_3 and not plan["prep"]:
            # Round 3 is the prep round: with no prep advised there's only
            # something to send if the advice differs from what Round 2 said
            # (worked out again with the Round 2 rules of the time: every
            # block filled) - a subject no longer needed, or newly advised
            if excluded:
                continue
            was = advise_student_merged(rr, slot_map, offerings, session, offering, ROUND_2,
                                        smallest=False).get("_summer") or {}
            was_items = _plan_items(was) if was.get("helps") else []
            if was_items == _plan_items(plan):
                continue
            r2_was = (", ".join(c if c.startswith("+") else label(c) for c in was_items)
                      or R2_WAS_NOTHING)
        program = str(r["PROGRAM_CD"]).split(".")[0]
        campus = "" if pd.isna(r.get("CAMP_CODE")) else str(r.get("CAMP_CODE")).strip()
        _, template = calc.classify(r, program in calc.NURSING_PROGRAMS)
        group = (EARLY_GROUP_EXCLUDED if excluded
                 else EARLY_GROUP_FINISH if plan["finishes"] else EARLY_GROUP_EARLIER)
        held = [] if excluded else _pc_hold(plan)
        reg_prep, reg_blocks = _summer_registered(r) if with_regs else ([], {})
        action = (_summer_action(plan, program, session, outcome, reg_prep, reg_blocks,
                                 _preps_in_progress(r, program), summer_round)
                  if with_regs and not excluded else ("", ""))
        rows.append({
            "STUDENT_ID": r["STUDENT_ID"],
            "FIRST_NAME": r.get("FIRST_NAME"), "LAST_NAME": r.get("LAST_NAME"),
            "PREFERRED_NAME": r.get("PREFERRED_NAME"),
            "INSTITUTION_EMAIL_ADDRESS": r.get("INSTITUTION_EMAIL_ADDRESS"),
            COACH_COL: r.get("Coach"), "PROGRAM_CD": program, "CAMP_CODE": campus,
            "COMMENCEMENT_PERIOD": r.get("COMMENCEMENT_PERIOD"),
            EARLY_OUTCOME_COL: _study_status(outcome, template, r.get(STUDY_PATH_COL)),
            EARLY_GROUP_COL: group,
            EARLY_PAUSED_COL: (
                f"PAUSED ({str(r.get(STUDY_PATH_COL)).strip()}) - confirm they're returning first"
                if is_paused(r.get(STUDY_PATH_COL)) else ""),
            EARLY_REG_CHECK_COL: (
                EARLY_REG_CHECK if not is_paused(r.get(STUDY_PATH_COL))
                and not _registered_codes(r, 3) and not _registered_codes(r, 4) else ""),
            OTHER_ENROL_COL: other_enrol.get((r["STUDENT_ID"], program), ""),
            **{col: ", ".join(c if c == _ELECTIVE else label(c) for c in plan[blk])
               for blk, col in EARLY_CATCHUP_COLS.items()},
            EARLY_CATCHUP_NOBLOCK_COL: ", ".join(label(c) for c in plan[""]),
            EARLY_PREP_COL: ", ".join(label(c) for c in plan["prep"]),
            EARLY_PREP_LATER_COL: ", ".join(label(c) for c in plan["prep_owed"]),
            EARLY_BOTH_PREPS_COL: (BOTH_PREPS_NOTE if len(plan["prep_owed"]) == 2
                                   and len(plan["prep"]) < 2 else ""),
            R2_WAS_COL: r2_was,
            EARLY_NOT_NEEDED_COL: ", ".join(
                c if c.startswith("+") else label(c) for c in plan.get("not_needed", [])),
            EARLY_PREP_DEPENDS_COL: (
                f"Finish depends on adding {label(plan['prep_needed'])} in Round 3 (after Spring "
                f"results) - {plan['cp'] + _CP_PREP}cp, "
                + ("a rule waiver" if plan["cp"] + _CP_PREP > SUMMER_CAP_CP else "PC approval")
                if plan.get("prep_needed") else ""),
            R2_REG_COLS["prep"]: ", ".join(reg_prep),
            **{R2_REG_COLS[b]: ", ".join(reg_blocks.get(b, [])) for b in EARLY_CATCHUP_COLS},
            ACTION_COL: action[0], ACTION_DETAIL_COL: action[1],
            EARLY_CP_COL: plan["cp"],
            EARLY_APPROVAL_COL: (
                f"Needs PC approval ({plan['cp']}cp) - advise prep only, hold "
                + ", ".join(held) if held and not _needs_waiver(plan) else ""),
            EARLY_WAIVER_COL: (
                f"Needs a rule waiver ({plan['cp']}cp) - register {plan['prep'][0]} now, hold "
                + ", ".join(held) if held and _needs_waiver(plan) else ""),
            EARLY_ALT_COL: plan["alt"],
            EARLY_OTHER_CAMPUS_COL: "; ".join(
                f"{label(c)} ({', '.join(camps)})" for c, camps in plan["other_campus"].items()),
            EARLY_WITHOUT_COL: plan["without"],
            EARLY_WITH_COL: plan["with"],
            EARLY_OUTSTANDING_COL: ", ".join(_owed_with_sb4(plan["owed"], plan.get("sb4", ""))),
        })
    reg_cols = [R2_REG_COLS["prep"], *(R2_REG_COLS[b] for b in EARLY_CATCHUP_COLS),
                ACTION_COL, ACTION_DETAIL_COL]
    cols = ["STUDENT_ID", "FIRST_NAME", "LAST_NAME", "PREFERRED_NAME",
            "INSTITUTION_EMAIL_ADDRESS", COACH_COL, "PROGRAM_CD", "CAMP_CODE",
            "COMMENCEMENT_PERIOD", EARLY_OUTCOME_COL, EARLY_GROUP_COL, EARLY_PAUSED_COL,
            EARLY_REG_CHECK_COL, OTHER_ENROL_COL, *EARLY_CATCHUP_COLS.values(), EARLY_CATCHUP_NOBLOCK_COL,
            EARLY_NOT_NEEDED_COL, R2_WAS_COL, EARLY_PREP_COL, EARLY_PREP_LATER_COL, EARLY_PREP_DEPENDS_COL, EARLY_BOTH_PREPS_COL,
            *reg_cols, EARLY_CP_COL, EARLY_APPROVAL_COL, EARLY_WAIVER_COL, EARLY_ALT_COL,
            EARLY_OTHER_CAMPUS_COL, EARLY_WITHOUT_COL, EARLY_WITH_COL, EARLY_OUTSTANDING_COL]
    out = pd.DataFrame(rows, columns=cols)
    if summer_round == ROUND_2:
        # block subjects only, at most 20cp: nothing to approve yet
        out = out.drop(columns=[EARLY_PREP_COL, EARLY_APPROVAL_COL, EARLY_WAIVER_COL,
                                EARLY_BOTH_PREPS_COL] + ([] if with_regs else reg_cols))
        out = out.rename(columns={EARLY_CATCHUP_COLS["SU1"]: EARLY_SU1_RECONFIRM_COL})
    elif summer_round == ROUND_3:
        # the prep is the advice, on top of the block subjects
        out = out.drop(columns=[EARLY_PREP_LATER_COL, EARLY_PREP_DEPENDS_COL]
                       + ([] if with_regs else reg_cols))
        moved = (EARLY_PREP_COL, *EARLY_CATCHUP_COLS.values(), EARLY_NOT_NEEDED_COL, R2_WAS_COL)
        order = [c for c in out.columns if c not in moved]
        at = order.index(EARLY_REG_CHECK_COL) + 1
        out = out[order[:at] + list(moved) + order[at:]]
    else:
        out = out.drop(columns=[EARLY_PREP_LATER_COL, EARLY_PREP_DEPENDS_COL, EARLY_BOTH_PREPS_COL,
                                EARLY_WAIVER_COL, *reg_cols])
        out = out.rename(columns={EARLY_CATCHUP_COLS["SU2"]: EARLY_SU2_LATER_COL})
    if as_at:
        out.insert(0, EARLY_AS_AT_COL, as_at)
    for optional in (EARLY_CATCHUP_NOBLOCK_COL, EARLY_ALT_COL, EARLY_OTHER_CAMPUS_COL,
                     EARLY_NOT_NEEDED_COL, R2_WAS_COL, EARLY_BOTH_PREPS_COL, OTHER_ENROL_COL, EARLY_PREP_DEPENDS_COL, EARLY_WAIVER_COL):
        if optional in out and not out[optional].astype(bool).any():
            out = out.drop(columns=optional)
    for col in (EARLY_SU1_RECONFIRM_COL, *EARLY_CATCHUP_COLS.values(), EARLY_SU2_LATER_COL,
                EARLY_CATCHUP_NOBLOCK_COL, EARLY_PREP_COL):
        if col in out:
            out[col] = out[col].replace("", NO_ADVICE_TEXT)
    if len(out):
        order = {g: i for i, g in enumerate(EARLY_GROUPS)}
        out = (out.assign(_g=out[EARLY_GROUP_COL].map(order))
                  .sort_values(["_g", COACH_COL, "LAST_NAME"])
                  .drop(columns="_g").reset_index(drop=True))
    return out


def summer_demand(shortlist: pd.DataFrame) -> pd.DataFrame:
    """How many listed students need each Summer subject, by campus - for
    checking the offering against demand. One row per (block, subject): the
    block columns present in ``shortlist`` (an elective counts as "Elective",
    preps under "Prep"), a column per campus and a Total. Excluded students
    aren't counted."""
    names = load_subject_names()
    blocks = [(EARLY_CATCHUP_COLS["SU1"], "SU1"), (EARLY_SU1_RECONFIRM_COL, "SU1"),
              (EARLY_CATCHUP_COLS["SU2"], "SU2"),
              (EARLY_SU2_LATER_COL, "SU2 (after SB4 results)"),
              (EARLY_CATCHUP_NOBLOCK_COL, "Block not listed"), (EARLY_PREP_COL, "Prep")]
    live = shortlist[shortlist[EARLY_GROUP_COL] != EARLY_GROUP_EXCLUDED]
    recs = []
    for col, blk in blocks:
        if col not in live:
            continue
        for _, r in live.iterrows():
            cell = str(r[col] or "")
            items = _SUBJECT_CODE_RE.findall(cell) + (["Elective"] if _ELECTIVE in cell else [])
            recs += [{"Block": blk, "Subject": c, "Campus": r["CAMP_CODE"] or "?"} for c in items]
    if not recs:
        return pd.DataFrame(columns=["Block", "Subject", "Subject name", "Total"])
    t = pd.crosstab([pd.Series([x["Block"] for x in recs], name="Block"),
                     pd.Series([x["Subject"] for x in recs], name="Subject")],
                    pd.Series([x["Campus"] for x in recs], name="Campus"))
    t["Total"] = t.sum(axis=1)
    t = t.reset_index()
    t.columns.name = None
    t.insert(2, "Subject name", t["Subject"].map(lambda c: names.get(c, "")))
    order = {b: i for i, (_, b) in enumerate(blocks)}
    return (t.assign(_b=t["Block"].map(order)).sort_values(["_b", "Total"], ascending=[True, False])
             .drop(columns="_b").reset_index(drop=True))


def extract_date(filename: str) -> str:
    """The extract date in a progression file's name ("20260923 Mid Semester
    Re-reg - SB2 End.xlsx" -> "23 Sep 2026"); ``""`` if there isn't one."""
    from datetime import datetime

    for m in re.finditer(r"(?<!\d)(20\d{6})(?!\d)", str(filename or "")):
        try:
            return datetime.strptime(m.group(1), "%Y%m%d").strftime("%d %b %Y").lstrip("0")
        except ValueError:
            continue
    return ""


def summer_early_prep_split(shortlist: pd.DataFrame) -> tuple[pd.DataFrame, pd.DataFrame]:
    """The listed students (not Excluded) split on *Summer prep*: ``(needs
    prep, no prep)``. A student with a prep AND catch-up subjects is in the
    first. SU2 advises no preps, so there everyone is in the second."""
    live = shortlist[shortlist[EARLY_GROUP_COL] != EARLY_GROUP_EXCLUDED]
    if EARLY_PREP_COL not in live:
        return live.iloc[0:0], live
    has_prep = live[EARLY_PREP_COL].fillna("").astype(str).str.contains(_SUBJECT_CODE_RE)
    return live[has_prep], live[~has_prep]


def summer_pc_approval(shortlist: pd.DataFrame) -> pd.DataFrame:
    """The listed students whose Summer plan needs the PC's approval (not
    Excluded - those never get a *PC approval* flag). SU2 advises no preps, so
    nobody there."""
    if EARLY_APPROVAL_COL not in shortlist:
        return shortlist.iloc[0:0]
    return shortlist[shortlist[EARLY_APPROVAL_COL].fillna("").astype(str).str.strip().astype(bool)]


def summer_rule_waiver(shortlist: pd.DataFrame) -> pd.DataFrame:
    """Round 3: the listed students whose plan is over ``SUMMER_CAP_CP`` and so
    needs a rule waiver (kept out of the PC files)."""
    if EARLY_WAIVER_COL not in shortlist:
        return shortlist.iloc[0:0]
    return shortlist[shortlist[EARLY_WAIVER_COL].fillna("").astype(str).str.strip().astype(bool)]


def summer_pc_by_program_zip(shortlist: pd.DataFrame) -> bytes:
    """The students needing approval as a ``.zip`` of one ``.xlsx`` per program,
    to send to each PC: the proposed plan, when they'd finish without and with
    it, and a *PC decision* dropdown (``PC_DECISIONS``) plus *PC comments* to
    fill in. Layout kept plain so the returned files can be read back."""
    import io
    import zipfile

    from openpyxl.worksheet.datavalidation import DataValidation

    keep = [c for c in (
        "STUDENT_ID", "FIRST_NAME", "LAST_NAME", "PREFERRED_NAME", COACH_COL, "PROGRAM_CD",
        "CAMP_CODE", EARLY_OUTCOME_COL, EARLY_GROUP_COL, EARLY_PAUSED_COL, EARLY_REG_CHECK_COL,
        EARLY_PREP_COL, *EARLY_CATCHUP_COLS.values(), EARLY_SU2_LATER_COL,
        EARLY_CATCHUP_NOBLOCK_COL, EARLY_CP_COL, EARLY_WITHOUT_COL, EARLY_WITH_COL,
        EARLY_OUTSTANDING_COL) if c in shortlist]
    pc = summer_pc_approval(shortlist)[keep].assign(**{PC_DECISION_COL: "", PC_COMMENTS_COL: ""})
    # the SU1 file's wording is for coaches; here an SU2 pick is just part of the plan
    pc = pc.rename(columns={EARLY_SU2_LATER_COL: EARLY_CATCHUP_COLS["SU2"]})
    zip_buf = io.BytesIO()
    with zipfile.ZipFile(zip_buf, "w", zipfile.ZIP_DEFLATED) as zf:
        for program, group in pc.groupby("PROGRAM_CD", sort=True):
            buffer = io.BytesIO()
            with pd.ExcelWriter(buffer, engine="openpyxl") as writer:
                group.to_excel(writer, sheet_name="PC approval", index=False)
                ws = writer.sheets["PC approval"]
                col = ws.cell(row=1, column=group.columns.get_loc(PC_DECISION_COL) + 1).column_letter
                dv = DataValidation(type="list", formula1=f'"{",".join(PC_DECISIONS)}"', allow_blank=True)
                ws.add_data_validation(dv)
                dv.add(f"{col}2:{col}{len(group) + 1}")
            zf.writestr(f"{_safe_filename(str(program))}.xlsx", buffer.getvalue())
    return zip_buf.getvalue()


# Summer registration check: what students are actually registered in. Reads
# only the Summer columns, so it works on a file with no usable Status columns.
_REG_PREP_COLS = ("Summer Code", "Summer Registration")
_REG_BLOCK_COLS = {"SU1": ("Summer Block 1 code", "Summer Block 1 Registration"),
                   "SU2": ("Summer Block 2 code", "Summer Block 2 Registration")}
REG_PREP_COL = "Summer prep registered"
REG_BLOCK_COLS = {"SU1": "SU1 registered", "SU2": "SU2 registered"}
REG_CP_COL = "Registered CP"
REG_CHECK_COL = "Load check"
REG_WAIVER_COL = "Rule waiver registration"


def _squeeze_headers(df: pd.DataFrame) -> pd.DataFrame:
    """``df`` with runs of spaces in its headers closed up ("Summer  Registration")."""
    return df.rename(columns=lambda c: " ".join(str(c).split()))


def has_summer_registrations(df: pd.DataFrame) -> bool:
    """Does this extract carry the Summer registration columns?"""
    cols = set(_squeeze_headers(df).columns)
    return all(c in cols for pair in (_REG_PREP_COLS, *_REG_BLOCK_COLS.values()) for c in pair)


def has_progress_statuses(df: pd.DataFrame) -> bool:
    """Do the Status columns say who has passed what? Without a single
    "Completed", "Currently Registered" or bare 1, everyone reads as owing
    everything, so the advice can't be trusted."""
    cells = df[v2.ALL_SLOTS].astype(str).stack().str.strip()
    return bool(cells.str.contains(r"Completed$|Currently Registered|^1(?:\.0)?$", regex=True).any())


def summer_registration_check(df: pd.DataFrame) -> pd.DataFrame:
    """One row per student registered in Summer, heaviest load first, with
    their CP (prep 15cp, block subject 10cp) and a *Load check* over
    ``SUMMER_NO_APPROVAL_CP`` or ``SUMMER_CAP_CP``, or a Conditional Enrolment
    student in more than ``CE_SUMMER_SUBJECTS``. It shows who is over, not
    who was approved: there are no PC decisions to compare with here."""
    rows = []
    for _, r in _squeeze_headers(df).iterrows():
        prep = _registered_in(r, *_REG_PREP_COLS)
        blocks = {b: _registered_in(r, *cols) for b, cols in _REG_BLOCK_COLS.items()}
        n_block = sum(len(codes) for codes in blocks.values())
        if not prep and not n_block:
            continue
        cp = _CP_PREP * len(prep) + _CP_MODULAR * n_block
        ce = str(r.get("Progression Outcome") or "").strip() in v2.STANDING_MAX_BLOCKS
        waiver = [c for pair in (_REG_PREP_COLS, *_REG_BLOCK_COLS.values())
                  for c in _registered_in(r, *pair) if "Rule Waiver" in str(r.get(pair[1]))]
        rows.append({
            "STUDENT_ID": r["STUDENT_ID"],
            "FIRST_NAME": r.get("FIRST_NAME"), "LAST_NAME": r.get("LAST_NAME"),
            "PREFERRED_NAME": r.get("PREFERRED_NAME"),
            "INSTITUTION_EMAIL_ADDRESS": r.get("INSTITUTION_EMAIL_ADDRESS"),
            COACH_COL: r.get("Coach"), "PROGRAM_CD": str(r["PROGRAM_CD"]).split(".")[0],
            "CAMP_CODE": r.get("CAMP_CODE"), STUDY_PATH_COL: r.get(STUDY_PATH_COL),
            EARLY_OUTCOME_COL: r.get("Progression Outcome"),
            REG_PREP_COL: ", ".join(prep),
            **{REG_BLOCK_COLS[b]: ", ".join(codes) for b, codes in blocks.items()},
            REG_CP_COL: cp,
            REG_CHECK_COL: (f"Conditional Enrolment - {CE_SUMMER_SUBJECTS} Summer subject only"
                            if ce and len(prep) + n_block > CE_SUMMER_SUBJECTS
                            else f"Over the {SUMMER_CAP_CP}cp limit" if cp > SUMMER_CAP_CP
                            else f"Over {SUMMER_NO_APPROVAL_CP}cp - needs PC approval"
                            if cp > SUMMER_NO_APPROVAL_CP else ""),
            REG_WAIVER_COL: ", ".join(waiver),
        })
    cols = ["STUDENT_ID", "FIRST_NAME", "LAST_NAME", "PREFERRED_NAME", "INSTITUTION_EMAIL_ADDRESS",
            COACH_COL, "PROGRAM_CD", "CAMP_CODE", STUDY_PATH_COL, EARLY_OUTCOME_COL, REG_PREP_COL,
            *REG_BLOCK_COLS.values(), REG_CP_COL, REG_CHECK_COL, REG_WAIVER_COL]
    out = pd.DataFrame(rows, columns=cols)
    return out.sort_values([REG_CP_COL, COACH_COL, "LAST_NAME"],
                           ascending=[False, True, True]).reset_index(drop=True)


def summer_registration_flagged(check: pd.DataFrame) -> pd.DataFrame:
    """The rows of :func:`summer_registration_check` with a *Load check* flag."""
    return check[check[REG_CHECK_COL].fillna("").astype(bool)]


def summer_registration_workbook(check: pd.DataFrame) -> bytes:
    """``check`` as an ``.xlsx``: students with a *Load check* flag first,
    everyone registered on a second tab."""
    import io

    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as w:
        summer_registration_flagged(check).to_excel(w, sheet_name="To check", index=False)
        check.to_excel(w, sheet_name="All registered", index=False)
    return buf.getvalue()


def _last_gedu(row: pd.Series, program: str, session: str, slot_map: dict) -> str:
    """The one GEDU subject (prep or core) this student still owes, if that's
    all they owe on results alone and they aren't enrolled in it now. Unlike
    the Summer advice, nothing they're enrolled in counts as passed."""
    ref = calc._ref().get(program, {})
    if not ref.get("prep1") or calc._elective_count(row):
        return ""
    srow = calc.remap_statuses(row, program, session, slot_map)
    subj = calc.subjects_for(program, session)
    owed = [(srow.get(f"Subject {p} Status"), subj[str(p)]) for p in range(1, 9) if subj.get(str(p))]
    owed += [(row.get(slot), ref[key]) for slot, key in (("Prep 1 Status", "prep1"), ("Prep 2 Status", "prep2"))
             if ref.get(key)]
    owed = [(status, code) for status, code in owed if calc._is_outstanding(status)]
    if len(owed) != 1:
        return ""
    status, code = owed[0]
    if (not code.startswith("GEDU") or "Currently Registered" in str(status)
            or code in {*_registered_codes(row, 3), *_registered_codes(row, 4)}):
        return ""
    return code


def summer_one_gedu(df: pd.DataFrame, shortlist: pd.DataFrame, session: str) -> pd.DataFrame:
    """Round 1b: the listed students (not Excluded) one GEDU subject from
    finishing, with that subject and their CP completed, most complete last -
    so ``ROUND_1B_CP`` (one prep left) comes first. Same columns as the
    shortlist otherwise, so its workbook and coach split work on this too."""
    slot_map = v2.derive_slot_map(df)
    last = {}
    for _, r in df.iterrows():
        program = str(r["PROGRAM_CD"]).split(".")[0]
        code = _last_gedu(r, program, session, slot_map)
        if code:
            last[(r["STUDENT_ID"], program)] = code
    live = shortlist[shortlist[EARLY_GROUP_COL] != EARLY_GROUP_EXCLUDED]
    codes = [last.get(k, "") for k in zip(live["STUDENT_ID"], live["PROGRAM_CD"])]
    out = live[[bool(c) for c in codes]].copy()
    picked = [c for c in codes if c]
    preps = {calc._ref()[p][k] for p in out["PROGRAM_CD"] for k in ("prep1", "prep2")}
    at = out.columns.get_loc(EARLY_GROUP_COL) + 1
    out.insert(at, EARLY_LAST_GEDU_COL, picked)
    out.insert(at + 1, EARLY_CP_DONE_COL,
               [_DIPLOMA_CP - (_CP_PREP if c in preps else _CP_MODULAR) for c in picked])
    return out.sort_values([EARLY_CP_DONE_COL, COACH_COL, "LAST_NAME"]).reset_index(drop=True)


def summer_early_workbook(shortlist: pd.DataFrame, sheet_name: str) -> bytes:
    """``shortlist`` as an ``.xlsx``: the advice on ``sheet_name``, Excluded
    students (if any) on their own tab, and a Demand tab for the rest."""
    import io

    is_excl = shortlist[EARLY_GROUP_COL] == EARLY_GROUP_EXCLUDED
    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as w:
        shortlist[~is_excl].to_excel(w, sheet_name=_safe_sheet_name(sheet_name), index=False)
        if is_excl.any():
            shortlist[is_excl].to_excel(w, sheet_name="Excluded", index=False)
        summer_demand(shortlist).to_excel(w, sheet_name="Demand", index=False)
    return buf.getvalue()


def summer_early_by_coach_zip(shortlist: pd.DataFrame) -> bytes:
    """The early-advice shortlist as a ``.zip`` of one ``.xlsx`` per coach, a tab
    per group (Excluded on its own tab), so each SSC gets their own candidates."""
    import io
    import zipfile

    cv = shortlist.copy()
    cv["_coach"] = cv[COACH_COL].fillna("").astype(str).str.strip().replace("", _NO_COACH)
    zip_buf = io.BytesIO()
    with zipfile.ZipFile(zip_buf, "w", zipfile.ZIP_DEFLATED) as zf:
        for coach, group in cv.groupby("_coach", sort=True):
            buffer = io.BytesIO()
            with pd.ExcelWriter(buffer, engine="openpyxl") as writer:
                wrote = False
                for grp_name in EARLY_GROUPS:
                    sub = group[group[EARLY_GROUP_COL] == grp_name].drop(columns=["_coach"])
                    if len(sub):
                        sub.to_excel(writer, sheet_name=_safe_sheet_name(grp_name), index=False)
                        wrote = True
                if not wrote:
                    group.iloc[0:0].drop(columns=["_coach"]).to_excel(
                        writer, sheet_name="No candidates", index=False)
            zf.writestr(f"{_safe_filename(coach)}.xlsx", buffer.getvalue())
    return zip_buf.getvalue()


def summer_come_back(
    df: pd.DataFrame, offering: dict[str, set[str]], session: str = "26 SUM", as_at: str = "",
) -> pd.DataFrame:
    """Round 2b - students to tell to come back in Autumn (template 2b): an
    active or paused student (not Excluded) who **failed** a subject in SB3 or
    SB4 and whom Summer doesn't bring forward. *Why Autumn* separates the two
    cases (Josiah, 2026-11-16): ``COME_BACK_PROJECTED`` - had they passed what
    they failed (what Round 1 assumed) Summer would have helped, so the Round
    1 advice no longer holds; ``COME_BACK_NEEDS_AUTUMN`` - Summer never brought
    their finish forward. Students Summer does help are on the 2a list, not
    here; a student with nothing left to pass isn't listed. With the Summer
    registration columns in the extract, what they've registered is shown with
    *Action* = Drop, so the coach knows to talk them out of it."""
    names = load_subject_names()
    offerings = v2.load_offerings()
    df = _squeeze_headers(df)
    slot_map = v2.derive_slot_map(df)
    with_regs = has_summer_registrations(df)
    other_enrol = _other_enrolment_notes(df)

    def label(code: str) -> str:
        return f"{code} — {names[code]}" if code in names else code

    rows = []
    for _, r in df.iterrows():
        outcome = "" if pd.isna(r.get("Progression Outcome")) else str(r.get("Progression Outcome")).strip()
        if outcome in v2.STANDING_NO_ADVICE:
            continue
        failed = _failed_in_blocks(r, (3, 4))
        if not failed:
            continue
        program = str(r["PROGRAM_CD"]).split(".")[0]
        out = advise_student_merged(r, slot_map, offerings, session, offering, ROUND_2)
        plan = out.get("_summer")
        if not plan or plan["helps"] or not plan["owed"]:
            continue
        # Round 1 assumed these passed: would Summer have helped then?
        ref = calc._ref().get(program, {})
        preps = {ref.get("prep1"), ref.get("prep2")} - {None}
        own = set(calc.subjects_for(program, session).values())
        codes = [c for c, _ in failed if c in own]
        prep_codes = [c for c, _ in failed if c in preps]
        electives = sum(1 for c, _ in failed if c not in own and c not in preps)
        assumed = _mark_passed(r, program, slot_map, codes, prep_codes, electives)
        then = advise_student_merged(assumed, slot_map, offerings, session, offering, ROUND_2).get("_summer")
        why = COME_BACK_PROJECTED if then and then["helps"] else COME_BACK_NEEDS_AUTUMN
        _, template = calc.classify(r, program in calc.NURSING_PROGRAMS)
        reg_prep, reg_blocks = _summer_registered(r) if with_regs else ([], {})
        registered = reg_prep or any(reg_blocks.values())
        rows.append({
            "STUDENT_ID": r["STUDENT_ID"],
            "FIRST_NAME": r.get("FIRST_NAME"), "LAST_NAME": r.get("LAST_NAME"),
            "PREFERRED_NAME": r.get("PREFERRED_NAME"),
            "INSTITUTION_EMAIL_ADDRESS": r.get("INSTITUTION_EMAIL_ADDRESS"),
            COACH_COL: r.get("Coach"), "PROGRAM_CD": program,
            "CAMP_CODE": "" if pd.isna(r.get("CAMP_CODE")) else str(r.get("CAMP_CODE")).strip(),
            "COMMENCEMENT_PERIOD": r.get("COMMENCEMENT_PERIOD"),
            EARLY_OUTCOME_COL: _study_status(outcome, template, r.get(STUDY_PATH_COL)),
            EARLY_GROUP_COL: EARLY_GROUP_COME_BACK,
            EARLY_PAUSED_COL: (
                f"PAUSED ({str(r.get(STUDY_PATH_COL)).strip()}) - confirm they're returning first"
                if is_paused(r.get(STUDY_PATH_COL)) else ""),
            OTHER_ENROL_COL: other_enrol.get((r["STUDENT_ID"], program), ""),
            COME_BACK_FAILED_COL: ", ".join(f"{label(c)} (Block {b})" for c, b in failed),
            COME_BACK_WHY_COL: why,
            R2_REG_COLS["prep"]: ", ".join(reg_prep),
            **{R2_REG_COLS[b]: ", ".join(reg_blocks.get(b, [])) for b in EARLY_CATCHUP_COLS},
            ACTION_COL: ACTION_DROP if registered else "",
            ACTION_DETAIL_COL: ("Registered in Summer - Summer doesn't bring their finish forward; "
                                "talk through dropping it" if registered else ""),
            EARLY_WITHOUT_COL: str(out.get(COMPLETION_COL) or "").replace(" (est.)", ""),
            EARLY_OUTSTANDING_COL: ", ".join(plan["owed"]),
        })
    cols = ["STUDENT_ID", "FIRST_NAME", "LAST_NAME", "PREFERRED_NAME",
            "INSTITUTION_EMAIL_ADDRESS", COACH_COL, "PROGRAM_CD", "CAMP_CODE",
            "COMMENCEMENT_PERIOD", EARLY_OUTCOME_COL, EARLY_GROUP_COL, EARLY_PAUSED_COL,
            OTHER_ENROL_COL, COME_BACK_FAILED_COL, COME_BACK_WHY_COL,
            R2_REG_COLS["prep"], *(R2_REG_COLS[b] for b in EARLY_CATCHUP_COLS),
            ACTION_COL, ACTION_DETAIL_COL, EARLY_WITHOUT_COL, EARLY_OUTSTANDING_COL]
    out = pd.DataFrame(rows, columns=cols)
    if not with_regs:
        out = out.drop(columns=[R2_REG_COLS["prep"], *(R2_REG_COLS[b] for b in EARLY_CATCHUP_COLS),
                                ACTION_COL, ACTION_DETAIL_COL])
    if not out[OTHER_ENROL_COL].astype(bool).any():
        out = out.drop(columns=OTHER_ENROL_COL)
    if as_at:
        out.insert(0, EARLY_AS_AT_COL, as_at)
    if len(out):
        out = out.sort_values([COME_BACK_WHY_COL, COACH_COL, "LAST_NAME"],
                              ascending=[False, True, True]).reset_index(drop=True)
    return out


# The Read-me tab: what each tab and column in a round's workbook means, so
# the coaching team isn't guessing (their Nov 2026 feedback asked for a
# glossary with the data). One row per entry.
ROUND_2_README = [
    ("Round 2", "After Spring Block 4 results, before Spring semester (prep) results. Advice is "
                "worked out from results alone - what a student has already registered in "
                "Summer never changes it; it's shown beside the advice instead."),
    ("Who is on 2a", "Students whose finish Summer brings forward: they finish in Summer, or a "
                     "semester earlier. SU1 is reconfirmed and SU2 advised. Block subjects only: "
                     "the prep result isn't in yet, so the prep is added on top in Round 3. "
                     "Summer is judged with that prep counted: where the early finish relies on "
                     f"it, '{EARLY_PREP_DEPENDS_COL}' says so."),
    ("Who is on 2b", "Students who failed a subject in SB3 or SB4 and whom Summer doesn't bring "
                     "forward, even with the prep added in Round 3. Nobody is on both tabs."),
    ("Not on either", "Students Summer doesn't help who passed SB3 and SB4: no Summer comms this "
                      "round. Students with nothing left to pass. Excluded students are on their "
                      "own tab for the coach, not contacted."),
    (f"Over {SUMMER_NO_APPROVAL_CP}cp", f"Two block subjects is {SUMMER_NO_APPROVAL_CP}cp, the most "
                                        "this round advises. The prep on top (Round 3) makes up to "
                                        f"{SUMMER_WAIVER_CAP_CP}cp: up to {SUMMER_CAP_CP}cp is a PC "
                                        f"approval, over {SUMMER_CAP_CP}cp a rule waiver."),
    ("Conditional Enrolment", f"{CE_SUMMER_SUBJECTS} Summer subject in all (10cp), no rule waiver. "
                              "A prep only when it's the last thing they owe (Round 3)."),
    ("Paused", "Deferred / Leave of Absence students stay listed with an Enrolment check flag: "
               "confirm they're returning before advising."),
    ("", ""),
    (EARLY_AS_AT_COL, "Date of the extract the advice is built on."),
    (EARLY_OUTCOME_COL, "Progression Outcome from the extract; blanks labelled."),
    (EARLY_GROUP_COL, f"{EARLY_GROUP_FINISH} / {EARLY_GROUP_EARLIER} on 2a; "
                      f"{EARLY_GROUP_COME_BACK} on 2b."),
    (EARLY_PAUSED_COL, "Set for a Deferred / Leave of Absence student."),
    (EARLY_REG_CHECK_COL, "No SB3/SB4 registration in the file. The advice stands if they're "
                          "still studying - check first."),
    (OTHER_ENROL_COL, "The student has another program row in the extract - its program, start, "
                      "standing and coach. Each row is advised on its own program: compare the two "
                      "(a program change, or Conditional Enrolment on the other row) before sending."),
    (EARLY_SU1_RECONFIRM_COL, "The Summer Block 1 subject to be in (advised in Round 1, "
                              "reconfirmed here). '+1 elective' = any elective in that block."),
    (EARLY_CATCHUP_COLS["SU2"], "The Summer Block 2 subject to register."),
    (EARLY_CATCHUP_NOBLOCK_COL, "A subject the offering list names no block for."),
    (EARLY_NOT_NEEDED_COL, "Runs in Summer, but the advised subjects already get the same finish "
                           "without it - take it next Autumn. Only the smallest plan is advised."),
    (EARLY_PREP_LATER_COL, "GEDU0016 / GEDU0017 still owed on results. Not advised this round - "
                           "the template says prep advice follows Spring results."),
    (EARLY_PREP_DEPENDS_COL, "The block subjects only bring the finish forward with this prep added "
                             f"in Round 3 - the total and its approval (PC up to {SUMMER_CAP_CP}cp, "
                             "rule waiver above). Without it they still lighten the load, not the finish."),
    (R2_REG_COLS["prep"], "Prep registered in the Summer session, from the extract."),
    (R2_REG_COLS["SU1"], "Registered in Summer Block 1, from the extract."),
    (R2_REG_COLS["SU2"], "Registered in Summer Block 2, from the extract."),
    (ACTION_COL, f"{ACTION_REGISTER}: nothing registered yet. {ACTION_OK}: registered as advised. "
                 f"{ACTION_CHANGE}: differs - see detail. On 2b, {ACTION_DROP}: registered in "
                 "Summer although it doesn't help."),
    (ACTION_DETAIL_COL, "Each block to register or query; a registered prep is noted for Round 3."),
    (EARLY_CP_COL, "Credit points the advice adds up to (block subject 10cp, prep 15cp)."),
    (EARLY_ALT_COL, "Conditional Enrolment: the other choice for their one Summer subject."),
    (EARLY_OTHER_CAMPUS_COL, "A needed subject that only runs at another campus - rule waiver."),
    (EARLY_WITHOUT_COL, "Estimated finish without Summer."),
    (EARLY_WITH_COL, "Estimated finish with the Summer advice."),
    (EARLY_OUTSTANDING_COL, "Everything still to pass, on results."),
    (COME_BACK_FAILED_COL, "2b: the SB3/SB4 subjects with a non-pass grade."),
    (COME_BACK_WHY_COL, f"2b: '{COME_BACK_PROJECTED}' or '{COME_BACK_NEEDS_AUTUMN}'."),
]


def readme_frame(entries: list[tuple[str, str]]) -> pd.DataFrame:
    """``entries`` as the two-column Read-me tab."""
    return pd.DataFrame(entries, columns=["Tab / column", "Meaning"])


def summer_tabs_workbook(tabs: dict[str, pd.DataFrame], readme: pd.DataFrame | None = None,
                         demand_from: pd.DataFrame | None = None) -> bytes:
    """One ``.xlsx`` with a tab per entry of ``tabs`` (in order; an empty frame
    still gets its tab, so the coach sees it's empty rather than missing), a
    Demand tab from ``demand_from`` and the ``readme`` last."""
    import io

    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as w:
        for name, frame in tabs.items():
            frame.to_excel(w, sheet_name=_safe_sheet_name(name), index=False)
        if demand_from is not None:
            summer_demand(demand_from).to_excel(w, sheet_name="Demand", index=False)
        if readme is not None:
            readme.to_excel(w, sheet_name=README_TAB, index=False)
            ws = w.sheets[README_TAB]
            ws.column_dimensions["A"].width = 42
            ws.column_dimensions["B"].width = 110
    return buf.getvalue()


def summer_tabs_by_coach_zip(tabs: dict[str, pd.DataFrame], readme: pd.DataFrame | None = None) -> bytes:
    """``tabs`` as a ``.zip`` of one ``.xlsx`` per coach, each with the same
    tabs holding only that coach's students (a tab is left out when the coach
    has nobody on it; a coach on no tab at all isn't given a file)."""
    import io
    import zipfile

    def coach_of(frame: pd.DataFrame) -> pd.Series:
        return frame[COACH_COL].fillna("").astype(str).str.strip().replace("", _NO_COACH)

    coaches = sorted(set().union(*(set(coach_of(f)) for f in tabs.values() if len(f))))
    zip_buf = io.BytesIO()
    with zipfile.ZipFile(zip_buf, "w", zipfile.ZIP_DEFLATED) as zf:
        for coach in coaches:
            buffer = io.BytesIO()
            with pd.ExcelWriter(buffer, engine="openpyxl") as writer:
                for name, frame in tabs.items():
                    sub = frame[coach_of(frame) == coach] if len(frame) else frame
                    if len(sub):
                        sub.to_excel(writer, sheet_name=_safe_sheet_name(name), index=False)
                if readme is not None:
                    readme.to_excel(writer, sheet_name=README_TAB, index=False)
                    writer.sheets[README_TAB].column_dimensions["A"].width = 42
                    writer.sheets[README_TAB].column_dimensions["B"].width = 110
            zf.writestr(f"{_safe_filename(coach)}.xlsx", buffer.getvalue())
    return zip_buf.getvalue()


def round2_tabs(shortlist: pd.DataFrame, come_back: pd.DataFrame) -> dict[str, pd.DataFrame]:
    """The Round 2 workbook's tabs: 2a (not Excluded), 2b, Excluded."""
    is_excl = shortlist[EARLY_GROUP_COL] == EARLY_GROUP_EXCLUDED
    return {ROUND_2_TABS["2a"]: shortlist[~is_excl], ROUND_2_TABS["2b"]: come_back,
            "Excluded": shortlist[is_excl]}


ROUND_3_README = [
    ("Round 3", "After Spring semester (prep) results. The prep round: students who still owe "
                "GEDU0016 / GEDU0017 on results and whom Summer brings forward. Advice is worked "
                "out from results alone; what they've registered in Summer is shown beside it."),
    ("Who is on 3a", "A prep is advised. Students owing a prep whom Summer doesn't bring forward "
                     "aren't listed: nothing to send."),
    ("Who is on 3b", "No prep advised - none owed, or the finish doesn't need it - but the "
                     "advice differs from Round 2's: a subject (or elective) the finish doesn't "
                     "need, or Summer advice Round 2 missed. SU1 / SU2 show what to take; "
                     f"'{EARLY_NOT_NEEDED_COL}' what not to take in Summer; '{R2_WAS_COL}' what "
                     "Round 2 said. Students whose Round 2 advice stands aren't listed."),
    (R2_WAS_COL, "3b only: the Round 2 advice for this student, worked out again from this "
                 "extract with the Round 2 rules (every Summer block filled). Check it against "
                 "what was sent - results may have changed since. 'No Summer advice' = Round 2 "
                 "had nothing for them."),
    ("Prep on top", "The prep goes beside the Round 2 block subjects it still needs. The smallest "
                    "plan that gets the same finish is advised: where the prep alone (or the prep "
                    "and one subject) is enough, the other Round 2 subjects are dropped - see "
                    f"'{EARLY_NOT_NEEDED_COL}'. Where the Round 2 subjects get the finish without "
                    "the prep, it waits for Autumn (3b if a Round 2 subject is also dropped). "
                    f"Up to {SUMMER_WAIVER_CAP_CP}cp in all (prep 15 + two block "
                    f"subjects 20). Up to {SUMMER_NO_APPROVAL_CP}cp needs no approval; "
                    f"{SUMMER_NO_APPROVAL_CP + 1}-{SUMMER_CAP_CP}cp is a PC approval (PC files by "
                    f"program); over {SUMMER_CAP_CP}cp is a rule waiver (not in the PC files). "
                    "Either way the prep is registered now and the rest waits."),
    ("Both preps", "Both preps (30cp, a rule waiver) are advised only when no block subject goes "
                   "beside them. Otherwise one prep is advised and the other waits for Autumn."),
    ("Conditional Enrolment", f"{CE_SUMMER_SUBJECTS} Summer subject in all (10cp), no rule waiver. "
                              "The 15cp prep is advised only when it's the last thing they owe; "
                              "otherwise their one subject is a block subject or elective (Round 2) "
                              "and the prep waits for Autumn."),
    ("Paused", "Deferred / Leave of Absence students stay listed with an Enrolment check flag: "
               "confirm they're returning before advising."),
    ("", ""),
    (EARLY_AS_AT_COL, "Date of the extract the advice is built on."),
    (EARLY_OUTCOME_COL, "Progression Outcome from the extract; blanks labelled."),
    (EARLY_GROUP_COL, f"{EARLY_GROUP_FINISH} / {EARLY_GROUP_EARLIER}."),
    (EARLY_PAUSED_COL, "Set for a Deferred / Leave of Absence student."),
    (EARLY_REG_CHECK_COL, "No SB3/SB4 registration in the file. The advice stands if they're "
                          "still studying - check first."),
    (OTHER_ENROL_COL, "The student has another program row in the extract - its program, start, "
                      "standing and coach. Each row is advised on its own program: compare the two "
                      "(a program change, or Conditional Enrolment on the other row) before sending."),
    (EARLY_PREP_COL, "The prep(s) to register in the Summer session (template 3a's SUM Subject)."),
    (EARLY_CATCHUP_COLS["SU1"], "The Summer Block 1 subject beside the prep, if the finish needs one."),
    (EARLY_CATCHUP_COLS["SU2"], "The Summer Block 2 subject beside the prep, if the finish needs one."),
    (EARLY_CATCHUP_NOBLOCK_COL, "A subject the offering list names no block for."),
    (EARLY_NOT_NEEDED_COL, "Round 2 subjects (or a prep) the advice no longer needs: the rest gets "
                           "the same finish. Tell the student not to take them in Summer - next "
                           "Autumn instead. If registered, the Action detail says to drop them."),
    (EARLY_BOTH_PREPS_COL, "Both preps owed, one advised beside block subjects - the other waits."),
    (R2_REG_COLS["prep"], "Prep registered in the Summer session, from the extract."),
    (R2_REG_COLS["SU1"], "Registered in Summer Block 1, from the extract."),
    (R2_REG_COLS["SU2"], "Registered in Summer Block 2, from the extract."),
    (ACTION_COL, f"{ACTION_REGISTER}: nothing registered yet. {ACTION_OK}: registered as advised. "
                 f"{ACTION_CHANGE}: differs - see detail (register the prep, drop a block subject "
                 "the prep displaces or makes unnecessary, or a query)."),
    (ACTION_DETAIL_COL, "Each item to register, drop or query, and the approval note."),
    (EARLY_CP_COL, "Credit points the advice adds up to (prep 15cp, block subject 10cp)."),
    (EARLY_APPROVAL_COL, f"Set when the plan is {SUMMER_NO_APPROVAL_CP + 1}-{SUMMER_CAP_CP}cp: "
                         "register the prep, hold the rest for the PC. The PC files by program "
                         "carry the decision."),
    (EARLY_WAIVER_COL, f"Set when the plan is over {SUMMER_CAP_CP}cp (up to {SUMMER_WAIVER_CAP_CP}cp): "
                       "register the first prep, hold the rest until a rule waiver is approved. "
                       "Not in the PC files."),
    (EARLY_ALT_COL, "Conditional Enrolment: the other choice for their one Summer subject."),
    (EARLY_OTHER_CAMPUS_COL, "A needed subject that only runs at another campus - rule waiver."),
    (EARLY_WITHOUT_COL, "Estimated finish without Summer."),
    (EARLY_WITH_COL, "Estimated finish with the Summer advice."),
    (EARLY_OUTSTANDING_COL, "Everything still to pass, on results."),
]


def round3_tabs(shortlist: pd.DataFrame) -> dict[str, pd.DataFrame]:
    """The Round 3 workbook's tabs: 3a (a prep advised), 3b (no prep, a Round 2
    subject no longer needed), Excluded."""
    is_excl = shortlist[EARLY_GROUP_COL] == EARLY_GROUP_EXCLUDED
    has_prep = ~shortlist[EARLY_PREP_COL].isin(["", NO_ADVICE_TEXT])
    return {ROUND_3_TABS["3a"]: shortlist[~is_excl & has_prep],
            ROUND_3_TABS["3b"]: shortlist[~is_excl & ~has_prep],
            "Excluded": shortlist[is_excl]}


# ---------------------------------------------------------------------------
# Coach files: the by-coach split keeps only what the coach sends from. The
# full workbook (every column, Demand tab) stays the master copy.
# ---------------------------------------------------------------------------
COACH_ID_COLS = ["STUDENT_ID", "FIRST_NAME", "LAST_NAME", "PREFERRED_NAME",
                 "INSTITUTION_EMAIL_ADDRESS", COACH_COL, "PROGRAM_CD", "CAMP_CODE"]
COACH_PREP_COL = "Prep Subject"
COACH_SU1_COL = "SU1 Subject"
COACH_SU2_COL = "SU2 Subject"
COACH_ANY_BLOCK_COL = "Summer Subject (any block)"
# {round: {tab: [(source column, coach-file name), ...]}} - beside the ID columns.
# Round 3 keeps PC approval / Rule waiver: without them the coach would
# register a held subject. Round 2 keeps the note on a finish that needs the prep.
COACH_ADVICE_COLS = {
    ROUND_2: {
        ROUND_2_TABS["2a"]: [(EARLY_SU1_RECONFIRM_COL, COACH_SU1_COL),
                             (EARLY_CATCHUP_COLS["SU2"], COACH_SU2_COL),
                             (EARLY_CATCHUP_NOBLOCK_COL, COACH_ANY_BLOCK_COL),
                             (EARLY_PREP_DEPENDS_COL, EARLY_PREP_DEPENDS_COL)],
        ROUND_2_TABS["2b"]: [],
        "Excluded": [(EARLY_OUTCOME_COL, EARLY_OUTCOME_COL)],
    },
    ROUND_3: {
        ROUND_3_TABS["3a"]: [(EARLY_PREP_COL, COACH_PREP_COL),
                             (EARLY_CATCHUP_COLS["SU1"], COACH_SU1_COL),
                             (EARLY_CATCHUP_COLS["SU2"], COACH_SU2_COL),
                             (EARLY_CATCHUP_NOBLOCK_COL, COACH_ANY_BLOCK_COL),
                             (EARLY_NOT_NEEDED_COL, EARLY_NOT_NEEDED_COL),
                             (EARLY_APPROVAL_COL, EARLY_APPROVAL_COL),
                             (EARLY_WAIVER_COL, EARLY_WAIVER_COL)],
        ROUND_3_TABS["3b"]: [(EARLY_CATCHUP_COLS["SU1"], COACH_SU1_COL),
                             (EARLY_CATCHUP_COLS["SU2"], COACH_SU2_COL),
                             (EARLY_CATCHUP_NOBLOCK_COL, COACH_ANY_BLOCK_COL),
                             (EARLY_NOT_NEEDED_COL, EARLY_NOT_NEEDED_COL),
                             (R2_WAS_COL, R2_WAS_COL)],
        "Excluded": [(EARLY_OUTCOME_COL, EARLY_OUTCOME_COL)],
    },
}
# shown in a coach file only when some student on the tab has something in it
_COACH_OPTIONAL = (COACH_ANY_BLOCK_COL, EARLY_APPROVAL_COL, EARLY_WAIVER_COL, EARLY_PREP_DEPENDS_COL,
                   EARLY_NOT_NEEDED_COL)


def coach_tabs(tabs: dict[str, pd.DataFrame], summer_round: str) -> dict[str, pd.DataFrame]:
    """``tabs`` cut down for the coach files (``COACH_ADVICE_COLS``): the ID
    columns plus the advice, renamed. A column missing from the frame - or an
    optional one (``_COACH_OPTIONAL``) with nothing in it - is left out."""
    keep = COACH_ADVICE_COLS[summer_round]
    out = {}
    for name, frame in tabs.items():
        cols = {c: c for c in COACH_ID_COLS if c in frame}
        for src, dst in keep.get(name, []):
            if src not in frame:
                continue
            if dst in _COACH_OPTIONAL \
                    and not frame[src].fillna("").astype(str).str.strip().replace(NO_ADVICE_TEXT, "").any():
                continue
            cols[src] = dst
        out[name] = frame[list(cols)].rename(columns=cols)
    return out


COACH_ROUND_2_README = [
    ("Round 2", "After Spring Block 4 results. The advice is worked out from results."),
    (ROUND_2_TABS["2a"], "Summer brings their finish forward: they finish in Summer, or a semester "
                         "earlier. Block subjects only - the prep is added on top in Round 3, "
                         "after Spring results."),
    (ROUND_2_TABS["2b"], "They failed a subject in SB3 or SB4 and Summer doesn't bring their finish "
                         "forward, even with the prep: come back in Autumn."),
    ("Excluded", "Listed for reference only - not contacted. Progression Outcome says why."),
    ("", ""),
    (COACH_SU1_COL, "The Summer Block 1 subject to be in (advised in Round 1, reconfirmed here). "
                    "'+1 elective' = any elective in that block."),
    (COACH_SU2_COL, "The Summer Block 2 subject to register."),
    (COACH_ANY_BLOCK_COL, "Only shown if used: a subject to take in either Summer block."),
    (EARLY_PREP_DEPENDS_COL, "Only shown if used: the early finish relies on this prep being added "
                             "in Round 3 - with the total and whether it needs PC approval or a "
                             "rule waiver."),
    (NO_ADVICE_TEXT, "Nothing to register in that block."),
    ("Conditional Enrolment", f"{CE_SUMMER_SUBJECTS} Summer subject only - the advice already "
                              "allows for it. A prep only when it's the last thing they owe."),
]

COACH_ROUND_3_README = [
    ("Round 3", "After Spring semester (prep) results. Students who still owe a prep and whom "
                "Summer brings forward. The advice is worked out from results."),
    (ROUND_3_TABS["3a"], "A prep is advised, beside the Round 2 block subjects the finish still "
                         f"needs (up to {SUMMER_WAIVER_CAP_CP}cp). Both preps only when no block "
                         "subject is advised."),
    (ROUND_3_TABS["3b"], "No prep this Summer, but the advice has changed since Round 2: SU1 / "
                         "SU2 is what to take now, Not needed in Summer what to leave for next "
                         "Autumn (drop it if registered), Round 2 advised what they were told."),
    (R2_WAS_COL, "3b only: the Round 2 advice, worked out again from this extract - check it "
                 "against what was sent. 'No Summer advice' = Round 2 had nothing for them."),
    ("Excluded", "Listed for reference only - not contacted. Progression Outcome says why."),
    ("", ""),
    (COACH_PREP_COL, "The prep(s) to register in the Summer session."),
    (COACH_SU1_COL, "The Summer Block 1 subject beside the prep, if the finish needs one. "
                    "'+1 elective' = any elective in that block."),
    (COACH_SU2_COL, "The Summer Block 2 subject beside the prep, if the finish needs one."),
    (COACH_ANY_BLOCK_COL, "Only shown if used: a subject to take in either Summer block."),
    (EARLY_NOT_NEEDED_COL, "Only shown if used: advised in Round 2 (or a prep) but not needed - "
                           "the rest gets the same finish. Not in Summer; next Autumn."),
    (EARLY_APPROVAL_COL, f"{SUMMER_NO_APPROVAL_CP + 1}-{SUMMER_CAP_CP}cp: register the prep now, "
                         "and the rest only once the PC approves."),
    (EARLY_WAIVER_COL, f"Over {SUMMER_CAP_CP}cp: register the first prep now, and the rest only "
                       "once a rule waiver is approved."),
    (NO_ADVICE_TEXT, "Nothing to register in that block."),
    ("Conditional Enrolment", f"{CE_SUMMER_SUBJECTS} Summer subject only - the advice already "
                              "allows for it. A prep only when it's the last thing they owe."),
]


def build_advice(
    df: pd.DataFrame,
    session: str = DEFAULT_PLANNING_SESSION,
    offerings: dict | None = None,
    summer_subjects: set[str] | None = None,
    summer_round: str = "",
) -> pd.DataFrame:
    """Copy of ``df`` with the advice + completion + reason + source columns.
    ``summer_round`` (one of ``SUMMER_ROUNDS``) for a Summer target."""
    offerings = offerings or v2.load_offerings()
    slot_map = v2.derive_slot_map(df)

    cols = [*ADVICE_COLS, COMPLETION_COL, PRINCIPLE_COL, TEMPLATE_COL,
            WITHDRAWAL_COL, REASON_COL, SOURCE_COL]
    out = df.copy()
    for col in cols:
        out[col] = ""

    for idx, row in df.iterrows():
        r = advise_student_merged(row, slot_map, offerings, session, summer_subjects, summer_round)
        for col in cols:
            out.at[idx, col] = r[col]

    # A paused student's picks are provisional: what they WOULD take, not a
    # registration to action, so they are greyed the same way an already-running
    # block subject is. The subjects stay visible - a coach needs them for the
    # "are you coming back?" conversation.
    if STUDY_PATH_COL in out.columns:
        paused = out[STUDY_PATH_COL].map(is_paused)
        for col in ADVICE_COLS:
            out.loc[paused, col] = out.loc[paused, col].map(_grey_cell)

    from_block = rs.target_block(session)
    if from_block > 1:
        for b in range(from_block, 5):
            # registered now: a subject already dropped isn't shown
            out[REGISTERED_COLS[b]] = [", ".join(_registered_codes(r, b)) for _, r in out.iterrows()]
        out[REG_CHECK_COL] = [
            _registration_check(row, session, from_block) for _, row in out.iterrows()
        ]
    return out


def _block_reg_check(advice, registered: list[str], pattern: set[str]) -> str:
    """One block: ``""`` when the registration matches the advice, else what
    the coach needs to do about it."""
    adv = "" if pd.isna(advice) else str(advice).strip()
    if not adv or adv.startswith(_GREY) or adv == calc.NO_REGISTRATION:
        return f"drop {', '.join(registered)}" if registered else ""
    if adv == "+1 elective":
        if not registered:
            return "register an elective"
        if all(c in pattern for c in registered):
            return f"check {', '.join(registered)} (a course subject, elective advised)"
        return ""
    wanted = _SUBJECT_CODE_RE.findall(adv)
    if not registered:
        return f"register {', '.join(wanted)}"
    if set(wanted) & set(registered):
        return ""
    return f"check: registered {', '.join(registered)}, advised {', '.join(wanted)}"


def _registration_check(row: pd.Series, session: str, from_block: int) -> str:
    """Mid-semester: does what the student is registered in for Blocks
    from_block..4 match the advice? ``OK``, or a short to-do per block.

    Any registered subject that isn't one of the program's own subjects or
    preps is taken to be an elective. Electives aren't tied to a block: an
    elective advised in one block and taken in another block that has nothing
    advised counts as registered as advised. An advised prep the student isn't
    registered in comes first ("Prep: register GEDU0016")."""
    # what they're registered in now - a subject already dropped doesn't count
    registered = {b: _registered_codes(row, b) for b in range(from_block, 5)}
    if str(row.get(SOURCE_COL, "")).startswith(_SRC_EXCLUDED):
        regs = [c for b in registered.values() for c in b]
        return f"Excluded - registered in {', '.join(regs)}" if regs else "Excluded"
    if is_paused(row.get(STUDY_PATH_COL)):
        return "Paused - confirm they're returning first"
    program = str(row["PROGRAM_CD"]).split(".")[0]
    ref = calc._ref().get(program, {})
    pattern = set(calc.subjects_for(program, session).values()) | {ref.get("prep1"), ref.get("prep2")}
    # pair each "elective advised, nothing registered" block with a block that
    # has nothing advised but an elective registered - same elective, other block
    def adv(b):
        v = row.get(ADVICE_COLS[b])
        return "" if v is None or pd.isna(v) else str(v).strip()
    want = [b for b in range(from_block, 5) if adv(b) == "+1 elective" and not registered[b]]
    spare = [b for b in range(from_block, 5)
             if (not adv(b) or adv(b).startswith(_GREY) or adv(b) == calc.NO_REGISTRATION)
             and registered[b] and not any(c in pattern for c in registered[b])]
    matched = {b for pair in zip(want, spare) for b in pair}
    todo = [
        f"B{b}: {msg}" for b in range(from_block, 5)
        if b not in matched
        and (msg := _block_reg_check(row.get(ADVICE_COLS[b]), registered[b], pattern))
    ]
    prep_adv = "" if pd.isna(row.get(ADVICE_COLS[0])) else str(row.get(ADVICE_COLS[0]))
    if prep_adv and not prep_adv.startswith(_GREY):
        missing = [c for c in _SUBJECT_CODE_RE.findall(prep_adv) if c not in _preps_registered(row, program)]
        if missing:
            todo.insert(0, f"Prep: register {', '.join(missing)}")
    return "; ".join(todo) if todo else REG_OK


def _preps_registered(row: pd.Series, program: str) -> set[str]:
    """Preps the student is registered in right now: a ``Prep N Status`` of
    "… Currently Registered", or the ``Prep Subject code`` when ``Prep
    Registration`` shows a registration (the file often leaves the code blank,
    so the status is the main signal)."""
    taking = set(_preps_in_progress(row, program))
    reg = "" if pd.isna(row.get("Prep Registration")) else str(row.get("Prep Registration"))
    if "Registered" in reg:
        taking |= set(_SUBJECT_CODE_RE.findall(str(row.get("Prep Subject code") or "")))
    return taking


def _other_enrolments(advised: pd.DataFrame) -> list[str]:
    """Per row: a note naming the student's OTHER enrolment(s), or ``""``.

    After the loader drops exact duplicates, a student with more than one row is
    genuinely in two programs - so a coach can see that someone else is advising
    the same person, and that one of the two may simply never have been
    withdrawn from.
    """
    if "STUDENT_ID" not in advised.columns:
        return [""] * len(advised)

    def col(name):
        return (advised[name] if name in advised.columns
                else pd.Series([""] * len(advised), index=advised.index))

    rows = list(zip(advised["STUDENT_ID"], col("PROGRAM_CD"), col(COACH_COL)))
    by_id: dict = {}
    for i, (sid, _, _) in enumerate(rows):
        by_id.setdefault(sid, []).append(i)

    notes = []
    for i, (sid, _, _) in enumerate(rows):
        others = [j for j in by_id[sid] if j != i]
        if not others:
            notes.append("")
            continue
        bits = []
        for j in others:
            _, prog, coach = rows[j]
            prog = "" if pd.isna(prog) else str(prog).strip()
            coach = "" if pd.isna(coach) else str(coach).strip()
            bits.append(f"program {prog}" + (f" ({coach})" if coach else "") if prog else (coach or "another program"))
        notes.append("Also enrolled: " + "; ".join(bits))
    return notes


def is_paused(status) -> bool:
    """True for a student who is enrolled but not currently studying (Deferred /
    Leave of Absence), read straight off ``STUDY_PATH_STATUS``.

    Anything that isn't the recognised active value counts as paused, so a new
    status in a future extract lands on the check-enrolment tab rather than
    being assumed reachable. A blank (or a file with no such column) is treated
    as active, leaving the output as it was before this column existed.
    """
    text = "" if pd.isna(status) else str(status).strip()
    return bool(text) and text != ACTIVE_STATUS


def _study_status(outcome, template, status=None) -> str:
    """``Progression Outcome`` -> a label with no silent blanks.

    A blank is only a *problem* for an active student who commenced before this
    session - they sat the progression round and should have a decision. A
    commencing student has no decision yet, and a Deferred / Leave-of-Absence
    student was never in the round, so neither is flagged for review.
    """
    text = "" if pd.isna(outcome) else str(outcome).strip()
    if text:
        return text
    if str(template or "").strip() == "Commencing":
        return NOT_ASSESSED
    if is_paused(status):
        return NOT_ASSESSED_PAUSED
    return NO_OUTCOME


def build_coach_view(advised: pd.DataFrame) -> pd.DataFrame:
    """v2's slim readable sheet, plus the Earliest Completion + Advice Source.

    The status grid uses the calculator's outstanding/elective tests (not
    v2's) so the ✓/✗ marks line up with the advice the calculator produced.
    """
    base = advised[[c for c in v2.COACH_VIEW_COLUMNS if c in advised.columns]].copy()

    outcomes = (
        advised["Progression Outcome"] if "Progression Outcome" in advised.columns
        else pd.Series([None] * len(advised), index=advised.index)
    )
    statuses = (
        advised[STUDY_PATH_COL] if STUDY_PATH_COL in advised.columns
        else pd.Series([None] * len(advised), index=advised.index)
    )
    base[STUDY_STATUS_COL] = [
        _study_status(o, t, s)
        for o, t, s in zip(outcomes, advised[TEMPLATE_COL], statuses)
    ]
    base[OTHER_ENROL_COL] = _other_enrolments(advised)

    status = [
        v2._status(r, is_outstanding=calc._is_outstanding, elective_count=calc._elective_count)
        for _, r in advised.iterrows()
    ]
    base["Student Status"] = [s for s, _, _ in status]
    base["Progress Bar"] = [b for _, _, b in status]
    base["Progress"] = [g for _, g, _ in status]

    # Advice Source (which engine ran) is kept in the full sheet for debugging
    # but left off the Coach View - a coach doesn't need it.
    # Mid-semester: each block still to register gets what the student is
    # actually registered in beside the advice, then the Registration Check.
    advice_cols: list[str] = []
    for i, col in enumerate(ADVICE_COLS):
        advice_cols.append(col)
        if REGISTERED_COLS.get(i) in advised.columns:
            advice_cols.append(REGISTERED_COLS[i])
    if REG_CHECK_COL in advised.columns:
        advice_cols.append(REG_CHECK_COL)
    for col in [WITHDRAWAL_COL, TEMPLATE_COL, PRINCIPLE_COL, *advice_cols, COMPLETION_COL, REASON_COL]:
        base[col] = advised[col].values
    return base
