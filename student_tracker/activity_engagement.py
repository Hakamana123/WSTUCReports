"""Turn a vUWS activity export into the Engagement Report's inputs.

The Engagement Report was built on three Blackboard exports: the class
list (who's enrolled), the usage report (hits per student per day) and the
login report (last login, total logins). The activity export
(student_tracker/parsers/activity_log.py) has one row per click with a
timestamp, so the last two can be derived from it, and its ENROLLED rows
stand in for the class list when none is uploaded.

What changes compared with the login report:
  - "Last login" is the last click in THIS subject, not the last vUWS
    login anywhere. A student who logs in to vUWS but never opens the
    subject counts as never logged in.
  - "Total logins" is the number of visits: clicks closer together than
    `gap_minutes` count as one visit (same rule as the Student Tracker).
  - "Hits" are clicks in the export, which won't match usage-report hit
    counts exactly.
"""

from __future__ import annotations

import csv
from datetime import date

import pandas as pd

ROSTER_ENROLLED = "vUWS enrolment (activity export)"
ROSTER_GRADE_CENTRE = "Grade Centre"
ROSTER_LOG_ONLY = "students in the activity log only"


def grade_centre_names(file_bytes: bytes) -> dict[str, tuple[str, str]]:
    """{student_code: (first, last)} for available students in a Grade
    Centre export (UTF-16 tab-separated, despite the .xls name)."""
    text = file_bytes.decode("utf-16")
    rows = list(csv.reader(text.lstrip("﻿").splitlines(), delimiter="\t"))
    if not rows:
        return {}
    head = [h.strip().strip('"').lower() for h in rows[0]]

    def col(*names):
        for n in names:
            if n in head:
                return head.index(n)
        return None

    sid_i = col("username", "student id")
    first_i, last_i, avail_i = col("first name"), col("last name"), col("availability")
    if sid_i is None:
        return {}
    out = {}
    for r in rows[1:]:
        cell = lambda i: r[i].strip().strip('"') if i is not None and i < len(r) else ""
        sid = cell(sid_i)
        if not sid.isdigit():
            continue
        if avail_i is not None and cell(avail_i).lower() != "yes":
            continue
        out[sid] = (cell(first_i), cell(last_i))
    return out


def _split_name(full: str) -> tuple[str, str]:
    """'Given Family' -> (given, family). vUWS joins the two with a space,
    so a multi-word given name ends up partly in the surname; the Grade
    Centre's separate columns are used instead whenever available."""
    parts = str(full or "").split()
    if not parts:
        return "", ""
    return parts[0], " ".join(parts[1:])


def build_students(
    events: pd.DataFrame,
    roster: pd.DataFrame | None = None,
    gc_names: dict[str, tuple[str, str]] | None = None,
    exclude_surnames: set[str] = frozenset(),
) -> tuple[dict, str]:
    """Engagement Report `students` dict when no class list is uploaded.

    Who's enrolled, in order of preference: the export's ENROLLED rows,
    then the Grade Centre's available students, then everyone with a click
    (in which case students who never visited are missing). Returns
    (students, source) where source is one of the ROSTER_* labels.
    """
    log_names = (
        events.drop_duplicates("student_code").set_index("student_code")["student_name"].to_dict()
        if len(events) else {}
    )
    if roster is not None and len(roster):
        names = dict(zip(roster["student_code"], roster["display_name"]))
        source = ROSTER_ENROLLED
    elif gc_names:
        names = {sid: " ".join(p for p in fl if p) for sid, fl in gc_names.items()}
        source = ROSTER_GRADE_CENTRE
    else:
        names = log_names
        source = ROSTER_LOG_ONLY

    students = {}
    for sid, full in names.items():
        sid = str(sid).strip()
        if not sid.isdigit() or sid.startswith(("30", "96")):
            continue
        if gc_names and sid in gc_names:
            first, last = gc_names[sid]
        else:
            first, last = _split_name(full or log_names.get(sid, ""))
        if last in exclude_surnames:
            continue
        students[sid] = {
            "sid": sid, "first": first, "last": last,
            "course": "", "course_code": "",
            "discipline_subject": "", "discipline_class": "", "discipline_teacher": "",
            "email": "", "subject_code": "",
        }
    return students, source


def daily_hits(events: pd.DataFrame) -> dict[tuple[int, int, int], dict[str, int]]:
    """Clicks per student per Sydney calendar day, in the shape the
    Engagement Report's usage-file parser produces: {(y, m, d): {sid: n}}."""
    if events.empty:
        return {}
    day = events["ts"].dt.date
    counts = events.groupby([day, events["student_code"]]).size()
    out: dict[tuple[int, int, int], dict[str, int]] = {}
    for (d, sid), n in counts.items():
        out.setdefault((d.year, d.month, d.day), {})[sid] = int(n)
    return out


def login_summary(
    events: pd.DataFrame,
    student_codes,
    as_at: date,
    window_start: date,
    gap_minutes: int = 30,
) -> dict[str, dict]:
    """Login-report-shaped record per student, from their clicks up to
    `as_at`. in_window = they clicked on or after `window_start` (the
    current teaching week), standing in for the login report's
    "logged in during the report window" section."""
    ev = events[events["ts"].dt.date <= as_at].sort_values(["student_code", "ts"])
    out = {}
    if len(ev):
        gap = ev.groupby("student_code")["ts"].diff()
        new_visit = gap.isna() | (gap > pd.Timedelta(minutes=gap_minutes))
        visits = new_visit.groupby(ev["student_code"]).sum()
        last = ev.groupby("student_code")["ts"].max()
        for sid, ts in last.items():
            out[sid] = {
                "days_since": (as_at - ts.date()).days,
                "last_login": ts.to_pydatetime(),
                "total_logins": int(visits.get(sid, 0)),
                "never": False,
                "in_window": ts.date() >= window_start,
            }
    never = {"days_since": None, "last_login": None, "total_logins": 0,
             "never": True, "in_window": False}
    return {sid: out.get(sid, dict(never)) for sid in student_codes}


def window_label(start: date | None, end: date | None) -> str:
    """Text for the report's 'Login window' line."""
    if start and end:
        return f"vUWS activity export {start:%b} {start.day} - {end:%b} {end.day} {end.year}"
    return "vUWS activity export"
