"""Activity-export parser: ENROLLED rows from the updated bookmarklet."""

import io
from datetime import date

from student_tracker import activity_metrics as am
from student_tracker.parsers import activity_log

HEADER = ("Course ID,Course Name,Student Name,Student ID,Username,Event Date (Sydney),"
          "Event,Item Title,Content Type,Gradebook Category,IP Address\n")
NAME = "vUWS_activity_GEDU0018_2026_SU1_2026-11-02_to_2026-12-02.csv"


def _parse(body: str) -> dict:
    return activity_log.parse(io.StringIO(HEADER + body), filename=NAME)


CLICKS = (
    'GEDU0018_2026_SU1,Lit,Ann Lee,90000001,90000001,"03/11/2026, 10:00:00",COURSE_ACCESS,,,,\n'
    'GEDU0018_2026_SU1,Lit,Ann Lee,90000001,90000001,"03/11/2026, 10:01:00",CONTENT_ACCESS,'
    'Week 1,resource/x-bb-document,,\n'
)
ENROLLED = (
    "GEDU0018_2026_SU1,Lit,Ann Lee,90000001,90000001,,ENROLLED,,,,\n"
    'GEDU0018_2026_SU1,Lit,"Bo Ng, Jr",90000002,90000002,,ENROLLED,,,,\n'
)


def test_old_export_has_no_roster():
    r = _parse(CLICKS)
    assert r["roster"] is None
    assert r["meta"]["enrolled"] is None
    assert len(r["events"]) == 2


def test_enrolled_rows_become_roster_not_events():
    r = _parse(ENROLLED + CLICKS)
    assert len(r["events"]) == 2
    assert set(r["events"]["event"]) == {"COURSE_ACCESS", "CONTENT_ACCESS"}
    assert r["meta"]["dropped_bad_date"] == 0
    assert r["meta"]["enrolled"] == 2
    assert r["meta"]["students"] == 1
    assert list(r["roster"].columns) == ["subject_code", "student_code", "display_name"]
    assert r["roster"].set_index("student_code")["display_name"].to_dict() == {
        "90000001": "Ann Lee", "90000002": "Bo Ng, Jr",
    }
    assert set(r["roster"]["subject_code"]) == {"GEDU0018"}


def test_roster_gives_never_visited():
    r = _parse(ENROLLED + CLICKS)
    ev = am.sessionise(r["events"])
    sessions = am.session_table(ev)
    roster = r["roster"].drop(columns=["subject_code"])
    s = am.student_summary(ev, sessions, date(2026, 12, 2), roster)
    seg = s.set_index("student_code")["segment"].astype(str).to_dict()
    assert seg["90000002"] == "Never visited"
    assert seg["90000001"] != "Never visited"
