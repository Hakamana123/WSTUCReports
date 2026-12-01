"""Activity export -> Engagement Report inputs."""

import io
from datetime import date, datetime

from student_tracker import activity_engagement as ae
from student_tracker.parsers import activity_log

HEADER = ("Course ID,Course Name,Student Name,Student ID,Username,Event Date (Sydney),"
          "Event,Item Title,Content Type,Gradebook Category,IP Address\n")
NAME = "vUWS_activity_GEDU0018_2026_SU1_2026-11-16_to_2026-12-02.csv"


def _row(name, sid, when, event="CONTENT_ACCESS", item="Week 1"):
    return f'GEDU0018_2026_SU1,Lit,{name},{sid},{sid},"{when}",{event},{item},resource/x-bb-document,,\n'


BODY = (
    "GEDU0018_2026_SU1,Lit,Ann Lee,90000001,90000001,,ENROLLED,,,,\n"
    "GEDU0018_2026_SU1,Lit,Mary Jane Watson,90000002,90000002,,ENROLLED,,,,\n"
    "GEDU0018_2026_SU1,Lit,Staff Account,30000009,30000009,,ENROLLED,,,,\n"
    + _row("Ann Lee", "90000001", "24/11/2026, 10:00:00", "COURSE_ACCESS", "")
    + _row("Ann Lee", "90000001", "24/11/2026, 10:10:00")
    + _row("Ann Lee", "90000001", "24/11/2026, 14:00:00")   # new visit (> 30 min gap)
    + _row("Ann Lee", "90000001", "01/12/2026, 09:00:00")
    + _row("Gone Student", "90000003", "25/11/2026, 09:00:00")  # clicked, not enrolled
)


def _parsed():
    return activity_log.parse(io.StringIO(HEADER + BODY), filename=NAME)


def test_students_from_enrolled_rows():
    r = _parsed()
    students, source = ae.build_students(r["events"], r["roster"])
    assert source == ae.ROSTER_ENROLLED
    assert set(students) == {"90000001", "90000002"}  # staff ID dropped, non-enrolled left out
    assert (students["90000002"]["first"], students["90000002"]["last"]) == ("Mary", "Jane Watson")


def test_grade_centre_names_win():
    r = _parsed()
    gc = {"90000002": ("Mary Jane", "Watson"), "90000001": ("Ann", "Lee")}
    students, _ = ae.build_students(r["events"], r["roster"], gc)
    assert (students["90000002"]["first"], students["90000002"]["last"]) == ("Mary Jane", "Watson")


def test_grade_centre_as_roster_for_old_exports():
    r = _parsed()
    gc = {"90000001": ("Ann", "Lee"), "90000004": ("Never", "Came")}
    students, source = ae.build_students(r["events"], None, gc)
    assert source == ae.ROSTER_GRADE_CENTRE
    assert set(students) == {"90000001", "90000004"}


def test_log_only_fallback():
    r = _parsed()
    students, source = ae.build_students(r["events"], None, None)
    assert source == ae.ROSTER_LOG_ONLY
    assert set(students) == {"90000001", "90000003"}


def test_exclude_surnames():
    r = _parsed()
    students, _ = ae.build_students(r["events"], r["roster"], exclude_surnames={"Lee"})
    assert "90000001" not in students


def test_daily_hits():
    hits = ae.daily_hits(_parsed()["events"])
    assert hits[(2026, 11, 24)] == {"90000001": 3}
    assert hits[(2026, 12, 1)] == {"90000001": 1}
    assert hits[(2026, 11, 25)] == {"90000003": 1}


def test_login_summary():
    r = _parsed()
    login = ae.login_summary(r["events"], ["90000001", "90000002"],
                             as_at=date(2026, 12, 2), window_start=date(2026, 11, 30))
    ann = login["90000001"]
    assert ann["never"] is False
    assert ann["days_since"] == 1
    assert ann["last_login"] == datetime(2026, 12, 1, 9, 0)
    assert ann["total_logins"] == 3  # 24 Nov morning, 24 Nov afternoon, 1 Dec
    assert ann["in_window"] is True
    assert login["90000002"] == {"days_since": None, "last_login": None, "total_logins": 0,
                                 "never": True, "in_window": False}


def test_login_summary_ignores_clicks_after_as_at():
    r = _parsed()
    login = ae.login_summary(r["events"], ["90000001"],
                             as_at=date(2026, 11, 28), window_start=date(2026, 11, 23))
    assert login["90000001"]["days_since"] == 4
    assert login["90000001"]["total_logins"] == 2


def test_window_label():
    assert ae.window_label(date(2026, 11, 2), date(2026, 12, 2)) == "vUWS activity export Nov 2 - Dec 2 2026"
    assert ae.window_label(None, None) == "vUWS activity export"
