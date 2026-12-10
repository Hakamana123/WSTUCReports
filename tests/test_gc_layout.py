"""Which Grade Centre columns count as an assessment's submission."""

from student_tracker.parsers import gc_layout, grade_centre

# Summer 2026 layout: submission/resubmission links plus calculated
# "Max of all submissions/RePS" columns that hold 0.00 for everyone.
SUMMER = [
    "Last Name", "First Name", "Username", "Last Access", "Availability",
    "Assessment 1 RePS [Total Pts: up to 1 Score] |1",
    "Assessment 1: Participation (Completion of Modules 1 and 2) [Total Pts: up to 15 Satisfactory/Unsatisfactory] |2",
    "Submission link for Assessment 2: Learning Contract [Total Pts: 1 Score] |3",
    "Resubmission link for Assessment 2: Learning Contract [Total Pts: 1 Score] |4",
    "Assessment 2 Max of all submissions/RePS [Total Pts: up to 1 Score] |5",
    "Submission link for Assessment 2: Learning Contract [Total Pts: 1 Satisfactory/Unsatisfactory] |6",
    "Resubmission link for Assessment 2: Learning Contract [Total Pts: 1 Satisfactory/Unsatisfactory] |7",
    "Assessment 2 Max of all submissions/RePS (Linked to Turnitins) [Total Pts: up to 1 Score] |8",
    "Module 1 Completed (Topics 1-3) [Total Pts: up to 10 Participation: Assessment 1 Complete/Incomplete] |9",
]

#               RePS    Participation     Sub(score)       Resub  Max    Sub(S/U)          Resub(S/U)        Max    Module
NOT_STARTED = ["0.00", "Unsatisfactory", "",              "",    "0.00", "",               "",               "0.00", ""]
WAITING = ["1.00", "Satisfactory", "Needs Grading", "", "0.00", "", "", "0.00", "1"]
MARKED = ["1.00", "Satisfactory", "Needs Grading", "", "1.00", "Satisfactory", "", "1.00", "1"]
SCORED_ONLY = ["0.00", "Unsatisfactory", "0.00", "1.00", "1.00", "", "", "1.00", ""]


def _row(cells):
    return ["Doe", "Jo", "12345678", "", "Yes"] + cells


def _plan(headers):
    return {a.num: a for a in gc_layout.plan(headers)}


def test_summer_layout_reads_submission_links_not_calculated_echoes():
    plan = _plan(SUMMER)
    assert list(plan) == ["1", "2"]
    assert plan["2"].links
    assert plan["2"].name == "Assessment 2: Learning Contract"
    assert [c.index for c in plan["2"].original] == [7, 10]
    assert [c.index for c in plan["2"].resubmit] == [8, 11]
    # AS1 has no links: its own column, not the RePS echo
    assert [c.index for c in plan["1"].original] == [6]


def test_summer_values():
    a1, a2 = gc_layout.plan(SUMMER)
    assert gc_layout.row_values(a2, _row(NOT_STARTED)) == ("", "")
    assert gc_layout.row_values(a2, _row(WAITING)) == ("Needs Grading", "")
    # A marked Satisfactory beats the Score link's Needs Grading
    assert gc_layout.row_values(a2, _row(MARKED)) == ("Satisfactory", "")
    # A score in a 1-point link reads against half its points
    assert gc_layout.row_values(a2, _row(SCORED_ONLY)) == ("Unsatisfactory", "Satisfactory")
    # A calculated Unsatisfactory is "not done yet", not a failed submission
    assert gc_layout.row_values(a1, _row(NOT_STARTED)) == ("", "")
    assert gc_layout.row_values(a1, _row(WAITING)) == ("Satisfactory", "")


def test_older_layout_keeps_collated_and_resubmission_columns():
    headers = [
        "Username",
        "Assessment 1 completion (RePS) [Total Pts: up to 1 Score] |1",
        "Assessment 1 collated total [Total Pts: up to 2 Satisfactory/Unsatisfactory] |2",
        "Assessment 2: Essay [Total Pts: 100 Score] |3",
        "Assessment 2 Resubmission [Total Pts: 100 Score] |4",
    ]
    plan = _plan(headers)
    assert [c.index for c in plan["1"].original] == [2]
    assert not plan["2"].links
    assert [c.index for c in plan["2"].original] == [3]
    assert [c.index for c in plan["2"].resubmit] == [4]
    # Not calculated: a 0 is a marked submission and scores stay as scores
    assert gc_layout.row_values(plan["2"], ["1", "", "", "0", "62"]) == ("0", "62")


def test_own_assessment_column_wins_over_submission_links():
    headers = [
        "Username",
        "Submission link for Assessment 2: Essay [Total Pts: 1 Score] |1",
        "Assessment 2: Essay [Total Pts: 40 Score] |2",
    ]
    (a,) = gc_layout.plan(headers)
    assert not a.links
    assert [c.index for c in a.original] == [2]


def test_tracker_parse_counts_only_real_submissions(tmp_path):
    rows = [SUMMER, _row(NOT_STARTED), _row(WAITING), _row(MARKED)]
    rows[2][2], rows[3][2] = "22222222", "33333333"
    path = tmp_path / "gc.xls"
    path.write_text("\n".join("\t".join(r) for r in rows), encoding="utf-16")

    parsed = grade_centre.parse(str(path))
    assert [a["name"] for a in parsed["assessments"]] == [
        "Assessment 1: Participation (Completion of Modules 1 and 2)",
        "Assessment 2: Learning Contract",
    ]
    summary = grade_centre.submission_summary(parsed).set_index("student_code")
    assert summary["assessments_submitted"].to_dict() == {"12345678": 0, "22222222": 2, "33333333": 2}
    assert summary["assessments_total"].iloc[0] == 2
