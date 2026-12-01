"""Tests for student_tracker.ghost_risk.

Every student here is made up: IDs start 9000, names are "Test Student N".
Never put real student data in this file - the repo is public.
"""

from __future__ import annotations

import io
from datetime import date

import pandas as pd
import pytest
from openpyxl import Workbook, load_workbook

from student_tracker import ghost_risk as gr

SPR26 = gr.Semester(2026, gr.SPR)
AUT26 = gr.Semester(2026, gr.AUT)

# --------------------------------------------------------------------------- #
# Synthetic fixtures                                                          #
# --------------------------------------------------------------------------- #
SLOTS = ["Prep 1 Status", "Prep 2 Status"] + [f"Subject {i} Status" for i in range(1, 9)]


def rereg_row(sid, *, results=None, codes=None, reg=None, prep_code="GEDU0016", prep_result="",
              coach="Coach A", program="7190", campus="KW", layout=gr.END):
    """One synthetic re-reg row. ``results`` / ``codes`` map block -> text."""
    results = results or {}
    codes = codes or {k: f"TEST100{k}" for k in range(1, 5)}
    row = {
        "COMMENCEMENT_PERIOD": "26 - Autumn Block 1", "PROGRAM_CD": program,
        "STUDY_PATH_STATUS": "Active Study Path", "CAMP_CODE": campus, "STUDENT_ID": sid,
        "TITLE": "", "FIRST_NAME": "Test", "LAST_NAME": f"Student {sid}", "PREFERRED_NAME": "",
        "INSTITUTION_EMAIL_ADDRESS": f"{sid}@example.test", "Coach": coach,
        **{s: "1" for s in SLOTS}, "Electives Needed": 0,
    }
    if layout == gr.END:
        row.update({"PROGRESSION_STATUS": "", "Prep Result": prep_result, "Prep code": prep_code})
        for k in range(1, 5):
            row[f"Block {k} Result"] = results.get(k, "")
            row[f"Block {k} code"] = codes.get(k, "")
    else:
        row.update({"Prep Subject result": prep_result, "Prep Subject code": prep_code})
        for k in (1, 2):
            row[f"Block {k} Result"] = results.get(k, "")
            row[f"Block {k} code"] = codes.get(k, "")
        for k in (3, 4):
            row[f"Block {k} Registration"] = (reg or {}).get(k, "Registered - Web")
            row[f"Block {k} code"] = codes.get(k, "")
        row["Progression Outcome"] = ""
    return row


def rereg(rows, layout=gr.END) -> pd.DataFrame:
    return gr.prepare_rereg(pd.DataFrame(rows))


def class_report_frame(hits: dict, as_values: dict | None = None, subject="GEDU0016", week=17):
    """A combined-report-ready frame: ``hits`` maps sid -> {week: hits}."""
    rows = []
    for sid, weeks in hits.items():
        row = {"Segment": "S4", "Surname": f"Student {sid}", "First Name": "Test", "Student ID": sid,
               "Course": "7190", "Email": f"{sid}@example.test"}
        for w in range(-1, week + 1):
            row[f"W{w}"] = weeks.get(w, 5)
        row["Total Hits"] = sum(row[f"W{w}"] for w in range(-1, week + 1))
        for a in gr.AS_COLS:
            row[a] = (as_values or {}).get(sid, {}).get(a, "Satisfactory")
        rows.append(row)
    df = pd.DataFrame(rows)
    df["sid"] = df["Student ID"].map(gr.norm_sid)
    df.attrs.update(subject=subject, week=week)
    return df


def reports(*frames) -> gr.PrepReports:
    return gr.PrepReports.combine(list(frames))


def marks(rows) -> gr.Marks:
    """``rows``: (sid, term, subject, grade, mark)."""
    df = pd.DataFrame(rows, columns=["Student", "Term", "Subject", "Grade", "Mark"])
    mapping = {"student_id": "Student", "term": "Term", "subject": "Subject",
               "grade": "Grade", "mark": "Mark"}
    return gr.Marks.from_results(gr.standardise_results(df, mapping))


def tiers(result) -> dict:
    return dict(zip(result.table["Student ID"], result.table["Tier"]))


def reasons(result) -> dict:
    return dict(zip(result.table["Student ID"], result.table["Reasons"]))


# --------------------------------------------------------------------------- #
# Result cells                                                                #
# --------------------------------------------------------------------------- #
@pytest.mark.parametrize("cell, expected", [
    (", F", gr.FAIL_OR_GHOST),
    ("C, ", gr.PASS),
    ("F, F", gr.FAIL_OR_GHOST),
    ("F, C", gr.FAIL_OR_GHOST),   # worst result wins
    ("C, E", gr.FAIL),
    (", ", gr.PENDING),
    ("", gr.PENDING),
    (None, gr.PENDING),
    ("E", gr.FAIL),               # a fail with a mark
    ("W", gr.FAIL),               # W counts as a fail (agreed 2026-12-01)
    ("FNS", gr.FAIL_OR_GHOST),
    ("D", gr.PASS),
    ("C+", gr.PASS),
    (", P, ", gr.PASS),
])
def test_messy_result_cells(cell, expected):
    assert gr.grade_status(gr.split_results(cell)) == expected


def test_split_results_strips_empty_parts():
    assert gr.split_results(", P, ") == ["P"]
    assert gr.split_results("F, F") == ["F", "F"]


def test_block_with_no_code_is_not_enrolled():
    df = rereg([rereg_row(9001, codes={1: "TEST1001"}, results={1: "C"})])
    assert df.loc["9001", "b2_status"] == gr.NONE
    assert not df.loc["9001", "b2_registered"]


# --------------------------------------------------------------------------- #
# Re-reg layouts                                                              #
# --------------------------------------------------------------------------- #
def _xlsx(frame: pd.DataFrame, extra_sheet: bool = False) -> io.BytesIO:
    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as w:
        frame.to_excel(w, sheet_name="Query1", index=False)
        if extra_sheet:
            pd.DataFrame({"note": ["manual check"]}).to_excel(w, sheet_name="Sheet2", index=False)
    buf.seek(0)
    return buf


def test_end_of_semester_layout_loads():
    rows = [rereg_row(9001, results={1: "C", 2: "F", 3: ", F", 4: "C, "})]
    df = gr.load_rereg(_xlsx(pd.DataFrame(rows), extra_sheet=True))
    assert df.attrs["layout"] == gr.END
    assert df.attrs["result_blocks"] == [1, 2, 3, 4]
    assert df.loc["9001", "b3_status"] == gr.FAIL_OR_GHOST
    assert df.loc["9001", "b4_status"] == gr.PASS
    assert df.loc["9001", "prep_enrolled"]   # "Prep code" read through its alias


def test_mid_semester_layout_loads():
    rows = [
        rereg_row(9001, results={1: "C", 2: "D"}, layout=gr.MID),
        rereg_row(9002, results={1: "F"}, reg={3: "Drop - Medical Reasons"}, layout=gr.MID),
    ]
    df = gr.load_rereg(_xlsx(pd.DataFrame(rows)))
    assert df.attrs["layout"] == gr.MID
    assert df.attrs["result_blocks"] == [1, 2]
    assert df.loc["9001", "b3_registered"]
    assert not df.loc["9002", "b3_registered"]   # dropped, not registered


def test_dual_program_student_is_merged_with_worst_result():
    rows = [rereg_row(9001, results={1: "C"}, program="7190"),
            rereg_row(9001, results={1: "F"}, program="7197")]
    df = rereg(rows)
    assert len(df) == 1
    assert df.loc["9001", "Program"] == "7190, 7197"
    assert df.loc["9001", "b1_status"] == gr.FAIL_OR_GHOST


def test_student_ids_are_normalised():
    assert gr.norm_sid(90010001.0) == "90010001"
    assert gr.norm_sid(" 90010001 ") == "90010001"
    assert gr.norm_sid("90010001.0") == "90010001"
    assert gr.norm_sid(None) == ""


# --------------------------------------------------------------------------- #
# Week 2 indicators and tier precedence                                       #
# --------------------------------------------------------------------------- #
def _week2_inputs(with_marks=True):
    students = rereg([
        rereg_row(9001, results={1: "C", 2: "F"}),   # failed B2 + zero hits -> High
        rereg_row(9002, results={1: "C", 2: "F"}),   # failed B2, has hits   -> Medium
        rereg_row(9003, results={1: "C", 2: "C"}),   # zero hits only        -> Low
        rereg_row(9004, results={1: "C", 2: "C"}),   # fine                  -> No flag
        rereg_row(9005, results={1: "C", 2: "F"}),   # ghosted B2            -> After ghost
        rereg_row(9006, results={1: "F", 2: "C"}),   # ghosted B1 earlier    -> After ghost
        rereg_row(9007, results={1: "C", 2: "F"}),   # not in report, failed -> Medium + not visible
        rereg_row(9008, results={1: "C", 2: "C"}, prep_code=""),  # no prep  -> Not visible
        rereg_row(9009, results={1: "C", 2: "C"}, codes={1: "TEST1001", 2: "TEST1002"}),  # not in B3
    ])
    zero = {9: 0, 10: 0}
    rep = reports(class_report_frame({
        9001: zero, 9002: {}, 9003: zero, 9004: {}, 9005: zero, 9006: {}, 9009: zero}))
    m = marks([
        (9001, "2026 SB2", "TEST1002", "F", 35),
        (9002, "2026 SB2", "TEST1002", "F", 20),
        (9005, "2026 SB2", "TEST1002", "F", 0),
        (9006, "2026 SB1", "TEST1001", "FNS", 0),
        (9007, "2026 SB2", "TEST1002", "F", 40),
    ]) if with_marks else None
    return gr.Inputs(students, SPR26, rep, None, m)


def test_week2_indicators_and_tiers():
    result = gr.run_checkpoint(gr.week2(3), _week2_inputs())
    t, r = tiers(result), reasons(result)
    assert t["9001"] == gr.HIGH and "and zero prep hits in w9-w10" in r["9001"]
    assert t["9002"] == gr.MEDIUM and r["9002"] == "Failed Block 2"
    assert t["9003"] == gr.LOW and r["9003"] == "Zero prep hits in W9-W10"
    assert t["9004"] == gr.NO_FLAG
    assert t["9005"] == gr.HIGH and "Ghosted Block 2 (the block just finished)" in r["9005"]
    assert "Zero prep hits" not in r["9005"]   # ghosters skip the Week 2 tiers
    assert t["9006"] == gr.HIGH and "Already ghosted Block 1" in r["9006"]
    assert "9009" not in t                     # not registered in Block 3
    assert result.hits_label == "Prep hits W9-W10"
    assert not result.warnings


def test_ghost_is_not_a_failed_block_flag():
    result = gr.run_checkpoint(gr.week2(3), _week2_inputs())
    row = result.table.set_index("Student ID").loc["9005"]
    assert "Failed Block 2" not in row["Reasons"]
    assert row["Suggested action"] == gr.INDICATORS[gr.AFTER_GHOST].action


def test_student_missing_from_prep_report_is_not_zero_hits():
    result = gr.run_checkpoint(gr.week2(3), _week2_inputs())
    table = result.table.set_index("Student ID")
    # Failed and not visible: keeps Medium, never upgraded to High for "zero hits".
    assert table.at["9007", "Tier"] == gr.MEDIUM
    assert "not in the prep Class Report" in table.at["9007", "Reasons"]
    assert pd.isna(table.at["9007", "Prep hits W9-W10"])
    assert table.at["9003", "Prep hits W9-W10"] == 0
    # Nothing else flags them: tier is Not visible, and the reason says why.
    assert table.at["9008", "Tier"] == gr.NOT_VISIBLE
    assert "no prep enrolment" in table.at["9008", "Reasons"]


def test_highest_tier_wins_and_every_reason_is_listed():
    inputs = _week2_inputs()
    inputs.reports = reports(class_report_frame({9001: {}}))  # 9005 now missing from the report
    result = gr.run_checkpoint(gr.week2(3), inputs)
    row = result.table.set_index("Student ID").loc["9005"]
    assert row["Tier"] == gr.HIGH
    assert "Ghosted Block 2" in row["Reasons"] and "Not visible in prep data" in row["Reasons"]


def test_no_marks_fallback():
    result = gr.run_checkpoint(gr.week2(3), _week2_inputs(with_marks=False))
    t, r = tiers(result), reasons(result)
    # 9005's ghost now reads as an F: a "fail or ghost", not an After-ghost flag.
    assert t["9005"] == gr.HIGH
    assert r["9005"].startswith("Failed Block 2 (ghost or fail not distinguished) and zero prep hits")
    assert t["9002"] == gr.MEDIUM
    assert r["9002"] == "Failed Block 2 (ghost or fail not distinguished)"
    assert "Already ghosted" not in r["9006"]
    assert any("can't be told apart from a ghost" in w for w in result.warnings)


def test_report_not_covering_target_weeks_skips_hit_tiers():
    inputs = _week2_inputs()
    inputs.reports = reports(class_report_frame({9001: {9: 0, 10: 0}, 9003: {}}, week=9))
    result = gr.run_checkpoint(gr.week2(3), inputs)
    t = tiers(result)
    assert t["9001"] == gr.MEDIUM            # the fail still counts
    assert t["9003"] == gr.NO_FLAG           # no Low without W10 in the report
    assert any("only covers up to W9" in w for w in result.warnings)


def test_step_one_without_class_report():
    inputs = _week2_inputs()
    inputs.reports = None
    result = gr.run_checkpoint(gr.week2(3), inputs)
    t = tiers(result)
    assert t["9001"] == gr.MEDIUM and t["9003"] == gr.NO_FLAG and t["9008"] == gr.NO_FLAG
    assert any("No prep Class Report" in w for w in result.warnings)


def test_week2_block1_uses_last_semesters_block4():
    students = rereg([rereg_row(9001), rereg_row(9002), rereg_row(9003)])
    m = marks([(9001, "2026 AB4", "TEST1004", "F", 30),
               (9002, "2026 AB4", "TEST1004", "F", 0),
               (9003, "2026 AB4", "TEST1004", "C", 65)])
    inputs = gr.Inputs(students, SPR26, None, None, m)
    assert gr.week2(1) in gr.available_checkpoints(inputs)
    t, r = tiers(gr.run_checkpoint(gr.week2(1), inputs)), None
    assert t == {"9001": gr.MEDIUM, "9002": gr.HIGH, "9003": gr.NO_FLAG}
    # Without last semester's results, Week 2 of Block 1 isn't offered.
    assert gr.week2(1) not in gr.available_checkpoints(gr.Inputs(students, SPR26))


def test_week2_block1_from_previous_rereg_file():
    students = rereg([rereg_row(9001), rereg_row(9002)])
    prev = rereg([rereg_row(9001, results={4: "E"}), rereg_row(9002, results={4: "P"})])
    result = gr.run_checkpoint(gr.week2(1), gr.Inputs(students, SPR26, None, prev, None))
    assert tiers(result) == {"9001": gr.MEDIUM, "9002": gr.NO_FLAG}
    assert reasons(result)["9001"] == "Failed Block 4 of Autumn 2026"


# --------------------------------------------------------------------------- #
# Before Week 1, AS1 and AS2                                                  #
# --------------------------------------------------------------------------- #
def test_before_week1_indicators():
    students = rereg([rereg_row(9001), rereg_row(9002), rereg_row(9003), rereg_row(9004)])
    m = marks([
        (9001, "2026 AB2", "TEST1002", "F", 0),    # ghosted last semester
        (9002, "2026 AUT", "GEDU0016", "U", None),  # prep U
        (9003, "2026 AB3", "TEST1003", "F", 0),    # both
        (9003, "2026 AUT", "GEDU0016", "U", None),
        (9004, "2026 AB1", "TEST1001", "F", 30),   # ordinary fail: no flag
        (9004, "2026 AUT", "GEDU0016", "S", None),
    ])
    result = gr.run_checkpoint(gr.BEFORE_W1, gr.Inputs(students, SPR26, None, None, m))
    t, r = tiers(result), reasons(result)
    assert t == {"9001": gr.HIGH, "9002": gr.HIGH, "9003": gr.HIGH, "9004": gr.NO_FLAG}
    assert r["9001"] == "Ghosted Block 2 in Autumn 2026"
    assert r["9002"] == "Failed (U) the prep subject in Autumn 2026"
    assert r["9003"] == "Ghosted Block 3 in Autumn 2026; Failed (U) the prep subject in Autumn 2026"
    assert result.table.set_index("Student ID").at["9003", "Suggested action"] == \
        gr.INDICATORS[gr.GHOSTED_LAST_SEM].action


def test_before_week1_without_marks_warns():
    result = gr.run_checkpoint(gr.BEFORE_W1, gr.Inputs(rereg([rereg_row(9001)]), SPR26))
    assert tiers(result) == {"9001": gr.NO_FLAG}
    assert any("can't be checked" in w for w in result.warnings)


def test_as1_and_as2():
    students = rereg([rereg_row(s) for s in (9001, 9002, 9003, 9004, 9005)])
    rep = reports(class_report_frame({
        9001: {}, 9002: {}, 9003: {}, 9004: {}, 9006: {},
    }, as_values={
        9001: {"AS1": "Unsatisfactory", "AS2": "Satisfactory"},
        9002: {"AS1": "No Submission", "AS2": "No Submission"},
        9003: {"AS1": "Resub Fail", "AS2": "Unsatisfactory"},
        9004: {"AS1": "Needs Grading", "AS2": "Satisfactory (via Resubmit)"},
        9006: {"AS1": "No Submission"},
    }))
    inputs = gr.Inputs(students, SPR26, rep)
    t1 = tiers(gr.run_checkpoint(gr.AS1_CP, inputs))
    assert t1["9001"] == t1["9002"] == t1["9003"] == gr.HIGH   # Resub Fail = Unsatisfactory
    assert t1["9004"] == gr.NO_FLAG                              # Needs Grading = submitted
    assert t1["9005"] == gr.NOT_VISIBLE
    assert t1["9006"] == gr.HIGH            # in the report but not the re-reg file: still listed
    t2 = tiers(gr.run_checkpoint(gr.AS2_CP, inputs))
    assert t2["9002"] == gr.HIGH
    assert t2["9001"] == t2["9003"] == t2["9004"] == gr.NO_FLAG  # AS2 flags no submission only


def test_both_prep_subjects_hits_are_added():
    a = class_report_frame({9001: {9: 0, 10: 3}}, subject="GEDU0016")
    b = class_report_frame({9001: {9: 2, 10: 0}, 9002: {9: 0, 10: 0}}, subject="GEDU0017")
    rep = reports(a, b)
    assert rep.hits_between("9001", 9, 10) == 5
    assert rep.subjects["9001"] == ["GEDU0016", "GEDU0017"]
    students = rereg([rereg_row(9001), rereg_row(9002)])
    t = tiers(gr.run_checkpoint(gr.week2(3), gr.Inputs(students, SPR26, rep)))
    assert t == {"9001": gr.NO_FLAG, "9002": gr.LOW}


def test_as_worst_value_across_subjects():
    a = class_report_frame({9001: {}}, as_values={9001: {"AS1": "Satisfactory"}}, subject="GEDU0016")
    b = class_report_frame({9001: {}}, as_values={9001: {"AS1": "No Submission"}}, subject="GEDU0017")
    assert reports(a, b).as_value("9001", "AS1") == gr.AS_NOSUB


# --------------------------------------------------------------------------- #
# Class Report file reading                                                   #
# --------------------------------------------------------------------------- #
def _class_report_xlsx(week=6) -> io.BytesIO:
    wb = Workbook()
    wb.active.title = "Summary"
    wb.create_sheet("Assessment Detail")
    wb.create_sheet("Class Index")
    header = ["Segment", "Surname", "First Name", "Student ID", "Course", "Disc. Subject",
              "Disc. Class", "Disc. Teacher", "Email"] + [f"W{w}" for w in range(-1, week + 1)] + \
             ["Total Hits", "AS1", "AS2", "AS3"]
    for name, sids in (("TEST1001_26-SB2_KW_1 — WK-01", [9001, 9002]), ("No match", [9003])):
        ws = wb.create_sheet(name)
        ws.cell(1, 1, f"{name} — {len(sids)} students")
        for c, h in enumerate(header, 1):
            ws.cell(5, c, h)
        for r, sid in enumerate(sids, 6):
            values = ["S4", f"Student {sid}", "Test", sid, "7190", "", "", "", f"{sid}@example.test"]
            values += [0 if sid == 9002 else 4 for _ in range(-1, week + 1)] + [0, "Satisfactory", "", ""]
            for c, v in enumerate(values, 1):
                ws.cell(r, c, v)
    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return buf


def test_read_class_report_skips_summary_sheets_and_reads_week():
    df = gr.read_class_report(_class_report_xlsx(), "GEDU0016_Class_Report_W6_20260801.xlsx")
    assert sorted(df["sid"]) == ["9001", "9002", "9003"]
    assert df.attrs == {"subject": "GEDU0016", "week": 6}
    rep = reports(df)
    assert rep.covers(6) and not rep.covers(10)
    assert rep.hits_between("9002", 5, 6) == 0


def test_read_class_report_week_from_columns_when_name_has_none():
    df = gr.read_class_report(_class_report_xlsx(week=10), "report.xlsx")
    assert df.attrs["week"] == 10


def test_read_class_report_rejects_other_files():
    buf = io.BytesIO()
    Workbook().save(buf)
    buf.seek(0)
    with pytest.raises(ValueError, match="Student ID"):
        gr.read_class_report(buf, "other.xlsx")


# --------------------------------------------------------------------------- #
# Results extract                                                             #
# --------------------------------------------------------------------------- #
def _headerless_extract() -> io.BytesIO:
    """The 19-column Banner layout with no header row."""
    rows = [
        # term, subj, sid, name, prog, grade, mark, note, cat, gtype, grade2, mark2, ...
        ["2026 SB1", "TEST1001", 9001, "Test Student", 7190, "F", 0, None, "Diplomas", "G", "F", 0],
        ["2026 SB1", "TEST1001", 9002, "Test Student", 7190, "F", 30, None, "Diplomas", "F", "F", 30],
        ["2026 SB1", "TEST1001", 9003, "Test Student", 7190, None, None, "Extension Granted",
         "Diplomas", "Unf", "F", 0],                                    # ghost found in K/L
        ["2026 AUT", "GEDU0016", 9004, "Test Student", 7190, "U", None, None, "Prep", "Unf", None, None],
        ["2026 SU2", "TEST1001", 9005, "Test Student", 7190, "F", 0, None, "Diplomas", "G", "F", 0],
    ]
    rows = [r + [None] * (19 - len(r)) for r in rows]
    buf = io.BytesIO()
    pd.DataFrame(rows).to_excel(buf, header=False, index=False)
    buf.seek(0)
    return buf


def test_headerless_results_extract():
    raw, has_header = gr.read_results_file(_headerless_extract())
    assert not has_header
    mapping = gr.guess_results_mapping(raw, has_header)
    assert mapping == {"term": "Column A", "subject": "Column B", "student_id": "Column C",
                       "grade": "Column F", "mark": "Column G", "grade_type": "Column J",
                       "final_grade": "Column K", "final_mark": "Column L"}
    std = gr.standardise_results(raw, mapping)
    status = dict(zip(std["sid"], std["status"]))
    assert status == {"9001": gr.GHOST, "9002": gr.FAIL, "9003": gr.GHOST, "9004": gr.FAIL}
    assert "9005" not in status                 # Summer terms are dropped
    m = gr.Marks.from_results(std)
    assert m.get("9004", AUT26, 0) == gr.FAIL   # prep U sits in the semester-long term


def test_results_extract_with_headers_is_mapped_by_name():
    df = pd.DataFrame({"Student ID": [9001], "Term": ["2026 SB2"], "Subject Code": ["TEST1002"],
                       "Grade": ["FNS"], "Mark": [0], "Grade Type": ["F"]})
    buf = io.BytesIO()
    df.to_excel(buf, index=False)
    buf.seek(0)
    raw, has_header = gr.read_results_file(buf)
    assert has_header
    mapping = gr.guess_results_mapping(raw, has_header)
    assert mapping["student_id"] == "Student ID" and mapping["grade"] == "Grade"
    assert mapping["grade_type"] == "Grade Type" and mapping["subject"] == "Subject Code"
    std = gr.standardise_results(raw, mapping)
    assert std.loc[0, "status"] == gr.GHOST     # FNS with mark 0


def test_results_mapping_requires_core_fields():
    with pytest.raises(ValueError, match="Mark"):
        gr.standardise_results(pd.DataFrame({"a": [1]}), {"student_id": "a", "term": "a", "grade": "a"})


@pytest.mark.parametrize("term, expected", [
    ("2026 SB3", (2026, gr.SPR, 3)), ("2026 AB1", (2026, gr.AUT, 1)),
    ("2026 AUT", (2026, gr.AUT, 0)), ("2025 SPR", (2025, gr.SPR, 0)),
    ("2026 SU2", (2026, gr.SUM, 2)), ("Term", None), (None, None),
])
def test_parse_term(term, expected):
    assert gr.parse_term(term) == expected


def test_semesters():
    assert SPR26.previous() == AUT26 and AUT26.previous() == gr.Semester(2025, gr.SPR)
    assert SPR26.next() == gr.Semester(2027, gr.AUT)
    assert gr.guess_semester("20261117 Re-reg - SB4 End.xlsx") == SPR26
    assert gr.guess_semester("20260415 Mid Semester.xlsx") == AUT26


# --------------------------------------------------------------------------- #
# Excel download                                                              #
# --------------------------------------------------------------------------- #
def test_workbook_sheets_and_filename():
    result = gr.run_checkpoint(gr.week2(3), _week2_inputs())
    data = gr.build_workbook(result, date(2026, 12, 1))
    wb = load_workbook(io.BytesIO(data))
    assert wb.sheetnames == ["Summary", "High", "Medium", "Low", "Not visible in prep"]
    high_ids = {wb["High"].cell(r, 1).value for r in range(2, wb["High"].max_row + 1)}
    assert high_ids == {"9001", "9005", "9006"}
    not_visible = {wb["Not visible in prep"].cell(r, 1).value
                   for r in range(2, wb["Not visible in prep"].max_row + 1)}
    assert not_visible == {"9007", "9008"}
    summary = [c.value for row in wb["Summary"].iter_rows() for c in row if c.value]
    assert "Students per tier" in summary and "Flagged students per coach" in summary
    assert gr.output_filename(gr.week2(3), date(2026, 12, 1)) == "Ghost_Risk_Week_2_of_Block_3_20261201.xlsx"
    assert gr.output_filename(gr.AS1_CP, date(2026, 12, 1)) == "Ghost_Risk_End_of_W4_AS1_20261201.xlsx"


def test_counts():
    result = gr.run_checkpoint(gr.week2(3), _week2_inputs())
    counts = gr.tier_counts(result.table).set_index("Tier")["Students"].to_dict()
    assert counts == {gr.HIGH: 3, gr.MEDIUM: 2, gr.LOW: 1, gr.NOT_VISIBLE: 1, gr.NO_FLAG: 1}
    by_coach = gr.coach_counts(result.table)
    assert by_coach.loc[0, "Coach"] == "Coach A" and by_coach.loc[0, "Total"] == 7
