"""Summer advice: the smallest plan that gets the same finish.

The Summer picks fill every block they can; anything the finish doesn't need is
dropped (``Not needed in Summer``). Round 3 used to add the prep on top of the
Round 2 subjects, ending at 35cp and a rule waiver for students whom the prep
alone brought forward (Dec 2026 Round 3). Students here are made up.
"""
import warnings

import pandas as pd
import pytest

from student_tracker import rereg_merged as rm

warnings.filterwarnings("ignore")

# 7192 at KW, as the Summer 2026 offering list ran it
OFFERING = {
    "GEDU1001": {"blocks": {"SU1": {"KW"}, "SU2": {"KW"}}},
    "ENVL1008": {"blocks": {"SU1": {"KW"}}},
    "BLDG1020": {"blocks": {"SU2": {"KW"}}},
    "BLDG1021": {"blocks": {"SU2": {"KW"}}},
    "BLDG1022": {"blocks": {"SU2": {"KW"}}},
}


def _student(sid, prep1, prep2, subjects, electives, outcome="Good Standing",
             commenced="26 - Autumn Block 1", **extra):
    row = {
        "COMMENCEMENT_PERIOD": commenced, "PROGRAM_CD": 7192,
        "STUDY_PATH_STATUS": "Active Study Path", "PROGRESSION_STATUS": outcome,
        "CAMP_CODE": "KW", "STUDENT_ID": sid, "FIRST_NAME": f"Test{sid}", "LAST_NAME": "Student",
        "PREFERRED_NAME": f"Test{sid}", "INSTITUTION_EMAIL_ADDRESS": f"{sid}@example.test",
        "Coach": "Coach A", "Prep 1 Status": prep1, "Prep 2 Status": prep2,
        "Electives Needed": electives, "Progression Outcome": outcome,
        "Spring Block 3 code": "BLDG1019", "Spring Block 3 Result": "P",
        "Summer Code": None, "Summer Registration": None,
        "Summer Block 1 code": None, "Summer Block 1 Registration": None,
        "Summer Block 2 code": None, "Summer Block 2 Registration": None,
    }
    for i in range(1, 9):
        row[f"Subject {i} Status"] = subjects.get(i, 0)
    row.update(extra)
    return row


# owes both preps and BLDG1020: the prep alone brings the finish forward
BOTH_PREPS = _student(1, 1, 1, {1: "GEDU1001 Completed", 2: "ENVL1008 Completed",
                                3: "BLDG1019 Completed", 4: 1, 5: "BLDG1021 Completed",
                                6: "BLDG1022 Completed"}, 2, outcome="At Risk")
# owes GEDU0017 and three BLDG subjects: one block subject is enough, the prep isn't
ONE_PREP = _student(2, "GEDU0016 Completed", 1, {1: "GEDU1001 Completed", 2: "ENVL1008 Completed",
                                                 3: "BLDG1019 Completed", 4: 1, 5: 1, 6: 1}, 2,
                    outcome="", commenced="26 - Spring Block 1")


def _advice(rows, summer_round):
    return rm.summer_early_advice(pd.DataFrame(rows), OFFERING, session="26 SUM",
                                  summer_round=summer_round)


def _row(shortlist, sid):
    hit = shortlist[shortlist["STUDENT_ID"] == sid]
    return None if hit.empty else hit.iloc[0]


def test_round3_prep_alone_when_it_is_enough():
    r = _row(_advice([BOTH_PREPS, ONE_PREP], rm.ROUND_3), 1)
    assert r is not None
    assert r[rm.EARLY_PREP_COL].startswith("GEDU0016")
    assert r[rm.EARLY_CATCHUP_COLS["SU1"]] == rm.NO_ADVICE_TEXT
    assert r[rm.EARLY_CATCHUP_COLS["SU2"]] == rm.NO_ADVICE_TEXT
    assert r[rm.EARLY_CP_COL] == 15
    assert "BLDG1020" in r[rm.EARLY_NOT_NEEDED_COL]
    assert "elective" in r[rm.EARLY_NOT_NEEDED_COL]
    assert r[rm.EARLY_WITH_COL] == "27 AUT"


def test_round3_skips_a_prep_the_finish_does_not_need():
    r = _row(_advice([BOTH_PREPS, ONE_PREP], rm.ROUND_3), 2)
    assert r[rm.EARLY_PREP_COL] == rm.NO_ADVICE_TEXT
    assert "GEDU0017" in r[rm.EARLY_NOT_NEEDED_COL]


def test_round2_advises_one_subject_when_one_is_enough():
    r = _row(_advice([BOTH_PREPS, ONE_PREP], rm.ROUND_2), 2)
    assert r is not None
    advised = [r[c] for c in (rm.EARLY_SU1_RECONFIRM_COL, rm.EARLY_CATCHUP_COLS["SU2"])
               if r[c] != rm.NO_ADVICE_TEXT]
    assert len(advised) == 1
    assert r[rm.EARLY_CP_COL] == 10
    assert r[rm.EARLY_NOT_NEEDED_COL]
    assert r[rm.EARLY_WITH_COL] == "27 AUT"


def test_registered_subject_not_needed_is_to_drop():
    registered = dict(BOTH_PREPS, **{"Summer Block 2 code": "BLDG1020",
                                     "Summer Block 2 Registration": "Registered"})
    r = _row(_advice([registered, ONE_PREP], rm.ROUND_3), 1)
    if rm.ACTION_DETAIL_COL not in r:
        pytest.skip("extract has no Summer registration columns")
    assert "drop BLDG1020 - not needed" in r[rm.ACTION_DETAIL_COL]
    assert "register prep GEDU0016" in r[rm.ACTION_DETAIL_COL]


def test_round3_lists_a_round2_change_on_3b():
    shortlist = _advice([BOTH_PREPS, ONE_PREP], rm.ROUND_3)
    tabs = rm.round3_tabs(shortlist)
    on_3a = set(tabs[rm.ROUND_3_TABS["3a"]]["STUDENT_ID"])
    on_3b = tabs[rm.ROUND_3_TABS["3b"]]
    assert on_3a == {1}
    assert list(on_3b["STUDENT_ID"]) == [2]
    r = on_3b.iloc[0]
    assert r[rm.EARLY_PREP_COL] == rm.NO_ADVICE_TEXT
    assert "elective" in r[rm.EARLY_NOT_NEEDED_COL]
    assert r[rm.EARLY_CP_COL] == 10
    # Round 2's rules filled both Summer blocks; now one subject is enough
    was = r[rm.R2_WAS_COL]
    assert "(SU1)" in was and "(SU2)" in was
    coach = rm.coach_tabs(tabs, rm.ROUND_3)[rm.ROUND_3_TABS["3b"]]
    assert rm.EARLY_NOT_NEEDED_COL in coach
    assert rm.R2_WAS_COL in coach
    assert rm.COACH_PREP_COL not in coach


def test_round3_skips_when_round2_advice_stands():
    # owes no prep and needs both Summer subjects to finish: Round 2 stands
    both_needed = _student(3, "GEDU0016 Completed", "GEDU0017 Completed",
                           {1: "GEDU1001 Completed", 2: "ENVL1008 Completed",
                            3: "BLDG1019 Completed", 4: 1, 5: "BLDG1021 Completed",
                            6: "BLDG1022 Completed"}, 1)
    r2 = _row(_advice([both_needed], rm.ROUND_2), 3)
    assert r2 is not None
    assert _row(_advice([both_needed], rm.ROUND_3), 3) is None


# Conditional Enrolment: one 10cp Summer subject, so the 15cp prep only when
# it's the last thing they owe (Josiah, 2026-12-04)
CE_PREP_AND_MORE = _student(4, "GEDU0016 Completed", 1, {1: 1, 2: "ENVL1008 Completed",
                                                         3: 1, 4: "BLDG1020 Completed",
                                                         5: "BLDG1021 Completed",
                                                         6: "BLDG1022 Completed"}, 1,
                            outcome="Conditional Enrolment")
CE_PREP_ONLY = _student(5, "GEDU0016 Completed", 1, {1: "GEDU1001 Completed", 2: "ENVL1008 Completed",
                                                     3: "BLDG1019 Completed", 4: "BLDG1020 Completed",
                                                     5: "BLDG1021 Completed",
                                                     6: "BLDG1022 Completed"}, 0,
                        outcome="Conditional Enrolment")


def test_ce_no_prep_while_other_subjects_are_owed():
    for rnd in (rm.ROUND_1, rm.ROUND_3):
        r = _row(_advice([CE_PREP_AND_MORE], rnd), 4)
        assert r is None or r[rm.EARLY_PREP_COL] in ("", rm.NO_ADVICE_TEXT), rnd


def test_ce_prep_when_it_is_the_last_thing_owed():
    r = _row(_advice([CE_PREP_ONLY], rm.ROUND_3), 5)
    assert r is not None
    assert r[rm.EARLY_PREP_COL].startswith("GEDU0017")
    assert r[rm.EARLY_GROUP_COL] == rm.EARLY_GROUP_FINISH
    assert r[rm.EARLY_CP_COL] == 15


def test_ce_registered_prep_with_more_owed_is_to_drop():
    plan = {"prep": [], "SU1": ["GEDU1001"], "SU2": [], "": [], "prep_owed": ["GEDU0017"],
            "owed": ["GEDU0017", "GEDU1001", "BLDG1019", "+1 elective"], "cp": 10,
            "not_needed": []}
    action, detail = rm._summer_action(plan, "7192", "26 SUM", "Conditional Enrolment",
                                       ["GEDU0017"], {"SU1": [], "SU2": []},
                                       summer_round=rm.ROUND_3)
    assert action == rm.ACTION_CHANGE
    assert "prep GEDU0017 registered - Conditional Enrolment" in detail
    assert "SU1: register GEDU1001" in detail
