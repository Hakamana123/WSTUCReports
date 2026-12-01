"""
Ghost Risk Checkpoints
======================

At each checkpoint in the semester, lists the students at risk of ghosting a
block (F with a zero mark: enrolled, no participation, no submissions), with a
risk tier, the reasons and a suggested action.

  1. Upload the re-reg / progression workbook (required), plus whatever else
     the checkpoint needs: the prep Class Report(s), last semester's re-reg
     file, a results extract with marks.
  2. Pick the semester and the checkpoint.
  3. Review the list on screen and download it as Excel.

UI only - the rules live in student_tracker/ghost_risk.py. Nothing is stored.
"""

from __future__ import annotations

import importlib
import io
from datetime import date
from pathlib import Path

import pandas as pd
import streamlit as st

from student_tracker import ghost_risk as gr


def _fresh(module):
    """Reload `module` if its file changed since it was loaded (Streamlit
    Cloud keeps imported modules in memory across redeploys)."""
    stamp = Path(module.__file__).stat().st_mtime
    if getattr(module, "_loaded_mtime", None) != stamp:
        module = importlib.reload(module)
        module._loaded_mtime = stamp
    return module


gr = _fresh(gr)
SRC_STAMP = gr._loaded_mtime

st.set_page_config(page_title="Ghost Risk Checkpoints", page_icon="👻", layout="wide")
st.title("Ghost Risk Checkpoints")
st.caption(
    "Who is at risk of ghosting a block (F with a zero mark), at each checkpoint in the "
    "semester - with a tier, the reasons and a suggested action. Simple published rules, no "
    "model. Nothing is stored: files are processed for this visit only."
)

with st.expander("How the tiers work", expanded=False):
    st.markdown(
        "Rules from *Ghost Students: Early Warning Indicators, Spring 2026*. Block 1 = teaching "
        "weeks 1-4, Block 2 = 5-8, Block 3 = 9-12, Block 4 = 13-16 (Autumn and Spring). The rates "
        "are what happened in Spring 2026 - a reference, not a prediction for one student."
    )
    st.dataframe(gr.rules_table(), hide_index=True, width="stretch")
    st.markdown(
        """
- **A student can meet several indicators** - they get the highest tier, and every reason is listed.
- **Week 2 tiers** apply to students registered in Block k who haven't already ghosted a block this
  semester. Anyone who has ghosted is in the *After any ghost* group (High) instead.
- **"Failed"** means a fail with a mark (F, E or W). A ghost is not a "failed Block k-1" flag.
  Without the results extract, F / FNS can't be split from a ghost, so they count as
  *failed (ghost or fail not distinguished)*.
- **A block with two results** (e.g. `F, C`) counts as its worst result.
- **Not visible in prep data**: the student isn't in the uploaded Class Report(s) (or has no prep
  enrolment), so their engagement can't be checked - they are never treated as having zero hits.
- **Two steps at Week 2.** The re-reg file arrives about a week after the block ends (Week 1 of the
  next block): run it alone to flag students who failed the last block (Medium). A week later, re-run
  with the Week 2 Class Report added: students upgrade to High (failed + zero hits) or are added at
  Low (zero hits only).
"""
    )


# --------------------------------------------------------------------------- #
# Cached loaders                                                              #
# --------------------------------------------------------------------------- #
@st.cache_data(show_spinner="Reading the re-reg file...")
def _load_rereg(data: bytes, _stamp: float) -> pd.DataFrame:
    return gr.load_rereg(io.BytesIO(data))


@st.cache_data(show_spinner="Reading the Class Report...")
def _load_report(data: bytes, name: str, _stamp: float) -> pd.DataFrame:
    return gr.read_class_report(io.BytesIO(data), name)


@st.cache_data(show_spinner="Reading the results extract...")
def _load_results(data: bytes, _stamp: float) -> tuple[pd.DataFrame, bool]:
    return gr.read_results_file(io.BytesIO(data))


@st.cache_data(show_spinner="Working out ghosts and fails...")
def _marks(data: bytes, mapping_items: tuple, _stamp: float) -> tuple[gr.Marks, int]:
    raw, _ = gr.read_results_file(io.BytesIO(data))
    std = gr.standardise_results(raw, dict(mapping_items))
    return gr.Marks.from_results(std), len(std)


# --------------------------------------------------------------------------- #
# Uploads                                                                     #
# --------------------------------------------------------------------------- #
st.subheader("1. Files")
c1, c2 = st.columns(2)
with c1:
    rereg_file = st.file_uploader(
        "Re-reg / progression workbook (required)", type=["xlsx"],
        help="The Banner query export (sheet Query1), mid-semester or end-of-semester layout.")
    prev_file = st.file_uploader(
        "Previous semester's end-of-semester re-reg workbook (optional)", type=["xlsx"],
        help="Gives last semester's Block 4 results for Week 2 of Block 1.")
with c2:
    report_files = st.file_uploader(
        "Prep Class Report(s) (optional - needed for the hit-based and AS indicators)",
        type=["xlsx"], accept_multiple_files=True,
        help="GEDU0016_Class_Report_W… / GEDU0017_Class_Report_W… from the Engagement Report page. "
             "Upload both subjects at once; a student in both has their hits added together.")
    results_file = st.file_uploader(
        "Results extract with marks (optional - needed to tell ghosts from fails)", type=["xlsx"],
        help="One row per student x subject x term, with a grade and a mark. Ghost = F / FNS with "
             "mark 0 (or grade type G).")

if rereg_file is None:
    st.info("Upload the re-reg workbook to start.")
    st.stop()

try:
    rereg = _load_rereg(rereg_file.getvalue(), SRC_STAMP)
except ValueError as exc:
    st.error(f"Couldn't read the re-reg file: {exc}")
    st.stop()
st.caption(f"Re-reg file: **{rereg.attrs['layout']}** layout, {len(rereg):,} students.")

prev_rereg = None
if prev_file is not None:
    try:
        prev_rereg = _load_rereg(prev_file.getvalue(), SRC_STAMP)
        if prev_rereg.attrs["layout"] != gr.END:
            st.warning("The previous semester's file looks like a mid-semester extract - it has no "
                       "Block 4 results. Upload the end-of-semester file.")
    except ValueError as exc:
        st.error(f"Couldn't read the previous semester's re-reg file: {exc}")

reports = None
if report_files:
    frames = []
    for f in report_files:
        try:
            frames.append(_load_report(f.getvalue(), f.name, SRC_STAMP))
        except ValueError as exc:
            st.error(str(exc))
    if frames:
        reports = gr.PrepReports.combine(frames)
        st.caption("Class Reports: " + "; ".join(reports.files)
                   + f". Covers up to **W{reports.covered_week}**.")

marks = None
if results_file is not None:
    try:
        raw, has_header = _load_results(results_file.getvalue(), SRC_STAMP)
    except ValueError as exc:
        st.error(f"Couldn't read the results extract: {exc}")
    else:
        guess = gr.guess_results_mapping(raw, has_header)
        missing = [f for f in gr.REQUIRED_RESULT_FIELDS if not guess.get(f)]
        with st.expander("Results extract columns", expanded=bool(missing)):
            st.caption(("The file has a header row." if has_header else
                        "The file has no header row - columns are named by letter.")
                       + " Check each field points at the right column.")
            options = ["(none)"] + list(raw.columns)
            mapping = {}
            cols = st.columns(4)
            for i, fld in enumerate(gr.RESULT_FIELDS):
                default = guess.get(fld)
                with cols[i % 4]:
                    pick = st.selectbox(gr.RESULT_FIELD_LABELS[fld], options,
                                        index=options.index(default) if default in options else 0,
                                        key=f"map_{fld}")
                mapping[fld] = None if pick == "(none)" else pick
            st.dataframe(raw.head(5), width="stretch")
        try:
            marks, n_rows = _marks(results_file.getvalue(), tuple(sorted(mapping.items())), SRC_STAMP)
            st.caption(f"Results extract: {n_rows:,} Autumn / Spring result rows read.")
        except ValueError as exc:
            st.error(f"Results extract: {exc}")
            marks = None

# --------------------------------------------------------------------------- #
# Semester and checkpoint                                                     #
# --------------------------------------------------------------------------- #
st.subheader("2. Checkpoint")
guess_sem = gr.guess_semester(rereg_file.name)
s1, s2, s3 = st.columns([1, 1, 3])
with s1:
    season = st.selectbox("Semester", ["Autumn", "Spring"],
                          index=0 if guess_sem.season == gr.AUT else 1,
                          help="The semester being checked. For Before Week 1, the one about to start.")
with s2:
    year = st.number_input("Year", min_value=2020, max_value=2100, value=guess_sem.year, step=1)
semester = gr.Semester(int(year), gr.AUT if season == "Autumn" else gr.SPR)

inputs = gr.Inputs(rereg=rereg, semester=semester, reports=reports, prev_rereg=prev_rereg, marks=marks)
offered = gr.available_checkpoints(inputs)
with s3:
    checkpoint = st.radio("Checkpoint", offered, horizontal=True)
    if gr.week2(1) not in offered:
        st.caption("Week 2 of Block 1 appears once last semester's Block 4 results are uploaded "
                   "(previous re-reg file or results extract).")

# --------------------------------------------------------------------------- #
# Results                                                                     #
# --------------------------------------------------------------------------- #
result = gr.run_checkpoint(checkpoint, inputs)

st.subheader(f"3. {checkpoint} - {semester.label}")
for w in result.warnings:
    st.warning(w)
k = gr.week2_block(checkpoint)
if k is not None and reports is None:
    st.info("Step 1 of 2: this run uses the re-reg file only. Re-run next week with the Week 2 "
            "Class Report to add the zero-hits tiers.")

counts = gr.tier_counts(result.table).set_index("Tier")["Students"]
mcols = st.columns(len(gr.TIER_ORDER))
for col, tier in zip(mcols, gr.TIER_ORDER):
    col.metric(tier, f"{counts[tier]:,}")

table = result.table
f1, f2, f3, f4 = st.columns(4)
with f1:
    tiers = st.multiselect("Tier", list(gr.TIER_ORDER),
                           default=[t for t in gr.TIER_ORDER if t != gr.NO_FLAG])
with f2:
    coaches = st.multiselect("Coach", sorted(table["Coach"].unique()))
with f3:
    programs = st.multiselect("Program", sorted(table["Program"].unique()))
with f4:
    campuses = st.multiselect("Campus", sorted(table["Campus"].unique()))

view = table[table["Tier"].isin(tiers)]
if coaches:
    view = view[view["Coach"].isin(coaches)]
if programs:
    view = view[view["Program"].isin(programs)]
if campuses:
    view = view[view["Campus"].isin(campuses)]
st.caption(f"{len(view):,} of {len(table):,} students shown.")
st.dataframe(view, hide_index=True, width="stretch")

today = date.today()
st.download_button(
    "Download Excel",
    data=gr.build_workbook(result, today),
    file_name=gr.output_filename(checkpoint, today),
    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    type="primary",
)
