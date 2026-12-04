# Re-registration report — what each column means

One reference so coaches, team leads and the data team read the report the
same way. Column letters are for the **Coach View** tab (also the layout of
every per-coach file in the zip download). The full sheet (`Query1`) has the
raw extract first and the same advice columns after it (`AK`–`AU`).

Coaches read this as the *Report Column Guide* page in the app
([rereg_column_guide.html](rereg_column_guide.html)). Change both together.

Why each student gets the template they do is in
[rereg_principles_and_templates.md](rereg_principles_and_templates.md).

---

## How to read the advice cells (S–W)

| You see | It means |
|---|---|
| **Black text** | Register this subject in this block. This is the advice. |
| *Grey italic* (download) / `(brackets)` (on-screen preview) | For reference only. **Don't register it.** See the three cases below. |
| `+1 elective` | Register any elective in this block. |
| Blank | Nothing to register in this block. |
| `You do not need to register in a subject` | Nothing to register this session. |

**Grey shows up in three situations:**

1. **Mid-semester report** (target ends in `Block 3`). Blocks 1–2 (T, U) have
   already started. They show what the student **was enrolled in**, with its
   result:
   - `GEDU1001 ✓`: passed
   - `GEDU1001 ✗`: failed (F, FNS, E or W)
   - `GEDU1001` with no mark: enrolled, no grade recorded yet
   - `0`: **not enrolled** in that block at all

   Only Blocks 3–4 (V, W) are advice. Anything still owed from Blocks 1–2 is in
   the Advice Reason ("still owes X, Y — take next Autumn").
2. **Paused students** (Deferred / Leave of Absence, column I). **Every** advice
   cell is grey, because the plan is provisional until they confirm they're
   returning. Grey here does **not** mean a past registration.
3. **Summer report.** A grey subject is one the student still needs that
   doesn't run in Summer at their campus (or the Summer block is full). They
   take it in a later session. The Advice Reason says which. It can also be a
   subject or elective **awaiting PC approval**: the student's plan is over
   20CP, so they register the prep now and wait for the PC's decision.

> The ✓ / ✗ / 0 marks exist only on the mid-semester report, and only for this
> session's Blocks 1–2, because that's the only place the file carries a result
> for each block. Elsewhere a failed subject and a never-attempted one look the
> same in the data (both just "still to pass").

---

## Column by column (Coach View)

| Col | Column | What it tells you |
|---|---|---|
| A | STUDENT_ID | Student number. |
| B–D | FIRST_NAME, LAST_NAME, PREFERRED_NAME | Name. Use the preferred name in comms. |
| E | INSTITUTION_EMAIL_ADDRESS | Student email. |
| F | Coach | Assigned success coach. Also the file each student lands in for the per-coach split. |
| G | PROGRAM_CD | Diploma program code (e.g. 7196; 9031 = Nursing). |
| H | COMMENCEMENT_PERIOD | When they started. Decides current vs old cohort, and "commencing". |
| I | STUDY_PATH_STATUS | `Active Study Path`, or **Deferred / Leave of Absence** (= paused). |
| J | Progression Outcome | Raw standing from the extract: Good Standing, At Risk, Conditional Enrolment, Exclusion. **Blank for some students.** Column K explains the blanks. |
| K | Study Status | Column J with no silent blanks: the outcome if there is one, else `Not yet assessed (commencing)`, `Not assessed (paused)` or **`No outcome recorded - review`** (a student who should have an outcome and doesn't). |
| L | Other Enrolment | `Also enrolled: program X (coach)` when the same student has a second program row. Check which one is real. |
| M | Student Status | Count of what's left: "Outstanding: 1 prep, 2 core, 2 electives", or "All passed". |
| N | Progress Bar | The same as a bar and percentage. |
| O | Progress | Position by position across the whole course: `✓` passed, `◐` registered now (not passed yet), `○` still to pass. `○` covers failed *and* not yet attempted, because the file can't tell them apart. That's why it isn't `✗`, which means "failed" in T/U. |
| P | Withdrawal Flag | Mid-semester only, commencing students with **no pass** in Blocks 1–2 this session. See [the flags](#withdrawal-flag-column-p) below. Blank for everyone else, and **always blank for a paused student** (they get a note in the Advice Reason instead). |
| Q | Messaging Template | Which email/tab: Commencing, Template 1A / 1B / 1C / 2 / 3, Transition. Paused students are also collected on the *Paused – check enrolment* tab of the per-coach files. |
| R | Rereg Principle | The situation behind the template (On Pattern, Mostly Progressing, 3+ Sessions, …). |
| S | Prep Registration Advice | Prep subject to register (GEDU0016 / GEDU0017), if any. |
| T | Block 1 Registration Advice | Block 1 advice. **On a mid-semester report: what they took in Block 1 + result (grey).** |
| U | Block 2 Registration Advice | Block 2 advice. **On a mid-semester report: what they took in Block 2 + result (grey).** |
| V | Block 3 Registration Advice | Block 3 subject to register. |
| W | Block 4 Registration Advice | Block 4 subject to register. |
| X | Earliest Completion | Soonest they could finish at full load. `(est.)` = a projection; blank when it can't be estimated. |
| Y | Advice Reason | The plain-English why: what to register, what's owed later, the Conditional Enrolment cap, paused notes, and assumptions to sanity-check. **Read this before contacting the student.** |

In the per-coach files, S–W also carry the subject name after each code
(`GEDU1001 — Name`).

### Mid-semester report: registration check

On a mid-semester report three extra columns sit beside the Block 3 and 4
advice, so from V onwards the letters shift:

| Col | Column | What it tells you |
|---|---|---|
| V | Block 3 Registration Advice | As above. |
| W | Block 3 Registered | What the student is **actually registered in** for Block 3 right now. |
| X | Block 4 Registration Advice | As above. |
| Y | Block 4 Registered | What they're actually registered in for Block 4. |
| Z | Registration Check | `OK` = already registered as advised, no message needed. Otherwise a to-do per block: `register EDUC1013`, `register an elective`, `drop BLDG1019` (registered, but nothing is advised, e.g. over the Conditional Enrolment cap or advised to withdraw), `check: registered X, advised Y`, or `check X (a course subject, elective advised)`. Paused and Excluded students say so instead. |
| AA | Earliest Completion | As X above. |
| AB | Advice Reason | As Y above. |

Any registered subject that isn't one of the program's own subjects or preps
counts as an elective.

---

## Withdrawal Flag (column P)

Only on a mid-semester report, and only for a **commencing, not paused**
student who has **no pass** in Blocks 1–2 this session:

| Flag | When | What to do |
|---|---|---|
| **ADVISE WITHDRAWAL** (red) | At least one ✗ in Blocks 1–2 (the other block can be ✗ or `0`), **and** registered in Block 3 or 4 | Withdrawal conversation: drop Blocks 3–4, restart next semester. No subject advice. The Advice Reason lists the failed subjects. |
| **CHECK ENROLMENT** (amber) | Not enrolled in Block 1 or 2 (`0`/`0`), **or** no Block 3/4 registration, so there's nothing to withdraw from | Not a withdrawal. Confirm the enrolment is right, or whether they're still studying. Normal advice is shown. |
| **AWAITING GRADE** | Enrolled in Block 1 or 2 with no grade recorded yet | Nothing yet. Re-run once grades are in. Normal advice is shown. |

The Advice Reason starts with a line explaining which case applies.

---

## Rules worth knowing

- **Conditional Enrolment = 30 credit points per semester, max.** On a
  mid-semester report the cap applies to the rest of this semester and starts
  from what the student is **actually enrolled in** this session: 10cp for each
  Block 1–2 subject (passed or failed) and 15cp for a prep they're doing now
  ("Prep in progress"). The Advice Reason shows the total, e.g. "Already
  enrolled this session: 35cp of 30". Blocks 3–4 only get what still fits, in
  the order failed / owed subjects, then electives, then prep. If nothing fits
  it says "30cp cap reached". What doesn't fit is listed under "Still to pass
  (later session)".
- **Summer advice goes out in rounds**, one per set of coaching templates.
  *Round 1* (mid-SB3): enrolments assumed to pass, SU1 + prep advised, SU2
  shown for later. *Round 2* (after SB4 results): actual results, SU1
  reconfirmed and SU2 advised, block subjects only - a prep still owed is
  listed under *Owes prep* and added on top in Round 3 (after Spring results).
  Whether Summer helps is judged with that prep counted (up to 35cp), so a
  student whose early finish relies on it is on 2a with *Finish needs the
  prep* saying which prep, the total and its approval.
  What a student has already registered in Summer never changes the advice;
  it's shown beside it in the *Registered* columns with an *Action*
  (Register / A-OK / Change). The *2b Come back in Autumn* tab lists students
  who failed in SB3/SB4 and whom Summer doesn't bring forward; *Why Autumn*
  says whether the Round 1 advice had them finishing with Summer. An active
  student with no SB3/SB4 registration keeps the advice, flagged in
  *Registration check*. *Round 3* (after Spring results): the prep round -
  students who still owe GEDU0016 / GEDU0017 and whom Summer brings forward.
  The prep goes beside the Round 2 block subjects the finish still needs,
  up to 35cp. Every round advises the smallest Summer plan that gets the
  same finish: a subject that isn't needed is listed in *Not needed in
  Summer* (take it next Autumn), so where the prep alone brings the finish
  forward it's advised alone. A student with no prep advised whose advice
  differs from Round 2's (a subject they don't need, or Summer advice Round 2
  missed) is on *3b Round 2 change*: what to take in SU1 / SU2, what to leave
  for Autumn, and *Round 2 advised* (worked out again from the extract - check
  it against what was sent). One whose Round 2 advice stands isn't on Round 3. Within the 35cp: 21-25cp is a PC approval (*PC approval*, PC files
  by program), over 25cp a rule waiver (*Rule waiver*, not in the PC files).
  Both preps (30cp, rule waiver) are advised only when no block subject goes
  beside them; otherwise one, and *Both preps owed* flags the other for
  Autumn. The *Action detail* says to register the prep now and the rest only
  once approved. Conditional Enrolment stays at one Summer subject: a Round 2
  subject that brings the finish forward stands (no prep in Round 3);
  otherwise the prep is the one subject. A student with two program rows in
  the extract is advised on each row and flagged in *Other Enrolment* (the
  other program, start, standing and coach), so the two coaches can compare.
  Each round's workbook has a *Read me* tab. An advice cell with nothing to
  register says *No subject advised*. The workbook is the master copy with
  every column; the *split by coach* files keep only the student details
  (ID, names, email, coach, program, campus) and the advice: 2a *SU1 Subject*
  and *SU2 Subject* (plus *Finish needs the prep* when used), 2b nothing more,
  3a *Prep Subject*, *SU1 Subject*, *SU2 Subject*, *Not needed in Summer*,
  *PC approval* and *Rule waiver*, 3b *SU1 Subject*, *SU2 Subject*, *Not
  needed in Summer* and *Round 2 advised*, Excluded the *Progression Outcome* - with a short *Read me* for
  those columns.
- **Summer = 20 credit points without approval.** That's two program subjects.
  A prep plus a subject or elective is 25CP, which needs the PC's approval (no
  rule waiver). From Round 2 on, the prep can go on top of two subjects (35CP):
  over 25CP is a rule waiver. Coaches advise the prep and hold the rest until it's
  approved. On the Round 1 shortlist, *PC approval* says who and what, and the PC
  files by program carry a *PC decision* dropdown (Approve / Prep only /
  Subject only). A subject that only runs at another campus still needs a rule
  waiver: the Advice Reason names the campus.
- **Conditional Enrolment = one Summer subject.** WSU caps Conditional
  Enrolment at 10CP in Summer, with no rule waiver to go over. The prep counts
  as the one subject, so the advice gives the prep first, or their best subject
  if only that brings their finish forward. *Or instead (Conditional
  Enrolment)* shows the other choice and when they'd finish with it, so the
  student can swap. These students never need PC approval.
- **Round 1b = one GEDU subject left.** A separate list in the Round 1 view, on
  results alone: nothing they're enrolled in counts as passed, and a student
  enrolled in that subject now isn't listed. *CP completed* is worked out from a
  110CP diploma, so 95CP means only a prep is left.
- **Summer registration check.** When the extract has the Summer registration
  columns, the page lists who is registered in Summer and their CP (prep 15cp,
  block subject 10cp), flagging anyone over 20cp or over the 25cp limit, and any
  Conditional Enrolment student in more than one Summer subject. It
  shows who is over, not who was approved, so compare it with the PC decisions.
- **Files with no pass information are refused.** If the Status columns have no
  "Completed", "Currently Registered" or 1, no advice is produced, because every
  student would read as owing everything. The registration check still runs.
- **Exclusion**: no advice. Refer to the coach.
- **Paused**: advice is provisional (grey), no withdrawal advice, no comms until
  they confirm they're returning.
- **Full sheet only** (`Query1`): `Advice Source` says which engine produced the
  row (Grant calculator, position-based, v2 rule-tree, withdrawal, Summer). It's
  for checking, not for coaches.
