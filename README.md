# Examination Room Sheet Generator

Generates one exam room sheet (Word) per room, plus a master allocation
report (Excel), from:

1. A **Rooms Excel** file — Room No + Capacity
2. A **Students Word doc** — one block per course (Sem / Course name /
   Code / student table)

It fills each room to capacity in order, splitting a course across
rooms when it doesn't fully fit, and continuing that course's serial
numbers into the next room.

## Run locally

```bash
pip install -r requirements.txt
streamlit run app.py
```

Then open the local URL Streamlit prints (usually http://localhost:8501).

## Deploy for free on Streamlit Community Cloud

1. Create a new **public or private GitHub repo** and push these three
   files (`app.py`, `engine.py`, `requirements.txt`) plus this README.
2. Go to [share.streamlit.io](https://share.streamlit.io), sign in with
   GitHub, click **New app**.
3. Pick your repo, branch `main`, and main file path `app.py`.
4. Click **Deploy**. You'll get a permanent `https://<something>.streamlit.app`
   link you can bookmark and reuse every exam session — no reinstalling
   anything.

Any time you `git push` an update, the deployed app updates itself
automatically within a minute or two.

## Input file formats

### Rooms Excel (`rooms.xlsx`)

One sheet, header row required:

| Room No | Capacity |
|---------|----------|
| 24      | 32       |
| 25      | 32       |
| 26      | 60       |

- Column names are matched case-insensitively (`Room No`, `Room No.`,
  `Room Number`, `Room` all work; same for `Capacity` / `Max Capacity`).
- Capacity is the literal number of students/seats in that room.
- Rooms are filled **in the order they appear** in this sheet, so put
  them in whatever priority order you want used first.

### Students Word doc (`students.docx`)

Repeat this block for every course, in the order you want them
allocated (courses are drawn from top to bottom, filling rooms as it
goes):

```
Sem: Sem 3

Course name: MINOR 1- UK3DSCSGE206 DRAMA AND ALANKARA

Code: S3M1SGK

| Sl. No | Name Of The Student | APAAR ID     | Department |
|--------|----------------------|--------------|------------|
| 1      | Anagha B Shenoy      | 999881648202 | Hindi      |
| 2      | Anugraha Gireesh     | 786054768564 | English    |
| ...    | ...                  | ...          | ...        |
```

- The `Sem:`, `Course name:`, `Code:` lines can be bold/plain, and
  `Course name:` can wrap across more than one line — the parser
  re-joins it automatically.
- The table's header row can be in any column order; it's matched by
  keyword (`name`, `apaar`, `department`/`dept`). The **original
  Sl.No column in the Word doc is ignored** — the generator always
  renumbers using `Code` + a running number, continuing across rooms
  if a course is split.
- `Code` becomes the room-sheet Sl.No prefix (e.g. `S3M1SGK01`,
  `S3M1SGK02`, ...). Make sure every course has a unique code.

## What you get back

- `Room_<no>.docx` for every room that received at least one student —
  formatted like the original sample: college name, exam title,
  date/day/session/room row, one heading + table per course present in
  that room, and a totals/signature footer.
- `Master_Allocation.xlsx` with:
  - **Room Summary** — capacity, allocated count, free seats, and which
    courses/counts are in each room
  - **Student Allocation** — every student with their final room and
    Sl.No, one row each (useful for records / verifying counts)
  - **Warnings** (only if present) — flags if total capacity was less
    than the total number of students, so some students couldn't be
    seated
- One **course-wise room list PDF per semester** (e.g. `S3_23-09-2026_FN.pdf`,
  `S5_23-09-2026_FN.pdf`) for posting/sharing with students: one course per
  page (heading repeats if a course spans more than one page), with each
  student's Sl.No, APAAR ID, Name, Department, and their assigned **Room
  No.**, so a student can look up their room without needing to see the
  room-wise sheets at all.

## Notes / limitations of this version

- **Allocation strategy adapts to the exam being run**:
  - **Multiple semesters present** (e.g. a Sem 3 + Sem 5 exam held
    together): each room is filled with, as close as possible, an
    **equal number of students from each semester**, and — within a
    room — from **exactly one course per semester** wherever possible.
    Mixing more than one course of the *same* semester into a single
    room only happens as a last resort, once that semester has no
    partner semester left to pair with.
  - **Only one semester present** (e.g. a Sem-5-only exam across several
    different subjects): the exact same balancing logic applies, but the
    grouping switches from *semester* to **course Code** — so a room's
    capacity is instead split as evenly as possible **between the
    subjects**, e.g. 50% from one subject's code and 50% from another's.
    A third/fourth subject only gets pulled in once two are exhausted (as
    a last resort, same as the semester case). This is decided
    automatically from the data: if the Word doc's `Sem:` lines are all
    the same value, code-based balancing kicks in; if more than one
    distinct semester is found, semester-based balancing is used, as
    before. All other rules (room-size-first filling, the +2 orphan
    tolerance, no stranded students, per-course footer breakdown) apply
    identically in both modes.
  - **40–60% flexibility**: a room is split 50/50 between its two paired
    subjects (or semesters) wherever possible, but each side may take
    anywhere from 40% to 60% of the room if that lets a course finish
    cleanly instead of leaving a few students (fewer than 6) stranded
    in another room. A subject with fewer students left than its 40%
    share is simply taken whole. Rooms are filled biggest-first, always
    pairing the two subjects with the most students remaining, so the
    largest subjects land in the largest rooms. A 1–2 seat gap is left
    empty rather than filled with a 1–2 student sliver, as long as the
    remaining rooms can still seat everyone.
  - Critically, in either mode a room keeps being filled — moving on to
    further courses/pairs as needed — **until it's actually full or no
    students remain anywhere**, rather than stopping after just one
    course-pair. This means a room is never left with large empty seats
    just because the specific course-pair it started with happened to run
    out early; it keeps pulling in further course-pairs (or same-group
    courses, as a last resort) to fill up before moving to the next room.
- **No stranded students**: a room's target seat count is allowed to flex
  by up to **2 seats** (over or under its nominal capacity) specifically to
  avoid leaving 1-2 students of a course stranded alone in a different room
  from the rest of their course-mates. If finishing a course would leave a
  1-2 student remainder, those students are pulled into the current room
  instead (even if that puts it 1-2 over capacity) so the whole course
  stays together. This is a best-effort heuristic, not a global optimizer —
  in the very rare case where two courses would both need this "finish me
  off" absorption in the exact same room, one of them is trimmed back to
  its natural share to keep the room within the +2 tolerance.
- Each room sheet's totals line lists the count **per course** present in
  that room (not just per semester), e.g.
  `Total 33 (Sem 3-S3M1SGK=17, Sem 5-S5M1POS=16)`, so a room with more than
  one course of the same semester (the last-resort case above) still shows
  a clear breakdown.
- Bench-level seating (who sits next to whom) is intentionally **not**
  encoded in the sheet — the invigilator arranges seating from the printed
  list, same as your original process.
- All processing happens locally in the browser session / Streamlit
  server; no student data is sent anywhere else.


## Workflow (preview, edit, confirm)

1. Enter exam details (sidebar) and upload the Rooms Excel and Students Word file.
2. Press **Generate allocation summary**. Nothing is generated yet; you see how each room is filled.
3. **Edit if needed:**
   - change a room's *Capacity* and press *Re-run automatic allocation*, or
   - edit the *Students allotted to each room* table directly: change the count, change the room or course from the drop-down, add a row (add a subject to a room) or delete a row.
   - The course and room tables update live. Every student must be allotted exactly once to confirm. A room over capacity is only a warning.
4. Press **Confirm allocation and generate reports**.
5. Download **everything as one .zip** (Room_Sheets/, Master_Allocation.xlsx, Student_Room_Lists/) or each file individually.

Requires Streamlit 1.50 or newer (see requirements.txt).

## Malayalam / Hindi / Sanskrit text in the PDF

The student room-list PDFs use `fpdf2` + `uharfbuzz` with the bundled `fonts/FreeSans*.ttf`, which cover Latin (including Sanskrit IAST marks such as Ā, Ṇ, Ṣ), Malayalam and Devanagari with correct letter joining. Keep the `fonts/` folder in the repository next to `engine.py`.
