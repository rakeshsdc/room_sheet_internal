"""
Streamlit UI for the Examination Room Sheet Generator.

Flow:  1) upload files + exam details  ->  2) review / edit the allocation
summary  ->  3) confirm and generate the reports  ->  download.

Run locally with:  streamlit run app.py
"""

import io
import tempfile
import zipfile
from pathlib import Path

import pandas as pd
import streamlit as st

from engine import (
    Room,
    allocate,
    allocation_to_rows,
    allocations_from_rows,
    build_course_wise_room_list_pdfs_by_semester,
    build_master_excel,
    build_room_sheet_docx,
    course_labels,
    parse_rooms_excel,
    parse_students_docx,
    sort_course_students,
    validate_rows,
)

st.set_page_config(page_title="Exam Room Sheet Generator", page_icon="📝", layout="wide")

st.title("📝 Examination Room Sheet Generator")
st.caption(
    "Upload the rooms list and the course-wise student list, check (and if "
    "needed edit) the allocation summary, then generate the room sheets "
    "(Word), the master allocation report (Excel) and the student room "
    "lists (PDF)."
)

with st.sidebar:
    st.header("Exam details")
    college_name = st.text_input("College name", "Sanatana Dharma College Alappuzha")
    exam_title = st.text_input("Exam title", "FYUGP Internal Examination September 2026")
    date_str = st.text_input("Date (DD-MM-YYYY)", "23-09-2026")
    day_str = st.text_input("Day", "Wednesday")
    session_label = st.text_input("Session / time", "FN 10:30 am to 11:30 am")


def _rooms_from_editor(df: pd.DataFrame) -> list[Room]:
    rooms = []
    for _, r in df.iterrows():
        cap = r["Capacity"]
        cap = 0 if pd.isna(cap) else int(cap)
        rooms.append(Room(room_no=str(r["Room No"]), capacity=max(cap, 0)))
    return rooms


def _new_plan(rooms, courses):
    allocations, unallocated = allocate(rooms, courses)
    plan = st.session_state.get("plan", {})
    st.session_state["plan"] = {
        "courses": courses,
        "base_rooms": rooms,
        "rows": allocation_to_rows(allocations, courses),
        "auto_unallocated": unallocated,
        "version": plan.get("version", 0) + 1,   # new editor keys -> editors reset
    }
    st.session_state.pop("results", None)


# ---------------------------------------------------------------------------
# Step 1 - upload
# ---------------------------------------------------------------------------
st.header("1. Upload files")
col1, col2 = st.columns(2)
with col1:
    rooms_file = st.file_uploader("Rooms Excel (Room No, Capacity)", type=["xlsx"])
with col2:
    students_file = st.file_uploader(
        "Students Word doc (Sem / Course name / Code + table per course)", type=["docx"]
    )

with st.expander("Input file formats"):
    st.markdown(
        "**Rooms Excel:** a header row with columns `Room No` and `Capacity`, one room per row.\n\n"
        "**Students Word doc:** for each course, `Sem: ...`, `Course name: ...`, `Code: ...` "
        "lines followed by a table with columns Sl.No / Name Of The Student / APAAR ID / Department."
    )

if st.button("Generate allocation summary", type="primary",
             disabled=not (rooms_file and students_file)):
    with tempfile.TemporaryDirectory() as tmp:
        tmp_path = Path(tmp)
        (tmp_path / "rooms.xlsx").write_bytes(rooms_file.getvalue())
        (tmp_path / "students.docx").write_bytes(students_file.getvalue())
        try:
            rooms = parse_rooms_excel(tmp_path / "rooms.xlsx")
            courses = parse_students_docx(tmp_path / "students.docx")
        except ValueError as e:
            st.error(str(e))
            st.stop()
    sort_course_students(courses)  # department asc, then name asc
    _new_plan(rooms, courses)

plan = st.session_state.get("plan")

# ---------------------------------------------------------------------------
# Step 2 - review / edit the allocation summary
# ---------------------------------------------------------------------------
if plan:
    ver = plan["version"]
    courses = plan["courses"]
    labels = course_labels(courses)

    st.header("2. Allocation summary - review and edit")
    st.caption(
        "Nothing is generated yet. Check how the rooms are filled below. You can "
        "change room capacities, move students between rooms, add or remove a "
        "subject in a room, then confirm."
    )

    st.subheader("Room capacities")
    caps_df = pd.DataFrame(
        [{"Room No": r.room_no, "Capacity": r.capacity} for r in plan["base_rooms"]]
    )
    caps_edit = st.data_editor(
        caps_df,
        key=f"caps_{ver}",
        hide_index=True,
        width="content",
        disabled=["Room No"],
        column_config={"Capacity": st.column_config.NumberColumn(min_value=0, step=1, format="%d")},
    )
    rooms_now = _rooms_from_editor(caps_edit)

    if st.button("Re-run automatic allocation with these capacities"):
        for c in courses:
            c.cursor = 0
        plan["base_rooms"] = rooms_now
        _new_plan(rooms_now, courses)
        st.rerun()

    st.subheader("Students allotted to each room")
    st.caption(
        "Each row = a number of students of one course in one room. Edit the "
        "numbers, change the room or course from the drop-downs, add a row "
        "(+ at the bottom) or delete one (select it and press Delete)."
    )
    rows_df = pd.DataFrame(plan["rows"], columns=["Room No", "Course Code", "Students"])
    rows_edit = st.data_editor(
        rows_df,
        key=f"rows_{ver}",
        hide_index=True,
        num_rows="dynamic",
        width="stretch",
        column_config={
            "Room No": st.column_config.SelectboxColumn(
                options=[r.room_no for r in rooms_now], required=True),
            "Course Code": st.column_config.SelectboxColumn(
                options=list(labels.keys()), required=True),
            "Students": st.column_config.NumberColumn(min_value=0, step=1, format="%d", required=True),
        },
    )
    edited_rows = rows_edit.to_dict("records")
    check = validate_rows(rooms_now, courses, edited_rows)

    left, right = st.columns(2)
    with left:
        st.markdown("**Rooms**")
        room_table = []
        for r in rooms_now:
            used, cap = check["room_load"][r.room_no]
            n_sub = len({lab for room, lab, n in
                         [(x.get("Room No"), x.get("Course Code"), x.get("Students"))
                          for x in edited_rows]
                         if str(room) == r.room_no and n and n == n and n > 0})
            room_table.append({
                "Room No": r.room_no, "Capacity": cap, "Allocated": used,
                "Free seats": cap - used, "Subjects": n_sub,
            })
        st.dataframe(pd.DataFrame(room_table), hide_index=True, width="stretch")
    with right:
        st.markdown("**Courses**")
        course_table = []
        for lab, c in labels.items():
            diff = check["course_diff"][lab]
            course_table.append({
                "Course Code": lab, "Course": c.course_name, "Students": len(c.students),
                "Allotted": len(c.students) + diff,
                "Status": "OK" if diff == 0 else (f"{-diff} not allotted" if diff < 0 else f"{diff} too many"),
            })
        st.dataframe(pd.DataFrame(course_table), hide_index=True, width="stretch")

    if check["incomplete_rows"]:
        st.info(f"{check['incomplete_rows']} incomplete row(s) (missing room, course or count) are ignored.")
    for msg in check["errors"]:
        st.error(msg)
    for msg in check["warnings"]:
        st.warning(msg)
    if not check["errors"]:
        st.success("Every student is allotted to a room. Review the tables above, then confirm.")

    # -----------------------------------------------------------------------
    # Step 3 - confirm and generate
    # -----------------------------------------------------------------------
    st.header("3. Confirm and generate reports")
    if st.button("✅ Confirm allocation and generate reports", type="primary",
                 disabled=bool(check["errors"])):
        allocations = allocations_from_rows(rooms_now, courses, edited_rows)
        with tempfile.TemporaryDirectory() as tmp:
            out_dir = Path(tmp)
            sheets_dir = out_dir / "Room_Sheets"
            sheets_dir.mkdir()
            sheet_paths = []
            for ra in allocations:
                if ra.total_allocated == 0:
                    continue
                p = sheets_dir / f"Room_{ra.room.room_no}.docx"
                build_room_sheet_docx(college_name, exam_title, date_str, day_str,
                                      session_label, ra, p)
                sheet_paths.append(p)

            master_path = out_dir / "Master_Allocation.xlsx"
            build_master_excel(allocations, 0, master_path)

            pdf_paths = build_course_wise_room_list_pdfs_by_semester(
                college_name, exam_title, date_str, day_str, session_label,
                courses, allocations, out_dir / "Student_Room_Lists",
            )

            sheets_zip = io.BytesIO()
            with zipfile.ZipFile(sheets_zip, "w", zipfile.ZIP_DEFLATED) as zf:
                for p in sheet_paths:
                    zf.write(p, arcname=p.name)

            all_zip = io.BytesIO()
            with zipfile.ZipFile(all_zip, "w", zipfile.ZIP_DEFLATED) as zf:
                for p in sheet_paths:
                    zf.write(p, arcname=f"Room_Sheets/{p.name}")
                zf.write(master_path, arcname="Master_Allocation.xlsx")
                for p in pdf_paths:
                    zf.write(p, arcname=f"Student_Room_Lists/{p.name}")

            st.session_state["results"] = {
                "all_zip": all_zip.getvalue(),
                "sheets_zip": sheets_zip.getvalue(),
                "master": master_path.read_bytes(),
                "pdfs": [(p.name, p.read_bytes()) for p in pdf_paths],
                "n_sheets": len(sheet_paths),
            }

results = st.session_state.get("results")
if plan and results:
    st.success(f"Reports generated for {results['n_sheets']} room(s). "
               "If you edit the allocation again, press Confirm again to refresh them.")
    st.subheader("Download")
    st.download_button(
        "⬇️ Download everything (.zip: room sheets + master report + student room lists)",
        data=results["all_zip"], file_name="Exam_Room_Reports.zip",
        mime="application/zip", key="dl_all", type="primary",
    )
    st.markdown("**Or download individually:**")
    st.download_button(
        "⬇️ Room sheets (.zip of .docx)", data=results["sheets_zip"],
        file_name="Room_Sheets.zip", mime="application/zip", key="dl_sheets",
    )
    st.download_button(
        "⬇️ Master allocation report (.xlsx)", data=results["master"],
        file_name="Master_Allocation.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        key="dl_master",
    )
    for i, (fname, fbytes) in enumerate(results["pdfs"]):
        st.download_button(
            f"⬇️ Student room list: {fname}", data=fbytes, file_name=fname,
            mime="application/pdf", key=f"dl_pdf_{i}",
        )
