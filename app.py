import os
import importlib
import streamlit as st
import pandas as pd
import college_helper
import letter_generator
import excel_generator


def _reload_if_changed(module):
    """Reload module only when its source file mtime changes (dev convenience, safe in prod)."""
    path = getattr(module, "__file__", None)
    if not path or not os.path.exists(path):
        return
    mtime = os.path.getmtime(path)
    last_mtime = getattr(module, "_loaded_mtime", None)
    if last_mtime is not None and last_mtime != mtime:
        importlib.reload(module)
    module._loaded_mtime = mtime


_reload_if_changed(letter_generator)
_reload_if_changed(excel_generator)

st.set_page_config(
    page_title="RLE / RPV Letter Generator",
    page_icon="📄",
    layout="centered"
)

st.title("RLE / RPV Letter Generator")
st.caption("Generate official Mumbai University Reserve Result letters in Word (.docx) and Excel (.xlsx) format.")


@st.cache_data
def get_college_options():
    return ["(Select from list)"] + college_helper.get_college_dropdown_options()


dropdown_opts = get_college_options()

# --- SESSION STATE INITIALIZATION ---
DEFAULT_STATE = {
    "students": [],
    "candidate_name": "",
    "college_code": "",
    "college_dropdown": "(Select from list)",
    "college_name": "",
    "college_address": "",
    "seat_no": "",
    "exam_name": letter_generator.EXAM_LIST[0],
    "exam_session": "",
    "cgpa": "",
    "gpa_1": "",
    "gpa_2": "",
    "gpa_3": "",
    "gpa_4": "",
    "gpa_5": "",
    "outward_no": "",
    "copy_outward_no": "",
    "year": "2026",
    "date": "",
    "use_exact_typo": True,
    "include_univ_header": False,
    "form_feedback": None,
}

for k, v in DEFAULT_STATE.items():
    if k not in st.session_state:
        st.session_state[k] = v

if st.session_state.exam_name not in letter_generator.EXAM_LIST:
    st.session_state.exam_name = letter_generator.EXAM_LIST[0]


# --- CALLBACKS ---
def on_college_code_change():
    code = st.session_state.college_code.strip()
    c_name, _, c_addr = college_helper.get_college_by_code(code)
    st.session_state.college_name = c_name
    st.session_state.college_address = c_addr
    matched_opt = "(Select from list)"
    if code:
        for opt in dropdown_opts:
            if opt.startswith(f"{code} - "):
                matched_opt = opt
                break
    st.session_state.college_dropdown = matched_opt


def on_college_dropdown_change():
    selected = st.session_state.college_dropdown
    if selected and selected != "(Select from list)":
        code = selected.split(" - ")[0].strip()
        st.session_state.college_code = code
        c_name, _, c_addr = college_helper.get_college_by_code(code)
        st.session_state.college_name = c_name
        st.session_state.college_address = c_addr


def build_current_entry() -> dict:
    return {
        "name": st.session_state.candidate_name.strip(),
        "college_code": st.session_state.college_code.strip(),
        "college_name": st.session_state.college_name.strip(),
        "college_address": st.session_state.college_address.strip(),
        "seat_no": st.session_state.seat_no.strip(),
        "exam_name": st.session_state.exam_name,
        "exam_session": st.session_state.exam_session.strip(),
        "cgpa": st.session_state.cgpa.strip(),
        "gpa_1": st.session_state.gpa_1.strip(),
        "gpa_2": st.session_state.gpa_2.strip(),
        "gpa_3": st.session_state.gpa_3.strip(),
        "gpa_4": st.session_state.gpa_4.strip(),
        "gpa_5": st.session_state.gpa_5.strip(),
        "outward_no": st.session_state.outward_no.strip(),
        "copy_outward_no": st.session_state.copy_outward_no.strip(),
        "year": st.session_state.year.strip(),
        "date": st.session_state.date.strip(),
        "use_exact_typo": st.session_state.use_exact_typo,
        "include_univ_header": st.session_state.include_univ_header,
    }


def clear_student_fields():
    st.session_state.candidate_name = ""
    st.session_state.seat_no = ""
    st.session_state.cgpa = ""
    st.session_state.gpa_1 = ""
    st.session_state.gpa_2 = ""
    st.session_state.gpa_3 = ""
    st.session_state.gpa_4 = ""
    st.session_state.gpa_5 = ""
    st.session_state.outward_no = ""
    st.session_state.copy_outward_no = ""


def add_student_callback():
    entry = build_current_entry()
    if not entry["name"] and not entry["seat_no"]:
        st.session_state.form_feedback = (
            "warning",
            "Please enter Candidate Name or Seat Number before adding a student.",
        )
        return

    st.session_state.students.append(entry)
    label = entry["name"] or entry["seat_no"]
    count = len(st.session_state.students)
    clear_student_fields()
    st.session_state.form_feedback = (
        "success",
        f"Added student #{count} ({label}). Enter next student details or download below.",
    )


def clear_all_callback():
    st.session_state.students = []
    clear_student_fields()
    st.session_state.form_feedback = ("info", "Cleared all added students and current entry.")


def remove_selected_student(idx: int):
    if 0 <= idx < len(st.session_state.students):
        removed = st.session_state.students.pop(idx)
        label = removed.get("name") or removed.get("seat_no") or f"#{idx + 1}"
        st.session_state.form_feedback = ("info", f"Removed student: {label}")


def load_student_to_edit(idx: int):
    if 0 <= idx < len(st.session_state.students):
        item = st.session_state.students.pop(idx)
        st.session_state.candidate_name = item.get("name", "")
        st.session_state.college_code = item.get("college_code", "")
        st.session_state.college_name = item.get("college_name", "")
        st.session_state.college_address = item.get("college_address", "")
        st.session_state.seat_no = item.get("seat_no", "")
        if item.get("exam_name") in letter_generator.EXAM_LIST:
            st.session_state.exam_name = item["exam_name"]
        st.session_state.exam_session = item.get("exam_session", "")
        st.session_state.cgpa = item.get("cgpa", "")
        st.session_state.gpa_1 = item.get("gpa_1", "")
        st.session_state.gpa_2 = item.get("gpa_2", "")
        st.session_state.gpa_3 = item.get("gpa_3", "")
        st.session_state.gpa_4 = item.get("gpa_4", "")
        st.session_state.gpa_5 = item.get("gpa_5", "")
        st.session_state.outward_no = item.get("outward_no", "")
        st.session_state.copy_outward_no = item.get("copy_outward_no", "")
        st.session_state.year = item.get("year", "2026")
        st.session_state.date = item.get("date", "")
        st.session_state.use_exact_typo = item.get("use_exact_typo", True)
        st.session_state.include_univ_header = item.get("include_univ_header", False)
        on_college_code_change()
        # Preserve edited college name/address from item if user customized it
        st.session_state.college_name = item.get("college_name", "")
        st.session_state.college_address = item.get("college_address", "")
        st.session_state.form_feedback = ("info", "Loaded student into form for editing.")


# Show feedback banner if set
if st.session_state.form_feedback:
    level, msg = st.session_state.form_feedback
    st.session_state.form_feedback = None
    if level == "success":
        st.success(msg)
    elif level == "warning":
        st.warning(msg)
    else:
        st.info(msg)


# --- 1. RECIPIENT DETAILS ---
st.subheader("1. Recipient Details")
st.text_input(
    "Candidate Name",
    key="candidate_name",
    placeholder="e.g. Shri. Sawant Shridhar Ajay",
)

st.text("C/o. The Principal, (Fixed)")

c_code_col, c_drop_col = st.columns([1, 2])
with c_code_col:
    st.text_input(
        "College Code",
        key="college_code",
        placeholder="e.g. 399",
        on_change=on_college_code_change,
    )

with c_drop_col:
    st.selectbox(
        "Search College",
        dropdown_opts,
        key="college_dropdown",
        on_change=on_college_dropdown_change,
    )

st.text_area(
    "College Name (Auto-fetched)",
    key="college_name",
    height=70,
    help="College name fetched from College Master. Text wraps automatically.",
)

st.text_area(
    "College Address (Optional)",
    key="college_address",
    height=60,
    placeholder="e.g. Taluka, District, Pincode",
)

# --- 2. SUBJECT & EXAMINATION DETAILS ---
st.subheader("2. Subject & Examination Details")
st.text_input(
    "Seat / Candidate Number",
    key="seat_no",
    placeholder="e.g. 1014900",
)

st.selectbox(
    "Exam Name",
    letter_generator.EXAM_LIST,
    key="exam_name",
)

st.text_input(
    "Exam Session",
    key="exam_session",
    placeholder="e.g. April, 2024 or MAY 2025",
)

# --- 3. RESULT & GPAs ---
is_sem_v = letter_generator.is_sem_v_exam(st.session_state.exam_name)

st.subheader("3. Result & GPAs")
st.text_input(
    "Sem V GPA (Optional)" if is_sem_v else "Final (Overall) CGPA (Optional)",
    key="cgpa",
    placeholder="e.g. 8.67 or leave blank",
)

if is_sem_v:
    st.write("Previous Semester GPAs (Sem I to Sem IV):")
    gpa_cols = st.columns(4)
    with gpa_cols[0]:
        st.text_input("Sem I", key="gpa_1")
    with gpa_cols[1]:
        st.text_input("Sem II", key="gpa_2")
    with gpa_cols[2]:
        st.text_input("Sem III", key="gpa_3")
    with gpa_cols[3]:
        st.text_input("Sem IV", key="gpa_4")
else:
    st.write("Previous Semester GPAs (Sem I to Sem V):")
    gpa_cols = st.columns(5)
    with gpa_cols[0]:
        st.text_input("Sem I", key="gpa_1")
    with gpa_cols[1]:
        st.text_input("Sem II", key="gpa_2")
    with gpa_cols[2]:
        st.text_input("Sem III", key="gpa_3")
    with gpa_cols[3]:
        st.text_input("Sem IV", key="gpa_4")
    with gpa_cols[4]:
        st.text_input("Sem V", key="gpa_5")

# --- 4. OUTWARD & OFFICE REFERENCE ---
st.subheader("4. Outward & Date (Optional)")
ref_c1, ref_c2 = st.columns(2)
with ref_c1:
    st.text_input("Outward Number", key="outward_no", placeholder="e.g. 3646 or blank")
    st.text_input("Copy Outward Number", key="copy_outward_no", placeholder="e.g. 3648 or blank")
with ref_c2:
    st.text_input("Year", key="year", placeholder="2026")
    st.text_input("Date", key="date", placeholder="16 / 11 / 2026")

opt_c1, opt_c2 = st.columns(2)
with opt_c1:
    st.checkbox("Keep original template text ('rsesult')", key="use_exact_typo")
with opt_c2:
    st.checkbox(
        "Include University Name & Crest Logo",
        key="include_univ_header",
        help="Leave unchecked if printing on pre-printed official letterhead.",
    )

# --- ADD MORE STUDENTS / LETTERS (+) BUTTON ---
st.markdown("---")
btn_c1, btn_c2 = st.columns([2, 1])
with btn_c1:
    st.button(
        "➕ Add Student / Letter",
        on_click=add_student_callback,
        width="stretch",
        help="Add the current student to the batch and clear fields for the next student.",
    )
with btn_c2:
    st.button(
        "Clear Form",
        on_click=clear_student_fields,
        width="stretch",
    )

# --- ADDED STUDENTS LIST ---
if st.session_state.students:
    st.subheader(f"Added Students ({len(st.session_state.students)})")
    table_rows = []
    for idx, item in enumerate(st.session_state.students, start=1):
        table_rows.append({
            "Sr.": idx,
            "Candidate Name": item.get("name", ""),
            "Seat No.": item.get("seat_no", ""),
            "College Code": item.get("college_code", ""),
            "Exam Name": item.get("exam_name", ""),
            "Session": item.get("exam_session", ""),
            "CGPA / GPA": item.get("cgpa", ""),
        })
    st.dataframe(pd.DataFrame(table_rows), width="stretch", hide_index=True)

    # Row management controls
    manage_opts = [
        f"{i + 1}. {s.get('name') or s.get('seat_no') or 'Student'} ({s.get('seat_no') or 'No Seat'})"
        for i, s in enumerate(st.session_state.students)
    ]
    m_c1, m_c2, m_c3, m_c4 = st.columns([3, 1, 1, 1])
    with m_c1:
        selected_row_label = st.selectbox(
            "Select student to edit or remove",
            manage_opts,
            label_visibility="collapsed",
        )
        selected_idx = manage_opts.index(selected_row_label)
    with m_c2:
        st.button(
            "Edit",
            on_click=load_student_to_edit,
            args=(selected_idx,),
            width="stretch",
        )
    with m_c3:
        st.button(
            "Remove",
            on_click=remove_selected_student,
            args=(selected_idx,),
            width="stretch",
        )
    with m_c4:
        st.button(
            "Clear All",
            on_click=clear_all_callback,
            width="stretch",
        )

# --- PREPARE COMBINED EXPORT LIST ---
current_entry = build_current_entry()
current_has_data = bool(current_entry["name"] or current_entry["seat_no"])

export_list = list(st.session_state.students)
if current_has_data:
    export_list.append(current_entry)

# --- DOWNLOAD SECTION (TWO SEPARATE DOWNLOAD BUTTONS) ---
st.markdown("---")
st.subheader("Download Letters & Excel Data")

if not export_list:
    st.info("Enter at least one student above to generate the Word letter and Excel file.")
    dl_c1, dl_c2 = st.columns(2)
    with dl_c1:
        st.download_button(
            label="📥 Download Word Letters (.docx)",
            data=b"",
            file_name="RLE_Letters.docx",
            mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
            type="primary",
            width="stretch",
            disabled=True,
        )
    with dl_c2:
        st.download_button(
            label="📊 Download Excel Data (.xlsx)",
            data=b"",
            file_name="RLE_Students_Data.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            width="stretch",
            disabled=True,
        )
else:
    total_count = len(export_list)
    if st.session_state.students and current_has_data:
        st.caption(
            f"Ready to download: {total_count} student(s) "
            f"({len(st.session_state.students)} added + current form entry)."
        )
    else:
        st.caption(f"Ready to download: {total_count} student(s).")

    docx_buffer = letter_generator.generate_docx(export_list)
    excel_buffer = excel_generator.generate_excel(export_list)

    if total_count == 1:
        seat_tag = export_list[0].get("seat_no") or "Student"
        word_filename = f"RLE_Letter_{seat_tag}.docx"
        excel_filename = f"RLE_Data_{seat_tag}.xlsx"
    else:
        word_filename = f"RLE_Letters_{total_count}_Students.docx"
        excel_filename = f"RLE_Data_{total_count}_Students.xlsx"

    dl_c1, dl_c2 = st.columns(2)
    with dl_c1:
        st.download_button(
            label=f"📥 Download Word Letters ({total_count}) (.docx)",
            data=docx_buffer,
            file_name=word_filename,
            mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
            type="primary",
            width="stretch",
        )
    with dl_c2:
        st.download_button(
            label=f"📊 Download Excel Data ({total_count}) (.xlsx)",
            data=excel_buffer,
            file_name=excel_filename,
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            width="stretch",
        )
