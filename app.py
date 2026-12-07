import sqlite3
import re
from datetime import datetime
from io import BytesIO
from pathlib import Path

import pandas as pd
import streamlit as st


# =========================================================
# APP CONFIGURATION
# =========================================================

st.set_page_config(
    page_title="Saraswati Puja Food Manager",
    page_icon="🍱",
    layout="wide",
)

DB_PATH = Path(__file__).parent / "food_collection.db"
PAGE_SIZE = 10


# =========================================================
# DATABASE
# =========================================================

def get_connection():
    return sqlite3.connect(DB_PATH)


@st.cache_resource

def initialize_database():
    with get_connection() as conn:
        conn.execute(
            """
            CREATE TABLE IF NOT EXISTS students_by_sheet (
                sheet_name TEXT NOT NULL,
                student_id TEXT NOT NULL,
                name TEXT NOT NULL,
                class_name TEXT DEFAULT '',
                section TEXT DEFAULT '',
                food_status TEXT DEFAULT 'Not collected',
                updated_at TEXT,
                PRIMARY KEY (sheet_name, student_id)
            )
            """
        )
        conn.commit()


initialize_database()

def generate_student_id(name, count):
    first_name = name.strip().split()[0].lower()
    first_name = re.sub(r'[^a-z0-9]', '', first_name)

    return f"stu_{first_name}"


# =========================================================
# HELPERS
# =========================================================

def normalize_column_name(column):
    """Convert Excel headers into predictable names."""
    return (
        str(column)
        .strip()
        .lower()
        .replace("\n", " ")
        .replace("-", " ")
        .replace("_", " ")
        .replace(".", " ")
    )


def normalize_status(value):
    value = str(value).strip().lower()

    if value in {"collected", "yes", "1", "true", "done"}:
        return "Collected"

    return "Not collected"


def find_column(columns, possible_names):
    normalized = {normalize_column_name(col): col for col in columns}

    for candidate in possible_names:
        key = normalize_column_name(candidate)
        if key in normalized:
            return normalized[key]

    return None


# =========================================================
# IMPORT ALL WORKSHEETS FROM EXCEL
# =========================================================

def import_excel(uploaded_file):
    workbook = pd.read_excel(
        uploaded_file,
        sheet_name=None,
        dtype=str,
        engine="openpyxl",
    )

    sheet_records = {}
    skipped_sheets = []
    timestamp = datetime.now().strftime("%Y-%m-%d %H:%M:%S")

    # Global counter across all worksheets
    student_counter = 1

    for sheet_name, sheet_df in workbook.items():
        if sheet_df.empty:
            continue

        sheet_df = sheet_df.copy()
        sheet_df.columns = [str(col).strip() for col in sheet_df.columns]

        # Student ID column is no longer required
        name_col = find_column(
            sheet_df.columns,
            ["name", "student name", "full name"],
        )

        if name_col is None:
            skipped_sheets.append(sheet_name)
            continue

        class_col = find_column(
            sheet_df.columns,
            ["class", "class name", "grade"],
        )

        section_col = find_column(
            sheet_df.columns,
            ["section", "sec"],
        )

        status_col = find_column(
            sheet_df.columns,
            ["food status", "food_status", "status", "collection status"],
        )

        normalized = pd.DataFrame()

        normalized["name"] = (
            sheet_df[name_col].fillna("").astype(str).str.strip()
        )

        normalized["class_name"] = (
            sheet_df[class_col].fillna("").astype(str).str.strip()
            if class_col else ""
        )

        normalized["section"] = (
            sheet_df[section_col].fillna("").astype(str).str.strip()
            if section_col else ""
        )

        normalized["food_status"] = "Not collected"

        if status_col:
            normalized["food_status"] = sheet_df[status_col].apply(
                normalize_status
            )

        # Remove invalid student names
        normalized = normalized[
            (normalized["name"] != "")
            & (normalized["name"].str.lower() != "nan")
        ]

        if not normalized.empty:
            records = []

            for row in normalized.itertuples(index=False):

                student_id = generate_student_id(
                    row.name,
                    student_counter
                )

                records.append((
                    str(sheet_name),
                    student_id,
                    row.name,
                    row.class_name,
                    row.section,
                    row.food_status,
                    timestamp,
                ))

                student_counter += 1

            sheet_records[str(sheet_name)] = records

    if not sheet_records:
        message = (
            "No valid student records were found. Each worksheet must contain "
            "a Name (or Student Name/Full Name) column."
        )

        if skipped_sheets:
            message += " Worksheets skipped: " + ", ".join(skipped_sheets)

        raise ValueError(message)

    with get_connection() as conn:

        # Replace previous workbook dataset
        conn.execute("DELETE FROM students_by_sheet")

        for records in sheet_records.values():
            conn.executemany(
                """
                INSERT INTO students_by_sheet (
                    sheet_name, student_id, name, class_name,
                    section, food_status, updated_at
                )
                VALUES (?, ?, ?, ?, ?, ?, ?)
                """,
                records,
            )

        conn.commit()

    total_records = sum(len(rows) for rows in sheet_records.values())

    return (
        total_records,
        len(sheet_records),
        skipped_sheets,
        list(sheet_records.keys())
    )


# =========================================================
# DASHBOARD STATISTICS
# =========================================================

def get_sheet_names():
    with get_connection() as conn:
        rows = conn.execute(
            "SELECT DISTINCT sheet_name FROM students_by_sheet ORDER BY sheet_name COLLATE NOCASE"
        ).fetchall()
    return [row[0] for row in rows]


def get_statistics(sheet_name=None):
    with get_connection() as conn:
        if sheet_name is None:
            total, collected = conn.execute(
                """
                SELECT COUNT(*),
                       SUM(CASE WHEN food_status = 'Collected' THEN 1 ELSE 0 END)
                FROM students_by_sheet
                """
            ).fetchone()
        else:
            total, collected = conn.execute(
                """
                SELECT COUNT(*),
                       SUM(CASE WHEN food_status = 'Collected' THEN 1 ELSE 0 END)
                FROM students_by_sheet
                WHERE sheet_name = ?
                """,
                (sheet_name,),
            ).fetchone()

    total = total or 0
    collected = collected or 0
    return total, collected, total - collected


def get_matching_count(sheet_name, keyword, status):
    search_term = f"%{keyword.strip()}%"
    query = """
        SELECT COUNT(*) FROM students_by_sheet
        WHERE sheet_name = ?
          AND (
            student_id LIKE ? OR name LIKE ?
            OR class_name LIKE ? OR section LIKE ?
          )
    """
    params = [sheet_name, search_term, search_term, search_term, search_term]
    if status != "All":
        query += " AND food_status = ?"
        params.append(status)

    with get_connection() as conn:
        return conn.execute(query, params).fetchone()[0]


def search_students(sheet_name, keyword, status, limit, offset):
    search_term = f"%{keyword.strip()}%"
    query = """
        SELECT student_id, name, class_name, section, food_status, updated_at
        FROM students_by_sheet
        WHERE sheet_name = ?
          AND (
            student_id LIKE ? OR name LIKE ?
            OR class_name LIKE ? OR section LIKE ?
          )
    """
    params = [sheet_name, search_term, search_term, search_term, search_term]
    if status != "All":
        query += " AND food_status = ?"
        params.append(status)

    query += """
        ORDER BY name COLLATE NOCASE ASC, student_id ASC
        LIMIT ? OFFSET ?
    """
    params.extend([limit, offset])

    with get_connection() as conn:
        return pd.read_sql_query(query, conn, params=params)


def set_student_status(sheet_name, student_id, new_status):
    timestamp = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    with get_connection() as conn:
        conn.execute(
            """
            UPDATE students_by_sheet
            SET food_status = ?, updated_at = ?
            WHERE sheet_name = ? AND student_id = ?
            """,
            (new_status, timestamp, sheet_name, student_id),
        )
        conn.commit()


def export_excel():
    output = BytesIO()
    sheet_names = get_sheet_names()

    with get_connection() as conn:
        with pd.ExcelWriter(output, engine="openpyxl") as writer:
            for sheet_name in sheet_names:
                df = pd.read_sql_query(
                    """
                    SELECT
                        student_id AS Student_ID,
                        name AS Name,
                        class_name AS Class,
                        section AS Section,
                        food_status AS Food_Status,
                        updated_at AS Updated_At
                    FROM students_by_sheet
                    WHERE sheet_name = ?
                    ORDER BY name COLLATE NOCASE ASC, student_id ASC
                    """,
                    conn,
                    params=(sheet_name,),
                )
                df.insert(0, "Serial_No", range(1, len(df) + 1))
                safe_name = str(sheet_name)[:31] or "Students"
                df.to_excel(writer, index=False, sheet_name=safe_name)
                ws = writer.sheets[safe_name]
                ws.freeze_panes = "A2"
                ws.auto_filter.ref = ws.dimensions
                for col, width in {
                    "A": 12, "B": 18, "C": 28, "D": 14,
                    "E": 14, "F": 20, "G": 22,
                }.items():
                    ws.column_dimensions[col].width = width

    output.seek(0)
    return output.getvalue()


# =========================================================
# HEADER
# =========================================================

st.title("Saraswati Puja")
st.subheader("Student Food Collection Management System")
# st.caption("Manage student food distribution records efficiently.")

st.divider()


# =========================================================
# EXCEL UPLOAD - BELOW THE HEADER
# =========================================================

st.subheader("📂 Upload Student Excel File")
uploaded_file = st.file_uploader(
    "Upload an Excel workbook (.xlsx)",
    type=["xlsx"],
    help=(
        "All valid worksheets are imported separately. Choose a worksheet below to view its students."
    ),
    key="student_excel_upload",
)

if uploaded_file is not None:
    upload_col, info_col = st.columns([1, 2])

    with upload_col:
        import_clicked = st.button(
            "Import Student Records",
            type="primary",
            use_container_width=True,
        )

    with info_col:
        st.caption(
            "Every valid worksheet is stored separately. A successful upload replaces the previous workbook data."
        )

    if import_clicked:
        try:
            imported_count, sheet_count, skipped_sheets, imported_sheets = import_excel(uploaded_file)
            st.success(
                f"Student list refreshed: {imported_count} records loaded "
                f"across {sheet_count} worksheet(s). Select a worksheet below to view its records."
            )
            if skipped_sheets:
                st.warning(
                    "These worksheets were skipped because they did not contain "
                    "recognised Student ID and Name columns: "
                    + ", ".join(skipped_sheets)
                )
            st.session_state["students_imported"] = True
            st.session_state["current_page"] = 1
            st.rerun()
        except Exception as error:
            st.error(f"Could not import the Excel file: {error}")


# =========================================================
# WORKSHEET SELECTOR
# =========================================================

available_sheets = get_sheet_names()

if available_sheets:
    st.divider()
    st.subheader("📑 Select Worksheet")

    selected_sheet = st.selectbox(
        "Choose the worksheet whose student records you want to view",
        available_sheets,
        key="selected_worksheet",
        on_change=lambda: st.session_state.update({"current_page": 1}),
    )

    total, collected, pending = get_statistics(selected_sheet)

    st.subheader(f"📊 Collection Overview — {selected_sheet}")
    metric1, metric2, metric3 = st.columns(3)
    metric1.metric("Total Students", total)
    metric2.metric("Food Collected", collected)
    metric3.metric("Pending Collection", pending)

    st.caption(
        f"Workbook total across all worksheets: {get_statistics()[0]} students"
    )
else:
    selected_sheet = None
    total, collected, pending = 0, 0, 0
    st.info("Upload an Excel workbook containing student data to get started.")


# =========================================================
# SEARCH AND STATUS FILTER
# =========================================================

st.divider()
st.subheader("🔍 Find Student")

search_col, status_col = st.columns([3, 1])

with search_col:
    keyword = st.text_input(
        "Search by Student ID, Name, Class or Section",
        placeholder="Start typing a student name, ID, class or section...",
        key="student_search",
        on_change=lambda: st.session_state.update({"current_page": 1}),
        disabled=(selected_sheet is None),
    )

with status_col:
    status_filter = st.selectbox(
        "Filter by Status",
        ["All", "Collected", "Not collected"],
        key="student_status_filter",
        on_change=lambda: st.session_state.update({"current_page": 1}),
        disabled=(selected_sheet is None),
    )


# =========================================================
# ARROW-BASED PAGINATION — 10 RECORDS PER PAGE
# =========================================================

matching_count = (
    get_matching_count(selected_sheet, keyword, status_filter)
    if selected_sheet is not None else 0
)
total_pages = max(1, (matching_count + PAGE_SIZE - 1) // PAGE_SIZE)

if "current_page" not in st.session_state:
    st.session_state.current_page = 1

st.session_state.current_page = min(
    max(1, st.session_state.current_page),
    total_pages,
)

page_col1, page_col2, page_col3 = st.columns([1, 2, 1])

with page_col1:
    if st.button(
        "← Previous",
        disabled=(selected_sheet is None or st.session_state.current_page <= 1),
        use_container_width=True,
    ):
        st.session_state.current_page -= 1
        st.rerun()

with page_col2:
    st.markdown(
        f"<div style='text-align:center; padding-top:7px;'>"
        f"<b>Page {st.session_state.current_page} of {total_pages}</b>"
        f" &nbsp;·&nbsp; {matching_count} matching students"
        f"</div>",
        unsafe_allow_html=True,
    )

with page_col3:
    if st.button(
        "Next →",
        disabled=(selected_sheet is None or st.session_state.current_page >= total_pages),
        use_container_width=True,
    ):
        st.session_state.current_page += 1
        st.rerun()


# =========================================================
# COMPACT STUDENT RECORDS
# =========================================================

st.subheader("📋 Student Records")

offset = (st.session_state.current_page - 1) * PAGE_SIZE
students = search_students(
    selected_sheet,
    keyword,
    status_filter,
    PAGE_SIZE,
    offset,
)

st.caption(
    f"Showing {len(students)} of {matching_count} matching student records"
)

if students.empty:
    if selected_sheet is None:
        st.info("Upload an Excel workbook to display student records.")
    else:
        st.warning("No students match your search or selected status.")
else:
    # Compact column headings.
    heading_cols = st.columns([0.45, 2.8, 1.05, 1.15, 0.95])
    heading_cols[0].caption("No.")
    heading_cols[1].caption("Student")
    heading_cols[2].caption("Class")
    heading_cols[3].caption("Status")
    heading_cols[4].caption("Action")

    for row_number, (_, student) in enumerate(students.iterrows(), start=1):
        student_id = str(student["student_id"])
        current_status = student["food_status"]

        row_cols = st.columns([0.45, 2.8, 1.05, 1.15, 0.95])

        row_cols[0].markdown(
            f"<div style='padding-top:7px;'>{offset + row_number}</div>",
            unsafe_allow_html=True,
        )

        row_cols[1].markdown(
            f"**{student['name']}**<br>"
            f"<span style='color:#999; font-size:11px;'>ID: {student_id}</span>",
            unsafe_allow_html=True,
        )

        class_section = str(student["class_name"] or "")
        if student["section"]:
            class_section = f"{class_section} - {student['section']}".strip(" -")
        row_cols[2].markdown(
            f"<div style='padding-top:7px; font-size:13px;'>"
            f"{class_section or '—'}</div>",
            unsafe_allow_html=True,
        )

        if current_status == "Collected":
            row_cols[3].markdown(
                "<div style='padding-top:7px; color:#22c55e; "
                "font-size:13px; font-weight:600;'>✓ Collected</div>",
                unsafe_allow_html=True,
            )
            action_label = "↩ Pending"
            next_status = "Not collected"
        else:
            row_cols[3].markdown(
                "<div style='padding-top:7px; color:#f59e0b; "
                "font-size:13px; font-weight:600;'>⏳ Pending</div>",
                unsafe_allow_html=True,
            )
            action_label = "✓ Collect"
            next_status = "Collected"

        if row_cols[4].button(
            action_label,
            key=f"status_{student_id}",
            use_container_width=False,
            type="primary" if next_status == "Collected" else "secondary",
        ):
            set_student_status(selected_sheet, student_id, next_status)
            st.rerun()

        st.divider()


# =========================================================
# DOWNLOAD SORTED AND UPDATED EXCEL
# =========================================================

st.divider()
st.subheader("📥 Save Updated Student Records")
st.caption(
    "The downloaded workbook preserves each worksheet separately. Students in each sheet "
    "are sorted alphabetically and receive fresh serial numbers."
)

st.download_button(
    label="⬇️ Download Updated Excel File",
    data=export_excel(),
    file_name="Saraswati_Puja_Food_Collection_Updated.xlsx",
    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    use_container_width=True,
    disabled=(total == 0),
)

# st.caption(
#     "Collection status changes are saved automatically in the local SQLite database."
# )
