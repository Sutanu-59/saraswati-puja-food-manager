import sqlite3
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
    # page_icon="🍱",
    layout="wide",
)

DB_PATH = Path(__file__).parent / "food_collection.db"
PAGE_SIZE = 5


# =========================================================
# DATABASE
# =========================================================

def get_connection():
    return sqlite3.connect(DB_PATH)


@st.cache_resource
def reset_database_on_app_start():

    with get_connection() as conn:
        conn.execute("DELETE FROM students")
        conn.commit()

    return True


reset_database_on_app_start()

def initialize_database():
    """Create tables and perform a one-time clean start for this app version.

    The reset marker is stored in SQLite, so Streamlit reruns and later
    launches will NOT erase collection changes.
    """
    with get_connection() as conn:
        conn.execute(
            """
            CREATE TABLE IF NOT EXISTS students (
                student_id TEXT PRIMARY KEY,
                name TEXT NOT NULL,
                class_name TEXT DEFAULT '',
                section TEXT DEFAULT '',
                food_status TEXT DEFAULT 'Not collected',
                updated_at TEXT
            )
            """
        )
        conn.execute(
            """
            CREATE TABLE IF NOT EXISTS app_metadata (
                key TEXT PRIMARY KEY,
                value TEXT
            )
            """
        )

        first_launch = conn.execute(
            "SELECT value FROM app_metadata WHERE key = 'initial_data_reset_v1'"
        ).fetchone()

        if first_launch is None:
            # Clear any old/test records once when this version is first run.
            conn.execute("DELETE FROM students")
            conn.execute(
                "INSERT INTO app_metadata (key, value) VALUES (?, ?)",
                ('initial_data_reset_v1', datetime.now().isoformat(timespec='seconds')),
            )

        conn.commit()


initialize_database()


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
    """
    Read every worksheet in the uploaded workbook and combine
    the student rows into one collection.

    Required columns (aliases accepted):
      - Student_ID / Student ID / ID / Roll No
      - Name / Student Name

    Optional columns:
      - Class
      - Section
      - Food_Status / Status
    """
    workbook = pd.read_excel(
        uploaded_file,
        sheet_name=None,
        dtype=str,
        engine="openpyxl",
    )

    all_rows = []
    skipped_sheets = []

    for sheet_name, sheet_df in workbook.items():
        if sheet_df.empty:
            continue

        sheet_df = sheet_df.copy()
        sheet_df.columns = [str(col).strip() for col in sheet_df.columns]

        id_col = find_column(
            sheet_df.columns,
            ["student_id", "student id", "id", "roll no", "roll number", "admission no"],
        )
        name_col = find_column(
            sheet_df.columns,
            ["name", "student name", "full name"],
        )

        if id_col is None or name_col is None:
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
        normalized["student_id"] = sheet_df[id_col].fillna("").astype(str).str.strip()
        normalized["name"] = sheet_df[name_col].fillna("").astype(str).str.strip()
        normalized["class_name"] = (
            sheet_df[class_col].fillna("").astype(str).str.strip()
            if class_col else ""
        )
        normalized["section"] = (
            sheet_df[section_col].fillna("").astype(str).str.strip()
            if section_col else ""
        )
        normalized["food_status"] = (
            sheet_df[status_col].apply(normalize_status)
            if status_col else "Not collected"
        )
        normalized["source_sheet"] = str(sheet_name)

        normalized = normalized[
            (normalized["student_id"] != "")
            & (normalized["name"] != "")
            & (normalized["student_id"].str.lower() != "nan")
            & (normalized["name"].str.lower() != "nan")
        ]

        all_rows.append(normalized)

    if not all_rows:
        message = (
            "No valid student records were found. Each worksheet must contain "
            "a Student_ID (or ID/Roll No) column and a Name column."
        )
        if skipped_sheets:
            message += " Worksheets skipped: " + ", ".join(skipped_sheets)
        raise ValueError(message)

    df = pd.concat(all_rows, ignore_index=True)

    if df.empty:
        raise ValueError(
            "The workbook contains the required columns, but no valid student "
            "rows were found. The existing database has been left unchanged."
        )

    # If the same ID appears more than once in the workbook,
    # the last occurrence is used.
    df = df.drop_duplicates(subset=["student_id"], keep="last")

    timestamp = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    records = [
        (
            row.student_id,
            row.name,
            row.class_name,
            row.section,
            row.food_status,
            timestamp,
        )
        for row in df.itertuples(index=False)
    ]

    with get_connection() as conn:
        # Each successful upload becomes the complete current dataset.
        # This resets the dashboard counts and old collection statuses to
        # the values supplied by this workbook (or Not collected by default).
        conn.execute("DELETE FROM students")
        conn.executemany(
            """
            INSERT INTO students (
                student_id, name, class_name, section, food_status, updated_at
            )
            VALUES (?, ?, ?, ?, ?, ?)
            """,
            records,
        )
        conn.commit()

    deleted_count = 0

    return len(records), len(workbook), skipped_sheets, deleted_count


# =========================================================
# DASHBOARD STATISTICS
# =========================================================

def get_statistics():
    with get_connection() as conn:
        total = conn.execute(
            "SELECT COUNT(*) FROM students"
        ).fetchone()[0]

        collected = conn.execute(
            "SELECT COUNT(*) FROM students WHERE food_status = 'Collected'"
        ).fetchone()[0]

    return total, collected, total - collected


# =========================================================
# SEARCH
# =========================================================

def get_matching_count(keyword, status):
    search_term = f"%{keyword.strip()}%"

    query = """
        SELECT COUNT(*)
        FROM students
        WHERE (
            student_id LIKE ?
            OR name LIKE ?
            OR class_name LIKE ?
            OR section LIKE ?
        )
    """
    params = [search_term] * 4

    if status != "All":
        query += " AND food_status = ?"
        params.append(status)

    with get_connection() as conn:
        return conn.execute(query, params).fetchone()[0]


def search_students(keyword, status, limit, offset):
    search_term = f"%{keyword.strip()}%"

    query = """
        SELECT student_id, name, class_name, section, food_status, updated_at
        FROM students
        WHERE (
            student_id LIKE ?
            OR name LIKE ?
            OR class_name LIKE ?
            OR section LIKE ?
        )
    """
    params = [search_term] * 4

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


# =========================================================
# UPDATE COLLECTION STATUS
# =========================================================

def set_student_status(student_id, new_status):
    timestamp = datetime.now().strftime("%Y-%m-%d %H:%M:%S")

    with get_connection() as conn:
        conn.execute(
            """
            UPDATE students
            SET food_status = ?, updated_at = ?
            WHERE student_id = ?
            """,
            (new_status, timestamp, student_id),
        )
        conn.commit()


# =========================================================
# EXPORT UPDATED EXCEL
# =========================================================

def export_excel():
    with get_connection() as conn:
        df = pd.read_sql_query(
            """
            SELECT
                student_id AS Student_ID,
                name AS Name,
                class_name AS Class,
                section AS Section,
                food_status AS Food_Status,
                updated_at AS Updated_At
            FROM students
            ORDER BY name COLLATE NOCASE ASC, student_id ASC
            """,
            conn,
        )

    # Add serial numbers after alphabetical sorting.
    df.insert(0, "Serial_No", range(1, len(df) + 1))

    output = BytesIO()
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        df.to_excel(
            writer,
            index=False,
            sheet_name="Food Collection",
        )

        worksheet = writer.sheets["Food Collection"]
        worksheet.freeze_panes = "A2"
        worksheet.auto_filter.ref = worksheet.dimensions

        # Make the exported workbook easier to read.
        widths = {
            "A": 12,
            "B": 18,
            "C": 28,
            "D": 14,
            "E": 14,
            "F": 20,
            "G": 22,
        }
        for column, width in widths.items():
            worksheet.column_dimensions[column].width = width

    output.seek(0)
    return output.getvalue()


# =========================================================
# HEADER
# =========================================================

st.title("Saraswati Puja")
st.subheader("Student Food Collection Management System")
st.caption("Manage student food distribution records efficiently.")

st.divider()


# =========================================================
# EXCEL UPLOAD - BELOW THE HEADER
# =========================================================

st.subheader("📂 Upload Student Excel File")
uploaded_file = st.file_uploader(
    "Upload an Excel workbook (.xlsx)",
    type=["xlsx"],
    help=(
        "All worksheets containing Student ID and Name columns will be read "
        "and combined automatically."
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
            "Every valid worksheet is included. Each successful upload replaces "
            "the previous student list and starts collection counts from this workbook."
        )

    if import_clicked:
        try:
            imported_count, sheet_count, skipped_sheets, removed_count = import_excel(uploaded_file)
            st.success(
                f"Student list refreshed: {imported_count} records loaded "
                f"from {sheet_count} worksheet(s). Previous records and counts reset."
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
# DASHBOARD COUNTS
# =========================================================

total, collected, pending = get_statistics()

if total > 0:
    st.divider()
    st.subheader("📊 Collection Overview")

    metric1, metric2, metric3 = st.columns(3)
    metric1.metric("Total Students", total)
    metric2.metric("Food Collected", collected)
    metric3.metric("Pending Collection", pending)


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
    )

with status_col:
    status_filter = st.selectbox(
        "Filter by Status",
        ["All", "Collected", "Not collected"],
        key="student_status_filter",
        on_change=lambda: st.session_state.update({"current_page": 1}),
    )


# =========================================================
# ARROW-BASED PAGINATION
# =========================================================

matching_count = get_matching_count(keyword, status_filter)
total_pages = max(1, (matching_count + PAGE_SIZE - 1) // PAGE_SIZE)

if "current_page" not in st.session_state:
    st.session_state.current_page = 1

# Keep the current page valid after a search or status filter change.
st.session_state.current_page = min(
    max(1, st.session_state.current_page),
    total_pages,
)

page_col1, page_col2, page_col3 = st.columns([1, 2, 1])

with page_col1:
    if st.button(
        "← Previous",
        disabled=st.session_state.current_page <= 1,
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
        disabled=st.session_state.current_page >= total_pages,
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
    keyword,
    status_filter,
    PAGE_SIZE,
    offset,
)

st.caption(
    f"Showing {len(students)} of {matching_count} matching student records"
)

if students.empty:
    if total == 0:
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
            # size="small",
            use_container_width=False,
            type="primary" if next_status == "Collected" else "secondary",
        ):
            set_student_status(student_id, next_status)
            st.rerun()

        st.divider()


# =========================================================
# DOWNLOAD SORTED AND UPDATED EXCEL
# =========================================================

st.divider()
st.subheader("📥 Save Updated Student Records")
st.caption(
    "The downloaded workbook contains all imported students, sorted "
    "alphabetically by name, with a fresh serial number for every record."
)

st.download_button(
    label="⬇️ Download Updated Excel File",
    data=export_excel(),
    file_name="Saraswati_Puja_Food_Collection_Updated.xlsx",
    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    use_container_width=True,
    disabled=(total == 0),
)

st.caption(
    "Collection status changes are saved automatically in the local SQLite database."
)
