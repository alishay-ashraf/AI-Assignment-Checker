import io
import json
import os
import re
import time
import pandas as pd
import streamlit as st
from dotenv import load_dotenv
from groq import Groq
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill

load_dotenv()

st.set_page_config(
    page_title="AI Assignment Bulk Checker",
    page_icon="📝",
    layout="wide",
)

# Initialize session state keys once
st.session_state.setdefault("topic_name", "")
st.session_state.setdefault("rubric_text", "")
st.session_state.setdefault("raw_submissions_text", "")
st.session_state.setdefault("uploader_key", 0)


def clear_all_inputs() -> None:
    """Reset all input fields and previous results so new data can be entered cleanly."""
    st.session_state["topic_name"] = ""
    st.session_state["rubric_text"] = ""
    st.session_state["raw_submissions_text"] = ""
    st.session_state["uploader_key"] += 1
    st.session_state.pop("graded_df", None)
    st.session_state.pop("graded_topic", None)


def get_groq_api_key() -> str:
    """Load GROQ_API_KEY from Streamlit Secrets first, then environment variables."""
    try:
        if "GROQ_API_KEY" in st.secrets:
            return str(st.secrets["GROQ_API_KEY"]).strip()
    except Exception:
        pass
    return os.getenv("GROQ_API_KEY", "").strip()


def extract_student_name(raw_label: str, text: str) -> str:
    """Extract clean student name from patterns like 'Student 1 - Hamza: ...' or first line."""
    first_line = text.splitlines()[0].strip() if text.strip() else raw_label
    match = re.match(r"^(?:Student\s*\d+\s*[-–:]\s*)?([^:\n]{2,40}):", first_line, re.IGNORECASE)
    if match:
        return match.group(1).strip()
    return raw_label


def evaluate_submission(
    client: Groq,
    model_name: str,
    topic_name: str,
    rubric_text: str,
    max_pts: int,
    fallback_name: str,
    text: str,
) -> dict:
    system_prompt = (
        "You are a fair, consistent academic grader. Evaluate the student's assignment strictly "
        f"against the provided rubric and score out of {max_pts}.\n"
        "Return ONLY valid JSON with these exact keys:\n"
        '{"student_name": "string", "obtained_marks": number, "feedback": "concise strengths and improvements"}'
    )
    user_prompt = (
        f"TOPIC: {topic_name}\n"
        f"MAX MARKS: {max_pts}\n"
        f"FALLBACK STUDENT NAME: {fallback_name}\n"
        f"RUBRIC:\n{rubric_text}\n\n"
        f"STUDENT SUBMISSION:\n{text}"
    )
    response = client.chat.completions.create(
        model=model_name,
        temperature=0.2,
        response_format={"type": "json_object"},
        messages=[
            {"role": "system", "content": system_prompt},
            {"role": "user", "content": user_prompt},
        ],
    )
    raw_content = response.choices[0].message.content or "{}"
    parsed = json.loads(raw_content)

    student_name = str(parsed.get("student_name") or fallback_name).strip()
    try:
        obtained = float(parsed.get("obtained_marks", 0))
        obtained = int(obtained) if obtained.is_integer() else round(obtained, 2)
    except (ValueError, TypeError):
        obtained = 0

    obtained = max(0, min(max_pts, obtained))
    feedback = str(parsed.get("feedback", "")).strip()

    return {
        "Student Name": student_name,
        "Total": max_pts,
        "Obtained Marks": obtained,
        "Feedback": feedback,
        "Status": "Graded",
    }


def build_excel_bytes(topic_name: str, df: pd.DataFrame, include_feedback: bool = False) -> bytes:
    """Create a formatted .xlsx file with Topic Name at the top and required columns below."""
    wb = Workbook()
    ws = wb.active
    ws.title = "Grades"

    display_topic = topic_name.strip() if topic_name.strip() else "General Assignment"
    ws["A1"] = f"Topic: {display_topic}"
    ws["A1"].font = Font(bold=True, size=13, color="FFFFFF")
    ws["A1"].fill = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
    ws["A1"].alignment = Alignment(horizontal="left", vertical="center")

    headers = ["Student Name", "Total", "Obtained Marks"]
    if include_feedback:
        headers.append("Feedback")

    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(headers))
    ws.row_dimensions[1].height = 28

    header_row = 3
    header_fill = PatternFill(start_color="D9E1F2", end_color="D9E1F2", fill_type="solid")
    for col_idx, col_name in enumerate(headers, start=1):
        cell = ws.cell(row=header_row, column=col_idx, value=col_name)
        cell.font = Font(bold=True, size=11)
        cell.fill = header_fill
        cell.alignment = Alignment(horizontal="center" if col_name != "Student Name" else "left")

    for row_offset, (_, row) in enumerate(df.iterrows(), start=1):
        r = header_row + row_offset
        ws.cell(row=r, column=1, value=row["Student Name"])
        ws.cell(row=r, column=2, value=row["Total"]).alignment = Alignment(horizontal="center")
        ws.cell(row=r, column=3, value=row["Obtained Marks"]).alignment = Alignment(horizontal="center")
        if include_feedback:
            fb_cell = ws.cell(row=r, column=4, value=row["Feedback"])
            fb_cell.alignment = Alignment(wrap_text=True)

    ws.column_dimensions["A"].width = 28
    ws.column_dimensions["B"].width = 14
    ws.column_dimensions["C"].width = 18
    if include_feedback:
        ws.column_dimensions["D"].width = 55

    buffer = io.BytesIO()
    wb.save(buffer)
    buffer.seek(0)
    return buffer.getvalue()


# --- UI Layout ---
st.title("AI Assignment Bulk Checker")
st.caption("Bulk grade student submissions automatically and export formatted grade sheets.")

api_key = get_groq_api_key()
if not api_key:
    st.error(
        'GROQ_API_KEY is not configured. Add `GROQ_API_KEY = "gsk_..."` in Streamlit App Settings → Secrets.'
    )
    st.stop()

with st.sidebar:
    st.header("Configuration")
    model = st.selectbox(
        "Free-Tier Model",
        options=[
            "openai/gpt-oss-20b",
            "openai/gpt-oss-120b",
            "qwen/qwen3.8-27b",
        ],
        index=0,
    )
    max_score = st.number_input("Total Marks per Assignment", min_value=1, max_value=1000, value=100)
    delay_sec = st.slider(
        "Delay Between Submissions (sec)",
        min_value=0.0,
        max_value=10.0,
        value=2.0,
        step=0.5,
        help="Prevents free-tier rate limits during large batches.",
    )
    output_format = st.selectbox(
        "Preferred Output Format",
        options=[
            "Excel (.xlsx) - Marks Sheet Only",
            "Excel (.xlsx) - Marks + Feedback",
            "CSV (.csv)",
        ],
        index=0,
    )

    st.divider()
    st.button(
        "Clear Inputs",
        type="secondary",
        use_container_width=True,
        on_click=clear_all_inputs,
        help="Wipe topic, rubric, pasted text, uploaded file, and results.",
    )

topic_name = st.text_input(
    "Assignment Topic Name",
    key="topic_name",
    placeholder="e.g., Photosynthesis in Plants",
)

rubric = st.text_area(
    "Grading Rubric / Instructions",
    key="rubric_text",
    height=130,
    placeholder=(
        "Example: Grade on scientific accuracy (50%), clarity (30%), and examples (20%)."
    ),
)

st.subheader("Submissions Input")
tab_paste, tab_upload = st.tabs(["Paste Bulk Text", "Upload CSV / TXT"])

submissions: list[tuple[str, str]] = []

with tab_paste:
    delimiter = st.text_input("Submission Separator", value="---")
    raw_text = st.text_area(
        "Paste Assignments (separate each submission using the separator above)",
        key="raw_submissions_text",
        height=220,
        placeholder=(
            "Student 1 - Hamza: Photosynthesis converts light energy into chemical energy...\n"
            "---\n"
            "Student 2 - Ayesha: Plants use sunlight, water, and carbon dioxide..."
        ),
    )
    if raw_text.strip():
        sep = delimiter.replace("\\n", "\n") if delimiter else "---"
        chunks = [c.strip() for c in raw_text.split(sep) if c.strip()]
        for idx, chunk in enumerate(chunks, start=1):
            fallback = f"Student {idx}"
            student_name = extract_student_name(fallback, chunk)
            submissions.append((student_name, chunk))

with tab_upload:
    uploaded_file = st.file_uploader(
        "Upload a .csv (with 'student' and 'assignment' columns) or .txt file",
        type=["csv", "txt"],
        key=f"uploaded_file_{st.session_state['uploader_key']}",
    )
    if uploaded_file is not None:
        submissions.clear()
        if uploaded_file.name.endswith(".csv"):
            df_in = pd.read_csv(uploaded_file)
            text_col = "assignment" if "assignment" in df_in.columns else df_in.columns[-1]
            name_col = "student" if "student" in df_in.columns else None
            for idx, row in df_in.iterrows():
                label = str(row[name_col]).strip() if name_col and pd.notna(row[name_col]) else f"Student {idx + 1}"
                content = str(row[text_col]) if pd.notna(row[text_col]) else ""
                if content.strip():
                    submissions.append((label, content.strip()))
        else:
            txt_content = uploaded_file.read().decode("utf-8", errors="replace")
            chunks = [c.strip() for c in txt_content.split("---") if c.strip()]
            for idx, chunk in enumerate(chunks, start=1):
                fallback = f"Student {idx}"
                submissions.append((extract_student_name(fallback, chunk), chunk))

if st.button("Grade All Submissions", type="primary", disabled=len(submissions) == 0):
    if not rubric.strip():
        st.error("Please enter a grading rubric first.")
        st.stop()

    client = Groq(api_key=api_key)
    results = []
    progress = st.progress(0)
    status = st.empty()

    for i, (student_label, content) in enumerate(submissions):
        status.info(f"Grading {i + 1} of {len(submissions)}: {student_label}")
        try:
            graded_row = evaluate_submission(
                client=client,
                model_name=model,
                topic_name=topic_name.strip() or "General Assignment",
                rubric_text=rubric.strip(),
                max_pts=int(max_score),
                fallback_name=student_label,
                text=content,
            )
            results.append(graded_row)
        except Exception as exc:
            results.append(
                {
                    "Student Name": student_label,
                    "Total": int(max_score),
                    "Obtained Marks": 0,
                    "Feedback": f"Error: {exc}",
                    "Status": "Failed",
                }
            )

        progress.progress((i + 1) / len(submissions))
        if delay_sec > 0 and i < len(submissions) - 1:
            time.sleep(delay_sec)

    status.success(f"Completed grading {len(results)} submission(s).")
    st.session_state["graded_df"] = pd.DataFrame(results)
    st.session_state["graded_topic"] = topic_name.strip() or "General Assignment"

if "graded_df" in st.session_state:
    results_df = st.session_state["graded_df"]
    saved_topic = st.session_state["graded_topic"]

    st.divider()
    st.subheader(f"Results — Topic: {saved_topic}")

    summary_cols = ["Student Name", "Total", "Obtained Marks"]
    display_cols = summary_cols if output_format == "Excel (.xlsx) - Marks Sheet Only" else summary_cols + ["Feedback"]
    st.dataframe(results_df[display_cols], use_container_width=True, hide_index=True)

    safe_filename = re.sub(r"[^a-zA-Z0-9_-]+", "_", saved_topic).strip("_") or "assignment_grades"

    if output_format.startswith("Excel"):
        include_fb = output_format == "Excel (.xlsx) - Marks + Feedback"
        excel_data = build_excel_bytes(saved_topic, results_df, include_feedback=include_fb)
        st.download_button(
            label="Download Excel Sheet (.xlsx)",
            data=excel_data,
            file_name=f"{safe_filename}_grades.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )
    else:
        csv_df = results_df[summary_cols + ["Feedback"]].copy()
        csv_df.insert(0, "Topic", saved_topic)
        st.download_button(
            label="Download CSV File (.csv)",
            data=csv_df.to_csv(index=False).encode("utf-8"),
            file_name=f"{safe_filename}_grades.csv",
            mime="text/csv",
        )
