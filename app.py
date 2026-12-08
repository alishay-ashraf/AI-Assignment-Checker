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
    page_icon="🎓",
    layout="wide",
    initial_sidebar_state="expanded",
)

# Initialize session state once
st.session_state.setdefault("active_nav", "Home")
st.session_state.setdefault("topic_name", "")
st.session_state.setdefault("rubric_text", "")
st.session_state.setdefault("raw_submissions_text", "")
st.session_state.setdefault("input_mode", "Paste Bulk Text")
st.session_state.setdefault("uploader_key", 0)
st.session_state.setdefault("model_choice", "openai/gpt-oss-20b")


def clear_all_inputs() -> None:
    """Reset all input fields and previous results without reloading the app."""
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
    ws["A1"].fill = PatternFill(start_color="4F46E5", end_color="4F46E5", fill_type="solid")
    ws["A1"].alignment = Alignment(horizontal="left", vertical="center")

    headers = ["Student Name", "Total", "Obtained Marks"]
    if include_feedback:
        headers.append("Feedback")

    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(headers))
    ws.row_dimensions[1].height = 28

    header_row = 3
    header_fill = PatternFill(start_color="E0E7FF", end_color="E0E7FF", fill_type="solid")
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


# --- Custom Single-Page Theme Styling ---
st.markdown(
    """
    <style>
        .stApp {
            background-color: #f4f6fb;
        }
        [data-testid="stSidebar"] {
            background: linear-gradient(180deg, #0b1026 0%, #171645 65%, #37227a 100%);
        }
        [data-testid="stSidebar"] .brand-title,
        [data-testid="stSidebar"] .brand-sub,
        [data-testid="stSidebar"] .sidebar-footer {
            color: #ffffff !important;
        }
        [data-testid="stSidebar"] hr {
            border-color: rgba(255, 255, 255, 0.14);
        }

        /* Reset inner button wrappers so no extra box appears around text */
        [data-testid="stSidebar"] div.stButton,
        [data-testid="stSidebar"] div.stButton > button > div {
            border: none !important;
            background: transparent !important;
            box-shadow: none !important;
            outline: none !important;
        }

        [data-testid="stSidebar"] div.stButton > button {
            width: 100%;
            border-radius: 10px !important;
            padding: 0.55rem 0.9rem !important;
            transition: all 0.2s ease;
        }

        [data-testid="stSidebar"] div.stButton > button:focus,
        [data-testid="stSidebar"] div.stButton > button:focus-visible {
            outline: none !important;
            box-shadow: 0 0 0 2px rgba(165, 180, 252, 0.55) !important;
        }

        /* Secondary sidebar buttons (About, Settings, Help, Clear Inputs) */
        [data-testid="stSidebar"] div.stButton > button[kind="secondary"] {
            background-color: #f8fafc !important;
            background-image: none !important;
            border: 1px solid #cbd5e1 !important;
            color: #0f172a !important;
        }
        [data-testid="stSidebar"] div.stButton > button[kind="secondary"],
        [data-testid="stSidebar"] div.stButton > button[kind="secondary"] span,
        [data-testid="stSidebar"] div.stButton > button[kind="secondary"] p,
        [data-testid="stSidebar"] div.stButton > button[kind="secondary"] div {
            color: #0f172a !important;
            font-weight: 600 !important;
        }
        [data-testid="stSidebar"] div.stButton > button[kind="secondary"]:hover,
        [data-testid="stSidebar"] div.stButton > button[kind="secondary"]:hover span,
        [data-testid="stSidebar"] div.stButton > button[kind="secondary"]:hover p,
        [data-testid="stSidebar"] div.stButton > button[kind="secondary"]:hover div {
            background-color: #ffffff !important;
            background-image: none !important;
            border-color: #a5b4fc !important;
            color: #0f172a !important;
        }

        /* Primary / active sidebar button (Home) */
        [data-testid="stSidebar"] div.stButton > button[kind="primary"] {
            background: linear-gradient(90deg, #5b46f6 0%, #6d3df2 100%) !important;
            border: none !important;
            color: #ffffff !important;
            box-shadow: 0 4px 12px rgba(91, 70, 246, 0.35) !important;
        }
        [data-testid="stSidebar"] div.stButton > button[kind="primary"],
        [data-testid="stSidebar"] div.stButton > button[kind="primary"] span,
        [data-testid="stSidebar"] div.stButton > button[kind="primary"] p {
            color: #ffffff !important;
            font-weight: 600 !important;
        }

        .brand-box {
            padding: 6px 4px 14px 4px;
        }
        .brand-title {
            font-size: 1.25rem;
            font-weight: 700;
            line-height: 1.2;
            color: #ffffff !important;
            margin-top: 6px;
        }
        .brand-sub {
            font-size: 0.78rem;
            color: #a5b4fc !important;
            margin-top: 4px;
        }
        .top-header-card {
            background: #ffffff;
            border: 1px solid #e5e7eb;
            border-radius: 14px;
            padding: 16px 22px;
            display: flex;
            align-items: center;
            justify-content: space-between;
            box-shadow: 0 2px 8px rgba(15, 23, 42, 0.04);
            margin-bottom: 18px;
        }
        .header-left {
            display: flex;
            align-items: center;
            gap: 14px;
        }
        .header-badge-icon {
            width: 44px;
            height: 44px;
            border-radius: 10px;
            background: linear-gradient(135deg, #6366f1, #8b5cf6);
            color: #ffffff;
            display: flex;
            align-items: center;
            justify-content: center;
            font-size: 1.25rem;
            font-weight: 700;
        }
        .header-title {
            font-size: 1.45rem;
            font-weight: 700;
            color: #0f172a;
            margin: 0;
        }
        .header-desc {
            font-size: 0.86rem;
            color: #64748b;
            margin: 2px 0 0 0;
        }
        .status-pill {
            background: #ecfdf5;
            color: #059669;
            border: 1px solid #a7f3d0;
            padding: 5px 12px;
            border-radius: 999px;
            font-size: 0.8rem;
            font-weight: 600;
            white-space: nowrap;
        }
        .section-pill {
            display: inline-block;
            background: #5b46f6;
            color: #ffffff;
            font-weight: 600;
            font-size: 0.88rem;
            padding: 6px 14px;
            border-radius: 8px 8px 0 0;
            margin-bottom: -1px;
        }
        .info-panel {
            background: #ffffff;
            border: 1px solid #e5e7eb;
            border-radius: 12px;
            padding: 20px 22px;
            margin-bottom: 18px;
            box-shadow: 0 2px 8px rgba(15, 23, 42, 0.04);
        }
        section.main div.stButton > button[kind="primary"] {
            background: linear-gradient(90deg, #5b46f6 0%, #6d3df2 100%);
            color: #ffffff;
            border: none;
            border-radius: 10px;
            padding: 0.72rem 1.2rem;
            font-weight: 600;
            font-size: 1rem;
        }
        section.main div.stButton > button[kind="primary"]:hover {
            background: linear-gradient(90deg, #4c36e6 0%, #5c2ce0 100%);
        }
    </style>
    """,
    unsafe_allow_html=True,
)

api_key = get_groq_api_key()
if not api_key:
    st.error(
        'GROQ_API_KEY is not configured. Add `GROQ_API_KEY = "gsk_..."` in Streamlit App Settings → Secrets.'
    )
    st.stop()

# --- Left Navigation & Clear Sidebar ---
with st.sidebar:
    st.markdown(
        """
        <div class="brand-box">
            <div style="font-size:1.5rem;"></div>
            <div class="brand-title">AI Assignment Bulk Checker</div>
            <div class="brand-sub">Grade • Analyze • Export</div>
        </div>
        """,
        unsafe_allow_html=True,
    )

    for nav_item, nav_icon in [("Home", "🏠"), ("About", "ℹ️"), ("Settings", "⚙️"), ("Help", "❓")]:
        is_active = st.session_state["active_nav"] == nav_item
        if st.button(
            f"{nav_icon}  {nav_item}",
            key=f"nav_{nav_item}",
            use_container_width=True,
            type="primary" if is_active else "secondary",
        ):
            st.session_state["active_nav"] = nav_item
            st.rerun()

    st.divider()
    st.button(
        "  Clear Inputs",
        key="sidebar_clear_btn",
        type="primary" if is_active else "secondary",
        use_container_width=True,
        on_click=clear_all_inputs,
        help="Clear topic, rubric, submissions, and results immediately.",
    )

    st.markdown(
        '<div class="sidebar-footer" style="margin-top: 18px; font-size: 0.78rem; color: #c7d2fe !important;">✦ Powered by AI</div>',
        unsafe_allow_html=True,
    )

# --- Top Header Bar ---
status_text = "● Ready to Check" if st.session_state["active_nav"] == "Home" else f"● {st.session_state['active_nav']}"
st.markdown(
    f"""
    <div class="top-header-card">
        <div class="header-left">
            <div class="header-badge-icon">A⁺</div>
            <div>
                <h1 class="header-title">AI Assignment Bulk Checker</h1>
                <p class="header-desc">Automatically grade and analyze student submissions with AI-powered evaluation.</p>
            </div>
        </div>
        <div class="status-pill">{status_text}</div>
    </div>
    """,
    unsafe_allow_html=True,
)

# --- Secondary Single-Page Views (About / Settings / Help) ---
if st.session_state["active_nav"] == "About":
    st.markdown(
        """
        <div class="info-panel">
            <h3>About AI Assignment Bulk Checker</h3>
            <p>This single-page application grades bulk student submissions against a custom rubric using Groq models and exports structured Excel (<code>.xlsx</code>) or CSV grade sheets.</p>
        </div>
        """,
        unsafe_allow_html=True,
    )
    if st.button("Back to Grader"):
        st.session_state["active_nav"] = "Home"
        st.rerun()
    st.stop()

if st.session_state["active_nav"] == "Settings":
    st.markdown('<div class="section-pill"> Model &amp; Grading Defaults</div>', unsafe_allow_html=True)
    with st.container(border=True):
        st.selectbox(
            "Groq Free-Tier Model",
            options=["openai/gpt-oss-20b", "openai/gpt-oss-120b", "qwen/qwen3.8-27b"],
            key="model_choice",
        )
        st.caption("API key source: Streamlit Secrets / Environment (`GROQ_API_KEY` is configured).")
    if st.button("Back to Grader"):
        st.session_state["active_nav"] = "Home"
        st.rerun()
    st.stop()

if st.session_state["active_nav"] == "Help":
    st.markdown(
        """
        <div class="info-panel">
            <h3>Quick Help</h3>
            <ol>
                <li>Enter the <b>Assignment Topic Name</b> and <b>Grading Rubric</b>.</li>
                <li>Set <b>Total Marks</b>, <b>Delay</b>, and <b>Preferred Output Format</b>.</li>
                <li>Paste submissions separated by your chosen separator (default <code>---</code>) or upload a <code>.csv</code> / <code>.txt</code> file.</li>
                <li>Click <b>Grade All Submissions</b> and download your Excel sheet.</li>
                <li>Click <b>Clear Inputs</b> in the sidebar anytime to start fresh without reloading.</li>
            </ol>
        </div>
        """,
        unsafe_allow_html=True,
    )
    if st.button("Back to Grader"):
        st.session_state["active_nav"] = "Home"
        st.rerun()
    st.stop()

# --- Main Single-Page Grader (Home) ---
st.markdown('<div class="section-pill"> Assignment Configuration</div>', unsafe_allow_html=True)
with st.container(border=True):
    cfg_col1, cfg_col2, cfg_col3 = st.columns([1.2, 2.0, 1.4])

    with cfg_col1:
        topic_name = st.text_input(
            " Assignment Topic Name",
            key="topic_name",
            placeholder="e.g., Photosynthesis in Plants",
        )

    with cfg_col2:
        rubric = st.text_area(
            "Grading  Instructions",
            key="rubric_text",
            height=118,
            placeholder="Example: Grade on scientific accuracy (50%), clarity (30%), and examples (20%).",
        )

    with cfg_col3:
        num_c1, num_c2 = st.columns(2)
        with num_c1:
            max_score = st.number_input(
                " Total Marks",
                min_value=1,
                max_value=1000,
                value=100,
            )
        with num_c2:
            delay_sec = st.number_input(
                " Delay (sec)",
                min_value=0.0,
                max_value=10.0,
                value=2.0,
                step=0.5,
            )
        output_format = st.selectbox(
            " Preferred Output Format",
            options=[
                "Excel (.xlsx) - Marks Sheet Only",
                "Excel (.xlsx) - Marks + Feedback",
                "CSV (.csv)",
            ],
            index=0,
        )

st.write("")
st.markdown('<div class="section-pill">☁️ Submissions Input</div>', unsafe_allow_html=True)
with st.container(border=True):
    mode_col_l, mode_col_r = st.columns([3, 1.4])
    with mode_col_r:
        input_mode = st.radio(
            "Input Source",
            options=["Paste Bulk Text", "Upload CSV / TXT"],
            key="input_mode",
            horizontal=True,
            label_visibility="collapsed",
        )

    submissions: list[tuple[str, str]] = []

    if input_mode == "Paste Bulk Text":
        sub_col1, sub_col2 = st.columns([1, 3.2])
        with sub_col1:
            delimiter = st.text_input("≡ Submission Separator", value="---")
        with sub_col2:
            raw_text = st.text_area(
                "Paste Assignments (separate each submission using the separator above)",
                key="raw_submissions_text",
                height=165,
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
                submissions.append((extract_student_name(fallback, chunk), chunk))
    else:
        uploaded_file = st.file_uploader(
            "Upload a .csv (with 'student' and 'assignment' columns) or .txt file",
            type=["csv", "txt"],
            key=f"uploaded_file_{st.session_state['uploader_key']}",
        )
        if uploaded_file is not None:
            if uploaded_file.name.endswith(".csv"):
                df_in = pd.read_csv(uploaded_file)
                text_col = "assignment" if "assignment" in df_in.columns else df_in.columns[-1]
                name_col = "student" if "student" in df_in.columns else None
                for idx, row in df_in.iterrows():
                    label = (
                        str(row[name_col]).strip()
                        if name_col and pd.notna(row[name_col])
                        else f"Student {idx + 1}"
                    )
                    content = str(row[text_col]) if pd.notna(row[text_col]) else ""
                    if content.strip():
                        submissions.append((label, content.strip()))
            else:
                txt_content = uploaded_file.read().decode("utf-8", errors="replace")
                chunks = [c.strip() for c in txt_content.split("---") if c.strip()]
                for idx, chunk in enumerate(chunks, start=1):
                    fallback = f"Student {idx}"
                    submissions.append((extract_student_name(fallback, chunk), chunk))

st.write("")
grade_clicked = st.button(
    " Grade All Submissions",
    type="primary",
    use_container_width=True,
    disabled=len(submissions) == 0,
)

if grade_clicked:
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
                model_name=st.session_state["model_choice"],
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
            time.sleep(float(delay_sec))

    status.success(f"Completed grading {len(results)} submission(s).")
    st.session_state["graded_df"] = pd.DataFrame(results)
    st.session_state["graded_topic"] = topic_name.strip() or "General Assignment"

if "graded_df" in st.session_state:
    results_df = st.session_state["graded_df"]
    saved_topic = st.session_state["graded_topic"]

    st.write("")
    st.markdown(f'<div class="section-pill"> Results — {saved_topic}</div>', unsafe_allow_html=True)
    with st.container(border=True):
        summary_cols = ["Student Name", "Total", "Obtained Marks"]
        display_cols = (
            summary_cols
            if output_format == "Excel (.xlsx) - Marks Sheet Only"
            else summary_cols + ["Feedback"]
        )
        st.dataframe(results_df[display_cols], use_container_width=True, hide_index=True)

        safe_filename = re.sub(r"[^a-zA-Z0-9_-]+", "_", saved_topic).strip("_") or "assignment_grades"

        if output_format.startswith("Excel"):
            include_fb = output_format == "Excel (.xlsx) - Marks + Feedback"
            excel_data = build_excel_bytes(saved_topic, results_df, include_feedback=include_fb)
            st.download_button(
                label="⬇ Download Excel Sheet (.xlsx)",
                data=excel_data,
                file_name=f"{safe_filename}_grades.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            )
        else:
            csv_df = results_df[summary_cols + ["Feedback"]].copy()
            csv_df.insert(0, "Topic", saved_topic)
            st.download_button(
                label="⬇ Download CSV File (.csv)",
                data=csv_df.to_csv(index=False).encode("utf-8"),
                file_name=f"{safe_filename}_grades.csv",
                mime="text/csv",
            )
