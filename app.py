import os
import time
import pandas as pd
import streamlit as st
from dotenv import load_dotenv
from groq import Groq

load_dotenv()

st.set_page_config(
    page_title="AI Assignment Bulk Checker",
    page_icon="📝",
    layout="wide",
)

st.title("AI Assignment Bulk Checker")
st.caption("Bulk grade student submissions using Groq free-tier models.")

# Sidebar configuration
with st.sidebar:
    st.header("Configuration")
    api_key = st.text_input(
        "Groq API Key",
        value=os.getenv("GROQ_API_KEY", ""),
        type="password",
        help="Get a free API key starting with gsk_ from console.groq.com.",
    )
    model = st.selectbox(
        "Free-Tier Model",
        options=[
            "openai/gpt-oss-20b",
            "openai/gpt-oss-120b",
            "qwen/qwen3.8-27b",
        ],
        index=0,
        help="Groq free-tier models have per-minute and daily request/token caps.",
    )
    max_score = st.number_input("Max Score per Assignment", min_value=1, max_value=1000, value=100)
    delay_sec = st.slider(
        "Delay Between Submissions (sec)",
        min_value=0.0,
        max_value=10.0,
        value=2.0,
        step=0.5,
        help="Helps avoid 429 rate-limit errors during bulk runs.",
    )

rubric = st.text_area(
    "Grading Rubric / Instructions",
    height=130,
    placeholder=(
        "Example: Grade on accuracy (40%), clarity and structure (30%), and depth of examples (30%). "
        "Provide concise strengths, areas to improve, and a numeric score out of Max Score."
    ),
)

st.subheader("Submissions Input")
tab_paste, tab_upload = st.tabs(["Paste Bulk Text", "Upload CSV / TXT"])

submissions: list[tuple[str, str]] = []

with tab_paste:
    delimiter = st.text_input("Submission Separator", value="\n---\n")
    raw_text = st.text_area(
        "Paste Assignments (separate each submission using the separator above)",
        height=220,
        placeholder=(
            "Student 1 - Ali: Photosynthesis converts light energy into chemical energy...\n"
            "---\n"
            "Student 2 - Sara: Photosynthesis happens in mitochondria..."
        ),
    )
    if raw_text.strip():
        chunks = [c.strip() for c in raw_text.split(delimiter) if c.strip()]
        for idx, chunk in enumerate(chunks, start=1):
            first_line = chunk.splitlines()[0][:50] if chunk.splitlines() else f"Submission {idx}"
            submissions.append((f"Submission #{idx} ({first_line})", chunk))

with tab_upload:
    uploaded_file = st.file_uploader(
        "Upload a .csv (with 'student' and 'assignment' columns) or .txt file",
        type=["csv", "txt"],
    )
    if uploaded_file is not None:
        submissions.clear()
        if uploaded_file.name.endswith(".csv"):
            df_in = pd.read_csv(uploaded_file)
            text_col = "assignment" if "assignment" in df_in.columns else df_in.columns[-1]
            name_col = "student" if "student" in df_in.columns else None
            for idx, row in df_in.iterrows():
                label = str(row[name_col]) if name_col and pd.notna(row[name_col]) else f"Row {idx + 1}"
                content = str(row[text_col]) if pd.notna(row[text_col]) else ""
                if content.strip():
                    submissions.append((label, content.strip()))
        else:
            txt_content = uploaded_file.read().decode("utf-8", errors="replace")
            chunks = [c.strip() for c in txt_content.split("\n---\n") if c.strip()]
            for idx, chunk in enumerate(chunks, start=1):
                submissions.append((f"Submission #{idx}", chunk))


def evaluate_submission(client: Groq, model_name: str, rubric_text: str, max_pts: int, text: str) -> str:
    system_prompt = (
        "You are a fair, consistent academic grader. Evaluate the student's assignment strictly "
        f"against the provided rubric and score out of {max_pts}.\n"
        "Format your response clearly with:\n"
        f"- Score: <number>/{max_pts}\n"
        "- Strengths: 1-2 short bullets\n"
        "- Improvements: 1-2 short bullets\n"
        "- Summary: 1 concise sentence"
    )
    user_prompt = f"RUBRIC:\n{rubric_text}\n\nSTUDENT SUBMISSION:\n{text}"
    response = client.chat.completions.create(
        model=model_name,
        temperature=0.2,
        messages=[
            {"role": "system", "content": system_prompt},
            {"role": "user", "content": user_prompt},
        ],
    )
    return response.choices[0].message.content or ""


if st.button("Grade All Submissions", type="primary", disabled=len(submissions) == 0):
    if not api_key.strip():
        st.error("Please enter your Groq API key in the sidebar or set `GROQ_API_KEY` in a `.env` file.")
        st.stop()
    if not rubric.strip():
        st.error("Please provide a grading rubric before running bulk grading.")
        st.stop()

    client = Groq(api_key=api_key.strip())
    results = []
    progress = st.progress(0)
    status = st.empty()

    for i, (label, content) in enumerate(submissions):
        status.info(f"Grading {i + 1} of {len(submissions)}: {label}")
        try:
            feedback = evaluate_submission(client, model, rubric.strip(), max_score, content)
            results.append({"Submission": label, "Feedback": feedback, "Status": "Graded"})
        except Exception as exc:
            results.append({"Submission": label, "Feedback": f"Error: {exc}", "Status": "Failed"})

        progress.progress((i + 1) / len(submissions))
        if delay_sec > 0 and i < len(submissions) - 1:
            time.sleep(delay_sec)

    status.success(f"Completed grading {len(results)} submission(s).")
    results_df = pd.DataFrame(results)
    st.dataframe(results_df, use_container_width=True)

    csv_bytes = results_df.to_csv(index=False).encode("utf-8")
    st.download_button(
        label="Download Results as CSV",
        data=csv_bytes,
        file_name="assignment_grading_results.csv",
        mime="text/csv",
    )
