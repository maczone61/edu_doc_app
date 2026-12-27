import html
import io
import os
import re
import zipfile
import streamlit as st
from dotenv import load_dotenv
from doc_generators import (
    GRAMMAR_TASK_TYPES,
    WRITING_TASK_TYPES,
    parse_marks_list,
    extract_text_from_upload,
    generate_structured_content,
    compute_total_marks,
    build_docx_bytes,
    build_pdf_bytes,
)

load_dotenv()

st.set_page_config(page_title="EduDoc Studio", page_icon="📚", layout="wide")

st.title("📚 EduDoc Studio")
st.caption(
    "Client-ready generator for schools, coaching centers, and tutors: up to 4 sections (A–D), "
    "per-question sub-items & custom instructions, DOCX/PDF/ZIP export."
)

if "section_cache" not in st.session_state:
    st.session_state["section_cache"] = {}

_UNDERLINE_TAG_RE = re.compile(r"<u>(.*?)</u>", re.DOTALL | re.IGNORECASE)
_STRIP_UNDERLINE_RE = re.compile(r"</?u\b[^>]*>", re.IGNORECASE)
_WRITING_KW = (
    "paragraph",
    "letter",
    "email",
    "e-mail",
    "dialogue",
    "report",
    "story",
    "composition",
    "essay",
    "application",
    "writing",
)


def _is_writing_preview_item(item: dict) -> bool:
    if str(item.get("type", "")).lower().strip() == "writing_task":
        return True
    label = str(item.get("label", "")).lower()
    return any(k in label for k in _WRITING_KW)


def _preview_html(text: str, allow_underline: bool = True) -> str:
    """Safely format text for Streamlit HTML preview while preserving <u>...</u>."""
    raw = str(text or "")
    if not allow_underline:
        raw = _STRIP_UNDERLINE_RE.sub("", raw)

    parts: list[str] = []
    pos = 0
    for m in _UNDERLINE_TAG_RE.finditer(raw):
        if m.start() > pos:
            parts.append(html.escape(raw[pos : m.start()]))
        inner = html.escape(m.group(1))
        parts.append(f"<u>{inner}</u>" if allow_underline else inner)
        pos = m.end()

    if pos < len(raw):
        parts.append(html.escape(raw[pos:]))

    return "".join(parts).replace("\n", "<br>")


def _render_preview_table(tbl: dict, allow_underline: bool = True) -> None:
    headers = [str(h).strip() for h in (tbl.get("headers") or [])]
    rows = [r for r in (tbl.get("rows") or []) if isinstance(r, list)]
    if not headers or not rows:
        return

    cols = max(3, len(headers), max(len(r) for r in rows))
    headers = (headers + [f"Column {i + 1}" for i in range(cols)])[:cols]
    norm_rows = [(list(r) + [""] * cols)[:cols] for r in rows]

    th_html = "".join(
        f"<th style='border:1px solid #4a5568;background:#edf2f7;padding:6px 8px;text-align:left;'>"
        f"{_preview_html(h, allow_underline=allow_underline)}</th>"
        for h in headers
    )
    body_html = ""
    for r in norm_rows:
        tds = "".join(
            f"<td style='border:1px solid #4a5568;padding:6px 8px;vertical-align:top;'>"
            f"{_preview_html(c, allow_underline=allow_underline)}</td>"
            for c in r
        )
        body_html += f"<tr>{tds}</tr>"

    st.markdown(
        f"<div style='overflow-x:auto;margin:6px 0 10px 0;'>"
        f"<table style='border-collapse:collapse;width:100%;font-size:0.92rem;'>"
        f"<thead><tr>{th_html}</tr></thead><tbody>{body_html}</tbody></table></div>",
        unsafe_allow_html=True,
    )


def render_custom_rows(
    prefix: str,
    default_rows: list[tuple[str, int, int, str]],
    type_options: list[str] | None = None,
) -> list[dict]:
    count = st.number_input(
        f"Number of questions ({prefix})",
        min_value=1,
        max_value=15,
        value=len(default_rows),
        key=f"{prefix}_cnt",
    )
    rows: list[dict] = []
    for i in range(int(count)):
        d_lbl, d_sub, d_marks, d_note = (
            default_rows[i] if i < len(default_rows) else ("Custom task", 1, 5, "")
        )
        c1, c2, c3, c4 = st.columns([2.6, 1.0, 1.0, 3.0])
        if type_options:
            choice = c1.selectbox(
                f"Q{i+1} Type",
                options=type_options + ["Custom..."],
                index=type_options.index(d_lbl) if d_lbl in type_options else len(type_options),
                key=f"{prefix}_sel_{i}",
            )
            label = (
                c1.text_input(f"Q{i+1} Custom Label", value=d_lbl, key=f"{prefix}_lbl_{i}")
                if choice == "Custom..."
                else choice
            )
        else:
            label = c1.text_input(f"Q{i+1} Type", value=d_lbl, key=f"{prefix}_lbl_{i}")

        sub_n = c2.number_input("Sub-items", min_value=1, max_value=30, value=d_sub, key=f"{prefix}_sub_{i}")
        sub_m = c3.number_input("Marks/sub", min_value=1, max_value=50, value=d_marks, key=f"{prefix}_m_{i}")
        note = c4.text_input("Client instruction", value=d_note, key=f"{prefix}_note_{i}")
        rows.append(
            {
                "label": label,
                "sub_items": int(sub_n),
                "marks_per_sub": int(sub_m),
                "note": note,
            }
        )
    return rows


# Sidebar configuration
with st.sidebar:
    st.header("⚙️ Settings")
    api_key_input = st.text_input(
        "Gemini API Key",
        value=os.getenv("GEMINI_API_KEY", ""),
        type="password",
        help="Optional if already configured in Streamlit Secrets.",
    )
    if api_key_input:
        os.environ["GEMINI_API_KEY"] = api_key_input

    doc_type = st.selectbox(
        "Document Type",
        [
            "Question Paper (Multi-Section A–D)",
            "MCQ Generator",
            "Grammar Worksheet",
            "Workbook",
        ],
    )
    institution = st.text_input("School / Coaching / Brand Name", value="")
    term_label = st.text_input("Term / Exam Label", value="Annual Examination")
    set_label = st.text_input("Set / Version", value="Set A")
    title = st.text_input("Document Title", value="English 2nd Paper")
    subject = st.text_input("Subject", value="English")
    grade = st.text_input("Grade / Level", value="Grade 9 / SSC")
    difficulty = st.selectbox("Difficulty Level", ["Easy", "Standard", "Challenging"], index=1)
    duration = st.text_input("Exam Duration", value="3 Hours")

    if doc_type != "Question Paper (Multi-Section A–D)":
        num_questions = st.slider("Target Number of Questions", min_value=5, max_value=30, value=10)
    else:
        num_questions = 14

section_specs = None
if doc_type == "Question Paper (Multi-Section A–D)":
    st.subheader("1. Exam Blueprint (Sections A–D)")
    blueprint_mode = st.radio(
        "Customization Mode",
        ["Per-Question Custom Builder (Recommended)", "Quick Uniform Marks"],
        horizontal=True,
    )

    default_a_rows = [(t, 5, 1, "") for t in GRAMMAR_TASK_TYPES[:10]]
    default_b_rows = [
        ("Paragraph writing", 1, 10, "Around 150–200 words"),
        ("Formal letter / application or Email", 1, 12, "Formal layout"),
        ("Completing a story", 1, 13, "Include a suitable title"),
        ("Composition / Essay writing", 1, 15, "Structured paragraphs with headings"),
    ]

    with st.expander("Section A — Grammar", expanded=True):
        use_a = st.checkbox("Include Section A", value=True)
        a_title = st.text_input("Section A Title", value="Section A: Grammar")
        if blueprint_mode.startswith("Per-Question"):
            a_rows = render_custom_rows("sec_a", default_a_rows, type_options=GRAMMAR_TASK_TYPES)
            a_spec = {
                "title": a_title,
                "num_items": len(a_rows),
                "marks_per_item": sum(r["sub_items"] * r["marks_per_sub"] for r in a_rows) // max(1, len(a_rows)),
                "category": "Grammar (Custom)",
                "item_specs": a_rows,
            }
        else:
            c1, c2 = st.columns(2)
            a_count = c1.number_input("Questions in Section A", 1, 15, 10, key="qa_cnt")
            a_marks = c2.number_input("Marks per Question (A)", 1, 20, 5, key="qa_m")
            a_tasks = st.multiselect("Grammar types", GRAMMAR_TASK_TYPES, default=GRAMMAR_TASK_TYPES[:10])
            a_spec = {
                "title": a_title,
                "num_items": int(a_count),
                "marks_per_item": int(a_marks),
                "category": "Grammar",
                "tasks": a_tasks[: int(a_count)],
            }

    with st.expander("Section B — Writing", expanded=True):
        use_b = st.checkbox("Include Section B", value=True)
        b_title = st.text_input("Section B Title", value="Section B: Composition / Writing")
        if blueprint_mode.startswith("Per-Question"):
            b_rows = render_custom_rows("sec_b", default_b_rows, type_options=WRITING_TASK_TYPES)
            b_spec = {
                "title": b_title,
                "num_items": len(b_rows),
                "marks_per_item": sum(r["sub_items"] * r["marks_per_sub"] for r in b_rows) // max(1, len(b_rows)),
                "category": "Writing (Custom)",
                "item_specs": b_rows,
            }
        else:
            c1, c2 = st.columns(2)
            b_count = c1.number_input("Questions in Section B", 1, 10, 4, key="qb_cnt")
            b_csv = c2.text_input("Marks list (comma-separated)", value="10, 12, 13, 15", key="qb_csv")
            b_marks_list = parse_marks_list(b_csv, int(b_count), default=12)
            b_tasks = st.multiselect("Writing types", WRITING_TASK_TYPES, default=WRITING_TASK_TYPES[:4])
            b_rows = [
                {
                    "label": b_tasks[i] if i < len(b_tasks) else "Writing task",
                    "sub_items": 1,
                    "marks_per_sub": b_marks_list[i],
                    "note": "",
                }
                for i in range(int(b_count))
            ]
            b_spec = {
                "title": b_title,
                "num_items": int(b_count),
                "marks_per_item": b_marks_list[0],
                "category": "Writing",
                "item_specs": b_rows,
            }

    with st.expander("Section C (Optional)", expanded=False):
        use_c = st.checkbox("Include Section C", value=False)
        c_title = st.text_input("Section C Title", value="Section C: Reading Comprehension")
        c_rows = render_custom_rows(
            "sec_c",
            [("Short comprehension questions", 5, 2, "Grounded in passage")],
        )
        c_spec = {
            "title": c_title,
            "num_items": len(c_rows),
            "marks_per_item": 2,
            "category": "Reading",
            "item_specs": c_rows,
        }

    with st.expander("Section D (Optional)", expanded=False):
        use_d = st.checkbox("Include Section D", value=False)
        d_title = st.text_input("Section D Title", value="Section D: Vocabulary & Usage")
        d_rows = render_custom_rows(
            "sec_d",
            [("Synonyms and antonyms", 5, 2, "Contextual usage")],
        )
        d_spec = {
            "title": d_title,
            "num_items": len(d_rows),
            "marks_per_item": 2,
            "category": "Vocabulary",
            "item_specs": d_rows,
        }

    section_specs = []
    if use_a:
        section_specs.append(a_spec)
    if use_b:
        section_specs.append(b_spec)
    if use_c:
        section_specs.append(c_spec)
    if use_d:
        section_specs.append(d_spec)

    planned_marks = sum(
        sum(r["sub_items"] * r["marks_per_sub"] for r in s.get("item_specs", []))
        if s.get("item_specs")
        else s["num_items"] * s["marks_per_item"]
        for s in section_specs
    )
    planned_q = sum(s["num_items"] for s in section_specs)
    st.info(
        f"Planned Exam: **{len(section_specs)} section(s)**  |  "
        f"**{planned_q} questions**  |  **{planned_marks} total marks**"
    )

# Source content
col1, col2 = st.columns([1, 1])
with col1:
    st.subheader("2. Upload Content (Optional for Standard Exams)")
    uploaded_file = st.file_uploader("Upload a .docx or .txt file", type=["docx", "txt"])
with col2:
    st.subheader("Or Paste Text / Syllabus Topics")
    pasted_text = st.text_area(
        "Paste notes, passages, or syllabus guidelines",
        height=140,
        placeholder="Paste client text or leave blank for standard syllabus-aligned exams...",
    )

custom_instructions = st.text_area(
    "Global Client Expectations / Custom Instructions (Optional)",
    height=75,
    placeholder="e.g., Match SSC/board tone, add clues box where appropriate, keep answer key explanations concise.",
)

# Generate / Resume buttons
btn_col1, btn_col2 = st.columns([3, 1])
run_generate = btn_col1.button("🚀 Generate Documents", type="primary", use_container_width=True)
clear_cache = btn_col2.button("🔄 Reset Section Cache", use_container_width=True)

if clear_cache:
    st.session_state["section_cache"] = {}
    st.session_state.pop("structured_data", None)
    st.rerun()

if run_generate:
    raw_text = ""
    if uploaded_file:
        try:
            raw_text = extract_text_from_upload(uploaded_file)
        except Exception as e:
            st.error(f"Error reading file: {e}")
    elif pasted_text.strip():
        raw_text = pasted_text.strip()

    if doc_type != "Question Paper (Multi-Section A–D)" and not raw_text:
        st.warning("Please upload a file or paste some educational content first.")
    elif doc_type == "Question Paper (Multi-Section A–D)" and not section_specs:
        st.warning("Please enable at least one section (A, B, C, or D).")
    elif not os.getenv("GEMINI_API_KEY"):
        st.error("Please enter your Gemini API Key in the sidebar or Streamlit Secrets.")
    else:
        progress_bar = st.progress(0.0, text="Starting generation...")
        cache_copy = dict(st.session_state.get("section_cache") or {})
        try:
            structured = generate_structured_content(
                raw_text=raw_text,
                doc_type=doc_type,
                title=title,
                subject=subject,
                grade=grade,
                num_questions=num_questions,
                institution=institution,
                term_label=term_label,
                set_label=set_label,
                difficulty=difficulty,
                custom_instructions=custom_instructions,
                section_specs=section_specs,
                progress_callback=lambda pct, msg: progress_bar.progress(pct, text=msg),
                existing_sections=cache_copy,
            )
            st.session_state["section_cache"] = cache_copy
            progress_bar.empty()
            st.session_state["structured_data"] = structured
            st.session_state["doc_mode"] = "workbook" if doc_type == "Workbook" else "paper"
            st.session_state["duration"] = duration
            st.success("Documents generated successfully! Any already-completed sections were reused.")
        except Exception as e:
            st.session_state["section_cache"] = cache_copy
            progress_bar.empty()
            st.error(
                f"Generation failed: {e}. Click 'Generate Documents' again to resume from the last completed section."
            )

# Preview & Download
if "structured_data" in st.session_state:
    data = st.session_state["structured_data"]
    mode = st.session_state["doc_mode"]
    dur = st.session_state["duration"]

    st.divider()
    st.subheader("3. Download Your Files")

    paper_pdf = build_pdf_bytes(data, mode=mode, duration=dur)
    paper_docx = build_docx_bytes(data, mode=mode, duration=dur)
    key_pdf = build_pdf_bytes(data, mode="answer_key", duration=dur)
    key_docx = build_docx_bytes(data, mode="answer_key", duration=dur)

    name_parts = [title, set_label] if set_label else [title]
    slug = re.sub(r"[^a-z0-9]+", "_", "_".join(name_parts).lower()).strip("_") or "assessment"

    zip_buf = io.BytesIO()
    with zipfile.ZipFile(zip_buf, "w", zipfile.ZIP_DEFLATED) as zf:
        zf.writestr(f"{slug}.pdf", paper_pdf)
        zf.writestr(f"{slug}.docx", paper_docx)
        zf.writestr(f"{slug}_answer_key.pdf", key_pdf)
        zf.writestr(f"{slug}_answer_key.docx", key_docx)
    zip_buf.seek(0)

    c1, c2, c3, c4, c5 = st.columns(5)
    c1.download_button("📄 Paper (PDF)", paper_pdf, file_name=f"{slug}.pdf", mime="application/pdf")
    c2.download_button(
        "📝 Paper (DOCX)",
        paper_docx,
        file_name=f"{slug}.docx",
        mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
    )
    c3.download_button(
        "🔑 Answer Key (PDF)",
        key_pdf,
        file_name=f"{slug}_answer_key.pdf",
        mime="application/pdf",
    )
    c4.download_button(
        "🔑 Answer Key (DOCX)",
        key_docx,
        file_name=f"{slug}_answer_key.docx",
        mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
    )
    c5.download_button(
        "📦 Download All (ZIP)",
        zip_buf.getvalue(),
        file_name=f"{slug}_bundle.zip",
        mime="application/zip",
    )

    st.subheader("4. Live Preview")
    st.caption(
        f"Level: **{data.get('difficulty', 'Standard')}**  |  "
        f"Calculated Total Marks: **{compute_total_marks(data)}**"
    )
    with st.expander("Preview Questions & Answer Key", expanded=True):
        if mode == "workbook" and data.get("workbook_intro"):
            st.markdown(f"**Lesson Overview:** {data['workbook_intro']}")
        for sec in data.get("sections", []):
            st.markdown(f"### {sec.get('section_title', '')}")
            for item in sec.get("items", []):
                is_writing = _is_writing_preview_item(item)
                allow_u = not is_writing or "underline" in str(item.get("note", "")).lower()
                tbl = item.get("substitution_table")
                has_tbl = isinstance(tbl, dict) and tbl.get("headers") and tbl.get("rows")

                q_text = item.get("question") or (
                    "Make five meaningful sentences using the substitution table below."
                    if has_tbl
                    else ""
                )
                marks = item.get("marks", 1)

                st.markdown(
                    f"<p style='margin:8px 0 4px 0;'><b>{html.escape(str(item.get('number', '')))}.</b> "
                    f"{_preview_html(q_text, allow_underline=allow_u)} "
                    f"<i>[{marks} mark(s)]</i></p>",
                    unsafe_allow_html=True,
                )

                if has_tbl:
                    _render_preview_table(tbl, allow_underline=allow_u)

                for opt in item.get("options", []):
                    st.markdown(
                        f"<div style='margin-left:18px;'>• {_preview_html(opt, allow_underline=allow_u)}</div>",
                        unsafe_allow_html=True,
                    )

                ans_html = _preview_html(item.get("answer", ""), allow_underline=allow_u)
                exp_html = _preview_html(item.get("explanation", ""), allow_underline=allow_u)
                suffix = f" | {exp_html}" if str(item.get("explanation", "")).strip() else ""
                st.markdown(
                    f"<div style='color:#4a5568;font-size:0.86rem;margin-bottom:10px;'>"
                    f"Answer: {ans_html}{suffix}</div>",
                    unsafe_allow_html=True,
                )
