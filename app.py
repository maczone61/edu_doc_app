import io
import os
import zipfile
import streamlit as st
from dotenv import load_dotenv
from doc_generators import (
    extract_text_from_upload,
    generate_structured_content,
    build_docx_bytes,
    build_pdf_bytes,
)

load_dotenv()

st.set_page_config(page_title="EduDoc Studio", page_icon="📚", layout="wide")

st.title("📚 EduDoc Studio")
st.caption("Upload educational content and instantly generate print-ready Question Papers, MCQs, Answer Keys, Grammar Worksheets, and Workbooks.")

# Sidebar configuration
with st.sidebar:
    st.header("⚙️ Settings")
    api_key_input = st.text_input(
        "Gemini API Key",
        value=os.getenv("GEMINI_API_KEY", ""),
        type="password",
        help="Get a key from Google AI Studio.",
    )
    if api_key_input:
        os.environ["GEMINI_API_KEY"] = api_key_input

    doc_type = st.selectbox(
        "Document Type",
        [
            "Question Paper",
            "MCQ Generator",
            "Grammar Worksheet",
            "Workbook",
        ],
    )
    title = st.text_input("Document Title", value="Term Assessment")
    subject = st.text_input("Subject", value="English")
    grade = st.text_input("Grade / Level", value="Grade 8")
    duration = st.text_input("Exam Duration (for Question Papers)", value="60 Mins")
    num_questions = st.slider("Target Number of Questions", min_value=5, max_value=30, value=10)

# Step 1: Upload or paste content
col1, col2 = st.columns([1, 1])

with col1:
    st.subheader("1. Upload Content")
    uploaded_file = st.file_uploader("Upload a .docx or .txt file", type=["docx", "txt"])

with col2:
    st.subheader("Or Paste Text Directly")
    pasted_text = st.text_area(
        "Paste notes, textbook chapters, or draft questions",
        height=160,
        placeholder="Paste your educational text here...",
    )

# Step 2: Process
if st.button("🚀 Generate Documents", type="primary", use_container_width=True):
    raw_text = ""
    if uploaded_file:
        try:
            raw_text = extract_text_from_upload(uploaded_file)
        except Exception as e:
            st.error(f"Error reading file: {e}")
    elif pasted_text.strip():
        raw_text = pasted_text.strip()

    if not raw_text:
        st.warning("Please upload a file or paste some educational content first.")
    elif not os.getenv("GEMINI_API_KEY"):
        st.error("Please enter your Gemini API Key in the sidebar.")
    else:
        with st.spinner("Processing content and building your documents..."):
            try:
                structured = generate_structured_content(
                    raw_text=raw_text,
                    doc_type=doc_type,
                    title=title,
                    subject=subject,
                    grade=grade,
                    num_questions=num_questions,
                )
                st.session_state["structured_data"] = structured
                st.session_state["doc_mode"] = "workbook" if doc_type == "Workbook" else "paper"
                st.session_state["duration"] = duration
                st.success("Documents generated successfully!")
            except Exception as e:
                st.error(f"Generation failed: {e}")

# Step 3: Preview & Download
if "structured_data" in st.session_state:
    data = st.session_state["structured_data"]
    mode = st.session_state["doc_mode"]
    dur = st.session_state["duration"]

    st.divider()
    st.subheader("2. Download Your Files")

    paper_pdf = build_pdf_bytes(data, mode=mode, duration=dur)
    paper_docx = build_docx_bytes(data, mode=mode, duration=dur)
    key_pdf = build_pdf_bytes(data, mode="answer_key", duration=dur)
    key_docx = build_docx_bytes(data, mode="answer_key", duration=dur)

    slug = title.lower().replace(" ", "_")

    # Build ZIP bundle
    zip_buf = io.BytesIO()
    with zipfile.ZipFile(zip_buf, "w", zipfile.ZIP_DEFLATED) as zf:
        zf.writestr(f"{slug}.pdf", paper_pdf)
        zf.writestr(f"{slug}.docx", paper_docx)
        zf.writestr(f"{slug}_answer_key.pdf", key_pdf)
        zf.writestr(f"{slug}_answer_key.docx", key_docx)
    zip_buf.seek(0)

    c1, c2, c3, c4, c5 = st.columns(5)
    c1.download_button("📄 Paper (PDF)", paper_pdf, file_name=f"{slug}.pdf", mime="application/pdf")
    c2.download_button("📝 Paper (DOCX)", paper_docx, file_name=f"{slug}.docx", mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document")
    c3.download_button("🔑 Answer Key (PDF)", key_pdf, file_name=f"{slug}_answer_key.pdf", mime="application/pdf")
    c4.download_button("🔑 Answer Key (DOCX)", key_docx, file_name=f"{slug}_answer_key.docx", mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document")
    c5.download_button("📦 Download All (ZIP)", zip_buf.getvalue(), file_name=f"{slug}_bundle.zip", mime="application/zip")

    st.subheader("3. Live Preview")
    with st.expander("Preview Questions & Answer Key", expanded=True):
        if data.get("workbook_intro"):
            st.markdown(f"**Lesson Overview:** {data['workbook_intro']}")
        for sec in data.get("sections", []):
            st.markdown(f"### {sec.get('section_title', '')}")
            for item in sec.get("items", []):
                st.markdown(f"**{item.get('number')}. {item.get('question')}** *[{item.get('marks', 1)} mark(s)]*")
                for opt in item.get("options", []):
                    st.write(f"- {opt}")
                st.caption(f"Answer: {item.get('answer')} | {item.get('explanation', '')}")
