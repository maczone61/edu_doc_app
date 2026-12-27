import io
import json
import os
import re
from docx import Document
from docx.shared import Pt, Inches
from docx.enum.text import WD_ALIGN_PARAGRAPH
from google import genai
from google.genai import types
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib.units import cm
from reportlab.lib import colors
from reportlab.platypus import (
    SimpleDocTemplate,
    Paragraph,
    Spacer,
    Table,
    TableStyle,
    PageBreak,
)


def extract_text_from_upload(uploaded_file) -> str:
    """Extract plain text from uploaded .txt or .docx file."""
    filename = uploaded_file.name.lower()
    if filename.endswith(".txt"):
        return uploaded_file.read().decode("utf-8", errors="ignore")
    if filename.endswith(".docx"):
        doc = Document(uploaded_file)
        return "\n".join(p.text for p in doc.paragraphs if p.text.strip())
    raise ValueError("Unsupported file type. Please upload a .txt or .docx file.")


def _parse_json_safely(text: str) -> dict:
    """Parse JSON from model output even if wrapped in fences or extra text."""
    cleaned = text.strip()
    cleaned = re.sub(r"^```(?:json)?\s*|\s*```$", "", cleaned, flags=re.IGNORECASE).strip()
    try:
        return json.loads(cleaned)
    except json.JSONDecodeError:
        match = re.search(r"\{.*\}", cleaned, flags=re.DOTALL)
        if not match:
            raise
        return json.loads(match.group(0))


def compute_total_marks(data: dict) -> int:
    return sum(
        int(item.get("marks", 1) or 1)
        for sec in data.get("sections", [])
        for item in sec.get("items", [])
    )


def generate_structured_content(
    raw_text: str,
    doc_type: str,
    title: str,
    subject: str,
    grade: str,
    num_questions: int = 10,
    institution: str = "",
    term_label: str = "",
    set_label: str = "",
    difficulty: str = "Standard",
    custom_instructions: str = "",
) -> dict:
    """Use Gemini to organize raw educational text into structured JSON."""
    api_key = os.getenv("GEMINI_API_KEY")
    if not api_key:
        raise ValueError(
            "GEMINI_API_KEY is not set. Add it to Streamlit Secrets or the app sidebar."
        )

    client = genai.Client(api_key=api_key)

    extra_notes = custom_instructions.strip() or "None"
    prompt = f"""
You are an expert curriculum designer and exam formatter serving schools, coaching centers, and private tutors.
Convert the following educational content into a structured JSON object for: {doc_type}.

Metadata:
- Institution/School: {institution or "Not specified"}
- Term/Exam: {term_label or "Not specified"}
- Set/Version: {set_label or "Not specified"}
- Title: {title}
- Subject: {subject}
- Grade/Level: {grade}
- Difficulty: {difficulty}
- Target number of questions/exercises: {num_questions}
- Custom Instructions from Client: {extra_notes}

Return ONLY valid JSON matching this exact schema (no markdown fences):
{{
  "institution": "{institution}",
  "term_label": "{term_label}",
  "set_label": "{set_label}",
  "title": "{title}",
  "subject": "{subject}",
  "grade": "{grade}",
  "difficulty": "{difficulty}",
  "instructions": "Clear instructions for students",
  "sections": [
    {{
      "section_title": "Section A: Title",
      "section_instructions": "Brief instruction",
      "items": [
        {{
          "number": 1,
          "type": "mcq | short_answer | fill_in_blank | grammar_exercise",
          "question": "Question text",
          "options": ["A) ...", "B) ...", "C) ...", "D) ..."],
          "marks": 1,
          "answer": "Correct answer or model answer",
          "explanation": "Brief explanation for the answer key"
        }}
      ]
    }}
  ],
  "workbook_intro": "Optional short lesson summary/notes (useful for Workbooks)"
}}

Guidelines:
- Honor Custom Instructions from Client and Difficulty strictly.
- If Set/Version is provided (e.g., Set B), vary phrasing and distractors while staying faithful to the source text.
- If doc_type is "MCQ Generator", make all items type "mcq" with 4 options (A, B, C, D).
- If doc_type is "Grammar Worksheet", include fill_in_blank, sentence correction, or grammar_exercise items.
- If doc_type is "Question Paper", mix Section A (MCQs) and Section B (Short Answer questions).
- If doc_type is "Workbook", include a helpful `workbook_intro` lesson summary plus multiple sections (Practice MCQs, Grammar/Fill-in-the-Blanks, and Short Answer Writing).
- Always populate `answer` and `explanation` for every item so the Answer Key can be generated separately.

Source Content:
{raw_text[:15000]}
"""

    response = client.models.generate_content(
        model="gemini-3.5-flash-lite",
        contents=prompt,
        config=types.GenerateContentConfig(
            response_mime_type="application/json",
            temperature=0.35,
        ),
    )

    data = _parse_json_safely(response.text or "")
    data.setdefault("institution", institution)
    data.setdefault("term_label", term_label)
    data.setdefault("set_label", set_label)
    data.setdefault("title", title)
    data.setdefault("subject", subject)
    data.setdefault("grade", grade)
    data.setdefault("difficulty", difficulty)
    return data


def _format_header_lines(data: dict, mode: str, duration: str) -> tuple[str, str]:
    title = data.get("title", "Educational Document")
    set_label = (data.get("set_label") or "").strip()
    if set_label:
        title = f"{title} ({set_label})"

    if mode == "answer_key":
        heading = f"{title} — ANSWER KEY"
    elif mode == "workbook":
        heading = f"{title} — STUDENT WORKBOOK"
    else:
        heading = title

    parts = []
    if (data.get("institution") or "").strip():
        parts.append(data["institution"].strip())
    if (data.get("term_label") or "").strip():
        parts.append(data["term_label"].strip())
        parts.append(f"Subject: {data.get('subject', '')}")
    parts.append(f"Grade: {data.get('grade', '')}")
    if (data.get("difficulty") or "").strip():
        parts.append(f"Level: {data['difficulty'].strip()}")
    if mode == "paper":
        parts.append(f"Time: {duration}")
        parts.append(f"Total Marks: {compute_total_marks(data)}")


    return heading, "  |  ".join(p for p in parts if p)


def build_docx_bytes(data: dict, mode: str = "paper", duration: str = "60 Mins") -> bytes:
    """mode: 'paper' (questions only), 'answer_key' (answers only), or 'workbook'."""
    doc = Document()

    for section in doc.sections:
        section.top_margin = Inches(0.75)
        section.bottom_margin = Inches(0.75)
        section.left_margin = Inches(0.8)
        section.right_margin = Inches(0.8)

    heading_text, meta_text = _format_header_lines(data, mode, duration)

    h = doc.add_heading(heading_text, level=1)
    h.alignment = WD_ALIGN_PARAGRAPH.CENTER

    meta_p = doc.add_paragraph()
    meta_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    meta_p.add_run(meta_text).bold = True

    if mode in ("paper", "workbook"):
        doc.add_paragraph(
            "Name: ______________________   Roll/ID: ___________   Date: ___________   Score: _____"
        )

    if data.get("instructions"):
        doc.add_paragraph(f"Instructions: {data['instructions']}")

    if mode == "workbook" and data.get("workbook_intro"):
        doc.add_heading("Lesson Overview", level=2)
        doc.add_paragraph(data["workbook_intro"])

    for sec in data.get("sections", []):
        doc.add_heading(sec.get("section_title", "Section"), level=2)
        if sec.get("section_instructions") and mode != "answer_key":
            p_inst = doc.add_paragraph()
            p_inst.add_run(sec["section_instructions"]).italic = True

        for item in sec.get("items", []):
            num = item.get("number", "")
            marks = item.get("marks", 1)
            q_p = doc.add_paragraph()
            run_q = q_p.add_run(f"{num}. {item.get('question', '')}")
            run_q.bold = True
            run_q.font.size = Pt(11)

            if mode != "answer_key":
                q_p.add_run(f"   [{marks} mark{'s' if marks != 1 else ''}]")
                for opt in item.get("options", []):
                    opt_p = doc.add_paragraph(opt)
                    opt_p.paragraph_format.left_indent = Inches(0.35)
                if item.get("type") in ("short_answer", "grammar_exercise") and not item.get("options"):
                    doc.add_paragraph(
                        "Answer: _________________________________________________________________"
                    )
                    if mode == "workbook":
                        doc.add_paragraph(
                            "________________________________________________________________________"
                        )
            else:
                ans_p = doc.add_paragraph()
                ans_p.paragraph_format.left_indent = Inches(0.3)
                r_ans = ans_p.add_run(f"Answer: {item.get('answer', '')}")
                r_ans.bold = True
                if item.get("explanation"):
                    exp_p = doc.add_paragraph(f"Explanation: {item['explanation']}")
                    exp_p.paragraph_format.left_indent = Inches(0.3)

    buf = io.BytesIO()
    doc.save(buf)
    buf.seek(0)
    return buf.getvalue()


def build_pdf_bytes(data: dict, mode: str = "paper", duration: str = "60 Mins") -> bytes:
    """Generate a print-ready A4 PDF using ReportLab."""
    buf = io.BytesIO()
    pdf = SimpleDocTemplate(
        buf,
        pagesize=A4,
        rightMargin=1.8 * cm,
        leftMargin=1.8 * cm,
        topMargin=1.8 * cm,
        bottomMargin=1.8 * cm,
    )

    styles = getSampleStyleSheet()
    title_style = ParagraphStyle(
        "DocTitle",
        parent=styles["Title"],
        fontSize=18,
        spaceAfter=6,
        textColor=colors.HexColor("#1a365d"),
    )
    meta_style = ParagraphStyle(
        "Meta",
        parent=styles["Normal"],
        fontSize=9.5,
        alignment=1,
        spaceAfter=10,
        textColor=colors.HexColor("#4a5568"),
    )
    sec_style = ParagraphStyle(
        "SectionHeader",
        parent=styles["Heading2"],
        fontSize=13,
        spaceBefore=12,
        spaceAfter=4,
        keepWithNext=True,
        textColor=colors.HexColor("#2b6cb0"),
    )
    q_style = ParagraphStyle(
        "Question",
        parent=styles["Normal"],
        fontSize=10.5,
        spaceBefore=6,
        spaceAfter=2,
        leading=14,
        keepWithNext=True,
    )
    opt_style = ParagraphStyle(
        "Option",
        parent=styles["Normal"],
        fontSize=10,
        leftIndent=18,
        spaceAfter=2,
        leading=13,
    )

    story = []
    heading_text, meta_text = _format_header_lines(data, mode, duration)

    story.append(Paragraph(heading_text, title_style))
    story.append(Paragraph(meta_text, meta_style))

    if mode in ("paper", "workbook"):
        info_table = Table(
            [["Name: _____________________", "Roll/ID: __________", "Date: _________", "Score: ____"]],
            colWidths=[6.2 * cm, 4.1 * cm, 3.9 * cm, 3.1 * cm],
        )
        info_table.setStyle(
            TableStyle([
                ("FONTNAME", (0, 0), (-1, -1), "Helvetica"),
                ("FONTSIZE", (0, 0), (-1, -1), 9),
                ("BOX", (0, 0), (-1, -1), 0.5, colors.grey),
                ("TOPPADDING", (0, 0), (-1, -1), 6),
                ("BOTTOMPADDING", (0, 0), (-1, -1), 6),
            ])
        )
        story.append(info_table)
        story.append(Spacer(1, 10))

    if data.get("instructions"):
        story.append(Paragraph(f"<b>Instructions:</b> {data['instructions']}", styles["Normal"]))
        story.append(Spacer(1, 8))

    if mode == "workbook" and data.get("workbook_intro"):
        story.append(Paragraph("Lesson Overview", sec_style))
        story.append(Paragraph(data["workbook_intro"], styles["Normal"]))
        story.append(Spacer(1, 8))

    for idx, sec in enumerate(data.get("sections", [])):
        if mode == "workbook" and idx > 0:
            story.append(PageBreak())

        story.append(Paragraph(sec.get("section_title", "Section"), sec_style))
        if sec.get("section_instructions") and mode != "answer_key":
            story.append(Paragraph(f"<i>{sec['section_instructions']}</i>", styles["Normal"]))
            story.append(Spacer(1, 4))

        for item in sec.get("items", []):
            num = item.get("number", "")
            marks = item.get("marks", 1)
            q_text = item.get("question", "")
            if mode != "answer_key":
                story.append(
                    Paragraph(
                        f"<b>{num}. {q_text}</b> &nbsp;<i>[{marks} mark{'s' if marks != 1 else ''}]</i>",
                        q_style,
                    )
                )
                for opt in item.get("options", []):
                    story.append(Paragraph(opt, opt_style))
                if item.get("type") in ("short_answer", "grammar_exercise") and not item.get("options"):
                    story.append(Spacer(1, 8))
                    story.append(Paragraph("_" * 78, opt_style))
                    if mode == "workbook":
                        story.append(Spacer(1, 6))
                        story.append(Paragraph("_" * 78, opt_style))
            else:
                story.append(Paragraph(f"<b>{num}. {q_text}</b>", q_style))
                story.append(
                    Paragraph(
                        f"<font color='#2f855a'><b>Answer:</b> {item.get('answer', '')}</font>",
                        opt_style,
                    )
                )
                if item.get("explanation"):
                    story.append(Paragraph(f"<i>Explanation:</i> {item['explanation']}", opt_style))

    pdf.build(story)
    buf.seek(0)
    return buf.getvalue()
