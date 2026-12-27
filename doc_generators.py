import io
import json
import os
import re
import time
from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Pt, Inches
from docx.enum.text import WD_ALIGN_PARAGRAPH
from google import genai
from google.genai import types
from google.genai.errors import APIError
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


GRAMMAR_TASK_TYPES = [
    "Gap filling (with or without clues)",
    "Changing sentences (transformation)",
    "Using connectors / linking words",
    "Using prepositions",
    "Identifying parts of speech",
    "Punctuation marks and capital letters",
    "Right forms of verbs",
    "Making sentences from a substitution table",
    "Adding tag questions to sentences",
    "Using modifiers",
]

WRITING_TASK_TYPES = [
    "Paragraph writing",
    "Formal letter / application or Email",
    "Informal letter or Email",
    "Dialogue writing",
    "Report writing",
    "Completing a story",
    "Composition / Essay writing",
]

_UNDERLINE_RE = re.compile(r"<u>([^<]+?)</u>", re.DOTALL | re.IGNORECASE)
_HTML_UNDERLINE_STRIP_RE = re.compile(r"</?u\b[^>]*>", re.IGNORECASE)
_MARKDOWN_BOLD_RE = re.compile(r"\*\*(.+?)\*\*", re.DOTALL)
_DOUBLE_UNDER_RE = re.compile(r"(?<!_)__(?!_)(.+?)(?<!_)__(?!_)", re.DOTALL)
_QUOTED_WORD_RE = re.compile(r"""(?:['"])([A-Za-z][A-Za-z'-]{0,30})(?:['"])""")
_STAR_WORD_RE = re.compile(r"(?<!\*)\*([A-Za-z][A-Za-z'-]{0,30})\*(?!\*)")
_ANY_U_OPEN_RE = re.compile(r"<u\b[^>]*>", re.IGNORECASE)
_ANY_U_CLOSE_RE = re.compile(r"</u\s*>", re.IGNORECASE)

_WRITING_KEYWORDS = (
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


def parse_marks_list(raw: str, count: int, default: int = 12) -> list[int]:
    """Parse comma-separated marks like '10, 12, 13, 15' into a list of length `count`."""
    parts = [p.strip() for p in (raw or "").split(",") if p.strip()]
    vals: list[int] = []
    for p in parts[:count]:
        try:
            vals.append(max(1, int(p)))
        except ValueError:
            vals.append(default)
    while len(vals) < count:
        vals.append(vals[-1] if vals else default)
    return vals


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
    total = 0
    for sec in data.get("sections", []):
        for item in sec.get("items", []):
            if "marks" in item and item["marks"] is not None:
                total += int(item["marks"])
            else:
                sub_count = int(item.get("sub_items", 1) or 1)
                sub_marks = int(item.get("marks_per_sub", 1) or 1)
                total += sub_count * sub_marks
    return total


def _is_writing_item(item: dict) -> bool:
    item_type = str(item.get("type", "")).lower().strip()
    if item_type == "writing_task":
        return True
    label = str(item.get("label", "")).lower()
    return any(k in label for k in _WRITING_KEYWORDS)


def _strip_underlines(text: str) -> str:
    return _HTML_UNDERLINE_STRIP_RE.sub("", str(text or ""))


def _sanitize_underline_tags(text: str) -> str:
    """Repair broken or nested <u> tags before DOCX/PDF export."""
    s = str(text or "")
    s = re.sub(r"<\s*/?\s*u\s*/\s*u\s*>", "", s, flags=re.IGNORECASE)
    s = re.sub(r"(?:<u\b[^>]*>\s*){2,}", "<u>", s, flags=re.IGNORECASE)
    s = re.sub(r"(?:\s*</u\s*>){2,}", "</u>", s, flags=re.IGNORECASE)
    s = re.sub(r"<u\b[^>]*>", "<u>", s, flags=re.IGNORECASE)
    s = re.sub(r"</u\s*>", "</u>", s, flags=re.IGNORECASE)

    fixed_lines = []
    for line in s.splitlines():
        opens = len(_ANY_U_OPEN_RE.findall(line))
        closes = len(_ANY_U_CLOSE_RE.findall(line))
        if opens > closes:
            line = line + ("</u>" * (opens - closes))
        elif closes > opens:
            diff = closes - opens
            for _ in range(diff):
                idx = line.lower().rfind("</u>")
                if idx != -1:
                    line = line[:idx] + line[idx + 4 :]
        fixed_lines.append(line)
    return "\n".join(fixed_lines)


def _normalize_markup_for_export(text: str) -> str:
    """Normalize underline and bold tags before DOCX/PDF rendering."""
    s = _sanitize_underline_tags(text)
    s = _DOUBLE_UNDER_RE.sub(
        lambda m: f"<u>{m.group(1)}</u>" if len(m.group(1).strip()) <= 40 else m.group(0),
        s,
    )
    return s


def _repair_parts_of_speech_underlines(item: dict) -> dict:
    """Ensure target words in parts-of-speech / underline questions are wrapped in <u>...</u>."""
    if _is_writing_item(item):
        note_l = str(item.get("note", "")).lower()
        if "underline" not in note_l:
            item["question"] = _strip_underlines(item.get("question", ""))
            item["answer"] = _strip_underlines(item.get("answer", ""))
            item["explanation"] = _strip_underlines(item.get("explanation", ""))
        return item

    type_or_label = " ".join(
        str(item.get(k, "")) for k in ("type", "label")
    ).lower()
    q_text = str(item.get("question", ""))
    q_lower = q_text.lower()

    is_pos_item = (
        "part" in type_or_label
        or "speech" in type_or_label
        or "underline" in type_or_label
        or "parts of speech" in q_lower
        or "part of speech" in q_lower
    )
    if not is_pos_item:
        return item

    if "<u>" in q_lower:
        return item

    ans_text = str(item.get("answer", ""))
    targets = re.findall(
        r"(?:[-–—:]\s*|\b(?:is|are)\s+(?:an?\s+)?(?:noun|pronoun|verb|adjective|adverb|preposition|conjunction|interjection)\s*[-–—:]\s*)([A-Za-z][A-Za-z'-]{0,30})",
        ans_text,
        flags=re.IGNORECASE,
    )

    lines = q_text.splitlines()
    repaired_lines = []
    for line in lines:
        new_line = line
        new_line = _STAR_WORD_RE.sub(r"<u>\1</u>", new_line)
        if "<u>" not in new_line.lower():
            new_line = _QUOTED_WORD_RE.sub(r"<u>\1</u>", new_line)

        if "<u>" not in new_line.lower() and targets:
            for t in targets:
                pat = re.compile(rf"(?<!\w)({re.escape(t)})(?!\w)", re.IGNORECASE)
                if pat.search(new_line):
                    new_line = pat.sub(r"<u>\1</u>", new_line, count=1)
                    break

        repaired_lines.append(new_line)

    item["question"] = "\n".join(repaired_lines)
    return item


def _set_docx_table_borders(table, color: str = "4A5568", sz: str = "6") -> None:
    """Force visible borders on every cell for Word, LibreOffice, and mobile viewers."""
    tblPr = table._tbl.tblPr
    borders = OxmlElement("w:tblBorders")
    for edge in ("top", "left", "bottom", "right", "insideH", "insideV"):
        el = OxmlElement(f"w:{edge}")
        el.set(qn("w:val"), "single")
        el.set(qn("w:sz"), sz)
        el.set(qn("w:space"), "0")
        el.set(qn("w:color"), color)
        borders.append(el)
    tblPr.append(borders)


def _fallback_substitution_table_from_answer(item: dict) -> dict | None:
    """Build a 3-column / 6-row substitution grid if Gemini omitted `substitution_table`."""
    blob = " ".join(
        str(item.get(k, "")) for k in ("type", "label", "question", "answer")
    ).lower()
    if "substitution" not in blob and item.get("type") != "substitution_table":
        return None

    headers = [
        "Column A (Subject)",
        "Column B (Verb / Auxiliary)",
        "Column C (Object / Extension)",
    ]
    ans_text = _strip_underlines(str(item.get("answer", "")).strip())
    sentences = [
        re.sub(r"^\([a-e0-9]+\)\s*", "", s).strip()
        for s in re.split(r"(?<=[.!?])\s+(?=\([a-e0-9]+\)|[A-Z])", ans_text)
        if s.strip()
    ][:5]

    rows = []
    for sent in sentences:
        words = sent.split()
        c1 = " ".join(words[:2]) if len(words) >= 2 else sent
        c2 = " ".join(words[2:4]) if len(words) >= 4 else ""
        c3 = " ".join(words[4:]) if len(words) > 4 else ""
        rows.append([c1, c2, c3])

    while len(rows) < 6:
        rows.append(["", "", ""])

    return {"headers": headers, "rows": rows}


def _normalize_substitution_table(item: dict) -> dict | None:
    """Return a clean 3-column (or N-column) grid with header + rows, stripping pipe text."""
    raw_tbl = item.get("substitution_table")
    headers, rows = [], []

    if isinstance(raw_tbl, dict):
        headers = [str(h).strip() for h in (raw_tbl.get("headers") or [])]
        rows = [
            [str(c).strip() for c in r]
            for r in (raw_tbl.get("rows") or [])
            if isinstance(r, list) and any(str(c).strip() for c in r)
        ]
    elif isinstance(raw_tbl, list) and raw_tbl:
        grid = [[str(c).strip() for c in r] for r in raw_tbl if isinstance(r, list)]
        if len(grid) >= 2:
            headers, rows = grid[0], grid[1:]

    if not headers or not rows:
        q_lines = [ln.strip() for ln in str(item.get("question", "")).splitlines() if "|" in ln]
        parsed = []
        for ln in q_lines:
            cells = [c.strip() for c in ln.strip("|").split("|")]
            if len(cells) >= 2 and not all(set(c) <= set("-: ") for c in cells):
                parsed.append(cells)
        if len(parsed) >= 2:
            headers, rows = parsed[0], parsed[1:]

    if not headers or not rows:
        return _fallback_substitution_table_from_answer(item)

    col_count = max(3, len(headers), max(len(r) for r in rows))
    headers = (headers + [f"Column {i + 1}" for i in range(col_count)])[:col_count]
    norm_rows = [(r + [""] * col_count)[:col_count] for r in rows]

    while len(norm_rows) < 6:
        norm_rows.append([""] * col_count)

    return {"headers": headers, "rows": norm_rows}


def _call_gemini_json(client: genai.Client, prompt: str, temperature: float = 0.35) -> dict:
    """Call Gemini with retry + fallback model for 429/503 spikes."""
    models_to_try = ["gemini-3.5-flash-lite", "gemini-2.5-flash"]
    last_err = None

    for model_name in models_to_try:
        for attempt in range(3):
            try:
                response = client.models.generate_content(
                    model=model_name,
                    contents=prompt,
                    config=types.GenerateContentConfig(
                        response_mime_type="application/json",
                        temperature=temperature,
                    ),
                )
                return _parse_json_safely(response.text or "")
            except APIError as e:
                last_err = e
                if e.code in (429, 503) and attempt < 2:
                    time.sleep(2 ** attempt)
                    continue
                break
            except Exception as e:
                last_err = e
                if attempt < 1:
                    time.sleep(1)
                    continue
                break

    raise last_err


def generate_single_section(
    raw_text: str,
    section_spec: dict,
    start_number: int,
    subject: str,
    grade: str,
    difficulty: str = "Standard",
    set_label: str = "",
    custom_instructions: str = "",
) -> dict:
    """Generate one section (A, B, C, or D) in its own API call."""
    api_key = os.getenv("GEMINI_API_KEY")
    if not api_key:
        raise ValueError(
            "GEMINI_API_KEY is not set. Add it to Streamlit Secrets or the app sidebar."
        )

    client = genai.Client(api_key=api_key)
    item_specs = section_spec.get("item_specs") or []

    if item_specs:
        spec_lines = []
        running_num = start_number
        for spec in item_specs:
            sub_n = int(spec.get("sub_items", 1))
            sub_m = int(spec.get("marks_per_sub", 1))
            total_m = sub_n * sub_m
            note = (spec.get("note") or "").strip()
            note_part = f" | Client instruction: {note}" if note else ""
            spec_lines.append(
                f"- Q{running_num}: {spec['label']} — {sub_n} sub-item(s) × {sub_m} mark(s) = {total_m} marks{note_part}"
            )
            running_num += 1
        tasks_text = "\n".join(spec_lines)
        expected_count = len(item_specs)
    else:
        tasks_list = section_spec.get("tasks") or []
        tasks_text = (
            "\n".join(f"- Item {start_number + i}: {t}" for i, t in enumerate(tasks_list))
            or f"Create {section_spec['num_items']} items."
        )
        expected_count = int(section_spec["num_items"])

    extra = custom_instructions.strip() or "None"
    source_block = (
        raw_text[:12000].strip()
        if raw_text.strip()
        else "No passage provided; create syllabus-aligned items."
    )

    prompt = f"""
You are an expert curriculum designer creating formal exam papers for schools, coaching centers, and tutors.
Generate ONLY valid JSON (no markdown fences) for this section:

- Section Title: {section_spec['title']}
- Questions to generate: {expected_count} (numbered {start_number} to {start_number + expected_count - 1})
- Subject: {subject} | Grade: {grade} | Difficulty: {difficulty} | Set: {set_label or "Set A"}
- Global Client Instructions: {extra}

Exact per-question specification (HONOR EVERY sub-item count, mark total, and client instruction):
{tasks_text}

Schema:
{{
  "section_title": "{section_spec['title']}",
  "section_instructions": "Clear student instruction",
  "items": [
    {{
      "number": {start_number},
      "type": "grammar_exercise | substitution_table | mcq | fill_in_blank | short_answer | writing_task",
      "sub_items": 10,
      "marks_per_sub": 1,
      "marks": 10,
      "question": "Full prompt with sub-items numbered/labeled on separate lines (e.g., (1)..(10) or (a)..(e))",
      "substitution_table": null,
      "options": [],
      "answer": "Answers matching every sub-item in order",
      "explanation": "Concise marking note or grammar rule"
    }}
  ]
}}

Formatting Rules:
- Generate EXACTLY {expected_count} items in `items`.
- Match `sub_items`, `marks_per_sub`, and `marks = sub_items * marks_per_sub` to the spec above.
- For UNDERLINED words/phrases in grammar items (e.g., parts of speech, modifiers, error correction), ALWAYS wrap ONLY the target words in `<u>like this</u>` inside `question` and `answer`.
- For **parts of speech** items, EVERY single sub-item (a)–(e) MUST contain `<u>target word</u>`. Example: `(a) The <u>swift</u> river flows past the town.`
- Do NOT put `<u>...</u>` tags in writing tasks (paragraphs, letters, emails, dialogues, reports, stories, essays).
- For **substitution tables**, set `"type": "substitution_table"` and populate `"substitution_table"` with **3 columns** and **6–7 rows** (1 header + 5 sentence rows + 1 extension row), and keep `question` as the short instruction (do NOT put pipe tables inside `question`).
- Follow any per-question client instruction strictly. Use clear British/international classroom English.

Source Content:
{source_block}
"""

    sec_data = _call_gemini_json(client, prompt, temperature=0.35)
    sec_data.setdefault("section_title", section_spec["title"])
    sec_data.setdefault("section_instructions", "")
    items = sec_data.get("items", [])

    for idx, item in enumerate(items):
        item["number"] = start_number + idx
        if idx < len(item_specs):
            spec = item_specs[idx]
            sub_n = int(spec.get("sub_items", 1))
            sub_m = int(spec.get("marks_per_sub", 1))
            item["sub_items"] = sub_n
            item["marks_per_sub"] = sub_m
            item["marks"] = sub_n * sub_m
            item["label"] = spec.get("label", "")
            item["note"] = spec.get("note", "")
        else:
            item["marks"] = int(item.get("marks") or section_spec.get("marks_per_item", 1))
        _repair_parts_of_speech_underlines(item)

    sec_data["items"] = items
    return sec_data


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
    section_specs: list[dict] | None = None,
    progress_callback=None,
    existing_sections: dict[int, dict] | None = None,
) -> dict:
    """Generate batched multi-section exam paper (with resume/retry) or single-call doc."""
    if section_specs:
        existing = existing_sections or {}
        merged_sections: list[dict] = []
        current_num = 1
        total_secs = len(section_specs)

        for idx, spec in enumerate(section_specs):
            if idx in existing:
                sec = existing[idx]
            else:
                if progress_callback:
                    progress_callback(idx / total_secs, f"Generating {spec['title']}...")
                sec = generate_single_section(
                    raw_text=raw_text,
                    section_spec=spec,
                    start_number=current_num,
                    subject=subject,
                    grade=grade,
                    difficulty=difficulty,
                    set_label=set_label,
                    custom_instructions=custom_instructions,
                )
                existing[idx] = sec

            items = sec.get("items", [])
            for i_item, item in enumerate(items):
                item["number"] = current_num + i_item
                _repair_parts_of_speech_underlines(item)
            merged_sections.append(sec)
            current_num += len(items) or int(spec.get("num_items", 1))

        if progress_callback:
            progress_callback(1.0, "All sections ready!")

        return {
            "institution": institution,
            "term_label": term_label,
            "set_label": set_label,
            "title": title,
            "subject": subject,
            "grade": grade,
            "difficulty": difficulty,
            "instructions": (
                "Answer all questions. Marks are indicated against each question. "
                "Write clearly and manage your time across all sections."
            ),
            "sections": merged_sections,
            "workbook_intro": "",
        }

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

Use `<u>...</u>` for underlined words and `substitution_table` for substitution tables when applicable.
Return ONLY valid JSON matching this schema (no markdown fences):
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
          "type": "mcq | short_answer | fill_in_blank | grammar_exercise | substitution_table",
          "question": "Question text",
          "substitution_table": null,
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

Source Content:
{raw_text[:15000]}
"""
    data = _call_gemini_json(client, prompt, temperature=0.35)
    data.setdefault("institution", institution)
    data.setdefault("term_label", term_label)
    data.setdefault("set_label", set_label)
    data.setdefault("title", title)
    data.setdefault("subject", subject)
    data.setdefault("grade", grade)
    data.setdefault("difficulty", difficulty)
    for sec in data.get("sections", []):
        for item in sec.get("items", []):
            _repair_parts_of_speech_underlines(item)
    return data


def build_header_lines(data: dict, mode: str, duration: str) -> dict:
    """Return structured centered header lines matching board/school exam style."""
    institution = (data.get("institution") or "").strip()
    term_label = (data.get("term_label") or "").strip()
    set_label = (data.get("set_label") or "").strip()
    subject = (data.get("subject") or data.get("title") or "Subject").strip()
    grade = (data.get("grade") or "").strip()
    difficulty = (data.get("difficulty") or "").strip()
    total_marks = compute_total_marks(data)

    exam_line = term_label
    if set_label:
        exam_line = f"{exam_line} ({set_label})" if exam_line else set_label
    if mode == "answer_key":
        exam_line = f"{exam_line} — Answer Key" if exam_line else "Answer Key"
    elif mode == "workbook":
        exam_line = f"{exam_line} — Student Workbook" if exam_line else "Student Workbook"

    subject_line = f"Subject: {subject}"
    if grade:
        subject_line = f"{subject_line}  ·  Grade: {grade}"

    meta_parts = []
    if mode == "paper":
        meta_parts.append(f"Total Marks: {total_marks}")
        if duration:
            meta_parts.append(f"Time: {duration}")
    elif difficulty:
        meta_parts.append(f"Level: {difficulty}")

    return {
        "institution": institution,
        "exam_line": exam_line,
        "subject_line": subject_line,
        "meta_line": "  ·  ".join(meta_parts),
    }


def _add_docx_runs_with_underline(
    paragraph,
    text: str,
    bold: bool = False,
    italic: bool = False,
    font_size: float | None = None,
) -> None:
    """Append text to a DOCX paragraph, rendering underlines and bold runs cleanly."""
    normalized = _normalize_markup_for_export(text)
    pos = 0
    for match in _UNDERLINE_RE.finditer(normalized):
        if match.start() > pos:
            plain = normalized[pos : match.start()]
            _add_docx_bold_runs(
                paragraph, plain, bold=bold, italic=italic, underline=False, font_size=font_size
            )
        underlined = match.group(1)
        _add_docx_bold_runs(
            paragraph, underlined, bold=bold, italic=italic, underline=True, font_size=font_size
        )
        pos = match.end()

    if pos < len(normalized):
        _add_docx_bold_runs(
            paragraph, normalized[pos:], bold=bold, italic=italic, underline=False, font_size=font_size
        )


def _add_docx_bold_runs(
    paragraph,
    text: str,
    bold: bool = False,
    italic: bool = False,
    underline: bool = False,
    font_size: float | None = None,
) -> None:
    pos = 0
    for match in _MARKDOWN_BOLD_RE.finditer(text):
        if match.start() > pos:
            r = paragraph.add_run(text[pos : match.start()])
            r.bold = bold
            r.italic = italic
            r.underline = underline
            if font_size:
                r.font.size = Pt(font_size)
        r_b = paragraph.add_run(match.group(1))
        r_b.bold = True
        r_b.italic = italic
        r_b.underline = underline
        if font_size:
            r_b.font.size = Pt(font_size)
        pos = match.end()

    if pos < len(text):
        r = paragraph.add_run(text[pos:])
        r.bold = bold
        r.italic = italic
        r.underline = underline
        if font_size:
            r.font.size = Pt(font_size)


def _add_docx_substitution_table(doc: Document, table_spec: dict) -> None:
    """Render a real Word table with explicit borders for substitution table questions."""
    headers = table_spec["headers"]
    rows = table_spec["rows"]
    tbl = doc.add_table(rows=1 + len(rows), cols=len(headers))
    tbl.autofit = False
    _set_docx_table_borders(tbl)

    for c_idx, h_text in enumerate(headers):
        cell_p = tbl.cell(0, c_idx).paragraphs[0]
        cell_p.paragraph_format.space_before = Pt(2)
        cell_p.paragraph_format.space_after = Pt(2)
        _add_docx_runs_with_underline(cell_p, h_text, bold=True, font_size=9.5)

    for r_idx, row in enumerate(rows):
        for c_idx, val in enumerate(row):
            cell_p = tbl.cell(r_idx + 1, c_idx).paragraphs[0]
            cell_p.paragraph_format.space_before = Pt(2)
            cell_p.paragraph_format.space_after = Pt(2)
            _add_docx_runs_with_underline(cell_p, val, font_size=9.5)

    doc.add_paragraph()


def build_docx_bytes(data: dict, mode: str = "paper", duration: str = "60 Mins") -> bytes:
    """mode: 'paper' (questions only), 'answer_key' (answers only), or 'workbook'."""
    doc = Document()

    for section in doc.sections:
        section.top_margin = Inches(0.7)
        section.bottom_margin = Inches(0.7)
        section.left_margin = Inches(0.75)
        section.right_margin = Inches(0.75)

    hdr = build_header_lines(data, mode, duration)

    if hdr["institution"]:
        p_inst = doc.add_paragraph()
        p_inst.alignment = WD_ALIGN_PARAGRAPH.CENTER
        r_inst = p_inst.add_run(hdr["institution"])
        r_inst.bold = True
        r_inst.font.size = Pt(16)
        p_inst.paragraph_format.space_after = Pt(2)

    if hdr["exam_line"]:
        p_exam = doc.add_paragraph()
        p_exam.alignment = WD_ALIGN_PARAGRAPH.CENTER
        r_exam = p_exam.add_run(hdr["exam_line"])
        r_exam.bold = True
        r_exam.font.size = Pt(12.5)
        p_exam.paragraph_format.space_after = Pt(2)

    p_subj = doc.add_paragraph()
    p_subj.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r_subj = p_subj.add_run(hdr["subject_line"])
    r_subj.bold = True
    r_subj.font.size = Pt(11)
    p_subj.paragraph_format.space_after = Pt(2)

    if hdr["meta_line"]:
        p_meta = doc.add_paragraph()
        p_meta.alignment = WD_ALIGN_PARAGRAPH.CENTER
        r_meta = p_meta.add_run(hdr["meta_line"])
        r_meta.bold = True
        r_meta.font.size = Pt(10.5)
        p_meta.paragraph_format.space_after = Pt(8)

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
            _add_docx_runs_with_underline(p_inst, sec["section_instructions"], italic=True)

        for item in sec.get("items", []):
            _repair_parts_of_speech_underlines(item)
            num = item.get("number", "")
            marks = item.get("marks", 1)
            is_writing = _is_writing_item(item)
            sub_tbl = _normalize_substitution_table(item)
            q_text = str(item.get("question", ""))
            lines = [ln for ln in q_text.splitlines() if not (sub_tbl and "|" in ln)]
            first_line = lines[0] if lines else ""

            q_p = doc.add_paragraph()
            _add_docx_runs_with_underline(q_p, f"{num}. {first_line}", bold=True, font_size=11)
            if mode != "answer_key":
                q_p.add_run(f"   [{marks} mark{'s' if marks != 1 else ''}]")
            if is_writing:
                q_p.paragraph_format.space_after = Pt(8)

            for extra_line in lines[1:]:
                if extra_line.strip():
                    ep = doc.add_paragraph()
                    ep.paragraph_format.left_indent = Inches(0.3)
                    _add_docx_runs_with_underline(ep, extra_line, font_size=10)

            if mode != "answer_key":
                if sub_tbl:
                    _add_docx_substitution_table(doc, sub_tbl)
                for opt in item.get("options", []):
                    opt_p = doc.add_paragraph()
                    opt_p.paragraph_format.left_indent = Inches(0.35)
                    _add_docx_runs_with_underline(opt_p, opt, font_size=10)
                if item.get("type") == "short_answer" and not item.get("options"):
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
                ans_p.add_run("Answer: ").bold = True
                _add_docx_runs_with_underline(ans_p, item.get("answer", ""), bold=True, font_size=10)
                if item.get("explanation"):
                    exp_p = doc.add_paragraph()
                    exp_p.paragraph_format.left_indent = Inches(0.3)
                    exp_p.add_run("Explanation: ").italic = True
                    _add_docx_runs_with_underline(exp_p, item["explanation"], font_size=9.5)

    buf = io.BytesIO()
    doc.save(buf)
    buf.seek(0)
    return buf.getvalue()


def _esc_pdf_with_underline(text: str) -> str:
    """Escape HTML for ReportLab while keeping underlines and bold formatting intact."""
    normalized = _sanitize_underline_tags(text)
    normalized = _normalize_markup_for_export(normalized)
    normalized = _MARKDOWN_BOLD_RE.sub(lambda m: f"<b>{m.group(1)}</b>", normalized)
    parts: list[str] = []
    pos = 0
    for match in _UNDERLINE_RE.finditer(normalized):
        if match.start() > pos:
            chunk = normalized[pos : match.start()]
            chunk = chunk.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")
            chunk = chunk.replace("&lt;b&gt;", "<b>").replace("&lt;/b&gt;", "</b>")
            parts.append(chunk)
        inner = match.group(1).replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")
        inner = inner.replace("&lt;b&gt;", "<b>").replace("&lt;/b&gt;", "</b>")
        parts.append(f"<u>{inner}</u>")
        pos = match.end()

    if pos < len(normalized):
        tail = normalized[pos:].replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")
        tail = tail.replace("&lt;b&gt;", "<b>").replace("&lt;/b&gt;", "</b>")
        parts.append(tail)

    return "".join(parts).replace("\n", "<br/>")


def build_pdf_bytes(data: dict, mode: str = "paper", duration: str = "60 Mins") -> bytes:
    """Generate a print-ready A4 PDF using ReportLab with tables and underlines."""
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
    inst_style = ParagraphStyle(
        "InstitutionTitle",
        parent=styles["Title"],
        fontSize=16.5,
        leading=21,
        spaceAfter=2,
        alignment=1,
        textColor=colors.HexColor("#1a365d"),
    )
    exam_style = ParagraphStyle(
        "ExamLine",
        parent=styles["Normal"],
        fontSize=12,
        leading=16,
        spaceAfter=2,
        alignment=1,
        textColor=colors.HexColor("#1a202c"),
    )
    subj_style = ParagraphStyle(
        "SubjectLine",
        parent=styles["Normal"],
        fontSize=10.5,
        leading=14,
        spaceAfter=2,
        alignment=1,
        textColor=colors.HexColor("#2d3748"),
    )
    meta_style = ParagraphStyle(
        "Meta",
        parent=styles["Normal"],
        fontSize=9.5,
        leading=14,
        alignment=1,
        spaceAfter=10,
        textColor=colors.HexColor("#2d3748"),
    )
    sec_style = ParagraphStyle(
        "SectionHeader",
        parent=styles["Heading2"],
        fontSize=12.5,
        spaceBefore=12,
        spaceAfter=4,
        keepWithNext=True,
        textColor=colors.HexColor("#2b6cb0"),
    )
    q_style = ParagraphStyle(
        "Question",
        parent=styles["Normal"],
        fontSize=10,
        spaceBefore=6,
        spaceAfter=2,
        leading=14,
    )
    opt_style = ParagraphStyle(
        "Option",
        parent=styles["Normal"],
        fontSize=9.5,
        leftIndent=16,
        spaceAfter=2,
        leading=13,
    )
    cell_style = ParagraphStyle(
        "Cell",
        parent=styles["Normal"],
        fontSize=8.5,
        leading=11,
    )

    story = []
    hdr = build_header_lines(data, mode, duration)

    if hdr["institution"]:
        story.append(Paragraph(f"<b>{_esc_pdf_with_underline(hdr['institution'])}</b>", inst_style))
    if hdr["exam_line"]:
        story.append(Paragraph(f"<b>{_esc_pdf_with_underline(hdr['exam_line'])}</b>", exam_style))
    story.append(Paragraph(f"<b>{_esc_pdf_with_underline(hdr['subject_line'])}</b>", subj_style))
    if hdr["meta_line"]:
        story.append(Paragraph(f"<b>{_esc_pdf_with_underline(hdr['meta_line'])}</b>", meta_style))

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
        story.append(
            Paragraph(f"<b>Instructions:</b> {_esc_pdf_with_underline(data['instructions'])}", styles["Normal"])
        )
        story.append(Spacer(1, 8))

    if mode == "workbook" and data.get("workbook_intro"):
        story.append(Paragraph("Lesson Overview", sec_style))
        story.append(Paragraph(_esc_pdf_with_underline(data["workbook_intro"]), styles["Normal"]))
        story.append(Spacer(1, 8))

    avail_width = A4[0] - (3.6 * cm)

    for idx, sec in enumerate(data.get("sections", [])):
        if mode == "workbook" and idx > 0:
            story.append(PageBreak())

        story.append(Paragraph(_esc_pdf_with_underline(sec.get("section_title", "Section")), sec_style))
        if sec.get("section_instructions") and mode != "answer_key":
            story.append(
                Paragraph(f"<i>{_esc_pdf_with_underline(sec['section_instructions'])}</i>", styles["Normal"])
            )
            story.append(Spacer(1, 4))

        for item in sec.get("items", []):
            _repair_parts_of_speech_underlines(item)
            num = item.get("number", "")
            marks = item.get("marks", 1)
            is_writing = _is_writing_item(item)
            sub_tbl = _normalize_substitution_table(item)
            q_raw = str(item.get("question", ""))
            if sub_tbl:
                q_raw = "\n".join(ln for ln in q_raw.splitlines() if "|" not in ln).strip()
            q_text = _esc_pdf_with_underline(q_raw)

            if mode != "answer_key":
                story.append(
                    Paragraph(
                        f"<b>{num}.</b> {q_text} &nbsp;<i>[{marks} mark{'s' if marks != 1 else ''}]</i>",
                        q_style,
                    )
                )
                if sub_tbl:
                    col_count = len(sub_tbl["headers"])
                    col_w = avail_width / max(1, col_count)
                    tbl_data = [
                        [Paragraph(f"<b>{_esc_pdf_with_underline(h)}</b>", cell_style) for h in sub_tbl["headers"]]
                    ]
                    for r in sub_tbl["rows"]:
                        tbl_data.append([Paragraph(_esc_pdf_with_underline(c), cell_style) for c in r])
                    pdf_tbl = Table(tbl_data, colWidths=[col_w] * col_count, repeatRows=1)
                    pdf_tbl.setStyle(
                        TableStyle([
                            ("GRID", (0, 0), (-1, -1), 0.6, colors.HexColor("#4a5568")),
                            ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#edf2f7")),
                            ("VALIGN", (0, 0), (-1, -1), "TOP"),
                            ("TOPPADDING", (0, 0), (-1, -1), 5),
                            ("BOTTOMPADDING", (0, 0), (-1, -1), 5),
                            ("LEFTPADDING", (0, 0), (-1, -1), 6),
                            ("RIGHTPADDING", (0, 0), (-1, -1), 6),
                        ])
                    )
                    story.append(Spacer(1, 4))
                    story.append(pdf_tbl)
                    story.append(Spacer(1, 6))

                for opt in item.get("options", []):
                    story.append(Paragraph(_esc_pdf_with_underline(opt), opt_style))
                if item.get("type") == "short_answer" and not item.get("options"):
                    story.append(Spacer(1, 6))
                    story.append(Paragraph("_" * 76, opt_style))
                elif is_writing:
                    story.append(Spacer(1, 10))
            else:
                story.append(Paragraph(f"<b>{num}.</b> {q_text}", q_style))
                story.append(
                    Paragraph(
                        f"<font color='#2f855a'><b>Answer:</b> {_esc_pdf_with_underline(item.get('answer', ''))}</font>",
                        opt_style,
                    )
                )
                if item.get("explanation"):
                    story.append(
                        Paragraph(
                            f"<i>Explanation:</i> {_esc_pdf_with_underline(item['explanation'])}",
                            opt_style,
                        )
                    )

    pdf.build(story)
    buf.seek(0)
    return buf.getvalue()
