import streamlit as st
from pdf2docx import Converter
import fitz  # PyMuPDF
from docx import Document
from docx.shared import Pt, Inches, RGBColor
from docx.enum.text import WD_TAB_ALIGNMENT
from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls
import tempfile
import os
import re

# Page configuration
st.set_page_config(
    page_title="FlowDoc | PDF to Word Converter",
    page_icon="🌊",
    layout="centered"
)

# Custom CSS for FlowDoc branding
st.markdown("""
    <style>
    .flowdoc-header {
        text-align: center;
        padding: 1rem 0 0.5rem 0;
    }
    .brand-name {
        color: #1D4ED8;
        font-size: 2.8rem;
        font-weight: 800;
        letter-spacing: -0.03em;
        margin: 0;
        line-height: 1.1;
    }
    .brand-accent {
        color: #0F172A;
    }
    .subtitle {
        text-align: center;
        color: #475569;
        font-size: 1.05rem;
        margin-top: 0.4rem;
        margin-bottom: 2rem;
    }
    .stButton > button {
        background-color: #1D4ED8;
        color: #FFFFFF;
        border: none;
        border-radius: 8px;
        padding: 0.65rem 1.5rem;
        font-weight: 600;
        font-size: 1rem;
        width: 100%;
        transition: background-color 0.2s ease;
    }
    .stButton > button:hover {
        background-color: #1E40AF;
        color: #FFFFFF;
    }
    .footer-note {
        text-align: center;
        color: #64748B;
        font-size: 0.85rem;
        margin-top: 2rem;
    }
    </style>
""", unsafe_allow_html=True)

# --- Word XML Helpers ---

def add_bottom_border(paragraph, color="1D4ED8", sz="6"):
    """Adds a clean bottom divider line under section headings."""
    pPr = paragraph._p.get_or_add_pPr()
    pBdr = parse_xml(
        f'<w:pBdr {nsdecls("w")}>'
        f'  <w:bottom w:val="single" w:sz="{sz}" w:space="2" w:color="{color}"/>'
        f'</w:pBdr>'
    )
    pPr.append(pBdr)

def remove_table_borders(table):
    """Makes a Word table borderless for clean 2-column alignment."""
    tblPr = table._tbl.tblPr
    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        '  <w:top w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
        '  <w:left w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
        '  <w:bottom w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
        '  <w:right w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
        '  <w:insideH w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
        '  <w:insideV w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
        '</w:tblBorders>'
    )
    tblPr.append(borders)

def add_right_aligned_line(doc, left_text, right_text, bold_left=False, font_size=10):
    """Places text on the left and date flush right using a Word tab stop."""
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(2)
    p.paragraph_format.space_after = Pt(2)
    p.paragraph_format.tab_stops.add_tab_stop(Inches(7.0), WD_TAB_ALIGNMENT.RIGHT)

    r_left = p.add_run(left_text)
    r_left.font.name = "Calibri"
    r_left.font.size = Pt(font_size)
    r_left.bold = bold_left

    p.add_run("\t")

    r_right = p.add_run(right_text)
    r_right.font.name = "Calibri"
    r_right.font.size = Pt(font_size)
    r_right.bold = bold_left
    return p

def count_docx_words(docx_path):
    """Counts all words in paragraphs and tables inside the generated DOCX."""
    doc = Document(docx_path)
    total = 0
    for p in doc.paragraphs:
        total += len(p.text.split())
    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                total += len(cell.text.split())
    return total

# --- Converter 1: Lossless Structured Resume Formatter ---

SECTION_HEADERS = {
    "summary", "professional summary", "executive summary",
    "core skills", "technical skills", "skills", "core competencies",
    "certifications", "licenses & certifications",
    "professional experience", "work experience", "experience", "employment history",
    "education", "academic background", "projects", "publications", "awards"
}

DATE_PATTERN = re.compile(
    r'((?:Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Sept|Oct|Nov|Dec)[a-z]*\.?\s+\d{4}\s*[-–—]\s*'
    r'(?:Present|Current|(?:Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Sept|Oct|Nov|Dec)[a-z]*\.?\s+\d{4})|\b(?:19|20)\d{2}\b)\s*$',
    re.IGNORECASE
)

def convert_structured_resume_lossless(pdf_path, docx_path, start_page=0, end_page=None):
    """Formats PDF content to match the reference DOCX while preserving 100% of extracted text."""
    pdf = fitz.open(pdf_path)
    doc = Document()

    for section in doc.sections:
        section.top_margin = Inches(0.6)
        section.bottom_margin = Inches(0.6)
        section.left_margin = Inches(0.75)
        section.right_margin = Inches(0.75)

    normal = doc.styles["Normal"]
    normal.font.name = "Calibri"
    normal.font.size = Pt(10)

    total_pages = len(pdf)
    end_idx = min(end_page, total_pages) if end_page is not None else total_pages

    # Extract every non-empty line in natural reading order
    raw_lines = []
    source_word_count = 0
    for page_num in range(start_page, end_idx):
        page = pdf[page_num]
        text = page.get_text("text", sort=True)
        for line in text.splitlines():
            cleaned = line.strip()
            if cleaned:
                raw_lines.append(cleaned)
                source_word_count += len(cleaned.split())
    pdf.close()

    current_section = None
    skills_table = None
    is_first_line = True

    for line in raw_lines:
        lower = line.lower().rstrip(":").strip()

        # 1. Candidate Name (First non-empty line)
        if is_first_line:
            p = doc.add_paragraph()
            p.paragraph_format.space_after = Pt(6)
            r = p.add_run(line)
            r.font.name = "Calibri"
            r.font.size = Pt(18)
            r.bold = True
            r.font.color.rgb = RGBColor(0x0F, 0x17, 0x2A)
            is_first_line = False
            continue

        # 2. Section Heading Detection
        if lower in SECTION_HEADERS:
            current_section = lower
            skills_table = None
            p = doc.add_paragraph()
            p.paragraph_format.space_before = Pt(10)
            p.paragraph_format.space_after = Pt(4)
            r = p.add_run(line)
            r.font.name = "Calibri"
            r.font.size = Pt(12)
            r.bold = True
            r.font.color.rgb = RGBColor(0x1D, 0x4E, 0xD8)
            add_bottom_border(p, color="1D4ED8", sz="6")
            continue

        # 3. Core Skills -> Borderless 2-Column Table (with safe fallback so no line is dropped)
        if current_section in {"core skills", "technical skills", "skills", "core competencies"}:
            parts = re.split(r'\t+|\s{2,}|:\s*', line, maxsplit=1)
            if len(parts) == 2 and parts[0].strip() and parts[1].strip():
                if skills_table is None:
                    skills_table = doc.add_table(rows=0, cols=2)
                    skills_table.autofit = False
                    remove_table_borders(skills_table)

                row = skills_table.add_row()
                c0, c1 = row.cells[0], row.cells[1]
                c0.width = Inches(1.6)
                c1.width = Inches(5.4)

                p0 = c0.paragraphs[0]
                p0.paragraph_format.space_after = Pt(2)
                r0 = p0.add_run(parts[0].strip())
                r0.bold = True
                r0.font.name = "Calibri"
                r0.font.size = Pt(9.5)

                p1 = c1.paragraphs[0]
                p1.paragraph_format.space_after = Pt(2)
                r1 = p1.add_run(parts[1].strip())
                r1.font.name = "Calibri"
                r1.font.size = Pt(9.5)
                continue
            else:
                # Fallback: keep the full line intact as a normal paragraph
                p = doc.add_paragraph(line)
                p.paragraph_format.space_after = Pt(2)
                continue

        # 4. Education & Experience lines with Right-Aligned Dates
        date_match = DATE_PATTERN.search(line)
        if date_match and current_section in {
            "professional experience", "work experience", "experience",
            "employment history", "education", "academic background"
        }:
            date_str = date_match.group(1).strip()
            left_str = line[:date_match.start()].strip()
            if left_str:
                is_edu = current_section in {"education", "academic background"}
                add_right_aligned_line(
                    doc, left_str, date_str,
                    bold_left=is_edu,
                    font_size=10
                )
                continue

        # 5. Bullet Points (preserve full text; only strip leading bullet marker for Word list style)
        if line.startswith(("•", "-", "▪", "◦", "* ")):
            clean_bullet = line[1:].strip() if len(line) > 1 else line
            p = doc.add_paragraph(clean_bullet, style="List Bullet")
            p.paragraph_format.space_after = Pt(2.5)
            p.paragraph_format.line_spacing = 1.12
            continue

        # 6. Default: keep every other line verbatim
        p = doc.add_paragraph()
        p.paragraph_format.space_before = Pt(3 if current_section and "experience" in current_section else 1)
        p.paragraph_format.space_after = Pt(2)
        p.paragraph_format.line_spacing = 1.12
        r = p.add_run(line)
        r.font.name = "Calibri"
        r.font.size = Pt(10)
        if current_section in {"professional experience", "work experience", "experience"} and len(line.split()) <= 10:
            r.bold = True

    doc.save(docx_path)
    output_word_count = count_docx_words(docx_path)
    return source_word_count, output_word_count

# --- Converter 2: General Layout Preserve (Tuned pdf2docx) ---

def convert_preserve_layout(pdf_path, docx_path, convert_all=True, start_page=0, end_page=None):
    pdf = fitz.open(pdf_path)
    total_pages = len(pdf)
    s_idx = 0 if convert_all else int(start_page)
    e_idx = total_pages if convert_all else min(int(end_page), total_pages)
    source_word_count = sum(len(pdf[i].get_text("text").split()) for i in range(s_idx, e_idx))
    pdf.close()

    cv = Converter(pdf_path)
    settings = {
        "connected_border_tolerance": 0.5,
        "line_overlap_threshold": 0.9,
        "line_break_width_ratio": 0.5,
        "line_separate_threshold": 5.0,
        "new_paragraph_free_space_ratio": 0.85,
        "multi_processing": False,
    }
    if convert_all:
        cv.convert(docx_path, **settings)
    else:
        cv.convert(docx_path, start=int(start_page), end=int(end_page), **settings)
    cv.close()

    doc = Document(docx_path)
    for section in doc.sections:
        section.top_margin = Inches(0.6)
        section.bottom_margin = Inches(0.6)
        section.left_margin = Inches(0.6)
        section.right_margin = Inches(0.6)
    doc.save(docx_path)

    output_word_count = count_docx_words(docx_path)
    return source_word_count, output_word_count

# --- Streamlit UI ---

st.markdown("""
    <div class="flowdoc-header">
        <h1 class="brand-name">Flow<span class="brand-accent">Doc</span></h1>
    </div>
    <div class="subtitle">Turn static PDFs into clean, properly aligned Word documents with zero content loss.</div>
""", unsafe_allow_html=True)

uploaded_file = st.file_uploader(
    "Drop your PDF here",
    type=["pdf"],
    help="Works best with text-based PDFs."
)

if uploaded_file is not None:
    st.info(f"Loaded: **{uploaded_file.name}** ({uploaded_file.size / 1024:.1f} KB)")

    mode = st.radio(
        "Conversion Mode",
        [
            "Structured Resume Format (Clean tables, right-aligned dates, bullets)",
            "Preserve Original Layout (General PDFs)"
        ],
        index=0
    )

    with st.expander("Conversion Options"):
        convert_all = st.checkbox("Convert all pages", value=True)
        start_page, end_page = 0, None
        if not convert_all:
            col1, col2 = st.columns(2)
            with col1:
                start_page = st.number_input("Start Page (1-indexed)", min_value=1, value=1) - 1
            with col2:
                end_page = st.number_input("End Page", min_value=1, value=1)

    if st.button("Convert to Word"):
        with st.spinner("Converting with FlowDoc..."):
            pdf_path = None
            docx_path = None
            try:
                with tempfile.NamedTemporaryFile(delete=False, suffix=".pdf") as tmp_pdf:
                    tmp_pdf.write(uploaded_file.getvalue())
                    pdf_path = tmp_pdf.name

                docx_path = pdf_path.replace(".pdf", ".docx")

                if "Structured Resume Format" in mode:
                    src_words, out_words = convert_structured_resume_lossless(
                        pdf_path,
                        docx_path,
                        start_page=0 if convert_all else int(start_page),
                        end_page=None if convert_all else int(end_page)
                    )
                else:
                    src_words, out_words = convert_preserve_layout(
                        pdf_path,
                        docx_path,
                        convert_all=convert_all,
                        start_page=start_page,
                        end_page=end_page
                    )

                with open(docx_path, "rb") as f:
                    docx_bytes = f.read()

                output_filename = os.path.splitext(uploaded_file.name)[0] + ".docx"

                st.success("Your Word document is ready.")
                st.caption(f"Content check: **{src_words} words** read from PDF → **{out_words} words** written to DOCX.")
                st.download_button(
                    label="Download DOCX",
                    data=docx_bytes,
                    file_name=output_filename,
                    mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                    use_container_width=True
                )

            except Exception as e:
                st.error(f"Conversion failed: {e}")

            finally:
                if pdf_path and os.path.exists(pdf_path):
                    os.remove(pdf_path)
                if docx_path and os.path.exists(docx_path):
                    os.remove(docx_path)

st.markdown(
    '<div class="footer-note">FlowDoc keeps your files temporary and deletes them right after conversion.</div>',
    unsafe_allow_html=True
)
