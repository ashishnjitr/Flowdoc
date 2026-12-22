import streamlit as st
from pdf2docx import Converter
import fitz  # PyMuPDF
from docx import Document
from docx.shared import Pt, Inches, RGBColor
from docx.enum.text import WD_TAB_ALIGNMENT
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import qn, nsdecls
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

# --- Word XML Helpers for Crisp Formatting ---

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
    """Makes a Word table completely borderless for clean 2-column alignment."""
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

def add_right_aligned_line(doc, left_text, right_text, bold_left=False, font_size=10, color_hex=None):
    """Creates a single line with text on the left and date flush right using a Word tab stop."""
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(2)
    p.paragraph_format.space_after = Pt(2)
    p.paragraph_format.tab_stops.add_tab_stop(Inches(7.0), WD_TAB_ALIGNMENT.RIGHT)

    r_left = p.add_run(left_text)
    r_left.font.name = "Calibri"
    r_left.font.size = Pt(font_size)
    r_left.bold = bold_left
    if color_hex:
        r_left.font.color.rgb = RGBColor.from_string(color_hex)

    p.add_run("\t")

    r_right = p.add_run(right_text)
    r_right.font.name = "Calibri"
    r_right.font.size = Pt(font_size)
    r_right.bold = bold_left
    if color_hex:
        r_right.font.color.rgb = RGBColor.from_string(color_hex)
    return p

# --- Converter 1: Client Resume / Structured Formatter (Matches Your Sample) ---

SECTION_HEADERS = {
    "summary", "professional summary", "executive summary",
    "core skills", "technical skills", "skills", "core competencies",
    "certifications", "licenses & certifications",
    "professional experience", "work experience", "experience", "employment history",
    "education", "academic background"
}

DATE_PATTERN = re.compile(
    r'((?:Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Sept|Oct|Nov|Dec)[a-z]*\s+\d{4}\s*[-–—]\s*'
    r'(?:Present|Current|(?:Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Sept|Oct|Nov|Dec)[a-z]*\s+\d{4})|\b\d{4}\b)\s*$',
    re.IGNORECASE
)

def convert_structured_resume(pdf_path, docx_path, start_page=0, end_page=None):
    """Formats PDF content to match the clean, borderless layout of your reference DOCX."""
    pdf = fitz.open(pdf_path)
    doc = Document()

    # 0.75-inch margins give 7.0 inches of usable width (matches US Letter neatly)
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

    # Extract raw lines in reading order
    raw_lines = []
    for page_num in range(start_page, end_idx):
        page = pdf[page_num]
        text = page.get_text("text")
        for line in text.splitlines():
            cleaned = line.strip()
            if cleaned:
                raw_lines.append(cleaned)
    pdf.close()

    current_section = None
    skills_table = None
    is_first_line = True

    for line in raw_lines:
        lower = line.lower().rstrip(":")

        # 1. Candidate Name (First line)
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
            r
