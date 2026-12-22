import streamlit as st
from pdf2docx import Converter
import fitz  # PyMuPDF
from docx import Document
from docx.shared import Pt, Inches
import tempfile
import os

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

def convert_clean_editable(pdf_path, docx_path, start_page=0, end_page=None):
    """Extracts text in natural reading order with clean Word formatting (no floating boxes)."""
    pdf = fitz.open(pdf_path)
    doc = Document()

    # Standardize page margins (0.75 in) for clean editing
    for section in doc.sections:
        section.top_margin = Inches(0.75)
        section.bottom_margin = Inches(0.75)
        section.left_margin = Inches(0.75)
        section.right_margin = Inches(0.75)

    # Set clean default font
    style = doc.styles["Normal"]
    style.font.name = "Calibri"
    style.font.size = Pt(11)

    total_pages = len(pdf)
    end_idx = min(end_page, total_pages) if end_page is not None else total_pages

    for page_num in range(start_page, end_idx):
        page = pdf[page_num]
        # Sort blocks top-to-bottom, left-to-right for proper alignment
        blocks = page.get_text("blocks")
        blocks.sort(key=lambda b: (round(b[1], 1), b[0]))

        for b in blocks:
            text = b[4].strip()
            if not text:
                continue
            # Clean internal hard line breaks inside the same paragraph
            lines = [line.strip() for line in text.splitlines() if line.strip()]
            cleaned_text = " ".join(lines)
            p = doc.add_paragraph(cleaned_text)
            p.paragraph_format.space_after = Pt(6)
            p.paragraph_format.line_spacing = 1.15

        if page_num < end_idx - 1:
            doc.add_page_break()

    pdf.close()
    doc.save(docx_path)


def convert_preserve_layout(pdf_path, docx_path, convert_all=True, start_page=0, end_page=None):
    """Uses tuned pdf2docx parameters to reduce misalignment and broken tables."""
    cv = Converter(pdf_path)
    # Tuned settings to prevent aggressive box/table splitting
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

    # Post-process: standardize margins so Word doesn't choke on weird PDF bounds
    doc = Document(docx_path)
    for section in doc.sections:
        section.top_margin = Inches(0.6)
        section.bottom_margin = Inches(0.6)
        section.left_margin = Inches(0.6)
        section.right_margin = Inches(0.6)
    doc.save(docx_path)


# Header
st.markdown("""
    <div class="flowdoc-header">
        <h1 class="brand-name">Flow<span class="brand-accent">Doc</span></h1>
    </div>
    <div class="subtitle">Turn static PDFs into clean, editable Word documents in seconds.</div>
""", unsafe_allow_html=True)

# File Uploader
uploaded_file = st.file_uploader(
    "Drop your PDF here",
    type=["pdf"],
    help="Works best with text-based PDFs."
)

if uploaded_file is not None:
    st.info(f"Loaded: **{uploaded_file.name}** ({uploaded_file.size / 1024:.1f} KB)")

    # Mode selector
    mode = st.radio(
        "Conversion Mode",
        [
            "Clean & Editable (Best for reformatting)",
            "Preserve Original Layout (Keeps tables & columns)"
        ],
        index=0,
        horizontal=True
    )

    # Optional page range controls
    with st.expander("Conversion Options"):
        convert_all = st.checkbox("Convert all pages", value=True)
        start_page, end_page = 0, None
        if not convert_all:
            col1, col2 = st.columns(2)
            with col1:
                start_page = st.number_input("Start Page (1-indexed)", min_value=1, value=1) - 1
            with col2:
                end_page = st.number_input("End Page", min_value=1, value=1)

    # Convert Action
    if st.button("Convert to Word"):
        with st.spinner("Converting with FlowDoc..."):
            pdf_path = None
            docx_path = None
            try:
                with tempfile.NamedTemporaryFile(delete=False, suffix=".pdf") as tmp_pdf:
                    tmp_pdf.write(uploaded_file.getvalue())
                    pdf_path = tmp_pdf.name

                docx_path = pdf_path.replace(".pdf", ".docx")

                if "Clean & Editable" in mode:
                    convert_clean_editable(
                        pdf_path,
                        docx_path,
                        start_page=0 if convert_all else int(start_page),
                        end_page=None if convert_all else int(end_page)
                    )
                else:
                    convert_preserve_layout(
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

# Footer
st.markdown(
    '<div class="footer-note">FlowDoc keeps your files temporary and deletes them right after conversion. '
    'Use Clean & Editable mode when you plan to reformat the document in Word.</div>',
    unsafe_allow_html=True
)
