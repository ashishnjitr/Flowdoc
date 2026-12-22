import streamlit as st
from pdf2docx import Converter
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

                cv = Converter(pdf_path)
                if convert_all:
                    cv.convert(docx_path)
                else:
                    cv.convert(docx_path, start=int(start_page), end=int(end_page))
                cv.close()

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
    'Best results come from standard text-based PDFs.</div>',
    unsafe_allow_html=True
)
