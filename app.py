import csv
import io
import os
import subprocess
import tempfile
import streamlit as st
from pypdf import PdfReader, PdfWriter
from pdf2docx import Converter
import pdfplumber
from openpyxl import Workbook
from pptx import Presentation
from pptx.util import Pt
from docx import Document
from docx.shared import Mm
from google import genai

# --- Page Config ---
st.set_page_config(
    page_title="PDF Studio & AI Converter",
    page_icon="📄",
    layout="wide"
)

st.title("📄 PDF Studio & AI Converter")
st.caption("PDF ↔ Word (A4) • PDF → Excel • PDF → PPT • Page-by-Page PDF Bundler")

# --- Sidebar: Gemini Free API Key ---
st.sidebar.header("⚙️ Configuration")
api_key = st.sidebar.text_input("Gemini API Key (Free Tier)", type="password")
st.sidebar.info("Get a free key at [Google AI Studio](https://aistudio.google.com).")

MAX_FILE_SIZE_MB = 10  # Safely handles ~5 MB files

def check_file_size(uploaded_file) -> bool:
    if uploaded_file.size > MAX_FILE_SIZE_MB * 1024 * 1024:
        st.error(f"File exceeds {MAX_FILE_SIZE_MB} MB limit. Please upload a smaller file.")
        return False
    return True

def get_gemini_client():
    if not api_key:
        st.error("Please enter your Gemini API Key in the sidebar for AI-powered conversions.")
        return None
    return genai.Client(api_key=api_key)

# --- Main Tabs ---
tab1, tab2, tab3, tab4, tab5 = st.tabs([
    "PDF → Word",
    "PDF → Excel",
    "PDF → PPT (AI)",
    "Word → PDF (A4)",
    "PDF Page Bundler"
])

# ---------------------------------------------------------
# 1. PDF TO WORD (3 Reliable Modes — No XML Corruption)
# ---------------------------------------------------------
with tab1:
    st.subheader("Convert PDF to Word (.docx)")
    uploaded_pdf = st.file_uploader("Upload PDF (approx. 5 MB)", type=["pdf"], key="pdf2word")
    
    conv_mode = st.radio(
        "Conversion Method:",
        [
            "Clean Text & Tables (Recommended - Always Opens in Word)",
            "Gemini AI (Best for Scanned / Hindi / Complex PDFs)",
            "Layout Mode (pdf2docx - May fail on some PDFs)"
        ],
        key="word_conv_mode"
    )

    if uploaded_pdf and check_file_size(uploaded_pdf):
        if st.button("Convert to Word", key="btn_pdf2word"):
            with st.spinner("Converting PDF to Word..."):
                try:
                    with tempfile.TemporaryDirectory() as tmpdir:
                        pdf_path = os.path.join(tmpdir, "input.pdf")
                        out_docx_path = os.path.join(tmpdir, "output.docx")

                        with open(pdf_path, "wb") as f:
                            f.write(uploaded_pdf.getvalue())

                        # --- Method 1: Clean Text & Tables (pdfplumber + python-docx) ---
                        if conv_mode.startswith("Clean Text"):
                            doc = Document()
                            with pdfplumber.open(pdf_path) as pdf:
                                for i, page in enumerate(pdf.pages):
                                    if i > 0:
                                        doc.add_page_break()
                                    text = page.extract_text()
                                    if text:
                                        for line in text.split("\n"):
                                            doc.add_paragraph(line)
                                    tables = page.extract_tables()
                                    for table_data in tables:
                                        if table_data and len(table_data) > 0:
                                            cols = max(len(r) for r in table_data)
                                            table = doc.add_table(rows=len(table_data), cols=cols)
                                            table.style = "Table Grid"
                                            for r_idx, row in enumerate(table_data):
                                                for c_idx, cell in enumerate(row):
                                                    if c_idx < cols:
                                                        table.cell(r_idx, c_idx).text = str(cell or "")
                            doc.save(out_docx_path)

                        # --- Method 2: Gemini AI ---
                        elif conv_mode.startswith("Gemini AI"):
                            client = get_gemini_client()
                            if not client:
                                st.stop()
                            uploaded_file = client.files.upload(file=pdf_path)
                            prompt = (
                                "Extract all text from this PDF accurately, preserving headings, "
                                "paragraphs, and line breaks. Output plain clean text only."
                            )
                            response = client.models.generate_content(
                                model="gemini-2.5-flash",
                                contents=[uploaded_file, prompt]
                            )
                            doc = Document()
                            for line in response.text.split("\n"):
                                doc.add_paragraph(line)
                            doc.save(out_docx_path)

                        # --- Method 3: pdf2docx ---
                        else:
                            cv = Converter(pdf_path)
                            cv.convert(out_docx_path, multi_processing=False)
                            cv.close()

                        with open(out_docx_path, "rb") as f:
                            st.session_state["word_bytes"] = f.read()
                            st.session_state["word_name"] = f"{os.path.splitext(uploaded_pdf.name)[0]}.docx"

                    st.success("Conversion complete!")
                except Exception as e:
                    st.error(f"Conversion failed: {e}")

    if "word_bytes" in st.session_state:
        st.download_button(
            label="⬇️ Download Word File (.docx)",
            data=st.session_state["word_bytes"],
            file_name=st.session_state["word_name"],
            mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document"
        )
# ---------------------------------------------------------
# 2. PDF TO EXCEL (~5 MB)
# ---------------------------------------------------------
with tab2:
    st.subheader("Convert PDF to Excel (.xlsx)")
    uploaded_pdf_xl = st.file_uploader("Upload PDF (approx. 5 MB)", type=["pdf"], key="pdf2xl")
    use_ai_xl = st.checkbox("Use Gemini AI (recommended for scanned or messy tables)", value=True)

    if uploaded_pdf_xl and check_file_size(uploaded_pdf_xl):
        if st.button("Convert to Excel", key="btn_pdf2xl"):
            with st.spinner("Extracting tables..."):
                tmp_pdf_path = None
                try:
                    wb = Workbook()
                    ws = wb.active
                    ws.title = "Extracted Data"

                    with tempfile.NamedTemporaryFile(delete=False, suffix=".pdf") as tmp_pdf:
                        tmp_pdf.write(uploaded_pdf_xl.getvalue())
                        tmp_pdf_path = tmp_pdf.name

                    if not use_ai_xl:
                        with pdfplumber.open(tmp_pdf_path) as pdf:
                            for page in pdf.pages:
                                tables = page.extract_tables()
                                for table in tables:
                                    for row in table:
                                        ws.append([cell if cell is not None else "" for cell in row])
                                    ws.append([])
                    else:
                        client = get_gemini_client()
                        if not client:
                            st.stop()
                        uploaded_file = client.files.upload(file=tmp_pdf_path)
                        prompt = (
                            "Extract all tables and structured data from this PDF into pure CSV format. "
                            "Use commas as delimiters, quote fields that contain commas, and output ONLY raw CSV rows "
                            "without markdown code blocks."
                        )
                        response = client.models.generate_content(
                            model="gemini-2.5-flash",
                            contents=[uploaded_file, prompt]
                        )
                        csv_text = response.text.strip().replace("```csv", "").replace("```", "").strip()
                        reader = csv.reader(io.StringIO(csv_text))
                        for row in reader:
                            if any(cell.strip() for cell in row):
                                ws.append([cell.strip() for cell in row])

                    out = io.BytesIO()
                    wb.save(out)
                    st.session_state["excel_bytes"] = out.getvalue()
                    st.session_state["excel_name"] = f"{os.path.splitext(uploaded_pdf_xl.name)[0]}.xlsx"
                    st.success("Excel file ready!")
                except Exception as e:
                    st.error(f"Excel conversion failed: {e}")
                finally:
                    if tmp_pdf_path and os.path.exists(tmp_pdf_path):
                        os.remove(tmp_pdf_path)

    if "excel_bytes" in st.session_state:
        st.download_button(
            label="⬇️ Download Excel File (.xlsx)",
            data=st.session_state["excel_bytes"],
            file_name=st.session_state["excel_name"],
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        )

# ---------------------------------------------------------
# 3. PDF TO PPT (~5 MB, AI-Generated Slides)
# ---------------------------------------------------------
with tab3:
    st.subheader("Convert PDF to PowerPoint (.pptx)")
    uploaded_pdf_ppt = st.file_uploader("Upload PDF (approx. 5 MB)", type=["pdf"], key="pdf2ppt")

    if uploaded_pdf_ppt and check_file_size(uploaded_pdf_ppt):
        if st.button("Generate PowerPoint", key="btn_pdf2ppt"):
            client = get_gemini_client()
            if client:
                with st.spinner("Analyzing PDF with Gemini and building slides..."):
                    tmp_pdf_path = None
                    try:
                        with tempfile.NamedTemporaryFile(delete=False, suffix=".pdf") as tmp_pdf:
                            tmp_pdf.write(uploaded_pdf_ppt.getvalue())
                            tmp_pdf_path = tmp_pdf.name

                        uploaded_file = client.files.upload(file=tmp_pdf_path)
                        prompt = (
                            "Create a slide-by-slide presentation outline from this PDF. "
                            "Format every slide strictly as:\n"
                            "SLIDE: <Slide Title>\n"
                            "- <Bullet point 1>\n"
                            "- <Bullet point 2>\n"
                            "Keep bullets concise and clear."
                        )
                        response = client.models.generate_content(
                            model="gemini-2.5-flash",
                            contents=[uploaded_file, prompt]
                        )

                        prs = Presentation()
                        slides_raw = response.text.split("SLIDE:")
                        for block in slides_raw:
                            lines = [l.strip() for l in block.strip().split("\n") if l.strip()]
                            if not lines:
                                continue
                            title_text = lines[0]
                            bullets = [l.lstrip("-* ").strip() for l in lines[1:]]

                            slide = prs.slides.add_slide(prs.slide_layouts[1])
                            slide.shapes.title.text = title_text
                            tf = slide.placeholders[1].text_frame
                            tf.clear()
                            for b in bullets:
                                p = tf.add_paragraph()
                                p.text = b
                                p.font.size = Pt(18)

                        out = io.BytesIO()
                        prs.save(out)
                        st.session_state["ppt_bytes"] = out.getvalue()
                        st.session_state["ppt_name"] = f"{os.path.splitext(uploaded_pdf_ppt.name)[0]}.pptx"
                        st.success("Presentation generated!")
                    except Exception as e:
                        st.error(f"PPT generation failed: {e}")
                    finally:
                        if tmp_pdf_path and os.path.exists(tmp_pdf_path):
                            os.remove(tmp_pdf_path)

    if "ppt_bytes" in st.session_state:
        st.download_button(
            label="⬇️ Download PowerPoint (.pptx)",
            data=st.session_state["ppt_bytes"],
            file_name=st.session_state["ppt_name"],
            mime="application/vnd.openxmlformats-officedocument.presentationml.presentation"
        )

# ---------------------------------------------------------
# 4. WORD TO PDF (ENFORCED A4 SIZE: 210mm x 297mm)
# ---------------------------------------------------------
with tab4:
    st.subheader("Word (.docx) to PDF (A4 Size)")
    uploaded_docx = st.file_uploader("Upload Word Document", type=["docx"], key="word2pdf")

    if uploaded_docx and check_file_size(uploaded_docx):
        if st.button("Convert to A4 PDF", key="btn_word2pdf"):
            with st.spinner("Setting A4 dimensions and converting to PDF..."):
                try:
                    with tempfile.TemporaryDirectory() as tmpdir:
                        in_path = os.path.join(tmpdir, "input.docx")
                        a4_path = os.path.join(tmpdir, "input_a4.docx")
                        with open(in_path, "wb") as f:
                            f.write(uploaded_docx.getvalue())

                        # Enforce A4 size (210mm × 297mm)
                        doc = Document(in_path)
                        for section in doc.sections:
                            section.page_height = Mm(297)
                            section.page_width = Mm(210)
                        doc.save(a4_path)

                        subprocess.run(
                            ["libreoffice", "--headless", "--convert-to", "pdf", "--outdir", tmpdir, a4_path],
                            capture_output=True, text=True
                        )
                        pdf_out = os.path.join(tmpdir, "input_a4.pdf")
                        if os.path.exists(pdf_out):
                            with open(pdf_out, "rb") as f:
                                st.session_state["a4_pdf_bytes"] = f.read()
                                st.session_state["a4_pdf_name"] = f"{os.path.splitext(uploaded_docx.name)[0]}_A4.pdf"
                            st.success("A4 PDF created!")
                        else:
                            st.error("LibreOffice is required on the server to convert Word to PDF.")
                except Exception as e:
                    st.error(f"Word to PDF failed: {e}")

    if "a4_pdf_bytes" in st.session_state:
        st.download_button(
            label="⬇️ Download A4 PDF",
            data=st.session_state["a4_pdf_bytes"],
            file_name=st.session_state["a4_pdf_name"],
            mime="application/pdf"
        )

# ---------------------------------------------------------
# 5. PAGE-BY-PAGE PDF BUNDLER
# ---------------------------------------------------------
with tab5:
    st.subheader("Bundle PDFs Page by Page")
    st.write("Upload one or more PDFs, choose the exact pages you want from each, and merge them into one bundle.")
    bundle_files = st.file_uploader("Upload PDFs", type=["pdf"], accept_multiple_files=True, key="bundler")

    if bundle_files:
        selected_pages = []
        for idx, file in enumerate(bundle_files):
            reader = PdfReader(io.BytesIO(file.getvalue()))
            st.markdown(f"**{file.name}** — {len(reader.pages)} pages")
            pages_to_include = st.multiselect(
                f"Select pages from {file.name} (in order):",
                options=list(range(1, len(reader.pages) + 1)),
                default=list(range(1, len(reader.pages) + 1)),
                key=f"pages_{idx}"
            )
            for p_num in pages_to_include:
                selected_pages.append((reader, p_num - 1))

        if selected_pages and st.button("Create PDF Bundle", key="btn_bundle"):
            try:
                writer = PdfWriter()
                for reader, p_idx in selected_pages:
                    writer.add_page(reader.pages[p_idx])

                out = io.BytesIO()
                writer.write(out)
                st.session_state["bundle_bytes"] = out.getvalue()
                st.success(f"Bundled {len(selected_pages)} pages successfully!")
            except Exception as e:
                st.error(f"Bundling failed: {e}")

    if "bundle_bytes" in st.session_state:
        st.download_button(
            label="⬇️ Download Bundled PDF",
            data=st.session_state["bundle_bytes"],
            file_name="bundled_document.pdf",
            mime="application/pdf"
        )
