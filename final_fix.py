import streamlit as st
import pandas as pd
import requests
import json
from io import BytesIO
import zipfile
import logging
import sys
import re
from datetime import date
import os

try:
    from reportlab.platypus import SimpleDocTemplate, Table, TableStyle, Paragraph, Spacer, KeepTogether, ListFlowable, ListItem, PageBreak
    from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
    from reportlab.lib.units import inch
    from reportlab.lib import colors
    from reportlab.lib.enums import TA_LEFT, TA_JUSTIFY, TA_CENTER
    from reportlab.platypus.flowables import Flowable
    from reportlab.lib.utils import ImageReader
except ImportError:
    st.error("The 'reportlab' library is required. Please run: pip install reportlab")
    st.stop()

# To read Excel files, pandas needs the 'openpyxl' library.
try:
    import openpyxl
except ImportError:
    st.error("The 'openpyxl' library is required for Excel support. Please run: pip install openpyxl")
    st.stop()

# === 1. Logging Setup ===
log_formatter = logging.Formatter('%(asctime)s - %(levelname)s - %(message)s')
logger = logging.getLogger()
if not logger.handlers:
    logger.setLevel(logging.INFO)
    console_handler = logging.StreamHandler(sys.stdout)
    console_handler.setFormatter(log_formatter)
    logger.addHandler(console_handler)
    file_handler = logging.FileHandler('job_generator.log')
    file_handler.setFormatter(log_formatter)
    logger.addHandler(file_handler)

# === 2. Core Application Logic & Constants ===

OUTPUT_DIR = "output"
COMPANY_INTRODUCTION = "Cholamandalam Investment and Finance Company Limited (Chola) is a leading Non-Banking Financial Company (NBFC) in India with a legacy spanning over 45 years. Headquartered in Chennai, Chola is part of the renowned Murugappa Group. With a workforce of over 65,000 employees and a robust presence through 1,500+ branches across the country, the company has consistently delivered trusted financial solutions tailored to diverse customer needs. Chola's portfolio includes vehicle finance, home loans, SME loans, and more, emphasizing innovation, integrity, and customer-centricity."

FIXED_PROMPT_TEMPLATE = """
As an expert HR professional at Cholamandalam Investment and Finance Company Limited, create a detailed job description for the position of **{job_title}**.

**Crucial Instructions:**
1. All content MUST be written from a professional, third-person perspective (no "you", "we", or "I")
2. Output MUST be a single markdown table with EXACTLY this structure:
3. These sections MUST be bulleted lists (each point starting with exactly one asterisk and space):
   - Job Duties & Responsibilities
   - Experience
   - Education / Preferred Qualifications
   - Core / Technical Competencies
   - Why Join Chola?
4. **STRICT FORMATTING RULES:**
   - NEVER add asterisks (*) to section headers
   - NEVER add colons (:) to section headers
   - Each bullet point MUST start with "* " (asterisk space) on a new line
   - **NEVER use asterisks ANYWHERE in content except as bullet markers**
   - Replace symbols: Use words instead of *emphasis* (e.g., "critical" not *critical*)
   - Remove ALL technical symbols (e.g., "SQL databases" not SQL*)
   - No markdown formatting (bold/italics) in content areas

### JOB DESCRIPTION – Cholamandalam Finance Company

| | |
|---|---|
| Position Title | {job_title} |
| Reports To | {reports_to} |
| Business / Department | Suggest a relevant department (e.g., 'Chola IT') |
| Section | Suggest a relevant section within the department (e.g., 'IT') |
| Job Purpose | Generate a concise, single-paragraph job purpose based on the job title and context below. |
| Job Duties & Responsibilities | * Generate duty 1\n* Generate duty 2\n* Generate duty 3 (5-6 points max) |
| Experience | * Your first bullet point MUST be exactly: "Proven experience of {experience_from_csv} as a {job_title_for_experience} or in a similar role."\n* Generate 2-3 additional relevant experience points based on the details below. |
| Education / Preferred Qualifications | * Generate a list of formal education requirements (e.g., degrees, diplomas).\n* Include certificates as a bullet point ONLY IF provided in the details below. |
| Core / Technical Competencies | * Generate competency 1\n* Generate competency 2 (5-6 points max) |
| Why Join Chola? | * Be a part of a leading NBFC with a strong national presence.\n* Gain exposure to diverse technologies and business domains.\n* Work in a collaborative and growth-oriented environment.\n* Enjoy a competitive salary and benefits package.\n* Access ongoing opportunities for learning and career advancement. |
| JD version | {jd_version} |

---
**Content Generation Rules:**
- REPLACE SYMBOLS: Use words not asterisks (e.g., "expertise" not *expertise*)
- REMOVE TECHNICAL SYMBOLS: Write "various databases" instead of *nix
- FINAL CHECK: Scan all content and remove ALL asterisks except bullet starters

**Use these details to create content:**
{csv_row_details}
---
"""

SECTION_KEYS = [
    'Job Purpose',
    'Job Duties & Responsibilities',
    'Experience',
    'Education / Preferred Qualifications',
    'Core / Technical Competencies',
    'Why Join Chola?'
]
@st.cache_data
def get_local_ollama_models_cached(api_url="http://localhost:11434/api/tags"):
    """Fetches the list of locally available Ollama models with caching."""
    logger.info("Attempting to fetch local Ollama models...")
    try:
        response = requests.get(api_url, timeout=5)
        response.raise_for_status()
        return [model['name'] for model in response.json().get('models', [])]
    except requests.exceptions.RequestException as e:
        logger.error(f"Error connecting to Ollama API: {e}")
        st.warning(f"Could not connect to Ollama. Make sure it's running. Error: {e}")
        return []

def clean_markdown(text):
    """Remove unwanted markdown formatting artifacts"""
    text = re.sub(r'\*\*(Job [A-Za-z &/]+\??)\*\*', r'\1', text)
    text = re.sub(r'(Job [A-Za-z &/]+\??):', r'\1', text)
    text = re.sub(r'(\n\s*)\*{2,}\s*', r'\1* ', text)
    text = re.sub(r'(\n\s*)-\s*', r'\1* ', text)
    text = re.sub(r'(\n\s*)\d+\.\s*', r'\1* ', text)
    text = re.sub(r'^#{1,6}\s*', '', text, flags=re.MULTILINE)
    return text

def generate_jd(job_title, prompt, model, api_url="http://localhost:11434/api/generate"):
    """Generate JD with enhanced formatting controls"""
    logger.info(f"Generating JD for '{job_title}' using model '{model}'.")
    try:
        payload = {
            "model": model, "prompt": prompt, "stream": False, "options": {"temperature": 0.3}
        }
        response = requests.post(api_url, json=payload, timeout=300)
        response.raise_for_status()
        return clean_markdown(response.json().get("response", ""))
    except requests.exceptions.RequestException as e:
        logger.error(f"JD generation failed for '{job_title}': {e}")
        return f"API error: Could not connect. Details: {e}"

# === 3. Professional PDF Generation using reportlab ===

STYLES = getSampleStyleSheet()
STYLES.add(ParagraphStyle(name='DocTitle', fontName='Helvetica-Bold', fontSize=14, alignment=TA_CENTER, spaceAfter=14))
STYLES.add(ParagraphStyle(name='Body', fontName='Helvetica', fontSize=10, leading=12, alignment=TA_JUSTIFY))
STYLES.add(ParagraphStyle(name='BodyBold', fontName='Helvetica-Bold', fontSize=10, alignment=TA_LEFT))
STYLES.add(ParagraphStyle(name='CompanyIntro', fontName='Helvetica', fontSize=10, leading=14, alignment=TA_JUSTIFY, spaceBefore=6, spaceAfter=12))
STYLES.add(ParagraphStyle(name='Hyperlink', fontName='Helvetica', fontSize=10, alignment=TA_CENTER, spaceBefore=12, spaceAfter=12, textColor=colors.blue))

class HorizontalLine(Flowable):
    def __init__(self, width, height=0.5, stroke_color=colors.darkgrey):
        Flowable.__init__(self)
        self.width = width
        self.height = height
        self.stroke_color = stroke_color
    def draw(self):
        self.canv.setStrokeColor(self.stroke_color)
        self.canv.setLineWidth(self.height)
        self.canv.line(0, 0, self.width, 0)

def parse_jd_content(markdown_text):
    """Uses regex to parse the structured markdown and clean LLM artifacts."""
    content = {}
    patterns = {
        'Position Title': r'Position Title\s*\|\s*(.*?)\s*\|',
        'Reports To': r'Reports To\s*\|\s*(.*?)\s*\|',
        'Business / Department': r'Business\s*/\s*Department\s*\|\s*(.*?)\s*\|',
        'Section': r'Section\s*\|\s*(.*?)\s*\|',
        'Job Purpose': r'Job Purpose\s*\|\s*((?:.|\n)*?)(?=\|\s*Job Duties)',
        'Job Duties & Responsibilities': r'Job Duties & Responsibilities\s*\|\s*((?:.|\n)*?)(?=\|\s*Experience)',
        'Experience': r'Experience\s*\|\s*((?:.|\n)*?)(?=\|\s*Education)',
        'Education / Preferred Qualifications': r'Education\s*/\s*Preferred Qualifications\s*\|\s*((?:.|\n)*?)(?=\|\s*Core)',
        'Core / Technical Competencies': r'Core\s*/\s*Technical Competencies\s*\|\s*((?:.|\n)*?)(?=\|\s*Why Join)',
        'Why Join Chola?': r'Why Join Chola\?\s*\|\s*((?:.|\n)*?)(?=\|\s*JD version)',
        'JD version': r'JD version\s*\|\s*(.*?)\s*\|',
    }
    cleaned_markdown = markdown_text.strip().replace('---|---|', '|---|')
    for key, pattern in patterns.items():
        match = re.search(pattern, cleaned_markdown, re.DOTALL | re.IGNORECASE)
        if match:
            text = match.group(1).strip().replace('<br>', '\n').replace('|', '').strip()
            content[key] = text
        else:
            content[key] = 'N/A'
            logger.warning(f"Parser could not find section: '{key}' in the markdown.")
    return content

def create_professional_pdf(jd_markdown, watermark_path="watermark.png"):
    """Creates a highly-polished PDF from markdown with a background watermark and a footer."""
    buffer = BytesIO()
    doc_width = 7 * inch
    doc = SimpleDocTemplate(buffer, rightMargin=0.75*inch, leftMargin=0.75*inch, topMargin=0.5*inch, bottomMargin=0.75*inch)
    styles, story = STYLES, []
    parsed_content = parse_jd_content(jd_markdown)

    def draw_background_and_footer(canvas, doc):
        canvas.saveState()
        if os.path.exists(watermark_path):
            try:
                page_width, page_height = doc.pagesize
                img = ImageReader(watermark_path)
                canvas.drawImage(img, x=0, y=0, width=page_width, height=page_height, mask='auto')
            except Exception as e:
                logger.warning(f"Could not draw watermark image '{watermark_path}'. Error: {e}")

        canvas.setFont('Helvetica', 9)
        version_raw = parsed_content.get('JD version', 'N/A')
        footer_text = f'Version - {version_raw}'
        canvas.drawCentredString((doc.width + doc.leftMargin + doc.rightMargin) / 2.0, 0.5 * inch, footer_text)
        canvas.restoreState()

    story.append(Paragraph("JOB DESCRIPTION – CHOLAMANDALAM FINANCE COMPANY", styles['DocTitle']))
    top_data = [
        [Paragraph("<b>Position Title:</b>", styles['Body']), Paragraph(parsed_content.get('Position Title', 'N/A'), styles['Body']),
         Paragraph("<b>Business / Department:</b>", styles['Body']), Paragraph(parsed_content.get('Business / Department', 'N/A'), styles['Body'])],
        [Paragraph("<b>Reports To:</b>", styles['Body']), Paragraph(parsed_content.get('Reports To', 'N/A'), styles['Body']),
         Paragraph("<b>Section:</b>", styles['Body']), Paragraph(parsed_content.get('Section', 'N/A'), styles['Body'])],
    ]
    top_table = Table(top_data, colWidths=[1.5*inch, 2.0*inch, 1.75*inch, 1.75*inch], hAlign='LEFT')
    top_table.setStyle(TableStyle([
        ('GRID', (0,0), (-1,-1), 1, colors.black), ('VALIGN', (0,0), (-1,-1), 'TOP'),
        ('LEFTPADDING', (0,0), (-1,-1), 6), ('RIGHTPADDING', (0,0), (-1,-1), 6),
        ('TOPPADDING', (0,0), (-1,-1), 6), ('BOTTOMPADDING', (0,0), (-1,-1), 6),
    ]))
    story.append(top_table)
    story.append(Spacer(1, 0.4*inch))
    story.append(HorizontalLine(doc.width))
    story.append(Spacer(1, 0.15*inch))
    story.append(Paragraph("<b>About Cholamandalam Investment and Finance Company Limited</b>", styles['BodyBold']))
    story.append(Paragraph(COMPANY_INTRODUCTION, styles['CompanyIntro']))
    story.append(Spacer(1, 0.1*inch))
    story.append(HorizontalLine(doc.width))
    story.append(Spacer(1, 0.25*inch))

    for key in SECTION_KEYS:
        title_para = Paragraph(key, styles['BodyBold'])
        raw_content = parsed_content.get(key, 'N/A')
        
        list_items = [
            line.strip()[1:].strip()
            for line in raw_content.split('\n')
            if line.strip().startswith(('*', '-'))
        ]
        
        if list_items:
            flowables = [ListItem(Paragraph(item, styles['Body'])) for item in list_items]
            content_flowable = ListFlowable(flowables, bulletType='bullet', leftIndent=20, spaceBefore=5)
        else:
            content_flowable = Paragraph(raw_content, styles['Body'])

        section_data = [
            [title_para],
            [content_flowable]
        ]
        section_table = Table(section_data, colWidths=[doc.width], hAlign='LEFT')
        section_table.setStyle(TableStyle([
            ('BOX', (0,0), (-1,-1), 1, colors.black),
            ('LEFTPADDING', (0,0), (-1,-1), 10), ('RIGHTPADDING', (0,0), (-1,-1), 10),
            ('TOPPADDING', (0,0), (0,0), 6), ('BOTTOMPADDING', (0,0), (0,0), 0),
            ('TOPPADDING', (0,1), (0,1), 2), ('BOTTOMPADDING', (0,1), (-1,-1), 6),
            ('VALIGN', (0,0), (-1,-1), 'TOP'),
        ]))
        
        section_group = KeepTogether([section_table])
        
        story.append(section_group)
        story.append(Spacer(1, 0.12*inch))
    
    hyperlink_text = '<a href="https://www.cholamandalam.com/" color="blue">Checkout our website at www.cholamandalam.com</a>'
    story.append(Paragraph(hyperlink_text, styles['Hyperlink']))
    
    doc.build(story, onFirstPage=draw_background_and_footer, onLaterPages=draw_background_and_footer)
    return buffer.getvalue()


def create_zip_in_memory(files_dict):
    """Creates a ZIP of multiple files in memory."""
    zip_buffer = BytesIO()
    with zipfile.ZipFile(zip_buffer, 'a', zipfile.ZIP_DEFLATED, False) as zip_file:
        for file_name, data in files_dict.items():
            zip_file.writestr(file_name, data)
    return zip_buffer.getvalue()

# === 4. Streamlit UI Setup ===
st.set_page_config(page_title="Chola JD Generator", layout="wide")

if 'jd_outputs' not in st.session_state:
    st.session_state.jd_outputs = []

with st.sidebar:
    st.title("⚙️ Configuration")
    if st.button("🔄 New Session / Refresh"):
        st.session_state.jd_outputs = []
        st.rerun()
    ollama_models = get_local_ollama_models_cached()
    selected_model = st.selectbox("Select Ollama Model", options=ollama_models) if ollama_models else None
    if not ollama_models: st.error("No Ollama models found. Ensure Ollama is running.")
    st.info("This app generates professional-grade PDFs with a UI that mirrors the final output.")

# === 5. Main Panel ===
st.image("https://www.cholamandalam.com/images/chola-logo.png", width=250)
st.title("Job Description Generator")

# --- MODIFICATION START ---
# 1. Update file_uploader to accept both CSV and XLSX files.
uploaded_file = st.file_uploader("📤 Upload Data File (CSV or XLSX)", type=["csv", "xlsx"])

if uploaded_file:
    try:
        # 2. Add logic to read the correct file type using pandas.
        if uploaded_file.name.endswith('.csv'):
            df = pd.read_csv(uploaded_file)
        elif uploaded_file.name.endswith('.xlsx'):
            df = pd.read_excel(uploaded_file)
        
        original_columns = df.columns.tolist()
        column_map = {col.strip().lower(): col for col in original_columns}
        df.columns = [col.strip().lower() for col in original_columns]
    except Exception as e:
        # Generic error message for either file type.
        st.error(f"Error reading the uploaded file: {e}")
        st.stop()
# --- MODIFICATION END ---

    required_cols = {'job title', 'experience'}
    if not required_cols.issubset(df.columns):
        missing_cols = required_cols - set(df.columns)
        st.error(f"❌ The file is missing required columns: {', '.join(missing_cols)}. Please update the file.")
    else:
        if 'version' not in df.columns and 'jd version' not in df.columns:
            st.warning("⚠️ The file does not contain a 'version' or 'JD version' column. A default version '1.0' will be used.")

        st.success(f"✅ Loaded {len(df)} job entries. Each row will be processed.")
        st.info("All columns from the file will be used to provide context for the job description generation.")

        if st.button("🚀 Generate Descriptions", disabled=not selected_model, type="primary"):
            st.session_state.jd_outputs = []
            total_rows = len(df)
            progress_bar = st.progress(0, text="Starting generation...")

            if not os.path.exists(OUTPUT_DIR):
                os.makedirs(OUTPUT_DIR)
                logger.info(f"Created output directory at: {OUTPUT_DIR}")

            structural_col_names = {'job title', 'reports to', 'experience', 'version', 'jd version'}

            for i, row in df.iterrows():
                title = str(row.get('job title', '')).strip()
                progress_text = f"Generating {i+1}/{total_rows}: {title}"
                progress_bar.progress((i + 1) / total_rows, text=progress_text)

                if not title:
                    logger.warning(f"Skipping row {i+1} due to empty Job Title.")
                    continue
                
                cleaned_title_for_exp = re.sub(r'\b(senior|junior|sr\.?|jr\.?)\b', '', title, flags=re.IGNORECASE)
                title_for_experience = re.sub(r'\s+', ' ', cleaned_title_for_exp).strip()
                reports_to = str(row.get('reports to', 'N/A')).strip()
                experience_from_csv = str(row.get('experience', 'relevant professional experience')).strip()
                version_from_csv = '1.0'
                for col_name in ['version', 'jd version']:
                    if col_name in row and pd.notna(row[col_name]):
                        version_from_csv = row[col_name]
                        break
                
                content_columns = [col for col in df.columns if col not in structural_col_names]
                csv_details_content = [f"- **{column_map.get(col, col)}:** {row[col]}" for col in content_columns if pd.notna(row.get(col))]
                csv_row_details = "\n".join(csv_details_content) or "No additional details provided in the file."
                current_year_str = date.today().strftime("%Y")
                jd_version_str = f"{version_from_csv} {current_year_str}"
                
                prompt = FIXED_PROMPT_TEMPLATE.format(
                    job_title=title, reports_to=reports_to, experience_from_csv=experience_from_csv,
                    csv_row_details=csv_row_details, jd_version=jd_version_str,
                    job_title_for_experience=title_for_experience
                )

                generated_text = generate_jd(title, prompt, selected_model)

                try:
                    safe_filename = re.sub(r'[^a-zA-Z0-9 -]', '', title)
                    output_txt_path = os.path.join(OUTPUT_DIR, f"{safe_filename}_{i+1}_llm_response.txt")
                    with open(output_txt_path, 'w', encoding='utf-8') as f:
                        f.write(f"--- PROMPT FOR JOB: '{title}' (Row {i+1}) ---\n\n{prompt}\n\n{'='*80}\n\n--- RAW LLM RESPONSE ---\n\n{generated_text}")
                    logger.info(f"Successfully saved LLM response to: {output_txt_path}")
                except Exception as e:
                    logger.error(f"Failed to save debug text file for '{title}': {e}")

                st.session_state.jd_outputs.append({'title': title, 'markdown': generated_text})

            progress_bar.progress(1.0, text="All descriptions generated!")

# === 6. Output Viewer & PDF Generation ===
if st.session_state.jd_outputs:
    st.markdown("---")
    st.subheader("📋 Generated Job Descriptions")

    pdf_files = {}
    watermark_file = "watermark.png"
    if not os.path.exists(watermark_file):
        st.warning(f"⚠️ Watermark file not found at '{watermark_file}'. PDFs will be generated without a background.")

    for i, output_item in enumerate(st.session_state.jd_outputs):
        title, markdown = output_item['title'], output_item['markdown']
        if markdown and "API error" not in markdown and "PDF_GENERATION_ERROR" not in markdown:
            try:
                safe_title = re.sub(r'[^a-zA-Z0-9 -]', '', title)
                pdf_filename = f"{safe_title}_{i+1}_JD.pdf"
                pdf_files[pdf_filename] = create_professional_pdf(markdown, watermark_path=watermark_file)
            except Exception as e:
                logger.error(f"Failed to create PDF for '{title}' (row {i+1}): {e}", exc_info=True)
                st.session_state.jd_outputs[i]['markdown'] = f"PDF_GENERATION_ERROR: {e}"

    if any(pdf_files):
        st.download_button("📦 Download All as ZIP", create_zip_in_memory(pdf_files), "job_descriptions.zip", "application/zip")

    for i, output_item in enumerate(st.session_state.jd_outputs):
        title, jd_markdown = output_item['title'], output_item['markdown']
        safe_title = re.sub(r'[^a-zA-Z0-9 -]', '', title)

        with st.expander(f"📄 {title} (From File Row {i+2})", expanded=False):
            if "API error" in jd_markdown or "PDF_GENERATION_ERROR" in jd_markdown:
                st.warning(f"Could not generate content or PDF. Details: {jd_markdown}")
                continue

            parsed = parse_jd_content(jd_markdown)
            st.markdown(f"<p style='font-family: Helvetica, sans-serif; font-size: 14pt; font-weight: bold; text-align: center; margin-bottom: 14px;'>JOB DESCRIPTION – CHOLAMANDALAM FINANCE COMPANY</p>", unsafe_allow_html=True)
            table_html = f"""
            <table border="1" style="width:100%; border-collapse: collapse; border: 1px solid black; font-family: Helvetica, sans-serif; font-size: 10pt;">
                <tr style="border: 1px solid black;"><td style="padding: 6px; width: 20%;"><b>Position Title:</b></td><td style="padding: 6px; width: 30%;">{parsed.get('Position Title', 'N/A')}</td><td style="padding: 6px; width: 25%;"><b>Business / Department:</b></td><td style="padding: 6px; width: 25%;">{parsed.get('Business / Department', 'N/A')}</td></tr>
                <tr style="border: 1px solid black;"><td style="padding: 6px;"><b>Reports To:</b></td><td style="padding: 6px;">{parsed.get('Reports To', 'N/A')}</td><td style="padding: 6px;"><b>Section:</b></td><td style="padding: 6px;">{parsed.get('Section', 'N/A')}</td></tr>
            </table>
            """
            st.markdown(table_html, unsafe_allow_html=True)
            st.markdown("<div style='margin-top: 0.4in; margin-bottom: 0.15in;'><hr style='border: none; border-top: 0.5px solid darkgrey;'></div>", unsafe_allow_html=True)
            st.markdown(f"<p style='font-family: Helvetica, sans-serif; font-size: 10pt; font-weight: bold;'>About Cholamandalam Investment and Finance Company Limited</p>", unsafe_allow_html=True)
            st.markdown(f"<p style='font-family: Helvetica, sans-serif; font-size: 10pt; text-align: justify; line-height: 1.4;'>{COMPANY_INTRODUCTION}</p>", unsafe_allow_html=True)
            st.markdown("<div style='margin-bottom: 0.25in;'><hr style='border: none; border-top: 0.5px solid darkgrey;'></div>", unsafe_allow_html=True)

            for key in SECTION_KEYS:
                content = parsed.get(key, 'N/A')
                list_items = [f'<li>{line.strip()[1:].strip()}</li>' for line in content.split('\n') if line.strip().startswith(('*', '-'))]
                if list_items:
                    content_html = f'<ul style="margin: 0; padding-left: 20px; text-align: justify;">{"".join(list_items)}</ul>'
                else:
                    content_html = f'<p style="margin: 0; text-align: justify;">{content}</p>'
                section_html = f"""
                <div style="border: 1px solid black; padding: 6px 10px; margin-top: 0.12in; font-family: Helvetica, sans-serif; font-size: 10pt;">
                    <p style="font-weight: bold; margin: 0 0 6px 0;">{key}</p>
                    {content_html}
                </div>
                """
                st.markdown(section_html, unsafe_allow_html=True)

            st.markdown(f"<p style='font-family: Helvetica, sans-serif; font-size: 10pt; margin-top: 12px;'><b>JD version :</b> {parsed.get('JD version', 'N/A')}</p>", unsafe_allow_html=True)
            st.markdown("""<div style='text-align: center; margin-top: 20px; font-family: Helvetica, sans-serif; font-size: 10pt;'><a href='https://www.cholamandalam.com/' target='_blank'>Checkout our website at www.cholamandalam.com</a></div>""", unsafe_allow_html=True)

            pdf_file_key = f"{safe_title}_{i+1}_JD.pdf"
            if pdf_file_key in pdf_files:
                st.download_button(label="⬇️ Download Formatted PDF", data=pdf_files[pdf_file_key], file_name=pdf_file_key, mime="application/pdf", key=f"pdf_{safe_title}_{i}")