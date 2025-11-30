import streamlit as st
import pdfplumber
import pandas as pd
import io
import re
from docx import Document
from reportlab.lib.pagesizes import A4
from reportlab.lib import colors
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.platypus import SimpleDocTemplate, Table, TableStyle, Paragraph, Spacer, PageBreak
from reportlab.lib.units import inch
from datetime import datetime

# --- App Configuration ---
st.set_page_config(page_title="KSB Evidence Generator", layout="wide", page_icon="📋")

st.title("📋 KSB Evidence Portfolio Generator")
st.markdown("""
Upload your portfolio documents and generate a professional KSB Evidence Table 
with Unit Name, KSB Code, KSB Statement, Demonstration, and Evidence Location.
""")

# --- KSB Definitions Dictionary ---
KSB_DEFINITIONS = {
    # Knowledge
    "K1": "Principles of data and information management, including data lifecycles, data storage, and data quality.",
    "K2": "Principles of data security, ethics, and data protection legislation.",
    "K3": "Principles of the data analysis life cycle and the steps involved in carrying out routine data analysis tasks.",
    "K4": "Principles of data, including open and public data, administrative data, and research data.",
    "K5": "Principles of different data structures, database systems and data formats.",
    "K6": "Principles of data manipulation and data linking.",
    "K7": "Principles of statistics for data analysis.",
    "K8": "Quality risks inherent in data and how to mitigate/resolve these.",
    "K9": "Principal approaches to defining customer requirements for data analysis.",
    "K10": "Principles of data visualisation and communication.",
    "K11": "Approaches to organisational tools and methods for data analysis.",
    "K12": "Organisational data architecture.",
    "K13": "Principles of statistics for analysing datasets.",
    "K14": "Principles of descriptive, predictive, and prescriptive analytics.",
    "K15": "Ethical aspects of data use and collation.",
    
    # Skills
    "S1": "Use data systems securely to meet requirements and in line with organisational procedures and legislation, including principles of Privacy by Design.",
    "S2": "Implement the stages of the data analysis lifecycle.",
    "S3": "Apply principles of data classification within data analysis activity, flexing approach as necessary.",
    "S4": "Analyse data sets taking account of different data structures and database designs.",
    "S5": "Manipulate and link data from multiple sources.",
    "S6": "Identify and escalate quality risks in data analysis with suggested mitigation/resolutions as appropriate.",
    "S7": "Undertake customer requirements analysis and implement findings in data analytics planning and outputs.",
    "S8": "Identify data sources and the risks, challenges to combination within data analysis activity.",
    "S9": "Apply statistical methodologies to data analysis tasks.",
    "S10": "Identify and apply appropriate data visualisation techniques.",
    "S11": "Communicate outcomes of data analysis to different audiences in an appropriate format.",
    "S12": "Collaborate and communicate with a range of internal and external stakeholders using appropriate styles and behaviours to suit the audience.",
    "S13": "Plan and prioritise data analysis work, with supervision.",
    "S14": "Contribute to the development of data requirements for new processes and systems.",
    "S15": "Select and apply the most appropriate data tools to achieve the best outcome.",
    
    # Behaviours
    "B1": "Takes responsibility for their own work and development.",
    "B2": "Acts professionally with integrity.",
    "B3": "Works independently and collaboratively.",
    "B4": "Logical and analytical.",
    "B5": "A thorough approach to work.",
    "B6": "Demonstrates resilience and learns from failure.",
    "B7": "Adapts to changing contexts.",
}

# --- Sidebar: Student Information ---
st.sidebar.header("📝 Student Information")
student_name = st.sidebar.text_input("Student Name", placeholder="e.g., Imran Bhatt")
organisation = st.sidebar.text_input("Organisation", placeholder="e.g., London Borough of Newham")
apprenticeship = st.sidebar.text_input("Apprenticeship", value="Data Analyst Apprentice (Level 4)")

st.sidebar.markdown("---")

# --- Sidebar: Document Uploads ---
st.sidebar.header("📁 Upload Portfolio Documents")
uploaded_files = st.sidebar.file_uploader(
    "Upload documents (PDF or Word)", 
    type=['pdf', 'docx'], 
    accept_multiple_files=True,
    help="Upload your project reports, case studies, or portfolio evidence"
)

# --- Helper Functions ---
def normalise_ksb_code(raw_code: str) -> str:
    """
    Extracts just the KSB code (e.g., K3, S12, B4) from a string.
    E.g. 'K3: PRINCIPLES...' -> 'K3'
    """
    if not raw_code:
        return ""
    m = re.search(r'\b([KSB]\d{1,2})\b', raw_code.upper())
    return m.group(1) if m else raw_code.strip().upper()

def extract_text_from_pdf(file):
    """Extract all text from PDF"""
    text_content = []
    with pdfplumber.open(file) as pdf:
        for page in pdf.pages:
            text = page.extract_text()
            if text:
                text_content.append(text)
    return "\n".join(text_content)

def extract_text_from_docx(file):
    """Extract all text from Word document"""
    doc = Document(file)
    return "\n".join([para.text for para in doc.paragraphs])

def is_ksb_definition_page(text: str) -> bool:
    """
    Check if a page is just listing KSB definitions (not actual demonstration).
    Returns True if the page contains multiple KSB codes in a list format.
    """
    # Count how many different KSB codes appear on this page
    ksb_pattern = r'\b[KSB]\d{1,2}:'
    matches = re.findall(ksb_pattern, text)
    
    # If more than 3 KSB codes appear with colons, it's likely a definition page
    if len(matches) > 3:
        return True
    
    # Check for common definition page phrases
    definition_phrases = [
        "Knowledge, Skills and Behaviours",
        "KSBs being assessed",
        "Assessment Plan",
        "Here are the Knowledge",
    ]
    
    for phrase in definition_phrases:
        if phrase.lower() in text.lower():
            return True
    
    return False

def get_demonstration_snippet(text: str, ksb: str, page_text: str = None, max_chars: int = 500) -> str:
    """
    Find a meaningful snippet that shows HOW the KSB was demonstrated.
    Looks for the KSB code in parentheses like (K6, S9) or standalone.
    """
    # If we have specific page text, use that
    search_text = page_text if page_text else text
    
    # Pattern 1: Look for KSB in parentheses like (K6, S9) or (K6)
    pattern_parens = r'\(' + r'[^)]*\b' + re.escape(ksb) + r'\b[^)]*\)'
    matches_parens = list(re.finditer(pattern_parens, search_text, re.IGNORECASE))
    
    # Pattern 2: Look for standalone KSB code
    pattern_code = r'\b' + re.escape(ksb) + r'\b'
    matches_code = list(re.finditer(pattern_code, search_text, re.IGNORECASE))
    
    # Combine all matches
    all_matches = matches_parens + matches_code
    
    if not all_matches:
        # Try matching by statement phrase as fallback
        statement = KSB_DEFINITIONS.get(ksb, "")
        if statement:
            # Try different phrase lengths
            for word_count in [6, 4, 3]:
                phrase = " ".join(statement.split()[:word_count])
                phrase_escaped = re.escape(phrase)
                matches = list(re.finditer(phrase_escaped, search_text, re.IGNORECASE))
                if matches:
                    all_matches = matches
                    break
    
    if not all_matches:
        return ""
    
    # Use the first match
    m = all_matches[0]
    
    # Extract context around the match (more context before than after)
    start = max(0, m.start() - 300)
    end = min(len(search_text), m.end() + 200)
    snippet = search_text[start:end].strip()
    
    # Clean up the snippet
    snippet = re.sub(r'\s+', ' ', snippet)
    
    # Remove page headers/footers if they appear
    snippet = re.sub(r'Data Analyst Level 4\s+Imran Bhatt\s+\d+', '', snippet)
    snippet = re.sub(r'Portfolio Project\s+London Borough of Newham', '', snippet)
    
    # Remove standalone KSB codes at the start if it's just a list
    snippet = re.sub(r'^[KSB]\d{1,2}:\s*', '', snippet)
    
    if len(snippet) > max_chars:
        snippet = snippet[:max_chars].rsplit(' ', 1)[0] + "..."
    
    return snippet.strip()

def find_ksb_in_document(file, ksb_codes, unit_name, fallback_demonstration=""):
    """
    Find KSB references in document and return structured data.
    Intelligently excludes KSB definition pages and focuses on demonstration pages.
    """
    results = []

    if file.name.endswith(".pdf"):
        # First pass: identify definition pages
        file.seek(0)
        definition_pages = set()
        
        with pdfplumber.open(file) as pdf:
            for i, page in enumerate(pdf.pages):
                text = page.extract_text()
                if text and is_ksb_definition_page(text):
                    definition_pages.add(i)
        
        # Second pass: extract full text for snippets
        file.seek(0)
        full_text = extract_text_from_pdf(file)

        # Third pass: find KSBs on non-definition pages
        file.seek(0)
        with pdfplumber.open(file) as pdf:
            for ksb_raw in ksb_codes:
                ksb = normalise_ksb_code(ksb_raw)
                
                # Skip if not a valid KSB code
                if not re.match(r'^[KSB]\d{1,2}$', ksb):
                    continue
                
                statement = KSB_DEFINITIONS.get(ksb, f"Description for {ksb}")
                
                # Create search patterns
                # Pattern 1: KSB in parentheses like (K6, S9)
                pattern_parens = r'\(' + r'[^)]*\b' + re.escape(ksb) + r'\b[^)]*\)'
                
                # Pattern 2: Standalone KSB code
                pattern_code = r'\b' + re.escape(ksb) + r'\b'
                
                # Pattern 3: Multiple phrase patterns for better matching
                phrase_patterns = []
                if statement:
                    for word_count in [6, 4, 3]:
                        phrase = " ".join(statement.split()[:word_count])
                        phrase_patterns.append(re.escape(phrase))
                
                pages_found = []
                demonstration_pages_text = []

                for i, page in enumerate(pdf.pages):
                    # Skip definition pages
                    if i in definition_pages:
                        continue
                    
                    text = page.extract_text()
                    if not text:
                        continue

                    found = False
                    
                    # Try matching by KSB in parentheses (highest priority)
                    if re.search(pattern_parens, text, re.IGNORECASE):
                        found = True
                    
                    # Try matching by standalone code
                    elif re.search(pattern_code, text, re.IGNORECASE):
                        found = True
                    
                    # Try matching by statement phrases (fallback)
                    if not found:
                        for pattern_stmt in phrase_patterns:
                            if re.search(pattern_stmt, text, re.IGNORECASE):
                                found = True
                                break

                    if found:
                        pages_found.append(str(i + 1))
                        demonstration_pages_text.append(text)

                # Evidence Location: ONLY page numbers (excluding definition pages)
                evidence_location = ", ".join(pages_found) if pages_found else "Not found"

                # Get demonstration snippet from actual demonstration pages
                demo_snippet = ""
                if demonstration_pages_text:
                    # Use the first demonstration page for the snippet
                    demo_snippet = get_demonstration_snippet(full_text, ksb, demonstration_pages_text[0])
                
                if not demo_snippet:
                    demo_snippet = fallback_demonstration

                results.append({
                    "Unit Name": unit_name,
                    "KSB Code": ksb,
                    "KSB Statement": statement,
                    "How I Demonstrated This": demo_snippet,
                    "Evidence Location": evidence_location
                })

    elif file.name.endswith(".docx"):
        file.seek(0)
        full_text = extract_text_from_docx(file)

        for ksb_raw in ksb_codes:
            ksb = normalise_ksb_code(ksb_raw)
            
            # Skip if not a valid KSB code
            if not re.match(r'^[KSB]\d{1,2}$', ksb):
                continue
            
            statement = KSB_DEFINITIONS.get(ksb, f"Description for {ksb}")
            
            # Create search patterns
            pattern_parens = r'\(' + r'[^)]*\b' + re.escape(ksb) + r'\b[^)]*\)'
            pattern_code = r'\b' + re.escape(ksb) + r'\b'
            phrase_patterns = []
            if statement:
                for word_count in [6, 4, 3]:
                    phrase = " ".join(statement.split()[:word_count])
                    phrase_patterns.append(re.escape(phrase))

            found = False
            if re.search(pattern_parens, full_text, re.IGNORECASE):
                found = True
            elif re.search(pattern_code, full_text, re.IGNORECASE):
                found = True
            
            if not found:
                for pattern_stmt in phrase_patterns:
                    if re.search(pattern_stmt, full_text, re.IGNORECASE):
                        found = True
                        break

            evidence_location = "Word document" if found else "Not found"

            demo_snippet = get_demonstration_snippet(full_text, ksb)
            if not demo_snippet:
                demo_snippet = fallback_demonstration

            results.append({
                "Unit Name": unit_name,
                "KSB Code": ksb,
                "KSB Statement": statement,
                "How I Demonstrated This": demo_snippet,
                "Evidence Location": evidence_location
            })

    return results

def generate_ksb_evidence_pdf(df, student_name, organisation, apprenticeship):
    """Generate professional KSB Evidence Table PDF"""
    buffer = io.BytesIO()
    
    doc = SimpleDocTemplate(
        buffer,
        pagesize=A4,
        rightMargin=20,
        leftMargin=20,
        topMargin=30,
        bottomMargin=30
    )
    
    styles = getSampleStyleSheet()
    elements = []
    
    # Title style
    title_style = ParagraphStyle(
        'KSBTitle',
        parent=styles['Heading1'],
        fontSize=18,
        textColor=colors.HexColor('#003366'),
        spaceAfter=10,
        alignment=1
    )
    
    subtitle_style = ParagraphStyle(
        'KSBSubTitle',
        parent=styles['Normal'],
        fontSize=10,
        textColor=colors.HexColor('#555555'),
        spaceAfter=4,
    )
    
    heading_style = ParagraphStyle(
        'SectionHeading',
        parent=styles['Heading2'],
        fontSize=14,
        textColor=colors.HexColor('#333333'),
        spaceAfter=8,
        spaceBefore=12,
    )
    
    # --- Header ---
    elements.append(Paragraph("KSB Evidence Portfolio", title_style))
    if student_name:
        elements.append(Paragraph(f"<b>Student:</b> {student_name}", subtitle_style))
    if organisation:
        elements.append(Paragraph(f"<b>Organisation:</b> {organisation}", subtitle_style))
    if apprenticeship:
        elements.append(Paragraph(f"<b>Apprenticeship:</b> {apprenticeship}", subtitle_style))
    
    elements.append(Paragraph(f"<b>Generated:</b> {datetime.now().strftime('%d %B %Y')}", subtitle_style))
    elements.append(Spacer(1, 0.3 * inch))
    
    # --- Summary ---
    total_ksbs = len(df)
    unique_units = df['Unit Name'].nunique()
    knowledge_count = len(df[df['KSB Code'].str.startswith('K')])
    skills_count = len(df[df['KSB Code'].str.startswith('S')])
    behaviours_count = len(df[df['KSB Code'].str.startswith('B')])
    
    summary_text = f"""
    <b>Portfolio Summary:</b><br/>
    Total KSB Entries: {total_ksbs} | 
    Units/Projects: {unique_units} | 
    Knowledge: {knowledge_count} | 
    Skills: {skills_count} | 
    Behaviours: {behaviours_count}
    """
    elements.append(Paragraph(summary_text, styles['Normal']))
    elements.append(Spacer(1, 0.3 * inch))
    
    # --- Group by category ---
    categories = [
        ("Knowledge", df[df['KSB Code'].str.startswith('K')]),
        ("Skills", df[df['KSB Code'].str.startswith('S')]),
        ("Behaviours", df[df['KSB Code'].str.startswith('B')])
    ]
    
    for category_name, category_df in categories:
        if len(category_df) > 0:
            elements.append(Paragraph(category_name, heading_style))
            
            # Build table
            header = ["Unit Name", "KSB Code", "KSB Statement", "How I Demonstrated This", "Evidence Location"]
            data = [header]
            
            for _, row in category_df.iterrows():
                data.append([
                    Paragraph(str(row["Unit Name"]), styles["Normal"]),
                    Paragraph(str(row["KSB Code"]), styles["Normal"]),
                    Paragraph(str(row["KSB Statement"]), styles["Normal"]),
                    Paragraph(str(row["How I Demonstrated This"]), styles["Normal"]),
                    Paragraph(str(row["Evidence Location"]), styles["Normal"]),
                ])
            
            table = Table(data, colWidths=[1.2*inch, 0.6*inch, 2.2*inch, 2.0*inch, 1.5*inch], repeatRows=1)
            
            table.setStyle(TableStyle([
                # Header
                ('BACKGROUND', (0, 0), (-1, 0), colors.HexColor('#FF66FF')),
                ('TEXTCOLOR', (0, 0), (-1, 0), colors.black),
                ('ALIGN', (0, 0), (-1, 0), 'CENTER'),
                ('FONTNAME', (0, 0), (-1, 0), 'Helvetica-Bold'),
                ('FONTSIZE', (0, 0), (-1, 0), 9),
                ('BOTTOMPADDING', (0, 0), (-1, 0), 8),
                
                # Body
                ('FONTNAME', (0, 1), (-1, -1), 'Helvetica'),
                ('FONTSIZE', (0, 1), (-1, -1), 8),
                ('ALIGN', (0, 1), (-1, -1), 'LEFT'),
                ('VALIGN', (0, 1), (-1, -1), 'TOP'),
                ('TOPPADDING', (0, 1), (-1, -1), 4),
                ('BOTTOMPADDING', (0, 1), (-1, -1), 4),
                ('LEFTPADDING', (0, 1), (-1, -1), 4),
                ('RIGHTPADDING', (0, 1), (-1, -1), 4),
                
                # Grid
                ('GRID', (0, 0), (-1, -1), 0.5, colors.HexColor('#cccccc')),
            ]))
            
            elements.append(table)
            elements.append(Spacer(1, 0.2 * inch))
    
    doc.build(elements)
    buffer.seek(0)
    return buffer

# --- Sidebar: Unit and KSB Mapping ---
file_config = {}
if uploaded_files:
    st.sidebar.header("🎯 Configure Documents")
    for idx, file in enumerate(uploaded_files):
        with st.sidebar.expander(f"📄 {file.name}", expanded=True):
            unit_name = st.text_input(
                f"Unit/Project Name for {file.name}",
                key=f"unit_{idx}",
                placeholder="e.g., Missing Payment Alert Project"
            )
            
            ksb_input = st.text_area(
                f"KSBs to map",
                key=f"ksb_{idx}",
                placeholder="K1\nK2\nK5\nK6\nS5\nS9\nB1\nB2",
                help="Enter one KSB code per line (only codes that actually appear in this document)"
            )
            
            demonstration = st.text_area(
                f"How demonstrated (optional)",
                key=f"demo_{idx}",
                placeholder="Brief description of how you demonstrated these KSBs in this project",
                help="This will apply to all KSBs in this document if no specific text is found"
            )
            
            # Normalise KSB codes
            ksb_list = [normalise_ksb_code(x) for x in ksb_input.split('\n') if x.strip()]
            
            file_config[file.name] = {
                "unit_name": unit_name,
                "ksbs": ksb_list,
                "demonstration": demonstration,
                "file_obj": file
            }

# --- Main Execution ---
st.markdown("---")

col1, col2, col3 = st.columns([1, 2, 1])
with col2:
    generate_button = st.button("🚀 Generate KSB Evidence Portfolio", type="primary", use_container_width=True)

if generate_button:
    if not uploaded_files:
        st.error("❌ Please upload at least one document.")
    elif not student_name:
        st.warning("⚠️ Please enter your name in the sidebar.")
    else:
        all_results = []
        
        with st.spinner("🔍 Scanning documents and building your portfolio..."):
            try:
                progress_bar = st.progress(0)
                total_files = len(file_config)
                
                for idx, (filename, config) in enumerate(file_config.items()):
                    if not config["unit_name"] or not config["ksbs"]:
                        st.warning(f"⚠️ Skipping {filename} - missing unit name or KSBs")
                        continue
                    
                    st.info(f"📄 Processing: {filename}")
                    
                    mappings = find_ksb_in_document(
                        config["file_obj"],
                        config["ksbs"],
                        config["unit_name"],
                        config["demonstration"]
                    )
                    
                    all_results.extend(mappings)
                    progress_bar.progress((idx + 1) / total_files)
                
                if all_results:
                    df = pd.DataFrame(all_results)
                    
                    # Sort by KSB Code
                    df['sort_key'] = df['KSB Code'].str.extract('([A-Z])(\d+)')[0] + df['KSB Code'].str.extract('([A-Z])(\d+)')[1].str.zfill(2)
                    df = df.sort_values('sort_key').drop('sort_key', axis=1)
                    
                    st.success(f"✅ Successfully generated portfolio with {len(df)} KSB entries!")
                    
                    # Display preview
                    st.subheader("📊 Portfolio Preview")
                    st.dataframe(df, use_container_width=True, height=400)
                    
                    # Generate PDF
                    pdf_buffer = generate_ksb_evidence_pdf(df, student_name, organisation, apprenticeship)
                    
                    # Download button
                    st.markdown("---")
                    col1, col2, col3 = st.columns([1, 2, 1])
                    with col2:
                        st.download_button(
                            label="📥 Download KSB Evidence Portfolio (PDF)",
                            data=pdf_buffer.getvalue(),
                            file_name=f"KSB_Evidence_Portfolio_{student_name.replace(' ', '_')}_{datetime.now().strftime('%Y%m%d')}.pdf",
                            mime="application/pdf",
                            use_container_width=True
                        )
                else:
                    st.warning("⚠️ No KSB mappings found. Please check your configuration.")
                    
            except Exception as e:
                st.error(f"❌ An error occurred: {e}")
                st.exception(e)

# --- Instructions ---
st.markdown("---")
st.markdown("### 📖 How to Use This App")

col1, col2 = st.columns(2)

with col1:
    st.markdown("""
    **Step 1: Enter Your Details**
    - Fill in your name, organisation, and apprenticeship in the sidebar
    
    **Step 2: Upload Documents**
    - Upload your portfolio documents (PDF or Word)
    - These can be project reports, case studies, or evidence documents
    """)

with col2:
    st.markdown("""
    **Step 3: Configure Each Document**
    - Enter the Unit/Project name
    - List the KSB codes **that actually appear in the document** (one per line)
    - Optionally add a demonstration description
    
    **Step 4: Generate**
    - Click the generate button to create your portfolio PDF
    """)

st.markdown("---")
st.markdown("""
<div style='text-align: center; color: #666; font-size: 0.9em;'>
    <p>💡 Tip: Only enter KSB codes that are actually referenced in your document. The app will find them in parentheses like (K6, S9) or standalone.</p>
    <p>Built for Data Analyst Level 4 Apprenticeship | © 2025</p>
</div>
""", unsafe_allow_html=True)