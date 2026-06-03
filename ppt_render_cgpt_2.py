import streamlit as st
import tempfile

import openai
from docx import Document
import pdfplumber
from pptx import Presentation
from pptx.util import Pt


# ----------------------------------------
# 🔐 OPENAI CONFIG
# ----------------------------------------
openai.api_key = st.secrets["openai"]["api_key"]

st.set_page_config(page_title="AI Proposal PPT Generator", layout="centered")


# ----------------------------------------
# 📌 HEADERS
# ----------------------------------------
HEADERS = [
    "Executive Summary",
    "Value proposition",
    "Overview",
    "Guiding Frameworks",
    "Methodology",
    "Implementation Plan",
    "Project Timeline & Milestones",
    "Quality Assurance",
    "Governance & Risk Management",
    "Monitoring, Evaluation & Impact Assessment",
    "Optional Services"
]


# ----------------------------------------
# 📄 FILE READERS
# ----------------------------------------
def read_docx(file):
    doc = Document(file)
    content = []

    for p in doc.paragraphs:
        if p.text.strip():
            content.append(p.text)

    for table in doc.tables:
        for row in table.rows:
            cells = [cell.text.strip() for cell in row.cells if cell.text.strip()]
            if cells:
                content.append(" | ".join(cells))

    return "\n".join(content)


def read_pdf(file):
    content = []
    with pdfplumber.open(file) as pdf:
        for page in pdf.pages:
            text = page.extract_text()
            if text:
                content.append(text)

            tables = page.extract_tables()
            for table in tables:
                for row in table:
                    row = [str(cell).strip() for cell in row if cell]
                    if row:
                        content.append(" | ".join(row))
    return "\n".join(content)


# ----------------------------------------
# 📘 Extract slide-specific instructions
# ----------------------------------------
def get_slide_instruction(header, instruction_text):
    """
    Extracts the section of the instruction file relevant to this slide.
    If exact match is not found, returns full instruction doc.
    """
    if header.lower() in instruction_text.lower():
        blocks = instruction_text.split("\n\n")
        for block in blocks:
            if header.lower() in block.lower():
                return block
    return instruction_text


# ----------------------------------------
# 🧠 RULE-BASED PROMPT ENGINE
# ----------------------------------------
def build_prompt(header, document_text, instruction_text):

    slide_instruction = get_slide_instruction(header, instruction_text)

    rules = {
        "Executive Summary": """
Summarize the document content into an executive summary.

Rules:
- Use ONLY the document content
- Add external ideas mentioned in succeeding slides
- Rephrase completely (no plagiarism)
- High-level, strategic tone
- Maximum 200 words
- Example tone: "Mind Base Education is honoured to present a customized, immersive [Scope title] for {client name}'s scholarship students. This initiative will equip UAE nationals with the skills, mindset, and cultural fluency needed for academic success abroad."
""",

        "Value proposition": """
Highlight the key vendor requirements in short.

Rules:
- Use ONLY the document content
- DO NOT add external ideas
- Outcome-focused language
- Include must-haves and should-haves
- Maximum 100 words
""",

        "Overview": """
Draft a detailed overview of the scope.

Rules:
- DO NOT copy from the document
- Use the document ONLY as a reference
- Think like a consultant outlining the requirement
- Divide the scope into phases
- Maximum 200 words
""",

        "Guiding Frameworks": """
Create a framework that the methodology will be based on and that defines the scope of activities. This should not be similar to the 'Implementation Plan'

Rules:
- DO NOT copy from the document
- Use the document ONLY as contextual reference
- Think like a consultant designing the program framework
- Clearly structured steps
- Maximum 200 words
""",

        "Methodology": """
Create an approach highlighting the best practices, frameworks & similar projects.

Rules:
- DO NOT copy from the document
- Use the document ONLY as contextual reference
- Think like a consultant designing an implementation approach based on best practices & framework
- Refer to similar projects in countries outside UAE.
- Outcome-focused language
- Maximum 200 words
""",

        "Implementation Plan": """
Create a step-by-step plan with scope in phases and plan for each phase.

Rules:
- Focus strictly on phases, durations, schedules, and sequencing
- Design the plan to execute each phase
- Use the document ONLY as a contextual reference
- Clearly structured steps
- Maximum 200 words
""",

        "Project Timeline & Milestones": """
Create a structured project timeline. There should be no repetition from the 'Implementation Plan' slide but this slide should be dependent on 'Implementation Plan' slide. 

Rules:
- AI-generated structure
- Use document as reference and also match with the implementation plan.
- Phase-based milestones
- Maximum 200 words
""",

        "Quality Assurance": """
Design the quality assurance framework

Rules:
- AI-generated quality assurance plan
- Reference document only
- Maximum 150 words
""",

        "Governance & Risk Management": """
Design governance and risk controls.

Rules:
- AI-generated governance structure
- Reference document only
- Maximum 200 words
""",

        "Monitoring, Evaluation & Impact Assessment": """
Design a monitoring and evaluation framework.

Rules:
- AI-generated KPIs and impact logic
- Reference document only
- Maximum 200 words
""",

        "Optional Services": """
Propose optional service extensions.

Rules:
- AI-generated content
- Highlight core offerings + additional value-add services
- Example: A & B delivered, plus C & D optional
- Maximum 200 words
"""
    }

    return f"""
You are a senior consulting proposal strategist.

SLIDE TITLE:
{header}

SLIDE-WRITING INSTRUCTIONS FROM PROPOSAL PLAYBOOK:
{slide_instruction}

SLIDE RULES:
{rules[header]}

CLIENT RFP / SOURCE DOCUMENT:
{document_text}

Generate slide content that strictly follows the instruction style and the rules.
"""


# ----------------------------------------
# 🧠 GPT CALL
# ----------------------------------------
def generate_slide_content(header, document_text, instruction_text):

    prompt = build_prompt(header, document_text, instruction_text)

    response = openai.ChatCompletion.create(
        model="gpt-5.2",
        messages=[
            {"role": "system", "content": "You generate high-quality consulting proposal slides."},
            {"role": "user", "content": prompt}
        ]
    )

    return response["choices"][0]["message"]["content"].strip()


# ----------------------------------------
# 📊 PPT CREATION
# ----------------------------------------
def create_ppt(slide_data):
    prs = Presentation()

    for title, content in slide_data.items():
        slide = prs.slides.add_slide(prs.slide_layouts[1])
        slide.shapes.title.text = title
        slide.placeholders[1].text = content

        for p in slide.placeholders[1].text_frame.paragraphs:
            p.font.size = Pt(16)

    tmp = tempfile.NamedTemporaryFile(delete=False, suffix=".pptx")
    prs.save(tmp.name)
    return tmp.name


# ----------------------------------------
# 🎯 STREAMLIT UI
# ----------------------------------------
st.title("AI Proposal PPT Generator")

rfp_file = st.file_uploader("Upload RFP / Client Document", type=["docx", "pdf"])
instruction_file = st.file_uploader("Upload Slide Instruction Document", type=["docx", "pdf"])

if rfp_file and instruction_file:

    with st.spinner("Reading documents..."):
        rfp_text = read_docx(rfp_file) if rfp_file.name.endswith(".docx") else read_pdf(rfp_file)
        instruction_text = read_docx(instruction_file) if instruction_file.name.endswith(".docx") else read_pdf(instruction_file)

    if st.button("Generate PPT"):
        slide_results = {}

        with st.spinner("Generating proposal slides..."):
            for header in HEADERS:
                slide_results[header] = generate_slide_content(header, rfp_text, instruction_text)

        ppt_path = create_ppt(slide_results)

        with open(ppt_path, "rb") as f:
            st.download_button(
                "📥 Download Draft Proposal PPT",
                f,
                file_name="Draft_Proposal.pptx",
                mime="application/vnd.openxmlformats-officedocument.presentationml.presentation"
            )
