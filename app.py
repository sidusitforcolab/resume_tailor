import streamlit as st
from groq import Groq
from docx import Document
from docx.shared import Pt, RGBColor
import io
import json
import ast
import re
import traceback
import os
import streamlit as st

# ---------------------------------------------------------
# PRODUCTION CONFIGURATION (SECURE)
# ---------------------------------------------------------
# Reads key safely from Streamlit Secrets (or environment variables)
GROQ_API_KEY = st.secrets.get("GROQ_API_KEY", os.getenv("GROQ_API_KEY", ""))

# Use relative path so it works on any server
BASE_DIR = os.path.dirname(os.path.abspath(__file__))
HARDCODED_RESUME_PATH = os.path.join(BASE_DIR, "Siddharth_AILead_10Yr.docx")

# ---------------------------------------------------------
# Streamlit Page Setup
# ---------------------------------------------------------
st.set_page_config(page_title="Resume Structural Viewer", layout="wide")
st.title("Spectral Layout Tailor & Section Comparison")
st.markdown("Tailor your full resume and view original vs. tailored text side-by-side on-screen.")

# ---------------------------------------------------------
# HARDCODED CONFIGURATION
# ---------------------------------------------------------

COMPANY_NAMES = [
    "EXL service", 
    "FIDELITY international", 
    "MARUTI SUZUKI", 
    "Tata Consultancy Services"
]

DEFAULT_JD = """Gen AI Specialist || 6-13 yrs || Gurgaon || Hybrid
Hi ,

I hope you are doing well.

I am Anurita from Michael Page hiring for a Gen AI Specialist role on behalf of a client. I noticed that you are open to new opportunities and thought this position might interest you.

This is an Azure Gen AI Engineer role sitting at the intersection of AI/ML engineering and Azure cloud infrastructure. The core mandate: translate business needs into technical specs, then build and maintain generative AI applications (text, image, compliance/security, and cross-functional stakeholder work)

Primary Responsibilities :
Partner with stakeholders to convert business needs into technical specs. 
Build/manage Gen AI apps using Azure OpenAI (text,image,video use cases) 
Ensure data privacy/security compliance when handling sensitive info 
Monitor & maintain AI solutions for performance/reliability 
Stay current on Azure AI updates and industry trends 
Run internal workshops/training to drive AI adoption 

Must-haves:
6-8 yrs relevant experience in Azure cloud + Python 
In depth knowledge of OpenAI/ChatGPT LLMs 
1+ yr hands-on experience designing/implementing Gen AI solutions specifically on Azure 
Strong Python - NLP techniques (tokenization, sentiment analysis, text classification, word embeddings), Pandas, data modeling 
Hands-on RAG experience - chatbot development using Azure AI search+azure storage 
Azure Cognitive services - Text analytics, translator text, form recognizer 
Containerization - Docker, kubernetes + version control (GitHub/GitLab) 
Basic Azure networking - VNet, Subnet, Firewall, Load Balancers, ExpressRoute """

# ---------------------------------------------------------
# Sidebar UI
# ---------------------------------------------------------
with st.sidebar:
    st.header("Configuration")
    st.info("⚡ Groq API Key and Master Resume are pre-loaded.")

company_name = st.text_input("Enter Company Name", value="MichaelPage")

# 1. Default Text added in the Job Description UI
job_description = st.text_area("Paste target Job Description", value=DEFAULT_JD, height=250)

# ---------------------------------------------------------
# Document Extraction & Structural Detection
# ---------------------------------------------------------
def extract_clean_text(file_path):
    doc = Document(file_path)
    return "\n".join([p.text for p in doc.paragraphs if p.text.strip()])
    """
    Identifies job titles, dates, locations, company headers, 
    and underlined project titles to prevent replacing them as bullets.
    """
    text_clean = paragraph.text.strip()
    if not text_clean:
        return True
    
    # Check for company matches
    if identify_company_header(text_clean):
        return True
        
    # Check if the paragraph has underlined formatting (e.g. project headers)
    if is_paragraph_underlined(paragraph):
        return True

    # Check for date patterns (e.g. Oct 2024 - Present or 2019-2021)
    if re.search(r'\b(19|20)\d{2}\b', text_clean) and ("-" in text_clean or "–" in text_clean or "Present" in text_clean):
        return True

    # Short lines without period ending are usually section titles
    if len(text_clean) < 70 and not text_clean.endswith('.'):
        return True

    return False

def extract_structured_original_map(file_path):

        # def extract_structured_original_map(file):
    """
    Extracts elements sequentially from the original document 
    to provide an exact baseline map for diff structural comparison.
    """
    doc = Document(file_path)
    original_map = {
    "summary": "",
    "skills": {},
    "experience": "",
    "education": "",
    "achievements": ""
    }

    current_section = None
    all_paras = [p.text.strip() for p in doc.paragraphs if p.text.strip()]
    # Extract original summary (usually first big paragraph after contact details)
    all_paras_sub = all_paras  # Display the first 20 paragraphs for inspection
    # for para in all_paras_sub:
        # print(f"Paragraph: '{para}'")  

    current_heading = None
    for p in all_paras_sub:
        # print("p:",p)
        # print("current_heading:", current_heading)
        if "SUMMARY" in p:
            # print("Found SUMMARY heading")
            current_heading = "SUMMARY"
            continue
        if "SKILLS" in p:
            # print("Found SKILLS heading")
            current_heading = "SKILLS"
            skills_map = {}
            continue
        if "EXPERIENCE" in p:
            # print("Found EXPERIENCE heading")
            current_heading = "EXPERIENCE"
            continue
        if "EDUCATION" in p:
            # print("Found EDUCATION heading")
            current_heading = "EDUCATION"
            continue
        if "ACHIEVEMENTS" in p:
            # print("Found ACHIEVEMENTS heading")
            current_heading = "ACHIEVEMENTS"
            continue
        if current_heading == "SUMMARY":
            original_map["summary"] = original_map["summary"] + " " + p
        if current_heading == "SKILLS":
            # 1. Split the text chunk cleanly by its newline characters
            lines = p.split('\n')
            for line in lines:
                line_clean = line.strip()
                if ":" in line_clean:
                    # 2. Split exactly at the first colon on THAT specific line
                    key, value = line_clean.split(":", 1)
                    # print(f"Extracted key: '{key.strip()}', value: '{value.strip()}'")
                    # 3. Store the clean variables into your map
                    skills_map[key.strip()] = value.strip()
            # print("Constructed skills_map:", skills_map)
            original_map["skills"] = skills_map
        if current_heading == "EXPERIENCE":
            bullet_clean = re.sub(r'^[-\s•*]+', '', p).strip()
            original_map["experience"] = original_map["experience"] + " " + p
        if current_heading == "EDUCATION":
            original_map["education"] = original_map["education"] + " " + p
        if current_heading == "ACHIEVEMENTS":
            original_map["achievements"] = original_map["achievements"] + " " + p
            
    return original_map

# ---------------------------------------------------------
# Formatting Engine
# ---------------------------------------------------------
def add_text_with_highlights(paragraph, text_block, keywords, force_bold=False):
    """
    Surgically injects text into a paragraph while highlighting 
    any matching ATS keywords in RED.
    """
    if not text_block:
        return
        
    # Create a regex pattern to catch any of the identified keywords (case-insensitive)
    # Sorting by length descending prevents shorter sub-words from cutting longer keywords early
    sorted_keywords = sorted(keywords, key=len, reverse=True)
    escaped_keywords = [re.escape(kw) for kw in sorted_keywords if kw.strip()]
    
    if not escaped_keywords:
        # No keywords to highlight, add text normally
        run = paragraph.add_run(text_block)
        run.font.name = 'Spectral'
        run.font.size = Pt(10)
        return

    pattern = re.compile(r'\b(' + '|'.join(escaped_keywords) + r')\b', re.IGNORECASE)
    
    # Split text block into matching parts and non-matching parts
    parts = pattern.split(text_block)
    
    for part in parts:
        if not part:
            continue
        run = paragraph.add_run(part)
        run.font.name = 'Spectral'
        run.font.size = Pt(10)
        
        # If this part matches a keyword, paint it Red
        if pattern.match(part):
            run.font.color.rgb = RGBColor(255, 0, 0)

def process_resume_template(original_file, structured_data):
    doc = Document(original_file)

    # Extract the keywords list to use for highlighters
    keywords = structured_data.get("identified_keywords", [])

    # -------------------------------------------------------------
    # 1. UPDATE PROFESSIONAL SUMMARY
    # -------------------------------------------------------------
    summary_text = structured_data.get("summary", "")
    if summary_text:
        for idx, p in enumerate(doc.paragraphs):
            is_summary_para = idx == 4 if len(doc.paragraphs) > 4 else False
            if "AI leader with 10+ years" in p.text or ("SUMMARY" not in p.text and p.text.strip() and len(p.text) > 100 and is_summary_para):
                
                original_style = p.style
                original_alignment = p.alignment
                p.text = "" 
                p.style = original_style
                p.alignment = original_alignment
                
                add_text_with_highlights(p, summary_text, keywords)
                break

    # -------------------------------------------------------------
    # 2. UPDATE SKILLS SECTION (Handles the single squished paragraph)
    # -------------------------------------------------------------
    skills_data = structured_data.get("skills", {})
    if "tailored_skills" in skills_data:
        skills_data = skills_data["tailored_skills"]

    for p in doc.paragraphs:
        if "Agentic AI & Gen AI" in p.text:
            original_style = p.style
            original_alignment = p.alignment
            
            p.text = ""  # Clear paragraph ONCE
            p.style = original_style
            p.alignment = original_alignment
            
            # Build all skill subsections sequentially inside this single paragraph
            for i, (category, new_skills) in enumerate(skills_data.items()):
                # Add a clean line break before every category after the first one
                if i > 0:
                    r_break = p.add_run("\n")
                    r_break.font.name = 'Spectral'
                    r_break.font.size = Pt(10)
                
                # Add the Subsection Category Header (BOLD, Spectral 10)
                r1 = p.add_run(f"{category}: ")
                r1.bold = True
                r1.font.name = 'Spectral'
                r1.font.size = Pt(10)

                # Add skills payload ONCE with red keyword coloring
                add_text_with_highlights(p, str(new_skills), keywords)

    # -------------------------------------------------------------
    # 3. UPDATE WORK EXPERIENCE BULLETS
    # -------------------------------------------------------------
    raw_bullets = structured_data.get("experience_bullets", [])
    exp_bullets = []
    for b in raw_bullets:
        if isinstance(b, dict):
            exp_bullets.append(b.get("tailored_bullet", b.get("original_bullet", "")))
        else:
            exp_bullets.append(str(b))

    exp_idx = 0
    current_section = None
    
    skip_keywords = ["PROFESSIONAL EXPERIENCE", "EXL service", "FIDELITY international", "MARUTI SUZUKI", "Tata Consultancy Services"]

    for p in doc.paragraphs:
        text_strip = p.text.strip()
        
        # Section State Tracking Gates
        if "PROFESSIONAL EXPERIENCE" in text_strip:
            current_section = "EXPERIENCE"
            continue
        elif "EDUCATION" in text_strip or "ACHIEVEMENTS" in text_strip:
            current_section = None
            
        if current_section == "EXPERIENCE" and text_strip:
            # Skip metadata lines (company names, section titles)
            if any(kw.lower() in text_strip.lower() for kw in skip_keywords):
                continue
            
            # Skip job metadata lines (containing standard role keywords and dates)
            if any(role in text_strip for role in ["Lead", "Specialist", "Manager", "Engineer", "Present", "2021", "2019", "2024"]):
                continue
            
            # Protect underlined project headers
            if p.runs and p.runs[0].underline:
                continue

            # Process valid description blocks across ALL companies
            if exp_idx < len(exp_bullets):
                # Clean out pre-existing bullet symbols if present
                bullet_text = re.sub(r'^[-\s•*]+', '', exp_bullets[exp_idx]).strip()
                
                original_style = p.style
                original_alignment = p.alignment
                p.text = "" 
                p.style = original_style
                p.alignment = original_alignment
                
                # Append visual bullet symbol
                r_bullet = p.add_run("")
                r_bullet.font.name = 'Spectral'
                r_bullet.font.size = Pt(10)

                # Append description text ONCE with red keyword highlights
                add_text_with_highlights(p, bullet_text, keywords)
                
                exp_idx += 1

    # -------------------------------------------------------------
    # 4. EXPORT FILE TO MEMORY STREAM
    # -------------------------------------------------------------
    bio = io.BytesIO()
    doc.save(bio)
    bio.seek(0)
    return bio

# ---------------------------------------------------------
# Resilient JSON Parsing Layer
# ---------------------------------------------------------
def clean_and_parse_json(raw_str):
    processed = raw_str.replace('\\n', '\n').replace('\\"', '"').strip()
    if "content=" in processed:
        match = re.search(r'content=["\'](\{.*?)["\']', processed, re.DOTALL)
        if match: processed = match.group(1)
            
    start_idx = processed.find("{")
    if start_idx != -1: processed = processed[start_idx:]
    processed = re.sub(r'\\+(?=["\'\]}])', '', processed)
    processed = re.sub(r'\\+$', '', processed)

    brackets, in_string, escape, clean_index = [], False, False, 0
    for i, char in enumerate(processed):
        if escape:
            escape = False
            continue
        if char == '\\':
            escape = True
            continue
        if char == '"':
            in_string = not in_string
            continue
        if not in_string:
            if char in ['{', '[']: brackets.append(char)
            elif char == '}': 
                if brackets and brackets[-1] == '{': brackets.pop()
            elif char == ']': 
                if brackets and brackets[-1] == '[': brackets.pop()
        clean_index = i

    processed = processed[:clean_index + 1].strip()
    if in_string: processed += '"'
    while brackets:
        open_bracket = brackets.pop()
        processed += '}' if open_bracket == '{' else ']'

    try:
        return json.loads(processed)
    except json.JSONDecodeError:
        return ast.literal_eval(processed)

# ---------------------------------------------------------
# Execution Flow
# ---------------------------------------------------------
if st.button("Tailor Full Resume Architecture & Display Comparison"):
    if not job_description.strip():
        st.error("Please paste the target job description.")
    else:
        with st.spinner("Processing company-isolated tailoring pipeline..."):
            try:
                client = Groq(api_key=GROQ_API_KEY)
                resume_text = extract_clean_text(HARDCODED_RESUME_PATH)
                original_data = extract_structured_original_map(HARDCODED_RESUME_PATH)
                
                json_prompt = """
                    You are an expert ATS Resume Optimizer. Update the provided resume to match the Job Description by inserting 10-30 target keywords into the Summary, Skills, and Experience sections. 

                CRITICAL EXECUTION RULES:
                1. DO NOT GENERALIZE. Retain the exact original business lines, project details, specialized components (e.g., specific reports, tools), and performance metrics. Do not replace accomplishments with generic fluff.
                2. NO SKILL REPETITION. Each keyword or skill must appear exactly ONCE across the entire tailored 'skills' dictionary. Do not duplicate skills across or within categories.
                3. PERFECT FORMATTING. Every item in the 'tailored_skills' lists must be strictly separated by a comma and a space (e.g., "Skill A, Skill B, Skill C"). Do not append words without proper punctuation.
                4. STRICT JSON OUTPUT. Return ONLY a valid JSON object matching the schema below. No conversational text or markdown code block backticks outside the raw JSON.

                Output JSON Schema:
                {
                    "identified_keywords": ["keyword1", "keyword2", "... up to 30 keywords extracted from JD"],
                    "summary": "Tailored summary paragraph naturally integrating keywords without changing career history.",
                    "skills": {
                        "original_skills": {
                            "Agentic AI & Gen AI": "original text here",
                            "Machine Learning & Deep Learning": "original text here",
                            "Data & Analytics": "original text here",
                            "ML Ops & Cloud": "original text here",
                            "Libraries & Tools": "original text here"
                        },
                        "tailored_skills": {
                            "Agentic AI & Gen AI": "Keywords woven in. STRICTLY comma-separated. Absolutely zero duplicate skills.",
                            "Machine Learning & Deep Learning": "Keywords woven in. STRICTLY comma-separated. Absolutely zero duplicate skills.",
                            "Data & Analytics": "Keywords woven in. STRICTLY comma-separated. Absolutely zero duplicate skills.",
                            "ML Ops & Cloud": "Keywords woven in. STRICTLY comma-separated. Absolutely zero duplicate skills.",
                            "Libraries & Tools": "Keywords woven in. STRICTLY comma-separated. Absolutely zero duplicate skills."
                        }
                    },
                    "experience_bullets": [
                        {
                            "original_bullet": "Exact original bullet from resume",
                            "tailored_bullet": "Updated bullet. MUST preserve original project domain, problem statement, exact tools, and metrics, seamlessly blending in new keywords."
                        }
                    ]
                }
                """
                json_prompt += "\n\nRESUME MASTER TEXT:\n" + resume_text
                json_prompt += "\n\nTARGET JOB DESCRIPTION:\n" + job_description

                completion = client.chat.completions.create(
                    model="llama-3.3-70b-versatile",
                    messages=[
                        {"role": "system", "content": "You are an assistant designed to output data strictly inside valid JSON format objects."},
                        {"role": "user", "content": json_prompt}
                    ],
                    temperature=0.15,
                    max_tokens=4000,
                    response_format={"type": "json_object"}
                )
                
                raw_json = completion.choices[0].message.content
                structured_data = clean_and_parse_json(raw_json)
                
                final_docx = process_resume_template(HARDCODED_RESUME_PATH, structured_data)
                
                clean_company_slug = re.sub(r'[^a-zA-Z0-9_-]', '', company_name.strip()) or "Company"
                download_filename = f"Tailored_Resume_{clean_company_slug}.docx"

                st.success(f"Resume tailored successfully for {company_name}!")
                st.download_button(
                    label=f"Download {download_filename}",
                    data=final_docx,
                    file_name=download_filename,
                    mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document"
                )
                
                # ---------------------------------------------------------
                # COMPARISON UI DISPLAY
                # ---------------------------------------------------------
                st.markdown("---")
                st.header("📋 Changed Sections Comparison")

                # 1. Summary
                orig_summary = original_data.get("summary", "").strip()
                tailored_summary = structured_data.get("summary", "").strip()
                
                if tailored_summary and tailored_summary != orig_summary:
                    st.subheader("1. Professional Summary")
                    col1, col2 = st.columns(2)
                    with col1:
                        st.markdown("**Original Summary:**")
                        st.info(orig_summary or "N/A")
                    with col2:
                        st.markdown("**Tailored Summary:**")
                        st.success(tailored_summary)
                    st.markdown("---")

                # 2. Skills
                st.subheader("2. Modified Technical Skills")
                new_skills_map = structured_data.get("skills", {})
                if "tailored_skills" in new_skills_map:
                    new_skills_map = new_skills_map["tailored_skills"]

                for key, old_val in original_data.get("skills", {}).items():
                    new_val = new_skills_map.get(key, "").strip()
                    if new_val and new_val != old_val.strip():
                        st.markdown(f"#### Category: {key}")
                        col_sk1, col_sk2 = st.columns(2)
                        with col_sk1:
                            st.info(old_val)
                        with col_sk2:
                            st.success(new_val)

                st.markdown("---")

                # 3. Work Experience Comparison By Company
                st.subheader("3. Modified Experience Bullets (Grouped by Company)")
                print(f"Structured Data for Experience Bullets: {structured_data.items()}")
                print(f"Keys in Structured Data: {list(structured_data.keys())}")
                if "experience_bullets" in structured_data.keys():
                    for bullet_pair in structured_data.get("experience_bullets", []):
                        original_bullet = bullet_pair.get("original_bullet", "").strip()
                        tailored_bullet = bullet_pair.get("tailored_bullet", "").strip()
                        print(f"Original Bullet: {original_bullet}")
                        print(f"Tailored Bullet: {tailored_bullet}")
                        if original_bullet and tailored_bullet and original_bullet != tailored_bullet:
                            col_sk1, col_sk2 = st.columns(2)
                            with col_sk1:
                                st.info(original_bullet)
                            with col_sk2:
                                st.success(tailored_bullet)

            except Exception as e:
                st.error("An Exception Occurred in the Execution Pipeline")
                st.code(traceback.format_exc(), language="python")
