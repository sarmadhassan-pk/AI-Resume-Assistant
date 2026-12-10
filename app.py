import io
import os
from typing import Optional

import streamlit as st
from groq import Groq
from pypdf import PdfReader
from docx import Document

# ---------------------------- Page setup ---------------------------------
st.set_page_config(
    page_title="CareerCraft AI | Resume Assistant",
    page_icon="✨",
    layout="wide",
    initial_sidebar_state="expanded",
)

# ---------------------------- Sample Data --------------------------------
SAMPLE_RESUME = """ALEX RIVERA
Austin, TX | alex.rivera@email.com | linkedin.com/in/alexrivera

SUMMARY
Detail-oriented Data Analyst with 2+ years of experience turning raw operational data into actionable dashboards using SQL, Python, and Tableau.

EXPERIENCE
Junior Data Analyst — BrightPath Logistics (2024–Present)
- Built automated SQL and Python pipelines that reduced weekly reporting time by 40%.
- Created 6 interactive Tableau dashboards tracking on-time delivery and fleet utilization.
- Partnered with operations managers to identify bottlenecks, improving route efficiency by 12%.

Data Intern — FinServe Corp (2023–2024)
- Cleaned and validated customer transaction datasets (100k+ rows) using pandas.
- Assisted senior analysts with A/B test analysis and monthly KPI decks.

SKILLS
SQL (PostgreSQL), Python (pandas, numpy), Tableau, Excel, A/B Testing, Data Cleaning

EDUCATION
B.S. in Statistics — University of Texas at Austin (2023)
"""

SAMPLE_JOB_TITLE = "Data Analyst"
SAMPLE_COMPANY = "Acme Analytics"
SAMPLE_JD = """We are looking for a Data Analyst to join our Product Analytics team.
Responsibilities:
- Write clean SQL queries to extract and model product usage data.
- Build self-serve dashboards in Tableau or Looker for cross-functional stakeholders.
- Partner with Product Managers to design and evaluate A/B tests.
- Automate recurring reports using Python.

Requirements:
- 1-3 years of experience in a data or business analyst role.
- Strong proficiency in SQL and Python (pandas).
- Experience with BI tools (Tableau, Looker, or Power BI).
- Clear communication skills and ability to translate data into business recommendations."""

# ---------------------------- Styling ------------------------------------
st.markdown("""
<style>
@import url('https://fonts.googleapis.com/css2?family=DM+Sans:wght@400;500;600;700&family=Space+Grotesk:wght@500;600;700&display=swap');

:root {
  --bg: #080d19;
  --panel: rgba(17, 27, 49, 0.78);
  --panel-strong: #111b31;
  --ink: #eaf0ff;
  --muted: #9ba9c7;
  --line: rgba(151, 170, 214, 0.18);
  --accent: #8b7cff;
  --accent-2: #31cdbe;
}

html, body, [class*="css"] {
  font-family: 'DM Sans', sans-serif;
}

.stApp {
  background: radial-gradient(ellipse at 12% 0%, #1b2850 0%, #0a1020 45%, #080d19 100%);
  color: var(--ink);
}

.block-container {
  padding-top: 1.6rem;
  padding-bottom: 2.5rem;
  max-width: 1240px;
}

h1, h2, h3 {
  font-family: 'Space Grotesk', sans-serif !important;
  letter-spacing: -0.025em;
}

.hero {
  padding: 1.6rem 1.9rem;
  border: 1px solid var(--line);
  border-radius: 20px;
  background: linear-gradient(120deg, rgba(139, 124, 255, 0.18), rgba(49, 205, 190, 0.08));
  margin-bottom: 1.1rem;
}

.eyebrow {
  color: #b4aaff;
  font-size: 0.74rem;
  font-weight: 700;
  letter-spacing: 0.15em;
  text-transform: uppercase;
}

.hero h1 {
  font-size: 2.35rem;
  margin: 0.25rem 0 0.35rem;
  line-height: 1.15;
}

.hero p {
  color: #c5d0ea;
  margin: 0;
  font-size: 1rem;
}

.status-bar {
  display: flex;
  flex-wrap: wrap;
  gap: 0.65rem;
  margin-bottom: 1.25rem;
}

.pill {
  display: inline-flex;
  align-items: center;
  gap: 0.4rem;
  padding: 0.38rem 0.8rem;
  border-radius: 999px;
  font-size: 0.82rem;
  font-weight: 600;
  border: 1px solid var(--line);
  background: rgba(17, 27, 49, 0.75);
  color: var(--muted);
}

.pill.ready {
  border-color: rgba(49, 205, 190, 0.45);
  background: rgba(49, 205, 190, 0.12);
  color: #8cf2e6;
}

.card {
  background: var(--panel);
  border: 1px solid var(--line);
  border-radius: 18px;
  padding: 1.25rem 1.35rem;
  margin-bottom: 1rem;
}

.step-badge {
  display: inline-block;
  font-size: 0.72rem;
  font-weight: 700;
  letter-spacing: 0.1em;
  text-transform: uppercase;
  color: #b4aaff;
  background: rgba(139, 124, 255, 0.14);
  border: 1px solid rgba(139, 124, 255, 0.3);
  padding: 0.2rem 0.55rem;
  border-radius: 6px;
  margin-bottom: 0.45rem;
}

.result-box {
  background: rgba(12, 20, 38, 0.85);
  border: 1px solid var(--line);
  border-radius: 16px;
  padding: 1.35rem 1.5rem;
  margin-top: 1rem;
}

div.stButton > button[kind="primary"] {
  background: linear-gradient(90deg, #8172ff, #4d9fff);
  border: 0;
  border-radius: 11px;
  color: #ffffff;
  font-weight: 700;
  padding: 0.6rem 1.2rem;
  transition: transform 0.12s ease, opacity 0.12s ease;
}

div.stButton > button[kind="primary"]:hover {
  transform: translateY(-1px);
  opacity: 0.95;
}

div.stButton > button {
  border-radius: 10px;
}

[data-testid="stSidebar"] {
  background: #0c1426;
  border-right: 1px solid var(--line);
}

[data-testid="stFileUploader"] {
  background: rgba(139, 124, 255, 0.05);
  border: 1px dashed rgba(160, 150, 255, 0.45);
  border-radius: 14px;
  padding: 0.5rem;
}

.stTextArea textarea, .stTextInput input {
  background: #0c1529 !important;
  color: #eaf0ff !important;
  border: 1px solid var(--line) !important;
  border-radius: 11px !important;
}

.stTabs [data-baseweb="tab-list"] {
  gap: 0.5rem;
}

.stTabs [data-baseweb="tab"] {
  color: #b7c4df;
  background: rgba(17, 27, 49, 0.55);
  border-radius: 10px 10px 0 0;
  padding: 0.55rem 1rem;
}

.stTabs [aria-selected="true"] {
  color: #ffffff !important;
  background: rgba(139, 124, 255, 0.2) !important;
}

.small-muted {
  color: var(--muted);
  font-size: 0.85rem;
}

hr {
  border-color: var(--line);
}
</style>
""", unsafe_allow_html=True)


# ---------------------------- Helpers ------------------------------------
def extract_text(uploaded_file) -> str:
    """Extract readable text from PDF, DOCX, or TXT uploads."""
    name = uploaded_file.name.lower()
    data = uploaded_file.getvalue()
    if name.endswith(".pdf"):
        reader = PdfReader(io.BytesIO(data))
        return "\n".join(page.extract_text() or "" for page in reader.pages)
    if name.endswith(".docx"):
        doc = Document(io.BytesIO(data))
        paragraphs = [p.text for p in doc.paragraphs if p.text.strip()]
        for table in doc.tables:
            for row in table.rows:
                paragraphs.append(" | ".join(cell.text.strip() for cell in row.cells if cell.text.strip()))
        return "\n".join(paragraphs)
    if name.endswith(".txt"):
        return data.decode("utf-8", errors="replace")
    raise ValueError("Unsupported file type. Please upload PDF, DOCX, or TXT.")


def get_default_api_key() -> str:
    try:
        secret_key = st.secrets.get("GROQ_API_KEY", "")
        if secret_key:
            return secret_key
    except Exception:
        pass
    return os.environ.get("GROQ_API_KEY", "")


def get_client(api_key: str) -> Groq:
    return Groq(api_key=api_key)


def ask_groq(client: Groq, model: str, system_prompt: str, user_prompt: str) -> str:
    response = client.chat.completions.create(
        model=model,
        temperature=0.35,
        max_tokens=3000,
        messages=[
            {"role": "system", "content": system_prompt},
            {"role": "user", "content": user_prompt},
        ],
    )
    return response.choices[0].message.content or "The model returned an empty response."


def render_result(title: str, content: str, key: str):
    st.markdown('<div class="result-box">', unsafe_allow_html=True)
    col_title, col_dl, col_clr = st.columns([3, 1.1, 0.8])
    with col_title:
        st.markdown(f"### {title}")
    with col_dl:
        st.download_button(
            "⬇️ Download .md",
            data=content.encode("utf-8"),
            file_name=f"{key}.md",
            mime="text/markdown",
            key=f"download_{key}",
            use_container_width=True,
        )
    with col_clr:
        if st.button("🗑️ Clear", key=f"clear_{key}", use_container_width=True):
            st.session_state.pop(f"result_{key}", None)
            st.rerun()
    st.markdown(content)
    st.markdown("</div>", unsafe_allow_html=True)


# ---------------------------- Session Defaults ---------------------------
if "sample_loaded" not in st.session_state:
    st.session_state["sample_loaded"] = False

# ---------------------------- Sidebar ------------------------------------
with st.sidebar:
    st.markdown("## ✨ CareerCraft AI")
    st.caption("Practical AI-powered career copilot")
    st.markdown("---")

    st.markdown("### 🔐 Groq Connection")
    default_key = get_default_api_key()
    api_key = st.text_input(
        "Groq API key",
        value=default_key,
        type="password",
        placeholder="gsk_…",
        help="Get an API key from console.groq.com. Used only for this session.",
    )
    model = st.selectbox(
        "AI model",
        ["llama-3.3-70b-versatile", "openai/gpt-oss-120b"],
        index=0,
        help="Choose a model available to your Groq account.",
    )

    st.markdown("---")
    st.markdown("### ⚡ Quick Test")
    if st.button("Load sample resume & job", use_container_width=True):
        st.session_state["sample_loaded"] = True
        st.session_state["job_title_input"] = SAMPLE_JOB_TITLE
        st.session_state["company_input"] = SAMPLE_COMPANY
        st.session_state["jd_input"] = SAMPLE_JD
        st.rerun()

    if st.session_state["sample_loaded"]:
        if st.button("Reset sample data", use_container_width=True):
            st.session_state["sample_loaded"] = False
            st.session_state["job_title_input"] = ""
            st.session_state["company_input"] = ""
            st.session_state["jd_input"] = ""
            st.rerun()

    st.markdown("---")
    st.caption("Privacy tip: remove sensitive personal details before uploading.")

# ---------------------------- Hero ---------------------------------------
st.markdown("""
<div class="hero">
  <div class="eyebrow">CAREER TOOLS · POWERED BY GROQ</div>
  <h1>Make your next move count. <span style="color:#b4aaff">✨</span></h1>
  <p>Get clear resume feedback, understand ATS alignment, and prepare a stronger application.</p>
</div>
""", unsafe_allow_html=True)

# ---------------------------- Inputs -------------------------------------
left, right = st.columns([1.02, 1], gap="large")

with left:
    st.markdown('<div class="card">', unsafe_allow_html=True)
    st.markdown('<div class="step-badge">Step 01</div>', unsafe_allow_html=True)
    st.markdown("### Your Resume")
    uploaded = st.file_uploader(
        "Upload a resume (PDF, DOCX, TXT)",
        type=["pdf", "docx", "txt"],
        label_visibility="collapsed",
    )
    if uploaded:
        try:
            resume_text = extract_text(uploaded)
            if resume_text.strip():
                st.success(f"Loaded **{uploaded.name}** · {len(resume_text):,} characters")
                with st.expander("Preview extracted resume text"):
                    st.text(resume_text[:4000] + ("\n…[truncated]" if len(resume_text) > 4000 else ""))
            else:
                st.warning("No selectable text found. If this is a scanned PDF, run OCR first.")
        except Exception as exc:
            resume_text = ""
            st.error(f"Could not read this file: {exc}")
    elif st.session_state["sample_loaded"]:
        resume_text = SAMPLE_RESUME
        st.info("Using **Sample Resume (Alex Rivera — Data Analyst)**")
        with st.expander("Preview sample resume"):
            st.text(resume_text)
    else:
        resume_text = ""
        st.caption("Upload your resume above, or click **Load sample resume & job** in the sidebar.")
    st.markdown("</div>", unsafe_allow_html=True)

with right:
    st.markdown('<div class="card">', unsafe_allow_html=True)
    st.markdown('<div class="step-badge">Step 02</div>', unsafe_allow_html=True)
    st.markdown("### Target Role")
    c1, c2 = st.columns(2)
    with c1:
        job_title = st.text_input("Job title", key="job_title_input", placeholder="e.g. Junior Data Analyst")
    with c2:
        company = st.text_input("Company (optional)", key="company_input", placeholder="e.g. Acme Analytics")
    job_description = st.text_area(
        "Job description",
        key="jd_input",
        height=165,
        placeholder="Paste the responsibilities, requirements, and skills from the job advert…",
    )
    st.markdown("</div>", unsafe_allow_html=True)

# ---------------------------- Status Bar ---------------------------------
has_key = bool(api_key and api_key.strip())
has_resume = bool(resume_text and resume_text.strip())
has_jd = bool(job_description and job_description.strip())

st.markdown(f"""
<div class="status-bar">
  <span class="pill {'ready' if has_key else ''}">{'✓' if has_key else '○'} Groq API Key</span>
  <span class="pill {'ready' if has_resume else ''}">{'✓' if has_resume else '○'} Resume Loaded</span>
  <span class="pill {'ready' if has_jd else ''}">{'✓' if has_jd else '○'} Target Job Description</span>
</div>
""", unsafe_allow_html=True)

# ---------------------------- Tools --------------------------------------
st.markdown('<div class="step-badge">Step 03</div>', unsafe_allow_html=True)
st.markdown("### Choose Your Career Tool")

tab1, tab2, tab3, tab4 = st.tabs([
    "🧭 Resume Review",
    "🎯 ATS Match",
    "✍️ Tailor Resume",
    "🎤 Interview Prep",
])

SYSTEM = """You are CareerCraft AI, a careful professional resume and career assistant.
Be specific, constructive, honest, and concise. Never invent qualifications, employers,
degrees, dates, metrics, or achievements. Clearly label assumptions. Use Markdown headings
and bullets. Preserve the candidate's actual experience and do not claim a guaranteed ATS score
or job outcome. Avoid asking for sensitive personal data."""


def run_task(task_name: str, instruction: str, result_key: str):
    if not has_key:
        st.error("Add your Groq API key in the sidebar first.")
        return
    if not has_resume:
        st.error("Upload a readable resume (or load the sample) first.")
        return
    if task_name != "Resume review" and not has_jd:
        st.error("Paste the target job description first.")
        return
    try:
        with st.spinner(f"CareerCraft is preparing your {task_name.lower()}…"):
            client = get_client(api_key.strip())
            prompt = f"""TASK: {task_name}
CANDIDATE JOB TITLE: {job_title or 'Not specified'}
COMPANY: {company or 'Not specified'}
JOB DESCRIPTION:
{job_description or 'Not supplied'}

RESUME:
{resume_text[:24000]}

INSTRUCTIONS:
{instruction}

If the resume is longer than the supplied text, state that the analysis is based on the extracted portion.
"""
            result = ask_groq(client, model, SYSTEM, prompt)
        st.session_state[f"result_{result_key}"] = result
    except Exception as exc:
        st.error(f"Groq request failed: {exc}")
        st.caption("Check your API key, model availability, internet connection, and Groq usage limits.")


with tab1:
    st.markdown("Review your resume for clarity, impact, structure, and credibility. *(Job description optional)*")
    if st.button("Review my resume", type="primary", key="review_btn"):
        run_task("Resume review", """Assess the resume. Return:
1. Overall first impression.
2. Five strongest points.
3. Highest-priority weaknesses (ranked).
4. Section-by-section improvements.
5. Rewritten professional summary using only provided facts.
6. A practical 5-step action plan.
Do not provide a numeric score unless you explain that it is a subjective heuristic.""", "resume_review")
    if st.session_state.get("result_resume_review"):
        render_result("Your Resume Review", st.session_state["result_resume_review"], "resume_review")

with tab2:
    st.markdown("Compare your resume against the job description. Treats keyword coverage as a practical estimate, not a real ATS.")
    if st.button("Analyze ATS alignment", type="primary", key="ats_btn"):
        run_task("ATS alignment analysis", """Compare the resume with the job description. Return:
1. A clearly labelled estimated alignment score out of 100 and explain the heuristic used.
2. A table of important job keywords/skills with status: Evident, Partial, or Missing.
3. Relevant experience already demonstrated.
4. Gaps to address honestly.
5. Specific edits that could improve alignment without keyword stuffing.
6. A tailored headline and summary.
Never imply access to an actual employer ATS.""", "ats_alignment")
    if st.session_state.get("result_ats_alignment"):
        render_result("ATS Alignment Report", st.session_state["result_ats_alignment"], "ats_alignment")

with tab3:
    st.markdown("Create targeted wording for the role while keeping your real experience intact.")
    tailor_style = st.selectbox(
        "Writing style",
        ["Professional and concise", "Achievement-focused", "Early-career / entry-level"],
        key="tailor_style",
    )
    if st.button("Tailor my resume", type="primary", key="tailor_btn"):
        run_task("Resume tailoring", f"""Rewrite the resume for the target job, using this style: {tailor_style}.
Return:
1. A targeted professional headline.
2. A tailored professional summary.
3. Improved experience bullets, using strong verbs and measurable outcomes only where the source supports them.
4. Relevant skills to emphasize (only if supported by the resume).
5. A short list of missing facts the candidate could add if true.
Keep names, dates, qualifications, and employers unchanged. Do not fabricate metrics or experience.""", "tailored_resume")
    if st.session_state.get("result_tailored_resume"):
        render_result("Tailored Resume Suggestions", st.session_state["result_tailored_resume"], "tailored_resume")

with tab4:
    st.markdown("Practice likely questions for the role and prepare evidence-based STAR answers.")
    if st.button("Generate interview prep", type="primary", key="interview_btn"):
        run_task("Interview preparation", """Generate:
1. Eight likely interview questions based on this job description and resume.
2. For each, explain what the interviewer is assessing.
3. Suggest a STAR answer outline using only evidence in the resume; flag where details are missing.
4. Five thoughtful questions the candidate can ask the interviewer.
5. A concise 30-second introduction.
Do not invent stories or achievements.""", "interview_prep")
    if st.session_state.get("result_interview_prep"):
        render_result("Interview Preparation Pack", st.session_state["result_interview_prep"], "interview_prep")

st.markdown("---")
st.markdown("""
<div class="small-muted" style="text-align:center;padding:.4rem 0 1rem">
  CareerCraft AI · Built with Streamlit + Groq · AI outputs can be inaccurate; verify every detail before applying.
</div>
""", unsafe_allow_html=True)
