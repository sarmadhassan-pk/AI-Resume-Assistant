import io
import os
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
@import url('https://fonts.googleapis.com/css2?family=Inter:wght@400;500;600;700&family=Plus+Jakarta+Sans:wght@600;700&display=swap');

:root {
  color-scheme: light;
}

html, body, [class*="css"] {
  font-family: 'Inter', sans-serif;
  color: #0f172a;
}

.stApp {
  background-color: #f8fafc;
}

[data-testid="stHeader"] {
  background-color: rgba(248, 250, 252, 0.9);
  backdrop-filter: blur(8px);
}

.block-container {
  padding-top: 3rem;
  padding-bottom: 3rem;
  max-width: 1180px;
}

h1, h2, h3, h4 {
  font-family: 'Plus Jakarta Sans', sans-serif !important;
  color: #0f172a !important;
  letter-spacing: -0.02em;
}

/* Labels & captions */
label, .stMarkdown p, .stCaption {
  color: #334155 !important;
}

/* Native containers used as cards */
[data-testid="stVerticalBlockBorderWrapper"] {
  background-color: #ffffff;
  border: 1px solid #e2e8f0 !important;
  border-radius: 14px !important;
  box-shadow: 0 1px 3px rgba(15, 23, 42, 0.04);
}

/* Inputs & Textareas */
.stTextInput input, .stTextArea textarea {
  background-color: #ffffff !important;
  color: #0f172a !important;
  border: 1px solid #cbd5e1 !important;
  border-radius: 8px !important;
}

.stTextInput input::placeholder, .stTextArea textarea::placeholder {
  color: #94a3b8 !important;
}

/* Selectbox */
[data-baseweb="select"] > div {
  background-color: #ffffff !important;
  color: #0f172a !important;
  border: 1px solid #cbd5e1 !important;
  border-radius: 8px !important;
}

/* File Uploader */
[data-testid="stFileUploaderDropzone"] {
  background-color: #f8fafc !important;
  border: 1.5px dashed #cbd5e1 !important;
  border-radius: 10px !important;
  color: #334155 !important;
}

[data-testid="stFileUploaderDropzone"] button {
  background-color: #ffffff !important;
  color: #0f172a !important;
  border: 1px solid #cbd5e1 !important;
}

/* Sidebar */
[data-testid="stSidebar"] {
  background-color: #ffffff !important;
  border-right: 1px solid #e2e8f0;
}

/* Buttons */
div.stButton > button[kind="primary"] {
  background-color: #4f46e5 !important;
  color: #ffffff !important;
  border: none !important;
  border-radius: 8px !important;
  font-weight: 600 !important;
  padding: 0.55rem 1.2rem !important;
}

div.stButton > button[kind="primary"]:hover {
  background-color: #4338ca !important;
}

div.stButton > button[kind="secondary"] {
  background-color: #ffffff !important;
  color: #0f172a !important;
  border: 1px solid #cbd5e1 !important;
  border-radius: 8px !important;
  font-weight: 500 !important;
}

div.stButton > button[kind="secondary"]:hover {
  background-color: #f1f5f9 !important;
  border-color: #94a3b8 !important;
}

/* Tabs */
.stTabs [data-baseweb="tab-list"] {
  gap: 0.5rem;
  border-bottom: 1px solid #e2e8f0;
}

.stTabs [data-baseweb="tab"] {
  color: #64748b !important;
  font-weight: 600;
  padding: 0.6rem 1rem;
}

.stTabs [aria-selected="true"] {
  color: #4f46e5 !important;
  border-bottom-color: #4f46e5 !important;
}

/* Custom Hero & Badges */
.hero-card {
  background: #ffffff;
  border: 1px solid #e2e8f0;
  border-left: 5px solid #4f46e5;
  border-radius: 14px;
  padding: 1.5rem 1.75rem;
  margin-bottom: 1.25rem;
  box-shadow: 0 1px 3px rgba(15, 23, 42, 0.04);
}

.hero-kicker {
  font-size: 0.76rem;
  font-weight: 700;
  letter-spacing: 0.08em;
  text-transform: uppercase;
  color: #4f46e5;
  margin-bottom: 0.3rem;
}

.hero-title {
  font-size: 1.95rem;
  font-weight: 700;
  color: #0f172a;
  margin: 0 0 0.35rem 0;
  line-height: 1.2;
}

.hero-subtitle {
  font-size: 0.98rem;
  color: #475569;
  margin: 0;
}

.step-label {
  font-size: 0.75rem;
  font-weight: 700;
  text-transform: uppercase;
  letter-spacing: 0.06em;
  color: #4f46e5;
  margin-bottom: 0.15rem;
}

.status-row {
  display: flex;
  flex-wrap: wrap;
  gap: 0.6rem;
  margin: 0.75rem 0 1.5rem 0;
}

.status-chip {
  display: inline-flex;
  align-items: center;
  gap: 0.4rem;
  padding: 0.38rem 0.85rem;
  border-radius: 999px;
  font-size: 0.84rem;
  font-weight: 600;
  background: #ffffff;
  color: #475569;
  border: 1px solid #cbd5e1;
}

.status-chip.done {
  background: #ecfdf5;
  color: #065f46;
  border-color: #6ee7b7;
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
    with st.container(border=True):
        col_title, col_dl, col_clr = st.columns([3.2, 1.1, 0.8])
        with col_title:
            st.markdown(f"### {title}")
        with col_dl:
            st.download_button(
                "Download .md",
                data=content.encode("utf-8"),
                file_name=f"{key}.md",
                mime="text/markdown",
                key=f"download_{key}",
                use_container_width=True,
            )
        with col_clr:
            if st.button("Clear", key=f"clear_{key}", use_container_width=True):
                st.session_state.pop(f"result_{key}", None)
                st.rerun()
        st.divider()
        st.markdown(content)


# ---------------------------- Session Defaults ---------------------------
if "sample_loaded" not in st.session_state:
    st.session_state["sample_loaded"] = False

# ---------------------------- Sidebar ------------------------------------
with st.sidebar:
    st.markdown("## CareerCraft AI")
    st.caption("Practical AI-powered career copilot")
    st.divider()

    st.markdown("### Groq Connection")
    default_key = get_default_api_key()
    api_key = st.text_input(
        "Groq API key",
        value=default_key,
        type="password",
        placeholder="gsk_...",
        help="Get an API key from console.groq.com. Used only for this session.",
    )
    model = st.selectbox(
        "AI model",
        ["llama-3.3-70b-versatile", "openai/gpt-oss-120b"],
        index=0,
        help="Choose a model available to your Groq account.",
    )

    st.divider()
    st.markdown("### Quick Test")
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

    st.divider()
    st.caption("Privacy tip: remove sensitive personal details before uploading.")

# ---------------------------- Hero ---------------------------------------
st.markdown("""
<div class="hero-card">
  <div class="hero-kicker">Career Tools · Powered by Groq</div>
  <div class="hero-title">Make your next move count.</div>
  <p class="hero-subtitle">Get clear resume feedback, check keyword alignment, and prepare a stronger application.</p>
</div>
""", unsafe_allow_html=True)

# ---------------------------- Inputs -------------------------------------
left, right = st.columns([1, 1], gap="large")

with left:
    with st.container(border=True):
        st.markdown('<div class="step-label">Step 1</div>', unsafe_allow_html=True)
        st.markdown("### Your Resume")
        uploaded = st.file_uploader(
            "Upload a resume (PDF, DOCX, TXT)",
            type=["pdf", "docx", "txt"],
        )
        if uploaded:
            try:
                resume_text = extract_text(uploaded)
                if resume_text.strip():
                    st.success(f"Loaded {uploaded.name} ({len(resume_text):,} characters)")
                    with st.expander("Preview extracted resume text"):
                        st.text(resume_text[:4000] + ("\n...[truncated]" if len(resume_text) > 4000 else ""))
                else:
                    st.warning("No selectable text found. If this is a scanned PDF, run OCR first.")
            except Exception as exc:
                resume_text = ""
                st.error(f"Could not read this file: {exc}")
        elif st.session_state["sample_loaded"]:
            resume_text = SAMPLE_RESUME
            st.info("Using sample resume: Alex Rivera (Data Analyst)")
            with st.expander("Preview sample resume"):
                st.text(resume_text)
        else:
            resume_text = ""
            st.caption("Upload a file above, or click **Load sample resume & job** in the sidebar.")

with right:
    with st.container(border=True):
        st.markdown('<div class="step-label">Step 2</div>', unsafe_allow_html=True)
        st.markdown("### Target Role")
        c1, c2 = st.columns(2)
        with c1:
            job_title = st.text_input("Job title", key="job_title_input", placeholder="e.g. Junior Data Analyst")
        with c2:
            company = st.text_input("Company (optional)", key="company_input", placeholder="e.g. Acme Analytics")
        job_description = st.text_area(
            "Job description",
            key="jd_input",
            height=155,
            placeholder="Paste the responsibilities, requirements, and skills from the job posting...",
        )

# ---------------------------- Status Bar ---------------------------------
has_key = bool(api_key and api_key.strip())
has_resume = bool(resume_text and resume_text.strip())
has_jd = bool(job_description and job_description.strip())

st.markdown(f"""
<div class="status-row">
  <span class="status-chip {'done' if has_key else ''}">{'Ready:' if has_key else 'Pending:'} Groq API Key</span>
  <span class="status-chip {'done' if has_resume else ''}">{'Ready:' if has_resume else 'Pending:'} Resume</span>
  <span class="status-chip {'done' if has_jd else ''}">{'Ready:' if has_jd else 'Optional:'} Job Description</span>
</div>
""", unsafe_allow_html=True)

# ---------------------------- Tools --------------------------------------
st.markdown('<div class="step-label">Step 3</div>', unsafe_allow_html=True)
st.markdown("### Choose Your Career Tool")

tab1, tab2, tab3, tab4 = st.tabs([
    "Resume Review",
    "ATS Match",
    "Tailor Resume",
    "Interview Prep",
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
        with st.spinner(f"Preparing your {task_name.lower()}..."):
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
    st.caption("Review your resume for clarity, impact, structure, and credibility. Job description is optional.")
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
    st.caption("Compare your resume against the job description. Keyword coverage is a practical estimate, not a real ATS score.")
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
    st.caption("Create targeted wording for the role while keeping your real experience intact.")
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
    st.caption("Practice likely questions for the role and prepare evidence-based STAR answers.")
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

st.divider()
st.caption("CareerCraft AI · Built with Streamlit + Groq · Verify every detail before applying.")
