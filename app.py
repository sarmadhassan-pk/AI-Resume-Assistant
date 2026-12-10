import io
import os
import json
import re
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

st.markdown("""
<style>
@import url('https://fonts.googleapis.com/css2?family=DM+Sans:wght@400;500;600;700&family=Space+Grotesk:wght@500;600;700&display=swap');
:root { --ink:#eaf0ff; --muted:#9ba9c7; --panel:#111b31; --line:rgba(151,170,214,.17); --accent:#8b7cff; }
html, body, [class*="css"] { font-family:'DM Sans',sans-serif; }
.stApp { background: radial-gradient(ellipse at 12% 0%, #1b2850 0%, #0a1020 44%, #080d19 100%); color:var(--ink); }
.block-container { padding-top:2rem; max-width:1250px; }
h1,h2,h3 { font-family:'Space Grotesk',sans-serif !important; letter-spacing:-.03em; }
.hero { padding:1.7rem 1.9rem; border:1px solid var(--line); border-radius:24px;
        background:linear-gradient(115deg,rgba(139,124,255,.19),rgba(49,205,190,.08));
        margin-bottom:1.3rem; }
.eyebrow { color:#a99eff; font-size:.76rem; font-weight:700; letter-spacing:.16em; text-transform:uppercase; }
.hero h1 { font-size:2.65rem; margin:.25rem 0 .35rem; }
.hero p { color:#b8c4df; margin:0; font-size:1.03rem; }
.panel { background:rgba(17,27,49,.82); border:1px solid var(--line); border-radius:20px; padding:1.2rem 1.35rem; }
.metric { background:rgba(17,27,49,.9); border:1px solid var(--line); border-radius:17px; padding:1rem 1.1rem; }
.metric-label { color:#9ba9c7; font-size:.78rem; text-transform:uppercase; letter-spacing:.08em; }
.metric-value { font-family:'Space Grotesk'; font-size:1.75rem; font-weight:700; color:#f3f5ff; }
.metric-note { color:#91a0bf; font-size:.78rem; }
div.stButton > button[kind="primary"] { background:linear-gradient(90deg,#8172ff,#4d9fff); border:0; border-radius:12px; color:white; font-weight:700; padding:.65rem 1.1rem; }
div.stButton > button { border-radius:11px; }
[data-testid="stSidebar"] { background:#0c1426; border-right:1px solid var(--line); }
[data-testid="stFileUploader"] { background:rgba(139,124,255,.06); border:1px dashed rgba(160,150,255,.5); border-radius:15px; padding:.6rem; }
.stTextArea textarea, .stTextInput input { background:#0c1529 !important; color:#eaf0ff !important; border:1px solid var(--line) !important; border-radius:12px !important; }
.stTabs [data-baseweb="tab"] { color:#b7c4df; }
.stTabs [aria-selected="true"] { color:#b4aaff !important; }
.small-muted { color:#9ba9c7; font-size:.88rem; }
hr { border-color:var(--line); }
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
                paragraphs.append(" | ".join(cell.text for cell in row.cells))
        return "\n".join(paragraphs)
    if name.endswith(".txt"):
        return data.decode("utf-8", errors="replace")
    raise ValueError("Unsupported file type. Please upload PDF, DOCX, or TXT.")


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
    st.markdown(f"### {title}")
    st.markdown(content)
    st.download_button(
        "⬇️ Download this result",
        data=content.encode("utf-8"),
        file_name=f"{key}.md",
        mime="text/markdown",
        key=f"download_{key}",
    )


# ---------------------------- Sidebar ------------------------------------
with st.sidebar:
    st.markdown("## ✨ CareerCraft AI")
    st.caption("Your practical AI-powered career copilot")
    st.markdown("---")
    st.markdown("### 🔐 Groq connection")
    api_key = st.text_input(
        "Groq API key",
        type="password",
        placeholder="gsk_…",
        help="Get an API key from console.groq.com. Your key is used only for this session unless you add it to Streamlit secrets.",
    )
    model = st.selectbox(
        "AI model",
        ["llama-3.3-70b-versatile", "openai/gpt-oss-120b"],
        index=0,
        help="Choose a model available to your Groq account. Model availability can change.",
    )
    st.markdown("---")
    st.markdown("**How it works**")
    st.markdown("1. Upload your current resume.\n2. Add the target job description.\n3. Choose an AI tool and review the result.")
    st.caption("Privacy tip: remove personal details you do not want to share before uploading.")

# ---------------------------- Main UI ------------------------------------
st.markdown("""
<div class="hero">
  <div class="eyebrow">CAREER TOOLS · POWERED BY GROQ</div>
  <h1>Make your next move count. <span style="color:#a99eff">✨</span></h1>
  <p>Get clear resume feedback, understand ATS alignment, and prepare a stronger application.</p>
</div>
""", unsafe_allow_html=True)

left, right = st.columns([1.02, 1], gap="large")
with left:
    st.markdown("### 01 · Your resume")
    uploaded = st.file_uploader("Upload a resume", type=["pdf", "docx", "txt"], help="PDF, DOCX, and TXT are supported.")
    if uploaded:
        try:
            resume_text = extract_text(uploaded)
            st.success(f"Loaded {uploaded.name} · {len(resume_text):,} characters")
            if not resume_text.strip():
                st.warning("No selectable text was found. If this is a scanned PDF, run OCR first and upload a text-based PDF or DOCX.")
        except Exception as exc:
            resume_text = ""
            st.error(f"Could not read this file: {exc}")
    else:
        resume_text = ""
        st.info("Upload your resume to get started.")

with right:
    st.markdown("### 02 · Target role")
    job_title = st.text_input("Job title", placeholder="e.g. Junior Data Analyst")
    company = st.text_input("Company (optional)", placeholder="e.g. Acme Technologies")
    job_description = st.text_area(
        "Paste the job description",
        height=180,
        placeholder="Paste the responsibilities, requirements, and skills from the job advert…",
    )

st.markdown("---")
st.markdown("### 03 · Choose your career tool")
tab1, tab2, tab3, tab4 = st.tabs(["🧭 Resume review", "🎯 ATS match", "✍️ Tailor my resume", "🎤 Interview prep"])

SYSTEM = """You are CareerCraft AI, a careful professional resume and career assistant.
Be specific, constructive, honest, and concise. Never invent qualifications, employers,
degrees, dates, metrics, or achievements. Clearly label assumptions. Use Markdown headings
and bullets. Preserve the candidate's actual experience and do not claim a guaranteed ATS score
or job outcome. Avoid asking for sensitive personal data."""

def run_task(task_name: str, instruction: str, suffix: str):
    if not api_key:
        st.error("Add your Groq API key in the sidebar first.")
        return
    if not resume_text.strip():
        st.error("Upload a readable resume first.")
        return
    if task_name != "Resume review" and not job_description.strip():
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
        st.session_state[f"result_{suffix}"] = result
    except Exception as exc:
        st.error(f"Groq request failed: {exc}")
        st.caption("Check your API key, model availability, internet connection, and Groq usage limits.")

with tab1:
    st.markdown("Review the resume for clarity, impact, structure, and credibility.")
    if st.button("Review my resume", type="primary", key="review_btn"):
        run_task("Resume review", """Assess the resume. Return:
1. Overall first impression.
2. Five strongest points.
3. Highest-priority weaknesses (ranked).
4. Section-by-section improvements.
5. Rewritten professional summary using only provided facts.
6. A practical 5-step action plan.
Do not provide a numeric score unless you explain that it is a subjective heuristic.""", "review")
    if st.session_state.get("result_review"):
        render_result("Your resume review", st.session_state["result_review"], "resume_review")

with tab2:
    st.markdown("Compare the resume with the job description. Treat keyword coverage as a practical estimate, not a real ATS result.")
    if st.button("Analyze ATS alignment", type="primary", key="ats_btn"):
        run_task("ATS alignment analysis", """Compare the resume with the job description. Return:
1. A clearly labelled estimated alignment score out of 100 and explain the heuristic used.
2. A table of important job keywords/skills with status: Evident, Partial, or Missing.
3. Relevant experience already demonstrated.
4. Gaps to address honestly.
5. Specific edits that could improve alignment without keyword stuffing.
6. A tailored headline and summary.
Never imply access to an actual employer ATS.""", "ats")
    if st.session_state.get("result_ats"):
        render_result("ATS alignment report", st.session_state["result_ats"], "ats_alignment")

with tab3:
    st.markdown("Create targeted wording while keeping your real experience intact.")
    tailor_style = st.selectbox("Writing style", ["Professional and concise", "Achievement-focused", "Early-career / entry-level"], key="tailor_style")
    if st.button("Tailor my resume", type="primary", key="tailor_btn"):
        run_task("Resume tailoring", f"""Rewrite the resume for the target job, using this style: {tailor_style}.
Return:
1. A targeted professional headline.
2. A tailored professional summary.
3. Improved experience bullets, using strong verbs and measurable outcomes only where the source supports them.
4. Relevant skills to emphasize (only if supported by the resume).
5. A short list of missing facts the candidate could add if true.
Keep names, dates, qualifications, and employers unchanged. Do not fabricate metrics or experience.""", "tailor")
    if st.session_state.get("result_tailor"):
        render_result("Tailored resume suggestions", st.session_state["result_tailor"], "tailored_resume")

with tab4:
    st.markdown("Practice likely questions for the role and prepare evidence-based answers.")
    if st.button("Generate interview prep", type="primary", key="interview_btn"):
        run_task("Interview preparation", """Generate:
1. Eight likely interview questions based on this job description and resume.
2. For each, explain what the interviewer is assessing.
3. Suggest a STAR answer outline using only evidence in the resume; flag where details are missing.
4. Five thoughtful questions the candidate can ask the interviewer.
5. A concise 30-second introduction.
Do not invent stories or achievements.""", "interview")
    if st.session_state.get("result_interview"):
        render_result("Interview preparation pack", st.session_state["result_interview"], "interview_prep")

st.markdown("---")
st.markdown("""
<div class="small-muted" style="text-align:center;padding:.5rem 0 1rem">
  CareerCraft AI · Built with Streamlit + Groq · AI outputs can be inaccurate; verify every detail before applying.
</div>
""", unsafe_allow_html=True)
