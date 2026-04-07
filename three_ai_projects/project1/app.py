import io
import re
import secrets
from collections import Counter
from dataclasses import dataclass
from typing import Dict, List, Set, Tuple
from urllib.parse import urlparse

import requests
import streamlit as st
from bs4 import BeautifulSoup
from docx import Document
from pypdf import PdfReader


SKILL_KEYWORDS = [
    "python",
    "java",
    "javascript",
    "typescript",
    "sql",
    "postgresql",
    "mysql",
    "mongodb",
    "redis",
    "aws",
    "azure",
    "gcp",
    "docker",
    "kubernetes",
    "terraform",
    "linux",
    "git",
    "github",
    "ci/cd",
    "jenkins",
    "react",
    "next.js",
    "node.js",
    "django",
    "flask",
    "fastapi",
    "pandas",
    "numpy",
    "scikit-learn",
    "machine learning",
    "deep learning",
    "nlp",
    "data analysis",
    "tableau",
    "power bi",
    "excel",
    "agile",
    "scrum",
    "communication",
    "problem solving",
    "leadership",
]


@dataclass
class JobData:
    url: str
    title: str
    company_guess: str
    description: str


def inject_styles() -> None:
    st.markdown(
        """
        <style>
        @import url('https://fonts.googleapis.com/css2?family=Manrope:wght@400;600;700;800&family=Space+Grotesk:wght@500;700&display=swap');

        :root {
            --bg-start: #f4f7ff;
            --bg-end: #f9fbf2;
            --surface: #ffffff;
            --ink: #0f172a;
            --muted: #475569;
            --primary: #0b6bcb;
            --primary-soft: #dbeafe;
            --success: #0f766e;
            --warning: #b45309;
            --danger: #b91c1c;
            --border: #dbe3f2;
        }

        html, body, [class*="css"] {
            font-family: 'Manrope', sans-serif;
            color: var(--ink);
        }

        .stApp {
            background: linear-gradient(120deg, var(--bg-start), var(--bg-end));
        }

        .hero-card {
            background: linear-gradient(135deg, #0c4a6e, #0b6bcb 55%, #1d4ed8);
            color: white;
            border-radius: 20px;
            padding: 28px;
            margin-bottom: 16px;
            box-shadow: 0 18px 50px rgba(14, 62, 117, 0.26);
            animation: revealUp 600ms ease-out both;
        }

        .hero-title {
            font-family: 'Space Grotesk', sans-serif;
            font-size: 2rem;
            font-weight: 700;
            margin: 0;
        }

        .hero-subtitle {
            margin: 10px 0 0;
            opacity: 0.92;
            font-size: 1rem;
        }

        .metric-card {
            background: var(--surface);
            border: 1px solid var(--border);
            border-radius: 16px;
            padding: 14px 16px;
            box-shadow: 0 6px 22px rgba(30, 41, 59, 0.08);
            animation: revealUp 700ms ease-out both;
        }

        .section-title {
            font-family: 'Space Grotesk', sans-serif;
            font-weight: 700;
            font-size: 1.2rem;
            margin-top: 8px;
        }

        .status-pill {
            display: inline-block;
            background: var(--primary-soft);
            color: #1e3a8a;
            border-radius: 999px;
            padding: 4px 12px;
            font-size: 0.82rem;
            font-weight: 700;
            margin-top: 8px;
        }

        .skill-chip {
            display: inline-block;
            border-radius: 999px;
            padding: 6px 12px;
            margin: 4px 4px 0 0;
            font-size: 0.83rem;
            font-weight: 600;
            animation: revealUp 500ms ease-out both;
        }

        .chip-good {
            background: #dcfce7;
            color: #166534;
            border: 1px solid #86efac;
        }

        .chip-gap {
            background: #ffedd5;
            color: #9a3412;
            border: 1px solid #fdba74;
        }

        .qa-card {
            background: #ffffff;
            border: 1px solid var(--border);
            border-left: 4px solid #0b6bcb;
            border-radius: 12px;
            padding: 14px;
            margin-bottom: 10px;
            box-shadow: 0 8px 18px rgba(30, 64, 175, 0.08);
        }

        @keyframes revealUp {
            from {
                opacity: 0;
                transform: translateY(10px);
            }
            to {
                opacity: 1;
                transform: translateY(0);
            }
        }
        </style>
        """,
        unsafe_allow_html=True,
    )


def clean_text(text: str) -> str:
    return re.sub(r"\s+", " ", text or "").strip()


def extract_text_from_cv(uploaded_file) -> str:
    file_name = uploaded_file.name.lower()
    raw = uploaded_file.read()

    if file_name.endswith(".pdf"):
        reader = PdfReader(io.BytesIO(raw))
        pages = [page.extract_text() or "" for page in reader.pages]
        return clean_text(" ".join(pages))

    if file_name.endswith(".docx"):
        doc = Document(io.BytesIO(raw))
        text = "\n".join(p.text for p in doc.paragraphs)
        return clean_text(text)

    if file_name.endswith(".txt"):
        return clean_text(raw.decode("utf-8", errors="ignore"))

    raise ValueError("Unsupported CV format. Please upload PDF, DOCX, or TXT.")


def scrape_job_url(url: str) -> JobData:
    headers = {
        "User-Agent": (
            "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
            "AppleWebKit/537.36 (KHTML, like Gecko) "
            "Chrome/122.0.0.0 Safari/537.36"
        )
    }
    response = requests.get(url, timeout=20, headers=headers)
    response.raise_for_status()

    soup = BeautifulSoup(response.text, "html.parser")
    for tag in soup(["script", "style", "noscript"]):
        tag.decompose()

    title = ""
    if soup.title and soup.title.string:
        title = clean_text(soup.title.string)
    if not title:
        h1 = soup.find("h1")
        if h1:
            title = clean_text(h1.get_text(" ", strip=True))
    if not title:
        title = "Job Opening"

    text = clean_text(soup.get_text(" ", strip=True))
    if len(text) > 14000:
        text = text[:14000]

    return JobData(
        url=url,
        title=title,
        company_guess=guess_company_from_url(url),
        description=text,
    )


def guess_company_from_url(url: str) -> str:
    domain = urlparse(url).netloc.lower().replace("www.", "")
    if not domain:
        return "the company"
    base = domain.split(".")[0]
    tokens = [t for t in re.split(r"[-_]", base) if t and t not in {"jobs", "careers"}]
    if not tokens:
        return "the company"
    return " ".join(token.capitalize() for token in tokens)


def extract_skills(text: str, skills_catalog: List[str]) -> Set[str]:
    lowered = text.lower()
    found = set()
    for skill in skills_catalog:
        pattern = r"\b" + re.escape(skill.lower()) + r"\b"
        if re.search(pattern, lowered):
            found.add(skill)
    return found


def keyword_scores(text: str, keywords: List[str]) -> List[Tuple[str, int]]:
    lowered = text.lower()
    counts = Counter()
    for keyword in keywords:
        hits = len(re.findall(r"\b" + re.escape(keyword.lower()) + r"\b", lowered))
        if hits > 0:
            counts[keyword] = hits
    return counts.most_common(20)


def fit_band(score: int) -> str:
    if score >= 75:
        return "Strong Fit"
    if score >= 50:
        return "Moderate Fit"
    return "Needs Improvement"


def fit_message(score: int) -> str:
    if score >= 75:
        return "Your CV aligns well with this role. Focus on quantified impact and interview depth."
    if score >= 50:
        return "You have relevant foundations. Sharpen missing requirements before applying."
    return "There is a noticeable skills gap. Build targeted proof projects before applying."


def analyze_fit(cv_text: str, job: JobData) -> Dict[str, object]:
    cv_skills = extract_skills(cv_text, SKILL_KEYWORDS)
    job_skills = extract_skills(job.description, SKILL_KEYWORDS)
    matched = sorted(cv_skills.intersection(job_skills))
    missing = sorted(job_skills.difference(cv_skills))
    fit_score = int((len(matched) / max(1, len(job_skills))) * 100)

    return {
        "cv_skills": sorted(cv_skills),
        "job_skills": sorted(job_skills),
        "matched_skills": matched,
        "missing_skills": missing,
        "fit_score": fit_score,
        "fit_band": fit_band(fit_score),
        "fit_message": fit_message(fit_score),
        "job_focus": keyword_scores(job.description, SKILL_KEYWORDS)[:8],
        "cv_focus": keyword_scores(cv_text, SKILL_KEYWORDS)[:8],
    }


def first_non_empty_line(cv_text: str) -> str:
    parts = [p.strip() for p in re.split(r"[\r\n]+", cv_text) if p.strip()]
    return parts[0][:80] if parts else "Candidate"


def extract_candidate_profile(cv_text: str, matched: List[str]) -> Dict[str, str]:
    lowered = cv_text.lower()
    years_match = re.search(r"\b(\d{1,2})\+?\s+years?\b", lowered)
    years_text = f"{years_match.group(1)}+ years" if years_match else "hands-on"

    role_patterns = [
        "software engineer",
        "full stack developer",
        "backend developer",
        "frontend developer",
        "data analyst",
        "data scientist",
        "machine learning engineer",
        "devops engineer",
        "product manager",
    ]
    role = next((r for r in role_patterns if r in lowered), "technology professional")
    strengths = ", ".join(matched[:4]) if matched else "problem solving, communication, and execution"
    return {
        "years_text": years_text,
        "role": role.title(),
        "strengths": strengths,
    }


def build_company_contribution_line(job: JobData, matched: List[str], job_focus: List[Tuple[str, int]]) -> str:
    focus_skills = [skill for skill, _ in job_focus[:2]]
    if matched:
        core = ", ".join(matched[:2])
        return (
            f"I can support {job.company_guess}'s {job.title} objectives by applying {core} "
            f"to deliver reliable execution and measurable outcomes."
        )
    if focus_skills:
        focus = " and ".join(focus_skills)
        return (
            f"I can support {job.company_guess}'s {job.title} priorities by quickly ramping on {focus} "
            f"and turning requirements into practical delivery."
        )
    return (
        f"I can support {job.company_guess}'s {job.title} goals by bringing ownership, structured problem solving, "
        f"and strong collaboration with cross-functional teams."
    )


def generate_cold_email(
    name: str,
    job: JobData,
    matched: List[str],
    missing: List[str],
    cv_text: str,
    job_focus: List[Tuple[str, int]],
) -> str:
    profile = extract_candidate_profile(cv_text, matched)
    contribution_line = build_company_contribution_line(job, matched, job_focus)
    growth = ", ".join(missing[:2]) if missing else "deeper role specialization"

    subject_options = [
        f"Application Interest - {job.title} at {job.company_guess}",
        f"{job.title}: Candidate with {profile['years_text']} {profile['role']} Experience",
        f"How I Can Contribute to {job.company_guess}'s {job.title} Role",
        f"Interest in {job.title} | {name}",
    ]
    opener_options = [
        f"Hi Hiring Team at {job.company_guess},",
        f"Hello {job.company_guess} Recruitment Team,",
        f"Dear Hiring Manager at {job.company_guess},",
    ]
    intro_options = [
        f"My name is {name}, and I am interested in your {job.title} opportunity.",
        f"I am reaching out to express interest in the {job.title} role at {job.company_guess}.",
        f"I would like to be considered for the {job.title} position.",
    ]
    value_options = [
        f"I bring {profile['years_text']} experience as a {profile['role']} with strengths in {profile['strengths']}.",
        f"My background combines {profile['years_text']} execution with core strengths in {profile['strengths']}.",
        f"My profile is centered on {profile['strengths']}, aligned with this role's needs.",
    ]
    closing_options = [
        "I would appreciate the opportunity to discuss how I can contribute to your team.",
        "If helpful, I can share project examples that demonstrate this fit in detail.",
        "I would welcome a short conversation to discuss potential impact in this role.",
    ]

    subject = secrets.choice(subject_options)
    opener = secrets.choice(opener_options)
    intro = secrets.choice(intro_options)
    value = secrets.choice(value_options)
    closing = secrets.choice(closing_options)

    return (
        f"Subject: {subject}\n\n"
        f"{opener}\n\n"
        f"{intro} {value}\n"
        f"{contribution_line}\n"
        f"I am also actively strengthening {growth} to align even further with your requirements.\n\n"
        f"{closing}\n\n"
        f"Best regards,\n{name}"
    )


def generate_cover_letter(name: str, job: JobData, matched: List[str], missing: List[str]) -> str:
    strengths = ", ".join(matched[:6]) if matched else "software development and collaboration"
    growth = ", ".join(missing[:4]) if missing else "advanced role-specific tools"
    return (
        f"Dear Hiring Manager,\n\n"
        f"I am writing to apply for the {job.title} position at {job.company_guess}. "
        f"My background includes {strengths}, and I am motivated to bring this experience to your team.\n\n"
        f"I am drawn to the role's emphasis on practical execution, communication, and results. "
        f"I am also building stronger depth in {growth} to align even more closely with your expectations.\n\n"
        f"I would welcome the opportunity to discuss how I can support {job.company_guess}'s goals. "
        f"Thank you for your consideration.\n\n"
        f"Sincerely,\n{name}"
    )


def generate_interview_tips(job: JobData, matched: List[str], missing: List[str]) -> List[str]:
    tips = [
        f"Prepare a 60-second intro connecting your strongest project to the {job.title} role.",
        "Use STAR format for behavioral answers and keep each answer to 60-90 seconds.",
        "Prepare one project deep-dive covering architecture, tradeoffs, and measurable outcomes.",
        "Research company product, business model, and latest announcements before the interview.",
    ]
    if matched:
        tips.append(f"Back these key matches with proof and metrics: {', '.join(matched[:5])}.")
    if missing:
        tips.append(
            f"Address these gaps honestly and show your plan: {', '.join(missing[:4])}."
        )
    tips.append("Ask strong closing questions on team priorities, success metrics, and onboarding.")
    return tips


def get_general_technical_qa() -> List[Tuple[str, str]]:
    return [
        (
            "What is the difference between a list and a tuple in Python?",
            "A list is mutable and can be changed after creation, while a tuple is immutable. "
            "Tuples are typically used for fixed collections and can be slightly more memory efficient.",
        ),
        (
            "What is indexing in a database and why is it useful?",
            "An index is a data structure that speeds up lookups for specific columns. "
            "It improves read performance but adds storage cost and can slow down writes.",
        ),
        (
            "Explain REST API in simple terms.",
            "A REST API exposes resources over HTTP using standard methods like GET, POST, PUT, DELETE. "
            "It is stateless, meaning each request contains all context needed for processing.",
        ),
        (
            "What is Docker used for?",
            "Docker packages an application and its dependencies into containers so it runs consistently "
            "across developer machines, testing, and production.",
        ),
    ]


def get_general_hr_qa() -> List[Tuple[str, str]]:
    return [
        (
            "Tell me about yourself.",
            "Give a concise 60-second summary: current role or education, 2-3 relevant achievements, "
            "and why this role is your next logical step.",
        ),
        (
            "Why do you want to work with us?",
            "Reference the company product, mission, and role responsibilities. "
            "Then connect them to your specific strengths and career goals.",
        ),
        (
            "What is your biggest weakness?",
            "Choose a real but non-critical weakness, explain what you've done to improve it, "
            "and show measurable progress.",
        ),
        (
            "Describe a challenging situation and how you handled it.",
            "Use STAR format. Focus on what you did, why you chose that approach, and the final outcome.",
        ),
    ]


def render_skill_chips(skills: List[str], chip_class: str) -> None:
    if not skills:
        st.write("No items detected.")
        return
    chips = "".join(f"<span class='skill-chip {chip_class}'>{s}</span>" for s in skills)
    st.markdown(chips, unsafe_allow_html=True)


def render_qa_section(title: str, qa_items: List[Tuple[str, str]]) -> None:
    st.markdown(f"<div class='section-title'>{title}</div>", unsafe_allow_html=True)
    for question, answer in qa_items:
        st.markdown(
            f"""
            <div class="qa-card">
                <strong>Q:</strong> {question}<br/>
                <strong>A:</strong> {answer}
            </div>
            """,
            unsafe_allow_html=True,
        )


def main() -> None:
    st.set_page_config(page_title="AI CV Job Analyzer", page_icon=":briefcase:", layout="wide")
    inject_styles()

    st.markdown(
        """
        <div class="hero-card">
            <p class="hero-title">AI Career Copilot</p>
            <p class="hero-subtitle">
                Upload your CV + paste a job URL to get fit analysis, skill-gap insights,
                tailored cold email, cover letter, and interview preparation.
            </p>
        </div>
        """,
        unsafe_allow_html=True,
    )

    with st.sidebar:
        st.header("Candidate Inputs")
        uploaded_cv = st.file_uploader(
            "Upload CV",
            type=["pdf", "docx", "txt"],
            help="Supported: PDF, DOCX, TXT",
        )
        job_url = st.text_input("Job URL", placeholder="https://company.com/careers/job-id")
        run_analysis = st.button("Run Analysis", use_container_width=True)
        st.caption("Tip: If a job page blocks scraping, try the same role from another job board.")

    if not run_analysis:
        st.info("Add your CV and target job URL, then click Run Analysis.")
        return

    if not uploaded_cv or not job_url:
        st.error("Both fields are required: CV upload and job URL.")
        return

    try:
        with st.spinner("Reading CV and extracting text..."):
            cv_text = extract_text_from_cv(uploaded_cv)
        with st.spinner("Scraping job description from URL..."):
            job_data = scrape_job_url(job_url)
        with st.spinner("Calculating fit and generating documents..."):
            analysis = analyze_fit(cv_text, job_data)
    except Exception as exc:
        st.exception(exc)
        return

    candidate_name = first_non_empty_line(cv_text)
    matched = analysis["matched_skills"]
    missing = analysis["missing_skills"]
    total_required = len(analysis["job_skills"])
    matched_ratio = f"{len(matched)}/{max(total_required, 1)}"

    st.markdown("<div class='section-title'>Role Overview</div>", unsafe_allow_html=True)
    st.write(f"**Job Title:** {job_data.title}")
    st.write(f"**Company (estimated):** {job_data.company_guess}")
    st.write(f"**Job URL:** {job_data.url}")

    st.markdown("<div class='section-title'>Fit Intelligence</div>", unsafe_allow_html=True)
    c1, c2, c3 = st.columns(3)
    with c1:
        st.markdown("<div class='metric-card'>", unsafe_allow_html=True)
        st.metric("Fit Score", f"{analysis['fit_score']}%")
        st.progress(analysis["fit_score"] / 100)
        st.markdown(f"<span class='status-pill'>{analysis['fit_band']}</span>", unsafe_allow_html=True)
        st.markdown("</div>", unsafe_allow_html=True)
    with c2:
        st.markdown("<div class='metric-card'>", unsafe_allow_html=True)
        st.metric("Matched Skills", len(matched))
        st.caption(f"Coverage: {matched_ratio} of detected role skills")
        st.markdown("</div>", unsafe_allow_html=True)
    with c3:
        st.markdown("<div class='metric-card'>", unsafe_allow_html=True)
        st.metric("Skills To Improve", len(missing))
        st.caption("Prioritize top 3 missing skills for fastest fit improvement.")
        st.markdown("</div>", unsafe_allow_html=True)

    st.info(analysis["fit_message"])

    s1, s2 = st.columns(2)
    with s1:
        st.markdown("#### Matched Skills")
        render_skill_chips(matched, "chip-good")
    with s2:
        st.markdown("#### Skills To Improve")
        render_skill_chips(missing, "chip-gap")

    f1, f2 = st.columns(2)
    with f1:
        st.markdown("#### Job Focus Keywords")
        if analysis["job_focus"]:
            for skill, score in analysis["job_focus"]:
                st.write(f"- {skill}: {score}")
        else:
            st.write("No strong keywords detected from predefined list.")
    with f2:
        st.markdown("#### CV Focus Keywords")
        if analysis["cv_focus"]:
            for skill, score in analysis["cv_focus"]:
                st.write(f"- {skill}: {score}")
        else:
            st.write("No strong keywords detected from predefined list.")

    st.markdown("#### Fast Improvement Plan")
    if missing:
        for idx, skill in enumerate(missing[:5], start=1):
            st.write(f"{idx}. Add one measurable project/example for **{skill}** to your CV and portfolio.")
    else:
        st.write("1. Improve impact storytelling: add quantified results and business outcomes for each project.")

    st.markdown("<div class='section-title'>Generated Application Assets</div>", unsafe_allow_html=True)
    if st.button("Regenerate Cold Email", use_container_width=False):
        pass

    cold_email = generate_cold_email(
        candidate_name,
        job_data,
        matched,
        missing,
        cv_text,
        analysis["job_focus"],
    )
    cover_letter = generate_cover_letter(candidate_name, job_data, matched, missing)

    a1, a2 = st.columns(2)
    with a1:
        st.text_area("Cold Email", value=cold_email, height=280)
    with a2:
        st.text_area("Cover Letter", value=cover_letter, height=280)

    st.markdown("<div class='section-title'>Interview Preparation</div>", unsafe_allow_html=True)
    for tip in generate_interview_tips(job_data, matched, missing):
        st.write(f"- {tip}")

    tab1, tab2 = st.tabs(["General Technical Q&A", "General HR Q&A"])
    with tab1:
        render_qa_section("Technical Interview Questions With Answers", get_general_technical_qa())
    with tab2:
        render_qa_section("HR Interview Questions With Answers", get_general_hr_qa())

    with st.expander("Preview Scraped Job Description"):
        st.write(job_data.description[:5000])


if __name__ == "__main__":
    main()
