"""
AI Lecture Transcript Analyzer
==============================
A Streamlit web app that uses Google Gemini AI to analyze lecture transcripts
and generate structured study materials.

Author: Student Project
Tech: Python · Streamlit · Google Gemini API
"""

import os
import io
import json
import time
from datetime import datetime
import streamlit as st
import google.generativeai as genai
from dotenv import load_dotenv
from PyPDF2 import PdfReader
from docx import Document as DocxDocument
from fpdf import FPDF

# ─── Load environment variables ───
load_dotenv()

try:
    if "GOOGLE_API_KEY" in st.secrets:
        os.environ["GOOGLE_API_KEY"] = st.secrets["GOOGLE_API_KEY"]
except Exception:
    pass

# ─── Page Configuration ───
st.set_page_config(
    page_title="AI Lecture Transcript Analyzer",
    page_icon="🎓",
    layout="wide",
    initial_sidebar_state="expanded",
)


# ━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━
#  CUSTOM CSS
# ━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━

def inject_css():
    st.markdown("""
    <style>
    @import url('https://fonts.googleapis.com/css2?family=Inter:wght@300;400;500;600;700;800&display=swap');

    html, body, [class*="css"] { font-family: 'Inter', sans-serif; }

    .stApp {
        background: linear-gradient(135deg, #0a0a1a 0%, #1a1033 40%, #0d1b2a 100%);
    }

    /* Hero */
    .hero {
        background: linear-gradient(135deg, #6366f1 0%, #8b5cf6 50%, #a855f7 100%);
        border-radius: 20px;
        padding: 2.5rem 2rem;
        margin-bottom: 2rem;
        text-align: center;
        box-shadow: 0 20px 60px rgba(99, 102, 241, 0.3);
        position: relative;
        overflow: hidden;
    }
    .hero::before {
        content: '';
        position: absolute;
        top: -50%; left: -50%;
        width: 200%; height: 200%;
        background: radial-gradient(circle, rgba(255,255,255,0.08) 0%, transparent 60%);
        animation: float 8s ease-in-out infinite;
    }
    @keyframes float {
        0%, 100% { transform: translate(0,0) rotate(0deg); }
        50% { transform: translate(5%,5%) rotate(3deg); }
    }
    .hero h1 {
        font-size: 2.6rem; font-weight: 800; color: white;
        margin: 0; text-shadow: 0 2px 20px rgba(0,0,0,0.3);
        position: relative;
    }
    .hero p {
        font-size: 1.1rem; color: rgba(255,255,255,0.9);
        margin-top: 0.75rem; position: relative;
    }

    /* Glass Card */
    .glass-card {
        background: rgba(255,255,255,0.04);
        backdrop-filter: blur(16px);
        border: 1px solid rgba(255,255,255,0.08);
        border-radius: 16px;
        padding: 1.5rem;
        margin-bottom: 1rem;
        box-shadow: 0 8px 32px rgba(0,0,0,0.2);
        transition: transform 0.2s ease, box-shadow 0.2s ease;
    }
    .glass-card:hover {
        transform: translateY(-2px);
        box-shadow: 0 12px 40px rgba(0,0,0,0.3);
    }

    .card-title {
        font-size: 1.2rem; font-weight: 700;
        margin-bottom: 0.75rem;
        display: flex; align-items: center; gap: 0.5rem;
    }

    .card-content {
        color: rgba(255,255,255,0.82);
        font-size: 0.93rem; line-height: 1.7;
    }
    .card-content ul { padding-left: 1.25rem; }
    .card-content li { margin-bottom: 0.4rem; }

    /* Topic Timeline */
    .timeline-item {
        display: flex; gap: 1rem; margin-bottom: 1rem; align-items: flex-start;
    }
    .timeline-dot {
        width: 12px; height: 12px; border-radius: 50%;
        margin-top: 5px; flex-shrink: 0;
    }
    .timeline-content {
        flex: 1; font-size: 0.92rem;
        color: rgba(255,255,255,0.82);
    }
    .timeline-label {
        font-weight: 600; font-size: 0.82rem;
        text-transform: uppercase; letter-spacing: 0.5px;
        margin-bottom: 0.25rem;
    }

    /* Term Badge */
    .term-badge {
        display: inline-block;
        background: linear-gradient(135deg, rgba(168,85,247,0.15), rgba(168,85,247,0.05));
        border: 1px solid rgba(168,85,247,0.3);
        color: #c084fc;
        padding: 0.35rem 0.85rem;
        border-radius: 50px;
        font-size: 0.85rem; font-weight: 500;
        margin: 0.2rem;
    }

    /* Chat */
    .chat-container { max-height: 400px; overflow-y: auto; padding: 1rem; margin-bottom: 1rem; }
    .chat-msg { display: flex; margin-bottom: 1rem; animation: fadeIn 0.3s ease; }
    @keyframes fadeIn { from { opacity: 0; transform: translateY(8px); } to { opacity: 1; transform: translateY(0); } }
    .chat-msg-user { justify-content: flex-end; }
    .chat-bubble {
        max-width: 80%; padding: 0.85rem 1.15rem;
        border-radius: 16px; font-size: 0.92rem;
        line-height: 1.6; color: rgba(255,255,255,0.9);
    }
    .bubble-user {
        background: linear-gradient(135deg, #6366f1, #8b5cf6);
        border-bottom-right-radius: 4px;
    }
    .bubble-ai {
        background: rgba(255,255,255,0.08);
        border: 1px solid rgba(255,255,255,0.12);
        border-bottom-left-radius: 4px;
    }

    /* Difficulty Gauge */
    .gauge-container { display: flex; align-items: center; gap: 1.5rem; margin: 1rem 0; }
    .gauge-visual {
        width: 90px; height: 90px; border-radius: 50%;
        display: flex; align-items: center; justify-content: center;
        font-size: 1.6rem; font-weight: 800; flex-shrink: 0;
    }
    .gauge-inner {
        width: 64px; height: 64px; background: #12121f;
        border-radius: 50%; display: flex;
        align-items: center; justify-content: center;
    }
    .gauge-beginner { background: conic-gradient(#34d399 var(--pct), rgba(255,255,255,0.08) 0); color: #34d399; }
    .gauge-intermediate { background: conic-gradient(#fbbf24 var(--pct), rgba(255,255,255,0.08) 0); color: #fbbf24; }
    .gauge-advanced { background: conic-gradient(#f87171 var(--pct), rgba(255,255,255,0.08) 0); color: #f87171; }
    .gauge-details { flex: 1; }
    .gauge-row {
        display: flex; justify-content: space-between;
        padding: 0.35rem 0; border-bottom: 1px solid rgba(255,255,255,0.05);
        font-size: 0.85rem;
    }
    .gauge-label { color: rgba(255,255,255,0.45); }
    .gauge-value { color: rgba(255,255,255,0.85); font-weight: 600; }

    /* Stats */
    .stat-row { display: flex; gap: 0.75rem; margin: 0.75rem 0 1.25rem 0; }
    .stat-pill {
        background: rgba(255,255,255,0.06);
        border: 1px solid rgba(255,255,255,0.08);
        border-radius: 50px; padding: 0.3rem 0.9rem;
        font-size: 0.78rem; color: rgba(255,255,255,0.55); font-weight: 500;
    }

    /* Sidebar */
    section[data-testid="stSidebar"] {
        background: linear-gradient(180deg, #1a1033 0%, #0d1b2a 100%);
        border-right: 1px solid rgba(255,255,255,0.05);
    }
    section[data-testid="stSidebar"] .stMarkdown { color: rgba(255,255,255,0.85); }
    .feature-item {
        background: rgba(255,255,255,0.04);
        border-radius: 10px; padding: 0.65rem 0.9rem;
        margin-bottom: 0.4rem; font-size: 0.85rem;
        color: rgba(255,255,255,0.75); border-left: 3px solid #8b5cf6;
    }

    /* Inputs */
    .stTextArea textarea {
        background: rgba(255,255,255,0.04) !important;
        border: 1px solid rgba(255,255,255,0.12) !important;
        border-radius: 12px !important; color: white !important;
        font-family: 'Inter', sans-serif !important;
        font-size: 0.93rem !important; padding: 1rem !important;
    }
    .stTextArea textarea:focus {
        border-color: #8b5cf6 !important;
        box-shadow: 0 0 0 2px rgba(139,92,246,0.25) !important;
    }

    /* Buttons */
    .stButton > button {
        border-radius: 12px !important; font-weight: 600 !important;
        font-family: 'Inter', sans-serif !important;
        padding: 0.6rem 1.5rem !important;
        transition: all 0.3s ease !important; border: none !important;
    }
    .stButton > button[kind="primary"],
    div[data-testid="stFormSubmitButton"] > button {
        background: linear-gradient(135deg, #6366f1 0%, #8b5cf6 100%) !important;
        color: white !important;
        box-shadow: 0 4px 15px rgba(99,102,241,0.4) !important;
    }
    .stButton > button[kind="primary"]:hover {
        box-shadow: 0 6px 25px rgba(99,102,241,0.6) !important;
        transform: translateY(-1px) !important;
    }
    .stButton > button[kind="secondary"] {
        background: rgba(255,255,255,0.08) !important;
        color: rgba(255,255,255,0.85) !important;
        border: 1px solid rgba(255,255,255,0.15) !important;
    }

    /* Tabs */
    .stTabs [data-baseweb="tab-list"] { gap: 0.5rem; }
    .stTabs [data-baseweb="tab"] {
        border-radius: 10px !important; padding: 0.5rem 1rem !important;
        color: rgba(255,255,255,0.7) !important;
    }
    .stTabs [aria-selected="true"] {
        background: rgba(99,102,241,0.2) !important; color: white !important;
    }

    /* Quiz */
    .quiz-block {
        background: rgba(248,113,113,0.06);
        border-left: 3px solid #f87171;
        padding: 1rem 1.25rem; border-radius: 0 12px 12px 0;
        margin-bottom: 0.75rem; color: rgba(255,255,255,0.82);
    }

    /* Footer */
    .app-footer {
        text-align: center; padding: 2rem 0 1rem 0;
        color: rgba(255,255,255,0.3); font-size: 0.85rem;
        border-top: 1px solid rgba(255,255,255,0.05);
        margin-top: 3rem;
    }

    /* Divider */
    .divider {
        height: 1px;
        background: linear-gradient(90deg, transparent, rgba(255,255,255,0.08), transparent);
        margin: 2rem 0;
    }

    /* Metric cards */
    .metric-card {
        background: rgba(255,255,255,0.04);
        border: 1px solid rgba(255,255,255,0.08);
        border-radius: 14px; padding: 1.15rem;
        text-align: center;
    }
    .metric-value {
        font-size: 1.8rem; font-weight: 800;
        background: linear-gradient(135deg, #6366f1, #a855f7);
        -webkit-background-clip: text; -webkit-text-fill-color: transparent;
    }
    .metric-label {
        font-size: 0.78rem; color: rgba(255,255,255,0.45);
        margin-top: 0.2rem; font-weight: 500;
    }

    /* Study note block */
    .note-block {
        background: rgba(99,102,241,0.06);
        border: 1px solid rgba(99,102,241,0.15);
        border-radius: 12px; padding: 1.25rem;
        margin-bottom: 0.75rem; color: rgba(255,255,255,0.85);
    }

    #MainMenu { visibility: hidden; }
    footer { visibility: hidden; }
    header { visibility: hidden; }
    </style>
    """, unsafe_allow_html=True)


# ━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━
#  UTILITY FUNCTIONS
# ━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━

def has_api_key() -> bool:
    return bool(os.getenv("GOOGLE_API_KEY"))


def extract_text(uploaded_file) -> str:
    """Extract text from uploaded PDF, DOCX, or TXT file."""
    name = uploaded_file.name.lower()
    try:
        if name.endswith(".pdf"):
            reader = PdfReader(uploaded_file)
            return "\n".join(page.extract_text() or "" for page in reader.pages)
        elif name.endswith(".docx"):
            doc = DocxDocument(io.BytesIO(uploaded_file.read()))
            return "\n".join(p.text for p in doc.paragraphs if p.text.strip())
        elif name.endswith(".txt"):
            return uploaded_file.read().decode("utf-8")
    except Exception as e:
        st.error(f"Could not read file: {e}")
    return ""


# ━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━
#  GEMINI AI — Analyze transcript
# ━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━

def analyze_transcript(text: str) -> dict:
    """Send transcript to Gemini and get structured analysis."""
    api_key = os.getenv("GOOGLE_API_KEY")
    genai.configure(api_key=api_key)
    model = genai.GenerativeModel("gemini-2.0-flash")

    prompt = """You are an expert academic assistant analyzing a lecture transcript.
Return a valid JSON object with these exact keys:

{
  "title": "A short, descriptive title for this lecture",
  "summary": "A clear 4-6 sentence summary of the entire lecture",
  "key_takeaways": ["takeaway 1", "takeaway 2", ...],
  "topic_timeline": [
    {"topic": "Topic name", "description": "What was discussed"}
  ],
  "vocabulary": [
    {"term": "word", "definition": "AI-generated definition in context"}
  ],
  "study_notes": "Well-formatted study notes in markdown with headers and bullet points",
  "practice_questions": [
    {"question": "...", "answer": "..."}
  ]
}

Rules:
- 5-8 key takeaways
- 5-8 topics in timeline (in order they appeared)
- 8-12 vocabulary terms with clear definitions
- Comprehensive study notes (use ## headers and - bullets)
- 6 practice questions with detailed answers
- Return ONLY valid JSON, no markdown fences

Here is the lecture transcript:

""" + text[:8000]

    response = model.generate_content(
        prompt,
        generation_config=genai.types.GenerationConfig(
            temperature=0.3,
            response_mime_type="application/json",
        ),
    )
    return json.loads(response.text)


def get_chat_response(transcript: str, history: list, message: str) -> str:
    """Chat with AI about the lecture."""
    api_key = os.getenv("GOOGLE_API_KEY")
    genai.configure(api_key=api_key)
    model = genai.GenerativeModel("gemini-2.0-flash")

    hist = ""
    for m in history[-6:]:
        role = "Student" if m["role"] == "user" else "Assistant"
        hist += f"{role}: {m['content']}\n"

    prompt = f"""You are a helpful professor's assistant. A student has a lecture transcript and wants to ask questions.

LECTURE TRANSCRIPT (excerpt):
{transcript[:3000]}

CONVERSATION:
{hist}

Student's question: {message}

Be clear, concise, and helpful. Use bullet points when listing things. Keep answers 2-3 paragraphs max."""

    resp = model.generate_content(prompt, generation_config=genai.types.GenerationConfig(temperature=0.7))
    return resp.text


# ━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━
#  DEMO MODE
# ━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━

def get_demo_results(text: str) -> dict:
    """Generate demo results without an API key."""
    time.sleep(2)
    words = text.split()
    first = text.split(".")[0].strip() if "." in text else text[:80]
    caps = list(set(w.strip(".,;:!?\"'()-") for w in words if len(w) > 3 and w[0].isupper() and not w.isupper()))[:8]
    longs = list(set(w.strip(".,;:!?\"'()-").lower() for w in words if len(w.strip(".,;:!?\"'()-")) > 5))[:8]
    terms = (caps + longs)[:10]
    if len(terms) < 6:
        terms += ["concept", "methodology", "framework", "analysis", "theory", "application"][:6 - len(terms)]

    return {
        "title": f"Lecture: {first[:60]}",
        "summary": f"This lecture covers \"{first}\". The instructor discusses several important concepts, provides examples, and connects ideas across roughly {len(words)} words of content. Key themes include theoretical foundations and practical applications.",
        "key_takeaways": [
            f"The lecture introduces: \"{first[:60]}\"",
            "Multiple interconnected concepts are covered",
            f"Approximately {len(words)} words of lecture content",
            "Both theory and practice are emphasized",
            "Key vocabulary terms are introduced throughout",
        ],
        "topic_timeline": [
            {"topic": "Introduction", "description": f"Opening with {first[:50]}"},
            {"topic": "Core Concepts", "description": "Main ideas and definitions"},
            {"topic": "Examples", "description": "Real-world examples and applications"},
            {"topic": "Discussion", "description": "Deeper analysis and connections"},
            {"topic": "Summary", "description": "Recap and key points"},
        ],
        "vocabulary": [{"term": t, "definition": f"A key concept related to the lecture topic."} for t in terms[:8]],
        "study_notes": f"## Lecture Overview\n- {first}\n\n## Key Concepts\n- {', '.join(terms[:5])}\n\n## Important Details\n- The lecture covers {len(words)} words of content\n- Multiple concepts are interconnected",
        "practice_questions": [
            {"question": "What is the main topic of this lecture?", "answer": f"The main topic is: {first[:80]}"},
            {"question": f"Define '{terms[0]}'.", "answer": f"'{terms[0]}' is a key concept discussed in the lecture."},
            {"question": "What practical applications were discussed?", "answer": "Several real-world applications connecting theory to practice."},
            {"question": "How do the concepts in this lecture connect?", "answer": "The concepts build upon each other to form a comprehensive framework."},
            {"question": "What should students focus on when studying?", "answer": f"Focus on understanding {', '.join(terms[:3])} and their relationships."},
        ],
    }


# ━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━
#  DIFFICULTY ANALYSIS
# ━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━

def analyze_difficulty(text: str) -> dict:
    words = text.split()
    wc = len(words)
    avg_wl = sum(len(w) for w in words) / max(wc, 1)
    sents = [s.strip() for s in text.replace("!", ".").replace("?", ".").split(".") if s.strip()]
    avg_sl = wc / max(len(sents), 1)
    score = min(100, int((avg_wl * 8) + (avg_sl * 1.5)))

    if score < 40:
        lvl, grade, emoji = "Beginner", "Introductory", "🟢"
    elif score < 65:
        lvl, grade, emoji = "Intermediate", "Undergraduate", "🟡"
    else:
        lvl, grade, emoji = "Advanced", "Graduate Level", "🔴"

    mins = max(5, int((wc / 200) * 3))
    return {"score": score, "level": lvl, "grade": grade, "emoji": emoji,
            "study_time": f"{mins} min", "words": wc, "sentences": len(sents)}


# ━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━
#  PDF EXPORT
# ━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━

def generate_pdf(results: dict) -> bytes:
    pdf = FPDF()
    pdf.add_page()
    pdf.set_auto_page_break(auto=True, margin=15)

    pdf.set_font("Helvetica", "B", 18)
    pdf.cell(0, 12, results.get("title", "Lecture Analysis"), ln=True)
    pdf.ln(5)

    pdf.set_font("Helvetica", "B", 14)
    pdf.cell(0, 10, "Summary", ln=True)
    pdf.set_font("Helvetica", "", 11)
    pdf.multi_cell(0, 7, results.get("summary", ""))
    pdf.ln(5)

    pdf.set_font("Helvetica", "B", 14)
    pdf.cell(0, 10, "Key Takeaways", ln=True)
    for t in results.get("key_takeaways", []):
        pdf.set_font("Helvetica", "", 11)
        pdf.multi_cell(0, 7, f"• {t}")
    pdf.ln(5)

    pdf.set_font("Helvetica", "B", 14)
    pdf.cell(0, 10, "Topic Timeline", ln=True)
    for t in results.get("topic_timeline", []):
        pdf.set_font("Helvetica", "B", 11)
        pdf.cell(0, 7, t.get("topic", ""), ln=True)
        pdf.set_font("Helvetica", "", 11)
        pdf.multi_cell(0, 7, t.get("description", ""))
        pdf.ln(2)

    pdf.set_font("Helvetica", "B", 14)
    pdf.cell(0, 10, "Vocabulary", ln=True)
    for v in results.get("vocabulary", []):
        pdf.set_font("Helvetica", "B", 11)
        pdf.cell(0, 7, v.get("term", ""), ln=True)
        pdf.set_font("Helvetica", "", 11)
        pdf.multi_cell(0, 7, v.get("definition", ""))
        pdf.ln(2)

    pdf.set_font("Helvetica", "B", 14)
    pdf.cell(0, 10, "Practice Questions", ln=True)
    for i, q in enumerate(results.get("practice_questions", []), 1):
        pdf.set_font("Helvetica", "B", 11)
        pdf.multi_cell(0, 7, f"Q{i}: {q.get('question', '')}")
        pdf.set_font("Helvetica", "", 11)
        pdf.multi_cell(0, 7, f"A: {q.get('answer', '')}")
        pdf.ln(3)

    return pdf.output()


# ━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━
#  RENDER HELPERS
# ━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━

def render_summary(r):
    st.markdown(f"""
    <div class="glass-card">
        <div class="card-title" style="color:#a78bfa;">📝 Lecture Summary</div>
        <div class="card-content">{r.get('summary','')}</div>
    </div>""", unsafe_allow_html=True)


def render_takeaways(r):
    items = "".join(f"<li>{t}</li>" for t in r.get("key_takeaways", []))
    st.markdown(f"""
    <div class="glass-card">
        <div class="card-title" style="color:#34d399;">🎯 Key Takeaways</div>
        <div class="card-content"><ul>{items}</ul></div>
    </div>""", unsafe_allow_html=True)


def render_timeline(r):
    colors = ["#a78bfa", "#34d399", "#fbbf24", "#60a5fa", "#f87171", "#fb923c", "#e879f9", "#38bdf8"]
    html = '<div class="glass-card"><div class="card-title" style="color:#60a5fa;">📋 Topic Timeline</div>'
    for i, t in enumerate(r.get("topic_timeline", [])):
        c = colors[i % len(colors)]
        html += f"""
        <div class="timeline-item">
            <div class="timeline-dot" style="background:{c};"></div>
            <div class="timeline-content">
                <div class="timeline-label" style="color:{c};">{t.get('topic','')}</div>
                {t.get('description','')}
            </div>
        </div>"""
    html += "</div>"
    st.markdown(html, unsafe_allow_html=True)


def render_vocabulary(r):
    html = '<div class="glass-card"><div class="card-title" style="color:#fbbf24;">🔑 Vocabulary</div><div class="card-content">'
    for v in r.get("vocabulary", []):
        html += f"""
        <div style="margin-bottom:0.75rem;">
            <span class="term-badge">{v.get('term','')}</span>
            <span style="color:rgba(255,255,255,0.65); font-size:0.88rem; margin-left:0.5rem;">{v.get('definition','')}</span>
        </div>"""
    html += "</div></div>"
    st.markdown(html, unsafe_allow_html=True)


def render_study_notes(r):
    st.markdown("""
    <div class="glass-card">
        <div class="card-title" style="color:#38bdf8;">📚 Study Notes</div>
    </div>""", unsafe_allow_html=True)
    st.markdown(r.get("study_notes", "No study notes generated."))


def render_practice_questions(r):
    for i, q in enumerate(r.get("practice_questions", []), 1):
        st.markdown(f"""
        <div class="quiz-block">
            <strong style="color:#f87171;">Q{i}:</strong> {q.get('question','')}
            <div style="margin-top:0.5rem; padding-left:1rem; border-left:2px solid rgba(248,113,113,0.3); color:rgba(255,255,255,0.7);">
                <strong>A:</strong> {q.get('answer','')}
            </div>
        </div>""", unsafe_allow_html=True)


def render_difficulty(text):
    d = analyze_difficulty(text)
    gc = f"gauge-{d['level'].lower()}"
    st.markdown(f"""
    <div class="glass-card">
        <div class="card-title" style="color:#e879f9;">📊 Lecture Difficulty</div>
        <div class="gauge-container">
            <div class="gauge-visual {gc}" style="--pct:{d['score']}%">
                <div class="gauge-inner"><span>{d['score']}</span></div>
            </div>
            <div class="gauge-details">
                <div class="gauge-row"><span class="gauge-label">Level</span><span class="gauge-value">{d['emoji']} {d['level']}</span></div>
                <div class="gauge-row"><span class="gauge-label">Audience</span><span class="gauge-value">{d['grade']}</span></div>
                <div class="gauge-row"><span class="gauge-label">Study Time</span><span class="gauge-value">⏱️ {d['study_time']}</span></div>
                <div class="gauge-row"><span class="gauge-label">Words</span><span class="gauge-value">{d['words']}</span></div>
                <div class="gauge-row" style="border:none;"><span class="gauge-label">Sentences</span><span class="gauge-value">{d['sentences']}</span></div>
            </div>
        </div>
    </div>""", unsafe_allow_html=True)


def render_chat(transcript):
    st.markdown("""
    <div class="glass-card">
        <div class="card-title" style="color:#a78bfa;">💬 Ask About This Lecture</div>
        <div class="card-content">Ask any question about the lecture — get explanations, more examples, or clarification.</div>
    </div>""", unsafe_allow_html=True)

    if "chat_history" not in st.session_state:
        st.session_state.chat_history = []

    if st.session_state.chat_history:
        html = '<div class="chat-container">'
        for m in st.session_state.chat_history:
            if m["role"] == "user":
                html += f'<div class="chat-msg chat-msg-user"><div class="chat-bubble bubble-user">{m["content"]}</div></div>'
            else:
                html += f'<div class="chat-msg"><div class="chat-bubble bubble-ai">{m["content"]}</div></div>'
        html += '</div>'
        st.markdown(html, unsafe_allow_html=True)

    with st.form("chat_form", clear_on_submit=True):
        msg = st.text_input("Your question...", placeholder="e.g. Can you explain this topic more simply?", label_visibility="collapsed")
        c1, c2 = st.columns([1, 5])
        with c1:
            send = st.form_submit_button("Send 🚀", type="primary", use_container_width=True)
        with c2:
            clear = st.form_submit_button("Clear 🗑️", use_container_width=True)

    if send and msg:
        st.session_state.chat_history.append({"role": "user", "content": msg})
        if has_api_key():
            with st.spinner("🤖 Thinking..."):
                resp = get_chat_response(transcript, st.session_state.chat_history, msg)
                st.session_state.chat_history.append({"role": "ai", "content": resp})
        else:
            st.session_state.chat_history.append({"role": "ai", "content": "Add a free Google API key to enable AI chat! 🔑"})
        st.rerun()

    if clear:
        st.session_state.chat_history = []
        st.rerun()


# ━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━
#  SIDEBAR
# ━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━

def render_sidebar():
    api = has_api_key()
    with st.sidebar:
        st.markdown("## 🎓 Lecture Analyzer")
        st.markdown(
            '<span style="color:#34d399;">🟢 AI Active</span>' if api
            else '<span style="color:#fbbf24;">🟡 Demo Mode</span>',
            unsafe_allow_html=True,
        )
        if api:
            st.caption("Using Google Gemini (Free)")

        st.markdown("---")
        st.markdown("### ✨ Features")
        for f in [
            "📝 Lecture summaries",
            "🎯 Key takeaways",
            "📋 Topic timeline",
            "🔑 Vocabulary & definitions",
            "📚 Study notes",
            "❓ Practice questions",
            "💬 AI chat assistant",
            "📊 Difficulty analysis",
            "📥 PDF export",
        ]:
            st.markdown(f'<div class="feature-item">{f}</div>', unsafe_allow_html=True)

        st.markdown("---")
        st.markdown("### 📖 How to Use")
        st.markdown("""
        1. **Paste** or **upload** a lecture transcript
        2. Click **\"🔍 Analyze Lecture\"**
        3. Explore tabs: Summary, Notes, Quiz, Chat
        4. **Export** everything as a PDF!
        """)

        if not api:
            st.markdown("---")
            st.markdown("### 🔑 Enable AI (Free!)")
            st.markdown("""
            1. Go to [aistudio.google.com](https://aistudio.google.com/apikey)
            2. Click **\"Create API Key\"**
            3. Add to `.env`: `GOOGLE_API_KEY=your_key`
            4. Restart the app
            """)

        st.markdown("---")
        st.markdown(
            "<p style='text-align:center; color:rgba(255,255,255,0.25); font-size:0.7rem;'>"
            "v1.0 · Made with ❤️ for students</p>",
            unsafe_allow_html=True,
        )


# ━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━
#  MAIN APP
# ━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━

def main():
    inject_css()
    render_sidebar()

    # Hero
    st.markdown("""
    <div class="hero">
        <h1>🎓 AI Lecture Transcript Analyzer</h1>
        <p>Transform lecture transcripts into organized study materials instantly</p>
    </div>
    """, unsafe_allow_html=True)

    # Session state
    if "results" not in st.session_state:
        st.session_state.results = None
    if "transcript_text" not in st.session_state:
        st.session_state.transcript_text = ""

    # Stats dashboard
    nc = st.session_state.get("lecture_count", 0)
    wp = st.session_state.get("words_analyzed", 0)
    c1, c2, c3 = st.columns(3)
    with c1:
        st.markdown(f'<div class="metric-card"><div class="metric-value">{nc}</div><div class="metric-label">Lectures Analyzed</div></div>', unsafe_allow_html=True)
    with c2:
        st.markdown(f'<div class="metric-card"><div class="metric-value">{wp}</div><div class="metric-label">Words Processed</div></div>', unsafe_allow_html=True)
    with c3:
        mode = "AI Mode" if has_api_key() else "Demo"
        st.markdown(f'<div class="metric-card"><div class="metric-value">{"🧠" if has_api_key() else "🎭"}</div><div class="metric-label">{mode}</div></div>', unsafe_allow_html=True)

    st.markdown('<div class="divider"></div>', unsafe_allow_html=True)

    # Input
    st.markdown(
        '<p style="color:rgba(255,255,255,0.65); font-size:1.05rem; font-weight:600; margin-bottom:0.5rem;">'
        '📋 Paste your lecture transcript or upload a file</p>',
        unsafe_allow_html=True,
    )

    uploaded = st.file_uploader("Upload transcript", type=["pdf", "docx", "txt"], label_visibility="collapsed",
                                 help="Upload a PDF, Word document, or text file")

    file_text = ""
    if uploaded:
        file_text = extract_text(uploaded)
        if file_text:
            st.success(f"✅ Extracted {len(file_text.split())} words from **{uploaded.name}**")

    transcript = st.text_area(
        "Transcript", height=200, value=file_text if file_text else "",
        placeholder="Paste your lecture transcript, class notes, or recorded lecture text here...",
        key="transcript_area", label_visibility="collapsed",
    )

    if transcript:
        wc = len(transcript.split())
        st.markdown(f'<div class="stat-row"><span class="stat-pill">📊 {wc} words</span><span class="stat-pill">🔤 {len(transcript)} characters</span></div>', unsafe_allow_html=True)

    # Buttons
    c1, c2, c3 = st.columns([1.5, 1, 4])
    with c1:
        analyze = st.button("🔍 Analyze Lecture", type="primary", use_container_width=True)
    with c2:
        clear = st.button("🗑️ Clear", type="secondary", use_container_width=True)

    if clear:
        st.session_state.results = None
        st.session_state.transcript_text = ""
        st.rerun()

    st.markdown('<div class="divider"></div>', unsafe_allow_html=True)

    # Analyze
    if analyze:
        if not transcript or len(transcript.strip()) < 30:
            st.warning("⚠️ Please paste at least a few sentences of transcript to analyze.")
        else:
            use_ai = has_api_key()
            msg = "🧠 AI is analyzing your lecture..." if use_ai else "🧠 Processing in demo mode..."

            with st.spinner(msg):
                try:
                    results = analyze_transcript(transcript) if use_ai else get_demo_results(transcript)
                    st.session_state.results = results
                    st.session_state.transcript_text = transcript

                    if "lecture_count" not in st.session_state:
                        st.session_state.lecture_count = 0
                    if "words_analyzed" not in st.session_state:
                        st.session_state.words_analyzed = 0
                    st.session_state.lecture_count += 1
                    st.session_state.words_analyzed += len(transcript.split())

                    st.success("✅ Lecture analyzed!" if use_ai else "✅ Demo results generated! Add a free API key for real AI analysis.")
                except json.JSONDecodeError:
                    st.error("❌ AI returned unexpected format. Please try again.")
                except Exception as e:
                    st.error(f"❌ Error: {str(e)}")

    # Results
    if st.session_state.results:
        r = st.session_state.results
        t = st.session_state.get("transcript_text", transcript)

        # Title
        title = r.get("title", "Lecture Analysis")
        st.markdown(f'<h2 style="color:white; text-align:center; margin-bottom:1.5rem;">📖 {title}</h2>', unsafe_allow_html=True)

        # 5 Tabs
        tab1, tab2, tab3, tab4, tab5 = st.tabs([
            "📝 Overview", "📚 Study Notes", "❓ Practice Questions", "💬 AI Chat", "📥 Export"
        ])

        with tab1:
            render_difficulty(t)
            left, right = st.columns(2)
            with left:
                render_summary(r)
            with right:
                render_takeaways(r)
            render_timeline(r)
            render_vocabulary(r)

        with tab2:
            render_study_notes(r)

        with tab3:
            st.markdown("""
            <div class="glass-card">
                <div class="card-title" style="color:#f87171;">❓ Practice Questions</div>
                <div class="card-content">Test your understanding of the lecture with these AI-generated questions.</div>
            </div>""", unsafe_allow_html=True)
            render_practice_questions(r)

        with tab4:
            render_chat(t)

        with tab5:
            st.markdown("""
            <div class="glass-card">
                <div class="card-title" style="color:#60a5fa;">📥 Export Study Materials</div>
                <div class="card-content">Download all your lecture analysis as a formatted PDF.</div>
            </div>""", unsafe_allow_html=True)
            pdf = generate_pdf(r)
            st.download_button(
                "📥 Download PDF Report", data=pdf,
                file_name=f"lecture_analysis_{datetime.now().strftime('%Y%m%d_%H%M')}.pdf",
                mime="application/pdf", type="primary", use_container_width=True,
            )
            with st.expander("📋 Copy All (Plain Text)", expanded=False):
                txt = f"TITLE: {r.get('title','')}\n\nSUMMARY:\n{r.get('summary','')}\n\n"
                txt += "KEY TAKEAWAYS:\n" + "\n".join(f"• {t}" for t in r.get("key_takeaways", [])) + "\n\n"
                txt += "VOCABULARY:\n" + "\n".join(f"• {v['term']}: {v['definition']}" for v in r.get("vocabulary", [])) + "\n\n"
                txt += "STUDY NOTES:\n" + r.get("study_notes", "") + "\n\n"
                txt += "PRACTICE QUESTIONS:\n" + "\n".join(f"Q: {q['question']}\nA: {q['answer']}\n" for q in r.get("practice_questions", []))
                st.code(txt, language=None)

    # Footer
    st.markdown("""
    <div class="app-footer">
        🎓 AI Lecture Transcript Analyzer · Built for students using AI<br>
        <span style="font-size:0.75rem;">Powered by Google Gemini · Made with Streamlit</span>
    </div>
    """, unsafe_allow_html=True)


if __name__ == "__main__":
    main()
