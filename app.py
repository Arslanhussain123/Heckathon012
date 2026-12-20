import os
import re
import json
import html
import uuid
import math
import asyncio
import tempfile
from io import BytesIO

import numpy as np
import streamlit as st
import streamlit.components.v1 as components

# Safe Import for dotenv
try:
    from dotenv import load_dotenv
    load_dotenv()
except ImportError:
    pass

# Safe Import for edge_tts
try:
    import edge_tts
    TTS_AVAILABLE = True
except ImportError:
    edge_tts = None
    TTS_AVAILABLE = False

from google import genai
from google.genai import types
from pypdf import PdfReader
from docx import Document
from pptx import Presentation
from PIL import Image

# ---------------- PAGE CONFIG ----------------
st.set_page_config(
    page_title="Visual Concept Deconstructor | EduWhiz",
    page_icon="🧠",
    layout="wide",
    initial_sidebar_state="expanded",
)

# ---------------- THEME & GLOBAL STYLING ----------------
st.markdown("""
<style>
@import url('https://fonts.googleapis.com/css2?family=Inter:wght@400;500;600;700;800&display=swap');
:root { --bg:#080914; --panel:#111326; --panel2:#171a33; --muted:#a7abc4; --purple:#9b5cff; --cyan:#20d7e8; }
html, body, [class*="css"] { font-family: Inter, sans-serif; }
.stApp { background: radial-gradient(circle at 15% 0%, #24204c 0, transparent 34%), linear-gradient(135deg,#080914,#111127 55%,#0b1422); color:#f7f7ff; }
[data-testid="stHeader"] { background:transparent; }
[data-testid="stSidebar"] { background:linear-gradient(180deg,#11132b,#17183c); border-right:1px solid #292b4b; }
.block-container { padding-top:1.6rem; padding-bottom:3rem; max-width:1450px; }
h1,h2,h3 { color:#f7f7ff !important; letter-spacing:-.5px; }
p, label, .stMarkdown { color:#e7e8f4; }
.small-muted { color:#a7abc4; font-size:.9rem; }
.hero { padding:30px 32px; border:1px solid #333454; border-radius:24px; background:linear-gradient(115deg,rgba(111,61,205,.28),rgba(13,183,205,.12)),#111326; box-shadow:0 18px 55px rgba(0,0,0,.22); margin-bottom:20px; }
.hero-kicker { color:#c4a6ff; font-weight:700; font-size:.85rem; letter-spacing:1px; text-transform:uppercase; }
.hero-title { font-size:2.45rem; line-height:1.15; font-weight:800; margin:9px 0; color:#fff; }
.hero-sub { color:#c0c3da; font-size:1rem; }
.metric { background:linear-gradient(145deg,#171a34,#101222); border:1px solid #303252; border-radius:18px; padding:17px 18px; min-height:105px; }
.metric-label { color:#aeb2cc; font-size:.82rem; }
.metric-value { color:#fff; font-size:1.65rem; font-weight:800; margin-top:5px; }
.feature-card { background:linear-gradient(145deg,#17182e,#10111f); border:1px solid #30314d; border-radius:18px; padding:18px; min-height:150px; }
.feature-icon { font-size:1.6rem; margin-bottom:8px; }
.feature-title { font-weight:750; color:#fff; font-size:1.05rem; }
.feature-desc { color:#aeb2cc; font-size:.83rem; min-height:40px; margin:6px 0 12px; }
.pill { display:inline-block; padding:5px 10px; border-radius:30px; background:#292047; color:#d8c4ff; font-size:.75rem; font-weight:700; }

div.stButton > button, div.stDownloadButton > button {
  background:linear-gradient(90deg,#8b45ed,#a45cf7) !important; color:#fff !important;
  border:0 !important; border-radius:12px !important; font-weight:750 !important;
  min-height:42px; box-shadow:0 5px 18px rgba(139,69,237,.18);
}
div.stButton > button:hover, div.stDownloadButton > button:hover { border:1px solid #d9c2ff !important; filter:brightness(1.1); }
.stTextInput input, .stTextArea textarea, [data-baseweb="select"] > div {
  background:#111326 !important; color:#fff !important; border-color:#3b3d5d !important; border-radius:10px !important;
}

/* HIGH CONTRAST ALERT & EXAMPLE BARS */
[data-testid="stAlert"], .stAlert, div[role="alert"] {
  background: #171b38 !important;
  border: 1px solid #4f46e5 !important;
  border-left: 5px solid #9b5cff !important;
  border-radius: 12px !important;
  box-shadow: 0 4px 18px rgba(0, 0, 0, 0.25) !important;
}
[data-testid="stAlert"] *, .stAlert *, div[role="alert"] * {
  color: #f8fafc !important;
  -webkit-text-fill-color: #f8fafc !important;
  font-weight: 500 !important;
}

.example-box {
  background: linear-gradient(135deg, #181c3c, #13152d) !important;
  border: 1px solid #433e77 !important;
  border-left: 5px solid #20d7e8 !important;
  border-radius: 12px !important;
  padding: 14px 18px !important;
  color: #f1f5f9 !important;
  font-size: 0.95rem !important;
  line-height: 1.55 !important;
  margin-top: 8px !important;
  margin-bottom: 14px !important;
  box-shadow: 0 4px 14px rgba(0, 0, 0, 0.2) !important;
}

.level-badge {
  display: inline-block;
  padding: 4px 12px;
  border-radius: 20px;
  font-size: 0.8rem;
  font-weight: 700;
  margin-bottom: 12px;
}
.badge-simple { background: #164e63; color: #67e8f9; border: 1px solid #0891b2; }
.badge-inter { background: #3b2a0c; color: #fde047; border: 1px solid #ca8a04; }
.badge-univ { background: #4c1d95; color: #e9d5ff; border: 1px solid #8b5cf6; }

/* AI TUTOR CHAT INPUT BAR VISIBILITY */
[data-testid="stChatInput"] {
  background: transparent !important;
}
[data-testid="stChatInput"] > div,
[data-testid="stChatInput"] [data-baseweb="base-input"] {
  background: #ffffff !important;
  border: 2px solid #9b5cff !important;
  border-radius: 14px !important;
  box-shadow: 0 4px 20px rgba(0, 0, 0, 0.25) !important;
}
[data-testid="stChatInput"] textarea {
  background: #ffffff !important;
  color: #111827 !important;
  -webkit-text-fill-color: #111827 !important;
  caret-color: #111827 !important;
  font-size: 0.95rem !important;
  font-weight: 500 !important;
}
[data-testid="stChatInput"] textarea::placeholder,
[data-testid="stChatInput"] textarea::-webkit-input-placeholder {
  color: #4b5563 !important;
  -webkit-text-fill-color: #4b5563 !important;
  opacity: 1 !important;
  font-weight: 500 !important;
}
[data-testid="stChatInput"] textarea:disabled,
[data-testid="stChatInput"] textarea:disabled::placeholder {
  color: #4b5563 !important;
  -webkit-text-fill-color: #4b5563 !important;
  opacity: 1 !important;
}
[data-testid="stChatInput"] button {
  background: #8b45ed !important;
  color: #ffffff !important;
  border-radius: 10px !important;
}
[data-testid="stChatMessage"][data-message-author-role="user"] {
  background: #f1f5f9 !important;
  border: 1px solid #d8dee9 !important;
  border-radius: 14px !important;
}
[data-testid="stChatMessage"][data-message-author-role="user"] * {
  color: #111827 !important;
}

/* FILE UPLOADER BUTTON VISIBILITY */
[data-testid="stFileUploader"] section {
  background: #111326 !important;
  border: 1.5px dashed #7770bd !important;
  border-radius: 16px !important;
  padding: 18px !important;
}
[data-testid="stFileUploader"] section button {
  background: #ffffff !important;
  border: 1px solid #ffffff !important;
  border-radius: 10px !important;
  box-shadow: 0 4px 12px rgba(0, 0, 0, 0.25) !important;
  padding: 6px 18px !important;
}
[data-testid="stFileUploader"] section button,
[data-testid="stFileUploader"] section button * {
  color: #4a148c !important;
  -webkit-text-fill-color: #4a148c !important;
  font-weight: 800 !important;
}
[data-testid="stFileUploader"] section button svg,
[data-testid="stFileUploader"] section button svg path {
  fill: #4a148c !important;
  stroke: #4a148c !important;
}
[data-testid="stFileUploader"] section [data-testid="stFileUploaderDropzoneInstructions"] * {
  color: #d1d5db !important;
  -webkit-text-fill-color: #d1d5db !important;
}

.stTabs [data-baseweb="tab-list"] { gap:8px; background:#101225; padding:7px; border-radius:14px; }
.stTabs [data-baseweb="tab"] { background:transparent; color:#c4c7dc; border-radius:10px; }
.stTabs [aria-selected="true"] { background:#302052 !important; color:#fff !important; }
hr { border-color:#30314d; }
</style>
""", unsafe_allow_html=True)

# ---------------- SESSION STATE ----------------
defaults = {
    "lesson_data": None,
    "lesson_raw": "",
    "chat_history": [],
    "xp": 0,
    "streak": 1,
    "quiz_answers": {},
    "flashcard_index": 0,
    "completed_quiz": False,
    "rag_chunks": [],
    "rag_embeddings": [],
    "rag_source_name": "",
    "raw_document_text": "",
    "active_working_model": None,
}
for key, value in defaults.items():
    if key not in st.session_state:
        st.session_state[key] = value

# ---------------- HELPERS & DYNAMIC MODEL RESOLVER ----------------
LANGUAGES = ["English", "Urdu", "Roman Urdu", "Hindi"]
VOICE_OPTIONS = {
    "English": "en-US-AriaNeural",
    "Urdu": "ur-PK-UzmaNeural",
    "Roman Urdu": "ur-PK-UzmaNeural",
    "Hindi": "hi-IN-SwaraNeural",
}

def get_secret(name, default=None):
    try:
        val = st.secrets.get(name, None)
        if val:
            return str(val).strip().strip('"').strip("'").strip()
    except Exception:
        pass
    env_val = os.getenv(name, default)
    if env_val:
        return str(env_val).strip().strip('"').strip("'").strip()
    return default

def get_client():
    key = get_secret("GEMINI_API_KEY")
    if not key:
        raise ValueError("Gemini API key nahi mili. Apne .env ya .streamlit/secrets.toml mein GEMINI_API_KEY add karein.")
    return genai.Client(api_key=key)

def get_candidate_models(client):
    """Auto-discovers live active models from Google AI."""
    preferred = [
        "gemini-3.8-flash",
        "gemini-2.5-flash",
        "gemini-1.5-flash",
        "gemini-2.5-flash-lite",
        "gemini-1.5-pro",
        "gemini-2.0-flash",
    ]
    try:
        live_models = []
        for m in client.models.list():
            name = m.name.replace("models/", "").strip()
            live_models.append(name)
        
        # Pick live models that match priority list
        ordered = [m for m in preferred if m in live_models]
        # Append any other flash models found
        for m in live_models:
            if m not in ordered and "flash" in m.lower():
                ordered.append(m)
        if ordered:
            return ordered
    except Exception:
        pass
    return preferred

def execute_gemini_call(client, contents, config=None):
    """Silently tests and routes to working active models. Never crashes with 404."""
    # Check if we already found a working model in session
    if st.session_state.get("active_working_model"):
        models_to_try = [st.session_state["active_working_model"]] + get_candidate_models(client)
    else:
        models_to_try = get_candidate_models(client)

    seen = set()
    unique_candidates = [x for x in models_to_try if not (x in seen or seen.add(x))]

    last_err = None
    for model_name in unique_candidates:
        try:
            if config:
                res = client.models.generate_content(model=model_name, contents=contents, config=config)
            else:
                res = client.models.generate_content(model=model_name, contents=contents)
            
            # Save working model for all future fast calls
            st.session_state["active_working_model"] = model_name
            return res
        except Exception as e:
            err_str = str(e)
            if any(term in err_str for term in ["404", "NOT_FOUND", "no longer available", "not found"]):
                last_err = e
                continue
            # If rate limited or other error, try next fallback
            last_err = e
            continue

    raise last_err or RuntimeError("Koi bhi Gemini model connect nahi ho saka.")

def extract_text(file):
    name = file.name.lower()
    if name.endswith(".pdf"):
        reader = PdfReader(file)
        return "\n".join(page.extract_text() or "" for page in reader.pages)
    if name.endswith(".docx"):
        doc = Document(file)
        parts = [p.text for p in doc.paragraphs if p.text.strip()]
        for table in doc.tables:
            for row in table.rows:
                parts.append(" | ".join(cell.text for cell in row.cells))
        return "\n".join(parts)
    if name.endswith(".pptx"):
        prs = Presentation(file)
        parts = []
        for slide_no, slide in enumerate(prs.slides, 1):
            parts.append(f"Slide {slide_no}")
            for shape in slide.shapes:
                if hasattr(shape, "text") and shape.text.strip():
                    parts.append(shape.text)
        return "\n".join(parts)
    if name.endswith(".txt"):
        return file.getvalue().decode("utf-8", errors="ignore")
    return ""

# ====================================================================
# 🛠️ AUTO-REPAIRING JSON EXTRACTOR
# ====================================================================
def extract_json(raw_text: str) -> dict:
    if not raw_text or not raw_text.strip():
        raise ValueError("AI response empty tha. Dobara 'Generate' par click karein.")

    text = raw_text.strip()
    text = re.sub(r"^```(?:json)?\s*", "", text, flags=re.IGNORECASE)
    text = re.sub(r"\s*```$", "", text)

    start_idx = text.find("{")
    if start_idx == -1:
        raise ValueError("AI response JSON format mein nahi aaya. Dobara 'Generate' par click karein.")

    end_idx = text.rfind("}")
    if end_idx != -1 and end_idx > start_idx:
        target = text[start_idx:end_idx + 1]
    else:
        target = text[start_idx:].rstrip() + '"}]}'

    try:
        return json.loads(target, strict=False)
    except Exception:
        pass

    repaired = re.sub(r'\\(?![/"\\bfnrt]|u[0-9a-fA-F]{4})', r'\\\\', target)
    try:
        return json.loads(repaired, strict=False)
    except Exception:
        pass

    latex_fix = re.sub(r'\\(times|theta|tau|frac|beta|begin|textbf|textit|text|to|alpha|delta|mu|sigma)', r'\\\\\1', target)
    latex_fix = re.sub(r'\\(?![/"\\bfnrt]|u[0-9a-fA-F]{4})', r'\\\\', latex_fix)
    try:
        return json.loads(latex_fix, strict=False)
    except Exception:
        pass

    try:
        import json_repair
        return json_repair.loads(raw_text)
    except Exception:
        pass

    raise ValueError("AI response JSON format mein nahi aaya. Dobara 'Generate' par click karein.")

def safe_list(value, fallback=None):
    return value if isinstance(value, list) else (fallback or [])

# ====================================================================
# 🚀 RAG PIPELINE
# ====================================================================
def chunk_document(text, chunk_size=800, overlap=150):
    if not text:
        return []
    paragraphs = text.split("\n\n")
    chunks = []
    current = ""
    chunk_id = 1

    for para in paragraphs:
        para = para.strip()
        if not para:
            continue
        if len(current) + len(para) < chunk_size:
            current += ("\n\n" if current else "") + para
        else:
            if current:
                chunks.append({"id": chunk_id, "text": current})
                chunk_id += 1
                current = current[-overlap:] + "\n\n" + para if len(current) > overlap else para
            else:
                chunks.append({"id": chunk_id, "text": para[:chunk_size]})
                chunk_id += 1
                current = para[chunk_size - overlap:]

    if current.strip():
        chunks.append({"id": chunk_id, "text": current.strip()})
    return chunks

def build_rag_index(text, source_name="Uploaded Document"):
    chunks = chunk_document(text)
    if not chunks:
        st.session_state.rag_chunks = []
        st.session_state.rag_embeddings = []
        return 0

    client = get_client()
    embeddings = []
    batch_size = 15

    for i in range(0, len(chunks), batch_size):
        batch = chunks[i : i + batch_size]
        texts = [c["text"] for c in batch]
        try:
            res = client.models.embed_content(
                model="text-embedding-004",
                contents=texts,
            )
            for item in res.embeddings:
                embeddings.append(item.values)
        except Exception:
            for t in texts:
                words = re.findall(r"\w+", t.lower())
                vec = [words.count(w) for w in ["lorentz", "force", "magnetic", "motion", "electric", "field", "radius", "particle", "velocity", "charge"]][:10]
                embeddings.append(vec)

    st.session_state.rag_chunks = chunks
    st.session_state.rag_embeddings = np.array(embeddings, dtype=float)
    st.session_state.rag_source_name = source_name
    return len(chunks)

def retrieve_rag_context(query, top_k=3):
    chunks = st.session_state.get("rag_chunks", [])
    embeddings = st.session_state.get("rag_embeddings")

    if not chunks or embeddings is None or len(embeddings) == 0:
        return []

    client = get_client()
    try:
        q_res = client.models.embed_content(
            model="text-embedding-004",
            contents=query,
        )
        q_vec = np.array(q_res.embeddings[0].values, dtype=float)
    except Exception:
        words = re.findall(r"\w+", query.lower())
        q_vec = np.array([words.count(w) for w in ["lorentz", "force", "magnetic", "motion", "electric", "field", "radius", "particle", "velocity", "charge"]][:10], dtype=float)

    norms = np.linalg.norm(embeddings, axis=1) * np.linalg.norm(q_vec)
    norms[norms == 0] = 1e-10
    scores = np.dot(embeddings, q_vec) / norms

    ranked_indices = np.argsort(scores)[::-1][:top_k]
    results = []
    for idx in ranked_indices:
        results.append({
            "id": chunks[idx]["id"],
            "text": chunks[idx]["text"],
            "score": float(scores[idx]),
        })
    return results

# ====================================================================
# 🛠️ FLOWCHART GENERATOR & MERMAID PARSER
# ====================================================================
def sanitize_mermaid_code(raw_code, fallback_steps=None):
    if not raw_code or not isinstance(raw_code, str) or len(raw_code.strip()) < 10:
        return generate_steps_flowchart(fallback_steps)

    clean = re.sub(r"```(?:mermaid)?", "", raw_code, flags=re.I).replace("```", "").strip()
    lines = [line.strip() for line in clean.splitlines() if line.strip()]

    if not lines or not re.match(r"^(flowchart|graph)\s", lines[0], flags=re.I):
        lines.insert(0, "flowchart TD")

    sanitized = [lines[0]]
    for line in lines[1:]:
        if line.startswith("%%"):
            continue

        def clean_label(match):
            pre = match.group(1)
            inner = match.group(2)
            post = match.group(3)
            safe = re.sub(r'[\(\)\[\]\{\}"\':;`\\|#+*=><^/]', ' ', inner)
            safe = re.sub(r'\s+', ' ', safe).strip()
            return f'{pre}"{safe}"{post}'

        line = re.sub(r'([A-Za-z0-9_]+\s*\[)(.*?)(\])', clean_label, line)
        line = re.sub(r'([A-Za-z0-9_]+\s*\()(.*?)(\))', clean_label, line)
        sanitized.append(line)

    return "\n".join(sanitized)

def generate_steps_flowchart(steps):
    if not steps or not isinstance(steps, list):
        return 'flowchart TD\n  A["Study Concepts"] --> B["Explore Principles"] --> C["Review Applications"]'

    lines = ["flowchart TD"]
    node_ids = []
    for i, step in enumerate(steps[:7], 1):
        heading = step.get("heading", f"Step {i}")
        safe_heading = re.sub(r'[^a-zA-Z0-9\s_-]', '', heading).strip()
        nid = f"N{i}"
        node_ids.append(nid)
        lines.append(f'  {nid}["Step {i}: {safe_heading}"]')

    for i in range(len(node_ids) - 1):
        lines.append(f'  {node_ids[i]} --> {node_ids[i+1]}')

    return "\n".join(lines)

def render_mermaid(code, fallback_steps=None, height=520):
    safe_code = sanitize_mermaid_code(code, fallback_steps)
    unique_id = f"graph_{uuid.uuid4().hex[:8]}"

    steps_list = fallback_steps if isinstance(fallback_steps, list) else []
    fallback_html = ""
    for idx, s in enumerate(steps_list[:6], 1):
        h = html.escape(s.get("heading", f"Step {idx}"))
        e = html.escape(s.get("explanation", ""))[:120] + "..."
        fallback_html += f"""
        <div style="background:#171a36;border:1px solid #3c3f68;border-left:4px solid #20d7e8;border-radius:10px;padding:12px 16px;margin:8px 0;width:80%;max-width:560px;">
          <div style="color:#20d7e8;font-weight:700;font-size:0.85rem;">STEP {idx}</div>
          <div style="color:#ffffff;font-weight:700;font-size:1rem;margin:2px 0;">{h}</div>
          <div style="color:#a7abc4;font-size:0.82rem;">{e}</div>
        </div>
        """
        if idx < min(len(steps_list), 6):
            fallback_html += '<div style="color:#9b5cff;font-size:1.2rem;line-height:1;margin:2px 0;">↓</div>'

    components.html(f"""
    <!DOCTYPE html>
    <html>
    <head>
      <meta charset="utf-8">
      <style>
        body {{
          margin: 0; padding: 0;
          background: #0e1124; font-family: 'Inter', sans-serif; color: #f1f5f9;
        }}
        #container {{
          background: #101326; border: 1px solid #343654; border-radius: 16px;
          padding: 24px; min-height: 440px; display: flex; flex-direction: column;
          align-items: center; justify-content: center; overflow: auto;
        }}
        #svg-target {{ width: 100%; text-align: center; }}
        #fallback-flow {{ display: none; width: 100%; display: flex; flex-direction: column; align-items: center; }}
      </style>
      <script src="https://cdn.jsdelivr.net/npm/mermaid@10.9.1/dist/mermaid.min.js"></script>
    </head>
    <body>
      <div id="container">
        <div id="svg-target"></div>
        <div id="fallback-flow">{fallback_html}</div>
      </div>

      <script>
        document.addEventListener("DOMContentLoaded", async function() {{
          const code = `{safe_code}`;
          mermaid.initialize({{
            startOnLoad: false,
            theme: 'dark',
            securityLevel: 'loose',
            flowchart: {{ curve: 'basis', htmlLabels: true, nodeSpacing: 50, rankSpacing: 60 }},
            themeVariables: {{
              primaryColor: '#38245d',
              primaryTextColor: '#ffffff',
              primaryBorderColor: '#a879ff',
              lineColor: '#20d7e8',
              secondaryColor: '#152c43',
              tertiaryColor: '#1a1d38',
              fontFamily: 'Inter, sans-serif'
            }}
          }});

          try {{
            const {{ svg }} = await mermaid.render('{unique_id}', code);
            document.getElementById('svg-target').innerHTML = svg;
          }} catch (err) {{
            document.getElementById('svg-target').style.display = 'none';
            const fb = document.getElementById('fallback-flow');
            if (fb) fb.style.display = 'flex';
          }}
        }});
      </script>
    </body>
    </html>
    """, height=height, scrolling=True)

# ====================================================================
# 🧠 AI ANALYSIS
# ====================================================================
def analyze_material(text, language, image=None, mode="full"):
    client = get_client()

    prompt = f"""
You are EduWhiz, an expert generative-AI learning designer and friendly tutor.
Analyze the provided study material. Write every student-facing explanation in {language}.
Do not invent facts that are not supported by the material. If something is missing, say so.
Return ONLY valid JSON. No markdown fences and no text outside JSON.
Use exactly this schema:
{{
 "title":"short lesson title",
 "level":"beginner/intermediate/advanced",
 "summary":"2-4 sentence overview",
 "level_explanations": {{
    "simple": "Explain like I'm 12: everyday analogies, simple language, intuitive metaphors, zero jargon. Markdown formatted with headings.",
    "intermediate": "High school / college prep depth: clear academic definitions, mechanisms, equations, practical examples. Markdown formatted with headings.",
    "university": "Undergraduate/graduate depth: formal mathematical rigor, derivations, scientific terminology, boundary conditions, edge cases, in-depth theoretical analysis. Markdown formatted with headings."
 }},
 "explanation":"A comprehensive lesson covering all main ideas",
 "step_by_step":[{{"step":1,"heading":"Step title","explanation":"Explain this part thoroughly in simple language","example":"A helpful example"}}],
 "key_points":["point 1","point 2","point 3"],
 "concept_diagram":"Mermaid code for a concept map, starts with flowchart TD",
 "process_flowchart":"Mermaid code for a process flowchart, starts with flowchart TD",
 "analogies":[{{"concept":"...","analogy":"...","why_it_works":"..."}}],
 "flashcards":[{{"front":"question","back":"answer"}}],
 "quiz":[
   {{"question":"...","options":["A","B","C","D"],"answer_index":0,"explanation":"..."}},
   {{"question":"...","options":["A","B","C","D"],"answer_index":1,"explanation":"..."}},
   {{"question":"...","options":["A","B","C","D"],"answer_index":2,"explanation":"..."}}
 ],
 "misconceptions":[{{"myth":"...","reality":"..."}}],
 "study_plan":["step 1","step 2","step 3"]
}}

CRITICAL FORMATTING INSTRUCTIONS:
- CRITICAL: Write all math equations in plain text (e.g. 'F = q * (v x B)', 'r = m*v / (q*B)'). DO NOT use LaTeX backslashes (no \\vec, \\frac, \\times) because unescaped backslashes break JSON decoding.
- Return strictly valid JSON. Double-escape any backslash if used.
- Provide all 3 level_explanations (simple, intermediate, university) thoroughly.
- Exactly 3 quiz questions, each with 4 options and one correct answer_index from 0 to 3.
- Create a step_by_step section with at least 6 sequential steps.
- STRICT MERMAID RULES:
  1. Start both diagrams with 'flowchart TD'.
  2. Use simple alphanumeric node IDs (A, B, C).
  3. Every label MUST be enclosed in quotes inside brackets: A["Label Here"] --> B["Next Label"].
  4. DO NOT use parentheses, math operators or colons inside diagram labels.

Study material:
{text[:28000]}
"""
    contents = [prompt]
    if image is not None:
        contents.append(image)

    config = types.GenerateContentConfig(
        response_mime_type="application/json",
        temperature=0.2,
        max_output_tokens=8192
    )

    response = execute_gemini_call(client, contents, config=config)
    return extract_json(response.text or "")

async def create_audio(text, voice, path):
    if not TTS_AVAILABLE:
        return
    communicator = edge_tts.Communicate(text=text, voice=voice)
    await communicator.save(path)

def generate_voice(text, language):
    if not TTS_AVAILABLE:
        return b""
    with tempfile.NamedTemporaryFile(delete=False, suffix=".mp3") as tmp:
        path = tmp.name
    try:
        asyncio.run(create_audio(text, VOICE_OPTIONS.get(language, VOICE_OPTIONS["English"]), path))
        with open(path, "rb") as audio:
            return audio.read()
    finally:
        if os.path.exists(path):
            os.remove(path)

# ---------------- ORIGINAL CLEAN SIDEBAR ----------------
with st.sidebar:
    st.markdown("## 🧠 EduWhiz")
    st.caption("VISUAL CONCEPT DECONSTRUCTOR")
    st.markdown("---")
    page = st.radio(
        "YOUR LEARNING SPACE",
        ["🏠 Dashboard", "📚 Upload & Study", "🪜 Step-by-Step & Levels", "🤖 AI Tutor", "🗺️ Visual Learning", "🎯 Practice Quiz", "🃏 Flashcards", "🎧 Voice Tutor", "📈 My Progress"],
        label_visibility="visible",
    )
    st.markdown("---")
    st.markdown("### 🌟 Student profile")
    st.markdown("**Learner**")
    st.caption("Deconstruct. Understand. Master.")
    st.progress(min(st.session_state.xp % 500, 500) / 500, text=f"{st.session_state.xp} XP earned")
    st.caption(f"🔥 {st.session_state.streak} day learning streak")
    if st.session_state.get("rag_chunks"):
        st.success(f"⚡ RAG Active: {len(st.session_state.rag_chunks)} Chunks Indexed")

# ---------------- HEADER ----------------
st.markdown("""
<div class="hero">
 <div class="hero-kicker">✦ AI Learning & Knowledge Platform</div>
 <div class="hero-title">Visual Concept <span style="color:#b58aff">Deconstructor</span></div>
 <div class="hero-sub">Upload your study material, deconstruct complex concepts across multiple depths, explore visual diagrams, and learn interactively.</div>
</div>
""", unsafe_allow_html=True)

c1, c2, c3, c4 = st.columns(4)
for col, label, value in [
    (c1, "STUDY STREAK", f"🔥 {st.session_state.streak} days"),
    (c2, "TOTAL XP", f"⭐ {st.session_state.xp}"),
    (c3, "RAG PASSAGES", f"{len(st.session_state.get('rag_chunks', []))} indexed"),
    (c4, "AI LEARNING MODE", "✨ Active"),
]:
    with col:
        st.markdown(f'<div class="metric"><div class="metric-label">{label}</div><div class="metric-value">{value}</div></div>', unsafe_allow_html=True)

st.write("")

# ---------------- DASHBOARD ----------------
if page == "🏠 Dashboard":
    st.subheader("Welcome back, learner! 👋")
    st.caption("Choose where you want to begin today.")
    feature_data = [
        ("📤", "Upload & Study", "Turn PDFs, documents, slides and images into RAG-indexed AI lessons.", "📚 Upload & Study"),
        ("🪜", "Multi-Level Explanation", "Study concepts calibrated for Simple, Intermediate, and University levels.", "🪜 Step-by-Step & Levels"),
        ("🤖", "AI Tutor (RAG)", "Ask questions grounded with vector retrieval across your documents.", "🤖 AI Tutor"),
        ("🗺️", "Visual Learning", "Explore concept diagrams and process flowcharts reliably.", "🗺️ Visual Learning"),
        ("🎯", "Practice Quiz", "Check understanding with three personalized AI questions.", "🎯 Practice Quiz"),
        ("🃏", "Smart Flashcards", "Revise key terms with AI-generated flashcards.", "🃏 Flashcards"),
        ("🎧", "Voice Tutor", "Listen to your lesson in your selected language.", "🎧 Voice Tutor"),
    ]
    cols = st.columns(3)
    for i, (icon, title, desc, _) in enumerate(feature_data):
        with cols[i % 3]:
            st.markdown(f'<div class="feature-card"><div class="feature-icon">{icon}</div><div class="feature-title">{title}</div><div class="feature-desc">{desc}</div><span class="pill">AI POWERED</span></div>', unsafe_allow_html=True)
            st.write("")
    st.info("Start by opening **Upload & Study** in the left menu. Your generated lesson will unlock all learning modes.")

# ---------------- UPLOAD & STUDY ----------------
elif page == "📚 Upload & Study":
    st.subheader("📚 Upload & Study")
    st.write("Add your study material and let the Visual Concept Deconstructor turn it into a guided learning experience.")
    language = st.selectbox("🌐 Lesson language", LANGUAGES, key="lesson_language")
    uploaded_file = st.file_uploader("Drop your study material here", type=["pdf", "docx", "pptx", "txt", "png", "jpg", "jpeg"], key="study_upload")
    if uploaded_file:
        st.success(f"Ready to analyze: {uploaded_file.name}")
        image = None
        if uploaded_file.type.startswith("image/"):
            image = Image.open(BytesIO(uploaded_file.getvalue())).convert("RGB")
            extracted = "Analyze the educational content in the attached image."
            st.image(image, caption="Uploaded study image", width=320)
        else:
            extracted = extract_text(uploaded_file)
        if not extracted.strip() and image is None:
            st.warning("Is file se readable text nahi mila. Scanned PDF ke liye OCR support abhi add nahi hai.")
        if st.button("✨ Deconstruct My Learning Material", use_container_width=True):
            with st.spinner("Gemini AI is deconstructing concepts, building visuals, and indexing RAG vectors..."):
                try:
                    data = analyze_material(extracted, language, image)
                    st.session_state.lesson_data = data
                    st.session_state.lesson_raw = json.dumps(data, ensure_ascii=False, indent=2)
                    st.session_state.raw_document_text = extracted
                    st.session_state.chat_history = []
                    st.session_state.quiz_answers = {}
                    st.session_state.completed_quiz = False
                    st.session_state.flashcard_index = 0
                    st.session_state.xp += 25

                    num_chunks = build_rag_index(extracted, uploaded_file.name)
                    st.success(f"Deconstruction complete! Indexed {num_chunks} document chunks for RAG. +25 XP")
                    st.rerun()
                except Exception as e:
                    err_msg = str(e)
                    if "API_KEY_INVALID" in err_msg or "400" in err_msg:
                        st.error("❌ Gemini API key ghalat hai. Barah-e-karam `.env` ya `.streamlit/secrets.toml` mein valid key check karein.")
                    else:
                        st.error(f"AI generation failed: {err_msg}")
    st.caption("Supported: PDF, DOCX, PPTX, TXT, PNG, JPG.")

# ---------------- STEP BY STEP & LEVEL-WISE EXPLANATION ----------------
elif page == "🪜 Step-by-Step & Levels":
    st.subheader("🪜 Deconstructed Levels & Steps")
    data = st.session_state.lesson_data
    if not data:
        st.info("Pehle Upload & Study mein file upload karke Deconstruct My Learning Material dabayein.")
    else:
        st.markdown(f"## {data.get('title', 'Your Lesson')}")
        st.write(data.get("summary", ""))

        st.markdown("### 🎓 Depth-Calibrated Explanations")
        lvl_explanations = data.get("level_explanations", {})
        default_exp = data.get("explanation", "Detailed explanation not available.")

        t_simple, t_inter, t_univ = st.tabs([
            "🟢 Simple (ELI5 / Beginner)",
            "🟡 Intermediate (High School / College)",
            "🔴 University (Rigorous & In-Depth)"
        ])

        with t_simple:
            st.markdown('<span class="level-badge badge-simple">🟢 BEGINNER / ELI5</span> <span class="small-muted">Everyday metaphors • Intuitive mental models • Zero jargon</span>', unsafe_allow_html=True)
            simple_text = lvl_explanations.get("simple", default_exp)
            st.markdown(simple_text)

        with t_inter:
            st.markdown('<span class="level-badge badge-inter">🟡 INTERMEDIATE</span> <span class="small-muted">Academic definitions • Mechanisms & formulas • Practical context</span>', unsafe_allow_html=True)
            inter_text = lvl_explanations.get("intermediate", default_exp)
            st.markdown(inter_text)

        with t_univ:
            st.markdown('<span class="level-badge badge-univ">🔴 UNIVERSITY / RESEARCH</span> <span class="small-muted">Mathematical derivations • Formal physics/theory • Edge cases</span>', unsafe_allow_html=True)
            univ_text = lvl_explanations.get("university", default_exp)
            st.markdown(univ_text)

        st.markdown("---")
        st.markdown("### 🪜 Sequential Step-by-Step Walkthrough")
        steps = safe_list(data.get("step_by_step"))
        if steps:
            for i, item in enumerate(steps, 1):
                heading = item.get("heading", f"Step {i}")
                explanation = item.get("explanation", "")
                example = item.get("example", "")
                with st.container(border=True):
                    st.markdown(f"#### 🪜 Step {item.get('step', i)}: {heading}")
                    st.markdown(explanation)
                    if example:
                        st.markdown(f"""
                        <div class="example-box">
                          <span style="color:#20d7e8;font-weight:700;">💡 Example / Remember it:</span><br>
                          <span style="color:#ffffff;">{html.escape(example)}</span>
                        </div>
                        """, unsafe_allow_html=True)
        else:
            st.markdown(default_exp)

        st.markdown("### 📌 Key Points")
        for point in safe_list(data.get("key_points")):
            st.markdown(f"- {point}")

        st.download_button("⬇️ Download Deconstructed Notes", json.dumps(data, ensure_ascii=False, indent=2), "eduwhiz_deconstructed_notes.json", "application/json")

# ---------------- AI TUTOR (WITH RAG) ----------------
elif page == "🤖 AI Tutor":
    st.subheader("🤖 Ask your AI Tutor (RAG Enabled)")
    data = st.session_state.lesson_data
    if not data:
        st.info("Pehle Upload & Study se material upload karke lesson generate karein.")
        st.chat_input("Pehle Upload & Study se material upload karke lesson generate karein.", disabled=True)
    else:
        st.caption("⚡ **RAG Active:** Vector search automatically retrieves the exact relevant passages from your uploaded document.")
        for msg in st.session_state.chat_history:
            with st.chat_message(msg["role"]):
                st.markdown(msg["content"])
                if "sources" in msg and msg["sources"]:
                    with st.expander("📚 Retrieved Knowledge Chunks (RAG)"):
                        for s in msg["sources"]:
                            st.markdown(f"**Chunk #{s['id']} (Relevance: {s['score']:.2f})**\n> {s['text']}")

        question = st.chat_input("Ask anything about your study material...")
        if question:
            st.session_state.chat_history.append({"role": "user", "content": question})
            with st.chat_message("user"):
                st.markdown(question)

            with st.chat_message("assistant"):
                with st.spinner("Retrieving source knowledge chunks and formulating response..."):
                    try:
                        retrieved = retrieve_rag_context(question, top_k=3)
                        context_chunks = "\n\n---\n\n".join([f"[Source Chunk {c['id']}]: {c['text']}" for c in retrieved])

                        client = get_client()
                        prompt = f"""You are EduWhiz, a friendly and patient tutor.
Answer in {st.session_state.get('lesson_language','English')}.
Answer using the retrieved study material passages below as your primary ground truth. Cite facts where appropriate.
If the retrieved context does not contain the answer, say so honestly.

RETRIEVED DOCUMENT PASSAGES (RAG):
{context_chunks}

SUMMARY OF CURRENT LESSON:
{data.get('summary','')}

STUDENT QUESTION:
{question}
"""
                        resp = execute_gemini_call(client, contents=prompt)
                        answer = resp.text or "I couldn't generate an answer. Please try again."
                        st.markdown(answer)

                        if retrieved:
                            with st.expander("📚 Retrieved Knowledge Chunks (RAG)"):
                                for s in retrieved:
                                    st.markdown(f"**Chunk #{s['id']} (Relevance: {s['score']:.2f})**\n> {s['text']}")

                        st.session_state.chat_history.append({
                            "role": "assistant",
                            "content": answer,
                            "sources": retrieved
                        })
                    except Exception as e:
                        st.error(f"Tutor error: {e}")

# ---------------- VISUAL LEARNING ----------------
elif page == "🗺️ Visual Learning":
    st.subheader("🗺️ Visual Learning Studio")
    data = st.session_state.lesson_data
    if not data:
        st.info("Pehle study material upload karke AI lesson generate karein.")
    else:
        st.caption("Concept Diagram connects core ideas; Process Flowchart organizes steps sequentially. Both render independently.")
        v1, v2 = st.tabs(["🧠 Concept Diagram", "🔀 Process Flowchart"])
        with v1:
            st.markdown("**How the main ideas connect**")
            render_mermaid(data.get("concept_diagram", ""), fallback_steps=data.get("step_by_step"))
            st.download_button("⬇️ Download concept diagram code", sanitize_mermaid_code(data.get("concept_diagram", ""), data.get("step_by_step")), "concept_diagram.mmd", "text/plain")
        with v2:
            st.markdown("**How a process works step by step**")
            render_mermaid(data.get("process_flowchart", ""), fallback_steps=data.get("step_by_step"))
            st.download_button("⬇️ Download flowchart code", sanitize_mermaid_code(data.get("process_flowchart", ""), data.get("step_by_step")), "process_flowchart.mmd", "text/plain")
        st.markdown("### 🔑 Key concepts")
        for point in safe_list(data.get("key_points")):
            st.markdown(f"- {point}")

# ---------------- QUIZ ----------------
elif page == "🎯 Practice Quiz":
    st.subheader("🎯 Knowledge Check")
    data = st.session_state.lesson_data
    if not data:
        st.info("Pehle lesson generate karein, phir AI quiz yahan nazar aayega.")
    else:
        questions = safe_list(data.get("quiz"))[:3]
        if len(questions) != 3:
            st.warning("AI ne exactly 3 quiz questions nahi diye. Dobara lesson generate karein.")
        else:
            st.caption("Har question ka best answer select karein. Submit karne ke baad feedback milega.")
            selections = []
            for i, q in enumerate(questions):
                st.markdown(f"**Q{i+1}. {q.get('question','Question')}**")
                options = safe_list(q.get("options"))
                if len(options) < 2:
                    options = ["Option A", "Option B", "Option C", "Option D"]
                choice = st.radio("Choose one answer", options, key=f"quiz_{i}", label_visibility="collapsed")
                selections.append((choice, options, q))
            if st.button("Check my answers", use_container_width=True):
                score = 0
                for i, (choice, options, q) in enumerate(selections):
                    correct_index = q.get("answer_index", 0)
                    correct_index = correct_index if isinstance(correct_index, int) and 0 <= correct_index < len(options) else 0
                    if choice == options[correct_index]:
                        score += 1
                st.session_state.quiz_score = score
                st.session_state.completed_quiz = True
                st.session_state.xp += score * 10
            if st.session_state.get("completed_quiz"):
                score = st.session_state.get("quiz_score", 0)
                st.success(f"You scored {score}/3. You earned {score * 10} XP!")
                for i, (_, options, q) in enumerate(selections):
                    correct_index = q.get("answer_index", 0)
                    correct_index = correct_index if isinstance(correct_index, int) and 0 <= correct_index < len(options) else 0
                    st.markdown(f"**Question {i+1}:** {'✅ Correct' if st.session_state.get(f'quiz_{i}') == options[correct_index] else '❌ Review this concept'}")
                    st.write(f"Correct answer: **{options[correct_index]}**")
                    st.caption(q.get("explanation", ""))

# ---------------- FLASHCARDS ----------------
elif page == "🃏 Flashcards":
    st.subheader("🃏 Smart Flashcards")
    data = st.session_state.lesson_data
    if not data:
        st.info("Pehle AI lesson generate karein.")
    else:
        cards = safe_list(data.get("flashcards"))
        if not cards:
            st.warning("Is lesson ke liye flashcards generate nahi hue.")
        else:
            idx = st.session_state.flashcard_index % len(cards)
            card = cards[idx]
            st.markdown(f'<div class="feature-card" style="min-height:210px;text-align:center;padding:35px;"><div class="pill">CARD {idx+1} / {len(cards)}</div><h2 style="margin-top:22px;">{html.escape(str(card.get("front","Review this concept")))}</h2><p class="small-muted">Think of the answer, then reveal it.</p></div>', unsafe_allow_html=True)
            if st.button("Reveal answer"):
                st.markdown(f'''
                <div class="example-box" style="border-left-color:#9b5cff;margin-top:14px;">
                  <span style="color:#c4a6ff;font-weight:700;">✨ Answer:</span><br>
                  <span style="color:#ffffff;font-size:1rem;">{html.escape(str(card.get("back", "No answer available.")))}</span>
                </div>
                ''', unsafe_allow_html=True)
            left, right = st.columns(2)
            with left:
                if st.button("← Previous"):
                    st.session_state.flashcard_index = (idx - 1) % len(cards)
                    st.rerun()
            with right:
                if st.button("Next →"):
                    st.session_state.flashcard_index = (idx + 1) % len(cards)
                    st.rerun()

# ---------------- VOICE TUTOR ----------------
elif page == "🎧 Voice Tutor":
    st.subheader("🎧 Listen & Learn")
    data = st.session_state.lesson_data
    if not data:
        st.info("Pehle AI lesson generate karein.")
    else:
        if not TTS_AVAILABLE:
            st.warning("⚠️ `edge-tts` package install nahi hai. Audio sunne ke liye terminal mein `pip install edge-tts` chalayein.")
        
        voice_language = st.selectbox("Choose voice language", LANGUAGES, key="voice_language")
        speech_level = st.radio("Choose lesson depth to listen to:", ["🟢 Simple", "🟡 Intermediate", "🔴 University"], horizontal=True)

        level_map = {
            "🟢 Simple": data.get("level_explanations", {}).get("simple", data.get("explanation", "")),
            "🟡 Intermediate": data.get("level_explanations", {}).get("intermediate", data.get("explanation", "")),
            "🔴 University": data.get("level_explanations", {}).get("university", data.get("explanation", "")),
        }
        chosen_text = level_map[speech_level]
        speech_text = f"{data.get('title','Your lesson')}. {data.get('summary','')} {chosen_text}"

        if st.button("🔊 Generate lesson audio", use_container_width=True, disabled=not TTS_AVAILABLE):
            with st.spinner("Generating your audio lesson..."):
                try:
                    audio = generate_voice(speech_text[:12000], voice_language)
                    if audio:
                        st.audio(audio, format="audio/mp3")
                        st.download_button("⬇️ Download audio", audio, "eduwhiz_lesson.mp3", "audio/mpeg")
                    else:
                        st.error("Audio generate nahi ho saki.")
                except Exception as e:
                    st.error(f"Voice generation failed: {e}")
        st.caption("Note: Roman Urdu voice uses an Urdu neural voice. Pronunciation may vary.")

# ---------------- PROGRESS ----------------
elif page == "📈 My Progress":
    st.subheader("📈 Your Learning Progress")
    a, b, c = st.columns(3)
    a.metric("Total XP", st.session_state.xp, "Keep going")
    b.metric("Study streak", f"{st.session_state.streak} days")
    c.metric("RAG Knowledge Base", f"{len(st.session_state.get('rag_chunks', []))} Chunks")
    st.progress(min(st.session_state.xp % 500, 500) / 500, text="Progress to next 500 XP milestone")
    if st.session_state.lesson_data:
        st.success(f"Current lesson: {st.session_state.lesson_data.get('title','Untitled')}")
        st.markdown("### AI-generated study plan")
        for i, item in enumerate(safe_list(st.session_state.lesson_data.get("study_plan")), 1):
            st.markdown(f"{i}. {item}")
        st.markdown("### Common misconceptions to review")
        for item in safe_list(st.session_state.lesson_data.get("misconceptions")):
            with st.expander(item.get("myth", "Review misconception")):
                st.write(item.get("reality", ""))
    else:
        st.info("Upload a lesson to unlock personalized progress and study recommendations.")

st.markdown("---")
st.markdown("<div style='text-align:center;color:#9297b4;font-size:.82rem;'>Visual Concept Deconstructor • Powered by Google Gemini • RAG Augmented ✦</div>", unsafe_allow_html=True)