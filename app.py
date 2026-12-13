"""Note AI - a NotebookLM-style research assistant (Streamlit + Groq)."""

import html
import io
import json
import re

import requests
import streamlit as st
from bs4 import BeautifulSoup
from docx import Document
from groq import Groq
from pypdf import PdfReader

MODEL = "openai/gpt-oss-20b"
MAX_SOURCE_CHARS = 250_000

st.set_page_config(page_title="Note AI", page_icon="📓", layout="wide")

# ----------------------------------------------------------------------------
# Styling (custom colorful theme, independent of Streamlit light/dark)
# ----------------------------------------------------------------------------
CSS = """
<style>
@import url('https://fonts.googleapis.com/css2?family=Poppins:wght@400;500;600;700;800&display=swap');

:root {
  --c1:#f97316; --c2:#ec4899; --c3:#8b5cf6; --c4:#22d3ee; --c5:#34d399;
  --glass:rgba(255,255,255,.08); --glass2:rgba(255,255,255,.14);
  --line:rgba(255,255,255,.18); --txt:#f8fafc; --muted:#c4b5fd;
}
html, body, .stApp {
  font-family:'Poppins',sans-serif !important; color:var(--txt);
}
.stApp {
  background:
    radial-gradient(900px 500px at 8% -5%, rgba(236,72,153,.45), transparent 60%),
    radial-gradient(800px 500px at 100% 0%, rgba(34,211,238,.28), transparent 55%),
    radial-gradient(900px 600px at 50% 110%, rgba(249,115,22,.30), transparent 60%),
    linear-gradient(160deg,#1b1147 0%,#2d1566 50%,#14224f 100%);
  background-attachment: fixed;
}
[data-testid="stHeader"] { background:transparent; }
[data-testid="stSidebar"] {
  background:linear-gradient(180deg,rgba(20,12,60,.92),rgba(35,15,80,.92));
  border-right:1px solid var(--line);
}
.stApp p, .stApp li, .stApp label, .stApp span, .stApp div,
.stApp h1, .stApp h2, .stApp h3, .stApp h4, .stApp h5,
[data-testid="stMarkdownContainer"], [data-testid="stCaptionContainer"] { color:var(--txt); }
[data-testid="stCaptionContainer"] { color:var(--muted) !important; }
a { color:var(--c4) !important; }
code { color:#fde68a !important; background:rgba(0,0,0,.3) !important; }
pre { background:rgba(0,0,0,.35) !important; }
hr { border-color:var(--line) !important; }

/* hero */
.hero {
  padding:26px 30px; border-radius:22px; margin-bottom:18px;
  background:linear-gradient(120deg,rgba(249,115,22,.9),rgba(236,72,153,.9) 45%,rgba(139,92,246,.95));
  box-shadow:0 18px 50px rgba(236,72,153,.28);
}
.hero h1 { margin:0; font-size:2.2rem; font-weight:800; color:#fff !important; letter-spacing:-.5px; }
.hero p { margin:6px 0 0; color:#fff7ed !important; font-size:1rem; opacity:.95; }

/* stat pills */
.stats { display:flex; gap:12px; flex-wrap:wrap; margin-bottom:14px; }
.stat {
  flex:1; min-width:110px; padding:12px 16px; border-radius:16px;
  background:var(--glass); border:1px solid var(--line); backdrop-filter:blur(8px);
}
.stat b { display:block; font-size:1.5rem; font-weight:700;
  background:linear-gradient(90deg,var(--c4),var(--c5)); -webkit-background-clip:text;
  -webkit-text-fill-color:transparent; }
.stat span { font-size:.78rem; color:var(--muted) !important; text-transform:uppercase; letter-spacing:.06em; }

/* tabs */
.stTabs [data-baseweb="tab-list"] {
  gap:8px; background:var(--glass); padding:6px; border-radius:16px; border:1px solid var(--line);
  overflow-x:auto;
}
.stTabs [data-baseweb="tab"] {
  border-radius:12px; padding:8px 16px; color:#e9d5ff !important; font-weight:600; white-space:nowrap;
}
.stTabs [aria-selected="true"] {
  background:linear-gradient(90deg,var(--c1),var(--c2),var(--c3)) !important; color:#fff !important;
}
.stTabs [data-baseweb="tab-highlight"], .stTabs [data-baseweb="tab-border"] { display:none; }

/* buttons */
.stButton > button, .stDownloadButton > button, [data-testid="stFormSubmitButton"] > button {
  background:linear-gradient(90deg,var(--c1),var(--c2) 55%,var(--c3)); color:#fff !important;
  border:none; border-radius:12px; font-weight:600; padding:.5rem 1.1rem;
  box-shadow:0 6px 18px rgba(236,72,153,.3); transition:transform .15s, box-shadow .15s;
}
.stButton > button:hover, .stDownloadButton > button:hover {
  transform:translateY(-2px); box-shadow:0 10px 24px rgba(236,72,153,.45); color:#fff !important;
}
.stButton > button p, .stDownloadButton > button p { color:#fff !important; }

/* inputs */
input, textarea, [data-baseweb="select"] > div, [data-baseweb="input"] > div,
[data-baseweb="textarea"] {
  background:rgba(10,6,40,.55) !important; color:#fff !important;
  border-color:var(--line) !important; border-radius:12px !important;
}
input::placeholder, textarea::placeholder { color:#a78bfa !important; opacity:1; }
[data-baseweb="select"] span, [data-baseweb="select"] div { color:#fff !important; }
[data-baseweb="popover"] ul, [data-baseweb="popover"] li, [data-baseweb="menu"] {
  background:#24125a !important; color:#fff !important;
}
[data-testid="stFileUploaderDropzone"] {
  background:rgba(10,6,40,.45); border:2px dashed var(--c4); border-radius:16px;
}
[data-testid="stFileUploaderDropzone"] button { background:var(--c3) !important; color:#fff !important; border:none; }
[data-testid="stSliderThumbValue"], [data-testid="stTickBarMin"], [data-testid="stTickBarMax"] { color:#fff !important; }

/* cards / containers */
[data-testid="stVerticalBlockBorderWrapper"] {
  background:var(--glass); border:1px solid var(--line) !important; border-radius:18px;
  backdrop-filter:blur(8px);
}
[data-testid="stExpander"] {
  background:var(--glass); border:1px solid var(--line); border-radius:14px;
}
[data-testid="stExpander"] summary { color:#fff !important; }
[data-testid="stChatMessage"] {
  background:var(--glass); border:1px solid var(--line); border-radius:18px; padding:12px 16px;
}
[data-testid="stChatInput"] { background:rgba(10,6,40,.7) !important; border-radius:16px; border:1px solid var(--c2); }
[data-testid="stBottom"] > div { background:transparent !important; }
[data-testid="stAlert"] { background:var(--glass2); border-radius:14px; border:1px solid var(--line); }
[data-testid="stAlert"] * { color:#fff !important; }
[data-testid="stCheckbox"] label span { color:#fff !important; }

/* chips + scenes */
.chip { display:inline-block; padding:5px 12px; margin:3px 4px 3px 0; border-radius:999px; font-size:.82rem;
  font-weight:600; color:#fff; background:linear-gradient(90deg,var(--c3),var(--c4)); }
.scene {
  border-radius:20px; padding:18px 20px; margin:12px 0; border:1px solid var(--line);
  background:linear-gradient(135deg,rgba(139,92,246,.28),rgba(236,72,153,.18));
  border-left:6px solid var(--c1);
}
.scene h4 { margin:0 0 8px; color:#fff !important; font-size:1.05rem; }
.scene .tag { font-size:.7rem; letter-spacing:.08em; text-transform:uppercase; font-weight:700;
  color:var(--c4) !important; margin-top:8px; display:block; }
.scene .dur { float:right; background:var(--c1); color:#fff !important; border-radius:999px;
  padding:2px 12px; font-size:.78rem; font-weight:700; }
.src-badge { display:inline-block; background:var(--c2); color:#fff; border-radius:8px;
  padding:1px 9px; font-size:.78rem; font-weight:700; margin-right:6px; }
</style>
"""
st.markdown(CSS, unsafe_allow_html=True)

# ----------------------------------------------------------------------------
# Session state
# ----------------------------------------------------------------------------
ss = st.session_state
for key, default in {
    "sources": [], "next_id": 1, "chat": [], "outputs": {}, "guide": None,
    "storyboard": None, "flash": None, "seen_files": set(),
}.items():
    if key not in ss:
        ss[key] = default

# ----------------------------------------------------------------------------
# Groq client + LLM helper
# ----------------------------------------------------------------------------


@st.cache_resource
def get_client():
    try:
        key = st.secrets["GROQ_API_KEY"]
    except Exception:
        return None
    return Groq(api_key=key)


def llm(messages, temperature=0.4, max_tokens=3000, json_mode=False):
    client = get_client()
    if client is None:
        raise RuntimeError("GROQ_API_KEY is missing from Streamlit secrets.")
    base = dict(model=MODEL, messages=messages, temperature=temperature,
                max_completion_tokens=max_tokens)
    variants = []
    extra = {"reasoning_effort": "low"}
    if json_mode:
        extra["response_format"] = {"type": "json_object"}
    variants.append({**base, **extra})
    if json_mode:
        variants.append({**base, "response_format": {"type": "json_object"}})
    variants.append(base)
    last_err = None
    for kwargs in variants:
        try:
            resp = client.chat.completions.create(**kwargs)
            return resp.choices[0].message.content or ""
        except Exception as e:  # try a simpler request shape
            last_err = e
    raise last_err


def parse_json(text):
    text = re.sub(r"^```(?:json)?|```$", "", text.strip(), flags=re.M).strip()
    try:
        return json.loads(text)
    except Exception:
        m = re.search(r"\{.*\}", text, re.S)
        if m:
            return json.loads(m.group(0))
        raise


# ----------------------------------------------------------------------------
# Source ingestion
# ----------------------------------------------------------------------------


def clean(text):
    text = text.replace("\x00", " ")
    text = re.sub(r"[ \t]+", " ", text)
    text = re.sub(r"\n{3,}", "\n\n", text)
    return text.strip()[:MAX_SOURCE_CHARS]


def read_pdf(data):
    reader = PdfReader(io.BytesIO(data))
    return "\n\n".join((p.extract_text() or "") for p in reader.pages)


def read_docx(data):
    doc = Document(io.BytesIO(data))
    parts = [p.text for p in doc.paragraphs if p.text.strip()]
    for table in doc.tables:
        for row in table.rows:
            parts.append(" | ".join(c.text.strip() for c in row.cells))
    return "\n".join(parts)


def read_url(url):
    if not url.startswith(("http://", "https://")):
        url = "https://" + url
    r = requests.get(url, timeout=20, headers={"User-Agent": "Mozilla/5.0 (NoteAI)"})
    r.raise_for_status()
    soup = BeautifulSoup(r.text, "html.parser")
    for tag in soup(["script", "style", "nav", "footer", "header", "aside", "form", "noscript"]):
        tag.decompose()
    title = soup.title.get_text(strip=True) if soup.title else url
    node = soup.find("article") or soup.find("main") or soup.body or soup
    return title, node.get_text("\n")


def youtube_id(url):
    m = re.search(r"(?:v=|youtu\.be/|shorts/|embed/|live/)([A-Za-z0-9_-]{11})", url)
    return m.group(1) if m else None


def read_youtube(url):
    from youtube_transcript_api import YouTubeTranscriptApi

    vid = youtube_id(url)
    if not vid:
        raise ValueError("Could not find a YouTube video ID in that link.")
    langs = ["en", "en-US", "en-GB", "hi", "ur"]
    if hasattr(YouTubeTranscriptApi, "get_transcript"):  # older versions
        try:
            items = YouTubeTranscriptApi.get_transcript(vid, languages=langs)
        except Exception:
            tl = YouTubeTranscriptApi.list_transcripts(vid)
            items = next(iter(tl)).fetch()
        text = " ".join(i["text"] for i in items)
    else:  # v1.x
        api = YouTubeTranscriptApi()
        try:
            fetched = api.fetch(vid, languages=langs)
        except Exception:
            fetched = next(iter(api.list(vid))).fetch()
        text = " ".join(s.text for s in fetched)
    title = f"YouTube video {vid}"
    try:
        o = requests.get("https://www.youtube.com/oembed",
                         params={"url": f"https://www.youtube.com/watch?v={vid}", "format": "json"},
                         timeout=10).json()
        title = o.get("title", title)
    except Exception:
        pass
    return title, text


def add_source(name, kind, text):
    text = clean(text)
    if len(text) < 30:
        raise ValueError("Not enough readable text found in this source.")
    ss.sources.append({"id": ss.next_id, "name": name, "type": kind, "text": text, "active": True})
    ss.next_id += 1


def label(src):
    return f"S{src['id']}"


def active_sources():
    return [s for s in ss.sources if s["active"]]


# ----------------------------------------------------------------------------
# Context building (simple keyword retrieval + even sampling)
# ----------------------------------------------------------------------------


def chunk_text(text, size=1200, overlap=150):
    out, i = [], 0
    while i < len(text):
        out.append(text[i:i + size])
        i += size - overlap
    return out


def retrieve(query, limit):
    words = {w for w in re.findall(r"\w+", query.lower()) if len(w) > 2}
    scored = []
    for s in active_sources():
        for idx, c in enumerate(chunk_text(s["text"])):
            low = c.lower()
            score = sum(low.count(w) for w in words)
            scored.append((score, s["id"], idx, c, s))
    if not scored:
        return ""
    ranked = sorted(scored, key=lambda x: (-x[0], x[1], x[2]))
    picked, used = [], 0
    for item in ranked:
        if used + len(item[3]) > limit:
            continue
        picked.append(item)
        used += len(item[3])
    picked.sort(key=lambda x: (x[1], x[2]))
    return "\n\n".join(f"[{label(x[4])}] ({x[4]['name']})\n{x[3]}" for x in picked)


def broad_context(limit):
    srcs = active_sources()
    if not srcs:
        return ""
    share = max(1500, limit // len(srcs))
    blocks = []
    for s in srcs:
        chunks = chunk_text(s["text"], size=1500, overlap=0)
        k = max(1, share // 1500)
        if len(chunks) <= k:
            chosen = chunks
        else:
            step = len(chunks) / k
            chosen = [chunks[int(i * step)] for i in range(k)]
        blocks.append(f"[{label(s)}] ({s['name']})\n" + "\n...\n".join(chosen))
    return "\n\n".join(blocks)


# ----------------------------------------------------------------------------
# Studio templates
# ----------------------------------------------------------------------------
STUDIO = {
    "Briefing Doc": ("📄", "Executive summary with key findings",
                     "Write a professional briefing document: a short executive summary, key findings, "
                     "important data/quotes, implications, and recommended next steps."),
    "Study Guide": ("🎓", "Concepts, review questions, key terms",
                    "Create a study guide: learning objectives, key concepts explained simply, "
                    "10 short-answer review questions with answers, and a key-terms list."),
    "FAQ": ("❓", "Likely questions with clear answers",
            "Write a 10-12 question FAQ that a curious newcomer would ask about this material, "
            "with clear, concise answers."),
    "Timeline": ("🕒", "Chronology of events",
                 "Build a chronological timeline of events or steps found in the sources, then a short "
                 "cast-of-characters / key-entities list. If there are no dates, order logically."),
    "Mind Map": ("🧠", "Hierarchical topic outline",
                 "Create a mind map as a nested markdown bullet outline: central topic, main branches, "
                 "sub-branches (max 4 levels). Keep each node to a few words."),
    "Podcast Script": ("🎙️", "Two-host audio overview",
                       "Write an engaging, conversational podcast script between two hosts, Alex and Sam, "
                       "explaining the material with analogies, light humor and curiosity. About 8-10 minutes "
                       "when read aloud. Format as 'ALEX:' / 'SAM:' lines."),
    "Quiz": ("📝", "Multiple-choice quiz with answers",
             "Create a 10-question multiple-choice quiz (A-D) with the correct answer and a one-line "
             "explanation after each question."),
    "Flashcards": ("🃏", "Q/A cards for revision",
                   "Create 15 flashcards. Format each as '**Q:** ...' newline '**A:** ...'."),
    "Glossary": ("📖", "Key terms defined",
                 "Create an alphabetized glossary of the 15-25 most important terms with plain-language definitions."),
}

SYSTEM_BASE = (
    "You are Note AI, a research assistant like Google NotebookLM. Use ONLY the provided source "
    "excerpts. Cite sources inline with their tags like [S1] or [S2]. If something is not in the sources, "
    "say so instead of guessing. Write clean, well-structured markdown."
)

# ----------------------------------------------------------------------------
# Sidebar
# ----------------------------------------------------------------------------
with st.sidebar:
    st.markdown("### ⚙️ Settings")
    temperature = st.slider("Creativity", 0.0, 1.0, 0.4, 0.05)
    ctx_limit = st.slider("Context size (chars)", 4000, 60000, 14000, 1000,
                          help="Lower this if Groq returns a rate-limit / request-too-large error.")
    max_out = st.slider("Max output tokens", 500, 6000, 2500, 100)
    st.markdown("---")
    if st.button("🗑️ Clear chat", use_container_width=True):
        ss.chat = []
        st.rerun()
    if st.button("♻️ Reset everything", use_container_width=True):
        for k in ["sources", "chat", "outputs", "guide", "storyboard", "seen_files"]:
            ss.pop(k, None)
        ss.next_id = 1
        st.rerun()
    st.markdown("---")
    st.caption(f"Model: `{MODEL}` via Groq")
    if get_client() is None:
        st.error("Add GROQ_API_KEY to Streamlit secrets.")

# ----------------------------------------------------------------------------
# Hero + stats
# ----------------------------------------------------------------------------
st.markdown(
    '<div class="hero"><h1>📓 Note AI</h1>'
    "<p>Turn documents, web pages and videos into answers, study guides, podcasts and video scripts.</p></div>",
    unsafe_allow_html=True,
)
act = active_sources()
words = sum(len(s["text"].split()) for s in act)
st.markdown(
    f'<div class="stats"><div class="stat"><b>{len(ss.sources)}</b><span>Sources</span></div>'
    f'<div class="stat"><b>{len(act)}</b><span>Active</span></div>'
    f'<div class="stat"><b>{words:,}</b><span>Words</span></div>'
    f'<div class="stat"><b>{len(ss.chat) // 2}</b><span>Questions</span></div></div>',
    unsafe_allow_html=True,
)

tab_chat, tab_studio, tab_sources, tab_video = st.tabs(
    ["💬 Chat & Guide", "🎛️ Studio", "📚 Sources", "🎬 Video Overview"]
)

NO_SRC = "Add at least one active source in the **📚 Sources** tab first."

# ----------------------------------------------------------------------------
# Tab 3: Sources (defined first so state updates are reflected)
# ----------------------------------------------------------------------------
with tab_sources:
    if ss.flash:
        kind, msg = ss.flash
        (st.success if kind == "ok" else st.error)(msg)
        ss.flash = None

    st.markdown("#### ➕ Add a source")
    t_up, t_url, t_yt, t_txt = st.tabs(["📎 Upload", "🌐 Web URL", "▶️ YouTube", "📋 Paste text"])

    with t_up:
        files = st.file_uploader("PDF, DOCX or TXT", type=["pdf", "docx", "txt", "md"],
                                 accept_multiple_files=True)
        if st.button("Add files", key="add_files") and files:
            added, errors = 0, []
            for f in files:
                fid = (f.name, f.size)
                if fid in ss.seen_files:
                    continue
                try:
                    data = f.read()
                    ext = f.name.lower().rsplit(".", 1)[-1]
                    if ext == "pdf":
                        text, kind = read_pdf(data), "PDF"
                    elif ext == "docx":
                        text, kind = read_docx(data), "DOCX"
                    else:
                        text, kind = data.decode("utf-8", errors="replace"), "TXT"
                    add_source(f.name, kind, text)
                    ss.seen_files.add(fid)
                    added += 1
                except Exception as e:
                    errors.append(f"{f.name}: {e}")
            if errors:
                ss.flash = ("err", "Some files failed: " + "; ".join(errors))
            else:
                ss.flash = ("ok", f"Added {added} file(s).")
            st.rerun()

    with t_url:
        url = st.text_input("Article / web page URL", placeholder="https://example.com/article")
        if st.button("Fetch page", key="add_url") and url:
            try:
                with st.spinner("Fetching page..."):
                    title, text = read_url(url.strip())
                add_source(title[:80], "Web", text)
                ss.flash = ("ok", f"Added: {title[:80]}")
            except Exception as e:
                ss.flash = ("err", f"Could not fetch that page: {e}")
            st.rerun()

    with t_yt:
        yt = st.text_input("YouTube link", placeholder="https://www.youtube.com/watch?v=...")
        if st.button("Get transcript", key="add_yt") and yt:
            try:
                with st.spinner("Fetching transcript..."):
                    title, text = read_youtube(yt.strip())
                add_source(title[:80], "YouTube", text)
                ss.flash = ("ok", f"Added transcript: {title[:80]}")
            except Exception as e:
                ss.flash = ("err", "Transcript unavailable (captions may be off, or YouTube blocked the "
                                   f"request). Try pasting it instead. Details: {e}")
            st.rerun()

    with t_txt:
        pname = st.text_input("Title", value="Pasted notes")
        ptext = st.text_area("Paste any text", height=180)
        if st.button("Add text", key="add_txt") and ptext:
            try:
                add_source(pname or "Pasted notes", "Text", ptext)
                ss.flash = ("ok", "Text added.")
            except Exception as e:
                ss.flash = ("err", str(e))
            st.rerun()

    st.markdown("#### 📚 Your sources")
    if not ss.sources:
        st.info("No sources yet. Upload a file, paste a link, or add some text above.")
    for s in list(ss.sources):
        with st.container(border=True):
            c1, c2, c3 = st.columns([6, 2, 1])
            c1.markdown(
                f'<span class="src-badge">{label(s)}</span> **{html.escape(s["name"])}**  '
                f'<span class="chip">{s["type"]}</span>',
                unsafe_allow_html=True,
            )
            s["active"] = c2.checkbox("Use in answers", value=s["active"], key=f"act_{s['id']}")
            if c3.button("🗑️", key=f"del_{s['id']}", help="Remove source"):
                ss.sources = [x for x in ss.sources if x["id"] != s["id"]]
                st.rerun()
            st.caption(f"{len(s['text'].split()):,} words")
            with st.expander("Preview"):
                st.text(s["text"][:1500] + ("..." if len(s["text"]) > 1500 else ""))

# ----------------------------------------------------------------------------
# Tab 1: Chat & Guide
# ----------------------------------------------------------------------------
with tab_chat:
    st.markdown("#### 🧭 Source guide")
    if st.button("✨ Generate guide", key="gen_guide"):
        if not active_sources():
            st.warning(NO_SRC)
        else:
            try:
                with st.spinner("Reading your sources..."):
                    prompt = (
                        "From the sources, return ONLY JSON with keys: "
                        '"summary" (string, 120-180 words, with [S#] citations), '
                        '"topics" (array of 5-8 short key topic strings), '
                        '"questions" (array of 5 insightful questions the sources can answer).'
                    )
                    raw = llm(
                        [{"role": "system", "content": SYSTEM_BASE},
                         {"role": "user", "content": f"SOURCES:\n{broad_context(ctx_limit)}\n\n{prompt}"}],
                        temperature=0.3, max_tokens=max_out, json_mode=True)
                    ss.guide = parse_json(raw)
            except Exception as e:
                st.error(f"Could not generate the guide: {e}")

    g = ss.guide
    if g:
        with st.container(border=True):
            st.markdown(g.get("summary", ""))
            st.markdown("".join(f'<span class="chip">{html.escape(str(t))}</span>'
                                for t in g.get("topics", [])), unsafe_allow_html=True)
        st.caption("Suggested questions - tap to ask")
        for i, q in enumerate(g.get("questions", [])):
            if st.button(f"💡 {q}", key=f"sq_{i}", use_container_width=True):
                ss.pending_q = q

    st.markdown("#### 💬 Chat with your sources")
    for m in ss.chat:
        with st.chat_message(m["role"], avatar="🧑‍💻" if m["role"] == "user" else "📓"):
            st.markdown(m["content"])

    typed = st.chat_input("Ask anything about your sources...")
    question = typed or ss.pop("pending_q", None)
    if question:
        with st.chat_message("user", avatar="🧑‍💻"):
            st.markdown(question)
        ss.chat.append({"role": "user", "content": question})
        with st.chat_message("assistant", avatar="📓"):
            if not active_sources():
                reply = NO_SRC
                st.markdown(reply)
            else:
                try:
                    with st.spinner("Thinking..."):
                        ctx = retrieve(question, ctx_limit)
                        history = [{"role": m["role"], "content": m["content"]} for m in ss.chat[-7:-1]]
                        reply = llm(
                            [{"role": "system", "content": SYSTEM_BASE + "\n\nSOURCES:\n" + ctx}]
                            + history + [{"role": "user", "content": question}],
                            temperature=temperature, max_tokens=max_out)
                    st.markdown(reply)
                except Exception as e:
                    reply = f"⚠️ Error: {e}"
                    st.error(reply)
        ss.chat.append({"role": "assistant", "content": reply})

# ----------------------------------------------------------------------------
# Tab 2: Studio
# ----------------------------------------------------------------------------
with tab_studio:
    st.markdown("#### 🎛️ Studio - create from your sources")
    cols = st.columns(3)
    chosen = None
    for i, (name, (emoji, desc, _)) in enumerate(STUDIO.items()):
        with cols[i % 3]:
            if st.button(f"{emoji} {name}", key=f"studio_{name}", use_container_width=True,
                         help=desc):
                chosen = name
            st.caption(desc)

    with st.expander("✍️ Custom prompt"):
        custom = st.text_area("What should Note AI create?", placeholder="e.g. Compare the main arguments "
                              "and write a 5-slide outline...", key="custom_prompt")
        extra = st.text_input("Optional style / audience note",
                              placeholder="e.g. explain like I'm 12, keep it under 300 words")
        if st.button("Generate custom output", key="studio_custom") and custom:
            chosen = "Custom"

    if chosen:
        if not active_sources():
            st.warning(NO_SRC)
        else:
            instruction = custom if chosen == "Custom" else STUDIO[chosen][2]
            if chosen != "Custom" and st.session_state.get("custom_prompt"):
                pass
            try:
                with st.spinner(f"Creating {chosen}..."):
                    text = llm(
                        [{"role": "system", "content": SYSTEM_BASE},
                         {"role": "user", "content": f"SOURCES:\n{broad_context(ctx_limit)}\n\nTASK: {instruction}"
                          + (f"\nSTYLE NOTE: {extra}" if chosen == "Custom" and extra else "")}],
                        temperature=temperature, max_tokens=max_out)
                ss.outputs[chosen] = text
                ss.last_output = chosen
            except Exception as e:
                st.error(f"Generation failed: {e}")

    if ss.outputs:
        st.markdown("#### 🗂️ Your creations")
        names = list(ss.outputs.keys())
        default = names.index(ss.get("last_output")) if ss.get("last_output") in names else 0
        pick = st.selectbox("Open", names, index=default)
        with st.container(border=True):
            st.markdown(ss.outputs[pick])
        st.download_button("⬇️ Download as Markdown", ss.outputs[pick],
                           file_name=f"note-ai-{pick.lower().replace(' ', '-')}.md",
                           mime="text/markdown")

# ----------------------------------------------------------------------------
# Tab 4: Video Overview
# ----------------------------------------------------------------------------
with tab_video:
    st.markdown("#### 🎬 Video overview - script & storyboard")
    c1, c2, c3 = st.columns(3)
    length = c1.selectbox("Length", ["1 minute", "2 minutes", "3 minutes", "5 minutes"], index=1)
    style = c2.selectbox("Visual style", ["Animated explainer", "Documentary", "Whiteboard sketch",
                                          "Motion graphics", "Cinematic", "Slide-style"])
    tone = c3.selectbox("Tone", ["Friendly & clear", "Energetic", "Professional", "Storytelling",
                                 "Educational"])
    audience = st.text_input("Audience", value="General audience")

    if st.button("🎥 Generate script & storyboard", key="gen_video"):
        if not active_sources():
            st.warning(NO_SRC)
        else:
            mins = int(length.split()[0])
            n_scenes = max(4, min(12, mins * 3))
            prompt = (
                f"Create a {length} video overview. Style: {style}. Tone: {tone}. Audience: {audience}. "
                f"Return ONLY JSON with keys: title, logline, hook, scenes (array of exactly about {n_scenes} "
                "objects each with: scene (number), title, duration_sec (number), visual (what we see), "
                "camera (shot/motion), narration (spoken words), on_screen_text, audio (music/sfx)), "
                "call_to_action. Narration must be faithful to the sources and total roughly "
                f"{mins * 140} words."
            )
            try:
                with st.spinner("Writing your script and storyboard..."):
                    raw = llm(
                        [{"role": "system", "content": SYSTEM_BASE},
                         {"role": "user", "content": f"SOURCES:\n{broad_context(ctx_limit)}\n\n{prompt}"}],
                        temperature=temperature, max_tokens=max(max_out, 3500), json_mode=True)
                    ss.storyboard = parse_json(raw)
            except Exception as e:
                st.error(f"Could not build the storyboard: {e}")

    sb = ss.storyboard
    if sb:
        e = html.escape
        st.markdown(f"### {sb.get('title', 'Untitled')}")
        st.caption(sb.get("logline", ""))
        if sb.get("hook"):
            st.info(f"🪝 **Hook:** {sb['hook']}")

        sub_script, sub_board = st.tabs(["📜 Narration script", "🖼️ Storyboard"])
        scenes = sb.get("scenes", [])
        total = sum(float(s.get("duration_sec", 0) or 0) for s in scenes)

        md = [f"# {sb.get('title', 'Video Script')}", f"_{sb.get('logline', '')}_", ""]
        for s in scenes:
            md.append(f"## Scene {s.get('scene', '')}: {s.get('title', '')} ({s.get('duration_sec', '?')}s)")
            md.append(f"**Visual:** {s.get('visual', '')}  ")
            md.append(f"**Camera:** {s.get('camera', '')}  ")
            md.append(f"**On-screen text:** {s.get('on_screen_text', '')}  ")
            md.append(f"**Audio:** {s.get('audio', '')}  ")
            md.append(f"\n**Narration:** {s.get('narration', '')}\n")
        md.append(f"**Call to action:** {sb.get('call_to_action', '')}")
        md_text = "\n".join(md)

        with sub_script:
            for s in scenes:
                st.markdown(f"**Scene {s.get('scene', '')} - {s.get('title', '')}**")
                st.write(s.get("narration", ""))
            if sb.get("call_to_action"):
                st.success(f"📣 {sb['call_to_action']}")

        with sub_board:
            st.caption(f"{len(scenes)} scenes - about {int(total)} seconds")
            for s in scenes:
                st.markdown(
                    f'<div class="scene"><span class="dur">{e(str(s.get("duration_sec", "?")))}s</span>'
                    f'<h4>🎞️ Scene {e(str(s.get("scene", "")))}: {e(str(s.get("title", "")))}</h4>'
                    f'<span class="tag">Visual</span>{e(str(s.get("visual", "")))}'
                    f'<span class="tag">Camera</span>{e(str(s.get("camera", "")))}'
                    f'<span class="tag">On-screen text</span>{e(str(s.get("on_screen_text", "")))}'
                    f'<span class="tag">Narration</span>{e(str(s.get("narration", "")))}'
                    f'<span class="tag">Audio</span>{e(str(s.get("audio", "")))}</div>',
                    unsafe_allow_html=True,
                )

        d1, d2 = st.columns(2)
        d1.download_button("⬇️ Script (Markdown)", md_text, file_name="video-script.md",
                           mime="text/markdown", use_container_width=True)
        d2.download_button("⬇️ Storyboard (JSON)", json.dumps(sb, indent=2, ensure_ascii=False),
                           file_name="storyboard.json", mime="application/json",
                           use_container_width=True)
