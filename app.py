# app.py
import math
import os
import csv
import hashlib
import tempfile
import io
import html as html_lib

import streamlit as st
import fitz  # PyMuPDF: renders scanned PDF pages for OCR
import pytesseract
from PIL import Image
from docx import Document as WordDocument
from pptx import Presentation
from dotenv import load_dotenv
from langchain_community.document_loaders import PyPDFLoader
from langchain_core.documents import Document
from langchain_text_splitters import RecursiveCharacterTextSplitter
from langchain_huggingface import HuggingFaceEmbeddings
from langchain_chroma import Chroma
from langchain_groq import ChatGroq
from sentence_transformers import CrossEncoder
from torch.nn import Sigmoid
from datasets import Dataset
from ragas import evaluate
from ragas.metrics import (
    faithfulness,
    answer_relevancy,
    context_precision,
    context_recall,
    answer_correctness,
)
from ragas.llms import LangchainLLMWrapper
from ragas.embeddings import LangchainEmbeddingsWrapper

import importlib.util

PYPDF_INSTALLED = importlib.util.find_spec("pypdf") is not None
# ---------------------------------------------------------------- SETUP
load_dotenv()
st.set_page_config(
    page_title="DocuMind AI",
    page_icon="🧠",
    layout="wide",
    initial_sidebar_state="expanded",
)

CHROMA_DIR = "./chroma_db"
SUPPORTED_TYPES = [
    "pdf",
    "docx",
    "txt",
    "csv",
    "pptx",
    "png",
    "jpg",
    "jpeg",
    "tiff",
    "bmp",
]

TESSERACT_EXE = os.getenv("TESSERACT_EXE")
if TESSERACT_EXE and os.path.exists(TESSERACT_EXE):
    pytesseract.pytesseract.tesseract_cmd = TESSERACT_EXE

# ---------------------------------------------------------------- THEMES (Glassmorphism)
THEMES = {
    "Dark": {
        "bg1": "#050914",
        "bg2": "#0b1230",
        "surface": "rgba(255,255,255,0.05)",
        "surface2": "rgba(255,255,255,0.09)",
        "glass": "rgba(15,23,42,0.55)",
        "border": "rgba(148,163,255,0.22)",
        "text": "#eef2ff",
        "muted": "#a5b4fc",
        "accent": "#7c3aed",
        "accent2": "#22d3ee",
        "glow": "rgba(124,58,237,0.35)",
    },
    "Light": {
        "bg1": "#eef2ff",
        "bg2": "#fdf4ff",
        "surface": "rgba(255,255,255,0.65)",
        "surface2": "rgba(255,255,255,0.85)",
        "glass": "rgba(255,255,255,0.55)",
        "border": "rgba(99,102,241,0.25)",
        "text": "#1e1b4b",
        "muted": "#6b7280",
        "accent": "#7c3aed",
        "accent2": "#0891b2",
        "glow": "rgba(124,58,237,0.18)",
    },
}

BASE_CSS = """
<style>
@import url('https://fonts.googleapis.com/css2?family=Inter:wght@400;500;600;700&family=Space+Grotesk:wght@500;700&family=JetBrains+Mono:wght@400;500&display=swap');

:root {
--bg1: __BG1__; --bg2: __BG2__; --surface: __SURFACE__; --surface2: __SURFACE2__;
--glass: __GLASS__; --border: __BORDER__; --text: __TEXT__; --muted: __MUTED__;
--accent: __ACCENT__; --accent2: __ACCENT2__; --glow: __GLOW__;
}

html, body, .stApp, [class*="css"] { font-family: 'Inter', system-ui, sans-serif; }

/* Animated mesh background */
.stApp {
background:
radial-gradient(800px 600px at 10% 0%, var(--glow), transparent 60%),
radial-gradient(700px 600px at 95% 15%, rgba(34,211,238,0.18), transparent 60%),
radial-gradient(900px 700px at 50% 110%, var(--glow), transparent 60%),
linear-gradient(180deg, var(--bg1), var(--bg2));
background-attachment: fixed;
color: var(--text);
}

[data-testid="stHeader"] { background: transparent; }
#MainMenu, footer { visibility: hidden; }
.block-container { max-width: 1280px; padding-top: 1.5rem; padding-bottom: 4rem; }

h1, h2, h3, h4 { font-family: 'Space Grotesk', sans-serif !important; color: var(--text) !important; letter-spacing: -0.02em; }
p, li, label, .stMarkdown { color: var(--text); }
[data-testid="stCaptionContainer"] { color: var(--muted) !important; }

/* Glass sidebar */
section[data-testid="stSidebar"] {
background: var(--glass);
backdrop-filter: blur(20px); -webkit-backdrop-filter: blur(20px);
border-right: 1px solid var(--border);
}

/* Glass card helper, applied to Streamlit containers */
.stat, .empty, .step, [data-testid="stExpander"], [data-testid="stChatMessage"],
[data-testid="stMetric"], [data-testid="stFileUploader"] section, .stTabs [data-baseweb="tab-list"] {
background: var(--glass);
backdrop-filter: blur(16px); -webkit-backdrop-filter: blur(16px);
border: 1px solid var(--border);
border-radius: 18px;
box-shadow: 0 10px 40px -12px rgba(0,0,0,0.45), inset 0 1px 0 rgba(255,255,255,0.06);
}

/* Animated gradient hero */
.hero {
position: relative; overflow: hidden; border-radius: 24px; padding: 38px 40px; margin-bottom: 28px;
background: linear-gradient(120deg, rgba(124,58,237,0.55), rgba(34,211,238,0.35), rgba(124,58,237,0.55));
background-size: 200% 200%;
animation: heroShift 12s ease infinite;
border: 1px solid rgba(255,255,255,0.14);
box-shadow: 0 25px 60px -25px var(--accent);
}
@keyframes heroShift { 0%{background-position:0% 50%} 50%{background-position:100% 50%} 100%{background-position:0% 50%} }
.hero::before {
content: ""; position: absolute; inset: 0; pointer-events: none;
background: radial-gradient(circle at 85% 20%, rgba(255,255,255,0.22), transparent 40%);
}
.eyebrow {
display: inline-block; font-family: 'JetBrains Mono', monospace; font-size: 12px; letter-spacing: 2px;
color: #e0f2fe; background: rgba(255,255,255,0.12); border: 1px solid rgba(255,255,255,0.2);
padding: 5px 12px; border-radius: 999px;
}
.hero h1 { color: #ffffff !important; font-size: 46px !important; margin: 14px 0 6px 0 !important; }
.hero p { color: rgba(255,255,255,0.88); font-size: 16px; margin: 0; max-width: 680px; line-height: 1.65; }

/* Steps */
.step-row { display: flex; gap: 10px; flex-wrap: wrap; margin-bottom: 18px; }
.step { display: flex; align-items: center; gap: 8px; padding: 8px 16px; border-radius: 999px; color: var(--muted); font-size: 14px; font-weight: 500; }
.step.done { border-color: var(--accent2); color: var(--text); box-shadow: 0 0 18px -6px var(--accent2); }
.step .dot {
width: 22px; height: 22px; border-radius: 50%; display: inline-flex; align-items: center; justify-content: center;
font-size: 12px; font-weight: 700; background: rgba(255,255,255,0.08); color: var(--muted);
}
.step.done .dot { background: linear-gradient(135deg, var(--accent), var(--accent2)); color: #fff; }

.section-title { font-family: 'Space Grotesk', sans-serif; font-weight: 700; font-size: 20px; margin: 20px 0 10px 0; color: var(--text); }

/* Stat cards with hover glow */
.stat-row { display: grid; grid-template-columns: repeat(3, 1fr); gap: 16px; margin-bottom: 10px; }
.stat { padding: 20px 22px; transition: transform .2s ease, box-shadow .2s ease; }
.stat:hover { transform: translateY(-3px); box-shadow: 0 16px 40px -14px var(--accent); }
.stat-value {
font-family: 'Space Grotesk', sans-serif; font-size: 36px; font-weight: 700;
background: linear-gradient(90deg, var(--accent2), var(--accent)); -webkit-background-clip: text; background-clip: text; color: transparent;
}
.stat-label { font-size: 13px; color: var(--muted); margin-top: 2px; }

.empty { text-align: center; padding: 48px 20px; color: var(--muted); }
.empty .big { font-size: 42px; }

/* Buttons with neon gradient */
.stButton > button, .stFormSubmitButton > button, [data-testid="stDownloadButton"] > button {
background: linear-gradient(90deg, var(--accent), var(--accent2)); color: #fff; border: 0; border-radius: 12px;
font-weight: 600; padding: 0.6rem 1.25rem; transition: transform .15s ease, box-shadow .15s ease;
box-shadow: 0 8px 22px -10px var(--accent);
}
.stButton > button:hover, .stFormSubmitButton > button:hover, [data-testid="stDownloadButton"] > button:hover {
transform: translateY(-2px); box-shadow: 0 14px 30px -10px var(--accent2); color: #fff; border: 0;
}
.stButton > button:disabled { opacity: .4; }

/* Inputs */
.stTextInput input, .stTextArea textarea, [data-baseweb="input"] input, [data-baseweb="textarea"] textarea {
background: var(--surface2) !important; color: var(--text) !important;
border: 1px solid var(--border) !important; border-radius: 12px !important;
}
.stTextInput input:focus, .stTextArea textarea:focus { box-shadow: 0 0 0 3px var(--glow) !important; }

/* Uploader */
[data-testid="stFileUploader"] section { border: 1.5px dashed var(--accent2) !important; padding: 22px; }
[data-testid="stFileUploader"] section * { color: var(--text); }

/* Tabs as glass pill bar */
.stTabs [data-baseweb="tab-list"] { gap: 6px; padding: 6px; width: fit-content; }
.stTabs [data-baseweb="tab"] { border-radius: 10px; padding: 8px 16px; color: var(--muted); height: auto; font-weight: 500; }
.stTabs [aria-selected="true"] { background: linear-gradient(90deg, var(--accent), var(--accent2)) !important; color: #fff !important; }
.stTabs [data-baseweb="tab-highlight"], .stTabs [data-baseweb="tab-border"] { display: none; }

[data-testid="stExpander"] { margin-bottom: 8px; }
[data-testid="stChatMessage"] { padding: 14px 18px; margin-bottom: 12px; }
[data-testid="stMetricValue"] { color: var(--accent2) !important; font-family: 'Space Grotesk', sans-serif; }
[data-testid="stStatusWidget"], [data-testid="stStatus"] { background: var(--glass); backdrop-filter: blur(16px); border: 1px solid var(--border); border-radius: 16px; }

hr { border-color: var(--border) !important; }
code, pre { font-family: 'JetBrains Mono', monospace !important; }

.src-chip {
display: inline-block; font-family: 'JetBrains Mono', monospace; font-size: 12px; padding: 4px 10px; margin: 2px 4px 2px 0;
border-radius: 999px; background: rgba(34,211,238,0.12); border: 1px solid rgba(34,211,238,0.35); color: var(--accent2);
}
</style>
"""


def inject_theme(theme_name):
    palette = THEMES[theme_name]
    css = BASE_CSS
    for key, value in palette.items():
        css = css.replace(f"__{key.upper()}__", value)
    st.markdown(css, unsafe_allow_html=True)


# ---------------------------------------------------------------- SIDEBAR
with st.sidebar:
    st.markdown("## ⚙️ Control panel")
    theme_name = st.radio("Theme", ["Dark", "Light"], horizontal=True)
    api_key_input = st.text_input(
        "Groq API key", type="password", placeholder="gsk_..."
    )
    st.caption(
        "Key is read from the field above or from GROQ_API_KEY in your .env file."
    )
    st.toggle("Auto faithfulness score", value=True, key="auto_faithfulness")
    st.divider()
    # Developer Diagnostics
    if st.checkbox("Developer diagnostics"):
        st.write("PDF package:", "Installed" if PYPDF_INSTALLED else "Missing")

    st.divider()
    st.markdown("**Models**")
    st.caption("🧠 LLM · `openai/gpt-oss-20b` via Groq")
    st.caption("🔎 Embeddings · `all-MiniLM-L6-v2`")
    st.caption("🎯 Reranker · `ms-marco-MiniLM-L6-v2`")
    st.divider()
    if st.button("🗑️ Clear session", use_container_width=True):
        for key in [
            "vectorstore",
            "chat_history",
            "last_rag_result",
            "ragas_scores",
            "file_count",
            "page_count",
            "chunk_count",
        ]:
            st.session_state.pop(key, None)
        st.toast("Session cleared. Saved database on disk is untouched.", icon="🧹")
        st.rerun()

inject_theme(theme_name)

# API KEY
default_api_key = os.getenv("GROQ_API_KEY", "")

if not default_api_key:
    try:
        default_api_key = st.secrets.get("GROQ_API_KEY", "")
    except Exception:
        default_api_key = ""

api_key = api_key_input.strip() or default_api_key.strip()

#  HERO
st.markdown(
    '<div class="hero"><span class="eyebrow">✦ DOCUMENT INTELLIGENCE PLATFORM</span>'
    "<h1>DocuMind AI</h1>"
    "<p>Turn your documents into knowledge. Upload files, build a searchable index, "
    "ask questions with grounded answers, and measure answer quality with RAGAS.</p></div>",
    unsafe_allow_html=True,
)

if not api_key:
    st.warning(
        "Enter your Groq API key in the sidebar (or add GROQ_API_KEY to a .env file) to continue."
    )
    st.stop()

os.environ["GROQ_API_KEY"] = api_key


#  MODELS (cached)
@st.cache_resource(show_spinner="Loading embedding model...")
def load_embeddings():
    return HuggingFaceEmbeddings(
        model_name="sentence-transformers/all-MiniLM-L6-v2",
        encode_kwargs={"normalize_embeddings": True},
    )


@st.cache_resource(show_spinner="Loading reranker...")
def load_reranker():
    return CrossEncoder("cross-encoder/ms-marco-MiniLM-L6-v2", activation_fn=Sigmoid())


embeddings = load_embeddings()
reranker = load_reranker()
llm = ChatGroq(model="openai/gpt-oss-20b", temperature=0)


#  HELPERS GUIDANCE
def load_uploaded_document(uploaded_file):
    file_name = uploaded_file.name
    extension = os.path.splitext(file_name)[1].lower()
    file_bytes = uploaded_file.getvalue()
    documents = []

    if extension == ".pdf":
        temp_path = None
        try:
            with tempfile.NamedTemporaryFile(delete=False, suffix=".pdf") as temp_file:
                temp_file.write(file_bytes)
                temp_path = temp_file.name

            pdf_pages = PyPDFLoader(temp_path).load()
            pdf_for_ocr = fitz.open(stream=file_bytes, filetype="pdf")

            for page_index, page_doc in enumerate(pdf_pages):
                extracted_text = page_doc.page_content.strip()
                if len(extracted_text) < 30:
                    pdf_page = pdf_for_ocr.load_page(page_index)
                    pix = pdf_page.get_pixmap(matrix=fitz.Matrix(2, 2), alpha=False)
                    page_image = Image.open(io.BytesIO(pix.tobytes("png")))
                    ocr_text = pytesseract.image_to_string(page_image).strip()
                    if ocr_text:
                        page_doc.page_content = ocr_text
                        page_doc.metadata["ocr_used"] = True
                    else:
                        page_doc.metadata["ocr_used"] = False
                else:
                    page_doc.metadata["ocr_used"] = False

                page_doc.metadata["source_file"] = file_name
                page_doc.metadata["page"] = page_index
                documents.append(page_doc)
            pdf_for_ocr.close()
        finally:
            if temp_path and os.path.exists(temp_path):
                os.unlink(temp_path)

    elif extension == ".docx":
        word_doc = WordDocument(io.BytesIO(file_bytes))
        text_parts = [p.text for p in word_doc.paragraphs if p.text.strip()]
        for table in word_doc.tables:
            for row in table.rows:
                text_parts.append(" | ".join(cell.text for cell in row.cells))
        documents.append(
            Document(
                page_content="\n".join(text_parts),
                metadata={"source_file": file_name, "page": 0},
            )
        )

    elif extension == ".txt":
        try:
            text_content = file_bytes.decode("utf-8")
        except UnicodeDecodeError:
            text_content = file_bytes.decode("latin-1")
        documents.append(
            Document(
                page_content=text_content,
                metadata={"source_file": file_name, "page": 0},
            )
        )

    elif extension == ".csv":
        csv_text = file_bytes.decode("utf-8-sig", errors="replace")
        rows = list(csv.reader(io.StringIO(csv_text)))
        if rows:
            headers = rows[0]
            for row_number, row in enumerate(rows[1:], start=1):
                row_text = " | ".join(
                    f"{headers[i]}: {value}" if i < len(headers) else str(value)
                    for i, value in enumerate(row)
                )
                if row_text.strip():
                    documents.append(
                        Document(
                            page_content=row_text,
                            metadata={"source_file": file_name, "page": row_number},
                        )
                    )

    elif extension == ".pptx":
        presentation = Presentation(io.BytesIO(file_bytes))
        for slide_number, slide in enumerate(presentation.slides, start=1):
            slide_text = []
            for shape in slide.shapes:
                if hasattr(shape, "text") and shape.text.strip():
                    slide_text.append(shape.text)
                if shape.has_table:
                    for row in shape.table.rows:
                        slide_text.append(" | ".join(cell.text for cell in row.cells))
            if slide_text:
                documents.append(
                    Document(
                        page_content="\n".join(slide_text),
                        metadata={"source_file": file_name, "page": slide_number},
                    )
                )

    elif extension in [".png", ".jpg", ".jpeg", ".tiff", ".bmp"]:
        image = Image.open(io.BytesIO(file_bytes))
        image_text = pytesseract.image_to_string(image).strip()
        if image_text:
            documents.append(
                Document(
                    page_content=image_text,
                    metadata={"source_file": file_name, "page": 1, "ocr_used": True},
                )
            )

    return documents


def rerank_documents(question, documents, model, number_to_keep):
    if not documents:
        return []
    pairs = [(question, doc.page_content) for doc in documents]
    scores = model.predict(pairs)
    for doc, score in zip(documents, scores):
        doc.metadata["reranker_score"] = float(score)
    documents.sort(key=lambda d: d.metadata.get("reranker_score", 0), reverse=True)
    return documents[:number_to_keep]


## helper function
def compute_faithfulness(question, answer, contexts):
    dataset = Dataset.from_dict(
        {
            "question": [question],
            "answer": [answer],
            "contexts": [contexts],
        }
    )
    result = evaluate(
        dataset=dataset,
        metrics=[faithfulness],
        llm=LangchainLLMWrapper(llm),
        embeddings=LangchainEmbeddingsWrapper(embeddings),
        show_progress=False,
    )
    value = result.to_pandas().iloc[0]["faithfulness"]
    return float(value) if value is not None else None


def display_page(doc):
    """Human-friendly location: PDFs are 0-indexed in metadata, so add 1."""
    file_name = doc.metadata.get("source_file", "Unknown file")
    page = doc.metadata.get("page", 0)
    if file_name.lower().endswith(".pdf"):
        page += 1
    return file_name, max(page, 1)


def stable_chunk_id(doc):
    raw = (
        str(doc.metadata.get("source_file", ""))
        + "|"
        + str(doc.metadata.get("page", ""))
        + "|"
        + doc.page_content
    )
    return hashlib.sha256(raw.encode("utf-8")).hexdigest()


# ---------------------------------------------------------------- SESSION STATE
st.session_state.setdefault("chat_history", [])

if (
    "vectorstore" not in st.session_state
    and os.path.isdir(CHROMA_DIR)
    and os.listdir(CHROMA_DIR)
):
    try:
        st.session_state.vectorstore = Chroma(
            persist_directory=CHROMA_DIR, embedding_function=embeddings
        )
        st.session_state.file_count = 0
        st.session_state.page_count = 0
        st.session_state.chunk_count = st.session_state.vectorstore._collection.count()
        st.session_state.loaded_from_disk = True
    except Exception:
        st.warning("Saved knowledge base could not be loaded. Please build it again.")

kb_ready = "vectorstore" in st.session_state
st.markdown(
    '<div class="step-row">'
    f'<div class="step {"done" if True else ""}"><span class="dot">1</span>Upload</div>'
    f'<div class="step {"done" if kb_ready else ""}"><span class="dot">2</span>Build index</div>'
    f'<div class="step {"done" if kb_ready and st.session_state.chat_history else ""}"><span class="dot">3</span>Ask & evaluate</div>'
    "</div>",
    unsafe_allow_html=True,
)

# ---------------------------------------------------------------- UPLOAD + BUILD
st.markdown(
    '<div class="section-title">📂 Your documents</div>', unsafe_allow_html=True
)
uploaded_files = st.file_uploader(
    "Drop files here or browse",
    type=SUPPORTED_TYPES,
    accept_multiple_files=True,
    help="PDF, DOCX, TXT, CSV, PPTX and images (OCR runs on scans).",
)

with st.expander("⚙️ Retrieval settings", expanded=False):
    c1, c2 = st.columns(2)
    with c1:
        chunk_size = st.slider("Chunk size (characters)", 400, 1400, 900, 100)
        st.caption("Smaller chunks = precise matches. Larger = more context per match.")
    with c2:
        top_k = st.slider("Chunks sent to the LLM", 2, 6, 4, 1)
        st.caption("More chunks = richer context, slower and more tokens.")

build_clicked = st.button(
    "🚀 Build knowledge base",
    type="primary",
    disabled=not uploaded_files,
    help="Upload at least one file first." if not uploaded_files else None,
)

if build_clicked and uploaded_files:
    all_pages, failed_files = [], []

    with st.status("Building your knowledge base…", expanded=True) as status:
        for uploaded_file in uploaded_files:
            try:
                loaded = load_uploaded_document(uploaded_file)
                if loaded:
                    all_pages.extend(loaded)
                    st.write(
                        f"✅ **{uploaded_file.name}** · {len(loaded)} parts extracted"
                    )
                else:
                    failed_files.append(f"{uploaded_file.name}: no readable text found")
                    st.write(f"⚠️ **{uploaded_file.name}** · no readable text")
            except Exception as error:
                failed_files.append(f"{uploaded_file.name}: {error}")
                st.write(f"❌ **{uploaded_file.name}** · {error}")

        if not all_pages:
            status.update(
                label="No text could be extracted", state="error", expanded=True
            )
        else:
            st.write("✂️ Splitting text into chunks…")
            chunks = RecursiveCharacterTextSplitter(
                chunk_size=chunk_size, chunk_overlap=120
            ).split_documents(all_pages)

            st.write(
                f"🧠 Embedding {len(chunks)} chunks and saving to the vector store…"
            )
            vectorstore = Chroma(
                persist_directory=CHROMA_DIR, embedding_function=embeddings
            )
            for uploaded_file in uploaded_files:
                try:
                    vectorstore.delete(where={"source_file": uploaded_file.name})
                except Exception:
                    pass
            vectorstore.add_documents(
                documents=chunks, ids=[stable_chunk_id(d) for d in chunks]
            )

            st.session_state.vectorstore = vectorstore
            st.session_state.page_count = len(all_pages)
            st.session_state.chunk_count = len(chunks)
            st.session_state.file_count = len(uploaded_files)
            st.session_state.chunk_size_used = chunk_size
            st.session_state.pop("loaded_from_disk", None)
            status.update(
                label="Knowledge base is ready ✨", state="complete", expanded=False
            )

    if all_pages:
        st.toast("Knowledge base ready — start asking!", icon="✅")
        st.balloons()
    if failed_files:
        st.warning(
            "Some files could not be processed:\n\n"
            + "\n".join(f"- {f}" for f in failed_files)
        )

# ---------------------------------------------------------------- MAIN CONTENT
if not kb_ready:
    st.markdown(
        '<div class="empty"><div class="big">📄 → 🧠 → 💬</div>'
        '<h3 style="margin:10px 0 6px 0;">No knowledge base yet</h3>'
        "<div>Upload documents, then build the knowledge base to start asking questions.</div></div>",
        unsafe_allow_html=True,
    )
    st.stop()

if st.session_state.get("loaded_from_disk"):
    st.info("Loaded your previously saved knowledge base from disk.")

stats = [
    (st.session_state.get("file_count", 0), "Files in last build"),
    (st.session_state.get("page_count", 0), "Pages / slides / rows"),
    (st.session_state.get("chunk_count", 0), "Searchable chunks"),
]
st.markdown(
    '<div class="stat-row">'
    + "".join(
        f'<div class="stat"><div class="stat-value">{v}</div><div class="stat-label">{l}</div></div>'
        for v, l in stats
    )
    + "</div>",
    unsafe_allow_html=True,
)

ask_tab, search_tab, eval_tab = st.tabs(
    ["💬 Ask with RAG", "🔍 Semantic search", "📊 RAGAS evaluation"]
)

# ---------- ASK
with ask_tab:
    with st.form("ask_form", clear_on_submit=True):
        question = st.text_input(
            "Ask a question about your documents",
            placeholder="e.g. What are the main steps of the process?",
        )
        ask_submitted = st.form_submit_button(
            "Ask DocuMind ✨", type="primary", use_container_width=True
        )

    if ask_submitted:
        if not question.strip():
            st.warning("Please type a question first.")
        else:
            with st.spinner("Retrieving evidence, reranking and generating answer…"):
                retriever = st.session_state.vectorstore.as_retriever(
                    search_type="mmr",
                    search_kwargs={
                        "k": max(10, top_k * 4),
                        "fetch_k": max(20, top_k * 8),
                    },
                )
                candidate_docs = retriever.invoke(question)
                retrieved_docs = rerank_documents(
                    question, candidate_docs, reranker, top_k
                )

                context_parts = []
                for number, doc in enumerate(retrieved_docs, start=1):
                    file_name, page_number = display_page(doc)
                    context_parts.append(
                        f"[Source {number}: {file_name}, page/slide/row {page_number}]\n{doc.page_content}"
                    )
                context = "\n\n".join(context_parts)
                # generation (ispe hum prompt eng krenge , promot llm ko denge to staye grounded take wo retrived evidence ko shi s answer bna ke d
                # or agr answer nh mil rha ya evidence shi nh h  then say clearly idk instead of giving wrong answer  )
                prompt = f"""
You are a document question-answering assistant for students. Answer ONLY from the document.
Use simple language. Mention source numbers like [Source 1] where relevant.
If the evidence does not contain the answer, say:
"I could not find that answer in the uploaded documents."

Document Evidence:
{context}

STUDENT QUESTION:
{question}

ANSWER:
"""
                answer = llm.invoke(prompt).content
                contexts = [d.page_content for d in retrieved_docs]

                faith_score = None
                if st.session_state.get("auto_faithflness", True):
                    with st.spinner("Checking faithfulness..."):
                        faith_score = compute_faithfulness(question, answer, contexts)

            st.session_state.chat_history.append(
                {
                    "question": question,
                    "answer": answer,
                    "docs": retrieved_docs,
                    "faithfulness": faith_score,
                }
            )
            st.session_state.last_rag_result = {
                "question": question,
                "answer": answer,
                "contexts": [d.page_content for d in retrieved_docs],
            }
            st.session_state.pop("ragas_scores", None)

    if not st.session_state.chat_history:
        st.caption(
            "Your conversation will appear here. Each answer shows the exact evidence it was based on."
        )
    else:
        head_l, head_r = st.columns([4, 1])
        with head_r:
            if st.button("Clear chat", use_container_width=True):
                st.session_state.chat_history = []
                st.rerun()

        for i, item in enumerate(st.session_state.chat_history):
            with st.chat_message("user", avatar="🧑‍🎓"):
                st.markdown(item["question"])
            with st.chat_message("assistant", avatar="🧠"):
                st.markdown(item["answer"])
                score = item.get("faithfulness")
                if score is not None:
                    icon = "✅" if score >= 0.8 else "⚠️" if score >= 0.5 else "❌"
                    st.markdown(f"**{icon} Faithfulness: {score * 100:.0f}%**")
                    if score is not None and math.isfinite(float(score)):
    score = float(score)

    icon = "✅" if score >= 0.8 else "⚠️" if score >= 0.5 else "❌"

    st.markdown(f"**{icon} Faithfulness: {score * 100:.0f}%**")
    st.progress(min(max(score, 0.0), 1.0))

else:
    st.markdown("**⚠️ Faithfulness: N/A**")
    st.caption("Faithfulness score could not be calculated.")
                chips = "".join(
                    f'<span class="src-chip">S{n} · {html_lib.escape(display_page(d)[0])} p.{display_page(d)[1]}</span>'
                    for n, d in enumerate(item["docs"], start=1)
                )
                st.markdown(chips, unsafe_allow_html=True)
                st.download_button(
                    "⬇️ Download answer",
                    data=item["answer"],
                    file_name=f"answer_{i + 1}.txt",
                    key=f"dl_{i}",
                )
                with st.expander(f"Evidence used ({len(item['docs'])} chunks)"):
                    for number, doc in enumerate(item["docs"], start=1):
                        file_name, page_number = display_page(doc)
                        st.markdown(
                            f"**Source {number} · {file_name} · page/slide/row {page_number}**"
                        )
                        st.write(doc.page_content)
                        st.caption(
                            f"Reranker relevance: {doc.metadata.get('reranker_score', 0):.3f} "
                            "(a ranking score, not an accuracy percentage)"
                        )
                        st.divider()

# ---------- SEMANTIC SEARCH
with search_tab:
    st.caption(
        "Find the most relevant passages by meaning, without generating an answer."
    )
    with st.form("search_form"):
        search_query = st.text_input(
            "Search by meaning",
            placeholder="e.g. model architecture without recurrent networks",
        )
        search_submitted = st.form_submit_button("Search 🔍", type="primary")

    if search_submitted:
        if not search_query.strip():
            st.warning("Please type something to search.")
        else:
            with st.spinner("Searching…"):
                candidates = st.session_state.vectorstore.similarity_search(
                    search_query, k=max(10, top_k * 4)
                )
                results = rerank_documents(search_query, candidates, reranker, top_k)
            for number, doc in enumerate(results, start=1):
                file_name, page_number = display_page(doc)
                with st.container(border=True):
                    st.markdown(
                        f"**#{number} · {file_name} · page/slide/row {page_number}**"
                    )
                    st.write(doc.page_content)
                    st.caption(
                        f"Relevance score: {doc.metadata.get('reranker_score', 0):.3f}"
                    )

# ---------- RAGAS
with eval_tab:
    st.subheader("Evaluate the latest answer")
    st.caption(
        "Ask a question first, then provide a trusted reference answer. "
        "RAGAS scores how faithful, relevant and complete the RAG answer is."
    )

    if "last_rag_result" not in st.session_state:
        st.info("Ask a question in the **Ask with RAG** tab first.")
    else:
        latest = st.session_state.last_rag_result
        st.markdown(f"**Latest question:** {latest['question']}")
        reference_answer = st.text_area(
            "Reference / ground-truth answer",
            placeholder="Write the correct answer based on your document.",
            height=120,
        )

        if st.button("▶️ Run RAGAS evaluation", type="primary"):
            if not reference_answer.strip():
                st.warning("Enter a reference answer before running RAGAS.")
            else:
                evaluation_dataset = Dataset.from_dict(
                    {
                        "question": [latest["question"]],
                        "answer": [latest["answer"]],
                        "contexts": [latest["contexts"]],
                        "ground_truth": [reference_answer],
                    }
                )
                with st.spinner("RAGAS is evaluating the answer…"):
                    ragas_result = evaluate(
                        dataset=evaluation_dataset,
                        metrics=[
                            faithfulness,
                            answer_relevancy,
                            context_precision,
                            context_recall,
                            answer_correctness,
                        ],
                        llm=LangchainLLMWrapper(llm),
                        embeddings=LangchainEmbeddingsWrapper(embeddings),
                        show_progress=False,
                    )
                st.session_state.ragas_scores = (
                    ragas_result.to_pandas().iloc[0].to_dict()
                )
                st.toast("Evaluation complete", icon="📊")

        if "ragas_scores" in st.session_state:
            metric_names = [
                "faithfulness",
                "answer_relevancy",
                "context_precision",
                "context_recall",
                "answer_correctness",
            ]
            cols = st.columns(5)
            for col, name in zip(cols, metric_names):
                score = st.session_state.ragas_scores.get(name)
                label = name.replace("_", " ").title()
                if score is None:
                    col.metric(label, "N/A")
                else:
                    value = float(score)
                    if not math.isfinite(value):
                        col.metric(label, "N/A")
                    else:
                        col.metric(label, f"{value * 100:.1f}%")
                        col.progress(min(max(value, 0.0), 1.0))
            st.caption(
                "RAGAS scores are evaluation signals, not guaranteed real-world accuracy. "
                "Context recall, context precision and answer correctness depend on the quality of your reference answer."
            )
