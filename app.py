# app.py
import os
import json
import uuid
from pathlib import Path
from typing import List, Dict, Any
import numpy as np

import streamlit as st
from tqdm.auto import tqdm

# text extraction libraries
import pdfplumber
from docx import Document
from pptx import Presentation

# embeddings and QA
from sentence_transformers import SentenceTransformer
from transformers import pipeline



# -----------------------
# Inject CSS for neuomorphic Ask button
# -----------------------
NEU_CSS = """
<style>
/* Neuomorphic button styling (kept compatible with white page background) */
div.stButton > button,
div.stMultiButton > button {
  background-color: #f8f8f8;
  border-radius: 50px;
  box-shadow: inset 2px 2px 5px #bcbcbc, inset -2px -2px 5px #ffffff, 2px 2px 5px #bcbcbc, -2px -2px 5px #ffffff;
  color: #4d4d4d;
  cursor: pointer;
  font-size: 18px;
  padding: 15px 40px;
  transition: all 0.2s ease-in-out;
  border: 2px solid rgb(206, 206, 206);
}


/* Hover / focus for buttons */
div.stButton > button:hover,
div.stMultiButton > button:hover {
  box-shadow: inset 4px 4px 10px #bcbcbc, inset -4px -4px 10px #ffffff;
}

div.stButton > button:focus,
div.stMultiButton > button:focus {
  outline: none;
  box-shadow: inset 4px 4px 10px #bcbcbc, inset -4px -4px 10px #ffffff;
}

/* Slight spacing for button containers */
div.stButton {
  margin: 8px 0 !important;
}


/* -------------------------
   Neuomorphic input + label
   optimized for white background
   ------------------------- */

/* Target common Streamlit text input markup variations:
   - data-testid attribute (newer Streamlit)
   - .stTextInput wrapper (fallback)
   The rule set below styles the input itself and the label above it.
*/

/* Label styling */
div[data-testid="stTextInput"] > label,
div.stTextInput > label,
div[data-testid="stTextInput"] label,
div.stTextInput label {
  display: block !important;
  margin-bottom: 8px !important;
  font-size: 12px !important;
  font-weight: 700 !important;
  color: #6b6b6b !important;
  letter-spacing: 0.6px !important;
  text-transform: uppercase !important;
  background: transparent !important;
  padding: 0 4px !important;
}

/* Input/textarea base style */
div[data-testid="stTextInput"] input[type="text"],
div.stTextInput input[type="text"],
div[data-testid="stTextInput"] textarea,
div.stTextInput textarea,
div[data-testid="stNumberInput"] input,
div.stNumberInput input {
  background: linear-gradient(145deg,#ffffff 0%, #f7f7f7 100%) !important;
  border-radius: 12px !important;
  border: 1px solid #e9e9e9 !important;
  box-shadow:
    8px 8px 18px rgba(0,0,0,0.055),
    -8px -8px 18px rgba(255,255,255,1),
    inset 4px 4px 8px rgba(0,0,0,0.03),
    inset -4px -4px 8px rgba(255,255,255,0.9) !important;
  padding: 12px 16px !important;
  font-size: 15px !important;
  color: #333333 !important;
  width: 100% !important;
  box-sizing: border-box !important;
  transition: box-shadow 0.15s ease, transform 0.12s ease !important;
  outline: none !important;
}

/* Placeholder color */
div[data-testid="stTextInput"] input::placeholder,
div.stTextInput input::placeholder,
div[data-testid="stTextInput"] textarea::placeholder,
div.stTextInput textarea::placeholder {
  color: #9b9b9b !important;
  opacity: 1 !important;
}

/* Hover effect: fill input background with orange using smooth transition */
# div[data-testid="stTextInput"] input[type="text"]:hover,
# div.stTextInput input[type="text"]:hover,
# div[data-testid="stTextInput"] textarea:hover,
# div.stTextInput textarea:hover {
#     background: #FF5800 !important;
#     transition: background 0.65s cubic-bezier(0.4, 0, 0.2, 1) !important;
#     box-shadow:none;
# }

/* Focus state: subtle ring + soften shadow */
div[data-testid="stTextInput"] input[type="text"]:focus,
div.stTextInput input[type="text"]:focus,
div[data-testid="stTextInput"] textarea:focus,
div.stTextInput textarea:focus,
div[data-testid="stNumberInput"] input:focus,
div.stNumberInput input:focus {
  box-shadow:
    0 0 0 4px rgba(58, 123, 213, 0.06),
    6px 6px 14px rgba(0,0,0,0.07),
    -6px -6px 14px rgba(255,255,255,1),
    inset 2px 2px 6px rgba(0,0,0,0.04),
    inset -2px -2px 6px rgba(255,255,255,0.95) !important;
  transform: translateY(-1px) !important;
  border-color: #e1e1e1 !important;
}

/* Active / pressed feel (if applicable) */
div[data-testid="stTextInput"] input[type="text"]:active,
div.stTextInput input[type="text"]:active,
div[data-testid="stTextInput"] textarea:active,
div.stTextInput textarea:active {
  transform: translateY(1px) !important;
  box-shadow:
    inset 6px 6px 12px rgba(0,0,0,0.05),
    inset -6px -6px 12px rgba(255,255,255,0.85) !important;
}

/* Make the container spacing consistent with the neuomorphic aesthetic */
div[data-testid="stTextInput"],
div.stTextInput {
  margin-bottom: 12px !important;
}

/* Ensure the sidebar inputs inherit these styles too */
section[data-testid="stSidebar"] div[data-testid="stTextInput"] input[type="text"],
section[data-testid="stSidebar"] div.stTextInput input[type="text"] {
  padding-left: 14px !important;
  padding-right: 14px !important;
}

div.stAlert {
  border-radius: 30px;
  background: #e0e0e0;
  box-shadow: 15px 15px 30px #bebebe,
             -15px -15px 30px #ffffff;
}

div.stAlertContainer{
    background: none;
    color: #6d6d6d;
}

/* End of NEU input styles */
</style>
"""
st.set_page_config(page_title="Local Folder Chat (PoC)", layout="wide")
st.markdown(NEU_CSS, unsafe_allow_html=True)

# -----------------------
# Helper functions
# -----------------------

SUPPORTED_EXT = [".pdf", ".txt", ".docx", ".pptx"]

def extract_text_from_pdf(path: str) -> List[Dict[str, Any]]:
    pages = []
    try:
        with pdfplumber.open(path) as pdf:
            for i, page in enumerate(pdf.pages):
                text = page.extract_text() or ""
                pages.append({"page": i + 1, "text": text})
    except Exception as e:
        st.warning(f"PDF read error {path}: {e}")
    return pages

def extract_text_from_txt(path: str) -> List[Dict[str, Any]]:
    try:
        with open(path, "r", encoding="utf-8", errors="ignore") as f:
            text = f.read()
    except Exception:
        text = ""
    return [{"page": 1, "text": text}]

def extract_text_from_docx(path: str) -> List[Dict[str, Any]]:
    try:
        doc = Document(path)
        text = "\n".join(p.text for p in doc.paragraphs)
    except Exception as e:
        st.warning(f"docx read error {path}: {e}")
        text = ""
    return [{"page": 1, "text": text}]

def extract_text_from_pptx(path: str) -> List[Dict[str, Any]]:
    pages = []
    try:
        prs = Presentation(path)
        for i, slide in enumerate(prs.slides):
            texts = []
            for shape in slide.shapes:
                if hasattr(shape, "text"):
                    texts.append(shape.text)
            pages.append({"page": i + 1, "text": "\n".join(texts)})
    except Exception as e:
        st.warning(f"pptx read error {path}: {e}")
    return pages

def chunk_text(text: str, chunk_size: int = 1000, overlap: int = 200) -> List[Dict[str, Any]]:
    if not text:
        return []
    chunks = []
    start = 0
    length = len(text)
    while start < length:
        end = min(start + chunk_size, length)
        chunk = text[start:end]
        chunks.append({"start": start, "end": end, "text": chunk})
        if end == length:
            break
        start = end - overlap
    return chunks

# -----------------------
# Indexing and persistence
# -----------------------

def make_index_paths(folder: str):
    idx_dir = os.path.join(folder, ".local_index")
    os.makedirs(idx_dir, exist_ok=True)
    return {
        "idx_dir": idx_dir,
        "embeddings": os.path.join(idx_dir, "embeddings.npy"),
        "meta": os.path.join(idx_dir, "metadata.jsonl"),
        "index_info": os.path.join(idx_dir, "index_info.json"),
    }

def index_folder(folder: str, embed_model: SentenceTransformer, chunk_size=1000, overlap=200):
    folder = str(folder)
    paths = make_index_paths(folder)
    metadatas = []
    texts = []

    st.info(f"Indexing documents in: {folder}")
    file_list = list(Path(folder).rglob("*"))
    # filter supported files
    doc_paths = [p for p in file_list if p.suffix.lower() in SUPPORTED_EXT]

    if not doc_paths:
        st.warning("No supported files found (pdf, txt, docx, pptx).")
        return False

    progress_bar = st.progress(0)
    total_files = len(doc_paths)
    processed = 0

    for p in doc_paths:
        p = str(p)
        ext = Path(p).suffix.lower()
        if ext == ".pdf":
            pages = extract_text_from_pdf(p)
        elif ext == ".txt":
            pages = extract_text_from_txt(p)
        elif ext == ".docx":
            pages = extract_text_from_docx(p)
        elif ext == ".pptx":
            pages = extract_text_from_pptx(p)
        else:
            pages = []

        for page in pages:
            page_num = page.get("page", 1)
            page_text = page.get("text", "")
            chunks = chunk_text(page_text, chunk_size=chunk_size, overlap=overlap)
            for c in chunks:
                chunk_id = str(uuid.uuid4())
                texts.append(c["text"])
                metadatas.append({
                    "id": chunk_id,
                    "file": p,
                    "page": page_num,
                    "start": c["start"],
                    "end": c["end"],
                    "snippet": c["text"][:400].replace("\n", " "),
                    "text": c["text"],   # <-- store the full chunk text
                })
        processed += 1
        progress_bar.progress(int(processed / total_files * 100))

    if not texts:
        st.warning("No text extracted from files (many PDFs can be scanned images; see notes in the app).")
        return False

    st.info("Computing embeddings (this will take time on CPU for many chunks)...")
    # batch encode
    EMBED_BATCH = 32
    embeddings = []
    for i in tqdm(range(0, len(texts), EMBED_BATCH)):
        batch = texts[i:i + EMBED_BATCH]
        vecs = embed_model.encode(batch, show_progress_bar=False, convert_to_numpy=True)
        embeddings.append(vecs)
    embeddings = np.vstack(embeddings).astype("float32")

    # normalize embeddings for cosine similarity
    norms = np.linalg.norm(embeddings, axis=1, keepdims=True)
    norms[norms == 0] = 1e-10
    embeddings = embeddings / norms

    # save
    np.save(paths["embeddings"], embeddings)
    with open(paths["meta"], "w", encoding="utf8") as f:
        for m in metadatas:
            f.write(json.dumps(m) + "\n")
    with open(paths["index_info"], "w", encoding="utf8") as f:
        f.write(json.dumps({"num_chunks": len(texts)}))
    st.success(f"Index complete. Chunks: {len(texts)}. Index saved to {paths['idx_dir']}")
    return True

def load_index(folder: str):
    paths = make_index_paths(folder)
    if not os.path.exists(paths["embeddings"]) or not os.path.exists(paths["meta"]):
        return None
    embeddings = np.load(paths["embeddings"])
    metas = [json.loads(line) for line in open(paths["meta"], "r", encoding="utf8")]
    return {"embeddings": embeddings, "metas": metas, "paths": paths}

# -----------------------
# Search + QA
# -----------------------

def search_embeddings(query: str, embed_model: SentenceTransformer, embeddings: np.ndarray, metas: List[dict], top_k=5):
    qvec = embed_model.encode([query], convert_to_numpy=True)[0].astype("float32")
    if np.linalg.norm(qvec) == 0:
        qvec = qvec + 1e-9
    qvec = qvec / np.linalg.norm(qvec)
    sims = np.dot(embeddings, qvec)  # cosine because vectors normalized
    idxs = np.argsort(sims)[::-1][:top_k]
    results = []
    for idx in idxs:
        m = metas[idx].copy()
        m["score"] = float(sims[idx])
        results.append(m)
    return results

def run_qa_over_results(question: str, results: List[dict], qa_pipeline_obj):
    best = {"answer": None, "score": 0.0, "meta": None}
    answers = []
    for r in results:
        # context = (r.get("snippet") or "")  # note: we stored short snippet; if you need full chunk text you'd store it in metadata too
        context = r.get("text", r.get("snippet", ""))
        # We will use the snippet as context; if you want full chunk content, store it during indexing in the metadata.
        if not context:
            continue
        try:
            out = qa_pipeline_obj(question=question, context=context)
            answer = out.get("answer", "")
            score = float(out.get("score", 0.0))
        except Exception:
            answer = ""
            score = 0.0
        answers.append({"answer": answer, "score": score, "meta": r})
        if score > best["score"]:
            best = {"answer": answer, "score": score, "meta": r}
    return best, answers

# -----------------------
# Streamlit UI
# -----------------------

# st.title("📂 Local Folder Chat — PoC (answers only from your files)")
st.title("Get answer from right resources")

# st.markdown("""
# This app indexes the documents in a folder (PDF, DOCX, PPTX, TXT), builds embeddings locally,
# and answers questions using only the indexed files.  
# **It does not call external APIs at query time.**
# """)

# create/load models lazily
@st.cache_resource
def get_embed_model():
    # use either based on your needs - the smaller "all-MiniLM-L6-v2" is faster but less accurate, while "all-mpnet-base-v2" is more powerful but larger and slower to compute embeddings.
    # return SentenceTransformer("all-MiniLM-L6-v2") 
    return SentenceTransformer("all-mpnet-base-v2")

@st.cache_resource
def get_qa_pipeline():
    # return pipeline("question-answering", model="distilbert-base-uncased-distilled-squad", tokenizer="distilbert-base-uncased-distilled-squad", device=-1)
    return pipeline(
        "question-answering",
        model="deepset/roberta-base-squad2",
        tokenizer="deepset/roberta-base-squad2",
        device=-1
    )

with st.sidebar:
    st.header("Model setup")
    if st.button("Load models"):
        st.info("Loading models (this will download models from Hugging Face the first time). Be patient.")
        # load embed model and QA pipeline and store in session_state
        st.session_state.setdefault("embed_model_loaded", False)
        if not st.session_state.get("embed_model_loaded"):
            with st.spinner("Downloading sentence-transformers (small model)..."):
                st.session_state["embed_model"] = SentenceTransformer("all-MiniLM-L6-v2")
            with st.spinner("Downloading QA model..."):
                st.session_state["qa_pipeline"] = pipeline("question-answering", model="distilbert-base-uncased-distilled-squad", tokenizer="distilbert-base-uncased-distilled-squad", device=-1)
            st.session_state["embed_model_loaded"] = True
            st.success("Models loaded and cached for this session.")
    folder = st.text_input("Folder to index (absolute path)", value="")
    chunk_size = st.number_input("Chunk size (chars)", value=1000, step=100)
    overlap = st.number_input("Chunk overlap (chars)", value=200, step=50)
    top_k = st.number_input("Results to retrieve (top_k)", value=5, step=1)
    # Index button
    if st.button("Index documents"):
        if not folder:
            st.error("Please enter the folder path on the left.")
        else:
            embed_model = get_embed_model()
            ok = index_folder(folder, embed_model, chunk_size=chunk_size, overlap=overlap)
            if ok:
                st.balloons()
    
    # Load index if exists
    index_data = None
    if folder:
        index_data = load_index(folder)
        if index_data:
            st.success(f"Found existing index with {len(index_data['metas'])} chunks.")
        else:
            st.info("No existing index found. Please click 'Index documents in folder' to create one.")

# Chat interface
question = st.text_input("Enter your question here and press Enter", value="")

# Note: the Ask button uses the injected CSS above
if st.button("Ask", key="ask_button") or (question != "" and st.session_state.get("last_question") != question):
    st.session_state["last_question"] = question
    if not folder:
        st.error("Please enter the folder path in the left sidebar.")
    elif not index_data:
        st.error("No index loaded / created for that folder. Please index first.")
    elif not question.strip():
        st.error("Please ask a non-empty question.")
    else:
        with st.spinner("Searching relevant passages..."):
            embed_model = get_embed_model()
            embeddings = index_data["embeddings"]
            metas = index_data["metas"]
            results = search_embeddings(question, embed_model, embeddings, metas, top_k=top_k)

        # QA step
        with st.spinner("Running local QA model on top passages..."):
            qa_pipe = get_qa_pipeline()
            best, all_answers = run_qa_over_results(question, results, qa_pipe)
        if best["answer"]:
            st.markdown("### Answer (from your documents)")
            st.write(best["answer"])
            st.markdown("**Source**")
            st.write(f"- File: {Path(best['meta']['file']).name}")
            st.write(f"- Path: {Path(best['meta']['file'])}")
            st.write(f"- Page: {best['meta'].get('page', '?')}")
            st.write(f"- Similarity score: {best['meta']['score']:.3f}")
            st.write(f"- QA confidence score: {best['score']:.3f}")
        else:
            st.info("No confident extractive answer found. Here are the top snippets for manual review:")
            for a in all_answers:
                st.write(a)


        st.subheader("Top evidence (documents & similarity)")
        for r in results:
            with st.expander(f"{Path(r['file']).name} — page {r.get('page', '?')} — score {r['score']:.3f}"):
                st.write(r.get("snippet", "(no snippet stored)"))
                st.write("file:", r["file"])
                st.write("page:", r.get("page", "?"))
                st.write("score:", r["score"])



        