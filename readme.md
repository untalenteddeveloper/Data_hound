# Local Folder Chat — Proof of Concept (PoC)

**Purpose:**
This repository contains a simple, local proof-of-concept (PoC) that lets you ask natural-language questions and get answers based **only** on documents you drop into a folder on your laptop. The system performs local text extraction, semantic search (embeddings), and extractive QA — **no external APIs are called at query time**. It is designed to be easy to run on a typical laptop and to be extended later.

---

## Quick summary (one-line)
Run the Streamlit app, point it at a folder with documents (`.pdf`, `.docx`, `.pptx`, `.txt`), click **Index**, then ask questions in the chat UI. The app returns answers with file/page/snippet citations.

---

## What’s included
- `app.py` — Streamlit application implementing ingestion, indexing, search, and extractive QA.
- `requirements.txt` — Python packages required for the PoC.
- `start-app.bat` (optional) — convenience script to activate the venv and run the app on Windows (you can create it following instructions below).

---

## Features (PoC scope)
- Local text extraction from **selectable text** PDFs, DOCX, PPTX, and TXT files.
- Chunking of text into overlapping passages for retrieval.
- Local embeddings using `sentence-transformers` (`all-MiniLM-L6-v2` by default).
- In-memory (numpy) similarity search over normalized embeddings (simple top-k retrieval).
- Extractive QA using a local SQuAD-style model (`distilbert-base-uncased-distilled-squad`).
- Streamlit web UI for indexing, querying, and viewing provenance (file, page, snippet, score).

---

## Limitations (current PoC)
- **Scanned PDFs (image-based)** are not handled unless OCR is added (Tesseract recommended). The app extracts selectable text only.
- Indexing and embedding are CPU-bound and may be slow with many documents. Suitable for PoC/small corpora (hundreds of pages). For scale, use FAISS/Chroma + GPU.
- The QA step is extractive (it selects a span from a retrieved passage). For long-form synthesis across passages, integrate a capable local LLM.
- Embeddings and QA models are downloaded from Hugging Face the first time (internet required for that step).

---

## Folder structure (recommended)
```
local-folder-chat/         # project root
├── venv/                  # python virtual environment (created by you)
├── app.py                 # Streamlit app
├── requirements.txt       # dependency list
├── start-app.bat          # optional convenience script (Windows)
└── <your-documents-folder>/
    ├── file1.pdf
    ├── file2.docx
    └── .local_index/      # created after indexing (embeddings + metadata)
```

---

## Detailed setup instructions (Windows, macOS, Linux)
> These steps assume you have **Python 3.8+** installed on your machine. If not, install Python from python.org before continuing.

### 1) Create project folder and open a terminal
- Create or choose a folder, e.g. `C:\Testers\local-folder-chat` (Windows) or `~/local-folder-chat` (macOS/Linux).
- Open **PowerShell** (Windows) or **Terminal** (macOS/Linux) and `cd` into that folder.

Windows (PowerShell):
```powershell
mkdir local-folder-chat
cd local-folder-chat
```
macOS / Linux:
```bash
mkdir -p ~/local-folder-chat
cd ~/local-folder-chat
```

### 2) Create & activate a Python virtual environment
Windows (PowerShell):
```powershell
python -m venv venv
# activate (PowerShell)
.\venv\Scripts\Activate.ps1
# OR (cmd.exe)
.\venv\Scripts\activate.bat
```
macOS / Linux:
```bash
python3 -m venv venv
source venv/bin/activate
```
You should now see `(venv)` in your prompt.

> If PowerShell refuses to run `.ps1` scripts, use the `.bat` activator (`activate.bat`) or temporarily set execution policy (one-time):
> ```powershell
> Set-ExecutionPolicy -ExecutionPolicy RemoteSigned -Scope CurrentUser
> ```

### 3) Create `requirements.txt`
Create a file named `requirements.txt` with the following contents:
```
streamlit
pdfplumber
python-docx
python-pptx
sentence-transformers
transformers
torch
tqdm
```

### 4) Install dependencies
**Important:** installing `torch` can be platform-specific. For typical laptops without CUDA (GPU), install the CPU-only build first.

Windows / macOS / Linux (CPU-friendly):
```bash
pip install --upgrade pip
pip install "torch" torchvision torchaudio --index-url https://download.pytorch.org/whl/cpu
pip install -r requirements.txt
```
If the above `torch` command fails, you can try the simpler route:
```bash
pip install -r requirements.txt
```

> Note: the first time you load models in the app they will be downloaded from Hugging Face. Make sure your machine is online for this step.

### 5) Save `app.py`
Create a file named `app.py` in the project folder and paste the Streamlit app code (the PoC code). If you already followed the earlier steps, you should already have this file.

### 6) Run the app
With the venv activated, start the app:
```bash
streamlit run app.py
```
If your shell cannot find the `streamlit` command, run:
```bash
python -m streamlit run app.py
```
The app will open in a browser at `http://localhost:8501` (or print a local URL).

---

## How to use the app (step-by-step)
1. In the Streamlit app sidebar, enter the **absolute path** to the folder you want to index (the folder containing your documents). For example: `C:\Testers\my-docs`.
2. Click **Load / Download models (first-time)**. This downloads the small embedding and QA models. Internet required only for this step.
3. Click **Index documents in folder**. The app scans supported files (`.pdf`, `.txt`, `.docx`, `.pptx`), extracts text, chunks and computes embeddings, and saves an index in `.local_index` inside your chosen folder.
4. Type a question in the chat box and click **Ask**. The UI will display retrieved evidence and an extractive answer with provenance (file name, page, snippet, scores).

### Quick test (recommended)
1. Create a tiny test file `test.txt` inside your docs folder with the single line:
```
RAC opex price was changed from 10 to 15 on 2023-03-01 as per the policy update.
```
2. Index the folder and ask: `When did RAC opex change from 10 to 15?` — the app should return that line as evidence and show the answer.

---

## File formats supported
- `.pdf` (selectable text only — not scanned images unless OCR is added)
- `.txt`
- `.docx`
- `.pptx` (slides)

---

## Where the index is stored
When you index a folder, the app creates a hidden subfolder inside that folder named `.local_index` which contains:
- `embeddings.npy` — saved numpy array of normalized embeddings
- `metadata.jsonl` — JSONL file with chunk metadata (file, page, snippet, ids)
- `index_info.json` — simple index summary

This design keeps the index local to each document folder and makes it easy to delete or re-index.

---

## Optional: Add OCR to handle scanned PDFs
If your PDFs are scanned images (no selectable text), you will need OCR. The recommended approach:
1. Install **Tesseract OCR**:
   - macOS: `brew install tesseract`
   - Ubuntu: `sudo apt install tesseract-ocr`
   - Windows: download and install the Tesseract installer (add the Tesseract install folder to your PATH).
2. Modify `app.py` to run OCR on pages where `pdfplumber` finds little or no text (this requires adding `pytesseract` and `Pillow` to `requirements.txt`).

If you want, I can provide the exact code snippet to paste into `app.py` to enable OCR-based extraction.

---

## Troubleshooting (common issues & fixes)
- **`streamlit` not recognized**: ensure your venv is activated. Use `python -m streamlit run app.py` as a fallback.
- **PowerShell opens `.ps1` in Notepad**: run the `.bat` activator `venv\Scripts\activate.bat` or set execution policy: `Set-ExecutionPolicy -ExecutionPolicy RemoteSigned -Scope CurrentUser`.
- **No text extracted from PDFs**: open the PDF in a reader and try to select text. If you can’t select any text, the PDF is scanned and needs OCR.
- **Model downloads fail**: check internet, firewall, and proxy. Retry the **Load / Download models** button in the app.
- **Indexing slow**: for many documents, indexing on CPU can take long. Consider batching, or using FAISS/Chroma and a GPU-enabled embedding model.

---

## Performance & scaling notes
- For small PoC use (dozens to a few hundred pages), the current setup is fine on a laptop.
- For thousands of pages or faster queries, replace the simple numpy search with FAISS or Chroma (persistent vector DB) and consider a GPU for embedding/LLM inference.
- Storing embeddings in RAM is fast but memory intensive. FAISS can persist to disk and allow larger indexes.

---

## Next steps & recommended improvements
- Add FAISS/Chroma for scalable retrieval and persistence.
- Add automatic OCR for scanned PDFs (Tesseract) during ingestion.
- Integrate a local generative LLM (e.g., quantized Llama2/GPT4All) for multi-passage synthesis while forcing grounding in retrieved passages.
- Add incremental indexing (watch the folder for changes and re-index new/changed files).
- Improve the UI with a document viewer that opens files at the exact page/offset of a cited snippet.
- Add authentication & encryption at rest for sensitive documents.

---

## How to present this PoC to stakeholders
1. Prepare a short demo dataset (3–10 documents) with a couple of simple, verifiable facts.
2. Run through the quick test (create `test.txt`) during the demo so you can show indexing and live Q&A.
3. Explain the architecture: local extraction → chunking → embeddings → vector search → extractive QA → provenance.
4. Highlight privacy (no cloud calls at query time) and the path to scale (FAISS, GPU, local LLM).

---

## License & attribution
This PoC code is provided for demonstration purposes. If you reuse or extend it, add a license of your choice (e.g., MIT) and ensure compliance with the licenses of the models used (`sentence-transformers`, `distilbert`, etc.).

---

## Contact / help
If you want further help to:
- add OCR,
- switch to FAISS/Chroma,
- integrate a local LLM for synthesis,
- or prepare a packaged demo for non-technical stakeholders —

ask me and I will provide the exact code and step-by-step instructions.



---

*End of README*
