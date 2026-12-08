# Local Document Reviewer Pro (v11.0)

**100% offline Python desktop suite for local AI document review, Hybrid Semantic + BM25 RAG, Index-Once Book Caching, and PDF / EPUB / DjVu-to-Text conversion with resumable multi-worker Tesseract Auto-OCR.**

All document parsing, OCR, embedding generation, disk caching, and LLM inference run locally through [Ollama](https://ollama.com/)—your files never leave your machine.

> **Full Documentation:** Download [`Local_Document_Reviewer_Pro_v11_User_Manual.docx`](./Local_Document_Reviewer_Pro_v11_User_Manual.docx) in this repository for the complete illustrated setup guide, Section 4 submenu reference, and troubleshooting matrix.

---

## Why Use This? (Key Use Cases)

Cloud AI tools often struggle with strict confidentiality rules, file-size caps, or scanned legacy archives. **Local Document Reviewer Pro** is built for workflows where privacy, offline speed, and whole-book accuracy matter:

- **Confidential Technical & Compliance Reviews:** Audit engineering specifications, test plans, standards, contracts, or internal reports completely offline without uploading sensitive files to external servers.
- **Querying Long Books (200–1,000+ Pages) in Seconds:** Index a large book once into a portable disk cache so follow-up questions skip slow chapter re-scans—answering specific lookups via Hybrid RAG in ~5–15 seconds and whole-book summaries in a single pass.
- **Digitizing Scanned Archives (PDF & DjVu):** Automatically detect scanned or hybrid PDFs and image-only `.djvu`/`.djv` books, run parallel multi-worker Tesseract OCR with pause/resume checkpoints, and send the cleaned text straight into the AI reviewer.
- **Multi-Document Comparison & Audit Trails:** Load multiple revisions or reference files together to highlight agreements, contradictions, gaps, and risks, then export the entire timestamped Q&A session into a formatted **Microsoft Word (`.docx`)** report.

---

## Application Outline (4-Tab Workspace)

### Tab 1 — Document Reviewer (Ollama AI)
The main AI workspace is organized into four integrated sections:
1. **Source Documents & Book Index:** Queue individual files or entire folders (with optional subfolder recursion), monitor pre-flight token estimates, and manage the portable **Schema v4** disk cache (`Index Book Once` / `Del Cache`).
2. **Local Ollama LLM & Context:** Switch between `qwen4`, `gemma4:12b`, or any locally installed Ollama model via live `/api/tags` and `/api/show` probing. Automatically clamps `num_ctx` to each model's real maximum, auto-detects local embedding models (`nomic-embed-text`, `bge-m3`, `mxbai-embed-large`, etc.), and supports optional preserved `[Reasoning]` traces.
3. **Interactive Review & Feedback Session:** Live token-by-token streaming with Markdown rendering on completion, conversation memory, and one-click **Expand on Last Response**, **Give Critical Feedback**, **Copy Last Response**, and **Export Feedback to Word (`.docx`)**.
4. **Query, Mode & Smart Routing Strategy:**
   - **6 Review Modes:** `Custom Question / Query`, `Executive Summary`, `Critical Feedback & Review`, `Deep Analysis on Topic`, `Action Items & Key Risks`, and `Compare Documents` (plus automatic `Expansion / Deep Dive`).
   - **6 Retrieval Strategies:**
     - `Auto (Smart Routing)` *(default)* — Small/medium files run in one direct pass; large books automatically route specific questions to **Hybrid RAG**, broad whole-book queries to the **Cached Book Digest**, and topic-focused reviews to **Digest + Hybrid RAG**.
     - `Hybrid RAG (Fast Q&A)` — 62% semantic cosine similarity (`/api/embed`) + 38% BM25/entity scoring (with automatic BM25 fallback) retrieving exact verbatim passages in chronological order.
     - `Book Digest (Cached)` — Single-pass synthesis over the reusable `.bookcache.json` section digest and Master Overview.
     - `Digest + Hybrid RAG` — Combines big-picture book digest context with top verbatim matched passages.
     - `Direct (Single Pass)` — Sends raw document text directly inside the active context window.
     - `Force Fresh Map-Reduce` — Rebuilds the structured Book Digest cleanly using your currently selected LLM.
   - **Topic Focus Field:** Boosts BM25 keyword and exact-phrase weights (`1.8x` term weight + `+4.5` phrase bonus), elevates broad modes to Digest + RAG, and labels exported reports automatically.

### Tab 2 — PDF to Text Converter (+ Resumable Auto-OCR)
- Auto-classifies PDFs as **Digital**, **Scanned**, **Hybrid**, or **Locked (Password-Protected)** upon load.
- Thread-safe **PyMuPDF** grayscale rendering paired with parallel multi-worker **Tesseract OCR**, automatic two-page spread splitting, and incremental `.ocrpages.jsonl` checkpoints so stopped jobs resume seamlessly.
- Editable UTF-8 preview, `.txt`/`.md` export, and one-click send to Tab 1.

### Tab 3 — EPUB to Text Converter
- Parses `META-INF/container.xml` and OPF `<manifest>`/`<spine>` in exact chapter order.
- Handles URL-encoded chapter paths, `#fragment` stripping, graceful fallback to `html.parser` when `lxml` is unavailable, section dividers, live progress updates, and editable UTF-8 export.

### Tab 4 — DjVu to Text Converter (+ Auto-OCR)
- Native DjVu IFF header verification (`AT&TFORM` / `FORM....DJVU`), page counting (`djvused`/`djvudump`), and hidden text-layer detection.
- Extracts embedded text via `djvutxt` with form-feed (`\x0c`) page splitting (`--- Page N ---`), includes a configurable **DjVuLibre Path** picker, runs silently without Windows console flashes, and falls back automatically to **`ddjvu` + Tesseract Auto-OCR** for scanned image-only `.djvu`/`.djv` books.

---

## Supported File Formats

| Category | Extensions | Extraction Method |
| :--- | :--- | :--- |
| **PDF** | `.pdf` | PyMuPDF (fallback: `pypdf`) + Parallel Resumable Tesseract Auto-OCR |
| **Word** | `.docx` | `python-docx` (paragraphs, tables, headers, and footers) |
| **EPUB** | `.epub` | Native ZIP/OPF/XHTML spine parser (`BeautifulSoup` + `html.parser` fallback) |
| **DjVu** | `.djvu`, `.djv` | DjVuLibre `djvutxt` + automatic `ddjvu` & Tesseract Auto-OCR for scans |
| **Plain Text** | `.txt`, `.md`, `.csv`, `.log` | Direct multi-encoding reader (`utf-8-sig`, `utf-8`, `cp1252`, `latin-1`) |

---

## Prerequisites
