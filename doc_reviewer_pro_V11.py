"""
Local Document Reviewer Pro & PDF/EPUB/DjVu-to-Text Converter (v11.0)
---------------------------------------------------------------------
Production-hardened four-tab desktop application for offline document review
and PDF / EPUB / DjVu-to-Text conversion:
  1. Document Reviewer (Ollama AI):
     - Index-Once Book Digest Cache (.bookcache.json + .bookcache.npz):
       Compresses full books once into a portable, resumable structured digest
       (section summaries, takeaways, key names/people, dates, page anchors)
       so follow-up questions run in a single fast pass across restarts and
       across copies/downloads.
     - Local Hybrid RAG (Ollama /api/embed + BM25 Fallback): Automatically
       detects installed local embedding models (nomic-embed-text, bge-m3,
       mxbai-embed-large, etc.) for semantic cosine search fused with BM25
       proper-noun/phrase scoring, retrieving exact verbatim passages in seconds.
     - True Intent Routing: Routes broad whole-book queries to the cached
       Book Digest, specific questions to Hybrid RAG verbatim passages, and
       deep topic analyses to Digest + Hybrid RAG combined.
     - Dual local LLM switching (qwen4 / gemma4:12b + any installed Ollama
       model), authoritative context clamping, preserved Reasoning traces
       (supporting both boolean and named thinking levels), Markdown rendering,
       4-second hover help popups, and timestamped Word (.docx) report export.
  2. PDF to Text Converter (.txt + Resumable Auto-OCR):
     - Automatically detects Digital, Scanned (Image-Based), or Hybrid PDFs
       and selects Direct Text Extraction or Auto-OCR automatically.
     - Thread-safe PyMuPDF rendering + parallel multi-worker Tesseract OCR,
       incremental per-page resumable checkpoints (.ocrpages.jsonl), encrypted
       PDF support, editable preview, UTF-8 .txt export, and one-click send
       to Tab 1.

SAYAR SERVICES 2026

Dependencies:
    pip install python-docx pymupdf pytesseract pillow numpy
    (Fallback PDF/OCR: pip install pypdf pdf2image)
    (Optional semantic RAG model: ollama pull nomic-embed-text)

CHANGE LOG (v7.2-DP02 -> v8.0 Production Release)
-------------------------------------------------
    * Thread-safe PyMuPDF: All MuPDF calls are serialized under _PYMUPDF_LOCK;
      OCR renders grayscale pages sequentially in bounded RAM batches from the
      already-authenticated document, then runs only Tesseract OCR in parallel.
    * Encrypted scanned PDFs: Authenticated document handle is used directly
      for OCR rendering (fixing silent blank output on locked scanned PDFs).
    * Thread-safe Tkinter UI Queue: Background workers never call root.after()
      directly; all callbacks and streamed tokens flow through queue.Queue to
      a single 40 ms main-thread poller.
    * Tab 2 Resumable & Incremental OCR: PageCache is wired into Tab 2, pages
      checkpoint immediately as each worker finishes, and stale .ocrpages.jsonl
      files auto-reset on DPI/language/spread changes instead of poisoning cache.
    * Portable Cache Keys (Schema v4): Removed stat.st_mtime from file keys so
      downloaded/copied books and caches stay linked; extension-qualified cache
      names prevent Book.pdf vs Book.txt collisions; multi-file bundles key on
      content hashes rather than absolute paths.
    * Preserved Reasoning Traces & Ollama thinking metadata: Separate reasoning
      and answer marks preserve [Reasoning] blocks when Markdown formats the
      final answer; /api/show top-level `thinking` (boolean + named levels) is
      supported and Digest final synthesis respects the Reasoning checkbox.
    * Accurate Digest Confirmation: Only prompts "Build Book Digest?" when the
      resolved route will actually build a digest.
    * Smart Global Mouse-Wheel Routing: Single root wheel router replaces
      unbind_all(), supports Linux Button-4/5, and avoids double-scrolling.
    * HoverHelpPopup <Configure> guard, dynamic Tesseract version tagging,
      digital PDF progress updates, bounded pypdf fallback rendering, accurate
      plain-text cache status, and persistent user settings (settings.json).

CHANGE LOG (v10.0 -> v11.0)
---------------------------
    * Fixed window-close ("X") crash and PDF Tab 2/Tab 1 AttributeErrors by
      restoring omitted Tab 2 / PDF password state initializations in __init__
      and safely cancelling all four worker events in _on_close().
    * Rebuilt DjVu inspection & extraction (Tab 4 + Tab 1): replaced broken
      EPUB/ZipFile inspection with native DjVu IFF header verification,
      DjVuLibre page & text-layer detection, form-feed page splitting with
      real page counts and --- Page N --- markers, Windows CREATE_NO_WINDOW
      subprocess execution, live Stop/Cancel support, configurable & persisted
      DjVuLibre path picker, and automatic ddjvu + Tesseract OCR fallback for
      scanned image-only DjVu books.
    * Hardened EPUB extraction: graceful BeautifulSoup html.parser fallback
      when lxml is not installed, URL-unquoted / fragment-stripped OPF href
      resolution, Stop/Cancel support, and live progress bar updates.
    * Removed duplicate _set_pdf_controls_state method, added *.djv & DjVu
      file filters across Tabs 1 & 4, sped up pre-flight token estimation via
      saved text-cache metadata, and tightened tab bar widths for 960px+ fit.
"""

import ctypes
import hashlib
import io
import json
import logging
import math
import os
import platform
import posixpath
import queue
import re
import shutil
import subprocess
import tempfile
import threading
import time
import tkinter as tk
import urllib.error
import urllib.parse
import urllib.request
from collections import Counter
from concurrent.futures import ThreadPoolExecutor, as_completed
from dataclasses import dataclass, field
from datetime import datetime
from logging.handlers import RotatingFileHandler
from tkinter import filedialog, messagebox, simpledialog, ttk
from typing import Callable, Dict, List, Optional, Set, Tuple

# --- Optional / Third-Party Imports ---
try:
    import numpy as _np  # type: ignore

    HAS_NUMPY = True
except ImportError:
    _np = None
    HAS_NUMPY = False

try:
    import docx
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.oxml import OxmlElement, parse_xml
    from docx.oxml.ns import nsdecls, qn
    from docx.shared import Inches, Pt, RGBColor
    from docx.table import Table
    from docx.text.paragraph import Paragraph

    HAS_DOCX = True
except ImportError:
    HAS_DOCX = False

PDF_BACKEND: Optional[str] = None
_fitz = None
_PdfReader = None
_PYMUPDF_LOCK = threading.Lock()

try:
    import pymupdf as _fitz  # type: ignore

    PDF_BACKEND = "pymupdf"
except ImportError:
    try:
        import fitz as _fitz  # type: ignore

        PDF_BACKEND = "pymupdf"
    except ImportError:
        _fitz = None

try:
    from pypdf import PdfReader as _PdfReader

    if PDF_BACKEND is None:
        PDF_BACKEND = "pypdf"
except ImportError:
    try:
        from PyPDF2 import PdfReader as _PdfReader  # type: ignore

        if PDF_BACKEND is None:
            PDF_BACKEND = "PyPDF2"
    except ImportError:
        _PdfReader = None

try:
    import pytesseract  # type: ignore

    HAS_PYTESSERACT = True
except ImportError:
    pytesseract = None
    HAS_PYTESSERACT = False

try:
    from PIL import Image as _PILImage  # type: ignore

    HAS_PIL = True
except ImportError:
    _PILImage = None
    HAS_PIL = False

try:
    from bs4 import BeautifulSoup as _BeautifulSoup  # type: ignore

    HAS_BS4 = True
except ImportError:
    _BeautifulSoup = None
    HAS_BS4 = False

try:
    from pdf2image import convert_from_path as _convert_from_path  # type: ignore

    HAS_PDF2IMAGE = True
except ImportError:
    _convert_from_path = None
    HAS_PDF2IMAGE = False


# --- Constants ---
APP_COMPANY_FOOTER = "SAYAR SERVICES 2026"
APP_VERSION = "11.0"
CACHE_SCHEMA_VERSION = 4
CACHE_VECTORS_SUFFIX = ".bookcache.npz"
TEXT_CACHE_SCHEMA = 1
TEXT_SUFFIX = ".booktext.txt"
TEXT_META_SUFFIX = ".booktext.json"
PAGE_CACHE_SUFFIX = ".ocrpages.jsonl"

TEXT_EXTS = (".txt", ".md", ".csv", ".log")
WORD_EXTS = (".docx",)
PDF_EXTS = (".pdf",)
EPUB_EXTS = (".epub",)
DJVU_EXTS = (".djvu", ".djv")
SUPPORTED_EXTS = TEXT_EXTS + WORD_EXTS + PDF_EXTS + EPUB_EXTS + DJVU_EXTS

DEFAULT_OLLAMA_URL = "http://127.0.0.1:11434"
DEFAULT_TIMEOUT_SEC = 300
HOVER_HELP_DELAY_MS = 4000
OCR_MIN_TEXT_CHARS = 25
DEFAULT_OCR_DPI = 300
DEFAULT_OCR_LANG = "eng"
MAX_OCR_DPI = 400
TOKEN_CHARS_RATIO = 4.0

# RAG & Digest Tuning
PASSAGE_CHARS = 2400        # ~600 tokens per RAG passage
PASSAGE_OVERLAP = 360       # ~90 tokens overlap
DIGEST_SECTION_CHARS = 52000  # ~13K tokens per digest section (fast at 32K ctx)
DIRECT_FAST_CAP_TOKENS = 42000  # Cap Auto single-pass so huge 100K+ prompts don't spill VRAM

# =============================================================================
# Logging, Cancellation & Local HTTP Transport
# =============================================================================


def _init_logging() -> logging.Logger:
    """Best-effort rotating log: beside the script, else %LOCALAPPDATA%."""
    logger = logging.getLogger("doc_reviewer_pro")
    if getattr(logger, "_dp_configured", False):
        return logger
    logger.setLevel(logging.INFO)
    logger.propagate = False
    candidates: List[str] = []
    try:
        candidates.append(
            os.path.join(os.path.dirname(os.path.abspath(__file__)), "doc_reviewer_pro.log")
        )
    except Exception:
        pass
    base = os.environ.get("LOCALAPPDATA") or tempfile.gettempdir()
    candidates.append(os.path.join(base, "DocReviewerPro", "doc_reviewer_pro.log"))
    for path in candidates:
        try:
            os.makedirs(os.path.dirname(path) or ".", exist_ok=True)
            handler = RotatingFileHandler(path, maxBytes=2_000_000, backupCount=3, encoding="utf-8")
            handler.setFormatter(
                logging.Formatter("%(asctime)s %(levelname)-7s %(name)s: %(message)s")
            )
            logger.addHandler(handler)
            logger._dp_configured = True  # type: ignore[attr-defined]
            return logger
        except Exception:
            continue
    logger.addHandler(logging.NullHandler())
    logger._dp_configured = True  # type: ignore[attr-defined]
    return logger


LOG = _init_logging()


class GenerationCancelled(RuntimeError):
    """Raised when a job was stopped; partial output must not be persisted."""


_HTTP_OPENER = urllib.request.build_opener(urllib.request.ProxyHandler({}))


def http_open(req: urllib.request.Request, timeout: float):
    """Open a request without system-proxy interference (Ollama is local)."""
    return _HTTP_OPENER.open(req, timeout=timeout)


def get_settings_path() -> str:
    """Return persistent user settings path (%LOCALAPPDATA%/DocReviewerPro/settings.json)."""
    if platform.system() == "Windows":
        base = os.environ.get("LOCALAPPDATA") or os.path.expanduser("~")
        return os.path.join(base, "DocReviewerPro", "settings.json")
    xdg = os.environ.get("XDG_CONFIG_HOME") or os.path.join(os.path.expanduser("~"), ".config")
    return os.path.join(xdg, "DocReviewerPro", "settings.json")


def load_user_settings() -> Dict[str, object]:
    path = get_settings_path()
    if not os.path.isfile(path):
        return {}
    try:
        with open(path, "r", encoding="utf-8") as handle:
            data = json.load(handle)
        return data if isinstance(data, dict) else {}
    except Exception as exc:
        LOG.warning("Ignoring unreadable settings %s: %s", path, exc)
        return {}


def save_user_settings(data: Dict[str, object]) -> None:
    path = get_settings_path()
    try:
        _atomic_write_text(path, json.dumps(data, indent=2, ensure_ascii=False))
    except Exception as exc:
        LOG.warning("Could not save settings %s: %s", path, exc)


PREFERRED_EMBED_PATTERNS = (
    "nomic-embed-text",
    "mxbai-embed-large",
    "bge-m3",
    "bge-large",
    "snowflake-arctic-embed",
    "all-minilm",
    "qwen3-embedding",
    "embed",
)

PRIMARY_MODELS: List[Tuple[str, str]] = [
    ("qwen4", "Qwen 4 (32K)"),
    ("gemma4:12b", "Gemma 4 12B (64K / 256K)"),
]

MODEL_PROFILES: Dict[str, Dict[str, object]] = {
    "qwen4": {
        "default_ctx": 32768,
        "max_ctx": 32768,
        "notes": "Balanced local model — 32K default context",
    },
    "gemma4:12b": {
        "default_ctx": 65536,
        "max_ctx": 262144,
        "notes": "Gemma 4 12B — 64K practical default, up to 256K native context",
    },
}

CONTEXT_PRESETS: List[Tuple[str, int]] = [
    ("16K", 16384),
    ("32K", 32768),
    ("64K", 65536),
    ("128K", 131072),
    ("256K", 262144),
]

DOC_STRATEGIES: List[str] = [
    "Auto (Smart Routing)",
    "Hybrid RAG (Fast Q&A)",
    "Book Digest (Cached)",
    "Digest + Hybrid RAG",
    "Direct (Single Pass)",
    "Force Fresh Map-Reduce",
]

PROMPT_MODES = {
    "Custom Question / Query": (
        "Answer the user's question accurately and clearly using the provided documents. "
        "Cite the relevant document names, sections, or page numbers where helpful."
    ),
    "Executive Summary": (
        "Provide a clear, structured executive summary of the provided documents. "
        "Highlight the core objectives, key findings, critical details, and main takeaways."
    ),
    "Critical Feedback & Review": (
        "Act as an expert reviewer. Provide constructive, thorough feedback on the provided "
        "documents: identify strengths, weaknesses, ambiguities, missing information, risks, "
        "and concrete recommendations for improvement."
    ),
    "Deep Analysis on Topic": (
        "Perform an in-depth analysis focused on the user's requested topic across all "
        "provided documents. Synthesize themes, evidence, and implications."
    ),
    "Action Items & Key Risks": (
        "Extract all actionable tasks, deliverables, deadlines, owners (if mentioned), "
        "open questions, and potential risks from the provided documents."
    ),
    "Compare Documents": (
        "Compare and contrast the provided documents. Highlight areas of agreement, "
        "contradictions, differences in scope, and unique details in each document."
    ),
}

BROAD_QUERY_PATTERNS = (
    r"\bsummar(?:ize|y|ies|ising|izing)\b",
    r"\boverview\b",
    r"\bwhole\s+book\b",
    r"\bentire\s+(?:book|document|text)\b",
    r"\bfull\s+(?:book|document)\b",
    r"\ball\s+(?:chapters|sections|parts|names|people|figures|characters|themes)\b",
    r"\blist\s+(?:all\s+)?(?:the\s+)?(?:names|people|figures|key\s+figures|characters|dates|events|chapters)\b",
    r"\bmain\s+(?:themes|takeaways|ideas|points|arguments)\b",
    r"\bkey\s+(?:takeaways|themes|findings|points)\b",
    r"\btimeline\b",
    r"\bchronolog(?:y|ical)\b",
    r"\btable\s+of\s+contents\b",
    r"\bcritique\b",
    r"\bconstructive\s+feedback\b",
)

STOPWORDS: Set[str] = {
    "a", "about", "above", "after", "again", "all", "also", "am", "an", "and",
    "any", "are", "as", "at", "be", "because", "been", "before", "being", "between",
    "both", "but", "by", "can", "could", "did", "do", "does", "doing", "down",
    "during", "each", "few", "for", "from", "further", "give", "had", "has",
    "have", "having", "he", "her", "here", "hers", "highlight", "him", "his",
    "how", "i", "if", "important", "in", "into", "is", "it", "its", "just",
    "key", "list", "me", "more", "most", "my", "no", "nor", "not", "now", "of",
    "off", "on", "once", "only", "or", "other", "our", "out", "over", "own",
    "please", "provide", "same", "she", "should", "so", "some", "such", "summarize",
    "summary", "takeaways", "than", "that", "the", "their", "them", "then", "there",
    "these", "they", "this", "those", "through", "to", "too", "under", "until",
    "up", "very", "was", "we", "were", "what", "when", "where", "which", "while",
    "who", "whom", "why", "will", "with", "would", "you", "your", "document", "documents",
    "book", "tell", "explain", "describe", "say", "says",
}

# Refreshing Palette (Deep Midnight Slate + Electric Cyan + Emerald)
COLORS = {
    "bg": "#0B1220",
    "header_bg": "#0F1D36",
    "surface": "#131F35",
    "card_tab": "#1B2D4B",
    "input_bg": "#080E1A",
    "border": "#2E476E",
    "border_bright": "#38BDF8",
    "primary": "#0284C7",
    "primary_hover": "#0EA5E9",
    "teal": "#0D9488",
    "teal_hover": "#14B8A6",
    "success": "#059669",
    "success_hover": "#10B981",
    "danger": "#DC2626",
    "danger_hover": "#EF4444",
    "btn_sec": "#1D2F4D",
    "btn_sec_hover": "#2A436B",
    "btn_sec_border": "#476996",
    "disabled_bg": "#152033",
    "disabled_border": "#263650",
    "disabled_fg": "#64748B",
    "text": "#FFFFFF",
    "text_soft": "#E2E8F0",
    "muted": "#B8C7DC",
    "cyan": "#38BDF8",
    "cyan_bright": "#00E5FF",
    "emerald_light": "#34D399",
    "user_bg": "#122947",
    "sys_bg": "#2B2107",
    "sys_fg": "#FDE047",
    "error_fg": "#FF6B6B",
    "code_bg": "#101E36",
    "tooltip_bg": "#0B1629",
    "tooltip_card": "#12233E",
    "status_bg": "#0F1A2E",
}


@dataclass
class ReviewEntry:
    """Represents a single completed interactive Q&A, feedback, or expansion turn."""

    entry_number: int
    timestamp: str
    mode: str
    topic: str
    query: str
    response: str
    model: str
    context_limit: int
    documents: List[str] = field(default_factory=list)
    partial: bool = False


# =============================================================================
# Smooth Rounded UI Primitives, Dark Scrolled Text & 4-Second Hover Help
# =============================================================================


def rounded_rect_points(
    x1: float, y1: float, x2: float, y2: float, radius: float, steps: int = 10
) -> List[float]:
    w = max(0.0, x2 - x1)
    h = max(0.0, y2 - y1)
    r = max(0.0, min(radius, w / 2.0, h / 2.0))
    if r <= 0.5:
        return [x1, y1, x2, y1, x2, y2, x1, y2]

    pts: List[float] = []
    corners = [
        (x2 - r, y1 + r, -90.0, 0.0),
        (x2 - r, y2 - r, 0.0, 90.0),
        (x1 + r, y2 - r, 90.0, 180.0),
        (x1 + r, y1 + r, 180.0, 270.0),
    ]
    for cx, cy, start_deg, end_deg in corners:
        for i in range(steps + 1):
            angle = math.radians(start_deg + (end_deg - start_deg) * (i / steps))
            pts.append(cx + r * math.cos(angle))
            pts.append(cy + r * math.sin(angle))
    return pts


def enable_dpi_awareness() -> None:
    """Call before tk.Tk(): per-monitor-v2 awareness on Windows (no-op elsewhere)."""
    if platform.system() != "Windows":
        return
    try:
        ctypes.windll.shcore.SetProcessDpiAwarenessContext(-4)  # type: ignore[attr-defined]
        return
    except Exception:
        LOG.debug("Per-monitor DPI context unavailable", exc_info=True)
    try:
        ctypes.windll.shcore.SetProcessDpiAwareness(1)  # type: ignore[attr-defined]
    except Exception:
        LOG.debug("DPI awareness could not be set", exc_info=True)


def apply_dark_titlebar(root: tk.Tk) -> None:
    """Ask DWM for the immersive dark title bar (Windows 10 1809+)."""
    if platform.system() != "Windows":
        return
    try:
        root.update_idletasks()
        hwnd = ctypes.windll.user32.GetParent(root.winfo_id())  # type: ignore[attr-defined]
        attribute = 20  # DWMWA_USE_IMMERSIVE_DARK_MODE
        value = ctypes.c_int(1)
        ctypes.windll.dwmapi.DwmSetWindowAttribute(  # type: ignore[attr-defined]
            hwnd, attribute, ctypes.byref(value), ctypes.sizeof(value)
        )
    except Exception:
        LOG.debug("Dark title bar not available", exc_info=True)

def make_dark_scrolled_text(
    parent: tk.Widget,
    font: Tuple = ("Segoe UI", 10),
    height: Optional[int] = None,
    state: str = "normal",
    fg: str = COLORS["text_soft"],
    padx: int = 10,
    pady: int = 8,
) -> Tuple[tk.Frame, tk.Text]:
    wrap = tk.Frame(
        parent,
        bg=COLORS["input_bg"],
        highlightthickness=2,
        highlightbackground=COLORS["border"],
    )
    scroll = ttk.Scrollbar(wrap, orient="vertical", style="HC.Vertical.TScrollbar")
    text_kwargs = {
        "font": font,
        "wrap": tk.WORD,
        "state": state,
        "bg": COLORS["input_bg"],
        "fg": fg,
        "insertbackground": COLORS["cyan_bright"],
        "selectbackground": COLORS["primary"],
        "selectforeground": COLORS["text"],
        "padx": padx,
        "pady": pady,
        "bd": 0,
        "highlightthickness": 0,
        "yscrollcommand": scroll.set,
    }
    if height is not None:
        text_kwargs["height"] = height
    txt = tk.Text(wrap, **text_kwargs)
    scroll.config(command=txt.yview)
    txt.pack(side="left", fill="both", expand=True)
    scroll.pack(side="right", fill="y")
    return wrap, txt


class HoverHelpPopup:
    """
    Opens a compact, smooth-rounded info window after hovering over a control for 4 seconds.
    Includes singleton tracking, modal-dialog / focus guards, global dismiss bindings, and
    a 150 ms pointer-bounds watchdog so the popup can never freeze on screen.
    """

    _instances: List["HoverHelpPopup"] = []
    _bound_roots: Set[int] = set()

    def __init__(
        self,
        widgets: List[tk.Widget],
        title: str,
        purpose: str,
        function_desc: str,
        delay_ms: int = HOVER_HELP_DELAY_MS,
    ):
        self.widgets = widgets
        self.title = title
        self.purpose = purpose
        self.function_desc = function_desc
        self.delay_ms = delay_ms

        self._after_id: Optional[str] = None
        self._watchdog_id: Optional[str] = None
        self._popup: Optional[tk.Toplevel] = None
        self._pointer_x = 0
        self._pointer_y = 0

        HoverHelpPopup._instances.append(self)
        self._ensure_root_bindings()

        for w in self.widgets:
            w.bind("<Enter>", self._on_enter, add="+")
            w.bind("<Motion>", self._on_motion, add="+")
            w.bind("<Leave>", self._on_leave, add="+")
            w.bind("<ButtonPress>", self._on_cancel, add="+")
            w.bind("<ButtonRelease>", self._on_cancel, add="+")
            w.bind("<Unmap>", self._on_cancel, add="+")
            w.bind("<Destroy>", self._on_destroy, add="+")

    def _ensure_root_bindings(self) -> None:
        try:
            root = self.widgets[0].winfo_toplevel()
            rid = id(root)
            if rid in HoverHelpPopup._bound_roots:
                return
            HoverHelpPopup._bound_roots.add(rid)
            for seq in ("<ButtonPress>", "<Escape>", "<FocusOut>", "<Unmap>", "<MouseWheel>", "<Button-4>", "<Button-5>"):
                root.bind(seq, lambda _e: HoverHelpPopup.dismiss_all(), add="+")
            root.bind(
                "<Configure>",
                lambda e, r=root: HoverHelpPopup.dismiss_all() if e.widget is r else None,
                add="+",
            )
        except Exception:
            pass

    @classmethod
    def dismiss_all(cls, exclude: Optional["HoverHelpPopup"] = None) -> None:
        """Immediately cancel every pending hover timer and destroy any visible popup."""
        for inst in list(cls._instances):
            if inst is exclude:
                continue
            inst._cancel_and_hide()

    def _is_pointer_over_target(self, root: tk.Misc) -> bool:
        """Verify live screen cursor coordinates remain strictly inside one of self.widgets."""
        try:
            px, py = root.winfo_pointerxy()
            if px < 0 and py < 0:
                return False
            for w in self.widgets:
                if not w.winfo_exists() or not w.winfo_ismapped():
                    continue
                x1 = w.winfo_rootx()
                y1 = w.winfo_rooty()
                x2 = x1 + w.winfo_width()
                y2 = y1 + w.winfo_height()
                if x1 <= px < x2 and y1 <= py < y2:
                    return True
            return False
        except tk.TclError:
            return False

    def _can_display(self) -> Tuple[bool, Optional[tk.Misc]]:
        """Guard against showing while a modal dialog has grab, app is unfocused, or widget is hidden."""
        anchor = self.widgets[0]
        try:
            if not anchor.winfo_exists() or not anchor.winfo_ismapped():
                return False, None
            root = anchor.winfo_toplevel()
            if not root.winfo_exists() or not root.winfo_viewable():
                return False, None
            if root.grab_current() is not None:
                return False, None
            if root.focus_displayof() is None:
                return False, None
            if not self._is_pointer_over_target(root):
                return False, None
            return True, root
        except tk.TclError:
            return False, None

    def _on_enter(self, event) -> None:
        self._pointer_x = event.x_root
        self._pointer_y = event.y_root
        HoverHelpPopup.dismiss_all(exclude=self)
        if self._popup is not None:
            return
        try:
            root = self.widgets[0].winfo_toplevel()
            if root.grab_current() is not None or root.focus_displayof() is None:
                return
        except Exception:
            return
        if self._after_id is None:
            self._after_id = self.widgets[0].after(self.delay_ms, self._show_popup)

    def _on_motion(self, event) -> None:
        self._pointer_x = event.x_root
        self._pointer_y = event.y_root

    def _on_leave(self, _event=None) -> None:
        try:
            root = self.widgets[0].winfo_toplevel()
            if self._is_pointer_over_target(root):
                return
        except Exception:
            pass
        self._cancel_and_hide()

    def _on_cancel(self, _event=None) -> None:
        self._cancel_and_hide()

    def _on_destroy(self, _event=None) -> None:
        self._cancel_and_hide()
        try:
            HoverHelpPopup._instances.remove(self)
        except ValueError:
            pass

    def _cancel_and_hide(self) -> None:
        if self._after_id is not None:
            try:
                self.widgets[0].after_cancel(self._after_id)
            except Exception:
                pass
            self._after_id = None
        if self._watchdog_id is not None:
            try:
                self.widgets[0].after_cancel(self._watchdog_id)
            except Exception:
                pass
            self._watchdog_id = None
        if self._popup is not None:
            try:
                self._popup.destroy()
            except Exception:
                pass
            self._popup = None

    def _poll_watchdog(self) -> None:
        """Runs every 150 ms while visible so modal dialogs, fast exits, or focus loss always dismiss it."""
        self._watchdog_id = None
        if self._popup is None:
            return
        ok, _root = self._can_display()
        if not ok:
            self._cancel_and_hide()
            return
        try:
            self._watchdog_id = self.widgets[0].after(150, self._poll_watchdog)
        except tk.TclError:
            self._cancel_and_hide()

    def _show_popup(self) -> None:
        self._after_id = None
        ok, root = self._can_display()
        if not ok or root is None:
            return

        HoverHelpPopup.dismiss_all(exclude=self)

        popup = tk.Toplevel(root)
        popup.wm_overrideredirect(True)
        popup.attributes("-topmost", True)
        popup.configure(bg=COLORS["tooltip_bg"])
        self._popup = popup

        # Dismiss immediately if the user clicks or moves onto the popup itself
        popup.bind("<ButtonPress>", self._on_cancel, add="+")
        popup.bind("<Enter>", self._on_cancel, add="+")

        outer = tk.Frame(popup, bg=COLORS["tooltip_bg"])
        outer.pack(fill="both", expand=True)

        bg_canvas = tk.Canvas(outer, bg=COLORS["tooltip_bg"], highlightthickness=0, bd=0)
        bg_canvas.place(x=0, y=0, relwidth=1, relheight=1)

        content = tk.Frame(outer, bg=COLORS["tooltip_card"], padx=12, pady=10)
        content.pack(fill="both", expand=True, padx=6, pady=6)

        tk.Frame(content, bg=COLORS["cyan_bright"], height=3).pack(fill="x", pady=(0, 7))
        tk.Label(
            content,
            text=self.title,
            bg=COLORS["tooltip_card"],
            fg=COLORS["cyan_bright"],
            font=("Segoe UI", 10, "bold"),
            anchor="w",
            justify="left",
            wraplength=310,
        ).pack(fill="x", pady=(0, 6))

        tk.Label(
            content,
            text="What It Is For:",
            bg=COLORS["tooltip_card"],
            fg=COLORS["cyan"],
            font=("Segoe UI", 8, "bold"),
            anchor="w",
        ).pack(fill="x")
        tk.Label(
            content,
            text=self.purpose,
            bg=COLORS["tooltip_card"],
            fg=COLORS["text"],
            font=("Segoe UI", 9),
            anchor="w",
            justify="left",
            wraplength=310,
        ).pack(fill="x", pady=(1, 6))

        tk.Label(
            content,
            text="Function:",
            bg=COLORS["tooltip_card"],
            fg=COLORS["cyan"],
            font=("Segoe UI", 8, "bold"),
            anchor="w",
        ).pack(fill="x")
        tk.Label(
            content,
            text=self.function_desc,
            bg=COLORS["tooltip_card"],
            fg=COLORS["text_soft"],
            font=("Segoe UI", 9),
            anchor="w",
            justify="left",
            wraplength=310,
        ).pack(fill="x", pady=(1, 2))

        popup.update_idletasks()
        w = popup.winfo_reqwidth()
        h = popup.winfo_reqheight()

        pts = rounded_rect_points(2, 2, w - 2, h - 2, radius=12)
        bg_canvas.create_polygon(
            pts, fill=COLORS["tooltip_card"], outline=COLORS["cyan_bright"], width=2
        )
        tk.Misc.lower(bg_canvas)

        # Position cleanly away from the live pointer so it never overlaps the cursor
        px, py = root.winfo_pointerxy()
        screen_w = root.winfo_screenwidth()
        screen_h = root.winfo_screenheight()
        x = px + 18
        y = py + 22
        if x + w + 12 > screen_w:
            x = max(12, px - w - 18)
        if y + h + 12 > screen_h:
            y = max(12, py - h - 22)
        popup.geometry(f"{w}x{h}+{int(x)}+{int(y)}")

        # Start watchdog polling while popup is open
        self._watchdog_id = self.widgets[0].after(150, self._poll_watchdog)


_APP_ROOT: Optional[tk.Misc] = None


def _with_parent(kwargs: Dict[str, object]) -> Dict[str, object]:
    if _APP_ROOT is not None:
        kwargs.setdefault("parent", _APP_ROOT)
    return kwargs


def mb_info(title: str, message: str, **kwargs):
    return messagebox.showinfo(title, message, **_with_parent(kwargs))


def mb_warn(title: str, message: str, **kwargs):
    return messagebox.showwarning(title, message, **_with_parent(kwargs))


def mb_error(title: str, message: str, **kwargs):
    return messagebox.showerror(title, message, **_with_parent(kwargs))


def mb_ask(title: str, message: str, **kwargs) -> bool:
    return bool(messagebox.askyesno(title, message, **_with_parent(kwargs)))


def fd_open_files(**kwargs):
    return filedialog.askopenfilenames(**_with_parent(kwargs))


def fd_open_file(**kwargs):
    return filedialog.askopenfilename(**_with_parent(kwargs))


def fd_save_file(**kwargs):
    return filedialog.asksaveasfilename(**_with_parent(kwargs))


def fd_directory(**kwargs):
    return filedialog.askdirectory(**_with_parent(kwargs))


class RoundedButton(tk.Canvas):
    """Smooth pill/rounded-corner button with hover, press, disabled and focus states."""

    def __init__(
        self,
        parent: tk.Widget,
        text: str,
        command: Optional[Callable[[], None]] = None,
        bg_color: str = COLORS["btn_sec"],
        hover_color: str = COLORS["btn_sec_hover"],
        fg_color: str = COLORS["text"],
        border_color: str = COLORS["btn_sec_border"],
        radius: int = 10,
        height: int = 34,
        width: Optional[int] = None,
        font: Tuple = ("Segoe UI", 9, "bold"),
        state: str = "normal",
        padx: int = 14,
    ):
        parent_bg = parent.cget("bg")
        self._text = text
        self._command = command
        self._bg_color = bg_color
        self._hover_color = hover_color
        self._fg_color = fg_color
        self._border_color = border_color
        self._radius = radius
        self._font = font
        self._state = state
        self._hovered = False
        self._pressed = False
        self._focused = False

        calc_width = width if width is not None else max(62, int(len(text) * 7.6) + padx * 2)

        super().__init__(
            parent,
            width=calc_width,
            height=height,
            bg=parent_bg,
            highlightthickness=0,
            bd=0,
            takefocus=1 if state == "normal" else 0,
            cursor="hand2" if state == "normal" else "arrow",
        )

        self.bind("<Configure>", lambda _e: self._redraw())
        self.bind("<Enter>", self._on_enter)
        self.bind("<Leave>", self._on_leave)
        self.bind("<ButtonPress-1>", self._on_press)
        self.bind("<ButtonRelease-1>", self._on_release)
        self.bind("<FocusIn>", self._on_focus_in)
        self.bind("<FocusOut>", self._on_focus_out)
        self.bind("<Return>", self._on_key_activate)
        self.bind("<space>", self._on_key_activate)
        self._redraw()

    def _redraw(self) -> None:
        self.delete("all")
        w = self.winfo_width()
        h = self.winfo_height()
        if w < 4:
            w = int(self["width"])
        if h < 4:
            h = int(self["height"])

        if self._state == "disabled":
            fill = COLORS["disabled_bg"]
            outline = COLORS["disabled_border"]
            text_fg = COLORS["disabled_fg"]
        elif self._pressed:
            fill = self._bg_color
            outline = COLORS["cyan_bright"]
            text_fg = self._fg_color
        elif self._hovered or self._focused:
            fill = self._hover_color if self._hovered else self._bg_color
            outline = COLORS["cyan_bright"]
            text_fg = self._fg_color
        else:
            fill = self._bg_color
            outline = self._border_color
            text_fg = self._fg_color

        pts = rounded_rect_points(1.5, 1.5, w - 1.5, h - 1.5, radius=self._radius)
        self.create_polygon(
            pts, fill=fill, outline=outline, width=2.2 if self._focused else 1.6
        )
        self.create_text(w / 2.0, h / 2.0, text=self._text, fill=text_fg, font=self._font)

    def _on_enter(self, _event=None) -> None:
        if self._state == "normal":
            self._hovered = True
            self._redraw()

    def _on_leave(self, _event=None) -> None:
        self._hovered = False
        self._pressed = False
        self._redraw()

    def _on_focus_in(self, _event=None) -> None:
        self._focused = True
        self._redraw()

    def _on_focus_out(self, _event=None) -> None:
        self._focused = False
        self._redraw()

    def _on_press(self, _event=None) -> None:
        HoverHelpPopup.dismiss_all()
        try:
            self.focus_set()
        except tk.TclError:
            pass
        if self._state == "normal":
            self._pressed = True
            self._redraw()

    def _on_release(self, event) -> None:
        was_pressed = self._pressed
        self._pressed = False
        self._redraw()
        if was_pressed and self._state == "normal" and self._command is not None:
            if 0 <= event.x <= self.winfo_width() and 0 <= event.y <= self.winfo_height():
                HoverHelpPopup.dismiss_all()
                self._command()

    def _on_key_activate(self, _event=None):
        if self._state == "normal" and self._command is not None:
            HoverHelpPopup.dismiss_all()
            self._command()
        return "break"

    def invoke(self) -> None:
        """Activate the button programmatically (also used by keyboard bindings)."""
        if self._state == "normal" and self._command is not None:
            self._command()

    def configure(self, cnf=None, **kw):
        if "state" in kw:
            self._state = kw.pop("state")
            self._hovered = False
            self._pressed = False
            super().configure(
                takefocus=1 if self._state == "normal" else 0,
                cursor="hand2" if self._state == "normal" else "arrow",
            )
        if "text" in kw:
            self._text = kw.pop("text")
        if "bg_color" in kw:
            self._bg_color = kw.pop("bg_color")
        if "hover_color" in kw:
            self._hover_color = kw.pop("hover_color")
        if "fg_color" in kw:
            self._fg_color = kw.pop("fg_color")
        if "border_color" in kw:
            self._border_color = kw.pop("border_color")
        if kw or cnf:
            super().configure(cnf, **kw)
        self._redraw()

    config = configure

class ScrollablePanel(tk.Frame):
    """Vertical scrolling container with safe global mouse-wheel routing."""

    _panels: List["ScrollablePanel"] = []
    _bound_roots: Set[int] = set()

    def __init__(self, parent: tk.Widget, width: int = 400, bg: str = COLORS["bg"]):
        super().__init__(parent, bg=bg, width=width)
        self._canvas = tk.Canvas(self, bg=bg, highlightthickness=0, bd=0)
        self._scrollbar = ttk.Scrollbar(
            self, orient="vertical", style="HC.Vertical.TScrollbar", command=self._canvas.yview
        )
        self._canvas.configure(yscrollcommand=self._scrollbar.set)
        self._canvas.pack(side="left", fill="both", expand=True)
        self._scrollbar.pack(side="right", fill="y")

        self.inner = tk.Frame(self._canvas, bg=bg)
        self._window = self._canvas.create_window((0, 0), window=self.inner, anchor="nw")
        self.inner.bind("<Configure>", self._on_inner_configure)
        self._canvas.bind("<Configure>", self._on_canvas_configure)
        self.bind("<Destroy>", self._on_destroy, add="+")

        ScrollablePanel._panels.append(self)
        self._ensure_root_wheel_binding()

    def _ensure_root_wheel_binding(self) -> None:
        try:
            root = self.winfo_toplevel()
            rid = id(root)
            if rid in ScrollablePanel._bound_roots:
                return
            ScrollablePanel._bound_roots.add(rid)
            root.bind_all("<MouseWheel>", ScrollablePanel._dispatch_wheel, add="+")
            root.bind_all("<Button-4>", ScrollablePanel._dispatch_wheel, add="+")
            root.bind_all("<Button-5>", ScrollablePanel._dispatch_wheel, add="+")
        except Exception:
            pass

    def _on_destroy(self, _event=None) -> None:
        try:
            ScrollablePanel._panels.remove(self)
        except ValueError:
            pass

    def _on_inner_configure(self, _event=None) -> None:
        self._canvas.configure(scrollregion=self._canvas.bbox("all"))

    def _on_canvas_configure(self, event) -> None:
        self._canvas.itemconfigure(self._window, width=event.width)

    def _can_scroll(self) -> bool:
        try:
            if not self.winfo_exists() or not self.winfo_ismapped():
                return False
            lo, hi = self._canvas.yview()
            return (hi - lo) < 0.999
        except tk.TclError:
            return False

    @classmethod
    def _dispatch_wheel(cls, event) -> None:
        widget = getattr(event, "widget", None)
        if widget is None:
            return
        try:
            root = widget.winfo_toplevel()
            under = root.winfo_containing(event.x_root, event.y_root) or widget
        except Exception:
            under = widget

        # Let native scrollable widgets (Text, Listbox, Treeview) consume wheel when they overflow
        cur = under
        panel_hit: Optional["ScrollablePanel"] = None
        while cur is not None:
            if isinstance(cur, (tk.Text, tk.Listbox, ttk.Treeview)):
                try:
                    lo, hi = cur.yview()
                    if (hi - lo) < 0.999:
                        return
                except Exception:
                    return
            if isinstance(cur, ScrollablePanel):
                panel_hit = cur
                break
            cur = getattr(cur, "master", None)

        if panel_hit is None or not panel_hit._can_scroll():
            return

        if getattr(event, "num", None) == 4:
            steps = -2
        elif getattr(event, "num", None) == 5:
            steps = 2
        else:
            delta = getattr(event, "delta", 0)
            if delta == 0:
                return
            steps = -2 if delta > 0 else 2
        try:
            panel_hit._canvas.yview_scroll(steps, "units")
        except tk.TclError:
            pass


class RoundedCard(tk.Frame):
    """Smooth rounded container card with an elevated tab header bar."""

    def __init__(
        self,
        parent: tk.Widget,
        title: str,
        badge_text: str = "",
        radius: int = 14,
        border_color: str = COLORS["border"],
    ):
        parent_bg = parent.cget("bg")
        super().__init__(parent, bg=parent_bg, highlightthickness=0, bd=0)

        self._radius = radius
        self._border_color = border_color

        self._bg_canvas = tk.Canvas(self, bg=parent_bg, highlightthickness=0, bd=0)
        self._bg_canvas.place(x=0, y=0, relwidth=1, relheight=1)

        self.tab_bar = tk.Frame(self, bg=COLORS["card_tab"], padx=10, pady=4)
        self.tab_bar.pack(fill="x", padx=9, pady=(8, 3))

        self.tab_accent = tk.Frame(self.tab_bar, bg=COLORS["cyan_bright"], width=4, height=15)
        self.tab_accent.pack(side="left", padx=(0, 8), fill="y")

        self.title_lbl = tk.Label(
            self.tab_bar,
            text=title,
            bg=COLORS["card_tab"],
            fg=COLORS["text"],
            font=("Segoe UI", 10, "bold"),
        )
        self.title_lbl.pack(side="left")

        self.badge_lbl = None
        if badge_text:
            self.badge_lbl = tk.Label(
                self.tab_bar,
                text=badge_text,
                bg=COLORS["card_tab"],
                fg=COLORS["cyan"],
                font=("Segoe UI", 8, "bold"),
            )
            self.badge_lbl.pack(side="right")

        self.body = tk.Frame(self, bg=COLORS["surface"])
        self.body.pack(fill="both", expand=True, padx=10, pady=(3, 9))

        self.bind("<Configure>", self._redraw)

    def tab_hover_widgets(self) -> List[tk.Widget]:
        widgets: List[tk.Widget] = [self.tab_bar, self.tab_accent, self.title_lbl]
        if self.badge_lbl is not None:
            widgets.append(self.badge_lbl)
        return widgets

    def _redraw(self, _event=None) -> None:
        w = self.winfo_width()
        h = self.winfo_height()
        if w < 10 or h < 10:
            return
        self._bg_canvas.delete("all")
        pts = rounded_rect_points(1.5, 1.5, w - 1.5, h - 1.5, radius=self._radius)
        self._bg_canvas.create_polygon(
            pts, fill=COLORS["surface"], outline=self._border_color, width=1.6
        )
        tk.Misc.lower(self._bg_canvas)


# =============================================================================
# Model Profile, Ollama Inspection & Embedding Helpers
# =============================================================================


def normalize_ollama_model_name(model: str) -> str:
    model = model.strip()
    if model.lower().startswith("ollama/"):
        return model[7:].strip()
    return model


def is_model_in_installed_list(model_key: str, installed: List[str]) -> bool:
    clean = normalize_ollama_model_name(model_key).lower()
    lower_installed = {m.lower() for m in installed}
    if clean in lower_installed:
        return True
    if ":" not in clean and f"{clean}:latest" in lower_installed:
        return True
    return False


def detect_installed_embed_model(installed: List[str]) -> Optional[str]:
    """Select the best locally installed Ollama embedding model, if any."""
    if not installed:
        return None
    for pat in PREFERRED_EMBED_PATTERNS:
        for name in installed:
            if pat in name.lower():
                return name
    return None


def get_model_profile(model_name: str) -> Dict[str, object]:
    clean = normalize_ollama_model_name(model_name).lower()
    if clean in MODEL_PROFILES:
        return dict(MODEL_PROFILES[clean])
    base = clean.split(":")[0]
    if base == "qwen4":
        return dict(MODEL_PROFILES["qwen4"])
    if (
        clean.startswith("gemma4:12b")
        or clean.startswith("gemma4:26b")
        or clean.startswith("gemma4:31b")
    ):
        return {
            "default_ctx": 65536,
            "max_ctx": 262144,
            "notes": f"{model_name} — 64K practical default, up to 256K native context",
        }
    if base == "gemma4":
        return {
            "default_ctx": 32768,
            "max_ctx": 131072,
            "notes": f"{model_name} — 32K default, up to 128K native context",
        }
    if "nemotron" in clean:
        return {
            "default_ctx": 65536,
            "max_ctx": 262144,
            "notes": f"{model_name} — Long-context model",
        }
    return {
        "default_ctx": 32768,
        "max_ctx": 131072,
        "notes": f"{model_name} — 32K default context",
    }


def fetch_ollama_tags(base_url: str = DEFAULT_OLLAMA_URL) -> List[Dict[str, object]]:
    """Return installed models with their content digests."""
    url = base_url.rstrip("/") + "/api/tags"
    req = urllib.request.Request(url, method="GET")
    with http_open(req, 5) as resp:
        data = json.loads(resp.read().decode("utf-8"))
    tags: List[Dict[str, object]] = []
    for entry in data.get("models") or []:
        if not isinstance(entry, dict) or not entry.get("name"):
            continue
        tags.append(
            {"name": str(entry["name"]), "digest": str(entry.get("digest") or "")}
        )
    return tags


def fetch_local_ollama_models(base_url: str = DEFAULT_OLLAMA_URL) -> List[str]:
    return [str(tag["name"]) for tag in fetch_ollama_tags(base_url)]


def parse_ollama_thinking_meta(
    capabilities: object, thinking_obj: object
) -> Dict[str, object]:
    """
    Parse Ollama /api/show thinking metadata (supports both top-level `thinking`
    object with boolean/named levels and legacy `capabilities` list).
    """
    cap_set = {str(c).lower() for c in capabilities} if isinstance(capabilities, list) else set()
    if isinstance(thinking_obj, dict):
        values = thinking_obj.get("values")
        default_val = thinking_obj.get("default")
        if isinstance(values, list) and values:
            str_levels = [str(v) for v in values if isinstance(v, str) and v.strip()]
            bool_vals = [v for v in values if isinstance(v, bool)]
            if str_levels:
                enable_val: object = (
                    default_val
                    if isinstance(default_val, str) and default_val in str_levels
                    else ("medium" if "medium" in str_levels else str_levels[0])
                )
                disable_val: object = False if False in bool_vals else str_levels[0]
                return {
                    "supported": True,
                    "values": values,
                    "default": default_val,
                    "enable_value": enable_val,
                    "disable_value": disable_val,
                }
            if True in bool_vals:
                return {
                    "supported": True,
                    "values": values,
                    "default": default_val,
                    "enable_value": True,
                    "disable_value": False,
                }
            # Explicit values: [false] -> model does not support thinking
            return {
                "supported": False,
                "values": values,
                "default": default_val,
                "enable_value": None,
                "disable_value": None,
            }

    if "thinking" in cap_set:
        return {
            "supported": True,
            "values": [False, True],
            "default": False,
            "enable_value": True,
            "disable_value": False,
        }
    return {
        "supported": False,
        "values": [],
        "default": None,
        "enable_value": None,
        "disable_value": None,
    }


def fetch_ollama_model_info(
    model_name: str, base_url: str = DEFAULT_OLLAMA_URL
) -> Dict[str, Optional[object]]:
    url = base_url.rstrip("/") + "/api/show"
    payload = json.dumps({"model": normalize_ollama_model_name(model_name)}).encode("utf-8")
    req = urllib.request.Request(
        url, data=payload, headers={"Content-Type": "application/json"}, method="POST"
    )
    with http_open(req, 5) as resp:
        data = json.loads(resp.read().decode("utf-8"))

    native_ctx: Optional[int] = None
    model_info = data.get("model_info") or {}
    if isinstance(model_info, dict):
        for key, val in model_info.items():
            if key.endswith(".context_length") and isinstance(val, int) and val > 0:
                native_ctx = val
                break

    param_num_ctx: Optional[int] = None
    params_str = data.get("parameters") or ""
    if isinstance(params_str, str):
        m = re.search(r"num_ctx\s+(\d+)", params_str)
        if m:
            param_num_ctx = int(m.group(1))

    details = data.get("details") or {}
    capabilities = data.get("capabilities")
    thinking_meta = parse_ollama_thinking_meta(capabilities, data.get("thinking"))
    return {
        "native_ctx": native_ctx,
        "param_num_ctx": param_num_ctx,
        "parameter_size": details.get("parameter_size"),
        "quantization": details.get("quantization_level"),
        "family": details.get("family"),
        "capabilities": capabilities if isinstance(capabilities, list) else [],
        "thinking_meta": thinking_meta,
    }


def ollama_embed_texts(
    texts: List[str],
    embed_model: str,
    base_url: str = DEFAULT_OLLAMA_URL,
    batch_size: int = 24,
    cancel_event: Optional[threading.Event] = None,
    on_progress: Optional[Callable[[int, int], None]] = None,
    timeout_sec: int = 120,
) -> List[List[float]]:
    """
    Generate L2-normalized embeddings via Ollama's POST /api/embed endpoint.
    Automatically batches passages so large books embed rapidly.
    """
    url = base_url.rstrip("/") + "/api/embed"
    clean_model = normalize_ollama_model_name(embed_model)
    total = len(texts)
    all_vecs: List[List[float]] = []

    for start in range(0, total, batch_size):
        if cancel_event is not None and cancel_event.is_set():
            break
        batch = texts[start : start + batch_size]
        payload = json.dumps({"model": clean_model, "input": batch}).encode("utf-8")
        req = urllib.request.Request(
            url, data=payload, headers={"Content-Type": "application/json"}, method="POST"
        )
        with http_open(req, timeout_sec) as resp:
            data = json.loads(resp.read().decode("utf-8"))
        vecs = data.get("embeddings")
        if not vecs or len(vecs) != len(batch):
            raise RuntimeError(f"Unexpected /api/embed response from '{clean_model}'.")
        # L2 normalize for fast dot-product cosine similarity & compact storage
        for v in vecs:
            norm = math.sqrt(sum(x * x for x in v)) or 1.0
            all_vecs.append([round(x / norm, 5) for x in v])
        if on_progress is not None:
            on_progress(min(start + len(batch), total), total)

    if HAS_NUMPY and _np is not None and all_vecs:
        return _np.asarray(all_vecs, dtype=_np.float32)
    return all_vecs


# =============================================================================
# Index-Once Disk Cache (.bookcache.json) + Hybrid RAG (Semantic + BM25)
# =============================================================================


def split_document_into_chunks(
    text: str,
    max_chunk_chars: int = DIGEST_SECTION_CHARS,
    overlap_chars: int = 1000,
    inject_marker: bool = True,
) -> List[str]:
    """Split on paragraph/line boundaries with a bounded character overlap.

    `inject_marker` adds the "[...continued...]" prefix used for digest
    sections; RAG passages disable it so quoted text stays verbatim.
    """
    text = text.strip()
    if not text:
        return []
    if len(text) <= max_chunk_chars:
        return [text]

    overlap_chars = max(0, min(overlap_chars, max_chunk_chars // 3))
    paragraphs = re.split(r"\n{2,}", text)
    chunks: List[str] = []
    current_parts: List[str] = []
    current_len = 0

    def _flush(buffer: List[str]) -> None:
        if buffer:
            chunks.append("\n\n".join(buffer))

    for para in paragraphs:
        para = para.strip()
        if not para:
            continue

        if len(para) > max_chunk_chars:
            _flush(current_parts)
            current_parts = []
            current_len = 0
            lines = para.splitlines()
            if len(lines) > 1:
                line_buf: List[str] = []
                line_len = 0
                for line in lines:
                    if line_len + len(line) + 1 > max_chunk_chars and line_buf:
                        chunks.append("\n".join(line_buf))
                        carry: List[str] = []
                        carry_len = 0
                        for previous in reversed(line_buf):
                            if carry_len + len(previous) + 1 > overlap_chars:
                                break
                            carry.insert(0, previous)
                            carry_len += len(previous) + 1
                        line_buf = carry
                        line_len = carry_len
                    line_buf.append(line)
                    line_len += len(line) + 1
                _flush(line_buf)
            else:
                step = max(800, max_chunk_chars - overlap_chars)
                for start in range(0, len(para), step):
                    chunks.append(para[start : start + max_chunk_chars])
            continue

        if current_len + len(para) + 2 > max_chunk_chars and current_parts:
            finished = "\n\n".join(current_parts)
            chunks.append(finished)
            tail = finished[-overlap_chars:].lstrip() if overlap_chars else ""
            if tail and inject_marker:
                current_parts = [f"[...continued...]\n{tail}", para]
            elif tail:
                current_parts = [tail, para]
            else:
                current_parts = [para]
            current_len = sum(len(part) + 2 for part in current_parts)
        else:
            current_parts.append(para)
            current_len += len(para) + 2

    _flush(current_parts)
    return chunks

def build_rag_passages(doc_text: str) -> List[Dict[str, object]]:
    """
    Split a document bundle into ~600-token overlapping passages while preserving
    source document names and PDF page anchors when present.
    """
    raw_chunks = split_document_into_chunks(
        doc_text,
        max_chunk_chars=PASSAGE_CHARS,
        overlap_chars=PASSAGE_OVERLAP,
        inject_marker=False,
    )
    passages: List[Dict[str, object]] = []
    cur_doc = "Document"
    cur_page = ""

    doc_re = re.compile(r"^===\s*DOCUMENT\s+\d+:\s*(.+?)\s*===$", re.MULTILINE)
    page_re = re.compile(r"^---\s*Page\s+(\d+)(?:\s*\[OCR\])?\s*---$", re.MULTILINE)

    for idx, chunk in enumerate(raw_chunks, start=1):
        d_matches = doc_re.findall(chunk)
        if d_matches:
            cur_doc = d_matches[-1].strip()
        p_matches = page_re.findall(chunk)
        if p_matches:
            first_p, last_p = p_matches[0], p_matches[-1]
            page_label = f"p.{first_p}" if first_p == last_p else f"pp.{first_p}-{last_p}"
            cur_page = last_p
        elif cur_page:
            page_label = f"~p.{cur_page}"
        else:
            page_label = ""

        loc = f"{cur_doc} ({page_label})" if page_label else cur_doc
        passages.append(
            {
                "id": idx,
                "location": loc,
                "text": chunk,
            }
        )
    return passages


_FILE_KEY_CACHE: Dict[Tuple[str, int, int], str] = {}


def compute_file_key(path: str) -> str:
    """
    Portable, path- and mtime-independent file identity:
    lowercased filename + byte size + first & last 256 KB content hash.
    Survives downloads, copies, and folder moves while catching any real edit.
    """
    try:
        stat = os.stat(path)
    except OSError:
        return "missing"
    # mtime is kept ONLY in the RAM memoization key so edits invalidate memory lookup
    cache_key = (os.path.abspath(path), stat.st_size, int(stat.st_mtime))
    cached = _FILE_KEY_CACHE.get(cache_key)
    if cached is not None:
        return cached
    hasher = hashlib.sha256()
    hasher.update(os.path.basename(path).lower().encode("utf-8"))
    hasher.update(b"|%d|" % (stat.st_size,))
    try:
        with open(path, "rb") as handle:
            hasher.update(handle.read(262144))
            if stat.st_size > 262144:
                handle.seek(max(0, stat.st_size - 262144))
                hasher.update(handle.read(262144))
    except OSError:
        pass
    key = hasher.hexdigest()[:24]
    if len(_FILE_KEY_CACHE) > 64:
        _FILE_KEY_CACHE.clear()
    _FILE_KEY_CACHE[cache_key] = key
    return key


def compute_files_fingerprint(file_paths: Tuple[str, ...]) -> str:
    """Bundle identity from portable per-file keys (selection order kept)."""
    records = [compute_file_key(path) for path in file_paths]
    return hashlib.sha256("\n".join(records).encode("utf-8")).hexdigest()[:24]


def _atomic_write_bytes(path: str, data: bytes) -> None:
    """Write bytes atomically (temp file in the target folder + os.replace)."""
    folder = os.path.dirname(path) or "."
    os.makedirs(folder, exist_ok=True)
    fd, tmp_path = tempfile.mkstemp(prefix=".dp_tmp_", dir=folder)
    try:
        with os.fdopen(fd, "wb") as handle:
            handle.write(data)
            handle.flush()
            os.fsync(handle.fileno())
        os.replace(tmp_path, path)
    finally:
        if os.path.exists(tmp_path):
            try:
                os.remove(tmp_path)
            except OSError:
                pass


def _atomic_write_text(path: str, text: str) -> None:
    _atomic_write_bytes(path, text.encode("utf-8"))


_TESSERACT_ENGINE_TAGS: Dict[str, str] = {}
_TESSERACT_LOCK = threading.Lock()


def _tesseract_engine_tag(tesseract_cmd: str = "") -> str:
    """Version tag keyed by executable path so changing tesseract.exe updates immediately."""
    cleaned = tesseract_cmd.strip().strip('"') or detect_default_tesseract_path()
    key = os.path.normcase(os.path.abspath(cleaned)) if os.path.isfile(cleaned) else cleaned
    with _TESSERACT_LOCK:
        cached = _TESSERACT_ENGINE_TAGS.get(key)
        if cached is not None:
            return cached
        tag = "tesseract unknown"
        if HAS_PYTESSERACT and pytesseract is not None:
            prev_cmd = getattr(pytesseract.pytesseract, "tesseract_cmd", None)
            try:
                if cleaned:
                    pytesseract.pytesseract.tesseract_cmd = cleaned
                tag = "tesseract " + str(pytesseract.get_tesseract_version())
            except Exception:
                tag = "tesseract unknown"
            finally:
                if prev_cmd and not tesseract_cmd:
                    pytesseract.pytesseract.tesseract_cmd = prev_cmd
        _TESSERACT_ENGINE_TAGS[key] = tag
        return tag


def get_text_cache_paths(source_path: str) -> Tuple[str, str]:
    """Return (text_path, meta_path) using full filename to prevent Book.pdf vs Book.txt collisions."""
    abs_path = os.path.abspath(os.path.normpath(source_path))
    folder = os.path.dirname(abs_path) or os.getcwd()
    base = os.path.join(folder, os.path.basename(abs_path))
    return base + TEXT_SUFFIX, base + TEXT_META_SUFFIX


def _legacy_text_cache_paths(source_path: str) -> Tuple[str, str]:
    abs_path = os.path.abspath(os.path.normpath(source_path))
    folder = os.path.dirname(abs_path) or os.getcwd()
    stem = os.path.splitext(os.path.basename(abs_path))[0]
    base = os.path.join(folder, stem)
    return base + TEXT_SUFFIX, base + TEXT_META_SUFFIX


def get_page_cache_path(source_path: str) -> str:
    abs_path = os.path.abspath(os.path.normpath(source_path))
    folder = os.path.dirname(abs_path) or os.getcwd()
    return os.path.join(folder, os.path.basename(abs_path) + PAGE_CACHE_SUFFIX)


def _legacy_page_cache_path(source_path: str) -> str:
    abs_path = os.path.abspath(os.path.normpath(source_path))
    folder = os.path.dirname(abs_path) or os.getcwd()
    stem = os.path.splitext(os.path.basename(abs_path))[0]
    return os.path.join(folder, stem + PAGE_CACHE_SUFFIX)


def load_text_cache_meta(source_path: str) -> Optional[Dict[str, object]]:
    """Read and validate the text-cache metadata without loading the text."""
    file_key = compute_file_key(source_path)
    for txt_path, meta_path in (get_text_cache_paths(source_path), _legacy_text_cache_paths(source_path)):
        if not (os.path.isfile(txt_path) and os.path.isfile(meta_path)):
            continue
        try:
            with open(meta_path, "r", encoding="utf-8") as handle:
                meta = json.load(handle)
        except Exception as exc:
            LOG.warning("Unreadable text cache for %s: %s", os.path.basename(source_path), exc)
            continue
        if not isinstance(meta, dict) or meta.get("schema") != TEXT_CACHE_SCHEMA:
            continue
        if meta.get("key") != file_key:
            continue
        meta["_txt_path"] = txt_path
        return meta
    return None


def load_text_cache(source_path: str) -> Optional[Dict[str, object]]:
    """Return {"text": str, "meta": dict} when the cache matches the file."""
    meta = load_text_cache_meta(source_path)
    if meta is None:
        return None
    txt_path = str(meta.get("_txt_path") or get_text_cache_paths(source_path)[0])
    try:
        with open(txt_path, "r", encoding="utf-8") as handle:
            text = handle.read()
    except Exception as exc:
        LOG.warning("Could not read cached text for %s: %s", os.path.basename(source_path), exc)
        return None
    return {"text": text, "meta": meta}


def save_text_cache(source_path: str, text: str, stats: Dict[str, object]) -> None:
    """Persist extracted text plus its provenance next to the source document."""
    txt_path, meta_path = get_text_cache_paths(source_path)
    meta = {
        "schema": TEXT_CACHE_SCHEMA,
        "key": compute_file_key(source_path),
        "chars": len(text),
        "pages": int(stats.get("pages", 0) or 0),
        "ocr_pages": int(stats.get("ocr_pages", 0) or 0),
        "seconds": round(float(stats.get("seconds", 0.0) or 0.0), 2),
        "dpi": int(stats.get("dpi", 0) or 0),
        "lang": str(stats.get("lang", "") or ""),
        "engine": str(stats.get("engine", "") or ""),
        "created": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
    }
    try:
        _atomic_write_text(txt_path, text)
        _atomic_write_text(meta_path, json.dumps(meta, ensure_ascii=False))
    except Exception as exc:
        LOG.warning("Could not save text cache for %s: %s", os.path.basename(source_path), exc)


def count_paused_ocr_pages(source_path: str) -> int:
    """Return number of valid cached OCR pages waiting to resume for a PDF, else 0."""
    if not source_path.lower().endswith(".pdf"):
        return 0
    file_key = compute_file_key(source_path)
    for path in (get_page_cache_path(source_path), _legacy_page_cache_path(source_path)):
        if not os.path.isfile(path):
            continue
        pages: Set[int] = set()
        key_ok = False
        try:
            with open(path, "r", encoding="utf-8") as handle:
                for raw in handle:
                    raw = raw.strip()
                    if not raw:
                        continue
                    try:
                        rec = json.loads(raw)
                    except json.JSONDecodeError:
                        continue
                    if not isinstance(rec, dict):
                        continue
                    meta = rec.get("meta")
                    if isinstance(meta, dict):
                        if meta.get("key") != file_key:
                            return 0
                        key_ok = True
                        continue
                    if key_ok and isinstance(rec.get("page"), int):
                        pages.add(int(rec["page"]))
        except Exception:
            return 0
        if key_ok and pages:
            return len(pages)
    return 0


def text_cache_summary(file_paths: Tuple[str, ...]) -> Dict[str, object]:
    """
    Summarize saved text / paused OCR status across selected files.
    Plain text files (.txt/.md/.csv/.log) never need a .booktext cache and are
    reported cleanly as plain-text direct inputs.
    """
    cacheable = [p for p in file_paths if os.path.splitext(p)[1].lower() in (".pdf", ".docx", ".epub", ".djvu", ".djv")]
    if not cacheable:
        return {"kind": "plain_only", "pages": 0, "ocr_pages": 0, "seconds": 0.0, "paused_ocr": 0}

    pages = 0
    ocr_pages = 0
    seconds = 0.0
    saved_count = 0
    paused_ocr = 0
    for path in cacheable:
        meta = load_text_cache_meta(path)
        if meta is not None:
            saved_count += 1
            pages += int(meta.get("pages", 0) or 0)
            ocr_pages += int(meta.get("ocr_pages", 0) or 0)
            seconds += float(meta.get("seconds", 0.0) or 0.0)
        else:
            paused_ocr += count_paused_ocr_pages(path)

    if saved_count == len(cacheable):
        kind = "saved"
    elif paused_ocr > 0:
        kind = "paused_ocr"
    elif saved_count > 0:
        kind = "partial"
    else:
        kind = "none"
    return {
        "kind": kind,
        "saved": saved_count,
        "total": len(cacheable),
        "pages": pages,
        "ocr_pages": ocr_pages,
        "seconds": seconds,
        "paused_ocr": paused_ocr,
    }


class PageCache:
    """
    Thread-safe append-only per-page OCR cache: a stopped job resumes at the
    next unfinished page. If settings (DPI, language, split_spreads, engine,
    or file key) change, the stale file is cleanly removed and fresh caching
    begins immediately (never self-poisoning).
    """

    def __init__(
        self,
        source_path: str,
        dpi: int,
        lang: str,
        split_spreads: bool = True,
        tesseract_cmd: str = "",
    ):
        self.path = get_page_cache_path(source_path)
        self.key = compute_file_key(source_path)
        self.dpi = int(dpi)
        self.lang = str(lang)
        self.split_spreads = bool(split_spreads)
        self.engine = _tesseract_engine_tag(tesseract_cmd)
        self.render = "gray"
        self.pages: Dict[int, Tuple[str, str]] = {}
        self._handle = None
        self._pending = 0
        self._lock = threading.Lock()
        self._load()

    def _meta(self) -> Dict[str, object]:
        return {
            "key": self.key,
            "dpi": self.dpi,
            "lang": self.lang,
            "split_spreads": self.split_spreads,
            "engine": self.engine,
            "render": self.render,
        }

    def _discard_stale_file(self) -> None:
        self.pages.clear()
        if os.path.isfile(self.path):
            try:
                os.remove(self.path)
            except OSError as exc:
                LOG.warning("Could not remove stale page cache %s: %s", self.path, exc)

    def _load(self) -> None:
        if not os.path.isfile(self.path):
            return
        mismatch = False
        saw_meta = False
        try:
            with open(self.path, "r", encoding="utf-8") as handle:
                for raw in handle:
                    raw = raw.strip()
                    if not raw:
                        continue
                    try:
                        record = json.loads(raw)
                    except json.JSONDecodeError:
                        continue
                    if not isinstance(record, dict):
                        continue
                    meta = record.get("meta")
                    if isinstance(meta, dict):
                        saw_meta = True
                        if meta != self._meta():
                            LOG.info(
                                "Page cache settings changed for %s - resetting cache",
                                os.path.basename(self.path),
                            )
                            mismatch = True
                            break
                        continue
                    if not saw_meta:
                        continue
                    page = record.get("page")
                    text = record.get("text")
                    method = record.get("method", "OCR")
                    if isinstance(page, int) and isinstance(text, str):
                        self.pages[int(page)] = (text, str(method))
        except Exception as exc:
            LOG.warning("Could not read page cache %s: %s", self.path, exc)
            mismatch = True

        if mismatch or not saw_meta:
            self._discard_stale_file()

    def get(self, page: int) -> Optional[Tuple[str, str]]:
        with self._lock:
            return self.pages.get(int(page))

    def put(self, page: int, text: str, method: str) -> None:
        with self._lock:
            self.pages[int(page)] = (text, str(method))
            try:
                if self._handle is None:
                    os.makedirs(os.path.dirname(self.path) or ".", exist_ok=True)
                    is_new = not os.path.isfile(self.path) or os.path.getsize(self.path) == 0
                    self._handle = open(self.path, "a", encoding="utf-8", newline="\n")
                    if is_new:
                        self._handle.write(json.dumps({"meta": self._meta()}) + "\n")
                self._handle.write(
                    json.dumps(
                        {"page": int(page), "text": text, "method": str(method)},
                        ensure_ascii=False,
                    )
                    + "\n"
                )
                self._pending += 1
                if self._pending >= 5:
                    self._flush_locked()
            except Exception as exc:
                LOG.warning("Could not append to page cache %s: %s", self.path, exc)
                self._handle = None

    def _flush_locked(self) -> None:
        if self._handle is None:
            return
        try:
            self._handle.flush()
            os.fsync(self._handle.fileno())
        except OSError:
            pass
        self._pending = 0

    def close(self, complete: bool = False) -> None:
        with self._lock:
            if self._handle is not None:
                try:
                    self._flush_locked()
                    self._handle.close()
                except OSError:
                    pass
                self._handle = None
            if complete and os.path.isfile(self.path):
                try:
                    os.remove(self.path)
                except OSError:
                    pass


def _vector_suffix() -> str:
    return (
        CACHE_VECTORS_SUFFIX
        if (HAS_NUMPY and _np is not None)
        else ".bookcache.vectors.json"
    )


def get_book_cache_paths(file_paths: Tuple[str, ...]) -> Tuple[str, str]:
    """
    Return (digest_json_path, vectors_path) for the current selection.
    Single file:  <dir>/<basename>.bookcache.json  (avoids Book.pdf vs Book.txt collision)
    Multi-file:   <dir>/bundle_<content_hash>.bookcache.json (portable across folder moves)
    """
    if not file_paths:
        raise ValueError("file_paths must not be empty")
    first = os.path.abspath(os.path.normpath(file_paths[0]))
    folder = os.path.dirname(first) or os.getcwd()
    if len(file_paths) == 1:
        base = os.path.join(folder, os.path.basename(first))
    else:
        joined = "|".join(sorted(compute_file_key(p) for p in file_paths))
        digest = hashlib.sha256(joined.encode("utf-8")).hexdigest()[:12]
        base = os.path.join(folder, f"bundle_{digest}")
    return base + ".bookcache.json", base + _vector_suffix()


def _legacy_book_cache_paths(file_paths: Tuple[str, ...]) -> Tuple[str, str]:
    """Legacy <stem>.bookcache.json (for backward-compatible lookup & cache deletion)."""
    first = os.path.abspath(os.path.normpath(file_paths[0]))
    folder = os.path.dirname(first) or os.getcwd()
    if len(file_paths) == 1:
        base = os.path.join(folder, os.path.splitext(os.path.basename(first))[0])
    else:
        joined = "|".join(sorted(os.path.abspath(os.path.normpath(p)) for p in file_paths))
        digest = hashlib.sha256(joined.encode("utf-8")).hexdigest()[:10]
        base = os.path.join(folder, f"bundle_{digest}")
    return base + ".bookcache.json", base + _vector_suffix()


def get_book_cache_path(file_paths: Tuple[str, ...]) -> str:
    """Backward-compatible helper returning only the JSON cache path."""
    return get_book_cache_paths(file_paths)[0]


def _validate_cache_payload(data: object) -> bool:
    """Reject malformed or truncated cache payloads before they reach the UI."""
    if not isinstance(data, dict):
        return False
    passages = data.get("passages")
    if not isinstance(passages, list):
        return False
    for item in passages:
        if not isinstance(item, dict):
            return False
        if not isinstance(item.get("text"), str) or not isinstance(item.get("id"), int):
            return False
        if not isinstance(item.get("location"), str):
            return False
    sections = data.get("digest_sections", [])
    if not isinstance(sections, list):
        return False
    for section in sections:
        if not isinstance(section, dict):
            return False
        if not isinstance(section.get("index"), int):
            return False
        if not isinstance(section.get("summary"), str):
            return False
    total = data.get("digest_total_sections", 0)
    if not isinstance(total, int) or isinstance(total, bool) or total < 0:
        return False
    if not isinstance(data.get("book_overview", ""), str):
        return False
    embed_model = data.get("embed_model")
    if embed_model is not None and not isinstance(embed_model, str):
        return False
    if not isinstance(data.get("digest_complete", False), bool):
        return False
    return True


def load_book_cache(file_paths: Tuple[str, ...]) -> Optional[Dict[str, object]]:
    """Load a portable schema-v4 .bookcache.json matching the current file fingerprint."""
    if not file_paths:
        return None
    expected_fp = compute_files_fingerprint(file_paths)
    candidates = [get_book_cache_paths(file_paths), _legacy_book_cache_paths(file_paths)]
    seen_paths: Set[str] = set()

    for json_path, vectors_path in candidates:
        if json_path in seen_paths or not os.path.isfile(json_path):
            continue
        seen_paths.add(json_path)
        try:
            with open(json_path, "r", encoding="utf-8") as handle:
                data = json.load(handle)
        except Exception as exc:
            LOG.warning("Ignoring unreadable cache %s: %s", json_path, exc)
            continue
        if not isinstance(data, dict):
            continue
        if data.get("schema_version") != CACHE_SCHEMA_VERSION:
            LOG.info(
                "Cache %s uses schema %r (need %s) - will rebuild",
                json_path,
                data.get("schema_version"),
                CACHE_SCHEMA_VERSION,
            )
            continue
        if data.get("fingerprint") != expected_fp:
            LOG.info("Cache %s fingerprint mismatch - skipping", json_path)
            continue
        if not _validate_cache_payload(data):
            LOG.warning("Ignoring malformed cache payload: %s", json_path)
            continue
        data["_cache_path"] = json_path
        data["_vectors_path"] = vectors_path
        return data
    return None


def save_cache_vectors(vectors_path: str, vectors: object) -> None:
    """Persist passage vectors as a compressed float32 .npz (JSON fallback)."""
    if HAS_NUMPY and _np is not None:
        array = (
            vectors
            if isinstance(vectors, _np.ndarray)
            else _np.asarray(vectors, dtype=_np.float32)
        )
        array = _np.ascontiguousarray(array, dtype=_np.float32)
        buffer = io.BytesIO()
        _np.savez_compressed(buffer, embeddings=array)
        _atomic_write_bytes(vectors_path, buffer.getvalue())
        return
    rows = [[round(float(x), 6) for x in row] for row in vectors]  # type: ignore[union-attr]
    _atomic_write_text(vectors_path, json.dumps({"embeddings": rows}))


def load_cache_vectors(cache: Dict[str, object], passage_count: int) -> Optional[object]:
    """Load vectors and verify they describe exactly `passage_count` rows."""
    path = cache.get("_vectors_path")
    if not isinstance(path, str) or not os.path.isfile(path):
        return None
    try:
        if path.endswith(".npz") and HAS_NUMPY and _np is not None:
            with _np.load(path) as archive:
                array: object = _np.array(archive["embeddings"], dtype=_np.float32)
        else:
            with open(path, "r", encoding="utf-8") as handle:
                payload = json.load(handle)
            rows = payload.get("embeddings") if isinstance(payload, dict) else payload
            array = (
                _np.asarray(rows, dtype=_np.float32)
                if HAS_NUMPY and _np is not None
                else rows
            )
    except Exception as exc:
        LOG.warning("Could not read cached vectors %s: %s", path, exc)
        return None
    try:
        rows_count = len(array)  # type: ignore[arg-type]
    except TypeError:
        return None
    if passage_count <= 0 or rows_count != passage_count:
        LOG.info(
            "Cached vectors (%s rows) do not match %s passages - re-embedding",
            rows_count,
            passage_count,
        )
        return None
    return array


def save_book_cache(
    file_paths: Tuple[str, ...],
    cache_data: Dict[str, object],
    include_vectors: bool = True,
) -> str:
    """Write the digest JSON, and optionally the vector sidecar, atomically."""
    json_path, vectors_path = get_book_cache_paths(file_paths)
    payload = {
        key: value
        for key, value in cache_data.items()
        if not key.startswith("_") and key != "embeddings"
    }
    payload["schema_version"] = CACHE_SCHEMA_VERSION
    payload["fingerprint"] = compute_files_fingerprint(file_paths)
    payload["updated_at"] = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    payload["source_files"] = [os.path.basename(p) for p in file_paths]

    # Vectors first: a failed sidecar write must not leave JSON claiming them.
    if include_vectors:
        vectors = cache_data.get("embeddings")
        if vectors is None or len(vectors) == 0:  # type: ignore[arg-type]
            if os.path.isfile(vectors_path):
                os.remove(vectors_path)
        else:
            save_cache_vectors(vectors_path, vectors)

    _atomic_write_text(json_path, json.dumps(payload, ensure_ascii=False))

    cache_data["_cache_path"] = json_path
    cache_data["_vectors_path"] = vectors_path
    return json_path

_BM25_STATS_CACHE: Dict[int, Tuple[object, List[Counter], List[int]]] = {}


def _bm25_stats(passages: List[Dict[str, object]]) -> Tuple[List[Counter], List[int]]:
    """Tokenise each passage once per corpus object (identity-keyed, bounded)."""
    key = id(passages)
    cached = _BM25_STATS_CACHE.get(key)
    if cached is not None and cached[0] is passages:
        return cached[1], cached[2]
    counters: List[Counter] = []
    lengths: List[int] = []
    for passage in passages:
        text = str(passage["text"])
        lengths.append(len(text))
        counters.append(Counter(re.findall(r"[A-Za-z0-9_]{2,}", text.lower())))
    if len(_BM25_STATS_CACHE) >= 8:
        _BM25_STATS_CACHE.clear()
    _BM25_STATS_CACHE[key] = (passages, counters, lengths)
    return counters, lengths


def _bm25_scores(
    passages: List[Dict[str, object]], query: str, topic: str = ""
) -> List[float]:
    """Compute BM25 + exact phrase / capitalized entity scores across all passages."""
    n = len(passages)
    if n == 0:
        return []

    combined_q = f"{topic} {query}".strip()
    raw_terms = re.findall(r"[A-Za-z0-9_]{2,}", combined_q.lower())
    terms = [t for t in raw_terms if t not in STOPWORDS]
    topic_terms = {
        t for t in re.findall(r"[A-Za-z0-9_]{2,}", topic.lower()) if t not in STOPWORDS
    }
    # Boost capitalized proper nouns / names mentioned in the user's question
    entity_terms = {
        m.lower()
        for m in re.findall(r"\b[A-Z][a-zA-Z]{2,}\b", combined_q)
        if m.lower() not in STOPWORDS
    }
    unique_terms = list(dict.fromkeys(terms))
    if not unique_terms:
        return [0.0] * n

    # Exact multi-word proper-noun phrases (e.g., "Muhammad ibn Abd al-Wahhab")
    phrases = [
        p.lower()
        for p in re.findall(r"\b[A-Z][a-zA-Z'-]+(?:\s+(?:ibn|al-|bin|of|the|[A-Z][a-zA-Z'-]+)){1,4}", combined_q)
        if len(p) >= 6
    ]
    topic_phrase = topic.strip().lower() if len(topic.strip()) >= 4 else ""

    counters, lengths = _bm25_stats(passages)
    df: Counter = Counter()
    for counter in counters:
        for term in unique_terms:
            if counter.get(term, 0) > 0:
                df[term] += 1

    avg_len = sum(lengths) / max(1, n)
    scores: List[float] = []

    for idx, (p, c) in enumerate(zip(passages, counters)):
        s = 0.0
        dl = lengths[idx] / max(1.0, avg_len)
        for term in unique_terms:
            tf = c.get(term, 0)
            if tf > 0:
                idf = math.log(1.0 + (n - df[term] + 0.5) / (df[term] + 0.5))
                bm25 = idf * ((tf * 2.2) / (tf + 1.2 * (0.25 + 0.75 * dl)))
                weight = 1.0
                if term in topic_terms:
                    weight *= 1.8
                if term in entity_terms:
                    weight *= 1.5
                s += bm25 * weight

        low_txt = str(p["text"]).lower()
        if topic_phrase and topic_phrase in low_txt:
            s += 4.5
        for ph in phrases:
            if ph in low_txt:
                s += 5.0
        scores.append(s)

    return scores


def _cosine_scores(
    query_vec: object, passage_vecs: object
) -> List[float]:
    """Cosine similarity for list-of-lists or a float32 matrix."""
    if passage_vecs is None or query_vec is None or len(passage_vecs) == 0:  # type: ignore[arg-type]
        return []
    if HAS_NUMPY and _np is not None:
        mat = _np.asarray(passage_vecs, dtype=_np.float32)
        query = _np.asarray(query_vec, dtype=_np.float32).reshape(-1)
        if mat.ndim != 2 or mat.shape[1] != query.shape[0]:
            raise RuntimeError(
                "Embedding dimensions do not match the cached vectors - "
                "delete the cache and re-index."
            )
        query_norm = float(_np.linalg.norm(query)) or 1.0
        query = query / query_norm
        row_norms = _np.linalg.norm(mat, axis=1)
        row_norms = _np.where(row_norms == 0, 1.0, row_norms)
        sims = (mat @ query) / row_norms
        return [float(value) for value in sims.tolist()]

    query_list = [float(x) for x in query_vec]  # type: ignore[union-attr]
    query_norm = math.sqrt(sum(x * x for x in query_list)) or 1.0
    normalised = [x / query_norm for x in query_list]
    out: List[float] = []
    for vector in passage_vecs:  # type: ignore[union-attr]
        dot = sum(a * b for a, b in zip(normalised, vector))
        vector_norm = math.sqrt(sum(x * x for x in vector)) or 1.0
        out.append(dot / vector_norm)
    return out

def retrieve_hybrid_passages(
    passages: List[Dict[str, object]],
    query: str,
    topic: str = "",
    passage_vecs: Optional[List[List[float]]] = None,
    query_vec: Optional[List[float]] = None,
    max_total_chars: int = 38000,
    top_k: int = 14,
) -> Tuple[str, int, str]:
    """
    Rank passages via Hybrid RAG (Semantic Cosine Similarity + BM25) or BM25-only
    fallback, then assemble the top verbatim excerpts in chronological reading order.
    Returns: (formatted_excerpts, selected_count, method_label)
    """
    n = len(passages)
    if n == 0:
        return "", 0, "Empty"

    bm25 = _bm25_scores(passages, query=query, topic=topic)
    max_bm25 = max(bm25) if bm25 else 0.0
    bm25_norm = [s / max_bm25 if max_bm25 > 0 else 0.0 for s in bm25]

    has_vectors = (
        passage_vecs is not None and query_vec is not None and len(passage_vecs) == n
    )
    if has_vectors:
        cos_raw = _cosine_scores(query_vec, passage_vecs)
        # Shift & min-max normalize cosine similarities for balanced fusion
        c_min = min(cos_raw)
        c_max = max(cos_raw)
        c_span = (c_max - c_min) if (c_max - c_min) > 1e-6 else 1.0
        sem_norm = [(c - c_min) / c_span for c in cos_raw]
        fused = [0.62 * sem_norm[i] + 0.38 * bm25_norm[i] for i in range(n)]
        method = "Hybrid Semantic + BM25"
    else:
        fused = bm25_norm
        method = "BM25 + Entity/Phrase"

    # If all scores are zero (very generic query with no embeddings), sample evenly across book
    if max(fused) <= 0.0:
        step = max(1, n // max(1, min(top_k, n)))
        chosen_idxs = list(range(0, n, step))[:top_k]
    else:
        ranked = sorted(range(n), key=lambda i: fused[i], reverse=True)
        chosen_idxs = []
        used_chars = 0
        for idx in ranked:
            if len(chosen_idxs) >= top_k:
                break
            p_len = len(str(passages[idx]["text"])) + 90
            if used_chars + p_len > max_total_chars and chosen_idxs:
                continue
            chosen_idxs.append(idx)
            used_chars += p_len

    chosen_idxs.sort()
    blocks: List[str] = []
    for rank_i, idx in enumerate(chosen_idxs, start=1):
        p = passages[idx]
        blocks.append(
            f"=== VERBATIM PASSAGE {rank_i} (Passage #{p['id']}/{n} • {p['location']}) ===\n{p['text']}"
        )
    return "\n\n".join(blocks), len(chosen_idxs), method


def classify_query_intent(mode: str, query: str, topic: str) -> str:
    """
    Classify user intent on large books into one of:
      - 'digest': Broad whole-book summary / feedback / list of all names / themes
      - 'rag':    Specific Q&A targeting particular facts, events, or passages
      - 'hybrid': Both broad context and specific verbatim passages needed
    """
    broad_modes = {
        "Executive Summary",
        "Critical Feedback & Review",
        "Action Items & Key Risks",
        "Compare Documents",
    }
    q_low = query.lower().strip()
    is_broad_query = any(re.search(pat, q_low) for pat in BROAD_QUERY_PATTERNS)

    if mode in broad_modes:
        return "hybrid" if topic.strip() else "digest"
    if mode == "Deep Analysis on Topic":
        return "hybrid"
    if mode == "Expansion / Deep Dive":
        return "rag"

    # Custom Question / Query
    if is_broad_query:
        return "hybrid" if topic.strip() else "digest"
    return "rag"


def format_cached_digest_text(cache_data: Dict[str, object]) -> str:
    """Assemble the disk-cached Book Digest into a clean, structured single-pass prompt."""
    overview = str(cache_data.get("book_overview", "")).strip()
    sections = cache_data.get("digest_sections") or []
    total = int(cache_data.get("digest_total_sections", len(sections)))
    parts: List[str] = []
    if overview:
        parts.append(f"=== MASTER BOOK OVERVIEW ===\n{overview}")
    for sec in sections:
        if isinstance(sec, dict) and sec.get("summary"):
            idx = sec.get("index", "?")
            loc = sec.get("location", "")
            loc_s = f" ({loc})" if loc else ""
            parts.append(f"=== SECTION {idx}/{total}{loc_s} ===\n{sec['summary']}")
    return "\n\n".join(parts)


# =============================================================================
# Tesseract OCR & PDF Type Auto-Detection Helpers
# =============================================================================


def detect_default_tesseract_path() -> str:
    found = shutil.which("tesseract")
    if found and os.path.isfile(found):
        return os.path.abspath(found)
    if platform.system() == "Windows":
        local_app = os.environ.get("LOCALAPPDATA", "")
        candidates = [
            r"C:\Program Files\Tesseract-OCR\tesseract.exe",
            r"C:\Program Files (x86)\Tesseract-OCR\tesseract.exe",
        ]
        if local_app:
            candidates.extend(
                [
                    os.path.join(local_app, "Programs", "Tesseract-OCR", "tesseract.exe"),
                    os.path.join(local_app, "Tesseract-OCR", "tesseract.exe"),
                ]
            )
        for path in candidates:
            if os.path.isfile(path):
                return path
        return r"C:\Program Files\Tesseract-OCR\tesseract.exe"
    return "tesseract"


def is_valid_tesseract_executable(path_str: str) -> bool:
    cleaned = path_str.strip().strip('"')
    if not cleaned:
        return False
    if os.path.isfile(cleaned):
        return True
    return shutil.which(cleaned) is not None


def check_ocr_readiness(tesseract_cmd: str) -> Tuple[bool, str]:
    missing = []
    if not HAS_PYTESSERACT:
        missing.append("pytesseract")
    if not HAS_PIL:
        missing.append("pillow")
    if PDF_BACKEND != "pymupdf" and not HAS_PDF2IMAGE:
        missing.append("pymupdf (or pdf2image)")
    if missing:
        return False, f"Missing Python package(s): {', '.join(missing)}"
    if not is_valid_tesseract_executable(tesseract_cmd):
        return False, "Tesseract executable not found at configured path"
    return True, "Tesseract OCR ready"


def _configure_tesseract(tesseract_cmd: str) -> None:
    if not HAS_PYTESSERACT or pytesseract is None:
        raise RuntimeError("pytesseract is not installed. Run: pip install pytesseract pillow")
    if not HAS_PIL or _PILImage is None:
        raise RuntimeError("Pillow is not installed. Run: pip install pillow")
    cleaned = tesseract_cmd.strip().strip('"') or detect_default_tesseract_path()
    if not is_valid_tesseract_executable(cleaned):
        raise RuntimeError(
            f"Tesseract executable not found:\n{cleaned}\n\n"
            "Install Tesseract OCR for Windows and set the correct tesseract.exe path in Tab 2."
        )
    pytesseract.pytesseract.tesseract_cmd = cleaned
    os.environ.setdefault("OMP_THREAD_LIMIT", "1")


def _ocr_pil_image(img, lang: str = DEFAULT_OCR_LANG) -> str:
    gray = img.convert("L")
    lo, hi = gray.getextrema()
    if lo == hi:
        return ""
    return (pytesseract.image_to_string(img, lang=lang or DEFAULT_OCR_LANG) or "").strip()


def _sample_page_indices(total_pages: int, max_samples: int = 12) -> List[int]:
    if total_pages <= 0 or max_samples <= 0:
        return []
    if total_pages <= max_samples:
        return list(range(total_pages))
    step = (total_pages - 1) / float(max_samples - 1)
    picks = {min(total_pages - 1, int(round(i * step))) for i in range(max_samples)}
    picks.add(0)
    picks.add(total_pages - 1)
    return sorted(picks)

def _build_pdf_classification(
    total_pages: int,
    encrypted: bool,
    unlocked: bool,
    backend: str,
    sampled: int,
    text_pages: int,
    scanned_pages: int,
    blank_pages: int,
) -> Dict[str, object]:
    if text_pages == 0 and scanned_pages > 0:
        pdf_type = "scanned"
        auto_ocr = True
        process = "Full OCR Extraction (Scanned / Image-Based PDF detected)"
    elif text_pages > 0 and scanned_pages == 0:
        pdf_type = "digital"
        auto_ocr = False
        process = "Direct Fast Text Extraction (Digital Text PDF detected)"
    elif text_pages > 0 and scanned_pages > 0:
        pdf_type = "hybrid"
        auto_ocr = True
        process = "Hybrid: Direct Text + Auto-OCR on Scanned Pages"
    else:
        pdf_type = "scanned" if total_pages > 0 else "empty"
        auto_ocr = total_pages > 0
        process = (
            "Auto-OCR Extraction (No selectable text found in sample)"
            if total_pages > 0
            else "Empty PDF (0 pages)"
        )

    return {
        "page_count": total_pages,
        "encrypted": encrypted,
        "unlocked": unlocked,
        "backend": backend,
        "pdf_type": pdf_type,
        "auto_ocr": auto_ocr,
        "sampled_pages": sampled,
        "text_pages": text_pages,
        "scanned_pages": scanned_pages,
        "blank_pages": blank_pages,
        "recommended_process": process,
    }


def inspect_pdf_and_detect_process(path: str, password: str = "") -> Dict[str, object]:
    if PDF_BACKEND == "pymupdf" and _fitz is not None:
        with _PYMUPDF_LOCK, _fitz.open(path) as pdf_doc:
            encrypted = bool(pdf_doc.is_encrypted)
            unlocked = True
            if encrypted:
                unlocked = bool(pdf_doc.authenticate(password or ""))
            if not unlocked:
                return {
                    "page_count": 0, "encrypted": True, "unlocked": False,
                    "backend": "pymupdf", "pdf_type": "locked", "auto_ocr": False,
                    "sampled_pages": 0, "text_pages": 0, "scanned_pages": 0,
                    "recommended_process": "Password Required — enter password to inspect",
                }
            total_pages = len(pdf_doc)
            sample_idxs = _sample_page_indices(total_pages, max_samples=12)
            text_pages = scanned_pages = blank_pages = 0
            for idx in sample_idxs:
                page = pdf_doc[idx]
                raw = page.get_text("text") or ""
                if len(re.sub(r"\s+", "", raw)) >= OCR_MIN_TEXT_CHARS:
                    text_pages += 1
                elif bool(page.get_images()) or len(page.get_drawings()) > 5:
                    scanned_pages += 1
                else:
                    blank_pages += 1
            return _build_pdf_classification(
                total_pages, encrypted, True, "pymupdf",
                len(sample_idxs), text_pages, scanned_pages, blank_pages,
            )

    if PDF_BACKEND in ("pypdf", "PyPDF2") and _PdfReader is not None:
        reader = _PdfReader(path)
        encrypted = bool(getattr(reader, "is_encrypted", False))
        unlocked = True
        if encrypted:
            try:
                unlocked = bool(reader.decrypt(password or ""))
            except Exception:
                unlocked = False
        if not unlocked:
            return {
                "page_count": 0, "encrypted": True, "unlocked": False,
                "backend": PDF_BACKEND, "pdf_type": "locked", "auto_ocr": False,
                "sampled_pages": 0, "text_pages": 0, "scanned_pages": 0,
                "recommended_process": "Password Required — enter password to inspect",
            }
        total_pages = len(reader.pages)
        sample_idxs = _sample_page_indices(total_pages, max_samples=12)
        text_pages = scanned_pages = blank_pages = 0
        for idx in sample_idxs:
            page = reader.pages[idx]
            raw = page.extract_text() or ""
            if len(re.sub(r"\s+", "", raw)) >= OCR_MIN_TEXT_CHARS:
                text_pages += 1
                continue
            try:
                has_images = bool(page.images)
            except Exception:
                has_images = False
            if has_images:
                scanned_pages += 1
            else:
                blank_pages += 1
        return _build_pdf_classification(
            total_pages, encrypted, True, str(PDF_BACKEND),
            len(sample_idxs), text_pages, scanned_pages, blank_pages,
        )

    raise RuntimeError(
        "No PDF library installed. Install one with: pip install pymupdf  (or pip install pypdf)"
    )


# =============================================================================
# Document Extraction, Pre-Flight Estimation & PDF-to-Text Helpers
# =============================================================================


def format_duration(seconds: float) -> str:
    """Human duration: '42s', '7m 15s', '1h 05m'."""
    total = max(0, int(seconds))
    minutes, secs = divmod(total, 60)
    if minutes >= 60:
        hours, minutes = divmod(minutes, 60)
        return f"{hours}h {minutes:02d}m"
    if minutes:
        return f"{minutes}m {secs:02d}s"
    return f"{secs}s"


def format_file_size(num_bytes: int) -> str:
    size = float(num_bytes)
    for unit in ("B", "KB", "MB", "GB"):
        if size < 1024.0:
            return f"{size:.1f} {unit}" if unit != "B" else f"{int(size)} B"
        size /= 1024.0
    return f"{size:.1f} TB"


def estimate_tokens(text: str) -> int:
    """Fast approximation: ~4 characters per token for English prose."""
    if not text:
        return 0
    return max(1, int(len(text) / TOKEN_CHARS_RATIO))


def trim_text_to_tokens(text: str, max_tokens: int, keep: str = "head") -> str:
    """Cut text to a token budget without touching the rest of the pipeline."""
    if max_tokens <= 0 or not text:
        return ""
    max_chars = int(max_tokens * TOKEN_CHARS_RATIO)
    if len(text) <= max_chars:
        return text
    return text[-max_chars:] if keep == "tail" else text[:max_chars]


def trim_history_messages(messages: List[dict], max_tokens: int) -> List[dict]:
    """Keep the newest exchanges that fit the budget; never start on an answer."""
    if not messages:
        return []
    kept: List[dict] = []
    used = 0
    for message in reversed(messages):
        cost = estimate_tokens(str(message.get("content", ""))) + 8
        if kept and used + cost > max_tokens:
            break
        kept.append(message)
        used += cost
    kept.reverse()
    while kept and kept[0].get("role") != "user":
        kept.pop(0)
    return kept

def quick_estimate_file_tokens(path: str) -> int:
    if not os.path.isfile(path):
        return 0
    ext = os.path.splitext(path)[1].lower()
    try:
        if ext in (".pdf", ".docx", ".epub", ".djvu", ".djv"):
            meta = load_text_cache_meta(path)
            if meta is not None and int(meta.get("chars", 0) or 0) > 0:
                return max(1, int(int(meta["chars"]) / TOKEN_CHARS_RATIO))
        if ext in TEXT_EXTS:
            return max(1, os.path.getsize(path) // 4)
        if ext == ".docx":
            if HAS_DOCX and os.path.getsize(path) <= 15 * 1024 * 1024:
                return estimate_tokens(extract_docx_text(path))
            return max(1, os.path.getsize(path) // 2)
        if ext == ".pdf":
            if PDF_BACKEND == "pymupdf" and _fitz is not None:
                with _PYMUPDF_LOCK, _fitz.open(path) as doc:
                    if doc.is_encrypted and not doc.authenticate(""):
                        return 0
                    total = len(doc)
                    sample_idxs = _sample_page_indices(total, max_samples=15)
                    chars = sum(len(doc[i].get_text("text") or "") for i in sample_idxs)
                    if chars == 0 and total > 0:
                        return total * 400
                    return max(1, int(((chars / max(1, len(sample_idxs))) * total) / 4))
            if PDF_BACKEND in ("pypdf", "PyPDF2") and _PdfReader is not None:
                reader = _PdfReader(path)
                total = len(reader.pages)
                sample_idxs = _sample_page_indices(total, max_samples=10)
                chars = sum(len(reader.pages[i].extract_text() or "") for i in sample_idxs)
                if chars == 0 and total > 0:
                    return total * 400
                return max(1, int(((chars / max(1, len(sample_idxs))) * total) / 4))
        if ext in (".djvu", ".djv"):
            try:
                text = extract_djvu_text(path)[0]
                if text:
                    return estimate_tokens(text)
            except Exception:
                pass
            return max(1, os.path.getsize(path) // 4)
        if ext == ".epub":
            try:
                text = extract_epub_text(path)[0]
                if text:
                    return estimate_tokens(text)
            except Exception:
                pass
            return max(1, os.path.getsize(path) // 4)
    except Exception:
        pass
    return max(1, os.path.getsize(path) // 4)


def _iter_docx_blocks(doc):
    body = doc.element.body
    for child in body.iterchildren():
        if child.tag.endswith("}p"):
            yield Paragraph(child, doc)
        elif child.tag.endswith("}tbl"):
            yield Table(child, doc)


def extract_docx_text(path: str) -> str:
    if not HAS_DOCX:
        raise RuntimeError("python-docx is not installed. Run: pip install python-docx")
    doc = docx.Document(path)
    parts: List[str] = []

    seen_headers = set()
    for section in doc.sections:
        header_text = "\n".join(p.text.strip() for p in section.header.paragraphs if p.text.strip())
        if header_text and header_text not in seen_headers:
            seen_headers.add(header_text)
            parts.append(f"[Header]: {header_text}")

    for block in _iter_docx_blocks(doc):
        if isinstance(block, Paragraph):
            text = block.text.strip()
            if text:
                parts.append(text)
        elif isinstance(block, Table):
            table_rows: List[str] = []
            for row in block.rows:
                seen_cells: List[object] = []
                cells_text: List[str] = []
                for cell in row.cells:
                    tc = cell._tc
                    if any(tc is other for other in seen_cells):
                        continue
                    seen_cells.append(tc)
                    cells_text.append(" ".join(cell.text.split()))
                if any(cells_text):
                    table_rows.append(" | ".join(cells_text))
            if table_rows:
                parts.append("[Table]\n" + "\n".join(table_rows))

    seen_footers = set()
    for section in doc.sections:
        footer_text = "\n".join(p.text.strip() for p in section.footer.paragraphs if p.text.strip())
        if footer_text and footer_text not in seen_footers:
            seen_footers.add(footer_text)
            parts.append(f"[Footer]: {footer_text}")

    return "\n".join(parts)


def _epub_strip_html(raw: bytes) -> str:
    if HAS_BS4 and _BeautifulSoup is not None:
        try:
            soup = _BeautifulSoup(raw, "lxml")
        except Exception:
            soup = _BeautifulSoup(raw, "html.parser")
        for tag in soup(["script", "style", "nav", "head"]):
            tag.decompose()
        text = soup.get_text(separator="\n")
    else:
        text = raw.decode("utf-8", errors="replace")
        text = re.sub(r"<script.*?</script>", " ", text, flags=re.S | re.I)
        text = re.sub(r"<style.*?</style>", " ", text, flags=re.S | re.I)
        text = re.sub(r"<[^>]+>", " ", text)
    lines = []
    for line in text.splitlines():
        line = re.sub(r"\s+", " ", line).strip()
        if line:
            lines.append(line)
    return "\n".join(lines)


def extract_epub_text(
    path: str,
    include_section_markers: bool = True,
    cancel_event: Optional[threading.Event] = None,
    on_progress: Optional[Callable[[int, int], None]] = None,
) -> Tuple[str, Optional[str], Dict[str, object]]:
    started = time.perf_counter()
    z = None
    try:
        import zipfile as _zipfile
        import xml.etree.ElementTree as _ET

        if not os.path.isfile(path):
            raise RuntimeError("EPUB file not found.")

        z = _zipfile.ZipFile(path)
        namelist = z.namelist()
        nameset = set(namelist)
        lower_map = {n.lower(): n for n in namelist}

        rootfile_path = None
        try:
            container = z.read("META-INF/container.xml")
            croot = _ET.fromstring(container)
            for elem in croot.iter():
                if (elem.tag.split("}")[-1] if "}" in elem.tag else elem.tag) == "rootfile":
                    rootfile_path = elem.get("full-path")
                    if rootfile_path:
                        break
        except KeyError:
            pass
        if not rootfile_path:
            candidates = [n for n in namelist if n.lower().endswith(".opf")]
            if candidates:
                rootfile_path = sorted(candidates)[0]
        if not rootfile_path:
            raise RuntimeError("EPUB container not found (invalid EPUB).")

        if rootfile_path not in nameset:
            rootfile_path = lower_map.get(urllib.parse.unquote(rootfile_path).lower(), rootfile_path)

        opf_raw = z.read(rootfile_path)
        opf = _ET.fromstring(opf_raw)
        opf_dir = posixpath.dirname(rootfile_path.replace("\\", "/"))

        manifest: Dict[str, Dict[str, str]] = {}
        spine_ids: List[str] = []
        for elem in opf.iter():
            name = elem.tag.split("}")[-1] if "}" in elem.tag else elem.tag
            if name == "item":
                item_id = elem.get("id")
                href = elem.get("href")
                media_type = elem.get("media-type", "")
                if item_id and href:
                    manifest[item_id] = {"href": href, "media-type": media_type}
            elif name == "itemref":
                idref = elem.get("idref")
                if idref:
                    spine_ids.append(idref)

        if not spine_ids:
            spine_ids = list(manifest.keys())

        def _resolve_href(href: str) -> str:
            clean_href = urllib.parse.unquote(href.split("#", 1)[0]).replace("\\", "/")
            joined = posixpath.join(opf_dir, clean_href) if opf_dir else clean_href
            return posixpath.normpath(joined).lstrip("/")

        doc_texts: List[str] = []
        sections = 0
        total_items = max(1, len(spine_ids))
        for idx_i, idref in enumerate(spine_ids, start=1):
            if cancel_event is not None and cancel_event.is_set():
                raise GenerationCancelled("EPUB conversion cancelled")
            item = manifest.get(idref)
            if not item:
                continue
            href = item["href"]
            media = item["media-type"].lower()
            full = _resolve_href(href)
            if full not in nameset:
                full = lower_map.get(full.lower(), full)
            if full not in nameset:
                continue
            if not (
                media.startswith("text/html")
                or media in ("application/xhtml+xml",)
                or full.lower().endswith((".html", ".xhtml", ".htm"))
            ):
                continue
            raw = z.read(full)
            text = _epub_strip_html(raw)
            if text.strip():
                sections += 1
                if include_section_markers:
                    doc_texts.append(f"--- Section {sections} ---\n{text}")
                else:
                    doc_texts.append(text)
            if on_progress is not None:
                on_progress(idx_i, total_items)

        if not doc_texts:
            html_entries = [n for n in sorted(namelist) if n.lower().endswith((".html", ".xhtml", ".htm"))]
            total_html = max(1, len(html_entries))
            for idx_i, name in enumerate(html_entries, start=1):
                if cancel_event is not None and cancel_event.is_set():
                    raise GenerationCancelled("EPUB conversion cancelled")
                try:
                    text = _epub_strip_html(z.read(name))
                except Exception:
                    continue
                if text.strip():
                    sections += 1
                    if include_section_markers:
                        doc_texts.append(f"--- Section {sections} ---\n{text}")
                    else:
                        doc_texts.append(text)
                if on_progress is not None:
                    on_progress(idx_i, total_html)

        text = "\n\n".join(doc_texts).strip()
        if not text:
            return "", "EPUB contained no extractable text.", {
                "pages": sections, "ocr_pages": 0, "seconds": time.perf_counter() - started,
                "dpi": 0, "lang": "", "engine": "EPUB Spine",
            }

        stats: Dict[str, object] = {
            "pages": sections,
            "ocr_pages": 0,
            "seconds": time.perf_counter() - started,
            "dpi": 0,
            "lang": "",
            "engine": "EPUB Spine",
        }
        return text, None, stats
    except GenerationCancelled:
        raise
    except Exception as exc:
        return "", str(exc), {}
    finally:
        if z is not None:
            try:
                z.close()
            except Exception:
                pass

def clean_pdf_page_text(
    text: str, rejoin_hyphens: bool = True, normalize_blanks: bool = True
) -> str:
    if rejoin_hyphens:
        text = re.sub(r"([A-Za-z])-\s*\n\s*([a-z])", r"\1\2", text)
    if normalize_blanks:
        lines = [line.rstrip() for line in text.splitlines()]
        text = re.sub(r"\n{3,}", "\n\n", "\n".join(lines))
    return text.strip()


def _render_pdf_pages_block(
    path: str,
    dpi: int,
    first_page: int,
    last_page: int,
    password: str = "",
) -> Dict[int, object]:
    """Render one small page block with Poppler (bounded RAM for pypdf OCR fallback)."""
    if not HAS_PDF2IMAGE or _convert_from_path is None:
        raise RuntimeError(
            "OCR with pypdf requires PyMuPDF (recommended: pip install pymupdf) "
            "or pdf2image + Poppler."
        )
    rendered = _convert_from_path(
        path, dpi=dpi, first_page=first_page, last_page=last_page, userpw=password or None
    )
    return {first_page + offset: image for offset, image in enumerate(rendered)}


def _ocr_image_text(image, lang: str, split_spreads: bool = True) -> str:
    """OCR one rendered grayscale PIL image; split two-page spreads when aspect ratio matches."""
    try:
        gray = image if image.mode == "L" else image.convert("L")
        low, high = gray.getextrema()
    except Exception:
        gray = image
        low, high = 0, 1
    if low == high:
        return ""

    effective_lang = lang or DEFAULT_OCR_LANG
    width, height = gray.size
    ratio = width / float(height or 1)
    if split_spreads and 1.20 <= ratio <= 1.85:
        half = width // 2
        margin = max(8, width // 100)
        left = gray.crop((0, 0, min(width, half + margin), height))
        right = gray.crop((max(0, half - margin), 0, width, height))
        first = (pytesseract.image_to_string(left, lang=effective_lang) or "").strip()
        second = (pytesseract.image_to_string(right, lang=effective_lang) or "").strip()
        return (first + "\n" + second).strip()
    return (pytesseract.image_to_string(gray, lang=effective_lang) or "").strip()


def _ocr_single_pil_worker(
    page_number: int,
    image,
    lang: str,
    split_spreads: bool,
) -> Tuple[int, str]:
    """Pure Tesseract worker — never touches PyMuPDF (100% thread-safe)."""
    try:
        return page_number, _ocr_image_text(image, lang, split_spreads)
    except Exception as exc:
        LOG.warning("OCR failed on page %s: %s", page_number, exc)
        return page_number, ""


def _render_and_ocr_pymupdf_pages(
    pdf_doc,
    pages: List[int],
    dpi: int,
    lang: str,
    workers: int,
    split_spreads: bool,
    rejoin_hyphens: bool,
    normalize_blanks: bool,
    cancel_event: Optional[threading.Event] = None,
    page_cache: Optional["PageCache"] = None,
    on_page_done: Optional[Callable[[int, str, str, int], None]] = None,
) -> int:
    """
    Thread-safe PyMuPDF OCR pipeline:
      1) Renders small bounded batches of grayscale PIL images sequentially on
         the coordinator thread using the already-authenticated `pdf_doc` under
         _PYMUPDF_LOCK (supports encrypted PDFs with zero MuPDF race conditions).
      2) Dispatches ONLY PIL images to ThreadPoolExecutor for parallel Tesseract OCR.
      3) Checkpoints every finished page immediately to PageCache as futures complete.
    Returns count of OCR pages completed.
    """
    if not pages:
        return 0
    if not HAS_PIL or _PILImage is None:
        raise RuntimeError("Pillow is not installed. Run: pip install pillow")

    worker_count = max(1, min(int(workers), 16, len(pages)))
    batch_size = max(4, min(16, worker_count * 2))
    done_count = 0

    pool = ThreadPoolExecutor(max_workers=worker_count, thread_name_prefix="ocr")
    try:
        for b_start in range(0, len(pages), batch_size):
            if cancel_event is not None and cancel_event.is_set():
                break
            batch_pages = pages[b_start : b_start + batch_size]

            # Step 1: Render batch sequentially on single thread under _PYMUPDF_LOCK
            rendered_batch: List[Tuple[int, object]] = []
            with _PYMUPDF_LOCK:
                for page_num in batch_pages:
                    if cancel_event is not None and cancel_event.is_set():
                        break
                    try:
                        page = pdf_doc[page_num - 1]
                        pixmap = page.get_pixmap(dpi=dpi, colorspace=_fitz.csGRAY)
                        img = _PILImage.frombytes(
                            "L", (pixmap.width, pixmap.height), bytes(pixmap.samples)
                        )
                        rendered_batch.append((page_num, img))
                    except Exception as exc:
                        LOG.warning("Render failed on page %s: %s", page_num, exc)
                        rendered_batch.append((page_num, None))

            if not rendered_batch:
                break

            # Step 2: OCR PIL images in parallel across external tesseract.exe processes
            futures = {}
            for page_num, img in rendered_batch:
                if img is None:
                    done_count += 1
                    if page_cache is not None:
                        page_cache.put(page_num, "", "Empty")
                    if on_page_done is not None:
                        on_page_done(page_num, "", "Empty", done_count)
                    continue
                fut = pool.submit(_ocr_single_pil_worker, page_num, img, lang, split_spreads)
                futures[fut] = page_num

            # Step 3: Incrementally checkpoint each completed page immediately
            for fut in as_completed(futures):
                page_num = futures[fut]
                try:
                    _p, raw_text = fut.result()
                except Exception as exc:
                    LOG.warning("OCR future failed on page %s: %s", page_num, exc)
                    raw_text = ""
                cleaned = clean_pdf_page_text(raw_text, rejoin_hyphens, normalize_blanks)
                method = "OCR" if cleaned else "Empty"
                if page_cache is not None:
                    page_cache.put(page_num, cleaned, method)
                done_count += 1
                if on_page_done is not None:
                    on_page_done(page_num, cleaned, method, done_count)
                if cancel_event is not None and cancel_event.is_set():
                    break
    finally:
        pool.shutdown(wait=False, cancel_futures=True)

    return done_count


def convert_pdf_to_text(
    path: str,
    start_page: Optional[int] = None,
    end_page: Optional[int] = None,
    include_page_markers: bool = True,
    rejoin_hyphens: bool = True,
    normalize_blanks: bool = True,
    auto_ocr: bool = False,
    tesseract_cmd: str = "",
    ocr_dpi: int = DEFAULT_OCR_DPI,
    ocr_lang: str = DEFAULT_OCR_LANG,
    password: str = "",
    cancel_event: Optional[threading.Event] = None,
    on_progress: Optional[Callable[[int, int, str], None]] = None,
    page_cache: Optional["PageCache"] = None,
    workers: int = 8,
    split_spreads: bool = True,
) -> Dict[str, object]:
    started = time.perf_counter()
    ocr_configured = False
    dpi = max(72, min(int(ocr_dpi), MAX_OCR_DPI))
    worker_count = max(1, min(int(workers), 16))

    def _ensure_ocr_ready() -> None:
        nonlocal ocr_configured
        if not ocr_configured:
            _configure_tesseract(tesseract_cmd)
            ocr_configured = True

    if PDF_BACKEND == "pymupdf" and _fitz is not None:
        with _PYMUPDF_LOCK:
            pdf_doc = _fitz.open(path)
            try:
                if pdf_doc.is_encrypted and not pdf_doc.authenticate(password or ""):
                    pdf_doc.close()
                    raise RuntimeError(
                        "PDF is password-protected. Enter the correct password and try again."
                    )
                total_pages = len(pdf_doc)
            except Exception:
                try:
                    pdf_doc.close()
                except Exception:
                    pass
                raise

        try:
            first = max(1, start_page or 1)
            last = min(total_pages, end_page or total_pages)
            if first > last:
                raise ValueError(
                    f"Invalid page range: {first} to {last} (PDF has {total_pages} pages)."
                )

            span = last - first + 1
            chunks: List[str] = []
            direct_pages = ocr_pages = empty_pages = resumed_pages = processed = 0
            cancelled = False
            entries: Dict[int, Tuple[str, str]] = {}
            need_ocr: List[int] = []

            # Pass 1: Read cached pages & fast digital text (serialized under _PYMUPDF_LOCK)
            scanned_direct = 0
            for idx in range(first, last + 1):
                if cancel_event is not None and cancel_event.is_set():
                    cancelled = True
                    break
                cached_entry = (
                    page_cache.get(idx) if (auto_ocr and page_cache is not None) else None
                )
                if cached_entry is not None:
                    entries[idx] = cached_entry
                    resumed_pages += 1
                    scanned_direct += 1
                else:
                    with _PYMUPDF_LOCK:
                        raw = pdf_doc[idx - 1].get_text("text") or ""
                    non_ws = len(re.sub(r"\s+", "", raw))
                    if non_ws >= OCR_MIN_TEXT_CHARS:
                        entries[idx] = (
                            clean_pdf_page_text(raw, rejoin_hyphens, normalize_blanks),
                            "Text",
                        )
                        scanned_direct += 1
                    elif auto_ocr:
                        need_ocr.append(idx)
                    else:
                        cleaned = clean_pdf_page_text(raw, rejoin_hyphens, normalize_blanks)
                        entries[idx] = (cleaned, "Text" if cleaned else "Empty")
                        scanned_direct += 1

                if on_progress is not None and not need_ocr and (
                    scanned_direct == 1 or scanned_direct == span or scanned_direct % 10 == 0
                ):
                    on_progress(scanned_direct, span, "Text")

            # Pass 2: Thread-safe batched rendering + parallel Tesseract OCR
            if need_ocr and not cancelled:
                _ensure_ocr_ready()
                progress_base = len(entries)
                if on_progress is not None and progress_base > 0:
                    on_progress(min(span, progress_base), span, "Resumed")

                def _on_ocr_page(page_num: int, cleaned: str, method: str, done_ocr: int) -> None:
                    entries[page_num] = (cleaned, method)
                    if on_progress is not None:
                        on_progress(min(span, progress_base + done_ocr), span, "OCR")

                _render_and_ocr_pymupdf_pages(
                    pdf_doc=pdf_doc,
                    pages=need_ocr,
                    dpi=dpi,
                    lang=ocr_lang,
                    workers=worker_count,
                    split_spreads=split_spreads,
                    rejoin_hyphens=rejoin_hyphens,
                    normalize_blanks=normalize_blanks,
                    cancel_event=cancel_event,
                    page_cache=page_cache,
                    on_page_done=_on_ocr_page,
                )
                if cancel_event is not None and cancel_event.is_set():
                    cancelled = True

            for idx in sorted(entries):
                cleaned, method_used = entries[idx]
                if method_used == "OCR":
                    ocr_pages += 1
                elif method_used == "Text":
                    direct_pages += 1
                else:
                    empty_pages += 1
                if cleaned:
                    if include_page_markers:
                        tag = " [OCR]" if method_used == "OCR" else ""
                        chunks.append(f"--- Page {idx}{tag} ---\n{cleaned}")
                    else:
                        chunks.append(cleaned)
                processed += 1

            if on_progress is not None and not cancelled:
                on_progress(processed, span, "OCR" if ocr_pages else "Text")

            return {
                "text": "\n\n".join(chunks),
                "processed": processed,
                "direct_pages": direct_pages,
                "ocr_pages": ocr_pages,
                "empty_pages": empty_pages,
                "resumed_pages": resumed_pages,
                "cancelled": cancelled,
                "seconds": time.perf_counter() - started,
            }
        finally:
            with _PYMUPDF_LOCK:
                try:
                    pdf_doc.close()
                except Exception:
                    pass

    if PDF_BACKEND in ("pypdf", "PyPDF2") and _PdfReader is not None:
        reader = _PdfReader(path)
        if getattr(reader, "is_encrypted", False):
            try:
                if not reader.decrypt(password or ""):
                    raise RuntimeError("Invalid or missing PDF password.")
            except Exception as exc:
                raise RuntimeError(f"PDF is password-protected. ({exc})") from exc

        total_pages = len(reader.pages)
        first = max(1, start_page or 1)
        last = min(total_pages, end_page or total_pages)
        if first > last:
            raise ValueError(
                f"Invalid page range: {first} to {last} (PDF has {total_pages} pages)."
            )

        span = last - first + 1
        chunks = []
        direct_pages = ocr_pages = empty_pages = resumed_pages = processed = 0
        cancelled = False
        rendered_block: Dict[int, object] = {}
        block_size = 6

        for idx in range(first, last + 1):
            if cancel_event is not None and cancel_event.is_set():
                cancelled = True
                break

            cached_entry = (
                page_cache.get(idx) if (auto_ocr and page_cache is not None) else None
            )
            if cached_entry is not None:
                cleaned, method_used = cached_entry
                resumed_pages += 1
                if method_used == "OCR":
                    ocr_pages += 1
                elif method_used == "Text":
                    direct_pages += 1
                else:
                    empty_pages += 1
            else:
                raw = reader.pages[idx - 1].extract_text() or ""
                non_ws = len(re.sub(r"\s+", "", raw))
                method_used = "Text"

                if non_ws >= OCR_MIN_TEXT_CHARS:
                    cleaned = clean_pdf_page_text(raw, rejoin_hyphens, normalize_blanks)
                    direct_pages += 1
                elif auto_ocr:
                    _ensure_ocr_ready()
                    method_used = "OCR"
                    if idx not in rendered_block:
                        # Bounded on-demand block rendering (low RAM + immediate cancel support)
                        rendered_block.clear()
                        blk_end = min(last, idx + block_size - 1)
                        rendered_block = _render_pdf_pages_block(path, dpi, idx, blk_end, password)
                    ocr_raw = ""
                    image = rendered_block.pop(idx, None)
                    try:
                        if image is not None:
                            ocr_raw = _ocr_image_text(image, lang=ocr_lang, split_spreads=split_spreads)
                    except Exception as exc:
                        LOG.warning("OCR failed on page %s of %s: %s", idx, path, exc)
                    best_raw = ocr_raw if len(ocr_raw) >= non_ws else raw
                    cleaned = clean_pdf_page_text(best_raw, rejoin_hyphens, normalize_blanks)
                    if cleaned:
                        ocr_pages += 1
                    else:
                        empty_pages += 1
                else:
                    cleaned = clean_pdf_page_text(raw, rejoin_hyphens, normalize_blanks)
                    if cleaned:
                        direct_pages += 1
                    else:
                        empty_pages += 1

                if auto_ocr and page_cache is not None:
                    page_cache.put(idx, cleaned, method_used if cleaned else "Empty")

            if cleaned:
                if include_page_markers:
                    tag = " [OCR]" if method_used == "OCR" else ""
                    chunks.append(f"--- Page {idx}{tag} ---\n{cleaned}")
                else:
                    chunks.append(cleaned)

            processed += 1
            if on_progress is not None:
                on_progress(processed, span, method_used)

        return {
            "text": "\n\n".join(chunks),
            "processed": processed,
            "direct_pages": direct_pages,
            "ocr_pages": ocr_pages,
            "empty_pages": empty_pages,
            "resumed_pages": resumed_pages,
            "cancelled": cancelled,
            "seconds": time.perf_counter() - started,
        }

    raise RuntimeError(
        "No PDF reader library installed. Install one with: pip install pymupdf  (or pip install pypdf)"
    )


def extract_pdf_text(
    path: str,
    tesseract_cmd: str = "",
    ocr_dpi: int = DEFAULT_OCR_DPI,
    ocr_lang: str = DEFAULT_OCR_LANG,
    password: str = "",
    cancel_event: Optional[threading.Event] = None,
    use_page_cache: bool = True,
    workers: int = 8,
    split_spreads: bool = True,
) -> Tuple[str, Optional[str], Dict[str, object]]:
    started = time.perf_counter()
    if not tesseract_cmd.strip():
        tesseract_cmd = detect_default_tesseract_path()
    ocr_ready, _reason = check_ocr_readiness(tesseract_cmd)
    try:
        meta = inspect_pdf_and_detect_process(path, password=password)
        use_auto_ocr = bool(meta.get("auto_ocr")) and ocr_ready
    except Exception as exc:
        LOG.info("PDF inspection failed for %s: %s", os.path.basename(path), exc)
        use_auto_ocr = False

    page_cache = None
    if use_page_cache and use_auto_ocr:
        try:
            page_cache = PageCache(
                path, ocr_dpi, ocr_lang, split_spreads=split_spreads, tesseract_cmd=tesseract_cmd
            )
        except Exception as exc:
            LOG.warning("Page cache unavailable for %s: %s", os.path.basename(path), exc)

    result: Dict[str, object] = {}
    try:
        result = convert_pdf_to_text(
            path=path,
            include_page_markers=True,
            rejoin_hyphens=True,
            normalize_blanks=True,
            auto_ocr=use_auto_ocr,
            tesseract_cmd=tesseract_cmd,
            ocr_dpi=ocr_dpi,
            ocr_lang=ocr_lang,
            password=password,
            cancel_event=cancel_event,
            page_cache=page_cache,
            workers=workers,
            split_spreads=split_spreads,
        )
    finally:
        cancelled = cancel_event is not None and cancel_event.is_set()
        if page_cache is not None:
            page_cache.close(complete=not cancelled)

    if cancelled:
        raise GenerationCancelled(f"Extraction cancelled for {os.path.basename(path)}")

    text = str(result.get("text", ""))
    stats: Dict[str, object] = {
        "pages": int(result.get("processed", 0) or 0),
        "ocr_pages": int(result.get("ocr_pages", 0) or 0),
        "direct_pages": int(result.get("direct_pages", 0) or 0),
        "empty_pages": int(result.get("empty_pages", 0) or 0),
        "seconds": float(result.get("seconds", time.perf_counter() - started) or 0.0),
        "dpi": int(ocr_dpi),
        "lang": ocr_lang,
        "engine": _tesseract_engine_tag(tesseract_cmd) if use_auto_ocr else "",
    }
    if not text.strip():
        if not use_auto_ocr:
            reason = (
                "No selectable text found in PDF - appears scanned/image-only. "
                "Configure Tesseract OCR in Tab 2 (pip install pymupdf pytesseract pillow) "
                "to enable Auto-OCR."
            )
        else:
            reason = "OCR produced no text for this PDF."
        return "", reason, stats
    return text, None, stats

def extract_plain_text(path: str) -> str:
    for encoding in ("utf-8-sig", "utf-8", "cp1252"):
        try:
            with open(path, "r", encoding=encoding) as handle:
                return handle.read()
        except UnicodeDecodeError:
            continue
    with open(path, "r", encoding="latin-1") as handle:
        return handle.read()

DJVU_TOOL_NAMES = ("djvutxt", "ddjvu", "djvudump", "djvused")


def _subprocess_no_window_kwargs() -> Dict[str, object]:
    """Prevent console windows from flashing on Windows when invoking CLI tools."""
    if platform.system() == "Windows":
        return {"creationflags": getattr(subprocess, "CREATE_NO_WINDOW", 0x08000000)}
    return {}


def _run_subprocess_cancellable(
    cmd: List[str],
    cancel_event: Optional[threading.Event] = None,
    timeout: float = 180.0,
) -> Tuple[int, bytes, bytes]:
    """Run an external CLI tool with live cancellation support and no Windows console flash."""
    proc = subprocess.Popen(
        cmd,
        stdout=subprocess.PIPE,
        stderr=subprocess.PIPE,
        **_subprocess_no_window_kwargs(),
    )
    started = time.perf_counter()
    try:
        while True:
            if cancel_event is not None and cancel_event.is_set():
                try:
                    proc.terminate()
                except Exception:
                    pass
                try:
                    proc.wait(timeout=2)
                except Exception:
                    try:
                        proc.kill()
                    except Exception:
                        pass
                raise GenerationCancelled("External command cancelled")
            try:
                out, err = proc.communicate(timeout=0.15)
                return int(proc.returncode or 0), out or b"", err or b""
            except subprocess.TimeoutExpired:
                if time.perf_counter() - started > timeout:
                    try:
                        proc.kill()
                    except Exception:
                        pass
                    raise TimeoutError(f"Command timed out after {int(timeout)}s: {cmd[0]}")
    except GenerationCancelled:
        raise
    except Exception:
        if proc.poll() is None:
            try:
                proc.kill()
            except Exception:
                pass
        raise


def detect_default_djvulibre_dir() -> str:
    """Detect the DjVuLibre installation directory (or return the standard Windows default)."""
    tool = find_djvu_tool("djvutxt")
    if tool and os.path.isfile(tool):
        return os.path.dirname(os.path.abspath(tool))
    if platform.system() == "Windows":
        return r"C:\Program Files (x86)\DjVuLibre"
    return ""


def find_djvu_tool(name: str, djvulibre_path: str = "") -> Optional[str]:
    """Locate a DjVuLibre executable (`djvutxt`, `ddjvu`, `djvused`, `djvudump`)."""
    base = name + (".exe" if platform.system() == "Windows" else "")
    cleaned = (djvulibre_path or "").strip().strip('"')
    if cleaned:
        if os.path.isfile(cleaned):
            # If user pointed directly to djvutxt.exe or another tool, inspect its directory
            fname = os.path.basename(cleaned).lower()
            if fname in (name.lower(), base.lower()):
                return os.path.abspath(cleaned)
            sibling = os.path.join(os.path.dirname(cleaned), base)
            if os.path.isfile(sibling):
                return os.path.abspath(sibling)
        elif os.path.isdir(cleaned):
            for sub in (cleaned, os.path.join(cleaned, "bin")):
                candidate = os.path.join(sub, base)
                if os.path.isfile(candidate):
                    return os.path.abspath(candidate)

    path = shutil.which(base) or shutil.which(name)
    if path and os.path.isfile(path):
        return os.path.abspath(path)

    if platform.system() == "Windows":
        candidates: List[str] = []
        pf = os.environ.get("PROGRAMFILES", "")
        pf86 = os.environ.get("PROGRAMFILES(X86)", "")
        local = os.path.join(os.environ.get("LOCALAPPDATA", ""), "Programs")
        user_home = os.path.expanduser("~")
        for root_dir in (pf, pf86, local, "C:\\", user_home):
            if not root_dir:
                continue
            for folder in ("DjVuLibre", "DjVu", "DjVuLibre-3.5"):
                candidates.append(os.path.join(root_dir, folder, base))
                candidates.append(os.path.join(root_dir, folder, "bin", base))
        for candidate in candidates:
            if candidate and os.path.isfile(candidate):
                return os.path.abspath(candidate)
    return None


def get_available_djvu_tools(djvulibre_path: str = "") -> Dict[str, str]:
    tools: Dict[str, str] = {}
    for name in DJVU_TOOL_NAMES:
        found = find_djvu_tool(name, djvulibre_path=djvulibre_path)
        if found:
            tools[name] = found
    return tools


def check_djvu_readiness(djvulibre_path: str = "") -> Tuple[bool, str, Dict[str, str]]:
    tools = get_available_djvu_tools(djvulibre_path)
    if "djvutxt" in tools:
        extras = [k for k in ("ddjvu", "djvused", "djvudump") if k in tools]
        suffix = f" (+ {', '.join(extras)})" if extras else ""
        return True, f"DjVuLibre ready{suffix}", tools
    return (
        False,
        "DjVuLibre not found (install DjVuLibre and point Tab 4 to its folder or add djvutxt to PATH)",
        tools,
    )


def _is_valid_djvu_header(path: str) -> bool:
    """Verify native DjVu IFF magic bytes (`AT&TFORM` or `FORM....DJVU/DJVM/PM44/BM44`)."""
    with open(path, "rb") as handle:
        head = handle.read(16)
    if len(head) < 12:
        return False
    if head.startswith(b"AT&TFORM"):
        return True
    if head.startswith(b"FORM") and head[8:12] in (b"DJVU", b"DJVM", b"PM44", b"BM44"):
        return True
    return False


def _get_djvu_page_count(path: str, tools: Dict[str, str]) -> int:
    """Return page count using djvused or djvudump, or 0 if unavailable."""
    djvused = tools.get("djvused")
    if djvused:
        try:
            rc, out, _err = _run_subprocess_cancellable([djvused, "-e", "n", path], timeout=20.0)
            if rc == 0:
                val = out.decode("utf-8", errors="replace").strip()
                if val.isdigit():
                    return int(val)
        except Exception:
            pass
    djvudump = tools.get("djvudump")
    if djvudump:
        try:
            rc, out, _err = _run_subprocess_cancellable([djvudump, path], timeout=25.0)
            if rc == 0:
                txt = out.decode("utf-8", errors="replace")
                m = re.search(r"(\d+)\s+pages?", txt, re.IGNORECASE)
                if m:
                    return int(m.group(1))
                form_pages = len(re.findall(r"FORM:DJVU", txt))
                if form_pages > 0:
                    return form_pages
        except Exception:
            pass
    return 0


def inspect_djvu_and_detect_process(
    path: str, djvulibre_path: str = ""
) -> Dict[str, object]:
    """Validate a DjVu file, detect page count and hidden text layer, and recommend extraction mode."""
    if not os.path.isfile(path):
        raise RuntimeError("DjVu file not found.")
    if not _is_valid_djvu_header(path):
        raise RuntimeError(
            "This file does not have a valid DjVu header (expected 'AT&TFORM'). "
            "Verify the file is not corrupted or a renamed PDF/EPUB."
        )

    ready, reason, tools = check_djvu_readiness(djvulibre_path)
    if not ready:
        return {
            "page_count": 0,
            "djvu_type": "missing_tools",
            "auto_ocr": False,
            "has_text_layer": False,
            "has_ddjvu": "ddjvu" in tools,
            "recommended_process": f"DjVuLibre Required — {reason}",
        }

    total_pages = _get_djvu_page_count(path, tools)
    has_text_layer = False
    scanned_detected = False

    # Fast check via djvudump for TXTz / TXTa hidden text chunks
    djvudump = tools.get("djvudump")
    if djvudump:
        try:
            rc, out, _err = _run_subprocess_cancellable([djvudump, path], timeout=20.0)
            if rc == 0:
                dump_txt = out.decode("utf-8", errors="replace")
                if re.search(r"\bTXT[az]\b", dump_txt):
                    has_text_layer = True
        except Exception:
            pass

    # Verify with quick djvutxt sample if djvudump wasn't conclusive
    djvutxt = tools.get("djvutxt")
    if not has_text_layer and djvutxt:
        sample_pages = _sample_page_indices(total_pages, max_samples=5) if total_pages > 0 else [0]
        text_hits = 0
        for zero_idx in sample_pages:
            cmd = [djvutxt, f"--page={zero_idx + 1}", path] if total_pages > 0 else [djvutxt, path]
            try:
                rc, out, _err = _run_subprocess_cancellable(cmd, timeout=20.0)
                if rc == 0:
                    cleaned = re.sub(r"\s+", "", out.decode("utf-8", errors="replace"))
                    if len(cleaned) >= OCR_MIN_TEXT_CHARS:
                        text_hits += 1
            except Exception:
                break
        has_text_layer = text_hits > 0
        scanned_detected = text_hits == 0

    if has_text_layer:
        djvu_type = "text_layer"
        auto_ocr = False
        process = "Direct Hidden-Text Layer Extraction (DjVuLibre djvutxt)"
    else:
        djvu_type = "scanned" if (scanned_detected or total_pages > 0) else "scanned"
        auto_ocr = True
        if "ddjvu" in tools:
            process = "Auto-OCR Extraction (Scanned image-only DjVu — ddjvu + Tesseract)"
        else:
            process = "Scanned DjVu detected (no text layer; install full DjVuLibre with ddjvu for OCR)"

    return {
        "page_count": total_pages,
        "djvu_type": djvu_type,
        "auto_ocr": auto_ocr,
        "has_text_layer": has_text_layer,
        "has_ddjvu": "ddjvu" in tools,
        "recommended_process": process,
    }


def _run_djvutxt(
    path: str,
    tool: str,
    cancel_event: Optional[threading.Event] = None,
) -> Tuple[str, Optional[str]]:
    try:
        rc, out, err_b = _run_subprocess_cancellable([tool, path], cancel_event=cancel_event, timeout=240.0)
        if rc != 0:
            err = err_b.decode("utf-8", errors="replace").strip() or (
                f"djvutxt exited with code {rc}"
            )
            return "", err
        return out.decode("utf-8", errors="replace"), None
    except GenerationCancelled:
        raise
    except Exception as exc:
        return "", str(exc)


def _ocr_djvu_pages(
    path: str,
    ddjvu_tool: str,
    page_numbers: List[int],
    tesseract_cmd: str,
    ocr_dpi: int,
    ocr_lang: str,
    split_spreads: bool,
    cancel_event: Optional[threading.Event] = None,
    on_page_done: Optional[Callable[[int, str, int], None]] = None,
) -> Dict[int, str]:
    """Render specified 1-based DjVu pages via `ddjvu` to temporary TIFFs and OCR with Tesseract."""
    _configure_tesseract(tesseract_cmd)
    if not HAS_PIL or _PILImage is None:
        raise RuntimeError("Pillow is not installed. Run: pip install pillow")

    results: Dict[int, str] = {}
    dpi = max(72, min(int(ocr_dpi), MAX_OCR_DPI))
    with tempfile.TemporaryDirectory(prefix="djvu_ocr_") as tmp_dir:
        for done_i, page_num in enumerate(page_numbers, start=1):
            if cancel_event is not None and cancel_event.is_set():
                raise GenerationCancelled("DjVu OCR cancelled")
            tif_path = os.path.join(tmp_dir, f"page_{page_num}.tif")
            cmd = [
                ddjvu_tool,
                "-format=tiff",
                f"-page={page_num}",
                f"-scale={dpi}",
                path,
                tif_path,
            ]
            rc, _out, err_b = _run_subprocess_cancellable(cmd, cancel_event=cancel_event, timeout=90.0)
            if rc != 0 or not os.path.isfile(tif_path):
                # Retry without -scale in case DjVuLibre build rejects scale flag on certain pages
                cmd_fallback = [ddjvu_tool, "-format=tiff", f"-page={page_num}", path, tif_path]
                rc, _out, err_b = _run_subprocess_cancellable(cmd_fallback, cancel_event=cancel_event, timeout=90.0)
            page_text = ""
            if rc == 0 and os.path.isfile(tif_path):
                try:
                    with _PILImage.open(tif_path) as img:
                        img.load()
                        page_text = _ocr_image_text(img, lang=ocr_lang, split_spreads=split_spreads)
                except Exception as exc:
                    LOG.warning("DjVu OCR failed on page %s: %s", page_num, exc)
                finally:
                    try:
                        os.remove(tif_path)
                    except OSError:
                        pass
            results[page_num] = page_text
            if on_page_done is not None:
                on_page_done(page_num, page_text, done_i)
    return results


def extract_djvu_text(
    path: str,
    include_section_markers: bool = True,
    normalize_blanks: bool = True,
    auto_ocr: bool = False,
    djvulibre_path: str = "",
    tesseract_cmd: str = "",
    ocr_dpi: int = DEFAULT_OCR_DPI,
    ocr_lang: str = DEFAULT_OCR_LANG,
    split_spreads: bool = True,
    cancel_event: Optional[threading.Event] = None,
    on_progress: Optional[Callable[[int, int, str], None]] = None,
) -> Tuple[str, Optional[str], Dict[str, object]]:
    started = time.perf_counter()
    if not os.path.isfile(path):
        return "", "DjVu file not found.", {}
    if not _is_valid_djvu_header(path):
        return (
            "",
            "Invalid DjVu file header (expected 'AT&TFORM'). Verify the file is a valid .djvu/.djv document.",
            {},
        )

    tools = get_available_djvu_tools(djvulibre_path)
    djvutxt_tool = tools.get("djvutxt")
    if not djvutxt_tool:
        return (
            "",
            "DjVu text extraction requires DjVuLibre.\n\n"
            "Install DjVuLibre for Windows (e.g., SourceForge DjVuLibre+DjView) and either:\n"
            "• Point 'DjVuLibre Path' in Tab 4 to the DjVuLibre folder (containing djvutxt.exe), OR\n"
            "• Add the DjVuLibre folder to your system PATH and restart the app.",
            {},
        )

    if cancel_event is not None and cancel_event.is_set():
        raise GenerationCancelled("DjVu extraction cancelled")

    total_pages = _get_djvu_page_count(path, tools)
    if on_progress is not None:
        on_progress(0, max(1, total_pages), "Extracting DjVu text layer...")

    raw_text, err = _run_djvutxt(path, djvutxt_tool, cancel_event=cancel_event)
    if err:
        return "", f"DjVu extraction failed: {err}", {}

    # djvutxt separates pages with ASCII form feed (\x0c)
    raw_pages = raw_text.split("\x0c")
    if len(raw_pages) > 1 and not raw_pages[-1].strip():
        raw_pages = raw_pages[:-1]

    page_count = max(total_pages, len(raw_pages))
    if page_count == 0 and raw_text.strip():
        page_count = 1
        raw_pages = [raw_text]
    while len(raw_pages) < page_count:
        raw_pages.append("")

    direct_pages = 0
    ocr_pages = 0
    empty_pages = 0
    entries: Dict[int, Tuple[str, str]] = {}
    need_ocr: List[int] = []

    for idx in range(1, page_count + 1):
        if cancel_event is not None and cancel_event.is_set():
            raise GenerationCancelled("DjVu extraction cancelled")
        raw_p = raw_pages[idx - 1]
        cleaned = clean_pdf_page_text(raw_p, rejoin_hyphens=True, normalize_blanks=normalize_blanks)
        non_ws = len(re.sub(r"\s+", "", cleaned))
        if non_ws >= OCR_MIN_TEXT_CHARS:
            entries[idx] = (cleaned, "Text")
        elif auto_ocr:
            need_ocr.append(idx)
        else:
            entries[idx] = (cleaned, "Text" if cleaned else "Empty")

    if on_progress is not None and not need_ocr:
        on_progress(page_count, max(1, page_count), "Text")

    # Optional OCR fallback for scanned / image-only DjVu pages
    if need_ocr and auto_ocr:
        ddjvu_tool = tools.get("ddjvu")
        if not ddjvu_tool:
            if not any(txt for txt, _m in entries.values()):
                return (
                    "",
                    "No text layer found in this DjVu, and 'ddjvu' was not found for Auto-OCR.\n"
                    "Ensure full DjVuLibre (including ddjvu.exe) is installed and configured in Tab 4.",
                    {},
                )
        else:
            tess_cmd = (tesseract_cmd or "").strip() or detect_default_tesseract_path()
            ocr_ready, ocr_reason = check_ocr_readiness(tess_cmd)
            if not ocr_ready:
                if not any(txt for txt, _m in entries.values()):
                    return (
                        "",
                        f"This DjVu appears scanned (no embedded text layer), and Tesseract OCR is not ready: {ocr_reason}.\n"
                        "Configure Tesseract in Tab 2 to enable DjVu Auto-OCR.",
                        {},
                    )
            else:
                base_done = len(entries)
                total_span = max(1, page_count)

                def _on_ocr_page(page_num: int, raw_ocr: str, done_ocr: int) -> None:
                    cleaned_ocr = clean_pdf_page_text(
                        raw_ocr, rejoin_hyphens=True, normalize_blanks=normalize_blanks
                    )
                    entries[page_num] = (cleaned_ocr, "OCR" if cleaned_ocr else "Empty")
                    if on_progress is not None:
                        on_progress(min(total_span, base_done + done_ocr), total_span, "OCR")

                _ocr_djvu_pages(
                    path=path,
                    ddjvu_tool=ddjvu_tool,
                    page_numbers=need_ocr,
                    tesseract_cmd=tess_cmd,
                    ocr_dpi=ocr_dpi,
                    ocr_lang=ocr_lang,
                    split_spreads=split_spreads,
                    cancel_event=cancel_event,
                    on_page_done=_on_ocr_page,
                )

    chunks: List[str] = []
    for idx in sorted(entries):
        cleaned, method_used = entries[idx]
        if method_used == "OCR":
            ocr_pages += 1
        elif method_used == "Text":
            direct_pages += 1
        else:
            empty_pages += 1
        if cleaned:
            if include_section_markers:
                tag = " [OCR]" if method_used == "OCR" else ""
                chunks.append(f"--- Page {idx}{tag} ---\n{cleaned}")
            else:
                chunks.append(cleaned)

    text = "\n\n".join(chunks).strip()
    elapsed = time.perf_counter() - started
    engine_label = (
        f"DjVuLibre ddjvu + {_tesseract_engine_tag(tesseract_cmd)}"
        if ocr_pages > 0
        else "DjVuLibre djvutxt"
    )
    stats: Dict[str, object] = {
        "pages": page_count,
        "direct_pages": direct_pages,
        "ocr_pages": ocr_pages,
        "empty_pages": empty_pages,
        "seconds": elapsed,
        "dpi": int(ocr_dpi) if ocr_pages else 0,
        "lang": ocr_lang if ocr_pages else "",
        "engine": engine_label,
    }
    if not text:
        return (
            "",
            "No text layer found in this DjVu (appears to be a scanned image-only DjVu).\n"
            "Enable 'Auto-OCR for scanned DjVu pages' in Tab 4 (requires DjVuLibre ddjvu + Tesseract OCR).",
            stats,
        )
    return text, None, stats


def extract_file_text(
    path: str,
    tesseract_cmd: str = "",
    ocr_dpi: int = DEFAULT_OCR_DPI,
    ocr_lang: str = DEFAULT_OCR_LANG,
    password: str = "",
    cancel_event: Optional[threading.Event] = None,
    workers: int = 8,
    split_spreads: bool = True,
    djvulibre_path: str = "",
) -> Tuple[str, Optional[str], Dict[str, object]]:
    started = time.perf_counter()
    ext = os.path.splitext(path)[1].lower()
    try:
        if cancel_event is not None and cancel_event.is_set():
            raise GenerationCancelled("cancelled")
        if ext == ".docx":
            return (
                extract_docx_text(path),
                None,
                {
                    "pages": 0,
                    "ocr_pages": 0,
                    "seconds": time.perf_counter() - started,
                    "dpi": 0,
                    "lang": "",
                    "engine": "",
                },
            )
        if ext == ".pdf":
            return extract_pdf_text(
                path,
                tesseract_cmd,
                ocr_dpi,
                ocr_lang,
                password,
                cancel_event,
                workers=workers,
                split_spreads=split_spreads,
            )
        if ext == ".epub":
            return extract_epub_text(path, cancel_event=cancel_event)
        if ext in (".djvu", ".djv"):
            tess_eff = tesseract_cmd.strip() or detect_default_tesseract_path()
            ocr_ok, _ = check_ocr_readiness(tess_eff)
            return extract_djvu_text(
                path,
                include_section_markers=True,
                normalize_blanks=True,
                auto_ocr=ocr_ok,
                djvulibre_path=djvulibre_path,
                tesseract_cmd=tess_eff,
                ocr_dpi=ocr_dpi,
                ocr_lang=ocr_lang,
                split_spreads=split_spreads,
                cancel_event=cancel_event,
            )
        if ext in TEXT_EXTS:
            return (
                extract_plain_text(path),
                None,
                {
                    "pages": 0,
                    "ocr_pages": 0,
                    "seconds": time.perf_counter() - started,
                    "dpi": 0,
                    "lang": "",
                    "engine": "",
                },
            )
        return "", f"Unsupported file format: {ext}", {}
    except GenerationCancelled:
        raise
    except Exception as exc:
        LOG.warning("Extraction failed for %s: %s", os.path.basename(path), exc)
        return "", str(exc), {}

def build_documents_bundle(
    file_paths: Tuple[str, ...],
    tesseract_cmd: str = "",
    ocr_dpi: int = DEFAULT_OCR_DPI,
    ocr_lang: str = DEFAULT_OCR_LANG,
    passwords: Optional[Dict[str, str]] = None,
    cancel_event: Optional[threading.Event] = None,
    use_text_cache: bool = True,
    workers: int = 8,
    split_spreads: bool = True,
    djvulibre_path: str = "",
) -> Tuple[str, List[str], int]:
    """Build the prompt bundle, reusing saved text where the file is unchanged."""
    chunks: List[str] = []
    warnings: List[str] = []
    reused = 0
    passwords = passwords or {}
    for idx, path in enumerate(file_paths, start=1):
        if cancel_event is not None and cancel_event.is_set():
            raise GenerationCancelled("Document extraction cancelled")
        name = os.path.basename(path)

        content: Optional[str] = None
        err: Optional[str] = None
        stats: Dict[str, object] = {}
        cacheable = use_text_cache and os.path.splitext(path)[1].lower() in (".pdf", ".docx", ".epub", ".djvu", ".djv")
        if cacheable:
            cached = load_text_cache(path)
            if cached is not None:
                content = str(cached["text"])
                stats = dict(cached.get("meta") or {})
                reused += 1

        if content is None:
            content, err, stats = extract_file_text(
                path,
                tesseract_cmd,
                ocr_dpi,
                ocr_lang,
                password=passwords.get(path, ""),
                cancel_event=cancel_event,
                workers=workers,
                split_spreads=split_spreads,
                djvulibre_path=djvulibre_path,
            )

        if err:
            warnings.append(f"{name}: {err}")
            chunks.append(f"=== DOCUMENT {idx}: {name} [READ ERROR: {err}] ===")
            continue

        chunks.append(f"=== DOCUMENT {idx}: {name} ===\n{content}")
        if cacheable and content:
            save_text_cache(path, content, stats)
    return "\n\n".join(chunks), warnings, reused

# =============================================================================
# Word (.docx) Export Helper with Time Punch & Structured Headings
# =============================================================================


def _set_cell_shading(cell, fill_hex: str) -> None:
    shading = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{fill_hex}"/>')
    cell._tc.get_or_add_tcPr().append(shading)


def _add_page_number_footer(section, footer_label: str) -> None:
    """Right-aligned footer with a real PAGE field and a cached result run."""
    footer = section.footer
    paragraph = footer.paragraphs[0]
    paragraph.alignment = WD_ALIGN_PARAGRAPH.RIGHT

    def _run(text: str = ""):
        run = paragraph.add_run(text)
        run.font.name = "Calibri"
        run.font.size = Pt(8.5)
        run.font.color.rgb = RGBColor(0x66, 0x70, 0x85)
        return run

    _run(f"{footer_label}   |   {APP_COMPANY_FOOTER}   |   Page ")

    begin = OxmlElement("w:fldChar")
    begin.set(qn("w:fldCharType"), "begin")
    instruction = OxmlElement("w:instrText")
    instruction.set(qn("xml:space"), "preserve")
    instruction.text = " PAGE "
    separate = OxmlElement("w:fldChar")
    separate.set(qn("w:fldCharType"), "separate")
    end = OxmlElement("w:fldChar")
    end.set(qn("w:fldCharType"), "end")

    field_run = _run()
    field_run._r.append(begin)
    field_run._r.append(instruction)
    field_run._r.append(separate)

    _run("1")  # cached field result; Word refreshes it on open / print preview

    end_run = _run()
    end_run._r.append(end)

def _add_formatted_inline(paragraph, text: str) -> None:
    for token in re.compile(r"(\*\*.*?\*\*|`[^`]+`)").split(text):
        if not token:
            continue
        if token.startswith("**") and token.endswith("**") and len(token) > 4:
            r = paragraph.add_run(token[2:-2])
            r.bold = True
        elif token.startswith("`") and token.endswith("`") and len(token) > 2:
            r = paragraph.add_run(token[1:-1])
            r.font.name = "Consolas"
            r.font.size = Pt(9.5)
        else:
            paragraph.add_run(token)


def _append_markdown_body(doc, text: str) -> None:
    in_code = False
    for raw_line in text.splitlines():
        stripped = raw_line.strip()
        if stripped.startswith("```"):
            in_code = not in_code
            continue
        if in_code:
            if not stripped:
                continue
            p = doc.add_paragraph()
            p.paragraph_format.space_after = Pt(0)
            run = p.add_run(raw_line.rstrip())
            run.font.name = "Consolas"
            run.font.size = Pt(9)
            continue
        if not stripped:
            continue
        h_match = re.match(r"^(#{1,4})\s+(.*)$", stripped)
        if h_match:
            doc.add_heading(h_match.group(2).strip(), level=min(len(h_match.group(1)) + 2, 4))
            continue
        if re.match(r"^[-*_]{3,}$", stripped):
            p = doc.add_paragraph()
            p.paragraph_format.space_before = Pt(2)
            p.paragraph_format.space_after = Pt(2)
            continue
        b_match = re.match(r"^[-*\u2022]\s+(.*)$", stripped)
        if b_match:
            p = doc.add_paragraph(style="List Bullet")
            p.paragraph_format.space_after = Pt(3)
            _add_formatted_inline(p, b_match.group(1))
            continue
        n_match = re.match(r"^\d+[.)]\s+(.*)$", stripped)
        if n_match:
            p = doc.add_paragraph(style="List Number")
            p.paragraph_format.space_after = Pt(3)
            _add_formatted_inline(p, n_match.group(1))
            continue
        p = doc.add_paragraph()
        p.paragraph_format.space_after = Pt(5)
        _add_formatted_inline(p, stripped)

def export_session_to_docx(
    output_path: str,
    report_title: str,
    entries: List[ReviewEntry],
    reviewed_files: List[str],
) -> None:
    """Write the session report: metadata, source list, entries, page footer."""
    if not HAS_DOCX:
        raise RuntimeError("python-docx is not installed. Run: pip install python-docx")

    doc = docx.Document()
    normal_style = doc.styles["Normal"]
    normal_style.font.name = "Calibri"
    normal_style.font.size = Pt(10.5)
    normal_style.font.color.rgb = RGBColor(0x1F, 0x29, 0x33)

    for section in doc.sections:
        section.top_margin = Inches(0.85)
        section.bottom_margin = Inches(0.85)
        section.left_margin = Inches(0.9)
        section.right_margin = Inches(0.9)

    export_ts = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    _add_page_number_footer(doc.sections[0], f"Generated {export_ts}")

    properties = doc.core_properties
    properties.title = report_title
    properties.subject = "Local document review and AI feedback"
    properties.author = APP_COMPANY_FOOTER
    properties.comments = f"Generated by Local Document Reviewer Pro {APP_VERSION}"

    documents: List[str] = []
    for path in [*reviewed_files, *(p for entry in entries for p in entry.documents)]:
        if path not in documents:
            documents.append(path)

    models_used: List[str] = []
    for entry in entries:
        label = f"{entry.model} ({entry.context_limit:,} ctx)"
        if label not in models_used:
            models_used.append(label)
    partial_count = sum(1 for entry in entries if entry.partial)

    title_p = doc.add_heading(report_title, level=0)
    title_p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    for run in title_p.runs:
        run.font.color.rgb = RGBColor(0x0F, 0x1D, 0x36)

    meta_rows = [
        ("Report Time Punch", export_ts),
        ("Application Version", APP_VERSION),
        ("Local Model(s) Used", ", ".join(models_used) or "N/A"),
        (
            "Total Review Entries",
            f"{len(entries)}" + (f" ({partial_count} partial)" if partial_count else ""),
        ),
        ("Reviewed Documents", ", ".join(os.path.basename(p) for p in documents) or "None listed"),
    ]

    meta_table = doc.add_table(rows=len(meta_rows), cols=2)
    meta_table.style = "Table Grid"
    for row_idx, (label, value) in enumerate(meta_rows):
        row = meta_table.rows[row_idx]
        c0, c1 = row.cells[0], row.cells[1]
        c0.width = Inches(1.9)
        c1.width = Inches(4.8)
        _set_cell_shading(c0, "E6F4FA")
        r0 = c0.paragraphs[0].add_run(label)
        r0.bold = True
        r0.font.size = Pt(9.5)
        r0.font.color.rgb = RGBColor(0x0F, 0x1D, 0x36)
        r1 = c1.paragraphs[0].add_run(value)
        r1.font.size = Pt(9.5)

    doc.add_paragraph()

    if documents:
        h_docs = doc.add_heading("Source Documents Reviewed", level=1)
        for run in h_docs.runs:
            run.font.color.rgb = RGBColor(0x0F, 0x1D, 0x36)
        for path in documents:
            p = doc.add_paragraph(style="List Number")
            size_str = f" ({format_file_size(os.path.getsize(path))})" if os.path.isfile(path) else ""
            r_name = p.add_run(os.path.basename(path))
            r_name.bold = True
            p.add_run(f"{size_str} - {path}")

    h_entries = doc.add_heading("Review Log, Feedback & Expansions", level=1)
    for run in h_entries.runs:
        run.font.color.rgb = RGBColor(0x0F, 0x1D, 0x36)

    for entry in entries:
        topic_suffix = f" \u2014 {entry.topic}" if entry.topic else ""
        partial_suffix = " (partial)" if entry.partial else ""
        h_entry = doc.add_heading(
            f"Entry {entry.entry_number}: {entry.mode}{topic_suffix}{partial_suffix}", level=2
        )
        for run in h_entry.runs:
            run.font.color.rgb = RGBColor(0x02, 0x84, 0xC7)

        ts_p = doc.add_paragraph()
        ts_p.paragraph_format.space_before = Pt(0)
        ts_p.paragraph_format.space_after = Pt(6)
        ts_run = ts_p.add_run(
            f"Time Punch: {entry.timestamp}   |   Model: {entry.model}   |   "
            f"Context: {entry.context_limit:,} tokens"
        )
        ts_run.italic = True
        ts_run.font.size = Pt(9)
        ts_run.font.color.rgb = RGBColor(0x52, 0x60, 0x6D)

        q_table = doc.add_table(rows=1, cols=1)
        q_table.style = "Table Grid"
        q_cell = q_table.rows[0].cells[0]
        _set_cell_shading(q_cell, "F1F5F9")
        qp = q_cell.paragraphs[0]
        ql = qp.add_run("User Query / Request: ")
        ql.bold = True
        ql.font.color.rgb = RGBColor(0x0F, 0x1D, 0x36)
        qp.add_run(entry.query)

        doc.add_paragraph()
        resp_label = doc.add_paragraph()
        resp_label.paragraph_format.space_after = Pt(4)
        rl_run = resp_label.add_run("AI Response & Feedback:")
        rl_run.bold = True
        rl_run.font.size = Pt(11)
        rl_run.font.color.rgb = RGBColor(0x0F, 0x1D, 0x36)

        _append_markdown_body(doc, entry.response)
        doc.add_paragraph()

    doc.save(output_path)

# =============================================================================
# Ollama Execution Backends (Real HTTP Error Parsing + Streaming + LLM CLI)
# =============================================================================


def run_ollama_api_stream(
    base_url: str,
    model: str,
    num_ctx: int,
    messages: List[dict],
    cancel_event: threading.Event,
    on_chunk: Optional[Callable[[str], None]],
    timeout_sec: int = DEFAULT_TIMEOUT_SEC,
    allow_partial: bool = False,
    think: Optional[object] = None,
    on_thinking: Optional[Callable[[str], None]] = None,
) -> str:
    """Stream POST /api/chat and return the answer.

    When the caller stops the job, partial text is returned only if
    `allow_partial` is set; otherwise GenerationCancelled is raised so that a
    truncated summary can never be written to the digest cache.
    """
    url = base_url.rstrip("/") + "/api/chat"
    clean_model = normalize_ollama_model_name(model)
    payload = {
        "model": clean_model,
        "messages": messages,
        "stream": True,
        "keep_alive": "30m",
        "options": {"num_ctx": num_ctx},
    }
    if think is not None:
        payload["think"] = think if isinstance(think, (bool, str)) else bool(think)
    encoded = json.dumps(payload).encode("utf-8")
    req = urllib.request.Request(
        url, data=encoded, headers={"Content-Type": "application/json"}, method="POST"
    )

    collected: List[str] = []
    collected_thinking: List[str] = []
    cancelled = False
    try:
        with http_open(req, timeout_sec) as resp:
            for raw_line in resp:
                if cancel_event.is_set():
                    cancelled = True
                    break
                line = raw_line.decode("utf-8", errors="replace").strip()
                if not line:
                    continue
                try:
                    chunk_obj = json.loads(line)
                except json.JSONDecodeError:
                    LOG.debug("Skipping malformed stream line from %s", clean_model)
                    continue
                if not isinstance(chunk_obj, dict):
                    continue
                if chunk_obj.get("error"):
                    raise RuntimeError(f"Ollama API Error: {chunk_obj['error']}")
                message = chunk_obj.get("message")
                reasoning = (
                    message.get("thinking", "") if isinstance(message, dict) else ""
                )
                if reasoning:
                    collected_thinking.append(reasoning)
                    if on_thinking is not None:
                        on_thinking(reasoning)
                token = message.get("content", "") if isinstance(message, dict) else ""
                if token:
                    collected.append(token)
                    if on_chunk is not None:
                        on_chunk(token)
                if chunk_obj.get("done"):
                    break
    except urllib.error.HTTPError as exc:
        server_msg = ""
        try:
            raw_body = exc.read().decode("utf-8", errors="replace").strip()
            try:
                parsed = json.loads(raw_body)
                server_msg = str(parsed.get("error") or raw_body)
            except json.JSONDecodeError:
                server_msg = raw_body
        except Exception:
            pass
        LOG.error("Ollama HTTP %s for %s: %s", exc.code, clean_model, server_msg)
        detail = f"\nOllama Server Message: {server_msg}" if server_msg else ""
        hint = ""
        if exc.code == 404 or "not found" in server_msg.lower():
            hint = (
                f"\nTip: Click 'Detect' to load installed models, or run "
                f"`ollama pull {clean_model}`."
            )
        raise RuntimeError(
            f"Ollama HTTP {exc.code} ({exc.reason}) for model '{clean_model}' "
            f"(ctx={num_ctx:,}).{detail}{hint}"
        ) from exc
    except urllib.error.URLError as exc:
        LOG.error("Ollama unreachable at %s: %s", base_url, exc.reason)
        raise RuntimeError(
            f"Could not connect to Ollama at {base_url}. "
            f"Ensure Ollama is running (`ollama serve`).\nDetails: {exc.reason}"
        ) from exc
    except TimeoutError as exc:
        LOG.warning("Ollama stream timed out after %ss (%s)", timeout_sec, clean_model)
        raise RuntimeError(
            f"No data received from '{clean_model}' for {timeout_sec}s "
            f"(ctx={num_ctx:,}).\nTip: use 'Hybrid RAG (Fast Q&A)' or "
            "'Book Digest (Cached)' for very large books."
        ) from exc

    if cancelled and not allow_partial:
        raise GenerationCancelled(f"Generation cancelled for '{clean_model}'.")
    return "".join(collected).strip()

# =============================================================================
# Main Two-Tab Interactive Desktop Application
# =============================================================================


class DocReviewerProApp:
    def __init__(self, root: tk.Tk):
        global _APP_ROOT
        _APP_ROOT = root
        self.root = root
        self.root.title("Local Document Reviewer Pro")
        self.root.geometry("1240x790")
        self.root.minsize(960, 640)
        self.root.configure(bg=COLORS["bg"])

        apply_dark_titlebar(self.root)
        self.root.report_callback_exception = self._report_callback_exception

        # --- Tab 1 State (Document Reviewer + Index-Once Cache + Hybrid RAG) ---
        self.selected_files: List[str] = []
        self.session_entries: List[ReviewEntry] = []
        self.conversation_history: List[dict] = []
        self._attempt_counter: int = 0
        self._cached_doc_key: Optional[Tuple[Tuple[str, float], ...]] = None
        self._cached_doc_text: str = ""
        self._book_cache: Optional[Dict[str, object]] = None
        self._preflight_tokens: int = 0
        self._preflight_generation: int = 0
        self._cache_status_token: int = 0
        self._hover_helpers: List[HoverHelpPopup] = []

        self._active_model: str = "gemma4:12b"
        self._installed_models: List[str] = []
        self._installed_digests: Dict[str, str] = {}
        self._model_caps: Dict[str, Set[str]] = {}
        self._model_thinking: Dict[str, Dict[str, object]] = {}
        self._embed_model: Optional[str] = None
        self._model_specs: Dict[str, str] = {}
        self._model_ctx_memory: Dict[str, int] = {
            name: int(cfg["default_ctx"]) for name, cfg in MODEL_PROFILES.items()
        }
        self._model_max_ctx: Dict[str, int] = {
            name: int(cfg["max_ctx"]) for name, cfg in MODEL_PROFILES.items()
        }
        self._suppress_ctx_trace = False

        self._is_running = False
        self._closing = False
        self._cancel_event = threading.Event()
        self._run_started_at: float = 0.0
        self._phase_status: str = ""
        self._timer_after_id: Optional[str] = None
        self._ui_queue: "queue.Queue[Tuple[object, ...]]" = queue.Queue()
        self._ui_poll_id: Optional[str] = None
        self._thinking_labeled = False
        self._answer_started = False

        # --- Tab 2 State (PDF to Text Converter & Auto-OCR) ---
        self.pdf_source_path: Optional[str] = None
        self.pdf_total_pages: int = 0
        self.pdf_detected_type: str = ""
        self.pdf_last_saved_path: Optional[str] = None
        self._pdf_converting: bool = False
        self._pdf_cancel_event = threading.Event()
        self._pdf_passwords: Dict[str, str] = {}
        self._active_tab: str = "reviewer"

        # --- Tab 3 State (EPUB to Text Converter) ---
        self.epub_source_path: Optional[str] = None
        self.epub_total_sections: int = 0
        self.epub_last_saved_path: Optional[str] = None
        self._epub_converting: bool = False
        self._epub_cancel_event = threading.Event()

        # --- Tab 4 State (DjVu to Text Converter) ---
        self.djvu_source_path: Optional[str] = None
        self.djvu_total_pages: int = 0
        self.djvu_detected_type: str = ""
        self.djvu_last_saved_path: Optional[str] = None
        self._djvu_converting: bool = False
        self._djvu_cancel_event = threading.Event()

        # Styling
        self._setup_styles()

        # Build UI (pack bottom status bar BEFORE workspace so it never clips)
        self._build_header()
        self._build_tab_bar()
        self._build_status_bar()

        self.workspace_container = tk.Frame(self.root, bg=COLORS["bg"])
        self.workspace_container.pack(fill="both", expand=True, padx=12, pady=(4, 6))

        self.tab_reviewer_frame = tk.Frame(self.workspace_container, bg=COLORS["bg"])
        self.tab_pdf_frame = tk.Frame(self.workspace_container, bg=COLORS["bg"])
        self.tab_epub_frame = tk.Frame(self.workspace_container, bg=COLORS["bg"])
        self.tab_djvu_frame = tk.Frame(self.workspace_container, bg=COLORS["bg"])

        self._build_reviewer_tab(self.tab_reviewer_frame)
        self._build_pdf_converter_tab(self.tab_pdf_frame)
        self._build_epub_converter_tab(self.tab_epub_frame)
        self._build_djvu_converter_tab(self.tab_djvu_frame)

        # Default to Tab 1
        self._switch_tab("reviewer")

        # Bindings & Cleanup
        self.root.protocol("WM_DELETE_WINDOW", self._on_close)
        self.query_box.bind("<Control-Return>", lambda _e: self.start_review())

        # Load persisted user settings (Ollama URL, Tesseract path, OCR defaults, last model, geometry)
        self._apply_saved_settings()
        # Start single main-thread UI queue poller (40 ms)
        self._ui_poll_id = self.root.after(40, self._poll_ui_queue)

        # Initial checks & live Ollama model/embedding probe
        self._update_tesseract_status()
        self._update_djvu_status()
        self._check_dependencies_banner()
        self._apply_model_selection(self._active_model, announce=False)
        self.root.after(250, lambda: self.detect_models(silent=True))

    def _register_hover_help(
        self, widgets, title: str, purpose: str, function_desc: str
    ) -> None:
        widget_list = list(widgets) if isinstance(widgets, (list, tuple)) else [widgets]
        helper = HoverHelpPopup(
            widgets=widget_list,
            title=title,
            purpose=purpose,
            function_desc=function_desc,
            delay_ms=HOVER_HELP_DELAY_MS,
        )
        self._hover_helpers.append(helper)

    def _setup_styles(self) -> None:
        style = ttk.Style()
        try:
            style.theme_use("clam")
        except tk.TclError:
            pass

        self.root.option_add("*TCombobox*Listbox.background", COLORS["input_bg"])
        self.root.option_add("*TCombobox*Listbox.foreground", COLORS["text"])
        self.root.option_add("*TCombobox*Listbox.selectBackground", COLORS["primary"])
        self.root.option_add("*TCombobox*Listbox.selectForeground", COLORS["text"])
        self.root.option_add("*TCombobox*Listbox.font", ("Segoe UI", 9))

        style.configure("TFrame", background=COLORS["bg"])
        style.configure("TPanedwindow", background=COLORS["bg"])
        style.configure("Sash", sashthickness=7, gripcount=0, background=COLORS["border"])

        style.configure(
            "HC.TCombobox",
            fieldbackground=COLORS["input_bg"],
            background=COLORS["btn_sec"],
            foreground=COLORS["text"],
            arrowcolor=COLORS["cyan_bright"],
            bordercolor=COLORS["border"],
            lightcolor=COLORS["border"],
            darkcolor=COLORS["border"],
            padding=3,
        )
        style.map(
            "HC.TCombobox",
            fieldbackground=[("readonly", COLORS["input_bg"]), ("disabled", COLORS["disabled_bg"])],
            foreground=[("readonly", COLORS["text"]), ("disabled", COLORS["disabled_fg"])],
            bordercolor=[("focus", COLORS["cyan_bright"]), ("active", COLORS["cyan"])],
        )

        style.configure(
            "HC.Vertical.TScrollbar",
            background=COLORS["btn_sec"],
            troughcolor=COLORS["input_bg"],
            bordercolor=COLORS["input_bg"],
            arrowcolor=COLORS["cyan"],
            darkcolor=COLORS["btn_sec"],
            lightcolor=COLORS["btn_sec"],
            relief="flat",
        )
        style.map("HC.Vertical.TScrollbar", background=[("active", COLORS["primary"])])

        style.configure(
            "HC.Horizontal.TProgressbar",
            troughcolor=COLORS["input_bg"],
            background=COLORS["cyan_bright"],
            bordercolor=COLORS["border"],
            lightcolor=COLORS["cyan_bright"],
            darkcolor=COLORS["primary"],
        )

    def _make_entry(
        self,
        parent: tk.Widget,
        textvariable: tk.StringVar,
        width: int = 12,
        show: str = "",
    ) -> tk.Entry:
        return tk.Entry(
            parent,
            textvariable=textvariable,
            width=width,
            show=show,
            bg=COLORS["input_bg"],
            fg=COLORS["text"],
            insertbackground=COLORS["cyan_bright"],
            selectbackground=COLORS["primary"],
            selectforeground=COLORS["text"],
            disabledbackground=COLORS["disabled_bg"],
            disabledforeground=COLORS["disabled_fg"],
            relief="flat",
            highlightthickness=2,
            highlightbackground=COLORS["border"],
            highlightcolor=COLORS["cyan_bright"],
            font=("Consolas", 9, "bold"),
        )

    # =========================================================================
    # Header, Two-Tab Navigation Bar & Always-Visible Status Bar
    # =========================================================================

    def _build_header(self) -> None:
        header_wrap = tk.Frame(self.root, bg=COLORS["bg"])
        header_wrap.pack(fill="x", padx=12, pady=(8, 3))

        self.header_card = tk.Frame(header_wrap, bg=COLORS["bg"])
        self.header_card.pack(fill="x")

        self._header_canvas = tk.Canvas(
            self.header_card, bg=COLORS["bg"], highlightthickness=0, bd=0
        )
        self._header_canvas.place(x=0, y=0, relwidth=1, relheight=1)

        inner = tk.Frame(self.header_card, bg=COLORS["header_bg"], padx=14, pady=8)
        inner.pack(fill="x", padx=5, pady=5)

        left = tk.Frame(inner, bg=COLORS["header_bg"])
        left.pack(side="left")

        tk.Label(
            left,
            text="Local Document Reviewer Pro",
            bg=COLORS["header_bg"],
            fg=COLORS["text"],
            font=("Segoe UI", 13, "bold"),
        ).pack(anchor="w")

        tk.Label(
            left,
            text="Index-Once Book Cache  •  Hybrid RAG (/api/embed + BM25)  •  PDF to Text + Auto-OCR  •  Hover 4s for help",
            bg=COLORS["header_bg"],
            fg=COLORS["muted"],
            font=("Segoe UI", 8),
        ).pack(anchor="w", pady=(1, 0))

        right = tk.Frame(inner, bg=COLORS["header_bg"])
        right.pack(side="right")

        self.export_btn = RoundedButton(
            right,
            text="Export Feedback to Word (.docx)",
            command=self.export_to_word,
            bg_color=COLORS["success"],
            hover_color=COLORS["success_hover"],
            border_color=COLORS["emerald_light"],
            radius=10,
            height=34,
            width=230,
        )
        self.export_btn.pack(side="right", padx=(8, 0))
        self._register_hover_help(
            self.export_btn,
            "Export Feedback to Word (.docx)",
            "Saves your completed interactive review session into a professionally formatted Microsoft Word document.",
            "Prompts for a report heading and file path, then writes a styled .docx file with a summary table, source file list, and every Q&A/feedback entry with Time Punches.",
        )

        self.new_session_btn = RoundedButton(
            right,
            text="New Session",
            command=self.reset_session,
            bg_color=COLORS["btn_sec"],
            hover_color=COLORS["btn_sec_hover"],
            border_color=COLORS["border_bright"],
            radius=10,
            height=34,
            width=112,
        )
        self.new_session_btn.pack(side="right")
        self._register_hover_help(
            self.new_session_btn,
            "New Session",
            "Starts a clean interactive review conversation without removing your loaded source files or book cache.",
            "Clears the session transcript and resets AI conversation memory while keeping all queued documents and disk caches ready.",
        )

        def _redraw_header(_event=None):
            w = self.header_card.winfo_width()
            h = self.header_card.winfo_height()
            if w < 10 or h < 10:
                return
            self._header_canvas.delete("all")
            pts = rounded_rect_points(1.5, 1.5, w - 1.5, h - 1.5, radius=13)
            self._header_canvas.create_polygon(
                pts, fill=COLORS["header_bg"], outline=COLORS["cyan"], width=1.6
            )
            tk.Misc.lower(self._header_canvas)

        self.header_card.bind("<Configure>", _redraw_header)

    def _build_tab_bar(self) -> None:
        tab_strip = tk.Frame(self.root, bg=COLORS["bg"])
        tab_strip.pack(fill="x", padx=12, pady=(2, 2))

        self.tab_btn_reviewer = RoundedButton(
            tab_strip,
            text="1. Document Reviewer (AI)",
            command=lambda: self._switch_tab("reviewer"),
            bg_color=COLORS["primary"],
            hover_color=COLORS["primary_hover"],
            fg_color=COLORS["text"],
            border_color=COLORS["cyan_bright"],
            radius=10,
            height=32,
            width=205,
            font=("Segoe UI", 9, "bold"),
        )
        self.tab_btn_reviewer.pack(side="left", padx=(0, 6))
        self._register_hover_help(
            self.tab_btn_reviewer,
            "Workspace Tab 1 — Document Reviewer (Ollama AI)",
            "Switches to the interactive local LLM document review workspace.",
            "Index full books once into a persistent .bookcache.json file, query instantly via Hybrid RAG or Cached Book Digest, and export reports to Word.",
        )

        self.tab_btn_pdf = RoundedButton(
            tab_strip,
            text="2. PDF to Text (+ OCR)",
            command=lambda: self._switch_tab("pdf"),
            bg_color=COLORS["card_tab"],
            hover_color=COLORS["btn_sec_hover"],
            fg_color=COLORS["muted"],
            border_color=COLORS["border"],
            radius=10,
            height=32,
            width=185,
            font=("Segoe UI", 9, "bold"),
        )
        self.tab_btn_pdf.pack(side="left")
        self._register_hover_help(
            self.tab_btn_pdf,
            "Workspace Tab 2 — PDF to Text Converter",
            "Switches to the standalone PDF-to-Text conversion workspace with automatic scanned-PDF OCR.",
            "Insert any PDF book or document—the script automatically detects Digital, Scanned, or Hybrid pages and selects Direct Text or Auto-OCR before saving your .txt file.",
        )

        self.tab_btn_epub = RoundedButton(
            tab_strip,
            text="3. EPUB to Text",
            command=lambda: self._switch_tab("epub"),
            bg_color=COLORS["card_tab"],
            hover_color=COLORS["btn_sec_hover"],
            fg_color=COLORS["muted"],
            border_color=COLORS["border"],
            radius=10,
            height=32,
            width=142,
            font=("Segoe UI", 9, "bold"),
        )
        self.tab_btn_epub.pack(side="left", padx=(6, 0))
        self._register_hover_help(
            self.tab_btn_epub,
            "Workspace Tab 3 — EPUB to Text Converter",
            "Switches to the standalone EPUB-to-Text conversion workspace.",
            "Insert any EPUB book—the script extracts its XHTML spine content into clean plain text and lets you preview, edit, and save it as .txt.",
        )

        self.tab_btn_djvu = RoundedButton(
            tab_strip,
            text="4. DjVu to Text (+ OCR)",
            command=lambda: self._switch_tab("djvu"),
            bg_color=COLORS["card_tab"],
            hover_color=COLORS["btn_sec_hover"],
            fg_color=COLORS["muted"],
            border_color=COLORS["border"],
            radius=10,
            height=32,
            width=185,
            font=("Segoe UI", 9, "bold"),
        )
        self.tab_btn_djvu.pack(side="left", padx=(6, 0))
        self._register_hover_help(
            self.tab_btn_djvu,
            "Workspace Tab 4 — DjVu to Text Converter",
            "Switches to the standalone DjVu-to-Text conversion workspace with DjVuLibre + Auto-OCR support.",
            "Insert any .djvu/.djv book—the script verifies the DjVu file, detects whether it has a hidden text layer or is scanned, extracts via djvutxt or ddjvu+Tesseract OCR, and saves UTF-8 .txt.",
        )

        engine_label = PDF_BACKEND.upper() if PDF_BACKEND else "NO PDF ENGINE"
        ocr_pkg_tag = "OCR PKG OK" if (HAS_PYTESSERACT and HAS_PIL) else "OCR PKG MISSING"
        self.tab_hint_lbl = tk.Label(
            tab_strip,
            text=f"PDF: {engine_label}  •  {ocr_pkg_tag}  •  RAG: BM25",
            bg=COLORS["bg"],
            fg=COLORS["muted"],
            font=("Segoe UI", 8, "bold"),
        )
        self.tab_hint_lbl.pack(side="right", padx=(0, 4))

    def _build_status_bar(self) -> None:
        bar = tk.Frame(
            self.root,
            bg=COLORS["status_bg"],
            padx=14,
            pady=5,
            highlightthickness=1,
            highlightbackground=COLORS["border"],
        )
        bar.pack(fill="x", side="bottom")

        self.status_var = tk.StringVar(
            value="Ready. Load documents in Tab 1 (Index Once + Hybrid RAG) or convert PDFs in Tab 2."
        )
        tk.Label(
            bar,
            textvariable=self.status_var,
            bg=COLORS["status_bg"],
            fg=COLORS["text_soft"],
            font=("Segoe UI", 8, "bold"),
            anchor="w",
        ).pack(side="left", fill="x", expand=True)

        # Bottom RHS small-font Software House signature
        tk.Label(
            bar,
            text=APP_COMPANY_FOOTER,
            bg=COLORS["status_bg"],
            fg=COLORS["muted"],
            font=("Segoe UI", 8),
        ).pack(side="right", padx=(14, 0))

        self.progress = ttk.Progressbar(
            bar,
            mode="indeterminate",
            length=140,
            style="HC.Horizontal.TProgressbar",
        )
        self.progress.pack(side="right", padx=(8, 0))

    def _switch_tab(self, tab_name: str) -> None:
        HoverHelpPopup.dismiss_all()
        self._active_tab = tab_name
        for frame in (self.tab_reviewer_frame, self.tab_pdf_frame, self.tab_epub_frame, self.tab_djvu_frame):
            frame.pack_forget()

        if tab_name == "reviewer":
            self.tab_reviewer_frame.pack(fill="both", expand=True)
        elif tab_name == "pdf":
            self.tab_pdf_frame.pack(fill="both", expand=True)
        elif tab_name == "epub":
            self.tab_epub_frame.pack(fill="both", expand=True)
        elif tab_name == "djvu":
            self.tab_djvu_frame.pack(fill="both", expand=True)

        active_pdf = tab_name == "pdf"
        active_epub = tab_name == "epub"
        active_djvu = tab_name == "djvu"
        active_reviewer = tab_name == "reviewer"
        inactive_bg = COLORS["card_tab"]
        inactive_fg = COLORS["muted"]
        inactive_border = COLORS["border"]
        active_bg = COLORS["primary"]
        active_hover = COLORS["primary_hover"]
        active_fg = COLORS["text"]
        active_border = COLORS["cyan_bright"]

        self.tab_btn_reviewer.configure(
            bg_color=active_bg if active_reviewer else inactive_bg,
            hover_color=COLORS["primary_hover"] if active_reviewer else COLORS["btn_sec_hover"],
            fg_color=active_fg if active_reviewer else inactive_fg,
            border_color=active_border if active_reviewer else inactive_border,
        )
        self.tab_btn_pdf.configure(
            bg_color=active_bg if active_pdf else inactive_bg,
            hover_color=COLORS["primary_hover"] if active_pdf else COLORS["btn_sec_hover"],
            fg_color=active_fg if active_pdf else inactive_fg,
            border_color=active_border if active_pdf else inactive_border,
        )
        self.tab_btn_epub.configure(
            bg_color=active_bg if active_epub else inactive_bg,
            hover_color=COLORS["primary_hover"] if active_epub else COLORS["btn_sec_hover"],
            fg_color=active_fg if active_epub else inactive_fg,
            border_color=active_border if active_epub else inactive_border,
        )
        self.tab_btn_djvu.configure(
            bg_color=active_bg if active_djvu else inactive_bg,
            hover_color=COLORS["primary_hover"] if active_djvu else COLORS["btn_sec_hover"],
            fg_color=active_fg if active_djvu else inactive_fg,
            border_color=active_border if active_djvu else inactive_border,
        )

    def _update_top_hint_badge(self) -> None:
        engine_label = PDF_BACKEND.upper() if PDF_BACKEND else "NO PDF"
        ocr_pkg_tag = "OCR OK" if (HAS_PYTESSERACT and HAS_PIL) else "NO OCR"
        rag_tag = f"RAG: {self._embed_model} + BM25" if self._embed_model else "RAG: BM25"
        self.tab_hint_lbl.config(text=f"PDF: {engine_label}  •  {ocr_pkg_tag}  •  {rag_tag}")

    # =========================================================================
    # TAB 1: Document Reviewer Workspace
    # =========================================================================

    def _build_reviewer_tab(self, parent: tk.Frame) -> None:
        paned = ttk.PanedWindow(parent, orient=tk.HORIZONTAL)
        paned.pack(fill="both", expand=True)

        left_panel = ScrollablePanel(paned, width=400)
        paned.add(left_panel, weight=1)
        left_body = left_panel.inner

        # --- CARD 1: Source Documents & Index-Once Book Cache ---
        card_docs = RoundedCard(
            left_body,
            title="1. Source Documents & Book Index",
            badge_text="INDEX-ONCE",
            border_color=COLORS["border"],
        )
        card_docs.pack(fill="x", pady=(0, 8))
        self._register_hover_help(
            card_docs.tab_hover_widgets(),
            "Section 1 — Source Documents & Index-Once Cache",
            "Loads your reference files and manages their persistent .bookcache.json index.",
            "Index a large book once to save both its structured Book Digest and RAG passage embeddings to disk—so every future question runs in a single fast pass.",
        )
        sec_docs = card_docs.body

        btn_row1 = tk.Frame(sec_docs, bg=COLORS["surface"])
        btn_row1.pack(fill="x", pady=(0, 4))

        self.add_files_btn = RoundedButton(
            btn_row1,
            text="+ Add File(s)",
            command=self.add_files,
            bg_color=COLORS["primary"],
            hover_color=COLORS["primary_hover"],
            border_color=COLORS["cyan"],
            radius=9,
            height=29,
            width=150,
        )
        self.add_files_btn.pack(side="left", fill="x", expand=True, padx=(0, 5))

        self.add_folder_btn = RoundedButton(
            btn_row1,
            text="+ Add Folder",
            command=self.add_folder,
            bg_color=COLORS["btn_sec"],
            hover_color=COLORS["btn_sec_hover"],
            border_color=COLORS["btn_sec_border"],
            radius=9,
            height=29,
            width=150,
        )
        self.add_folder_btn.pack(side="left", fill="x", expand=True, padx=(5, 0))

        self.recursive_var = tk.BooleanVar(value=False)
        self.recursive_chk = tk.Checkbutton(
            sec_docs,
            text="Include subfolders when adding a folder",
            variable=self.recursive_var,
            bg=COLORS["surface"],
            fg=COLORS["text_soft"],
            activebackground=COLORS["surface"],
            activeforeground=COLORS["text"],
            selectcolor=COLORS["input_bg"],
            font=("Segoe UI", 8),
            anchor="w",
        )
        self.recursive_chk.pack(fill="x", pady=(0, 3))

        list_frame = tk.Frame(
            sec_docs,
            bg=COLORS["input_bg"],
            highlightthickness=2,
            highlightbackground=COLORS["border"],
        )
        list_frame.pack(fill="both", expand=True)

        list_scroll = ttk.Scrollbar(
            list_frame, orient="vertical", style="HC.Vertical.TScrollbar"
        )
        self.file_listbox = tk.Listbox(
            list_frame,
            selectmode=tk.EXTENDED,
            font=("Consolas", 9),
            bg=COLORS["input_bg"],
            fg=COLORS["text"],
            selectbackground=COLORS["primary"],
            selectforeground=COLORS["text"],
            highlightthickness=0,
            bd=0,
            yscrollcommand=list_scroll.set,
            activestyle="none",
        )
        list_scroll.config(command=self.file_listbox.yview)
        self.file_listbox.pack(side="left", fill="both", expand=True, padx=4, pady=3)
        list_scroll.pack(side="right", fill="y")

        btn_row2 = tk.Frame(sec_docs, bg=COLORS["surface"])
        btn_row2.pack(fill="x", pady=(5, 4))

        self.remove_sel_btn = RoundedButton(
            btn_row2,
            text="Remove Selected",
            command=self.remove_selected_files,
            bg_color=COLORS["btn_sec"],
            hover_color=COLORS["btn_sec_hover"],
            border_color=COLORS["btn_sec_border"],
            radius=9,
            height=27,
            width=150,
        )
        self.remove_sel_btn.pack(side="left", fill="x", expand=True, padx=(0, 5))

        self.clear_files_btn = RoundedButton(
            btn_row2,
            text="Clear All",
            command=self.clear_files,
            bg_color="#3B1D2A",
            hover_color="#5B263B",
            border_color="#F87171",
            radius=9,
            height=27,
            width=150,
        )
        self.clear_files_btn.pack(side="left", fill="x", expand=True, padx=(5, 0))

        # Index-Once Book Cache Controls
        idx_row = tk.Frame(sec_docs, bg=COLORS["surface"])
        idx_row.pack(fill="x", pady=(2, 3))

        self.index_book_btn = RoundedButton(
            idx_row,
            text="Index Book Once (Digest + RAG)",
            command=self.start_index_book,
            bg_color=COLORS["teal"],
            hover_color=COLORS["teal_hover"],
            border_color="#2DD4BF",
            radius=9,
            height=29,
            width=235,
            font=("Segoe UI", 8, "bold"),
        )
        self.index_book_btn.pack(side="left", fill="x", expand=True, padx=(0, 5))
        self._register_hover_help(
            self.index_book_btn,
            "Index Book Once (Digest + Hybrid RAG)",
            "Builds a persistent .bookcache.json file beside your book so future questions never re-scan all chapters.",
            "Splits the book into ~600-token RAG passages (embedded via Ollama /api/embed if available) AND builds a resumable structured Book Digest (summaries, names, dates, takeaways).",
        )

        self.clear_cache_btn = RoundedButton(
            idx_row,
            text="Del Cache",
            command=self.clear_book_cache,
            bg_color=COLORS["btn_sec"],
            hover_color=COLORS["btn_sec_hover"],
            border_color=COLORS["btn_sec_border"],
            radius=9,
            height=29,
            width=76,
            font=("Segoe UI", 8, "bold"),
        )
        self.clear_cache_btn.pack(side="right")
        self._register_hover_help(
            self.clear_cache_btn,
            "Delete Disk Cache",
            "Deletes the saved .bookcache.json file for the currently loaded document(s).",
            "Forces a clean rebuild the next time you click 'Index Book Once' or run a Book Digest query.",
        )

        exts_display = ", ".join(SUPPORTED_EXTS)
        self.doc_stats_lbl = tk.Label(
            sec_docs,
            text=f"0 files selected  |  Supports: {exts_display}",
            bg=COLORS["surface"],
            fg=COLORS["muted"],
            font=("Segoe UI", 8),
            anchor="w",
            justify="left",
            wraplength=360,
        )
        self.doc_stats_lbl.pack(fill="x")

        self.doc_cache_lbl = tk.Label(
            sec_docs,
            text="",
            bg=COLORS["surface"],
            fg=COLORS["cyan"],
            font=("Segoe UI", 8, "bold"),
            anchor="w",
            justify="left",
            wraplength=360,
        )
        self.doc_cache_lbl.pack(fill="x")

        self.doc_budget_lbl = tk.Label(
            sec_docs,
            text="",
            bg=COLORS["surface"],
            fg=COLORS["emerald_light"],
            font=("Segoe UI", 8, "bold"),
            anchor="w",
            justify="left",
            wraplength=360,
        )
        self.doc_budget_lbl.pack(fill="x")

        # --- CARD 2: Local Ollama LLM & Context ---
        card_cfg = RoundedCard(
            left_body,
            title="2. Local Ollama LLM & Context",
            badge_text="AUTO-SYNC",
            border_color=COLORS["border"],
        )
        card_cfg.pack(fill="x")
        self._register_hover_help(
            card_cfg.tab_hover_widgets(),
            "Section 2 — Local Ollama LLM & Context",
            "Controls which local Ollama model runs your review, detects local embedding models for Hybrid RAG, and syncs context size.",
            "Verifies installed Ollama tags on startup, syncs Context Limit automatically on model change, and highlights the active preset pill.",
        )
        sec_cfg = card_cfg.body

        quick_row = tk.Frame(sec_cfg, bg=COLORS["surface"])
        quick_row.pack(fill="x", pady=(0, 3))

        self.radio_model_var = tk.StringVar(value=self._active_model)
        self.model_radios: Dict[str, tk.Radiobutton] = {}
        for idx, (model_key, label_text) in enumerate(PRIMARY_MODELS):
            rb = tk.Radiobutton(
                quick_row,
                text=label_text,
                value=model_key,
                variable=self.radio_model_var,
                command=lambda m=model_key: self._on_radio_model_change(m),
                bg=COLORS["surface"],
                fg=COLORS["text"],
                activebackground=COLORS["surface"],
                activeforeground=COLORS["cyan_bright"],
                selectcolor=COLORS["input_bg"],
                font=("Segoe UI", 8, "bold"),
                anchor="w",
            )
            rb.pack(side="left", padx=(0, 8 if idx == 0 else 0))
            self.model_radios[model_key] = rb

        row_m = tk.Frame(sec_cfg, bg=COLORS["surface"])
        row_m.pack(fill="x", pady=(1, 3))
        tk.Label(
            row_m,
            text="Active Model:",
            width=11,
            anchor="w",
            bg=COLORS["surface"],
            fg=COLORS["text_soft"],
            font=("Segoe UI", 9),
        ).pack(side="left")

        self.model_var = tk.StringVar(value=self._active_model)
        self.model_combo = ttk.Combobox(
            row_m,
            textvariable=self.model_var,
            values=[m for m, _ in PRIMARY_MODELS],
            style="HC.TCombobox",
        )
        self.model_combo.pack(side="left", fill="x", expand=True, padx=(0, 6))
        self.model_combo.bind("<<ComboboxSelected>>", self._on_combo_model_change)
        self.model_combo.bind("<Return>", self._on_combo_model_change)
        self.model_combo.bind("<FocusOut>", self._on_combo_model_change)

        self.refresh_models_btn = RoundedButton(
            row_m,
            text="Detect",
            command=lambda: self.detect_models(silent=False),
            bg_color=COLORS["btn_sec"],
            hover_color=COLORS["btn_sec_hover"],
            border_color=COLORS["cyan"],
            radius=8,
            height=26,
            width=64,
            font=("Segoe UI", 8, "bold"),
        )
        self.refresh_models_btn.pack(side="right")

        self.model_info_lbl = tk.Label(
            sec_cfg,
            text="Context auto-updates when you switch models",
            bg=COLORS["surface"],
            fg=COLORS["cyan_bright"],
            font=("Segoe UI", 8, "bold"),
            anchor="w",
            justify="left",
            wraplength=365,
        )
        self.model_info_lbl.pack(fill="x")

        self.embed_info_lbl = tk.Label(
            sec_cfg,
            text="RAG Engine: BM25 + Phrase (probing Ollama for embedding model...)",
            bg=COLORS["surface"],
            fg=COLORS["muted"],
            font=("Segoe UI", 8),
            anchor="w",
            justify="left",
            wraplength=365,
        )
        self.embed_info_lbl.pack(fill="x", pady=(0, 4))

        row_c = tk.Frame(sec_cfg, bg=COLORS["surface"])
        row_c.pack(fill="x", pady=(0, 4))
        tk.Label(
            row_c,
            text="Context Limit:",
            width=11,
            anchor="w",
            bg=COLORS["surface"],
            fg=COLORS["text_soft"],
            font=("Segoe UI", 9),
        ).pack(side="left")

        self.ctx_var = tk.StringVar(value="65536")
        self.ctx_var.trace_add("write", self._on_ctx_manual_edit)
        self.ctx_entry = self._make_entry(row_c, self.ctx_var, width=9)
        self.ctx_entry.pack(side="left", ipady=2)

        tk.Label(
            row_c,
            text="  Timeout (s):",
            bg=COLORS["surface"],
            fg=COLORS["text_soft"],
            font=("Segoe UI", 9),
        ).pack(side="left")
        self.timeout_var = tk.StringVar(value=str(DEFAULT_TIMEOUT_SEC))
        self.timeout_entry = self._make_entry(row_c, self.timeout_var, width=6)
        self.timeout_entry.pack(side="left", padx=(4, 0), ipady=2)

        preset_row = tk.Frame(sec_cfg, bg=COLORS["surface"])
        preset_row.pack(fill="x", pady=(0, 4))
        tk.Label(
            preset_row,
            text="Presets:",
            bg=COLORS["surface"],
            fg=COLORS["muted"],
            font=("Segoe UI", 8, "bold"),
        ).pack(side="left", padx=(0, 4))

        self.preset_buttons: Dict[int, RoundedButton] = {}
        for p_label, p_val in CONTEXT_PRESETS:
            b = RoundedButton(
                preset_row,
                text=p_label,
                command=lambda v=p_val: self._set_context_preset(v),
                bg_color=COLORS["btn_sec"],
                hover_color=COLORS["primary"],
                border_color=COLORS["border"],
                radius=7,
                height=24,
                width=44,
                font=("Segoe UI", 8, "bold"),
            )
            b.pack(side="left", padx=2)
            self.preset_buttons[p_val] = b

        self.reset_ctx_btn = RoundedButton(
            preset_row,
            text="Default",
            command=self._reset_model_default_ctx,
            bg_color=COLORS["card_tab"],
            hover_color=COLORS["btn_sec_hover"],
            border_color=COLORS["cyan"],
            radius=7,
            height=24,
            width=54,
            font=("Segoe UI", 8, "bold"),
        )
        self.reset_ctx_btn.pack(side="right")

        row_u = tk.Frame(sec_cfg, bg=COLORS["surface"])
        row_u.pack(fill="x", pady=(0, 3))
        tk.Label(
            row_u,
            text="Ollama URL:",
            width=11,
            anchor="w",
            bg=COLORS["surface"],
            fg=COLORS["text_soft"],
            font=("Segoe UI", 9),
        ).pack(side="left")
        self.url_var = tk.StringVar(value=DEFAULT_OLLAMA_URL)
        self.url_entry = self._make_entry(row_u, self.url_var, width=22)
        self.url_entry.pack(side="left", fill="x", expand=True, ipady=2)

        self.keep_history_var = tk.BooleanVar(value=True)
        self.history_chk = tk.Checkbutton(
            sec_cfg,
            text="Keep conversation memory (Interactive follow-ups)",
            variable=self.keep_history_var,
            bg=COLORS["surface"],
            fg=COLORS["text_soft"],
            activebackground=COLORS["surface"],
            activeforeground=COLORS["text"],
            selectcolor=COLORS["input_bg"],
            font=("Segoe UI", 8),
            anchor="w",
        )
        self.history_chk.pack(fill="x")

        self.reasoning_var = tk.BooleanVar(value=False)
        self.reasoning_chk = tk.Checkbutton(
            sec_cfg,
            text="Reasoning (slower, deeper; off by default)",
            variable=self.reasoning_var,
            bg=COLORS["surface"],
            fg=COLORS["text_soft"],
            activebackground=COLORS["surface"],
            activeforeground=COLORS["text"],
            selectcolor=COLORS["input_bg"],
            font=("Segoe UI", 8),
            anchor="w",
        )
        self.reasoning_chk.pack(fill="x")

        # === RIGHT PANEL: Interactive Review Workspace ===
        right_panel = tk.Frame(paned, bg=COLORS["bg"])
        paned.add(right_panel, weight=3)

        card_out = RoundedCard(
            right_panel,
            title="3. Interactive Review & Feedback Session",
            badge_text="LIVE STREAM",
            border_color=COLORS["border"],
        )
        card_out.pack(fill="both", expand=True, pady=(0, 8))
        self._register_hover_help(
            card_out.tab_hover_widgets(),
            "Section 3 — Interactive Review & Feedback Session",
            "Displays the live, timestamped transcript of every query, cached-digest synthesis, Hybrid RAG answer, critique, and expansion.",
            "Streams responses token-by-token, renders Markdown headings and bold text on completion, and stores every successful entry for Word export.",
        )
        sec_out = card_out.body

        out_toolbar = tk.Frame(sec_out, bg=COLORS["surface"])
        out_toolbar.pack(fill="x", pady=(0, 6))

        self.expand_btn = RoundedButton(
            out_toolbar,
            text="Expand on Last Response",
            command=self.expand_last_response,
            bg_color=COLORS["teal"],
            hover_color=COLORS["teal_hover"],
            border_color="#2DD4BF",
            radius=9,
            height=30,
            width=185,
            state="disabled",
        )
        self.expand_btn.pack(side="left", padx=(0, 8))

        self.feedback_btn = RoundedButton(
            out_toolbar,
            text="Give Critical Feedback",
            command=self.quick_critical_feedback,
            bg_color=COLORS["btn_sec"],
            hover_color=COLORS["btn_sec_hover"],
            border_color=COLORS["cyan"],
            radius=9,
            height=30,
            width=170,
        )
        self.feedback_btn.pack(side="left", padx=(0, 8))

        self.copy_btn = RoundedButton(
            out_toolbar,
            text="Copy Last Response",
            command=self.copy_last_response,
            bg_color=COLORS["btn_sec"],
            hover_color=COLORS["btn_sec_hover"],
            border_color=COLORS["btn_sec_border"],
            radius=9,
            height=30,
            width=150,
            state="disabled",
        )
        self.copy_btn.pack(side="right")

        out_box_wrap, self.output_box = make_dark_scrolled_text(
            sec_out,
            font=("Segoe UI", 10),
            state="disabled",
            fg=COLORS["text_soft"],
            padx=12,
            pady=10,
        )
        out_box_wrap.pack(fill="both", expand=True)

        # Transcript & Markdown Tags
        self.output_box.tag_config(
            "entry_header",
            font=("Segoe UI", 10, "bold"),
            foreground=COLORS["cyan_bright"],
            background=COLORS["user_bg"],
            spacing1=8,
            spacing3=3,
        )
        self.output_box.tag_config(
            "timestamp",
            font=("Segoe UI", 8, "italic"),
            foreground=COLORS["muted"],
            background=COLORS["user_bg"],
        )
        self.output_box.tag_config(
            "user_query",
            font=("Segoe UI", 10, "bold"),
            foreground=COLORS["text"],
            background=COLORS["user_bg"],
            lmargin1=10,
            lmargin2=10,
            spacing3=8,
        )
        self.output_box.tag_config(
            "ai_label",
            font=("Segoe UI", 9, "bold"),
            foreground=COLORS["emerald_light"],
            spacing1=7,
        )
        self.output_box.tag_config(
            "ai_body",
            font=("Segoe UI", 10),
            foreground=COLORS["text_soft"],
            lmargin1=6,
            lmargin2=6,
            spacing3=3,
        )
        self.output_box.tag_config(
            "thinking",
            font=("Segoe UI", 9, "italic"),
            foreground=COLORS["muted"],
            lmargin1=12,
            lmargin2=12,
            spacing3=2,
        )
        self.output_box.tag_config(
            "md_h1",
            font=("Segoe UI", 12, "bold"),
            foreground=COLORS["cyan_bright"],
            lmargin1=6,
            spacing1=8,
            spacing3=4,
        )
        self.output_box.tag_config(
            "md_h2",
            font=("Segoe UI", 11, "bold"),
            foreground=COLORS["cyan"],
            lmargin1=6,
            spacing1=6,
            spacing3=3,
        )
        self.output_box.tag_config(
            "md_bold",
            font=("Segoe UI", 10, "bold"),
            foreground=COLORS["text"],
        )
        self.output_box.tag_config(
            "md_code",
            font=("Consolas", 9),
            foreground=COLORS["cyan_bright"],
            background=COLORS["code_bg"],
        )
        self.output_box.tag_config(
            "md_bullet",
            font=("Segoe UI", 10),
            foreground=COLORS["text_soft"],
            lmargin1=16,
            lmargin2=28,
            spacing3=2,
        )
        self.output_box.tag_config(
            "chunk_progress",
            font=("Consolas", 8),
            foreground=COLORS["cyan"],
            lmargin1=10,
        )
        self.output_box.tag_config(
            "system_note",
            font=("Segoe UI", 9, "italic"),
            foreground=COLORS["sys_fg"],
            background=COLORS["sys_bg"],
            spacing1=4,
            spacing3=4,
        )
        self.output_box.tag_config(
            "error_text",
            font=("Segoe UI", 9, "bold"),
            foreground=COLORS["error_fg"],
        )
        self.output_box.tag_config(
            "divider",
            font=("Segoe UI", 8),
            foreground=COLORS["border"],
        )

        # --- CARD 4: Ask a Question, Focus Topic, Strategy & Follow-Up ---
        card_query = RoundedCard(
            right_panel,
            title="4. Ask a Question, Focus Topic, or Follow-Up",
            badge_text="CTRL+ENTER",
            border_color=COLORS["border"],
        )
        card_query.pack(fill="x")
        self._register_hover_help(
            card_query.tab_hover_widgets(),
            "Section 4 — Question, Mode & Smart Routing Strategy",
            "Routes every question to the fastest accurate retrieval path without re-scanning your book.",
            "• Auto (Smart Routing): Specific Q&A -> Hybrid RAG (~5-15s); Whole-book summary/names -> Cached Book Digest (~10-20s after 1st build); Deep topic -> Digest + Hybrid RAG.",
        )
        sec_query = card_query.body

        controls_row = tk.Frame(sec_query, bg=COLORS["surface"])
        controls_row.pack(fill="x", pady=(0, 6))

        tk.Label(
            controls_row,
            text="Mode:",
            bg=COLORS["surface"],
            fg=COLORS["text_soft"],
            font=("Segoe UI", 9, "bold"),
        ).pack(side="left")

        self.mode_var = tk.StringVar(value="Custom Question / Query")
        self.mode_combo = ttk.Combobox(
            controls_row,
            textvariable=self.mode_var,
            values=list(PROMPT_MODES.keys()),
            state="readonly",
            width=21,
            style="HC.TCombobox",
        )
        self.mode_combo.pack(side="left", padx=(4, 10))

        tk.Label(
            controls_row,
            text="Strategy:",
            bg=COLORS["surface"],
            fg=COLORS["text_soft"],
            font=("Segoe UI", 9, "bold"),
        ).pack(side="left")

        self.strategy_var = tk.StringVar(value="Auto (Smart Routing)")
        self.strategy_combo = ttk.Combobox(
            controls_row,
            textvariable=self.strategy_var,
            values=DOC_STRATEGIES,
            state="readonly",
            width=21,
            style="HC.TCombobox",
        )
        self.strategy_combo.pack(side="left", padx=(4, 10))
        self._register_hover_help(
            self.strategy_combo,
            "Document Retrieval Strategy",
            "Choose automatic intent routing or force a specific retrieval engine.",
            "• Auto (Smart Routing): Picks Direct, Hybrid RAG, Cached Book Digest, or Digest + RAG.\n"
            "• Hybrid RAG (Fast Q&A): Semantic /api/embed + BM25 verbatim passages (~5-15s).\n"
            "• Book Digest (Cached): Single pass over .bookcache.json digest.\n"
            "• Digest + Hybrid RAG: Overview + verbatim passages combined.",
        )

        tk.Label(
            controls_row,
            text="Topic:",
            bg=COLORS["surface"],
            fg=COLORS["text_soft"],
            font=("Segoe UI", 9, "bold"),
        ).pack(side="left")

        self.topic_var = tk.StringVar(value="")
        self.topic_entry = self._make_entry(controls_row, self.topic_var, width=15)
        self.topic_entry.pack(side="left", fill="x", expand=True, padx=(4, 0), ipady=2)

        query_wrap, self.query_box = make_dark_scrolled_text(
            sec_query,
            font=("Segoe UI", 10),
            height=3,
            state="normal",
            fg=COLORS["text"],
            padx=10,
            pady=6,
        )
        query_wrap.pack(fill="x", pady=(0, 7))
        self.query_box.insert(
            "1.0",
            "Summarize these documents, highlight the most important takeaways, and list key names.",
        )

        action_row = tk.Frame(sec_query, bg=COLORS["surface"])
        action_row.pack(fill="x")

        self.run_btn = RoundedButton(
            action_row,
            text="Run Review / Ask Question",
            command=self.start_review,
            bg_color=COLORS["primary"],
            hover_color=COLORS["primary_hover"],
            border_color=COLORS["cyan_bright"],
            radius=10,
            height=35,
            width=420,
            font=("Segoe UI", 10, "bold"),
        )
        self.run_btn.pack(side="left", fill="x", expand=True, padx=(0, 8))

        self.cancel_btn = RoundedButton(
            action_row,
            text="Stop",
            command=self.cancel_review,
            bg_color=COLORS["danger"],
            hover_color=COLORS["danger_hover"],
            border_color="#FCA5A5",
            radius=10,
            height=35,
            width=92,
            font=("Segoe UI", 10, "bold"),
            state="disabled",
        )
        self.cancel_btn.pack(side="right")

    # =========================================================================
    # TAB 2: PDF to Text Converter Workspace (Auto-Detect & Auto-OCR)
    # =========================================================================

    def _build_pdf_converter_tab(self, parent: tk.Frame) -> None:
        paned = ttk.PanedWindow(parent, orient=tk.HORIZONTAL)
        paned.pack(fill="both", expand=True)

        left_panel = ScrollablePanel(paned, width=430)
        paned.add(left_panel, weight=1)
        left_body = left_panel.inner

        card_pdf_in = RoundedCard(
            left_body,
            title="1. PDF Source, Auto-Process & OCR",
            badge_text="AUTO-DETECT",
            border_color=COLORS["border"],
        )
        card_pdf_in.pack(fill="x")
        sec_in = card_pdf_in.body

        pick_row = tk.Frame(sec_in, bg=COLORS["surface"])
        pick_row.pack(fill="x", pady=(0, 5))

        self.pdf_browse_btn = RoundedButton(
            pick_row,
            text="+ Insert PDF File",
            command=self.pdf_select_file,
            bg_color=COLORS["primary"],
            hover_color=COLORS["primary_hover"],
            border_color=COLORS["cyan_bright"],
            radius=9,
            height=32,
            width=215,
        )
        self.pdf_browse_btn.pack(side="left", fill="x", expand=True, padx=(0, 6))

        self.pdf_clear_file_btn = RoundedButton(
            pick_row,
            text="Clear",
            command=self.pdf_clear_all,
            bg_color="#3B1D2A",
            hover_color="#5B263B",
            border_color="#F87171",
            radius=9,
            height=32,
            width=76,
        )
        self.pdf_clear_file_btn.pack(side="right")

        info_box = tk.Frame(
            sec_in,
            bg=COLORS["input_bg"],
            highlightthickness=2,
            highlightbackground=COLORS["border"],
            padx=10,
            pady=6,
        )
        info_box.pack(fill="x", pady=(0, 6))

        self.pdf_file_name_lbl = tk.Label(
            info_box,
            text="No PDF file selected",
            bg=COLORS["input_bg"],
            fg=COLORS["text"],
            font=("Segoe UI", 10, "bold"),
            anchor="w",
            justify="left",
            wraplength=375,
        )
        self.pdf_file_name_lbl.pack(fill="x")

        self.pdf_file_meta_lbl = tk.Label(
            info_box,
            text="Click '+ Insert PDF File' to choose a PDF book or document.",
            bg=COLORS["input_bg"],
            fg=COLORS["muted"],
            font=("Segoe UI", 8),
            anchor="w",
            justify="left",
            wraplength=375,
        )
        self.pdf_file_meta_lbl.pack(fill="x", pady=(2, 0))

        self.pdf_process_lbl = tk.Label(
            info_box,
            text="Auto-Selected Process: Waiting for PDF...",
            bg=COLORS["input_bg"],
            fg=COLORS["cyan_bright"],
            font=("Segoe UI", 8, "bold"),
            anchor="w",
            justify="left",
            wraplength=375,
        )
        self.pdf_process_lbl.pack(fill="x", pady=(3, 0))

        range_row = tk.Frame(sec_in, bg=COLORS["surface"])
        range_row.pack(fill="x", pady=(0, 4))

        self.pdf_all_pages_var = tk.BooleanVar(value=True)
        self.pdf_all_pages_chk = tk.Checkbutton(
            range_row,
            text="All pages",
            variable=self.pdf_all_pages_var,
            command=self._pdf_toggle_page_range,
            bg=COLORS["surface"],
            fg=COLORS["text_soft"],
            activebackground=COLORS["surface"],
            activeforeground=COLORS["text"],
            selectcolor=COLORS["input_bg"],
            font=("Segoe UI", 9, "bold"),
        )
        self.pdf_all_pages_chk.pack(side="left", padx=(0, 10))

        tk.Label(range_row, text="From:", bg=COLORS["surface"], fg=COLORS["text_soft"], font=("Segoe UI", 9)).pack(side="left")
        self.pdf_start_page_var = tk.StringVar(value="1")
        self.pdf_start_entry = self._make_entry(range_row, self.pdf_start_page_var, width=6)
        self.pdf_start_entry.pack(side="left", padx=(4, 10), ipady=2)

        tk.Label(range_row, text="To:", bg=COLORS["surface"], fg=COLORS["text_soft"], font=("Segoe UI", 9)).pack(side="left")
        self.pdf_end_page_var = tk.StringVar(value="")
        self.pdf_end_entry = self._make_entry(range_row, self.pdf_end_page_var, width=6)
        self.pdf_end_entry.pack(side="left", padx=(4, 0), ipady=2)
        self._pdf_toggle_page_range()

        self.pdf_page_markers_var = tk.BooleanVar(value=True)
        self.pdf_markers_chk = tk.Checkbutton(
            sec_in, text="Insert page dividers (--- Page N ---)", variable=self.pdf_page_markers_var,
            bg=COLORS["surface"], fg=COLORS["text_soft"], activebackground=COLORS["surface"],
            activeforeground=COLORS["text"], selectcolor=COLORS["input_bg"], font=("Segoe UI", 8), anchor="w",
        )
        self.pdf_markers_chk.pack(fill="x")

        self.pdf_rejoin_hyphens_var = tk.BooleanVar(value=True)
        self.pdf_hyphens_chk = tk.Checkbutton(
            sec_in, text="Rejoin hyphenated words across line breaks", variable=self.pdf_rejoin_hyphens_var,
            bg=COLORS["surface"], fg=COLORS["text_soft"], activebackground=COLORS["surface"],
            activeforeground=COLORS["text"], selectcolor=COLORS["input_bg"], font=("Segoe UI", 8), anchor="w",
        )
        self.pdf_hyphens_chk.pack(fill="x")

        self.pdf_normalize_blanks_var = tk.BooleanVar(value=True)
        self.pdf_blanks_chk = tk.Checkbutton(
            sec_in, text="Normalize excessive blank lines", variable=self.pdf_normalize_blanks_var,
            bg=COLORS["surface"], fg=COLORS["text_soft"], activebackground=COLORS["surface"],
            activeforeground=COLORS["text"], selectcolor=COLORS["input_bg"], font=("Segoe UI", 8), anchor="w",
        )
        self.pdf_blanks_chk.pack(fill="x", pady=(0, 5))

        ocr_box = tk.Frame(
            sec_in, bg=COLORS["card_tab"], highlightthickness=1, highlightbackground=COLORS["border"], padx=9, pady=6
        )
        ocr_box.pack(fill="x", pady=(0, 6))

        ocr_top = tk.Frame(ocr_box, bg=COLORS["card_tab"])
        ocr_top.pack(fill="x")

        self.pdf_auto_ocr_var = tk.BooleanVar(value=False)
        self.pdf_auto_ocr_chk = tk.Checkbutton(
            ocr_top, text="Auto-OCR for scanned pages", variable=self.pdf_auto_ocr_var,
            command=self._on_auto_ocr_manual_toggle, bg=COLORS["card_tab"], fg=COLORS["text"],
            activebackground=COLORS["card_tab"], activeforeground=COLORS["cyan_bright"],
            selectcolor=COLORS["input_bg"], font=("Segoe UI", 9, "bold"), anchor="w",
        )
        self.pdf_auto_ocr_chk.pack(side="left")

        tk.Label(ocr_top, text="Lang:", bg=COLORS["card_tab"], fg=COLORS["muted"], font=("Segoe UI", 8, "bold")).pack(side="right", padx=(6, 2))
        self.ocr_lang_var = tk.StringVar(value=DEFAULT_OCR_LANG)
        self.ocr_lang_entry = self._make_entry(ocr_top, self.ocr_lang_var, width=5)
        self.ocr_lang_entry.pack(side="right", ipady=1)

        tk.Label(ocr_top, text="DPI:", bg=COLORS["card_tab"], fg=COLORS["muted"], font=("Segoe UI", 8, "bold")).pack(side="right", padx=(6, 2))
        self.ocr_dpi_var = tk.StringVar(value=str(DEFAULT_OCR_DPI))
        self.ocr_dpi_entry = self._make_entry(ocr_top, self.ocr_dpi_var, width=4)
        self.ocr_dpi_entry.pack(side="right", ipady=1)

        tk.Label(
            ocr_top,
            text="Workers:",
            bg=COLORS["card_tab"],
            fg=COLORS["muted"],
            font=("Segoe UI", 8, "bold"),
        ).pack(side="right", padx=(6, 2))
        self.ocr_workers_var = tk.StringVar(value="8")
        self.ocr_workers_entry = self._make_entry(ocr_top, self.ocr_workers_var, width=3)
        self.ocr_workers_entry.pack(side="right", ipady=1)

        self.split_spreads_var = tk.BooleanVar(value=True)
        self.pdf_spreads_chk = tk.Checkbutton(
            ocr_box,
            text="Two-page spreads: auto-split each scanned spread",
            variable=self.split_spreads_var,
            bg=COLORS["card_tab"],
            fg=COLORS["text_soft"],
            activebackground=COLORS["card_tab"],
            activeforeground=COLORS["text"],
            selectcolor=COLORS["input_bg"],
            font=("Segoe UI", 8),
            anchor="w",
        )
        self.pdf_spreads_chk.pack(fill="x", pady=(4, 0))

        tess_label_row = tk.Frame(ocr_box, bg=COLORS["card_tab"])
        tess_label_row.pack(fill="x", pady=(4, 2))
        tk.Label(tess_label_row, text="Tesseract Path (Windows):", bg=COLORS["card_tab"], fg=COLORS["text_soft"], font=("Segoe UI", 8, "bold")).pack(side="left")
        self.tess_status_lbl = tk.Label(tess_label_row, text="", bg=COLORS["card_tab"], fg=COLORS["emerald_light"], font=("Segoe UI", 8, "bold"))
        self.tess_status_lbl.pack(side="right")

        tess_row = tk.Frame(ocr_box, bg=COLORS["card_tab"])
        tess_row.pack(fill="x")

        self.tesseract_path_var = tk.StringVar(value=detect_default_tesseract_path())
        self.tesseract_path_var.trace_add("write", lambda *_a: self._update_tesseract_status())
        self.tesseract_path_entry = self._make_entry(tess_row, self.tesseract_path_var, width=28)
        self.tesseract_path_entry.pack(side="left", fill="x", expand=True, padx=(0, 6), ipady=2)

        self.tess_browse_btn = RoundedButton(
            tess_row, text="Browse", command=self.browse_tesseract_exe,
            bg_color=COLORS["btn_sec"], hover_color=COLORS["btn_sec_hover"],
            border_color=COLORS["cyan"], radius=8, height=25, width=64, font=("Segoe UI", 8, "bold"),
        )
        self.tess_browse_btn.pack(side="right")

        pwd_row = tk.Frame(sec_in, bg=COLORS["surface"])
        pwd_row.pack(fill="x", pady=(0, 6))
        tk.Label(pwd_row, text="PDF Password (if locked):", bg=COLORS["surface"], fg=COLORS["text_soft"], font=("Segoe UI", 8)).pack(side="left")
        self.pdf_password_var = tk.StringVar(value="")
        self.pdf_password_entry = self._make_entry(pwd_row, self.pdf_password_var, width=16, show="*")
        self.pdf_password_entry.pack(side="right", fill="x", expand=True, padx=(8, 0), ipady=2)
        self.pdf_password_entry.bind("<Return>", lambda _e: self._reinspect_current_pdf())

        prog_frame = tk.Frame(sec_in, bg=COLORS["surface"])
        prog_frame.pack(fill="x", pady=(0, 6))

        self.pdf_progress_lbl = tk.Label(prog_frame, text="Conversion progress: Idle", bg=COLORS["surface"], fg=COLORS["muted"], font=("Segoe UI", 8, "bold"), anchor="w")
        self.pdf_progress_lbl.pack(fill="x", pady=(0, 2))

        self.pdf_progress_bar = ttk.Progressbar(prog_frame, mode="determinate", maximum=100, value=0, style="HC.Horizontal.TProgressbar")
        self.pdf_progress_bar.pack(fill="x")

        conv_row = tk.Frame(sec_in, bg=COLORS["surface"])
        conv_row.pack(fill="x", pady=(0, 6))

        self.pdf_convert_btn = RoundedButton(
            conv_row, text="Convert PDF to Text", command=self.pdf_start_conversion,
            bg_color=COLORS["primary"], hover_color=COLORS["primary_hover"],
            border_color=COLORS["cyan_bright"], radius=9, height=34, width=235, font=("Segoe UI", 10, "bold"),
        )
        self.pdf_convert_btn.pack(side="left", fill="x", expand=True, padx=(0, 6))

        self.pdf_stop_btn = RoundedButton(
            conv_row, text="Stop", command=self.pdf_cancel_conversion,
            bg_color=COLORS["danger"], hover_color=COLORS["danger_hover"],
            border_color="#FCA5A5", radius=9, height=34, width=72, font=("Segoe UI", 9, "bold"), state="disabled",
        )
        self.pdf_stop_btn.pack(side="right")

        self.pdf_save_btn = RoundedButton(
            sec_in, text="Save Converted Text (.txt)...", command=self.pdf_save_text_file,
            bg_color=COLORS["success"], hover_color=COLORS["success_hover"],
            border_color=COLORS["emerald_light"], radius=9, height=32, width=320, font=("Segoe UI", 9, "bold"), state="disabled",
        )
        self.pdf_save_btn.pack(fill="x", pady=(0, 5))

        self.pdf_send_reviewer_btn = RoundedButton(
            sec_in, text="Send Saved .txt to Document Reviewer", command=self.pdf_send_to_reviewer,
            bg_color=COLORS["teal"], hover_color=COLORS["teal_hover"],
            border_color="#2DD4BF", radius=9, height=30, width=320, font=("Segoe UI", 9, "bold"), state="disabled",
        )
        self.pdf_send_reviewer_btn.pack(fill="x", pady=(0, 4))

        self.pdf_stats_lbl = tk.Label(
            sec_in, text="Ready to convert digital or scanned PDF files to plain text (.txt).",
            bg=COLORS["surface"], fg=COLORS["muted"], font=("Segoe UI", 8), anchor="w", justify="left", wraplength=385,
        )
        self.pdf_stats_lbl.pack(fill="x")

        # === RIGHT PANEL: Converted Text Preview ===
        right_panel = tk.Frame(paned, bg=COLORS["bg"])
        paned.add(right_panel, weight=3)

        card_pdf_out = RoundedCard(
            right_panel,
            title="2. Converted Text Preview (Editable Before Saving)",
            badge_text="UTF-8 TXT",
            border_color=COLORS["border"],
        )
        card_pdf_out.pack(fill="both", expand=True)
        sec_out = card_pdf_out.body

        pdf_toolbar = tk.Frame(sec_out, bg=COLORS["surface"])
        pdf_toolbar.pack(fill="x", pady=(0, 6))

        self.pdf_save_top_btn = RoundedButton(
            pdf_toolbar, text="Save as .txt...", command=self.pdf_save_text_file,
            bg_color=COLORS["success"], hover_color=COLORS["success_hover"],
            border_color=COLORS["emerald_light"], radius=9, height=29, width=126, state="disabled",
        )
        self.pdf_save_top_btn.pack(side="left", padx=(0, 8))

        self.pdf_copy_btn = RoundedButton(
            pdf_toolbar, text="Copy All Text", command=self.pdf_copy_text,
            bg_color=COLORS["btn_sec"], hover_color=COLORS["btn_sec_hover"],
            border_color=COLORS["btn_sec_border"], radius=9, height=29, width=120, state="disabled",
        )
        self.pdf_copy_btn.pack(side="left", padx=(0, 8))

        self.pdf_preview_stats_lbl = tk.Label(
            pdf_toolbar, text="0 words  |  0 characters",
            bg=COLORS["surface"], fg=COLORS["cyan"], font=("Segoe UI", 8, "bold"),
        )
        self.pdf_preview_stats_lbl.pack(side="right")

        preview_wrap, self.pdf_preview_box = make_dark_scrolled_text(
            sec_out, font=("Consolas", 10), state="normal", fg=COLORS["text_soft"], padx=12, pady=10,
        )
        preview_wrap.pack(fill="both", expand=True)
        self.pdf_preview_box.insert(
            "1.0",
            "Insert any PDF file on the left.\n"
            "The app will automatically detect Digital, Scanned (Image-Based), or Hybrid PDFs "
            "and select Direct Text Extraction or Auto-OCR automatically.\n\n"
            "Click 'Convert PDF to Text' to preview the extracted text here, then save it as .txt anywhere.",
        )

    def _build_epub_converter_tab(self, parent: tk.Frame) -> None:
        paned = ttk.PanedWindow(parent, orient=tk.HORIZONTAL)
        paned.pack(fill="both", expand=True)

        left_panel = ScrollablePanel(paned, width=430)
        paned.add(left_panel, weight=1)
        left_body = left_panel.inner

        card_epub_in = RoundedCard(
            left_body,
            title="1. EPUB Source & Text Extraction",
            badge_text="SPINE",
            border_color=COLORS["border"],
        )
        card_epub_in.pack(fill="x")
        sec_in = card_epub_in.body

        pick_row = tk.Frame(sec_in, bg=COLORS["surface"])
        pick_row.pack(fill="x", pady=(0, 5))

        self.epub_browse_btn = RoundedButton(
            pick_row,
            text="+ Insert EPUB File",
            command=self.epub_select_file,
            bg_color=COLORS["primary"],
            hover_color=COLORS["primary_hover"],
            border_color=COLORS["cyan_bright"],
            radius=9,
            height=32,
            width=215,
        )
        self.epub_browse_btn.pack(side="left", fill="x", expand=True, padx=(0, 6))

        self.epub_clear_file_btn = RoundedButton(
            pick_row,
            text="Clear",
            command=self.epub_clear_all,
            bg_color="#3B1D2A",
            hover_color="#5B263B",
            border_color="#F87171",
            radius=9,
            height=32,
            width=76,
        )
        self.epub_clear_file_btn.pack(side="right")

        info_box = tk.Frame(
            sec_in,
            bg=COLORS["input_bg"],
            highlightthickness=2,
            highlightbackground=COLORS["border"],
            padx=10,
            pady=6,
        )
        info_box.pack(fill="x", pady=(0, 6))

        self.epub_file_name_lbl = tk.Label(
            info_box,
            text="No EPUB file selected",
            bg=COLORS["input_bg"],
            fg=COLORS["text"],
            font=("Segoe UI", 10, "bold"),
            anchor="w",
            justify="left",
            wraplength=375,
        )
        self.epub_file_name_lbl.pack(fill="x")

        self.epub_file_meta_lbl = tk.Label(
            info_box,
            text="Click '+ Insert EPUB File' to choose an EPUB book.",
            bg=COLORS["input_bg"],
            fg=COLORS["muted"],
            font=("Segoe UI", 8),
            anchor="w",
            justify="left",
            wraplength=375,
        )
        self.epub_file_meta_lbl.pack(fill="x", pady=(2, 0))

        self.epub_process_lbl = tk.Label(
            info_box,
            text="Auto-Selected Process: Waiting for EPUB...",
            bg=COLORS["input_bg"],
            fg=COLORS["cyan_bright"],
            font=("Segoe UI", 8, "bold"),
            anchor="w",
            justify="left",
            wraplength=375,
        )
        self.epub_process_lbl.pack(fill="x", pady=(3, 0))

        opts_box = tk.Frame(sec_in, bg=COLORS["surface"], padx=4, pady=4)
        opts_box.pack(fill="x", pady=(0, 6))

        self.epub_markers_var = tk.BooleanVar(value=True)
        self.epub_markers_chk = tk.Checkbutton(
            opts_box,
            text="Insert section dividers (--- Section N ---)",
            variable=self.epub_markers_var,
            bg=COLORS["surface"],
            fg=COLORS["text_soft"],
            activebackground=COLORS["surface"],
            activeforeground=COLORS["text"],
            selectcolor=COLORS["input_bg"],
            font=("Segoe UI", 8),
            anchor="w",
        )
        self.epub_markers_chk.pack(fill="x")

        self.epub_normalize_var = tk.BooleanVar(value=True)
        self.epub_normalize_chk = tk.Checkbutton(
            opts_box,
            text="Normalize excessive blank lines",
            variable=self.epub_normalize_var,
            bg=COLORS["surface"],
            fg=COLORS["text_soft"],
            activebackground=COLORS["surface"],
            activeforeground=COLORS["text"],
            selectcolor=COLORS["input_bg"],
            font=("Segoe UI", 8),
            anchor="w",
        )
        self.epub_normalize_chk.pack(fill="x", pady=(0, 4))

        prog_frame = tk.Frame(sec_in, bg=COLORS["surface"])
        prog_frame.pack(fill="x", pady=(0, 6))

        self.epub_progress_lbl = tk.Label(
            prog_frame,
            text="Conversion progress: Idle",
            bg=COLORS["surface"],
            fg=COLORS["muted"],
            font=("Segoe UI", 8, "bold"),
            anchor="w",
        )
        self.epub_progress_lbl.pack(fill="x", pady=(0, 2))

        self.epub_progress_bar = ttk.Progressbar(
            prog_frame,
            mode="determinate",
            maximum=100,
            value=0,
            style="HC.Horizontal.TProgressbar",
        )
        self.epub_progress_bar.pack(fill="x")

        conv_row = tk.Frame(sec_in, bg=COLORS["surface"])
        conv_row.pack(fill="x", pady=(0, 6))

        self.epub_convert_btn = RoundedButton(
            conv_row,
            text="Convert EPUB to Text",
            command=self.epub_start_conversion,
            bg_color=COLORS["primary"],
            hover_color=COLORS["primary_hover"],
            border_color=COLORS["cyan_bright"],
            radius=9,
            height=34,
            width=235,
            font=("Segoe UI", 10, "bold"),
        )
        self.epub_convert_btn.pack(side="left", fill="x", expand=True, padx=(0, 6))

        self.epub_stop_btn = RoundedButton(
            conv_row,
            text="Stop",
            command=self.epub_cancel_conversion,
            bg_color=COLORS["danger"],
            hover_color=COLORS["danger_hover"],
            border_color="#FCA5A5",
            radius=9,
            height=34,
            width=72,
            font=("Segoe UI", 9, "bold"),
            state="disabled",
        )
        self.epub_stop_btn.pack(side="right")

        self.epub_save_btn = RoundedButton(
            sec_in,
            text="Save Converted Text (.txt)...",
            command=self.epub_save_text_file,
            bg_color=COLORS["success"],
            hover_color=COLORS["success_hover"],
            border_color=COLORS["emerald_light"],
            radius=9,
            height=32,
            width=320,
            font=("Segoe UI", 9, "bold"),
            state="disabled",
        )
        self.epub_save_btn.pack(fill="x", pady=(0, 5))

        self.epub_send_reviewer_btn = RoundedButton(
            sec_in,
            text="Send Saved .txt to Document Reviewer",
            command=self.epub_send_to_reviewer,
            bg_color=COLORS["teal"],
            hover_color=COLORS["teal_hover"],
            border_color="#2DD4BF",
            radius=9,
            height=30,
            width=320,
            font=("Segoe UI", 9, "bold"),
            state="disabled",
        )
        self.epub_send_reviewer_btn.pack(fill="x", pady=(0, 4))

        self.epub_stats_lbl = tk.Label(
            sec_in,
            text="Ready to convert EPUB books to plain text (.txt).",
            bg=COLORS["surface"],
            fg=COLORS["muted"],
            font=("Segoe UI", 8),
            anchor="w",
            justify="left",
            wraplength=385,
        )
        self.epub_stats_lbl.pack(fill="x")

        right_panel = tk.Frame(paned, bg=COLORS["bg"])
        paned.add(right_panel, weight=3)

        card_epub_out = RoundedCard(
            right_panel,
            title="2. Converted Text Preview (Editable Before Saving)",
            badge_text="UTF-8 TXT",
            border_color=COLORS["border"],
        )
        card_epub_out.pack(fill="both", expand=True)
        sec_out = card_epub_out.body

        epub_toolbar = tk.Frame(sec_out, bg=COLORS["surface"])
        epub_toolbar.pack(fill="x", pady=(0, 6))

        self.epub_save_top_btn = RoundedButton(
            epub_toolbar,
            text="Save as .txt...",
            command=self.epub_save_text_file,
            bg_color=COLORS["success"],
            hover_color=COLORS["success_hover"],
            border_color=COLORS["emerald_light"],
            radius=9,
            height=29,
            width=126,
            state="disabled",
        )
        self.epub_save_top_btn.pack(side="left", padx=(0, 8))

        self.epub_copy_btn = RoundedButton(
            epub_toolbar,
            text="Copy All Text",
            command=self.epub_copy_text,
            bg_color=COLORS["btn_sec"],
            hover_color=COLORS["btn_sec_hover"],
            border_color=COLORS["btn_sec_border"],
            radius=9,
            height=29,
            width=120,
            state="disabled",
        )
        self.epub_copy_btn.pack(side="left", padx=(0, 8))

        self.epub_preview_stats_lbl = tk.Label(
            epub_toolbar,
            text="0 words  |  0 characters",
            bg=COLORS["surface"],
            fg=COLORS["cyan"],
            font=("Segoe UI", 8, "bold"),
        )
        self.epub_preview_stats_lbl.pack(side="right")

        preview_wrap, self.epub_preview_box = make_dark_scrolled_text(
            sec_out, font=("Consolas", 10), state="normal", fg=COLORS["text_soft"], padx=12, pady=10,
        )
        preview_wrap.pack(fill="both", expand=True)
        self.epub_preview_box.insert(
            "1.0",
            "Insert any EPUB file on the left.\n"
            "The app will extract its XHTML spine content into clean plain text.\n\n"
            "Click 'Convert EPUB to Text' to preview the extracted text here, "
            "then save it as .txt anywhere.",
        )

    def _build_djvu_converter_tab(self, parent: tk.Frame) -> None:
        paned = ttk.PanedWindow(parent, orient=tk.HORIZONTAL)
        paned.pack(fill="both", expand=True)

        left_panel = ScrollablePanel(paned, width=430)
        paned.add(left_panel, weight=1)
        left_body = left_panel.inner

        card_djvu_in = RoundedCard(
            left_body,
            title="1. DjVu Source, Auto-Process & OCR",
            badge_text="DJVULIBRE",
            border_color=COLORS["border"],
        )
        card_djvu_in.pack(fill="x")
        sec_in = card_djvu_in.body

        pick_row = tk.Frame(sec_in, bg=COLORS["surface"])
        pick_row.pack(fill="x", pady=(0, 5))

        self.djvu_browse_btn = RoundedButton(
            pick_row,
            text="+ Insert DjVu File",
            command=self.djvu_select_file,
            bg_color=COLORS["primary"],
            hover_color=COLORS["primary_hover"],
            border_color=COLORS["cyan_bright"],
            radius=9,
            height=32,
            width=215,
        )
        self.djvu_browse_btn.pack(side="left", fill="x", expand=True, padx=(0, 6))

        self.djvu_clear_file_btn = RoundedButton(
            pick_row,
            text="Clear",
            command=self.djvu_clear_all,
            bg_color="#3B1D2A",
            hover_color="#5B263B",
            border_color="#F87171",
            radius=9,
            height=32,
            width=76,
        )
        self.djvu_clear_file_btn.pack(side="right")

        info_box = tk.Frame(
            sec_in,
            bg=COLORS["input_bg"],
            highlightthickness=2,
            highlightbackground=COLORS["border"],
            padx=10,
            pady=6,
        )
        info_box.pack(fill="x", pady=(0, 6))

        self.djvu_file_name_lbl = tk.Label(
            info_box,
            text="No DjVu file selected",
            bg=COLORS["input_bg"],
            fg=COLORS["text"],
            font=("Segoe UI", 10, "bold"),
            anchor="w",
            justify="left",
            wraplength=375,
        )
        self.djvu_file_name_lbl.pack(fill="x")

        self.djvu_file_meta_lbl = tk.Label(
            info_box,
            text="Click '+ Insert DjVu File' to choose a .djvu or .djv book.",
            bg=COLORS["input_bg"],
            fg=COLORS["muted"],
            font=("Segoe UI", 8),
            anchor="w",
            justify="left",
            wraplength=375,
        )
        self.djvu_file_meta_lbl.pack(fill="x", pady=(2, 0))

        self.djvu_process_lbl = tk.Label(
            info_box,
            text="Auto-Selected Process: Waiting for DjVu...",
            bg=COLORS["input_bg"],
            fg=COLORS["cyan_bright"],
            font=("Segoe UI", 8, "bold"),
            anchor="w",
            justify="left",
            wraplength=375,
        )
        self.djvu_process_lbl.pack(fill="x", pady=(3, 0))

        opts_box = tk.Frame(sec_in, bg=COLORS["surface"], padx=4, pady=4)
        opts_box.pack(fill="x", pady=(0, 5))

        self.djvu_markers_var = tk.BooleanVar(value=True)
        self.djvu_markers_chk = tk.Checkbutton(
            opts_box,
            text="Insert page dividers (--- Page N ---)",
            variable=self.djvu_markers_var,
            bg=COLORS["surface"],
            fg=COLORS["text_soft"],
            activebackground=COLORS["surface"],
            activeforeground=COLORS["text"],
            selectcolor=COLORS["input_bg"],
            font=("Segoe UI", 8),
            anchor="w",
        )
        self.djvu_markers_chk.pack(fill="x")

        self.djvu_normalize_var = tk.BooleanVar(value=True)
        self.djvu_normalize_chk = tk.Checkbutton(
            opts_box,
            text="Normalize excessive blank lines",
            variable=self.djvu_normalize_var,
            bg=COLORS["surface"],
            fg=COLORS["text_soft"],
            activebackground=COLORS["surface"],
            activeforeground=COLORS["text"],
            selectcolor=COLORS["input_bg"],
            font=("Segoe UI", 8),
            anchor="w",
        )
        self.djvu_normalize_chk.pack(fill="x")

        djvu_cfg_box = tk.Frame(
            sec_in,
            bg=COLORS["card_tab"],
            highlightthickness=1,
            highlightbackground=COLORS["border"],
            padx=9,
            pady=6,
        )
        djvu_cfg_box.pack(fill="x", pady=(0, 6))

        self.djvu_auto_ocr_var = tk.BooleanVar(value=False)
        self.djvu_auto_ocr_chk = tk.Checkbutton(
            djvu_cfg_box,
            text="Auto-OCR for scanned DjVu pages (ddjvu + Tab 2 Tesseract)",
            variable=self.djvu_auto_ocr_var,
            command=self._on_djvu_ocr_manual_toggle,
            bg=COLORS["card_tab"],
            fg=COLORS["text"],
            activebackground=COLORS["card_tab"],
            activeforeground=COLORS["cyan_bright"],
            selectcolor=COLORS["input_bg"],
            font=("Segoe UI", 8, "bold"),
            anchor="w",
        )
        self.djvu_auto_ocr_chk.pack(fill="x", pady=(0, 4))

        djvu_path_hdr = tk.Frame(djvu_cfg_box, bg=COLORS["card_tab"])
        djvu_path_hdr.pack(fill="x", pady=(0, 2))
        tk.Label(
            djvu_path_hdr,
            text="DjVuLibre Folder / djvutxt Path:",
            bg=COLORS["card_tab"],
            fg=COLORS["text_soft"],
            font=("Segoe UI", 8, "bold"),
        ).pack(side="left")
        self.djvu_tool_status_lbl = tk.Label(
            djvu_path_hdr,
            text="",
            bg=COLORS["card_tab"],
            fg=COLORS["emerald_light"],
            font=("Segoe UI", 8, "bold"),
        )
        self.djvu_tool_status_lbl.pack(side="right")

        djvu_path_row = tk.Frame(djvu_cfg_box, bg=COLORS["card_tab"])
        djvu_path_row.pack(fill="x")

        self.djvulibre_path_var = tk.StringVar(value=detect_default_djvulibre_dir())
        self.djvulibre_path_var.trace_add("write", lambda *_a: self._update_djvu_status())
        self.djvulibre_path_entry = self._make_entry(djvu_path_row, self.djvulibre_path_var, width=28)
        self.djvulibre_path_entry.pack(side="left", fill="x", expand=True, padx=(0, 6), ipady=2)

        self.djvulibre_browse_btn = RoundedButton(
            djvu_path_row,
            text="Browse",
            command=self.browse_djvulibre_path,
            bg_color=COLORS["btn_sec"],
            hover_color=COLORS["btn_sec_hover"],
            border_color=COLORS["cyan"],
            radius=8,
            height=25,
            width=64,
            font=("Segoe UI", 8, "bold"),
        )
        self.djvulibre_browse_btn.pack(side="right")

        prog_frame = tk.Frame(sec_in, bg=COLORS["surface"])
        prog_frame.pack(fill="x", pady=(0, 6))

        self.djvu_progress_lbl = tk.Label(
            prog_frame,
            text="Conversion progress: Idle",
            bg=COLORS["surface"],
            fg=COLORS["muted"],
            font=("Segoe UI", 8, "bold"),
            anchor="w",
        )
        self.djvu_progress_lbl.pack(fill="x", pady=(0, 2))

        self.djvu_progress_bar = ttk.Progressbar(
            prog_frame,
            mode="determinate",
            maximum=100,
            value=0,
            style="HC.Horizontal.TProgressbar",
        )
        self.djvu_progress_bar.pack(fill="x")

        conv_row = tk.Frame(sec_in, bg=COLORS["surface"])
        conv_row.pack(fill="x", pady=(0, 6))

        self.djvu_convert_btn = RoundedButton(
            conv_row,
            text="Convert DjVu to Text",
            command=self.djvu_start_conversion,
            bg_color=COLORS["primary"],
            hover_color=COLORS["primary_hover"],
            border_color=COLORS["cyan_bright"],
            radius=9,
            height=34,
            width=235,
            font=("Segoe UI", 10, "bold"),
        )
        self.djvu_convert_btn.pack(side="left", fill="x", expand=True, padx=(0, 6))

        self.djvu_stop_btn = RoundedButton(
            conv_row,
            text="Stop",
            command=self.djvu_cancel_conversion,
            bg_color=COLORS["danger"],
            hover_color=COLORS["danger_hover"],
            border_color="#FCA5A5",
            radius=9,
            height=34,
            width=72,
            font=("Segoe UI", 9, "bold"),
            state="disabled",
        )
        self.djvu_stop_btn.pack(side="right")

        self.djvu_save_btn = RoundedButton(
            sec_in,
            text="Save Converted Text (.txt)...",
            command=self.djvu_save_text_file,
            bg_color=COLORS["success"],
            hover_color=COLORS["success_hover"],
            border_color=COLORS["emerald_light"],
            radius=9,
            height=32,
            width=320,
            font=("Segoe UI", 9, "bold"),
            state="disabled",
        )
        self.djvu_save_btn.pack(fill="x", pady=(0, 5))

        self.djvu_send_reviewer_btn = RoundedButton(
            sec_in,
            text="Send Saved .txt to Document Reviewer",
            command=self.djvu_send_to_reviewer,
            bg_color=COLORS["teal"],
            hover_color=COLORS["teal_hover"],
            border_color="#2DD4BF",
            radius=9,
            height=30,
            width=320,
            font=("Segoe UI", 9, "bold"),
            state="disabled",
        )
        self.djvu_send_reviewer_btn.pack(fill="x", pady=(0, 4))

        self.djvu_stats_lbl = tk.Label(
            sec_in,
            text="Ready to convert DjVu books (.djvu / .djv) to plain text (.txt).",
            bg=COLORS["surface"],
            fg=COLORS["muted"],
            font=("Segoe UI", 8),
            anchor="w",
            justify="left",
            wraplength=385,
        )
        self.djvu_stats_lbl.pack(fill="x")

        right_panel = tk.Frame(paned, bg=COLORS["bg"])
        paned.add(right_panel, weight=3)

        card_djvu_out = RoundedCard(
            right_panel,
            title="2. Converted Text Preview (Editable Before Saving)",
            badge_text="UTF-8 TXT",
            border_color=COLORS["border"],
        )
        card_djvu_out.pack(fill="both", expand=True)
        sec_out = card_djvu_out.body

        djvu_toolbar = tk.Frame(sec_out, bg=COLORS["surface"])
        djvu_toolbar.pack(fill="x", pady=(0, 6))

        self.djvu_save_top_btn = RoundedButton(
            djvu_toolbar,
            text="Save as .txt...",
            command=self.djvu_save_text_file,
            bg_color=COLORS["success"],
            hover_color=COLORS["success_hover"],
            border_color=COLORS["emerald_light"],
            radius=9,
            height=29,
            width=126,
            state="disabled",
        )
        self.djvu_save_top_btn.pack(side="left", padx=(0, 8))

        self.djvu_copy_btn = RoundedButton(
            djvu_toolbar,
            text="Copy All Text",
            command=self.djvu_copy_text,
            bg_color=COLORS["btn_sec"],
            hover_color=COLORS["btn_sec_hover"],
            border_color=COLORS["btn_sec_border"],
            radius=9,
            height=29,
            width=120,
            state="disabled",
        )
        self.djvu_copy_btn.pack(side="left", padx=(0, 8))

        self.djvu_preview_stats_lbl = tk.Label(
            djvu_toolbar,
            text="0 words  |  0 characters",
            bg=COLORS["surface"],
            fg=COLORS["cyan"],
            font=("Segoe UI", 8, "bold"),
        )
        self.djvu_preview_stats_lbl.pack(side="right")

        preview_wrap, self.djvu_preview_box = make_dark_scrolled_text(
            sec_out, font=("Consolas", 10), state="normal", fg=COLORS["text_soft"], padx=12, pady=10,
        )
        preview_wrap.pack(fill="both", expand=True)
        self.djvu_preview_box.insert(
            "1.0",
            "Insert any DjVu file (.djvu or .djv) on the left.\n"
            "The app will inspect its DjVu structure, detect whether it has an embedded "
            "hidden text layer (extracted via DjVuLibre djvutxt) or is a scanned image-only "
            "DjVu (extracted via ddjvu + Tesseract Auto-OCR).\n\n"
            "Click 'Convert DjVu to Text' to preview the extracted text here, "
            "then save it as .txt anywhere.",
        )

    def _check_dependencies_banner(self) -> None:
        notes = []
        if not HAS_DOCX:
            notes.append("python-docx not installed (.docx reading & Word export disabled — pip install python-docx)")
        if PDF_BACKEND is None:
            notes.append("No PDF library found (pip install pymupdf)")
        if not HAS_PYTESSERACT or not HAS_PIL:
            notes.append("OCR packages missing for scanned PDFs/DjVu (pip install pytesseract pillow)")
        djvu_dir = self.djvulibre_path_var.get().strip() if hasattr(self, "djvulibre_path_var") else ""
        if not get_available_djvu_tools(djvu_dir).get("djvutxt"):
            notes.append(
                "DjVuLibre not found — install DjVuLibre and set 'DjVuLibre Path' in Tab 4 "
                "(or add djvutxt to PATH) to enable .djvu/.djv extraction"
            )
        if notes:
            self._append_transcript("Setup Notice:\n• " + "\n• ".join(notes) + "\n\n", "system_note")

    # =========================================================================
    # TAB 2 Actions: Auto-Detection, Tesseract Config, Threaded Conversion & Save
    # =========================================================================

    def _update_tesseract_status(self) -> None:
        cmd = self.tesseract_path_var.get().strip()
        ready, _ = check_ocr_readiness(cmd)
        if ready:
            self.tess_status_lbl.config(text="✓ Ready", fg=COLORS["emerald_light"])
        elif not HAS_PYTESSERACT or not HAS_PIL:
            self.tess_status_lbl.config(text="⚠ Install pytesseract/pillow", fg=COLORS["sys_fg"])
        else:
            self.tess_status_lbl.config(text="✕ Not found", fg=COLORS["error_fg"])

    def browse_tesseract_exe(self) -> None:
        if self._pdf_converting:
            return
        filetypes = (
            [("Tesseract Executable", "tesseract.exe;*.exe"), ("All Files", "*.*")]
            if platform.system() == "Windows"
            else [("All Files", "*.*")]
        )
        path = fd_open_file(title="Locate Tesseract OCR Executable", filetypes=filetypes)
        if path:
            self.tesseract_path_var.set(os.path.abspath(os.path.normpath(path)))
            self._update_tesseract_status()

    def _on_auto_ocr_manual_toggle(self) -> None:
        if not self.pdf_source_path:
            return
        if self.pdf_auto_ocr_var.get():
            self.pdf_process_lbl.config(
                text="Selected Process: Direct Text + Auto-OCR on Scanned Pages (manual)",
                fg=COLORS["cyan_bright"],
            )
        else:
            self.pdf_process_lbl.config(
                text="Selected Process: Direct Text Extraction Only (manual)",
                fg=COLORS["emerald_light"],
            )

    def _pdf_toggle_page_range(self) -> None:
        state = "disabled" if self.pdf_all_pages_var.get() else "normal"
        self.pdf_start_entry.config(state=state)
        self.pdf_end_entry.config(state=state)

    def pdf_select_file(self) -> None:
        if self._pdf_converting:
            return
        if PDF_BACKEND is None:
            mb_error("Missing PDF Library", "Install PyMuPDF: pip install pymupdf")
            return
        path = fd_open_file(
            title="Select a PDF File to Convert to Text",
            filetypes=[("PDF Documents", "*.pdf"), ("All Files", "*.*")],
        )
        if not path:
            return
        norm = os.path.abspath(os.path.normpath(path))
        self.pdf_source_path = norm
        self.pdf_last_saved_path = None
        self.pdf_send_reviewer_btn.config(state="disabled")
        self.pdf_file_name_lbl.config(text=os.path.basename(norm))
        self.pdf_file_meta_lbl.config(text="Analyzing PDF structure & sampling pages...")
        self.pdf_process_lbl.config(text="Auto-Selected Process: Inspecting PDF...", fg=COLORS["sys_fg"])
        self.status_var.set(f"Inspecting {os.path.basename(norm)} to select optimal process...")
        self._inspect_pdf_async(norm)

    def _reinspect_current_pdf(self) -> None:
        if self.pdf_source_path and not self._pdf_converting:
            self._inspect_pdf_async(self.pdf_source_path)

    def _inspect_pdf_async(self, path: str) -> None:
        pwd = self.pdf_password_var.get()

        def _worker():
            try:
                meta = inspect_pdf_and_detect_process(path, password=pwd)
                self._safe_after(lambda: self._apply_pdf_inspection(path, meta, None))
            except Exception as exc:
                self._safe_after(lambda e=str(exc): self._apply_pdf_inspection(path, {}, e))

        threading.Thread(target=_worker, daemon=True).start()

    def _apply_pdf_inspection(self, path: str, meta: Dict[str, object], error_text: Optional[str]) -> None:
        if path != self.pdf_source_path:
            return
        if error_text:
            self.pdf_total_pages = 0
            self.pdf_detected_type = ""
            self.pdf_file_meta_lbl.config(text=f"Could not inspect PDF: {error_text}")
            self.pdf_process_lbl.config(text="Auto-Selected Process: Inspection failed", fg=COLORS["error_fg"])
            mb_error("PDF Read Error", f"Failed to open PDF:\n{error_text}")
            return

        file_size = format_file_size(os.path.getsize(path)) if os.path.isfile(path) else "?"
        pages = int(meta.get("page_count", 0))
        self.pdf_total_pages = pages
        pdf_type = str(meta.get("pdf_type", ""))
        self.pdf_detected_type = pdf_type
        auto_ocr = bool(meta.get("auto_ocr", False))
        process_text = str(meta.get("recommended_process", ""))
        self.pdf_auto_ocr_var.set(auto_ocr)

        enc_note = ""
        if meta.get("encrypted"):
            enc_note = "  •  Encrypted (unlocked)" if meta.get("unlocked") else "  •  Password Required"
        pages_txt = f"{pages:,} page(s)" if pages > 0 else "Locked PDF"
        self.pdf_file_meta_lbl.config(
            text=f"{pages_txt}  •  {file_size}  •  Engine: {meta.get('backend')}{enc_note}\n{os.path.dirname(path)}"
        )

        if pdf_type == "digital":
            color = COLORS["emerald_light"]
        elif pdf_type in ("scanned", "hybrid"):
            ready, reason = check_ocr_readiness(self.tesseract_path_var.get())
            if not ready:
                process_text += f"\n⚠ OCR Setup Needed: {reason}"
                color = COLORS["sys_fg"]
            else:
                color = COLORS["cyan_bright"]
        else:
            color = COLORS["sys_fg"]

        self.pdf_process_lbl.config(text=f"Auto-Selected Process: {process_text}", fg=color)
        self.pdf_start_page_var.set("1")
        self.pdf_end_page_var.set(str(pages) if pages > 0 else "")
        self.pdf_progress_bar["value"] = 0
        self.pdf_progress_lbl.config(text="Conversion progress: Ready")
        self.status_var.set(
            f"Loaded {os.path.basename(path)} ({pages_txt}) — Auto-selected: "
            f"{'Auto-OCR' if auto_ocr else 'Direct Text Extraction'}."
        )

    def pdf_clear_all(self) -> None:
        if self._pdf_converting:
            return
        self.pdf_source_path = None
        self.pdf_total_pages = 0
        self.pdf_detected_type = ""
        self.pdf_last_saved_path = None
        self.pdf_file_name_lbl.config(text="No PDF file selected")
        self.pdf_file_meta_lbl.config(text="Click '+ Insert PDF File' to choose a PDF book or document.")
        self.pdf_process_lbl.config(text="Auto-Selected Process: Waiting for PDF...", fg=COLORS["cyan_bright"])
        self.pdf_auto_ocr_var.set(False)
        self.pdf_start_page_var.set("1")
        self.pdf_end_page_var.set("")
        self.pdf_password_var.set("")
        self.pdf_progress_bar["value"] = 0
        self.pdf_progress_lbl.config(text="Conversion progress: Idle")
        self.pdf_stats_lbl.config(text="Ready to convert digital or scanned PDF files to plain text (.txt).")
        self.pdf_preview_stats_lbl.config(text="0 words  |  0 characters")
        self.pdf_preview_box.delete("1.0", tk.END)
        self.pdf_save_btn.config(state="disabled")
        self.pdf_save_top_btn.config(state="disabled")
        self.pdf_copy_btn.config(state="disabled")
        self.pdf_send_reviewer_btn.config(state="disabled")
        self.status_var.set("Cleared PDF-to-Text converter.")

    def pdf_start_conversion(self) -> None:
        if self._pdf_converting:
            return
        if PDF_BACKEND is None:
            mb_error("Missing PDF Library", "Install PyMuPDF: pip install pymupdf")
            return
        if not self.pdf_source_path or not os.path.isfile(self.pdf_source_path):
            mb_warn("No PDF Selected", "Please click '+ Insert PDF File' first.")
            return

        start_page = end_page = None
        if not self.pdf_all_pages_var.get():
            try:
                start_page = int(self.pdf_start_page_var.get().strip())
                end_page = int(self.pdf_end_page_var.get().strip())
                if start_page < 1 or end_page < start_page:
                    raise ValueError
            except ValueError:
                mb_warn("Invalid Page Range", "Enter valid positive integers with 'From' <= 'To'.")
                return

        auto_ocr = self.pdf_auto_ocr_var.get()
        tesseract_cmd = self.tesseract_path_var.get().strip()
        try:
            ocr_dpi = int(self.ocr_dpi_var.get().strip())
            if ocr_dpi < 72 or ocr_dpi > MAX_OCR_DPI:
                raise ValueError
        except ValueError:
            mb_warn(
                "Invalid OCR DPI",
                f"OCR DPI must be between 72 and {MAX_OCR_DPI} (higher values "
                "exhaust memory without improving accuracy).",
            )
            return

        try:
            ocr_workers = int(self.ocr_workers_var.get().strip())
            if ocr_workers < 1 or ocr_workers > 16:
                raise ValueError
        except ValueError:
            mb_warn("Invalid Worker Count", "OCR workers must be between 1 and 16.")
            return

        ocr_lang = self.ocr_lang_var.get().strip() or DEFAULT_OCR_LANG
        if auto_ocr:
            ready, reason = check_ocr_readiness(tesseract_cmd)
            if not ready:
                mb_error(
                    "OCR Not Ready",
                    f"Auto-OCR is enabled, but OCR setup is incomplete:\n\n{reason}\n\n"
                    "1. Run: pip install pymupdf pytesseract pillow\n"
                    "2. Install Tesseract OCR and point 'Tesseract Path' to tesseract.exe",
                )
                return

        self._pdf_converting = True
        self._pdf_cancel_event.clear()
        self._set_pdf_controls_state(converting=True)
        self.pdf_progress_bar["value"] = 0
        self.pdf_progress_lbl.config(text="Conversion progress: Starting...")
        self.status_var.set(f"Converting {os.path.basename(self.pdf_source_path)}...")
        self.progress.start(12)

        opts = {
            "path": self.pdf_source_path, "start_page": start_page, "end_page": end_page,
            "include_page_markers": self.pdf_page_markers_var.get(),
            "rejoin_hyphens": self.pdf_rejoin_hyphens_var.get(),
            "normalize_blanks": self.pdf_normalize_blanks_var.get(),
            "auto_ocr": auto_ocr, "tesseract_cmd": tesseract_cmd,
            "ocr_dpi": ocr_dpi, "ocr_lang": ocr_lang, "password": self.pdf_password_var.get(),
            "workers": ocr_workers, "split_spreads": bool(self.split_spreads_var.get()),
        }
        threading.Thread(target=self._pdf_convert_worker, args=(opts,), daemon=True).start()

    def pdf_cancel_conversion(self) -> None:
        if not self._pdf_converting:
            return
        self._pdf_cancel_event.set()
        self.pdf_progress_lbl.config(text="Conversion progress: Stopping...")
        self.status_var.set("Stopping PDF conversion...")

    def _pdf_convert_worker(self, opts: dict) -> None:
        t0 = time.perf_counter()
        page_cache: Optional[PageCache] = None
        is_full_range = opts.get("start_page") is None and opts.get("end_page") is None

        if opts.get("auto_ocr"):
            try:
                page_cache = PageCache(
                    opts["path"],
                    dpi=int(opts["ocr_dpi"]),
                    lang=str(opts["ocr_lang"]),
                    split_spreads=bool(opts.get("split_spreads", True)),
                    tesseract_cmd=str(opts.get("tesseract_cmd", "")),
                )
            except Exception as exc:
                LOG.warning("Tab 2 page cache unavailable: %s", exc)
                page_cache = None

        def _on_progress(done: int, total: int, method_used: str) -> None:
            pct = (done / max(1, total)) * 100.0
            if method_used in ("OCR", "Resumed") or done == 1 or done == total or done % 5 == 0:
                self._safe_after(
                    lambda d=done, t=total, p=pct, m=method_used: self._update_pdf_progress(d, t, p, m)
                )

        res: Dict[str, object] = {}
        try:
            res = convert_pdf_to_text(
                **opts,
                cancel_event=self._pdf_cancel_event,
                on_progress=_on_progress,
                page_cache=page_cache,
            )
            elapsed = time.perf_counter() - t0
            self._safe_after(lambda: self._pdf_finish_conversion(res, elapsed, None))
        except Exception as exc:
            elapsed = time.perf_counter() - t0
            self._safe_after(lambda e=str(exc): self._pdf_finish_conversion({}, elapsed, e))
        finally:
            if page_cache is not None:
                completed_full = (
                    bool(res)
                    and not bool(res.get("cancelled", False))
                    and not self._pdf_cancel_event.is_set()
                    and is_full_range
                )
                page_cache.close(complete=completed_full)

    def _update_pdf_progress(self, done: int, total: int, pct: float, method_used: str) -> None:
        self.pdf_progress_bar["value"] = pct
        self.pdf_progress_lbl.config(text=f"Conversion progress: Page {done:,} of {total:,} ({pct:.0f}%)  •  {method_used}")

    def _pdf_finish_conversion(self, res: Dict[str, object], elapsed: float, error_text: Optional[str]) -> None:
        self.progress.stop()
        self._pdf_converting = False
        self._set_pdf_controls_state(converting=False)

        if error_text:
            self.pdf_progress_lbl.config(text="Conversion progress: Failed")
            self.status_var.set("PDF conversion failed.")
            self.pdf_save_btn.config(state="disabled")
            self.pdf_save_top_btn.config(state="disabled")
            self.pdf_copy_btn.config(state="disabled")
            self.pdf_send_reviewer_btn.config(state="disabled")
            mb_error("PDF Conversion Error", error_text)
            return

        text = str(res.get("text", ""))
        processed = int(res.get("processed", 0))
        direct_pages = int(res.get("direct_pages", 0))
        ocr_pages = int(res.get("ocr_pages", 0))
        empty_pages = int(res.get("empty_pages", 0))
        resumed_pages = int(res.get("resumed_pages", 0))
        cancelled = bool(res.get("cancelled", False))

        if (
            text
            and self.pdf_source_path
            and self.pdf_total_pages
            and processed == self.pdf_total_pages
            and self.pdf_page_markers_var.get()
        ):
            try:
                save_text_cache(
                    self.pdf_source_path,
                    text,
                    {
                        "pages": processed,
                        "ocr_pages": ocr_pages,
                        "seconds": elapsed,
                        "dpi": int(self.ocr_dpi_var.get().strip() or 0),
                        "lang": self.ocr_lang_var.get().strip() or DEFAULT_OCR_LANG,
                        "engine": _tesseract_engine_tag(self.tesseract_path_var.get().strip()) if ocr_pages else "",
                    },
                )
                LOG.info("Saved text cache after Tab 2 conversion of %s", os.path.basename(self.pdf_source_path))
            except Exception as exc:
                LOG.warning("Could not save text cache: %s", exc)

        self.pdf_preview_box.delete("1.0", tk.END)
        if text:
            self.pdf_preview_box.insert("1.0", text)
            self.pdf_preview_box.see("1.0")
            self.pdf_save_btn.config(state="normal")
            self.pdf_save_top_btn.config(state="normal")
            self.pdf_copy_btn.config(state="normal")
        else:
            self.pdf_preview_box.insert("1.0", "[No text extracted. For scanned PDFs, enable Auto-OCR and configure Tesseract.]")
            self.pdf_save_btn.config(state="disabled")
            self.pdf_save_top_btn.config(state="disabled")
            self.pdf_copy_btn.config(state="disabled")

        word_count = len(text.split()) if text else 0
        self.pdf_preview_stats_lbl.config(text=f"{word_count:,} words  |  {len(text):,} characters")
        status_tag = "Stopped early" if cancelled else "Completed"
        breakdown = (
            f"{direct_pages:,} direct, {ocr_pages:,} OCR"
            + (f" ({resumed_pages:,} resumed)" if resumed_pages else "")
            + (f", {empty_pages:,} blank" if empty_pages else "")
        )
        self.pdf_progress_lbl.config(text=f"Conversion progress: {status_tag} ({processed:,} page(s) in {elapsed:.2f}s)")
        self.pdf_stats_lbl.config(text=f"{status_tag}: {processed:,} page(s) ({breakdown})  •  {word_count:,} words  •  ~{estimate_tokens(text):,} tokens")
        self.status_var.set(f"PDF conversion {status_tag.lower()}: {processed:,} page(s) ({breakdown}) in {elapsed:.2f}s.")

    def pdf_save_text_file(self) -> None:
        content = self.pdf_preview_box.get("1.0", "end-1c")
        if not content.strip():
            mb_info("Nothing to Save", "Convert a PDF file to text before saving.")
            return
        initial_dir = os.path.dirname(self.pdf_source_path) if self.pdf_source_path else os.getcwd()
        base_stem = os.path.splitext(os.path.basename(self.pdf_source_path))[0] if self.pdf_source_path else "converted_pdf"
        save_path = fd_save_file(
            title="Save Converted Text Document", initialdir=initial_dir, initialfile=f"{base_stem}.txt",
            defaultextension=".txt", filetypes=[("Text Document", "*.txt"), ("Markdown File", "*.md"), ("All Files", "*.*")],
        )
        if not save_path:
            return
        try:
            with open(save_path, "w", encoding="utf-8") as f:
                f.write(content)
            self.pdf_last_saved_path = os.path.abspath(os.path.normpath(save_path))
            self.pdf_send_reviewer_btn.config(state="normal")
            saved_size = format_file_size(os.path.getsize(save_path))
            self.status_var.set(f"Saved text document: {save_path} ({saved_size})")
            if mb_ask("Text File Saved", f"Converted text saved ({saved_size}):\n{save_path}\n\nOpen now?"):
                self._open_file_os(save_path)
        except Exception as exc:
            mb_error("Save Failed", f"Could not save text file:\n{exc}")

    def pdf_copy_text(self) -> None:
        content = self.pdf_preview_box.get("1.0", "end-1c")
        if content.strip():
            self.root.clipboard_clear()
            self.root.clipboard_append(content)
            self.status_var.set("Copied converted PDF text to clipboard.")

    def pdf_send_to_reviewer(self) -> None:
        if not self.pdf_last_saved_path or not os.path.isfile(self.pdf_last_saved_path):
            mb_info("Save Required", "Save the .txt file first before sending it to the Document Reviewer.")
            return
        if self._is_running:
            mb_info("Reviewer Busy", "Wait for the current Document Reviewer job to finish.")
            return
        if self.pdf_last_saved_path not in self.selected_files:
            self.selected_files.append(self.pdf_last_saved_path)
            self._invalidate_doc_cache()
            self.refresh_file_list()
        self._switch_tab("reviewer")
        self.status_var.set(f"Added '{os.path.basename(self.pdf_last_saved_path)}' to Document Reviewer.")

    # =========================================================================
    # Tab 3 Actions: EPUB Inspection & Conversion
    # =========================================================================

    def epub_select_file(self) -> None:
        if self._epub_converting:
            return
        path = fd_open_file(
            title="Select an EPUB File to Convert to Text",
            filetypes=[("EPUB Documents", "*.epub"), ("All Files", "*.*")],
        )
        if not path:
            return
        norm = os.path.abspath(os.path.normpath(path))
        self.epub_source_path = norm
        self.epub_last_saved_path = None
        self.epub_file_name_lbl.config(text=os.path.basename(norm))
        self.epub_file_meta_lbl.config(text="Analyzing EPUB structure...")
        self.epub_process_lbl.config(text="Auto-Selected Process: Inspecting EPUB...", fg=COLORS["sys_fg"])
        self.status_var.set(f"Inspecting {os.path.basename(norm)}...")
        self._inspect_epub_async(norm)

    def _inspect_epub_async(self, path: str) -> None:
        def _worker():
            try:
                import zipfile as _zipfile

                size = format_file_size(os.path.getsize(path)) if os.path.isfile(path) else "?"
                sections = 0
                with _zipfile.ZipFile(path) as z:
                    sections = sum(1 for n in z.namelist() if n.lower().endswith((".html", ".xhtml", ".htm")))
                self._safe_after(
                    lambda: self._apply_epub_inspection(path, sections, size, None)
                )
            except Exception as exc:
                self._safe_after(lambda e=str(exc): self._apply_epub_inspection(path, 0, "?", e))

        threading.Thread(target=_worker, daemon=True).start()

    def _apply_epub_inspection(self, path: str, sections: int, size: str, error_text: Optional[str]) -> None:
        if path != self.epub_source_path:
            return
        if error_text:
            self.epub_total_sections = 0
            self.epub_file_meta_lbl.config(text=f"Could not inspect EPUB: {error_text}")
            self.epub_process_lbl.config(text="Auto-Selected Process: Inspection failed", fg=COLORS["error_fg"])
            mb_error("EPUB Read Error", f"Failed to open EPUB:\n{error_text}")
            return
        self.epub_total_sections = sections
        self.epub_file_meta_lbl.config(
            text=f"{sections} HTML document(s)  •  {size}\n{os.path.dirname(path)}"
        )
        self.epub_process_lbl.config(
            text="Auto-Selected Process: XHTML Spine Text Extraction", fg=COLORS["emerald_light"]
        )
        self.epub_progress_bar["value"] = 0
        self.epub_progress_lbl.config(text="Conversion progress: Ready")
        self.status_var.set(f"Loaded {os.path.basename(path)} ({sections} document(s)).")

    def epub_clear_all(self) -> None:
        if self._epub_converting:
            return
        self.epub_source_path = None
        self.epub_total_sections = 0
        self.epub_last_saved_path = None
        self.epub_file_name_lbl.config(text="No EPUB file selected")
        self.epub_file_meta_lbl.config(text="Click '+ Insert EPUB File' to choose an EPUB book.")
        self.epub_process_lbl.config(text="Auto-Selected Process: Waiting for EPUB...", fg=COLORS["cyan_bright"])
        self.epub_progress_bar["value"] = 0
        self.epub_progress_lbl.config(text="Conversion progress: Idle")
        self.epub_stats_lbl.config(text="Ready to convert EPUB books to plain text (.txt).")
        self.epub_preview_stats_lbl.config(text="0 words  |  0 characters")
        self.epub_preview_box.delete("1.0", tk.END)
        self.epub_preview_box.insert(
            "1.0",
            "Insert any EPUB file on the left.\n"
            "The app will extract its XHTML spine content into clean plain text.\n\n"
            "Click 'Convert EPUB to Text' to preview the extracted text here, "
            "then save it as .txt anywhere.",
        )
        self.epub_save_btn.config(state="disabled")
        self.epub_save_top_btn.config(state="disabled")
        self.epub_copy_btn.config(state="disabled")
        self.epub_send_reviewer_btn.config(state="disabled")
        self.status_var.set("Cleared EPUB-to-Text converter.")

    def epub_start_conversion(self) -> None:
        if self._epub_converting:
            return
        if not self.epub_source_path or not os.path.isfile(self.epub_source_path):
            mb_warn("No EPUB Selected", "Please click '+ Insert EPUB File' first.")
            return

        include_markers = bool(self.epub_markers_var.get())
        normalize_blanks = bool(self.epub_normalize_var.get())

        self._epub_converting = True
        self._epub_cancel_event.clear()
        self._set_epub_controls_state(converting=True)
        self.epub_progress_bar["value"] = 0
        self.epub_progress_lbl.config(text="Conversion progress: Starting...")
        self.status_var.set(f"Converting {os.path.basename(self.epub_source_path)}...")
        self.progress.start(12)

        opts = {
            "path": self.epub_source_path,
            "include_markers": include_markers,
            "normalize_blanks": normalize_blanks,
        }
        threading.Thread(target=self._epub_convert_worker, args=(opts,), daemon=True).start()

    def epub_cancel_conversion(self) -> None:
        if not self._epub_converting:
            return
        self._epub_cancel_event.set()
        self.epub_progress_lbl.config(text="Conversion progress: Stopping...")
        self.status_var.set("Stopping EPUB conversion...")

    def _epub_convert_worker(self, opts: dict) -> None:
        started = time.perf_counter()

        def _on_prog(done: int, total: int) -> None:
            pct = (done / max(1, total)) * 100.0
            if done == 1 or done == total or done % 5 == 0:
                self._safe_after(
                    lambda d=done, t=total, p=pct: self._update_epub_progress(d, t, p)
                )

        try:
            text, err, stats = extract_epub_text(
                opts["path"],
                include_section_markers=bool(opts["include_markers"]),
                cancel_event=self._epub_cancel_event,
                on_progress=_on_prog,
            )
            elapsed = time.perf_counter() - started
            if text and opts.get("normalize_blanks", True):
                text = re.sub(r"\n{3,}", "\n\n", text)
            if err:
                self._safe_after(lambda e=err: self._epub_finish_conversion("", elapsed, e, None, False))
                return
            self._safe_after(lambda t=text, s=stats, e=elapsed: self._epub_finish_conversion(t, e, None, s, False))
        except GenerationCancelled:
            elapsed = time.perf_counter() - started
            self._safe_after(lambda e=elapsed: self._epub_finish_conversion("", e, None, None, True))
        except Exception as exc:
            elapsed = time.perf_counter() - started
            self._safe_after(lambda e=str(exc): self._epub_finish_conversion("", elapsed, e, None, False))

    def _update_epub_progress(self, done: int, total: int, pct: float) -> None:
        self.epub_progress_bar["value"] = pct
        self.epub_progress_lbl.config(text=f"Conversion progress: Section {done:,} of {total:,} ({pct:.0f}%)")

    def _epub_finish_conversion(
        self,
        text: str,
        elapsed: float,
        error_text: Optional[str],
        stats: Optional[Dict[str, object]] = None,
        cancelled: bool = False,
    ) -> None:
        self.progress.stop()
        self._epub_converting = False
        self._set_epub_controls_state(converting=False)
        stats = stats or {}

        if cancelled:
            self.epub_progress_lbl.config(text=f"Conversion progress: Stopped by user ({elapsed:.2f}s)")
            self.status_var.set("EPUB conversion stopped.")
            return

        if error_text:
            self.epub_progress_lbl.config(text="Conversion progress: Failed")
            self.status_var.set("EPUB conversion failed.")
            self.epub_save_btn.config(state="disabled")
            self.epub_save_top_btn.config(state="disabled")
            self.epub_copy_btn.config(state="disabled")
            self.epub_send_reviewer_btn.config(state="disabled")
            mb_error("EPUB Conversion Error", error_text)
            return

        self.epub_preview_box.delete("1.0", tk.END)
        if text:
            self.epub_preview_box.insert("1.0", text)
            self.epub_preview_box.see("1.0")
            self.epub_save_btn.config(state="normal")
            self.epub_save_top_btn.config(state="normal")
            self.epub_copy_btn.config(state="normal")
            self.epub_progress_bar["value"] = 100
        else:
            self.epub_preview_box.insert("1.0", "[No text extracted from EPUB.]")
            self.epub_save_btn.config(state="disabled")
            self.epub_save_top_btn.config(state="disabled")
            self.epub_copy_btn.config(state="disabled")

        word_count = len(text.split()) if text else 0
        self.epub_preview_stats_lbl.config(text=f"{word_count:,} words  |  {len(text):,} characters")
        sections = int(stats.get("pages", 0) or 0)
        self.epub_progress_lbl.config(text=f"Conversion progress: Completed ({sections} section(s) in {elapsed:.2f}s)")
        self.epub_stats_lbl.config(text=f"Completed: {sections} section(s)  •  {word_count:,} words  •  ~{estimate_tokens(text):,} tokens")
        self.status_var.set(f"EPUB conversion completed: {sections} section(s) in {elapsed:.2f}s.")

    def epub_save_text_file(self) -> None:
        content = self.epub_preview_box.get("1.0", "end-1c")
        if not content.strip():
            mb_info("Nothing to Save", "Convert an EPUB file to text before saving.")
            return
        initial_dir = os.path.dirname(self.epub_source_path) if self.epub_source_path else os.getcwd()
        base_stem = os.path.splitext(os.path.basename(self.epub_source_path))[0] if self.epub_source_path else "converted_epub"
        save_path = fd_save_file(
            title="Save Converted Text Document",
            initialdir=initial_dir,
            initialfile=f"{base_stem}.txt",
            defaultextension=".txt",
            filetypes=[("Text Document", "*.txt"), ("Markdown File", "*.md"), ("All Files", "*.*")],
        )
        if not save_path:
            return
        try:
            with open(save_path, "w", encoding="utf-8") as f:
                f.write(content)
            self.epub_last_saved_path = os.path.abspath(os.path.normpath(save_path))
            self.epub_send_reviewer_btn.config(state="normal")
            saved_size = format_file_size(os.path.getsize(save_path))
            self.status_var.set(f"Saved text document: {save_path} ({saved_size})")
            if mb_ask("Text File Saved", f"Converted text saved ({saved_size}):\n{save_path}\n\nOpen now?"):
                self._open_file_os(save_path)
        except Exception as exc:
            mb_error("Save Failed", f"Could not save text file:\n{exc}")

    def epub_copy_text(self) -> None:
        content = self.epub_preview_box.get("1.0", "end-1c")
        if content.strip():
            self.root.clipboard_clear()
            self.root.clipboard_append(content)
            self.status_var.set("Copied converted EPUB text to clipboard.")

    def epub_send_to_reviewer(self) -> None:
        if not self.epub_last_saved_path or not os.path.isfile(self.epub_last_saved_path):
            mb_info("Save Required", "Save the .txt file first before sending it to the Document Reviewer.")
            return
        if self._is_running:
            mb_info("Reviewer Busy", "Wait for the current Document Reviewer job to finish.")
            return
        if self.epub_last_saved_path not in self.selected_files:
            self.selected_files.append(self.epub_last_saved_path)
            self._invalidate_doc_cache()
            self.refresh_file_list()
        self._switch_tab("reviewer")
        self.status_var.set(f"Added '{os.path.basename(self.epub_last_saved_path)}' to Document Reviewer.")

    def _set_pdf_controls_state(self, converting: bool) -> None:
        state_idle = "disabled" if converting else "normal"
        for widget in (
            self.pdf_browse_btn,
            self.pdf_clear_file_btn,
            self.pdf_convert_btn,
            self.pdf_all_pages_chk,
            self.pdf_markers_chk,
            self.pdf_hyphens_chk,
            self.pdf_blanks_chk,
            self.pdf_auto_ocr_chk,
            self.ocr_dpi_entry,
            self.ocr_workers_entry,
            self.ocr_lang_entry,
            self.pdf_spreads_chk,
            self.tesseract_path_entry,
            self.tess_browse_btn,
            self.pdf_password_entry,
        ):
            widget.config(state=state_idle)
        if converting:
            self.pdf_start_entry.config(state="disabled")
            self.pdf_end_entry.config(state="disabled")
            self.pdf_stop_btn.config(state="normal")
            self.pdf_save_btn.config(state="disabled")
            self.pdf_save_top_btn.config(state="disabled")
            self.pdf_copy_btn.config(state="disabled")
            self.pdf_send_reviewer_btn.config(state="disabled")
        else:
            self._pdf_toggle_page_range()
            self.pdf_stop_btn.config(state="disabled")
            has_text = bool(self.pdf_preview_box.get("1.0", "end-1c").strip())
            save_state = "normal" if has_text else "disabled"
            self.pdf_save_btn.config(state=save_state)
            self.pdf_save_top_btn.config(state=save_state)
            self.pdf_copy_btn.config(state=save_state)
            has_saved = bool(
                self.pdf_last_saved_path and os.path.isfile(self.pdf_last_saved_path)
            )
            self.pdf_send_reviewer_btn.config(state="normal" if has_saved else "disabled")

    def _set_epub_controls_state(self, converting: bool) -> None:
        state_idle = "disabled" if converting else "normal"
        for widget in (
            self.epub_browse_btn,
            self.epub_clear_file_btn,
            self.epub_convert_btn,
            self.epub_markers_chk,
            self.epub_normalize_chk,
        ):
            widget.config(state=state_idle)
        if converting:
            self.epub_stop_btn.config(state="normal")
            self.epub_save_btn.config(state="disabled")
            self.epub_save_top_btn.config(state="disabled")
            self.epub_copy_btn.config(state="disabled")
            self.epub_send_reviewer_btn.config(state="disabled")
        else:
            self.epub_stop_btn.config(state="disabled")
            has_text = bool(self.epub_preview_box.get("1.0", "end-1c").strip())
            save_state = "normal" if has_text else "disabled"
            self.epub_save_btn.config(state=save_state)
            self.epub_save_top_btn.config(state=save_state)
            self.epub_copy_btn.config(state=save_state)
            has_saved = bool(
                self.epub_last_saved_path and os.path.isfile(self.epub_last_saved_path)
            )
            self.epub_send_reviewer_btn.config(state="normal" if has_saved else "disabled")

    # =========================================================================
    # Tab 4 Actions: DjVuLibre Config, Inspection, Conversion & Auto-OCR
    # =========================================================================

    def _update_djvu_status(self) -> None:
        if not hasattr(self, "djvulibre_path_var") or not hasattr(self, "djvu_tool_status_lbl"):
            return
        djvu_dir = self.djvulibre_path_var.get().strip()
        ready, _reason, tools = check_djvu_readiness(djvu_dir)
        if ready:
            ocr_tag = " (+ ddjvu)" if "ddjvu" in tools else ""
            self.djvu_tool_status_lbl.config(text=f"✓ Ready{ocr_tag}", fg=COLORS["emerald_light"])
        else:
            self.djvu_tool_status_lbl.config(text="✕ djvutxt not found", fg=COLORS["error_fg"])

    def browse_djvulibre_path(self) -> None:
        if self._djvu_converting:
            return
        filetypes = (
            [("DjVuLibre Executable (djvutxt.exe)", "djvutxt.exe;*.exe"), ("All Files", "*.*")]
            if platform.system() == "Windows"
            else [("All Files", "*.*")]
        )
        path = fd_open_file(
            title="Locate djvutxt Executable (inside your DjVuLibre folder)",
            filetypes=filetypes,
        )
        if path:
            norm = os.path.abspath(os.path.normpath(path))
            folder = os.path.dirname(norm) if os.path.isfile(norm) else norm
            self.djvulibre_path_var.set(folder)
            self._update_djvu_status()
            if self.djvu_source_path and os.path.isfile(self.djvu_source_path):
                self._inspect_djvu_async(self.djvu_source_path)

    def _on_djvu_ocr_manual_toggle(self) -> None:
        if not self.djvu_source_path:
            return
        if self.djvu_auto_ocr_var.get():
            self.djvu_process_lbl.config(
                text="Selected Process: DjVu Text Layer + Auto-OCR on Scanned Pages (manual)",
                fg=COLORS["cyan_bright"],
            )
        else:
            self.djvu_process_lbl.config(
                text="Selected Process: Direct Hidden-Text Layer Extraction Only (manual)",
                fg=COLORS["emerald_light"],
            )

    def djvu_select_file(self) -> None:
        if self._djvu_converting:
            return
        path = fd_open_file(
            title="Select a DjVu File to Convert to Text",
            filetypes=[("DjVu Documents", "*.djvu *.djv"), ("All Files", "*.*")],
        )
        if not path:
            return
        norm = os.path.abspath(os.path.normpath(path))
        self.djvu_source_path = norm
        self.djvu_last_saved_path = None
        self.djvu_send_reviewer_btn.config(state="disabled")
        self.djvu_file_name_lbl.config(text=os.path.basename(norm))
        self.djvu_file_meta_lbl.config(text="Analyzing DjVu structure & text layer...")
        self.djvu_process_lbl.config(text="Auto-Selected Process: Inspecting DjVu...", fg=COLORS["sys_fg"])
        self.status_var.set(f"Inspecting {os.path.basename(norm)}...")
        self._inspect_djvu_async(norm)

    def _inspect_djvu_async(self, path: str) -> None:
        djvu_dir = self.djvulibre_path_var.get().strip()

        def _worker():
            try:
                size = format_file_size(os.path.getsize(path)) if os.path.isfile(path) else "?"
                meta = inspect_djvu_and_detect_process(path, djvulibre_path=djvu_dir)
                self._safe_after(
                    lambda: self._apply_djvu_inspection(path, meta, size, None)
                )
            except Exception as exc:
                self._safe_after(lambda e=str(exc): self._apply_djvu_inspection(path, {}, "?", e))

        threading.Thread(target=_worker, daemon=True).start()

    def _apply_djvu_inspection(
        self, path: str, meta: Dict[str, object], size: str, error_text: Optional[str]
    ) -> None:
        if path != self.djvu_source_path:
            return
        if error_text:
            self.djvu_total_pages = 0
            self.djvu_detected_type = ""
            self.djvu_file_meta_lbl.config(text=f"Could not inspect DjVu: {error_text}")
            self.djvu_process_lbl.config(text="Auto-Selected Process: Inspection failed", fg=COLORS["error_fg"])
            mb_error("DjVu Read Error", f"Failed to inspect DjVu:\n{error_text}")
            return

        pages = int(meta.get("page_count", 0) or 0)
        djvu_type = str(meta.get("djvu_type", ""))
        auto_ocr = bool(meta.get("auto_ocr", False))
        process_text = str(meta.get("recommended_process", ""))
        self.djvu_total_pages = pages
        self.djvu_detected_type = djvu_type
        self.djvu_auto_ocr_var.set(auto_ocr)

        pages_txt = f"{pages:,} page(s)" if pages > 0 else "DjVu Document"
        self.djvu_file_meta_lbl.config(
            text=f"{pages_txt}  •  {size}\n{os.path.dirname(path)}"
        )

        if djvu_type == "text_layer":
            color = COLORS["emerald_light"]
        elif djvu_type == "scanned":
            ready_ocr, reason_ocr = check_ocr_readiness(self.tesseract_path_var.get())
            if not meta.get("has_ddjvu"):
                color = COLORS["sys_fg"]
            elif not ready_ocr:
                process_text += f"\n⚠ OCR Setup Needed: {reason_ocr}"
                color = COLORS["sys_fg"]
            else:
                color = COLORS["cyan_bright"]
        else:
            color = COLORS["sys_fg"]

        self.djvu_process_lbl.config(text=f"Auto-Selected Process: {process_text}", fg=color)
        self.djvu_progress_bar["value"] = 0
        self.djvu_progress_lbl.config(text="Conversion progress: Ready")
        self.status_var.set(f"Loaded {os.path.basename(path)} ({pages_txt}).")

    def djvu_clear_all(self) -> None:
        if self._djvu_converting:
            return
        self.djvu_source_path = None
        self.djvu_total_pages = 0
        self.djvu_detected_type = ""
        self.djvu_last_saved_path = None
        self.djvu_file_name_lbl.config(text="No DjVu file selected")
        self.djvu_file_meta_lbl.config(text="Click '+ Insert DjVu File' to choose a .djvu or .djv book.")
        self.djvu_process_lbl.config(text="Auto-Selected Process: Waiting for DjVu...", fg=COLORS["cyan_bright"])
        self.djvu_auto_ocr_var.set(False)
        self.djvu_progress_bar["value"] = 0
        self.djvu_progress_lbl.config(text="Conversion progress: Idle")
        self.djvu_stats_lbl.config(text="Ready to convert DjVu books (.djvu / .djv) to plain text (.txt).")
        self.djvu_preview_stats_lbl.config(text="0 words  |  0 characters")
        self.djvu_preview_box.delete("1.0", tk.END)
        self.djvu_preview_box.insert(
            "1.0",
            "Insert any DjVu file (.djvu or .djv) on the left.\n"
            "The app will inspect its DjVu structure, detect whether it has an embedded "
            "hidden text layer (extracted via DjVuLibre djvutxt) or is a scanned image-only "
            "DjVu (extracted via ddjvu + Tesseract Auto-OCR).\n\n"
            "Click 'Convert DjVu to Text' to preview the extracted text here, "
            "then save it as .txt anywhere.",
        )
        self.djvu_save_btn.config(state="disabled")
        self.djvu_save_top_btn.config(state="disabled")
        self.djvu_copy_btn.config(state="disabled")
        self.djvu_send_reviewer_btn.config(state="disabled")
        self.status_var.set("Cleared DjVu-to-Text converter.")

    def djvu_start_conversion(self) -> None:
        if self._djvu_converting:
            return
        if not self.djvu_source_path or not os.path.isfile(self.djvu_source_path):
            mb_warn("No DjVu Selected", "Please click '+ Insert DjVu File' first.")
            return

        djvu_dir = self.djvulibre_path_var.get().strip()
        ready_djvu, reason_djvu, tools = check_djvu_readiness(djvu_dir)
        if not ready_djvu:
            mb_error(
                "DjVuLibre Not Found",
                f"{reason_djvu}\n\n"
                "1. Install DjVuLibre for Windows (includes djvutxt.exe & ddjvu.exe)\n"
                "2. Click 'Browse' next to 'DjVuLibre Folder / djvutxt Path' and select djvutxt.exe.",
            )
            return

        auto_ocr = bool(self.djvu_auto_ocr_var.get())
        tesseract_cmd = self.tesseract_path_var.get().strip()
        if auto_ocr:
            if "ddjvu" not in tools:
                mb_error(
                    "ddjvu Missing",
                    "Auto-OCR on scanned DjVu pages requires 'ddjvu' from DjVuLibre alongside 'djvutxt'.",
                )
                return
            ready_ocr, reason_ocr = check_ocr_readiness(tesseract_cmd)
            if not ready_ocr:
                mb_error(
                    "OCR Not Ready",
                    f"Auto-OCR is enabled for DjVu, but Tesseract OCR setup is incomplete:\n\n{reason_ocr}\n\n"
                    "Configure Tesseract OCR in Tab 2 first.",
                )
                return

        try:
            ocr_dpi = int(self.ocr_dpi_var.get().strip())
            ocr_dpi = max(72, min(ocr_dpi, MAX_OCR_DPI))
        except ValueError:
            ocr_dpi = DEFAULT_OCR_DPI
        ocr_lang = self.ocr_lang_var.get().strip() or DEFAULT_OCR_LANG

        self._djvu_converting = True
        self._djvu_cancel_event.clear()
        self._set_djvu_controls_state(converting=True)
        self.djvu_progress_bar["value"] = 0
        self.djvu_progress_lbl.config(text="Conversion progress: Starting...")
        self.status_var.set(f"Converting {os.path.basename(self.djvu_source_path)}...")
        self.progress.start(12)

        opts = {
            "path": self.djvu_source_path,
            "include_markers": bool(self.djvu_markers_var.get()),
            "normalize_blanks": bool(self.djvu_normalize_var.get()),
            "auto_ocr": auto_ocr,
            "djvulibre_path": djvu_dir,
            "tesseract_cmd": tesseract_cmd,
            "ocr_dpi": ocr_dpi,
            "ocr_lang": ocr_lang,
            "split_spreads": bool(self.split_spreads_var.get()),
        }
        threading.Thread(target=self._djvu_convert_worker, args=(opts,), daemon=True).start()

    def djvu_cancel_conversion(self) -> None:
        if not self._djvu_converting:
            return
        self._djvu_cancel_event.set()
        self.djvu_progress_lbl.config(text="Conversion progress: Stopping...")
        self.status_var.set("Stopping DjVu conversion...")

    def _djvu_convert_worker(self, opts: dict) -> None:
        started = time.perf_counter()

        def _on_prog(done: int, total: int, method_used: str) -> None:
            pct = (done / max(1, total)) * 100.0
            self._safe_after(
                lambda d=done, t=total, p=pct, m=method_used: self._update_djvu_progress(d, t, p, m)
            )

        try:
            text, err, stats = extract_djvu_text(
                opts["path"],
                include_section_markers=bool(opts["include_markers"]),
                normalize_blanks=bool(opts["normalize_blanks"]),
                auto_ocr=bool(opts["auto_ocr"]),
                djvulibre_path=str(opts["djvulibre_path"]),
                tesseract_cmd=str(opts["tesseract_cmd"]),
                ocr_dpi=int(opts["ocr_dpi"]),
                ocr_lang=str(opts["ocr_lang"]),
                split_spreads=bool(opts["split_spreads"]),
                cancel_event=self._djvu_cancel_event,
                on_progress=_on_prog,
            )
            elapsed = time.perf_counter() - started
            if err:
                self._safe_after(lambda e=err, s=stats: self._djvu_finish_conversion("", elapsed, e, s, False))
                return
            self._safe_after(lambda t=text, s=stats, e=elapsed: self._djvu_finish_conversion(t, e, None, s, False))
        except GenerationCancelled:
            elapsed = time.perf_counter() - started
            self._safe_after(lambda e=elapsed: self._djvu_finish_conversion("", e, None, None, True))
        except Exception as exc:
            elapsed = time.perf_counter() - started
            self._safe_after(lambda e=str(exc): self._djvu_finish_conversion("", elapsed, e, None, False))

    def _update_djvu_progress(self, done: int, total: int, pct: float, method_used: str) -> None:
        self.djvu_progress_bar["value"] = pct
        if done > 0:
            self.djvu_progress_lbl.config(
                text=f"Conversion progress: Page {done:,} of {total:,} ({pct:.0f}%)  •  {method_used}"
            )
        else:
            self.djvu_progress_lbl.config(text=f"Conversion progress: {method_used}")

    def _djvu_finish_conversion(
        self,
        text: str,
        elapsed: float,
        error_text: Optional[str],
        stats: Optional[Dict[str, object]] = None,
        cancelled: bool = False,
    ) -> None:
        self.progress.stop()
        self._djvu_converting = False
        self._set_djvu_controls_state(converting=False)
        stats = stats or {}

        if cancelled:
            self.djvu_progress_lbl.config(text=f"Conversion progress: Stopped by user ({elapsed:.2f}s)")
            self.status_var.set("DjVu conversion stopped.")
            return

        if error_text:
            self.djvu_progress_lbl.config(text="Conversion progress: Failed")
            self.status_var.set("DjVu conversion failed.")
            self.djvu_save_btn.config(state="disabled")
            self.djvu_save_top_btn.config(state="disabled")
            self.djvu_copy_btn.config(state="disabled")
            self.djvu_send_reviewer_btn.config(state="disabled")
            mb_error("DjVu Conversion Error", error_text)
            return

        if text and self.djvu_source_path and self.djvu_markers_var.get():
            try:
                save_text_cache(self.djvu_source_path, text, stats)
            except Exception as exc:
                LOG.warning("Could not save DjVu text cache: %s", exc)

        self.djvu_preview_box.delete("1.0", tk.END)
        if text:
            self.djvu_preview_box.insert("1.0", text)
            self.djvu_preview_box.see("1.0")
            self.djvu_save_btn.config(state="normal")
            self.djvu_save_top_btn.config(state="normal")
            self.djvu_copy_btn.config(state="normal")
            self.djvu_progress_bar["value"] = 100
        else:
            self.djvu_preview_box.insert("1.0", "[No text extracted from DjVu.]")
            self.djvu_save_btn.config(state="disabled")
            self.djvu_save_top_btn.config(state="disabled")
            self.djvu_copy_btn.config(state="disabled")

        word_count = len(text.split()) if text else 0
        self.djvu_preview_stats_lbl.config(text=f"{word_count:,} words  |  {len(text):,} characters")
        pages = int(stats.get("pages", 0) or 0)
        direct_pages = int(stats.get("direct_pages", 0) or 0)
        ocr_pages = int(stats.get("ocr_pages", 0) or 0)
        breakdown = f"{direct_pages:,} direct, {ocr_pages:,} OCR" if ocr_pages else f"{pages:,} page(s)"
        self.djvu_progress_lbl.config(text=f"Conversion progress: Completed ({pages:,} page(s) in {elapsed:.2f}s)")
        self.djvu_stats_lbl.config(
            text=f"Completed: {breakdown}  •  {word_count:,} words  •  ~{estimate_tokens(text):,} tokens"
        )
        self.status_var.set(f"DjVu conversion completed: {pages:,} page(s) in {elapsed:.2f}s.")

    def djvu_save_text_file(self) -> None:
        content = self.djvu_preview_box.get("1.0", "end-1c")
        if not content.strip():
            mb_info("Nothing to Save", "Convert a DjVu file to text before saving.")
            return
        initial_dir = os.path.dirname(self.djvu_source_path) if self.djvu_source_path else os.getcwd()
        base_stem = os.path.splitext(os.path.basename(self.djvu_source_path))[0] if self.djvu_source_path else "converted_djvu"
        save_path = fd_save_file(
            title="Save Converted Text Document",
            initialdir=initial_dir,
            initialfile=f"{base_stem}.txt",
            defaultextension=".txt",
            filetypes=[("Text Document", "*.txt"), ("Markdown File", "*.md"), ("All Files", "*.*")],
        )
        if not save_path:
            return
        try:
            with open(save_path, "w", encoding="utf-8") as f:
                f.write(content)
            self.djvu_last_saved_path = os.path.abspath(os.path.normpath(save_path))
            self.djvu_send_reviewer_btn.config(state="normal")
            saved_size = format_file_size(os.path.getsize(save_path))
            self.status_var.set(f"Saved text document: {save_path} ({saved_size})")
            if mb_ask("Text File Saved", f"Converted text saved ({saved_size}):\n{save_path}\n\nOpen now?"):
                self._open_file_os(save_path)
        except Exception as exc:
            mb_error("Save Failed", f"Could not save text file:\n{exc}")

    def djvu_copy_text(self) -> None:
        content = self.djvu_preview_box.get("1.0", "end-1c")
        if content.strip():
            self.root.clipboard_clear()
            self.root.clipboard_append(content)
            self.status_var.set("Copied converted DjVu text to clipboard.")

    def djvu_send_to_reviewer(self) -> None:
        if not self.djvu_last_saved_path or not os.path.isfile(self.djvu_last_saved_path):
            mb_info("Save Required", "Save the .txt file first before sending it to the Document Reviewer.")
            return
        if self._is_running:
            mb_info("Reviewer Busy", "Wait for the current Document Reviewer job to finish.")
            return
        if self.djvu_last_saved_path not in self.selected_files:
            self.selected_files.append(self.djvu_last_saved_path)
            self._invalidate_doc_cache()
            self.refresh_file_list()
        self._switch_tab("reviewer")
        self.status_var.set(f"Added '{os.path.basename(self.djvu_last_saved_path)}' to Document Reviewer.")

    def _set_djvu_controls_state(self, converting: bool) -> None:
        state_idle = "disabled" if converting else "normal"
        for widget in (
            self.djvu_browse_btn,
            self.djvu_clear_file_btn,
            self.djvu_convert_btn,
            self.djvu_markers_chk,
            self.djvu_normalize_chk,
            self.djvu_auto_ocr_chk,
            self.djvulibre_path_entry,
            self.djvulibre_browse_btn,
        ):
            widget.config(state=state_idle)
        if converting:
            self.djvu_stop_btn.config(state="normal")
            self.djvu_save_btn.config(state="disabled")
            self.djvu_save_top_btn.config(state="disabled")
            self.djvu_copy_btn.config(state="disabled")
            self.djvu_send_reviewer_btn.config(state="disabled")
        else:
            self.djvu_stop_btn.config(state="disabled")
            has_text = bool(self.djvu_preview_box.get("1.0", "end-1c").strip())
            save_state = "normal" if has_text else "disabled"
            self.djvu_save_btn.config(state=save_state)
            self.djvu_save_top_btn.config(state=save_state)
            self.djvu_copy_btn.config(state=save_state)
            has_saved = bool(
                self.djvu_last_saved_path and os.path.isfile(self.djvu_last_saved_path)
            )
            self.djvu_send_reviewer_btn.config(state="normal" if has_saved else "disabled")

    # =========================================================================
    # Local LLM Switching, Embedding Auto-Detection & Budget Labels (Tab 1)
    # =========================================================================


    def _resolve_runtime_ctx(self, requested: int, floor: int = 0, model: str = "") -> int:
        """Clamp a requested context to the model's real maximum (one authority)."""
        name = normalize_ollama_model_name(model) or self._active_model
        profile = get_model_profile(name)
        max_ctx = int(self._model_max_ctx.get(name, int(profile["max_ctx"])))
        wanted = max(int(requested), int(floor))
        if max_ctx >= 512:
            wanted = min(wanted, max_ctx)
        return max(512, wanted)

    def _get_current_ctx_int(self) -> int:
        raw = self.ctx_var.get().strip()
        if raw.isdigit() and int(raw) >= 512:
            return int(raw)
        return self._model_ctx_memory.get(
            self._active_model, int(get_model_profile(self._active_model)["default_ctx"])
        )

    def _get_model_thinking_meta(self, model_name: str) -> Dict[str, object]:
        meta = self._model_thinking.get(model_name)
        if meta is not None:
            return meta
        caps = self._model_caps.get(model_name) or set()
        return parse_ollama_thinking_meta(list(caps), None)

    def _update_reasoning_state(self) -> None:
        """Enable reasoning for models exposing thinking support (bool or named levels)."""
        meta = self._get_model_thinking_meta(self._active_model)
        supported = bool(meta.get("supported"))
        if not supported:
            self.reasoning_var.set(False)
        try:
            self.reasoning_chk.config(state="normal" if supported else "disabled")
        except Exception:
            pass

    def _refresh_model_info_label(self) -> None:
        model = self._active_model
        max_ctx = self._model_max_ctx.get(model, int(get_model_profile(model)["max_ctx"]))
        cur_ctx = self._get_current_ctx_int()
        spec = self._model_specs.get(model, "")
        self.model_info_lbl.config(text=f"{model}{spec}  |  Max: {max_ctx:,}  |  Set: {cur_ctx:,}")
        self._update_preset_button_states(max_ctx)
        self._update_doc_budget_label()

    def _on_radio_model_change(self, model_key: str) -> None:
        if self._is_running:
            self.radio_model_var.set(self._active_model)
            return
        self._apply_model_selection(model_key, announce=True)

    def _on_combo_model_change(self, _event=None) -> None:
        if self._is_running:
            return
        chosen = normalize_ollama_model_name(self.model_var.get())
        if chosen and chosen != self._active_model:
            self._apply_model_selection(chosen, announce=True)

    def _on_ctx_manual_edit(self, *_args) -> None:
        if self._suppress_ctx_trace:
            return
        raw = self.ctx_var.get().strip()
        if raw.isdigit() and int(raw) >= 512:
            max_ctx = self._model_max_ctx.get(self._active_model, 262144)
            requested = int(raw)
            clamped = min(requested, max_ctx)
            self._model_ctx_memory[self._active_model] = clamped
            if clamped != requested:
                self._set_ctx_value(clamped)
                self.status_var.set(
                    f"Context limit clamped to the model maximum ({max_ctx:,} tokens)."
                )
            self._refresh_model_info_label()

    def _set_context_preset(self, value: int) -> None:
        if self._is_running:
            return
        max_ctx = self._model_max_ctx.get(self._active_model, 262144)
        clamped = min(value, max_ctx)
        self._set_ctx_value(clamped)
        self._model_ctx_memory[self._active_model] = clamped
        self._refresh_model_info_label()
        self.status_var.set(f"Context limit for {self._active_model} set to {clamped:,} tokens.")

    def _reset_model_default_ctx(self) -> None:
        if self._is_running:
            return
        default_ctx = int(get_model_profile(self._active_model)["default_ctx"])
        self._set_ctx_value(default_ctx)
        self._model_ctx_memory[self._active_model] = default_ctx
        self._refresh_model_info_label()
        self.status_var.set(f"Reset {self._active_model} context limit to default ({default_ctx:,} tokens).")

    def _set_ctx_value(self, value: int) -> None:
        self._suppress_ctx_trace = True
        try:
            self.ctx_var.set(str(value))
        finally:
            self._suppress_ctx_trace = False

    def _update_preset_button_states(self, max_ctx: int) -> None:
        cur_ctx = self._get_current_ctx_int()
        for preset_val, btn in self.preset_buttons.items():
            if self._is_running or preset_val > max_ctx:
                btn.configure(state="disabled")
            else:
                is_active = preset_val == cur_ctx
                btn.configure(
                    state="normal",
                    bg_color=COLORS["primary"] if is_active else COLORS["btn_sec"],
                    hover_color=COLORS["primary_hover"] if is_active else COLORS["primary"],
                    border_color=COLORS["cyan_bright"] if is_active else COLORS["border"],
                )

    def _apply_model_selection(self, model_name: str, announce: bool = True) -> None:
        clean = normalize_ollama_model_name(model_name)
        if not clean:
            return
        cur_raw = self.ctx_var.get().strip()
        if cur_raw.isdigit() and int(cur_raw) >= 512:
            self._model_ctx_memory[self._active_model] = int(cur_raw)

        self._active_model = clean
        profile = get_model_profile(clean)
        max_ctx = int(self._model_max_ctx.get(clean, int(profile["max_ctx"])))
        target_ctx = min(
            self._model_ctx_memory.get(clean, int(profile["default_ctx"])), max_ctx
        )

        self.model_var.set(clean)
        primary_keys = {k for k, _ in PRIMARY_MODELS}
        if clean in primary_keys:
            self.radio_model_var.set(clean)
        elif clean.split(":")[0] in primary_keys and clean.endswith(":latest"):
            self.radio_model_var.set(clean.split(":")[0])
        else:
            self.radio_model_var.set("")

        self._set_ctx_value(target_ctx)
        self._model_ctx_memory[clean] = target_ctx
        self._refresh_model_info_label()
        self._update_reasoning_state()

        if announce:
            self.status_var.set(f"Switched to {clean} — Context Limit synced to {target_ctx:,} tokens.")

        base_url = self.url_var.get().strip() or DEFAULT_OLLAMA_URL
        threading.Thread(target=self._probe_model_details_worker, args=(clean, base_url), daemon=True).start()

    def _probe_model_details_worker(self, model_name: str, base_url: str) -> None:
        try:
            info = fetch_ollama_model_info(model_name, base_url)
        except Exception:
            return
        self._safe_after(lambda: self._apply_probed_model_info(model_name, info))

    def _apply_probed_model_info(self, model_name: str, info: Dict[str, Optional[object]]) -> None:
        native_ctx = info.get("native_ctx")
        if isinstance(native_ctx, int) and native_ctx >= 512:
            self._model_max_ctx[model_name] = native_ctx

        specs = [str(info[k]) for k in ("parameter_size", "quantization") if info.get(k)]
        self._model_specs[model_name] = f" ({', '.join(specs)})" if specs else ""
        capabilities = info.get("capabilities")
        if isinstance(capabilities, list):
            self._model_caps[model_name] = {str(item) for item in capabilities}
        thinking_meta = info.get("thinking_meta")
        if isinstance(thinking_meta, dict):
            self._model_thinking[model_name] = thinking_meta
        if model_name != self._active_model:
            return

        max_ctx = self._model_max_ctx.get(model_name, int(get_model_profile(model_name)["max_ctx"]))
        cur_raw = self.ctx_var.get().strip()
        if cur_raw.isdigit() and int(cur_raw) > max_ctx:
            self._set_ctx_value(max_ctx)
            self._model_ctx_memory[model_name] = max_ctx
        self._refresh_model_info_label()
        self._update_reasoning_state()

    def detect_models(self, silent: bool = False) -> None:
        base_url = self.url_var.get().strip() or DEFAULT_OLLAMA_URL
        if not silent:
            self.status_var.set("Detecting local Ollama chat & embedding models...")

        def _worker():
            try:
                tags = fetch_ollama_tags(base_url)
                self._safe_after(lambda: self._apply_detected_models(tags, None, silent))
            except Exception as exc:
                LOG.warning("Model detection failed: %s", exc)
                self._safe_after(
                    lambda e=str(exc): self._apply_detected_models([], e, silent)
                )

        threading.Thread(target=_worker, daemon=True).start()

    def _apply_detected_models(
        self, tags: List[Dict[str, object]], error: Optional[str], silent: bool
    ) -> None:
        if error:
            self.embed_info_lbl.config(
                text="RAG Engine: BM25 + Phrase (Ollama unreachable)", fg=COLORS["muted"]
            )
            if not silent:
                self.status_var.set("Model detection failed.")
                mb_warn("Ollama Connection", f"Could not fetch models from Ollama:\n{error}")
            return

        models = [str(tag["name"]) for tag in tags if tag.get("name")]
        self._installed_models = list(models)
        self._installed_digests = {
            str(tag["name"]): str(tag.get("digest") or "")
            for tag in tags
            if tag.get("name")
        }
        self._embed_model = detect_installed_embed_model(models)
        self._update_top_hint_badge()

        if self._embed_model:
            self.embed_info_lbl.config(
                text=f"RAG Engine: Semantic ({self._embed_model}) + BM25 Hybrid \u2713",
                fg=COLORS["emerald_light"],
            )
        else:
            self.embed_info_lbl.config(
                text="RAG Engine: BM25 + Phrase (optional: ollama pull nomic-embed-text)",
                fg=COLORS["muted"],
            )

        for model_key, base_label in PRIMARY_MODELS:
            radio = self.model_radios.get(model_key)
            if radio is not None:
                found = is_model_in_installed_list(model_key, models)
                radio.config(
                    text=f"{base_label} {'✓' if found else '✗'}",
                    fg=COLORS["text"] if found else COLORS["muted"],
                )

        chat_models = [m for m in models if "embed" not in m.lower()] or list(models)
        combined: List[str] = []
        for model_name in chat_models:
            if model_name not in combined:
                combined.append(model_name)
        for model_key, _label in PRIMARY_MODELS:
            if is_model_in_installed_list(model_key, models) and not is_model_in_installed_list(
                model_key, combined
            ):
                combined.append(model_key)
        if self._active_model and not is_model_in_installed_list(self._active_model, combined):
            combined.insert(0, self._active_model)

        self.model_combo["values"] = combined
        if not silent:
            emb_msg = f" (Embed: {self._embed_model})" if self._embed_model else ""
            self.status_var.set(f"Detected {len(models)} installed Ollama model(s){emb_msg}.")

    # =========================================================================
    # File Management, Disk Cache Status & Pre-Flight Token Budget (Tab 1)
    # =========================================================================

    def add_files(self) -> None:
        if self._is_running:
            return
        patterns = " ".join(f"*{ext}" for ext in SUPPORTED_EXTS)
        paths = fd_open_files(
            title="Select Text, Word, PDF, EPUB, or DjVu Documents",
            filetypes=[
                ("All Supported Documents", patterns),
                ("Word Documents", "*.docx"),
                ("PDF Documents", "*.pdf"),
                ("EPUB Documents", "*.epub"),
                ("DjVu Documents", "*.djvu *.djv"),
                ("Text / Markdown / CSV / Log", "*.txt *.md *.csv *.log"),
            ],
        )
        if not paths:
            return
        rejected = []
        for raw_path in paths:
            norm = os.path.abspath(os.path.normpath(raw_path))
            if not norm.lower().endswith(SUPPORTED_EXTS):
                rejected.append(os.path.basename(norm))
                continue
            if norm not in self.selected_files:
                self.selected_files.append(norm)
        if rejected:
            mb_warn("Unsupported File(s) Skipped", f"Skipped: {', '.join(rejected)}")
        self._invalidate_doc_cache()
        self.refresh_file_list()

    def add_folder(self) -> None:
        if self._is_running:
            return
        folder = fd_directory(title="Select Folder Containing Documents")
        if not folder:
            return
        added = 0
        try:
            if self.recursive_var.get():
                for dirpath, _dirnames, filenames in os.walk(folder):
                    for fname in sorted(filenames):
                        if fname.lower().endswith(SUPPORTED_EXTS):
                            fp = os.path.abspath(os.path.normpath(os.path.join(dirpath, fname)))
                            if os.path.isfile(fp) and fp not in self.selected_files:
                                self.selected_files.append(fp)
                                added += 1
            else:
                for fname in sorted(os.listdir(folder)):
                    fp = os.path.abspath(os.path.normpath(os.path.join(folder, fname)))
                    if os.path.isfile(fp) and fname.lower().endswith(SUPPORTED_EXTS) and fp not in self.selected_files:
                        self.selected_files.append(fp)
                        added += 1
        except OSError as exc:
            mb_error("Folder Access Error", f"Could not read folder:\n{exc}")
            return
        if added == 0:
            mb_info("No New Files Found", f"No new supported files ({', '.join(SUPPORTED_EXTS)}) found.")
        self._invalidate_doc_cache()
        self.refresh_file_list()

    def remove_selected_files(self) -> None:
        if self._is_running:
            return
        indices = list(self.file_listbox.curselection())
        if not indices:
            return
        for idx in reversed(indices):
            del self.selected_files[idx]
        self._invalidate_doc_cache()
        self.refresh_file_list()

    def clear_files(self) -> None:
        if self._is_running:
            return
        self.selected_files.clear()
        self._invalidate_doc_cache()
        self.refresh_file_list()

    def _invalidate_doc_cache(self) -> None:
        self._cached_doc_key = None
        self._cached_doc_text = ""
        self._book_cache = None

    def _refresh_book_cache_status_label(self) -> None:
        """Kick off a background cache read; large JSON must never block Tk."""
        if not self.selected_files:
            self.doc_cache_lbl.config(text="")
            return
        self._cache_status_token += 1
        token = self._cache_status_token
        files = tuple(self.selected_files)

        def _worker():
            cache = self._book_cache
            if cache is None:
                cache = load_book_cache(files)
                if token == self._cache_status_token:
                    self._book_cache = cache
            self._safe_after(lambda: self._apply_cache_status(token, cache))

        threading.Thread(target=_worker, daemon=True).start()

    def _apply_cache_status(self, token: int, cache: Optional[Dict[str, object]]) -> None:
        if token != self._cache_status_token:
            return

        parts: List[str] = []
        try:
            text_info = text_cache_summary(tuple(self.selected_files))
        except Exception:
            text_info = {"kind": "none"}

        kind = str(text_info.get("kind", "none"))
        if kind == "plain_only":
            parts.append("Plain text (direct)")
        elif kind == "saved":
            pages = int(text_info.get("pages", 0) or 0)
            ocr_pages = int(text_info.get("ocr_pages", 0) or 0)
            seconds = int(float(text_info.get("seconds", 0) or 0))
            minutes, secs = divmod(seconds, 60)
            label = f"Text \u2713 {pages:,}p" if pages else "Text \u2713 saved"
            if ocr_pages:
                label += f" (OCR {minutes}:{secs:02d})"
            parts.append(label)
        elif kind == "paused_ocr":
            paused = int(text_info.get("paused_ocr", 0) or 0)
            parts.append(f"OCR paused ({paused:,}p cached)")
        elif kind == "partial":
            parts.append(f"Text {text_info.get('saved', 0)}/{text_info.get('total', 0)} saved")
        else:
            parts.append("Document text not yet extracted")

        if cache is None:
            parts.append("Digest not built")
            fg = COLORS["cyan"] if kind in ("plain_only", "saved", "paused_ocr") else COLORS["muted"]
            self.doc_cache_lbl.config(text="Cache:  " + "  \u2022  ".join(parts), fg=fg)
            return

        sections = cache.get("digest_sections") or []
        sec_done = len(sections) if isinstance(sections, list) else 0
        try:
            sec_tot = int(cache.get("digest_total_sections", 0) or 0)
        except (TypeError, ValueError):
            sec_tot = 0
        passages = cache.get("passages") or []
        n_pass = len(passages) if isinstance(passages, list) else 0
        embed_model = cache.get("embed_model")
        has_vectors = bool(
            embed_model and os.path.isfile(str(cache.get("_vectors_path") or ""))
        )

        if sec_tot > 0 and sec_done >= sec_tot:
            parts.append(f"Digest \u2713 ({sec_done}/{sec_tot} sec)")
        elif sec_done > 0:
            parts.append(f"Digest partial ({sec_done}/{sec_tot})")
        if n_pass > 0:
            rag_desc = (
                f"{n_pass} passages + {embed_model}" if has_vectors else f"{n_pass} BM25 passages"
            )
            parts.append(f"RAG \u2713 ({rag_desc})")

        self.doc_cache_lbl.config(
            text="Cache:  " + "  \u2022  ".join(parts), fg=COLORS["emerald_light"]
        )

    def clear_book_cache(self) -> None:
        if self._is_running:
            return
        if not self.selected_files:
            mb_info("No Documents", "Load a document first to manage its cache.")
            return

        targets: List[str] = []
        try:
            files_t = tuple(self.selected_files)
            targets.extend(get_book_cache_paths(files_t))
            targets.extend(_legacy_book_cache_paths(files_t))
        except Exception:
            pass
        for path in self.selected_files:
            targets.extend(get_text_cache_paths(path))
            targets.extend(_legacy_text_cache_paths(path))
            targets.append(get_page_cache_path(path))
            targets.append(_legacy_page_cache_path(path))

        self._book_cache = None
        removed = 0
        for cache_path in dict.fromkeys(targets):
            if not os.path.isfile(cache_path):
                continue
            try:
                os.remove(cache_path)
                removed += 1
            except OSError as exc:
                LOG.warning("Could not delete %s: %s", cache_path, exc)
                mb_error("Delete Cache Failed", str(exc))

        if removed:
            self.status_var.set(f"Deleted {removed} cache file(s) for the current selection.")
        else:
            self.status_var.set("No cache files existed for the current selection.")
        self._refresh_book_cache_status_label()

    def refresh_file_list(self) -> None:
        self.file_listbox.delete(0, tk.END)
        total_bytes = 0
        for path in self.selected_files:
            try:
                size = os.path.getsize(path)
                total_bytes += size
                label = f"{os.path.basename(path)}  ({format_file_size(size)})"
            except OSError:
                label = f"{os.path.basename(path)}  (missing)"
            self.file_listbox.insert(tk.END, label)

        count = len(self.selected_files)
        self._preflight_generation += 1
        gen = self._preflight_generation

        if count == 0:
            self._preflight_tokens = 0
            self.doc_stats_lbl.config(text=f"0 files selected  |  Supports: {', '.join(SUPPORTED_EXTS)}")
            self.doc_cache_lbl.config(text="")
            self.doc_budget_lbl.config(text="")
            return

        self._refresh_book_cache_status_label()
        self.doc_stats_lbl.config(text=f"{count} file(s) • {format_file_size(total_bytes)} • Estimating tokens...")
        files_snapshot = tuple(self.selected_files)

        def _estimate_worker():
            est = sum(quick_estimate_file_tokens(p) for p in files_snapshot)
            self._safe_after(lambda: self._apply_preflight_estimate(gen, count, total_bytes, est))

        threading.Thread(target=_estimate_worker, daemon=True).start()

    def _apply_preflight_estimate(self, gen: int, count: int, total_bytes: int, est_tokens: int) -> None:
        if gen != self._preflight_generation:
            return
        self._preflight_tokens = est_tokens
        self.doc_stats_lbl.config(text=f"{count} file(s) • {format_file_size(total_bytes)} • ~{est_tokens:,} tokens")
        self._update_doc_budget_label()

    def _update_doc_budget_label(self) -> None:
        if not self.selected_files or self._preflight_tokens <= 0:
            self.doc_budget_lbl.config(text="")
            return
        cur_ctx = self._resolve_runtime_ctx(self._get_current_ctx_int())
        safe_direct = min(int(cur_ctx * 0.72), DIRECT_FAST_CAP_TOKENS)
        if self._preflight_tokens <= safe_direct:
            self.doc_budget_lbl.config(
                text=f"✓ Fast Direct Pass ready (fits inside {cur_ctx:,} ctx)",
                fg=COLORS["emerald_light"],
            )
        else:
            self.doc_budget_lbl.config(
                text="⚡ Large Book Mode: Auto routes Q&A -> Hybrid RAG, Summaries -> Cached Digest",
                fg=COLORS["cyan_bright"],
            )

    # =========================================================================
    # Live Elapsed Timer
    # =========================================================================

    def _start_elapsed_timer(self, phase: str) -> None:
        self._run_started_at = time.perf_counter()
        self._phase_status = phase
        self._update_timer_display()

    def _set_phase_status(self, phase: str) -> None:
        self._phase_status = phase
        if self._is_running:
            elapsed = int(time.perf_counter() - self._run_started_at)
            mm, ss = divmod(elapsed, 60)
            self.status_var.set(f"{self._phase_status}  ({mm:02d}:{ss:02d} elapsed)")

    def _update_timer_display(self) -> None:
        if not self._is_running or self._closing:
            self._timer_after_id = None
            return
        elapsed = int(time.perf_counter() - self._run_started_at)
        mm, ss = divmod(elapsed, 60)
        self.status_var.set(f"{self._phase_status}  ({mm:02d}:{ss:02d} elapsed)")
        self._timer_after_id = self.root.after(1000, self._update_timer_display)

    def _stop_elapsed_timer(self) -> None:
        if self._timer_after_id is not None:
            try:
                self.root.after_cancel(self._timer_after_id)
            except Exception:
                pass
            self._timer_after_id = None

    # =========================================================================
    # Index-Once Book Digest & Hybrid RAG Engine (Tab 1)
    # =========================================================================

    def _ensure_documents_extracted(self, params: dict) -> str:
        files: Tuple[str, ...] = params["files"]
        file_key = tuple(
            (path, os.path.getmtime(path) if os.path.exists(path) else -1.0)
            for path in files
        )
        if self._cached_doc_key == file_key and self._cached_doc_text:
            return self._cached_doc_text

        self._safe_after(
            lambda: self._set_phase_status(f"Extracting text from {len(files)} document(s)")
        )
        doc_text, warnings, reused = build_documents_bundle(
            files,
            tesseract_cmd=params["tesseract_cmd"],
            ocr_dpi=params["ocr_dpi"],
            ocr_lang=params["ocr_lang"],
            passwords=params.get("passwords") or {},
            cancel_event=self._cancel_event,
            workers=int(params.get("ocr_workers", 8) or 8),
            split_spreads=bool(params.get("split_spreads", True)),
            djvulibre_path=str(params.get("djvulibre_path", "")),
        )
        if self._cancel_event.is_set():
            raise GenerationCancelled("Document extraction cancelled")

        cleaned = re.sub(r"^=== DOCUMENT.*$", "", doc_text, flags=re.MULTILINE)
        cleaned = re.sub(r"^--- Page .*$", "", cleaned, flags=re.MULTILINE).strip()
        if len(cleaned) < 40:
            raise RuntimeError(
                "No usable text was extracted from the selected file(s).\n"
                "For scanned PDFs enable Auto-OCR in Tab 2 and configure Tesseract; "
                "for locked PDFs provide the password."
            )

        self._cached_doc_key = file_key
        self._cached_doc_text = doc_text

        if reused:
            note = (
                f"[Loaded saved text for {reused} file(s) - OCR and extraction skipped]\n"
            )
            self._safe_after(lambda m=note: self._append_transcript(m, "system_note"))
        if warnings:
            warn_msg = "Document read warnings:\n\u2022 " + "\n\u2022 ".join(warnings) + "\n"
            self._safe_after(lambda m=warn_msg: self._append_transcript(m, "system_note"))
        return doc_text

    def _get_or_init_cache(self, files: Tuple[str, ...]) -> Dict[str, object]:
        fingerprint = compute_files_fingerprint(files)
        if self._book_cache is not None and self._book_cache.get("fingerprint") == fingerprint:
            return self._book_cache
        loaded = load_book_cache(files)
        if loaded is not None:
            self._book_cache = loaded
            return loaded
        self._book_cache = {
            "schema_version": CACHE_SCHEMA_VERSION,
            "fingerprint": fingerprint,
            "passages": [],
            "embed_model": None,
            "embed_fingerprint": None,
            "embed_dim": 0,
            "digest_model": None,
            "digest_total_sections": 0,
            "digest_sections": [],
            "digest_complete": False,
            "book_overview": "",
            "_vectors_path": get_book_cache_paths(files)[1],
        }
        return self._book_cache

    def _ensure_rag_index(
        self, params: dict, doc_text: str, cache: Dict[str, object]
    ) -> Tuple[List[Dict[str, object]], Optional[object], Optional[str]]:
        """Ensure passages and (optionally) embedding vectors exist in the cache."""
        passages = cache.get("passages") or []
        dirty = False
        if not isinstance(passages, list) or not passages:
            passages = build_rag_passages(doc_text)
            cache["passages"] = passages
            dirty = True

        embed_model = params.get("embed_model")
        embed_fp: Optional[str] = None
        if embed_model:
            digest = self._installed_digests.get(str(embed_model), "")
            embed_fp = f"{embed_model}|{digest}"

        vectors: Optional[object] = None
        if embed_model and passages:
            same_model = cache.get("embed_model") == embed_model
            same_source = cache.get("embed_fingerprint") == embed_fp
            if same_model and same_source:
                vectors = load_cache_vectors(cache, len(passages))
            if vectors is None:
                self._safe_after(
                    lambda n=len(passages), em=embed_model: self._append_transcript(
                        f"[Building one-time semantic RAG index: {n} passages via '{em}'...]\n",
                        "chunk_progress",
                    )
                )

                def _on_emb_prog(done: int, total: int) -> None:
                    self._safe_after(
                        lambda d=done, t=total, em=embed_model: self._set_phase_status(
                            f"Embedding passages ({d}/{t}) via {em}"
                        )
                    )

                started = time.perf_counter()
                try:
                    vectors = ollama_embed_texts(
                        [str(p["text"]) for p in passages],
                        embed_model=str(embed_model),
                        base_url=params["base_url"],
                        cancel_event=self._cancel_event,
                        on_progress=_on_emb_prog,
                    )
                except GenerationCancelled:
                    raise
                except Exception as exc:
                    LOG.warning("Embedding failed for %s: %s", embed_model, exc)
                    vectors = None
                    self._safe_after(
                        lambda e=str(exc): self._append_transcript(
                            f"  \u2022 Embedding skipped ({e}) - using BM25 + Phrase retrieval\n",
                            "chunk_progress",
                        )
                    )

                if vectors is not None and len(vectors) == len(passages):  # type: ignore[arg-type]
                    cache["embeddings"] = vectors
                    cache["embed_model"] = embed_model
                    cache["embed_fingerprint"] = embed_fp
                    try:
                        cache["embed_dim"] = (
                            int(vectors.shape[1])  # type: ignore[attr-defined]
                            if hasattr(vectors, "shape")
                            else len(vectors[0])  # type: ignore[index]
                        )
                    except Exception:
                        cache["embed_dim"] = 0
                    try:
                        save_book_cache(params["files"], cache, include_vectors=True)
                        elapsed = time.perf_counter() - started
                        self._safe_after(
                            lambda n=len(passages), s=elapsed: self._append_transcript(
                                f"  \u2713 Semantic RAG embeddings cached ({n} passages in {s:.1f}s)\n",
                                "chunk_progress",
                            )
                        )
                    except Exception as exc:
                        LOG.warning("Could not persist embeddings: %s", exc)
                    dirty = False
                else:
                    vectors = None

        if dirty and not self._cancel_event.is_set():
            try:
                save_book_cache(params["files"], cache, include_vectors=False)
                self._safe_after(self._refresh_book_cache_status_label)
            except Exception as exc:
                LOG.warning("Could not save cache passages: %s", exc)

        active_embed = str(cache.get("embed_model")) if vectors is not None else None
        return passages, vectors, active_embed

    def _ensure_book_digest(
        self,
        params: dict,
        doc_text: str,
        cache: Dict[str, object],
        force_rebuild: bool = False,
    ) -> str:
        """Build or resume the disk-cached structured Book Digest."""
        sections_raw = split_document_into_chunks(
            doc_text, max_chunk_chars=DIGEST_SECTION_CHARS, overlap_chars=1000
        )
        total_sec = len(sections_raw)
        if total_sec == 0:
            raise RuntimeError("The document is empty - there is nothing to digest.")

        def _render() -> str:
            text = format_cached_digest_text(cache)
            if not cache.get("digest_complete"):
                text = (
                    "[PARTIAL DIGEST - some sections are missing; state this if it "
                    "affects the answer]\n\n" + text
                )
            return text

        existing: List[dict] = []
        if not force_rebuild:
            for section in cache.get("digest_sections") or []:
                if (
                    isinstance(section, dict)
                    and isinstance(section.get("index"), int)
                    and isinstance(section.get("summary"), str)
                ):
                    existing.append(section)

        cached_complete = (
            not force_rebuild
            and bool(cache.get("digest_complete"))
            and int(cache.get("digest_total_sections", 0) or 0) == total_sec
            and len(existing) == total_sec
        )
        if cached_complete:
            self._safe_after(
                lambda n=total_sec, m=cache.get("digest_model", "cached"): self._append_transcript(
                    f"[Loaded Cached Book Digest from disk ({n}/{n} sections \u2022 built with {m})"
                    " - skipping chunk loop]\n",
                    "system_note",
                )
            )
            return _render()

        if int(cache.get("digest_total_sections", 0) or 0) != total_sec:
            existing = []

        cache["digest_complete"] = False
        cache["digest_total_sections"] = total_sec
        cache["digest_model"] = params["model"]

        done_indices = {int(section["index"]) for section in existing}
        map_ctx = self._resolve_runtime_ctx(
            params["num_ctx"], model=params["model"]
        )

        resume_note = f" (resuming from section {len(done_indices) + 1})" if done_indices else ""
        self._safe_after(
            lambda: self._append_transcript(
                f"[Building One-Time Book Digest: {total_sec} sections at {map_ctx:,} ctx"
                f"{resume_note} - saved to .bookcache.json so future questions run in 1 fast pass]\n",
                "system_note",
            )
        )

        page_re = re.compile(r"---\s*Page\s+(\d+)(?:\s*\[OCR\])?\s*---")
        cancelled = False
        section_times: List[float] = []

        for idx, sec_text in enumerate(sections_raw, start=1):
            if self._cancel_event.is_set():
                cancelled = True
                break
            if idx in done_indices:
                continue

            started = time.perf_counter()
            self._safe_after(
                lambda i=idx, n=total_sec: self._set_phase_status(
                    f"Building one-time Book Digest: Section {i}/{n} on "
                    f"{params['model']} ({map_ctx:,} ctx)"
                )
            )

            page_numbers = page_re.findall(sec_text)
            location = (
                f"pp. {page_numbers[0]}-{page_numbers[-1]}"
                if page_numbers
                else f"Part {idx}"
            )

            digest_sys = (
                "You are building a permanent, information-dense structured index of one "
                "section of a book or document.\n"
                "Extract compact, high-accuracy bullet notes covering:\n"
                "1) Main Events, Arguments & Takeaways\n"
                "2) Key People / Historical Figures / Authors (full names & roles)\n"
                "3) Key Places, Organizations, Terms & Dates\n"
                "4) Important Facts, Evidence, or Page References\n"
                "Be thorough on proper names and core ideas, while keeping wording tight "
                "(~250-400 words)."
            )
            digest_user = f"=== BOOK SECTION {idx} OF {total_sec} ({location}) ===\n{sec_text}"

            try:
                summary = self._invoke_backend(
                    params=params,
                    system_content=digest_sys,
                    user_content=digest_user,
                    num_ctx=map_ctx,
                    include_history=False,
                    on_chunk=None,
                    allow_partial=False,
                    think=False,
                )
            except GenerationCancelled:
                cancelled = True
                break

            elapsed = time.perf_counter() - started
            if not summary:
                LOG.warning("Empty digest summary for section %s/%s", idx, total_sec)
                continue

            section_times.append(elapsed)
            if len(section_times) > 5:
                section_times.pop(0)
            average = sum(section_times) / len(section_times)
            eta_text = format_duration(average * (total_sec - idx))
            LOG.info(
                "Digest section %s/%s in %.1fs (avg %.1fs, ETA %s)",
                idx,
                total_sec,
                elapsed,
                average,
                eta_text,
            )
            self._safe_after(
                lambda i=idx, n=total_sec, a=average, e=eta_text: self._set_phase_status(
                    f"Digest {i}/{n} \u2022 {a:.1f}s/section \u2022 ETA {e}"
                )
            )

            existing.append({"index": idx, "location": location, "summary": summary})
            existing.sort(key=lambda section: int(section["index"]))
            cache["digest_sections"] = existing
            self._safe_after(
                lambda i=idx, n=total_sec, s=elapsed: self._append_transcript(
                    f"  \u2713 Indexed Section {i}/{n} ({s:.1f}s)\n", "chunk_progress"
                )
            )
            if idx % 2 == 0 or idx == total_sec:
                try:
                    save_book_cache(params["files"], cache, include_vectors=False)
                    self._safe_after(self._refresh_book_cache_status_label)
                except Exception as exc:
                    LOG.warning("Digest checkpoint failed: %s", exc)

        if cancelled or len(existing) < total_sec:
            try:
                save_book_cache(params["files"], cache, include_vectors=False)
                self._safe_after(self._refresh_book_cache_status_label)
            except Exception as exc:
                LOG.warning("Could not save partial digest: %s", exc)
            if cancelled:
                self._safe_after(
                    lambda: self._append_transcript(
                        "[Digest build stopped - completed sections were kept; "
                        "the remainder resumes next time]\n",
                        "system_note",
                    )
                )
            return _render()

        self._safe_after(
            lambda: self._set_phase_status(f"Synthesizing Master Book Overview on {params['model']}")
        )
        raw_notes = "\n\n".join(
            f"Section {section['index']}/{total_sec} ({section.get('location', '')}):\n"
            f"{section['summary']}"
            for section in existing
        )
        overview_ctx = self._resolve_runtime_ctx(
            params["num_ctx"], floor=8192, model=params["model"]
        )
        notes_budget = max(512, int(overview_ctx * 0.70))
        all_sec_notes = trim_text_to_tokens(raw_notes, notes_budget)

        try:
            overview = self._invoke_backend(
                params=params,
                system_content=(
                    "Create a concise ~350-word Master Overview of this book from the "
                    "section notes below. State its thesis, chronological arc, major "
                    "themes, and top key figures."
                ),
                user_content=all_sec_notes,
                num_ctx=overview_ctx,
                include_history=False,
                on_chunk=None,
                allow_partial=False,
                think=False,
            )
        except GenerationCancelled:
            try:
                save_book_cache(params["files"], cache, include_vectors=False)
            except Exception as exc:
                LOG.warning("Could not save digest before overview: %s", exc)
            return _render()

        cache["book_overview"] = overview
        if section_times:
            cache["digest_avg_seconds"] = round(sum(section_times) / len(section_times), 2)
        cache["digest_complete"] = True
        try:
            cache_path = save_book_cache(params["files"], cache, include_vectors=False)
            self._safe_after(self._refresh_book_cache_status_label)
            self._safe_after(
                lambda p=os.path.basename(cache_path): self._append_transcript(
                    f"  \u2713 Book Digest saved to '{p}' - all future questions reuse this index!\n",
                    "chunk_progress",
                )
            )
        except Exception as exc:
            LOG.warning("Could not save completed digest: %s", exc)
            self._safe_after(
                lambda e=str(exc): self._append_transcript(
                    f"  \u2022 Digest built but could not be saved ({e}); it stays in memory.\n",
                    "chunk_progress",
                )
            )
        return _render()

    def start_index_book(self) -> None:
        """Explicitly build (or resume) the persistent .bookcache.json (RAG + Book Digest) once."""
        if self._is_running:
            return
        params = self._validate_inputs(custom_query="Index Book")
        if not params:
            return
        if not self._confirm_digest_estimate(params, force_index_job=True):
            self.status_var.set("Cancelled before indexing (Digest estimate declined).")
            return

        self._is_running = True
        self._cancel_event.clear()
        self._thinking_labeled = False
        self._answer_started = False
        self._set_controls_state(running=True)

        ts = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        self._append_transcript("\nBook Indexing Job — Persistent Digest + Hybrid RAG Cache\n", "entry_header")
        self._append_transcript(
            f"Time Punch: {ts}   |   Model: {params['model']}   |   Files: {len(params['files'])}\n",
            "timestamp",
        )
        self._start_elapsed_timer(f"Indexing {len(params['files'])} file(s) into .bookcache.json")
        self.progress.start(12)

        def _worker():
            try:
                doc_text = self._ensure_documents_extracted(params)
                cache = self._get_or_init_cache(params["files"])
                passages, vecs, emb_name = self._ensure_rag_index(params, doc_text, cache)
                if not self._cancel_event.is_set():
                    self._ensure_book_digest(params, doc_text, cache, force_rebuild=False)
                cancelled = self._cancel_event.is_set()
                self._safe_after(
                    lambda: self._finish_index_job(
                        len(passages), vecs is not None, emb_name, cancelled, None
                    )
                )
            except GenerationCancelled:
                self._safe_after(
                    lambda: self._finish_index_job(0, False, None, True, None)
                )
            except Exception as exc:
                LOG.exception("Book indexing failed")
                self._safe_after(
                    lambda e=str(exc): self._finish_index_job(0, False, None, False, e)
                )

        threading.Thread(target=_worker, daemon=True).start()

    def _finish_index_job(
        self, n_passages: int, has_vecs: bool, emb_name: Optional[str], cancelled: bool, error_text: Optional[str]
    ) -> None:
        self._stop_elapsed_timer()
        self.progress.stop()
        self._is_running = False
        self._set_controls_state(running=False)
        self._refresh_book_cache_status_label()
        elapsed = time.perf_counter() - self._run_started_at

        if error_text:
            self._append_transcript(f"\n[Indexing Error]: {error_text}\n", "error_text")
            self._append_transcript("\n" + ("─" * 78) + "\n", "divider")
            self.status_var.set(f"Book indexing failed ({elapsed:.1f}s).")
            return

        if cancelled:
            self._append_transcript(
                "\n[Indexing paused by user — completed sections were checkpointed to disk and will resume next time.]\n",
                "system_note",
            )
            self.status_var.set(f"Indexing paused ({elapsed:.1f}s) — partial progress saved.")
        else:
            rag_str = f"Semantic ({emb_name}) + BM25" if has_vecs else "BM25 + Phrase"
            self._append_transcript(
                f"\nBook Index Ready ({elapsed:.1f}s): {n_passages} RAG passages ({rag_str}) + Cached Book Digest.\n"
                "You can now ask unlimited specific or whole-book questions in a single fast pass!\n",
                "ai_label",
            )
            self.status_var.set(f"Book index ready in {elapsed:.1f}s — future questions will run in 1 fast pass.")
        self._append_transcript("\n" + ("─" * 78) + "\n", "divider")

    # =========================================================================
    # Interactive Review, Smart Intent Routing & Expansion (Tab 1)
    # =========================================================================

    def _collect_pdf_passwords(self, files: Tuple[str, ...]) -> Optional[Dict[str, str]]:
        """Ask once per encrypted PDF; None means the user cancelled the prompt."""
        passwords: Dict[str, str] = {}
        for path in files:
            if not path.lower().endswith(".pdf"):
                continue
            cached = self._pdf_passwords.get(path)
            if cached:
                passwords[path] = cached
                continue
            encrypted = False
            try:
                if PDF_BACKEND == "pymupdf" and _fitz is not None:
                    with _PYMUPDF_LOCK, _fitz.open(path) as document:
                        encrypted = bool(
                            document.is_encrypted and not document.authenticate("")
                        )
                elif _PdfReader is not None:
                    reader = _PdfReader(path)
                    encrypted = bool(getattr(reader, "is_encrypted", False))
            except Exception:
                encrypted = False
            if not encrypted:
                continue
            secret = simpledialog.askstring(
                "PDF Password",
                f"'{os.path.basename(path)}' is password-protected.\n\nEnter the password:",
                show="*",
                parent=self.root,
            )
            if secret is None:
                return None
            passwords[path] = secret
            self._pdf_passwords[path] = secret
        return passwords

    def _estimate_digest_plan(self, params: dict) -> Tuple[int, float, float]:
        """Rough section count and time range for a Digest build."""
        tokens = int(self._preflight_tokens or 0)
        if tokens <= 0:
            try:
                tokens = sum(quick_estimate_file_tokens(path) for path in params["files"])
            except Exception:
                tokens = 0
        chars = max(1, tokens * 4)
        sections = max(1, math.ceil(chars / DIGEST_SECTION_CHARS))
        base = 13.0
        cached = self._book_cache
        try:
            if (
                isinstance(cached, dict)
                and cached.get("fingerprint") == compute_files_fingerprint(tuple(params["files"]))
                and isinstance(cached.get("digest_avg_seconds"), (int, float))
                and float(cached["digest_avg_seconds"]) > 0
            ):
                base = float(cached["digest_avg_seconds"])
        except Exception:
            pass
        return sections, sections * base * 0.75, sections * base * 1.45

    def _confirm_digest_estimate(self, params: dict, force_index_job: bool = False) -> bool:
        """
        Ask before a multi-section Digest build ONLY when the resolved route will
        actually build a digest (no false-positive prompts on fast RAG or Direct passes).
        """
        strategy = str(params.get("strategy", "Auto (Smart Routing)"))
        if not force_index_job:
            if strategy in ("Hybrid RAG (Fast Q&A)", "Direct (Single Pass)"):
                return True
            if strategy == "Auto (Smart Routing)":
                run_ctx = self._resolve_runtime_ctx(
                    int(params.get("num_ctx", 32768)), model=str(params.get("model", ""))
                )
                safe_direct = min(int(run_ctx * 0.72), DIRECT_FAST_CAP_TOKENS)
                est_tokens = int(self._preflight_tokens or 0)
                if est_tokens > 0 and est_tokens <= safe_direct:
                    return True
                intent = classify_query_intent(
                    str(params.get("mode", "")),
                    str(params.get("query", "")),
                    str(params.get("topic", "")),
                )
                if intent == "rag":
                    return True

        files = tuple(params["files"])
        cached = self._book_cache
        try:
            if cached is None or cached.get("fingerprint") != compute_files_fingerprint(files):
                cached = load_book_cache(files)
        except Exception:
            cached = None

        force_rebuild = (strategy == "Force Fresh Map-Reduce") and not force_index_job
        if not force_rebuild and isinstance(cached, dict) and cached.get("digest_complete"):
            return True

        sections, low, high = self._estimate_digest_plan(params)
        done_already = 0
        if not force_rebuild and isinstance(cached, dict):
            existing_secs = cached.get("digest_sections") or []
            if isinstance(existing_secs, list):
                done_already = len(existing_secs)
        remaining = max(1, sections - done_already)
        if remaining <= 2:
            return True

        scale = remaining / float(max(1, sections))
        resume_txt = f" ({done_already} already cached, {remaining} remaining)" if done_already else ""
        return mb_ask(
            "Build Book Digest?",
            f"This action will build a one-time Book Digest saved beside your book.\n\n"
            f"~{sections} total sections{resume_txt} on {params['model']}, estimated "
            f"{format_duration(low * scale)} - {format_duration(high * scale)}.\n\n"
            "Future questions will reuse this cache in one fast pass. Start now?",
        )

    def _validate_inputs(self, custom_query: Optional[str] = None) -> Optional[dict]:
        if not self.selected_files:
            mb_warn(
                "No Documents Selected",
                "Please add at least one Text, Word, PDF, EPUB, or DjVu file first.",
            )
            return None

        query = (
            custom_query if custom_query is not None else self.query_box.get("1.0", tk.END)
        ).strip()
        if not query:
            mb_warn("Empty Query", "Please enter a question, topic, or instruction.")
            return None

        model = normalize_ollama_model_name(self.model_var.get()) or self._active_model
        t_meta = self._get_model_thinking_meta(model)
        if t_meta.get("supported"):
            think_choice = (
                t_meta.get("enable_value")
                if self.reasoning_var.get()
                else t_meta.get("disable_value")
            )
        else:
            think_choice = None
        requested_ctx = self._get_current_ctx_int()
        num_ctx = self._resolve_runtime_ctx(requested_ctx, model=model)
        if num_ctx != requested_ctx:
            self._set_ctx_value(num_ctx)
            self.status_var.set(
                f"Context clamped to {num_ctx:,} tokens for {model}."
            )

        try:
            timeout_sec = int(self.timeout_var.get().strip())
            if timeout_sec < 10:
                raise ValueError
        except ValueError:
            mb_warn("Invalid Timeout", "Timeout must be an integer >= 10 seconds.")
            return None

        try:
            ocr_dpi = int(self.ocr_dpi_var.get().strip())
        except ValueError:
            ocr_dpi = DEFAULT_OCR_DPI
        ocr_dpi = max(72, min(ocr_dpi, MAX_OCR_DPI))

        try:
            ocr_workers = int(self.ocr_workers_var.get().strip())
        except ValueError:
            ocr_workers = 8
        ocr_workers = max(1, min(ocr_workers, 16))

        passwords = self._collect_pdf_passwords(tuple(self.selected_files))
        if passwords is None:
            self.status_var.set("Cancelled: a required PDF password was not provided.")
            return None

        return {
            "files": tuple(self.selected_files),
            "query": query,
            "mode": self.mode_var.get(),
            "strategy": self.strategy_var.get(),
            "topic": self.topic_var.get().strip(),
            "model": model,
            "embed_model": self._embed_model,
            "num_ctx": num_ctx,
            "timeout_sec": timeout_sec,
            "base_url": self.url_var.get().strip() or DEFAULT_OLLAMA_URL,
            "keep_history": self.keep_history_var.get(),
            "history_snapshot": list(self.conversation_history),
            "tesseract_cmd": self.tesseract_path_var.get().strip(),
            "djvulibre_path": self.djvulibre_path_var.get().strip(),
            "ocr_dpi": ocr_dpi,
            "ocr_lang": self.ocr_lang_var.get().strip() or DEFAULT_OCR_LANG,
            "ocr_workers": ocr_workers,
            "split_spreads": bool(self.split_spreads_var.get()),
            "think": think_choice,
            "passwords": passwords,
        }

    def start_review(
        self, override_query: Optional[str] = None, override_mode: Optional[str] = None
    ) -> None:
        if self._is_running:
            return
        if override_mode:
            self.mode_var.set(override_mode)

        params = self._validate_inputs(custom_query=override_query)
        if not params:
            return
        if not self._confirm_digest_estimate(params):
            self.status_var.set("Cancelled before starting (Digest estimate declined).")
            return

        self._is_running = True
        self._cancel_event.clear()
        self._thinking_labeled = False
        self._answer_started = False
        self._set_controls_state(running=True)

        self._attempt_counter += 1
        turn_num = self._attempt_counter
        timestamp = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        topic_part = f" | Topic: {params['topic']}" if params["topic"] else ""

        self._append_transcript(f"\nTurn #{turn_num} — {params['mode']}{topic_part}\n", "entry_header")
        self._append_transcript(
            f"Time Punch: {timestamp}   |   Model: {params['model']}   |   "
            f"Context: {params['num_ctx']:,}   |   Strategy: {params['strategy']}\n",
            "timestamp",
        )
        self._append_transcript(f"You: {params['query']}\n", "user_query")
        self._append_transcript(f"Ollama ({params['model']}) Response:\n", "ai_label")

        self._mark_response_start()
        self._start_elapsed_timer(f"Preparing {len(params['files'])} document(s) for {params['model']}")
        self.progress.start(12)

        threading.Thread(target=self._run_worker, args=(params, turn_num, timestamp), daemon=True).start()

    def _mark_response_start(self) -> None:
        self._thinking_labeled = False
        self._answer_started = False
        self.output_box.config(state="normal")
        self.output_box.mark_set("resp_start", "end-1c")
        self.output_box.mark_gravity("resp_start", tk.LEFT)
        self.output_box.mark_set("answer_start", "end-1c")
        self.output_box.mark_gravity("answer_start", tk.LEFT)
        self.output_box.config(state="disabled")

    def quick_critical_feedback(self) -> None:
        topic = self.topic_var.get().strip()
        if topic:
            prompt = (
                f"Provide thorough, constructive feedback specifically regarding '{topic}' "
                "based on the provided documents. Cover strengths, weaknesses, missing details, "
                "risks, and actionable recommendations."
            )
        else:
            prompt = (
                "Provide thorough, constructive professional feedback on these documents. "
                "Organize your feedback into: 1) Key Strengths, 2) Weaknesses & Gaps, "
                "3) Potential Risks or Inconsistencies, and 4) Concrete Recommendations."
            )
        self.start_review(override_query=prompt, override_mode="Critical Feedback & Review")

    def expand_last_response(self) -> None:
        if self._is_running or not self.session_entries:
            return
        focus = simpledialog.askstring(
            "Expand on Last Response",
            "Optional: Enter a specific point to expand on (leave blank to expand the entire response):",
            parent=self.root,
        )
        if focus is None:
            return
        focus = focus.strip()
        if focus:
            prompt = (
                f"Please expand in much greater detail on '{focus}' from your previous response. "
                "Include supporting verbatim evidence, quotes or page references from the source documents, "
                "deeper analysis, and practical next steps."
            )
        else:
            prompt = (
                "Please expand on your previous response in greater depth. Elaborate on each key "
                "point with specific evidence from the documents, deeper reasoning, examples, "
                "and actionable recommendations."
            )
        self.keep_history_var.set(True)
        self.start_review(override_query=prompt, override_mode="Expansion / Deep Dive")

    def cancel_review(self) -> None:
        if not self._is_running:
            return
        self._cancel_event.set()
        self._set_phase_status("Stopping operation...")

    def _invoke_backend(
        self,
        params: dict,
        system_content: str,
        user_content: str,
        num_ctx: int,
        include_history: bool,
        on_chunk: Optional[Callable[[str], None]],
        allow_partial: bool = True,
        think: Optional[object] = None,
        on_thinking: Optional[Callable[[str], None]] = None,
    ) -> str:
        """Send one request through the Ollama HTTP backend with a bounded replay."""
        messages: List[dict] = [{"role": "system", "content": system_content}]
        history = params.get("history_snapshot") or []
        if include_history and history:
            reserve = (
                estimate_tokens(system_content)
                + estimate_tokens(user_content)
                + 256
            )
            history_budget = max(512, int((num_ctx - reserve) * 0.55))
            messages.extend(trim_history_messages(list(history), history_budget))
        messages.append({"role": "user", "content": user_content})

        t_meta = self._get_model_thinking_meta(str(params["model"]))
        think_value: Optional[object] = None
        if t_meta.get("supported"):
            if think is False:
                think_value = t_meta.get("disable_value")
            elif think is True:
                think_value = t_meta.get("enable_value")
            elif isinstance(think, str):
                think_value = think
            else:
                think_value = params.get("think")

        return run_ollama_api_stream(
            base_url=params["base_url"],
            model=params["model"],
            num_ctx=num_ctx,
            messages=messages,
            cancel_event=self._cancel_event,
            on_chunk=on_chunk,
            timeout_sec=params["timeout_sec"],
            allow_partial=allow_partial,
            think=think_value,
            on_thinking=on_thinking,
        )

    def _run_hybrid_rag_pass(
        self,
        params: dict,
        doc_text: str,
        cache: Dict[str, object],
        system_prompt: str,
        include_digest_overview: bool,
        include_full_digest: bool,
        on_stream_chunk: Callable[[str], None],
        on_thinking_chunk: Optional[Callable[[str], None]] = None,
    ) -> str:
        """Retrieve verbatim passages (semantic + BM25) and answer in one pass."""
        passages, passage_vecs, active_emb = self._ensure_rag_index(params, doc_text, cache)
        if self._cancel_event.is_set():
            raise GenerationCancelled("cancelled")

        query_vec: Optional[object] = None
        if passage_vecs is not None and active_emb:
            try:
                query_text = f"{params['topic']} {params['query']}".strip()
                vectors = ollama_embed_texts(
                    [query_text],
                    embed_model=str(active_emb),
                    base_url=params["base_url"],
                    batch_size=1,
                )
                query_vec = vectors[0] if len(vectors) else None  # type: ignore[arg-type]
            except Exception as exc:
                LOG.warning("Query embedding failed: %s", exc)
                query_vec = None

        run_ctx = self._resolve_runtime_ctx(params["num_ctx"], floor=8192, model=params["model"])
        reserve = (
            estimate_tokens(system_prompt)
            + estimate_tokens(params["query"])
            + 600
        )
        available = max(1024, run_ctx - reserve)

        digest_text = ""
        if include_full_digest:
            digest_text = self._ensure_book_digest(params, doc_text, cache, force_rebuild=False)
            if self._cancel_event.is_set():
                raise GenerationCancelled("cancelled")
        elif include_digest_overview:
            digest_text = str(cache.get("book_overview", "")).strip()

        if digest_text:
            share = 0.55 if include_full_digest else 0.25
            digest_budget = max(512, int(available * share))
            if estimate_tokens(digest_text) > digest_budget:
                digest_text = (
                    trim_text_to_tokens(digest_text, digest_budget)
                    + "\n[...digest truncated to fit the context window...]"
                )
            available = max(512, available - estimate_tokens(digest_text))

        passage_budget_chars = max(4000, int(available * TOKEN_CHARS_RATIO * 0.95))
        excerpts, picked, method = retrieve_hybrid_passages(
            passages=passages,
            query=params["query"],
            topic=params["topic"],
            passage_vecs=passage_vecs,
            query_vec=query_vec,
            max_total_chars=passage_budget_chars,
            top_k=10 if include_full_digest else 14,
        )

        blocks: List[str] = []
        if digest_text:
            heading = "CACHED BOOK DIGEST" if include_full_digest else "BOOK OVERVIEW (CACHED)"
            blocks.append(f"=== {heading} ===\n{digest_text}")
        blocks.append(f"=== TOP MATCHED VERBATIM PASSAGES ===\n{excerpts}")
        full_context = "\n\n".join(blocks)
        est_prompt_tokens = estimate_tokens(full_context)

        if include_full_digest:
            label = f"Digest + {method} ({picked} verbatim passages)"
        else:
            label = f"{method} ({picked}/{len(passages)} verbatim passages)"

        def _prep_answer_header() -> None:
            self._append_transcript(
                f"[Single-Pass Answer via {label} \u2022 ~{est_prompt_tokens:,} tokens "
                f"@ {run_ctx:,} ctx]\n",
                "system_note",
            )
            self._mark_response_start()

        self._safe_after(_prep_answer_header)
        self._safe_after(
            lambda: self._set_phase_status(
                f"Evaluating ~{est_prompt_tokens:,} tokens ({label}) on {params['model']}"
            )
        )

        params["run_ctx"] = run_ctx
        return self._invoke_backend(
            params=params,
            system_content=f"{system_prompt}\n\n{full_context}",
            user_content=params["query"],
            num_ctx=run_ctx,
            include_history=params["keep_history"],
            on_chunk=on_stream_chunk,
            allow_partial=True,
            on_thinking=on_thinking_chunk,
        )

    def _run_digest_pass(
        self,
        params: dict,
        doc_text: str,
        cache: Dict[str, object],
        system_prompt: str,
        force_rebuild: bool,
        on_stream_chunk: Callable[[str], None],
        on_thinking_chunk: Optional[Callable[[str], None]] = None,
    ) -> str:
        """Answer whole-book queries in a single pass over the cached Book Digest."""
        digest_text = self._ensure_book_digest(
            params, doc_text, cache, force_rebuild=force_rebuild
        )
        if self._cancel_event.is_set():
            raise GenerationCancelled("cancelled")

        run_ctx = self._resolve_runtime_ctx(params["num_ctx"], floor=8192, model=params["model"])
        reserve = estimate_tokens(system_prompt) + estimate_tokens(params["query"]) + 400
        budget = max(512, run_ctx - reserve)
        if estimate_tokens(digest_text) > budget:
            digest_text = (
                trim_text_to_tokens(digest_text, budget)
                + "\n[...digest truncated to fit the context window...]"
            )
        est_tokens = estimate_tokens(digest_text)
        completeness = "" if cache.get("digest_complete") else (
            "NOTE: this digest is partial (an earlier run was interrupted); say so if "
            "the answer may be incomplete.\n\n"
        )

        def _prep_answer_header() -> None:
            self._append_transcript(
                f"[Single-Pass Answer via Cached Book Digest \u2022 ~{est_tokens:,} tokens "
                f"@ {run_ctx:,} ctx]\n",
                "system_note",
            )
            self._mark_response_start()

        self._safe_after(_prep_answer_header)
        self._safe_after(
            lambda: self._set_phase_status(
                f"Synthesizing answer from Book Digest (~{est_tokens:,} tokens) on "
                f"{params['model']}"
            )
        )

        params["run_ctx"] = run_ctx
        return self._invoke_backend(
            params=params,
            system_content=(
                f"{system_prompt}\n\n{completeness}"
                "Below is the structured Book Digest covering the source document(s). "
                "Synthesize a clear, thorough, deduplicated answer directly from it.\n\n"
                f"{digest_text}"
            ),
            user_content=params["query"],
            num_ctx=run_ctx,
            include_history=params["keep_history"],
            on_chunk=on_stream_chunk,
            allow_partial=True,
            on_thinking=on_thinking_chunk,
        )

    def _run_worker(self, params: dict, turn_num: int, timestamp: str) -> None:
        try:
            doc_text = self._ensure_documents_extracted(params)
            cache = self._get_or_init_cache(params["files"])

            mode_guidance = PROMPT_MODES.get(
                params["mode"],
                "Provide a thorough, well-structured, and accurate response grounded in "
                "the documents.",
            )
            topic_line = f"\nFocus Topic: {params['topic']}" if params["topic"] else ""
            system_prompt = (
                "You are a meticulous, professional document reviewer and analyst.\n"
                f"Mode Guidance: {mode_guidance}{topic_line}\n"
                "Ground your answers strictly in the provided source content. Cite document "
                "names, sections, or page numbers where available. Never fabricate details "
                "not present in the text."
            )

            first_chunk_seen = False

            def on_stream_chunk(chunk: str) -> None:
                nonlocal first_chunk_seen
                if not first_chunk_seen:
                    first_chunk_seen = True
                    self._safe_after(
                        lambda: self._set_phase_status(f"Streaming from {params['model']}")
                    )
                self._queue_stream_chunk(chunk)

            def on_thinking_chunk(chunk: str) -> None:
                self._queue_stream_chunk(chunk, "thinking")

            strategy = params["strategy"]
            run_ctx = self._resolve_runtime_ctx(
                params["num_ctx"], model=params["model"]
            )
            params["run_ctx"] = run_ctx
            est_tokens = estimate_tokens(doc_text)
            safe_direct = min(int(run_ctx * 0.72), DIRECT_FAST_CAP_TOKENS)

            if strategy == "Auto (Smart Routing)":
                if est_tokens <= safe_direct:
                    route = "direct"
                else:
                    route = classify_query_intent(
                        params["mode"], params["query"], params["topic"]
                    )
            elif strategy == "Direct (Single Pass)":
                route = "direct"
            elif strategy == "Hybrid RAG (Fast Q&A)":
                route = "rag"
            elif strategy == "Book Digest (Cached)":
                route = "digest"
            elif strategy == "Digest + Hybrid RAG":
                route = "hybrid"
            else:  # Force Fresh Map-Reduce
                route = "force_digest"

            if route == "rag":
                response_text = self._run_hybrid_rag_pass(
                    params=params,
                    doc_text=doc_text,
                    cache=cache,
                    system_prompt=system_prompt,
                    include_digest_overview=True,
                    include_full_digest=False,
                    on_stream_chunk=on_stream_chunk,
                    on_thinking_chunk=on_thinking_chunk,
                )
            elif route == "digest":
                response_text = self._run_digest_pass(
                    params=params,
                    doc_text=doc_text,
                    cache=cache,
                    system_prompt=system_prompt,
                    force_rebuild=False,
                    on_stream_chunk=on_stream_chunk,
                    on_thinking_chunk=on_thinking_chunk,
                )
            elif route == "force_digest":
                response_text = self._run_digest_pass(
                    params=params,
                    doc_text=doc_text,
                    cache=cache,
                    system_prompt=system_prompt,
                    force_rebuild=True,
                    on_stream_chunk=on_stream_chunk,
                    on_thinking_chunk=on_thinking_chunk,
                )
            elif route == "hybrid":
                response_text = self._run_hybrid_rag_pass(
                    params=params,
                    doc_text=doc_text,
                    cache=cache,
                    system_prompt=system_prompt,
                    include_digest_overview=False,
                    include_full_digest=True,
                    on_stream_chunk=on_stream_chunk,
                    on_thinking_chunk=on_thinking_chunk,
                )
            else:
                if est_tokens > int(run_ctx * 0.85):
                    allowed = max(1024, int(run_ctx * 0.70))
                    doc_text = trim_text_to_tokens(doc_text, allowed)
                    warning = (
                        f"[Notice: source text (~{est_tokens:,} tokens) exceeded the "
                        f"{run_ctx:,} context window, so it was trimmed to ~{allowed:,} "
                        "tokens. Use 'Auto (Smart Routing)' for full-book coverage.]\n"
                    )
                    self._safe_after(lambda m=warning: self._append_transcript(m, "system_note"))
                self._safe_after(self._mark_response_start)
                self._safe_after(
                    lambda: self._set_phase_status(
                        f"Direct pass on {params['model']} (ctx={run_ctx:,})"
                    )
                )
                response_text = self._invoke_backend(
                    params=params,
                    system_content=f"{system_prompt}\n\n=== SOURCE DOCUMENTS ===\n{doc_text}",
                    user_content=params["query"],
                    num_ctx=run_ctx,
                    include_history=params["keep_history"],
                    on_chunk=on_stream_chunk,
                    allow_partial=True,
                    on_thinking=on_thinking_chunk,
                )

            cancelled = self._cancel_event.is_set()
            self._safe_after(
                lambda: self._finish_review(
                    params, turn_num, timestamp, response_text, None, cancelled
                )
            )
        except GenerationCancelled:
            self._safe_after(
                lambda: self._finish_review(
                    params, turn_num, timestamp, "", None, True
                )
            )
        except Exception as exc:
            LOG.exception("Review turn failed")
            self._safe_after(
                lambda e=str(exc): self._finish_review(
                    params, turn_num, timestamp, "", e, False
                )
            )

    def _queue_stream_chunk(self, chunk: str, channel: str = "content") -> None:
        """Thread-safe: push streamed tokens onto the UI queue (never touches Tk from worker)."""
        if self._closing or not chunk:
            return
        self._ui_queue.put(("stream", channel, chunk))

    def _poll_ui_queue(self) -> None:
        """Main-thread 40 ms event pump draining callbacks and coalesced stream tokens."""
        self._ui_poll_id = None
        if self._closing:
            return
        self._drain_ui_queue_now()
        try:
            self._ui_poll_id = self.root.after(40, self._poll_ui_queue)
        except tk.TclError:
            pass

    def _flush_stream_batches(self, thinking_chunks: List[str], content_chunks: List[str]) -> None:
        if thinking_chunks:
            text = "".join(thinking_chunks)
            thinking_chunks.clear()
            if not self._thinking_labeled:
                self._thinking_labeled = True
                self._append_transcript("\n[Reasoning]\n", "system_note")
            self._append_transcript(text, "thinking")
        if content_chunks:
            text = "".join(content_chunks)
            content_chunks.clear()
            if not self._answer_started:
                self._answer_started = True
                if self._thinking_labeled:
                    self._append_transcript("\n[Answer]\n", "ai_label")
                self.output_box.config(state="normal")
                self.output_box.mark_set("answer_start", "end-1c")
                self.output_box.mark_gravity("answer_start", tk.LEFT)
                self.output_box.config(state="disabled")
            self._append_transcript(text, "ai_body")

    def _drain_ui_queue_now(self) -> None:
        if self._closing:
            return
        thinking_chunks: List[str] = []
        content_chunks: List[str] = []
        while True:
            try:
                item = self._ui_queue.get_nowait()
            except queue.Empty:
                break
            kind = item[0]
            if kind == "stream":
                channel, chunk = item[1], item[2]
                if channel == "thinking":
                    if content_chunks:
                        self._flush_stream_batches(thinking_chunks, content_chunks)
                    thinking_chunks.append(chunk)
                else:
                    if thinking_chunks:
                        self._flush_stream_batches(thinking_chunks, content_chunks)
                    content_chunks.append(chunk)
            elif kind == "call":
                if thinking_chunks or content_chunks:
                    self._flush_stream_batches(thinking_chunks, content_chunks)
                callback = item[1]
                try:
                    callback()
                except tk.TclError:
                    LOG.debug("Dropped a UI update after shutdown", exc_info=True)
                except Exception:
                    LOG.exception("UI callback failed")
        if thinking_chunks or content_chunks:
            self._flush_stream_batches(thinking_chunks, content_chunks)

    def _flush_stream_buffer_now(self) -> None:
        self._drain_ui_queue_now()

    def _render_markdown_into_transcript(self, raw_text: str) -> None:
        """Render clean Markdown ONLY from `answer_start` so any [Reasoning] trace stays preserved."""
        if not self._answer_started:
            self._answer_started = True
            if self._thinking_labeled:
                self._append_transcript("\n[Answer]\n", "ai_label")
            self.output_box.config(state="normal")
            self.output_box.mark_set("answer_start", "end-1c")
            self.output_box.mark_gravity("answer_start", tk.LEFT)
            self.output_box.config(state="disabled")

        self.output_box.config(state="normal")
        try:
            self.output_box.delete("answer_start", tk.END)
        except tk.TclError:
            pass

        inline_pattern = re.compile(r"(\*\*.*?\*\*|`[^`]+`)")
        for line in raw_text.splitlines():
            stripped = line.strip()
            h_match = re.match(r"^(#{1,4})\s+(.*)$", stripped)
            if h_match:
                tag = "md_h1" if len(h_match.group(1)) <= 2 else "md_h2"
                self.output_box.insert(tk.END, h_match.group(2).strip() + "\n", tag)
                continue

            b_match = re.match(r"^[-*\u2022]\s+(.*)$", stripped)
            if b_match:
                base_tag = "md_bullet"
                content = "\u2022 " + b_match.group(1)
            else:
                base_tag = "ai_body"
                content = line

            for token in inline_pattern.split(content):
                if not token:
                    continue
                if token.startswith("**") and token.endswith("**") and len(token) > 4:
                    self.output_box.insert(tk.END, token[2:-2], (base_tag, "md_bold"))
                elif token.startswith("`") and token.endswith("`") and len(token) > 2:
                    self.output_box.insert(tk.END, token[1:-1], (base_tag, "md_code"))
                else:
                    self.output_box.insert(tk.END, token, base_tag)
            self.output_box.insert(tk.END, "\n", base_tag)

        self.output_box.see(tk.END)
        self.output_box.config(state="disabled")

    def _finish_review(
        self,
        params: dict,
        turn_num: int,
        timestamp: str,
        response_text: str,
        error_text: Optional[str],
        cancelled: bool,
    ) -> None:
        self._flush_stream_buffer_now()
        self._stop_elapsed_timer()
        self.progress.stop()
        self._is_running = False
        self._set_controls_state(running=False)
        self._refresh_book_cache_status_label()

        elapsed_total = time.perf_counter() - self._run_started_at

        if error_text:
            self._append_transcript(f"\n[Error]: {error_text}\n", "error_text")
            self._append_transcript("\n" + ("\u2500" * 78) + "\n", "divider")
            self.status_var.set(
                f"Turn #{turn_num} failed ({elapsed_total:.1f}s). See the transcript and the log file."
            )
            return

        if response_text:
            self._render_markdown_into_transcript(response_text)

        if cancelled:
            self._append_transcript(
                "\n[Generation stopped by user - the text above is partial]\n", "system_note"
            )

        self._append_transcript("\n" + ("\u2500" * 78) + "\n", "divider")

        if response_text:
            entry = ReviewEntry(
                entry_number=len(self.session_entries) + 1,
                timestamp=timestamp,
                mode=params["mode"],
                topic=params["topic"],
                query=params["query"],
                response=response_text,
                model=params["model"],
                context_limit=int(params.get("run_ctx", params["num_ctx"])),
                documents=list(params["files"]),
                partial=bool(cancelled),
            )
            self.session_entries.append(entry)
            self.conversation_history.append({"role": "user", "content": params["query"]})
            self.conversation_history.append({"role": "assistant", "content": response_text})

            self.expand_btn.config(state="normal")
            self.copy_btn.config(state="normal")
            suffix = " (partial)" if cancelled else ""
            self.status_var.set(
                f"Completed Turn #{turn_num} with {params['model']} in {elapsed_total:.1f}s"
                f"{suffix} ({len(self.session_entries)} saved entries)."
            )
        else:
            self.status_var.set("No output returned from model.")

    # =========================================================================
    # Transcript, Copy, Session Reset & Word Export
    # =========================================================================

    def _append_transcript(self, text: str, tag: Optional[str] = None) -> None:
        self.output_box.config(state="normal")
        if tag:
            self.output_box.insert(tk.END, text, tag)
        else:
            self.output_box.insert(tk.END, text)
        self.output_box.see(tk.END)
        self.output_box.config(state="disabled")

    def copy_last_response(self) -> None:
        if not self.session_entries:
            return
        self.root.clipboard_clear()
        self.root.clipboard_append(self.session_entries[-1].response)
        self.status_var.set("Copied last AI response to clipboard.")

    def reset_session(self) -> None:
        if self._is_running:
            mb_info("Busy", "Stop the current job before starting a new session.")
            return
        if self.session_entries or self._attempt_counter > 0:
            if not mb_ask(
                "Start New Session",
                "Clear the current interactive transcript and conversation memory?\n"
                "(Your selected files and saved .bookcache.json index remain intact.)",
            ):
                return
        self.session_entries.clear()
        self.conversation_history.clear()
        self._attempt_counter = 0
        self.output_box.config(state="normal")
        self.output_box.delete("1.0", tk.END)
        self.output_box.config(state="disabled")
        self.expand_btn.config(state="disabled")
        self.copy_btn.config(state="disabled")
        self.status_var.set("Started a fresh interactive review session.")

    def export_to_word(self) -> None:
        if not HAS_DOCX:
            mb_error("Missing Dependency", "Install python-docx: pip install python-docx")
            return
        if not self.session_entries:
            mb_info("Nothing to Export", "Run at least one successful review before exporting.")
            return
        default_heading = (
            f"Document Review & Feedback: {self.topic_var.get().strip()}"
            if self.topic_var.get().strip()
            else "Document Review & AI Feedback Report"
        )
        report_title = simpledialog.askstring(
            "Report Heading", "Enter the main heading for the Word document:",
            initialvalue=default_heading, parent=self.root,
        )
        if not report_title:
            return
        stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        save_path = fd_save_file(
            title="Save Feedback Report as Word Document",
            defaultextension=".docx",
            initialfile=f"DocReview_Feedback_{stamp}.docx",
            filetypes=[("Word Document", "*.docx")],
        )
        if not save_path:
            return
        try:
            export_session_to_docx(save_path, report_title.strip(), self.session_entries, self.selected_files)
            self.status_var.set(f"Saved Word report: {save_path}")
            if mb_ask("Export Successful", f"Feedback saved to:\n{save_path}\n\nOpen now?"):
                self._open_file_os(save_path)
        except Exception as exc:
            mb_error("Export Failed", f"Could not save Word document:\n{exc}")

    @staticmethod
    def _open_file_os(path: str) -> None:
        try:
            if platform.system() == "Windows":
                os.startfile(path)  # type: ignore[attr-defined]
            elif platform.system() == "Darwin":
                subprocess.Popen(["open", path])
            else:
                subprocess.Popen(["xdg-open", path])
        except Exception:
            pass

    # =========================================================================
    # UI State & Safe Lifecycle Helpers
    # =========================================================================

    def _set_controls_state(self, running: bool) -> None:
        """Disable inputs while a job runs, then restore each widget's own state."""
        common = (
            self.add_files_btn,
            self.add_folder_btn,
            self.remove_sel_btn,
            self.clear_files_btn,
            self.index_book_btn,
            self.clear_cache_btn,
            self.refresh_models_btn,
            self.ctx_entry,
            self.timeout_entry,
            self.url_entry,
            self.reset_ctx_btn,
            self.topic_entry,
            self.run_btn,
            self.feedback_btn,
            self.new_session_btn,
            self.reasoning_chk,
            *self.model_radios.values(),
        )
        if running:
            for widget in common:
                widget.config(state="disabled")
            self.model_combo.config(state="disabled")
            self.mode_combo.config(state="disabled")
            self.strategy_combo.config(state="disabled")
            self.expand_btn.config(state="disabled")
            self.cancel_btn.config(state="normal")
        else:
            for widget in common:
                widget.config(state="normal")
            self.model_combo.config(state="normal")
            self.mode_combo.config(state="readonly")
            self.strategy_combo.config(state="readonly")
            self.cancel_btn.config(state="disabled")
            self.expand_btn.config(state="normal" if self.session_entries else "disabled")
            self._update_reasoning_state()

        self._update_preset_button_states(
            self._model_max_ctx.get(self._active_model, 262144)
        )

    def _report_callback_exception(self, exc_type, exc_value, exc_traceback) -> None:
        LOG.error(
            "Unhandled Tk callback exception",
            exc_info=(exc_type, exc_value, exc_traceback),
        )
        try:
            mb_error(
                "Unexpected Error",
                f"{exc_type.__name__}: {exc_value}\n\n"
                "Details were written to doc_reviewer_pro.log next to this script.",
            )
        except Exception:
            pass

    def _apply_saved_settings(self) -> None:
        """Restore validated user preferences from settings.json on startup."""
        cfg = load_user_settings()
        if not cfg:
            return
        try:
            url = str(cfg.get("ollama_url", "")).strip()
            if url.startswith(("http://", "https://")):
                self.url_var.set(url)

            model = normalize_ollama_model_name(str(cfg.get("active_model", "")))
            if model:
                self._active_model = model

            ctx_mem = cfg.get("model_ctx_memory")
            if isinstance(ctx_mem, dict):
                for k, v in ctx_mem.items():
                    if isinstance(k, str) and isinstance(v, int) and 512 <= v <= 1048576:
                        self._model_ctx_memory[k] = v

            timeout = cfg.get("timeout_sec")
            if isinstance(timeout, int) and 10 <= timeout <= 3600:
                self.timeout_var.set(str(timeout))

            if isinstance(cfg.get("keep_history"), bool):
                self.keep_history_var.set(bool(cfg["keep_history"]))

            strategy = cfg.get("strategy")
            if isinstance(strategy, str) and strategy in DOC_STRATEGIES:
                self.strategy_var.set(strategy)

            tess = str(cfg.get("tesseract_path", "")).strip()
            if tess and is_valid_tesseract_executable(tess):
                self.tesseract_path_var.set(tess)

            djvu_p = str(cfg.get("djvulibre_path", "")).strip()
            if djvu_p and (os.path.isdir(djvu_p) or os.path.isfile(djvu_p)):
                self.djvulibre_path_var.set(djvu_p)

            dpi = cfg.get("ocr_dpi")
            if isinstance(dpi, int) and 72 <= dpi <= MAX_OCR_DPI:
                self.ocr_dpi_var.set(str(dpi))

            lang = str(cfg.get("ocr_lang", "")).strip()
            if lang and len(lang) <= 24:
                self.ocr_lang_var.set(lang)

            workers = cfg.get("ocr_workers")
            if isinstance(workers, int) and 1 <= workers <= 16:
                self.ocr_workers_var.set(str(workers))

            if isinstance(cfg.get("split_spreads"), bool):
                self.split_spreads_var.set(bool(cfg["split_spreads"]))

            geom = str(cfg.get("geometry", "")).strip()
            m = re.match(r"^(\d+)x(\d+)([+-]\d+)([+-]\d+)$", geom)
            if m:
                w, h, x, y = int(m.group(1)), int(m.group(2)), int(m.group(3)), int(m.group(4))
                sw = self.root.winfo_screenwidth()
                sh = self.root.winfo_screenheight()
                if 960 <= w <= sw and 640 <= h <= sh and -20 <= x < sw - 120 and -20 <= y < sh - 120:
                    self.root.geometry(f"{w}x{h}+{x}+{y}")
        except Exception as exc:
            LOG.warning("Partial failure loading saved settings: %s", exc)

    def _save_current_settings(self) -> None:
        """Persist current user preferences atomically on exit."""
        try:
            timeout_val = int(self.timeout_var.get().strip())
        except Exception:
            timeout_val = DEFAULT_TIMEOUT_SEC
        try:
            dpi_val = int(self.ocr_dpi_var.get().strip())
        except Exception:
            dpi_val = DEFAULT_OCR_DPI
        try:
            workers_val = int(self.ocr_workers_var.get().strip())
        except Exception:
            workers_val = 8
        try:
            geom = self.root.geometry()
        except Exception:
            geom = ""

        save_user_settings(
            {
                "ollama_url": self.url_var.get().strip() or DEFAULT_OLLAMA_URL,
                "active_model": self._active_model,
                "model_ctx_memory": dict(self._model_ctx_memory),
                "timeout_sec": timeout_val,
                "keep_history": bool(self.keep_history_var.get()),
                "strategy": self.strategy_var.get(),
                "tesseract_path": self.tesseract_path_var.get().strip(),
                "djvulibre_path": self.djvulibre_path_var.get().strip(),
                "ocr_dpi": dpi_val,
                "ocr_lang": self.ocr_lang_var.get().strip() or DEFAULT_OCR_LANG,
                "ocr_workers": workers_val,
                "split_spreads": bool(self.split_spreads_var.get()),
                "geometry": geom,
            }
        )

    def _safe_after(self, callback: Callable[[], None]) -> None:
        """Thread-safe enqueue onto the main-thread UI queue (never invokes Tk from workers)."""
        if self._closing:
            return
        self._ui_queue.put(("call", callback))

    def _on_close(self) -> None:
        self._closing = True
        try:
            HoverHelpPopup.dismiss_all()
        except Exception:
            pass
        try:
            self._save_current_settings()
        except Exception as exc:
            LOG.warning("Could not save settings on close: %s", exc)
        try:
            self._stop_elapsed_timer()
        except Exception:
            pass
        for ev_name in ("_cancel_event", "_pdf_cancel_event", "_epub_cancel_event", "_djvu_cancel_event"):
            ev = getattr(self, ev_name, None)
            if ev is not None:
                try:
                    ev.set()
                except Exception:
                    pass
        if self._ui_poll_id is not None:
            try:
                self.root.after_cancel(self._ui_poll_id)
            except Exception:
                pass
            self._ui_poll_id = None
        try:
            for after_id in self.root.tk.splitlist(self.root.tk.call("after", "info")):
                try:
                    self.root.after_cancel(after_id)
                except Exception:
                    pass
        except Exception:
            pass
        try:
            self.root.destroy()
        except Exception:
            pass


if __name__ == "__main__":
    enable_dpi_awareness()
    root = tk.Tk()
    app = DocReviewerProApp(root)
    root.mainloop()
