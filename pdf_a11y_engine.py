r"""
pdf_a11y_engine.py — PDF Accessibility Remediation engine (single file)
=======================================================================
OpenDataLoader + pdf_a11y + Tier-1 structure recognition, packaged as one module.

Pipeline (in order):
  1. Form XObject inlining          8. Inline URLs + note markers
  2. Old-tag strip (optional)       9. Links / TOC / bookmarks
  3. Auto-tagging (pdf_a11y)       10. Table Scope / Headers / spans
  4. Tagging association audit      11. Paragraph-level content merge
     (diagnostic/recovery only; never stops later stages)
  5. Semantic role normalization   12. Empty-container cleanup
  6. Tier-1 structure recognition  13. Integrity audit
  7. Notes / References

Usage (from a notebook or script):
    import pdf_a11y_engine as engine
    summary = engine.run(r"C:\in", r"C:\out")                 # defaults
    summary = engine.run(r"C:\in", r"C:\out", RECURSIVE=False,  # any option below
                         DETECT_LISTS=False)

Every UPPER_CASE option in the OPTIONS section can be passed to run() as a
keyword. Intermediate files are created in a temporary workspace outside OUTPUT_ROOT and deleted after each run.
OUTPUT_ROOT is a dedicated delivery folder containing only final remediated PDFs and optional image/page
reference workbooks. Source PDFs are never modified.
Requires Java 11+ on PATH.
"""

# =============================================================================
# 0. PACKAGE CHECK (pip installs/upgrades only when dependencies are missing or incompatible)
# =============================================================================
import importlib.util
import os
import re
import subprocess
import sys
import time
import logging
import faulthandler
import multiprocessing as mp
import queue as queue_module
import io
from contextlib import contextmanager
from dataclasses import dataclass
from importlib.metadata import version, PackageNotFoundError

ENGINE_VERSION = "1.6.7-table-structure-repair"

def _ensure_packages(install_missing=True):
    """Install/check the exact tagger pair known to support real Tagged-PDF output.

    pdf-a11y is pinned to 2.10.0 and OpenDataLoader to 2.5.25. The latter exposes
    format="tagged-pdf"; a module merely being importable is not sufficient proof
    that the correct distribution version is installed.
    """
    if sys.version_info < (3, 11):
        raise RuntimeError(
            "This release requires Python 3.11 or newer because pdf-a11y 2.10.0 "
            "declares Python >=3.11. Use the same interpreter for Jupyter and pip."
        )
    required_modules = {
        "pdf_a11y": "pdf-a11y==2.10.0",
        "opendataloader_pdf": "opendataloader-pdf==2.5.25",
        "pikepdf": "pikepdf>=10.18.4",
        "yaml": "PyYAML>=6.0",
        "pymupdf": "PyMuPDF>=1.26.0",
        "pdfplumber": "pdfplumber>=0.10.3",
        "openpyxl": "openpyxl>=3.1.0",
        "PIL": "Pillow>=9.0.0",
        "psutil": "psutil>=5.9.0",
        "tqdm": "tqdm>=4.66.0",
    }
    pinned_distributions = {
        "pdf-a11y": "2.10.0",
        "opendataloader-pdf": "2.5.25",
    }
    minimum_distributions = {
        "pikepdf": ("10.18.4", (10, 18, 4)),
        "PyYAML": ("6.0", (6, 0)),
        "PyMuPDF": ("1.26.0", (1, 26, 0)),
        "pdfplumber": ("0.10.3", (0, 10, 3)),
        "openpyxl": ("3.1.0", (3, 1, 0)),
        "Pillow": ("9.0.0", (9, 0, 0)),
        "psutil": ("5.9.0", (5, 9, 0)),
        "tqdm": ("4.66.0", (4, 66, 0)),
    }
    missing_packages = []
    for module, package in required_modules.items():
        if importlib.util.find_spec(module) is None:
            missing_packages.append(package)
    for distribution, expected in pinned_distributions.items():
        try:
            installed = version(distribution)
        except PackageNotFoundError:
            installed = None
        if installed != expected:
            requirement = f"{distribution}=={expected}"
            if requirement not in missing_packages:
                missing_packages.append(requirement)
            if installed:
                print(f"Runtime compatibility: {distribution} {installed} found; requiring {expected}.")
    for distribution, (minimum_text, minimum_tuple) in minimum_distributions.items():
        try:
            installed = version(distribution)
        except PackageNotFoundError:
            installed = None
        if installed is not None:
            installed_numbers = tuple(int(p) for p in re.findall(r"\d+", installed)[:3])
            installed_numbers = installed_numbers + (0,) * (3 - len(installed_numbers))
            if installed_numbers < minimum_tuple:
                requirement = f"{distribution}>={minimum_text}"
                if requirement not in missing_packages:
                    missing_packages.append(requirement)
                print(f"Runtime compatibility: {distribution} {installed} found; requiring >= {minimum_text}.")

    # Preserve order while preventing duplicate pip arguments.
    missing_packages = list(dict.fromkeys(missing_packages))
    if missing_packages:
        if not install_missing:
            raise ImportError("Required packages are missing or incompatible in a worker process: " +
                              ", ".join(missing_packages))
        print("Installing/upgrading required PDF tagging runtime:", missing_packages)
        subprocess.run([sys.executable, "-m", "pip", "install", "--upgrade", *missing_packages], check=True)

    # Fail fast if pip did not actually install the expected pair.
    for distribution, expected in pinned_distributions.items():
        installed = version(distribution)
        if installed != expected:
            raise RuntimeError(
                f"PDF tagging runtime mismatch: {distribution}=={expected} required, "
                f"but {installed} is installed. Check the active Jupyter interpreter."
            )


# Spawned workers inherit this flag before the module is imported. They never run pip.
if os.environ.get("PDF_A11Y_ENGINE_WORKER") != "1":
    _ensure_packages(install_missing=True)


# =============================================================================
# IMPORTS
# =============================================================================
import os
import re
import json
import math
import shutil
import statistics
import tempfile
import subprocess
import sys
import unicodedata
import warnings
from collections import Counter
from datetime import datetime
from pathlib import Path
from urllib.request import Request, urlopen
from urllib.parse import urlsplit
from importlib.metadata import version, PackageNotFoundError

import opendataloader_pdf


# =============================================================================
# OPTIONS (defaults — override any of them via run(..., NAME=value))
# =============================================================================
# ---------------------------------------------------------------------------
# 1. INPUT / OUTPUT
# ---------------------------------------------------------------------------
# INPUT_PATH  : one PDF file OR a folder of PDFs.
# OUTPUT_ROOT : dedicated delivery folder. It may be a child of an input folder,
#               but may not be the input folder or a parent containing the input.
#               Existing contents are removed by default; final PDFs and image workbooks remain.
INPUT_PATH = None    # set by run()
OUTPUT_ROOT = None   # set by run()
# Treat OUTPUT_ROOT as a dedicated delivery folder. Existing contents are removed at run start.
CLEAN_OUTPUT_FOLDER = True
# Keep an Excel workbook with embedded image previews and 1-based PDF page numbers.
EXPORT_IMAGE_REVIEW_XLSX = True
EXPORT_REMEDIATION_REPORT_XLSX = True

# Performance / observability. MAX_WORKERS=1 preserves serial file execution,
# but each file still runs in an isolated spawned process so the hard file limit works.
SHOW_PROGRESS = True
ENABLE_STAGE_TIMINGS = True
STAGE_TIME_LIMIT_BASE_SECONDS = 120.0
STAGE_TIME_LIMIT_PER_PAGE_SECONDS = 2.0
FILE_TIME_LIMIT_SECONDS = 3600.0  # 0 disables the hard per-file limit
MAX_WORKERS = 1                   # raise to 2-4 for bounded parallelism
MAX_WORKERS_CAP = 4
WORKER_MEMORY_GB = 2.5            # conservative estimated memory per PDF+JVM worker
DEBUG_VERIFY_GLYPH_CACHE = False  # rebuild full map after each Tier-1 stage and compare

# RECURSIVE : True  = also process PDFs in sub-folders of INPUT_PATH.
#             False = only PDFs directly inside INPUT_PATH.
#             (Duplicate file names across sub-folders stop the run.)
RECURSIVE = True

# ---------------------------------------------------------------------------
# 2. FORM XOBJECT PRE-PROCESSING
# ---------------------------------------------------------------------------
# INLINE_SAFE_FORM_XOBJECTS : True = expand Form XObjects into page content
#   before tagging so their text can be tagged. Forms with transparency groups,
#   optional content, structure keys, MCIDs, etc. are left intact and reported.
# MAX_FORM_DEPTH : maximum nesting depth followed while inlining.
INLINE_SAFE_FORM_XOBJECTS = True
MAX_FORM_DEPTH = 20

# ---------------------------------------------------------------------------
# 3. TAGGING STRATEGY
# ---------------------------------------------------------------------------
# RETAG_FROM_SCRATCH : True = delete the source tags (structure tree + MCIDs,
#   keeping /Artifact, /OC and ActualText spans) and build a new tree.
#   Overrides PRESERVE_EXISTING_TAGS.
# PRESERVE_EXISTING_TAGS : used only when RETAG_FROM_SCRATCH is False.
#   True = keep a usable existing tag tree (pdf_a11y "skip" engine) and repair it.
# TAGGING_ENGINE : "opendataloader" (local, recommended), "adobe", "pdfix", "heuristic", "skip".
# REQUIRE_TAGGED_CONTENT_ASSOCIATIONS : True = diagnostic quality gate. A failed
#   check triggers recovery and a manual-review flag, but NEVER stops the pipeline.
#   Every PDF candidate continues through the common downstream stages. If no
#   tagger produces a candidate, the preprocessed source is used as a last-resort
#   working copy so every stage can run or report why it could not modify it.
RETAG_FROM_SCRATCH = True
PRESERVE_EXISTING_TAGS = False
# Never destroy a structurally useful source tag tree just to retag it.
# If the input already has semantic roles and covers its visual tables, pdf_a11y
# runs in engine="skip" mode so metadata, links, table associations, headings,
# figures and other repair stages can improve the existing tree without flattening it.
AUTO_PRESERVE_GOOD_EXISTING_TAGS = True
TAGGING_ENGINE = "opendataloader"
# Retry with direct OpenDataLoader tagged-pdf output when pdf_a11y returns a candidate
# whose StructElems are disconnected from MCIDs/ParentTree; also retry if no candidate exists.
AUTO_FALLBACK_TAGGING_ENGINE = True
REQUIRE_TAGGED_CONTENT_ASSOCIATIONS = True

# IMAGE_STRATEGY : passed unchanged to pdf_a11y's images.strategy setting.
IMAGE_STRATEGY = "prompt"

# Prevent package-wide example settings from leaking into unrelated PDFs.
# Source metadata is copied per PDF; language is preserved from catalog /Lang.
PRESERVE_SOURCE_DOCUMENT_METADATA = True
DEFAULT_DOCUMENT_LANGUAGE = None  # set e.g. "en-US" only when the source has no /Lang
DECLARE_PDF_UA_IN_METADATA = False  # never claim PDF/UA before final independent validation
ENABLE_CONFIG_COLOR_REMAP = False  # package defaults contain document-specific colour mappings
DEMOTE_SHARED_MCID_XOBJECTS = False  # avoid hiding shared Form content; Form XObject stage/audit owns this

# OpenDataLoader hybrid backend. Keep the library default (off) unless a user
# deliberately installs and configures the optional hybrid backend.
OPENDATALOADER_HYBRID = "off"
OPENDATALOADER_HYBRID_MODE = "auto"  # auto = route complex pages; full = send every page to backend
OPENDATALOADER_HYBRID_URL = None     # None = start/reuse local hybrid CLI only for native recovery
AUTO_START_HYBRID_BACKEND = False
FALLBACK_TO_JAVA_IF_HYBRID_UNAVAILABLE = False

# ---------------------------------------------------------------------------
# 4. SEMANTIC ROLE NORMALIZATION
# ---------------------------------------------------------------------------
# AUTO_NORMALIZE_CUSTOM_SEMANTIC_TAGS : True = rename custom style roles to
#   standard roles using CUSTOM_SEMANTIC_TAG_MAP. Only /S names change.
AUTO_NORMALIZE_CUSTOM_SEMANTIC_TAGS = True
CUSTOM_SEMANTIC_TAG_MAP = {
    "Case_Title": "H1",
    "Blue_Subheads_and_Ru": "H2",
    "Bold_Subhead": "H3",
    "Exhibit_Heading_Blac": "H3",
    "Exhibit_Heading_Blue": "H4",
    "Quote": "BlockQuote",
}

# ---------------------------------------------------------------------------
# 5. FOOTNOTES / ENDNOTES
# ---------------------------------------------------------------------------
# AUTO_TAG_FOOTNOTES : True = tag footnote/endnote paragraphs as <Note> and
#   isolated markers as <Reference>. Ambiguous items are reported, not guessed.
# NOTE_BOTTOM_ZONE : a footnote candidate must start below this fraction of
#   the page height (0.62 = lower 38% of the page).
AUTO_TAG_FOOTNOTES = True
NOTE_BOTTOM_ZONE = 0.62

# Reference markers are semantic <Reference> content by default: their MCID(s)
# remain directly owned by /Reference and no /Link annotation or /OBJR is added.
# Set True only when you explicitly want internal GoTo links from a uniquely
# matched reference marker to its Note/Endnote/BibEntry target.
AUTO_CREATE_REFERENCE_LINKS = False

# ---------------------------------------------------------------------------
# 6. LINKS, TABLE OF CONTENTS, BOOKMARKS
# ---------------------------------------------------------------------------
AUTO_TAG_LINK_ANNOTATIONS = True
# Create missing link annotations only when an existing tagged Link or visible
# URL supplies an unambiguous destination. Existing /URI, /GoTo and /GoToR
# destinations are always preserved.
AUTO_CREATE_MISSING_URL_LINKS = True

# INLINE_LINK_TLDS : typed text ending in one of these is treated as a link even
#   without http:// or www. A bare domain is linked as "https://<text>".
INLINE_LINK_TLDS = ("com", "org", "net", "gov", "edu", "io", "info", "biz", "mil", "int")
AUTO_TAG_VISUAL_TOC = True
AUTO_CREATE_MISSING_TOC_LINKS = True
AUTO_GENERATE_BOOKMARKS_FROM_TAGGED_HEADINGS = True

# ---------------------------------------------------------------------------
# 7. TABLES
# ---------------------------------------------------------------------------
AUTO_REMEDIATE_TABLE_STRUCTURE = True
AUTO_ADD_SIMPLE_TABLE_SCOPE = True
AUTO_ADD_COMPLEX_TABLE_HEADERS = True
UNWRAP_P_TAGS_IN_TABLE_CELLS = False  # preserve valid block-level P children in TH/TD by default; opt in only for a verified need
KEEP_P_TAGS_IN_TABLE_CELLS = True  # public inverse toggle; set False to unwrap P children in table cells
AUDIT_VISUAL_TABLES = True
RULED_TABLE_MIN_TEXT_CELL_OCCUPANCY = 0.25  # avoid turning sparse chart/diagram grids into Tables
REBUILD_EXISTING_TABLES_FROM_GEOMETRY = True  # repair malformed Table/TR/TH/TD shells from ruled cell geometry
INFER_TABLE_SPANS_FROM_OPENDATALOADER = False  # disabled: do not infer spans/continuity across page fragments

# ---------------------------------------------------------------------------
# 7b. PARAGRAPH-LEVEL CONTENT (merge per-line containers)
# ---------------------------------------------------------------------------
# MERGE_LINE_LEVEL_CONTENT : True = fuse consecutive line containers inside the
#   same text tag into ONE container per paragraph. Span/Note/Reference/Link
#   children always stay separate.
MERGE_LINE_LEVEL_CONTENT = True

# ---------------------------------------------------------------------------
# 7c. TIER-1 STRUCTURE RECOGNITION (Cell 3h)
# ---------------------------------------------------------------------------
# Running headers/footers -> /Artifact /Pagination.
#   RUNNING_BAND_TOP / BOTTOM : candidate zones; position alone never artifacts text.
#   RUNNING_MIN_PAGE_SHARE    : upper threshold for a majority-repeat test.
#   RUNNING_MIN_OCCURRENCES   : minimum repeat count for sectioned documents.
#   RUNNING_POSITION_TOLERANCE: allowed vertical drift between repeated instances (pt).
#   RUNNING_TEXT_PATTERNS     : explicit pagination metadata patterns inside the bands.
ARTIFACT_RUNNING_HEADERS_FOOTERS = True
# Use a generous candidate band, but never artifact text on position alone.
# A repeated segment seeds its full visual line; mixed MCIDs and semantic structures remain protected.
RUNNING_BAND_TOP = 0.12
RUNNING_BAND_BOTTOM = 0.12
RUNNING_MIN_PAGE_SHARE = 0.35
RUNNING_MIN_OCCURRENCES = 2
RUNNING_POSITION_TOLERANCE = 42.0
RUNNING_TEXT_PATTERNS = (
    r"^\s*issued\s*:", r"^\s*effective\s*:",
    r"^\s*by\s*:", r"^\s*d\s*&\s*o\b",
)

# Figures.
#   DECORATIVE_IMAGE_MAX_AREA : images smaller than this share of the page are artifacts.
#   ARTIFACT_REPEATED_IMAGES  : repetition alone is not enough to mark an image decorative.
#   KNOWN_IMAGE_ALT_TEXT      : {"image_hash": "alt text"}; "" marks the image decorative.
#                               Hashes are listed in reports/*_figure_review.csv.
#   DRAFT_ALT_FROM_CAPTION    : opt-in only; False leaves Figure /Alt for human authoring.
REMEDIATE_FIGURES = True
ARTIFACT_INVISIBLE_TEXT_OVER_IMAGES = False  # conservative: OCR text over scans is often meaningful
GROUP_FIGURE_CAPTIONS = True
GROUP_FIGURE_TEXT_IN_SINGLE_FIGURE = True
TAG_FIRST_PAGE_HEADER_GRAPHICS = True
DECORATIVE_IMAGE_MAX_AREA = 0.004
AUTO_ARTIFACT_HEURISTIC_DECORATIVE_IMAGES = False  # tiny/thin visuals are review candidates, not automatic artifacts
ARTIFACT_REPEATED_IMAGES = False  # repetition alone does not prove an image is decorative; retain Figure ownership for review
KNOWN_IMAGE_ALT_TEXT = {}
DRAFT_ALT_FROM_CAPTION = False  # keep automatic caption-to-alt drafting off; user adds alt text manually
AUTO_GENERATE_IMAGE_ALT_TEXT = False  # user-authored alt text is preferred; captions are never auto-written unless enabled
# Detect vector-only figures that contain no Image XObject (charts, diagrams and infographics).
# Candidates are not generated on pages already structured as tables; vector-only Forms are
# tagged at their page invocation when they contain a substantial amount of path artwork.
DETECT_VECTOR_FIGURES = True
VECTOR_FIGURE_MIN_PATHS = 12
VECTOR_FIGURE_MIN_AREA = 0.025
VECTOR_FIGURE_CLUSTER_GAP = 12.0

# Spaced ActualText for recognized abbreviations/acronyms. Parenthesized
# uppercase abbreviations (for example, (PAO)) are detected automatically;
# this list also catches selected high-confidence abbreviations outside brackets.
TAG_SPACED_ABBREVIATIONS = True
TAG_PARENTHESIZED_ACRONYMS = True
SPACED_ABBREVIATION_TERMS = (
    "PAO", "HMO", "POS", "PPO", "TTY", "CMS", "FAQ", "AI", "US", "URL",
    "PDF", "WDI", "NVDA", "PAC", "ADA", "OCR", "MCID", "TOC", "API",
)

# Headings.
#   HEADING_MODE : "keep"    = preserve heading tags exactly (heading repair stage is skipped).
#   "repair" = keep tagger's heading decisions and only repair hierarchy/demote
#               obvious non-heading label artifacts; safest default for mixed PDFs.
#   "rebuild" = aggressive style-cluster rebuild; opt in only after document QA.
#                  "repair"  = merge split headings, demote continuation headings, close skipped levels.
#                  "rebuild" = re-level existing headings and promote high-confidence styled paragraphs.
#   The three options below are used only in "rebuild" mode (DEMOTE also in "repair").
NORMALIZE_HEADING_LEVELS = True       # False = skip the heading stage entirely
HEADING_MODE = "repair"
PROMOTE_STYLED_PARAGRAPHS_TO_HEADINGS = True
DEMOTE_CONTINUATION_HEADINGS = True   # "RULE I (CONT'D)", "Exhibits (cont.)" -> P
WRAP_PARTS_AT_H1 = True               # several H1s (e.g. Tariff No. 1 / No. 2) -> one <Part> each
SINGLE_H1_DOCUMENT = True              # retain exactly one document-wide H1; demote later H1s to H2
NORMALIZE_ART_SECT_TO_DIV = True       # do not emit Art/Sect; normalize them to standard Div containers

# Rescue of text the tagger hid as artifacts.
#   OpenDataLoader may mark body text as /Artifact, especially repeated legal boilerplate.
#   This pass restores genuine body text as <P> in reading order. Only page numbers,
#   invisible/rotated text, watermarks, text over images, and confidently repeated or
#   explicit pagination matter in the outer page bands remain artifacts. Edge position
#   alone is never enough to suppress a real body heading or paragraph.
RESCUE_ARTIFACTED_BODY_TEXT = True

# Safety net for every Tier-1 stage: a stage is rolled back if it leaves any text
# untagged, or (header/footer + figure stages) artifacts more than this share of the
# document's visible text.
TIER1_MAX_ARTIFACT_SHARE = 0.10

# Mandatory final audit: inspect the saved PDF, not pre-save counters.
POST_SAVE_ACCESSIBILITY_AUDIT = True
# Deprecated compatibility setting. Kept so older notebooks still load.
# Automatic QA rejection is disabled and this option is intentionally ignored:
# critical findings produce manual_review_required, never an automatic rejection.
REJECT_ON_CRITICAL_POST_SAVE_FAILURES = False

# Lists and borderless tables.
DETECT_LISTS = True
DETECT_BORDERLESS_TABLES = True

# ---------------------------------------------------------------------------
# 8. EMPTY-CONTAINER CLEANUP
# ---------------------------------------------------------------------------
REMOVE_EMPTY_MARKED_CONTENT = True
KEEP_EMPTY_ACTUALTEXT_SPANS = True
PRUNE_EMPTY_STRUCT_ELEMS = True

# ---------------------------------------------------------------------------
# 9. TOOLS (veraPDF + pdf_a11y config)
# ---------------------------------------------------------------------------
AUTO_INSTALL_VERAPDF = True
VERAPDF_PATH = None
LOCAL_PDF_A11Y_CONFIG = None

VERAPDF_INSTALLER_PS_URL = ("https://raw.githubusercontent.com/adamopoulosa1980/pdf_accessibility/main/"
                            "scripts/install-verapdf.ps1")
VERAPDF_INSTALLER_SH_URL = ("https://raw.githubusercontent.com/adamopoulosa1980/pdf_accessibility/main/"
                            "scripts/install-verapdf.sh")

_OPTION_NAMES = ('DEBUG_VERIFY_GLYPH_CACHE', 'ENABLE_STAGE_TIMINGS', 'FILE_TIME_LIMIT_SECONDS', 'MAX_WORKERS', 'MAX_WORKERS_CAP', 'SHOW_PROGRESS', 'STAGE_TIME_LIMIT_BASE_SECONDS', 'STAGE_TIME_LIMIT_PER_PAGE_SECONDS', 'WORKER_MEMORY_GB', 'AUTO_FALLBACK_TAGGING_ENGINE', 'AUTO_PRESERVE_GOOD_EXISTING_TAGS', 'AUTO_START_HYBRID_BACKEND', 'FALLBACK_TO_JAVA_IF_HYBRID_UNAVAILABLE', 'OPENDATALOADER_HYBRID_MODE', 'ARTIFACT_INVISIBLE_TEXT_OVER_IMAGES', 'ARTIFACT_REPEATED_IMAGES', 'ARTIFACT_RUNNING_HEADERS_FOOTERS', 'AUTO_ARTIFACT_HEURISTIC_DECORATIVE_IMAGES', 'AUDIT_VISUAL_TABLES', 'AUTO_ADD_COMPLEX_TABLE_HEADERS', 'AUTO_ADD_SIMPLE_TABLE_SCOPE', 'AUTO_CREATE_MISSING_TOC_LINKS', 'AUTO_GENERATE_BOOKMARKS_FROM_TAGGED_HEADINGS', 'AUTO_INSTALL_VERAPDF', 'AUTO_NORMALIZE_CUSTOM_SEMANTIC_TAGS', 'AUTO_REMEDIATE_TABLE_STRUCTURE', 'AUTO_TAG_FOOTNOTES', 'AUTO_CREATE_REFERENCE_LINKS', 'AUTO_TAG_LINK_ANNOTATIONS', 'AUTO_CREATE_MISSING_URL_LINKS', 'AUTO_TAG_VISUAL_TOC', 'CLEAN_OUTPUT_FOLDER', 'CUSTOM_SEMANTIC_TAG_MAP', 'DECORATIVE_IMAGE_MAX_AREA', 'DETECT_VECTOR_FIGURES', 'DEMOTE_CONTINUATION_HEADINGS', 'DETECT_BORDERLESS_TABLES', 'PRESERVE_SOURCE_DOCUMENT_METADATA', 'DEFAULT_DOCUMENT_LANGUAGE', 'DECLARE_PDF_UA_IN_METADATA', 'ENABLE_CONFIG_COLOR_REMAP', 'DEMOTE_SHARED_MCID_XOBJECTS', 'OPENDATALOADER_HYBRID', 'OPENDATALOADER_HYBRID_URL', 'DETECT_LISTS', 'DRAFT_ALT_FROM_CAPTION', 'AUTO_GENERATE_IMAGE_ALT_TEXT', 'GROUP_FIGURE_CAPTIONS', 'HEADING_MODE', 'IMAGE_STRATEGY', 'INFER_TABLE_SPANS_FROM_OPENDATALOADER', 'INLINE_LINK_TLDS', 'INLINE_SAFE_FORM_XOBJECTS', 'INPUT_PATH', 'KEEP_EMPTY_ACTUALTEXT_SPANS', 'KNOWN_IMAGE_ALT_TEXT', 'LOCAL_PDF_A11Y_CONFIG', 'MAX_FORM_DEPTH', 'MERGE_LINE_LEVEL_CONTENT', 'NORMALIZE_HEADING_LEVELS', 'NOTE_BOTTOM_ZONE', 'OUTPUT_ROOT', 'EXPORT_IMAGE_REVIEW_XLSX', 'EXPORT_REMEDIATION_REPORT_XLSX', 'PRESERVE_EXISTING_TAGS', 'POST_SAVE_ACCESSIBILITY_AUDIT', 'REJECT_ON_CRITICAL_POST_SAVE_FAILURES', 'PROMOTE_STYLED_PARAGRAPHS_TO_HEADINGS', 'PRUNE_EMPTY_STRUCT_ELEMS', 'RECURSIVE', 'REMEDIATE_FIGURES', 'REMOVE_EMPTY_MARKED_CONTENT', 'REQUIRE_TAGGED_CONTENT_ASSOCIATIONS', 'RESCUE_ARTIFACTED_BODY_TEXT', 'RETAG_FROM_SCRATCH', 'RUNNING_BAND_BOTTOM', 'RUNNING_BAND_TOP', 'RUNNING_MIN_OCCURRENCES', 'RUNNING_MIN_PAGE_SHARE', 'RUNNING_POSITION_TOLERANCE', 'RUNNING_TEXT_PATTERNS', 'SINGLE_H1_DOCUMENT', 'NORMALIZE_ART_SECT_TO_DIV', 'SPACED_ABBREVIATION_TERMS', 'TAG_PARENTHESIZED_ACRONYMS', 'TAG_SPACED_ABBREVIATIONS', 'TAGGING_ENGINE', 'TIER1_MAX_ARTIFACT_SHARE', 'UNWRAP_P_TAGS_IN_TABLE_CELLS', 'KEEP_P_TAGS_IN_TABLE_CELLS', 'VERAPDF_INSTALLER_PS_URL', 'VERAPDF_INSTALLER_SH_URL', 'VERAPDF_PATH', 'WRAP_PARTS_AT_H1')
_OPTION_NAMES = _OPTION_NAMES + ('GROUP_FIGURE_TEXT_IN_SINGLE_FIGURE',)
_OPTION_NAMES = _OPTION_NAMES + ('TAG_FIRST_PAGE_HEADER_GRAPHICS',)
_OPTION_NAMES = _OPTION_NAMES + ('RULED_TABLE_MIN_TEXT_CELL_OCCUPANCY',)
_OPTION_NAMES = _OPTION_NAMES + ('REBUILD_EXISTING_TABLES_FROM_GEOMETRY',)


# =============================================================================
# ENVIRONMENT-DEPENDENT IMPORTS
# =============================================================================
try:  # Supported import name; alias for dependencies that still import `fitz`.
    import pymupdf
    sys.modules["fitz"] = pymupdf
except Exception:
    warnings.filterwarnings("ignore", message=r"The `fitz` API is deprecated.*", category=FutureWarning)

import pikepdf
import pdfplumber
import yaml

_BOOL_OPTIONS = [
    "DEBUG_VERIFY_GLYPH_CACHE", "ENABLE_STAGE_TIMINGS", "SHOW_PROGRESS",
    "AUTO_FALLBACK_TAGGING_ENGINE", "AUTO_PRESERVE_GOOD_EXISTING_TAGS",
    "AUTO_START_HYBRID_BACKEND", "FALLBACK_TO_JAVA_IF_HYBRID_UNAVAILABLE",
    "RECURSIVE", "INLINE_SAFE_FORM_XOBJECTS", "RETAG_FROM_SCRATCH", "PRESERVE_EXISTING_TAGS",
    "REQUIRE_TAGGED_CONTENT_ASSOCIATIONS", "AUTO_NORMALIZE_CUSTOM_SEMANTIC_TAGS", "AUTO_TAG_FOOTNOTES",
    "AUTO_TAG_LINK_ANNOTATIONS", "AUTO_CREATE_REFERENCE_LINKS", "AUTO_CREATE_MISSING_URL_LINKS", "AUTO_TAG_VISUAL_TOC", "AUTO_CREATE_MISSING_TOC_LINKS",
    "AUTO_GENERATE_BOOKMARKS_FROM_TAGGED_HEADINGS", "AUTO_REMEDIATE_TABLE_STRUCTURE",
    "AUTO_ADD_SIMPLE_TABLE_SCOPE", "AUTO_ADD_COMPLEX_TABLE_HEADERS", "UNWRAP_P_TAGS_IN_TABLE_CELLS", "KEEP_P_TAGS_IN_TABLE_CELLS",
    "REBUILD_EXISTING_TABLES_FROM_GEOMETRY",
    "AUDIT_VISUAL_TABLES", "INFER_TABLE_SPANS_FROM_OPENDATALOADER", "MERGE_LINE_LEVEL_CONTENT",
    "REMOVE_EMPTY_MARKED_CONTENT", "KEEP_EMPTY_ACTUALTEXT_SPANS", "PRUNE_EMPTY_STRUCT_ELEMS",
    "AUTO_INSTALL_VERAPDF", "POST_SAVE_ACCESSIBILITY_AUDIT", "REJECT_ON_CRITICAL_POST_SAVE_FAILURES",
    "EXPORT_IMAGE_REVIEW_XLSX", "EXPORT_REMEDIATION_REPORT_XLSX",
    "ARTIFACT_RUNNING_HEADERS_FOOTERS", "REMEDIATE_FIGURES", "DETECT_VECTOR_FIGURES", "ARTIFACT_INVISIBLE_TEXT_OVER_IMAGES",
    "AUTO_ARTIFACT_HEURISTIC_DECORATIVE_IMAGES",
    "GROUP_FIGURE_CAPTIONS", "GROUP_FIGURE_TEXT_IN_SINGLE_FIGURE", "TAG_FIRST_PAGE_HEADER_GRAPHICS", "ARTIFACT_REPEATED_IMAGES", "DRAFT_ALT_FROM_CAPTION", "AUTO_GENERATE_IMAGE_ALT_TEXT",
    "PRESERVE_SOURCE_DOCUMENT_METADATA", "DECLARE_PDF_UA_IN_METADATA", "ENABLE_CONFIG_COLOR_REMAP",
    "DEMOTE_SHARED_MCID_XOBJECTS",
    "NORMALIZE_HEADING_LEVELS", "PROMOTE_STYLED_PARAGRAPHS_TO_HEADINGS", "DEMOTE_CONTINUATION_HEADINGS",
    "WRAP_PARTS_AT_H1", "SINGLE_H1_DOCUMENT", "NORMALIZE_ART_SECT_TO_DIV", "DETECT_LISTS", "DETECT_BORDERLESS_TABLES", "RESCUE_ARTIFACTED_BODY_TEXT",
    "TAG_SPACED_ABBREVIATIONS", "TAG_PARENTHESIZED_ACRONYMS",
]



# =============================================================================
# PERFORMANCE / TIMING / DEADLINES
# =============================================================================
class StageTimeLimitExceeded(TimeoutError):
    """Raised when a cooperative per-stage deadline expires."""


class _StageDeadline:
    __slots__ = ("deadline", "budget_seconds", "stage")
    def __init__(self, stage, budget_seconds):
        self.stage = stage
        self.budget_seconds = float(budget_seconds)
        self.deadline = time.monotonic() + self.budget_seconds
    def check(self):
        if time.monotonic() > self.deadline:
            raise StageTimeLimitExceeded(
                f"{self.stage} exceeded its soft limit of {self.budget_seconds:.1f} seconds"
            )

_ACTIVE_STAGE_DEADLINE = None
_ACTIVE_STAGE_TIMINGS = None
_CURRENT_FILE_PAGE_COUNT = 0
_CURRENT_FILE_LABEL = ""


def _check_stage_deadline():
    deadline = _ACTIVE_STAGE_DEADLINE
    if deadline is not None:
        deadline.check()


def _stage_budget_seconds(page_count=None):
    base = float(globals().get("STAGE_TIME_LIMIT_BASE_SECONDS", 0) or 0)
    per_page = float(globals().get("STAGE_TIME_LIMIT_PER_PAGE_SECONDS", 0) or 0)
    if base == 0 and per_page == 0:
        return 0.0
    pages = max(1, int(page_count or _CURRENT_FILE_PAGE_COUNT or 1))
    return base + per_page * pages


@contextmanager
def _stage_clock(stage, page_count=None):
    """Record a stage's wall time and install a cooperative deadline."""
    global _ACTIVE_STAGE_DEADLINE
    started = time.perf_counter()
    started_at = datetime.now().astimezone().isoformat(timespec="seconds")
    budget = _stage_budget_seconds(page_count)
    previous_deadline = _ACTIVE_STAGE_DEADLINE
    deadline = _StageDeadline(stage, budget) if budget > 0 else None
    _ACTIVE_STAGE_DEADLINE = deadline
    record = {
        "stage": str(stage), "started_at": started_at,
        "duration_seconds": 0.0, "time_limit_seconds": budget or None,
        "outcome": "completed", "rolled_back": False, "error": "",
    }
    trace_delay = max(5, min(120, int(budget / 2) if budget else 60))
    try:
        print(f"[{datetime.now().strftime('%H:%M:%S')}] STAGE START: {stage}"
              + (f" | soft limit {budget:.0f}s" if budget else " | no soft limit"))
        if bool(globals().get("ENABLE_STAGE_TIMINGS", True)):
            try:
                faulthandler.dump_traceback_later(trace_delay, repeat=True, file=sys.__stderr__)
            except Exception:
                pass
        yield record
    except StageTimeLimitExceeded as exc:
        record["outcome"] = "timed_out"
        record["error"] = str(exc)
        raise
    except Exception as exc:
        record["outcome"] = "failed"
        record["error"] = f"{type(exc).__name__}: {exc}"
        raise
    finally:
        try:
            faulthandler.cancel_dump_traceback_later()
        except Exception:
            pass
        _ACTIVE_STAGE_DEADLINE = previous_deadline
        record["duration_seconds"] = round(time.perf_counter() - started, 3)
        if _ACTIVE_STAGE_TIMINGS is not None and bool(globals().get("ENABLE_STAGE_TIMINGS", True)):
            _ACTIVE_STAGE_TIMINGS.append(record)
        print(f"[{datetime.now().strftime('%H:%M:%S')}] STAGE END: {stage}"
              f" | {record['duration_seconds']:.2f}s | {record['outcome']}"
              + (" | rolled back" if record.get("rolled_back") else "")
              + (f" | {record['error']}" if record.get("error") else ""))


def _progress_iter(items, *, total=None, description="PDF files"):
    if not bool(globals().get("SHOW_PROGRESS", True)):
        return items
    try:
        from tqdm.auto import tqdm
        return tqdm(items, total=total, desc=description, unit="file")
    except Exception:
        return items


def _configure_logging():
    try:
        logging.basicConfig(level=logging.INFO,
                            format="%(asctime)s %(levelname)s %(message)s",
                            datefmt="%H:%M:%S")
    except Exception:
        pass


def _runtime_dependency_report():
    """Return and print exact runtime versions for diagnosis of tagger drift."""
    distributions = ("pdf-a11y", "opendataloader-pdf", "pikepdf", "PyMuPDF",
                     "pdfplumber", "openpyxl", "psutil", "tqdm")
    result = {"engine_version": ENGINE_VERSION, "python": sys.version.split()[0], "executable": sys.executable}
    for distribution in distributions:
        try:
            result[distribution] = version(distribution)
        except PackageNotFoundError:
            result[distribution] = "MISSING"
    print("PDF A11y runtime:", json.dumps(result, indent=2))
    print("Engine module:", Path(__file__).resolve())
    return result


def _check_environment():
    """Validate options and confirm Java 11+ is available."""
    for _name in _BOOL_OPTIONS:
        if not isinstance(globals()[_name], bool):
            raise TypeError(f"{_name} must be True or False")
    if not (0.0 < float(NOTE_BOTTOM_ZONE) < 1.0):
        raise ValueError("NOTE_BOTTOM_ZONE must be between 0 and 1")
    for _name in ("RUNNING_BAND_TOP", "RUNNING_BAND_BOTTOM", "RUNNING_MIN_PAGE_SHARE"):
        if not (0.0 < float(globals()[_name]) < 1.0):
            raise ValueError(f"{_name} must be between 0 and 1")
    if int(RUNNING_MIN_OCCURRENCES) < 2:
        raise ValueError("RUNNING_MIN_OCCURRENCES must be at least 2")
    if float(RUNNING_POSITION_TOLERANCE) <= 0:
        raise ValueError("RUNNING_POSITION_TOLERANCE must be greater than 0")
    if RETAG_FROM_SCRATCH and PRESERVE_EXISTING_TAGS:
        print("NOTE: RETAG_FROM_SCRATCH is True, so PRESERVE_EXISTING_TAGS is ignored.")
    if str(HEADING_MODE).lower() not in ("keep", "repair", "rebuild"):
        raise ValueError('HEADING_MODE must be "keep", "repair" or "rebuild"')
    hybrid_backend = str(OPENDATALOADER_HYBRID or "off").strip().lower()
    if hybrid_backend not in ("off", "none", "false", "docling-fast"):
        raise ValueError('OPENDATALOADER_HYBRID must be "off" or "docling-fast"')
    if str(OPENDATALOADER_HYBRID_MODE).strip().lower() not in ("auto", "full"):
        raise ValueError('OPENDATALOADER_HYBRID_MODE must be "auto" or "full"')
    if OPENDATALOADER_HYBRID_URL is not None and not isinstance(OPENDATALOADER_HYBRID_URL, str):
        raise TypeError("OPENDATALOADER_HYBRID_URL must be a URL string or None")
    if DEFAULT_DOCUMENT_LANGUAGE is not None and not isinstance(DEFAULT_DOCUMENT_LANGUAGE, str):
        raise TypeError("DEFAULT_DOCUMENT_LANGUAGE must be a string or None")
    if not (0.0 <= float(TIER1_MAX_ARTIFACT_SHARE) <= 1.0):
        raise ValueError("TIER1_MAX_ARTIFACT_SHARE must be between 0 and 1")
    if not isinstance(SPACED_ABBREVIATION_TERMS, (tuple, list, set)) or any(not str(x).strip() for x in SPACED_ABBREVIATION_TERMS):
        raise ValueError("SPACED_ABBREVIATION_TERMS must be a sequence of non-empty abbreviation strings")
    if int(MAX_WORKERS) < 1 or int(MAX_WORKERS_CAP) < 1 or int(MAX_WORKERS) > 4 or int(MAX_WORKERS_CAP) > 4:
        raise ValueError("MAX_WORKERS and MAX_WORKERS_CAP must be between 1 and 4")
    if float(STAGE_TIME_LIMIT_BASE_SECONDS) < 0 or float(STAGE_TIME_LIMIT_PER_PAGE_SECONDS) < 0:
        raise ValueError("Stage time-limit values cannot be negative")
    if float(FILE_TIME_LIMIT_SECONDS) < 0 or float(WORKER_MEMORY_GB) <= 0:
        raise ValueError("FILE_TIME_LIMIT_SECONDS cannot be negative and WORKER_MEMORY_GB must be positive")

    # Java is required by OpenDataLoader and the veraPDF installer.
    java_path = shutil.which("java")
    if java_path is None:
        raise RuntimeError("Java was not found on PATH. Install Java 11+, restart Jupyter, "
                           "and confirm that `java -version` works.")
    java_check = subprocess.run([java_path, "-version"], capture_output=True, text=True, check=False)
    java_details = (java_check.stderr or java_check.stdout).strip()
    if java_check.returncode != 0:
        raise RuntimeError(f"Java could not start:\n{java_details}")
    version_match = re.search(r'version "?(\d+)', java_details)
    if version_match and int(version_match.group(1)) < 11:
        raise RuntimeError(f"Java 11 or newer is required. Detected: {java_details.splitlines()[0]}")

    print("Java:", java_details.splitlines()[0] if java_details else java_path)
    print("pikepdf:", pikepdf.__version__)
    for package_name in ("pdf-a11y", "opendataloader-pdf", "PyMuPDF", "pdfplumber"):
        try:
            print(f"{package_name}:", version(package_name))
        except PackageNotFoundError:
            print(f"{package_name}: installed metadata not found")
    print("Tagging:", "RETAG FROM SCRATCH" if RETAG_FROM_SCRATCH else
          ("PRESERVE usable tags" if PRESERVE_EXISTING_TAGS else "re-tag with " + TAGGING_ENGINE))
    print("Config source:", "installed pdf-a11y package default (no remote sample override)")
    print("OpenDataLoader hybrid:", OPENDATALOADER_HYBRID or "off",
          "| auto-start:", AUTO_START_HYBRID_BACKEND,
          "| Java fallback:", FALLBACK_TO_JAVA_IF_HYBRID_UNAVAILABLE)
    print("Repeated-image artifacting:", ARTIFACT_REPEATED_IMAGES,
          "| vector figure detection:", DETECT_VECTOR_FIGURES,
          "| caption-derived alt drafts:", DRAFT_ALT_FROM_CAPTION,
          "| table-cell <P> wrappers:", "UNWRAP" if UNWRAP_P_TAGS_IN_TABLE_CELLS else "PRESERVE")
    print("Merge line-level content into paragraphs:", MERGE_LINE_LEVEL_CONTENT)
    print("Tier-1: headers/footers", ARTIFACT_RUNNING_HEADERS_FOOTERS, "| figures", REMEDIATE_FIGURES,
          "| headings", (HEADING_MODE if NORMALIZE_HEADING_LEVELS else False), "| lists", DETECT_LISTS,
          "| tables", DETECT_BORDERLESS_TABLES, "| rescue artifacted text", RESCUE_ARTIFACTED_BODY_TEXT)
    print("Empty-container cleanup:", REMOVE_EMPTY_MARKED_CONTENT, "| prune empty tags:", PRUNE_EMPTY_STRUCT_ELEMS)
    print("Performance:", "workers", MAX_WORKERS, "| stage limit", STAGE_TIME_LIMIT_BASE_SECONDS, "+", STAGE_TIME_LIMIT_PER_PAGE_SECONDS,
          "s/page | hard file limit", FILE_TIME_LIMIT_SECONDS, "s | glyph cache debug", DEBUG_VERIFY_GLYPH_CACHE)


# =============================================================================
# ORIGINAL CELL 3a
# =============================================================================
# =============================================================================
# CELL 3a — SHARED PDF HELPERS + FORM XOBJECT INLINING
# =============================================================================

# ---------- generic object / structure helpers ----------
def _replace_file_with_retry(source, destination, attempts=6, initial_delay=0.15):
    """Atomically replace a file, retrying transient Windows sharing violations."""
    source = Path(source)
    destination = Path(destination)
    last_error = None
    for attempt in range(max(1, int(attempts))):
        try:
            os.replace(str(source), str(destination))
            return
        except PermissionError as exc:
            last_error = exc
            if attempt + 1 >= max(1, int(attempts)):
                break
            time.sleep(float(initial_delay) * (attempt + 1))
    if last_error is not None:
        raise last_error


def _obj_identity(obj):
    try:
        objgen = tuple(obj.objgen)
        if objgen != (0, 0):
            return ("indirect",) + objgen
    except Exception:
        pass
    try:
        return ("direct", obj.unparse())
    except Exception:
        return ("value", repr(obj))


_note_obj_key = _obj_identity  # same identity rule, used by structure passes


def _is_pdf_dictionary(obj):
    return obj is not None and hasattr(obj, "items") and hasattr(obj, "get")


def _is_mcid_int(item):
    return isinstance(item, int) and not isinstance(item, bool)


def _note_is_struct_elem(obj):
    if not _is_pdf_dictionary(obj):
        return False
    try:
        return str(obj.get("/Type", "")) == "/StructElem" or obj.get("/S") is not None
    except Exception:
        return False


def _note_k_items(value):
    if value is None:
        return []
    if isinstance(value, pikepdf.Array):
        return list(value)
    return [value]


def _page_resources(page):
    """Page /Resources, following inheritance through the page tree."""
    node = page.obj if isinstance(page, pikepdf.Page) else page
    for _ in range(64):
        if not _is_pdf_dictionary(node):
            return None
        resources = node.get("/Resources")
        if _is_pdf_dictionary(resources):
            return resources
        node = node.get("/Parent")
    return None


def _instruction_parts(instruction):
    """Return (operands, operator), or (None, None) for an inline-image record."""
    if "inlineimage" in type(instruction).__name__.lower():
        return None, None
    if hasattr(instruction, "operands") and hasattr(instruction, "operator"):
        return list(instruction.operands), instruction.operator
    if isinstance(instruction, (tuple, list)) and len(instruction) == 2:
        operands, operator = instruction
        return list(operands), operator
    try:
        operands, operator = instruction
        return list(operands), operator
    except Exception as exc:
        raise TypeError(f"Unsupported content-stream instruction: {type(instruction).__name__}") from exc


def _bdc_properties(operands, resources):
    """Property dictionary of a BDC (direct, or named in /Resources /Properties)."""
    if len(operands) < 2:
        return None
    prop = operands[1]
    if isinstance(prop, pikepdf.Name):
        props = resources.get("/Properties") if _is_pdf_dictionary(resources) else None
        prop = props.get(prop) if _is_pdf_dictionary(props) else None
    return prop if _is_pdf_dictionary(prop) else None


def _note_find_parent_tree_array(struct_root, struct_parents_key):
    """ParentTree number-tree array for a page's (or Form's) /StructParents key."""
    parent_tree = struct_root.get("/ParentTree")
    if not _is_pdf_dictionary(parent_tree):
        return None
    target_key = int(struct_parents_key)
    visited = set()

    def visit(node):
        if not _is_pdf_dictionary(node):
            return None
        identity = _note_obj_key(node)
        if identity in visited:
            return None
        visited.add(identity)
        nums = node.get("/Nums")
        if isinstance(nums, pikepdf.Array):
            for index in range(0, len(nums) - 1, 2):
                try:
                    key = int(nums[index])
                except Exception:
                    continue
                if key == target_key and isinstance(nums[index + 1], pikepdf.Array):
                    return nums[index + 1]
        kids = node.get("/Kids")
        if isinstance(kids, pikepdf.Array):
            for child in kids:
                found = visit(child)
                if found is not None:
                    return found
        return None

    return visit(parent_tree)


def _link_flatten_parent_tree(node, output=None, seen=None):
    """Flatten a ParentTree number tree into {integer key: value}."""
    if output is None:
        output = {}
    if seen is None:
        seen = set()
    if not _is_pdf_dictionary(node):
        return output
    identity = _note_obj_key(node)
    if identity in seen:
        return output
    seen.add(identity)
    nums = node.get("/Nums")
    if isinstance(nums, pikepdf.Array):
        for index in range(0, len(nums) - 1, 2):
            try:
                output[int(nums[index])] = nums[index + 1]
            except Exception:
                continue
    kids = node.get("/Kids")
    if isinstance(kids, pikepdf.Array):
        for child in kids:
            _link_flatten_parent_tree(child, output, seen)
    return output


def _link_write_parent_tree(pdf, struct_root, mapping):
    """Write a flat ParentTree and update ParentTreeNextKey."""
    nums = pikepdf.Array()
    for key in sorted(mapping):
        nums.append(int(key))
        nums.append(mapping[key])
    struct_root["/ParentTree"] = pdf.make_indirect(pikepdf.Dictionary(Nums=nums))
    struct_root["/ParentTreeNextKey"] = max(mapping.keys(), default=-1) + 1


# ---------- Form XObject inlining ----------
class UnsafeFormXObject(Exception):
    """Raised when a Form XObject cannot be inlined without a risky rewrite."""
    def __init__(self, reason, fatal=False):
        super().__init__(reason)
        self.reason = reason
        self.fatal = fatal


_RESOURCE_CATEGORIES = ("/ExtGState", "/ColorSpace", "/Pattern", "/Shading", "/XObject", "/Font", "/Properties")
_RESOURCE_OPERANDS = {"Tf": ("/Font", 0), "gs": ("/ExtGState", 0), "CS": ("/ColorSpace", 0),
                      "cs": ("/ColorSpace", 0), "sh": ("/Shading", 0)}


def _is_form_xobject(obj):
    try:
        return str(obj.get("/Subtype", "")) == "/Form"
    except Exception:
        return False


def _clone_dictionary(source_dict):
    result = pikepdf.Dictionary()
    if _is_pdf_dictionary(source_dict):
        for key, value in source_dict.items():
            result[key] = value
    return result


def _clone_page_resources(source_resources):
    """Clone resource category dictionaries so shared resources are never modified."""
    result = pikepdf.Dictionary()
    if _is_pdf_dictionary(source_resources):
        for key, value in source_resources.items():
            if str(key) in _RESOURCE_CATEGORIES and _is_pdf_dictionary(value):
                result[key] = _clone_dictionary(value)
            else:
                result[key] = value
    return result


def _get_form_resources(form):
    resources = form.get("/Resources")
    if resources is None:
        return pikepdf.Dictionary()
    if not _is_pdf_dictionary(resources):
        raise UnsafeFormXObject("Form /Resources is not a valid dictionary")
    return resources


def _ensure_resource_category(target_resources, category):
    category_dict = target_resources.get(category)
    if not _is_pdf_dictionary(category_dict):
        category_dict = pikepdf.Dictionary()
        target_resources[category] = category_dict
    return category_dict


def _register_resource(target_resources, category, resource_obj, resource_cache, name_counter):
    """Copy a form-local resource into page resources under a unique name."""
    identity = (category, _obj_identity(resource_obj))
    cached_name = resource_cache.get(identity)
    target_category = _ensure_resource_category(target_resources, category)
    if cached_name is not None and cached_name in target_category:
        return cached_name
    obj_id = _obj_identity(resource_obj)
    for existing_name, existing_obj in target_category.items():
        if _obj_identity(existing_obj) == obj_id:
            resource_cache[identity] = pikepdf.Name(existing_name)
            return resource_cache[identity]
    category_label = category.strip("/").upper()
    while True:
        name_counter[0] += 1
        candidate = pikepdf.Name(f"/_A11Y_{category_label}_{name_counter[0]}")
        if candidate not in target_category:
            target_category[candidate] = resource_obj
            resource_cache[identity] = candidate
            return candidate


def _resource_lookup(resources, category, name):
    category_dict = resources.get(category) if _is_pdf_dictionary(resources) else None
    if not _is_pdf_dictionary(category_dict):
        return None
    try:
        return category_dict.get(name)
    except Exception:
        return None


def _remap_form_resource_operands(operands, operator, source_resources, target_resources, resource_cache, name_counter):
    """Remap operand names that refer to resources local to a Form XObject."""
    rewritten = list(operands)
    references = []
    if operator in _RESOURCE_OPERANDS:
        category, index = _RESOURCE_OPERANDS[operator]
        if len(rewritten) > index and isinstance(rewritten[index], pikepdf.Name):
            references.append((index, category))
    if operator in ("BDC", "DP") and len(rewritten) > 1 and isinstance(rewritten[1], pikepdf.Name):
        references.append((1, "/Properties"))
    if operator in ("SCN", "scn") and rewritten and isinstance(rewritten[-1], pikepdf.Name):
        references.append((len(rewritten) - 1, "/Pattern"))

    changed = False
    for index, category in references:
        old_name = rewritten[index]
        resource_obj = _resource_lookup(source_resources, category, old_name)
        if resource_obj is None:
            if category == "/ColorSpace" and str(old_name) in {"/DeviceGray", "/DeviceRGB", "/DeviceCMYK", "/Pattern"}:
                continue
            raise UnsafeFormXObject(f"Unresolved {category} resource name {old_name}; form left intact")
        rewritten[index] = _register_resource(target_resources, category, resource_obj, resource_cache, name_counter)
        changed = changed or rewritten[index] != old_name
    return rewritten, changed


def _has_mcid_or_structure_association(form, resources, instructions):
    for key in ("/StructParents", "/StructParent"):
        if form.get(key) is not None:
            return True
    try:
        if b"/MCID" in form.read_bytes():
            return True
    except Exception:
        pass
    for instruction in instructions:
        operands, operator_obj = _instruction_parts(instruction)
        if operands is None:
            continue
        if str(operator_obj) in ("BDC", "DP"):
            prop = _bdc_properties(operands, resources)
            if prop is not None and prop.get("/MCID") is not None:
                return True
    return False


def _inspect_form(form):
    """Return (resources, instructions) after conservative safety checks."""
    if not _is_form_xobject(form):
        raise UnsafeFormXObject("Referenced XObject is not a Form")
    for key in ("/Group", "/OC", "/StructParents", "/StructParent", "/Metadata", "/AF", "/Ref",
                "/PieceInfo", "/LastModified"):
        if form.get(key) is not None:
            raise UnsafeFormXObject(f"Form contains {key}; left intact")
    try:
        instructions = pikepdf.parse_content_stream(form)
        resources = _get_form_resources(form)
    except UnsafeFormXObject:
        raise
    except Exception as exc:
        raise UnsafeFormXObject(f"Could not parse Form stream: {exc}") from exc
    if _has_mcid_or_structure_association(form, resources, instructions):
        raise UnsafeFormXObject("Form contains MCID/structure association; left intact")
    if not instructions:
        return resources, instructions
    bbox = form.get("/BBox")
    if bbox is None or len(bbox) != 4:
        raise UnsafeFormXObject("Form has no valid four-number /BBox")
    try:
        if not all(math.isfinite(float(v)) for v in bbox):
            raise ValueError("non-finite BBox")
    except Exception as exc:
        raise UnsafeFormXObject(f"Invalid Form /BBox: {exc}") from exc
    matrix = form.get("/Matrix")
    if matrix is not None:
        try:
            values = [float(v) for v in matrix]
            if len(values) != 6 or not all(math.isfinite(v) for v in values):
                raise ValueError("Matrix must contain six finite numbers")
        except Exception as exc:
            raise UnsafeFormXObject(f"Invalid Form /Matrix: {exc}") from exc
    return resources, instructions


def _wrap_form_contents(form, inner_instructions):
    """Apply the Form's matrix, BBox clipping and graphics-state isolation."""
    if not inner_instructions:
        return []
    x0, y0, x1, y1 = [float(v) for v in form.get("/BBox")]
    bbox = [min(x0, x1), min(y0, y1), max(x0, x1), max(y0, y1)]
    matrix_obj = form.get("/Matrix")
    matrix = [float(v) for v in matrix_obj] if matrix_obj is not None else [1, 0, 0, 1, 0, 0]
    result = [([], pikepdf.Operator("q"))]
    if matrix != [1, 0, 0, 1, 0, 0]:
        result.append((matrix, pikepdf.Operator("cm")))
    result.extend([
        ([bbox[0], bbox[1], bbox[2] - bbox[0], bbox[3] - bbox[1]], pikepdf.Operator("re")),
        ([], pikepdf.Operator("W")),
        ([], pikepdf.Operator("n")),
    ])
    result.extend(inner_instructions)
    result.append(([], pikepdf.Operator("Q")))
    return result


def _expand_form_body(form, target_page_resources, stats, resource_cache, name_counter, stack, depth):
    if depth > MAX_FORM_DEPTH:
        raise UnsafeFormXObject("Maximum nested Form depth exceeded", fatal=True)
    identity = _obj_identity(form)
    if identity in stack:
        raise UnsafeFormXObject("Recursive Form XObject reference", fatal=True)
    form_resources, instructions = _inspect_form(form)
    if not instructions:
        return []
    next_stack = set(stack)
    next_stack.add(identity)
    expanded = []
    for instruction in instructions:
        operands, operator_obj = _instruction_parts(instruction)
        if operands is None:
            expanded.append(instruction)
            continue
        operator = str(operator_obj)
        if operator == "Do" and operands and isinstance(operands[0], pikepdf.Name):
            child_obj = _resource_lookup(form_resources, "/XObject", operands[0])
            if child_obj is None:
                raise UnsafeFormXObject(f"Unresolved nested XObject {operands[0]}; parent form left intact")
            if _is_form_xobject(child_obj):
                stats["form_invocations_seen"] += 1
                try:
                    child_body = _expand_form_body(child_obj, target_page_resources, stats, resource_cache,
                                                   name_counter, next_stack, depth + 1)
                except UnsafeFormXObject as exc:
                    if exc.fatal:
                        raise
                    stats["forms_skipped"] += 1
                    stats["skip_reasons"][exc.reason] += 1
                    mapped = _register_resource(target_page_resources, "/XObject", child_obj, resource_cache, name_counter)
                    expanded.append(([mapped], operator_obj))
                else:
                    stats["forms_inlined"] += 1
                    if child_body:
                        expanded.extend(_wrap_form_contents(child_obj, child_body))
                    else:
                        stats["empty_form_invocations_removed"] += 1
            else:
                mapped = _register_resource(target_page_resources, "/XObject", child_obj, resource_cache, name_counter)
                expanded.append(([mapped], operator_obj))
            continue
        new_operands, changed = _remap_form_resource_operands(
            operands, operator, form_resources, target_page_resources, resource_cache, name_counter)
        expanded.append((new_operands if changed else operands, operator_obj))
    return expanded


def _form_xobject_inventory(pdf_path):
    """Inventory Form XObjects recursively and distinguish marked content from tagging.

    A Form is counted as structurally associated only when its /StructParents key
    resolves through the document ParentTree or a structure-tree MCR points to it
    through /Stm. An MCID inside the Form stream alone is reported separately.
    Counts are unique Form stream objects; invocation counts are separate.
    """
    result = {
        "unique_form_xobjects": 0, "form_invocations": 0,
        "page_form_invocations": 0, "nested_form_invocations": 0,
        "forms_with_structparents_key": 0,
        "forms_with_parenttree_association": 0,
        "forms_with_mcr_stream_reference": 0,
        "forms_with_structure_association": 0,
        "forms_with_mcid_marked_content": 0,
        "mcid_marked_content_items_in_forms": 0,
        "resource_scan_errors": [],
    }
    with pikepdf.Pdf.open(Path(pdf_path).resolve()) as pdf:
        forms = {}
        visited_resource_containers = set()

        def obj_key(obj):
            try:
                objgen = tuple(obj.objgen)
                if objgen != (0, 0):
                    return ("indirect", objgen[0], objgen[1])
            except Exception:
                pass
            return ("direct", id(obj))

        def collect_resources(resources):
            if not _is_pdf_dictionary(resources):
                return
            resource_key = obj_key(resources)
            if resource_key in visited_resource_containers:
                return
            visited_resource_containers.add(resource_key)
            xobjects = resources.get("/XObject")
            if not _is_pdf_dictionary(xobjects):
                return
            for _name, xobject in xobjects.items():
                if not _is_form_xobject(xobject):
                    continue
                key = obj_key(xobject)
                forms.setdefault(key, xobject)
                collect_resources(xobject.get("/Resources"))

        for page in pdf.pages:
            collect_resources(_page_resources(page))

        # Count Form streams explicitly represented by MCR /Stm references.
        mcr_form_ids = set()
        struct_root = pdf.Root.get("/StructTreeRoot")
        seen_struct_nodes = set()

        def walk_structure(item):
            if item is None:
                return
            if isinstance(item, pikepdf.Array):
                for child in item:
                    walk_structure(child)
                return
            if not _is_pdf_dictionary(item):
                return
            key = obj_key(item)
            if key in seen_struct_nodes:
                return
            seen_struct_nodes.add(key)
            if str(item.get("/Type", "")) == "/MCR":
                stm = item.get("/Stm")
                if stm is not None and _is_form_xobject(stm):
                    mcr_form_ids.add(obj_key(stm))
                return
            if item.get("/K") is not None:
                walk_structure(item.get("/K"))

        if _is_pdf_dictionary(struct_root):
            walk_structure(struct_root.get("/K"))
        parent_tree = (_link_flatten_parent_tree(struct_root.get("/ParentTree"))
                       if _is_pdf_dictionary(struct_root) else {})
        parent_tree_keys = {int(k) for k in parent_tree if str(k).lstrip("-+").isdigit()}

        # Page-level invocation count.
        for page in pdf.pages:
            resources = _page_resources(page) or pikepdf.Dictionary()
            try:
                instructions = pikepdf.parse_content_stream(page)
            except Exception as exc:
                result["resource_scan_errors"].append(f"Page content: {type(exc).__name__}: {exc}")
                continue
            for instruction in instructions:
                operands, operator_obj = _instruction_parts(instruction)
                if operands is None or str(operator_obj) != "Do" or not operands:
                    continue
                target = _resource_lookup(resources, "/XObject", operands[0])
                if _is_form_xobject(target):
                    result["page_form_invocations"] += 1

        # Count nested Form calls once per unique Form stream definition and
        # inspect MCID-bearing marked-content operators in each stream.
        nested_calls = 0
        for form in list(forms.values()):
            resources = form.get("/Resources") or pikepdf.Dictionary()
            try:
                instructions = pikepdf.parse_content_stream(form)
            except Exception as exc:
                result["resource_scan_errors"].append(f"Form stream: {type(exc).__name__}: {exc}")
                continue
            has_mcid = False
            for instruction in instructions:
                operands, operator_obj = _instruction_parts(instruction)
                if operands is None:
                    continue
                operator = str(operator_obj)
                if operator == "BDC" and operands:
                    properties = operands[-1]
                    if isinstance(properties, pikepdf.Name):
                        properties = _resource_lookup(resources, "/Properties", properties)
                    if _is_pdf_dictionary(properties) and properties.get("/MCID") is not None:
                        has_mcid = True
                        result["mcid_marked_content_items_in_forms"] += 1
                elif operator == "Do" and operands:
                    child = _resource_lookup(resources, "/XObject", operands[0])
                    if _is_form_xobject(child):
                        nested_calls += 1
            if has_mcid:
                result["forms_with_mcid_marked_content"] += 1

        parenttree_forms = 0
        structparents_forms = 0
        for form in forms.values():
            structparents = form.get("/StructParents")
            if structparents is not None:
                structparents_forms += 1
                try:
                    if int(structparents) in parent_tree_keys:
                        parenttree_forms += 1
                except Exception:
                    pass
        mcr_forms = sum(1 for key in mcr_form_ids if key in forms)
        associated_ids = set()
        for key, form in forms.items():
            structparents = form.get("/StructParents")
            if structparents is not None:
                try:
                    if int(structparents) in parent_tree_keys:
                        associated_ids.add(key)
                except Exception:
                    pass
            if key in mcr_form_ids:
                associated_ids.add(key)

        result.update({
            "unique_form_xobjects": len(forms),
            "form_invocations": result["page_form_invocations"] + nested_calls,
            "nested_form_invocations": nested_calls,
            "forms_with_structparents_key": structparents_forms,
            "forms_with_parenttree_association": parenttree_forms,
            "forms_with_mcr_stream_reference": mcr_forms,
            "forms_with_structure_association": len(associated_ids),
        })
    return result


def audit_form_xobject_residue(pdf_path):
    """Count Form XObject calls and Form resource entries left in the saved pages."""
    inventory = _form_xobject_inventory(pdf_path)
    result = {"remaining_form_xobject_invocations_after_save": 0,
              "remaining_form_xobject_resources_after_save": 0,
              "post_save_audit_pages": 0, "form_xobject_inventory": inventory}
    with pikepdf.Pdf.open(Path(pdf_path).resolve()) as audit_pdf:
        for page in audit_pdf.pages:
            result["post_save_audit_pages"] += 1
            resources = _page_resources(page) or pikepdf.Dictionary()
            xobjects = resources.get("/XObject")
            if _is_pdf_dictionary(xobjects):
                for _name, xobject in xobjects.items():
                    if _is_form_xobject(xobject):
                        result["remaining_form_xobject_resources_after_save"] += 1
            try:
                instructions = pikepdf.parse_content_stream(page)
            except Exception:
                continue
            for instruction in instructions:
                operands, operator_obj = _instruction_parts(instruction)
                if operands is None or str(operator_obj) != "Do" or not operands:
                    continue
                if _is_form_xobject(_resource_lookup(resources, "/XObject", operands[0])):
                    result["remaining_form_xobject_invocations_after_save"] += 1
    return result


def inline_form_xobjects(input_pdf, output_pdf):
    """Inline eligible Form XObjects in page content, saving a new PDF copy."""
    input_pdf = Path(input_pdf).resolve()
    output_pdf = Path(output_pdf).resolve()
    output_pdf.parent.mkdir(parents=True, exist_ok=True)
    stats = {"pages_scanned": 0, "form_invocations_seen": 0, "forms_inlined": 0,
             "empty_form_invocations_removed": 0, "forms_skipped": 0,
             "xobject_resource_entries_pruned": 0, "skip_reasons": Counter()}

    with pikepdf.Pdf.open(input_pdf) as pdf:
        for page_number, page in enumerate(pdf.pages, start=1):
            stats["pages_scanned"] += 1
            source_resources = _page_resources(page) or pikepdf.Dictionary()
            working_resources = _clone_page_resources(source_resources)
            resource_cache, name_counter = {}, [0]
            try:
                page_instructions = pikepdf.parse_content_stream(page)
            except Exception as exc:
                stats["forms_skipped"] += 1
                stats["skip_reasons"][f"Page {page_number}: content parse failed: {exc}"] += 1
                continue

            rewritten, page_changed = [], False
            for instruction in page_instructions:
                operands, operator_obj = _instruction_parts(instruction)
                if operands is None:
                    rewritten.append(instruction)
                    continue
                if str(operator_obj) == "Do" and operands and isinstance(operands[0], pikepdf.Name):
                    xobject = _resource_lookup(source_resources, "/XObject", operands[0])
                    if _is_form_xobject(xobject):
                        stats["form_invocations_seen"] += 1
                        try:
                            form_body = _expand_form_body(xobject, working_resources, stats, resource_cache,
                                                          name_counter, set(), 0)
                        except UnsafeFormXObject as exc:
                            stats["forms_skipped"] += 1
                            stats["skip_reasons"][exc.reason] += 1
                            rewritten.append((operands, operator_obj))
                        else:
                            stats["forms_inlined"] += 1
                            if form_body:
                                rewritten.extend(_wrap_form_contents(xobject, form_body))
                            else:
                                stats["empty_form_invocations_removed"] += 1
                            page_changed = True
                        continue
                rewritten.append((operands, operator_obj))

            if page_changed:
                page.Contents = pdf.make_stream(pikepdf.unparse_content_stream(rewritten))

            # Prune /XObject names no longer invoked by the page content.
            used_names = set()
            for instruction in rewritten:
                used_operands, used_operator = _instruction_parts(instruction)
                if used_operands is not None and str(used_operator) == "Do" and used_operands:
                    used_names.add(str(used_operands[0]))
            resources_changed = False
            xobjects = working_resources.get("/XObject")
            if _is_pdf_dictionary(xobjects):
                for name in list(xobjects.keys()):
                    if str(name) not in used_names:
                        del xobjects[name]
                        stats["xobject_resource_entries_pruned"] += 1
                        resources_changed = True
            if page_changed or resources_changed:
                page.obj["/Resources"] = working_resources
        pdf.save(output_pdf)

    stats.update(audit_form_xobject_residue(output_pdf))
    stats["skip_reasons"] = dict(stats["skip_reasons"])
    stats["input_pdf"] = str(input_pdf)
    stats["output_pdf"] = str(output_pdf)
    stats_path = output_pdf.with_name(output_pdf.stem + "_formxobject_report.json")
    stats["report_json"] = str(stats_path)
    stats_path.write_text(json.dumps(stats, indent=2), encoding="utf-8")
    return stats

# =============================================================================
# ORIGINAL CELL 3b
# =============================================================================
# =============================================================================
# CELL 3b — pdf_a11y CONFIG + veraPDF
# =============================================================================

def _write_builtin_pdf_a11y_config(run_dir):
    """Write a sanitized pdf-a11y 2.10.0-compatible config if none is bundled.

    The upstream package's sample YAML contains settings for a different document
    (customs metadata, VLM endpoint and colour replacements). These defaults keep
    the supported schema but do not apply sample-specific transformations.
    """
    run_dir = Path(run_dir).expanduser().resolve()
    config_dir = run_dir / "config"
    config_dir.mkdir(parents=True, exist_ok=True)
    target = config_dir / "remediation_config.yaml"
    if not target.exists():
        target.write_text(_BUILTIN_SAFE_PDF_A11Y_CONFIG, encoding="utf-8")
    return target


_BUILTIN_SAFE_PDF_A11Y_CONFIG = r'''
document:
  primary_language: "en"
  title: null
  author: null
  subject: null
  keywords: []
  declare_pdf_ua: false
  display_doc_title: true
tagging:
  engine: "opendataloader"
  wrap_untagged_as_artifact: true
  demote_shared_mcid_xobjects: false
  opendataloader: {}
  adobe:
    credentials_file: "config/adobe_api.txt"
    client_id_env: "ADOBE_CLIENT_ID"
    client_secret_env: "ADOBE_CLIENT_SECRET"
    generate_report: true
  heuristic:
    heading_thresholds:
      h1: 20.0
      h2: 16.0
      h3: 13.0
      h4: 11.5
    body_min_size: 8.5
images:
  strategy: "prompt"
  decorative_heuristics:
    max_decorative_width: 32
    max_decorative_height: 32
    entropy_threshold: 1.5
  vlm:
    provider: "openai_compatible"
    base_url: "http://localhost:1234/v1"
    model: "qwen/qwen3-vl-30b"
    api_key_env: "VLM_API_KEY"
    concurrency: 2
    timeout_seconds: 180
    temperature: 0.2
    max_response_tokens: 200
    verbose_progress: true
    max_alt_length: 125
    prefer_existing_caption: true
    output_language: "en"
  alt_overrides: {}
contrast:
  apply_remapping: false
  min_ratio_normal_text: 4.5
  min_ratio_large_text: 3.0
  large_text_threshold_pt: 18.0
  large_text_bold_threshold_pt: 14.0
  color_mappings: {}
reading_order:
  algorithm: "tagged"
  column_gap_threshold: 30
tables:
  header_detection: "heuristic"
  overrides: []
forms:
  label_strategy: "nearby_text"
  form_field_labels: {}
language_detection:
  enabled: false
  min_confidence: 0.85
  library: "lingua"
validation:
  run_verapdf: true
  verapdf_path: "./tools/verapdf/verapdf.bat"
  profile: "ua1"
  fail_on_error: false
output:
  directory: "./output"
  suffix: "_a11y"
  write_report: true
  backup_originals: false
'''


def locate_or_download_pdf_a11y_config(run_dir):
    """Locate the pinned package config, the release-bundled config, or create a safe local fallback."""
    candidates = []
    if LOCAL_PDF_A11Y_CONFIG is not None:
        candidates.append(Path(LOCAL_PDF_A11Y_CONFIG).expanduser())
    engine_dir = Path(__file__).resolve().parent
    # Prefer an explicitly packaged, version-controlled config beside this engine.
    candidates.extend([
        engine_dir / "config" / "remediation_config.yaml",
        Path.cwd() / "config" / "remediation_config.yaml",
        Path.cwd().parent / "config" / "remediation_config.yaml",
    ])
    package_error = None
    try:
        import pdf_a11y
        package_dir = Path(pdf_a11y.__file__).resolve().parent
        candidates.extend([
            package_dir / "config" / "remediation_config.yaml",
            package_dir.parent / "config" / "remediation_config.yaml",
        ])
    except Exception as exc:
        package_error = f"{type(exc).__name__}: {exc}"

    seen = set()
    for candidate in candidates:
        candidate = candidate.expanduser().resolve()
        key = str(candidate).casefold()
        if key in seen:
            continue
        seen.add(key)
        if candidate.is_file():
            print("pdf-a11y config:", candidate)
            return candidate

    # Never abort before the first tagging pass just because a wheel omitted its
    # documented YAML asset. The bundled/safe schema is also usable standalone.
    fallback = _write_builtin_pdf_a11y_config(run_dir)
    detail = f" (package import: {package_error})" if package_error else ""
    print("pdf-a11y config asset not found in package; using safe bundled fallback:", fallback, detail)
    return fallback


def _valid_verapdf_launcher(path):
    if not path:
        return None
    candidate = Path(path).expanduser()
    return candidate.resolve() if candidate.is_file() else None


def _pdf_a11y_tool_cache_dir():
    """Return a persistent tool-cache location outside the delivery folder."""
    if os.name == "nt":
        base = Path(os.environ.get("LOCALAPPDATA") or Path.home() / "AppData" / "Local")
    else:
        base = Path(os.environ.get("XDG_CACHE_HOME") or Path.home() / ".cache")
    return base / "pdf_a11y_tools"


def _find_verapdf_launcher(search_roots=()):
    found = _valid_verapdf_launcher(VERAPDF_PATH) or _valid_verapdf_launcher(os.environ.get("VERAPDF_PATH"))
    if found:
        return found
    for command in ("verapdf", "verapdf.bat", "verapdf.exe"):
        found = _valid_verapdf_launcher(shutil.which(command))
        if found:
            return found
    tool_root = _pdf_a11y_tool_cache_dir()
    for candidate in (
        tool_root / "tools" / "verapdf" / "verapdf.bat",
        tool_root / "tools" / "verapdf" / "verapdf",
        Path.cwd() / "tools" / "verapdf" / "verapdf.bat",
        Path.cwd() / "tools" / "verapdf" / "verapdf",
        Path.home() / "verapdf" / "verapdf.bat",
        Path.home() / "verapdf" / "verapdf",
    ):
        found = _valid_verapdf_launcher(candidate)
        if found:
            return found
    for root in search_roots:
        root = Path(root)
        if root.exists():
            for pattern in ("verapdf.bat", "verapdf"):
                try:
                    for candidate in root.rglob(pattern):
                        found = _valid_verapdf_launcher(candidate)
                        if found:
                            return found
                except (OSError, PermissionError):
                    continue
    return None


def ensure_verapdf():
    """Find veraPDF or install it with pdf_a11y's official installer."""
    found = _find_verapdf_launcher()
    if found:
        print("Using veraPDF:", found)
        return found
    if not AUTO_INSTALL_VERAPDF:
        raise FileNotFoundError("veraPDF not found. Set VERAPDF_PATH or AUTO_INSTALL_VERAPDF = True in run(...) options.")

    install_root = _pdf_a11y_tool_cache_dir()
    script_dir = install_root / "scripts"
    script_dir.mkdir(parents=True, exist_ok=True)
    if os.name == "nt":
        script_path, script_url = script_dir / "install-verapdf.ps1", VERAPDF_INSTALLER_PS_URL
        shell = shutil.which("powershell.exe") or shutil.which("powershell")
        if shell is None:
            raise RuntimeError("Windows PowerShell was not found; install veraPDF manually.")
        command = [shell, "-NoProfile", "-ExecutionPolicy", "Bypass", "-File", str(script_path)]
    else:
        script_path, script_url = script_dir / "install-verapdf.sh", VERAPDF_INSTALLER_SH_URL
        shell = shutil.which("bash")
        if shell is None:
            raise RuntimeError("bash was not found; install veraPDF manually.")
        command = [shell, str(script_path)]

    print("veraPDF was not found. Downloading pdf_a11y's official installer script...")
    try:
        with urlopen(Request(script_url, headers={"User-Agent": "PDF-Remediation-Notebook"}), timeout=45) as response:
            script_path.write_bytes(response.read())
    except Exception as exc:
        raise RuntimeError(f"Could not download the veraPDF installer; install manually and set VERAPDF_PATH. {exc}") from exc

    print("Installing veraPDF into:", install_root)
    result = subprocess.run(command, cwd=str(install_root), capture_output=True, text=True, check=False)
    if result.stdout.strip():
        print(result.stdout[-5000:])
    if result.stderr.strip():
        print(result.stderr[-5000:])
    found = _find_verapdf_launcher(search_roots=(install_root,))
    if found:
        print("veraPDF installation detected:", found)
        return found
    raise RuntimeError(f"veraPDF installer produced no launcher (exit {result.returncode}). "
                       f"Check {install_root}, or install manually and set VERAPDF_PATH.")


def _source_metadata_for_tagging_config(source_pdf):
    """Read source metadata, but reject fields that conflict with visible page text.

    Some third-party tagging configs and source PDFs carry stale metadata from an
    unrelated sample. Never propagate a subject/keyword/title merely because it is
    present in /Info. The visible first two pages are used as a conservative check.
    """
    profile = {"title": None, "author": None, "subject": None, "keywords": [], "language": None,
               "warnings": [], "metadata_relevance": {}}
    if source_pdf is None:
        return profile
    source_pdf = Path(source_pdf).expanduser().resolve()
    metadata = {}
    visible_text = ""
    try:
        with pymupdf.open(str(source_pdf)) as doc:
            metadata = doc.metadata or {}
            visible_text = "\n".join((doc[i].get_text("text") or "") for i in range(min(2, len(doc))))
            for field in ("author",):
                value = metadata.get(field)
                profile[field] = str(value).strip() if value and str(value).strip() else None
    except Exception as exc:
        profile["warnings"].append(f"Could not read source Info/text metadata: {type(exc).__name__}: {exc}")

    def relevant(value, threshold=0.34):
        raw = str(value or "").strip()
        if not raw or not visible_text.strip():
            return False, 0.0
        tokens = [t for t in re.findall(r"[a-z]{3,}", raw.casefold())
                  if t not in {"the", "and", "for", "from", "with", "that", "this", "guide", "document", "services"}]
        if not tokens:
            return False, 0.0
        body = set(re.findall(r"[a-z]{3,}", visible_text.casefold()))
        overlap = sum(1 for token in set(tokens) if token in body) / max(1, len(set(tokens)))
        # Prevent semantically opposite subject labels from passing on generic overlap.
        body_lower = visible_text.casefold()
        raw_lower = raw.casefold()
        conflicts = (("wastewater" in raw_lower and "potable water" in body_lower and "wastewater" not in body_lower)
                     or ("potable water" in raw_lower and "wastewater" in body_lower and "potable water" not in body_lower))
        return bool(overlap >= threshold and not conflicts), overlap

    raw_title = metadata.get("title")
    ok, score = relevant(raw_title, threshold=0.34)
    profile["metadata_relevance"]["title"] = {"accepted": ok, "overlap": round(score, 3)}
    if ok:
        profile["title"] = str(raw_title).strip()
    else:
        # Use the source filename as neutral metadata rather than a stale Info title.
        profile["title"] = source_pdf.stem.replace("_", " ").replace("-", " ").strip()
        if raw_title:
            profile["warnings"].append("Source Info title did not match visible first-page content; replaced with filename-derived title.")

    raw_subject = metadata.get("subject")
    ok, score = relevant(raw_subject, threshold=0.5)
    profile["metadata_relevance"]["subject"] = {"accepted": ok, "overlap": round(score, 3)}
    profile["subject"] = str(raw_subject).strip() if ok else None
    if raw_subject and not ok:
        profile["warnings"].append("Source Info subject did not match visible content; removed to prevent metadata contamination.")

    raw_keywords = metadata.get("keywords")
    if isinstance(raw_keywords, (list, tuple)):
        candidates = [str(v).strip() for v in raw_keywords if str(v).strip()]
    elif raw_keywords and str(raw_keywords).strip():
        candidates = [v.strip() for v in re.split(r"[,;]", str(raw_keywords)) if v.strip()]
    else:
        candidates = []
    kept = []
    for item in candidates:
        ok, score = relevant(item, threshold=0.5)
        profile["metadata_relevance"].setdefault("keywords", []).append(
            {"value": item, "accepted": ok, "overlap": round(score, 3)})
        if ok:
            kept.append(item)
    profile["keywords"] = kept
    if candidates and len(kept) != len(candidates):
        profile["warnings"].append("Unrelated source Info keywords were removed.")

    try:
        with pikepdf.Pdf.open(source_pdf) as pdf:
            raw_language = pdf.Root.get("/Lang")
            if raw_language is not None and str(raw_language).strip():
                profile["language"] = str(raw_language).strip()
    except Exception as exc:
        profile["warnings"].append(f"Could not read source catalog language: {type(exc).__name__}: {exc}")
    return profile


def _effective_image_strategy():
    """Honor the master switch even when a user left IMAGE_STRATEGY set to vlm."""
    requested = str(IMAGE_STRATEGY or "prompt").strip().lower()
    if not bool(AUTO_GENERATE_IMAGE_ALT_TEXT):
        return "prompt"
    return requested


def prepare_pdf_a11y_config(run_dir, engine_override=None, source_pdf=None, hybrid_override=None, hybrid_url_override=None):
    """Write a per-PDF runtime config with safe metadata and non-destructive defaults."""
    config_source = locate_or_download_pdf_a11y_config(run_dir)
    config_data = yaml.safe_load(config_source.read_text(encoding="utf-8"))
    if not isinstance(config_data, dict):
        raise ValueError(f"Invalid pdf_a11y YAML configuration: {config_source}")
    selected_engine = str(engine_override or TAGGING_ENGINE).strip().lower()
    supported = {"opendataloader", "adobe", "pdfix", "heuristic", "skip"}
    if selected_engine not in supported:
        raise ValueError(f"Unsupported tagging engine {selected_engine!r}. Choose one of: {', '.join(sorted(supported))}.")

    tagging_cfg = config_data.setdefault("tagging", {})
    tagging_cfg["engine"] = selected_engine
    # Shared MCID-bearing Forms can contain real repeated content. The engine's own
    # Form XObject pass and residue audit are safer than blanket demotion by the vendor config.
    tagging_cfg["demote_shared_mcid_xobjects"] = bool(DEMOTE_SHARED_MCID_XOBJECTS)

    od_cfg = tagging_cfg.setdefault("opendataloader", {})
    hybrid_backend = str(hybrid_override if hybrid_override is not None else OPENDATALOADER_HYBRID or "off").strip().lower()
    if hybrid_backend in ("", "none", "false"):
        hybrid_backend = "off"
    if hybrid_backend not in ("off", "docling-fast"):
        raise ValueError(f"Unsupported OpenDataLoader hybrid backend: {hybrid_backend!r}")
    # Do not emit the legacy `use_hybrid` key when hybrid is off. pdf-a11y
    # 2.10.0 forwards unknown OpenDataLoader config keys into convert(), where
    # `use_hybrid` raises TypeError even for False. Only emit it for an
    # explicitly requested hybrid backend.
    if hybrid_backend == "off":
        od_cfg.pop("use_hybrid", None)
    else:
        od_cfg["use_hybrid"] = hybrid_backend
    od_cfg["hybrid_mode"] = str(OPENDATALOADER_HYBRID_MODE or "auto").strip().lower()
    selected_hybrid_url = hybrid_url_override or OPENDATALOADER_HYBRID_URL
    if hybrid_backend != "off" and selected_hybrid_url:
        od_cfg["hybrid_url"] = str(selected_hybrid_url)
    elif hybrid_backend == "off":
        od_cfg.pop("hybrid_url", None)
    od_cfg.pop("hybrid_fallback", None)  # pdf_a11y config does not expose this convert kwarg

    effective_image_strategy = _effective_image_strategy()
    config_data.setdefault("images", {})["strategy"] = effective_image_strategy

    # The upstream sample config contains defaults written for one sample document
    # (subject, keywords, language, colour remappings, and PDF/UA declaration). Those
    # values must not be silently applied to an unrelated source PDF.
    doc_cfg = config_data.setdefault("document", {})
    source_profile = _source_metadata_for_tagging_config(source_pdf) if PRESERVE_SOURCE_DOCUMENT_METADATA else {}
    if source_profile:
        title = source_profile.get("title")
        if not title and source_pdf is not None:
            title = Path(source_pdf).stem
        doc_cfg["title"] = title
        doc_cfg["author"] = source_profile.get("author")
        doc_cfg["subject"] = source_profile.get("subject")
        doc_cfg["keywords"] = source_profile.get("keywords") or []
        doc_cfg["primary_language"] = (source_profile.get("language") or DEFAULT_DOCUMENT_LANGUAGE
                                        or doc_cfg.get("primary_language") or "en")
    else:
        # Still neutralize the packaged example-specific metadata in batch mode.
        doc_cfg["subject"] = None
        doc_cfg["keywords"] = []
        if DEFAULT_DOCUMENT_LANGUAGE is not None:
            doc_cfg["primary_language"] = DEFAULT_DOCUMENT_LANGUAGE
    doc_cfg["declare_pdf_ua"] = bool(DECLARE_PDF_UA_IN_METADATA)
    doc_cfg["display_doc_title"] = True

    contrast_cfg = config_data.setdefault("contrast", {})
    contrast_cfg["apply_remapping"] = bool(ENABLE_CONFIG_COLOR_REMAP)

    config_data.setdefault("validation", {})["verapdf_path"] = str(ensure_verapdf())
    source_token = Path(source_pdf).stem if source_pdf is not None else "shared"
    safe_token = re.sub(r"[^A-Za-z0-9_.-]+", "_", source_token)[:80] or "document"
    runtime_config = run_dir / f"remediation_config_{selected_engine}_{safe_token}.yaml"
    runtime_config.write_text(yaml.safe_dump(config_data, sort_keys=False, allow_unicode=True), encoding="utf-8")
    print("Config source:", config_source)
    print("Runtime config:", runtime_config)
    print("Tagging engine:", selected_engine, "| Image strategy:", effective_image_strategy,
          "| requested:", IMAGE_STRATEGY, "| automatic alt enabled:", AUTO_GENERATE_IMAGE_ALT_TEXT)
    if source_profile:
        print("Source metadata applied:", {k: source_profile.get(k) for k in ("title", "author", "subject", "keywords", "language")})
        for warning in source_profile.get("warnings", []):
            print("  METADATA WARNING:", warning)
    print("Config safeguards: colour remapping", ENABLE_CONFIG_COLOR_REMAP,
          "| shared MCID Form demotion", DEMOTE_SHARED_MCID_XOBJECTS,
          "| PDF/UA declaration", DECLARE_PDF_UA_IN_METADATA,
          "| OpenDataLoader hybrid", hybrid_backend,
          "| hybrid mode", od_cfg.get("hybrid_mode", "auto"))
    return runtime_config

# =============================================================================
# ORIGINAL CELL 3c
# =============================================================================
# =============================================================================
# CELL 3c — TAG AUDIT, TAG STRIP, EMPTY-CONTAINER CLEANUP, INTEGRITY
# =============================================================================

def inspect_pdf_tag_content(pdf_path):
    """Count StructElems, MCIDs, OBJRs, ParentTree entries and extractable text.

    A StructElem with /ActualText but an empty /K is not connected to page text.
    """
    metrics = {
        "pdf": str(Path(pdf_path).resolve()), "has_struct_tree": False, "struct_elements": 0,
        "mcid_references": 0, "mcr_dictionaries": 0, "objr_references": 0,
        "elements_with_actualtext": 0, "empty_struct_elements": 0, "parenttree_number_entries": 0,
        "extractable_text_characters": 0, "page_count": 0, "role_counts": {},
        "has_text_content_associations": False, "has_any_content_associations": False,
        "has_usable_tag_tree": False, "errors": [],
    }
    try:
        with pymupdf.open(str(Path(pdf_path).resolve())) as text_doc:
            metrics["page_count"] = len(text_doc)
            metrics["extractable_text_characters"] = sum(len(p.get_text("text") or "") for p in text_doc)
    except Exception as exc:
        metrics["errors"].append(f"Text-extraction audit: {type(exc).__name__}: {exc}")

    try:
        with pikepdf.Pdf.open(Path(pdf_path).resolve()) as pdf:
            struct_root = pdf.Root.get("/StructTreeRoot")
            if not _is_pdf_dictionary(struct_root):
                return metrics
            metrics["has_struct_tree"] = True
            seen_struct, seen_objects = set(), set()
            role_counts = Counter()

            def identity(obj):
                try:
                    objgen = tuple(obj.objgen)
                    if objgen != (0, 0):
                        return ("indirect",) + objgen
                except Exception:
                    pass
                return object()

            def walk_k(item):
                if item is None:
                    return False
                if isinstance(item, pikepdf.Array):
                    found = False
                    for child in item:
                        found = walk_k(child) or found
                    return found
                if _is_mcid_int(item):
                    metrics["mcid_references"] += 1
                    return True
                if not _is_pdf_dictionary(item):
                    return False
                item_id = identity(item)
                item_type = str(item.get("/Type", ""))
                if item_type == "/MCR" or item.get("/MCID") is not None:
                    if item_id not in seen_objects:
                        seen_objects.add(item_id)
                        metrics["mcr_dictionaries"] += 1
                    return item.get("/MCID") is not None
                if item_type == "/OBJR":
                    if item_id not in seen_objects:
                        seen_objects.add(item_id)
                        metrics["objr_references"] += 1
                    return item.get("/Obj") is not None
                if item.get("/S") is not None or item_type == "/StructElem":
                    if item_id in seen_struct:
                        return False
                    seen_struct.add(item_id)
                    metrics["struct_elements"] += 1
                    raw_role = str(item.get("/S", "")).lstrip("/")
                    if raw_role:
                        role_counts[raw_role] += 1
                    if item.get("/ActualText") is not None:
                        metrics["elements_with_actualtext"] += 1
                    has_content = walk_k(item.get("/K"))
                    if not has_content:
                        metrics["empty_struct_elements"] += 1
                    return has_content
                return False

            walk_k(struct_root.get("/K"))
            metrics["role_counts"] = dict(sorted(role_counts.items(), key=lambda kv: kv[0].casefold()))
            for value in _link_flatten_parent_tree(struct_root.get("/ParentTree")).values():
                metrics["parenttree_number_entries"] += 1
            has_pt = metrics["parenttree_number_entries"] > 0
            metrics["has_text_content_associations"] = (
                metrics["struct_elements"] > 0
                and (metrics["mcid_references"] + metrics["mcr_dictionaries"]) > 0 and has_pt)
            metrics["has_any_content_associations"] = (
                metrics["has_text_content_associations"] or (metrics["objr_references"] > 0 and has_pt))
        if metrics["extractable_text_characters"] > 0:
            metrics["has_usable_tag_tree"] = metrics["has_text_content_associations"]
        else:
            metrics["has_usable_tag_tree"] = metrics["has_any_content_associations"]
    except Exception as exc:
        metrics["errors"].append(f"{type(exc).__name__}: {exc}")
    return metrics


def _count_visual_table_candidates(pdf_path):
    """Count visible tables using PyMuPDF geometry, then pdfplumber as fallback.

    PyMuPDF's TableFinder detects the ruled grids in the MassHealth FAQ sample;
    pdfplumber may return no candidates for those same vector rules. The same
    PyMuPDF detector is also used by Tier-1 table creation, so preserve decisions
    and remediation decisions use a consistent visual signal.
    """
    count = 0
    pages = []
    warnings_out = []
    pymupdf_available = False
    try:
        with pymupdf.open(str(Path(pdf_path).resolve())) as document:
            pymupdf_available = True
            for page_index in range(document.page_count):
                try:
                    finder = document.load_page(page_index).find_tables()
                    found = list(getattr(finder, "tables", []) or [])
                    if found:
                        count += len(found)
                        pages.append({"page": page_index + 1, "tables": len(found), "detector": "pymupdf"})
                except Exception as exc:
                    warnings_out.append({"page": page_index + 1,
                                         "error": f"PyMuPDF table scan: {type(exc).__name__}: {exc}"})
    except Exception as exc:
        warnings_out.append({"error": f"PyMuPDF table scan unavailable: {type(exc).__name__}: {exc}"})

    if count or pymupdf_available:
        return {"count": count, "pages": pages, "warnings": warnings_out,
                "detector": "pymupdf"}

    # Compatibility fallback for older PyMuPDF builds without find_tables().
    try:
        with pdfplumber.open(str(Path(pdf_path).resolve())) as document:
            for page_index, page in enumerate(document.pages):
                try:
                    finder = page.find_tables()
                    found = getattr(finder, "tables", None)
                    if found is None:
                        found = finder if isinstance(finder, (list, tuple)) else []
                    found = list(found or [])
                except Exception as exc:
                    warnings_out.append({"page": page_index + 1,
                                         "error": f"pdfplumber table scan: {type(exc).__name__}: {exc}"})
                    continue
                if found:
                    count += len(found)
                    pages.append({"page": page_index + 1, "tables": len(found), "detector": "pdfplumber"})
    except Exception as exc:
        warnings_out.append({"error": f"pdfplumber table scan unavailable: {type(exc).__name__}: {exc}"})
    return {"count": count, "pages": pages, "warnings": warnings_out,
            "detector": "pdfplumber_fallback"}


def _count_link_annotations(pdf_path):
    """Count real link annotations (URI and internal destinations) independently of tags."""
    count = 0
    pages = []
    warnings_out = []
    try:
        with pymupdf.open(str(Path(pdf_path).resolve())) as doc:
            for page_index, page in enumerate(doc):
                try:
                    found = page.get_links() or []
                    if found:
                        count += len(found)
                        pages.append({"page": page_index + 1, "links": len(found)})
                except Exception as exc:
                    warnings_out.append({"page": page_index + 1,
                                         "error": f"{type(exc).__name__}: {exc}"})
    except Exception as exc:
        warnings_out.append({"error": f"{type(exc).__name__}: {exc}"})
    return {"count": count, "pages": pages, "warnings": warnings_out}


def assess_existing_tag_quality(pdf_path, metrics=None):
    """Decide whether source tags are worth preserving before destructive retagging.

    A mere StructTreeRoot is not enough: this checks tagged text associations,
    a Document node, usable table/list semantics, and compares table tags with an
    independent visual table scan. It errs toward retagging only when strong
    structural evidence is missing; ambiguous cases are surfaced in the report.
    """
    metrics = metrics or inspect_pdf_tag_content(pdf_path)
    roles = {str(k).lstrip("/"): int(v or 0) for k, v in (metrics.get("role_counts") or {}).items()}
    visual_tables = _count_visual_table_candidates(pdf_path)
    link_annotations = _count_link_annotations(pdf_path)
    reasons = []
    warnings_out = list(visual_tables.get("warnings") or []) + list(link_annotations.get("warnings") or [])
    usable = bool(metrics.get("has_usable_tag_tree") and metrics.get("has_text_content_associations"))
    if not metrics.get("has_struct_tree"):
        reasons.append("source_has_no_structure_tree")
    if not metrics.get("has_text_content_associations"):
        reasons.append("source_has_no_verified_text_associations_or_parent_tree")
    if roles.get("Document", 0) < 1:
        reasons.append("source_has_no_Document_structure_element")
    if sum(roles.get(role, 0) for role in ("P", "H", "H1", "H2", "H3", "H4", "H5", "H6")) < 1:
        reasons.append("source_has_no_paragraph_or_heading_semantics")

    tagged_tables = roles.get("Table", 0)
    table_rows = roles.get("TR", 0)
    table_headers = roles.get("TH", 0)
    table_data = roles.get("TD", 0)
    if visual_tables.get("count", 0) > 0 and tagged_tables == 0:
        reasons.append("visual_tables_detected_but_no_Table_structure_tags")
    elif tagged_tables > 0 and (table_rows == 0 or table_headers == 0 or table_data == 0):
        reasons.append("tagged_tables_lack_rows_or_header_or_data_cells")
    elif visual_tables.get("count", 0) > 0 and tagged_tables < max(1, int(visual_tables["count"] * 0.5)):
        reasons.append("tagged_table_count_is_low_relative_to_visual_table_count")

    list_count = roles.get("L", 0)
    if list_count and (roles.get("LI", 0) < 1 or roles.get("LBody", 0) < 1):
        reasons.append("list_structure_is_incomplete")

    tagged_links = roles.get("Link", 0)
    if link_annotations.get("count", 0) > 0 and tagged_links == 0:
        reasons.append("link_annotations_detected_but_no_Link_structure_tags")
    elif link_annotations.get("count", 0) > 0 and tagged_links < max(1, int(link_annotations["count"] * 0.5)):
        reasons.append("Link_structure_count_is_low_relative_to_link_annotations")

    # A PDF can be legitimately paragraph-only; semantic feature absence is only
    # a rejection signal when independent visual structures prove it should exist.
    accepted = usable and not reasons
    if visual_tables.get("warnings"):
        warnings_out.append({"note": "Visual table scan was incomplete; preserve decision used remaining structural evidence."})
    return {
        "preserve_existing_tags": bool(accepted),
        "decision": "preserve" if accepted else "retag",
        "reasons": reasons,
        "warnings": warnings_out,
        "metrics": metrics,
        "visual_tables": visual_tables,
        "link_annotations": link_annotations,
        "semantic_counts": {
            "Document": roles.get("Document", 0), "P": roles.get("P", 0),
            "headings": sum(roles.get(f"H{i}", 0) for i in range(1, 7)) + roles.get("H", 0),
            "Table": tagged_tables, "TR": table_rows, "TH": table_headers, "TD": table_data,
            "L": list_count, "LI": roles.get("LI", 0), "LBody": roles.get("LBody", 0),
            "Figure": roles.get("Figure", 0), "Link": roles.get("Link", 0),
        },
    }


def _semantic_tag_quality_key(assessment):
    """Rank tag trees by real semantic coverage, not raw StructElem/MCID volume."""
    assessment = assessment or {}
    counts = assessment.get("semantic_counts") or {}
    visual_tables = int((assessment.get("visual_tables") or {}).get("count", 0) or 0)
    link_annotations = int((assessment.get("link_annotations") or {}).get("count", 0) or 0)
    tables = int(counts.get("Table", 0) or 0)
    rows = int(counts.get("TR", 0) or 0)
    headers = int(counts.get("TH", 0) or 0)
    data_cells = int(counts.get("TD", 0) or 0)
    links = int(counts.get("Link", 0) or 0)
    list_count = int(counts.get("L", 0) or 0)
    list_complete = (not list_count) or (int(counts.get("LI", 0) or 0) > 0 and
                                         int(counts.get("LBody", 0) or 0) > 0)
    table_complete = (not visual_tables) or (tables > 0 and rows > 0 and headers > 0 and data_cells > 0)
    links_complete = (not link_annotations) or links > 0
    semantic_element_count = sum(int(counts.get(k, 0) or 0) for k in
                                 ("Table", "TR", "TH", "TD", "Link", "L", "LI", "LBody",
                                  "H1", "H2", "H3", "H4", "H5", "H6", "Figure"))
    metrics = assessment.get("metrics") or {}
    return (
        1 if metrics.get("has_usable_tag_tree") else 0,
        1 if table_complete else 0,
        1 if links_complete else 0,
        1 if list_complete else 0,
        -len(assessment.get("reasons") or []),
        semantic_element_count,
        int(metrics.get("mcid_references", 0) or 0) + int(metrics.get("mcr_dictionaries", 0) or 0),
    )


def _hybrid_server_reachable(host="127.0.0.1", port=5002, timeout=0.5):
    import socket
    try:
        with socket.create_connection((host, int(port)), timeout=float(timeout)):
            return True
    except OSError:
        return False


def _start_opendataloader_hybrid_server(run_dir, port=5002, startup_timeout=300):
    """Start the documented OpenDataLoader hybrid CLI, or reuse a server on port."""
    run_dir = Path(run_dir).expanduser().resolve()
    run_dir.mkdir(parents=True, exist_ok=True)
    url = f"http://127.0.0.1:{int(port)}"
    if _hybrid_server_reachable(port=port):
        return None, url, None, "reused_existing_server"
    executable = shutil.which("opendataloader-pdf-hybrid")
    if not executable:
        raise FileNotFoundError(
            "opendataloader-pdf-hybrid CLI not found. Install the optional hybrid extra: "
            'pip install -U "opendataloader-pdf[hybrid]"'
        )
    log_path = run_dir / "opendataloader_hybrid_server.log"
    log_handle = log_path.open("a", encoding="utf-8", errors="replace")
    creationflags = getattr(subprocess, "CREATE_NO_WINDOW", 0) if os.name == "nt" else 0
    process = subprocess.Popen(
        [executable, "--port", str(int(port))], cwd=str(run_dir),
        stdout=log_handle, stderr=subprocess.STDOUT, creationflags=creationflags,
    )
    deadline = time.time() + float(startup_timeout)
    while time.time() < deadline:
        if process.poll() is not None:
            log_handle.flush()
            tail = log_path.read_text(encoding="utf-8", errors="replace")[-4000:]
            process = None
            log_handle.close()
            raise RuntimeError(f"OpenDataLoader hybrid server exited before becoming ready. Log: {tail}")
        if _hybrid_server_reachable(port=port):
            return process, url, log_handle, "started_by_engine"
        time.sleep(1.0)
    try:
        process.terminate()
        process.wait(timeout=10)
    except Exception:
        try:
            process.kill()
        except Exception:
            pass
    log_handle.flush()
    tail = log_path.read_text(encoding="utf-8", errors="replace")[-4000:]
    log_handle.close()
    raise TimeoutError(f"OpenDataLoader hybrid server did not start within {startup_timeout}s. Log: {tail}")


def _stop_opendataloader_hybrid_server(process, log_handle=None):
    """Stop only a server process started by this run; never kill a reused service."""
    if process is not None:
        try:
            process.terminate()
            process.wait(timeout=15)
        except Exception:
            try:
                process.kill()
                process.wait(timeout=5)
            except Exception:
                pass
    if log_handle is not None:
        try:
            log_handle.close()
        except Exception:
            pass


_STANDARD_ROLES = {
    "Document", "Part", "Div", "P", "H", "H1", "H2", "H3", "H4", "H5", "H6", "BlockQuote",
    "Caption", "TOC", "TOCI", "Index", "NonStruct", "Private", "Span", "Quote", "Note", "Reference",
    "BibEntry", "Code", "Figure", "Formula", "Form", "Link", "Annot", "Ruby", "Warichu", "WT", "Lbl",
    "LBody", "L", "LI", "Table", "TR", "TH", "TD",
}


def normalize_custom_semantic_tags(pdf_path, reports_dir, role_map=None):
    """Rename custom StructElem /S roles to standard roles (CUSTOM_SEMANTIC_TAG_MAP)."""
    pdf_path = Path(pdf_path).resolve()
    reports_dir = Path(reports_dir).resolve()
    reports_dir.mkdir(parents=True, exist_ok=True)
    normalized_map = {}
    for old_role, new_role in (role_map or {}).items():
        old_role, new_role = str(old_role).strip().lstrip("/"), str(new_role).strip().lstrip("/")
        if not old_role or not new_role:
            continue
        if new_role in {"Art", "Sect"}:
            raise ValueError(f"Forbidden structure role: {new_role}. Use Div for generic containers.")
        if new_role not in _STANDARD_ROLES:
            raise ValueError(f"Unsupported standard structure role: {new_role}")
        normalized_map[old_role] = new_role

    report = {"pdf": str(pdf_path), "status": "started", "structure_elements_seen": 0,
              "normalized_elements": {}, "content_structure_preserved": False,
              "before": {}, "after": {}, "warnings": []}
    report_path = reports_dir / f"{pdf_path.stem}_semantic_tag_normalization_report.json"
    if not normalized_map:
        report["status"] = "skipped_no_role_mapping"
        report_path.write_text(json.dumps(report, indent=2), encoding="utf-8")
        return report

    temp_pdf = pdf_path.with_name(pdf_path.stem + "_semantic_normalization_tmp.pdf")
    try:
        before = inspect_pdf_tag_content(pdf_path)
        report["before"] = before
        with pikepdf.Pdf.open(pdf_path) as pdf:
            struct_root = pdf.Root.get("/StructTreeRoot")
            if not _is_pdf_dictionary(struct_root):
                report["status"] = "skipped_no_structure_tree"
            else:
                seen, changed = set(), Counter()

                def walk(item):
                    if not _note_is_struct_elem(item):
                        return
                    key = _note_obj_key(item)
                    if key in seen:
                        return
                    seen.add(key)
                    report["structure_elements_seen"] += 1
                    old_name = str(item.get("/S", "")).lstrip("/")
                    if old_name in normalized_map:
                        item["/S"] = pikepdf.Name("/" + normalized_map[old_name])
                        changed[(old_name, normalized_map[old_name])] += 1
                    for child in _note_k_items(item.get("/K")):
                        walk(child)

                for child in _note_k_items(struct_root.get("/K")):
                    walk(child)
                report["normalized_elements"] = {old: {"standard_role": new, "count": count}
                                                 for (old, new), count in sorted(changed.items())}
                if changed:
                    pdf.save(temp_pdf)
        if temp_pdf.exists():
            after = inspect_pdf_tag_content(temp_pdf)
            report["after"] = after
            keys = ("struct_elements", "mcid_references", "mcr_dictionaries", "objr_references",
                    "parenttree_number_entries", "extractable_text_characters")
            differences = {k: {"before": before.get(k), "after": after.get(k)} for k in keys if before.get(k) != after.get(k)}
            if after.get("errors") or differences:
                temp_pdf.unlink(missing_ok=True)
                raise RuntimeError(f"Preservation check failed: {differences or after.get('errors')}")
            _replace_file_with_retry(temp_pdf, pdf_path)
        report["content_structure_preserved"] = True
        if report["status"] == "started":
            report["status"] = "completed"
    except Exception as exc:
        temp_pdf.unlink(missing_ok=True)
        report["status"] = "failed"
        report["error"] = f"{type(exc).__name__}: {exc}"
    report["report_json"] = str(report_path)
    report_path.write_text(json.dumps(report, indent=2, default=str), encoding="utf-8")
    return report


def _all_content_streams(pdf):
    """Yield (page_or_stream, resources) for pages, Forms, tiling patterns and annotation appearances."""
    seen = set()

    def visit(stream, inherited):
        key = tuple(stream.objgen)
        if key != (0, 0):
            if key in seen:
                return
            seen.add(key)
        own = stream.get("/Resources")
        resources = own if _is_pdf_dictionary(own) else inherited
        yield stream, resources
        yield from nested(resources)

    def nested(resources):
        if not _is_pdf_dictionary(resources):
            return
        xobjects = resources.get("/XObject")
        if _is_pdf_dictionary(xobjects):
            for _, xobject in xobjects.items():
                if isinstance(xobject, pikepdf.Stream) and str(xobject.get("/Subtype", "")) == "/Form":
                    yield from visit(xobject, resources)
        patterns = resources.get("/Pattern")
        if _is_pdf_dictionary(patterns):
            for _, pattern in patterns.items():
                if isinstance(pattern, pikepdf.Stream):
                    yield from visit(pattern, resources)

    for page in pdf.pages:
        resources = _page_resources(page)
        yield page, resources
        yield from nested(resources)
        annots = page.obj.get("/Annots")
        if not isinstance(annots, pikepdf.Array):
            continue
        for annot in annots:
            if not _is_pdf_dictionary(annot):
                continue
            appearance = annot.get("/AP")
            if not _is_pdf_dictionary(appearance):
                continue
            for _, state in appearance.items():
                if isinstance(state, pikepdf.Stream):
                    yield from visit(state, None)
                elif _is_pdf_dictionary(state):
                    for _, sub in state.items():
                        if isinstance(sub, pikepdf.Stream):
                            yield from visit(sub, None)


def _write_content(pdf, stream, instructions):
    data = pikepdf.unparse_content_stream(instructions)
    if isinstance(stream, pikepdf.Page):
        stream.obj["/Contents"] = pdf.make_stream(data)
    else:
        stream.write(data)


def _mcids_in(stream, resources):
    found = []
    for instruction in pikepdf.parse_content_stream(stream):
        operands, operator = _instruction_parts(instruction)
        if operands is None or str(operator) != "BDC":
            continue
        props = _bdc_properties(operands, resources)
        if props is not None and props.get("/MCID") is not None:
            try:
                found.append(int(props["/MCID"]))
            except Exception:
                pass
    return found


def strip_existing_tags(pdf_path):
    """Remove the old structure tree and its marked content so tagging starts fresh.

    /Artifact and /OC markers are kept. Old marked content that carried
    /ActualText becomes a plain /Span with that ActualText (MCID dropped).
    """
    with pikepdf.Pdf.open(pdf_path, allow_overwriting_input=True) as pdf:
        for stream, resources in list(_all_content_streams(pdf)):
            kept, stack = [], []
            for instruction in pikepdf.parse_content_stream(stream):
                operands, operator_obj = _instruction_parts(instruction)
                if operands is None:
                    kept.append(instruction)
                    continue
                operator = str(operator_obj)
                if operator in ("BMC", "BDC"):
                    tag = str(operands[0]) if operands else ""
                    prop = _bdc_properties(operands, resources) if operator == "BDC" else None
                    keep = tag in ("/Artifact", "/OC")
                    if not keep and prop is not None and prop.get("/ActualText") is not None:
                        instruction = pikepdf.ContentStreamInstruction(
                            [pikepdf.Name("/Span"), pikepdf.Dictionary(ActualText=prop["/ActualText"])],
                            pikepdf.Operator("BDC"))
                        keep = True
                    stack.append(keep)
                    if not keep:
                        continue
                elif operator == "EMC":
                    if stack and not stack.pop():
                        continue
                kept.append(instruction)
            _write_content(pdf, stream, kept)
        for obj in pdf.objects:
            if isinstance(obj, (pikepdf.Dictionary, pikepdf.Stream)):
                for key in ("/StructParent", "/StructParents"):
                    if key in obj:
                        del obj[key]
        for key in ("/StructTreeRoot", "/MarkInfo"):
            if key in pdf.Root:
                del pdf.Root[key]
        pdf.save(pdf_path)


def verify_untagged(pdf_path):
    """Raise if any old structure association survived stripping."""
    with pikepdf.Pdf.open(pdf_path) as pdf:
        left = []
        if "/StructTreeRoot" in pdf.Root:
            left.append("StructTreeRoot")
        for stream, resources in _all_content_streams(pdf):
            if _mcids_in(stream, resources):
                left.append("MCID in a content stream")
        for obj in pdf.objects:
            if isinstance(obj, (pikepdf.Dictionary, pikepdf.Stream)):
                if "/StructParent" in obj or "/StructParents" in obj:
                    left.append("StructParent key")
        if left:
            raise RuntimeError(f"Old tagging was not fully removed: {Counter(left)}")


# ---------- empty-container detection ----------
_PAINT_OPERATORS = {"S", "s", "f", "F", "f*", "B", "B*", "b", "b*", "sh", "Do"}


def _nonempty_pdf_string(value):
    return len(bytes(value)) > 0 if isinstance(value, pikepdf.String) else True


def _paints(operands, operator):
    if operator in ("Tj", "'"):
        return bool(operands) and _nonempty_pdf_string(operands[-1])
    if operator == '"':
        return len(operands) >= 3 and _nonempty_pdf_string(operands[2])
    if operator == "TJ":
        if not operands or not isinstance(operands[0], pikepdf.Array):
            return True
        return any(_nonempty_pdf_string(x) for x in operands[0] if isinstance(x, pikepdf.String))
    return operator in _PAINT_OPERATORS


def _find_empty_marked_content(instructions, resources, keep_actualtext=True):
    """Return (indices of BMC/BDC/EMC to drop, removed entries, unbalanced EMC count)."""
    stack, drop, removed, unbalanced = [], set(), [], 0
    for index, instruction in enumerate(instructions):
        operands, operator_obj = _instruction_parts(instruction)
        if operands is None:  # inline image
            if stack:
                stack[-1]["content"] = True
            continue
        operator = str(operator_obj)
        if operator in ("BMC", "BDC"):
            props = _bdc_properties(operands, resources) if operator == "BDC" else None
            mcid, has_actualtext = None, False
            if props is not None:
                try:
                    mcid = int(props["/MCID"]) if props.get("/MCID") is not None else None
                except Exception:
                    mcid = None
                actual = props.get("/ActualText")
                has_actualtext = isinstance(actual, pikepdf.String) and len(bytes(actual)) > 0
            stack.append({"index": index, "content": False, "mcid": mcid,
                          "actualtext": has_actualtext, "tag": str(operands[0]) if operands else ""})
        elif operator == "EMC":
            if not stack:
                unbalanced += 1
                continue
            entry = stack.pop()
            if entry["content"] or (keep_actualtext and entry["actualtext"]):
                if stack:
                    stack[-1]["content"] = True
            else:
                drop.update((entry["index"], index))
                removed.append(entry)
        elif stack and _paints(operands, operator):
            stack[-1]["content"] = True
    return drop, removed, unbalanced


def _detach_removed_mcids(struct_root, removed_keys, owner_objects):
    """Remove K references to deleted MCIDs and null their ParentTree slots."""
    detached, cleared, seen = 0, 0, set()

    def walk(elem, inherited_page):
        nonlocal detached
        key = _note_obj_key(elem)
        if key in seen:
            return
        seen.add(key)
        page = elem.get("/Pg") or inherited_page
        new_items, changed = [], False
        for item in _note_k_items(elem.get("/K")):
            mkey = None
            if _is_mcid_int(item):
                if page is not None:
                    mkey = ("page", _note_obj_key(page), int(item))
            elif _is_pdf_dictionary(item) and not _note_is_struct_elem(item) and item.get("/MCID") is not None:
                stm = item.get("/Stm")
                if stm is not None:
                    mkey = ("stm", _note_obj_key(stm), int(item["/MCID"]))
                else:
                    pg = item.get("/Pg") or page
                    if pg is not None:
                        mkey = ("page", _note_obj_key(pg), int(item["/MCID"]))
            if mkey is not None and mkey in removed_keys:
                changed = True
                detached += 1
                continue
            new_items.append(item)
            if _note_is_struct_elem(item):
                walk(item, page)
        if changed:
            if new_items:
                elem["/K"] = pikepdf.Array(new_items)
            elif "/K" in elem:
                del elem["/K"]

    for item in _note_k_items(struct_root.get("/K")):
        if _note_is_struct_elem(item):
            walk(item, None)
    for kind, owner_key, mcid in removed_keys:
        owner = owner_objects.get((kind, owner_key))
        if owner is None or owner.get("/StructParents") is None:
            continue
        slots = _note_find_parent_tree_array(struct_root, int(owner["/StructParents"]))
        if slots is not None and 0 <= mcid < len(slots):
            slots[mcid] = None
            cleared += 1
    return detached, cleared


def _standard_role(struct_root, role):
    role_map = struct_root.get("/RoleMap")
    seen = set()
    while _is_pdf_dictionary(role_map) and role not in seen:
        seen.add(role)
        mapped = role_map.get(role)
        if mapped is None:
            break
        role = str(mapped)
    return role


def _prune_empty_struct_elems(struct_root):
    """Delete StructElems with no MCID/MCR/OBJR anywhere below them.

    TD/TH are kept so table grids stay regular unless the whole table is empty.
    Elements referenced from the ParentTree are never deleted.
    """
    referenced = set()
    for value in _link_flatten_parent_tree(struct_root.get("/ParentTree")).values():
        if isinstance(value, pikepdf.Array):
            for item in value:
                if _is_pdf_dictionary(item):
                    referenced.add(_note_obj_key(item))
        elif _is_pdf_dictionary(value):
            referenced.add(_note_obj_key(value))
    removed, seen = Counter(), set()

    def visit(elem):
        key = _note_obj_key(elem)
        if key in seen:
            return True, True
        seen.add(key)
        role = _standard_role(struct_root, str(elem.get("/S", "")))
        new_items, has_content, kept_child, changed = [], False, False, False
        for item in _note_k_items(elem.get("/K")):
            if item is None:
                changed = True
                continue
            if _note_is_struct_elem(item):
                keep, content = visit(item)
                if keep:
                    new_items.append(item)
                    kept_child = True
                    has_content = has_content or content
                else:
                    changed = True
                    removed[str(item.get("/S", ""))] += 1
            else:
                new_items.append(item)
                has_content = True
        if changed:
            if new_items:
                elem["/K"] = pikepdf.Array(new_items)
            elif "/K" in elem:
                del elem["/K"]
        if has_content:
            return True, True
        if key in referenced or role in ("/TD", "/TH"):
            return True, False
        if role in ("/TR", "/THead", "/TBody", "/TFoot") and kept_child:
            return True, False
        return False, False

    root_items = _note_k_items(struct_root.get("/K"))
    new_root = []
    for item in root_items:
        if _note_is_struct_elem(item):
            keep, _ = visit(item)
            if keep:
                new_root.append(item)
            else:
                removed[str(item.get("/S", ""))] += 1
        elif item is not None:
            new_root.append(item)
    if new_root and len(new_root) != len(root_items):
        struct_root["/K"] = pikepdf.Array(new_root)
    return dict(removed)


def _rebuild_unique_id_tree(pdf, struct_root):
    """Rebuild /IDTree from all StructElem /IDs; rename duplicates; drop a stale tree."""
    elements, seen = [], set()

    def walk(item):
        if not _note_is_struct_elem(item):
            return
        key = _note_obj_key(item)
        if key in seen:
            return
        seen.add(key)
        elements.append(item)
        for child in _note_k_items(item.get("/K")):
            walk(child)

    for item in _note_k_items(struct_root.get("/K")):
        walk(item)
    owners, renamed = {}, 0
    for elem in elements:
        raw = elem.get("/ID")
        if raw is None:
            continue
        try:
            key = bytes(raw)
        except Exception:
            key = str(raw).encode("utf-8")
        if not key.strip():
            continue
        if key in owners:
            suffix = 2
            while key + b"_" + str(suffix).encode() in owners:
                suffix += 1
            key = key + b"_" + str(suffix).encode()
            elem["/ID"] = pikepdf.String(key)
            renamed += 1
        owners[key] = elem
    if owners:
        flat = pikepdf.Array()
        for key in sorted(owners):
            flat.append(pikepdf.String(key))
            flat.append(owners[key])
        struct_root["/IDTree"] = pdf.make_indirect(pikepdf.Dictionary(Names=flat))
    elif "/IDTree" in struct_root:
        del struct_root["/IDTree"]
    return {"ids": len(owners), "duplicate_ids_renamed": renamed}


def remove_empty_containers(pdf_path, reports_dir=None, *, remove_marked_content=None,
                            keep_actualtext=None, prune_structure=None):
    """Delete empty Content-panel containers and empty Tags-panel elements."""
    remove_marked_content = REMOVE_EMPTY_MARKED_CONTENT if remove_marked_content is None else remove_marked_content
    keep_actualtext = KEEP_EMPTY_ACTUALTEXT_SPANS if keep_actualtext is None else keep_actualtext
    prune_structure = PRUNE_EMPTY_STRUCT_ELEMS if prune_structure is None else prune_structure

    pdf_path = Path(pdf_path).resolve()
    report = {"pdf": str(pdf_path), "status": "started", "empty_containers_removed": 0,
              "removed_by_tag": Counter(), "streams_rewritten": 0, "tagged_mcids_detached": 0,
              "parenttree_slots_cleared": 0, "unbalanced_emc_operators": 0,
              "empty_struct_elems_pruned": {}, "id_tree": {}, "warnings": []}
    temp_pdf = pdf_path.with_name(pdf_path.stem + "_empty_containers_tmp.pdf")
    try:
        with pikepdf.Pdf.open(pdf_path) as pdf:
            changed = False
            removed_keys, owner_objects = set(), {}
            if remove_marked_content:
                for stream, resources in list(_all_content_streams(pdf)):
                    try:
                        instructions = list(pikepdf.parse_content_stream(stream))
                    except Exception as exc:
                        report["warnings"].append(f"Could not parse a content stream: {type(exc).__name__}: {exc}")
                        continue
                    drop, removed, unbalanced = _find_empty_marked_content(instructions, resources, keep_actualtext)
                    report["unbalanced_emc_operators"] += unbalanced
                    if not drop:
                        continue
                    _write_content(pdf, stream, [ins for i, ins in enumerate(instructions) if i not in drop])
                    if isinstance(stream, pikepdf.Page):
                        owner = ("page", _note_obj_key(stream.obj))
                        owner_objects[owner] = stream.obj
                    else:
                        owner = ("stm", _note_obj_key(stream))
                        owner_objects[owner] = stream
                    report["streams_rewritten"] += 1
                    changed = True
                    for entry in removed:
                        report["empty_containers_removed"] += 1
                        report["removed_by_tag"][entry["tag"]] += 1
                        if entry["mcid"] is not None:
                            removed_keys.add(owner + (entry["mcid"],))
            struct_root = pdf.Root.get("/StructTreeRoot")
            if _is_pdf_dictionary(struct_root):
                if removed_keys:
                    detached, cleared = _detach_removed_mcids(struct_root, removed_keys, owner_objects)
                    report["tagged_mcids_detached"] = detached
                    report["parenttree_slots_cleared"] = cleared
                if prune_structure:
                    pruned = _prune_empty_struct_elems(struct_root)
                    report["empty_struct_elems_pruned"] = pruned
                    changed = changed or bool(pruned)
                if changed:
                    report["id_tree"] = _rebuild_unique_id_tree(pdf, struct_root)
            if report["unbalanced_emc_operators"]:
                report["warnings"].append("Unbalanced EMC operators were left in place; review in Acrobat.")
            if changed:
                pdf.save(temp_pdf)
        if temp_pdf.exists():
            _replace_file_with_retry(temp_pdf, pdf_path)
        report["status"] = "completed"
    except Exception as exc:
        temp_pdf.unlink(missing_ok=True)
        report["status"] = "failed"
        report["error"] = f"{type(exc).__name__}: {exc}"
    report["removed_by_tag"] = dict(report["removed_by_tag"])
    if reports_dir is not None:
        path = Path(reports_dir) / f"{pdf_path.stem}_empty_container_report.json"
        report["report_json"] = str(path)
        path.write_text(json.dumps(report, indent=2, default=str), encoding="utf-8")
    return report


def audit_tag_integrity(pdf_path, reports_dir):
    """Check every tag/MCID association, ParentTree slot and remaining empty container."""
    result = {"empty_tags": [], "tag_points_to_missing_content": [], "content_without_tag": [],
              "duplicate_owner": [], "parenttree_mismatch": [], "empty_marked_content": [],
              "missing_struct_tree": []}
    with pikepdf.Pdf.open(pdf_path) as pdf:
        pages = {p.obj.objgen: n for n, p in enumerate(pdf.pages, 1)}
        content = set()
        for n, page in enumerate(pdf.pages, 1):
            resources = _page_resources(page)
            try:
                instructions = list(pikepdf.parse_content_stream(page))
            except Exception:
                continue
            content.update((n, m) for m in _mcids_in(page, resources))
            _, removed, _ = _find_empty_marked_content(instructions, resources, KEEP_EMPTY_ACTUALTEXT_SPANS)
            result["empty_marked_content"].extend((n, e["tag"], e["mcid"]) for e in removed)

        root = pdf.Root.get("/StructTreeRoot")
        if not _is_pdf_dictionary(root):
            result["missing_struct_tree"].append(True)
        else:
            owners, seen = {}, set()

            def walk(elem, page):
                key = _note_obj_key(elem)
                if key in seen:
                    return
                seen.add(key)
                page = elem.get("/Pg") or page
                kids = _note_k_items(elem.get("/K"))
                role = str(elem.get("/S", ""))[1:]
                if not kids and role not in ("TD", "TH"):
                    result["empty_tags"].append(role)
                for item in kids:
                    if item is None:
                        continue
                    if _is_mcid_int(item):
                        target, mcid = page, int(item)
                    elif _note_is_struct_elem(item):
                        walk(item, page)
                        continue
                    elif _is_pdf_dictionary(item) and item.get("/MCID") is not None and item.get("/Stm") is None:
                        target, mcid = item.get("/Pg") or page, int(item["/MCID"])
                    else:
                        continue
                    k = (pages.get(target.objgen) if target is not None else None, mcid)
                    if k in owners:
                        result["duplicate_owner"].append(k)
                    owners[k] = elem
                    if k not in content:
                        result["tag_points_to_missing_content"].append(k)

            for item in _note_k_items(root.get("/K")):
                if _note_is_struct_elem(item):
                    walk(item, None)
            result["content_without_tag"] = sorted(content - set(owners))
            for (number, mcid), elem in owners.items():
                if number is None:
                    continue
                sp = pdf.pages[number - 1].obj.get("/StructParents")
                slots = None if sp is None else _note_find_parent_tree_array(root, int(sp))
                if slots is None or mcid >= len(slots) or slots[mcid] is None or slots[mcid].objgen != elem.objgen:
                    result["parenttree_mismatch"].append((number, mcid))
    path = Path(reports_dir) / f"{Path(pdf_path).stem}_tag_integrity.json"
    path.write_text(json.dumps(result, indent=2, default=str), encoding="utf-8")
    return {name: len(values) for name, values in result.items()}


def run_stage_with_rollback(label, pdf_path, func, *args, **kwargs):
    """Run and time a stage; restore its backup on exception, failure or timeout."""
    pdf_path = Path(pdf_path)
    backup = pdf_path.with_name(pdf_path.stem + "__stage_backup.pdf")
    shutil.copy2(pdf_path, backup)
    result = {}
    try:
        with _stage_clock(label) as timing:
            try:
                raw_result = func(*args, **kwargs)
                # Several valid mutating stages (notably strip_existing_tags) save
                # their changes in-place and intentionally return None. Normalize
                # every stage result to a dictionary because the pipeline consumes
                # stage metadata via .get(). A None return means the function returned
                # normally and the output PDF subsequently passed the reopen check.
                if raw_result is None:
                    result = {
                        "status": "completed",
                        "result": None,
                        "note": "Stage completed without returning structured metadata.",
                    }
                elif isinstance(raw_result, dict):
                    result = raw_result
                else:
                    result = {
                        "status": "completed",
                        "result": raw_result,
                        "note": "Stage returned a non-dictionary value; value retained under 'result'.",
                    }
                # Catch a stage that exceeded its budget inside an external/library call
                # without reaching one of our in-loop cooperative checkpoints.
                _check_stage_deadline()
                failed = result.get("status") in ("failed", "timed_out")
                if not failed:
                    try:
                        with pikepdf.Pdf.open(pdf_path):
                            pass
                    except Exception as exc:
                        failed, result = True, {"status": "failed", "error": f"Output no longer opens: {exc}"}
                if failed:
                    shutil.copy2(backup, pdf_path)
                    result["rolled_back"] = True
                    timing["rolled_back"] = True
                    timing["outcome"] = "timed_out" if result.get("status") == "timed_out" else "rolled_back"
                    print(f"  WARNING: {label} did not complete cleanly; PDF restored. {result.get('error', '')}")
                else:
                    stage_status = result.get("status", "completed")
                    timing["outcome"] = stage_status if stage_status in ("completed", "disabled", "skipped") else "completed"
            except StageTimeLimitExceeded as exc:
                shutil.copy2(backup, pdf_path)
                result = {"status": "timed_out", "error": str(exc), "rolled_back": True}
                timing["outcome"] = "timed_out"
                timing["rolled_back"] = True
                timing["error"] = str(exc)
    except Exception as exc:
        shutil.copy2(backup, pdf_path)
        result = {"status": "failed", "error": f"{type(exc).__name__}: {exc}", "rolled_back": True}
        print(f"  WARNING: {label} raised {type(exc).__name__}: {exc}; the PDF was restored.")
    finally:
        backup.unlink(missing_ok=True)
    return result

# =============================================================================
# ORIGINAL CELL 3d
# =============================================================================
# =============================================================================
# CELL 3d — NOTE / REFERENCE TAGGING
# =============================================================================
# Conservative, geometry- and structure-aware footnote/endnote detection.
# Never invents MCIDs and never splits a text run in this pass.

_NOTE_LINE_RE = re.compile(
    r"^\s*(?P<label>\(?\d{1,3}\)?|[*†‡§¶#]+|\(?[a-z]\)|\(?[ivxlcdm]{2,5}\)?)"
    r"[.)]?\s+(?P<body>(?=(?:.*?[A-Za-z]{3,}){2})[A-Za-z\"'“‘(\[].{5,})$",
    re.IGNORECASE,
)


def _note_normalize_text(value):
    return re.sub(r"\s+", " ", str(value or "")).strip()


def _note_canonical_label(value):
    return _note_normalize_text(value).strip("()[]{} ").rstrip(".): ").strip().casefold()


def _note_collect_mcrs(item, inherited_page, page_index_by_key, output):
    """Collect (page_index, mcid) references below a structure item."""
    if isinstance(item, pikepdf.Array):
        for child in item:
            _note_collect_mcrs(child, inherited_page, page_index_by_key, output)
        return
    if _is_mcid_int(item):
        page_index = page_index_by_key.get(_note_obj_key(inherited_page))
        if page_index is not None:
            output.append((page_index, int(item)))
        return
    if not _is_pdf_dictionary(item):
        return
    if str(item.get("/Type", "")) == "/MCR" or item.get("/MCID") is not None:
        page_index = page_index_by_key.get(_note_obj_key(item.get("/Pg") or inherited_page))
        if page_index is not None and item.get("/MCID") is not None:
            output.append((page_index, int(item["/MCID"])))
        return
    if _note_is_struct_elem(item):
        page_ref = item.get("/Pg") or inherited_page
        for child in _note_k_items(item.get("/K")):
            _note_collect_mcrs(child, page_ref, page_index_by_key, output)


def _note_collect_direct_mcrs(item, inherited_page, page_index_by_key, output):
    """Collect only MCIDs stored directly under this K item (not in child StructElems)."""
    if isinstance(item, pikepdf.Array):
        for child in item:
            _note_collect_direct_mcrs(child, inherited_page, page_index_by_key, output)
        return
    if _is_mcid_int(item):
        page_index = page_index_by_key.get(_note_obj_key(inherited_page))
        if page_index is not None:
            output.append((page_index, int(item)))
        return
    if not _is_pdf_dictionary(item) or _note_is_struct_elem(item):
        return
    if str(item.get("/Type", "")) == "/MCR" or item.get("/MCID") is not None:
        page_index = page_index_by_key.get(_note_obj_key(item.get("/Pg") or inherited_page))
        if page_index is not None and item.get("/MCID") is not None:
            output.append((page_index, int(item["/MCID"])))


def _note_collect_tree_nodes(item, inherited_page, page_index_by_key, found, seen):
    """Depth-first list of {'obj', 'entries', 'page_ref'} for every StructElem."""
    if not _note_is_struct_elem(item):
        return
    identity = _note_obj_key(item)
    if identity in seen:
        return
    seen.add(identity)
    page_ref = item.get("/Pg") or inherited_page
    entries = []
    _note_collect_mcrs(item.get("/K"), page_ref, page_index_by_key, entries)
    found.append({"obj": item, "entries": entries, "page_ref": page_ref})
    for child in _note_k_items(item.get("/K")):
        if _note_is_struct_elem(child):
            _note_collect_tree_nodes(child, page_ref, page_index_by_key, found, seen)


def _note_chars_for_entries(entries, chars_by_key):
    chars, seen = [], set()
    for page_index, mcid in entries:
        for char in chars_by_key.get((page_index, mcid), []):
            identity = (page_index, mcid, char.get("x0"), char.get("top"), char.get("text"))
            if identity not in seen:
                seen.add(identity)
                chars.append(char)
    return chars


def _note_chars_text(chars):
    ordered = sorted(chars, key=lambda c: (round(float(c.get("top", 0)), 1), float(c.get("x0", 0))))
    return _note_normalize_text("".join(str(c.get("text", "")) for c in ordered))


def _note_heading_pages(all_chars_by_page, page_sizes):
    """Pages whose top section has a standalone Notes/Endnotes/Footnotes heading."""
    heading_pages = set()
    heading_re = re.compile(r"^(?:notes?|endnotes?|footnotes?)(?:\s+and\s+references?)?$", re.IGNORECASE)
    for page_index, chars in all_chars_by_page.items():
        page_height = page_sizes[page_index][1]
        ordered = sorted((c for c in chars if float(c.get("top", 0)) < page_height * 0.38),
                         key=lambda c: (float(c.get("top", 0)), float(c.get("x0", 0))))
        lines, current, current_top = [], [], None
        for char in ordered:
            top = float(char.get("top", 0))
            if current_top is None or abs(top - current_top) <= 2.5:
                current.append(char)
                current_top = top if current_top is None else min(current_top, top)
            else:
                lines.append(_note_normalize_text("".join(str(c.get("text", "")) for c in current)))
                current, current_top = [char], top
        if current:
            lines.append(_note_normalize_text("".join(str(c.get("text", "")) for c in current)))
        if any(heading_re.fullmatch(line) for line in lines):
            heading_pages.add(page_index)
    return heading_pages


def _note_parent_tree_slots(struct_root, page_ref, entries):
    """Resolve all ParentTree slots before changing any of them."""
    if not _is_pdf_dictionary(page_ref) or page_ref.get("/StructParents") is None:
        return None
    parent_array = _note_find_parent_tree_array(struct_root, page_ref["/StructParents"])
    if parent_array is None:
        return None
    slots = []
    for _page_index, mcid in entries:
        if int(mcid) < 0 or int(mcid) >= len(parent_array):
            return None
        slots.append((parent_array, int(mcid)))
    return slots


def _note_wrap_direct_k_item(pdf, parent_elem, target_index, target_item,
                             page_ref=None, struct_root=None, direct_entries=None):
    """Wrap one existing K child in Lbl, preserving ParentTree/MCID ownership."""
    items = _note_k_items(parent_elem.get("/K"))
    if target_index < 0 or target_index >= len(items):
        return False
    label_elem = pdf.make_indirect(pikepdf.Dictionary(
        Type=pikepdf.Name("/StructElem"), S=pikepdf.Name("/Lbl"), P=parent_elem, K=target_item))
    if page_ref is not None:
        label_elem["/Pg"] = page_ref
    parent_tree_slots = []
    if direct_entries:
        parent_tree_slots = _note_parent_tree_slots(struct_root, page_ref, direct_entries)
        if parent_tree_slots is None:
            return False
    if _note_is_struct_elem(target_item):
        target_item["/P"] = label_elem
    parent_elem["/K"] = pikepdf.Array([label_elem if i == target_index else child for i, child in enumerate(items)])
    for parent_array, mcid in parent_tree_slots:
        parent_array[mcid] = label_elem
    return True


def _note_normalize_reference_direct_mcid(elem, node, pdf, struct_root, page_index_by_key):
    """Unwrap a generated Reference > Lbl shell so Reference directly owns MCID/MCR content.

    Only unwrap a metadata-free Lbl containing direct marked-content items. Any
    richer Lbl subtree is preserved rather than flattened destructively.
    """
    items = _note_k_items(elem.get("/K"))
    new_items = []
    changed = False
    allowed_keys = {"/Type", "/S", "/P", "/Pg", "/K"}
    inherited_page = elem.get("/Pg") or node.get("page_ref")
    for child in items:
        if (not _note_is_struct_elem(child)
                or str(child.get("/S", "")) != "/Lbl"
                or any(str(key) not in allowed_keys for key in child.keys())):
            new_items.append(child)
            continue
        inner_items = _note_k_items(child.get("/K"))
        if not inner_items or any(_note_is_struct_elem(item) for item in inner_items):
            new_items.append(child)
            continue
        if any(_is_pdf_dictionary(item) and str(item.get("/Type", "")) == "/OBJR"
               for item in inner_items):
            new_items.append(child)
            continue
        entries = []
        _note_collect_mcrs(child.get("/K"), child.get("/Pg") or inherited_page,
                           page_index_by_key, entries)
        if not entries:
            new_items.append(child)
            continue
        slots_by_page = {}
        safe = True
        for page_index, mcid in entries:
            page_ref = pdf.pages[page_index].obj
            page_entries = slots_by_page.setdefault(page_index, [])
            page_entries.append((page_index, mcid))
        for page_index, page_entries in slots_by_page.items():
            slots = _note_parent_tree_slots(struct_root, pdf.pages[page_index].obj, page_entries)
            if slots is None:
                safe = False
                break
        if not safe:
            new_items.append(child)
            continue
        new_items.extend(inner_items)
        for page_index, page_entries in slots_by_page.items():
            slots = _note_parent_tree_slots(struct_root, pdf.pages[page_index].obj, page_entries)
            for parent_array, mcid in slots:
                parent_array[mcid] = elem
        changed = True
    if changed:
        if not new_items:
            if "/K" in elem:
                del elem["/K"]
        else:
            elem["/K"] = pikepdf.Array(new_items) if len(new_items) != 1 else new_items[0]
    return changed


def _note_has_struct_child(struct_elem):
    return any(_note_is_struct_elem(child) for child in _note_k_items(struct_elem.get("/K")))


def _note_add_id(struct_elem, candidate_id, existing_ids):
    current = struct_elem.get("/ID")
    if current is not None and str(current).strip():
        existing_ids.add(str(current))
        return str(current)
    unique_id, suffix = candidate_id, 2
    while unique_id in existing_ids:
        unique_id = f"{candidate_id}_{suffix}"
        suffix += 1
    struct_elem["/ID"] = pikepdf.String(unique_id)
    existing_ids.add(unique_id)
    return unique_id


def _write_note_report(report, reports_dir, pdf_path):
    report_path = Path(reports_dir) / (Path(pdf_path).stem + "_note_tagging_report.json")
    report["report_json"] = str(report_path)
    report_path.write_text(json.dumps(report, indent=2, default=str), encoding="utf-8")
    return report


def tag_footnotes_and_references(pdf_path, reports_dir, bottom_zone=0.62):
    """Tag unambiguous footnote/endnote paragraphs as <Note> and isolated markers as <Reference>.

    A paragraph qualifies when it sits in the bottom zone (or on a page headed
    Notes/Endnotes), starts with a note label and is not larger than body text.
    A <Reference> is created only when its own MCID matches an isolated <Lbl>.
    """
    pdf_path = Path(pdf_path).resolve()
    reports_dir = Path(reports_dir).resolve()
    reports_dir.mkdir(parents=True, exist_ok=True)
    report = {
        "pdf": str(pdf_path), "status": "started", "note_elements_tagged": 0, "reference_elements_tagged": 0,
        "existing_note_elements": 0, "existing_endnote_elements": 0, "existing_reference_elements": 0,
        "existing_notes_with_content": 0, "existing_references_with_content": 0, "endnote_rolemap_added": False,
        "additional_note_detection_skipped_due_to_existing_tags": False, "notes_with_isolated_labels": 0,
        "notes_without_isolated_labels": 0, "unresolved_note_candidates": [],
        "unresolved_reference_candidates": [], "warnings": [],
    }
    temp_pdf = pdf_path.with_name(pdf_path.stem + "_note_tagging_tmp.pdf")
    try:
        with pdfplumber.open(str(pdf_path)) as text_pdf, pikepdf.Pdf.open(pdf_path) as pdf:
            struct_root = pdf.Root.get("/StructTreeRoot")
            if not _is_pdf_dictionary(struct_root):
                report["status"] = "skipped_no_structure_tree"
                return _write_note_report(report, reports_dir, pdf_path)

            page_index_by_key, page_sizes, chars_by_key, all_chars_by_page = {}, {}, {}, {}
            for page_index, (pdf_page, text_page) in enumerate(zip(pdf.pages, text_pdf.pages)):
                page_index_by_key[_note_obj_key(pdf_page.obj)] = page_index
                page_sizes[page_index] = (float(text_page.width), float(text_page.height))
                all_chars_by_page[page_index] = list(text_page.chars)
                for char in text_page.chars:
                    if char.get("mcid") is None:
                        continue
                    try:
                        chars_by_key.setdefault((page_index, int(char["mcid"])), []).append(char)
                    except Exception:
                        continue

            endnote_heading_pages = _note_heading_pages(all_chars_by_page, page_sizes)
            report["endnote_heading_pages"] = sorted(p + 1 for p in endnote_heading_pages)

            nodes, seen_nodes = [], set()
            for root_item in _note_k_items(struct_root.get("/K")):
                _note_collect_tree_nodes(root_item, None, page_index_by_key, nodes, seen_nodes)
            if not nodes:
                report["status"] = "skipped_empty_structure_tree"
                return _write_note_report(report, reports_dir, pdf_path)

            report["existing_references_normalized_to_direct_mcid"] = 0
            for node in nodes:
                if str(node["obj"].get("/S", "")) == "/Reference":
                    if _note_normalize_reference_direct_mcid(
                            node["obj"], node, pdf, struct_root, page_index_by_key):
                        report["existing_references_normalized_to_direct_mcid"] += 1

            for node in nodes:
                role = str(node["obj"].get("/S", ""))
                has_content = bool(node.get("entries"))
                if role in ("/Note", "/Endnote"):
                    report["existing_note_elements"] += 1
                    report["existing_notes_with_content"] += int(has_content)
                    if role == "/Endnote":
                        report["existing_endnote_elements"] += 1
                elif role == "/Reference":
                    report["existing_reference_elements"] += 1
                    report["existing_references_with_content"] += int(has_content)

            role_map = struct_root.get("/RoleMap")
            if report["existing_endnote_elements"]:
                if not _is_pdf_dictionary(role_map):
                    role_map = pikepdf.Dictionary()
                    struct_root["/RoleMap"] = role_map
                if role_map.get("/Endnote") is None:
                    role_map[pikepdf.Name("/Endnote")] = pikepdf.Name("/Note")
                    report["endnote_rolemap_added"] = True

            median_body_size = {}
            for page_index, chars in all_chars_by_page.items():
                sizes = [float(c.get("size", 0)) for c in chars
                         if float(c.get("top", 0)) < page_sizes[page_index][1] * bottom_zone and float(c.get("size", 0)) > 0]
                median_body_size[page_index] = statistics.median(sizes) if sizes else 0.0

            note_candidates = []
            preserve_existing = report["existing_note_elements"] > 0
            if preserve_existing:
                # Existing Note/Endnote elements are retained, but their presence
                # must not suppress detection of other, still-untagged /P notes.
                report["warnings"].append(
                    "Existing /Note or /Endnote elements were preserved; untagged paragraph candidates were still evaluated."
                )

            def subtree_has_note(elem, seen=None):
                seen = set() if seen is None else seen
                key = _note_obj_key(elem)
                if key in seen:
                    return False
                seen.add(key)
                for child in _note_k_items(elem.get("/K")):
                    if not _note_is_struct_elem(child):
                        continue
                    role = str(child.get("/S", ""))
                    if role in ("/Note", "/Endnote") or subtree_has_note(child, seen):
                        return True
                return False

            for node in nodes:
                elem = node["obj"]
                if str(elem.get("/S", "")) != "/P":
                    continue
                # A paragraph already containing a Note child is not reclassified.
                if subtree_has_note(elem):
                    continue
                entries = sorted(set(node["entries"]))
                if not entries or len({p for p, _ in entries}) != 1:
                    continue
                page_index = entries[0][0]
                chars = _note_chars_for_entries(entries, chars_by_key)
                if not chars:
                    continue
                page_height = page_sizes[page_index][1]
                min_top = min(float(c.get("top", 0)) for c in chars)
                if not (min_top >= page_height * bottom_zone or
                        (page_index in endnote_heading_pages and min_top >= page_height * 0.18)):
                    continue
                text = _note_chars_text(chars)
                match = _NOTE_LINE_RE.match(text)
                if not match:
                    continue
                label = _note_canonical_label(match.group("label"))
                if not label:
                    continue
                sizes = [float(c.get("size", 0)) for c in chars if float(c.get("size", 0)) > 0]
                mean_size = statistics.mean(sizes) if sizes else 0.0
                body_size = median_body_size.get(page_index, 0.0)
                if body_size and mean_size > body_size * 1.18:
                    continue
                note_candidates.append({"node": node, "page_index": page_index, "label": label,
                                        "text": text, "entries": entries, "chars": chars})

            existing_ids = {str(n["obj"].get("/ID")) for n in nodes
                            if n["obj"].get("/ID") is not None and str(n["obj"].get("/ID")).strip()}
            tagged_notes, isolated_label_mcrs = [], set()
            for index, candidate in enumerate(note_candidates, start=1):
                elem = candidate["node"]["obj"]
                items = _note_k_items(elem.get("/K"))
                inherited = candidate["node"].get("page_ref")
                label_child_index = None
                for child_index, child in enumerate(items):
                    child_entries = []
                    _note_collect_mcrs(child, inherited, page_index_by_key, child_entries)
                    child_text = _note_chars_text(_note_chars_for_entries(child_entries, chars_by_key))
                    if child_text and _note_canonical_label(child_text) == candidate["label"]:
                        label_child_index = child_index
                        break
                elem["/S"] = pikepdf.Name("/Note")
                _note_add_id(elem, f"A11Y_NOTE_P{candidate['page_index'] + 1:04d}_{index:03d}", existing_ids)
                candidate["label_isolated"] = False
                if label_child_index is not None:
                    label_item = items[label_child_index]
                    label_entries, direct_entries = [], []
                    _note_collect_mcrs(label_item, inherited, page_index_by_key, label_entries)
                    _note_collect_direct_mcrs(label_item, inherited, page_index_by_key, direct_entries)
                    if _note_is_struct_elem(label_item) and str(label_item.get("/S", "")) == "/Lbl":
                        wrapped = True
                    else:
                        wrapped = _note_wrap_direct_k_item(
                            pdf, elem, label_child_index, label_item,
                            page_ref=pdf.pages[candidate["page_index"]].obj,
                            struct_root=struct_root, direct_entries=direct_entries)
                    candidate["label_isolated"] = bool(wrapped)
                    if wrapped:
                        isolated_label_mcrs.update(label_entries)
                report["notes_with_isolated_labels" if candidate["label_isolated"] else "notes_without_isolated_labels"] += 1
                tagged_notes.append(candidate)
                report["note_elements_tagged"] += 1

            labels_with_note = {}
            for candidate in tagged_notes:
                if candidate.get("label_isolated"):
                    labels_with_note.setdefault(candidate["label"], []).append(candidate)

            ref_candidates = []
            for node in nodes:
                elem = node["obj"]
                if str(elem.get("/S", "")) not in ("/P", "/Span") or _note_has_struct_child(elem):
                    continue
                entries = sorted(set(node["entries"]))
                if len(entries) != 1 or entries[0] in isolated_label_mcrs:
                    continue
                page_index, mcid = entries[0]
                chars = chars_by_key.get((page_index, mcid), [])
                if not chars:
                    continue
                text = _note_chars_text(chars)
                label = _note_canonical_label(text)
                if not label or label not in labels_with_note:
                    continue
                matching = [n for n in labels_with_note[label] if n["page_index"] == page_index]
                if not matching and len(labels_with_note[label]) != 1:
                    continue
                if max(float(c.get("bottom", 0)) for c in chars) >= page_sizes[page_index][1] * bottom_zone:
                    continue
                sizes = [float(c.get("size", 0)) for c in chars if float(c.get("size", 0)) > 0]
                body_size = median_body_size.get(page_index, 0.0)
                if body_size and sizes and statistics.mean(sizes) > body_size * 1.25:
                    continue
                ref_candidates.append({"node": node, "page_index": page_index, "label": label, "text": text})

            for candidate in ref_candidates:
                elem = candidate["node"]["obj"]
                direct_entries = []
                _note_collect_direct_mcrs(elem.get("/K"), candidate["node"].get("page_ref"), page_index_by_key, direct_entries)
                if not direct_entries:
                    report["unresolved_reference_candidates"].append({
                        "page": candidate["page_index"] + 1, "label": candidate["label"],
                        "text_preview": candidate["text"][:180],
                        "reason": "Reference candidate has no directly owned MCID/MCR; marker left unchanged."})
                    continue
                # A Reference is the marker itself. Keep its MCID/MCR directly in
                # /K instead of introducing an unnecessary Reference > Lbl layer.
                # The ParentTree already maps these MCIDs to this same element, so
                # role promotion does not require a ParentTree rewrite.
                elem["/S"] = pikepdf.Name("/Reference")
                report["reference_elements_tagged"] += 1
                report["reference_elements_with_direct_mcid"] = report.get("reference_elements_with_direct_mcid", 0) + 1

            if not tagged_notes and report["existing_note_elements"] == 0:
                report["warnings"].append("No high-confidence footnote/endnote candidates were detected.")
            for candidate in tagged_notes:
                if not candidate.get("label_isolated"):
                    report["unresolved_reference_candidates"].append({
                        "page": candidate["page_index"] + 1, "label": candidate["label"],
                        "text_preview": candidate["text"][:180],
                        "reason": "The footnote label and body share one MCID; not split automatically."})

            if report["note_elements_tagged"] or report["reference_elements_tagged"] or report["endnote_rolemap_added"]:
                _rebuild_unique_id_tree(pdf, struct_root)
                pdf.save(temp_pdf)
        if temp_pdf.exists():
            _replace_file_with_retry(temp_pdf, pdf_path)
        report["status"] = "completed"
    except Exception as exc:
        temp_pdf.unlink(missing_ok=True)
        report["status"] = "failed"
        report["error"] = f"{type(exc).__name__}: {exc}"
    return _write_note_report(report, reports_dir, pdf_path)

def repair_existing_notes(pdf_path):
    """For preserved authoring-tool tags (RETAG_FROM_SCRATCH = False)."""
    N = pikepdf.Name
    stats = {"endnotes_rebuilt": 0, "footnotes_fixed": 0, "empty_links_removed": 0, "manual_review": []}

    def items(elem):
        return _note_k_items(elem.get("/K"))

    def kids(elem):
        return [x for x in items(elem) if _note_is_struct_elem(x)]

    def role(elem):
        return str(elem.get("/S"))[1:]

    def set_kids(elem, new):
        elem["/K"] = pikepdf.Array(new)
        for child in new:
            if _note_is_struct_elem(child):
                child["/P"] = elem

    with pikepdf.Pdf.open(pdf_path, allow_overwriting_input=True) as pdf:
        root = pdf.Root.get("/StructTreeRoot")
        if root is None:
            return stats

        def walk(elem):
            current = items(elem)
            new = [c for c in current if not (_note_is_struct_elem(c) and role(c) == "Link" and not items(c))]
            if len(new) != len(current):
                stats["empty_links_removed"] += len(current) - len(new)
                set_kids(elem, new)

            for wrapper in kids(elem):
                if role(wrapper) != "Endnote":
                    continue
                for lst in kids(wrapper):
                    if role(lst) != "L":
                        continue
                    notes, pending = [], []
                    for li in kids(lst):
                        parts = kids(li)
                        if not any(role(p) == "LBody" for p in parts):
                            pending += parts
                            stats["manual_review"].append(
                                f"Extra label before endnote {len(notes) + 1}: artifact it if it is a duplicate")
                            continue
                        for part in parts:
                            if role(part) == "LBody":
                                part["/S"] = N("/P")
                        li["/S"] = N("/Note")
                        set_kids(li, pending + items(li))
                        pending = []
                        notes.append(li)
                        li["/ID"] = pikepdf.String(f"endnote-{len(notes):03d}")
                    if pending and notes:
                        set_kids(notes[-1], items(notes[-1]) + pending)
                    if not notes:
                        continue
                    rebuilt = []
                    for child in items(elem):
                        if _note_is_struct_elem(child) and role(child) == "Endnote":
                            if child.objgen == wrapper.objgen:
                                rebuilt.extend(notes)
                                continue
                            if not items(child):
                                continue
                        rebuilt.append(child)
                    set_kids(elem, rebuilt)
                    stats["endnotes_rebuilt"] += len(notes)

            for child in kids(elem):
                if role(child) == "Note" and child.get("/ID") is None:
                    stats["footnotes_fixed"] += 1
                    child["/ID"] = pikepdf.String(f"footnote-{stats['footnotes_fixed']:03d}")
                    for body in kids(child):
                        for label in kids(body)[:1]:
                            if role(label) == "Span":
                                label["/S"] = N("/Lbl")
                walk(child)

            current = items(elem)
            new = [c for c in current if not (_note_is_struct_elem(c) and role(c) == "Endnote" and not items(c))]
            if len(new) != len(current):
                set_kids(elem, new)

        walk(root)
        _rebuild_unique_id_tree(pdf, root)
        pdf.save(pdf_path)
    return stats


def retag_notes(pdf_path):
    """Promote clearly note-like numbered lists to sibling /Note elements.

    The previous implementation changed each /LI to /Note but left it under
    its original /L parent, creating the invalid hierarchy /L -> /Note. This
    implementation replaces the whole /L with the promoted Notes in the list's
    actual parent, preserving each LI's existing MCIDs and child content.
    """
    marker = re.compile(r"[0-9]{1,3}|i{1,3}")
    N = pikepdf.Name
    stats = {"notes": 0, "references": 0, "lists_promoted": 0, "lists_preserved": 0}
    chars = {}
    with pdfplumber.open(str(pdf_path)) as doc:
        for number, page in enumerate(doc.pages):
            for c in page.chars:
                if c.get("mcid") is not None:
                    chars.setdefault((number, int(c["mcid"])), []).append(c)

    def items(e):
        return _note_k_items(e.get("/K"))

    def kids(e):
        return [x for x in items(e) if _note_is_struct_elem(x)]

    with pikepdf.Pdf.open(pdf_path, allow_overwriting_input=True) as pdf:
        root = pdf.Root.get("/StructTreeRoot")
        if not _is_pdf_dictionary(root):
            return stats
        pages = {p.obj.objgen: i for i, p in enumerate(pdf.pages)}
        page_index_by_key = {_note_obj_key(p.obj): i for i, p in enumerate(pdf.pages)}
        used_ids = set()

        def mcid_of(item, page):
            if _is_mcid_int(item):
                return page, int(item)
            if _is_pdf_dictionary(item) and item.get("/MCID") is not None:
                return item.get("/Pg") or page, int(item["/MCID"])
            return page, None

        def info(e, page):
            page = e.get("/Pg") or page
            text, size = "", 0
            for item in items(e):
                if _note_is_struct_elem(item):
                    t, s = info(item, page)
                else:
                    pg, m = mcid_of(item, page)
                    found = chars.get((pages.get(pg.objgen), m), []) if pg is not None else []
                    t = "".join(c["text"] for c in found).strip()
                    s = max((c["size"] for c in found), default=0)
                text, size = text + t, max(size, s)
            return text, size

        def replace_child(parent, old_child, replacements):
            if not _is_pdf_dictionary(parent):
                return False
            current = items(parent)
            target = _note_obj_key(old_child)
            index = next((i for i, child in enumerate(current)
                          if _note_obj_key(child) == target), None)
            if index is None:
                return False
            current[index:index + 1] = list(replacements)
            parent["/K"] = pikepdf.Array(current) if current else pikepdf.Array()
            for child in replacements:
                child["/P"] = parent
            return True

        # IDs from the complete original tree are reserved before any new IDs are added.
        all_nodes, seen_nodes = [], set()
        for top in _note_k_items(root.get("/K")):
            if _note_is_struct_elem(top):
                _note_collect_tree_nodes(top, None, page_index_by_key, all_nodes, seen_nodes)
        used_ids = {
            str(node["obj"].get("/ID")) for node in all_nodes
            if node["obj"].get("/ID") is not None
        }

        def assign_note_id(li, label):
            current_id = li.get("/ID")
            if current_id is not None:
                used_ids.add(str(current_id))
                return
            candidate, suffix = f"note-{label}", 2
            while candidate in used_ids:
                candidate = f"note-{label}_{suffix}"
                suffix += 1
            used_ids.add(candidate)
            li["/ID"] = pikepdf.String(candidate)

        def try_promote_list(list_elem, inherited_page, parent):
            entries = kids(list_elem)
            if not entries or len(entries) != len(items(list_elem)):
                return False
            labels = []
            for li in entries:
                if str(li.get("/S", "")) != "/LI":
                    return False
                lbl = [x for x in kids(li) if str(x.get("/S", "")) == "/Lbl"]
                if len(lbl) != 1:
                    return False
                label_text, label_size = info(lbl[0], li.get("/Pg") or inherited_page)
                label_text = label_text.strip()
                if not marker.fullmatch(label_text) or not (0 < label_size < 5.5):
                    return False
                labels.append(label_text)
            if not _is_pdf_dictionary(parent):
                return False
            parent_role = str(parent.get("/S", "")).lstrip("/")
            allowed_parent_roles = {"", "Document", "Part", "Sect", "Div", "Art", "BlockQuote",
                                    "Aside", "NonStruct", "TD", "TH"}
            if parent_role not in allowed_parent_roles:
                return False
            promoted = []
            changed_lbody_roles = []
            original_note_roles = []
            original_note_ids = []
            for li, label in zip(entries, labels):
                original_note_roles.append((li, li.get("/S")))
                original_note_ids.append((li, li.get("/ID")))
                li["/S"] = N("/Note")
                li["/P"] = parent
                for part in kids(li):
                    if str(part.get("/S", "")) == "/LBody":
                        changed_lbody_roles.append((part, part.get("/S")))
                        part["/S"] = N("/P")
                assign_note_id(li, label)
                promoted.append(li)
            if not replace_child(parent, list_elem, promoted):
                # Restore only the exact roles changed during this attempted mutation.
                for li, original_role in original_note_roles:
                    li["/S"] = original_role or N("/LI")
                    li["/P"] = list_elem
                for li, original_id in original_note_ids:
                    if original_id is None:
                        if "/ID" in li:
                            del li["/ID"]
                    else:
                        li["/ID"] = original_id
                for part, original_role in changed_lbody_roles:
                    if original_role is not None:
                        part["/S"] = original_role
                return False
            stats["notes"] += len(promoted)
            stats["lists_promoted"] += 1
            return True

        def to_notes(e, inherited_page=None, parent=None, seen=None):
            seen = set() if seen is None else seen
            key = _note_obj_key(e)
            if key in seen:
                return
            seen.add(key)
            page = e.get("/Pg") or inherited_page
            if str(e.get("/S", "")) == "/L":
                if try_promote_list(e, page, parent):
                    return
                stats["lists_preserved"] += 1
            for child in list(items(e)):
                if _note_is_struct_elem(child):
                    to_notes(child, page, e, seen)

        for top in list(_note_k_items(root.get("/K"))):
            if _note_is_struct_elem(top):
                to_notes(top, None, root)

        def to_refs(e, page, seen=None):
            seen = set() if seen is None else seen
            key = _note_obj_key(e)
            if key in seen:
                return
            seen.add(key)
            page = e.get("/Pg") or page
            if str(e.get("/S", "")) in ("/Note", "/Reference"):
                return
            new, changed = [], False
            for item in items(e):
                if _note_is_struct_elem(item):
                    to_refs(item, page, seen)
                    new.append(item)
                    continue
                pg, m = mcid_of(item, page)
                found = chars.get((pages.get(pg.objgen), m), []) if pg is not None and m is not None else []
                text = "".join(c["text"] for c in found).strip()
                sp = pg.get("/StructParents") if _is_pdf_dictionary(pg) else None
                if found and sp is not None and marker.fullmatch(text) and max(c["size"] for c in found) < 7:
                    slots = _note_find_parent_tree_array(root, int(sp))
                    if slots is not None and m < len(slots):
                        ref = pdf.make_indirect(pikepdf.Dictionary(
                            Type=N("/StructElem"), S=N("/Reference"), P=e, Pg=pg, K=m))
                        slots[m] = ref
                        new.append(ref)
                        stats["references"] += 1
                        changed = True
                        continue
                new.append(item)
            if changed:
                e["/K"] = pikepdf.Array(new)

        for top in list(_note_k_items(root.get("/K"))):
            if _note_is_struct_elem(top):
                to_refs(top, None)
        _rebuild_unique_id_tree(pdf, root)
        pdf.save(pdf_path)
    return stats

# =============================================================================
# ORIGINAL CELL 3e
# =============================================================================
# =============================================================================
# CELL 3e — LINKS (OBJR + link text), TOC, BOOKMARKS, INLINE URLs
# =============================================================================

def _link_objr_objects(item, output=None, seen=None):
    """Annotation objects referenced by OBJR dictionaries below item."""
    output = [] if output is None else output
    seen = set() if seen is None else seen
    if isinstance(item, pikepdf.Array):
        for child in item:
            _link_objr_objects(child, output, seen)
        return output
    if not _is_pdf_dictionary(item):
        return output
    identity = _note_obj_key(item)
    if identity in seen:
        return output
    seen.add(identity)
    if str(item.get("/Type", "")) == "/OBJR":
        if item.get("/Obj") is not None:
            output.append(item.get("/Obj"))
        return output
    if _note_is_struct_elem(item):
        _link_objr_objects(item.get("/K"), output, seen)
    return output


def _link_elem_contains_annotation(struct_elem, annotation):
    target = _note_obj_key(annotation)
    return any(_note_obj_key(obj) == target for obj in _link_objr_objects(struct_elem.get("/K")))


def _link_get_document_element(nodes, struct_root):
    for node in nodes:
        if str(node["obj"].get("/S", "")) == "/Document":
            return node["obj"]
    for child in _note_k_items(struct_root.get("/K")):
        if _note_is_struct_elem(child):
            return child
    return None


def _link_append_k(parent, child):
    """Append a structure child; keep annotation OBJR references before content."""
    old_k = parent.get("/K")
    is_objr = (_is_pdf_dictionary(child) and str(child.get("/Type", "")) == "/OBJR")
    if is_objr:
        items = _note_k_items(old_k)
        child_key = _note_obj_key(child)
        if not any(_note_obj_key(item) == child_key for item in items):
            first_content = next((i for i, item in enumerate(items)
                                  if not (_is_pdf_dictionary(item) and str(item.get("/Type", "")) == "/OBJR")),
                                 len(items))
            items.insert(first_content, child)
        parent["/K"] = pikepdf.Array(items) if len(items) != 1 else items[0]
    elif old_k is None:
        parent["/K"] = child
    elif isinstance(old_k, pikepdf.Array):
        old_k.append(child)
    else:
        parent["/K"] = pikepdf.Array([old_k, child])
    if _note_is_struct_elem(child):
        child["/P"] = parent


def _link_insert_k(parent, index, child):
    items = _note_k_items(parent.get("/K"))
    if index is None or index < 0 or index > len(items):
        index = len(items)
    items.insert(index, child)
    parent["/K"] = pikepdf.Array(items)
    child["/P"] = parent


def _link_detach_from_parent(child):
    parent = child.get("/P")
    if not _is_pdf_dictionary(parent):
        return False
    items = _note_k_items(parent.get("/K"))
    target = _note_obj_key(child)
    kept = [item for item in items if _note_obj_key(item) != target]
    if len(kept) == len(items):
        return False
    if not kept:
        del parent["/K"]
    else:
        parent["/K"] = pikepdf.Array(kept)
    return True


def _link_make_struct_elem(pdf, role, parent, page_ref, k=None):
    elem = pikepdf.Dictionary(Type=pikepdf.Name("/StructElem"), S=pikepdf.Name(role))
    if parent is not None:
        elem["/P"] = parent
    if page_ref is not None:
        elem["/Pg"] = page_ref
    if k is not None:
        elem["/K"] = k
    return pdf.make_indirect(elem)


def _struct_effective_page(elem):
    node = elem
    for _ in range(256):
        if not _is_pdf_dictionary(node):
            return None
        if node.get("/Pg") is not None:
            return node.get("/Pg")
        node = node.get("/P")
    return None


def _struct_has_mcid(elem):
    for item in _note_k_items(elem.get("/K")):
        if _is_mcid_int(item):
            return True
        if _is_pdf_dictionary(item) and not _note_is_struct_elem(item) and item.get("/MCID") is not None:
            return True
    return False


def _link_collect_text_metadata(pdf_path):
    """Link rectangles + visible labels, page text and existing bookmarks (PyMuPDF)."""
    page_records, existing_bookmarks = [], []
    with pymupdf.open(str(pdf_path)) as fitz_doc:
        try:
            existing_bookmarks = fitz_doc.get_toc(simple=True) or []
        except Exception:
            existing_bookmarks = []
        for page_index in range(fitz_doc.page_count):
            page = fitz_doc.load_page(page_index)
            page_links = []
            for link in page.get_links():
                rect = link.get("from")
                if rect is None:
                    continue
                try:
                    rect = pymupdf.Rect(rect)
                    label = " ".join(page.get_text("text", clip=rect, sort=True).split())
                except Exception:
                    rect, label = None, ""
                page_links.append({"page_index": page_index, "xref": int(link.get("xref", 0) or 0),
                                   "kind": int(link.get("kind", 0) or 0), "rect": rect, "label": label,
                                   "uri": link.get("uri"), "page": link.get("page")})
            top_text = page.get_text("text", clip=pymupdf.Rect(0, 0, page.rect.width, page.rect.height * 0.34), sort=True) or ""
            top_lines = [re.sub(r"\s+", " ", line).strip() for line in top_text.splitlines()]
            page_records.append({"page_index": page_index, "links": page_links,
                                 "top_lines": [line for line in top_lines if line],
                                 "width": float(page.rect.width), "height": float(page.rect.height)})
    return page_records, existing_bookmarks


def _link_build_toc_rows(page_record):
    """Group a TOC page's link annotations by visual baseline."""
    usable = sorted((r for r in page_record["links"] if r.get("rect") is not None),
                    key=lambda r: ((r["rect"].y0 + r["rect"].y1) / 2, r["rect"].x0))
    rows = []
    for record in usable:
        rect = record["rect"]
        center_y = (float(rect.y0) + float(rect.y1)) / 2
        threshold = max(3.0, min(6.0, float(rect.height) * 0.45))
        if rows and abs(center_y - rows[-1]["center_y"]) <= threshold:
            rows[-1]["links"].append(record)
            centers = [(float(r["rect"].y0) + float(r["rect"].y1)) / 2 for r in rows[-1]["links"]]
            rows[-1]["center_y"] = sum(centers) / len(centers)
            rows[-1]["top"] = min(rows[-1]["top"], float(rect.y0))
            rows[-1]["bottom"] = max(rows[-1]["bottom"], float(rect.y1))
        else:
            rows.append({"center_y": center_y, "top": float(rect.y0), "bottom": float(rect.y1), "links": [record]})
    try:
        with pymupdf.open(str(page_record["_pdf_path"])) as doc:
            all_words = doc.load_page(int(page_record["page_index"])).get_text("words", sort=True)
        for row in rows:
            tolerance = max(3.2, (row["bottom"] - row["top"]) * 0.65)
            words = sorted((w for w in all_words if abs(((float(w[1]) + float(w[3])) / 2) - row["center_y"]) <= tolerance),
                           key=lambda w: float(w[0]))
            row["text"] = " ".join(str(w[4]) for w in words).strip()
            row["indent"] = min((float(w[0]) for w in words), default=min(float(r["rect"].x0) for r in row["links"]))
    except Exception:
        for row in rows:
            row["text"] = ""
            row["indent"] = min(float(r["rect"].x0) for r in row["links"])
    return rows


def _link_indent_levels(rows, tolerance=12.0):
    """Hierarchy level (1, 2, ...) from left indents; never jumps more than one level."""
    values = sorted(row.get("indent", 0.0) for row in rows)
    clusters = []
    for value in values:
        if not clusters or value - clusters[-1][-1] > tolerance:
            clusters.append([value])
        else:
            clusters[-1].append(value)
    centers = [sum(c) / len(c) for c in clusters]
    levels, previous = [], 1
    for row in rows:
        nearest = min(range(len(centers)), key=lambda i: abs(centers[i] - row.get("indent", 0.0)))
        level = max(1, min(nearest + 1, previous + 1))
        levels.append(level)
        previous = level
    return levels


def _link_toc_expected_levels_by_page(detected, tolerance=12.0):
    """Compute TOC indentation levels across each continuous multi-page TOC run."""
    result = {}
    page_indexes = sorted(detected)
    runs, current = [], []
    for page_index in page_indexes:
        if current and page_index != current[-1] + 1:
            runs.append(current)
            current = []
        current.append(page_index)
    if current:
        runs.append(current)
    for run in runs:
        flattened = [(pi, entry) for pi in run for entry in detected[pi]]
        levels = _link_indent_levels([entry for _pi, entry in flattened], tolerance=tolerance)
        cursor = 0
        for pi in run:
            count = len(detected[pi])
            result[pi] = levels[cursor:cursor + count]
            cursor += count
    return result


def _link_is_toc_heading(page_record):
    heading_re = re.compile(r"^(?:table\s+of\s+contents|contents)(?:\s+continued)?$", re.IGNORECASE)
    return any(heading_re.fullmatch(line.strip(" :.-")) for line in page_record["top_lines"][:8])


def _link_heading_bookmarks(nodes, chars_by_key):
    """Bookmark candidates from existing H/H1-H6 elements."""
    candidates = []
    for node in nodes:
        role = str(node["obj"].get("/S", ""))
        if role not in ("/H", "/H1", "/H2", "/H3", "/H4", "/H5", "/H6"):
            continue
        entries = sorted(set(node.get("entries", [])))
        if not entries:
            continue
        chars = _note_chars_for_entries(entries, chars_by_key)
        if not chars:
            continue
        text = re.sub(r"\s+", " ", _note_chars_text(chars)).strip()
        if not text or len(text) > 180:
            continue
        candidates.append({"level": 1 if role == "/H" else int(role[-1]), "title": text,
                           "page": entries[0][0] + 1, "top": min(float(c.get("top", 0)) for c in chars)})
    candidates.sort(key=lambda item: (item["page"], item["top"]))
    deduped, seen, previous_level = [], set(), 1
    for item in candidates:
        key = (item["page"], item["title"].casefold())
        if key in seen:
            continue
        seen.add(key)
        item["level"] = max(1, min(int(item["level"]), previous_level + 1))
        previous_level = item["level"]
        deduped.append(item)
    if deduped:
        min_level = min(item["level"] for item in deduped)
        for item in deduped:
            item["level"] = max(1, item["level"] - min_level + 1)
    return deduped


# ---------- link text association ----------
def _link_char_maps(pdf_path, glyph_index=None):
    """Build page/MCID glyph maps, reusing a fresh shared index when supplied."""
    if glyph_index is not None:
        result = {page_index: {} for page_index in range(glyph_index.page_count)}
        for (page_index, mcid), glyphs in glyph_index.chars.items():
            result.setdefault(page_index, {})[int(mcid)] = glyphs
        return result
    result = {}
    with pdfplumber.open(str(pdf_path)) as doc:
        for index, page in enumerate(doc.pages):
            by_mcid = {}
            for c in page.chars:
                if c.get("mcid") is None:
                    continue
                try:
                    by_mcid.setdefault(int(c["mcid"]), []).append(c)
                except Exception:
                    pass
            result[index] = by_mcid
    return result


def _link_mcids_in_rect(page_chars, rect, threshold=0.6, pad=1.5):
    """MCIDs whose visible glyph centres lie mostly inside the link rectangle."""
    x0, y0, x1, y1 = rect.x0 - pad, rect.y0 - pad, rect.x1 + pad, rect.y1 + pad
    hits = []
    for mcid, chars in page_chars.items():
        visible = [c for c in chars if str(c.get("text", "")).strip()]
        if not visible:
            continue
        inside = sum(1 for c in visible
                     if x0 <= (float(c["x0"]) + float(c["x1"])) / 2 <= x1
                     and y0 <= (float(c["top"]) + float(c["bottom"])) / 2 <= y1)
        if inside / len(visible) >= threshold:
            hits.append(mcid)
    return hits


def _link_find_k_index(owner, mcid, page_key):
    owner_page = _struct_effective_page(owner)
    for index, item in enumerate(_note_k_items(owner.get("/K"))):
        if _is_mcid_int(item):
            if int(item) == mcid and _note_obj_key(owner_page) == page_key:
                return index, item
        elif (_is_pdf_dictionary(item) and not _note_is_struct_elem(item)
              and item.get("/MCID") is not None and item.get("/Stm") is None
              and int(item["/MCID"]) == mcid and _note_obj_key(item.get("/Pg") or owner_page) == page_key):
            return index, item
    return None, None


def _link_visible_text_for_rects(rects, chars_by_mcid):
    """Recover text covered by one or more discontiguous annotation rectangles."""
    rects = [rect for rect in (rects or []) if rect is not None]
    if not rects:
        return ""
    glyphs = []
    for group in chars_by_mcid.values():
        for glyph in group:
            try:
                cx = (float(glyph.get("x0", 0)) + float(glyph.get("x1", 0))) / 2
                cy = (float(glyph.get("top", 0)) + float(glyph.get("bottom", 0))) / 2
                if any(float(rect.x0) - 1.5 <= cx <= float(rect.x1) + 1.5
                       and float(rect.y0) - 1.5 <= cy <= float(rect.y1) + 1.5
                       for rect in rects):
                    glyphs.append(glyph)
            except Exception:
                continue
    if not glyphs:
        return ""
    lines = []
    for glyph in sorted(glyphs, key=lambda item: (float(item.get("top", 0)), float(item.get("x0", 0)))):
        top = float(glyph.get("top", 0))
        line = next((item for item in reversed(lines[-4:]) if abs(top - item["top"]) <= 2.2), None)
        if line is None:
            line = {"top": top, "glyphs": []}
            lines.append(line)
        line["glyphs"].append(glyph)
        line["top"] = sum(float(item.get("top", 0)) for item in line["glyphs"]) / len(line["glyphs"])
    return "\n".join("".join(str(g.get("text", "")) for g in sorted(line["glyphs"], key=lambda item: float(item.get("x0", 0))))
                     for line in sorted(lines, key=lambda item: item["top"])).strip()


def _link_contiguous_ranges(indices):
    """Convert sorted glyph indices into half-open contiguous ranges."""
    values = sorted(set(int(value) for value in indices))
    if not values:
        return []
    ranges = []
    start = previous = values[0]
    for value in values[1:]:
        if value == previous + 1:
            previous = value
            continue
        ranges.append((start, previous + 1))
        start = previous = value
    ranges.append((start, previous + 1))
    return ranges


def _link_glyph_is_inside_rects(glyph, rects, pad=1.5):
    try:
        cx = (float(glyph.get("x0", 0)) + float(glyph.get("x1", 0))) / 2
        cy = (float(glyph.get("top", 0)) + float(glyph.get("bottom", 0))) / 2
        return any(float(rect.x0) - pad <= cx <= float(rect.x1) + pad
                   and float(rect.y0) - pad <= cy <= float(rect.y1) + pad
                   for rect in rects)
    except Exception:
        return False


def _link_lowest_common_struct_parent(owners):
    """Return the nearest common structure ancestor for a set of MCID owners."""
    chains = []
    for owner in owners:
        chain, current, seen = [], owner, set()
        while _note_is_struct_elem(current):
            key = _note_obj_key(current)
            if key in seen:
                break
            seen.add(key)
            chain.append(current)
            current = current.get("/P")
        chains.append(chain)
    if not chains:
        return None
    return next((node for node in chains[0]
                 if all(any(_note_obj_key(other) == _note_obj_key(node) for other in chain)
                        for chain in chains[1:])), None)


def _link_collect_mcid_objr_payload(item):
    """Collect MCID references and whether a structure subtree contains OBJRs."""
    mcids, has_objr, seen = set(), False, set()
    def walk(value):
        nonlocal has_objr
        if isinstance(value, pikepdf.Array):
            for child in value:
                walk(child)
        elif _is_mcid_int(value):
            mcids.add(int(value))
        elif _is_pdf_dictionary(value):
            key = _note_obj_key(value)
            if key in seen:
                return
            seen.add(key)
            item_type = str(value.get("/Type", ""))
            if item_type == "/OBJR":
                has_objr = True
            elif value.get("/MCID") is not None:
                mcids.add(int(value.get("/MCID")))
            elif _note_is_struct_elem(value):
                walk(value.get("/K"))
    walk(item)
    return mcids, has_objr


def _link_wrap_annotation_content(pdf, page, rect, page_chars, parent_mapping, node_order,
                                  structure_editor=None, rects=None, report=None):
    """Create a Link owner for the visible glyphs under one/more annotation rects.

    Unlike the old implementation, this safely splits a mixed MCID when only part
    of its glyph sequence is clickable (for example, "Phone: 833-730-3958" plus a
    linked date in the same marked-content run). The non-link glyphs remain with
    their original owner and content order.
    """
    struct_parents = page.obj.get("/StructParents")
    if struct_parents is None or rect is None:
        return None
    rects = [value for value in (rects or [rect]) if value is not None]
    if not rects:
        return None
    page_key = _note_obj_key(page.obj)
    page_index = None
    if structure_editor is not None:
        page_index = structure_editor.index_of_key.get(page_key)
        slots = structure_editor.slots(page_index) if page_index is not None else None
        glyph_source = structure_editor.chars
    else:
        slots = parent_mapping.get(int(struct_parents))
        glyph_source = {}
    if not isinstance(slots, pikepdf.Array):
        return None

    candidates = []
    for mcid, fallback_glyphs in page_chars.items():
        try:
            mcid = int(mcid)
        except Exception:
            continue
        glyphs = (glyph_source.get((page_index, mcid)) if page_index is not None else None) or fallback_glyphs
        selected = [index for index, glyph in enumerate(glyphs)
                    if _link_glyph_is_inside_rects(glyph, rects)]
        if not selected or mcid < 0 or mcid >= len(slots):
            continue
        owner = slots[mcid]
        if not _note_is_struct_elem(owner) or str(owner.get("/S", "")) in ("/Link", "/Reference"):
            continue
        kindex, kitem = _link_find_k_index(owner, mcid, page_key)
        if kindex is None:
            continue
        visible_count = sum(1 for glyph in glyphs if str(glyph.get("text", "")).strip())
        selected_visible = sum(1 for index in selected if str(glyphs[index].get("text", "")).strip())
        if not visible_count or not selected_visible:
            continue
        candidates.append((node_order.get(_note_obj_key(owner), 10 ** 9), kindex, owner,
                           mcid, kitem, selected, len(selected) < len(glyphs)))
    if not candidates:
        return None

    candidates.sort(key=lambda item: (item[0], item[1]))
    # Some taggers split one inline link between a cell's direct MCIDs and a
    # child Span (often a Span carrying /ActualText for an acronym). If every
    # owner shares the same TD/TH/P ancestor, combine the complete source items
    # under one Link at that ancestor. Move the whole Span wrapper rather than
    # flattening it, so /ActualText and its ParentTree ownership survive.
    owner_keys = {_note_obj_key(item[2]) for item in candidates}
    if len(owner_keys) > 1:
        common_parent = _link_lowest_common_struct_parent([item[2] for item in candidates])
        common_role = str(common_parent.get("/S", "")) if _note_is_struct_elem(common_parent) else ""
        if common_role in ("/TD", "/TH", "/P") and not any(item[6] for item in candidates):
            parent_items = _note_k_items(common_parent.get("/K"))
            branch_by_key = {}
            safe_multi_owner = True
            for item in candidates:
                _order, _kindex, owner, mcid, kitem, _selected, _partial = item
                if _note_obj_key(owner) == _note_obj_key(common_parent):
                    branch = kitem
                    branch_kind = "direct"
                else:
                    branch = owner
                    while _note_is_struct_elem(branch.get("/P")) and _note_obj_key(branch.get("/P")) != _note_obj_key(common_parent):
                        branch = branch.get("/P")
                    if (_note_obj_key(branch.get("/P")) != _note_obj_key(common_parent)
                            or str(branch.get("/S", "")) != "/Span"):
                        safe_multi_owner = False
                        break
                    branch_kind = "wrapper"
                    # A wrapper is moved whole only when every MCID it owns is
                    # represented by a fully selected candidate. This preserves
                    # /ActualText and prevents moving unrelated inline text.
                    branch_mcids, branch_has_objr = _link_collect_mcid_objr_payload(branch.get("/K"))
                    # The branch must contain no annotation objects and no
                    # unselected text MCIDs. It is safe to move as one unit.
                    if branch_has_objr or not branch_mcids or not branch_mcids.issubset(
                            {c[3] for c in candidates if not c[6]}):
                        safe_multi_owner = False
                        break
                branch_key = (_note_obj_key(branch) if branch_kind == "wrapper"
                              else ("direct", _kindex, mcid))
                entry = branch_by_key.setdefault(branch_key, {"branch": branch, "kind": branch_kind,
                                                               "mcids": set(), "sort_index": None})
                entry["mcids"].add(mcid)
                try:
                    if branch_kind == "direct":
                        branch_index = next(i for i, child in enumerate(parent_items)
                                            if (child is kitem or
                                                (_is_mcid_int(child) and _is_mcid_int(kitem) and int(child) == int(kitem)) or
                                                (_is_pdf_dictionary(child) and _is_pdf_dictionary(kitem)
                                                 and _note_obj_key(child) == _note_obj_key(kitem))))
                    else:
                        branch_index = next(i for i, child in enumerate(parent_items)
                                            if _is_pdf_dictionary(child) and _note_obj_key(child) == _note_obj_key(branch))
                except StopIteration:
                    safe_multi_owner = False
                    break
                entry["sort_index"] = branch_index
            if safe_multi_owner and branch_by_key:
                ordered_entries = sorted(branch_by_key.values(), key=lambda value: value["sort_index"])
                link = _link_make_struct_elem(pdf, "/Link", common_parent, page.obj, pikepdf.Array())
                link_k = []
                selected_indices = {entry["sort_index"] for entry in ordered_entries}
                first_index = min(selected_indices)
                rebuilt_parent_k = []
                for parent_index, child in enumerate(parent_items):
                    if parent_index == first_index:
                        rebuilt_parent_k.append(link)
                    if parent_index in selected_indices:
                        entry = next(value for value in ordered_entries if value["sort_index"] == parent_index)
                        if entry["kind"] == "wrapper":
                            entry["branch"]["/P"] = link
                            link_k.append(entry["branch"])
                        else:
                            link_k.append(child)
                            for mcid in entry["mcids"]:
                                if 0 <= mcid < len(slots):
                                    slots[mcid] = link
                        continue
                    rebuilt_parent_k.append(child)
                link["/K"] = pikepdf.Array(link_k)
                common_parent["/K"] = pikepdf.Array(rebuilt_parent_k)
                structure_editor.tree[int(struct_parents)] = slots
                structure_editor.tree_dirty = True
                if report is not None:
                    report["link_text_mcids_rehomed"] = report.get("link_text_mcids_rehomed", 0) + len(candidates)
                    report["link_multi_owner_same_cell_links_repaired"] = report.get(
                        "link_multi_owner_same_cell_links_repaired", 0) + 1
                    report.setdefault("link_multi_owner_details", []).append({
                        "page": page_index + 1 if page_index is not None else None,
                        "mcids": [item[3] for item in candidates], "common_parent_role": common_role,
                        "preserved_span_wrappers": sum(1 for entry in ordered_entries if entry["kind"] == "wrapper"),
                    })
                return link
        if report is not None:
            report.setdefault("link_text_spans_with_multiple_owners", []).append({
                "page": page_index + 1 if page_index is not None else None,
                "mcids": [item[3] for item in candidates],
                "reason": "Clickable glyphs have no safe shared TD/TH/P owner; unrelated structure owners were kept separate."})

    # If there is no safe shared inline parent, keep independent structure
    # owners separate rather than moving content across table cells.
    primary_owner = candidates[0][2]
    same_owner = [item for item in candidates if _note_obj_key(item[2]) == _note_obj_key(primary_owner)]
    candidates = same_owner

    link = _link_make_struct_elem(pdf, "/Link", primary_owner, page.obj, pikepdf.Array())
    inserted = False
    moved_count = 0
    split_count = 0
    for _order, _old_index, owner, mcid, kitem, selected, is_partial in candidates:
        if is_partial:
            if structure_editor is None or page_index is None:
                continue
            cuts = [(start, end, link) for start, end in _link_contiguous_ranges(selected)]
            try:
                ok = structure_editor.apply_split(page_index, mcid, cuts, attach_targets=not inserted)
            except Exception as exc:
                ok = False
                if report is not None:
                    report.setdefault("link_partial_mcid_split_failures", []).append({
                        "page": page_index + 1, "mcid": mcid, "error": f"{type(exc).__name__}: {exc}"})
            if ok:
                inserted = True
                split_count += 1
                moved_count += 1
            elif report is not None:
                report.setdefault("link_partial_mcid_split_failures", []).append({
                    "page": page_index + 1, "mcid": mcid,
                    "error": "Marked-content stream cannot be safely split at glyph boundaries; original tag retained."})
            continue

        index, current_item = _link_find_k_index(owner, mcid, page_key)
        if index is None:
            continue
        items = _note_k_items(owner.get("/K"))
        if not inserted:
            items[index] = link
            inserted = True
        else:
            del items[index]
        owner["/K"] = pikepdf.Array(items) if items else pikepdf.Array()
        _link_append_k(link, current_item)
        slots[mcid] = link
        moved_count += 1

    if not inserted or moved_count == 0:
        return None
    if report is not None:
        report["link_text_mcids_rehomed"] = report.get("link_text_mcids_rehomed", 0) + moved_count
        report["link_partial_mcids_split"] = report.get("link_partial_mcids_split", 0) + split_count
    if structure_editor is not None:
        structure_editor.tree[int(struct_parents)] = slots
        structure_editor.tree_dirty = True
    return link
    """Create a <Link> that owns the MCIDs under the annotation (ParentTree updated)."""
    struct_parents = page.obj.get("/StructParents")
    if struct_parents is None or rect is None:
        return None
    slots = parent_mapping.get(int(struct_parents))
    if not isinstance(slots, pikepdf.Array):
        return None
    page_key = _note_obj_key(page.obj)
    moves = []
    for mcid in _link_mcids_in_rect(page_chars, rect):
        if mcid < 0 or mcid >= len(slots):
            continue
        visible = [c for c in page_chars.get(mcid, []) if str(c.get("text", "")).strip()]
        inside = [c for c in visible if (rect.x0 - 1.5 <= (float(c["x0"]) + float(c["x1"])) / 2 <= rect.x1 + 1.5
                                         and rect.y0 - 1.5 <= (float(c["top"]) + float(c["bottom"])) / 2 <= rect.y1 + 1.5)]
        if not visible or len(inside) != len(visible):
            # A single MCID can include body text outside the clickable rectangle.
            # Leave it intact; the TOC pass can split it using the full visible row geometry.
            continue
        owner = slots[mcid]
        if not _note_is_struct_elem(owner) or str(owner.get("/S", "")) in ("/Link", "/Reference"):
            continue
        index, item = _link_find_k_index(owner, mcid, page_key)
        if index is not None:
            moves.append((node_order.get(_note_obj_key(owner), 10 ** 9), index, owner, item, mcid))
    if not moves:
        return None
    moves.sort(key=lambda move: (move[0], move[1]))
    first_owner, first_index = moves[0][2], moves[0][1]
    first_key = _note_obj_key(first_owner)
    link = _link_make_struct_elem(pdf, "/Link", first_owner, page.obj, pikepdf.Array())
    removals = {}
    for _o, index, owner, _i, _m in moves:
        removals.setdefault(_note_obj_key(owner), [owner, set()])[1].add(index)
    for key, (owner, indices) in removals.items():
        new_items = []
        for index, item in enumerate(_note_k_items(owner.get("/K"))):
            if key == first_key and index == first_index:
                new_items.append(link)
            if index not in indices:
                new_items.append(item)
        owner["/K"] = pikepdf.Array(new_items)
    for _o, _i, _w, item, mcid in moves:
        if _is_mcid_int(item):
            link["/K"].append(int(item))
        else:
            if item.get("/Pg") is None:
                item["/Pg"] = page.obj
            link["/K"].append(item)
        slots[mcid] = link
    return link


_TOC_ANCHOR_ROLES = {"/P", "/Span", "/Lbl", "/LBody", "/LI", "/L", "/Link", "/Reference",
                     "/TD", "/TH", "/TR", "/THead", "/TBody", "/TFoot", "/Table"}


def _link_toc_anchor(link_elem, document_elem):
    """Insert point for a TOC: before the outermost P/L/Table holding the first row."""
    child, parent = link_elem, link_elem.get("/P")
    while _note_is_struct_elem(parent) and str(parent.get("/S", "")) in _TOC_ANCHOR_ROLES:
        child, parent = parent, parent.get("/P")
    if not _note_is_struct_elem(parent):
        return document_elem, None
    target = _note_obj_key(child)
    for index, item in enumerate(_note_k_items(parent.get("/K"))):
        if _note_obj_key(item) == target:
            return parent, index
    return parent, None


def _link_create_annotations_for_orphan_link_elements(pdf, nodes, chars_by_page,
                                                       parent_mapping, next_key, report):
    """Create URI annotations for pre-existing tagged Link elements with visible URL text but no OBJR."""
    created = 0
    for node in nodes:
        elem = node.get("obj")
        if not _note_is_struct_elem(elem) or str(elem.get("/S", "")) != "/Link":
            continue
        if _link_objr_objects(elem.get("/K")):
            continue
        entries_by_page = {}
        for page_index, mcid in node.get("entries", []):
            entries_by_page.setdefault(int(page_index), []).extend(chars_by_page.get(int(page_index), {}).get(int(mcid), []))
        made_for_elem = False
        for page_index, glyphs in sorted(entries_by_page.items()):
            if page_index < 0 or page_index >= len(pdf.pages):
                continue
            page = pdf.pages[page_index]
            visible_targets = _link_glyph_url_spans(glyphs)
            if len(visible_targets) > 1:
                report.setdefault("link_struct_elements_with_multiple_visible_targets", []).append({
                    "page": page_index + 1,
                    "targets": [value for value, _glyphs in visible_targets],
                    "reason": "One existing Link structure element contains multiple distinct visible destinations; separate Link ownership cannot be inferred safely.",
                })
                continue
            for visible_url, url_glyphs in visible_targets:
                href = _link_normalize_destination_candidate(visible_url)
                if not href:
                    continue
                rect = _link_pdf_rect_from_glyphs(page, url_glyphs)
                page_annots = page.obj.get("/Annots")
                annots = list(page_annots) if isinstance(page_annots, pikepdf.Array) else []
                overlap = any(
                    _is_pdf_dictionary(annot)
                    and str(annot.get("/Subtype", "")) == "/Link"
                    and annot.get("/Rect") is not None
                    and _link_rects_overlap_pdf(rect, annot.get("/Rect"))
                    for annot in annots
                )
                if overlap:
                    report.setdefault("link_tagged_text_existing_annotation_overlap", []).append({
                        "page": page_index + 1, "url": href,
                        "reason": "An existing Link annotation overlaps this tagged URL; no duplicate annotation created."})
                    continue
                if not isinstance(page_annots, pikepdf.Array):
                    page_annots = pikepdf.Array()
                    page.obj["/Annots"] = page_annots
                annot = pdf.make_indirect(pikepdf.Dictionary(
                    Type=pikepdf.Name("/Annot"), Subtype=pikepdf.Name("/Link"),
                    Rect=pikepdf.Array(rect), Border=pikepdf.Array([0, 0, 0]), F=4,
                    P=page.obj, Contents=pikepdf.String(visible_url),
                    StructParent=int(next_key),
                    A=pikepdf.Dictionary(S=pikepdf.Name("/URI"), URI=pikepdf.String(href))))
                page_annots.append(annot)
                page.obj["/Tabs"] = pikepdf.Name("/S")
                _link_append_k(elem, pikepdf.Dictionary(Type=pikepdf.Name("/OBJR"), Obj=annot, Pg=page.obj))
                report["link_annotations_seen"] = report.get("link_annotations_seen", 0) + 1
                report["link_annotations_tagged"] = report.get("link_annotations_tagged", 0) + 1
                report["link_elements_existing"] = report.get("link_elements_existing", 0) + 1
                parent_mapping[int(next_key)] = elem
                report["link_uri_annotations_created_from_existing_tagged_links"] = report.get(
                    "link_uri_annotations_created_from_existing_tagged_links", 0) + 1
                report.setdefault("link_uri_annotations_created_detail", []).append({
                    "page": page_index + 1, "uri": href, "source": "existing_Link_StructElem_visible_text"})
                next_key += 1
                created += 1
                made_for_elem = True
        if not made_for_elem and not _link_objr_objects(elem.get("/K")):
            report.setdefault("link_struct_elements_without_annotation", []).append({
                "role": "Link", "text": _note_chars_text(_note_chars_for_entries(node.get("entries", []),
                                                                            {(pi, mcid): chars for pi, by_mcid in chars_by_page.items() for mcid, chars in by_mcid.items()}))[:160],
                "reason": "Existing Link structure element has no OBJR and no safely detectable URL text."})
    return next_key, created


def _link_elem_has_mcid_content(item, seen=None):
    """True only when a Link subtree owns marked-content text, not just an OBJR."""
    seen = set() if seen is None else seen
    if isinstance(item, pikepdf.Array):
        return any(_link_elem_has_mcid_content(child, seen) for child in item)
    if _is_mcid_int(item):
        return True
    if not _is_pdf_dictionary(item):
        return False
    key = _note_obj_key(item)
    if key in seen:
        return False
    seen.add(key)
    item_type = str(item.get("/Type", ""))
    if item_type == "/OBJR":
        return False
    if item.get("/MCID") is not None and item.get("/Stm") is None:
        return True
    if _note_is_struct_elem(item):
        return _link_elem_has_mcid_content(item.get("/K"), seen)
    return False


def _link_remove_objr_for_annotation(link_elem, annotation):
    """Remove one annotation OBJR and prune only wrappers made empty by that removal."""
    target = _note_obj_key(annotation)
    preservable_keys = ("/Alt", "/ActualText", "/A", "/Lang", "/ID", "/T", "/E", "/C", "/AF", "/NS")

    def has_preservable_metadata(elem):
        return any(elem.get(key) is not None for key in preservable_keys)

    def prune(value):
        if isinstance(value, pikepdf.Array):
            kept, removed = [], 0
            for child in value:
                new_child, keep, count = prune(child)
                removed += count
                if keep:
                    kept.append(new_child)
            return pikepdf.Array(kept), bool(kept), removed
        if not _is_pdf_dictionary(value):
            return value, value is not None, 0
        if str(value.get("/Type", "")) == "/OBJR":
            obj = value.get("/Obj")
            if obj is not None and _note_obj_key(obj) == target:
                return None, False, 1
            return value, True, 0
        if _note_is_struct_elem(value):
            old_k = value.get("/K")
            new_k, keep_k, removed = prune(old_k)
            if removed:
                if keep_k:
                    value["/K"] = new_k
                elif "/K" in value:
                    del value["/K"]
            has_k = bool(_note_k_items(value.get("/K")))
            if removed and not has_k and not has_preservable_metadata(value):
                # A P/Span wrapper that contained only the moved OBJR is now dead.
                # Removing it prevents an empty Link -> P -> Link shell in Acrobat.
                return None, False, removed + 1
            return value, True, removed
        return value, True, 0

    new_k, keep_k, removed = prune(link_elem.get("/K"))
    if removed:
        if keep_k:
            link_elem["/K"] = new_k
        elif "/K" in link_elem:
            del link_elem["/K"]
    return removed


def _link_annotation_uri_key(annotation):
    """Return an exact normalized URI key for grouping wrapped annotation rectangles."""
    action = annotation.get("/A") if _is_pdf_dictionary(annotation) else None
    if not _is_pdf_dictionary(action) or str(action.get("/S", "")) != "/URI":
        return None
    uri = str(action.get("/URI") or "").strip()
    return uri.casefold() if uri else None


def _link_annotation_pdf_rect(annotation):
    """Normalize a PDF annotation rectangle to (x0, y0, x1, y1)."""
    try:
        x0, y0, x1, y1 = (float(value) for value in annotation.get("/Rect"))
        return min(x0, x1), min(y0, y1), max(x0, x1), max(y0, y1)
    except Exception:
        return None


def _link_annotation_rects_are_adjacent(a, b, max_vertical_gap=2.5, min_horizontal_overlap=0.20):
    """True when same-URI annotation rectangles form adjacent lines of one wrapped link."""
    ax0, ay0, ax1, ay1 = a
    bx0, by0, bx1, by1 = b
    overlap_x = max(0.0, min(ax1, bx1) - max(ax0, bx0))
    min_width = max(1.0, min(ax1 - ax0, bx1 - bx0))
    y_overlap = max(0.0, min(ay1, by1) - max(ay0, by0))
    vertical_gap = max(0.0, max(ay0, by0) - min(ay1, by1))
    return overlap_x / min_width >= min_horizontal_overlap and (
        y_overlap > 0.0 or vertical_gap <= max_vertical_gap
    )


def _link_build_annotation_groups(annotations):
    """Group same-URI annotation rectangles that touch/overlap as wrapped link lines.

    Repeated destinations at different parts of a page remain separate. The mapping
    is object-keyed so indirect annotation identity is retained in pikepdf.
    """
    by_uri = {}
    for annotation in annotations:
        uri_key = _link_annotation_uri_key(annotation)
        rect = _link_annotation_pdf_rect(annotation)
        if uri_key and rect:
            by_uri.setdefault(uri_key, []).append((annotation, rect))
    result = {}
    group_index = 0
    for uri_key, items in by_uri.items():
        remaining = set(range(len(items)))
        while remaining:
            seed = min(remaining)
            component = {seed}
            frontier = [seed]
            remaining.remove(seed)
            while frontier:
                current = frontier.pop()
                neighbours = [candidate for candidate in list(remaining)
                              if _link_annotation_rects_are_adjacent(items[current][1], items[candidate][1])]
                for candidate in neighbours:
                    remaining.remove(candidate)
                    component.add(candidate)
                    frontier.append(candidate)
            rects = [items[index][1] for index in component]
            rects.sort(key=lambda rect: ((rect[1] + rect[3]) / 2, rect[0]))
            union_rect = (min(rect[0] for rect in rects), min(rect[1] for rect in rects),
                          max(rect[2] for rect in rects), max(rect[3] for rect in rects))
            group_key = (uri_key, group_index)
            group_index += 1
            for index in component:
                annotation = items[index][0]
                result[_note_obj_key(annotation)] = {
                    "key": group_key, "rect_pdf": union_rect, "rects_pdf": list(rects),
                    "group_size": len(component), "uri_key": uri_key,
                }
    return result


def _link_tag_link_annotations_and_toc(pdf_path, page_records, report, tag_visual_toc=True,
                                       glyph_index=None, create_missing_url_links=True):
    """Give each link annotation a <Link> (text + OBJR) and build the TOC structure."""
    pdf_path = Path(pdf_path).resolve()
    temp_pdf = pdf_path.with_name(pdf_path.stem + "_links_toc_tmp.pdf")
    link_elem_by_xref = {}
    toc_page_indices = set(_link_detect_toc_pages(pdf_path)) if tag_visual_toc else set()
    chars_by_page = _link_char_maps(pdf_path, glyph_index=glyph_index)

    with pikepdf.Pdf.open(pdf_path) as pdf:
        struct_root = pdf.Root.get("/StructTreeRoot")
        if not _is_pdf_dictionary(struct_root):
            report["warnings"].append("No /StructTreeRoot exists; Link/TOC tags were not created.")
            return link_elem_by_xref
        page_index_by_key = {_note_obj_key(page.obj): i for i, page in enumerate(pdf.pages)}
        nodes, seen_nodes = [], set()
        for root_item in _note_k_items(struct_root.get("/K")):
            _note_collect_tree_nodes(root_item, None, page_index_by_key, nodes, seen_nodes)
        node_order = {_note_obj_key(node["obj"]): i for i, node in enumerate(nodes)}
        document_elem = _link_get_document_element(nodes, struct_root)
        if document_elem is None:
            report["warnings"].append("No Document structure element was found; Link annotations left unchanged.")
            return link_elem_by_xref

        parent_mapping = _link_flatten_parent_tree(struct_root.get("/ParentTree"))
        # Reuse the MCID-safe content-stream editor for partial link-text ownership.
        # Its ParentTree mapping is shared with the annotation remapping below.
        structure_editor = _T1Doc(pdf, pdf_path, glyph_index=glyph_index)
        structure_editor.tree = parent_mapping
        next_key = max(max(parent_mapping.keys(), default=-1) + 1, int(struct_root.get("/ParentTreeNextKey", 0) or 0))
        existing_link_by_obj = {}
        for node in nodes:
            if str(node["obj"].get("/S", "")) == "/Link":
                for obj in _link_objr_objects(node["obj"].get("/K")):
                    existing_link_by_obj[_note_obj_key(obj)] = node["obj"]

        parent_tree_changed = False
        logical_link_elements = {}
        for page_index, page in enumerate(pdf.pages):
            link_by_xref = {int(r.get("xref", 0)): r for r in page_records[page_index]["links"] if int(r.get("xref", 0) or 0) > 0}
            annots = page.obj.get("/Annots")
            if not isinstance(annots, pikepdf.Array):
                continue
            page_link_annots = [a for a in annots if _is_pdf_dictionary(a) and str(a.get("/Subtype", "")) == "/Link"]
            annotation_groups = _link_build_annotation_groups(page_link_annots)
            for annot in annots:
                if not _is_pdf_dictionary(annot) or str(annot.get("/Subtype", "")) != "/Link":
                    continue
                report["link_annotations_seen"] += 1
                objgen = tuple(getattr(annot, "objgen", (0, 0)))
                xref = int(objgen[0]) if objgen and objgen != (0, 0) else 0
                record = link_by_xref.get(xref)
                group_info = annotation_groups.get(_note_obj_key(annot))
                logical_group_key = (page_index, group_info["key"]) if group_info else None
                label = record.get("label", "") if record else ""
                group_top_rects = []
                if group_info:
                    page_top = float(page.mediabox[3])
                    for rx0, ry0, rx1, ry1 in group_info.get("rects_pdf", [group_info["rect_pdf"]]):
                        group_top_rects.append(pymupdf.Rect(rx0, page_top - ry1, rx1, page_top - ry0))
                    grouped_label = _link_visible_text_for_rects(
                        group_top_rects, chars_by_page.get(page_index, {}))
                    if grouped_label:
                        label = grouped_label
                if not label:
                    glyph_rect = record.get("rect") if record is not None else None
                    if group_info:
                        gx0, gy0, gx1, gy1 = group_info["rect_pdf"]
                        glyph_rect = (gx0, float(page.mediabox[3]) - gy1,
                                      gx1, float(page.mediabox[3]) - gy0)
                    if glyph_rect is None and annot.get("/Rect") is not None:
                        # pikepdf rectangles use bottom-left PDF coordinates; the glyph map
                        # uses top-origin coordinates. Convert with the current page bounds.
                        try:
                            ax0, ay0, ax1, ay1 = [float(v) for v in annot.get("/Rect")]
                            page_top = float(page.mediabox[3])
                            glyph_rect = (min(ax0, ax1), page_top - max(ay0, ay1),
                                          max(ax0, ax1), page_top - min(ay0, ay1))
                        except Exception:
                            glyph_rect = None
                    label = _link_visible_text_for_rect(glyph_rect, chars_by_page.get(page_index, {}))
                    if label:
                        report.setdefault("link_annotation_labels_recovered_from_mcid_glyphs", []).append({
                            "page": page_index + 1, "xref": xref, "label": label[:160],
                            "source": "record_rect" if record is not None and record.get("rect") is not None else "annotation_rect"})
                if record is None:
                    report["link_annotations_without_text_mapping"].append(
                        {"page": page_index + 1, "xref": xref, "reason": "No PyMuPDF visible-link record; attempted MCID glyph recovery from annotation rectangle."})
                annotation_link_elem = existing_link_by_obj.get(_note_obj_key(annot))
                link_elem = annotation_link_elem
                match_rect = record.get("rect") if record is not None else None
                match_rects = list(group_top_rects) if group_top_rects else ([match_rect] if match_rect is not None else [])
                if group_info:
                    gx0, gy0, gx1, gy1 = group_info["rect_pdf"]
                    try:
                        match_rect = pymupdf.Rect(gx0, float(page.mediabox[3]) - gy1,
                                                  gx1, float(page.mediabox[3]) - gy0)
                    except Exception:
                        match_rect = None
                if match_rect is None and annot.get("/Rect") is not None:
                    try:
                        ax0, ay0, ax1, ay1 = [float(v) for v in annot.get("/Rect")]
                        page_top = float(page.mediabox[3])
                        match_rect = pymupdf.Rect(min(ax0, ax1), page_top - max(ay0, ay1),
                                                   max(ax0, ax1), page_top - min(ay0, ay1))
                        match_rects = [match_rect]
                    except Exception:
                        match_rect = None
                        match_rects = []
                struct_parent = annot.get("/StructParent")
                mapped_elem = None
                if struct_parent is not None:
                    try:
                        mapped_elem = parent_mapping.get(int(struct_parent))
                    except Exception:
                        mapped_elem = None
                if (link_elem is None and _note_is_struct_elem(mapped_elem)
                        and str(mapped_elem.get("/S", "")) == "/Link"):
                    link_elem = mapped_elem
                # When a URL is split into adjacent line annotations, use one
                # logical Link element for all rectangles. An old per-rectangle
                # OBJR-only shell is detached only after its annotation reference
                # is safely transferred; pre-existing text-bearing Links are kept.
                grouped_link = logical_link_elements.get(logical_group_key) if logical_group_key else None
                if grouped_link is not None and _note_obj_key(grouped_link) != _note_obj_key(link_elem):
                    if link_elem is None:
                        link_elem = grouped_link
                    elif not _link_elem_has_mcid_content(link_elem):
                        old_per_rect_link = link_elem
                        removed_old_objr = _link_remove_objr_for_annotation(old_per_rect_link, annot)
                        if removed_old_objr or not _note_k_items(old_per_rect_link.get("/K")):
                            if not _note_k_items(old_per_rect_link.get("/K")):
                                _link_detach_from_parent(old_per_rect_link)
                            link_elem = grouped_link
                            if struct_parent is not None:
                                parent_mapping[int(struct_parent)] = grouped_link
                                parent_tree_changed = True
                            if removed_old_objr:
                                report["link_wrapped_annotation_rects_coalesced"] = report.get(
                                    "link_wrapped_annotation_rects_coalesced", 0) + 1
                link_elem_rehomed = False
                # Existing tagged Link elements often contain only OBJR. In that
                # case Acrobat highlights the annotation but the visible URL/email
                # text remains under TD/P. Rehome the fully-contained MCIDs into a
                # new Link at their original content position, then transfer this
                # annotation's OBJR and StructParent mapping to that Link.
                link_was_parenttree_owner = (
                    _note_is_struct_elem(mapped_elem)
                    and _note_obj_key(mapped_elem) == _note_obj_key(link_elem)
                ) if link_elem is not None and mapped_elem is not None else False
                if (link_elem is not None and match_rect is not None
                        and (_link_elem_contains_annotation(link_elem, annot) or link_was_parenttree_owner)
                        and not _link_elem_has_mcid_content(link_elem)):
                    old_link_elem = link_elem
                    rehomed = _link_wrap_annotation_content(
                        pdf, page, match_rect, chars_by_page.get(page_index, {}),
                        parent_mapping, node_order, structure_editor=structure_editor,
                        rects=match_rects, report=report)
                    if rehomed is not None:
                        removed_objr = _link_remove_objr_for_annotation(old_link_elem, annot)
                        if removed_objr or link_was_parenttree_owner:
                            link_elem = rehomed
                            existing_link_by_obj[_note_obj_key(annot)] = rehomed
                            link_elem_rehomed = True
                            parent_tree_changed = True
                            report["link_existing_empty_elements_rehomed_to_text"] = report.get(
                                "link_existing_empty_elements_rehomed_to_text", 0) + 1
                            report["link_text_associated"] += 1
                            # Remove the now-empty OBJR-only shell so there is one
                            # semantic Link owner, not a visible-text Link plus an
                            # orphan annotation-only Link.
                            if not _note_k_items(old_link_elem.get("/K")):
                                _link_detach_from_parent(old_link_elem)
                            # The original annotation /StructParent key must follow
                            # the rehomed Link, rather than allocating a stale key.
                            if struct_parent is not None:
                                parent_mapping[int(struct_parent)] = rehomed
                        else:
                            report.setdefault("warnings", []).append(
                                f"Page {page_index + 1}, annotation {xref}: visible MCIDs were found but the old OBJR could not be moved; the old Link was retained.")
                if link_elem is None and _note_is_struct_elem(mapped_elem) and str(mapped_elem.get("/S", "")) == "/Link":
                    link_elem = mapped_elem
                if link_elem is None and match_rect is not None:
                    link_elem = _link_find_existing_link_struct_elem(
                        nodes, page_index, match_rect, chars_by_page)
                    if link_elem is not None:
                        report["link_existing_struct_elements_reused"] = report.get("link_existing_struct_elements_reused", 0) + 1

                objr = pikepdf.Dictionary(Type=pikepdf.Name("/OBJR"), Obj=annot, Pg=page.obj)
                if link_elem is None:
                    if mapped_elem is not None:
                        report["link_annotations_conflicting_parenttree"].append(
                            {"page": page_index + 1, "xref": xref, "reason": "StructParent key reused; new key allocated."})
                    link_elem = _link_wrap_annotation_content(
                        pdf, page, match_rect,
                        chars_by_page.get(page_index, {}), parent_mapping, node_order,
                        structure_editor=structure_editor, rects=match_rects, report=report)
                    if link_elem is not None:
                        _link_append_k(link_elem, objr)
                        report["link_text_associated"] += 1
                        parent_tree_changed = True
                    else:
                        link_elem = _link_make_struct_elem(pdf, "/Link", document_elem, page.obj, objr)
                        _link_append_k(document_elem, link_elem)
                        report["link_annotations_without_text_association"].append(
                            {"page": page_index + 1, "xref": xref, "label": label[:120],
                             "reason": "No tagged text under the link rectangle; Link appended to Document."})
                    report["link_elements_created"] += 1
                else:
                    report["link_elements_existing"] += 1
                    if not _link_elem_contains_annotation(link_elem, annot):
                        _link_append_k(link_elem, objr)
                        report["link_objr_repaired"] += 1

                # Preserve source destinations exactly when usable. Only infer a URI
                # from visible text when the source annotation has no destination or
                # has an empty/invalid URI action.
                destination_decision = _link_decide_annotation_destination(annot, label, record.get("uri") if record else None)
                destination_operation = destination_decision.get("operation")
                if destination_operation in {"preserve_direct_destination", "preserve_uri",
                                             "preserve_internal_destination", "preserve_remote_destination"}:
                    report["link_destinations_preserved"] = report.get("link_destinations_preserved", 0) + 1
                    report.setdefault("link_destinations_preserved_detail", []).append({
                        "page": page_index + 1, "xref": xref, "operation": destination_operation,
                        "destination": destination_decision.get("uri")})
                elif (destination_operation == "restore_uri"
                      or (destination_operation in {"create_uri", "repair_uri"} and create_missing_url_links)):
                    uri_action = annot.get("/A")
                    if _is_pdf_dictionary(uri_action) and str(uri_action.get("/S", "")) == "/URI":
                        uri_action["/URI"] = pikepdf.String(destination_decision["uri"])
                    else:
                        annot["/A"] = pikepdf.Dictionary(S=pikepdf.Name("/URI"),
                                                          URI=pikepdf.String(destination_decision["uri"]))
                    if destination_operation == "create_uri":
                        report["link_uri_destinations_created"] = report.get("link_uri_destinations_created", 0) + 1
                    elif destination_operation == "restore_uri":
                        report["link_uri_destinations_restored"] = report.get("link_uri_destinations_restored", 0) + 1
                    else:
                        report["link_uri_destinations_repaired"] = report.get("link_uri_destinations_repaired", 0) + 1
                    report.setdefault("link_uri_destination_changes_detail", []).append({
                        "page": page_index + 1, "xref": xref, "uri": destination_decision["uri"],
                        "operation": destination_operation, "visible_label": label[:160]})
                elif destination_operation == "unresolved":
                    report.setdefault("link_destinations_unresolved", []).append({
                        "page": page_index + 1, "xref": xref, "label": label[:160],
                        "reason": destination_decision.get("reason")})
                elif destination_operation == "preserve_unsupported_action":
                    report.setdefault("link_unsupported_actions_preserved", []).append({
                        "page": page_index + 1, "xref": xref, "reason": destination_decision.get("reason")})

                # Link descriptions belong on the annotation /Contents entry
                # (Acrobat's "Alternate Description for Links"), not /Alt on
                # the Link structure element (which Acrobat exposes as image alt).
                legacy_link_alt = str(link_elem.get("/Alt") or "").strip()
                if not str(annot.get("/Contents") or "").strip():
                    if legacy_link_alt:
                        annot["/Contents"] = pikepdf.String(legacy_link_alt)
                        report["link_contents_migrated_from_struct_alt"] = report.get("link_contents_migrated_from_struct_alt", 0) + 1
                    elif label:
                        annot["/Contents"] = pikepdf.String(label)
                        report["link_contents_added"] += 1
                if legacy_link_alt:
                    del link_elem["/Alt"]
                    report["link_structelem_alt_removed"] = report.get("link_structelem_alt_removed", 0) + 1

                key_to_use = None
                if link_elem_rehomed and struct_parent is not None:
                    key_to_use = int(struct_parent)
                elif struct_parent is not None:
                    try:
                        existing_value = parent_mapping.get(int(struct_parent))
                        if existing_value is None or _note_obj_key(existing_value) == _note_obj_key(link_elem):
                            key_to_use = int(struct_parent)
                    except Exception:
                        key_to_use = None
                if key_to_use is None:
                    while next_key in parent_mapping:
                        next_key += 1
                    key_to_use = next_key
                    next_key += 1
                    annot["/StructParent"] = int(key_to_use)
                    report["link_structparent_keys_added"] += 1
                if parent_mapping.get(key_to_use) is None or _note_obj_key(parent_mapping.get(key_to_use)) != _note_obj_key(link_elem):
                    parent_mapping[key_to_use] = link_elem
                    parent_tree_changed = True
                link_elem_by_xref[xref] = link_elem
                if logical_group_key is not None:
                    current_group_link = logical_link_elements.get(logical_group_key)
                    if current_group_link is None or _note_obj_key(current_group_link) == _note_obj_key(link_elem):
                        logical_link_elements[logical_group_key] = link_elem
                report["link_annotations_tagged"] += 1

        # Flush MCID splits before the ParentTree is rewritten or the visual TOC
        # editor runs. This saves page content streams and keeps all new MCID owners.
        structure_editor.finish()
        for pdf_page in pdf.pages:
            page_sp = pdf_page.obj.get("/StructParents")
            if page_sp is not None and int(page_sp) in structure_editor.tree:
                parent_mapping[int(page_sp)] = structure_editor.tree[int(page_sp)]
        parent_tree_changed = parent_tree_changed or bool(structure_editor.tree_dirty)

        if create_missing_url_links:
            next_key, orphan_url_links_created = _link_create_annotations_for_orphan_link_elements(
                pdf, nodes, chars_by_page, parent_mapping, next_key, report)
            report["link_uri_annotations_created_from_existing_tagged_links"] = (
                report.get("link_uri_annotations_created_from_existing_tagged_links", 0))
            if orphan_url_links_created:
                parent_tree_changed = True
        if parent_tree_changed or struct_root.get("/ParentTree") is None:
            _link_write_parent_tree(pdf, struct_root, parent_mapping)

        # Normalize every existing Link structure element. Annotations receive
        # /Contents; Link StructElems must not carry /Alt, which creates duplicate
        # text in Acrobat's image-alt and link-description fields.
        cleaned_link_keys = set()
        for node in nodes:
            elem = node.get("obj")
            if not _note_is_struct_elem(elem) or str(elem.get("/S", "")) != "/Link":
                continue
            key = _note_obj_key(elem)
            if key in cleaned_link_keys or "/Alt" not in elem:
                continue
            cleaned_link_keys.add(key)
            legacy_alt = str(elem.get("/Alt") or "").strip()
            annotations = _link_objr_objects(elem.get("/K"))
            if legacy_alt:
                for linked_annot in annotations:
                    if not str(linked_annot.get("/Contents") or "").strip():
                        linked_annot["/Contents"] = pikepdf.String(legacy_alt)
                        report["link_contents_migrated_from_struct_alt"] = report.get("link_contents_migrated_from_struct_alt", 0) + 1
                        break
            del elem["/Alt"]
            report["link_structelem_alt_removed"] = report.get("link_structelem_alt_removed", 0) + 1

        # Build TOC semantics from visible text rows, not from hyperlink rectangles.
        if tag_visual_toc and toc_page_indices:
            _link_apply_visual_toc_structure(
                pdf, pdf_path, page_records, report, document_elem, link_elem_by_xref
            )
        pdf.save(temp_pdf)
    if temp_pdf.exists():
        _replace_file_with_retry(temp_pdf, pdf_path)
    return link_elem_by_xref


# ---------- TOC detection and missing TOC links ----------
def _link_group_page_text_lines(page):
    """Visual text lines, merging same-baseline spans across text blocks."""
    raw = []
    for block in page.get_text("dict", sort=True).get("blocks", []):
        for line in block.get("lines", []):
            text = "".join(str(s.get("text", "")) for s in line.get("spans", [])).strip()
            bbox = line.get("bbox")
            if text and bbox and len(bbox) == 4:
                raw.append({"text": text, "x0": float(bbox[0]), "y0": float(bbox[1]),
                            "x1": float(bbox[2]), "y1": float(bbox[3])})
    raw.sort(key=lambda l: (l["y0"], l["x0"]))
    grouped = []
    for line in raw:
        match = next((c for c in reversed(grouped[-4:]) if abs(line["y0"] - c["y0"]) <= 1.8), None)
        if match is None:
            grouped.append({"parts": [(line["x0"], line["text"])], **{k: line[k] for k in ("x0", "y0", "x1", "y1")}})
        else:
            match["parts"].append((line["x0"], line["text"]))
            match["x0"], match["x1"] = min(match["x0"], line["x0"]), max(match["x1"], line["x1"])
            match["y0"], match["y1"] = min(match["y0"], line["y0"]), max(match["y1"], line["y1"])
    result = [{"text": re.sub(r"\s+", " ", " ".join(t for _, t in sorted(g["parts"]))).strip(),
               "x0": g["x0"], "y0": g["y0"], "x1": g["x1"], "y1": g["y1"]} for g in grouped]
    return sorted(result, key=lambda l: (l["y0"], l["x0"]))


_TOC_HEADING_RE = re.compile(r"^\s*(?:TABLE\s+OF\s+CONTENTS|CONTENTS)(?:\s*[(\-–—]?\s*CONTINUED\)?)?\s*$", re.IGNORECASE)
_TOC_COLUMN_RE = re.compile(r"^\s*(?:SHEET|PAGE)S?\s*$", re.IGNORECASE)
# Leaders may be "....", "……", "………..", "· · ·" or a wide gap before the page number.
_TOC_ROW_RE = re.compile(r"^(?P<title>.*?\S)\s*(?:[.\u00b7\u2026\u2022_]{2,}|\u2026|\s{2,})\s*(?P<page>\d{1,4}|[ivxlcdm]{1,8})\s*$", re.I)
_TOC_WEAK_ROW_RE = re.compile(r"^(?P<title>(?:RULE\s+[IVXLCDM]+:?|\d{1,3}\.)\s+.+?)\s+[.\u00b7\u2026]{1,2}\s*(?P<page>\d{1,4}|[ivxlcdm]{1,8})\s*$", re.I)


def _link_parse_toc_entries(page, allow_continuation=False):
    """Rows ending in a printed page/sheet number, below a TOC heading
    (or, on a continuation page, below a 'Sheet'/'Page' column header)."""
    lines = _link_group_page_text_lines(page)
    limit = page.rect.height * 0.36
    heading_index = next((i for i, l in enumerate(lines) if l["y0"] <= limit and _TOC_HEADING_RE.fullmatch(l["text"].strip(" :.-"))), None)
    if heading_index is None and allow_continuation:
        heading_index = next((i for i, l in enumerate(lines) if l["y0"] <= limit and _TOC_COLUMN_RE.fullmatch(l["text"].strip(" :.-"))), None)
    if heading_index is None:
        return []
    pending, entries = [], []
    for line in lines[heading_index + 1:]:
        if line["y0"] > page.rect.height * 0.92:
            break
        text = line["text"].strip()
        if not text or _TOC_COLUMN_RE.fullmatch(text.strip(" :.-")):
            continue
        if re.match(r"^(?:issued|effective|by:)\b", text, re.IGNORECASE):
            break
        if re.fullmatch(r"\d{1,3}\.\s*", text):
            # Keep visible numbered placeholders such as "14." in the TOC.
            # If the preceding and following entries share the same printed
            # sheet/page, infer that destination and link the visible number.
            entries.append({
                "title": text.strip(), "printed_page": None, "indent": float(line["x0"]),
                "rect": pymupdf.Rect(line["x0"], line["y0"], line["x1"], line["y1"]),
                "placeholder": True, "inferred_page_from_neighbors": False,
            })
            pending = []
            continue
        match = _TOC_ROW_RE.match(text)
        if not match:
            # Some TOC rows use a single dot before the page number. Accept this
            # only for explicitly numbered or RULE-prefixed rows to avoid
            # consuming ordinary prose or stray punctuation.
            match = _TOC_WEAK_ROW_RE.match(text)
        if not match:
            pending = (pending + [line])[-3:]
            continue
        title = " ".join([p["text"] for p in pending] + [match.group("title")])
        title = re.sub(r"\s+", " ", re.sub(r"[.\u00b7\u2026]{2,}", " ", title)).strip(" .:;\t")
        if title:
            group = pending + [line]
            page_token = match.group("page")
            printed_page = int(page_token) if page_token.isdigit() else page_token.upper()
            entries.append({"title": title, "printed_page": printed_page,
                            "indent": min(g["x0"] for g in group),
                            "rect": pymupdf.Rect(min(g["x0"] for g in group), min(g["y0"] for g in group),
                                                 max(g["x1"] for g in group), max(g["y1"] for g in group))})
        pending = []

    # A bare numbered placeholder may still be a real visible TOC entry. Infer
    # its target only when both neighboring entries explicitly agree; never
    # guess from a single neighbor.
    for index, entry in enumerate(entries):
        if not entry.get("placeholder") or entry.get("printed_page") is not None:
            continue
        previous = next((entries[j] for j in range(index - 1, -1, -1)
                         if entries[j].get("printed_page") is not None), None)
        following = next((entries[j] for j in range(index + 1, len(entries))
                          if entries[j].get("printed_page") is not None), None)
        if previous and following and previous["printed_page"] == following["printed_page"]:
            entry["printed_page"] = previous["printed_page"]
            entry["inferred_page_from_neighbors"] = True
    return entries


def _link_detect_toc_pages(pdf_path):
    """Return detected TOC pages, retaining short final continuation pages.

    A first TOC page needs at least two rows to reduce false positives. Once a
    TOC has begun, a continuation page with an explicit Page/Sheet column
    heading and even one remaining row is retained.
    """
    found = {}
    with pymupdf.open(str(pdf_path)) as doc:
        previous_was_toc = False
        for page_index, page in enumerate(doc):
            entries = _link_parse_toc_entries(page, allow_continuation=previous_was_toc)
            visual_lines = _link_group_page_text_lines(page)
            has_explicit_heading = any(
                line["y0"] <= page.rect.height * 0.36
                and _TOC_HEADING_RE.fullmatch(line["text"].strip(" :.-"))
                for line in visual_lines
            )
            is_toc = len(entries) >= 2 or (len(entries) >= 1 and (previous_was_toc or has_explicit_heading))
            if is_toc:
                found[page_index] = entries
            previous_was_toc = is_toc
    return found


def _link_normalize_for_match(text):
    text = re.sub(r"\b(?:ORIGINAL|FIRST|SECOND|THIRD|FOURTH|FIFTH|REVISED|SHEET|NO)\b", " ", str(text or "").upper())
    return re.sub(r"[^A-Z0-9]+", "", text)


def _link_find_toc_target(section_id, printed_page, page_header_map, page_labels, page_texts, title):
    page_label_keys = (str(printed_page), str(printed_page).casefold(), str(printed_page).upper())
    label_candidates = []
    for label_key in page_label_keys:
        for page_index in page_labels.get(label_key, []):
            if page_index not in label_candidates:
                label_candidates.append(page_index)
    candidates = (list(page_header_map.get((section_id, printed_page), []))
                  or list(page_header_map.get((None, printed_page), []))
                  or label_candidates)
    if len(candidates) == 1:
        return candidates[0], "unique_sheet_or_page_label"
    if len(candidates) > 1:
        title_norm = _link_normalize_for_match(title)
        scored = []
        for page_index in candidates:
            if title_norm and title_norm in _link_normalize_for_match(page_texts[page_index]):
                score = 1.0
            else:
                stop = {"RULE", "THE", "OF", "AND", "TO"}
                title_tokens = set(re.findall(r"[A-Z0-9]+", str(title).upper())) - stop
                page_tokens = set(re.findall(r"[A-Z0-9]+", str(page_texts[page_index]).upper()))
                score = len(title_tokens & page_tokens) / max(1, len(title_tokens))
            scored.append((score, page_index))
        scored.sort(reverse=True)
        if scored[0][0] >= 0.70 and (len(scored) == 1 or scored[0][0] - scored[1][0] >= 0.12):
            return scored[0][1], "unique_title_match"
    return None, "ambiguous_or_missing_destination"


def _link_plan_missing_toc_annotations(pdf_path):
    """Plan internal links for unlinked TOC rows whose target is unambiguous."""
    plans, toc_bookmarks, unresolved = [], [], []
    toc_pages = _link_detect_toc_pages(pdf_path)
    if not toc_pages:
        return plans, toc_bookmarks, unresolved
    with pymupdf.open(str(pdf_path)) as doc:
        page_texts, page_header_map, page_labels, section_by_page = [], {}, {}, {}
        for page_index, page in enumerate(doc):
            header_text = page.get_text("text", clip=pymupdf.Rect(0, 0, page.rect.width, page.rect.height * 0.20), sort=True) or ""
            page_texts.append(header_text + "\n" + (page.get_text("text", sort=True) or "")[:1600])
            section_match = re.search(r"\bTariff\s+No\.?\s*(\d+)\b", header_text, re.IGNORECASE)
            section_id = int(section_match.group(1)) if section_match else None
            section_by_page[page_index] = section_id
            if page_index in toc_pages:
                continue  # a TOC page is never a TOC target
            # "(?![A-Za-z])" keeps "Sheet No. 36a" from colliding with sheet 36.
            sheet_match = re.search(r"\bSheet\s+No\.?\s*(\d+)\b(?![A-Za-z])", header_text, re.IGNORECASE)
            if sheet_match:
                sheet_no = int(sheet_match.group(1))
                page_header_map.setdefault((section_id, sheet_no), []).append(page_index)
                if section_id is not None:
                    page_header_map.setdefault((None, sheet_no), []).append(page_index)
            try:
                label = str(page.get_label() or "").strip()
                if label:
                    # PDF page-label prefixes can differ in case (for example i, I, iv, IV).
                    for label_key in {label, label.casefold(), label.upper()}:
                        page_labels.setdefault(label_key, []).append(page_index)
            except Exception:
                pass

        for page_index in sorted(toc_pages):
            page = doc.load_page(page_index)
            entries = toc_pages[page_index]
            top_text = page.get_text("text", clip=pymupdf.Rect(0, 0, page.rect.width, page.rect.height * 0.34), sort=True) or ""
            section_match = re.search(r"\bTariff\s+No\.?\s*(\d+)\b", top_text, re.IGNORECASE)
            section_id = int(section_match.group(1)) if section_match else section_by_page.get(page_index)
            existing_rects = []
            for existing in page.get_links():
                try:
                    existing_rects.append(pymupdf.Rect(existing["from"]))
                except Exception:
                    pass
            for row_index, (entry, level) in enumerate(zip(entries, _link_indent_levels(entries)), start=1):
                if entry.get("printed_page") is None:
                    unresolved.append({"page": page_index + 1, "title": entry["title"],
                                       "printed_page": None,
                                       "reason": "Visible numbered TOC placeholder has no matching page in adjacent entries."})
                    continue
                target_index, confidence = _link_find_toc_target(
                    section_id, entry["printed_page"], page_header_map, page_labels, page_texts, entry["title"])
                if target_index is None:
                    unresolved.append({"page": page_index + 1, "title": entry["title"],
                                       "printed_page": entry["printed_page"], "reason": confidence})
                    continue
                bookmark = {"level": level, "title": entry["title"], "page": target_index + 1}
                toc_bookmarks.append(bookmark)
                rect = entry["rect"]
                if any(r.intersects(rect) for r in existing_rects):
                    continue  # never add a second link over an existing one
                target_page = doc.load_page(target_index)
                target_point = pymupdf.Point(72, 72)
                for query in (entry["title"], entry["title"].split(":", 1)[-1].strip()):
                    if len(query) < 3:
                        continue
                    try:
                        hits = target_page.search_for(query)
                    except Exception:
                        hits = []
                    if hits:
                        target_point = pymupdf.Point(hits[0].x0, max(0.0, hits[0].y0 - 3.0))
                        break
                pdf_rect = rect * ~page.transformation_matrix
                pdf_point = target_point * ~target_page.transformation_matrix
                plans.append({
                    "page_index": page_index, "target_index": target_index,
                    "rect_pdf": [min(pdf_rect.x0, pdf_rect.x1), min(pdf_rect.y0, pdf_rect.y1),
                                 max(pdf_rect.x0, pdf_rect.x1), max(pdf_rect.y0, pdf_rect.y1)],
                    "destination_pdf": [float(pdf_point.x), float(pdf_point.y)],
                    "title": entry["title"], "printed_page": entry["printed_page"], "level": level,
                    "confidence": confidence, "name": f"A11Y_TOC_P{page_index + 1:04d}_R{row_index:03d}",
                })
    return plans, toc_bookmarks, unresolved


def _link_create_missing_toc_annotations(pdf_path, report):
    """Create the planned internal GoTo link annotations."""
    pdf_path = Path(pdf_path).resolve()
    plans, toc_bookmarks, unresolved = _link_plan_missing_toc_annotations(pdf_path)
    report["toc_destinations_unresolved"] = unresolved
    report["toc_link_annotations_created"] = 0
    report["toc_bookmark_candidates"] = toc_bookmarks
    if not plans:
        return
    temp_pdf = pdf_path.with_name(pdf_path.stem + "_toclinks_tmp.pdf")
    with pikepdf.Pdf.open(pdf_path) as pdf:
        for plan in plans:
            page = pdf.pages[plan["page_index"]]
            target_page = pdf.pages[plan["target_index"]]
            annots = page.obj.get("/Annots")
            if not isinstance(annots, pikepdf.Array):
                annots = pikepdf.Array()
                page.obj["/Annots"] = annots
            action = pikepdf.Dictionary(S=pikepdf.Name("/GoTo"), D=pikepdf.Array([
                target_page.obj, pikepdf.Name("/XYZ"), plan["destination_pdf"][0], plan["destination_pdf"][1], 0]))
            annots.append(pdf.make_indirect(pikepdf.Dictionary(
                Type=pikepdf.Name("/Annot"), Subtype=pikepdf.Name("/Link"), Rect=pikepdf.Array(plan["rect_pdf"]),
                Border=pikepdf.Array([0, 0, 0]), H=pikepdf.Name("/I"), F=4, P=page.obj,
                Contents=pikepdf.String(plan["title"]), NM=pikepdf.String(plan["name"]), A=action)))
            page.obj["/Tabs"] = pikepdf.Name("/S")
            report["toc_link_annotations_created"] += 1
        pdf.save(temp_pdf)
    if temp_pdf.exists():
        _replace_file_with_retry(temp_pdf, pdf_path)


def _write_link_toc_report(report, reports_dir, pdf_path):
    report_path = Path(reports_dir) / (Path(pdf_path).stem + "_link_toc_bookmark_report.json")
    report["report_json"] = str(report_path)
    report_path.write_text(json.dumps(report, indent=2, default=str), encoding="utf-8")
    return report


def remediate_links_toc_and_bookmarks(pdf_path, reports_dir, *, tag_links=True, tag_visual_toc=True,
                                      create_bookmarks=True, create_missing_toc_links=True,
                                      create_missing_url_links=True):
    """Create missing TOC links, tag every link (text + OBJR), structure TOCs, build bookmarks."""
    pdf_path = Path(pdf_path).resolve()
    reports_dir = Path(reports_dir).resolve()
    reports_dir.mkdir(parents=True, exist_ok=True)
    report = {
        "pdf": str(pdf_path), "status": "started", "link_annotations_seen": 0, "link_annotations_tagged": 0,
        "link_elements_created": 0, "link_elements_existing": 0, "link_text_associated": 0,
        "link_existing_empty_elements_rehomed_to_text": 0,
        "link_wrapped_annotation_rects_coalesced": 0, "link_text_mcids_rehomed": 0,
        "link_partial_mcids_split": 0, "link_partial_mcid_split_failures": [],
        "link_text_spans_with_multiple_owners": [],
        "link_annotations_without_text_association": [], "link_objr_repaired": 0,
        "link_structparent_keys_added": 0, "link_contents_added": 0, "link_annotations_without_text_mapping": [],
        "link_annotations_conflicting_parenttree": [], "link_destinations_preserved": 0,
        "link_uri_destinations_created": 0, "link_uri_destinations_repaired": 0,
        "link_uri_destinations_restored": 0,
        "link_destinations_unresolved": [], "link_unsupported_actions_preserved": [],
        "link_uri_annotations_created_from_existing_tagged_links": 0,
        "link_existing_struct_elements_reused": 0, "link_struct_elements_without_annotation": [],
        "link_tagged_text_existing_annotation_overlap": [], "link_uri_annotations_created_detail": [],
        "toc_pages_tagged": [], "toc_pages_already_tagged": [],
        "toc_entries_tagged": 0, "toc_entries_without_link_structure": [], "toc_pages_detected_but_not_tagged": [],
        "toc_link_annotations_created": 0, "toc_destinations_unresolved": [], "toc_bookmark_candidates": [],
        "bookmarks_created": 0, "existing_bookmarks_preserved": False, "bookmark_candidates": 0,
        "toc_rows_detected": 0, "toc_entries_tagged": 0, "toc_mcids_moved": 0, "toc_mcids_split": 0,
        "toc_rows_without_visible_text_association": [], "toc_mcid_split_failures": [],
        "toc_unmarked_visible_glyphs": [], "toc_leader_glyphs_excluded": 0,
        "toc_leader_mcids_artifacted": 0, "toc_leader_mcids_split_to_artifact": 0,
        "toc_leader_artifact_failures": [], "toc_link_text_overlap_conflicts": [], "warnings": [],
    }
    try:
        if tag_visual_toc and create_missing_toc_links:
            _link_create_missing_toc_annotations(pdf_path, report)
        page_records, _existing = _link_collect_text_metadata(pdf_path)
        for record in page_records:
            record["_pdf_path"] = str(pdf_path)

        with pikepdf.Pdf.open(pdf_path) as pdf:
            struct_root = pdf.Root.get("/StructTreeRoot")
            if not _is_pdf_dictionary(struct_root):
                report["status"] = "skipped_no_structure_tree"
                return _write_link_toc_report(report, reports_dir, pdf_path)
            # The link/TOC stage only changes annotations and structure relationships,
            # not page text content. Build one fresh glyph/MCID map and share it across
            # heading bookmarks, link text ownership, and the saved-TOC audit.
            with _stage_clock("link_toc_glyph_index_build", page_count=_CURRENT_FILE_PAGE_COUNT) as _timing:
                glyph_index = _GlyphIndex(pdf_path)
                _check_stage_deadline()
                _timing["outcome"] = "completed"
            page_index_by_key = {_note_obj_key(pdf_page.obj): page_index
                                 for page_index, pdf_page in enumerate(pdf.pages)}
            chars_by_key = {(page_index, mcid): glyphs
                            for (page_index, mcid), glyphs in glyph_index.chars.items()}
            nodes, seen_nodes = [], set()
            for root_item in _note_k_items(struct_root.get("/K")):
                _note_collect_tree_nodes(root_item, None, page_index_by_key, nodes, seen_nodes)
            heading_candidates = _link_heading_bookmarks(nodes, chars_by_key)

        if tag_links or tag_visual_toc:
            _link_tag_link_annotations_and_toc(pdf_path, page_records, report,
                                               tag_visual_toc=tag_visual_toc, glyph_index=glyph_index,
                                               create_missing_url_links=create_missing_url_links)
            # TOC MCID splitting can rewrite page content streams on TOC pages.
            # Refresh only those pages before validating, leaving all other cache pages intact.
            if tag_visual_toc:
                changed_toc_pages = sorted(_link_detect_toc_pages(pdf_path))
                if changed_toc_pages:
                    with _stage_clock("link_toc_glyph_cache_refresh", page_count=len(changed_toc_pages)) as _timing:
                        glyph_index.refresh(pdf_path, pages=changed_toc_pages)
                        _check_stage_deadline()
                        _timing["outcome"] = "completed"

        toc_candidates = report.get("toc_bookmark_candidates", [])
        source = heading_candidates or toc_candidates
        report["bookmark_candidates"] = len(source)
        report["bookmark_source"] = "tagged_headings" if heading_candidates else ("detected_toc_entries" if toc_candidates else "none")
        if create_bookmarks and source:
            temp_bookmark_pdf = pdf_path.with_name(pdf_path.stem + "_bookmarks_tmp.pdf")
            with pymupdf.open(str(pdf_path)) as fitz_doc:
                if fitz_doc.get_toc(simple=True):
                    report["existing_bookmarks_preserved"] = True
                else:
                    toc, seen = [], set()
                    for item in source:
                        key = (str(item["title"]).casefold(), int(item["page"]))
                        if 1 <= int(item["page"]) <= fitz_doc.page_count and key not in seen:
                            seen.add(key)
                            toc.append([int(item["level"]), str(item["title"]), int(item["page"])])
                    if toc:
                        fitz_doc.set_toc(toc, collapse=0)
                        fitz_doc.save(str(temp_bookmark_pdf), garbage=4, deflate=True)
                        report["bookmarks_created"] = len(toc)
            if temp_bookmark_pdf.exists():
                _replace_file_with_retry(temp_bookmark_pdf, pdf_path)
        elif create_bookmarks:
            report["warnings"].append("No tagged headings or mapped TOC entries were available for bookmarks.")
        if report["link_annotations_seen"] == 0 and tag_links:
            report["warnings"].append("No Link annotations were found.")
        if tag_visual_toc:
            report["toc_validation"] = _link_audit_toc_structure(pdf_path, glyph_index=glyph_index)
            report["toc_entries_tagged"] = report["toc_validation"].get("rows_validated", 0)
            report["toc_pages_tagged"] = report["toc_validation"].get("pages_validated", [])
            report["toc_pages_detected_but_not_tagged"] = [
                {"page": page_no, "reason": "At least one visible row or heading on this page failed post-save TOC validation."}
                for page_no in report["toc_validation"].get("pages_failed", [])
            ]
            if not report["toc_validation"].get("passed", False):
                report["warnings"].append("Post-save TOC validation found unresolved structure or visible-text coverage issues.")
        if report["toc_pages_detected_but_not_tagged"]:
            report["warnings"].append("Some likely TOC pages could not be fully structured; see the report.")
        if report.get("toc_leader_artifact_failures"):
            report["warnings"].append("Some decorative TOC leader MCIDs could not be safely converted to Artifact content.")
        if report.get("toc_link_text_overlap_conflicts"):
            report["warnings"].append("Some TOC glyphs overlap multiple link annotations; ownership is ambiguous.")
        leader_artifact_failures = report.get("toc_leader_artifact_failures", [])
        toc_passed = (report.get("toc_validation", {}).get("passed", True)
                      and not leader_artifact_failures
                      and not report.get("toc_link_text_overlap_conflicts", []))
        # A structurally writable PDF with audit findings must be preserved.
        # QA status is not a reason to undo the TOC tags and links just created.
        report["structure_write_status"] = "completed"
        report["status"] = "completed" if toc_passed else "manual_review_required"
        if not toc_passed:
            report["error"] = "TOC structure was written but post-save validation found issues; changes were retained for manual review."
    except Exception as exc:
        # Keep a partial TOC edit when the document remains readable. The outer
        # stage wrapper still restores the file if it cannot be reopened.
        report["status"] = "manual_review_required"
        report["structure_write_status"] = "partial_or_unknown"
        report["error"] = f"{type(exc).__name__}: {exc}"
    return _write_link_toc_report(report, reports_dir, pdf_path)


# ---------- inline URLs + superscript note markers ----------
_TLDS = tuple(globals().get("INLINE_LINK_TLDS") or ("com", "org", "net", "gov", "edu", "io", "info", "biz", "mil", "int"))
_TLD_PATTERN = "|".join(re.escape(t.lstrip(".")) for t in sorted(_TLDS, key=len, reverse=True))
_URL_START = re.compile(
    r"(?P<scheme>https?://|ftp://|www\.)"
    r"|(?P<bare>(?<![\w@/.\-])(?:[a-z0-9](?:[a-z0-9-]*[a-z0-9])?\.)+(?:" + _TLD_PATTERN + r")(?![\w@-]|\.\w))",
    re.I)
_URL_TRAILING = ".,;:!?)]}>\u201d\u2019\"'"


def _find_urls(lines):
    """[(url, [(line, start, end), ...])] following URLs that wrap across lines."""
    found, line, pos = [], 0, 0
    while line < len(lines):
        match = _URL_START.search(lines[line], pos)
        if not match:
            line, pos = line + 1, 0
            continue
        bare = match.group("bare") is not None
        url, parts, at = "", [], match.start()
        while True:
            text = lines[line]
            if bare and not parts and text[match.end():match.end() + 1] != "/":
                token = match.group()                      # just the domain
            else:
                token = re.match(r"\S*", text[at:]).group()
            url += token
            parts.append((line, at, at + len(token)))
            end = at + len(token)
            if text[end:].strip() or line + 1 >= len(lines):
                break
            if bare and "/" not in url:
                break                                      # plain domain never wraps
            following = (lines[line + 1].split() or [""])[0]
            if not (url[-1:] in "/-_=?&#" or "/" in following):
                break
            line += 1
            at = len(lines[line]) - len(lines[line].lstrip())
        pos = parts[-1][2]
        trimmed = url.rstrip(_URL_TRAILING)
        last_line, start, stop = parts[-1]
        parts[-1] = (last_line, start, stop - (len(url) - len(trimmed)))
        found.append((trimmed, parts))
    return found


_EMAIL_ADDRESS_RE = re.compile(
    r"(?<![A-Z0-9.!#$%&'*+/=?^_`{|}~-])"
    r"([A-Z0-9.!#$%&'*+/=?^_`{|}~-]+@"
    r"[A-Z0-9](?:[A-Z0-9-]{0,61}[A-Z0-9])?"
    r"(?:\.[A-Z0-9](?:[A-Z0-9-]{0,61}[A-Z0-9])?)+)"
    r"(?![A-Z0-9-])", re.I)


def _find_link_targets(lines):
    """Find visible web URLs and email addresses, retaining exact glyph offsets."""
    found = list(_find_urls(lines))
    occupied = {(line_no, pos) for _value, parts in found
                for line_no, start, end in parts for pos in range(start, end)}
    for line_no, line in enumerate(lines):
        for match in _EMAIL_ADDRESS_RE.finditer(str(line)):
            start, end = match.span(1)
            if any((line_no, pos) in occupied for pos in range(start, end)):
                continue
            found.append((match.group(1), [(line_no, start, end)]))
            occupied.update((line_no, pos) for pos in range(start, end))
    found.sort(key=lambda item: (item[1][0][0], item[1][0][1]))
    return found


def _link_is_valid_existing_uri(value):
    """Validate a pre-existing URI without restricting legitimate URI schemes."""
    raw = unicodedata.normalize("NFKC", str(value or "")).strip()
    if not raw or any(ch.isspace() for ch in raw):
        return False
    try:
        parsed = urlsplit(raw)
    except Exception:
        return False
    if not parsed.scheme:
        return False
    scheme = parsed.scheme.casefold()
    # Preserve any syntactically non-empty authored URI scheme rather than
    # replacing a source destination with a guessed URL. Web URLs require a host.
    if scheme in {"javascript", "data", "vbscript"}:
        return False
    if scheme in {"http", "https", "ftp"}:
        try:
            host = parsed.hostname
            _ = parsed.port  # Force validation of malformed/out-of-range numeric ports.
            return bool(host)
        except ValueError:
            return False
    return bool(parsed.path or parsed.netloc)


def _link_normalize_url_candidate(text):
    """Extract one unambiguous web URL from visible link text and normalize it."""
    raw = unicodedata.normalize("NFKC", str(text or ""))
    raw = raw.replace("\u00ad", "").replace("\u200b", "").replace("\ufeff", "")
    lines = [line.strip() for line in raw.replace("\r", "\n").split("\n")]
    matches = _find_urls(lines)
    if not matches:
        return None
    # Only one candidate may be used for an annotation destination. Multiple
    # URLs inside a label are ambiguous; callers must not guess which one wins.
    candidates = list(dict.fromkeys(item[0].strip() for item in matches if item and item[0].strip()))
    if len(candidates) != 1:
        return None
    candidate = candidates[0].strip().rstrip(_URL_TRAILING)
    if candidate.casefold().startswith("www."):
        candidate = "https://" + candidate
    elif not re.match(r"(?i)^[a-z][a-z0-9+.-]*://", candidate):
        candidate = "https://" + candidate
    try:
        parsed = urlsplit(candidate)
    except Exception:
        return None
    try:
        if parsed.scheme.casefold() not in {"http", "https", "ftp"} or not parsed.hostname:
            return None
        _ = parsed.port
    except ValueError:
        return None
    if any(ch.isspace() for ch in candidate):
        return None
    return candidate


def _link_normalize_destination_candidate(text):
    """Normalize one unambiguous visible web URL or email address to a URI."""
    raw = unicodedata.normalize("NFKC", str(text or "")).strip()
    raw = raw.replace("\u00ad", "").replace("\u200b", "").replace("\ufeff", "")
    web_uri = _link_normalize_url_candidate(raw)
    # An annotation label containing both a web URL and an email address has
    # multiple possible targets. Do not choose one on the user's behalf.
    email_matches = list(_EMAIL_ADDRESS_RE.finditer(raw[7:] if raw.casefold().startswith("mailto:") else raw))
    if web_uri:
        return None if email_matches else web_uri
    # Preserve an explicitly printed mailto URI including its query parameters.
    if raw.casefold().startswith("mailto:"):
        explicit_mailto = raw.rstrip(_URL_TRAILING)
        if _link_is_valid_existing_uri(explicit_mailto):
            return explicit_mailto
        raw = raw[7:].strip().strip("<>.,;:!?)]}\"'")
        matches = list(_EMAIL_ADDRESS_RE.finditer(raw))
    else:
        matches = email_matches
    addresses = list(dict.fromkeys(m.group(1).strip(".,;:!?)]}\"'") for m in matches))
    # Do not guess when a label contains more than one possible recipient or a web URL.
    if len(addresses) != 1 or _find_urls([raw]):
        return None
    address = addresses[0]
    if address.count("@") != 1 or ".." in address or address.startswith(".") or address.endswith("."):
        return None
    local, domain = address.rsplit("@", 1)
    if not local or not domain or len(local) > 64 or len(address) > 254:
        return None
    if any(not label or label.startswith("-") or label.endswith("-") for label in domain.split(".")):
        return None
    return "mailto:" + address


def _link_visible_text_for_rect(rect, chars_by_mcid):
    """Recover visible text inside a link rectangle from the existing MCID glyph map."""
    if rect is None:
        return ""
    try:
        x0, y0, x1, y1 = (float(rect.x0), float(rect.y0), float(rect.x1), float(rect.y1))
    except Exception:
        try:
            x0, y0, x1, y1 = (float(v) for v in rect)
        except Exception:
            return ""
    if x1 < x0:
        x0, x1 = x1, x0
    if y1 < y0:
        y0, y1 = y1, y0
    glyphs = [glyph for group in chars_by_mcid.values() for glyph in group
              if str(glyph.get("text", ""))
              and x0 - 1.5 <= (float(glyph.get("x0", 0)) + float(glyph.get("x1", 0))) / 2 <= x1 + 1.5
              and y0 - 1.5 <= (float(glyph.get("top", 0)) + float(glyph.get("bottom", 0))) / 2 <= y1 + 1.5]
    if not glyphs:
        return ""
    lines = []
    for glyph in sorted(glyphs, key=lambda g: (float(g.get("top", 0)), float(g.get("x0", 0)))):
        top = float(glyph.get("top", 0))
        line = next((item for item in reversed(lines[-4:]) if abs(top - item["top"]) <= 2.2), None)
        if line is None:
            line = {"top": top, "glyphs": []}
            lines.append(line)
        line["glyphs"].append(glyph)
        line["top"] = sum(float(g.get("top", 0)) for g in line["glyphs"]) / len(line["glyphs"])
    output = []
    for line in sorted(lines, key=lambda item: item["top"]):
        chars = sorted(line["glyphs"], key=lambda g: float(g.get("x0", 0)))
        output.append("".join(str(g.get("text", "")) for g in chars))
    return "\n".join(output).strip()


def _link_destination_decision(dest_present, action_type, action_uri,
                               action_dest_present, action_file_present, visible_text,
                               fallback_uri=None):
    """Preserve authored destinations; restore or infer only when the source target is absent."""
    if dest_present:
        return {"operation": "preserve_direct_destination", "uri": None, "reason": None}
    action_type = str(action_type or "")
    if action_type == "/URI":
        if _link_is_valid_existing_uri(action_uri):
            return {"operation": "preserve_uri", "uri": str(action_uri).strip(), "reason": None}
        if _link_is_valid_existing_uri(fallback_uri):
            return {"operation": "restore_uri", "uri": str(fallback_uri).strip(),
                    "reason": "URI recovered from the PDF link metadata parser because the low-level annotation action was empty or invalid."}
        candidate = _link_normalize_destination_candidate(visible_text)
        if candidate:
            return {"operation": "repair_uri", "uri": candidate, "reason": None}
        return {"operation": "unresolved", "uri": None, "reason": "URI action is empty/invalid and visible link text has no single unambiguous URL or email address."}
    if action_type == "/GoTo":
        if action_dest_present:
            return {"operation": "preserve_internal_destination", "uri": None, "reason": None}
        return {"operation": "unresolved", "uri": None, "reason": "GoTo action has no destination."}
    if action_type == "/GoToR":
        if action_file_present and action_dest_present:
            return {"operation": "preserve_remote_destination", "uri": None, "reason": None}
        return {"operation": "unresolved", "uri": None, "reason": "GoToR action is incomplete."}
    if action_type:
        return {"operation": "preserve_unsupported_action", "uri": None,
                "reason": f"Existing action {action_type} was preserved; it was not replaced with an inferred URI."}
    if _link_is_valid_existing_uri(fallback_uri):
        return {"operation": "restore_uri", "uri": str(fallback_uri).strip(),
                "reason": "URI recovered from the PDF link metadata parser because the low-level annotation action was absent."}
    candidate = _link_normalize_destination_candidate(visible_text)
    if candidate:
        return {"operation": "create_uri", "uri": candidate, "reason": None}
    return {"operation": "unresolved", "uri": None,
            "reason": "No existing destination and no unambiguous visible URL or email address."}


def _link_decide_annotation_destination(annotation, visible_text, fallback_uri=None):
    """Return the safe destination action without mutating the annotation."""
    dest = annotation.get("/Dest")
    # Treat empty direct destinations as missing, but do not replace a meaningful
    # named/array destination even if a URI action is also present.
    dest_present = dest is not None
    if isinstance(dest, (pikepdf.Name, pikepdf.String)) and not str(dest).strip().lstrip("/"):
        dest_present = False
    if isinstance(dest, pikepdf.Array) and len(dest) == 0:
        dest_present = False
    action = annotation.get("/A")
    action_type = str(action.get("/S", "")) if _is_pdf_dictionary(action) else ""
    action_uri = str(action.get("/URI", "")) if _is_pdf_dictionary(action) else ""
    action_dest = action.get("/D") if _is_pdf_dictionary(action) else None
    action_file = action.get("/F") if _is_pdf_dictionary(action) else None
    if isinstance(action_dest, pikepdf.Array):
        action_dest_present = len(action_dest) > 0
    elif isinstance(action_dest, (pikepdf.Name, pikepdf.String)):
        action_dest_present = bool(str(action_dest).strip().lstrip("/"))
    else:
        action_dest_present = action_dest is not None
    if _is_pdf_dictionary(action_file):
        action_file_present = len(action_file) > 0
    elif isinstance(action_file, (pikepdf.Name, pikepdf.String)):
        action_file_present = bool(str(action_file).strip())
    else:
        action_file_present = bool(action_file)
    return _link_destination_decision(dest_present, action_type, action_uri,
                                      action_dest_present, action_file_present, visible_text,
                                      fallback_uri=fallback_uri)


def _link_glyph_url_spans(glyphs):
    """Find visible URL/email spans and their glyphs from an existing Link StructElem."""
    visible = [c for c in glyphs if str(c.get("text", ""))]
    visible.sort(key=lambda c: (float(c.get("top", 0)), float(c.get("x0", 0))))
    lines = []
    for char in visible:
        top = float(char.get("top", 0))
        match = next((line for line in reversed(lines[-4:]) if abs(top - line["top"]) <= 2.2), None)
        if match is None:
            lines.append({"top": top, "chars": [char]})
        else:
            match["chars"].append(char)
            match["top"] = sum(float(c.get("top", 0)) for c in match["chars"]) / len(match["chars"])
    lines.sort(key=lambda line: line["top"])
    text_lines, chars_by_line = [], []
    for line in lines:
        line_chars = sorted(line["chars"], key=lambda c: float(c.get("x0", 0)))
        chars_by_line.append(line_chars)
        text_lines.append("".join(str(c.get("text", "")) for c in line_chars))
    spans = []
    for url, parts in _find_link_targets(text_lines):
        selected = []
        for line_no, start, end in parts:
            selected.extend(chars_by_line[line_no][start:end])
        if selected:
            spans.append((url, selected))
    return spans


def _link_pdf_rect_from_glyphs(page, glyphs):
    top = float(page.mediabox[3])
    return [min(float(c["x0"]) for c in glyphs),
            top - max(float(c["bottom"]) for c in glyphs),
            max(float(c["x1"]) for c in glyphs),
            top - min(float(c["top"]) for c in glyphs)]


def _link_rects_overlap_pdf(a, b, minimum_ratio=0.25):
    if not a or not b:
        return False
    ax0, ay0, ax1, ay1 = [float(v) for v in a]
    bx0, by0, bx1, by1 = [float(v) for v in b]
    iw = max(0.0, min(ax1, bx1) - max(ax0, bx0))
    ih = max(0.0, min(ay1, by1) - max(ay0, by0))
    inter = iw * ih
    area = max(1e-6, min(abs((ax1-ax0)*(ay1-ay0)), abs((bx1-bx0)*(by1-by0))))
    return inter / area >= minimum_ratio


def _link_find_existing_link_struct_elem(nodes, page_index, rect, chars_by_page):
    """Reuse a unique existing Link StructElem whose MCID glyphs match this annotation."""
    candidates = []
    for node in nodes:
        elem = node.get("obj")
        if not _note_is_struct_elem(elem) or str(elem.get("/S", "")) != "/Link":
            continue
        if _link_objr_objects(elem.get("/K")):
            continue
        glyphs = []
        for pi, mcid in node.get("entries", []):
            if pi == page_index:
                glyphs.extend(chars_by_page.get(page_index, {}).get(int(mcid), []))
        glyphs = [c for c in glyphs if str(c.get("text", "")).strip()]
        if not glyphs:
            continue
        def in_rect(char):
            return (rect.x0 - 1.5 <= (float(char["x0"]) + float(char["x1"])) / 2 <= rect.x1 + 1.5
                    and rect.y0 - 1.5 <= (float(char["top"]) + float(char["bottom"])) / 2 <= rect.y1 + 1.5)
        inside = [c for c in glyphs if in_rect(c)]
        whole_ratio = len(inside) / len(glyphs)
        best_url_ratio = 0.0
        for _visible_target, target_glyphs in _link_glyph_url_spans(glyphs):
            if target_glyphs:
                target_inside = sum(1 for c in target_glyphs if in_rect(c))
                best_url_ratio = max(best_url_ratio, target_inside / len(target_glyphs))
        # Link MCIDs sometimes include a short prefix or punctuation outside the clickable
        # rectangle. Match the URL/email glyphs themselves rather than requiring 70% of
        # every glyph in the whole MCID to lie inside the annotation.
        if best_url_ratio >= 0.70:
            candidates.append((1.0 + best_url_ratio, len(inside), elem))
        elif whole_ratio >= 0.70:
            candidates.append((whole_ratio, len(inside), elem))
    candidates.sort(key=lambda item: (item[0], item[1]), reverse=True)
    if not candidates:
        return None
    if len(candidates) > 1 and candidates[0][0] - candidates[1][0] < 0.08:
        return None
    return candidates[0][2]


def _inline_reference_superscript_ranges(text, glyphs, page_chars):
    """Return numeric superscript spans as (start, end) glyph offsets.

    Work on the whole text run, including digit strings where a superscript note
    number is directly attached to a body number (for example ``696,00080``).
    A candidate is accepted only when its glyphs are smaller and raised relative
    to nearby, larger glyphs on the same visual line. This deliberately avoids
    comparing against the first glyph of a multi-line paragraph.
    """
    text = str(text or "")
    if not text or len(text) != len(glyphs):
        return []

    def median(values):
        values = sorted(float(value) for value in values if value is not None)
        if not values:
            return 0.0
        middle = len(values) // 2
        return values[middle] if len(values) % 2 else (values[middle - 1] + values[middle]) / 2.0

    def is_raised(part):
        if not part or any(not isinstance(c, dict) for c in part):
            return False
        try:
            marker_size = median(c.get("size") for c in part)
            marker_bottom = median(c.get("bottom") for c in part)
            marker_center = median((float(c["top"]) + float(c["bottom"])) / 2.0 for c in part)
            x0 = min(float(c["x0"]) for c in part)
            x1 = max(float(c["x1"]) for c in part)
        except (KeyError, TypeError, ValueError):
            return False
        if marker_size <= 0 or x1 <= x0:
            return False

        # The same line can be split across MCIDs or be part of one long MCID.
        # Do not filter by MCID; use geometry and local font size instead.
        marker_ids = {id(c) for c in part}
        nearby = []
        center_tolerance = max(4.0, marker_size * 0.78)
        horizontal_tolerance = max(18.0, marker_size * 3.2)
        for candidate in page_chars:
            if id(candidate) in marker_ids:
                continue
            try:
                peer_size = float(candidate.get("size", 0) or 0)
                peer_top = float(candidate["top"])
                peer_bottom = float(candidate["bottom"])
                peer_x0 = float(candidate["x0"])
                peer_x1 = float(candidate["x1"])
            except (KeyError, TypeError, ValueError):
                continue
            # Only use glyphs that plausibly belong to the body baseline. This
            # excludes adjacent superscript digits and same-sized punctuation.
            if peer_size < marker_size * 1.08:
                continue
            peer_center = (peer_top + peer_bottom) / 2.0
            if abs(peer_center - marker_center) > center_tolerance:
                continue
            gap = max(x0 - peer_x1, peer_x0 - x1, 0.0)
            if gap > horizontal_tolerance:
                continue
            nearby.append((gap, candidate))

        peers = [c for _gap, c in sorted(nearby, key=lambda item: item[0])[:12]]
        if len(peers) < 2:
            return False
        peer_size = median(c.get("size") for c in peers)
        peer_bottom = median(c.get("bottom") for c in peers)
        if peer_size <= 0:
            return False
        size_ratio = marker_size / peer_size
        minimum_raise = max(0.8, peer_size * 0.10)
        raised_by = peer_bottom - marker_bottom
        # Every glyph in a multi-digit marker must be superscript-sized and
        # raised. A median-only test can incorrectly absorb the last baseline
        # digit of a value (e.g. turning 80 into 080).
        all_glyphs_raised = all(
            float(c.get("size", 0) or 0) <= peer_size * 0.88
            and peer_bottom - float(c.get("bottom", peer_bottom)) >= minimum_raise
            for c in part
        )
        return size_ratio <= 0.88 and raised_by >= minimum_raise and all_glyphs_raised

    spans = []
    occupied = set()
    # Scan every 1-3 digit window inside each digit run. This is needed for a
    # superscript reference immediately following a body number without a
    # separating space (e.g. the ``80`` in ``696,00080,81``).
    for run in re.finditer(r"[0-9]+", text):
        pos = run.start()
        while pos < run.end():
            selected = None
            max_length = min(3, run.end() - pos)
            for length in range(max_length, 0, -1):
                start, end = pos, pos + length
                if any(index in occupied for index in range(start, end)):
                    continue
                part = glyphs[start:end]
                if len(part) == length and is_raised(part):
                    selected = (start, end)
                    break
            if selected:
                spans.append(selected)
                occupied.update(range(*selected))
                pos = selected[1]
            else:
                pos += 1
    return spans



def _reference_resolve_note_target(label, reference_page, note_candidates):
    """Resolve a reference label conservatively; ambiguous duplicate labels stay unlinked."""
    candidates = [item for item in note_candidates if item.get("label") == label]
    same_page = [item for item in candidates if item.get("page_index") == reference_page]
    if len(same_page) == 1:
        return same_page[0]
    if len(same_page) > 1:
        return None
    return candidates[0] if len(candidates) == 1 else None


def _reference_subtree_owner_keys(item, output=None, seen=None):
    """Indirect object identities for StructElems nested below a Reference."""
    output = set() if output is None else output
    seen = set() if seen is None else seen
    if isinstance(item, pikepdf.Array):
        for child in item:
            _reference_subtree_owner_keys(child, output, seen)
        return output
    if not _note_is_struct_elem(item):
        return output
    key = _note_obj_key(item)
    if key in seen:
        return output
    seen.add(key)
    output.add(key)
    _reference_subtree_owner_keys(item.get("/K"), output, seen)
    return output


def _reference_contains_link_or_objr(item, seen=None):
    """Check a Reference subtree for an existing Link element or OBJR."""
    seen = set() if seen is None else seen
    if isinstance(item, pikepdf.Array):
        return any(_reference_contains_link_or_objr(child, seen) for child in item)
    if not _is_pdf_dictionary(item):
        return False
    key = _note_obj_key(item)
    if key in seen:
        return False
    seen.add(key)
    if str(item.get("/Type", "")) == "/OBJR":
        return True
    if _note_is_struct_elem(item):
        if str(item.get("/S", "")) == "/Link":
            return True
        return _reference_contains_link_or_objr(item.get("/K"), seen)
    return False


def create_links_for_reference_tags(pdf_path, reports_dir):
    """Opt-in: add internal GoTo Link children for Reference markers with unique Note targets.

    When this option is off this stage is not called. With it on, each matched
    <Reference> retains its semantic wrapper and gains one <Link> child. The
    Link owns the original MCID/MCR content plus its annotation /OBJR. Unmatched
    or ambiguous references remain plain <Reference> elements.
    """
    pdf_path = Path(pdf_path).resolve()
    reports_dir = Path(reports_dir).resolve()
    reports_dir.mkdir(parents=True, exist_ok=True)
    report = {
        "pdf": str(pdf_path), "status": "started", "enabled": True,
        "reference_tags_seen": 0, "reference_links_created": 0,
        "references_without_target": 0, "ambiguous_reference_targets": 0,
        "references_already_linked": 0, "references_without_mcids": 0,
        "existing_annotation_overlaps": 0, "skipped": [], "warnings": [],
    }
    temp_pdf = pdf_path.with_name(pdf_path.stem + "_reference_links_tmp.pdf")
    try:
        with pdfplumber.open(str(pdf_path)) as text_pdf, pikepdf.Pdf.open(pdf_path) as pdf:
            struct_root = pdf.Root.get("/StructTreeRoot")
            if not _is_pdf_dictionary(struct_root):
                report["status"] = "skipped_no_structure_tree"
                return _write_reference_link_report(report, reports_dir, pdf_path)

            page_index_by_key = {_note_obj_key(page.obj): index for index, page in enumerate(pdf.pages)}
            chars_by_key = {}
            for page_index, text_page in enumerate(text_pdf.pages):
                for char in text_page.chars:
                    if char.get("mcid") is None:
                        continue
                    try:
                        chars_by_key.setdefault((page_index, int(char["mcid"])), []).append(char)
                    except Exception:
                        continue

            nodes, seen_nodes = [], set()
            for root_item in _note_k_items(struct_root.get("/K")):
                _note_collect_tree_nodes(root_item, None, page_index_by_key, nodes, seen_nodes)

            note_candidates = []
            for node in nodes:
                elem = node["obj"]
                role = _standard_role(struct_root, str(elem.get("/S", "")))
                if role not in ("/Note", "/Endnote", "/BibEntry"):
                    continue
                entries = sorted(set(node.get("entries", [])))
                note_text = _note_chars_text(_note_chars_for_entries(entries, chars_by_key))
                match = _NOTE_LINE_RE.match(note_text)
                if not match:
                    # Some existing Note tags expose the label as a separate Lbl child.
                    for child in _note_k_items(elem.get("/K")):
                        if not _note_is_struct_elem(child) or str(child.get("/S", "")) != "/Lbl":
                            continue
                        child_entries = []
                        _note_collect_mcrs(child.get("/K"), node.get("page_ref"), page_index_by_key, child_entries)
                        child_text = _note_chars_text(_note_chars_for_entries(child_entries, chars_by_key))
                        label = _note_canonical_label(child_text)
                        if label:
                            match = True
                            break
                if match is None:
                    continue
                if match is not True:
                    label = _note_canonical_label(match.group("label"))
                note_candidates.append({
                    "label": label,
                    "page_index": entries[0][0] if entries else page_index_by_key.get(_note_obj_key(node.get("page_ref"))),
                    "elem": elem,
                    "entries": entries,
                })

            if not note_candidates:
                report["warnings"].append("No uniquely labelled Note/Endnote/BibEntry targets were found.")
                report["status"] = "completed_no_targets"
                return _write_reference_link_report(report, reports_dir, pdf_path)

            parent_mapping = _link_flatten_parent_tree(struct_root.get("/ParentTree"))
            next_key = max(max(parent_mapping.keys(), default=-1) + 1,
                           int(struct_root.get("/ParentTreeNextKey", 0) or 0))
            existing_link_rects = {}
            for page_index, page in enumerate(pdf.pages):
                annots = page.obj.get("/Annots")
                existing_link_rects[page_index] = [
                    annot.get("/Rect") for annot in (annots if isinstance(annots, pikepdf.Array) else [])
                    if _is_pdf_dictionary(annot) and str(annot.get("/Subtype", "")) == "/Link"
                    and annot.get("/Rect") is not None
                ]

            for node in nodes:
                elem = node["obj"]
                if _standard_role(struct_root, str(elem.get("/S", ""))) != "/Reference":
                    continue
                report["reference_tags_seen"] += 1
                entries = sorted(set(node.get("entries", [])))
                if not entries:
                    report["references_without_mcids"] += 1
                    continue
                pages_for_ref = {page_index for page_index, _mcid in entries}
                if len(pages_for_ref) != 1:
                    report["skipped"].append("A Reference spans multiple pages; no single-page annotation was inferred.")
                    continue
                page_index = next(iter(pages_for_ref))
                ref_text = _note_chars_text(_note_chars_for_entries(entries, chars_by_key))
                label = _note_canonical_label(ref_text)
                if not label:
                    report["references_without_target"] += 1
                    continue
                target = _reference_resolve_note_target(label, page_index, note_candidates)
                if target is None:
                    candidates = [item for item in note_candidates if item.get("label") == label]
                    if len(candidates) > 1:
                        report["ambiguous_reference_targets"] += 1
                    else:
                        report["references_without_target"] += 1
                    continue
                if _reference_contains_link_or_objr(elem.get("/K")):
                    report["references_already_linked"] += 1
                    continue

                glyphs = _note_chars_for_entries(entries, chars_by_key)
                if not glyphs:
                    report["references_without_mcids"] += 1
                    continue
                rect = _link_pdf_rect_from_glyphs(pdf.pages[page_index], glyphs)
                if any(_link_rects_overlap_pdf(rect, existing_rect)
                       for existing_rect in existing_link_rects.get(page_index, [])):
                    report["existing_annotation_overlaps"] += 1
                    report["skipped"].append(
                        f"Page {page_index + 1}, reference {label}: existing Link annotation overlaps marker; no duplicate created.")
                    continue

                page_ref = pdf.pages[page_index].obj
                struct_parent_key = page_ref.get("/StructParents")
                if struct_parent_key is None:
                    report["skipped"].append(f"Page {page_index + 1}, reference {label}: page has no /StructParents key.")
                    continue
                parent_array = _note_find_parent_tree_array(struct_root, int(struct_parent_key))
                if parent_array is None or any(mcid < 0 or mcid >= len(parent_array) for _p, mcid in entries):
                    report["skipped"].append(f"Page {page_index + 1}, reference {label}: ParentTree MCID slots could not be resolved.")
                    continue
                valid_owner_keys = _reference_subtree_owner_keys(elem.get("/K")) | {_note_obj_key(elem)}
                invalid_owners = [mcid for _p, mcid in entries
                                  if not _is_pdf_dictionary(parent_array[mcid])
                                  or _note_obj_key(parent_array[mcid]) not in valid_owner_keys]
                if invalid_owners:
                    report["skipped"].append(
                        f"Page {page_index + 1}, reference {label}: ParentTree ownership is outside the Reference subtree; no reparenting was attempted.")
                    continue

                old_k = elem.get("/K")
                link_elem = _link_make_struct_elem(pdf, "/Link", elem, page_ref, old_k)
                for child in _note_k_items(old_k):
                    if _note_is_struct_elem(child):
                        child["/P"] = link_elem
                elem["/K"] = link_elem
                for _entry_page, mcid in entries:
                    parent_array[mcid] = link_elem

                target_page_index = target.get("page_index")
                if target_page_index is None or not (0 <= int(target_page_index) < len(pdf.pages)):
                    report["skipped"].append(f"Page {page_index + 1}, reference {label}: target page could not be resolved.")
                    # Restore original content ownership before skipping.
                    elem["/K"] = old_k
                    for child in _note_k_items(old_k):
                        if _note_is_struct_elem(child):
                            child["/P"] = elem
                    for _entry_page, mcid in entries:
                        parent_array[mcid] = elem
                    continue

                target_page = pdf.pages[int(target_page_index)]
                target_entries = [entry for entry in target.get("entries", [])
                                  if entry[0] == int(target_page_index)]
                target_glyphs = _note_chars_for_entries(target_entries, chars_by_key)
                if target_glyphs:
                    target_top = float(target_page.mediabox[3]) - min(float(char["top"]) for char in target_glyphs)
                    destination = pikepdf.Array([target_page.obj, pikepdf.Name("/FitH"), target_top])
                else:
                    destination = pikepdf.Array([target_page.obj, pikepdf.Name("/Fit")])
                annotation = pdf.make_indirect(pikepdf.Dictionary(
                    Type=pikepdf.Name("/Annot"), Subtype=pikepdf.Name("/Link"),
                    Rect=pikepdf.Array(rect), Border=pikepdf.Array([0, 0, 0]), F=4,
                    P=page_ref, Contents=pikepdf.String(label), StructParent=int(next_key),
                    A=pikepdf.Dictionary(S=pikepdf.Name("/GoTo"), D=destination)))
                annots = page_ref.get("/Annots")
                if not isinstance(annots, pikepdf.Array):
                    annots = pikepdf.Array()
                    page_ref["/Annots"] = annots
                annots.append(annotation)
                page_ref["/Tabs"] = pikepdf.Name("/S")
                _link_append_k(link_elem, pikepdf.Dictionary(Type=pikepdf.Name("/OBJR"),
                                                              Obj=annotation, Pg=page_ref))
                parent_mapping[int(next_key)] = link_elem
                existing_link_rects.setdefault(page_index, []).append(rect)
                next_key += 1
                report["reference_links_created"] += 1

            if report["reference_links_created"]:
                _link_write_parent_tree(pdf, struct_root, parent_mapping)
                pdf.save(temp_pdf)
        if temp_pdf.exists():
            _replace_file_with_retry(temp_pdf, pdf_path)
        report["status"] = "completed"
    except Exception as exc:
        temp_pdf.unlink(missing_ok=True)
        report["status"] = "failed"
        report["error"] = f"{type(exc).__name__}: {exc}"
    return _write_reference_link_report(report, reports_dir, pdf_path)


def _write_reference_link_report(report, reports_dir, pdf_path):
    report_path = Path(reports_dir) / (Path(pdf_path).stem + "_reference_links_report.json")
    report["report_json"] = str(report_path)
    report_path.write_text(json.dumps(report, indent=2, default=str), encoding="utf-8")
    return report


def tag_inline_links_and_references(pdf_path, create_missing_url_links=True):
    """Split marked content at glyph level: typed URLs become <Link> + new link
    annotation; geometrically validated superscript note markers become <Reference>."""
    N, D, A = pikepdf.Name, pikepdf.Dictionary, pikepdf.Array
    stats = {"links": 0, "link_annotations": 0, "inline_references": 0,
             "reference_candidates_detected": 0, "duplicate_mcid_skips": 0,
             "reference_detection_method": "local_font_size_and_same_line_baseline", "skipped": []}
    chars = {}
    page_chars = {}
    with pdfplumber.open(str(pdf_path)) as doc:
        for number, page in enumerate(doc.pages):
            page_chars[number] = list(page.chars)
            for c in page.chars:
                if c.get("mcid") is not None:
                    try:
                        chars.setdefault((number, int(c["mcid"])), []).append(c)
                    except Exception:
                        pass

    with pikepdf.Pdf.open(pdf_path, allow_overwriting_input=True) as pdf:
        root = pdf.Root.get("/StructTreeRoot")
        if not _is_pdf_dictionary(root) or not _is_pdf_dictionary(root.get("/ParentTree")):
            stats["skipped"].append("No structure tree or ParentTree; inline linking not applied")
            return stats
        tree = _link_flatten_parent_tree(root["/ParentTree"])
        pages = {p.obj.objgen: i for i, p in enumerate(pdf.pages)}
        next_key = max(max(tree, default=-1) + 1, int(root.get("/ParentTreeNextKey", 0) or 0))
        streams = {}

        def norm_rect(r):
            r = [float(v) for v in r]
            return (min(r[0], r[2]), min(r[1], r[3]), max(r[0], r[2]), max(r[1], r[3]))

        existing_rects = {}
        for i, p in enumerate(pdf.pages):
            annots = p.obj.get("/Annots")
            existing_rects[i] = [norm_rect(a["/Rect"]) for a in (annots if isinstance(annots, A) else [])
                                 if _is_pdf_dictionary(a) and str(a.get("/Subtype", "")) == "/Link" and a.get("/Rect") is not None]

        def overlaps(rect, rects):
            x0, y0, x1, y1 = rect
            return any(x0 < r[2] and r[0] < x1 and y0 < r[3] and r[1] < y1 for r in rects)

        def glyph_rect(number, glyphs):
            top = float(pdf.pages[number].mediabox[3])
            return (min(float(c["x0"]) for c in glyphs), top - max(float(c["bottom"]) for c in glyphs),
                    max(float(c["x1"]) for c in glyphs), top - min(float(c["top"]) for c in glyphs))

        def stream(number):
            if number not in streams:
                streams[number] = list(pikepdf.parse_content_stream(pdf.pages[number]))
            return streams[number]

        def new_mcid(number, owner):
            slots = tree[int(pdf.pages[number].obj["/StructParents"])]
            slots.append(owner)
            return len(slots) - 1

        def op(name, *operands):
            return pikepdf.ContentStreamInstruction(list(operands), pikepdf.Operator(name))

        def split(number, mcid, cuts, owner):
            """cuts: [(start_glyph, end_glyph, element)] -> [(element_or_None, mcid)] or None."""
            code = stream(number)
            page_resources = _page_resources(pdf.pages[number])
            fonts = page_resources.get("/Font") if _is_pdf_dictionary(page_resources) else None
            fonts = fonts if _is_pdf_dictionary(fonts) else D()
            begin = base_props = base_tag = None
            for i, x in enumerate(code):
                ops, opr = _instruction_parts(x)
                if ops is None or str(opr) != "BDC" or len(ops) < 2 or not _is_pdf_dictionary(ops[1]):
                    continue
                value = ops[1].get("/MCID")
                if value is not None and int(value) == mcid:
                    begin, base_props, base_tag = i, ops[1], str(ops[0])
                    break
            if begin is None or base_props.get("/ActualText") is not None:
                return None  # splitting would duplicate or break ActualText
            depth, end = 0, None
            for j in range(begin, len(code)):
                ops, opr = _instruction_parts(code[j])
                if ops is None:
                    continue
                if str(opr) in ("BDC", "BMC"):
                    depth += 1
                elif str(opr) == "EMC":
                    depth -= 1
                    if depth == 0:
                        end = j
                        break
            if end is None:
                return None
            body = code[begin + 1:end]
            names = [("INLINE IMAGE" if _instruction_parts(x)[0] is None else str(_instruction_parts(x)[1])) for x in body]
            if (any(n in ("BDC", "BMC", "'", '"', "Do", "INLINE IMAGE") for n in names)
                    or names.count("BT") != 1 or names.count("ET") != 1):
                return None
            bt, et = names.index("BT"), names.index("ET")
            # Drawing outside the text object (e.g. underlines) would become untagged.
            if et < bt or any(n in _PAINT_OPERATORS for k, n in enumerate(names) if k < bt or k > et):
                return None
            width, total = 1, 0
            for x in body:
                name = str(x.operator)
                if name == "Tf":
                    font = fonts.get(x.operands[0])
                    width = 2 if font is not None and font.get("/Subtype") == "/Type0" else 1
                if name in ("Tj", "TJ"):
                    items = x.operands[0] if name == "TJ" else [x.operands[0]]
                    total += sum(len(bytes(s)) // width for s in items if isinstance(s, pikepdf.String))
            if total != len(chars.get((number, mcid), [])):
                return None

            extra = [(k, v) for k, v in base_props.items() if str(k) != "/MCID"]
            sp_key = int(pdf.pages[number].obj["/StructParents"])
            out, pieces, state = [], [], {"open": False, "element": None, "glyph": 0}

            def target(glyph):
                return next((e for a, b, e in cuts if a <= glyph < b), None)

            def close():
                if state["open"]:
                    out.append(op("EMC"))
                    state["open"] = False

            def open_for(element):
                if state["open"] and state["element"] is element:
                    return
                close()
                m = mcid if not pieces else new_mcid(number, owner)
                if element is not None:
                    tree[sp_key][m] = element
                pieces.append((element, m))
                props = D()
                for k, v in extra:
                    props[k] = v
                props["/MCID"] = m
                out.append(op("BDC", N(base_tag if element is None else str(element["/S"])), props))
                state.update(open=True, element=element)

            width = 1
            for x in body:
                name = str(x.operator)
                if name == "Tf":
                    font = fonts.get(x.operands[0])
                    width = 2 if font is not None and font.get("/Subtype") == "/Type0" else 1
                if name == "ET":
                    close()
                if name not in ("Tj", "TJ"):
                    out.append(x)
                    continue
                items = x.operands[0] if name == "TJ" else [x.operands[0]]
                run = []

                def flush():
                    if run:
                        out.append(op("TJ", A(list(run))))
                        run.clear()

                for item in items:
                    if not isinstance(item, pikepdf.String):
                        run.append(item)
                        continue
                    data, chunk = bytes(item), b""
                    for i in range(0, len(data), width):
                        wanted = target(state["glyph"])
                        if not state["open"] or state["element"] is not wanted:
                            if chunk:
                                run.append(pikepdf.String(chunk))
                                chunk = b""
                            flush()
                            open_for(wanted)
                        chunk += data[i:i + width]
                        state["glyph"] += 1
                    if chunk:
                        run.append(pikepdf.String(chunk))
                flush()
            code[begin:end + 1] = out
            return pieces

        def element(role, parent, page):
            return pdf.make_indirect(D(Type=N("/StructElem"), S=N("/" + role), P=parent, Pg=page, K=A([])))

        processed_text_mcids = set()

        def process(elem, page, blocked_ancestor=False):
            nonlocal next_key
            page = elem.get("/Pg") or page
            items = _note_k_items(elem.get("/K"))
            page_number = pages.get(page.objgen) if page is not None else None
            role = _standard_role(root, str(elem.get("/S", ""))).lstrip("/")
            blocked_here = blocked_ancestor or role in {
                "Figure", "Note", "Reference", "Link", "Lbl", "Caption", "TOC", "TOCI", "Index",
                "Annot", "Form", "Formula", "BibEntry", "Table", "TR", "TH", "TD",
            }
            direct = []
            for item in items:
                if _is_mcid_int(item):
                    if page_number is not None:
                        direct.append((page_number, int(item)))
                elif _note_is_struct_elem(item):
                    process(item, page, blocked_here)
            if not direct or blocked_here:
                return
            sp = pdf.pages[page_number].obj.get("/StructParents")
            if sp is None or int(sp) not in tree:
                return
            lines = ["".join((c["text"][:1] or "\ufffd") for c in chars.get(key, [])) for key in direct]
            cuts, made = {}, []

            for url, parts in (_find_link_targets(lines) if create_missing_url_links else []):
                glyph_parts = [(direct[line][0], chars.get(direct[line], [])[a:b]) for line, a, b in parts if b > a]
                if any(g and overlaps(glyph_rect(n, g), existing_rects.get(n, [])) for n, g in glyph_parts):
                    stats["skipped"].append(f"URL already linked: {url[:60]}")
                    continue
                link = element("Link", elem, pdf.pages[direct[parts[0][0]][0]].obj)
                for line, a, b in parts:
                    cuts.setdefault(line, []).append((a, b, link))
                made.append(("link", link, url, parts))

            if role not in {"Note", "Reference", "Lbl", "Link"}:
                for line, key in enumerate(direct):
                    found = chars.get(key, [])
                    if not found:
                        continue
                    if key in processed_text_mcids:
                        stats["duplicate_mcid_skips"] += 1
                        continue
                    processed_text_mcids.add(key)
                    for start, end in _inline_reference_superscript_ranges(lines[line], found,
                                                                           page_chars.get(key[0], [])):
                        if any(a < end and start < b for a, b, _ in cuts.get(line, [])):
                            continue
                        ref = element("Reference", elem, pdf.pages[key[0]].obj)
                        cuts.setdefault(line, []).append((start, end, ref))
                        made.append(("ref", ref, None, [(line, start, end)]))
                        stats["reference_candidates_detected"] += 1
            if not made:
                return

            results = {}
            for line, line_cuts in cuts.items():
                number, mcid = direct[line]
                results[line] = split(number, mcid, line_cuts, elem)
                if results[line] is None:
                    stats["skipped"].append(f"page {number + 1}: could not split '{lines[line][:60]}'")

            new_items, placed, line = [], [], -1
            for item in items:
                if not _is_mcid_int(item):
                    new_items.append(item)
                    continue
                line += 1
                if results.get(line) is None:
                    new_items.append(item)
                    continue
                number = direct[line][0]
                for target, m in results[line]:
                    if target is None:
                        new_items.append(m)
                        continue
                    if target.objgen not in placed:
                        placed.append(target.objgen)
                        new_items.append(target)
                    same = pages[target["/Pg"].objgen] == number
                    target["/K"].append(m if same else D(Type=N("/MCR"), Pg=pdf.pages[number].obj, MCID=m))
            elem["/K"] = A(new_items)

            for kind, target, url, parts in made:
                if target.objgen not in placed:
                    continue
                if kind == "ref":
                    stats["inline_references"] += 1
                    continue
                stats["links"] += 1
                url = unicodedata.normalize("NFKC", "".join(c["text"] for line, a, b in parts for c in chars[direct[line]][a:b]))
                href = _link_normalize_destination_candidate(url)
                if not href:
                    stats["skipped"].append(f"URL/email candidate was not safe to link: {url[:80]}")
                    continue
                for line, a, b in parts:
                    if results.get(line) is None or b <= a:
                        continue
                    number = direct[line][0]
                    rect = list(glyph_rect(number, chars[direct[line]][a:b]))
                    annot = pdf.make_indirect(D(
                        Type=N("/Annot"), Subtype=N("/Link"), Rect=A(rect), Border=A([0, 0, 0]), F=4,
                        P=pdf.pages[number].obj, Contents=pikepdf.String(url), StructParent=next_key,
                        A=D(S=N("/URI"), URI=pikepdf.String(href))))
                    obj = pdf.pages[number].obj
                    if "/Annots" not in obj:
                        obj["/Annots"] = A([])
                    obj["/Annots"].append(annot)
                    obj["/Tabs"] = N("/S")
                    existing_rects.setdefault(number, []).append(norm_rect(rect))
                    _link_append_k(target, D(Type=N("/OBJR"), Obj=annot, Pg=obj))
                    tree[next_key] = target
                    next_key += 1
                    stats["link_annotations"] += 1

        for child in _note_k_items(root.get("/K")):
            if _note_is_struct_elem(child):
                process(child, None)
        for number, code in streams.items():
            pdf.pages[number].obj["/Contents"] = pdf.make_stream(pikepdf.unparse_content_stream(code))
        _link_write_parent_tree(pdf, root, tree)
        root["/ParentTreeNextKey"] = max(next_key, int(root.get("/ParentTreeNextKey", 0) or 0))
        pdf.save(pdf_path)
    return stats

# =============================================================================
# ORIGINAL CELL 3f
# =============================================================================
# =============================================================================
# CELL 3f — TABLE STRUCTURE + COMPLEX HEADER ASSOCIATIONS
# =============================================================================
# <P> under TH/TD is unwrapped by default when the option is True; required properties move to Span.
# Header relationships come from the logical grid. Irregular grids are reported, never guessed.

def _tbl_struct_children(elem):
    return [kid for kid in _note_k_items(elem.get("/K")) if _note_is_struct_elem(kid)]


def _tbl_role(elem):
    try:
        return str(elem.get("/S", ""))
    except Exception:
        return ""


def _tbl_find_rows(table_elem):
    rows, seen = [], set()

    def walk(container):
        for child in _tbl_struct_children(container):
            role = _tbl_role(child)
            if role == "/TR":
                key = _note_obj_key(child)
                if key not in seen:
                    rows.append(child)
                    seen.add(key)
            elif role != "/Table":  # nested tables are separate
                walk(child)

    walk(table_elem)
    return rows


def _tbl_get_attr_dict(elem, create=False):
    """The /A attribute dictionary owned by /Table (created on request)."""
    current = elem.get("/A")
    if _is_pdf_dictionary(current) and str(current.get("/O", "")) == "/Table":
        return current
    if isinstance(current, pikepdf.Array):
        for item in current:
            if _is_pdf_dictionary(item) and str(item.get("/O", "")) == "/Table":
                return item
        if not create:
            return None
        attrs = pikepdf.Dictionary(O=pikepdf.Name("/Table"))
        current.append(attrs)
        return attrs
    if not create:
        return None
    attrs = pikepdf.Dictionary(O=pikepdf.Name("/Table"))
    elem["/A"] = attrs if current is None else pikepdf.Array([current, attrs])
    return attrs


def _tbl_read_int(elem, key, default=1):
    attrs = _tbl_get_attr_dict(elem)
    value = attrs.get(key) if attrs is not None else None
    try:
        return max(1, int(value)) if value is not None else default
    except Exception:
        return default


def _tbl_set_attr(elem, key, value):
    _tbl_get_attr_dict(elem, create=True)[key] = value


def _tbl_id_text(value):
    try:
        return "" if value is None else str(value).strip()
    except Exception:
        return ""


def _tbl_build_grid(rows):
    """Logical grid from existing RowSpan/ColSpan."""
    occupied, records, warnings_out = {}, [], []
    for row_index, row_elem in enumerate(rows):
        direct = _tbl_struct_children(row_elem)
        cells = [k for k in direct if _tbl_role(k) in ("/TH", "/TD")]
        others = [_tbl_role(k) for k in direct if _tbl_role(k) not in ("/TH", "/TD")]
        if others:
            warnings_out.append({"row": row_index + 1, "issue": "TR has children other than TH/TD", "child_roles": others})
        if not cells:
            warnings_out.append({"row": row_index + 1, "issue": "TR has no direct TH/TD cells"})
        for cell_index, cell in enumerate(cells):
            rowspan, colspan = _tbl_read_int(cell, "/RowSpan"), _tbl_read_int(cell, "/ColSpan")
            col_index = 0
            while any((r, c) in occupied for r in range(row_index, row_index + rowspan)
                      for c in range(col_index, col_index + colspan)):
                col_index += 1
                if col_index > 10000:
                    raise ValueError("Unable to position table cells; span collision loop exceeded limit")
            record = {"elem": cell, "role": _tbl_role(cell), "row": row_index, "col": col_index,
                      "rowspan": rowspan, "colspan": colspan, "cell_index": cell_index, "row_elem": row_elem}
            records.append(record)
            for r in range(row_index, row_index + rowspan):
                for c in range(col_index, col_index + colspan):
                    occupied[(r, c)] = record
            if rowspan > 1 and row_index + rowspan > len(rows):
                warnings_out.append({"row": row_index + 1, "cell": cell_index + 1,
                                     "issue": "RowSpan extends beyond the available rows", "rowspan": rowspan})
    row_widths = []
    for row_index in range(len(rows)):
        columns = sorted(c for (r, c) in occupied if r == row_index)
        if not columns:
            row_widths.append(0)
            continue
        if columns != list(range(max(columns) + 1)):
            warnings_out.append({"row": row_index + 1, "issue": "Logical row has a gap after spans",
                                 "occupied_columns_zero_based": columns})
        row_widths.append(max(columns) + 1)
    grid_width = max(row_widths, default=0)
    for record in records:
        record["grid_width"] = grid_width
    regular = bool(row_widths) and len(set(row_widths)) == 1 and all(w > 0 for w in row_widths)
    if row_widths and not regular:
        warnings_out.append({"issue": "Table is irregular after declared spans", "logical_row_widths": row_widths})
    return records, occupied, row_widths, regular, warnings_out


def _tbl_flatten_k_arrays(value):
    if isinstance(value, pikepdf.Array):
        out = []
        for child in value:
            out.extend(_tbl_flatten_k_arrays(child))
        return out
    return [value] if value is not None else []


def _tbl_direct_mcid_refs(items, inherited_page_ref):
    refs = []
    for item in items:
        if _is_mcid_int(item):
            if inherited_page_ref is None:
                raise ValueError("a direct MCID has no resolvable /Pg")
            refs.append((inherited_page_ref, int(item)))
        elif _is_pdf_dictionary(item) and not _note_is_struct_elem(item) and item.get("/MCID") is not None:
            page_ref = item.get("/Pg") or inherited_page_ref
            if page_ref is None:
                raise ValueError(f"MCID {int(item['/MCID'])} has no resolvable /Pg")
            refs.append((page_ref, int(item["/MCID"])))
    return refs


def _tbl_parent_tree_slots_for_refs(struct_root, refs):
    slots = []
    for page_ref, mcid in refs:
        if not _is_pdf_dictionary(page_ref) or page_ref.get("/StructParents") is None:
            raise ValueError(f"page for MCID {mcid} has no /StructParents")
        parent_array = _note_find_parent_tree_array(struct_root, page_ref["/StructParents"])
        if parent_array is None or mcid < 0 or mcid >= len(parent_array):
            raise ValueError(f"ParentTree slot for MCID {mcid} is missing")
        slots.append((parent_array, mcid))
    return slots


def _tbl_metric_count(value):
    """Normalize unwrapping metrics from mixed helper versions to an integer."""
    if value is None:
        return 0
    if isinstance(value, bool):
        return int(value)
    if isinstance(value, (int, float)):
        return int(value)
    if isinstance(value, (list, tuple, set)):
        return len(value)
    if isinstance(value, dict):
        return len(value)
    try:
        return int(value)
    except (TypeError, ValueError, OverflowError):
        return 0


def _tbl_unwrap_cell_paragraphs(pdf, struct_root, cell_record, table_elem):
    """Remove direct P wrappers from TH/TD while preserving MCID and semantic properties.

    If the P carries extra properties (for example /Lang, /ActualText, /Alt,
    /A, /C or /ID), those properties are retained on a /Span child. Otherwise
    its content is moved directly into the cell. In both cases the ParentTree
    owner and child /P pointers are updated. Unsafe Form-XObject MCRs are left
    intact and reported rather than corrupting the ParentTree.
    """
    cell = cell_record["elem"]
    row_elem = cell_record.get("row_elem")
    page_fallback = cell.get("/Pg") or (row_elem.get("/Pg") if row_elem is not None else None) or table_elem.get("/Pg")
    if cell.get("/K") is None:
        return {"unwrapped": 0, "as_span": 0, "skipped": 0, "reasons": []}, False

    rebuilt, unwrapped, as_span, skipped, reasons, mutated = [], 0, 0, 0, [], False
    for child in _tbl_flatten_k_arrays(cell.get("/K")):
        if not (_note_is_struct_elem(child) and _tbl_role(child) == "/P"):
            rebuilt.append(child)
            continue

        p_kids = _tbl_flatten_k_arrays(child.get("/K"))
        if not p_kids:
            unwrapped += 1
            mutated = True
            continue

        effective_page = child.get("/Pg") or page_fallback
        # Keep P-level semantic data, but remove the block-level P role.
        structural_keys = {"/Type", "/S", "/P", "/K", "/Pg"}
        extra_keys = [str(k) for k in child.keys() if str(k) not in structural_keys]
        parent_target = cell
        span = None

        try:
            # Validate every page MCID's ParentTree slot before mutating either tree.
            direct_refs = _tbl_direct_mcid_refs(p_kids, effective_page)
            if any(_is_pdf_dictionary(item) and item.get("/Stm") is not None
                   for item in p_kids if not _note_is_struct_elem(item)):
                raise ValueError("Form-XObject MCR inside table-cell P requires Form ParentTree handling; preserved")
            parent_slots = _tbl_parent_tree_slots_for_refs(struct_root, direct_refs) if direct_refs else []
            if effective_page is None and any(_note_is_struct_elem(i) and i.get("/Pg") is None for i in p_kids):
                raise ValueError("nested child inherits /Pg from P but no page can be resolved")

            if extra_keys:
                span_dict = pikepdf.Dictionary(
                    Type=pikepdf.Name("/StructElem"), S=pikepdf.Name("/Span"), P=cell,
                    K=pikepdf.Array())
                for key in extra_keys:
                    span_dict[key] = child[key]
                # StructElem entries should be indirect objects in the structure tree.
                span = pdf.make_indirect(span_dict)
                parent_target = span
                as_span += 1

            replacements = []
            for item in p_kids:
                if _is_mcid_int(item):
                    replacements.append(pikepdf.Dictionary(
                        Type=pikepdf.Name("/MCR"), Pg=effective_page, MCID=int(item)))
                else:
                    if (_is_pdf_dictionary(item) and not _note_is_struct_elem(item)
                            and item.get("/MCID") is not None and item.get("/Pg") is None
                            and effective_page is not None):
                        item["/Pg"] = effective_page
                    if _note_is_struct_elem(item):
                        item["/P"] = parent_target
                        if item.get("/Pg") is None and effective_page is not None:
                            item["/Pg"] = effective_page
                    replacements.append(item)

            if span is not None:
                span["/K"] = pikepdf.Array(replacements)
                rebuilt.append(span)
            else:
                rebuilt.extend(replacements)

            for parent_array, mcid in parent_slots:
                parent_array[mcid] = parent_target
            unwrapped += 1
            mutated = True
        except Exception as exc:
            skipped += 1
            reasons.append({"reason": f"P wrapper preserved because unwrapping was unsafe: {type(exc).__name__}: {exc}"})
            rebuilt.append(child)

    if mutated:
        if rebuilt:
            cell["/K"] = pikepdf.Array(rebuilt)
        elif "/K" in cell:
            del cell["/K"]
    return {"unwrapped": unwrapped, "as_span": as_span, "skipped": skipped, "reasons": reasons}, mutated


def _tbl_make_unique_id(base, used_ids):
    candidate = re.sub(r"[^A-Za-z0-9_.-]+", "_", base).strip("_.-") or "table_header"
    if candidate[0].isdigit():
        candidate = "id_" + candidate
    result, suffix = candidate, 2
    while result in used_ids:
        result = f"{candidate}_{suffix}"
        suffix += 1
    used_ids.add(result)
    return result


def _tbl_associated_header_records(cell_record, header_records):
    """Return applicable column/row headers for a logical table cell.

    Multi-level column headers are cumulative: a leaf header inherits every
    overlapping group header above it. Full-width section headers are different:
    only the nearest preceding section header applies, otherwise later sections
    would incorrectly inherit earlier section labels as well.
    """
    r0, c0 = int(cell_record["row"]), int(cell_record["col"])
    r1, c1 = r0 + int(cell_record["rowspan"]), c0 + int(cell_record["colspan"])
    row_groups = [h for h in header_records
                  if h is not cell_record and h.get("header_kind") == "row_group"
                  and int(h["row"]) < r0]
    nearest_group = max(row_groups, key=lambda h: (int(h["row"]), int(h["col"])), default=None)

    associated = []
    for h in header_records:
        if h is cell_record:
            continue
        if h.get("header_kind") == "row_group" and h is not nearest_group:
            continue
        hr0, hc0 = int(h["row"]), int(h["col"])
        hr1, hc1 = hr0 + int(h["rowspan"]), hc0 + int(h["colspan"])
        above = hr1 <= r0 and max(hc0, c0) < min(hc1, c1)
        left = hc1 <= c0 and max(hr0, r0) < min(hr1, r1)
        if above or left:
            associated.append(h)
    return sorted(associated, key=lambda item: (int(item["row"]), int(item["col"])))


def _tbl_json_text(node):
    parts = []
    if isinstance(node, dict):
        if isinstance(node.get("content"), str) and node["content"].strip():
            parts.append(node["content"])
        for key in ("kids", "children"):
            if isinstance(node.get(key), list):
                parts.extend(_tbl_json_text(child) for child in node[key])
    elif isinstance(node, list):
        parts.extend(_tbl_json_text(child) for child in node)
    return " ".join(p for p in parts if p)


def _tbl_json_page_numbers(node):
    pages = set()
    if isinstance(node, dict):
        if node.get("page number") is not None:
            try:
                pages.add(int(node["page number"]))
            except Exception:
                pass
        for key in ("kids", "children"):
            if isinstance(node.get(key), list):
                for child in node[key]:
                    pages.update(_tbl_json_page_numbers(child))
    elif isinstance(node, list):
        for child in node:
            pages.update(_tbl_json_page_numbers(child))
    return pages


def _tbl_collect_opendataloader_candidates(pdf_path, reports_dir):
    """OpenDataLoader's visual table JSON (incl. row/column spans), page-layout based."""
    candidates, warnings_out = [], []
    if not INFER_TABLE_SPANS_FROM_OPENDATALOADER:
        return candidates, warnings_out
    layout_dir = Path(reports_dir) / f".{Path(pdf_path).stem}_odl_table_layout"
    shutil.rmtree(layout_dir, ignore_errors=True)
    layout_dir.mkdir(parents=True, exist_ok=True)
    try:
        opendataloader_pdf.convert(input_path=str(pdf_path), output_dir=str(layout_dir), format="json",
                                   quiet=True, use_struct_tree=False, table_method="cluster", image_output="off")
        json_files = sorted(layout_dir.rglob("*.json"))
        if not json_files:
            warnings_out.append("OpenDataLoader table inference returned no JSON; existing spans retained.")
        for json_path in json_files:
            try:
                payload = json.loads(json_path.read_text(encoding="utf-8"))
            except Exception as exc:
                warnings_out.append(f"Could not parse {json_path.name}: {exc}")
                continue

            def walk(node):
                if isinstance(node, dict):
                    rows = node.get("rows")
                    if isinstance(rows, list) and ("table" in str(node.get("type", "")).casefold() or "number of columns" in node):
                        cells = []
                        for row_index, row in enumerate(rows):
                            if not isinstance(row, dict):
                                continue
                            for cell in row.get("cells", []) or []:
                                if not isinstance(cell, dict):
                                    continue
                                kids = cell.get("kids", []) or []
                                cells.append({"text": _tbl_json_text(kids) or str(cell.get("content", "") or ""),
                                              "row_span": max(1, int(cell.get("row span", 1) or 1)),
                                              "column_span": max(1, int(cell.get("column span", 1) or 1)),
                                              "page_numbers": sorted(_tbl_json_page_numbers(kids))})
                        if cells:
                            table_pages = _tbl_json_page_numbers(node)
                            candidates.append({"source_json": str(json_path), "table_id": node.get("id"),
                                               "page_numbers": sorted(table_pages), "cells": cells})
                        return
                    for key in ("kids", "children"):
                        if isinstance(node.get(key), list):
                            for child in node[key]:
                                walk(child)
                elif isinstance(node, list):
                    for child in node:
                        walk(child)

            walk(payload)
    except Exception as exc:
        warnings_out.append(f"OpenDataLoader visual table inference failed: {type(exc).__name__}: {exc}. Existing spans retained.")
    finally:
        shutil.rmtree(layout_dir, ignore_errors=True)
    return candidates, warnings_out


def _tbl_normalize_match_text(value):
    return re.sub(r"[^a-z0-9]+", "", str(value or "").casefold())


def _tbl_char_is_bold(char):
    """Read common bold font-name signals without depending on a font vendor."""
    name = str((char or {}).get("fontname", "")).split("+", 1)[-1]
    return bool(re.search(r"(?i)(?:bold|heavy|black|demi|semibold)", name))


def _tbl_attach_tagged_cell_text(records, page_index_by_key, chars_by_key, rows, table_elem):
    for record in records:
        page_ref = record["elem"].get("/Pg") or rows[record["row"]].get("/Pg") or table_elem.get("/Pg")
        entries = []
        _note_collect_mcrs(record["elem"].get("/K"), page_ref, page_index_by_key, entries)
        cell_chars = _note_chars_for_entries(entries, chars_by_key)
        record["text"] = _note_chars_text(cell_chars)
        visible_chars = [char for char in cell_chars if str(char.get("text", "")).strip()]
        record["char_count"] = len(visible_chars)
        record["bold_ratio"] = (
            sum(1 for char in visible_chars if _tbl_char_is_bold(char)) / len(visible_chars)
            if visible_chars else None
        )
        record["font_names"] = sorted({str(char.get("fontname", "")) for char in visible_chars
                                       if char.get("fontname")})
        record["page_indices"] = sorted({p for p, _ in entries})
        if not record["page_indices"]:
            page_index = page_index_by_key.get(_note_obj_key(page_ref))
            if page_index is not None:
                record["page_indices"] = [page_index]


def _tbl_match_opendataloader_candidate(records, candidates):
    from difflib import SequenceMatcher
    tagged = [_tbl_normalize_match_text(r.get("text", "")) for r in records]
    tagged_pages = {p + 1 for r in records for p in r.get("page_indices", [])}
    best, best_score = None, 0.0
    for candidate in candidates:
        cells = candidate.get("cells", [])
        if len(cells) != len(records):
            continue
        candidate_pages = set(candidate.get("page_numbers", [])) | {p for c in cells for p in c.get("page_numbers", [])}
        if tagged_pages and candidate_pages and not (tagged_pages & candidate_pages):
            continue
        scores = []
        for t, cell in zip(tagged, cells):
            layout = _tbl_normalize_match_text(cell.get("text", ""))
            scores.append(1.0 if not t and not layout else 0.0 if not t or not layout else SequenceMatcher(None, t, layout).ratio())
        score = sum(scores) / max(1, len(scores))
        if score > best_score:
            best, best_score = candidate, score
    if best is not None and best_score >= 0.82:
        return best, best_score, None
    return None, best_score, "No visual table matched the tagged cell sequence with sufficient confidence."


def _tbl_detect_first_row_header_cells(records):
    """Return high-confidence first-row header cells for an existing tagged table.

    OpenDataLoader and other taggers sometimes emit every cell as /TD even when
    the visible first row is an unambiguous column-header row. This conservative
    repair uses extracted text from the cells, not row position alone. It requires
    at least two recognizable header labels and at least one following data row.
    """
    first_row = sorted((r for r in records if int(r.get("row", -1)) == 0),
                       key=lambda r: int(r.get("col", 0)))
    body_cells = [r for r in records if int(r.get("row", -1)) > 0]
    if len(first_row) < 2 or not body_cells:
        return []

    normalized = [(_tbl_normalize_match_text(r.get("text", "")), r) for r in first_row]
    nonempty = [(label, record) for label, record in normalized if label]
    if len(nonempty) < 2:
        return []

    header_terms = (
        "number", "no", "question", "answer", "name", "date", "item",
        "description", "status", "category", "type", "amount", "rate",
        "service", "revision", "effective", "sheet", "page", "code",
        "reference", "contact", "unit", "quantity", "meter", "charge", "summary", "overview", "details",
        "notes", "total", "term", "provider", "program",
    )
    hits = sum(1 for label, _record in nonempty
               if any(label == term or label.startswith(term) for term in header_terms))

    # Specially recognize common FAQ tables, even when font metadata does not
    # expose bold styling and the column labels are split into individual glyphs.
    labels = {label for label, _record in nonempty}
    faq_header = ("number" in labels and
                  any(v.startswith("question") for v in labels) and
                  any(v.startswith("answer") for v in labels))
    generic_header = hits >= 2 and hits / max(1, len(nonempty)) >= 0.5
    if not (faq_header or generic_header):
        return []

    # A header row may contain a blank corner cell. Only promote cells with
    # readable text; a truly empty cell remains TD.
    return [record for label, record in normalized if label]


def _tbl_infer_definition_row_header_cells(records):
    """Infer first-column row headers in clear label/description tables.

    Requirements: a recognized column-header row; at least three body rows;
    exactly two logical columns; short non-numeric labels in column one; and
    substantially longer explanatory text in column two for nearly every row.
    This deliberately avoids promoting ordinary ID/status/value columns.
    """
    if not records:
        return []
    grid_width = max((int(r.get("col", 0)) + int(r.get("colspan", 1) or 1)
                      for r in records), default=0)
    if grid_width != 2:
        return []
    by_row = {}
    for record in records:
        by_row.setdefault(int(record.get("row", -1)), []).append(record)
    header_rows = sorted(row for row, cells in by_row.items()
                        if sum(1 for cell in cells if cell.get("role") == "/TH") >= 2)
    if not header_rows or header_rows[0] != 0:
        return []
    first_header = header_rows[0]
    body_rows = [row for row in sorted(by_row) if row > first_header]
    if len(body_rows) < 3:
        return []

    candidates, left_lengths, right_lengths = [], [], []
    valid_rows = 0
    for row_index in body_rows:
        cells = by_row[row_index]
        left = next((r for r in cells if int(r.get("col", -1)) == 0), None)
        right = next((r for r in cells if int(r.get("col", -1)) == 1), None)
        if left is None or right is None:
            continue
        left_text = re.sub(r"\s+", " ", str(left.get("text", ""))).strip()
        right_text = re.sub(r"\s+", " ", str(right.get("text", ""))).strip()
        if not left_text or not right_text:
            continue
        words = re.findall(r"[A-Za-z][A-Za-z0-9-]*", left_text)
        if (len(left_text) > 42 or not 1 <= len(words) <= 5
                or re.search(r"\d", left_text) or re.search(r"[.!?;:]", left_text)):
            continue
        if left.get("role") not in ("/TD", "/TH") or right.get("role") not in ("/TD", "/TH"):
            continue
        valid_rows += 1
        left_lengths.append(len(left_text))
        right_lengths.append(len(right_text))
        candidates.append(left)

    if valid_rows < 3 or valid_rows / len(body_rows) < 0.75:
        return []
    left_mid = sorted(left_lengths)[len(left_lengths) // 2]
    right_mid = sorted(right_lengths)[len(right_lengths) // 2]
    if right_mid < 32 or right_mid < max(28, left_mid * 2.0):
        return []
    return [record for record in candidates if record.get("role") == "/TD"]


def _tbl_expected_simple_header_scope(record, header_records):
    """Return the expected PDF table-header Scope for a simple grid cell."""
    row_index = int(record.get("row", 0))
    col_index = int(record.get("col", 0))
    has_row_headers = any(int(item.get("col", -1)) == 0 and int(item.get("row", 0)) > 0
                          for item in header_records)
    has_column_headers = any(int(item.get("row", 0)) == 0 and int(item.get("col", -1)) > 0
                             for item in header_records)
    if row_index == 0 and col_index == 0:
        if has_row_headers and has_column_headers:
            return "/Both"
        if has_row_headers:
            return "/Row"
        if has_column_headers:
            return "/Column"
        return None
    if row_index == 0:
        return "/Column"
    if col_index == 0:
        return "/Row"
    return None


def _tbl_promote_definition_row_headers(records, report=None, table_number=None):
    """Promote verified label cells to TH Scope=Row without moving any MCIDs."""
    promoted = 0
    details = []
    for record in _tbl_infer_definition_row_header_cells(records):
        record["elem"]["/S"] = pikepdf.Name("/TH")
        record["role"] = "/TH"
        _tbl_set_attr(record["elem"], "/Scope", pikepdf.Name("/Row"))
        record["header_kind"] = "row"
        promoted += 1
        details.append({"row": int(record.get("row", 0)) + 1,
                        "column": int(record.get("col", 0)) + 1,
                        "text": str(record.get("text", ""))[:80]})
    if report is not None and promoted:
        report["row_header_cells_inferred"] = int(report.get("row_header_cells_inferred", 0) or 0) + promoted
        report.setdefault("row_header_inference_details", []).append({"table": table_number, "cells": details})
    return promoted


def _tbl_promote_inferred_header_cells(records, report=None, table_number=None):
    """Change high-confidence first-row TD elements to TH in-place.

    Content /K, MCID ownership and ParentTree entries are unchanged because the
    same structure element is retained; only its semantic role changes.
    """
    candidates = _tbl_detect_first_row_header_cells(records)
    promoted = 0
    for record in candidates:
        if record.get("role") == "/TH":
            continue
        if record.get("role") != "/TD":
            continue
        record["elem"]["/S"] = pikepdf.Name("/TH")
        record["role"] = "/TH"
        promoted += 1
    if report is not None and promoted:
        report["header_cells_inferred"] = int(report.get("header_cells_inferred", 0) or 0) + promoted
        report["tables_with_inferred_header_rows"] = int(
            report.get("tables_with_inferred_header_rows", 0) or 0) + 1
        report.setdefault("header_inference_details", []).append({
            "table": table_number, "row": 1, "cells_promoted": promoted,
            "method": "first_row_header_label_text",
        })
    return promoted


_TBL_UNIT_LABEL_RE = re.compile(
    r"^(?:[#%°$€£]?[A-Za-zµμ]{1,5}|[#%])(?:\s*/\s*(?:[#%°$€£]?[A-Za-zµμ]{1,6}|[#%]))?(?:[²³0-9]+)?$"
)


def _tbl_is_unit_label(value):
    text = re.sub(r"\s+", "", str(value or "")).strip()
    if not text or len(text) > 16 or not _TBL_UNIT_LABEL_RE.fullmatch(text):
        return False
    # Do not treat abbreviations such as CO, HC or NOx as units merely because
    # they are short alphabetic strings. Require a unit delimiter/symbol or a
    # recognised stand-alone unit token.
    standalone_units = {
        "g", "mg", "kg", "µg", "μg", "m", "mm", "cm", "km", "mi", "ft", "in",
        "l", "ml", "cl", "s", "sec", "min", "h", "hr", "hrs", "w", "kw", "mw",
        "j", "kj", "pa", "kpa", "mpa", "n", "nm", "rpm", "mph", "kph", "kwh",
        "mol", "ppm", "ppb", "db", "k", "°c", "°f", "%",
    }
    return ("/" in text or any(symbol in text for symbol in "#%°$€£")
            or text.casefold() in standalone_units)


def _tbl_is_short_section_label(value):
    text = re.sub(r"\s+", " ", str(value or "")).strip()
    if not text or len(text) > 48 or re.search(r"[.!?;:]", text):
        return False
    words = re.findall(r"[A-Za-z][A-Za-z0-9-]*", text)
    return 1 <= len(words) <= 5 and not re.search(r"\d", text)


def _tbl_weighted_bold_ratio(records):
    weighted_bold = 0.0
    total = 0
    for record in records:
        ratio = record.get("bold_ratio")
        if ratio is None:
            continue
        count = max(1, int(record.get("char_count", 0) or 0))
        weighted_bold += max(0.0, min(1.0, float(ratio))) * count
        total += count
    return weighted_bold / total if total else None


def _tbl_infer_additional_header_cells(records, row_widths):
    """Identify multi-tier column headers, unit headers, and full-width row groups.

    The detector is deliberately evidence-based. It requires structural span
    relationships plus either strong typography or unambiguous unit/section
    patterns. It does not promote arbitrary first data rows.

    Returns [(record, kind)] where kind is ``column``, ``unit`` or ``row_group``.
    This pure helper is also covered by synthetic regression tests.
    """
    if not records or not row_widths:
        return []
    grid_width = max((int(width or 0) for width in row_widths), default=0)
    if grid_width < 2:
        return []
    by_row = {}
    for record in records:
        by_row.setdefault(int(record.get("row", -1)), []).append(record)
    header_rows = sorted({r for r, cells in by_row.items() if any(c.get("role") == "/TH" for c in cells)})
    if not header_rows:
        return []

    proposals = {}
    first_header_row = header_rows[0]
    primary_headers = [r for r in by_row.get(first_header_row, []) if r.get("role") == "/TH"]
    has_grouped_top_headers = any(int(r.get("rowspan", 1)) > 1 or int(r.get("colspan", 1)) > 1
                                  for r in primary_headers)
    candidate_row_index = first_header_row + 1
    candidate_cells = sorted(
        (r for r in by_row.get(candidate_row_index, []) if r.get("role") == "/TD" and str(r.get("text", "")).strip()),
        key=lambda r: int(r.get("col", 0)),
    )

    # Case A: a true second header tier. Require merged/group headings above,
    # at least three short labels below, bold label typography, and regular body.
    if has_grouped_top_headers and len(candidate_cells) >= 3:
        all_short = all(len(str(r.get("text", "")).strip()) <= 24
                        and re.search(r"[A-Za-z]", str(r.get("text", "")))
                        for r in candidate_cells)
        bold_ratio = _tbl_weighted_bold_ratio(candidate_cells)
        body_cells = [r for row, cells in by_row.items() if row > candidate_row_index
                      for r in cells if r.get("role") in ("/TD", "/TH")
                      and not (int(r.get("col", 0)) == 0
                               and int(r.get("colspan", 1)) >= grid_width
                               and _tbl_is_short_section_label(r.get("text", "")))]
        body_bold = _tbl_weighted_bold_ratio(body_cells)
        top_coverage = all(
            any(int(h["col"]) < int(r["col"]) + int(r.get("colspan", 1))
                and int(h["col"]) + int(h.get("colspan", 1)) > int(r["col"])
                for h in primary_headers)
            for r in candidate_cells
        )
        if (all_short and top_coverage and bold_ratio is not None and bold_ratio >= 0.70
                and body_bold is not None and body_bold <= 0.50):
            for record in candidate_cells:
                proposals[id(record)] = (record, "column")

    # Case B: unit labels in an extra header row. These are commonly italic,
    # not bold, and may span several leaf columns (e.g. g/km above CO..PM).
    top_has_rowspans = any(int(r.get("rowspan", 1)) > 1 for r in primary_headers)
    unit_cells = candidate_cells
    unit_shape = bool(unit_cells) and any(int(r.get("colspan", 1)) > 1 for r in unit_cells)
    if top_has_rowspans and unit_shape and all(_tbl_is_unit_label(r.get("text", "")) for r in unit_cells):
        for record in unit_cells:
            proposals[id(record)] = (record, "unit")

    # Case C: section/row-group labels represented as one full-width cell.
    # Long narrative footnotes and table captions are intentionally excluded.
    for row_index in sorted(by_row):
        cells = [r for r in by_row[row_index] if r.get("role") in ("/TD", "/TH")]
        if len(cells) != 1:
            continue
        record = cells[0]
        if (row_index <= first_header_row or int(record.get("col", 0)) != 0
                or int(record.get("colspan", 1)) < grid_width
                or not _tbl_is_short_section_label(record.get("text", ""))):
            continue
        before_has_table_content = any(
            row < row_index and any(r.get("role") in ("/TH", "/TD") for r in row_cells)
            for row, row_cells in by_row.items()
        )
        after_has_data = any(
            row > row_index and sum(1 for r in row_cells if r.get("role") in ("/TH", "/TD")) >= 2
            for row, row_cells in by_row.items()
        )
        if before_has_table_content and after_has_data:
            proposals[id(record)] = (record, "row_group")

    return list(proposals.values())


def _tbl_promote_additional_header_cells(records, row_widths, report=None, table_number=None):
    """Promote verified extra header tiers/section labels without moving MCIDs."""
    promoted = {"column": 0, "row_group": 0, "modified": 0}
    details = []
    for record, kind in _tbl_infer_additional_header_cells(records, row_widths):
        was_td = record.get("role") == "/TD"
        if was_td:
            record["elem"]["/S"] = pikepdf.Name("/TH")
            record["role"] = "/TH"
        elif record.get("role") != "/TH":
            continue
        previous_kind = record.get("header_kind")
        record["header_kind"] = kind
        scope = "/Row" if kind == "row_group" else "/Column"
        attrs = _tbl_get_attr_dict(record["elem"])
        existing_scope = str(attrs.get("/Scope", "")).lstrip("/") if attrs is not None else ""
        scope_changed = existing_scope != scope.lstrip("/")
        if scope_changed:
            _tbl_set_attr(record["elem"], "/Scope", pikepdf.Name(scope))
        if was_td:
            promoted["column" if kind in ("column", "unit") else kind] += 1
        if was_td or previous_kind != kind or scope_changed:
            promoted["modified"] += 1
        details.append({"row": int(record.get("row", 0)) + 1,
                        "column": int(record.get("col", 0)) + 1,
                        "kind": kind, "text": str(record.get("text", ""))[:100],
                        "already_th": not was_td})
    if report is not None and details:
        report["multi_level_header_cells_inferred"] = int(
            report.get("multi_level_header_cells_inferred", 0) or 0) + promoted["column"]
        report["row_group_header_cells_inferred"] = int(
            report.get("row_group_header_cells_inferred", 0) or 0) + promoted["row_group"]
        report.setdefault("additional_header_inference_details", []).append({
            "table": table_number, "promoted": details,
        })
    return promoted


def _tbl_remove_headers_attribute(elem):
    attrs = _tbl_get_attr_dict(elem)
    if attrs is not None and "/Headers" in attrs:
        del attrs["/Headers"]
        return True
    return False


def _tbl_apply_inferred_spans(records, candidate, table_number, report):
    changed = False
    for record, cell in zip(records, candidate.get("cells", [])):
        for key, inferred in (("/RowSpan", max(1, int(cell.get("row_span", 1) or 1))),
                              ("/ColSpan", max(1, int(cell.get("column_span", 1) or 1)))):
            existing = _tbl_read_int(record["elem"], key, 1)
            if existing == inferred:
                continue
            if existing > 1:
                report["warnings"].append(f"Table {table_number}: kept existing {key}={existing} (visual inference {inferred}).")
                continue
            if inferred > 1:
                _tbl_set_attr(record["elem"], key, int(inferred))
                report["visual_spans_inferred"] += 1
                changed = True
    return changed


def _tbl_infer_spans_by_page(records, candidates, table_number, report):
    groups, no_page = {}, []
    for record in records:
        pages = record.get("page_indices", [])
        if len(pages) == 1:
            groups.setdefault(pages[0] + 1, []).append(record)
        elif not pages:
            no_page.append(record)
        else:
            report["warnings"].append(f"Table {table_number}: cell r{record['row'] + 1}c{record['col'] + 1} spans pages; span inference skipped.")
    if no_page and not groups:
        groups[None] = records
    used, changed, summaries = set(), False, []
    for page_number, page_records in sorted(groups.items(), key=lambda kv: (kv[0] is None, kv[0] or 0)):
        available = []
        for candidate in candidates:
            if id(candidate) in used:
                continue
            pages = set(candidate.get("page_numbers", [])) | {p for c in candidate.get("cells", []) for p in c.get("page_numbers", [])}
            if page_number is None or not pages or page_number in pages:
                available.append(candidate)
        if not available:
            continue
        candidate, score, reason = _tbl_match_opendataloader_candidate(page_records, available)
        if candidate is None:
            report["warnings"].append(f"Table {table_number} page {page_number or 'unknown'}: {reason} (best {score:.3f}).")
            continue
        used.add(id(candidate))
        changed = _tbl_apply_inferred_spans(page_records, candidate, table_number, report) or changed
        summaries.append({"page": page_number, "opendataloader_table_id": candidate.get("table_id"),
                          "text_match_score": round(score, 4), "cells_matched": len(page_records)})
    return changed, summaries


def _tbl_visual_header_confidence(row):
    """Return the normalized, nonempty visible labels and their header confidence."""
    values = [str(value or "").strip() for value in (row or [])]
    nonempty = [(index, value, _tbl_normalize_match_text(value))
                for index, value in enumerate(values) if _tbl_normalize_match_text(value)]
    labels = [entry[2] for entry in nonempty]
    if len(labels) < 2:
        return nonempty, 0
    header_terms = (
        "number", "no", "question", "answer", "name", "date", "item",
        "description", "status", "category", "type", "amount", "rate",
        "service", "revision", "effective", "sheet", "page", "code",
        "reference", "contact", "unit", "quantity", "meter", "charge", "summary", "overview", "details",
        "notes", "total", "term", "provider", "program",
    )
    hits = sum(1 for label in labels
               if any(label == term or label.startswith(term) for term in header_terms))
    faq = ("number" in labels and any(v.startswith("question") for v in labels)
           and any(v.startswith("answer") for v in labels))
    return nonempty, (3 if faq else hits)


def _tbl_match_visual_table_candidate(records, row_widths, candidates):
    """Match a tagged Table to a same-page visual grid using page, shape and header text."""
    first_row = sorted((r for r in records if int(r.get("row", -1)) == 0),
                       key=lambda r: int(r.get("col", 0)))
    if len(first_row) < 2:
        return None, 0.0, "Tagged first row has fewer than two cells."
    tagged_pages = {int(page) + 1 for r in records for page in r.get("page_indices", [])}
    tagged_row_count = max((int(r.get("row", 0)) for r in records), default=0) + 1
    tagged_col_count = max((int(r.get("col", 0)) + int(r.get("colspan", 1)) for r in records), default=0)
    best, best_score = None, -1.0
    for candidate in candidates:
        candidate_page = candidate.get("page")
        if tagged_pages and candidate_page is not None and int(candidate_page) not in tagged_pages:
            continue
        rows_text = candidate.get("rows_text") or []
        if not rows_text:
            continue
        header_cells, header_hits = _tbl_visual_header_confidence(rows_text[0])
        if header_hits < 2 or len(header_cells) < 2:
            continue
        visual_rows = int(candidate.get("rows", len(rows_text)) or len(rows_text))
        visual_cols = int(candidate.get("columns", len(rows_text[0]) if rows_text else 0) or 0)
        nonempty_cols = len(header_cells)
        first_count = len(first_row)
        col_compatible = (visual_cols == tagged_col_count or nonempty_cols == first_count
                          or visual_cols == first_count)
        if not col_compatible:
            continue
        row_delta = abs(visual_rows - tagged_row_count)
        # A tagger may split a continuation row, but candidates must still be close in size.
        if row_delta > max(2, round(tagged_row_count * 0.35)):
            continue
        page_score = 8.0 if candidate_page is not None and int(candidate_page) in tagged_pages else 0.0
        row_score = 5.0 - min(5.0, float(row_delta) * 1.5)
        col_score = 4.0
        header_score = min(3.0, float(header_hits))
        score = page_score + row_score + col_score + header_score
        if score > best_score:
            best, best_score = candidate, score
    if best is None:
        return None, 0.0, "No same-page visual table with a confident header row matched this tagged table."
    return best, best_score, None


def _tbl_apply_visual_header_text(records, candidate):
    """Use visual extraction only to fill missing header text; never overwrite conflicting tagged text."""
    rows_text = candidate.get("rows_text") or []
    if not rows_text:
        return 0, []
    visual_row = list(rows_text[0] or [])
    first_row = sorted((r for r in records if int(r.get("row", -1)) == 0),
                       key=lambda r: int(r.get("col", 0)))
    if not first_row:
        return 0, []

    # Preserve empty geometric columns when the tagged grid includes them. If the
    # structure tree omitted blank spacer cells, map the visible labels in order.
    if len(first_row) == len(visual_row):
        pairs = list(zip(first_row, visual_row))
    else:
        visible = [value for value in visual_row if _tbl_normalize_match_text(value)]
        if len(visible) != len(first_row):
            return 0, []
        pairs = list(zip(first_row, visible))

    recovered, conflicts = 0, []
    for record, raw_value in pairs:
        incoming = str(raw_value or "").strip()
        incoming_norm = _tbl_normalize_match_text(incoming)
        if not incoming_norm:
            continue
        existing = str(record.get("text", "") or "").strip()
        existing_norm = _tbl_normalize_match_text(existing)
        if existing_norm and existing_norm != incoming_norm:
            conflicts.append({"row": 1, "col": int(record.get("col", 0)) + 1,
                              "tagged_text": existing[:100], "visual_text": incoming[:100]})
            continue
        if not existing_norm:
            record["text"] = incoming
            record["visual_header_text_recovered"] = True
            recovered += 1
    return recovered, conflicts


def _tbl_collect_visual_candidates(pdf_path):
    """Detect visible tables and preserve extracted row/cell text for semantic comparison."""
    candidates, warnings_out = [], []
    if not AUDIT_VISUAL_TABLES:
        return candidates, warnings_out
    try:
        with pymupdf.open(str(pdf_path)) as doc:
            for page_index in range(doc.page_count):
                try:
                    finder = doc.load_page(page_index).find_tables()
                    for table_index, table in enumerate(getattr(finder, "tables", []) or [], start=1):
                        bbox = getattr(table, "bbox", None)
                        try:
                            extracted = table.extract() or []
                            rows_text = [[str(cell or "") for cell in (row or [])] for row in extracted]
                        except Exception as exc:
                            rows_text = []
                            warnings_out.append(f"Page {page_index + 1}, visual table {table_index}: cell text extraction failed: {type(exc).__name__}: {exc}")
                        candidates.append({
                            "page": page_index + 1,
                            "visual_table_index_on_page": table_index,
                            "rows": int(getattr(table, "row_count", len(rows_text)) or len(rows_text)),
                            "columns": int(getattr(table, "col_count", max((len(r) for r in rows_text), default=0)) or 0),
                            "bbox": [float(v) for v in bbox] if bbox is not None else None,
                            "rows_text": rows_text,
                        })
                except Exception as exc:
                    warnings_out.append(f"Page {page_index + 1}: visual table detection failed: {type(exc).__name__}: {exc}")
    except Exception as exc:
        warnings_out.append(f"Visual table audit unavailable: {type(exc).__name__}: {exc}")
    return candidates, warnings_out


def _tbl_descendant_payload_flags(item, seen=None):
    """Return (has_MCID, has_OBJR) for a structure subtree, excluding attributes."""
    seen = set() if seen is None else seen
    if isinstance(item, pikepdf.Array):
        mcid = objr = False
        for child in item:
            child_mcid, child_objr = _tbl_descendant_payload_flags(child, seen)
            mcid = mcid or child_mcid
            objr = objr or child_objr
        return mcid, objr
    if _is_mcid_int(item):
        return True, False
    if not _is_pdf_dictionary(item):
        return False, False
    key = _note_obj_key(item)
    if key in seen:
        return False, False
    seen.add(key)
    kind = str(item.get("/Type", ""))
    if kind == "/OBJR":
        return False, True
    if item.get("/MCID") is not None:
        return item.get("/Stm") is None, False
    if _note_is_struct_elem(item):
        return _tbl_descendant_payload_flags(item.get("/K"), seen)
    return False, False


def _tbl_elem_text(elem, page_index_by_key, chars_by_key, inherited_page=None):
    """Extract visible text owned below a structure element using its MCID map."""
    nodes, seen = [], set()
    _note_collect_tree_nodes(elem, inherited_page, page_index_by_key, nodes, seen)
    if not nodes:
        return ""
    return _note_chars_text(_note_chars_for_entries(nodes[0].get("entries", []), chars_by_key))


def _tbl_direct_table_children(parent):
    return [child for child in _note_k_items(parent.get("/K"))
            if _note_is_struct_elem(child) and _tbl_role(child) == "/Table"]


def _tbl_table_page_number(table_elem, page_index_by_key):
    page_ref = _struct_effective_page(table_elem)
    page_index = page_index_by_key.get(_note_obj_key(page_ref)) if page_ref is not None else None
    return None if page_index is None else int(page_index) + 1


def _tbl_table_grid_shape(table_elem):
    rows = _tbl_find_rows(table_elem)
    if not rows:
        return 0, 0
    _records, _occupied, widths, _regular, _warnings = _tbl_build_grid(rows)
    return len(rows), max(widths, default=0)


def _tbl_table_row_payload(table_elem):
    has_mcid = has_objr = False
    for row in _tbl_find_rows(table_elem):
        row_mcid, row_objr = _tbl_descendant_payload_flags(row)
        has_mcid = has_mcid or row_mcid
        has_objr = has_objr or row_objr
    return has_mcid, has_objr


def _tbl_collapse_empty_duplicate_tables(struct_root, page_index_by_key, report):
    """Remove proven empty duplicate grids, moving their caption to the populated peer.

    A shell is removed only when it is on the same page and has the same row/grid
    shape as a populated Table sibling, and its rows own neither MCIDs nor OBJRs.
    Its Caption is preserved by moving it to the matching populated table.
    """
    removed, captions_moved, details = 0, 0, []
    # Re-scan parent containers because the structure tree may contain Tables under
    # Sections as well as directly under Document.
    all_nodes, seen = [], set()
    for root_item in _note_k_items(struct_root.get("/K")):
        _note_collect_tree_nodes(root_item, None, page_index_by_key, all_nodes, seen)
    parents = {}
    for node in all_nodes:
        elem = node.get("obj")
        if _tbl_role(elem) == "/Table":
            parent = elem.get("/P")
            if _note_is_struct_elem(parent):
                parents.setdefault(_note_obj_key(parent), (parent, []) )[1].append(elem)
    for parent, tables in parents.values():
        for shell in list(tables):
            if shell.get("/P") is None:
                continue
            shell_rows = _tbl_find_rows(shell)
            if not shell_rows:
                continue
            shell_mcid, shell_objr = _tbl_table_row_payload(shell)
            if shell_mcid or shell_objr:
                continue
            shell_page = _tbl_table_page_number(shell, page_index_by_key)
            shell_shape = _tbl_table_grid_shape(shell)
            peers = []
            for peer in tables:
                if _note_obj_key(peer) == _note_obj_key(shell):
                    continue
                if _tbl_table_page_number(peer, page_index_by_key) != shell_page:
                    continue
                if _tbl_table_grid_shape(peer) != shell_shape:
                    continue
                peer_mcid, _peer_objr = _tbl_table_row_payload(peer)
                if peer_mcid:
                    peers.append(peer)
            if not peers:
                continue
            target = peers[0]
            caption_items = [child for child in _note_k_items(shell.get("/K"))
                             if _note_is_struct_elem(child) and _tbl_role(child) == "/Caption"]
            for caption in caption_items:
                target_has_caption = any(_note_is_struct_elem(child) and _tbl_role(child) == "/Caption"
                                         for child in _note_k_items(target.get("/K")))
                if not target_has_caption:
                    _link_insert_k(target, 0, caption)
                    captions_moved += 1
                else:
                    # Keep a distinct caption as a sibling rather than discarding it.
                    _link_detach_from_parent(caption)
                    _link_insert_k(parent, _note_k_items(parent.get("/K")).index(target), caption)
            _link_detach_from_parent(shell)
            removed += 1
            details.append({"page": shell_page, "rows": shell_shape[0], "columns": shell_shape[1],
                            "merged_caption_into_table": _note_obj_key(target)})
    report["empty_duplicate_tables_removed"] = report.get("empty_duplicate_tables_removed", 0) + removed
    report["duplicate_table_captions_preserved"] = report.get("duplicate_table_captions_preserved", 0) + captions_moved
    if details:
        report.setdefault("empty_duplicate_table_details", []).extend(details)
    return removed


def _tbl_table_header_signature(table_elem, page_index_by_key, chars_by_key):
    rows = _tbl_find_rows(table_elem)
    if not rows:
        return ()
    records, _occupied, _widths, _regular, _warnings = _tbl_build_grid(rows)
    _tbl_attach_tagged_cell_text(records, page_index_by_key, chars_by_key, rows, table_elem)
    header = sorted((r for r in records if int(r.get("row", -1)) == 0),
                    key=lambda r: int(r.get("col", 0)))
    return tuple(_tbl_normalize_match_text(r.get("text", "")) for r in header
                 if _tbl_normalize_match_text(r.get("text", "")))


def _tbl_faq_question_number(text):
    """Parse a number-only cell from the questionnaire table."""
    match = re.fullmatch(r"\s*(\d{1,3})\s*\.?\s*", str(text or ""))
    return int(match.group(1)) if match else None


def _tbl_faq_row_question_number(cell_texts):
    """Find a standalone question number in any question-side grid column.

    Some tagging engines introduce empty spacer columns and put a question
    number in column 2 rather than the first cell. The answer column is
    deliberately excluded so numeric answer text cannot be mistaken for IDs.
    """
    for value in list(cell_texts or [])[:-1]:
        number = _tbl_faq_question_number(value)
        if number is not None:
            return number
    return None


def _tbl_faq_last_question_number(rows, table_elem, page_index_by_key, chars_by_key):
    """Return the latest question number even when a tagger puts it in a spacer column."""
    latest = None
    for row in rows:
        cells, texts = _tbl_row_cell_texts(row, page_index_by_key, chars_by_key, table_elem)
        if not cells:
            continue
        # Question numbers belong in the first logical column, but malformed grids
        # sometimes place a lone number in an adjacent spacer column. Ignore the
        # answer column so phone numbers or numeric answer text cannot be mistaken
        # for question labels.
        candidate = _tbl_faq_row_question_number(texts)
        if candidate is not None:
            latest = candidate
    return latest


def _tbl_faq_fragment_is_contiguous(root_table, fragment, page_index_by_key, chars_by_key):
    """Avoid absorbing unrelated same-header tables into the questionnaire.

    A fragment must either start with the next sequential question number, or
    start with an answer-only carry row followed by the next number (or be the
    final page's answer-only continuation).
    """
    root_rows = _tbl_find_rows(root_table)
    fragment_rows = _tbl_find_rows(fragment)
    if not root_rows or len(fragment_rows) < 2:
        return False, "fragment has too few rows to prove continuity"
    signature = _tbl_table_header_signature(fragment, page_index_by_key, chars_by_key)
    if signature[:3] != ("number", "questions", "answers"):
        return False, "fragment does not have the FAQ repeated header"
    latest = _tbl_faq_last_question_number(root_rows, root_table, page_index_by_key, chars_by_key)
    if latest is None:
        return False, "previous FAQ table has no parseable question number"
    body_rows = fragment_rows[1:]  # skip the repeated header row
    first_cells, first_texts = _tbl_row_cell_texts(body_rows[0], page_index_by_key, chars_by_key, fragment)
    if not first_cells:
        return False, "first body row has no cells"
    first_number = _tbl_faq_row_question_number(first_texts)
    if first_number is not None:
        return (first_number == latest + 1,
                "next question number is contiguous" if first_number == latest + 1
                else f"first question is {first_number}, expected {latest + 1}")
    populated = [index for index, value in enumerate(first_texts) if str(value or "").strip()]
    if len(populated) != 1 or populated[0] != len(first_cells) - 1:
        return False, "first body row is not an answer-only continuation"
    following_number = None
    for row in body_rows[1:]:
        cells, texts = _tbl_row_cell_texts(row, page_index_by_key, chars_by_key, fragment)
        if cells:
            following_number = _tbl_faq_row_question_number(texts)
            if following_number is not None:
                break
    if following_number is not None and following_number != latest + 1:
        return False, f"continuation is followed by question {following_number}, expected {latest + 1}"
    return True, "answer-only continuation at page boundary"


def _tbl_merge_faq_page_fragments(struct_root, page_index_by_key, chars_by_key, report):
    """Join page-level fragments of the same explicitly captioned FAQ table."""
    nodes, seen = [], set()
    for root_item in _note_k_items(struct_root.get("/K")):
        _note_collect_tree_nodes(root_item, None, page_index_by_key, nodes, seen)
    all_tables = [node["obj"] for node in nodes if _tbl_role(node["obj"]) == "/Table"]
    root_candidates = []
    for table in all_tables:
        caption_page = _struct_effective_page(table)
        caption_text = " ".join(_tbl_elem_text(child, page_index_by_key, chars_by_key, caption_page)
                                for child in _tbl_struct_children(table) if _tbl_role(child) == "/Caption")
        normalized_caption = _tbl_normalize_match_text(caption_text)
        if "public assessor option" in normalized_caption and "assessment questions" in normalized_caption:
            signature = _tbl_table_header_signature(table, page_index_by_key, chars_by_key)
            if len(signature) >= 3 and signature[:3] == ("number", "questions", "answers"):
                root_candidates.append((table, signature, _tbl_table_page_number(table, page_index_by_key)))
    if not root_candidates:
        report["continuous_faq_table_fragments_merged"] = report.get("continuous_faq_table_fragments_merged", 0)
        return 0
    root, signature, root_page = sorted(root_candidates, key=lambda item: (item[2] or 10**9))[0]
    parent = root.get("/P")
    if not _note_is_struct_elem(parent):
        return 0
    fragments = []
    for table in all_tables:
        if _note_obj_key(table) == _note_obj_key(root) or _note_obj_key(table.get("/P")) != _note_obj_key(parent):
            continue
        page_number = _tbl_table_page_number(table, page_index_by_key)
        if page_number is None or root_page is None or page_number <= root_page:
            continue
        if _tbl_table_header_signature(table, page_index_by_key, chars_by_key) == signature:
            has_mcid, _has_objr = _tbl_table_row_payload(table)
            if has_mcid:
                continuous, reason = _tbl_faq_fragment_is_contiguous(
                    root, table, page_index_by_key, chars_by_key)
                if continuous:
                    fragments.append((page_number, table))
                else:
                    report.setdefault("continuous_table_merge_warnings", []).append(
                        {"page": page_number, "reason": f"matching header but continuity could not be proven: {reason}"})
    fragments.sort(key=lambda item: item[0])
    root_k = _note_k_items(root.get("/K"))
    last_page = root_page
    merged = 0
    for page_number, fragment in fragments:
        # Require page adjacency. Do not bridge unrelated content or missing pages.
        if last_page is not None and page_number != last_page + 1:
            report.setdefault("continuous_table_merge_warnings", []).append(
                {"page": page_number, "reason": f"Non-consecutive page fragment; previous accepted page was {last_page}."})
            continue
        page_ref = _struct_effective_page(fragment)
        fragment_k = _note_k_items(fragment.get("/K"))
        rows = [child for child in fragment_k if _note_is_struct_elem(child) and _tbl_role(child) == "/TR"]
        other = [child for child in fragment_k if not (_note_is_struct_elem(child) and _tbl_role(child) == "/TR")]
        if not rows or other:
            report.setdefault("continuous_table_merge_warnings", []).append(
                {"page": page_number, "reason": "Fragment has non-row children or no direct TR rows; left separate."})
            continue
        for row in rows:
            row["/P"] = root
            # Table fragments are page-local. An explicit page on each TR prevents
            # MCIDs on later pages from inheriting the root table's first-page /Pg.
            if page_ref is not None:
                row["/Pg"] = page_ref
            root_k.append(row)
        root["/K"] = pikepdf.Array(root_k)
        _link_detach_from_parent(fragment)
        merged += 1
        last_page = page_number
    report["continuous_faq_table_fragments_merged"] = report.get("continuous_faq_table_fragments_merged", 0) + merged
    if merged:
        report["continuous_faq_table_pages"] = sorted({root_page} | {p for p, _ in fragments if p <= last_page})
    return merged


def _tbl_row_cell_texts(row, page_index_by_key, chars_by_key, table_elem):
    cells = [child for child in _tbl_struct_children(row) if _tbl_role(child) in ("/TH", "/TD")]
    out = []
    for cell in cells:
        inherited_page = cell.get("/Pg") or row.get("/Pg") or table_elem.get("/Pg")
        out.append(_tbl_elem_text(cell, page_index_by_key, chars_by_key, inherited_page))
    return cells, out


def _tbl_move_cell_content(source_cell, target_cell, struct_root, page_ref, prepend=False):
    """Move a cell's K children, preserving per-page MCID ownership.

    prepend=True is used when a question-number MCID was emitted as a separate
    structural row after its question text; it restores the number before the text.
    """
    source_items = _tbl_flatten_k_arrays(source_cell.get("/K"))
    if not source_items:
        return 0
    direct_refs = []
    replacements = []
    for item in source_items:
        if _is_mcid_int(item):
            if page_ref is None:
                raise ValueError("Continuation cell has a direct MCID but no page reference.")
            direct_refs.append((page_ref, int(item)))
            replacements.append(pikepdf.Dictionary(Type=pikepdf.Name("/MCR"), Pg=page_ref, MCID=int(item)))
        elif (_is_pdf_dictionary(item) and not _note_is_struct_elem(item)
              and item.get("/MCID") is not None):
            if item.get("/Stm") is not None:
                raise ValueError("Form-XObject MCR in continuation cell; not merged automatically.")
            item_page = item.get("/Pg") or page_ref
            if item_page is None:
                raise ValueError("Continuation MCR has no page reference.")
            item["/Pg"] = item_page
            direct_refs.append((item_page, int(item["/MCID"])))
            replacements.append(item)
        elif _note_is_struct_elem(item):
            item["/P"] = target_cell
            if item.get("/Pg") is None and page_ref is not None:
                item["/Pg"] = page_ref
            replacements.append(item)
        else:
            replacements.append(item)
    # Validate ParentTree slots before writing the destination K.
    parent_slots = _tbl_parent_tree_slots_for_refs(struct_root, direct_refs) if direct_refs else []
    dest_items = _tbl_flatten_k_arrays(target_cell.get("/K"))
    if prepend:
        dest_items = replacements + dest_items
    else:
        dest_items.extend(replacements)
    target_cell["/K"] = pikepdf.Array(dest_items)
    for parent_array, mcid in parent_slots:
        parent_array[mcid] = target_cell
    if "/K" in source_cell:
        del source_cell["/K"]
    return len(direct_refs)


def _tbl_merge_faq_answer_continuation_rows(root_table, struct_root, page_index_by_key, chars_by_key, report):
    """Merge rows that contain only the carried-over answer cell from the previous page."""
    rows = _tbl_find_rows(root_table)
    last_data_row = None
    remove_keys = set()
    merged_rows, mcids_moved = 0, 0
    for row in rows:
        cells, texts = _tbl_row_cell_texts(row, page_index_by_key, chars_by_key, root_table)
        if len(cells) < 3:
            continue
        normalized = [_tbl_normalize_match_text(value) for value in texts]
        if {"number", "questions", "answers"}.issubset(set(normalized)):
            continue  # repeated printed header; allow spacer columns between labels
        populated = [i for i, cell in enumerate(cells)
                     if _tbl_descendant_payload_flags(cell)[0] or texts[i].strip()]

        # Some taggers emit a question number as a separate one-cell row, often
        # in a spacer column, immediately after the question/answer row. Reattach
        # that number to the previous question row's first cell instead of leaving
        # a broken one-cell row in the table. Only do this when the previous row
        # has a question body but its number cell is empty.
        if len(populated) == 1 and last_data_row is not None:
            number_index = populated[0]
            number_value = _tbl_faq_question_number(texts[number_index])
            previous_cells = [child for child in _tbl_struct_children(last_data_row)
                              if _tbl_role(child) in ("/TH", "/TD")]
            if number_value is not None and len(previous_cells) >= 3:
                previous_texts = _tbl_row_cell_texts(last_data_row, page_index_by_key, chars_by_key, root_table)[1]
                previous_number = _tbl_faq_row_question_number(previous_texts)
                has_question_body = any(str(value or "").strip() for value in previous_texts[1:-1])
                if previous_number is None and has_question_body:
                    source_cell = cells[number_index]
                    target_cell = previous_cells[0]
                    page_ref = _struct_effective_page(source_cell) or _struct_effective_page(row)
                    try:
                        moved = _tbl_move_cell_content(source_cell, target_cell, struct_root, page_ref, prepend=True)
                        remove_keys.add(_note_obj_key(row))
                        report["faq_question_number_rows_merged"] += 1
                        report["faq_question_number_mcids_moved"] += moved
                        continue
                    except Exception as exc:
                        row_page = _struct_effective_page(row)
                        row_page_index = page_index_by_key.get(_note_obj_key(row_page)) if row_page is not None else None
                        report.setdefault("question_number_rows_not_merged", []).append(
                            {"page": None if row_page_index is None else row_page_index + 1,
                             "number": number_value, "reason": f"{type(exc).__name__}: {exc}"})

        same_page_as_previous = False
        if last_data_row is not None:
            current_page_ref = _struct_effective_page(row)
            previous_page_ref = _struct_effective_page(last_data_row)
            same_page_as_previous = (_note_obj_key(current_page_ref) == _note_obj_key(previous_page_ref))
        if (len(populated) == 1 and populated[0] == len(cells) - 1
                and last_data_row is not None and not same_page_as_previous):
            previous_cells = [child for child in _tbl_struct_children(last_data_row)
                              if _tbl_role(child) in ("/TH", "/TD")]
            if len(previous_cells) < 3:
                continue
            source_cell = cells[-1]
            target_cell = previous_cells[-1]
            page_ref = _struct_effective_page(source_cell) or _struct_effective_page(row)
            try:
                moved = _tbl_move_cell_content(source_cell, target_cell, struct_root, page_ref)
            except Exception as exc:
                row_page = _struct_effective_page(row)
                row_page_index = page_index_by_key.get(_note_obj_key(row_page)) if row_page is not None else None
                report.setdefault("continuation_rows_not_merged", []).append(
                    {"page": None if row_page_index is None else row_page_index + 1,
                     "reason": f"{type(exc).__name__}: {exc}"})
                continue
            remove_keys.add(_note_obj_key(row))
            merged_rows += 1
            mcids_moved += moved
        elif len(populated) >= 2 and any(normalized[i] for i in range(max(1, len(normalized) - 1))):
            # A regular question row establishes the destination for a possible
            # answer-only continuation row, even when spacer columns intervene.
            last_data_row = row
    if remove_keys:
        kept = [child for child in _note_k_items(root_table.get("/K"))
                if _note_obj_key(child) not in remove_keys]
        root_table["/K"] = pikepdf.Array(kept)
    report["faq_answer_continuation_rows_merged"] = report.get("faq_answer_continuation_rows_merged", 0) + merged_rows
    report["faq_answer_continuation_mcids_moved"] = report.get("faq_answer_continuation_mcids_moved", 0) + mcids_moved
    return merged_rows


def _tbl_cell_has_metadata_or_content(cell):
    mcid, objr = _tbl_descendant_payload_flags(cell)
    if mcid or objr:
        return True
    for key in ("/ID", "/Alt", "/ActualText", "/Lang", "/A", "/RowSpan", "/ColSpan"):
        if cell.get(key) is not None:
            return True
    # Empty formatting-only P/Span wrappers do not make a visual spacer cell
    # meaningful. Real content (MCID/MCR/OBJR), non-inline semantic children,
    # or accessibility attributes are detected above or by the recursive check.
    # Unknown non-structure dictionary children are retained conservatively.
    for child in _note_k_items(cell.get("/K")):
        if _note_is_struct_elem(child):
            if _tbl_role(child) in ("/P", "/Span") and not _tbl_cell_has_metadata_or_content(child):
                continue
            return True
        if _is_pdf_dictionary(child) or _is_mcid_int(child):
            return True
    return False


def _tbl_prune_proven_empty_visual_columns(records, rows, visual_candidate, report, table_number):
    """Remove only structural spacer columns proven empty across every row and aligned to a visual header grid."""
    rows_text = visual_candidate.get("rows_text") or []
    if not rows_text:
        return False
    visible_headers, hits = _tbl_visual_header_confidence(rows_text[0])
    visual_header_cols = {int(index) for index, _value, _norm in visible_headers}
    if hits < 2 or len(visual_header_cols) < 2:
        return False
    table_width = max((int(r.get("col", 0)) + int(r.get("colspan", 1)) for r in records), default=0)
    active_cols = {int(r.get("col", 0)) for r in records
                   if (any(_tbl_descendant_payload_flags(r["elem"]))
                       or str(r.get("text", "") or "").strip())}
    if not active_cols or active_cols != visual_header_cols or table_width <= len(active_cols):
        return False
    ghost_cols = set(range(table_width)) - active_cols
    removable = []
    for record in records:
        if int(record.get("col", -1)) not in ghost_cols:
            continue
        if int(record.get("rowspan", 1)) != 1 or int(record.get("colspan", 1)) != 1:
            return False
        if _tbl_cell_has_metadata_or_content(record["elem"]):
            return False
        removable.append(record)
    if not removable:
        return False
    for record in removable:
        _link_detach_from_parent(record["elem"])
    report.setdefault("proven_empty_visual_columns_removed", []).append({
        "table": table_number, "page": visual_candidate.get("page"),
        "columns_zero_based": sorted(ghost_cols), "empty_cells_removed": len(removable),
    })
    return True


def _table_cell_paragraph_unwrap_enabled():
    """Support both the explicit UNWRAP flag and its inverse KEEP compatibility flag."""
    return bool(UNWRAP_P_TAGS_IN_TABLE_CELLS or not KEEP_P_TAGS_IN_TABLE_CELLS)


def remediate_tagged_tables(pdf_path, reports_dir, unwrap_paragraphs=None):
    """Audit tagged tables; add Scope (simple) or IDs + Headers (complex)."""
    if unwrap_paragraphs is None:
        unwrap_paragraphs = _table_cell_paragraph_unwrap_enabled()
    pdf_path = Path(pdf_path).resolve()
    reports_dir = Path(reports_dir).resolve()
    reports_dir.mkdir(parents=True, exist_ok=True)
    report = {
        "pdf": str(pdf_path), "status": "started", "tagged_tables_found": 0, "simple_tables": 0,
        "complex_tables": 0, "rows_checked": 0, "cells_checked": 0, "scope_attributes_added": 0,
        "scope_attributes_repaired": 0,
        "header_ids_added": 0, "header_ids_reassigned_due_to_duplicates": 0, "headers_associations_added": 0,
        "headers_associations_rebuilt": 0, "visual_spans_inferred": 0, "opendataloader_layout_tables_detected": 0,
        "tables_with_irregular_grids": [], "tables_requiring_manual_review": [], "visual_table_candidates": [],
        "paragraph_children_preserved": 0, "paragraph_children_unwrapped": 0,
        "paragraph_children_unwrapped_as_span": 0, "paragraph_children_unwrap_skipped": 0,
        "header_cells_inferred": 0, "tables_with_inferred_header_rows": 0,
        "row_header_cells_inferred": 0, "row_header_inference_details": [],
        "header_inference_details": [], "multi_level_header_cells_inferred": 0,
        "row_group_header_cells_inferred": 0, "additional_header_inference_details": [],
        "visual_header_text_cells_recovered": 0,
        "visual_header_candidate_matches": [], "visual_header_text_conflicts": [],
        "empty_duplicate_tables_removed": 0, "duplicate_table_captions_preserved": 0,
        "continuous_faq_table_fragments_merged": 0, "faq_answer_continuation_rows_merged": 0,
        "faq_answer_continuation_mcids_moved": 0, "faq_question_number_rows_merged": 0,
        "faq_question_number_mcids_moved": 0, "proven_empty_visual_columns_removed": [],
        "paragraph_unwrap_mode": "unwrap_P_preserve_attributes_on_Span" if unwrap_paragraphs else "preserve", "warnings": [],
    }
    temp_pdf = pdf_path.with_name(pdf_path.stem + "_tables_tmp.pdf")
    changed = False
    visual_candidates, visual_warnings = _tbl_collect_visual_candidates(pdf_path)
    report["visual_table_candidate_count"] = len(visual_candidates)
    for visual_candidate in visual_candidates:
        candidate_summary = {k: v for k, v in visual_candidate.items() if k != "rows_text"}
        rows_text = visual_candidate.get("rows_text") or []
        header_cells, _header_hits = _tbl_visual_header_confidence(rows_text[0] if rows_text else [])
        candidate_summary["header_labels"] = [str(value) for _index, value, _norm in header_cells]
        report["visual_table_candidates"].append(candidate_summary)
    report["warnings"].extend(visual_warnings)
    if INFER_TABLE_SPANS_FROM_OPENDATALOADER:
        layout_candidates, layout_warnings = _tbl_collect_opendataloader_candidates(pdf_path, reports_dir)
        report["continuous_table_inference"] = "enabled_by_option"
    else:
        # Keep each page's detected table grid independent. Do not attempt to
        # match/continue a table across page boundaries or infer row/column spans
        # from OpenDataLoader's stitched layout representation.
        layout_candidates, layout_warnings = [], []
        report["continuous_table_inference"] = "disabled_per_page_tables_only"
    report["opendataloader_layout_tables_detected"] = len(layout_candidates)
    report["warnings"].extend(layout_warnings)
    try:
        with pikepdf.Pdf.open(pdf_path) as pdf:
            struct_root = pdf.Root.get("/StructTreeRoot")
            if not _is_pdf_dictionary(struct_root):
                report["status"] = "skipped_no_structure_tree"
            else:
                page_index_by_key = {_note_obj_key(p.obj): i for i, p in enumerate(pdf.pages)}
                nodes, seen_nodes = [], set()
                for root_item in _note_k_items(struct_root.get("/K")):
                    _note_collect_tree_nodes(root_item, None, page_index_by_key, nodes, seen_nodes)
                id_owners = {}
                for node in nodes:
                    value = _tbl_id_text(node["obj"].get("/ID"))
                    if value:
                        id_owners.setdefault(value, []).append(node["obj"])
                used_ids = set(id_owners)
                chars_by_key = {}
                try:
                    with pdfplumber.open(str(pdf_path)) as text_pdf:
                        for page_index, text_page in enumerate(text_pdf.pages):
                            for char in text_page.chars:
                                if char.get("mcid") is not None:
                                    chars_by_key.setdefault((page_index, int(char["mcid"])), []).append(char)
                except Exception as exc:
                    report["warnings"].append(f"Could not build table-cell text map: {exc}")

                # Remove only same-page empty duplicate table shells. This is done
                # before table QA so empty skeletons do not inflate table counts or
                # create false missing-header findings. Captions are preserved.
                _tbl_collapse_empty_duplicate_tables(struct_root, page_index_by_key, report)
                nodes, seen_nodes = [], set()
                for root_item in _note_k_items(struct_root.get("/K")):
                    _note_collect_tree_nodes(root_item, None, page_index_by_key, nodes, seen_nodes)
                table_nodes = [n["obj"] for n in nodes if _tbl_role(n["obj"]) == "/Table"]
                report["tagged_tables_found"] = len(table_nodes)
                for table_number, table_elem in enumerate(table_nodes, start=1):
                    rows = _tbl_find_rows(table_elem)
                    report["rows_checked"] += len(rows)
                    issues = []
                    if not rows:
                        report["tables_requiring_manual_review"].append({"table": table_number, "issues": ["No TR rows"]})
                        continue
                    records, _occ, row_widths, regular, grid_warnings = _tbl_build_grid(rows)
                    if unwrap_paragraphs:
                        for record in records:
                            unwrap_stats, unwrap_changed = _tbl_unwrap_cell_paragraphs(pdf, struct_root, record, table_elem)
                            if not isinstance(unwrap_stats, dict):
                                report["warnings"].append(
                                    f"Table {table_number}, row {record['row'] + 1}, cell {record['cell_index'] + 1}: unwrapping helper returned a non-dictionary status; cell structure preserved.")
                                unwrap_stats = {}
                            report["paragraph_children_unwrapped"] += _tbl_metric_count(unwrap_stats.get("unwrapped"))
                            report["paragraph_children_unwrapped_as_span"] += _tbl_metric_count(unwrap_stats.get("as_span"))
                            report["paragraph_children_unwrap_skipped"] += _tbl_metric_count(unwrap_stats.get("skipped"))
                            changed = changed or unwrap_changed
                            for reason in (unwrap_stats.get("reasons") or []):
                                report["warnings"].append(f"Table {table_number}, row {record['row'] + 1}, cell {record['cell_index'] + 1}: {reason}")
                    _tbl_attach_tagged_cell_text(records, page_index_by_key, chars_by_key, rows, table_elem)
                    if INFER_TABLE_SPANS_FROM_OPENDATALOADER and records and layout_candidates:
                        span_changed, span_matches = _tbl_infer_spans_by_page(records, layout_candidates, table_number, report)
                        if span_changed:
                            changed = True
                            records, _occ, row_widths, regular, grid_warnings = _tbl_build_grid(rows)
                            _tbl_attach_tagged_cell_text(records, page_index_by_key, chars_by_key, rows, table_elem)
                        if span_matches:
                            report.setdefault("visual_span_matches", []).append(
                                {"table": table_number, "matches_by_page": span_matches, "spans_inferred": span_changed})
                    # Recover missing cell text from the same-page visual table geometry.
                    # This is a fallback for taggers whose MCID-to-glyph map omits table
                    # cell text. It only fills blank strings and never overwrites
                    # conflicting tagged text, preserving content ownership.
                    visual_match, visual_score, visual_reason = _tbl_match_visual_table_candidate(
                        records, row_widths, visual_candidates)
                    if visual_match is not None:
                        recovered, conflicts = _tbl_apply_visual_header_text(records, visual_match)
                        report["visual_header_text_cells_recovered"] += _tbl_metric_count(recovered)
                        report["visual_header_candidate_matches"].append({
                            "table": table_number, "page": visual_match.get("page"),
                            "visual_table_index": visual_match.get("visual_table_index_on_page"),
                            "score": round(float(visual_score), 3), "cells_recovered": recovered,
                        })
                        if conflicts:
                            report["visual_header_text_conflicts"].append({"table": table_number, "items": conflicts})
                    elif visual_reason and records:
                        report["warnings"].append(f"Table {table_number}: visual header-text recovery unavailable: {visual_reason}")
                    if visual_match is not None:
                        if _tbl_prune_proven_empty_visual_columns(records, rows, visual_match, report, table_number):
                            changed = True
                            records, _occ, row_widths, regular, grid_warnings = _tbl_build_grid(rows)
                            _tbl_attach_tagged_cell_text(records, page_index_by_key, chars_by_key, rows, table_elem)

                    # Repair taggers that emitted a clear header row as TD/TD/TD.
                    # This is deliberately text-evidence based; we do not turn an
                    # arbitrary first data row into headers.
                    inferred_headers = _tbl_promote_inferred_header_cells(
                        records, report=report, table_number=table_number)
                    if inferred_headers:
                        changed = True
                    inferred_row_headers = _tbl_promote_definition_row_headers(
                        records, report=report, table_number=table_number)
                    if inferred_row_headers:
                        changed = True
                    additional_headers = _tbl_promote_additional_header_cells(
                        records, row_widths, report=report, table_number=table_number)
                    if additional_headers.get("modified", 0):
                        changed = True
                    report["cells_checked"] += len(records)
                    issues.extend(grid_warnings)
                    if not regular:
                        report["tables_with_irregular_grids"].append(
                            {"table": table_number, "logical_row_widths": row_widths, "issues": grid_warnings})
                    for record in records:
                        record["id"] = _tbl_id_text(record["elem"].get("/ID"))
                        report["paragraph_children_preserved"] += sum(
                            1 for c in _tbl_struct_children(record["elem"]) if _tbl_role(c) == "/P")

                    header_records = [r for r in records if r["role"] == "/TH"]
                    has_spans = any(r["rowspan"] > 1 or r["colspan"] > 1 for r in records)
                    positional_simple = all(r["row"] == 0 or r["col"] == 0 for r in header_records)
                    has_existing_headers = any((_tbl_get_attr_dict(r["elem"]) or {}).get("/Headers") is not None for r in records)
                    complex_table = bool(has_spans or not positional_simple or not regular or has_existing_headers)
                    if not header_records:
                        issues.append("No TH cells found; check whether the table has headers that should be TH.")
                    report["complex_tables" if complex_table else "simple_tables"] += 1

                    if not complex_table and AUTO_ADD_SIMPLE_TABLE_SCOPE:
                        for record in header_records:
                            scope = _tbl_expected_simple_header_scope(record, header_records)
                            if scope is None:
                                issues.append(f"TH r{record['row'] + 1}c{record['col'] + 1} has no inferable Scope")
                                continue
                            attrs = _tbl_get_attr_dict(record["elem"])
                            existing_scope = attrs.get("/Scope") if attrs is not None else None
                            existing_value = str(existing_scope).lstrip("/") if existing_scope is not None else None
                            expected_value = scope.lstrip("/")
                            if existing_value != expected_value:
                                if existing_value is not None and existing_value not in ("Row", "Column", "Both"):
                                    issues.append(
                                        f"TH r{record['row'] + 1}c{record['col'] + 1} has invalid Scope {existing_scope}; repaired to {scope}.")
                                _tbl_set_attr(record["elem"], "/Scope", pikepdf.Name(scope))
                                if existing_value is None:
                                    report["scope_attributes_added"] += 1
                                else:
                                    report["scope_attributes_repaired"] = int(
                                        report.get("scope_attributes_repaired", 0) or 0) + 1
                                changed = True

                    elif complex_table:
                        if not regular:
                            issues.append("Header associations not generated: irregular grid after spans.")
                        elif not header_records:
                            issues.append("Complex table has no TH cells; header relationships cannot be generated.")
                        elif AUTO_ADD_COMPLEX_TABLE_HEADERS:
                            for record in header_records:
                                current_id = _tbl_id_text(record["elem"].get("/ID"))
                                duplicate = bool(current_id and len(id_owners.get(current_id, [])) > 1)
                                if not current_id or duplicate:
                                    new_id = _tbl_make_unique_id(f"tbl{table_number:03d}_r{record['row'] + 1:03d}_c{record['col'] + 1:03d}_th", used_ids)
                                    record["elem"]["/ID"] = pikepdf.String(new_id)
                                    record["id"] = new_id
                                    id_owners.setdefault(new_id, []).append(record["elem"])
                                    report["header_ids_reassigned_due_to_duplicates" if duplicate else "header_ids_added"] += 1
                                    changed = True
                                else:
                                    record["id"] = current_id
                            id_to_header = {r["id"]: r for r in header_records if r.get("id")}
                            for record in records:
                                # A full-width row-group TH labels the data section below;
                                # it is not itself subordinate to every column heading.
                                associated_ids = ([] if record.get("header_kind") in ("row_group", "unit") else
                                                  [h["id"] for h in _tbl_associated_header_records(record, header_records)
                                                   if h.get("id")])
                                attrs = _tbl_get_attr_dict(record["elem"])
                                old_headers = attrs.get("/Headers") if attrs is not None else None
                                new_value = pikepdf.Array([pikepdf.String(v) for v in associated_ids])
                                if record.get("header_kind") == "row_group":
                                    if old_headers is not None and _tbl_remove_headers_attribute(record["elem"]):
                                        report["headers_associations_rebuilt"] += 1
                                        changed = True
                                elif old_headers is not None:
                                    old_ids = [_tbl_id_text(v) for v in old_headers]
                                    invalid = [v for v in old_ids if v not in id_to_header]
                                    if invalid:
                                        issues.append(f"Cell r{record['row'] + 1}c{record['col'] + 1} has unknown Headers IDs: {invalid}")
                                    if associated_ids and (invalid or old_ids != associated_ids):
                                        _tbl_set_attr(record["elem"], "/Headers", new_value)
                                        report["headers_associations_rebuilt"] += 1
                                        changed = True
                                    elif not associated_ids and old_ids:
                                        if _tbl_remove_headers_attribute(record["elem"]):
                                            report["headers_associations_rebuilt"] += 1
                                            changed = True
                                elif associated_ids:
                                    _tbl_set_attr(record["elem"], "/Headers", new_value)
                                    report["headers_associations_added"] += 1
                                    changed = True
                                elif record["role"] == "/TD":
                                    issues.append(f"TD r{record['row'] + 1}c{record['col'] + 1} has no positional TH association")

                    for record in header_records:
                        if record["elem"].get("/K") is None:
                            issues.append(f"TH r{record['row'] + 1}c{record['col'] + 1} is empty (empty cells should be TD).")
                    # A table with no TH is a real structural defect, not merely an FYI.
                    # Verify each simple-table TH against its geometric role.
                    # Row headers legitimately use /Row; the top-left cell uses
                    # /Both when the table has both row and column headers.
                    if not complex_table:
                        for header in header_records:
                            attrs = _tbl_get_attr_dict(header["elem"])
                            scope = attrs.get("/Scope") if attrs is not None else None
                            scope_value = str(scope).lstrip("/") if scope is not None else None
                            expected_scope = _tbl_expected_simple_header_scope(header, header_records)
                            expected_value = expected_scope.lstrip("/") if expected_scope else None
                            if expected_value is not None and scope_value != expected_value:
                                issues.append(
                                    f"TH r{header['row'] + 1}c{header['col'] + 1} has Scope {scope_value or 'missing'}; expected {expected_value}.")
                    if issues:
                        report["tables_requiring_manual_review"].append({"table": table_number, "issues": issues})

                # The MassHealth PAO FAQ uses one logical questionnaire table
                # across pages 1-6. Keep the separate Contact table on page 1,
                # but merge the bottom-page "Public Assessor Option" table with
                # its repeated-header continuations. Then merge answer-only carry
                # rows into the preceding answer cell with explicit per-page MCRs.
                faq_tables_merged = _tbl_merge_faq_page_fragments(
                    struct_root, page_index_by_key, chars_by_key, report)
                if faq_tables_merged:
                    changed = True
                    # Locate the merged logical table and join answer carry-rows.
                    refreshed_nodes, refreshed_seen = [], set()
                    for root_item in _note_k_items(struct_root.get("/K")):
                        _note_collect_tree_nodes(root_item, None, page_index_by_key, refreshed_nodes, refreshed_seen)
                    for node in refreshed_nodes:
                        elem = node.get("obj")
                        if _tbl_role(elem) != "/Table":
                            continue
                        caption_page = _struct_effective_page(elem)
                        caption_text = " ".join(_tbl_elem_text(child, page_index_by_key, chars_by_key, caption_page)
                                                for child in _tbl_struct_children(elem) if _tbl_role(child) == "/Caption")
                        cap_norm = _tbl_normalize_match_text(caption_text)
                        if "public assessor option" in cap_norm and "assessment questions" in cap_norm:
                            if _tbl_merge_faq_answer_continuation_rows(
                                    elem, struct_root, page_index_by_key, chars_by_key, report):
                                changed = True
                            # Recheck spacer columns after continuation/number rows
                            # have been folded into their correct row/cell. This is
                            # especially important for the FAQ page whose three
                            # semantic columns are positioned at grid columns 1, 4, 5.
                            page_rows = {}
                            for faq_row in _tbl_find_rows(elem):
                                faq_page_ref = _struct_effective_page(faq_row)
                                faq_page_index = page_index_by_key.get(_note_obj_key(faq_page_ref)) if faq_page_ref is not None else None
                                if faq_page_index is not None:
                                    page_rows.setdefault(faq_page_index, []).append(faq_row)
                            for faq_page_index, faq_page_rows in page_rows.items():
                                page_visuals = [candidate for candidate in visual_candidates
                                                if int(candidate.get("page", -1)) == faq_page_index + 1]
                                if len(page_visuals) != 1:
                                    continue
                                page_records, _page_occ, _page_widths, _page_regular, _page_warn = _tbl_build_grid(faq_page_rows)
                                _tbl_attach_tagged_cell_text(page_records, page_index_by_key, chars_by_key, faq_page_rows, elem)
                                if _tbl_prune_proven_empty_visual_columns(
                                        page_records, faq_page_rows, page_visuals[0], report, f"FAQ-p{faq_page_index + 1}"):
                                    changed = True
                            break

                if (report["header_ids_added"] or report["header_ids_reassigned_due_to_duplicates"]
                        or struct_root.get("/IDTree") is not None):
                    _rebuild_unique_id_tree(pdf, struct_root)
                    changed = True
                if changed:
                    temp_pdf.unlink(missing_ok=True)
                    pdf.save(temp_pdf)
        if changed and temp_pdf.exists():
            _replace_file_with_retry(temp_pdf, pdf_path)
        report["tables_without_header_cells"] = sum(
            1 for item in report["tables_requiring_manual_review"]
            if any("No TH cells found" in str(issue) for issue in item.get("issues", []))
        )
        # Refresh final logical Table count after duplicate-shell removal/continuity merge.
        try:
            with pikepdf.Pdf.open(pdf_path) as verify_pdf:
                verify_root = verify_pdf.Root.get("/StructTreeRoot")
                verify_pages = {_note_obj_key(p.obj): i for i, p in enumerate(verify_pdf.pages)}
                verify_nodes, verify_seen = [], set()
                if _is_pdf_dictionary(verify_root):
                    for root_item in _note_k_items(verify_root.get("/K")):
                        _note_collect_tree_nodes(root_item, None, verify_pages, verify_nodes, verify_seen)
                    final_table_count = sum(
                        1 for item in verify_nodes if _tbl_role(item.get("obj")) == "/Table")
                    report["tagged_tables_found_before_normalization"] = report.get("tagged_tables_found", 0)
                    report["tagged_tables_found_after_normalization"] = final_table_count
                    report["tagged_tables_found"] = final_table_count
        except Exception as verify_exc:
            report["warnings"].append(f"Could not refresh final Table count: {type(verify_exc).__name__}: {verify_exc}")
        report["pdf_modified"] = bool(changed)
        if report["status"] == "started":
            report["status"] = ("manual_review_required" if report["tables_requiring_manual_review"]
                                else "completed")
    except Exception as exc:
        temp_pdf.unlink(missing_ok=True)
        report["status"] = "failed"
        report["error"] = f"{type(exc).__name__}: {exc}"
    report_path = reports_dir / f"{pdf_path.stem}_table_structure_report.json"
    report["report_json"] = str(report_path)
    report_path.write_text(json.dumps(report, indent=2, default=str), encoding="utf-8")
    return report

# =============================================================================
# ORIGINAL CELL 3g
# =============================================================================
# =============================================================================
# CELL 3g — MERGE LINE-LEVEL CONTENT INTO PARAGRAPH-LEVEL CONTENT
# =============================================================================
# Each run of directly-adjacent line containers inside ONE text tag becomes a
# SINGLE container. A Span/Note/Reference/Link child always ends a run, and
# nothing painted may sit between merged containers.

_MERGE_TEXT_ROLES = {"P", "H", "H1", "H2", "H3", "H4", "H5", "H6", "BlockQuote", "Quote",
                     "Caption", "LBody", "Note", "Span", "Title"}


def _merge_scan_page(instructions, resources):
    """Map MCID -> container info for BDC/EMC pairs that carry an MCID."""
    info, marker_at, paint_at = {}, set(), set()
    stack, ctx = [], []
    ctx_counter = 0
    for index, instruction in enumerate(instructions):
        operands, operator_obj = _instruction_parts(instruction)
        if operands is None:     # inline image paints
            paint_at.add(index)
            continue
        operator = str(operator_obj)
        # BT/ET boundaries are normal within a paragraph: many producers emit
        # one text object per visual line. Treating BT as a context identity
        # prevents those lines from being merged even when their marked-content
        # wrappers are consecutive. Only graphics-state save/restore (q/Q)
        # affects whether two marked-content ranges can safely be coalesced.
        if operator == "q":
            ctx_counter += 1
            ctx.append(ctx_counter)
        elif operator == "Q":
            if ctx:
                ctx.pop()
        elif operator in ("BMC", "BDC"):
            marker_at.add(index)
            entry = {"bdc": index, "ctx": tuple(ctx), "depth": len(stack), "mcid": None,
                     "tag": str(operands[0]) if operands else "", "mergeable": False, "lang": None}
            if operator == "BDC":
                props = _bdc_properties(operands, resources)
                if props is not None and props.get("/MCID") is not None:
                    try:
                        entry["mcid"] = int(props["/MCID"])
                    except Exception:
                        entry["mcid"] = None
                    extra = {str(k) for k in props.keys()} - {"/MCID", "/Lang"}
                    entry["mergeable"] = entry["mcid"] is not None and not extra
                    entry["lang"] = str(props.get("/Lang")) if props.get("/Lang") is not None else None
            stack.append(entry)
        elif operator == "EMC":
            marker_at.add(index)
            if not stack:
                continue
            entry = stack.pop()
            entry["emc"] = index
            entry["ctx_end"] = tuple(ctx)
            if entry["mcid"] is not None and entry["mergeable"]:
                info[entry["mcid"]] = entry
        elif _paints(operands, operator):
            # Bare text-show operators between adjacent same-role MCIDs are
            # absorbed into the same paragraph when the structure tree says they
            # belong together. Vector/image/shading paints remain hard barriers.
            if operator not in ("Tj", "TJ", "'", '"'):
                paint_at.add(index)
    return info, marker_at, paint_at


def _merge_adjacent(first, nxt, marker_at, paint_at):
    """True if container `nxt` directly follows container `first` and can be fused."""
    if first["tag"] != nxt["tag"] or first["lang"] != nxt["lang"]:
        return False
    if first["depth"] != nxt["depth"]:
        return False
    if "emc" not in first or "emc" not in nxt or nxt["bdc"] <= first["emc"]:
        return False
    # q/Q, cm, BT/ET, Tf/Tm and other non-paint graphics/text-state
    # operators may occur between visual lines. They do not create semantic
    # structure boundaries, and removing only the adjacent EMC/BDC pair keeps
    # their rendering state intact. Semantic BMC/BDC/EMC markers and actual
    # paint operations remain hard barriers below.
    for between in range(first["emc"] + 1, nxt["bdc"]):
        if between in marker_at or between in paint_at:
            return False
    return True


def merge_line_level_marked_content(pdf_path, reports_dir=None):
    """Fuse per-line marked content into one container per paragraph."""
    pdf_path = Path(pdf_path).resolve()
    report = {"pdf": str(pdf_path), "status": "started", "tags_merged": 0, "containers_before": 0,
              "containers_removed": 0, "pages_rewritten": 0, "skipped_runs": 0,
              "merge_policy": "merge adjacent same-role MCIDs across BT/ET and q/Q boundaries, including intervening unmarked text-show operations; stop at semantic marked-content boundaries, vector/image/shading paints, different role/language/depth, or incompatible marked-content properties",
              "merged_by_role": {}, "warnings": []}
    temp_pdf = pdf_path.with_name(pdf_path.stem + "_merge_lines_tmp.pdf")
    by_role = Counter()
    try:
        with pikepdf.Pdf.open(pdf_path) as pdf:
            struct_root = pdf.Root.get("/StructTreeRoot")
            if not _is_pdf_dictionary(struct_root):
                report["status"] = "completed"
                report["warnings"].append("No structure tree; nothing to merge.")
                return report

            page_scan = {}
            for page in pdf.pages:
                key = _note_obj_key(page.obj)
                try:
                    instructions = list(pikepdf.parse_content_stream(page))
                except Exception as exc:
                    report["warnings"].append(f"Could not parse a page: {type(exc).__name__}: {exc}")
                    continue
                info, marker_at, paint_at = _merge_scan_page(instructions, _page_resources(page))
                page_scan[key] = {"page": page, "instructions": instructions, "info": info,
                                  "markers": marker_at, "paints": paint_at, "drop": set()}

            removed_keys, owner_objects, seen = set(), {}, set()

            def mcid_of(item, inherited_page):
                if _is_mcid_int(item):
                    return inherited_page, int(item)
                if (_is_pdf_dictionary(item) and not _note_is_struct_elem(item)
                        and item.get("/MCID") is not None and item.get("/Stm") is None
                        and item.get("/Type") is not None and str(item.get("/Type")) == "/MCR"):
                    return (item.get("/Pg") or inherited_page), int(item["/MCID"])
                return None

            def visit(elem, inherited_page):
                key = _note_obj_key(elem)
                if key in seen:
                    return
                seen.add(key)
                page_obj = elem.get("/Pg") or inherited_page
                role = _standard_role(struct_root, str(elem.get("/S", "")))[1:]
                items = _note_k_items(elem.get("/K"))
                for item in items:
                    if _note_is_struct_elem(item):
                        visit(item, page_obj)
                if role not in _MERGE_TEXT_ROLES or len(items) < 2 or page_obj is None:
                    return
                scan = page_scan.get(_note_obj_key(page_obj))
                if scan is None:
                    return

                group_first = None
                group_last = None
                merged_here = 0
                for item in items:
                    ref = mcid_of(item, page_obj)
                    if ref is None or _note_obj_key(ref[0]) != _note_obj_key(page_obj):
                        group_first = group_last = None
                        continue
                    entry = scan["info"].get(ref[1])
                    if entry is None:
                        group_first = group_last = None
                        continue
                    if group_first is None:
                        group_first = group_last = entry
                        report["containers_before"] += 1
                        continue
                    report["containers_before"] += 1
                    if _merge_adjacent(group_last, entry, scan["markers"], scan["paints"]):
                        scan["drop"].update((group_last["emc"], entry["bdc"]))
                        removed_keys.add(("page", _note_obj_key(page_obj), ref[1]))
                        owner_objects[("page", _note_obj_key(page_obj))] = page_obj
                        group_last = {**entry, "bdc": group_first["bdc"]}
                        group_last["ctx"] = group_first["ctx"]
                        merged_here += 1
                    else:
                        report["skipped_runs"] += 1
                        group_first = group_last = entry
                if merged_here:
                    report["tags_merged"] += 1
                    by_role[role] += 1

            for top in _note_k_items(struct_root.get("/K")):
                if _note_is_struct_elem(top):
                    visit(top, None)

            changed = False
            for scan in page_scan.values():
                if not scan["drop"]:
                    continue
                _write_content(pdf, scan["page"],
                               [ins for i, ins in enumerate(scan["instructions"]) if i not in scan["drop"]])
                report["pages_rewritten"] += 1
                changed = True
            if removed_keys:
                detached, cleared = _detach_removed_mcids(struct_root, removed_keys, owner_objects)
                report["containers_removed"] = detached
                report["parenttree_slots_cleared"] = cleared
            if changed:
                pdf.save(temp_pdf)
        if temp_pdf.exists():
            _replace_file_with_retry(temp_pdf, pdf_path)
        report["status"] = "completed"
    except Exception as exc:
        temp_pdf.unlink(missing_ok=True)
        report["status"] = "failed"
        report["error"] = f"{type(exc).__name__}: {exc}"
    report["merged_by_role"] = dict(by_role)
    if reports_dir is not None:
        path = Path(reports_dir) / f"{pdf_path.stem}_merge_line_content_report.json"
        report["report_json"] = str(path)
        path.write_text(json.dumps(report, indent=2, default=str), encoding="utf-8")
    return report

# =============================================================================
# ORIGINAL CELL 3h
# =============================================================================
# =============================================================================
# CELL 3h — TIER-1 STRUCTURE RECOGNITION (no OCR)
# =============================================================================
# Order: running artifacts -> figures -> headings -> lists -> borderless tables.
# Every stage is integrity-checked and rolled back on any regression.

import csv
import hashlib
import traceback
from collections import defaultdict


def _t1_opt(name, default):
    return globals().get(name, default)


def _t1_op(name, *operands):
    return pikepdf.ContentStreamInstruction(list(operands), pikepdf.Operator(name))


# ---------- regexes ----------
_T1_BOLD_RE = re.compile(r"bold|black|heavy|semibold|demi|,b$|-b$|bd$", re.I)
_T1_LIST_LABEL = re.compile(
    r"^\s*(?P<lbl>\d{1,3}[.)]|\(\d{1,3}\)|\([a-z]\)|[a-z]\)|[A-Z]\.|\([ivxlc]{2,6}\)|[ivxlc]{2,6}\."
    r"|[\u2022\u25cf\u25aa\u25e6\u2023\u2219\u2013\-])"
    r"(?=\s*[A-Za-z\"'\u201c\u2018(\[$])")
_T1_CAPTION_RE = re.compile(r"^\s*(exhibit|figure|fig\.|chart|map|illustration|photo)\s+[\"\u201c]?[A-Za-z0-9][\w.\-]*", re.I)
_T1_SOURCE_RE = re.compile(r"^\s*(source|sources|note|notes|credit|credits|courtesy|adapted from)\s*[:.]", re.I)
_T1_CONT_RE = re.compile(r"\((?:cont['\u2019]?d\.?|cont\.?|continued)\)|\bcontinued\s*$", re.I)
_T1_LEADER_RE = re.compile(r"(?:\.\s?){4,}|\u2026|_{4,}")
_T1_LABEL_HEADING_RE = re.compile(
    r"^(rule|article|section|chapter|part|exhibit|appendix|schedule|title)\s+[\w.\-\u201c\u201d\"]+(\s*\(.*\))?$", re.I)
_T1_PAGE_NUM_RE = re.compile(
    r"^(?:page\s*)?[-\u2013\u2014]?\s*(?:\d{1,4}|[ivxlcdm]{1,7})\s*(?:(?:of|/)\s*\d{1,4})?\s*[-\u2013\u2014]?$", re.I)
_T1_MONTHS_RE = re.compile(
    r"\b(jan(uary)?|feb(ruary)?|mar(ch)?|apr(il)?|may|june?|july?|aug(ust)?|sep(t(ember)?)?|"
    r"oct(ober)?|nov(ember)?|dec(ember)?)\b\.?", re.I)
_T1_PLACEHOLDER_ALT = re.compile(r"^\s*(image|figure|picture|photo|graphic|img)[\s_\-]*\d*\s*$|^\s*(todo|tbd)", re.I)
_T1_HEADING_ROLES = {"H", "H1", "H2", "H3", "H4", "H5", "H6"}


# ---------- glyph / line helpers ----------
def _t1_visible(c):
    return bool(str(c.get("text", "")).strip())


def _t1_bold(c):
    return bool(_T1_BOLD_RE.search(str(c.get("fontname", "")).split("+", 1)[-1]))


def _t1_join(chars):
    out, prev = [], None
    for c in chars:
        if prev is not None and float(c["x0"]) - float(prev["x1"]) > 0.22 * max(float(c.get("size", 10) or 10), 1):
            out.append(" ")
        out.append(str(c.get("text", "")))
        prev = c
    return re.sub(r"\s+", " ", "".join(out)).strip()


def _t1_group_lines(chars):
    vis = sorted((c for c in chars if _t1_visible(c)), key=lambda c: (float(c["top"]), float(c["x0"])))
    lines = []
    for c in vis:
        top, bottom = float(c["top"]), float(c["bottom"])
        mid, h = (top + bottom) / 2, max(bottom - top, 1.0)
        target = None
        for ln in reversed(lines[-4:]):
            if abs(ln["mid"] - mid) <= max(2.0, 0.45 * max(h, ln["bottom"] - ln["top"])):
                target = ln
                break
        if target is None:
            lines.append({"chars": [c], "mid": mid, "top": top, "bottom": bottom})
        else:
            target["chars"].append(c)
            target["top"], target["bottom"] = min(target["top"], top), max(target["bottom"], bottom)
    for ln in lines:
        ln["chars"].sort(key=lambda c: float(c["x0"]))
        ln["x0"] = float(ln["chars"][0]["x0"])
        ln["x1"] = max(float(c["x1"]) for c in ln["chars"])
        ln["size"] = statistics.median(float(c.get("size", 0) or 0) for c in ln["chars"])
        ln["text"] = _t1_join(ln["chars"])
    lines.sort(key=lambda l: (l["top"], l["x0"]))
    return lines


def _t1_spaced_abbreviation_glyph_ranges(chars, known_terms=None, include_parenthesized=True):
    """Find high-confidence abbreviations within one MCID's glyph sequence.

    Returns (start_glyph, end_glyph, actual_text, visible_token) tuples. A visual
    gap larger than two ems is treated as a column/segment boundary. Only
    parenthesized uppercase tokens and explicitly configured terms are accepted;
    ordinary all-caps words are not blindly expanded.
    """
    chars = list(chars or [])
    if not chars:
        return []
    original_index = {id(char): i for i, char in enumerate(chars)}
    known = {re.sub(r"[^A-Z0-9]", "", str(x).upper()) for x in (known_terms or ()) if str(x).strip()}
    found = {}
    parenthesized_re = re.compile(
        r"\(\s*(?P<body>(?:[A-Z]{2,8}|[A-Z](?:\s+[A-Z]){1,7}|(?:[A-Z]\.){2,7}))\s*\)"
    )

    for line in _t1_group_lines(chars):
        text_parts, glyph_map = [], []
        previous = None
        for char in line["chars"]:
            idx = original_index.get(id(char))
            if idx is None:
                continue
            if previous is not None:
                gap = float(char["x0"]) - float(previous["x1"])
                em = max(float(char.get("size", 10) or 10), float(previous.get("size", 10) or 10), 1.0)
                if gap > max(2.0, 0.22 * em):
                    text_parts.append(" ")
                    glyph_map.append(None)
            raw = str(char.get("text", ""))
            for ch in raw:
                text_parts.append(ch)
                glyph_map.append(idx)
            previous = char
        line_text = "".join(text_parts)
        if not line_text:
            continue

        candidates = []
        parenthetical_ranges = []
        if include_parenthesized:
            for match in parenthesized_re.finditer(line_text):
                # Include the parentheses in the Span and replacement text, as
                # users expect Acrobat's Actual Text to display (P A O).
                parenthetical_ranges.append((match.start(), match.end()))
                candidates.append((match.start(), match.end(), match.group(0)))

        # Explicit terms also get tagged when they are not parenthesized.
        for term in sorted(known, key=lambda x: (-len(x), x)):
            if not term:
                continue
            # Match both compact abbreviations (PAO) and visually spaced letters
            # (P A O) when glyph geometry inserts word-like gaps between letters.
            term_pattern = r"\s*".join(re.escape(letter) for letter in term)
            pattern = re.compile(r"(?<![A-Za-z0-9])" + term_pattern + r"(?![A-Za-z0-9])")
            for match in pattern.finditer(line_text):
                if any(a <= match.start() and match.end() <= b for a, b in parenthetical_ranges):
                    continue
                candidates.append((match.start(), match.end(), match.group(0)))

        for start, end, visible in candidates:
            mapped = [i for i in glyph_map[start:end] if i is not None]
            # Geometric spaces are not source glyphs; exclude them from the map.
            # Explicit PDF whitespace glyphs may sit between acronym letters and
            # are allowed only when every intervening glyph is whitespace.
            if not mapped:
                continue
            if len(mapped) != len(set(mapped)):
                continue
            if mapped != list(range(mapped[0], mapped[-1] + 1)):
                # pdfplumber normally excludes whitespace from line grouping,
                # while the source MCID may still contain explicit space glyphs.
                # Permit only whitespace glyphs between the visible token glyphs.
                between = chars[mapped[0]:mapped[-1] + 1]
                selected = set(mapped)
                if any(i not in selected and str(chars[i].get("text", "")).strip()
                       for i in range(mapped[0], mapped[-1] + 1)):
                    continue
                if len(between) != mapped[-1] - mapped[0] + 1:
                    continue
            letters = re.sub(r"[^A-Z]", "", visible.upper())
            if not (2 <= len(letters) <= 8):
                continue
            spaced_letters = " ".join(letters)
            actual_text = f"({spaced_letters})" if visible.startswith("(") and visible.endswith(")") else spaced_letters
            key = (mapped[0], mapped[-1] + 1)
            found[key] = (key[0], key[1], actual_text, visible)

    return [found[key] for key in sorted(found)]


def _t1_abbreviations_worker(doc, report):
    """Wrap recognized acronym glyphs in /Span elements with spaced /ActualText."""
    report.setdefault("tagged_abbreviations", [])
    report.setdefault("skipped", [])
    terms = _t1_opt("SPACED_ABBREVIATION_TERMS", ("PAO",))
    parenthesized = bool(_t1_opt("TAG_PARENTHESIZED_ACRONYMS", True))
    changed = False
    for (pi, mcid), glyphs in sorted(doc.chars.items()):
        _check_stage_deadline()
        visible = [c for c in glyphs if _t1_visible(c)]
        if not visible:
            continue
        owner = doc.owner(pi, mcid)
        if not _note_is_struct_elem(owner):
            continue
        owner_role = doc.role(owner)
        if owner_role in {"Figure", "Table", "TR", "THead", "TBody", "TFoot", "TOC"}:
            continue
        ranges = _t1_spaced_abbreviation_glyph_ranges(
            glyphs, known_terms=terms, include_parenthesized=parenthesized
        )
        if not ranges:
            continue
        pending = [{"page": pi + 1, "mcid": mcid, "visible": visible_token,
                    "actual_text": actual_text}
                   for _start, _end, actual_text, visible_token in ranges]
        # Preflight the original MCID before allocating any structure elements.
        # This avoids leaving unreferenced Span objects when a content stream
        # contains nested marked content or unsupported text operators.
        if not doc.split(pi, mcid, [(start, end, None) for start, end, _actual, _visible in ranges],
                         dry_run=True):
            report["skipped"].append({"page": pi + 1, "mcid": mcid, "items": pending,
                                      "reason": "MCID content could not be safely split; original tagging preserved"})
            report["review"].append(
                f"page {pi + 1}: abbreviation(s) {', '.join(x['visible'] for x in pending)} detected but could not be safely wrapped in Span"
            )
            continue
        cuts = []
        for start, end, actual_text, _visible in ranges:
            span = doc.make("Span", owner, pi)
            span["/ActualText"] = pikepdf.String(actual_text)
            cuts.append((start, end, span))
        if doc.apply_split(pi, mcid, cuts, attach_targets=True):
            report["abbreviation_spans_added"] += len(cuts)
            report["mcids_split"] += 1
            report["tagged_abbreviations"].extend(pending)
            changed = True
        else:
            report["skipped"].append({"page": pi + 1, "mcid": mcid,
                                      "items": pending,
                                      "reason": "MCID content could not be safely split; original tagging preserved"})
            report["review"].append(
                f"page {pi + 1}: abbreviation(s) {', '.join(x['visible'] for x in pending)} detected but could not be safely wrapped in Span"
            )
    return changed


def tag_spaced_abbreviations(pdf_path, reports_dir, glyph_index=None):
    if not _t1_opt("TAG_SPACED_ABBREVIATIONS", True):
        return {"pdf": str(pdf_path), "status": "disabled", "abbreviation_spans_added": 0}
    return _t1_run_stage(
        pdf_path, reports_dir, "abbreviations", _t1_abbreviations_worker,
        ("abbreviation_spans_added", "mcids_split"), glyph_index=glyph_index
    )


def _t1_segments(line):
    """Split a line at gaps wider than ~1.2 em (column / tab gaps)."""
    size = max(float(line.get("size") or 10), 4.0)
    segs, cur = [], [line["chars"][0]]
    for a, b in zip(line["chars"], line["chars"][1:]):
        if float(b["x0"]) - float(a["x1"]) > max(9.0, 1.2 * size):
            segs.append(cur)
            cur = [b]
        else:
            cur.append(b)
    segs.append(cur)
    return [{"chars": s, "x0": float(s[0]["x0"]), "x1": max(float(c["x1"]) for c in s), "text": _t1_join(s)}
            for s in segs]


def _t1_center_in(c, box, pad=2.0):
    cx = (float(c["x0"]) + float(c["x1"])) / 2
    cy = (float(c["top"]) + float(c["bottom"])) / 2
    return box["x0"] - pad <= cx <= box["x1"] + pad and box["top"] - pad <= cy <= box["bottom"] + pad


def _t1_mat_mul(m, n):
    a, b, c, d, e, f = m
    A, B, C, D, E, F = n
    return (a * A + b * C, a * B + b * D, c * A + d * C, c * B + d * D, e * A + f * C + E, e * B + f * D + F)


def _t1_attr(elem, owner):
    """Attribute dictionary with /O owner (e.g. /Layout), created if missing."""
    cur = elem.get("/A")
    if _is_pdf_dictionary(cur) and str(cur.get("/O", "")) == owner:
        return cur
    if isinstance(cur, pikepdf.Array):
        for item in cur:
            if _is_pdf_dictionary(item) and str(item.get("/O", "")) == owner:
                return item
    attrs = pikepdf.Dictionary(O=pikepdf.Name(owner))
    if cur is None:
        elem["/A"] = attrs
    elif isinstance(cur, pikepdf.Array):
        cur.append(attrs)
    else:
        elem["/A"] = pikepdf.Array([cur, attrs])
    return attrs



@dataclass(slots=True)
class _Glyph:
    """Compact pdfplumber character record; mimics the dict.get/index access used by stages."""
    text: str = ""
    x0: float = 0.0
    x1: float = 0.0
    top: float = 0.0
    bottom: float = 0.0
    doctop: float = 0.0
    width: float = 0.0
    height: float = 0.0
    size: float = 0.0
    fontname: str = ""
    adv: float = 0.0
    upright: bool = True
    matrix: object = None
    mcid: object = None
    tag: str = ""
    non_stroking_color: object = None
    stroking_color: object = None
    object_type: str = "char"
    page_number: int = 0
    ncs: object = None
    scs: object = None

    def get(self, key, default=None):
        return getattr(self, key, default)

    def __getitem__(self, key):
        if not hasattr(self, key):
            raise KeyError(key)
        return getattr(self, key)

    def __contains__(self, key):
        return hasattr(self, key)


def _compact_glyph(char):
    def _f(key):
        try:
            return float(char.get(key, 0) or 0)
        except (TypeError, ValueError):
            return 0.0
    mcid = char.get("mcid")
    try:
        mcid = int(mcid) if mcid is not None else None
    except (TypeError, ValueError):
        mcid = None
    return _Glyph(
        text=str(char.get("text", "") or ""), x0=_f("x0"), x1=_f("x1"),
        top=_f("top"), bottom=_f("bottom"), doctop=_f("doctop"),
        width=_f("width"), height=_f("height"), size=_f("size"),
        fontname=str(char.get("fontname", "") or ""), adv=_f("adv"),
        upright=bool(char.get("upright", True)), matrix=char.get("matrix"),
        mcid=mcid, tag=str(char.get("tag", "") or ""),
        non_stroking_color=char.get("non_stroking_color"),
        stroking_color=char.get("stroking_color"),
        object_type=str(char.get("object_type", "char") or "char"),
        page_number=int(char.get("page_number", 0) or 0),
        ncs=char.get("ncs"), scs=char.get("scs"),
    )


class _GlyphIndex:
    """Reusable per-page compact glyph map. Pages can be invalidated/refreshed independently."""
    def __init__(self, pdf_path):
        self.path = Path(pdf_path)
        self.page_count = 0
        self.page_chars = {}
        self.chars = {}
        self.size = {}
        self.generation = 0
        self.refresh(self.path, pages=None)

    def refresh(self, pdf_path=None, pages=None):
        pdf_path = Path(pdf_path or self.path)
        target_pages = None if pages is None else {int(p) for p in pages}
        with pdfplumber.open(str(pdf_path)) as document:
            self.page_count = len(document.pages)
            if target_pages is None:
                target_pages = set(range(self.page_count))
                self.page_chars.clear()
                self.chars.clear()
                self.size.clear()
            for page_index in sorted(target_pages):
                _check_stage_deadline()
                if page_index < 0 or page_index >= self.page_count:
                    continue
                page = document.pages[page_index]
                compact = [_compact_glyph(c) for c in page.chars]
                self.page_chars[page_index] = compact
                self.size[page_index] = (float(page.width), float(page.height))
                for key in [k for k in self.chars if k[0] == page_index]:
                    del self.chars[key]
                for glyph in compact:
                    if glyph.mcid is not None:
                        self.chars.setdefault((page_index, glyph.mcid), []).append(glyph)
        self.generation += 1
        self.path = pdf_path
        return self

    def page_fingerprint(self, page_index):
        return tuple((g.text, round(g.x0, 3), round(g.x1, 3), round(g.top, 3),
                      round(g.bottom, 3), g.mcid, g.tag, g.fontname)
                     for g in self.page_chars.get(page_index, ()))

    def fingerprint(self):
        return tuple((pi, self.page_fingerprint(pi)) for pi in sorted(self.page_chars))


# ---------- shared document model ----------
_T1_ARTIFACT_SEGMENT = object()


def _t1_parent_tree_owner_for_painted_mcid(slots, mcid):
    """Resolve only an MCID known to enclose a real paint operation.

    ParentTree arrays may contain unused or stale slots. Callers must supply
    the MCID actually observed around a paint operator; scanning all slots can
    incorrectly mark an entire Form as Figure-owned.
    """
    try:
        index = int(mcid)
    except (TypeError, ValueError):
        return None
    if index < 0 or slots is None:
        return None
    try:
        return slots[index] if index < len(slots) else None
    except Exception:
        return None


def _t1_form_safe_for_outer_figure(analysis):
    """Only an unambiguously untagged, text-free image Form may be wrapped whole."""
    return bool(
        int(analysis.get("raster_image_paints", 0) or 0) > 0
        and int(analysis.get("unassociated_image_paints", 0) or 0) > 0
        and int(analysis.get("figure_owned_image_paints", 0) or 0) == 0
        and int(analysis.get("nonfigure_owned_image_paints", 0) or 0) == 0
        and not analysis.get("has_text_paint")
        and not analysis.get("parse_error")
        and not analysis.get("recursion_limited")
    )


class _T1Doc:
    """pikepdf document + ParentTree map + pdfplumber glyph map, with safe
    operations for moving, splitting and artifacting marked content."""

    def __init__(self, pdf, pdf_path, glyph_index=None):
        self.pdf, self.path = pdf, Path(pdf_path)
        self.root = pdf.Root.get("/StructTreeRoot")
        self.ok = _is_pdf_dictionary(self.root)
        self.n = len(pdf.pages)
        self.page_key = {i: _note_obj_key(p.obj) for i, p in enumerate(pdf.pages)}
        self.index_of_key = {v: k for k, v in self.page_key.items()}
        self.tree = _link_flatten_parent_tree(self.root.get("/ParentTree")) if self.ok else {}
        self.code, self.dirty, self.tree_dirty, self._idx, self._info = {}, set(), False, {}, {}
        self.glyph_index = glyph_index if glyph_index is not None else _GlyphIndex(pdf_path)
        self.chars = self.glyph_index.chars
        self.page_chars = self.glyph_index.page_chars
        self.size = self.glyph_index.size
        self.changed_pages = set()
        self.reports_dir = None

    # --- structure ---
    def role(self, elem):
        return _standard_role(self.root, str(elem.get("/S", ""))).lstrip("/")

    def ancestor_roles(self, elem):
        roles, node = set(), elem.get("/P")
        for _ in range(128):
            if not _note_is_struct_elem(node):
                break
            roles.add(self.role(node))
            node = node.get("/P")
        return roles

    def walk(self):
        out, seen = [], set()

        def visit(elem, parent):
            _check_stage_deadline()
            key = _note_obj_key(elem)
            if key in seen:
                return
            seen.add(key)
            out.append((elem, parent))
            for kid in _tbl_struct_children(elem):
                visit(kid, elem)

        for top in _note_k_items(self.root.get("/K")):
            if _note_is_struct_elem(top):
                visit(top, None)
        return out

    def make(self, role, parent, pi):
        return _link_make_struct_elem(self.pdf, "/" + role, parent, self.pdf.pages[pi].obj, pikepdf.Array())

    def _structure_order_key(self, elem):
        """Best available (page index, top coordinate) for an existing StructElem."""
        info = self.elem_info(elem)
        if info:
            return int(info.get("page", 0)), float(info.get("top", 0.0))
        refs = []
        _note_collect_mcrs(elem.get("/K"), _struct_effective_page(elem), self.index_of_key, refs)
        if refs:
            pi = min(p for p, _m in refs)
            layout = elem.get("/A")
            attrs = []
            if _is_pdf_dictionary(layout):
                attrs = [layout]
            elif isinstance(layout, pikepdf.Array):
                attrs = [x for x in layout if _is_pdf_dictionary(x)]
            bbox = next((a.get("/BBox") for a in attrs if a.get("/BBox") is not None), None)
            if bbox is not None and len(bbox) == 4:
                try:
                    return pi, max(0.0, float(self.size[pi][1]) - float(bbox[3]))
                except Exception:
                    pass
            return pi, 0.0
        page_ref = elem.get("/Pg")
        pi = self.index_of_key.get(_note_obj_key(page_ref)) if page_ref is not None else None
        if pi is not None:
            return pi, 0.0
        return None

    def insert_child_in_reading_order(self, parent, elem, pi, top):
        """Insert a new Figure next to the corresponding page content, not at document end."""
        items = _note_k_items(parent.get("/K"))
        target = (int(pi), float(top))
        insert_at = len(items)
        for index, child in enumerate(items):
            if not _note_is_struct_elem(child):
                continue
            key = self._structure_order_key(child)
            if key is not None and (key[0] > target[0] or (key[0] == target[0] and key[1] > target[1])):
                insert_at = index
                break
        items.insert(insert_at, elem)
        parent["/K"] = pikepdf.Array(items)
        elem["/P"] = parent

    def document_struct_elem(self):
        for elem, _parent in self.walk():
            if self.role(elem) == "Document":
                return elem
        return self.root

    def elem_info(self, elem):
        key = _note_obj_key(elem)
        if key in self._info:
            return self._info[key]
        refs, info = [], None
        _note_collect_mcrs(elem, _struct_effective_page(elem), self.index_of_key, refs)
        if refs:
            pi = refs[0][0]
            chars = [c for r in refs if r[0] == pi for c in self.chars.get(r, []) if _t1_visible(c)]
            allc = [c for r in refs for c in self.chars.get(r, []) if _t1_visible(c)]
            if chars:
                lines = _t1_group_lines(chars)
                info = {"page": pi, "pages": {r[0] for r in refs}, "lines": lines, "refs": refs,
                        "text": " ".join(l["text"] for l in lines),
                        "size": statistics.median(float(c.get("size", 0) or 0) for c in allc),
                        "bold": sum(_t1_bold(c) for c in allc) / len(allc),
                        "top": min(l["top"] for l in lines), "bottom": max(l["bottom"] for l in lines),
                        "x0": lines[0]["x0"], "nseg": max(len(_t1_segments(l)) for l in lines)}
        self._info[key] = info
        return info

    # --- ParentTree ---
    def slots(self, pi):
        sp = self.pdf.pages[pi].obj.get("/StructParents")
        if sp is None:
            return None
        arr = self.tree.get(int(sp))
        return arr if isinstance(arr, pikepdf.Array) else None

    def ensure_page_slots(self, pi):
        """Create/recover a page ParentTree array before allocating a new MCID."""
        page_obj = self.pdf.pages[pi].obj
        raw_key = page_obj.get("/StructParents")
        if raw_key is not None:
            key = int(raw_key)
            slots = self.tree.get(key)
            if not isinstance(slots, pikepdf.Array):
                slots = pikepdf.Array()
                self.tree[key] = slots
                self.tree_dirty = True
            return slots

        next_key = int(self.root.get("/ParentTreeNextKey", 0) or 0)
        key = max(next_key, max(self.tree.keys(), default=-1) + 1)
        page_obj["/StructParents"] = key
        slots = pikepdf.Array()
        self.tree[key] = slots
        self.root["/ParentTreeNextKey"] = key + 1
        self.tree_dirty = True
        return slots

    def image_structure_parent(self, pi, placement):
        """Choose a conservative, legal block-level parent for a Figure.

        Do not attach Figure directly below inline roles or structural containers
        whose content model does not accept Figure (notably Table/TR/L/LI/Lbl).
        Table-cell images remain inside TD/TH; linked images may remain inside a
        Link. If no safe local container exists, attach to Document rather than
        manufacturing an invalid hierarchy.
        """
        mcids = list(placement.get("mcid_stack") or [])
        if placement.get("mcid") is not None and placement["mcid"] not in mcids:
            mcids.append(placement["mcid"])
        safe_parent_roles = {
            "Document", "Part", "Sect", "Div", "Art", "BlockQuote", "Caption",
            "Aside", "NonStruct", "TD", "TH", "LBody", "Link", "Note", "Endnote",
        }
        inline_or_restricted_roles = {
            "P", "Span", "Em", "Strong", "Code", "Quote", "Sub", "Sup",
            "Table", "TR", "L", "LI", "Lbl", "TOC", "TOCI", "Ruby", "RB", "RT", "RP",
        }
        for mcid in reversed(mcids):
            owner = self.owner(pi, int(mcid))
            if not _note_is_struct_elem(owner):
                continue
            if self.role(owner) == "Figure":
                candidate = owner.get("/P")
            else:
                candidate = owner
            seen = set()
            while _note_is_struct_elem(candidate):
                key = _note_obj_key(candidate)
                if key in seen:
                    break
                seen.add(key)
                role = self.role(candidate)
                if role in safe_parent_roles:
                    return candidate
                # Unknown/custom roles are not assumed to accept block Figures.
                # Climb until a known block container is found.
                if role in inline_or_restricted_roles or role not in safe_parent_roles:
                    candidate = candidate.get("/P")
                    continue
                break
        for elem, _parent in self.walk():
            if self.role(elem) == "Document":
                return elem
        return self.root

    def tag_image_placement(self, pi, placement, alt_text=None):
        """Wrap one previously-unmarked image paint in its own Figure MCID.

        The BDC/EMC wrapper is visual-neutral. An image under an existing MCID
        receives a nested Figure MCID so its paint has an explicit Figure owner.
        Artifact-contained images are not nested: an image-only Artifact span is
        reclassified as Figure; mixed artifact spans are left intact and reported
        for manual review.
        """
        if placement.get("requires_form_local_tagging"):
            detail = placement.get("form_analysis_error")
            reason = (
                "Form contains mixed/partially tagged raster content or live text; "
                "wrapping the entire Form would create duplicate or misleading Figure structure"
            )
            if detail:
                reason += f"; Form parse detail: {detail}"
            return None, reason
        index = placement.get("instruction_index")
        if index is None:
            return None, "image paint instruction index is unavailable"
        code = self.stream(pi)
        if not (0 <= int(index) < len(code)):
            return None, "image paint instruction index is outside the page content stream"

        # If an image is wrapped in /Artifact, reclassify that complete marked
        # content span only when it contains exactly this one image paint and no
        # text/path/other XObject paint. This safely recovers common decorative
        # defaults without accidentally promoting mixed artifact content.
        marker_index = None
        if placement.get("inside_artifact"):
            records = [r for r in (placement.get("marked_content_stack") or [])
                       if r.get("tag") == "/Artifact" and r.get("end") is not None]
            resources = _page_resources(self.pdf.pages[pi])
            for record in sorted(records, key=lambda r: int(r["end"]) - int(r["start"])):
                start, end = int(record["start"]), int(record["end"])
                if not (start < int(index) < end):
                    continue
                image_only_span = True
                image_paints = 0
                for j in range(start + 1, end):
                    other_ops, other_op = _instruction_parts(code[j])
                    if other_ops is None:  # inline image record
                        image_paints += 1
                        continue
                    other_name = str(other_op)
                    if other_name == "Do" and other_ops and isinstance(other_ops[0], pikepdf.Name):
                        xobject = _resource_lookup(resources, "/XObject", other_ops[0])
                        subtype = str(xobject.get("/Subtype", "")) if xobject is not None else ""
                        if subtype == "/Image":
                            image_paints += 1
                            continue
                        if subtype == "/Form":
                            form_analysis = self._t1_form_content_analysis(xobject)
                            if _t1_form_safe_for_outer_figure(form_analysis):
                                image_paints += 1
                                continue
                            image_only_span = False
                            break
                    if other_name in ("BMC", "BDC", "EMC") or _paints(other_ops, other_name):
                        image_only_span = False
                        break
                if image_only_span and image_paints >= 1:
                    # All paint in this Artifact span is image painting. A single
                    # Figure MCID can correctly group a composite made from
                    # several image XObjects/inline images.
                    marker_index = start
                    break
            if marker_index is None:
                return None, "image is inside an Artifact span containing other content; preserved for manual review"

        instruction = code[int(index)]
        operands, operator = _instruction_parts(instruction)
        if operands is not None and str(operator) != "Do":
            return None, f"image placement is not a Do/inline-image instruction ({operator})"

        parent = self.image_structure_parent(pi, placement)
        figure = self.make("Figure", parent, pi)
        # _link_make_struct_elem() only creates the element and sets /P; insert
        # it near its page position so Figure tags do not all drift to document end.
        self.insert_child_in_reading_order(parent, figure, pi, placement.get("top", 0.0))
        self.ensure_page_slots(pi)
        mcid = self.new_mcid(pi, figure)
        self.append_mcid(figure, pi, mcid)
        if alt_text:
            figure["/Alt"] = pikepdf.String(str(alt_text))

        props = pikepdf.Dictionary(MCID=int(mcid))
        if marker_index is not None:
            # Replace /Artifact BMC or BDC with /Figure BDC. The existing EMC
            # closes the new Figure marked-content sequence.
            code[marker_index] = _t1_op("BDC", pikepdf.Name("/Figure"), props)
        else:
            code[int(index):int(index) + 1] = [
                _t1_op("BDC", pikepdf.Name("/Figure"), props),
                instruction,
                _t1_op("EMC"),
            ]
        placement["mcid"] = int(mcid)
        placement["mcid_stack"] = list(placement.get("mcid_stack") or []) + [int(mcid)]
        placement["inside_artifact"] = False
        self._idx.pop(pi, None)
        self.dirty.add(pi)
        self.changed_pages.add(pi)
        self.tree_dirty = True
        return figure, None

    def owner(self, pi, mcid):
        slots = self.slots(pi)
        return slots[mcid] if slots is not None and 0 <= mcid < len(slots) else None

    def new_mcid(self, pi, owner):
        slots = self.ensure_page_slots(pi)
        used = self._index(pi).keys()
        m = max(len(slots), (max(used) + 1) if used else 0)
        while len(slots) < m:
            slots.append(None)
        slots.append(owner)
        self.tree_dirty = True
        return m

    def append_mcid(self, elem, pi, mcid):
        eff = _struct_effective_page(elem)
        if eff is not None and _note_obj_key(eff) == self.page_key[pi]:
            item = int(mcid)
        else:
            item = pikepdf.Dictionary(Type=pikepdf.Name("/MCR"), Pg=self.pdf.pages[pi].obj, MCID=int(mcid))
        _link_append_k(elem, item)

    def _remove_k(self, owner, pi, mcid):
        idx, _ = _link_find_k_index(owner, mcid, self.page_key[pi])
        if idx is None:
            return False
        items = _note_k_items(owner.get("/K"))
        del items[idx]
        if items:
            owner["/K"] = pikepdf.Array(items)
        elif "/K" in owner:
            del owner["/K"]
        return True

    def move_mcid(self, pi, mcid, new_owner):
        slots = self.slots(pi)
        if slots is None or not 0 <= mcid < len(slots):
            return False
        old = slots[mcid]
        if _note_is_struct_elem(old) and not self._remove_k(old, pi, mcid):
            return False
        self.append_mcid(new_owner, pi, mcid)
        slots[mcid] = new_owner
        self.tree_dirty = True
        return True

    def detach(self, pi, mcid):
        slots = self.slots(pi)
        if slots is None or not 0 <= mcid < len(slots):
            return
        if _note_is_struct_elem(slots[mcid]):
            self._remove_k(slots[mcid], pi, mcid)
        slots[mcid] = None
        self.tree_dirty = True

    # --- content streams ---
    def stream(self, pi):
        if pi not in self.code:
            self.code[pi] = list(pikepdf.parse_content_stream(self.pdf.pages[pi]))
        return self.code[pi]

    def _index(self, pi):
        if pi in self._idx:
            return self._idx[pi]
        res, idx, stack = _page_resources(self.pdf.pages[pi]), {}, []
        for i, ins in enumerate(self.stream(pi)):
            if (i & 255) == 0:
                _check_stage_deadline()
            ops, opr = _instruction_parts(ins)
            if ops is None:
                continue
            name = str(opr)
            if name in ("BDC", "BMC"):
                props = _bdc_properties(ops, res) if name == "BDC" else None
                m = None
                if props is not None and props.get("/MCID") is not None:
                    try:
                        m = int(props["/MCID"])
                    except Exception:
                        m = None
                stack.append((i, m, str(ops[0]) if ops else "", props))
            elif name == "EMC" and stack:
                begin, m, tag, props = stack.pop()
                if m is not None:
                    idx[m] = (begin, i, tag, props)
        self._idx[pi] = idx
        return idx

    def to_artifact(self, pi, mcid, subtype=None):
        idx = self._index(pi)
        loc = idx.get(mcid)
        if loc is None:
            return False
        begin, end, _tag, _props = loc
        code = self.stream(pi)
        for j in range(begin + 1, end):
            ops, opr = _instruction_parts(code[j])
            if ops is not None and str(opr) in ("BDC", "BMC"):
                return False  # nested marked content: leave it
        props = pikepdf.Dictionary()
        if subtype:
            props["/Type"] = pikepdf.Name("/Pagination")
            props["/Subtype"] = pikepdf.Name("/" + subtype)
        code[begin] = _t1_op("BDC", pikepdf.Name("/Artifact"), props)
        idx.pop(mcid, None)
        self.dirty.add(pi)
        self.changed_pages.add(pi)
        self.detach(pi, mcid)
        return True

    def _font_width_at(self, pi, begin, fonts):
        code = self.stream(pi)
        for j in range(begin, -1, -1):
            ops, opr = _instruction_parts(code[j])
            if ops is not None and str(opr) == "Tf" and ops:
                font = fonts.get(ops[0])
                return 2 if font is not None and str(font.get("/Subtype", "")) == "/Type0" else 1
        return 1

    def split(self, pi, mcid, cuts, dry_run=False):
        """Split one marked-content run at glyph boundaries.
        cuts: (start, end, struct_elem) ranges; the private artifact sentinel
        wraps decorative runs as /Artifact BMC, while uncovered glyphs stay
        with the original owner.
        """
        loc = self._index(pi).get(mcid)
        if loc is None:
            return None
        begin, end, tag, props = loc
        if props is None or props.get("/ActualText") is not None:
            return None
        code = self.stream(pi)
        body = code[begin + 1:end]
        names = []
        for x in body:
            if (len(names) & 255) == 0:
                _check_stage_deadline()
            ops, opr = _instruction_parts(x)
            names.append("INLINE" if ops is None else str(opr))
        if any(n in ("BDC", "BMC", "EMC", "'", '"', "Do", "INLINE") for n in names):
            return None
        nbt, net = names.count("BT"), names.count("ET")
        if (nbt, net) == (1, 1):
            bt, et = names.index("BT"), names.index("ET")
            if et < bt or any(n in _PAINT_OPERATORS for k, n in enumerate(names) if k < bt or k > et):
                return None
        elif (nbt, net) != (0, 0):
            return None
        res = _page_resources(self.pdf.pages[pi])
        fonts = res.get("/Font") if _is_pdf_dictionary(res) else None
        fonts = fonts if _is_pdf_dictionary(fonts) else pikepdf.Dictionary()

        def width_of(name):
            font = fonts.get(name)
            return 2 if font is not None and str(font.get("/Subtype", "")) == "/Type0" else 1

        start_width = self._font_width_at(pi, begin, fonts)
        width, total = start_width, 0
        for x in body:
            ops, opr = _instruction_parts(x)
            n = str(opr)
            if n == "Tf" and ops:
                width = width_of(ops[0])
            elif n in ("Tj", "TJ") and ops:
                parts = ops[0] if n == "TJ" else [ops[0]]
                total += sum(len(bytes(s)) // width for s in parts if isinstance(s, pikepdf.String))
        if total == 0 or total != len(self.chars.get((pi, mcid), [])):
            return None
        if dry_run:
            return True

        slots = self.slots(pi)
        if slots is None:
            return None
        owner = slots[mcid] if 0 <= mcid < len(slots) else None
        extra = [(k, v) for k, v in props.items() if str(k) != "/MCID"]
        out, pieces = [], []
        state = {"open": False, "elem": None, "glyph": 0}

        def target(g):
            return next((e for a, b, e in cuts if a <= g < b), None)

        def close():
            if state["open"]:
                out.append(_t1_op("EMC"))
                state["open"] = False

        def open_for(elem):
            if state["open"] and state["elem"] is elem:
                return
            close()
            if elem is _T1_ARTIFACT_SEGMENT:
                out.append(_t1_op("BMC", pikepdf.Name("/Artifact")))
                pieces.append((_T1_ARTIFACT_SEGMENT, None))
                state.update(open=True, elem=elem)
                return
            has_mcid_piece = any(m is not None for _e, m in pieces)
            m = mcid if not has_mcid_piece else self.new_mcid(pi, owner)
            if elem is not None:
                slots[m] = elem
            pieces.append((elem, m))
            d = pikepdf.Dictionary()
            for k, v in extra:
                d[k] = v
            d["/MCID"] = m
            out.append(_t1_op("BDC", pikepdf.Name(tag if elem is None else str(elem.get("/S"))), d))
            state.update(open=True, elem=elem)

        width = start_width
        for x in body:
            ops, opr = _instruction_parts(x)
            n = str(opr)
            if n == "Tf" and ops:
                width = width_of(ops[0])
            if n == "ET":
                close()
            if n not in ("Tj", "TJ"):
                out.append(x)
                continue
            parts = ops[0] if n == "TJ" else [ops[0]]
            run = []

            def flush():
                if run:
                    out.append(_t1_op("TJ", pikepdf.Array(list(run))))
                    run.clear()

            for item in parts:
                if not isinstance(item, pikepdf.String):
                    run.append(item)
                    continue
                data, chunk = bytes(item), b""
                for i in range(0, len(data), width):
                    wanted = target(state["glyph"])
                    if not state["open"] or state["elem"] is not wanted:
                        if chunk:
                            run.append(pikepdf.String(chunk))
                            chunk = b""
                        flush()
                        open_for(wanted)
                    chunk += data[i:i + width]
                    state["glyph"] += 1
                if chunk:
                    run.append(pikepdf.String(chunk))
            flush()
        close()
        code[begin:end + 1] = out
        self._idx.pop(pi, None)
        self.dirty.add(pi)
        self.changed_pages.add(pi)
        self.tree_dirty = True
        return pieces

    def apply_split(self, pi, mcid, cuts, attach_targets=False):
        """split() + K/ParentTree bookkeeping for the old owner and new elements.

        attach_targets=True inserts newly created target structure elements into
        the original owner's /K in content order. It is intended for inline spans;
        existing TOC/table/list callers keep their explicit reparenting behavior.
        """
        owner = self.owner(pi, mcid)
        if not _note_is_struct_elem(owner):
            return False
        kidx, kitem = _link_find_k_index(owner, mcid, self.page_key[pi])
        if kidx is None or not self.split(pi, mcid, cuts, dry_run=True):
            return False
        pieces = self.split(pi, mcid, cuts)
        if not pieces:
            return False
        use_mcr = not _is_mcid_int(kitem)
        replacement = []
        attached_targets = set()
        for elem, m in pieces:
            if elem is _T1_ARTIFACT_SEGMENT:
                continue
            if elem is None:
                replacement.append(pikepdf.Dictionary(Type=pikepdf.Name("/MCR"), Pg=self.pdf.pages[pi].obj, MCID=m)
                                   if use_mcr else m)
            else:
                self.append_mcid(elem, pi, m)
                if attach_targets:
                    target_key = _note_obj_key(elem)
                    if target_key not in attached_targets:
                        replacement.append(elem)
                        attached_targets.add(target_key)
        items = _note_k_items(owner.get("/K"))
        items[kidx:kidx + 1] = replacement
        if items:
            owner["/K"] = pikepdf.Array(items)
        elif "/K" in owner:
            del owner["/K"]
        return True

    def invisible_mcids(self, pi):
        """MCIDs whose text is drawn only with render mode 3/7 (invisible OCR layers)."""
        res = _page_resources(self.pdf.pages[pi])
        tr, trstack, stack, vis, inv = 0, [], [], set(), set()
        for ins in self.stream(pi):
            ops, opr = _instruction_parts(ins)
            if ops is None:
                continue
            n = str(opr)
            if n == "q":
                trstack.append(tr)
            elif n == "Q":
                tr = trstack.pop() if trstack else 0
            elif n == "Tr" and ops:
                try:
                    tr = int(float(ops[0]))
                except Exception:
                    pass
            elif n in ("BDC", "BMC"):
                m = None
                if n == "BDC":
                    props = _bdc_properties(ops, res)
                    if props is not None and props.get("/MCID") is not None:
                        m = int(props["/MCID"])
                stack.append(m)
            elif n == "EMC":
                if stack:
                    stack.pop()
            elif n in ("Tj", "TJ", "'", '"'):
                cur = next((m for m in reversed(stack) if m is not None), None)
                if cur is not None:
                    (inv if tr in (3, 7) else vis).add(cur)
        return inv - vis

    def _t1_form_content_analysis(self, form, depth=0, seen=None, inherited_figure=False):
        """Inspect actual Form paint operations and their MCID ParentTree owners.

        A stray Figure entry in an unused ParentTree slot does not make a Form
        tagged. Owners are counted only when their MCID encloses an actual image
        paint operation. Mixed tagged/untagged Forms are reported for review; the
        page-level fallback must not wrap the entire Form and duplicate a Figure.
        """
        result = {
            "raster_image_paints": 0,
            "figure_owned_image_paints": 0,
            "unassociated_image_paints": 0,
            "nonfigure_owned_image_paints": 0,
            "figure_owners": [],
            "painted_mcids": [],
            "has_text_paint": False,
            "vector_paint_ops": 0,
            "parse_error": None,
            "recursion_limited": False,
        }
        if depth > int(_t1_opt("MAX_FORM_DEPTH", 20)):
            result["recursion_limited"] = True
            return result
        if not _is_form_xobject(form):
            return result
        seen = set() if seen is None else set(seen)
        identity = _obj_identity(form)
        if identity in seen:
            result["recursion_limited"] = True
            return result
        seen.add(identity)
        try:
            resources = _get_form_resources(form)
            instructions = pikepdf.parse_content_stream(form)
        except Exception as exc:
            result["parse_error"] = f"{type(exc).__name__}: {exc}"
            return result

        slots = None
        struct_parents = form.get("/StructParents")
        if struct_parents is not None:
            try:
                slots = self.tree.get(int(struct_parents))
            except Exception:
                slots = None

        stack = []
        path_ops = {"S", "s", "f", "F", "f*", "B", "B*", "b", "b*"}
        text_ops = {"Tj", "TJ", "'", '"'}

        def active_figure_owner():
            if inherited_figure:
                return True, None, None
            nearest_owner, nearest_mcid = None, None
            for record in reversed(stack):
                mcid = record.get("mcid")
                if mcid is None:
                    continue
                owner = _t1_parent_tree_owner_for_painted_mcid(slots, mcid)
                if not _note_is_struct_elem(owner):
                    continue
                if nearest_owner is None:
                    nearest_owner, nearest_mcid = owner, int(mcid)
                # An outer Figure can own a nested MCID whose immediate owner is
                # Span/P. Scan the complete active stack before calling the paint
                # unassociated.
                if self.role(owner) == "Figure":
                    return True, owner, int(mcid)
            return False, nearest_owner, nearest_mcid

        def record_image():
            result["raster_image_paints"] += 1
            is_figure, owner, mcid = active_figure_owner()
            if mcid is not None:
                result["painted_mcids"].append(int(mcid))
            if is_figure:
                result["figure_owned_image_paints"] += 1
                if owner is not None and all(_note_obj_key(owner) != _note_obj_key(x)
                                             for x in result["figure_owners"]):
                    result["figure_owners"].append(owner)
            elif owner is None:
                result["unassociated_image_paints"] += 1
            else:
                result["nonfigure_owned_image_paints"] += 1

        for instruction in instructions:
            operands, operator = _instruction_parts(instruction)
            if operands is None:  # inline image paint
                record_image()
                continue
            name = str(operator)
            if name in ("BDC", "BMC"):
                tag = str(operands[0]) if operands else ""
                mcid = None
                if name == "BDC":
                    props = _bdc_properties(operands, resources)
                    if props is not None:
                        if props.get("/MCID") is not None:
                            try:
                                mcid = int(props["/MCID"])
                            except Exception:
                                mcid = None
                        # ActualText/Alt/Expansion can expose meaningful content
                        # even when this Form contains no Tj/TJ operator. It is
                        # therefore not safe to wrap the complete Form as a
                        # standalone Figure without checking the existing owner.
                        if any(props.get(k) is not None for k in ("/ActualText", "/Alt", "/E")):
                            result["has_text_paint"] = True
                stack.append({"tag": tag, "mcid": mcid})
            elif name == "EMC":
                if stack:
                    stack.pop()
            elif name == "Do" and operands and isinstance(operands[0], pikepdf.Name):
                child = _resource_lookup(resources, "/XObject", operands[0])
                if child is None:
                    continue
                subtype = str(child.get("/Subtype", ""))
                if subtype == "/Image":
                    record_image()
                elif subtype == "/Form":
                    parent_is_figure, _owner, parent_mcid = active_figure_owner()
                    nested = self._t1_form_content_analysis(
                        child, depth + 1, seen=seen, inherited_figure=parent_is_figure
                    )
                    for key in ("raster_image_paints", "figure_owned_image_paints",
                                "unassociated_image_paints", "nonfigure_owned_image_paints",
                                "vector_paint_ops"):
                        result[key] += int(nested.get(key, 0) or 0)
                    result["has_text_paint"] = result["has_text_paint"] or bool(nested.get("has_text_paint"))
                    result["recursion_limited"] = result["recursion_limited"] or bool(nested.get("recursion_limited"))
                    result["parse_error"] = result["parse_error"] or nested.get("parse_error")
                    result["painted_mcids"].extend(nested.get("painted_mcids", []))
                    for owner in nested.get("figure_owners", []):
                        if all(_note_obj_key(owner) != _note_obj_key(x) for x in result["figure_owners"]):
                            result["figure_owners"].append(owner)
                    if parent_is_figure and parent_mcid is not None:
                        result["painted_mcids"].append(int(parent_mcid))
            elif name in text_ops:
                result["has_text_paint"] = True
            elif name in path_ops:
                result["vector_paint_ops"] += 1

        result["painted_mcids"] = sorted(set(result["painted_mcids"]))
        result["safe_outer_figure"] = _t1_form_safe_for_outer_figure(result)
        return result

    def _t1_form_has_figure_owner(self, form, depth=0, seen=None):
        """True only if a Figure owner actually owns a painted image MCID."""
        analysis = self._t1_form_content_analysis(form, depth=depth, seen=seen)
        return analysis["figure_owned_image_paints"] > 0

    def _t1_form_contains_unassociated_image(self, form, depth=0, seen=None):
        """True if at least one real raster paint in this Form has no Figure owner."""
        analysis = self._t1_form_content_analysis(form, depth=depth, seen=seen)
        return analysis["unassociated_image_paints"] > 0 or analysis["nonfigure_owned_image_paints"] > 0

    def _t1_form_contains_vector_artwork(self, form, depth=0, seen=None):
        """Diagnostic-only vector detection; Form-wide path counts never create Figures.

        Actual Figure inference for vector drawings is performed in page space by
        _t1_tag_direct_vector_figures, where table rectangles and visual layout can
        be excluded. This method intentionally returns False for automatic tagging.
        """
        return False

    def image_placements(self, pi):
        """Image XObjects / inline images with bbox (PDF + top-based), MCID and content hash."""
        res = _page_resources(self.pdf.pages[pi])
        mb = [float(v) for v in self.pdf.pages[pi].mediabox]
        ctm, cstack, mstack, tagstack, out = (1, 0, 0, 1, 0, 0), [], [], [], []

        def place(h, name, instruction_index, inline=False, image_kind="image", local_bbox=(0, 0, 1, 1), transform=None):
            a, b, c, d, e, f = transform or ctm
            bx0, by0, bx1, by1 = [float(v) for v in local_bbox]
            pts = [(a * x + c * y + e, b * x + d * y + f)
                   for x, y in ((bx0, by0), (bx1, by0), (bx0, by1), (bx1, by1))]
            x0, x1 = min(p[0] for p in pts), max(p[0] for p in pts)
            y0, y1 = min(p[1] for p in pts), max(p[1] for p in pts)
            active_mcids = [m for m in mstack if m is not None]
            out.append({"page": pi, "mcid": active_mcids[-1] if active_mcids else None,
                        "mcid_stack": list(active_mcids),
                        "marked_content_tags": [r["tag"] for r in tagstack],
                        "marked_content_stack": list(tagstack),
                        "inside_artifact": any(r["tag"] == "/Artifact" for r in tagstack),
                        "instruction_index": int(instruction_index), "inline": bool(inline),
                        "image_kind": str(image_kind), "hash": h, "name": name, "pdf_bbox": [x0, y0, x1, y1],
                        "x0": x0 - mb[0], "x1": x1 - mb[0], "top": mb[3] - y1, "bottom": mb[3] - y0})

        for instruction_index, ins in enumerate(self.stream(pi)):
            ops, opr = _instruction_parts(ins)
            if ops is None:
                place(None, "inline", instruction_index, inline=True)
                continue
            n = str(opr)
            if n == "q":
                cstack.append(ctm)
            elif n == "Q":
                ctm = cstack.pop() if cstack else (1, 0, 0, 1, 0, 0)
            elif n == "cm" and len(ops) == 6:
                try:
                    ctm = _t1_mat_mul(tuple(float(v) for v in ops), ctm)
                except Exception:
                    pass
            elif n in ("BDC", "BMC"):
                m = None
                tag = str(ops[0]) if ops else ""
                if n == "BDC":
                    props = _bdc_properties(ops, res)
                    if props is not None and props.get("/MCID") is not None:
                        m = int(props["/MCID"])
                mstack.append(m)
                tagstack.append({"tag": tag, "mcid": m, "start": instruction_index, "end": None})
            elif n == "EMC":
                if mstack:
                    mstack.pop()
                if tagstack:
                    tagstack.pop()["end"] = instruction_index
            elif n == "Do" and ops and isinstance(ops[0], pikepdf.Name):
                xo = _resource_lookup(res, "/XObject", ops[0])
                if xo is None:
                    continue
                subtype = str(xo.get("/Subtype", ""))
                if subtype == "/Image":
                    try:
                        h = hashlib.sha1(bytes(xo.read_raw_bytes())).hexdigest()[:12]
                    except Exception:
                        h = None
                    place(h, str(ops[0]), instruction_index, image_kind="image")
                elif subtype == "/Form":
                    analysis = self._t1_form_content_analysis(xo)
                    if analysis.get("raster_image_paints", 0) > 0:
                        try:
                            h = hashlib.sha1(bytes(xo.read_raw_bytes())).hexdigest()[:12]
                        except Exception:
                            h = None
                        try:
                            form_bbox = [float(v) for v in xo.get("/BBox", pikepdf.Array([0, 0, 1, 1]))]
                            form_matrix = tuple(float(v) for v in xo.get("/Matrix", pikepdf.Array([1, 0, 0, 1, 0, 0])))
                            form_ctm = _t1_mat_mul(form_matrix, ctm)
                        except Exception:
                            form_bbox, form_ctm = [0, 0, 1, 1], ctm
                        a, b, c, d, e, f = form_ctm
                        bx0, by0, bx1, by1 = form_bbox
                        form_pts = [(a*x+c*y+e, b*x+d*y+f) for x,y in ((bx0,by0),(bx1,by0),(bx0,by1),(bx1,by1))]
                        form_area = ((max(x for x,_ in form_pts)-min(x for x,_ in form_pts)) *
                                     (max(y for _,y in form_pts)-min(y for _,y in form_pts)))
                        # Raster content inside a Form is not subject to the vector
                        # minimum-area threshold. Small logos/icons are still real
                        # image occurrences and must be inventoried. Only degenerate
                        # zero-area placements are ignored.
                        if form_area > 0.0:
                            page_figure_owners = []
                            for active_mcid in reversed([m for m in mstack if m is not None]):
                                owner = self.owner(pi, int(active_mcid))
                                if _note_is_struct_elem(owner) and self.role(owner) == "Figure":
                                    page_figure_owners.append(owner)
                                    break
                            form_figure_owners = list(analysis.get("figure_owners", []))
                            combined_owners = page_figure_owners or form_figure_owners
                            nonfigure_owned = int(analysis.get("nonfigure_owned_image_paints", 0))
                            unassociated = (0 if page_figure_owners else
                                            int(analysis.get("unassociated_image_paints", 0)) + nonfigure_owned)
                            needs_form_local = bool(
                                unassociated and (
                                    combined_owners or nonfigure_owned or analysis.get("has_text_paint")
                                    or analysis.get("parse_error") or analysis.get("recursion_limited")
                                    or not analysis.get("safe_outer_figure")
                                )
                            )
                            # Always retain the Form as one inventory row when it contains
                            # raster paints. Existing inner Figure owners are attached as
                            # metadata; mixed Forms are not wrapped wholesale because that
                            # would duplicate existing Figures or hide live text.
                            place(h, str(ops[0]), instruction_index, image_kind="form_with_images",
                                  local_bbox=form_bbox, transform=form_ctm)
                            out[-1].update({
                                "form_image_count": int(analysis.get("raster_image_paints", 0)),
                                "form_unassociated_image_count": unassociated,
                                "form_figure_owned_image_count": int(analysis.get("figure_owned_image_paints", 0)) + len(page_figure_owners),
                                "form_figure_owners": combined_owners,
                                "requires_form_local_tagging": needs_form_local,
                                "form_analysis_error": analysis.get("parse_error"),
                                "form_has_text_paint": bool(analysis.get("has_text_paint")),
                            })
        return out

    def finish(self):
        for pi in self.dirty:
            self.pdf.pages[pi].obj["/Contents"] = self.pdf.make_stream(pikepdf.unparse_content_stream(self.code[pi]))
        if self.tree_dirty:
            _link_write_parent_tree(self.pdf, self.root, self.tree)


# ---------- Visible-text TOC tagging and post-save verification ----------
def _link_rect_overlap_y(a, b):
    try:
        return max(0.0, min(float(a.y1), float(b.y1)) - max(float(a.y0), float(b.y0)))
    except Exception:
        return 0.0


def _link_rect_intersects(a, b, pad=1.5):
    try:
        return (float(a.x0) - pad < float(b.x1) and float(b.x0) - pad < float(a.x1)
                and float(a.y0) - pad < float(b.y1) and float(b.y0) - pad < float(a.y1))
    except Exception:
        return False


def _link_toc_entry_links(entry, page_record):
    """Find annotations whose rectangles intersect the visible row, not just its baseline."""
    rect = entry["rect"]
    matches = []
    for link in page_record.get("links", []):
        lr = link.get("rect")
        if lr is None or not _link_rect_intersects(rect, lr):
            continue
        overlap = _link_rect_overlap_y(rect, lr)
        center_delta = abs(((float(lr.y0) + float(lr.y1)) / 2) - ((float(rect.y0) + float(rect.y1)) / 2))
        matches.append((overlap, -center_delta, link))
    return [item[2] for item in sorted(matches, reverse=True)]


def _link_toc_anchor_from_elem(elem, document_elem):
    if _note_is_struct_elem(elem):
        return _link_toc_anchor(elem, document_elem)
    return document_elem, None


def _link_toc_char_hits(char, rect, pad_x=2.5, pad_y=1.5):
    try:
        cx = (float(char["x0"]) + float(char["x1"])) / 2
        cy = (float(char["top"]) + float(char["bottom"])) / 2
        return (float(rect.x0) - pad_x <= cx <= float(rect.x1) + pad_x
                and float(rect.y0) - pad_y <= cy <= float(rect.y1) + pad_y)
    except Exception:
        return False


def _link_toc_semantic_glyphs(chars):
    """Return TOC glyphs excluding obvious dotted/bulleted leader runs.

    A leader run is decorative layout punctuation, not part of the entry's
    spoken title or printed page number. A single period or underscore is
    retained; only a run of two or more leader glyphs with close geometry is
    excluded. Whitespace is retained for safe glyph-order splitting but is not
    used as a visible-text coverage requirement.
    """
    leader_chars = {".", "·", "…", "•", "_", "‧", "∙"}
    by_line = {}
    for char in chars:
        try:
            top = float(char.get("top", 0))
        except Exception:
            top = 0.0
        line_key = round(top / 2.2)
        by_line.setdefault(line_key, []).append(char)

    excluded = set()
    for line_chars in by_line.values():
        line_chars.sort(key=lambda c: float(c.get("x0", 0)))
        run, previous = [], None
        for char in line_chars:
            value = str(char.get("text", ""))
            if value in leader_chars:
                x0, x1 = float(char.get("x0", 0)), float(char.get("x1", 0))
                size = float(char.get("size", 0) or 0)
                max_gap = max(2.2, min(7.0, size * 0.85))
                if run and previous is not None and x0 - previous > max_gap:
                    if len(run) >= 2:
                        excluded.update(id(c) for c in run)
                    run = []
                run.append(char)
                previous = x1
            elif value.isspace() and run:
                # Dot leaders are frequently emitted as dot-space-dot-space.
                # Keep the cluster open, but the geometry gap check below still
                # prevents unrelated punctuation from being joined.
                continue
            else:
                if len(run) >= 2:
                    excluded.update(id(c) for c in run)
                run, previous = [], None
        if len(run) >= 2:
            excluded.update(id(c) for c in run)
    return [c for c in chars if id(c) not in excluded]


def _link_toc_ranges(index_target_pairs):
    """Convert sorted (glyph_index, target_elem) pairs into contiguous split() ranges."""
    if not index_target_pairs:
        return []
    pairs = sorted(index_target_pairs, key=lambda item: item[0])
    ranges, start, previous, target = [], pairs[0][0], pairs[0][0], pairs[0][1]
    for index, elem in pairs[1:]:
        elem_key = ("artifact",) if elem is _T1_ARTIFACT_SEGMENT else _note_obj_key(elem)
        target_key = ("artifact",) if target is _T1_ARTIFACT_SEGMENT else _note_obj_key(target)
        same = index == previous + 1 and elem_key == target_key
        if not same:
            ranges.append((start, previous + 1, target))
            start, target = index, elem
        previous = index
    ranges.append((start, previous + 1, target))
    return ranges


def _link_toc_assign_glyphs(doc, page_index, targets, report, kind="row"):
    """Assign source glyphs to prepared structure elements, splitting mixed MCIDs safely.

    A target may be (rect, element) for a heading, or a dictionary containing
    ``char_targets`` for a TOC row. Row maps are prepared with Span/Link wrappers
    already inserted into Reference in visual reading order.
    """
    by_mcid = {}
    page_chars = doc.page_chars.get(page_index, [])
    for spec_index, spec in enumerate(targets):
        if isinstance(spec, dict) and "char_targets" in spec:
            char_target_pairs = [(char, target) for char in page_chars
                                 if (target := spec["char_targets"].get(id(char))) is not None]
        else:
            rect, default_target = spec
            char_target_pairs = []
            for char in page_chars:
                if str(char.get("text", "")) and _link_toc_char_hits(char, rect):
                    char_target_pairs.append((char, default_target))
        for char, target in char_target_pairs:
            mcid = char.get("mcid")
            if mcid is None:
                if _t1_visible(char):
                    report.setdefault("toc_unmarked_visible_glyphs", []).append({
                        "page": page_index + 1, "kind": kind, "row": spec_index + 1,
                        "text": str(char.get("text", ""))[:12],
                    })
                continue
            try:
                mcid = int(mcid)
            except Exception:
                continue
            chars = doc.chars.get((page_index, mcid), [])
            try:
                glyph_index = next(i for i, candidate in enumerate(chars) if candidate is char)
            except StopIteration:
                candidates = [i for i, candidate in enumerate(chars)
                              if str(candidate.get("text", "")) == str(char.get("text", ""))
                              and abs(float(candidate.get("x0", 0)) - float(char.get("x0", 0))) < 0.01
                              and abs(float(candidate.get("top", 0)) - float(char.get("top", 0))) < 0.01]
                if len(candidates) != 1:
                    continue
                glyph_index = candidates[0]
            by_mcid.setdefault(mcid, {})[glyph_index] = target

    for mcid, assignments in by_mcid.items():
        chars = doc.chars.get((page_index, mcid), [])
        owner = doc.owner(page_index, mcid)
        if not _note_is_struct_elem(owner):
            report.setdefault("toc_glyphs_without_valid_owner", []).append({"page": page_index + 1, "mcid": mcid})
            continue
        targets_for_mcid = {}
        for target_elem in assignments.values():
            key = ("artifact",) if target_elem is _T1_ARTIFACT_SEGMENT else _note_obj_key(target_elem)
            targets_for_mcid[key] = target_elem
        complete = len(assignments) == len(chars) and len(targets_for_mcid) == 1
        target = next(iter(targets_for_mcid.values())) if len(targets_for_mcid) == 1 else None
        if complete and target is _T1_ARTIFACT_SEGMENT:
            if doc.to_artifact(page_index, mcid):
                report["toc_leader_mcids_artifacted"] = report.get("toc_leader_mcids_artifacted", 0) + 1
            else:
                report.setdefault("toc_leader_artifact_failures", []).append({
                    "page": page_index + 1, "mcid": mcid,
                    "reason": "Leader-only MCID could not be safely converted to an Artifact marked-content sequence."
                })
        elif complete and target is not None:
            if _note_obj_key(owner) != _note_obj_key(target):
                if doc.move_mcid(page_index, mcid, target):
                    report["toc_mcids_moved"] = report.get("toc_mcids_moved", 0) + 1
                else:
                    report.setdefault("toc_mcid_move_failures", []).append({"page": page_index + 1, "mcid": mcid})
        else:
            cuts = _link_toc_ranges([(index, target_elem) for index, target_elem in assignments.items()])
            if cuts and doc.apply_split(page_index, mcid, cuts):
                report["toc_mcids_split"] = report.get("toc_mcids_split", 0) + 1
                if any(target_elem is _T1_ARTIFACT_SEGMENT for target_elem in assignments.values()):
                    report["toc_leader_mcids_split_to_artifact"] = report.get("toc_leader_mcids_split_to_artifact", 0) + 1
            else:
                report.setdefault("toc_mcid_split_failures", []).append({
                    "page": page_index + 1, "mcid": mcid,
                    "glyphs_assigned": len(assignments), "glyphs_in_mcid": len(chars),
                    "reason": "Content stream could not be safely split at glyph boundaries; no speculative rewrite was made.",
                })


def _link_make_toc_row_segments(doc, page_index, entry, reference, linked_records,
                                link_elem_by_xref, report):
    """Create ordered Span/Link children under Reference and return a glyph-to-owner map."""
    row_rect = entry["rect"]
    row_chars = [c for c in doc.page_chars.get(page_index, [])
                 if str(c.get("text", "")) and _link_toc_char_hits(c, row_rect)]
    chars = _link_toc_semantic_glyphs(row_chars)
    semantic_ids = {id(c) for c in chars}
    chars.sort(key=lambda c: (float(c.get("top", 0)), float(c.get("x0", 0))))
    excluded_leaders = len(row_chars) - len(chars)
    if excluded_leaders:
        report["toc_leader_glyphs_excluded"] = report.get("toc_leader_glyphs_excluded", 0) + excluded_leaders
    link_targets = []
    for record in linked_records:
        elem = link_elem_by_xref.get(int(record.get("xref", 0) or 0))
        rect = record.get("rect")
        if elem is None or rect is None:
            continue
        if all(_note_obj_key(elem) != _note_obj_key(existing) for _r, existing in link_targets):
            parent = elem.get("/P")
            if parent is not None and not _link_detach_from_parent(elem):
                report.setdefault("toc_link_reparent_failures", []).append({
                    "page": page_index + 1, "text": entry["title"][:120],
                    "reason": "Existing Link structure element could not be detached safely.",
                })
                continue
            link_targets.append((rect, elem))

    # Assign each glyph to exactly one annotation rectangle. Ambiguous overlaps
    # are reported rather than arbitrarily deciding which Link owns the glyph.
    char_assignments = []
    for char in chars:
        matching = [(rect, elem) for rect, elem in link_targets if _link_toc_char_hits(char, rect)]
        unique = {_note_obj_key(elem): elem for _rect, elem in matching}
        if len(unique) > 1:
            report.setdefault("toc_link_text_overlap_conflicts", []).append({
                "page": page_index + 1, "text": entry["title"][:160],
                "glyph": str(char.get("text", ""))[:8], "candidate_links": len(unique),
                "reason": "A visible TOC glyph falls inside more than one link annotation rectangle."
            })
        target = matching[0][1] if matching else None
        char_assignments.append((char, target))

    # Build visual runs (line order, then left-to-right) and create a Span per plain-text run.
    line_runs, current_line = [], []
    for char, target in char_assignments:
        top = float(char.get("top", 0))
        if current_line and abs(top - float(current_line[0][0].get("top", 0))) > 2.2:
            line_runs.append(current_line)
            current_line = []
        current_line.append((char, target))
    if current_line:
        line_runs.append(current_line)

    char_targets = {id(c): _T1_ARTIFACT_SEGMENT for c in row_chars if id(c) not in semantic_ids}
    attached_links = set()
    visual_children = []
    for line in line_runs:
        line.sort(key=lambda item: float(item[0].get("x0", 0)))
        segments, segment = [], []
        segment_target = object()
        for char, target in line:
            key = _note_obj_key(target) if target is not None else None
            if segment and key != segment_target:
                segments.append((segment_target, segment))
                segment = []
            if not segment:
                segment_target = key
            segment.append((char, target))
        if segment:
            segments.append((segment_target, segment))

        for key, segment_chars in segments:
            target = segment_chars[0][1]
            if target is None:
                target = doc.make("Span", reference, page_index)
                _link_append_k(reference, target)
            else:
                target_key = _note_obj_key(target)
                if target_key not in attached_links:
                    _link_append_k(reference, target)
                    attached_links.add(target_key)
            visual_children.append(target)
            for char, _original_target in segment_chars:
                char_targets[id(char)] = target

    if not chars:
        report.setdefault("toc_rows_without_visible_glyphs", []).append({
            "page": page_index + 1, "text": entry["title"][:180],
        })
    return {"char_targets": char_targets, "reference": reference,
            "visual_children": visual_children, "link_targets": link_targets}


def _link_apply_visual_toc_structure(pdf, pdf_path, page_records, report, document_elem, link_elem_by_xref):
    """Create TOC/TOCI/Reference from visible TOC rows, including rows without annotations."""
    detected = _link_detect_toc_pages(pdf_path)
    if not detected:
        report["toc_pages_detected"] = 0
        report["toc_rows_detected"] = 0
        return

    doc = _T1Doc(pdf, pdf_path)
    if not doc.ok:
        report.setdefault("warnings", []).append("TOC tagging skipped: no usable structure tree.")
        return

    report["toc_pages_detected"] = len(detected)
    report["toc_rows_detected"] = sum(len(entries) for entries in detected.values())
    report.setdefault("toc_mcids_moved", 0)
    report.setdefault("toc_mcids_split", 0)
    report.setdefault("toc_heading_roles_created", [])
    report.setdefault("toc_rows_without_visible_text_association", [])
    report.setdefault("toc_leader_mcids_artifacted", 0)
    report.setdefault("toc_leader_mcids_split_to_artifact", 0)
    report.setdefault("toc_leader_artifact_failures", [])
    report.setdefault("toc_link_text_overlap_conflicts", [])

    # Treat each consecutive run of detected pages as one logical TOC, including continuation pages.
    runs, current = [], []
    for page_index in sorted(detected):
        if current and page_index != current[-1] + 1:
            runs.append(current)
            current = []
        current.append(page_index)
    if current:
        runs.append(current)

    for run in runs:
        all_entries = [(pi, entry) for pi in run for entry in detected[pi]]
        levels = _link_indent_levels([entry for _, entry in all_entries])
        first_pi, first_entry = all_entries[0]
        first_owner = None
        for char in doc.page_chars.get(first_pi, []):
            if _t1_visible(char) and _link_toc_char_hits(char, first_entry["rect"]):
                mcid = char.get("mcid")
                if mcid is not None:
                    try:
                        candidate = doc.owner(first_pi, int(mcid))
                        if _note_is_struct_elem(candidate):
                            first_owner = candidate
                            break
                    except Exception:
                        pass
        anchor_parent, anchor_index = _link_toc_anchor_from_elem(first_owner, document_elem)
        page_ref = pdf.pages[first_pi].obj

        # Keep an already-complete TOC on these pages; the post-save audit will report partial/incomplete cases.
        existing_for_run = []
        page_keys = {doc.page_key[pi] for pi in run}
        for elem, _parent in doc.walk():
            if str(elem.get("/S", "")) == "/TOC":
                refs = []
                _note_collect_mcrs(elem, _struct_effective_page(elem), doc.index_of_key, refs)
                pages_used = {pi for pi, _mcid in refs}
                own_page = elem.get("/Pg")
                if own_page is not None:
                    pi = doc.index_of_key.get(_note_obj_key(own_page))
                    if pi is not None:
                        pages_used.add(pi)
                if pages_used & set(run):
                    existing_for_run.append(elem)
        if existing_for_run:
            report.setdefault("toc_pages_already_tagged", []).extend(pi + 1 for pi in run)
            report.setdefault("toc_existing_structure_requires_audit", []).append({
                "pages": [pi + 1 for pi in run],
                "reason": "Existing TOC structure preserved to avoid duplicating or damaging existing manual tagging.",
            })
            continue

        # Tag visible TOC heading text as H1 where a tagged text run exists.
        heading_rects = {}
        with pymupdf.open(str(pdf_path)) as fitz_doc:
            for pi in run:
                if pi != first_pi:
                    continue  # continuation-page headings are not repeated as new document headings
                lines = _link_group_page_text_lines(fitz_doc.load_page(pi))
                heading = next((line for line in lines if line["y0"] <= fitz_doc[pi].rect.height * 0.36
                               and _TOC_HEADING_RE.fullmatch(line["text"].strip(" :.-"))), None)
                if heading:
                    heading_rects[pi] = pymupdf.Rect(heading["x0"], heading["y0"], heading["x1"], heading["y1"])
        heading_targets = []
        for pi, rect in heading_rects.items():
            chars = [c for c in doc.page_chars.get(pi, []) if _t1_visible(c) and _link_toc_char_hits(c, rect)]
            current_roles = set()
            for char in chars:
                try:
                    owner = doc.owner(pi, int(char["mcid"])) if char.get("mcid") is not None else None
                    if _note_is_struct_elem(owner):
                        current_roles.add(doc.role(owner))
                        current_roles.update(doc.ancestor_roles(owner))
                except Exception:
                    pass
            heading_tagged = 0
            for char in chars:
                try:
                    owner = doc.owner(pi, int(char["mcid"])) if char.get("mcid") is not None else None
                    if _note_is_struct_elem(owner) and (({doc.role(owner)} | doc.ancestor_roles(owner)) & _T1_HEADING_ROLES):
                        heading_tagged += 1
                except Exception:
                    pass
            if chars and heading_tagged == len(chars):
                report.setdefault("toc_heading_existing_roles", []).append({"page": pi + 1, "roles": sorted(current_roles & _T1_HEADING_ROLES)})
                continue
            heading_elem = doc.make("H1", anchor_parent, pi)
            _link_insert_k(anchor_parent, anchor_index, heading_elem)
            if anchor_index is not None:
                anchor_index += 1
            else:
                anchor_index = len(_note_k_items(anchor_parent.get("/K")))
            heading_targets.append((pi, rect, heading_elem))
            report["toc_heading_roles_created"].append({"page": pi + 1, "role": "H1"})

        # Insert the root TOC before the original first row content, preserving the surrounding reading order.
        toc_elem = _link_make_struct_elem(pdf, "/TOC", anchor_parent, page_ref, pikepdf.Array())
        _link_insert_k(anchor_parent, anchor_index, toc_elem)

        row_targets_by_page = {}
        assignment_targets_by_page = {}
        for pi, rect, elem in heading_targets:
            assignment_targets_by_page.setdefault(pi, []).append((rect, elem))
        row_structures = []
        containers = {1: toc_elem}
        previous_toci = {}
        for (pi, entry), level in zip(all_entries, levels):
            for depth in list(containers):
                if depth > level:
                    containers.pop(depth, None)
            parent_toc = containers.get(level)
            if parent_toc is None:
                parent_toci = previous_toci.get(level - 1)
                if parent_toci is None:
                    level, parent_toc = 1, toc_elem
                else:
                    parent_toc = doc.make("TOC", parent_toci, pi)
                    _link_append_k(parent_toci, parent_toc)
                    containers[level] = parent_toc

            toci = doc.make("TOCI", parent_toc, pi)
            _link_append_k(parent_toc, toci)
            reference = doc.make("Reference", toci, pi)
            _link_append_k(toci, reference)

            rec = page_records[pi]
            linked_records = _link_toc_entry_links(entry, rec)
            row_target_spec = _link_make_toc_row_segments(
                doc, pi, entry, reference, linked_records, link_elem_by_xref, report
            )
            assignment_targets_by_page.setdefault(pi, []).append(row_target_spec)
            row_structures.append({"page": pi + 1, "entry": entry, "toci": toci,
                                   "reference": reference, "links": [elem for _rect, elem in row_target_spec["link_targets"]],
                                   "visual_children": row_target_spec["visual_children"], "level": level})
            previous_toci[level] = toci
            for depth in list(previous_toci):
                if depth > level:
                    previous_toci.pop(depth, None)

        # Each source MCID is processed once, even when it contains both a heading and TOC row text.
        # Unsupported stream layouts are reported rather than rewritten speculatively.
        for pi, targets in assignment_targets_by_page.items():
            _link_toc_assign_glyphs(doc, pi, targets, report, kind="heading_or_row")
        doc.finish()
        _prune_empty_struct_elems(doc.root)
        _rebuild_unique_id_tree(pdf, doc.root)


def _link_toc_owner_path(doc, owner):
    """Ordered standard-role path from the MCID owner toward StructTreeRoot."""
    roles, node = [], owner
    for _ in range(128):
        if not _note_is_struct_elem(node):
            break
        roles.append(doc.role(node))
        node = node.get("/P")
    return roles


def _link_resolve_named_destination(pdf, destination_name):
    """Resolve legacy Catalog /Dests and modern /Names /Dests name trees."""
    wanted = str(destination_name).lstrip("/")

    def walk(node, depth=0):
        if not _is_pdf_dictionary(node) or depth > 64:
            return None
        names = node.get("/Names")
        if isinstance(names, pikepdf.Array):
            for i in range(0, len(names) - 1, 2):
                if str(names[i]).lstrip("/") == wanted:
                    return names[i + 1]
        kids = node.get("/Kids")
        if isinstance(kids, pikepdf.Array):
            for kid in kids:
                found = walk(kid, depth + 1)
                if found is not None:
                    return found
        return None

    root_names = pdf.Root.get("/Names")
    if _is_pdf_dictionary(root_names):
        dest_tree = root_names.get("/Dests")
        found = walk(dest_tree)
        if found is not None:
            return found
    legacy = pdf.Root.get("/Dests")
    if _is_pdf_dictionary(legacy):
        for key, value in legacy.items():
            if str(key).lstrip("/") == wanted:
                return value
    return None


def _link_audit_annotation_destination(pdf, annotation, page_lookup):
    """Resolve direct, GoTo, legacy and name-tree destinations, or validate URI."""
    destination = annotation.get("/Dest")
    action = annotation.get("/A")
    if destination is None and _is_pdf_dictionary(action):
        action_type = str(action.get("/S", ""))
        if action_type == "/URI":
            uri = str(action.get("/URI", "")).strip()
            valid = _link_is_valid_existing_uri(uri)
            return (valid, None if valid else "empty or unsafe URI action")
        if action_type == "/GoTo":
            destination = action.get("/D")
        elif action_type == "/GoToR":
            file_spec = action.get("/F")
            remote_dest = action.get("/D")
            ok = bool(str(file_spec or "").strip()) and remote_dest is not None
            return (ok, None if ok else "remote destination is incomplete")
        else:
            return False, f"unsupported link action {action_type or '(missing /S)'}"
    if destination is None:
        return False, "annotation has neither /Dest nor a supported /A action"
    if isinstance(destination, pikepdf.Array) and len(destination) > 0:
        target = destination[0]
        target_index = page_lookup.get(_note_obj_key(target))
        return (target_index is not None,
                None if target_index is not None else "destination page object is not in this document")
    # Named destinations require the Catalog name tree. Do not silently assume they resolve.
    if isinstance(destination, (pikepdf.Name, pikepdf.String)):
        candidate = _link_resolve_named_destination(pdf, destination)
        if _is_pdf_dictionary(candidate) and candidate.get("/D") is not None:
            candidate = candidate.get("/D")
        if isinstance(candidate, pikepdf.Array) and len(candidate) > 0:
            target_index = page_lookup.get(_note_obj_key(candidate[0]))
            return (target_index is not None,
                    None if target_index is not None else "named destination page is not in this document")
    return False, "destination format could not be resolved safely"


def _link_toc_item_visual_position(item, page_index, doc, fitz_page):
    """Approximate a Reference child's first visual glyph position for order QA."""
    refs = []
    if _note_is_struct_elem(item):
        _note_collect_mcrs(item, _struct_effective_page(item), doc.index_of_key, refs)
    elif _is_mcid_int(item):
        refs.append((page_index, int(item)))
    elif _is_pdf_dictionary(item) and item.get("/MCID") is not None:
        pg = item.get("/Pg")
        pi = doc.index_of_key.get(_note_obj_key(pg)) if pg is not None else page_index
        if pi is not None:
            refs.append((pi, int(item["/MCID"])))
    points = []
    for pi, mcid in refs:
        for char in doc.chars.get((pi, mcid), []):
            if _t1_visible(char):
                points.append((float(char.get("top", 0)), float(char.get("x0", 0))))
    if points:
        return min(points)
    # Annotation-only Link elements (which should normally fail the glyph audit) still get a useful key.
    if _note_is_struct_elem(item):
        for annot in _link_objr_objects(item.get("/K")):
            rect = annot.get("/Rect")
            if rect is not None:
                try:
                    r = pymupdf.Rect([float(v) for v in rect]) * fitz_page.transformation_matrix
                    return (float(r.y0), float(r.x0))
                except Exception:
                    pass
    return None


def _link_audit_toc_structure(pdf_path, glyph_index=None):
    """Reopen the saved PDF and validate visible TOC rows against MCIDs and structure ancestry.

    A freshly built post-save glyph index may be supplied so the TOC audit shares
    the same extraction as final text coverage and general accessibility checks.
    """
    result = {"passed": False, "pages_detected": 0, "rows_detected": 0,
              "rows_validated": 0, "rows_failed": [], "rows_passed_detail": [],
              "pages_validated": [], "pages_failed": [], "headings_failed": [],
              "unmarked_visible_glyphs": [], "link_annotation_failures": [], "errors": []}
    try:
        detected = _link_detect_toc_pages(pdf_path)
        result["pages_detected"] = len(detected)
        result["rows_detected"] = sum(len(v) for v in detected.values())
        if not detected:
            result["passed"] = True
            result["message"] = "No visual TOC pages detected."
            return result

        expected_levels_by_page = _link_toc_expected_levels_by_page(detected)
        with pikepdf.Pdf.open(pdf_path) as pdf:
            root = pdf.Root.get("/StructTreeRoot")
            if not _is_pdf_dictionary(root):
                result["errors"].append("StructTreeRoot missing after save.")
                return result
            parent_tree = _link_flatten_parent_tree(root.get("/ParentTree"))
            page_lookup = {_note_obj_key(page.obj): i for i, page in enumerate(pdf.pages)}
            doc = _T1Doc(pdf, pdf_path, glyph_index=glyph_index)
            with pymupdf.open(str(pdf_path)) as fitz_doc:
                for pi, entries in detected.items():
                    page = pdf.pages[pi]
                    page_annots = []
                    annots = page.obj.get("/Annots")
                    if isinstance(annots, pikepdf.Array):
                        for annot in annots:
                            if _is_pdf_dictionary(annot) and str(annot.get("/Subtype", "")) == "/Link":
                                page_annots.append(annot)
                    # A detected TOC title must itself be real tagged heading content.
                    heading_lines = _link_group_page_text_lines(fitz_doc[pi]) if pi - 1 not in detected else []
                    heading_line = next((line for line in heading_lines
                                         if line["y0"] <= fitz_doc[pi].rect.height * 0.36
                                         and _TOC_HEADING_RE.fullmatch(line["text"].strip(" :.-"))), None)
                    if heading_line is not None:
                        hrect = pymupdf.Rect(heading_line["x0"], heading_line["y0"], heading_line["x1"], heading_line["y1"])
                        hchars = [c for c in doc.page_chars.get(pi, [])
                                  if _t1_visible(c) and _link_toc_char_hits(c, hrect)]
                        hvalid = 0
                        for hchar in hchars:
                            try:
                                howner = doc.owner(pi, int(hchar["mcid"])) if hchar.get("mcid") is not None else None
                            except Exception:
                                howner = None
                            if _note_is_struct_elem(howner):
                                hroles = {doc.role(howner)} | doc.ancestor_roles(howner)
                                hidx, _hitem = _link_find_k_index(howner, int(hchar["mcid"]), doc.page_key[pi])
                                if hroles & _T1_HEADING_ROLES and hidx is not None:
                                    hvalid += 1
                        if not hchars or hvalid != len(hchars):
                            result["headings_failed"].append({"page": pi + 1,
                                                              "visible_glyphs": len(hchars),
                                                              "heading_glyphs": hvalid})
                    expected_levels = expected_levels_by_page.get(pi, _link_indent_levels(entries))
                    for row_no, (entry, expected_level) in enumerate(zip(entries, expected_levels), 1):
                        row_visible = [c for c in doc.page_chars.get(pi, [])
                                       if str(c.get("text", "")) and _link_toc_char_hits(c, entry["rect"])]
                        visible = [c for c in _link_toc_semantic_glyphs(row_visible) if _t1_visible(c)]
                        result["leader_glyphs_excluded"] = result.get("leader_glyphs_excluded", 0) + (len(row_visible) - len(_link_toc_semantic_glyphs(row_visible)))
                        valid = 0
                        row_reference_elems = {}
                        row_mcid_owners = {}
                        row_owner_paths = []
                        row_link_details = []
                        for char in visible:
                            mcid = char.get("mcid")
                            if mcid is None:
                                result["unmarked_visible_glyphs"].append({"page": pi + 1, "row": row_no,
                                                                           "char": str(char.get("text", ""))[:12]})
                                continue
                            try:
                                owner = doc.owner(pi, int(mcid))
                            except Exception:
                                owner = None
                            if not _note_is_struct_elem(owner):
                                continue
                            path = _link_toc_owner_path(doc, owner)
                            k_index, _k_item = _link_find_k_index(owner, int(mcid), doc.page_key[pi])
                            ref_index = path.index("Reference") if "Reference" in path else -1
                            semantic_chain_ok = (ref_index >= 0 and path[ref_index + 1:ref_index + 3] == ["TOCI", "TOC"])
                            if semantic_chain_ok and k_index is not None:
                                valid += 1
                                row_mcid_owners[int(mcid)] = owner
                                row_owner_paths.append((char, path, owner))
                                node = owner
                                for _ in range(128):
                                    if not _note_is_struct_elem(node):
                                        break
                                    if doc.role(node) == "Reference":
                                        row_reference_elems[_note_obj_key(node)] = node
                                        break
                                    node = node.get("/P")
                        # Validate every link annotation intersecting this row has ParentTree + OBJR + TOC ancestry.
                        link_failures = []
                        row_links = []
                        for annot in page_annots:
                            rect = annot.get("/Rect")
                            if rect is None:
                                continue
                            fitz_link = None
                            try:
                                # PDF rectangle coordinates are bottom-origin; use PyMuPDF's matching link record instead.
                                xref = int(tuple(getattr(annot, "objgen", (0, 0)))[0] or 0)
                                fitz_link = next((l for l in fitz_doc[pi].get_links() if int(l.get("xref", 0) or 0) == xref), None)
                                if fitz_link is not None:
                                    link_rect = pymupdf.Rect(fitz_link["from"])
                                else:
                                    pdf_rect = pymupdf.Rect([float(v) for v in rect])
                                    link_rect = pdf_rect * fitz_doc[pi].transformation_matrix
                                if not _link_rect_intersects(entry["rect"], link_rect):
                                    continue
                                row_links.append((annot, xref, fitz_link))
                            except Exception:
                                continue
                        for annot, xref, resolved in row_links:
                            if resolved is None:
                                result["link_annotation_failures"].append({"page": pi + 1, "row": row_no,
                                                                            "xref": xref, "reason": "Link annotation could not be resolved by the PDF link parser."})
                                link_failures.append({"xref": xref, "reason": "Link destination could not be resolved."})
                            key = annot.get("/StructParent")
                            elem = None
                            try:
                                elem = parent_tree.get(int(key)) if key is not None else None
                            except Exception:
                                elem = None
                            if not _note_is_struct_elem(elem) or str(elem.get("/S", "")) != "/Link":
                                link_failures.append({"xref": xref, "reason": "Missing ParentTree Link element."})
                                continue
                            roles = {str(elem.get("/S", "")).lstrip("/")}
                            node = elem.get("/P")
                            for _ in range(128):
                                if not _note_is_struct_elem(node):
                                    break
                                roles.add(str(node.get("/S", "")).lstrip("/"))
                                node = node.get("/P")
                            link_path = _link_toc_owner_path(doc, elem)
                            if link_path[:4] != ["Link", "Reference", "TOCI", "TOC"]:
                                link_failures.append({"xref": xref, "reason": "Link is not nested as Link > Reference > TOCI > TOC."})
                            has_objr = _link_elem_contains_annotation(elem, annot)
                            if not has_objr:
                                link_failures.append({"xref": xref, "reason": "Link element has no matching OBJR."})
                            link_rect_for_text = pymupdf.Rect(resolved["from"]) if resolved is not None else None
                            link_refs = []
                            _note_collect_mcrs(elem, _struct_effective_page(elem), doc.index_of_key, link_refs)
                            link_text_glyphs = [c for ref_pi, ref_mcid in link_refs
                                                if ref_pi == pi
                                                for c in doc.chars.get((ref_pi, ref_mcid), [])
                                                if _t1_visible(c) and link_rect_for_text is not None
                                                and _link_toc_char_hits(c, link_rect_for_text)]
                            if not link_text_glyphs:
                                link_failures.append({"xref": xref, "reason": "TOC Link structure element has no visible text MCID inside its annotation rectangle."})
                            destination_ok, destination_error = _link_audit_annotation_destination(pdf, annot, page_lookup)
                            row_link_details.append({"xref": xref, "struct_parent": int(key) if key is not None else None,
                                                      "link_structure_role": doc.role(elem),
                                                      "link_structure_path": link_path,
                                                      "has_matching_objr": has_objr,
                                                      "visible_link_text_glyphs": len(link_text_glyphs),
                                                      "destination_valid": bool(destination_ok),
                                                      "destination_error": destination_error})
                            if not destination_ok:
                                link_failures.append({"xref": xref, "reason": f"Invalid TOC link destination: {destination_error}."})
                        for char, path, owner in row_owner_paths:
                            matching_link_elems = []
                            for annot, _xref, link in row_links:
                                if link is None or not _link_toc_char_hits(char, pymupdf.Rect(link.get("from"))):
                                    continue
                                struct_key = annot.get("/StructParent")
                                try:
                                    mapped_link = parent_tree.get(int(struct_key)) if struct_key is not None else None
                                except Exception:
                                    mapped_link = None
                                if _note_is_struct_elem(mapped_link):
                                    matching_link_elems.append(mapped_link)
                            matching_link_keys = {_note_obj_key(elem) for elem in matching_link_elems}
                            if len(matching_link_keys) > 1:
                                link_failures.append({"reason": "A visible glyph overlaps multiple Link annotations."})
                                break
                            if matching_link_keys:
                                owner_ok = (doc.role(owner) == "Link" and _note_obj_key(owner) in matching_link_keys)
                                expected_kind = "link"
                            else:
                                owner_ok = doc.role(owner) in {"Span", "Reference"}
                                expected_kind = "plain"
                            expected_depth = int(expected_level)
                            actual_depth = sum(1 for role in path if role == "TOC")
                            if (not owner_ok or path[1:4] != ["Reference", "TOCI", "TOC"]
                                    or actual_depth != expected_depth):
                                link_failures.append({
                                    "reason": f"TOC {expected_kind} glyph has an invalid owner or hierarchy: {path}; expected nested TOC depth {expected_depth}."
                                })
                                break
                        # The K children beneath Reference must follow the visual order of the row.
                        for reference in row_reference_elems.values():
                            positions = []
                            for child in _note_k_items(reference.get("/K")):
                                position = _link_toc_item_visual_position(child, pi, doc, fitz_doc[pi])
                                if position is not None:
                                    positions.append(position)
                            if positions != sorted(positions):
                                link_failures.append({"reason": "Reference child order does not match visual row order."})
                        if len(row_reference_elems) != 1:
                            link_failures.append({"reason": f"Visible row text is distributed across {len(row_reference_elems)} Reference elements; expected exactly one."})
                        row_passed = bool(visible) and valid == len(visible) and not link_failures
                        owner_details = []
                        for mcid, owner in sorted(row_mcid_owners.items()):
                            owner_details.append({"mcid": mcid, "role": doc.role(owner),
                                                  "ancestor_roles": doc.ancestor_roles(owner),
                                                  "owner_object_key": _note_obj_key(owner)})
                        row_detail = {"page": pi + 1, "row": row_no, "title": entry["title"],
                                      "printed_page": entry.get("printed_page"),
                                      "expected_hierarchy_level": expected_level,
                                      "visible_text_glyphs": len(visible), "valid_text_glyphs": valid,
                                      "mcids": sorted(row_mcid_owners), "mcid_owners": owner_details,
                                      "reference_structure_elements": [_note_obj_key(e) for e in row_reference_elems.values()],
                                      "link_annotations": row_link_details, "passed": row_passed,
                                      "issues": link_failures}
                        if row_passed:
                            result["rows_validated"] += 1
                            result["rows_passed_detail"].append(row_detail)
                        else:
                            if not visible and not any("No visible glyphs" in str(x) for x in link_failures):
                                link_failures.append({"reason": "No visible semantic glyphs found for this TOC row."})
                            result["rows_failed"].append(row_detail)
        failed_pages = {int(item.get("page", 0)) for item in result["rows_failed"]}
        failed_pages.update(int(item.get("page", 0)) for item in result["headings_failed"])
        failed_pages.update(int(item.get("page", 0)) for item in result["unmarked_visible_glyphs"])
        failed_pages.update(int(item.get("page", 0)) for item in result["link_annotation_failures"])
        passed_counts = {}
        for item in result["rows_passed_detail"]:
            passed_counts[item["page"]] = passed_counts.get(item["page"], 0) + 1
        for page_no, entries in ((pi + 1, rows) for pi, rows in detected.items()):
            if passed_counts.get(page_no, 0) == len(entries) and page_no not in failed_pages:
                result["pages_validated"].append(page_no)
            else:
                result["pages_failed"].append(page_no)
        result["passed"] = (result["rows_validated"] == result["rows_detected"]
                            and not result["rows_failed"] and not result["headings_failed"]
                            and not result["unmarked_visible_glyphs"]
                            and not result["link_annotation_failures"] and not result["errors"])
    except Exception as exc:
        result["errors"].append(f"{type(exc).__name__}: {exc}")
    return result


def _t1_run_stage(pdf_path, reports_dir, name, worker, counters, glyph_index=None):
    pdf_path = Path(pdf_path).resolve()
    report = {"pdf": str(pdf_path), "stage": name, "status": "started", "pdf_modified": False,
              "warnings": [], "review": [], "pages_modified": []}
    report.update({k: 0 for k in counters})
    # These figure diagnostics are page lists, not numeric counters. Keeping
    # them as integers makes setdefault(..., []).append(...) fail mid-stage and
    # rolls back otherwise valid Figure work.
    for key in (
        "vector_figure_pages_skipped_table_structure",
        "vector_figure_pages_skipped_visual_table",
        "vector_figure_candidates_skipped_existing_figure_or_image",
    ):
        if key in report:
            report[key] = []
    temp = pdf_path.with_name(f"{pdf_path.stem}_t1_{name}_tmp.pdf")
    try:
        with _stage_clock(f"tier1:{name}", page_count=(glyph_index.page_count if glyph_index else None)) as timing:
            with pikepdf.Pdf.open(pdf_path) as pdf:
                doc = _T1Doc(pdf, pdf_path, glyph_index=glyph_index)
                doc.reports_dir = Path(reports_dir)
                if not doc.ok:
                    report["status"] = "skipped_no_structure_tree"
                elif worker(doc, report):
                    _check_stage_deadline()
                    doc.finish()
                    report["empty_elements_pruned"] = _prune_empty_struct_elems(doc.root)
                    _rebuild_unique_id_tree(pdf, doc.root)
                    _check_stage_deadline()
                    pdf.save(temp)
                    _check_stage_deadline()
                    report["pdf_modified"] = True
                report["pages_modified"] = [p + 1 for p in sorted(doc.changed_pages)]
            if temp.exists():
                _replace_file_with_retry(temp, pdf_path)
            if report["status"] == "started":
                report["status"] = "completed"
            timing["outcome"] = report["status"]
    except StageTimeLimitExceeded as exc:
        temp.unlink(missing_ok=True)
        report["status"] = "timed_out"
        report["error"] = str(exc)
        report["rolled_back"] = True
    except Exception as exc:
        temp.unlink(missing_ok=True)
        report["status"] = "failed"
        report["error"] = f"{type(exc).__name__}: {exc}"
        report["traceback"] = traceback.format_exc(limit=8)
    path = Path(reports_dir) / f"{pdf_path.stem}_tier1_{name}_report.json"
    report["report_json"] = str(path)
    path.write_text(json.dumps(report, indent=2, default=str), encoding="utf-8")
    return report


# =============================================================================
# A. RUNNING HEADERS / FOOTERS
# =============================================================================
def _t1_norm_running(text):
    """Normalize case/punctuation but preserve numbers to avoid swallowing variable body data."""
    t = str(text or "").casefold()
    t = re.sub(r"[^\w]+", " ", t, flags=re.UNICODE)
    return re.sub(r"\s+", " ", t).strip()


_T1_ROMAN_RE = re.compile(r"^(?=[ivxlc]+$)c{0,3}(xc|xl|l?x{0,3})(ix|iv|v?i{0,3})$", re.I)


def _t1_is_page_number(text):
    """Page-number syntax candidate: "12", "Page 3 of 9", "- 4 -", "iv"."""
    t = text.strip()
    if not _T1_PAGE_NUM_RE.fullmatch(t):
        return False
    core = re.sub(r"(?i)^page\s*|\s*(?:of|/)\s*\d+$|[-\u2013\u2014\s]", "", t)
    return core.isdigit() or bool(_T1_ROMAN_RE.match(core))


def _t1_parse_standalone_page_number(text):
    """Return an integer for a bare Arabic/Roman page label; reject 'Page n of m'."""
    t = str(text or "").strip().strip("-\u2013\u2014 ").casefold()
    if re.fullmatch(r"\d{1,4}", t):
        value = int(t)
        return value if value > 0 else None
    if not _T1_ROMAN_RE.fullmatch(t):
        return None
    values = {"i": 1, "v": 5, "x": 10, "l": 50, "c": 100, "d": 500, "m": 1000}
    total, previous = 0, 0
    for char in reversed(t):
        value = values[char]
        total += -value if value < previous else value
        previous = max(previous, value)
    return total if total > 0 else None


def _t1_seed_sequential_page_numbers(candidates, tolerance):
    """Artifact bare page numbers only after a same-zone, same-baseline sequence is proven."""
    seeded = 0
    by_zone = defaultdict(list)
    for item in candidates:
        by_zone[item["zone"]].append(item)
    for _zone, items in by_zone.items():
        for cluster in _t1_running_position_clusters(items, tolerance):
            ordered = sorted(cluster, key=lambda x: (int(x["page"]), int(x["value"])))
            for start in ordered:
                run = [start]
                current = start
                while True:
                    next_page = int(current["page"]) + 1
                    options = [item for item in ordered
                               if int(item["page"]) == next_page
                               and int(item["value"]) == int(current["value"]) + 1]
                    if not options:
                        break
                    nxt = min(options, key=lambda x: abs(float(x["center"]) - float(current["center"])))
                    if abs(float(nxt["center"]) - float(current["center"])) > tolerance:
                        break
                    run.append(nxt)
                    current = nxt
                if len(run) >= 3:
                    for item in run:
                        segment = item["segment"]
                        if not segment.get("seed"):
                            segment["seed"] = True
                            segment.setdefault("reasons", []).append("sequential page-number pattern")
                            seeded += 1
    return seeded


def _t1_running_required_pages(page_count):
    """Adaptive repeat threshold: global majority, but allow short repeated sections."""
    share = float(_t1_opt("RUNNING_MIN_PAGE_SHARE", 0.5))
    minimum = int(_t1_opt("RUNNING_MIN_OCCURRENCES", 3))
    majority_need = max(2, math.ceil(max(1, page_count) * share))
    local_need = max(2, minimum, math.ceil(max(1, page_count) * 0.06))
    return max(2, min(majority_need, local_need))


def _t1_running_position_clusters(items, tolerance):
    """Cluster occurrences by vertical position; each item has page + center."""
    clusters = []
    for item in sorted(items, key=lambda x: float(x["center"])):
        if not clusters:
            clusters.append([item])
            continue
        centers = [float(x["center"]) for x in clusters[-1]]
        median_center = statistics.median(centers)
        if abs(float(item["center"]) - median_center) <= tolerance:
            clusters[-1].append(item)
        else:
            clusters.append([item])
    return clusters


def _t1_is_long_repeated_prose(text):
    """Long sentence-like repeated text may be meaningful legal/body content."""
    value = re.sub(r"\s+", " ", str(text or "")).strip()
    words = re.findall(r"\b[\w'-]+\b", value)
    return len(value) >= 100 and len(words) >= 14 and bool(re.search(r"[.!?;:]\s*$", value))


def _t1_seed_repeated_segments(occurrences, required_pages, tolerance):
    """Seed only repeated segment objects, never their surrounding visual lines."""
    repeated_clusters = 0
    for _key, items in occurrences.items():
        for cluster in _t1_running_position_clusters(items, tolerance):
            if len({int(item["page"]) for item in cluster}) < required_pages:
                continue
            repeated_clusters += 1
            representative = cluster[0]["segment"].get("text", "")
            if _t1_is_long_repeated_prose(representative):
                for item in cluster:
                    segment = item["segment"]
                    segment["review_only"] = True
                    reasons = segment.setdefault("reasons", [])
                    if "long repeated prose preserved for review" not in reasons:
                        reasons.append("long repeated prose preserved for review")
                continue
            for item in cluster:
                segment = item["segment"]
                segment["seed"] = True
                reasons = segment.setdefault("reasons", [])
                if "repeated positioned text" not in reasons:
                    reasons.append("repeated positioned text")
    return repeated_clusters


def _t1_image_artifact_decision(image_hash, known_alt, area, aspect, repeated_page_count,
                                auto_size_heuristics=False, auto_repeated_images=False,
                                area_threshold=0.004, thin_aspect_threshold=15):
    """Return (artifact_reason, review_reason); visual heuristics are conservative by default."""
    if known_alt == "":
        return "explicitly listed as decorative", None
    if known_alt:
        return None, None
    candidate = None
    if float(area) < float(area_threshold):
        candidate = "small image candidate"
    elif float(aspect) >= float(thin_aspect_threshold):
        candidate = "thin rule/bar candidate"
    elif int(repeated_page_count) >= 3:
        candidate = "repeated image candidate"
    if candidate == "repeated image candidate" and auto_repeated_images:
        return candidate + " (explicit repeated-image opt-in)", candidate
    if candidate in ("small image candidate", "thin rule/bar candidate") and auto_size_heuristics:
        return candidate + " (heuristic opt-in)", candidate
    return None, candidate


def _t1_running_worker(doc, report):
    """Artifact repeated visual header/footer lines, not isolated text fragments.

    A repeated segment may seed its complete visual line, restoring the behavior
    that recognized headers with variable sheet/page labels in earlier releases.
    Safety remains MCID-based: a mixed MCID, semantic body/table content, or a
    line spanning multiple edge zones is never artifacted.
    """
    band_t = float(_t1_opt("RUNNING_BAND_TOP", 0.12))
    band_b = float(_t1_opt("RUNNING_BAND_BOTTOM", 0.12))
    tolerance = float(_t1_opt("RUNNING_POSITION_TOLERANCE", 42.0))
    patterns = [re.compile(p, re.I) for p in _t1_opt("RUNNING_TEXT_PATTERNS", ())]
    required_pages = _t1_running_required_pages(doc.n)

    lines_by_page = {}
    occurrences = defaultdict(list)
    page_number_candidates = []
    repeated_clusters = 0
    seeded_line_count = 0

    for pi in range(doc.n):
        _check_stage_deadline()
        _pw, ph = doc.size[pi]
        page_lines = _t1_group_lines(doc.page_chars[pi])
        for line in page_lines:
            zone = ("Header" if line["top"] <= ph * band_t else
                    "Footer" if line["bottom"] >= ph * (1 - band_b) else None)
            line["zone"] = zone
            line["seed"] = False
            line["reasons"] = []
            line["segments"] = []
            if not zone:
                continue
            segments = _t1_segments(line) or [{"chars": line["chars"], "text": line["text"]}]
            for segment in segments:
                raw_text = str(segment.get("text", "")).strip()
                signature = _t1_norm_running(raw_text)
                if not signature:
                    continue
                center = (float(line["top"]) + float(line["bottom"])) / 2
                segment["seed"] = False
                segment["reasons"] = []
                segment["zone"] = zone
                line["segments"].append(segment)
                occurrences[(zone, signature)].append(
                    {"page": pi, "center": center, "line": line, "segment": segment})
                if any(pattern.search(raw_text) for pattern in patterns):
                    line["seed"] = True
                    line["reasons"].append("explicit pagination metadata")
                if re.fullmatch(r"(?i)page\s*\d{1,4}(?:\s*(?:of|/)\s*\d{1,4})?", raw_text):
                    line["seed"] = True
                    line["reasons"].append("explicit page label")
                else:
                    page_value = _t1_parse_standalone_page_number(raw_text)
                    if page_value is not None:
                        page_number_candidates.append({"page": pi, "center": center, "zone": zone,
                                                       "value": page_value, "segment": segment,
                                                       "line": line})
        lines_by_page[pi] = page_lines

    # A repeat in one segment promotes its containing visual line. This catches
    # company names repeated beside changing sheet numbers or revision labels.
    for (_zone, _signature), items in occurrences.items():
        for cluster in _t1_running_position_clusters(items, tolerance):
            if len({int(item["page"]) for item in cluster}) < required_pages:
                continue
            repeated_clusters += 1
            representative = str(cluster[0]["segment"].get("text", ""))
            if _t1_is_long_repeated_prose(representative):
                for item in cluster:
                    item["segment"].setdefault("reasons", []).append("long repeated prose preserved for review")
                    item["segment"]["review_only"] = True
                continue
            for item in cluster:
                line = item["line"]
                line["seed"] = True
                if "repeated positioned text" not in line["reasons"]:
                    line["reasons"].append("repeated positioned text")

    sequential_page_numbers = _t1_seed_sequential_page_numbers(page_number_candidates, tolerance)
    # A proven sequential page number seeds its entire running line as well.
    for items in page_number_candidates:
        if items["segment"].get("seed"):
            items["line"]["seed"] = True
            if "sequential page-number pattern" not in items["line"]["reasons"]:
                items["line"]["reasons"].append("sequential page-number pattern")

    artifact_chars_by_page, zone_by_char_by_page = {}, {}
    for pi, page_lines in lines_by_page.items():
        seeded_lines = [line for line in page_lines if line.get("seed")]
        artifact_chars_by_page[pi] = {id(char) for line in seeded_lines for char in line["chars"]}
        zone_by_char_by_page[pi] = {id(char): line["zone"] for line in seeded_lines for char in line["chars"]}
        seeded_line_count += len(seeded_lines)
        for line in page_lines:
            for segment in line.get("segments", []):
                if segment.get("review_only"):
                    report["review"].append(
                        f"page {pi + 1}: long repeated sentence-like text was preserved as tagged content; verify whether it is running matter")

    changed = False
    protected_semantic_roles = {
        "Link", "Annot", "Form", "Note", "TOC", "TOCI", "Reference",
        "Table", "TR", "TH", "TD", "L", "LI", "Lbl", "LBody",
        "Figure", "Caption", "Formula", "Code",
    }
    for pi, page_lines in lines_by_page.items():
        art = artifact_chars_by_page[pi]
        mcids = sorted({int(char["mcid"]) for line in page_lines if line.get("seed")
                        for char in line["chars"] if char.get("mcid") is not None})
        for mcid in mcids:
            visible = [char for char in doc.chars.get((pi, mcid), []) if _t1_visible(char)]
            if not visible:
                continue
            # If an MCID contains anything outside the seeded visual lines, leave
            # it tagged; do not sacrifice body text to clean a repeated header.
            if not all(id(char) in art for char in visible):
                report["review"].append(
                    f"page {pi + 1}: MCID {mcid} mixes header/footer and non-running text; left tagged")
                continue
            owner = doc.owner(pi, mcid)
            if _note_is_struct_elem(owner) and (
                doc.role(owner) in protected_semantic_roles
                or doc.role(owner) in _T1_HEADING_ROLES
                or bool(doc.ancestor_roles(owner) & protected_semantic_roles)
            ):
                continue
            char_zones = {zone_by_char_by_page[pi].get(id(char)) for char in visible}
            if None in char_zones or len(char_zones) != 1:
                report["review"].append(
                    f"page {pi + 1}: MCID {mcid} spans multiple header/footer lines or zones; left tagged")
                continue
            zone = next(iter(char_zones))
            if doc.to_artifact(pi, mcid, zone):
                report["header_footer_mcids_artifacted"] += 1
                changed = True

    report["header_footer_lines_detected"] = seeded_line_count
    report["header_footer_segments_detected"] = sum(
        len(line.get("segments", [])) for page_lines in lines_by_page.values()
        for line in page_lines if line.get("seed"))
    report["header_footer_repeated_signatures"] = repeated_clusters
    report["sequential_page_number_segments_detected"] = sequential_page_numbers
    report["running_header_footer_min_repeat_pages"] = required_pages
    report["running_header_footer_position_tolerance"] = tolerance
    report["running_header_match_mode"] = "repeat-segment-promotes-visual-line"
    return changed


def artifact_running_headers_footers(pdf_path, reports_dir, glyph_index=None):
    return _t1_run_stage(
        pdf_path, reports_dir, "running_artifacts", _t1_running_worker,
        ["header_footer_mcids_artifacted", "header_footer_lines_detected", "header_footer_repeated_signatures"],
        glyph_index=glyph_index,
    )

# =============================================================================
# B. FIGURES: invisible OCR text, decorative images, captions, BBox, alt from caption
# =============================================================================
def _t1_group_caption(doc, fig, pi, report):
    """Div > [Caption(label + title), Figure, P(source)] for adjacent caption siblings."""
    parent = fig.get("/P")
    if not _note_is_struct_elem(parent):
        return None
    if doc.role(parent) == "Div" and any(doc.role(k) == "Caption" for k in _tbl_struct_children(parent)):
        return None
    kids = _tbl_struct_children(parent)
    keys = [_note_obj_key(k) for k in kids]
    try:
        idx = keys.index(_note_obj_key(fig))
    except ValueError:
        return None
    textual = _T1_HEADING_ROLES | {"P", "Span", "Caption"}

    def info_at(i):
        if 0 <= i < len(kids) and doc.role(kids[i]) in textual:
            info = doc.elem_info(kids[i])
            if info and info["page"] == pi:
                return info
        return None

    cap, position = [], "above"
    i1 = info_at(idx - 1)
    if i1 and _T1_CAPTION_RE.match(i1["text"]):
        cap = [kids[idx - 1]]
    elif i1 and len(i1["text"].split()) <= 25:
        i2 = info_at(idx - 2)
        if i2 and _T1_CAPTION_RE.match(i2["text"]):
            cap = [kids[idx - 2], kids[idx - 1]]
    if not cap:
        i3 = info_at(idx + 1)
        if i3 and _T1_CAPTION_RE.match(i3["text"]):
            cap, position = [kids[idx + 1]], "below"
    src_index = idx + (2 if position == "below" else 1)
    i4 = info_at(src_index)
    src = [kids[src_index]] if i4 and _T1_SOURCE_RE.match(i4["text"]) else []
    if not cap and not src:
        return None

    members = (cap if position == "above" else []) + [fig] + (cap if position == "below" else []) + src
    member_keys = {_note_obj_key(m) for m in members}
    items = _note_k_items(parent.get("/K"))
    pos = next(i for i, it in enumerate(items) if _note_obj_key(it) in member_keys)
    div = doc.make("Div", parent, pi)
    caption = doc.make("Caption", div, pi) if cap else None
    cap_keys = {_note_obj_key(c) for c in cap}
    caption_added = False
    for m in members:
        if _note_obj_key(m) in cap_keys:
            if doc.role(m) in _T1_HEADING_ROLES:
                m["/S"] = pikepdf.Name("/P")
            _link_append_k(caption, m)
            if not caption_added:
                _link_append_k(div, caption)
                caption_added = True
        else:
            _link_append_k(div, m)
    items = [it for it in items if _note_obj_key(it) not in member_keys]
    items.insert(pos, div)
    parent["/K"] = pikepdf.Array(items)
    report["captions_grouped"] += 1
    texts = [doc.elem_info(c)["text"] for c in cap if doc.elem_info(c)]
    return " ".join(texts) or None


def _t1_find_vector_drawing_clusters(page, min_paths=None, min_area=None, gap_pt=None):
    """Find dense vector-drawing groups that are large enough to be a chart/diagram/infographic.

    This is a candidate detector, not a generic 'many paths means Figure' rule. The caller
    excludes only candidates overlapping existing Table/Figure/image geometry, so mixed pages
    may still contain independent vector charts or diagrams.
    """
    min_paths = int(min_paths if min_paths is not None else _t1_opt("VECTOR_FIGURE_MIN_PATHS", 12))
    min_area = float(min_area if min_area is not None else _t1_opt("VECTOR_FIGURE_MIN_AREA", 0.025))
    gap_pt = float(gap_pt if gap_pt is not None else _t1_opt("VECTOR_FIGURE_CLUSTER_GAP", 12.0))
    try:
        drawings = page.get_drawings()
    except Exception:
        return []
    rects = []
    for index, item in enumerate(drawings):
        try:
            rect = pymupdf.Rect(item.get("rect"))
            if rect.is_empty or rect.is_infinite or (rect.width < 0.25 and rect.height < 0.25):
                continue
            # Ignore the running header/footer bands. Those are not illustrations.
            if rect.y1 < 0.10 * page.rect.height or rect.y0 > 0.90 * page.rect.height:
                continue
            rects.append((index, rect))
        except Exception:
            continue
    if len(rects) < min_paths:
        return []

    parents = list(range(len(rects)))
    def find(x):
        while parents[x] != x:
            parents[x] = parents[parents[x]]
            x = parents[x]
        return x
    def union(a, b):
        a, b = find(a), find(b)
        if a != b:
            parents[b] = a
    for i, (_idx, a) in enumerate(rects):
        _check_stage_deadline()
        for j in range(i + 1, len(rects)):
            b = rects[j][1]
            dx = max(0.0, max(a.x0 - b.x1, b.x0 - a.x1))
            dy = max(0.0, max(a.y0 - b.y1, b.y0 - a.y1))
            if math.hypot(dx, dy) <= gap_pt:
                union(i, j)

    groups = defaultdict(list)
    for i, item in enumerate(rects):
        groups[find(i)].append(item)
    candidates = []
    page_area = max(1.0, float(page.rect.width) * float(page.rect.height))
    for items in groups.values():
        if len(items) < min_paths:
            continue
        bbox = pymupdf.Rect()
        for _idx, rect in items:
            bbox |= rect
        area_share = float(bbox.get_area()) / page_area
        if area_share < min_area or bbox.width < 35 or bbox.height < 30:
            continue
        candidates.append({"bbox": bbox, "path_count": len(items), "area_share": area_share,
                           "drawing_indexes": [idx for idx, _rect in items]})
    return sorted(candidates, key=lambda x: (x["area_share"], x["path_count"]), reverse=True)


def _t1_visual_table_regions(pdf_path, report=None):
    """Find high-confidence visual tables using cell text density and geometry.

    The density filter is intentional: pdfplumber may call charts and diagrams
    tables when they contain many vector lines. A candidate is accepted only
    when it has a regular multi-row/multi-column grid and substantial populated
    cell text. This is used to prevent vector artwork false positives, not to
    create/repair table tags.
    """
    regions = defaultdict(list)
    try:
        with pdfplumber.open(str(pdf_path)) as pdf:
            for pi, page in enumerate(pdf.pages):
                try:
                    tables = page.find_tables()
                except Exception:
                    continue
                for table_index, table in enumerate(tables, 1):
                    try:
                        rows = table.extract() or []
                        row_count = len(rows)
                        col_count = max((len(row or []) for row in rows), default=0)
                        total_cells = sum(len(row or []) for row in rows)
                        nonempty_cells = sum(
                            1 for row in rows for cell in (row or [])
                            if re.sub(r"\s+", "", str(cell or ""))
                        )
                        bbox = tuple(float(v) for v in table.bbox)
                        if len(bbox) != 4:
                            continue
                        x0, top, x1, bottom = bbox
                        area_share = max(0.0, (x1 - x0) * (bottom - top)) / max(1.0, float(page.width) * float(page.height))
                        density = nonempty_cells / max(1, total_cells)
                        if (row_count < 4 or col_count < 3 or nonempty_cells < 10
                                or density < 0.18 or area_share < 0.02):
                            continue
                        regions[pi].append({
                            "bbox": pymupdf.Rect(x0, top, x1, bottom),
                            "rows": row_count, "columns": col_count,
                            "populated_cells": nonempty_cells,
                            "cell_density": density, "area_share": area_share,
                            "table_index": table_index,
                        })
                    except Exception as exc:
                        if report is not None:
                            report.setdefault("review", []).append(
                                f"page {pi + 1}: visual table exclusion check skipped: {type(exc).__name__}: {exc}")
    except Exception as exc:
        if report is not None:
            report.setdefault("review", []).append(
                f"Visual table exclusion scan unavailable: {type(exc).__name__}: {exc}")
    return regions


def _t1_bbox_overlap_ratio(a, b):
    """Intersection area divided by the first (candidate) rectangle area."""
    try:
        a, b = pymupdf.Rect(a), pymupdf.Rect(b)
        inter = a & b
        if inter.is_empty:
            return 0.0
        return float(inter.get_area()) / max(1.0, float(a.get_area()))
    except Exception:
        return 0.0


def _t1_existing_figure_regions(doc, pi):
    """Best-effort page-space BBoxes for Figure tags already present in the tree."""
    output = []
    page_height = float(doc.size[pi][1]) if pi in doc.size else 0.0
    for elem, _parent in doc.walk():
        if doc.role(elem) != "Figure":
            continue
        page_ref = _struct_effective_page(elem)
        elem_pi = doc.index_of_key.get(_note_obj_key(page_ref)) if page_ref is not None else None
        if elem_pi != pi:
            continue
        attrs = elem.get("/A")
        attr_items = [attrs] if _is_pdf_dictionary(attrs) else list(attrs) if isinstance(attrs, pikepdf.Array) else []
        bbox = next((a.get("/BBox") for a in attr_items if _is_pdf_dictionary(a) and a.get("/BBox") is not None), None)
        if bbox is not None and len(bbox) == 4:
            try:
                x0, y0, x1, y1 = [float(v) for v in bbox]
                output.append(pymupdf.Rect(x0, page_height - y1, x1, page_height - y0))
                continue
            except Exception:
                pass
        info = doc.elem_info(elem)
        if info and info.get("page") == pi:
            try:
                output.append(pymupdf.Rect(float(info.get("x0", 0)), float(info.get("top", 0)),
                                           float(info.get("x1", 0)), float(info.get("bottom", 0))))
            except Exception:
                pass
    return output


def _t1_existing_table_regions(doc, pi):
    """Best-effort page-space BBoxes for Table tags already present in the tree.

    A page can contain both a real table and an independent vector chart. Keep
    the table's exclusion local to its geometry instead of suppressing every
    vector candidate on that page.
    """
    output = []
    page_height = float(doc.size[pi][1]) if pi in doc.size else 0.0
    for elem, _parent in doc.walk():
        if doc.role(elem) != "Table":
            continue
        page_ref = _struct_effective_page(elem)
        elem_pi = doc.index_of_key.get(_note_obj_key(page_ref)) if page_ref is not None else None
        refs = []
        _note_collect_mcrs(elem.get("/K"), page_ref, doc.index_of_key, refs)
        if elem_pi != pi and not any(page_index == pi for page_index, _mcid in refs):
            continue
        attrs = elem.get("/A")
        attr_items = [attrs] if _is_pdf_dictionary(attrs) else list(attrs) if isinstance(attrs, pikepdf.Array) else []
        bbox = next((a.get("/BBox") for a in attr_items
                     if _is_pdf_dictionary(a) and a.get("/BBox") is not None), None)
        if bbox is not None and len(bbox) == 4:
            try:
                x0, y0, x1, y1 = [float(v) for v in bbox]
                output.append(pymupdf.Rect(x0, page_height - y1, x1, page_height - y0))
                continue
            except Exception:
                pass
        info = doc.elem_info(elem)
        if info and info.get("page") == pi:
            try:
                output.append(pymupdf.Rect(float(info.get("x0", 0)), float(info.get("top", 0)),
                                           float(info.get("x1", 0)), float(info.get("bottom", 0))))
            except Exception:
                pass
    return output


def _t1_page_has_table_structure(doc, pi):
    for elem, _parent in doc.walk():
        if doc.role(elem) != "Table":
            continue
        refs = []
        _note_collect_mcrs(elem.get("/K"), _struct_effective_page(elem), doc.index_of_key, refs)
        if any(page_index == pi for page_index, _mcid in refs):
            return True
        page_ref = elem.get("/Pg")
        if page_ref is not None and doc.index_of_key.get(_note_obj_key(page_ref)) == pi:
            return True
    return False


def _t1_vector_artifact_spans_for_region(doc, pi, region):
    """Return simple Artifact spans whose vector path paint falls inside a candidate region."""
    code = doc.stream(pi)
    page_obj = doc.pdf.pages[pi].obj
    mb = [float(v) for v in page_obj.get("/MediaBox", [0, 0, 612, 792])]
    # This helper compares PDF user-space paths with PyMuPDF's displayed page
    # coordinates. Avoid guessing when CropBox/Rotate/UserUnit changes that map;
    # the caller will record a review finding instead of mis-tagging artwork.
    crop = [float(v) for v in page_obj.get("/CropBox", page_obj.get("/MediaBox", [0, 0, 612, 792]))]
    rotate = int(page_obj.get("/Rotate", 0) or 0) % 360
    user_unit = float(page_obj.get("/UserUnit", 1) or 1)
    if rotate or user_unit != 1.0 or len(mb) != 4 or len(crop) != 4 or any(
            abs(a - b) > 0.01 for a, b in zip(mb, crop)):
        return []
    path_paint_ops = {"S", "s", "f", "F", "f*", "B", "B*", "b", "b*"}
    qstack = []
    ctm = (1, 0, 0, 1, 0, 0)
    points = []
    marked_stack, records = [], []

    def add_point(x, y):
        a, b, c, d, e, f = ctm
        points.append((a * float(x) + c * float(y) + e, b * float(x) + d * float(y) + f))

    def current_artifact():
        return next((rec for rec in reversed(marked_stack) if rec["tag"] == "/Artifact"), None)

    for instruction_index, instruction in enumerate(code):
        if (instruction_index & 255) == 0:
            _check_stage_deadline()
        operands, operator = _instruction_parts(instruction)
        if operands is None:
            active = current_artifact()
            if active:
                active["has_non_path_paint"] = True
            continue
        name = str(operator)
        if name in ("BMC", "BDC"):
            tag = str(operands[0]) if operands else ""
            props = _bdc_properties(operands, _page_resources(doc.pdf.pages[pi])) if name == "BDC" else None
            if marked_stack:
                for ancestor in marked_stack:
                    ancestor["nested_marked_content"] = True
                    ancestor.setdefault("nested_tags", []).append(tag)
                    # Inlined placed-PDF wrappers can carry only descriptive
                    # metadata while all painted content remains vector paths.
                    # Preserve them, but never absorb nested MCIDs or replacement
                    # text into a Figure by treating them as harmless wrappers.
                    if tag != "/PlacedPDF":
                        ancestor["nested_marked_content_unsafe"] = True
                    if props is not None and any(props.get(key) is not None
                                                 for key in ("/MCID", "/ActualText", "/Alt", "/Lang", "/E", "/T", "/ID")):
                        ancestor["nested_marked_content_unsafe"] = True
            own_properties_unsafe = bool(
                props is not None and any(props.get(key) is not None
                                          for key in ("/MCID", "/ActualText", "/Alt", "/Lang", "/E", "/T", "/ID"))
            )
            record = {"tag": tag, "start": instruction_index, "end": None,
                      "path_boxes": [], "all_path_boxes": [], "has_non_path_paint": False,
                      "own_properties_unsafe": own_properties_unsafe,
                      "nested_marked_content": False, "nested_tags": [],
                      "nested_marked_content_unsafe": False}
            marked_stack.append(record)
            if tag == "/Artifact":
                records.append(record)
            continue
        if name == "EMC":
            if marked_stack:
                marked_stack[-1]["end"] = instruction_index
                marked_stack.pop()
            continue
        if name == "q":
            qstack.append(ctm)
            continue
        if name == "Q":
            ctm = qstack.pop() if qstack else (1, 0, 0, 1, 0, 0)
            continue
        if name == "cm" and len(operands) == 6:
            try:
                ctm = _t1_mat_mul(tuple(float(v) for v in operands), ctm)
            except Exception:
                pass
            continue
        if name == "m" and len(operands) >= 2:
            add_point(operands[0], operands[1]); continue
        if name == "l" and len(operands) >= 2:
            add_point(operands[0], operands[1]); continue
        if name == "c" and len(operands) >= 6:
            for offset in (0, 2, 4): add_point(operands[offset], operands[offset + 1])
            continue
        if name == "v" and len(operands) >= 4:
            for offset in (0, 2): add_point(operands[offset], operands[offset + 1])
            continue
        if name == "y" and len(operands) >= 4:
            for offset in (0, 2): add_point(operands[offset], operands[offset + 1])
            continue
        if name == "re" and len(operands) >= 4:
            x, y, w, h = [float(v) for v in operands[:4]]
            for px, py in ((x, y), (x + w, y), (x, y + h), (x + w, y + h)):
                add_point(px, py)
            continue
        if name in path_paint_ops:
            active = current_artifact()
            if points and active is not None:
                xs = [p[0] for p in points]; ys = [p[1] for p in points]
                # PDF bottom-left coordinates -> PyMuPDF top-left coordinates.
                x0, x1 = min(xs) - mb[0], max(xs) - mb[0]
                top, bottom = mb[3] - max(ys), mb[3] - min(ys)
                box = pymupdf.Rect(x0, top, x1, bottom)
                active["all_path_boxes"].append(box)
                if box.intersects(region):
                    active["path_boxes"].append(box)
            points = []
            continue
        if name == "n":
            points = []
            continue
        if name in ("Tj", "TJ", "'", '"', "Do", "sh"):
            active = current_artifact()
            if active:
                active["has_non_path_paint"] = True

    selected = []
    for record in records:
        boxes = record["path_boxes"]
        nested_tags = record.get("nested_tags") or []
        nested_safe = bool(record.get("nested_marked_content")) and bool(nested_tags) \
            and all(tag == "/PlacedPDF" for tag in nested_tags) \
            and not record.get("nested_marked_content_unsafe")
        all_boxes = record.get("all_path_boxes") or []
        # An Artifact span is indivisible: do not convert it to a Figure merely
        # because one path intersects the candidate while another unrelated path
        # in the same span lies elsewhere on the page. Permit a 1.5 pt tolerance
        # for stroke bounds and imperfect PDF BBoxes.
        all_paths_fit = bool(all_boxes) and all(
            float(region.x0) - 1.5 <= float(box.x0)
            and float(region.y0) - 1.5 <= float(box.y0)
            and float(region.x1) + 1.5 >= float(box.x1)
            and float(region.y1) + 1.5 >= float(box.y1)
            for box in all_boxes
        )
        if (record["end"] is None or not boxes or not all_paths_fit
                or record.get("own_properties_unsafe")
                or (record["nested_marked_content"] and not nested_safe)
                or record["has_non_path_paint"]):
            continue
        selected.append(record)
    # Content stream instructions are rewritten in place, so use unique starts and stable order.
    unique = {int(r["start"]): r for r in selected}
    return [unique[k] for k in sorted(unique)]


def _t1_nearby_figure_description(doc, pi, figure_top, max_distance=180.0):
    """Find a nearby descriptive heading/caption for a Figure alt-text draft."""
    candidates = []
    for elem, _parent in doc.walk():
        info = doc.elem_info(elem)
        if not info or int(info.get("page", -1)) != int(pi):
            continue
        text = re.sub(r"\s+", " ", str(info.get("text", ""))).strip()
        if not 5 <= len(text) <= 180 or len(text.split()) > 24:
            continue
        if _T1_SOURCE_RE.match(text) or _T1_CAPTION_RE.match(text):
            continue
        if _T1_LIST_LABEL.match(text) or _T1_LEADER_RE.search(text):
            continue
        gap = float(figure_top) - float(info.get("bottom", info.get("top", figure_top)))
        if -6 <= gap <= max_distance:
            role = doc.role(elem)
            preference = 0 if role in _T1_HEADING_ROLES else 1
            candidates.append((preference, abs(gap), -len(text), text))
    if not candidates:
        return None
    candidates.sort()
    return candidates[0][3]


def _t1_tag_direct_vector_figures(doc, report, placements_by_page):
    """Turn untagged, artifacted vector-only drawings into Figure MCIDs.

    Real tables and regions already represented by Figures or raster/Form image
    tags are excluded by bounding-box overlap rather than by excluding an entire
    page. This permits mixed pages to contain both raster images and independent
    vector charts without creating duplicate Figures.
    """
    if not _t1_opt("DETECT_VECTOR_FIGURES", True):
        return False
    try:
        visual_doc = pymupdf.open(str(doc.path))
    except Exception as exc:
        report.setdefault("review", []).append(f"Vector figure detection unavailable: {type(exc).__name__}: {exc}")
        return False
    changed = False
    visual_tables = _t1_visual_table_regions(doc.path, report)
    try:
        for pi, page in enumerate(visual_doc):
            _check_stage_deadline()
            clusters = _t1_find_vector_drawing_clusters(page)
            if not clusters:
                continue
            existing_regions = _t1_existing_figure_regions(doc, pi)
            existing_table_regions = _t1_existing_table_regions(doc, pi)
            for placement in placements_by_page.get(pi, []):
                try:
                    existing_regions.append(pymupdf.Rect(
                        float(placement.get("x0", 0)), float(placement.get("top", 0)),
                        float(placement.get("x1", 0)), float(placement.get("bottom", 0))))
                except Exception:
                    continue
            for candidate in clusters:
                region = candidate["bbox"]
                if any(_t1_bbox_overlap_ratio(region, t["bbox"]) >= 0.60 for t in visual_tables.get(pi, [])):
                    report.setdefault("vector_figure_pages_skipped_visual_table", []).append(pi + 1)
                    continue
                if any(_t1_bbox_overlap_ratio(region, other) >= 0.60 for other in existing_table_regions):
                    report.setdefault("vector_figure_pages_skipped_table_structure", []).append(pi + 1)
                    continue
                if any(_t1_bbox_overlap_ratio(region, other) >= 0.35 for other in existing_regions):
                    report.setdefault("vector_figure_candidates_skipped_existing_figure_or_image", []).append(pi + 1)
                    continue
                spans = _t1_vector_artifact_spans_for_region(doc, pi, region)
                if not spans:
                    report.setdefault("review", []).append(
                        f"page {pi + 1}: vector artwork candidate ({candidate['path_count']} paths) detected, "
                        "but no simple Artifact spans could be safely converted to Figure content")
                    continue
                parent = doc.document_struct_elem()
                figure = doc.make("Figure", parent, pi)
                doc.insert_child_in_reading_order(parent, figure, pi, float(region.y0))
                page_height = float(page.rect.height)
                pdf_bbox = [float(region.x0), page_height - float(region.y1),
                            float(region.x1), page_height - float(region.y0)]
                _t1_attr(figure, "/Layout")["/BBox"] = pikepdf.Array([round(v, 2) for v in pdf_bbox])
                code = doc.stream(pi)
                for span in spans:
                    start = int(span["start"])
                    mcid = doc.new_mcid(pi, figure)
                    doc.append_mcid(figure, pi, mcid)
                    code[start] = _t1_op("BDC", pikepdf.Name("/Figure"), pikepdf.Dictionary(MCID=int(mcid)))
                description = _t1_nearby_figure_description(doc, pi, float(region.y0))
                if description and _t1_opt("AUTO_GENERATE_IMAGE_ALT_TEXT", False):
                    figure["/Alt"] = pikepdf.String(description.rstrip(" .") + ".")
                    report["alt_texts_drafted"] += 1
                    report.setdefault("review", []).append(
                        f"page {pi + 1}: vector Figure alt drafted from nearby heading; review against the graphic")
                else:
                    report["figures_needing_alt"] += 1
                    report.setdefault("review", []).append(
                        f"page {pi + 1}: vector Figure has no nearby descriptive caption; manual alt text required")
                report["vector_figures_created"] += 1
                report["vector_figure_artifact_spans_tagged"] += len(spans)
                report["vector_figure_paths_detected"] += int(candidate["path_count"])
                report.setdefault("vector_figure_pages", []).append(pi + 1)
                existing_regions.append(region)
                doc._idx.pop(pi, None)
                doc.dirty.add(pi)
                doc.changed_pages.add(pi)
                doc.tree_dirty = True
                changed = True
    finally:
        visual_doc.close()
    return changed


def _t1_tag_first_page_header_graphics(doc, report):
    """Tag first-page direct image XObjects and text-free graphic Form invocations."""
    if not _t1_opt("TAG_FIRST_PAGE_HEADER_GRAPHICS", True) or doc.n == 0:
        return False
    pi = 0
    code = doc.stream(pi)
    resources = _page_resources(doc.pdf.pages[pi])
    existing_placements = doc.image_placements(pi)
    placement_by_instruction = {int(item["instruction_index"]): item for item in existing_placements
                                if item.get("instruction_index") is not None}
    to_wrap = []
    for index, instruction in enumerate(list(code)):
        operands, operator = _instruction_parts(instruction)
        if operands is None or str(operator) != "Do" or not operands:
            continue
        name = operands[0]
        xobject = _resource_lookup(resources, "/XObject", name)
        if not _is_pdf_dictionary(xobject):
            continue
        subtype = str(xobject.get("/Subtype", ""))
        placement = placement_by_instruction.get(index)
        if placement:
            # Let the normal Figure stage safely reclassify image-only Artifact spans.
            if placement.get("inside_artifact"):
                continue
            current_owners = []
            for active_mcid in placement.get("mcid_stack") or []:
                owner = doc.owner(pi, int(active_mcid))
                if _note_is_struct_elem(owner) and doc.role(owner) == "Figure":
                    current_owners.append(owner)
            if current_owners or placement.get("form_figure_owners"):
                continue
            # The special first-page pass is for header artwork, not photographs or
            # body illustrations farther down the cover page.
            if float(placement.get("top", 0.0)) > float(doc.size[pi][1]) * 0.30:
                continue
        if subtype == "/Image":
            to_wrap.append((index, name, "image"))
            continue
        if subtype != "/Form":
            continue
        try:
            form_ops = pikepdf.parse_content_stream(xobject)
        except Exception:
            continue
        # A Form containing live text is not wrapped wholesale: doing so can hide
        # a real page heading or other selectable header copy inside a Figure.
        has_text = any(
            str(_instruction_parts(item)[1]) in {"Tj", "TJ", "'", '"'}
            for item in form_ops if _instruction_parts(item)[0] is not None
        )
        form_resources = _get_form_resources(xobject)
        has_structure = _has_mcid_or_structure_association(xobject, form_resources, form_ops)
        has_nested_marking = any(
            _instruction_parts(item)[0] is not None
            and str(_instruction_parts(item)[1]) in {"BMC", "BDC", "EMC", "DP"}
            for item in form_ops
        )
        if has_text or has_structure or has_nested_marking:
            report.setdefault("first_page_header_graphics_review", []).append({
                "xobject": str(name),
                "reason": "Form contains text, marked content, or a structure association; "
                          "not wrapped wholesale. Inline safely first or review/tag its inner content."
            })
            continue
        to_wrap.append((index, name, "text-free-form"))

    vector_changed = False
    # Many first-page logos are outlined vector paths, not Image/Form XObjects.
    # Detect compact clusters in the header band separately from general vector
    # figures: the general detector intentionally ignores the running-header area
    # and its larger area threshold suppresses small logos. Do not wrap a region
    # already owned by an existing Figure.
    try:
        with pymupdf.open(str(doc.path)) as _header_visual_doc:
            _header_page = _header_visual_doc[pi]
            _header_drawings = _header_page.get_drawings()
            _header_rects = []
            _header_height = float(_header_page.rect.height)
            _header_width = float(_header_page.rect.width)
            for _drawing_index, _drawing in enumerate(_header_drawings):
                try:
                    _rect = pymupdf.Rect(_drawing.get("rect"))
                    if _rect.is_empty or _rect.is_infinite:
                        continue
                    # Restrict this special pass to the true top-page logo band.
                    if _rect.y0 > 0.15 * _header_height or _rect.y1 > 0.17 * _header_height:
                        continue
                    # Ignore horizontal rules and hairlines; they are not logo artwork.
                    if min(_rect.width, _rect.height) < 0.8 and max(_rect.width, _rect.height) > 12.0:
                        continue
                    if _rect.width < 0.5 or _rect.height < 0.5:
                        continue
                    _header_rects.append((_drawing_index, _rect))
                except Exception:
                    continue
            _parents = list(range(len(_header_rects)))
            def _header_find(_value):
                while _parents[_value] != _value:
                    _parents[_value] = _parents[_parents[_value]]
                    _value = _parents[_value]
                return _value
            def _header_union(_left, _right):
                _left, _right = _header_find(_left), _header_find(_right)
                if _left != _right:
                    _parents[_right] = _left
            for _i, (_idx, _a) in enumerate(_header_rects):
                for _j in range(_i + 1, len(_header_rects)):
                    _b = _header_rects[_j][1]
                    _dx = max(0.0, max(_a.x0 - _b.x1, _b.x0 - _a.x1))
                    _dy = max(0.0, max(_a.y0 - _b.y1, _b.y0 - _a.y1))
                    if math.hypot(_dx, _dy) <= 20.0:
                        _header_union(_i, _j)
            _groups = defaultdict(list)
            for _i, _item in enumerate(_header_rects):
                _groups[_header_find(_i)].append(_item)
            _existing_header_regions = _t1_existing_figure_regions(doc, pi)
            _used_artifact_starts = set()
            for _items in _groups.values():
                if len(_items) < 4:
                    continue
                _region = pymupdf.Rect()
                for _drawing_index, _rect in _items:
                    _region |= _rect
                _area_share = float(_region.get_area()) / max(1.0, _header_width * _header_height)
                if (_region.width < 30.0 or _region.height < 10.0 or _area_share < 0.004):
                    continue
                if any(_t1_bbox_overlap_ratio(_region, _existing) >= 0.45
                       for _existing in _existing_header_regions):
                    continue
                _spans = _t1_vector_artifact_spans_for_region(doc, pi, _region)
                _spans = [item for item in _spans if int(item.get("start", -1)) not in _used_artifact_starts]
                if not _spans:
                    report.setdefault("first_page_header_graphics_review", []).append({
                        "bbox": [round(float(v), 2) for v in _region],
                        "path_count": len(_items),
                        "reason": "Vector logo candidate detected but no standalone Artifact span could be safely converted to Figure.",
                    })
                    continue
                # Place the additional logo next to an existing first-page Figure
                # when possible, preserving the source's document section parent.
                _parent = None
                for _candidate, _candidate_parent in doc.walk():
                    if doc.role(_candidate) != "Figure" or _candidate_parent is None:
                        continue
                    _page_ref = _struct_effective_page(_candidate)
                    if _page_ref is not None and doc.index_of_key.get(_note_obj_key(_page_ref)) == pi:
                        _parent = _candidate_parent
                        break
                if not _note_is_struct_elem(_parent):
                    _parent = doc.document_struct_elem()
                _figure = doc.make("Figure", _parent, pi)
                doc.insert_child_in_reading_order(_parent, _figure, pi, float(_region.y0) + 0.1)
                _pdf_bbox = [float(_region.x0), _header_height - float(_region.y1),
                             float(_region.x1), _header_height - float(_region.y0)]
                _t1_attr(_figure, "/Layout")["/BBox"] = pikepdf.Array([round(v, 2) for v in _pdf_bbox])
                for _span in _spans:
                    _start = int(_span["start"])
                    _used_artifact_starts.add(_start)
                    _mcid = doc.new_mcid(pi, _figure)
                    doc.append_mcid(_figure, pi, _mcid)
                    code[_start] = _t1_op("BDC", pikepdf.Name("/Figure"),
                                          pikepdf.Dictionary(MCID=int(_mcid)))
                vector_changed = True
                report["first_page_header_figures_created"] = report.get("first_page_header_figures_created", 0) + 1
                report["first_page_header_vector_artifacts_tagged"] = report.get(
                    "first_page_header_vector_artifacts_tagged", 0) + len(_spans)
                report.setdefault("first_page_header_graphics", []).append({
                    "kind": "vector-logo", "bbox": [round(float(v), 2) for v in _region],
                    "path_count": len(_items), "artifact_spans": len(_spans),
                })
                _existing_header_regions.append(_region)
                doc._idx.pop(pi, None)
                doc.dirty.add(pi)
                doc.changed_pages.add(pi)
                doc.tree_dirty = True
    except Exception as _exc:
        report.setdefault("first_page_header_graphics_review", []).append({
            "reason": f"First-page vector-logo scan failed: {type(_exc).__name__}: {_exc}"
        })

    # Replace from right to left so inserting BDC/EMC around one Do cannot shift
    # the original instruction indexes of later candidates.
    for index, name, kind in reversed(to_wrap):
        placement = placement_by_instruction.get(index)
        parent = (doc.image_structure_parent(pi, placement) if placement
                  else doc.document_struct_elem())
        figure = doc.make("Figure", parent, pi)
        doc.insert_child_in_reading_order(parent, figure, pi,
                                          float(placement.get("top", 0.0)) if placement else 0.0)
        mcid = doc.new_mcid(pi, figure)
        doc.append_mcid(figure, pi, mcid)
        props = pikepdf.Dictionary(MCID=int(mcid))
        instruction = code[index]
        code[index:index + 1] = [
            _t1_op("BDC", pikepdf.Name("/Figure"), props),
            instruction,
            _t1_op("EMC"),
        ]
        report["first_page_header_figures_created"] = report.get("first_page_header_figures_created", 0) + 1
        report.setdefault("first_page_header_graphics", []).append({
            "xobject": str(name), "kind": kind, "instruction_index": int(index),
        })
        doc._idx.pop(pi, None)
        doc.dirty.add(pi)
        doc.changed_pages.add(pi)
        doc.tree_dirty = True
    # The Tier-1 stage saves only when its worker returns True. A vector-only
    # header fix mutates the page and ParentTree without adding any XObject to
    # to_wrap, so returning only bool(to_wrap) silently discarded those edits.
    return bool(to_wrap) or vector_changed


def _t1_figures_worker(doc, report):
    changed = False
    if _t1_tag_first_page_header_graphics(doc, report):
        changed = True
    placements = {}
    for pi in range(doc.n):
        _check_stage_deadline()
        placements[pi] = doc.image_placements(pi)

    # 1. Invisible OCR/text layers over images are ambiguous. They may be the only
    # accessible text for a scanned page, so preserve them by default and report them.
    for pi in range(doc.n):
        _check_stage_deadline()
        inv = doc.invisible_mcids(pi)
        if not inv or not placements[pi]:
            continue
        for mcid in sorted(inv):
            chars = [c for c in doc.chars.get((pi, mcid), []) if _t1_visible(c)]
            inside = sum(1 for c in chars if any(_t1_center_in(c, b) for b in placements[pi]))
            if chars and inside >= 0.6 * len(chars):
                if _t1_opt("ARTIFACT_INVISIBLE_TEXT_OVER_IMAGES", False):
                    # Explicit opt-in retains the legacy destructive behavior.
                    if doc.to_artifact(pi, mcid):
                        report["invisible_text_artifacted"] += 1
                        changed = True
                else:
                    report["review"].append(
                        f"page {pi + 1}: invisible text MCID {mcid} overlaps an image; preserved because it may be OCR/accessibility text")

    # 2. Figures.
    fig_pl, hash_pages = defaultdict(list), defaultdict(set)
    untagged_images = []
    form_owners_reviewed = set()
    for pi, pls in placements.items():
        for p in pls:
            if p["hash"]:
                hash_pages[p["hash"]].add(pi)
            stack_owners = []
            for active_mcid in reversed(list(p.get("mcid_stack") or [])):
                candidate_owner = doc.owner(pi, int(active_mcid))
                if (_note_is_struct_elem(candidate_owner) and doc.role(candidate_owner) == "Figure"
                        and all(_note_obj_key(candidate_owner) != _note_obj_key(x) for x in stack_owners)):
                    stack_owners.append(candidate_owner)
            form_owners = list(p.get("form_figure_owners") or [])
            owners = stack_owners or form_owners
            if owners:
                p["existing_figure_owner_count"] = len(owners)
                # A Form can contain multiple internally-owned Figures. Preserve
                # those structures and do not wrap the whole Form as one Figure.
                if p.get("image_kind") != "form_with_images" or stack_owners:
                    # A page-level Figure MCID around a Form invocation explicitly owns
                    # the composite invocation; its transformed Form BBox is the correct
                    # geometry for grouping text painted by that invocation.
                    p["fig"] = owners[0]
                    fig_pl[_note_obj_key(owners[0])].append(p)
                else:
                    report["form_figure_owners_preserved"] = report.get("form_figure_owners_preserved", 0) + len(owners)
                    # Inner Form Figures are not assigned a misleading page-level
                    # bbox/alt from the Form invocation. Still audit each existing
                    # owner so a missing alternative text value is not silently
                    # treated as a successful image-tagging result.
                    for form_owner in owners:
                        owner_key = _note_obj_key(form_owner)
                        if owner_key in form_owners_reviewed:
                            continue
                        form_owners_reviewed.add(owner_key)
                        if not str(form_owner.get("/Alt") or "").strip():
                            report["figures_needing_alt"] += 1
                            report.setdefault("review", []).append(
                                f"page {pi + 1}: existing Figure inside a Form has no /Alt; "
                                "review its inner image content and add a meaningful description.")
            form_unassociated = int(p.get("form_unassociated_image_count", 0) or 0)
            is_form = p.get("image_kind") == "form_with_images"
            if (is_form and form_unassociated > 0) or (not is_form and not owners):
                untagged_images.append((pi, p, doc.owner(pi, p["mcid"]) if p.get("mcid") is not None else None))

    known = _t1_opt("KNOWN_IMAGE_ALT_TEXT", {}) or {}
    rows, done = [], set()

    # Add real Figure structure elements for images whose paint operation does
    # not already belong to a Figure. Previously this stage only adjusted
    # pre-existing Figure tags, so untagged image Do/inline-image operations
    # were silently skipped and remained invisible in the Tags panel.
    # Images inside the same image-only Artifact span form one Figure. This
    # avoids creating multiple nested wrappers around one enclosing sequence.
    artifact_groups, standalone_images = defaultdict(list), []
    for pi, placement, existing_owner in untagged_images:
        if placement.get("inside_artifact"):
            records = [r for r in (placement.get("marked_content_stack") or [])
                       if r.get("tag") == "/Artifact" and r.get("end") is not None]
            if records:
                rec = min(records, key=lambda r: int(r["end"]) - int(r["start"]))
                artifact_groups[(pi, int(rec["start"]), int(rec["end"]))].append(placement)
            else:
                standalone_images.append((pi, placement, existing_owner))
        else:
            standalone_images.append((pi, placement, existing_owner))

    image_jobs = [(pi, placements_in_span, placements_in_span[0])
                  for (pi, _start, _end), placements_in_span in artifact_groups.items()]
    image_jobs.extend((pi, [placement], placement) for pi, placement, _owner in standalone_images)
    image_jobs.sort(key=lambda job: (job[0], max(int(x.get("instruction_index", -1)) for x in job[1])), reverse=True)

    for pi, placement_group, placement in image_jobs:
        known_alt = known.get(placement.get("hash")) if placement.get("hash") else None
        figure, reason = doc.tag_image_placement(pi, placement, known_alt)
        if figure is None:
            unresolved_count = sum(
                int(item.get("form_unassociated_image_count", 0) or item.get("form_image_count", 0) or 1)
                for item in placement_group
            )
            report["images_left_untagged"] += unresolved_count
            report["review"].append(
                f"page {pi + 1}: {unresolved_count} image paint(s) not automatically tagged: {reason}"
            )
            continue
        figure_mcid = int(placement.get("mcid"))
        for image_placement in placement_group:
            image_placement["fig"] = figure
            image_placement["mcid"] = figure_mcid
            image_placement["inside_artifact"] = False
            if image_placement is not placement:
                image_placement["mcid_stack"] = list(image_placement.get("mcid_stack") or []) + [figure_mcid]
            fig_pl[_note_obj_key(figure)].append(image_placement)
        report["figures_created_for_untagged_images"] += 1
        changed = True
    for pls in fig_pl.values():
        fig, keep = pls[0]["fig"], []
        for p in pls:
            pi = p["page"]
            if (pi, p["mcid"]) in done:
                continue
            pw, ph = doc.size[pi]
            w, h = p["x1"] - p["x0"], p["bottom"] - p["top"]
            area = (w * h) / (pw * ph) if pw * ph else 0
            aspect = max(w, h) / max(min(w, h), 0.01)
            kn = known.get(p["hash"])
            reason, heuristic_reason = _t1_image_artifact_decision(
                p["hash"], kn, area, aspect, len(hash_pages.get(p["hash"], ())),
                auto_size_heuristics=_t1_opt("AUTO_ARTIFACT_HEURISTIC_DECORATIVE_IMAGES", False),
                auto_repeated_images=_t1_opt("ARTIFACT_REPEATED_IMAGES", False),
                area_threshold=_t1_opt("DECORATIVE_IMAGE_MAX_AREA", 0.004),
            )
            if heuristic_reason:
                report["review"].append(
                    f"page {pi + 1}: {heuristic_reason}; "
                    + ("heuristic artifact opt-in enabled" if reason else
                       "kept as Figure because visual heuristics do not prove that it is decorative"))
            if reason and not doc.chars.get((pi, p["mcid"])) and doc.to_artifact(pi, p["mcid"]):
                done.add((pi, p["mcid"]))
                report["decorative_images_artifacted"] += 1
                changed = True
                rows.append([pi + 1, p["hash"], f"{area:.4f}", "artifact: " + reason, ""])
            else:
                keep.append(p)
        if not keep:
            continue
        pi = keep[0]["page"]
        same_page = [p for p in keep if p["page"] == pi]
        bbox = [min(p["pdf_bbox"][0] for p in same_page), min(p["pdf_bbox"][1] for p in same_page),
                max(p["pdf_bbox"][2] for p in same_page), max(p["pdf_bbox"][3] for p in same_page)]
        _t1_attr(fig, "/Layout")["/BBox"] = pikepdf.Array([round(v, 2) for v in bbox])
        report["figure_bboxes_added"] += 1
        changed = True

        caption = _t1_group_caption(doc, fig, pi, report) if _t1_opt("GROUP_FIGURE_CAPTIONS", True) else None
        nearby_description = _t1_nearby_figure_description(doc, pi, keep[0].get("top", 0.0))
        if nearby_description and (not caption or _T1_CAPTION_RE.match(caption.strip())):
            caption = nearby_description

        alt_now = str(fig.get("/Alt") or "").strip()
        known_alt = next((known[p["hash"]] for p in keep if known.get(p["hash"])), None)
        decision = "kept existing alt"
        if known_alt:
            fig["/Alt"] = pikepdf.String(known_alt)
            decision = "alt from KNOWN_IMAGE_ALT_TEXT"
        elif not alt_now or _T1_PLACEHOLDER_ALT.match(alt_now):
            if _t1_opt("AUTO_GENERATE_IMAGE_ALT_TEXT", False) and caption and _t1_opt("DRAFT_ALT_FROM_CAPTION", True):
                fig["/Alt"] = pikepdf.String(caption.rstrip(" .") + ".")
                report["alt_texts_drafted"] += 1
                decision = "alt drafted from caption - REVIEW"
                report["review"].append(f"page {pi + 1}: alt text drafted from caption, check it")
            else:
                report["figures_needing_alt"] += 1
                decision = "NEEDS ALT"
        image_hashes = ",".join(sorted({p["hash"] or "-" for p in keep}))
        rows.append([pi + 1, image_hashes, "", decision, str(fig.get("/Alt") or "")[:300]])

    if _t1_tag_direct_vector_figures(doc, report, placements):
        changed = True

    # A raster-image-only inventory misses vector Figures and existing Figure tags
    # that have no Image XObject placement. Produce one document-wide missing-alt
    # list from the final structure tree so every Figure needing human authoring is
    # visible, without generating or guessing any descriptions.
    missing_alt_figures = []
    for figure_elem, _figure_parent in doc.walk():
        if doc.role(figure_elem) != "Figure":
            continue
        current_alt = str(figure_elem.get("/Alt") or "").strip()
        if current_alt and not _T1_PLACEHOLDER_ALT.match(current_alt):
            continue
        figure_info = doc.elem_info(figure_elem)
        page_ref = _struct_effective_page(figure_elem)
        page_index = (int(figure_info["page"]) if figure_info and figure_info.get("page") is not None
                      else doc.index_of_key.get(_note_obj_key(page_ref)) if page_ref is not None else None)
        bbox_value = None
        figure_attrs = figure_elem.get("/A")
        figure_attrs = list(figure_attrs) if isinstance(figure_attrs, pikepdf.Array) else [figure_attrs]
        for figure_attr in figure_attrs:
            if _is_pdf_dictionary(figure_attr) and figure_attr.get("/BBox") is not None:
                bbox_value = [round(float(v), 2) for v in figure_attr.get("/BBox")]
                break
        missing_alt_figures.append({
            "page": page_index + 1 if page_index is not None else None,
            "structure_id": str(figure_elem.get("/ID") or ""),
            "bbox_pdf": bbox_value,
            "visible_text_context": str((figure_info or {}).get("text", ""))[:300],
            "alt_text": "",
        })
    report["figures_needing_alt"] = len(missing_alt_figures)
    report["figures_needing_alt_details"] = missing_alt_figures
    if missing_alt_figures:
        report.setdefault("review", []).append(
            f"{len(missing_alt_figures)} Figure structure element(s) have no meaningful /Alt; add descriptions manually."
        )
        if doc.reports_dir is not None:
            alt_review_path = doc.reports_dir / f"{doc.path.stem}_figure_alt_review.csv"
            with open(alt_review_path, "w", newline="", encoding="utf-8") as _alt_fh:
                _alt_writer = csv.DictWriter(
                    _alt_fh, fieldnames=["page", "structure_id", "bbox_pdf", "visible_text_context", "alt_text"]
                )
                _alt_writer.writeheader()
                _alt_writer.writerows(missing_alt_figures)
            report["figure_alt_review_csv"] = str(alt_review_path)

    if rows and doc.reports_dir is not None:
        path = doc.reports_dir / f"{doc.path.stem}_figure_review.csv"
        with open(path, "w", newline="", encoding="utf-8") as fh:
            writer = csv.writer(fh)
            writer.writerow(["page", "image_hash", "area_share", "decision", "alt_text"])
            writer.writerows(rows)
        report["figure_review_csv"] = str(path)
    return changed


def remediate_figures_and_captions(pdf_path, reports_dir, glyph_index=None):
    return _t1_run_stage(pdf_path, reports_dir, "figures", _t1_figures_worker,
                         ["invisible_text_artifacted", "decorative_images_artifacted", "figure_bboxes_added",
                          "captions_grouped", "alt_texts_drafted", "figures_needing_alt",
                          "figures_created_for_untagged_images", "images_left_untagged",
                          "vector_figures_created", "vector_figure_artifact_spans_tagged", "vector_figure_paths_detected",
                          "vector_figure_pages_skipped_table_structure", "vector_figure_pages_skipped_visual_table",
                          "vector_figure_candidates_skipped_existing_figure_or_image",
                          "form_figure_owners_preserved"],
                         glyph_index=glyph_index)


def group_figure_text_into_single_figure(pdf_path, reports_dir, glyph_index=None):
    """Fold text runs visibly contained in a graphic into its single Figure owner.

    Handles both paragraphs already nested below a Figure and standalone text blocks
    drawn within a Figure's page-space bounding box. It does not absorb captions,
    notes, links, table cells, or unrelated page text.
    """
    pdf_path, reports_dir = Path(pdf_path).resolve(), Path(reports_dir).resolve()
    report = {"pdf": str(pdf_path), "stage": "figure_text_grouping", "status": "started",
              "figures_checked": 0, "paragraphs_moved": 0, "heading_blocks_moved": 0,
              "mcids_moved": 0, "paragraphs_already_inside_figure": 0,
              "nested_semantic_children_preserved": 0,
              "partial_overlap_candidates": 0,
              "skipped_multi_page_blocks": 0, "pdf_modified": False,
              "pages_modified": [], "warnings": []}
    temp = pdf_path.with_name(pdf_path.stem + "_figure_text_tmp.pdf")
    text_roles = {"P", "H", "H1", "H2", "H3", "H4", "H5", "H6"}
    excluded_ancestors = {"Caption", "Link", "Reference", "Note", "Table", "TR", "TH", "TD",
                          "L", "LI", "Lbl", "LBody", "TOC", "TOCI", "Form", "Formula"}
    try:
        with pikepdf.Pdf.open(pdf_path) as pdf:
            doc = _T1Doc(pdf, pdf_path, glyph_index=glyph_index)
            if not doc.ok:
                report["status"] = "skipped_no_structure_tree"
            else:
                elements = list(doc.walk())
                figures = [elem for elem, _parent in elements if doc.role(elem) == "Figure"]
                candidates = [(elem, parent) for elem, parent in elements
                              if doc.role(elem) in text_roles and parent is not None]
                for figure in figures:
                    attrs = figure.get("/A")
                    attrs = list(attrs) if isinstance(attrs, pikepdf.Array) else [attrs]
                    bbox = next((a.get("/BBox") for a in attrs
                                 if _is_pdf_dictionary(a) and a.get("/BBox") is not None), None)
                    info = doc.elem_info(figure)
                    figure_page = doc.index_of_key.get(_note_obj_key(figure.get("/Pg")))
                    if bbox is None or len(bbox) != 4 or (info is None and figure_page is None):
                        continue
                    pi = int(info["page"] if info is not None else figure_page)
                    page_height = float(doc.size[pi][1])
                    fx0, fy0, fx1, fy1 = map(float, bbox)
                    ftop, fbottom = page_height - fy1, page_height - fy0
                    if fx1 <= fx0 or fbottom <= ftop:
                        continue
                    report["figures_checked"] += 1
                    figure_key = _note_obj_key(figure)
                    for elem, parent in candidates:
                        if elem is figure:
                            continue
                        einfo = doc.elem_info(elem)
                        if einfo is None:
                            continue
                        refs = [(int(p), int(m)) for p, m in (einfo.get("refs") or [])]
                        if not refs:
                            continue
                        if any(ref_page != pi for ref_page, _mcid in refs):
                            report["skipped_multi_page_blocks"] += 1
                            continue
                        ancestors = doc.ancestor_roles(elem)
                        node = elem.get("/P")
                        inside_this_figure = False
                        seen_parents = set()
                        while _note_is_struct_elem(node):
                            parent_key = _note_obj_key(node)
                            if parent_key in seen_parents:
                                break
                            seen_parents.add(parent_key)
                            if parent_key == figure_key:
                                inside_this_figure = True
                                break
                            node = node.get("/P")
                        def has_protected_descendant(parent_elem):
                            pending = list(_tbl_struct_children(parent_elem))
                            seen_desc = set()
                            protected = excluded_ancestors | {"Figure"}
                            while pending:
                                child = pending.pop()
                                child_key = _note_obj_key(child)
                                if child_key in seen_desc:
                                    continue
                                seen_desc.add(child_key)
                                if doc.role(child) in protected:
                                    return True
                                pending.extend(_tbl_struct_children(child))
                            return False
                        if has_protected_descendant(elem):
                            continue
                        if inside_this_figure:
                            # Already nested in this Figure: flatten the P/H wrapper so
                            # the Figure itself owns the graphic's visible text MCIDs.
                            contained = True
                            report["paragraphs_already_inside_figure"] += 1
                        else:
                            if ancestors & (excluded_ancestors | {"Figure"}):
                                continue
                            # Use the complete text bbox, not just the first line's x0.
                            lines = einfo.get("lines") or []
                            ex0 = min((float(line.get("x0", einfo.get("x0", 0))) for line in lines),
                                      default=float(einfo.get("x0", 0)))
                            ex1 = max((float(line.get("x1", line.get("x0", 0))) for line in lines),
                                      default=ex0)
                            etop = float(einfo.get("top", 0))
                            ebottom = float(einfo.get("bottom", 0))
                            # PDF glyph bounds can extend a little beyond a vector
                            # Figure's BBox. Use high text-area coverage plus a center
                            # check rather than requiring every glyph edge to fit.
                            figure_rect = pymupdf.Rect(fx0, ftop, fx1, fbottom)
                            text_rect = pymupdf.Rect(ex0, etop, ex1, ebottom)
                            text_area = max(0.01, float(text_rect.get_area()))
                            intersection = text_rect & figure_rect
                            coverage = float(intersection.get_area()) / text_area
                            center = pymupdf.Point((ex0 + ex1) / 2, (etop + ebottom) / 2)
                            center_inside = (fx0 - 2.0 <= center.x <= fx1 + 2.0
                                             and ftop - 2.0 <= center.y <= fbottom + 2.0)
                            contained = coverage >= 0.88 and center_inside
                            if not contained:
                                if coverage >= 0.35 and center_inside:
                                    report["partial_overlap_candidates"] += 1
                                    report["warnings"].append({
                                        "page": pi + 1, "role": doc.role(elem),
                                        "text": einfo.get("text", "")[:180],
                                        "figure_bbox": [round(fx0, 2), round(ftop, 2),
                                                        round(fx1, 2), round(fbottom, 2)],
                                        "text_bbox_coverage": round(coverage, 3),
                                        "reason": "Text overlaps a Figure but does not meet the safe 88% containment threshold; left unchanged for review."
                                    })
                                continue

                        # Reparent the block's direct content instead of blindly
                        # moving every descendant MCID into the Figure. The old
                        # approach orphaned nested Span/Em/Strong elements and
                        # discarded their /Lang, /ActualText, /Alt, /ID and other
                        # semantics when the P/H wrapper was detached.
                        direct_items = _note_k_items(elem.get("/K"))
                        effective_page = _struct_effective_page(elem)
                        transfer_plan = []
                        transfer_safe = bool(direct_items)
                        for direct_item in direct_items:
                            if _note_is_struct_elem(direct_item):
                                if _note_obj_key(direct_item.get("/P")) != _note_obj_key(elem):
                                    transfer_safe = False
                                    break
                                transfer_plan.append(("struct", direct_item, None, None))
                            elif _is_mcid_int(direct_item):
                                page_index = doc.index_of_key.get(_note_obj_key(effective_page))
                                if page_index is None:
                                    transfer_safe = False
                                    break
                                mcid = int(direct_item)
                                owner = doc.owner(page_index, mcid)
                                if not _note_is_struct_elem(owner) or _note_obj_key(owner) != _note_obj_key(elem):
                                    transfer_safe = False
                                    break
                                transfer_plan.append(("mcid", direct_item, page_index, mcid))
                            elif (_is_pdf_dictionary(direct_item)
                                  and direct_item.get("/MCID") is not None
                                  and direct_item.get("/Stm") is None):
                                page_ref = direct_item.get("/Pg") or effective_page
                                page_index = doc.index_of_key.get(_note_obj_key(page_ref))
                                mcid = int(direct_item.get("/MCID"))
                                owner = doc.owner(page_index, mcid) if page_index is not None else None
                                if not _note_is_struct_elem(owner) or _note_obj_key(owner) != _note_obj_key(elem):
                                    transfer_safe = False
                                    break
                                transfer_plan.append(("mcid", direct_item, page_index, mcid))
                            else:
                                # Form-XObject MCRs and unrecognized K objects need
                                # their own ParentTree-aware path; leave this block intact.
                                transfer_safe = False
                                break

                        if not transfer_safe or not transfer_plan:
                            report["warnings"].append({
                                "page": pi + 1, "role": doc.role(elem),
                                "reason": "Block content could not be safely reparented without losing its structure; original wrapper retained."
                            })
                            continue

                        structural_keys = {"/Type", "/S", "/P", "/K", "/Pg"}
                        extra_keys = [str(key) for key in elem.keys() if str(key) not in structural_keys]
                        content_parent = figure
                        if extra_keys:
                            span_dict = pikepdf.Dictionary(
                                Type=pikepdf.Name("/StructElem"), S=pikepdf.Name("/Span"),
                                P=figure, K=pikepdf.Array())
                            for key in extra_keys:
                                span_dict[key] = elem[key]
                            content_parent = pdf.make_indirect(span_dict)
                            _link_append_k(figure, content_parent)

                        moved = 0
                        preserved_children = 0
                        for kind, direct_item, page_index, mcid in transfer_plan:
                            if kind == "struct":
                                if not _link_detach_from_parent(direct_item):
                                    raise RuntimeError("could not detach nested semantic child from paragraph")
                                _link_append_k(content_parent, direct_item)
                                preserved_children += 1
                            else:
                                if not doc.move_mcid(page_index, mcid, content_parent):
                                    raise RuntimeError("could not move a direct paragraph MCID to its Figure owner")
                                moved += 1
                        if not _link_detach_from_parent(elem):
                            raise RuntimeError("could not detach the now-empty paragraph/heading wrapper")
                        if "/K" in elem:
                            del elem["/K"]
                        if doc.role(elem) in {"H", "H1", "H2", "H3", "H4", "H5", "H6"}:
                            report["heading_blocks_moved"] += 1
                        else:
                            report["paragraphs_moved"] += 1
                        report["mcids_moved"] += moved
                        report["nested_semantic_children_preserved"] += preserved_children
                        report.setdefault("_changed_pages", set()).add(pi)
                if report["mcids_moved"] or report["nested_semantic_children_preserved"]:
                    # Reparenting Span/Em/Strong descendants can change the tree
                    # even when every MCID remains owned by its original child.
                    pdf.save(temp)
                    _replace_file_with_retry(temp, pdf_path)
                    report["pdf_modified"] = True
                    report["pages_modified"] = [pi + 1 for pi in sorted(report.pop("_changed_pages", set()))]
                report["status"] = "completed"
    except Exception as exc:
        temp.unlink(missing_ok=True)
        report["status"] = "failed"
        report["error"] = f"{type(exc).__name__}: {exc}"
    report.pop("_changed_pages", None)
    reports_dir.mkdir(parents=True, exist_ok=True)
    path = reports_dir / (pdf_path.stem + "_figure_text_grouping.json")
    path.write_text(json.dumps(report, indent=2, default=str), encoding="utf-8")
    report["report_json"] = str(path)
    return report


# =============================================================================
# C. HEADINGS
# =============================================================================
_T1_NO_HEADING_ANCESTORS = {"Table", "TR", "TH", "TD", "L", "LI", "Lbl", "LBody", "TOC", "TOCI",
                            "Note", "Figure", "Caption", "Link", "Reference", "Form", "Formula"}


def _t1_heading_like(info, body):
    t = info["text"].strip()
    if not 2 <= len(t) <= 120 or len(t.split()) > 14:
        return False
    if len(info["lines"]) > (2 if info["size"] >= body * 1.3 else 1) or info["nseg"] > 1 or len(info["pages"]) > 1:
        return False
    if not re.search(r"[A-Za-z]{2}", t) or t[-1] in ",;:" or t[0] in "$(-\u2013\u2022*#0123456789":
        return False
    if t.endswith(".") and not re.search(r"\b(inc|co|corp|ltd|llc|no|jr|sr|st)\.$", t, re.I):
        return False
    if (_T1_LIST_LABEL.match(t) or _T1_CAPTION_RE.match(t) or _T1_SOURCE_RE.match(t)
            or _T1_LEADER_RE.search(t)):
        return False
    alnum = [ch for ch in t if ch.isalnum()]
    if alnum and sum(ch.isdigit() for ch in alnum) / len(alnum) > 0.25:
        return False
    return info["bold"] >= 0.9 or info["size"] >= body * 1.2


def _t1_should_merge_heading(doc, a, b):
    ea, eb = a["elem"], b["elem"]
    pa, pb = ea.get("/P"), eb.get("/P")
    if not (_note_is_struct_elem(pa) and _note_is_struct_elem(pb) and _note_obj_key(pa) == _note_obj_key(pb)):
        return False
    keys = [_note_obj_key(k) for k in _tbl_struct_children(pa)]
    try:
        if keys.index(_note_obj_key(eb)) != keys.index(_note_obj_key(ea)) + 1:
            return False
    except ValueError:
        return False
    for item in _note_k_items(eb.get("/K")):  # only plain MCIDs / child elements can move safely
        if not (_is_mcid_int(item) or _note_is_struct_elem(item) or
                (_is_pdf_dictionary(item) and item.get("/MCID") is not None and item.get("/Stm") is None)):
            return False
    ia, ib = a["info"], b["info"]
    if ia["page"] != ib["page"] or abs(ia["size"] - ib["size"]) > 0.75 or abs(ia["bold"] - ib["bold"]) > 0.5:
        return False
    if ia["text"].rstrip()[-1:] in ".!?":
        return False
    gap = ib["top"] - ia["bottom"]
    limit = (2.5 if _T1_LABEL_HEADING_RE.match(ia["text"].strip()) else 0.9) * ia["size"]
    return -2 <= gap <= limit


def _t1_merge_into(doc, a, b):
    page_b = _struct_effective_page(b)
    for item in _note_k_items(b.get("/K")):
        if _note_is_struct_elem(item):
            _link_append_k(a, item)
            continue
        if _is_mcid_int(item):
            pg, m = page_b, int(item)
        else:
            pg, m = item.get("/Pg") or page_b, int(item["/MCID"])
        pi = doc.index_of_key.get(_note_obj_key(pg))
        if pi is None or not doc.move_mcid(pi, m, a):
            raise RuntimeError("could not move heading content while merging")
    _link_detach_from_parent(b)


def _t1_wrap_parts(doc, kept, report):
    h1 = [it["elem"] for it in kept if it.get("level") == 1]
    if len(h1) < 2:
        return
    parent = h1[0].get("/P")
    if not _note_is_struct_elem(parent) or any(_note_obj_key(h.get("/P")) != _note_obj_key(parent) for h in h1):
        return
    items = _note_k_items(parent.get("/K"))
    keys = [_note_obj_key(it) for it in items]
    try:
        starts = [keys.index(_note_obj_key(h)) for h in h1]
    except ValueError:
        return
    if starts != sorted(starts) or any(not _note_is_struct_elem(it) for it in items[starts[0]:]):
        return
    new_items, bounds = items[:starts[0]], starts + [len(items)]
    for a, b in zip(bounds, bounds[1:]):
        pi = doc.index_of_key.get(_note_obj_key(_struct_effective_page(items[a])), 0)
        part = doc.make("Part", parent, pi)
        for it in items[a:b]:
            _link_append_k(part, it)
        new_items.append(part)
    parent["/K"] = pikepdf.Array(new_items)
    report["parts_created"] = len(h1)


def _t1_heading_worker(doc, report):
    mode = str(_t1_opt("HEADING_MODE", "keep")).lower()
    if mode not in {"keep", "repair", "rebuild"}:
        raise ValueError(f"Unsupported HEADING_MODE {mode!r}; use 'keep', 'repair', or 'rebuild'.")
    # The documented keep mode really means no heading-role/level repair.
    # The final document-wide normalizer still applies the independent single-H1 rule.
    if mode == "keep":
        report["heading_mode"] = "keep_no_heading_edits"
        return False
    changed = False
    toc_pages = set(_link_detect_toc_pages(doc.path))
    sizes = [float(c.get("size", 0) or 0) for chars in doc.chars.values() for c in chars if _t1_visible(c)]
    body = statistics.median(sizes) if sizes else 10.0
    items = []
    for elem, _parent in doc.walk():
        role = doc.role(elem)
        if role not in _T1_HEADING_ROLES and role != "P":
            continue
        if doc.ancestor_roles(elem) & _T1_NO_HEADING_ANCESTORS:
            continue
        info = doc.elem_info(elem)
        if info is None:
            continue
        # Number-only labels (1., 2), A., (a), i.) are list labels or layout
        # artifacts, not section headings. Demote only isolated markers; numbered
        # headings such as "1. Introduction" remain eligible as headings.
        if role in _T1_HEADING_ROLES and re.fullmatch(
                r"\s*(?:\d{1,3}[.)]?|[A-Z][.)]|\([a-z]\)|\([ivxlcdm]+\))\s*", info["text"]):
            elem["/S"] = pikepdf.Name("/P")
            report["number_only_heading_tags_demoted"] += 1
            changed = True
            continue
        if role == "P":
            if mode != "rebuild" or not _t1_opt("PROMOTE_STYLED_PARAGRAPHS_TO_HEADINGS", True) \
                    or info["page"] in toc_pages:
                continue
            if not _t1_heading_like(info, body):
                continue
            report["paragraphs_promoted"] += 1
        items.append({"elem": elem, "info": dict(info)})
    if not items:
        # Number-only heading demotions above are still real changes and must be saved.
        return changed

    merged = []
    for item in items:
        if merged and _t1_should_merge_heading(doc, merged[-1], item):
            _t1_merge_into(doc, merged[-1]["elem"], item["elem"])
            prev = merged[-1]["info"]
            prev["text"] = (prev["text"] + " " + item["info"]["text"]).strip()
            prev["bottom"] = item["info"]["bottom"]
            report["split_headings_merged"] += 1
        else:
            merged.append(item)

    kept = []
    for item in merged:
        text = item["info"]["text"]
        if _t1_opt("DEMOTE_CONTINUATION_HEADINGS", True) and _T1_CONT_RE.search(text):
            item["elem"]["/S"] = pikepdf.Name("/P")
            report["continuation_headings_demoted"] += 1
        elif len(text.split()) > 30:
            item["elem"]["/S"] = pikepdf.Name("/P")
            report["long_headings_demoted"] += 1
        else:
            kept.append(item)

    if _t1_opt("SINGLE_H1_DOCUMENT", True):
        h1_items = [item for item in kept if doc.role(item["elem"]) == "H1"]
        if h1_items:
            # The document title is the only H1. Exhibit/section headings are
            # still headings, but cannot create multiple document roots.
            for item in h1_items[1:]:
                item["elem"]["/S"] = pikepdf.Name("/H2")
                report["heading_levels_changed"] += 1
        elif kept:
            kept[0]["elem"]["/S"] = pikepdf.Name("/H1")
            report["heading_levels_changed"] += 1

    if mode == "repair":
        # Keep the tagger's levels; only close skipped levels (H1 -> H3 becomes H1 -> H2).
        previous = 0
        for it in kept:
            role = str(it["elem"].get("/S", "")).lstrip("/")
            if not re.fullmatch(r"H[1-6]", role):
                continue                      # plain <H> stays as tagged
            level = min(int(role[1]), previous + 1)
            if level != int(role[1]):
                it["elem"]["/S"] = pikepdf.Name(f"/H{level}")
                report["heading_levels_changed"] += 1
            previous = level
        return True

    styles = sorted({(round(it["info"]["size"] * 2) / 2, it["info"]["bold"] >= 0.5) for it in kept},
                    key=lambda s: (-s[0], -int(s[1])))
    clusters = []
    for s in styles:
        if clusters and abs(clusters[-1][-1][0] - s[0]) <= 0.75 and clusters[-1][-1][1] == s[1]:
            clusters[-1].append(s)
        else:
            clusters.append([s])
    rank = {s: i for i, cluster in enumerate(clusters) for s in cluster}
    previous = 0
    for it in kept:
        style = (round(it["info"]["size"] * 2) / 2, it["info"]["bold"] >= 0.5)
        level = min(rank[style] + 1, 6)
        level = 1 if previous == 0 else min(level, previous + 1)
        if str(it["elem"].get("/S", "")) != f"/H{level}":
            report["heading_levels_changed"] += 1
        it["elem"]["/S"] = pikepdf.Name(f"/H{level}")
        it["level"] = previous = level
    report["heading_style_clusters"] = len(clusters)
    if _t1_opt("WRAP_PARTS_AT_H1", True):
        _t1_wrap_parts(doc, kept, report)
    return True


def normalize_heading_structure(pdf_path, reports_dir, glyph_index=None):
    return _t1_run_stage(pdf_path, reports_dir, "headings", _t1_heading_worker,
                         ["paragraphs_promoted", "split_headings_merged", "continuation_headings_demoted",
                          "long_headings_demoted", "number_only_heading_tags_demoted",
                          "heading_levels_changed"], glyph_index=glyph_index)


# =============================================================================
# D. LISTS
# =============================================================================
_T1_LIST_PARENTS = {"Document", "DocumentFragment", "Part", "Art", "Sect", "Div", "BlockQuote",
                    "NonStruct", "Private", "Aside"}


def _t1_roman(s):
    vals, total, prev = {"i": 1, "v": 5, "x": 10, "l": 50, "c": 100}, 0, 0
    for ch in reversed(s.lower()):
        v = vals.get(ch, 0)
        total = total - v if v < prev else total + v
        prev = max(prev, v)
    return total


def _t1_label_kind(label):
    s = label.strip()
    if re.fullmatch(r"\d+[.)]", s):
        return "num" + s[-1], int(s[:-1])
    if re.fullmatch(r"\(\d+\)", s):
        return "(num)", int(s[1:-1])
    if re.fullmatch(r"\([a-z]\)", s):
        return "(a)", ord(s[1]) - 96
    if re.fullmatch(r"[a-z]\)", s):
        return "a)", ord(s[0]) - 96
    if re.fullmatch(r"[A-Z]\.", s):
        return "A.", ord(s[0]) - 64
    if re.fullmatch(r"\([ivxlc]+\)", s):
        return "(i)", _t1_roman(s[1:-1])
    if re.fullmatch(r"[ivxlc]+\.", s):
        return "i.", _t1_roman(s[:-1])
    return "bullet", None


def _t1_list_info(doc, elem):
    if doc.role(elem) != "P":
        return None
    info = doc.elem_info(elem)
    if info is None:
        return None
    info = dict(info)
    m = _T1_LIST_LABEL.match(info["lines"][0]["text"])
    info["label"] = m.group("lbl") if m else None
    return info


def _t1_plan_list(cands):
    xs = sorted(info["x0"] for _, info in cands if info["label"])
    centers = []
    for x in xs:
        if centers and x - centers[-1][-1] <= 6:
            centers[-1].append(x)
        else:
            centers.append([x])
    centers = [sum(c) / len(c) for c in centers]

    def level_of(x):
        return min(range(len(centers)), key=lambda k: abs(centers[k] - x))

    stack, plan = [], []
    for elem, info in cands:
        if info["label"]:
            kind, ordinal = _t1_label_kind(info["label"])
            level = level_of(info["x0"])
            while stack and stack[-1]["level"] > level:
                stack.pop()
            if stack and stack[-1]["level"] == level:
                top = stack[-1]
                if top["kind"] != kind:
                    break
                if ordinal is not None and top["last"] is not None and ordinal != top["last"] + 1:
                    break
                top["last"] = ordinal
            else:
                if stack and ordinal not in (None, 1):
                    break
                stack.append({"level": level, "kind": kind, "last": ordinal, "x": info["x0"]})
            plan.append(("item", elem, info, len(stack) - 1))
        else:
            depth = next((k for k in range(len(stack) - 1, -1, -1) if stack[k]["x"] + 6 <= info["x0"]), None)
            if depth is None:
                break
            del stack[depth + 1:]
            plan.append(("cont", elem, info, depth))
    if sum(1 for p in plan if p[0] == "item" and p[3] == 0) < 2:
        return []
    return plan


def _t1_make_label(doc, li, elem):
    items = _note_k_items(elem.get("/K"))
    if not items or _note_is_struct_elem(items[0]):
        return False
    direct = []
    _note_collect_direct_mcrs(elem.get("/K"), _struct_effective_page(elem), doc.index_of_key, direct)
    if not direct:
        return False
    pi, mcid = direct[0]
    glyphs = doc.chars.get((pi, mcid), [])
    text = "".join((str(c.get("text", ""))[:1] or "\ufffd") for c in glyphs)
    m = _T1_LIST_LABEL.match(text)
    if not m:
        return False
    n = m.end("lbl")
    lbl = doc.make("Lbl", li, pi)
    ok = doc.move_mcid(pi, mcid, lbl) if not text[n:].strip() else doc.apply_split(pi, mcid, [(0, n, lbl)])
    if ok:
        _link_append_k(li, lbl)
    return ok


def _t1_build_list(doc, parent, plan, report):
    items = _note_k_items(parent.get("/K"))
    keys = {_note_obj_key(p[1]) for p in plan}
    first_key = _note_obj_key(plan[0][1])
    pos = next(i for i, it in enumerate(items) if _note_obj_key(it) == first_key)
    root_list = doc.make("L", parent, plan[0][2]["page"])
    stack = []
    for kind, elem, info, depth in plan:
        pi = info["page"]
        if kind == "item":
            del stack[depth + 1:]
            if depth == len(stack):
                if depth == 0:
                    lst = root_list
                else:
                    host = stack[depth - 1]["lbody"]
                    lst = doc.make("L", host, pi)
                    _link_append_k(host, lst)
                stack.append({"L": lst, "lbody": None})
            entry = stack[depth]
            li = doc.make("LI", entry["L"], pi)
            _link_append_k(entry["L"], li)
            if _t1_make_label(doc, li, elem):
                report["labels_split_into_lbl"] += 1
            else:
                report["labels_left_in_body"] += 1
            lbody = doc.make("LBody", li, pi)
            _link_append_k(li, lbody)
            _link_append_k(lbody, elem)
            entry["lbody"] = lbody
            report["list_items"] += 1
        else:
            del stack[depth + 1:]
            _link_append_k(stack[depth]["lbody"], elem)
            report["continuation_paragraphs"] += 1
    remaining = [it for it in items if _note_obj_key(it) not in keys]
    remaining.insert(pos, root_list)
    parent["/K"] = pikepdf.Array(remaining)


def _t1_lists_worker(doc, report):
    changed = False
    for parent, _ in doc.walk():
        if doc.role(parent) not in _T1_LIST_PARENTS:
            continue
        kids = _tbl_struct_children(parent)
        i = 0
        while i < len(kids):
            info = _t1_list_info(doc, kids[i])
            if info is None or not info["label"]:
                i += 1
                continue
            cands, min_x, j = [(kids[i], info)], info["x0"], i + 1
            while j < len(kids):
                nxt = _t1_list_info(doc, kids[j])
                if nxt is None:
                    break
                if nxt["label"]:
                    min_x = min(min_x, nxt["x0"])
                elif nxt["x0"] < min_x + 6:
                    break
                cands.append((kids[j], nxt))
                j += 1
            plan = _t1_plan_list(cands)
            if plan:
                _t1_build_list(doc, parent, plan, report)
                report["lists_created"] += 1
                changed = True
                i += len(plan)
            else:
                i += 1
    return changed


def detect_lists(pdf_path, reports_dir, glyph_index=None):
    return _t1_run_stage(pdf_path, reports_dir, "lists", _t1_lists_worker,
                         ["lists_created", "list_items", "continuation_paragraphs",
                          "labels_split_into_lbl", "labels_left_in_body"], glyph_index=glyph_index)


# =============================================================================
# E. BORDERLESS TABLES
# =============================================================================
_T1_TABLE_BLOCKED = {"Table", "TR", "TH", "TD", "TOC", "TOCI", "Note", "Figure", "Caption", "Lbl",
                     "Link", "Reference", "Form", "Formula"} | _T1_HEADING_ROLES


def _t1_grid(run, page_width):
    while run and len(run[0]["segs"]) < 2:   # drop title lines above the table
        run = run[1:]
    if len(run) < 3:
        return None
    intervals = sorted((s["x0"], s["x1"]) for ln in run for s in ln["segs"])
    cols = []
    for a, b in intervals:
        if cols and a <= cols[-1][1] + 3:
            cols[-1][1] = max(cols[-1][1], b)
        else:
            cols.append([a, b])
    if not 2 <= len(cols) <= 8:
        return None

    def col_of(c):
        cx = (float(c["x0"]) + float(c["x1"])) / 2
        for k, (a, b) in enumerate(cols):
            if a - 2 <= cx <= b + 2:
                return k
        return min(range(len(cols)), key=lambda k: min(abs(cx - cols[k][0]), abs(cx - cols[k][1])))

    rows = []
    for ln in run:
        cells = {}
        for ch in ln["chars"]:
            cells.setdefault(col_of(ch), []).append(ch)
        used = sorted(cells)
        # A single wrapped fragment in a non-first column continues the previous row.
        if (rows and len(ln["segs"]) == 1 and used and used[0] != 0
                and all(k in rows[-1]["cells"] for k in used)
                and ln["top"] - rows[-1]["bottom"] <= 0.6 * ln["size"]):
            for k in used:
                rows[-1]["cells"][k].extend(cells[k])
            rows[-1]["bottom"] = ln["bottom"]
            continue
        rows.append({"cells": cells, "top": ln["top"], "bottom": ln["bottom"], "nseg": len(ln["segs"])})
    while rows and rows[-1]["nseg"] < 2 and min(rows[-1]["cells"]) != 0:
        rows.pop()
    multi = sum(1 for r in rows if len(r["cells"]) >= 2)
    if len(rows) < 3 or multi < max(2, len(rows) // 2):
        return None
    words = [len(_t1_join(sorted(cs, key=lambda c: float(c["x0"]))).split())
             for r in rows for cs in r["cells"].values()]
    if words and statistics.mean(words) > 10:
        return None  # looks like prose, not a table
    return {"cols": cols, "rows": rows}


def _t1_header_row(grid):
    rows = grid["rows"]

    def chars(r):
        return [c for cs in r["cells"].values() for c in cs]

    def bold(r):
        cs = chars(r)
        return sum(_t1_bold(c) for c in cs) / max(len(cs), 1)

    def text(cs):
        return "".join(str(c.get("text", "")) for c in cs)

    body = rows[1:]
    first_cells = [re.sub(r"[^a-z]+", "", text(cs).casefold()) for _k, cs in sorted(rows[0]["cells"].items())]
    if len(first_cells) >= 2 and (
        (first_cells[0] in {"sheet", "page", "item"} and first_cells[1] in {"revision", "status", "description"})
        or (first_cells[0] == "service" and first_cells[1].startswith("charge"))
    ):
        return True

    # Common explicit column labels are stronger evidence than a font-only
    # heuristic. This catches headers such as NUMBER | QUESTIONS | ANSWERS,
    # even when the source PDF uses a font that does not expose a bold name.
    common_header_terms = {
        "number", "no", "question", "questions", "answer", "answers",
        "name", "date", "item", "items", "description", "status",
        "category", "type", "amount", "rate", "service", "revision", "summary", "overview", "details",
        "effective", "sheet", "page", "code", "reference", "contact",
    }
    nonempty_headers = [cell for cell in first_cells if cell]
    header_hits = sum(
        1 for cell in nonempty_headers
        if cell in common_header_terms or any(cell.startswith(term) for term in common_header_terms)
    )
    if len(nonempty_headers) >= 2 and header_hits >= 2:
        return True
    if bold(rows[0]) >= 0.8 and statistics.mean(bold(r) for r in body) < 0.5:
        return True
    body_cells = [text(cs) for r in body for cs in r["cells"].values()]
    head_has_digits = bool(re.search(r"\d", text(chars(rows[0]))))
    return (not head_has_digits and bool(body_cells)
            and sum(1 for t in body_cells if re.search(r"\d", t)) / len(body_cells) >= 0.5)


def _t1_header_rows(grid):
    """Conservatively identify one or two visible table-header rows."""
    if not _t1_header_row(grid):
        return set()
    rows = grid.get("rows") or []
    headers = {0}
    if len(rows) < 3:
        return headers

    def cell_chars(row):
        return [char for chars in (row.get("cells") or {}).values() for char in chars]

    second_chars = cell_chars(rows[1])
    if len(second_chars) < 3:
        return headers
    second_bold = sum(1 for char in second_chars if _t1_bold(char)) / max(1, len(second_chars))
    body_rows = rows[2:]
    body_chars = [char for row in body_rows for char in cell_chars(row)]
    body_bold = sum(1 for char in body_chars if _t1_bold(char)) / max(1, len(body_chars))
    # A second tier is promoted only when it visibly behaves like a header:
    # at least three labels, predominantly bold, followed by regular-weight data.
    if second_bold >= 0.75 and body_bold <= 0.50:
        headers.add(1)
    return headers


def _t1_table_insertion_parent(doc, pi, mcids):
    """Find a common block ancestor and insertion slot for MCIDs inside paragraphs or list items."""
    owners = []
    for mcid in mcids:
        owner = doc.owner(pi, mcid)
        if not _note_is_struct_elem(owner):
            return None, None, f"MCID {mcid} has no structure owner"
        owners.append(owner)
    if not owners:
        return None, None, "table has no MCID owners"

    allowed = {"Document", "DocumentFragment", "Part", "Art", "Sect", "Div", "NonStruct"}
    chains = []
    for owner in owners:
        chain, node, seen = [], owner, set()
        for _ in range(128):
            if not _note_is_struct_elem(node):
                break
            key = _note_obj_key(node)
            if key in seen:
                break
            seen.add(key)
            chain.append(node)
            node = node.get("/P")
        chains.append(chain)
    common_keys = set(_note_obj_key(x) for x in chains[0])
    for chain in chains[1:]:
        common_keys.intersection_update(_note_obj_key(x) for x in chain)
    candidates = [node for node in chains[0]
                  if _note_obj_key(node) in common_keys and doc.role(node) in allowed]
    if not candidates:
        return None, None, "MCIDs do not share a safe document block ancestor"
    # First candidate is closest to the content. List/LI/LBody wrappers are
    # deliberately skipped so the new Table replaces their content at block level.
    parent = candidates[0]

    branches = {}
    for owner in owners:
        node = owner
        for _ in range(128):
            p = node.get("/P") if _note_is_struct_elem(node) else None
            if _note_is_struct_elem(p) and _note_obj_key(p) == _note_obj_key(parent):
                branches[_note_obj_key(node)] = node
                break
            if not _note_is_struct_elem(p):
                return None, None, "Could not find the direct child branch under the common table parent"
            node = p
    items = _note_k_items(parent.get("/K"))
    indexes = []
    for branch in branches.values():
        found = next((i for i, item in enumerate(items)
                      if _note_obj_key(item) == _note_obj_key(branch)), None)
        if found is None:
            return None, None, "Table content branch is absent from its common parent"
        indexes.append(found)
    unique = sorted(set(indexes))
    # We only replace a contiguous run. This avoids pulling unrelated headings
    # or paragraphs into a table's semantic container.
    if unique and unique != list(range(unique[0], unique[-1] + 1)):
        return None, None, "Candidate table content is not contiguous in structure order"
    return parent, unique[0] if unique else None, None


def _t1_emit_table(doc, pi, grid, report):
    rows, ncols = grid["rows"], len(grid["cols"])
    cell_of = {id(ch): (r, k) for r, row in enumerate(rows) for k, cs in row["cells"].items() for ch in cs}
    mcids = sorted({int(ch["mcid"]) for row in rows for cs in row["cells"].values() for ch in cs})
    plans = {}
    for mcid in mcids:
        glyphs = doc.chars.get((pi, mcid), [])
        if not glyphs:
            return False, f"MCID {mcid}: no glyph map"
        assign = [cell_of.get(id(c)) for c in glyphs]
        for i, c in enumerate(glyphs):           # spaces follow the previous cell
            if assign[i] is None and not _t1_visible(c) and i > 0:
                assign[i] = assign[i - 1]
        nxt = next((a for a in assign if a is not None), None)
        for i, c in enumerate(glyphs):           # leading spaces join the first cell
            if assign[i] is None and not _t1_visible(c):
                assign[i] = nxt
            else:
                break
        segs = []
        for i, a in enumerate(assign):
            if segs and segs[-1][2] == a:
                segs[-1][1] = i + 1
            else:
                segs.append([i, i + 1, a])
        if len(segs) == 1 and segs[0][2] is not None:
            owner = doc.owner(pi, mcid)
            if not _note_is_struct_elem(owner) or _link_find_k_index(owner, mcid, doc.page_key[pi])[0] is None:
                return False, f"MCID {mcid}: owner not found"
        elif not doc.split(pi, mcid, [(a, b, "x") for a, b, c in segs if c is not None], dry_run=True):
            return False, f"MCID {mcid} spans several cells and cannot be split safely"
        plans[mcid] = segs

    parent, pos, parent_error = _t1_table_insertion_parent(doc, pi, mcids)
    if parent_error:
        return False, parent_error
    items = _note_k_items(parent.get("/K"))

    header_rows = _t1_header_rows(grid)
    table = doc.make("Table", parent, pi)
    cells = {}
    for r, row in enumerate(rows):
        tr = doc.make("TR", table, pi)
        _link_append_k(table, tr)
        # Only create cells backed by a real geometric cell. Merged grid slots
        # are represented through RowSpan/ColSpan, not empty phantom cells.
        for k, cell_chars in sorted((row.get("cells") or {}).items()):
            role = "TH" if r in header_rows and cell_chars else "TD"
            cell = doc.make(role, tr, pi)
            _link_append_k(tr, cell)
            span = (row.get("spans") or {}).get(k, {})
            row_span = max(1, int(span.get("row_span", 1) or 1))
            col_span = max(1, int(span.get("col_span", 1) or 1))
            if row_span > 1:
                _tbl_set_attr(cell, "/RowSpan", row_span)
            if col_span > 1:
                _tbl_set_attr(cell, "/ColSpan", col_span)
            if role == "TH" and len(header_rows) == 1:
                _tbl_set_attr(cell, "/Scope", pikepdf.Name("/Column"))
            cells[(r, k)] = cell
    items.insert(pos, table)
    parent["/K"] = pikepdf.Array(items)
    for mcid, segs in plans.items():
        if len(segs) == 1 and segs[0][2] is not None:
            ok = doc.move_mcid(pi, mcid, cells[tuple(segs[0][2])])
        else:
            ok = doc.apply_split(pi, mcid, [(a, b, cells[tuple(c)]) for a, b, c in segs if c is not None])
        if not ok:
            raise RuntimeError(f"page {pi + 1}: MCID {mcid} could not be moved into its table cell")
    report["tables_created"] += 1
    report["table_cells_created"] += len(cells)
    report["tables"].append({"page": pi + 1, "rows": len(rows), "columns": ncols,
                             "header_rows": sorted(header_rows),
                             "geometric_cells": len(cells),
                             "merged_cells": sum(1 for row in rows for span in (row.get("spans") or {}).values()
                                                 if int(span.get("row_span", 1)) > 1 or int(span.get("col_span", 1)) > 1)})
    return True, None


def _t1_grid_from_ruled_table(doc, pi, table):
    """Map ruled-table geometry to tagged glyphs, preserving real merged cells.

    PyMuPDF represents merged cells as a single rectangle and uses None in the
    covered grid slots. Keep those slots merged instead of manufacturing empty
    TH/TD elements for every nominal column.
    """
    rows_data = []
    ncols = max((len(row.cells) for row in table.rows), default=0)
    if not (2 <= ncols <= 16):
        return None

    raw_rows = []
    x_edges, y_edges = [], []
    for row_index, row in enumerate(table.rows):
        raw_cells = list(row.cells or [])
        if len(raw_cells) < ncols:
            raw_cells.extend([None] * (ncols - len(raw_cells)))
        row_boxes = []
        for col, rect in enumerate(raw_cells[:ncols]):
            if rect is None:
                continue
            box = {"x0": float(rect[0]), "top": float(rect[1]),
                   "x1": float(rect[2]), "bottom": float(rect[3])}
            if box["x1"] <= box["x0"] or box["bottom"] <= box["top"]:
                continue
            row_boxes.append((col, box))
            x_edges.extend((box["x0"], box["x1"]))
            y_edges.extend((box["top"], box["bottom"]))
        if not row_boxes:
            return None
        raw_rows.append(row_boxes)

    def unique_edges(values, tolerance=0.75):
        ordered = sorted(values)
        out = []
        for value in ordered:
            if not out or abs(value - out[-1]) > tolerance:
                out.append(value)
            else:
                out[-1] = (out[-1] + value) / 2.0
        return out

    xs, ys = unique_edges(x_edges), unique_edges(y_edges)
    if len(xs) - 1 != ncols or len(ys) - 1 != len(table.rows):
        return None

    def edge_index(edges, value):
        index = min(range(len(edges)), key=lambda i: abs(edges[i] - value))
        return index if abs(edges[index] - value) <= 1.25 else None

    cols = [[xs[i], xs[i + 1]] for i in range(ncols)]
    for row_index, row_boxes in enumerate(raw_rows):
        cells, spans = {}, {}
        for source_col, box in row_boxes:
            col_start = edge_index(xs, box["x0"])
            col_end = edge_index(xs, box["x1"])
            row_start = edge_index(ys, box["top"])
            row_end = edge_index(ys, box["bottom"])
            if None in (col_start, col_end, row_start, row_end):
                return None
            if row_start != row_index or col_end <= col_start or row_end <= row_start:
                return None
            # The row.cells index is normally the left-most logical column. A
            # mismatch means PyMuPDF's row grid and the merged-cell geometry do
            # not agree, so leave the table for review instead of guessing.
            if source_col != col_start:
                return None
            chars = [c for c in doc.page_chars.get(pi, [])
                     if c.get("mcid") is not None and _t1_visible(c)
                     and _t1_center_in(c, box, pad=0.8)]
            cells[col_start] = sorted(chars, key=lambda c: (float(c["top"]), float(c["x0"])))
            spans[col_start] = {"row_span": row_end - row_start,
                                "col_span": col_end - col_start}
        if cells:
            rows_data.append({"cells": cells, "spans": spans,
                              "top": min(box["top"] for _col, box in row_boxes),
                              "bottom": max(box["bottom"] for _col, box in row_boxes),
                              "nseg": sum(bool(value) for value in cells.values())})

    if len(rows_data) < 2:
        return None
    nonempty = sum(1 for row in rows_data for value in row["cells"].values() if value)
    if nonempty < 2:
        return None
    return {"cols": cols, "rows": rows_data}


def _t1_repeated_band_text(text):
    compact = re.sub(r"\s+", " ", str(text or "")).strip().casefold()
    return bool(re.search(
        r"^(?:issued\s*:|effective\s*:|by\s*:|d\s*&\s*o\b|"
        r"hawaii water service company|kapalua district|kapalua, maui|"
        r"tariff no\.|(?:original|first|second|third) (?:revised )?sheet no\.|"
        r"replacing original sheet no\.)", compact))


def _t1_borderless_anchor_grids(doc, pi, lines):
    """Find strong borderless patterns: official checklist sheets and service-charge mini tables."""
    height = float(doc.size[pi][1])
    out = []
    norm = lambda value: re.sub(r"\s+", " ", str(value or "")).strip().casefold()
    for idx, line in enumerate(lines):
        label = norm(line["text"])
        if label == "check list sheet":
            header_idx = next((j for j in range(idx + 1, min(idx + 4, len(lines)))
                               if norm(lines[j]["text"]) in {"sheet revision", "page revision"}), None)
            if header_idx is None:
                continue
            run = []
            for ln in lines[header_idx:]:
                if ln["top"] > height * 0.90 or re.match(r"^(?:issued|effective|by:)\s*:", ln["text"], re.I):
                    break
                if len(ln.get("segs", [])) >= 2:
                    run.append(ln)
            grid = _t1_grid(run, float(doc.size[pi][0]))
            if grid and len(grid["rows"]) >= 5 and len(grid["cols"]) == 2:
                out.append(("borderless_checklist", grid))
        elif label in {"service charge per month", "service charge / month"}:
            run = lines[idx:idx + 5]
            if len(run) >= 4:
                grid = _t1_grid(run, float(doc.size[pi][0]))
                if grid and len(grid["rows"]) >= 3 and len(grid["cols"]) == 2:
                    out.append(("borderless_service_charge", grid))
    return out


def _t1_grid_mcids(grid):
    return {int(ch["mcid"]) for row in grid.get("rows", [])
            for chars in row.get("cells", {}).values() for ch in chars
            if ch.get("mcid") is not None}


def _t1_ruled_candidate_ownership(doc, pi, mcids, ordinary_eligible):
    """Check whether ruled geometry can safely own these MCIDs.

    Unlike borderless inference, ruled geometry can repair an already-tagged but
    malformed table. Table/TR/TH/TD ancestors are therefore not automatically
    treated as blockers. Other semantic containers (Figure, Note, Link, Caption,
    headings, etc.) remain protected. When an existing Table shell is present,
    all visible MCIDs owned by that shell on this page must be covered by the
    visual cell grid before it can be rebuilt.

    Returns (allowed, rebuilding_existing_table, reason).
    """
    wrapper_roles = {"Table", "TR", "TH", "TD"}
    permitted_owner_roles = {"Table", "TR", "TH", "TD", "P", "LBody", "Lbl", "Span"} | _T1_HEADING_ROLES
    target_table_keys = set()

    for raw_mcid in sorted(set(int(x) for x in mcids)):
        owner = doc.owner(pi, raw_mcid)
        if not _note_is_struct_elem(owner):
            return False, False, f"MCID {raw_mcid} has no structure owner"
        owner_role = doc.role(owner)
        if owner_role not in permitted_owner_roles:
            return False, False, f"MCID {raw_mcid} is owned by protected role {owner_role}"

        ancestors = doc.ancestor_roles(owner)
        forbidden = (ancestors & _T1_TABLE_BLOCKED) - wrapper_roles
        if forbidden:
            return False, False, f"MCID {raw_mcid} is inside protected structure(s): {sorted(forbidden)}"

        node, seen = owner, set()
        mcid_has_table_ancestor = False
        while _note_is_struct_elem(node):
            key = _note_obj_key(node)
            if key in seen:
                break
            seen.add(key)
            if doc.role(node) == "Table":
                target_table_keys.add(key)
                mcid_has_table_ancestor = True
            node = node.get("/P")

        if not mcid_has_table_ancestor and not ordinary_eligible(pi, raw_mcid):
            return False, False, f"MCID {raw_mcid} is not eligible for table reconstruction"

    if not target_table_keys:
        return True, False, None

    # Do not split an existing logical Table that already owns content on another
    # page. Page-local visual reconstruction is safe only when the affected Table
    # shell is itself page-local; a cross-page Table is left intact for a dedicated
    # continuation-aware repair pass.
    if int(getattr(doc, "n", 0) or 0) > 1:
        for other_pi in range(doc.n):
            if other_pi == pi:
                continue
            for char in doc.page_chars.get(other_pi, []):
                if char.get("mcid") is None:
                    continue
                other_mcid = int(char["mcid"])
                other_owner = doc.owner(other_pi, other_mcid)
                node, seen = other_owner, set()
                while _note_is_struct_elem(node):
                    key = _note_obj_key(node)
                    if key in seen:
                        break
                    seen.add(key)
                    if key in target_table_keys:
                        return False, True, (
                            f"existing Table shell also owns visible text on page {other_pi + 1}; "
                            "cross-page table left intact to avoid splitting its logical structure"
                        )
                    node = node.get("/P")

    # Do not leave a partially reconstructed legacy Table behind. Every visible
    # text MCID currently owned beneath the affected Table shell(s) must be part
    # of the detected cell grid.
    table_owned_mcids = set()
    for char in doc.page_chars.get(pi, []):
        raw_mcid = char.get("mcid")
        if raw_mcid is None:
            continue
        mcid = int(raw_mcid)
        owner = doc.owner(pi, mcid)
        node, seen = owner, set()
        while _note_is_struct_elem(node):
            key = _note_obj_key(node)
            if key in seen:
                break
            seen.add(key)
            if key in target_table_keys:
                table_owned_mcids.add(mcid)
                break
            node = node.get("/P")

    missing = sorted(table_owned_mcids - set(int(x) for x in mcids))
    if missing:
        return False, True, (
            "existing Table shell contains visible MCIDs outside the detected cell grid "
            f"(examples: {missing[:8]}); left unchanged for review"
        )
    return True, True, None


def _t1_tables_worker(doc, report):
    report.setdefault("tables", [])
    report.setdefault("ruled_tables_detected", 0)
    report.setdefault("ruled_tables_created", 0)
    report.setdefault("borderless_tables_created", 0)
    report.setdefault("ruled_tables_skipped", 0)
    report.setdefault("existing_tagged_tables_rebuilt", 0)
    changed = False
    toc_pages = set(_link_detect_toc_pages(doc.path))
    eligible_cache = {}

    def eligible(pi, mcid):
        key = (pi, mcid)
        if key not in eligible_cache:
            owner = doc.owner(pi, mcid)
            owner_role = doc.role(owner) if _note_is_struct_elem(owner) else ""
            eligible_cache[key] = bool(
                _note_is_struct_elem(owner)
                and (owner_role in {"P", "LBody", "Lbl", "Span", "TD", "TH"}
                     or owner_role in _T1_HEADING_ROLES)
                and not (doc.ancestor_roles(owner) & _T1_TABLE_BLOCKED)
            )
        return eligible_cache[key]

    try:
        visual_doc = pymupdf.open(str(doc.path))
    except Exception:
        visual_doc = None

    try:
        for pi in range(doc.n):
            _check_stage_deadline()
            if pi in toc_pages:
                continue
            page_width, page_height = doc.size[pi]
            tagged = [c for c in doc.page_chars.get(pi, [])
                      if c.get("mcid") is not None and _t1_visible(c)]
            if len(tagged) < 6:
                continue

            # First use the PDF's actual ruling geometry. This catches tables
            # whose cells are mostly blank and cannot be recovered from text gaps.
            ruled_bboxes = []
            if visual_doc is not None:
                try:
                    page_tables = visual_doc[pi].find_tables().tables
                except Exception:
                    page_tables = []
                for table in page_tables:
                    report["ruled_tables_detected"] += 1
                    grid = _t1_grid_from_ruled_table(doc, pi, table)
                    if grid is None:
                        report["ruled_tables_skipped"] += 1
                        report["review"].append(f"page {pi + 1}: ruled-table candidate skipped; unsupported column count or inconsistent merged-cell geometry")
                        continue
                    # Use the full logical grid (including slots covered by merged
                    # cells) as the denominator. Dividing by only the visible cell
                    # rectangles would make sparse org charts appear table-dense.
                    geometric_cells = len(grid["rows"]) * len(grid["cols"])
                    occupied_cells = sum(bool(chars) for row in grid["rows"] for chars in (row.get("cells") or {}).values())
                    occupancy = occupied_cells / max(1, geometric_cells)
                    if occupancy < float(_t1_opt("RULED_TABLE_MIN_TEXT_CELL_OCCUPANCY", 0.25)) or occupied_cells < 4:
                        report["ruled_tables_skipped"] += 1
                        report.setdefault("ruled_table_false_positive_candidates", []).append({
                            "page": pi + 1, "bbox": [round(float(v), 2) for v in table.bbox],
                            "occupied_cells": occupied_cells, "logical_grid_slots": geometric_cells,
                            "occupancy": round(occupancy, 3),
                            "reason": "Sparse text distribution is more consistent with a chart/diagram than a data table.",
                        })
                        continue
                    candidate_mcids = _t1_grid_mcids(grid)
                    # Record the valid visual region even when ownership safety checks
                    # require manual review. This also prevents a second, borderless
                    # pass from trying to retag the same ruled table.
                    ruled_bboxes.append(tuple(float(v) for v in table.bbox))
                    if not candidate_mcids:
                        report["ruled_tables_skipped"] += 1
                        report["review"].append(f"page {pi + 1}: ruled table has no mapped tagged text")
                        continue
                    if REBUILD_EXISTING_TABLES_FROM_GEOMETRY:
                        ownership_ok, rebuilding_existing, ownership_reason = _t1_ruled_candidate_ownership(
                            doc, pi, candidate_mcids, eligible)
                    else:
                        blocked_mcids = sorted(mcid for mcid in candidate_mcids if not eligible(pi, mcid))
                        ownership_ok = not blocked_mcids
                        rebuilding_existing = False
                        ownership_reason = (
                            f"MCIDs are owned by restricted structures (examples: {blocked_mcids[:8]})"
                            if blocked_mcids else None
                        )
                    if not ownership_ok:
                        report["ruled_tables_skipped"] += 1
                        report["review"].append(
                            f"page {pi + 1}: ruled-table candidate skipped: {ownership_reason}")
                        continue
                    ok, why = _t1_emit_table(doc, pi, grid, report)
                    if ok:
                        changed = True
                        for mcid in candidate_mcids:
                            eligible_cache[(pi, mcid)] = False
                        report["ruled_tables_created"] += 1
                        if rebuilding_existing:
                            report["existing_tagged_tables_rebuilt"] += 1
                            report["tables"][-1]["rebuilt_existing_structure"] = True
                        else:
                            report["tables"][-1]["rebuilt_existing_structure"] = False
                        report["tables"][-1]["detection_method"] = "ruled_geometry"
                    else:
                        report["ruled_tables_skipped"] += 1
                        report["review"].append(f"page {pi + 1}: ruled table not converted: {why}")

            # Then inspect text geometry for genuinely borderless tables.
            lines = _t1_group_lines(tagged)
            for line in lines:
                line["segs"] = _t1_segments(line)
            # Explicit document patterns with a reliable title/header are processed
            # before generic inference. This includes numbered checklist rows.
            anchored = _t1_borderless_anchor_grids(doc, pi, lines)
            for method, grid in anchored:
                chars = [c for row in grid["rows"] for cell_chars in row["cells"].values() for c in cell_chars]
                if not chars or not all(eligible(pi, int(c["mcid"])) for c in chars):
                    report["review"].append(f"page {pi + 1}: {method} retained for review because its text is not consistently tagged")
                    continue
                # Avoid double tagging if an anchored borderless table lies inside
                # a previously detected ruled table.
                if ruled_bboxes and any(
                    min(float(c["x0"]) for c in chars) >= box[0] and
                    max(float(c["x1"]) for c in chars) <= box[2] and
                    min(float(c["top"]) for c in chars) >= box[1] and
                    max(float(c["bottom"]) for c in chars) <= box[3]
                    for box in ruled_bboxes
                ):
                    continue
                ok, why = _t1_emit_table(doc, pi, grid, report)
                if ok:
                    changed = True
                    for mcid in _t1_grid_mcids(grid):
                        eligible_cache[(pi, mcid)] = False
                    report["borderless_tables_created"] += 1
                    report["tables"][-1]["detection_method"] = method
                else:
                    report["review"].append(f"page {pi + 1}: {method} not converted: {why}")

            # Generic borderless detection: require stable two-or-more-column
            # geometry across at least four rows; filter section labels and
            # running matter, while allowing simple numeric checklist-style labels.
            candidates = []
            for line in lines:
                segs = line["segs"]
                in_band = line["top"] < 0.08 * page_height or line["bottom"] > 0.90 * page_height
                section_marker = bool(re.match(r"^\s*[A-C]\s*\.\s+", line["text"]))
                if in_band or _t1_repeated_band_text(line["text"]) or section_marker:
                    continue
                if _T1_LEADER_RE.search(line["text"]):
                    continue
                numbered_cell_pair = (
                    len(segs) >= 2
                    and re.fullmatch(r"(?:\d{1,3}[A-Za-z]?|Title Page)", segs[0]["text"].strip(), re.I)
                    and len(segs[1]["text"].split()) <= 3
                )
                if _T1_LIST_LABEL.match(line["text"]) and not numbered_cell_pair:
                    continue
                if len(segs) < 2:
                    continue
                if not all(eligible(pi, int(c["mcid"])) for c in line["chars"]):
                    continue
                line["rowish"] = True
                candidates.append(line)

            # Remove lines already included by high-confidence anchored/ruled tables.
            table_boxes = list(ruled_bboxes)
            for _method, grid in anchored:
                allchars = [c for row in grid["rows"] for cs in row["cells"].values() for c in cs]
                if allchars:
                    table_boxes.append((min(c["x0"] for c in allchars), min(c["top"] for c in allchars),
                                        max(c["x1"] for c in allchars), max(c["bottom"] for c in allchars)))
            candidates = [line for line in candidates if not any(
                box[0] - 2 <= line["x0"] and line["x1"] <= box[2] + 2
                and box[1] - 2 <= line["top"] and line["bottom"] <= box[3] + 2
                for box in table_boxes
            )]
            if len(candidates) >= 4:
                line_h = statistics.median(max(1.0, l["bottom"] - l["top"]) for l in candidates)
                runs, cur = [], []
                for line in candidates:
                    if cur and line["top"] - cur[-1]["bottom"] > 2.5 * line_h:
                        if cur:
                            runs.append(cur)
                        cur = []
                    cur.append(line)
                if cur:
                    runs.append(cur)
                for run in runs:
                    if len(run) < 4:
                        continue
                    grid = _t1_grid(run, page_width)
                    if grid is None or len(grid["rows"]) < 4:
                        continue
                    # Avoid false positives where prose dominates the cells.
                    row_multi = sum(1 for row in grid["rows"] if len(row["cells"]) >= 2)
                    if row_multi / max(1, len(grid["rows"])) < 0.80:
                        continue
                    ok, why = _t1_emit_table(doc, pi, grid, report)
                    if ok:
                        changed = True
                        for mcid in _t1_grid_mcids(grid):
                            eligible_cache[(pi, mcid)] = False
                        report["borderless_tables_created"] += 1
                        report["tables"][-1]["detection_method"] = "borderless_geometry"
                    else:
                        report["review"].append(f"page {pi + 1}: borderless table-like block not converted: {why}")
    finally:
        if visual_doc is not None:
            visual_doc.close()
    return changed


def detect_borderless_tables(pdf_path, reports_dir, glyph_index=None):
    return _t1_run_stage(pdf_path, reports_dir, "tables", _t1_tables_worker,
                         ["tables_created", "table_cells_created"], glyph_index=glyph_index)


# =============================================================================
# R. RESCUE TEXT THE TAGGER HID AS ARTIFACTS
# =============================================================================
# OpenDataLoader marks text it cannot place, and text it sees repeated on many
# pages (boilerplate in tariffs/rate schedules), as bare "/Artifact BMC". pdf_a11y
# then wraps everything still untagged as /Artifact too. Screen readers skip all of
# it. This stage gives such text back a <P> tag, in reading order, unless it is a
# real artifact: inside the header/footer bands, a page number, a rotated or
# oversized repeated watermark, invisible or white text, or text on top of an image.
# Artifacts with an explicit /Type or /Subtype (authored headers/footers) are kept.
_RESCUE_CONTAINERS = {"Document", "DocumentFragment", "Part", "Art", "Sect", "Div", "NonStruct",
                      "Aside", "BlockQuote", "Private"}
_TEXT_SHOW_OPS = ("Tj", "TJ", "'", '"')


def _rescue_mark_candidates(src, dst):
    """Pass 1: give every top-level text artifact a temporary MCID (BDC /Span).
    Returns {(page_index, mcid): artifact type} for the marked candidates."""
    marked = {}
    with pikepdf.Pdf.open(src) as pdf:
        root = pdf.Root.get("/StructTreeRoot")
        if not _is_pdf_dictionary(root):
            return {}
        tree = _link_flatten_parent_tree(root.get("/ParentTree"))
        for pi, page in enumerate(pdf.pages):
            code = list(pikepdf.parse_content_stream(page))
            res = _page_resources(page)
            used, stack, seqs = set(), [], []
            for i, ins in enumerate(code):
                ops, opr = _instruction_parts(ins)
                if ops is None:
                    continue
                n = str(opr)
                if n in ("BDC", "BMC"):
                    props = _bdc_properties(ops, res) if n == "BDC" else None
                    if props is not None and props.get("/MCID") is not None:
                        try:
                            used.add(int(props["/MCID"]))
                        except Exception:
                            pass
                    is_art = bool(ops) and str(ops[0]) == "/Artifact"
                    if is_art and n == "BDC" and props is None:
                        props = _bdc_properties(ops, res)
                    a_type = str(props.get("/Type", "")) if props is not None else ""
                    a_sub = str(props.get("/Subtype", "")) if props is not None else ""
                    # pdf_a11y types every artifact (/Pagination by position, /Layout otherwise)
                    # and its guesses are unreliable, so every text artifact is a candidate;
                    # only explicit watermarks/backgrounds are left alone.
                    skip = a_sub in ("/Watermark", "/Background") or a_type == "/Background"
                    if stack:
                        stack[-1]["nested"] = True
                    stack.append({"begin": i, "art": is_art and not skip, "top": not stack,
                                  "nested": False, "text": False, "type": a_type})
                elif n == "EMC" and stack:
                    st = stack.pop()
                    if st["art"] and st["top"] and not st["nested"] and st["text"]:
                        seqs.append((st["begin"], st["type"]))
                elif n in _TEXT_SHOW_OPS and stack:
                    stack[-1]["text"] = True
            if not seqs:
                continue
            sp = page.obj.get("/StructParents")
            arr = tree.get(int(sp)) if sp is not None else None
            nxt = max([len(arr) if isinstance(arr, pikepdf.Array) else 0] + [m + 1 for m in used])
            for begin, a_type in seqs:
                code[begin] = _t1_op("BDC", pikepdf.Name("/Span"), pikepdf.Dictionary(MCID=nxt))
                marked[(pi, nxt)] = a_type
                nxt += 1
            page.obj["/Contents"] = pdf.make_stream(pikepdf.unparse_content_stream(code))
        if marked:
            pdf.save(dst)
    return marked


def _rescue_worker(doc, report, artifact_types=None):
    """Pass 2: keep real body text as <P> (in reading order), turn the rest back into artifacts."""
    report.setdefault("kept_reasons", {})
    band_t = float(_t1_opt("RUNNING_BAND_TOP", 0.12))
    band_b = float(_t1_opt("RUNNING_BAND_BOTTOM", 0.12))
    root = doc.root
    sizes = [float(c.get("size", 0) or 0) for chars in doc.page_chars.values() for c in chars if _t1_visible(c)]
    body_size = statistics.median(sizes) if sizes else 10.0

    # Candidates = MCIDs on a page that no struct element owns (the temporary ones).
    cands = {}
    for pi in range(doc.n):
        _check_stage_deadline()
        slots = doc.slots(pi)
        for mcid, loc in doc._index(pi).items():
            if str(loc[2]) != "/Span":
                continue
            if slots is not None and 0 <= mcid < len(slots) and _note_is_struct_elem(slots[mcid]):
                continue
            cands.setdefault(pi, []).append(mcid)
    if not cands:
        return False

    # Text of every candidate, to spot repeated watermarks.
    def cand_text(pi, m):
        return _t1_norm_running(_t1_join(sorted((c for c in doc.chars.get((pi, m), []) if _t1_visible(c)),
                                                key=lambda c: (round(float(c["top"])), float(c["x0"])))))
    repeat_locations = defaultdict(list)
    for pi, ms in cands.items():
        for m in ms:
            text_key = cand_text(pi, m)
            chars = [c for c in doc.chars.get((pi, m), []) if _t1_visible(c)]
            if text_key and chars:
                center = statistics.median((float(c["top"]) + float(c["bottom"])) / 2 for c in chars)
                repeat_locations[text_key].append({"page": pi, "center": center})

    repeat_need = _t1_running_required_pages(doc.n)
    running_tolerance = float(_t1_opt("RUNNING_POSITION_TOLERANCE", 42.0))
    running_patterns = [re.compile(p, re.I) for p in _t1_opt("RUNNING_TEXT_PATTERNS", ())]

    def is_repeated_running_candidate(pi, m, raw_text, normalized_text, ph):
        chars = [c for c in doc.chars.get((pi, m), []) if _t1_visible(c)]
        centers = [(float(c["top"]) + float(c["bottom"])) / 2 for c in chars]
        outer = bool(centers) and (
            all(y <= ph * max(band_t, 0.18) for y in centers)
            or all(y >= ph * (1 - max(band_b, 0.18)) for y in centers)
        )
        if not outer:
            return False
        # Match explicit patterns against the original text (normalization
        # intentionally removes punctuation such as the colon in "Issued:").
        if any(pattern.search(raw_text) for pattern in running_patterns):
            return True
        locations = repeat_locations.get(normalized_text, [])
        return any(
            len({int(item["page"]) for item in cluster}) >= repeat_need
            for cluster in _t1_running_position_clusters(locations, running_tolerance)
        )

    def reason_to_keep_artifact(pi, m, invisible, images):
        chars = [c for c in doc.chars.get((pi, m), []) if _t1_visible(c)]
        if not chars:
            return "no visible text"
        _pw, ph = doc.size[pi]
        centers = [(float(c["top"]) + float(c["bottom"])) / 2 for c in chars]
        text = _t1_join(sorted(chars, key=lambda c: (round(float(c["top"])), float(c["x0"]))))
        size = statistics.median(float(c.get("size", 0) or 0) for c in chars)
        outer_band = bool(centers) and (
            all(y <= ph * max(band_t, 0.18) for y in centers)
            or all(y >= ph * (1 - max(band_b, 0.18)) for y in centers)
        )
        # A lone number in body content is not a page number. Require a plausible
        # outer-page location and text size before leaving it artifacted.
        if _t1_is_page_number(text) and outer_band and size <= 1.1 * body_size:
            return "page number"
        # A visible bullet, math sign, or punctuation-only label is still content.
        # Rescue it rather than discarding it based on the absence of alphanumeric glyphs.
        if len(chars) < 2 or not any(str(c.get("text", "")).isalnum() for c in chars):
            report["review"].append(f"page {pi + 1}: symbol-only artifact MCID {m} rescued as text; verify semantic role")
            return None
        # Only repeated or explicitly recognizable pagination metadata remains
        # an artifact. Position alone cannot suppress a real heading/paragraph.
        a_type = (artifact_types or {}).get((pi, m), "")
        normalized = cand_text(pi, m)
        if (a_type in ("/Pagination", "/Layout", "") and size <= 1.1 * body_size
                and is_repeated_running_candidate(pi, m, text, normalized, ph)):
            return "repeated running header/footer"
        if m in invisible:
            overlap = (sum(1 for c in chars if any(_t1_center_in(c, b) for b in images)) / len(chars)) if images else 0.0
            if images and overlap >= 0.6:
                report["review"].append(
                    f"page {pi + 1}: invisible text MCID {m} overlaps an image and was restored as tagged text as a possible OCR layer; verify recognition accuracy")
                return None
            return "invisible text outside a likely OCR image layer (review)"
        if all(c.get("upright") is False for c in chars):
            report["review"].append(
                f"page {pi + 1}: rotated text MCID {m} was restored as tagged text; verify whether it is a rotated label, table header or watermark")
            return None
        repeated_watermark_pages = {
            int(item["page"]) for item in repeat_locations.get(normalized, [])
        }
        if size > 2 * body_size and len(repeated_watermark_pages) >= 3:
            report["review"].append(
                f"page {pi + 1}: large repeated text MCID {m} was restored as tagged text; verify whether it is a watermark")
            return None
        white = {(1,), (1.0,), (1, 1, 1), (1.0, 1.0, 1.0), (0, 0, 0, 0), (0.0, 0.0, 0.0, 0.0)}
        if all(tuple(c.get("non_stroking_color") or ()) in white for c in chars):
            report["review"].append(
                f"page {pi + 1}: white text MCID {m} was restored as tagged text; verify that it is visible against its background")
            return None
        if images and sum(1 for c in chars if any(_t1_center_in(c, b) for b in images)) >= 0.6 * len(chars):
            report["review"].append(
                f"page {pi + 1}: text-on-image MCID {m} was restored as tagged text; verify whether it is an image label or OCR text")
            return None
        return None

    def metrics(pi, m):
        chars = [c for c in doc.chars.get((pi, m), []) if _t1_visible(c)]
        return {"top": min(float(c["top"]) for c in chars), "bottom": max(float(c["bottom"]) for c in chars),
                "x0": min(float(c["x0"]) for c in chars), "x1": max(float(c["x1"]) for c in chars),
                "size": statistics.median(float(c.get("size", 0) or 0) for c in chars)}

    # Block-level anchors (existing tags) in document order, for reading-order insertion.
    anchors = []
    for order, (elem, parent) in enumerate(doc.walk()):
        if parent is None or doc.role(parent) not in _RESCUE_CONTAINERS or doc.role(elem) in _RESCUE_CONTAINERS:
            continue
        info = doc.elem_info(elem)
        if info:
            anchors.append({"elem": elem, "parent": parent, "page": info["page"], "top": info["top"],
                            "bottom": info["bottom"], "size": info["size"], "role": doc.role(elem),
                            "order": order, "pages": info["pages"]})

    # Existing heading sizes -> level, so rescued headings get a matching level.
    heading_levels = {}
    for elem, _parent in doc.walk():
        role = doc.role(elem)
        if re.fullmatch(r"H[1-6]", role):
            info = doc.elem_info(elem)
            if info:
                heading_levels.setdefault(round(info["size"] * 2) / 2, int(role[1]))

    changed = False
    groups = []
    for pi in sorted(cands):
        invisible = doc.invisible_mcids(pi)
        images = doc.image_placements(pi)
        code = doc.stream(pi)
        index = doc._index(pi)
        kept = []
        for m in sorted(cands[pi], key=lambda k: index[k][0]):
            why = reason_to_keep_artifact(pi, m, invisible, images)
            begin = index[m][0]
            if why:
                code[begin] = _t1_op("BMC", pikepdf.Name("/Artifact"))
                report["kept_as_artifact"] += 1
                report["kept_reasons"][why] = report["kept_reasons"].get(why, 0) + 1
                if "review" in why or "possible" in why or "ambiguous" in why:
                    report["review"].append(f"page {pi + 1}: MCID {m} retained as Artifact for manual review: {why}")
            else:
                code[begin] = _t1_op("BDC", pikepdf.Name("/P"), pikepdf.Dictionary(MCID=m))
                kept.append((m, metrics(pi, m)))
            doc.dirty.add(pi)
            doc.changed_pages.add(pi)
            changed = True
        # Join consecutive pieces of the same paragraph (same line, or the next line).
        for m, mt in kept:
            if groups and groups[-1]["page"] == pi:
                g = groups[-1]
                last = g["last"]
                same_line = abs(mt["top"] - last["top"]) <= 0.5 * max(mt["size"], 1) and mt["x0"] >= last["x0"] - 1
                next_line = (-2 <= mt["top"] - last["bottom"] <= 0.9 * max(last["size"], 1)
                             and abs(mt["size"] - last["size"]) <= 1
                             and mt["x0"] < last["x1"] and mt["x1"] > g["x0"])
                if same_line or next_line:
                    g["mcids"].append(m)
                    g["last"] = mt
                    g["bottom"] = max(g["bottom"], mt["bottom"])
                    continue
            groups.append({"page": pi, "mcids": [m], "top": mt["top"], "bottom": mt["bottom"],
                           "x0": mt["x0"], "last": mt, "size": mt["size"]})

    if not groups:
        return changed

    # Make sure every page with rescued text has a ParentTree entry.
    def ensure_slots(pi):
        slots = doc.slots(pi)
        if slots is not None:
            return slots
        key = max(list(doc.tree.keys()) + [int(root.get("/ParentTreeNextKey", 0)) - 1, -1]) + 1
        doc.pdf.pages[pi].obj["/StructParents"] = key
        doc.tree[key] = pikepdf.Array()
        root["/ParentTreeNextKey"] = key + 1
        doc.tree_dirty = True
        return doc.tree[key]

    # Rescued text that looks like a heading becomes H1-H6.
    def group_info(g):
        chars = [c for m in g["mcids"] for c in doc.chars.get((g["page"], m), []) if _t1_visible(c)]
        lines = _t1_group_lines(chars)
        return {"text": " ".join(l["text"] for l in lines), "lines": lines, "pages": {g["page"]},
                "size": statistics.median(float(c.get("size", 0) or 0) for c in chars),
                "bold": sum(_t1_bold(c) for c in chars) / len(chars),
                "nseg": max(len(_t1_segments(l)) for l in lines)}
    heading_like = [g for g in groups if _t1_heading_like(group_info(g), body_size)]
    rescued_sizes = sorted({round(group_info(g)["size"] * 2) / 2 for g in heading_like}, reverse=True)
    for g in heading_like:
        size = round(group_info(g)["size"] * 2) / 2
        near = [k for k in heading_levels if abs(k - size) <= 0.75]
        if near:
            g["role"] = f"H{heading_levels[min(near, key=lambda k: abs(k - size))]}"
        elif not heading_levels:
            g["role"] = f"H{min(rescued_sizes.index(size) + 1, 6)}"

    def join_existing(g, anchor, at_start):
        """Add the group's content to an existing paragraph it continues (or leads into)."""
        elem, pi = anchor["elem"], g["page"]
        slots = doc.slots(pi)
        if slots is None:
            return False
        eff = _struct_effective_page(elem)
        new_items = []
        for m in g["mcids"]:
            while len(slots) <= m:
                slots.append(None)
            slots[m] = elem
            new_items.append(int(m) if eff is not None and _note_obj_key(eff) == doc.page_key[pi] else
                             pikepdf.Dictionary(Type=pikepdf.Name("/MCR"), Pg=doc.pdf.pages[pi].obj, MCID=int(m)))
        items = _note_k_items(elem.get("/K"))
        items = (new_items + items) if at_start else (items + new_items)
        elem["/K"] = pikepdf.Array(items)
        doc.tree_dirty = True
        return True

    def continues(upper_bottom, upper_size, lower_top, lower_size):
        return (-2 <= lower_top - upper_bottom <= 0.9 * max(upper_size, 1)
                and abs(upper_size - lower_size) <= 1)

    top_container = next((k for k in _note_k_items(root.get("/K"))
                          if _note_is_struct_elem(k) and doc.role(k) in _RESCUE_CONTAINERS), None)
    last_after = {}
    for g in groups:
        pi = g["page"]
        same = [a for a in anchors if a["page"] == pi]
        before = [a for a in same if a["top"] <= g["top"] + 1]
        if before:
            anchor, where = max(before, key=lambda a: (a["top"], a["order"])), "after"
        elif same:
            anchor, where = min(same, key=lambda a: (a["top"], a["order"])), "before"
        else:
            earlier = [a for a in anchors if a["page"] < pi]
            later = [a for a in anchors if a["page"] > pi]
            if earlier:
                anchor, where = max(earlier, key=lambda a: a["order"]), "after"
            elif later:
                anchor, where = min(later, key=lambda a: a["order"]), "before"
            else:
                anchor, where = None, "append"
        if "role" not in g and anchor is not None and anchor["role"] == "P" and anchor["pages"] == {pi}:
            if where == "after" and continues(anchor["bottom"], anchor["size"], g["top"], g["size"]) \
                    and last_after.get(_note_obj_key(anchor["elem"])) is None:
                if join_existing(g, anchor, at_start=False):
                    anchor["bottom"] = max(anchor["bottom"], g["bottom"])
                    report["pieces_joined_to_existing_paragraphs"] += len(g["mcids"])
                    continue
            if where == "before" and continues(g["bottom"], g["size"], anchor["top"], anchor["size"]):
                if join_existing(g, anchor, at_start=True):
                    anchor["top"] = min(anchor["top"], g["top"])
                    report["pieces_joined_to_existing_paragraphs"] += len(g["mcids"])
                    continue
        # Text right above the next existing paragraph on the page (no anchor before it
        # on that side) is handled above; also check the paragraph that follows an "after" anchor.
        if "role" not in g and where == "after":
            nxt = [a for a in anchors if a["page"] == pi and a["top"] > g["top"] + 1 and a["role"] == "P"
                   and a["pages"] == {pi} and _note_obj_key(a["parent"]) == _note_obj_key(anchor["parent"])]
            if nxt:
                follower = min(nxt, key=lambda a: (a["top"], a["order"]))
                if continues(g["bottom"], g["size"], follower["top"], follower["size"]) \
                        and join_existing(g, follower, at_start=True):
                    follower["top"] = min(follower["top"], g["top"])
                    report["pieces_joined_to_existing_paragraphs"] += len(g["mcids"])
                    continue
        role = g.get("role", "P")
        if role != "P":
            report["headings_rescued"] += 1
        parent = anchor["parent"] if anchor else (top_container if top_container is not None else root)
        elem = doc.make(role, parent, pi)
        if role != "P":
            for m in g["mcids"]:
                begin = doc._index(pi)[m][0]
                doc.stream(pi)[begin] = _t1_op("BDC", pikepdf.Name("/" + role), pikepdf.Dictionary(MCID=m))
                doc.changed_pages.add(pi)
        slots = ensure_slots(pi)
        for m in g["mcids"]:
            while len(slots) <= m:
                slots.append(None)
            slots[m] = elem
            doc.append_mcid(elem, pi, m)
        doc.tree_dirty = True
        items = _note_k_items(parent.get("/K"))
        if anchor is None:
            items.append(elem)
        else:
            akey = _note_obj_key(anchor["elem"])
            ref = last_after.get(akey, anchor["elem"]) if where == "after" else anchor["elem"]
            keys = [_note_obj_key(it) for it in items]
            try:
                pos = keys.index(_note_obj_key(ref))
            except ValueError:
                pos = len(items) - 1
            items.insert(pos + 1 if where == "after" else pos, elem)
            if where == "after":
                last_after[akey] = elem
        parent["/K"] = pikepdf.Array(items)
        if role == "P":
            report["paragraphs_rescued"] += 1
        report["pieces_rescued"] += len(g["mcids"])
    return True


def rescue_artifacted_body_text(pdf_path, reports_dir, glyph_index=None):
    pdf_path = Path(pdf_path).resolve()
    tmp_dir = pdf_path.parent / "_rescue_tmp"
    tmp_dir.mkdir(exist_ok=True)
    marked_pdf = tmp_dir / pdf_path.name
    try:
        marked = _rescue_mark_candidates(pdf_path, marked_pdf)
        if not marked:
            return {"pdf": str(pdf_path), "stage": "rescue", "status": "completed", "pdf_modified": False,
                    "artifacted_text_blocks_found": 0, "review": [], "warnings": []}
        # The marker pass adds temporary MCIDs only on candidate pages. Reuse the
        # existing glyph map and re-extract those pages only, rather than rebuilding
        # every page of a large document for this one stage.
        working_index = glyph_index
        if working_index is not None and marked:
            dirty_pages = sorted({int(pi) for pi, _mcid in marked})
            working_index.refresh(marked_pdf, pages=dirty_pages)
        report = _t1_run_stage(marked_pdf, reports_dir, "rescue",
                               lambda doc, rep: _rescue_worker(doc, rep, marked),
                               ["paragraphs_rescued", "headings_rescued", "pieces_rescued",
                                "pieces_joined_to_existing_paragraphs", "kept_as_artifact"],
                               glyph_index=working_index)
        report["artifacted_text_blocks_found"] = len(marked)
        report.setdefault("kept_reasons", {})
        if report.get("status") == "completed" and report.get("pdf_modified"):
            shutil.copy2(marked_pdf, pdf_path)
            if working_index is not None:
                # Refresh the changed candidate pages once more from the committed PDF
                # so cached tag labels match the final /Artifact or /P marked-content names.
                dirty_pages = sorted({int(pi) for pi, _mcid in marked})
                if dirty_pages:
                    working_index.refresh(pdf_path, pages=dirty_pages)
                else:
                    working_index.path = Path(pdf_path)
                report["glyph_cache_refreshed"] = True
        else:
            report["pdf_modified"] = False
            if working_index is not None:
                # Restore cached glyph data from the original source for marker pages.
                dirty_pages = sorted({int(pi) for pi, _mcid in marked})
                if dirty_pages:
                    working_index.refresh(pdf_path, pages=dirty_pages)
        report["pdf"] = str(pdf_path)
        return report
    finally:
        shutil.rmtree(tmp_dir, ignore_errors=True)


# =============================================================================
# TEXT-COVERAGE MEASURE (used by the Tier-1 safety net and the run summary)
# =============================================================================
def measure_text_coverage(pdf_path, glyph_index=None):
    """Visible glyph coverage. Pass glyph_index to avoid reparsing unchanged pages."""
    out = {"visible": 0, "tagged": 0, "artifact": 0, "untagged": 0}
    owners = set()
    with pikepdf.Pdf.open(pdf_path) as pdf:
        root = pdf.Root.get("/StructTreeRoot")
        tree = _link_flatten_parent_tree(root.get("/ParentTree")) if _is_pdf_dictionary(root) else {}
        for pi, page in enumerate(pdf.pages):
            _check_stage_deadline()
            sp = page.obj.get("/StructParents")
            arr = tree.get(int(sp)) if sp is not None else None
            if isinstance(arr, pikepdf.Array):
                for m, o in enumerate(arr):
                    if _note_is_struct_elem(o):
                        owners.add((pi, m))
    if glyph_index is None:
        glyph_index = _GlyphIndex(pdf_path)
    for pi in range(glyph_index.page_count):
        _check_stage_deadline()
        for c in glyph_index.page_chars.get(pi, ()):
            if not _t1_visible(c):
                continue
            out["visible"] += 1
            m = c.get("mcid")
            if m is not None and (pi, int(m)) in owners:
                out["tagged"] += 1
            elif c.get("tag") == "Artifact":
                out["artifact"] += 1
            else:
                out["untagged"] += 1
    return out


def _coverage_line(cov):
    vis = max(cov.get("visible", 0), 1)
    return (f"tagged {cov.get('tagged', 0)}/{cov.get('visible', 0)} glyphs ({100 * cov.get('tagged', 0) / vis:.1f}%)"
            f" | artifact {cov.get('artifact', 0)} | untagged {cov.get('untagged', 0)}")



def _post_save_stage_report_files(pdf_stem, reports_dir):
    """Return the actual filenames produced by Tier-1 stages.

    The rescue worker writes ``*_tier1_rescue_report.json`` (not the public
    stage key ``rescue_artifacted_text``). Keep the mapping centralized so
    review findings are not silently lost by a naming mismatch.
    """
    reports_dir = Path(reports_dir)
    return [
        ("running_artifacts", f"{pdf_stem}_tier1_running_artifacts_report.json"),
        ("rescue_artifacted_text", f"{pdf_stem}_tier1_rescue_report.json"),
        ("figures", f"{pdf_stem}_tier1_figures_report.json"),
        ("headings", f"{pdf_stem}_tier1_headings_report.json"),
        ("lists", f"{pdf_stem}_tier1_lists_report.json"),
        ("tables", f"{pdf_stem}_tier1_tables_report.json"),
        ("abbreviations", f"{pdf_stem}_tier1_abbreviations_report.json"),
    ]


def _make_unique_run_dir(output_root, now=None):
    """Atomically create a unique run directory without overwriting prior runs."""
    output_root = Path(output_root)
    timestamp = (now or datetime.now()).strftime("run_%Y%m%d_%H%M%S_%f")
    suffix = 0
    while True:
        name = timestamp if suffix == 0 else f"{timestamp}_{suffix:02d}"
        candidate = output_root / name
        try:
            candidate.mkdir(parents=True, exist_ok=False)
            return candidate
        except FileExistsError:
            suffix += 1


def _collect_post_save_stage_findings(pdf_path, reports_dir):
    """Read review/warning findings from every Tier-1 stage report that exists."""
    pdf_path, reports_dir = Path(pdf_path), Path(reports_dir)
    stage_reviews, stage_warnings = [], []
    for stage_name, stage_filename in _post_save_stage_report_files(pdf_path.stem, reports_dir):
        stage_path = reports_dir / stage_filename
        if not stage_path.is_file():
            continue
        try:
            stage_report = json.loads(stage_path.read_text(encoding="utf-8"))
            for item in stage_report.get("review", []) or []:
                stage_reviews.append({"stage": stage_name, "finding": item})
            for item in stage_report.get("warnings", []) or []:
                stage_warnings.append({"stage": stage_name, "finding": item})
        except Exception as exc:
            stage_reviews.append({"stage": stage_name,
                                  "finding": f"Could not parse stage review report: {type(exc).__name__}: {exc}"})
    return stage_reviews, stage_warnings

def _classify_post_save_qa_status(critical_failures, manual_review_required, warnings):
    """Classify QA without rejecting or withholding a generated PDF candidate."""
    if critical_failures or manual_review_required or warnings:
        return "manual_review_required"
    return "passed"


def audit_accessibility_post_save(pdf_path, reports_dir, glyph_index=None):
    """Reopen the final PDF and run structural + semantic accessibility checks.

    ``glyph_index`` should be built once after all content-changing stages and
    reused by text coverage, structure semantics, and TOC validation.


    This is an automated preflight, not a substitute for PAC/veraPDF/Acrobat and
    assistive-technology testing. Critical PDF-structure failures are separated
    from issues requiring human review.
    """
    pdf_path, reports_dir = Path(pdf_path), Path(reports_dir)
    reports_dir.mkdir(parents=True, exist_ok=True)
    result = {
        "pdf": str(pdf_path), "audit_version": "1.5.9", "status": "started",
        "critical_failures": [], "manual_review_required": [], "warnings": [],
        "checks": {}, "summary": {},
    }

    # 1. Existing MCID/ParentTree audit, including detailed file-backed evidence.
    try:
        integrity_counts = audit_tag_integrity(pdf_path, reports_dir)
        detail_path = reports_dir / f"{pdf_path.stem}_tag_integrity.json"
        integrity_details = json.loads(detail_path.read_text(encoding="utf-8")) if detail_path.is_file() else {}
        result["checks"]["tag_integrity"] = {"counts": integrity_counts, "details_report": str(detail_path)}
        for key in ("missing_struct_tree", "tag_points_to_missing_content", "content_without_tag",
                    "duplicate_owner", "parenttree_mismatch"):
            count = integrity_counts.get(key, 0)
            if count:
                result["critical_failures"].append({
                    "check": "tag_integrity", "issue": key, "count": count,
                    "evidence": integrity_details.get(key, [])[:100],
                })
        if integrity_counts.get("empty_tags", 0):
            result["warnings"].append({"check": "tag_integrity", "issue": "empty_structure_elements",
                                       "count": integrity_counts["empty_tags"],
                                       "evidence": integrity_details.get("empty_tags", [])[:100]})
        if integrity_counts.get("empty_marked_content", 0):
            result["warnings"].append({"check": "tag_integrity", "issue": "empty_marked_content",
                                       "count": integrity_counts["empty_marked_content"]})
    except Exception as exc:
        result["critical_failures"].append({"check": "tag_integrity", "issue": "audit_exception",
                                             "error": f"{type(exc).__name__}: {exc}"})
        integrity_counts, integrity_details = {}, {}

    # 2. Text glyph coverage, metadata, structure semantics and annotation associations.
    try:
        coverage = measure_text_coverage(pdf_path, glyph_index=glyph_index)
        result["checks"]["text_coverage"] = coverage
        if coverage.get("untagged", 0):
            result["critical_failures"].append({"check": "text_coverage", "issue": "visible_text_neither_tagged_nor_artifact",
                                                 "count": coverage["untagged"]})
        if coverage.get("visible", 0):
            result["summary"]["tagged_glyph_percent"] = round(100 * coverage.get("tagged", 0) / coverage["visible"], 2)
            result["summary"]["artifact_glyph_percent"] = round(100 * coverage.get("artifact", 0) / coverage["visible"], 2)
    except Exception as exc:
        coverage = {"error": f"{type(exc).__name__}: {exc}"}
        result["checks"]["text_coverage"] = coverage
        result["critical_failures"].append({"check": "text_coverage", "issue": "audit_exception", "error": coverage["error"]})

    try:
        with pikepdf.Pdf.open(pdf_path) as pdf:
            root = pdf.Root.get("/StructTreeRoot")
            parent_tree = _link_flatten_parent_tree(root.get("/ParentTree")) if _is_pdf_dictionary(root) else {}
            page_lookup = {_note_obj_key(page.obj): i for i, page in enumerate(pdf.pages)}
            doc = _T1Doc(pdf, pdf_path, glyph_index=glyph_index) if _is_pdf_dictionary(root) else None
            roles = Counter()
            id_owners = defaultdict(list)
            nodes = doc.walk() if doc is not None else []
            role_by_key = {}
            for elem, parent in nodes:
                role = doc.role(elem)
                roles[role] += 1
                role_by_key[_note_obj_key(elem)] = role
                elem_id = _tbl_id_text(elem.get("/ID"))
                if elem_id:
                    id_owners[elem_id].append(elem)

            duplicate_ids = {k: len(v) for k, v in id_owners.items() if len(v) > 1}
            if duplicate_ids:
                result["manual_review_required"].append({"check": "structure_ids", "issue": "duplicate_structure_ids",
                                                          "ids": duplicate_ids})

            # Document-level metadata.
            lang = root.get("/Lang") if _is_pdf_dictionary(root) else None
            title = None
            try:
                title = pdf.docinfo.get("/Title")
            except Exception:
                pass
            mark_info = pdf.Root.get("/MarkInfo")
            marked = bool(mark_info.get("/Marked", False)) if _is_pdf_dictionary(mark_info) else False
            metadata_check = {"language": str(lang) if lang is not None else None,
                              "title": str(title) if title is not None else None,
                              "marked": marked}
            result["checks"]["document_metadata"] = metadata_check
            if lang is None or not str(lang).strip():
                result["manual_review_required"].append({"check": "document_metadata", "issue": "document_language_missing"})
            if title is None or not str(title).strip():
                result["manual_review_required"].append({"check": "document_metadata", "issue": "document_title_missing"})
            viewer_prefs = pdf.Root.get("/ViewerPreferences")
            display_title = bool(viewer_prefs.get("/DisplayDocTitle", False)) if _is_pdf_dictionary(viewer_prefs) else False
            metadata_check["display_doc_title"] = display_title
            if not display_title:
                result["manual_review_required"].append({"check": "document_metadata", "issue": "viewer_display_doc_title_not_true"})
            if not marked:
                result["critical_failures"].append({"check": "document_metadata", "issue": "markinfo_marked_not_true"})

            # A tagged document should have a Document structure element and all
            # custom roles should resolve through RoleMap to a standard role.
            standard_roles = {
                "Document", "DocumentFragment", "Part", "Div", "BlockQuote", "Caption",
                "TOC", "TOCI", "Index", "NonStruct", "Private", "P", "H", "H1", "H2", "H3", "H4", "H5", "H6",
                "L", "LI", "Lbl", "LBody", "Table", "TR", "TH", "TD", "THead", "TBody", "TFoot",
                "Span", "Quote", "Note", "Reference", "BibEntry", "Code", "Link", "Annot", "Ruby",
                "Warichu", "Figure", "Formula", "Form", "Title",
            }
            document_nodes = [e for e, _p in nodes if doc.role(e) == "Document"]
            if not document_nodes:
                result["manual_review_required"].append({"check": "structure_root", "issue": "Document_structure_element_missing"})
            custom_roles = []
            forbidden_art_sect_roles = []
            for elem, _parent in nodes:
                raw_role = str(elem.get("/S", "")).lstrip("/")
                mapped_role = str(doc.role(elem)).lstrip("/")
                if raw_role in {"Art", "Sect"} or mapped_role in {"Art", "Sect"}:
                    forbidden_art_sect_roles.append({"object": _note_obj_key(elem), "role": raw_role,
                                                     "resolved_role": mapped_role})
                if mapped_role not in standard_roles:
                    custom_roles.append({"object": _note_obj_key(elem), "role": raw_role,
                                         "resolved_role": mapped_role})
            if forbidden_art_sect_roles:
                result["critical_failures"].append({
                    "check": "structure_roles", "issue": "forbidden_art_sect_roles_present",
                    "items": forbidden_art_sect_roles[:100], "count": len(forbidden_art_sect_roles),
                })
            if custom_roles:
                result["manual_review_required"].append({"check": "structure_roles", "issue": "unmapped_custom_roles",
                                                          "items": custom_roles[:100], "count": len(custom_roles)})
            result["checks"]["structure_root"] = {"document_elements": len(document_nodes),
                                                     "unmapped_custom_roles": len(custom_roles),
                                                     "forbidden_art_sect_roles": len(forbidden_art_sect_roles)}

            # Figures: a Figure must have useful non-placeholder alternative text.
            figures = []
            for elem, _parent in nodes:
                if doc.role(elem) != "Figure":
                    continue
                alt = str(elem.get("/Alt") or "").strip()
                actual = str(elem.get("/ActualText") or "").strip()
                if not alt:
                    info = doc.elem_info(elem)
                    figures.append({"page": (info["page"] + 1) if info else None,
                                    "object": _note_obj_key(elem), "issue": "missing_Alt_entry",
                                    "actualtext_present_but_not_used_as_figure_alt": bool(actual)})
                elif _T1_PLACEHOLDER_ALT.match(alt):
                    figures.append({"page": None, "object": _note_obj_key(elem),
                                    "issue": "placeholder_alt_text", "alt": alt})
            if figures:
                result["manual_review_required"].append({"check": "figures", "issues": figures[:200],
                                                          "count": len(figures)})
            image_occurrences = 0
            images_without_figure_tag = []
            try:
                for page_index in range(len(pdf.pages)):
                    for placement in doc.image_placements(page_index):
                        image_occurrences += 1
                        mcid = placement.get("mcid")
                        owner = doc.owner(page_index, int(mcid)) if mcid is not None else None
                        if not (_note_is_struct_elem(owner) and doc.role(owner) == "Figure"):
                            images_without_figure_tag.append({
                                "page": page_index + 1,
                                "image": placement.get("name"),
                                "kind": placement.get("image_kind", "image"),
                                "current_owner_role": doc.role(owner) if _note_is_struct_elem(owner) else None,
                                "inside_artifact": bool(placement.get("inside_artifact")),
                            })
            except Exception as image_audit_exc:
                result["warnings"].append({"check": "figures", "issue": "image_occurrence_audit_incomplete",
                                            "error": f"{type(image_audit_exc).__name__}: {image_audit_exc}"})
            if images_without_figure_tag:
                result["manual_review_required"].append({
                    "check": "figures", "issue": "image_occurrences_without_figure_structure_owner",
                    "count": len(images_without_figure_tag), "items": images_without_figure_tag[:200],
                })
            result["checks"]["figures"] = {"figure_count": roles.get("Figure", 0),
                                             "figures_needing_alt": len(figures),
                                             "image_occurrences": image_occurrences,
                                             "images_without_figure_tag": len(images_without_figure_tag),
                                             "untagged_image_details": images_without_figure_tag[:200]}

            # Tables: validate row/cell structure, grid spans, headers, and header references.
            tables = []
            for elem, _parent in nodes:
                if doc.role(elem) != "Table":
                    continue
                item = {"object": _note_obj_key(elem), "issues": []}
                rows = _tbl_find_rows(elem)
                item["row_count"] = len(rows)
                if not rows:
                    item["issues"].append("table_has_no_rows")
                try:
                    records, _occupied, row_widths, regular, grid_warnings = _tbl_build_grid(rows)
                    item["logical_row_widths"] = row_widths
                    item["regular_grid"] = regular
                    item["grid_warnings"] = grid_warnings[:25]
                    for rec in records:
                        rec["id"] = _tbl_id_text(rec["elem"].get("/ID"))
                    headers = [r for r in records if r["role"] == "/TH"]
                    item["header_cell_count"] = len(headers)
                    item["data_cell_count"] = sum(1 for r in records if r["role"] == "/TD")
                    if not records:
                        item["issues"].append("table_has_no_cells")
                    if not headers:
                        item["issues"].append("table_has_no_TH_cells")
                    header_ids = {r["id"] for r in headers if r.get("id")}
                    positional_simple = all(r["row"] == 0 or r["col"] == 0 for r in headers)
                    has_existing_headers = any((_tbl_get_attr_dict(r["elem"]) or {}).get("/Headers") is not None
                                                for r in records)
                    complex_layout = (any(r["rowspan"] > 1 or r["colspan"] > 1 for r in records)
                                      or not positional_simple or not regular or has_existing_headers)
                    for rec in records:
                        cell = rec["elem"]
                        attrs = _tbl_get_attr_dict(cell)
                        scope = attrs.get("/Scope") if attrs is not None else None
                        headers_attr = attrs.get("/Headers") if attrs is not None else None
                        if rec["role"] == "/TH":
                            if complex_layout and not _tbl_id_text(cell.get("/ID")):
                                item["issues"].append(f"TH r{rec['row']+1}c{rec['col']+1} missing /ID")
                            if not complex_layout and scope is None:
                                item["issues"].append(f"TH r{rec['row']+1}c{rec['col']+1} missing Scope")
                            elif scope is not None and str(scope).lstrip("/") not in ("Row", "Column", "Both"):
                                item["issues"].append(f"TH r{rec['row']+1}c{rec['col']+1} has invalid Scope {scope}")
                        elif rec["role"] == "/TD" and complex_layout:
                            header_values = [_tbl_id_text(v) for v in headers_attr] if isinstance(headers_attr, pikepdf.Array) else []
                            if not header_values:
                                item["issues"].append(f"TD r{rec['row']+1}c{rec['col']+1} missing /Headers")
                            invalid = [v for v in header_values if v not in header_ids]
                            if invalid:
                                item["issues"].append(f"TD r{rec['row']+1}c{rec['col']+1} references unknown headers {invalid}")
                    if grid_warnings:
                        item["issues"].append("irregular_table_grid_or_span_warnings")
                except Exception as exc:
                    item["issues"].append(f"table_grid_audit_failed: {type(exc).__name__}: {exc}")
                if item["issues"]:
                    tables.append(item)
            if tables:
                result["manual_review_required"].append({"check": "tables", "issues": tables[:100], "count": len(tables)})
            result["checks"]["tables"] = {"table_count": roles.get("Table", 0),
                                           "tables_with_issues": len(tables),
                                           "pass": len(tables) == 0}

            # If table-cell P unwrapping is enabled, verify the saved PDF itself
            # rather than trusting the stage counter. Only direct P children of
            # TH/TD are included because those are the wrappers this option owns.
            remaining_cell_paragraphs = []
            for elem, _parent in nodes:
                cell_role = doc.role(elem)
                if cell_role not in ("TH", "TD"):
                    continue
                for child in _tbl_struct_children(elem):
                    if doc.role(child) == "P":
                        cell_info = doc.elem_info(elem)
                        remaining_cell_paragraphs.append({
                            "cell": _note_obj_key(elem),
                            "cell_role": cell_role,
                            "page": (cell_info.get("page") + 1) if cell_info and cell_info.get("page") is not None else None,
                            "paragraph": _note_obj_key(child),
                        })
            result["checks"]["table_cell_paragraphs"] = {
                "unwrap_enabled": _table_cell_paragraph_unwrap_enabled(),
                "remaining_direct_P_wrappers": len(remaining_cell_paragraphs),
                "items": remaining_cell_paragraphs[:200],
            }
            if _table_cell_paragraph_unwrap_enabled() and remaining_cell_paragraphs:
                result["manual_review_required"].append({
                    "check": "table_cell_paragraphs",
                    "issue": "P_wrappers_remain_after_unwrap_enabled",
                    "count": len(remaining_cell_paragraphs),
                    "items": remaining_cell_paragraphs[:200],
                })

            # Lists: LI must contain an LBody; Lbl is optional but reported when labels are absent.
            list_issues = []
            for elem, _parent in nodes:
                if doc.role(elem) != "L":
                    continue
                for li in _tbl_struct_children(elem):
                    if doc.role(li) != "LI":
                        continue
                    child_roles = [doc.role(ch) for ch in _tbl_struct_children(li)]
                    if "LBody" not in child_roles:
                        list_issues.append({"list": _note_obj_key(elem), "li": _note_obj_key(li),
                                            "issue": "LI_missing_LBody", "children": child_roles})
            if list_issues:
                result["manual_review_required"].append({"check": "lists", "issues": list_issues[:100],
                                                          "count": len(list_issues)})
            result["checks"]["lists"] = {"list_count": roles.get("L", 0), "list_item_count": roles.get("LI", 0),
                                           "issues": len(list_issues)}

            # Heading hierarchy in structure-tree order. Skips are a review finding, not
            # automatically repaired because heading levels can reset at document parts.
            heading_sequence = []
            for elem, _parent in nodes:
                role = doc.role(elem)
                if role in _T1_HEADING_ROLES:
                    info = doc.elem_info(elem)
                    heading_sequence.append({"role": role, "level": 1 if role == "H" else int(role[1]),
                                             "text": info.get("text", "")[:180] if info else "",
                                             "page": info["page"] + 1 if info else None})
            heading_jumps = []
            previous = None
            for item in heading_sequence:
                if previous is not None and item["level"] > previous["level"] + 1:
                    heading_jumps.append({"previous": previous, "current": item})
                previous = item
            if heading_jumps:
                result["manual_review_required"].append({"check": "headings", "issue": "skipped_heading_levels",
                                                          "items": heading_jumps[:100], "count": len(heading_jumps)})
            h1_count = sum(1 for heading in heading_sequence if heading["role"] == "H1")
            if h1_count != 1:
                result["manual_review_required"].append({
                    "check": "headings",
                    "issue": "document_must_have_exactly_one_H1",
                    "h1_count": h1_count,
                    "first_heading": heading_sequence[0] if heading_sequence else None,
                })
            result["checks"]["headings"] = {"heading_count": len(heading_sequence),
                                               "h1_count": h1_count,
                                               "exactly_one_h1": h1_count == 1,
                                               "level_counts": dict(Counter(h["role"] for h in heading_sequence)),
                                               "skipped_level_jumps": len(heading_jumps)}

            # Reading order: detect clear vertical reversals among direct block siblings.
            # This is intentionally advisory because columns and sidebars need human context.
            reading_issues = []
            block_roles = _T1_HEADING_ROLES | {"P", "Figure", "Table", "L", "BlockQuote", "Caption", "Note"}
            container_roles = {"Document", "DocumentFragment", "Part", "Art", "Sect", "Div", "NonStruct", "Aside", "BlockQuote"}
            for parent, _parent_parent in nodes:
                if doc.role(parent) not in container_roles:
                    continue
                previous = None
                for child in _tbl_struct_children(parent):
                    role = doc.role(child)
                    if role not in block_roles:
                        continue
                    info = doc.elem_info(child)
                    if not info:
                        continue
                    page_no = info["page"]
                    current = {"page": page_no + 1, "top": float(info["top"]), "role": role,
                               "text": str(info.get("text", ""))[:100], "object": _note_obj_key(child)}
                    if previous and previous["page"] == current["page"]:
                        size = max(float(info.get("size", 10) or 10), 8.0)
                        if current["top"] < previous["top"] - max(18.0, 1.8 * size):
                            reading_issues.append({"parent_role": doc.role(parent), "previous": previous,
                                                   "current": current,
                                                   "reason": "structure sibling order moves substantially upward on the same page"})
                    previous = current
            if reading_issues:
                result["manual_review_required"].append({"check": "reading_order", "issues": reading_issues[:100],
                                                          "count": len(reading_issues)})
            result["checks"]["reading_order"] = {"clear_vertical_reversals": len(reading_issues),
                                                    "method": "same-page direct-block sibling geometry heuristic; advisory"}

            # Link annotations: StructParent -> ParentTree Link element -> matching OBJR,
            # plus meaningful visible link text or an accessible name.
            link_issues = []
            link_count = 0
            seen_structparents = {}
            for pi, page in enumerate(pdf.pages):
                annots = page.obj.get("/Annots")
                if not isinstance(annots, pikepdf.Array):
                    continue
                for annot in annots:
                    if not _is_pdf_dictionary(annot) or str(annot.get("/Subtype", "")) != "/Link":
                        continue
                    link_count += 1
                    xref = int(tuple(getattr(annot, "objgen", (0, 0)))[0] or 0)
                    issues = []
                    link_alt_issue = None
                    key = annot.get("/StructParent")
                    elem = None
                    if key is None:
                        issues.append("annotation_missing_StructParent")
                    else:
                        try:
                            key_int = int(key)
                            if key_int in seen_structparents:
                                issues.append(f"duplicate_StructParent_key_also_used_by_xref_{seen_structparents[key_int]}")
                            seen_structparents[key_int] = xref
                            elem = parent_tree.get(key_int)
                        except Exception:
                            elem = None
                    if not _note_is_struct_elem(elem):
                        issues.append("ParentTree_does_not_map_annotation_to_structure_element")
                    else:
                        if doc.role(elem) != "Link":
                            issues.append(f"annotation_maps_to_{doc.role(elem)}_instead_of_Link")
                        if not _link_elem_contains_annotation(elem, annot):
                            issues.append("Link_structure_element_missing_matching_OBJR")
                        refs = []
                        _note_collect_mcrs(elem, _struct_effective_page(elem), doc.index_of_key, refs)
                        glyphs = [c for rpi, mcid in refs if rpi == pi
                                  for c in doc.chars.get((rpi, mcid), []) if _t1_visible(c)]
                        if str(elem.get("/Alt") or "").strip():
                            link_alt_issue = {"page": pi + 1, "xref": xref,
                                              "issue": "Link_StructElem_uses_Alt_instead_of_annotation_Contents"}
                        link_description = str(annot.get("/Contents") or "").strip()
                        accessible = link_description or str(elem.get("/ActualText") or "").strip()
                        if not glyphs and not accessible:
                            issues.append("Link_has_no_visible_text_MCIDs_or_accessible_name_in_annotation_Contents")
                    dest_ok, dest_error = _link_audit_annotation_destination(pdf, annot, page_lookup)
                    if not dest_ok:
                        issues.append("invalid_or_missing_destination: " + str(dest_error))
                    if link_alt_issue:
                        result["manual_review_required"].append({"check": "link_alternate_description", **link_alt_issue})
                    if issues:
                        link_issues.append({"page": pi + 1, "xref": xref, "issues": issues})
            result["checks"]["links"] = {"link_annotation_count": link_count, "issues": len(link_issues)}
            if link_issues:
                result["critical_failures"].append({"check": "links", "issues": link_issues[:200],
                                                     "count": len(link_issues)})

            # Interactive form widgets need a usable field name, tooltip and
            # structure/OBJR association. They are not silently accepted merely
            # because the page content itself has a StructTreeRoot.
            widget_issues = []
            widget_critical_issues = []
            widget_count = 0
            for pi, page in enumerate(pdf.pages):
                annots = page.obj.get("/Annots")
                if not isinstance(annots, pikepdf.Array):
                    continue
                for annot in annots:
                    if not _is_pdf_dictionary(annot) or str(annot.get("/Subtype", "")) != "/Widget":
                        continue
                    widget_count += 1
                    field = annot
                    names, tooltip = [], None
                    for _depth in range(32):
                        if field.get("/T") is not None:
                            names.append(str(field.get("/T")))
                        if tooltip is None and field.get("/TU") is not None:
                            tooltip = str(field.get("/TU")).strip()
                        parent = field.get("/Parent")
                        if not _is_pdf_dictionary(parent):
                            break
                        field = parent
                    full_name = ".".join(reversed(names))
                    issues = []
                    structure_issues = []
                    if not full_name.strip():
                        issues.append("form_field_name_missing")
                    if not tooltip:
                        issues.append("form_field_tooltip_missing")
                    key = annot.get("/StructParent")
                    form_elem = None
                    if key is None:
                        structure_issues.append("widget_missing_StructParent")
                    else:
                        try:
                            form_elem = parent_tree.get(int(key))
                        except Exception:
                            form_elem = None
                    if not _note_is_struct_elem(form_elem):
                        structure_issues.append("widget_not_mapped_to_structure_element")
                    else:
                        if doc.role(form_elem) not in ("Form", "Annot"):
                            structure_issues.append(f"widget_mapped_to_{doc.role(form_elem)}_instead_of_Form_or_Annot")
                        if not _link_elem_contains_annotation(form_elem, annot):
                            structure_issues.append("widget_structure_element_missing_matching_OBJR")
                    if issues:
                        widget_issues.append({"page": pi + 1, "field_name": full_name or None, "issues": issues})
                    if structure_issues:
                        widget_critical_issues.append({"page": pi + 1, "field_name": full_name or None,
                                                       "issues": structure_issues})
            result["checks"]["form_fields"] = {"widget_count": widget_count,
                                                  "metadata_issues": len(widget_issues),
                                                  "structure_issues": len(widget_critical_issues)}
            if widget_issues:
                result["manual_review_required"].append({"check": "form_fields", "issues": widget_issues[:200],
                                                          "count": len(widget_issues)})
            if widget_critical_issues:
                result["critical_failures"].append({"check": "form_fields", "issues": widget_critical_issues[:200],
                                                     "count": len(widget_critical_issues)})

            # Report actual spaced-abbreviation Span elements in the saved tree.
            spaced_actual_text_spans = []
            spaced_actual_re = re.compile(r"^\(?[A-Z](?:\s+[A-Z]){1,7}\)?$")
            for elem, _parent in nodes:
                if doc.role(elem) != "Span":
                    continue
                actual = str(elem.get("/ActualText") or "").strip()
                if spaced_actual_re.fullmatch(actual):
                    info = doc.elem_info(elem)
                    spaced_actual_text_spans.append({
                        "actual_text": actual,
                        "page": info["page"] + 1 if info else None,
                        "visible_text": info.get("text", "")[:120] if info else "",
                    })
            result["checks"]["abbreviations"] = {
                "spaced_actualtext_span_count": len(spaced_actual_text_spans),
                "examples": spaced_actual_text_spans[:100],
            }

            # Duplicate IDs are reported above; preserve role counts for auditability.
            result["checks"]["structure_roles"] = dict(roles)
    except Exception as exc:
        result["critical_failures"].append({"check": "structure_semantics", "issue": "audit_exception",
                                             "error": f"{type(exc).__name__}: {exc}"})

    # 3. TOC validator runs on the re-opened output PDF and checks visual rows/MCIDs/hierarchy/links.
    try:
        toc = _link_audit_toc_structure(pdf_path, glyph_index=glyph_index)
        result["checks"]["toc"] = toc
        if toc.get("pages_detected", 0) and not toc.get("passed"):
            result["critical_failures"].append({"check": "toc", "issue": "visual_TOC_structure_validation_failed",
                                                 "pages_detected": toc.get("pages_detected"),
                                                 "rows_detected": toc.get("rows_detected"),
                                                 "rows_validated": toc.get("rows_validated"),
                                                 "rows_failed": toc.get("rows_failed", [])[:50],
                                                 "errors": toc.get("errors", [])})
    except Exception as exc:
        result["critical_failures"].append({"check": "toc", "issue": "audit_exception",
                                             "error": f"{type(exc).__name__}: {exc}"})

    # Carry forward uncertainty discovered by the artifact/figure stages. The
    # saved-PDF checks above remain authoritative for structure; these stage
    # reports preserve decisions that cannot be proven from the flattened PDF
    # alone (for example, a suspected OCR layer or caption-derived alt draft).
    stage_reviews, stage_warnings = _collect_post_save_stage_findings(pdf_path, reports_dir)
    if stage_reviews:
        result["manual_review_required"].append({"check": "artifact_and_figure_stage_reviews",
                                                  "items": stage_reviews[:250], "count": len(stage_reviews)})
    if stage_warnings:
        result["warnings"].append({"check": "artifact_and_figure_stage_warnings",
                                    "items": stage_warnings[:250], "count": len(stage_warnings)})

    # Final classification: a writeable/openable PDF is not enough to pass QA.
    result["summary"].update({
        "critical_failure_count": len(result["critical_failures"]),
        "manual_review_item_count": len(result["manual_review_required"]),
        "warning_count": len(result["warnings"]),
    })
    result["status"] = _classify_post_save_qa_status(
        result["critical_failures"], result["manual_review_required"], result["warnings"]
    )
    result["critical_failure_detected"] = bool(result["critical_failures"])
    result["automatic_rejection"] = False
    result["disposition"] = "retain_for_manual_review" if result["status"] != "passed" else "retain_as_passed"
    result["qa_passed"] = result["status"] == "passed"
    out_path = reports_dir / f"{pdf_path.stem}_post_save_accessibility_audit.json"
    result["report_json"] = str(out_path)
    out_path.write_text(json.dumps(result, indent=2, default=str), encoding="utf-8")
    return result


# =============================================================================
# DRIVER (integrity-checked, rolls back any stage that makes things worse)
# =============================================================================
_T1_INTEGRITY_KEYS = ("tag_points_to_missing_content", "duplicate_owner", "parenttree_mismatch")


def _t1_integrity(pdf_path, scratch):
    try:
        return audit_tag_integrity(pdf_path, scratch)
    except Exception as exc:
        return {"error": f"{type(exc).__name__}: {exc}"}


def run_tier1_structure_recognition(pdf_path, reports_dir, glyph_index=None):
    pdf_path, reports_dir = Path(pdf_path), Path(reports_dir)
    scratch = reports_dir / ".tier1_scratch"
    scratch.mkdir(parents=True, exist_ok=True)
    results = {}
    page_count = 0
    try:
        if glyph_index is None:
            with _stage_clock("tier1:glyph_index_initial_build") as timing:
                glyph_index = _GlyphIndex(pdf_path)
                timing["outcome"] = "completed"
        page_count = glyph_index.page_count
    except Exception as exc:
        return {"glyph_index": {"status": "failed", "error": f"{type(exc).__name__}: {exc}"}}

    stages = [
        ("running_artifacts", "ARTIFACT_RUNNING_HEADERS_FOOTERS", artifact_running_headers_footers, True),
        ("rescue_artifacted_text", "RESCUE_ARTIFACTED_BODY_TEXT", rescue_artifacted_body_text, True),
        ("figures", "REMEDIATE_FIGURES", remediate_figures_and_captions, True),
        ("figure_text_grouping", "GROUP_FIGURE_TEXT_IN_SINGLE_FIGURE", group_figure_text_into_single_figure, True),
        ("headings", "NORMALIZE_HEADING_LEVELS", normalize_heading_structure, False),
        ("tables", "DETECT_BORDERLESS_TABLES", detect_borderless_tables, False),
        ("lists", "DETECT_LISTS", detect_lists, False),
        ("abbreviations", "TAG_SPACED_ABBREVIATIONS", tag_spaced_abbreviations, True),
    ]
    for key, flag, func, content_mutating in stages:
        _check_stage_deadline()
        if not _t1_opt(flag, True):
            results[key] = {"status": "disabled"}
            print(f"    {key}: disabled")
            continue
        if key == "headings" and str(_t1_opt("HEADING_MODE", "keep")).lower() == "keep":
            results[key] = {"status": "kept as tagged (HEADING_MODE = keep)"}
            print(f"    {key}: kept as tagged (HEADING_MODE = keep)")
            continue
        backup = pdf_path.with_name(f"{pdf_path.stem}__t1_{key}_backup.pdf")
        shutil.copy2(pdf_path, backup)
        before = _t1_integrity(pdf_path, scratch)
        try:
            cov_before = measure_text_coverage(pdf_path, glyph_index=glyph_index)
        except Exception:
            cov_before = None
        try:
            if key == "rescue_artifacted_text":
                res = func(pdf_path, reports_dir, glyph_index=glyph_index)
            else:
                res = func(pdf_path, reports_dir, glyph_index=glyph_index)
        except StageTimeLimitExceeded as exc:
            res = {"status": "timed_out", "error": str(exc), "rolled_back": True}
        except Exception as exc:
            res = {"status": "failed", "error": f"{type(exc).__name__}: {exc}"}
        if res.get("status") == "completed" and res.get("pdf_modified"):
            changed_pages = sorted(set(res.get("pages_modified") or []))
            if content_mutating:
                # Refresh only the pages explicitly changed by the _T1Doc worker.
                # Rescue's temporary marker pass may add MCIDs outside _T1Doc, so
                # when it cannot supply a page list, refresh the whole index safely.
                try:
                    if res.get("glyph_cache_refreshed"):
                        pass  # this stage refreshed its cache against the committed PDF already
                    elif changed_pages:
                        glyph_index.refresh(pdf_path, pages=[p - 1 for p in changed_pages])
                    else:
                        glyph_index.refresh(pdf_path, pages=None)
                except Exception as exc:
                    res.setdefault("warnings", []).append(
                        f"Glyph cache refresh failed; rebuilt full map: {type(exc).__name__}: {exc}"
                    )
                    glyph_index.refresh(pdf_path, pages=None)
            after = _t1_integrity(pdf_path, scratch)
            worse = {k: (before.get(k), after.get(k)) for k in _T1_INTEGRITY_KEYS
                     if (after.get(k) or 0) > (before.get(k) or 0)}
            if ("error" in after and "error" not in before) or worse:
                res["status"] = "failed"
                res["error"] = f"integrity regression: {worse or after.get('error')}"
            elif cov_before is not None:
                try:
                    cov_after = measure_text_coverage(pdf_path, glyph_index=glyph_index)
                except Exception as exc:
                    cov_after = None
                    res["status"], res["error"] = "failed", f"cached coverage check failed: {exc}"
                if cov_after is not None:
                    res["text_coverage_before"], res["text_coverage_after"] = cov_before, cov_after
                    lost = cov_before["tagged"] - cov_after["tagged"]
                    limit = (float(_t1_opt("TIER1_MAX_ARTIFACT_SHARE", 0.10)) * cov_before["visible"]
                             if key in ("running_artifacts", "figures") else 0)
                    if cov_after["untagged"] > cov_before["untagged"]:
                        res["status"] = "failed"
                        res["error"] = (f"text left untagged: {cov_after['untagged'] - cov_before['untagged']} glyphs")
                    elif lost > limit:
                        res["status"] = "failed"
                        res["error"] = (f"would remove {lost} glyphs from the tags "
                                        f"(allowed {int(limit)}); kept the previous version")
        if res.get("status") in ("failed", "timed_out"):
            shutil.copy2(backup, pdf_path)
            res["rolled_back"] = True
            # The stage timer closes inside _t1_run_stage, before the driver performs
            # its structural/coverage safety check. Update that timer to the final
            # outcome so the workbook records the rollback rather than a false success.
            stage_label = str(res.get("stage") or ("rescue" if key == "rescue_artifacted_text" else key))
            for _timing in reversed(_ACTIVE_STAGE_TIMINGS or []):
                if _timing.get("stage") == f"tier1:{stage_label}":
                    _timing["outcome"] = "timed_out" if res.get("status") == "timed_out" else "rolled_back"
                    _timing["rolled_back"] = True
                    _timing["error"] = str(res.get("error") or "")
                    break
            # Restored source state means cached glyph data for all affected pages
            # is valid again. Refresh the stage's tracked pages, or all as fallback.
            if content_mutating:
                try:
                    pages = sorted(set(res.get("pages_modified") or []))
                    if pages:
                        pages = [p - 1 for p in pages]
                        glyph_index.refresh(pdf_path, pages=pages)
                    else:
                        glyph_index.refresh(pdf_path, pages=None)
                except Exception:
                    glyph_index.refresh(pdf_path, pages=None)
        backup.unlink(missing_ok=True)
        results[key] = res
        counts = {k: v for k, v in res.items() if isinstance(v, int) and not isinstance(v, bool) and v}
        print(f"    {key}: {res.get('status')}{' (ROLLED BACK)' if res.get('rolled_back') else ''} {counts}"
              + (f" | {res.get('error')}" if res.get("error") else ""))
        for item in res.get("review", [])[:15]:
            print("      REVIEW:", item)
        if bool(_t1_opt("DEBUG_VERIFY_GLYPH_CACHE", False)):
            with _stage_clock(f"tier1:{key}:glyph_cache_debug_rebuild", page_count=page_count):
                rebuilt = _GlyphIndex(pdf_path)
                cached = glyph_index.fingerprint()
                full = rebuilt.fingerprint()
                if cached != full:
                    res.setdefault("warnings", []).append(
                        "Glyph cache fingerprint mismatch; replacing cached map with a full rebuild."
                    )
                    glyph_index = rebuilt
                else:
                    res["glyph_cache_debug_match"] = True
    results["glyph_cache"] = {
        "status": "completed", "generation": glyph_index.generation,
        "pages_indexed": len(glyph_index.page_chars),
        "glyphs_indexed": sum(len(v) for v in glyph_index.page_chars.values()),
        "refresh_strategy": "initial full build plus changed-page refreshes",
    }
    shutil.rmtree(scratch, ignore_errors=True)
    return results

# =============================================================================
# DELIVERY FOLDER + IMAGE REVIEW WORKBOOK
# =============================================================================
def _assert_output_folder_is_separate(source, output_root):
    """Reject output paths that would contain or replace the input location."""
    source, output_root = Path(source).resolve(), Path(output_root).resolve()
    if source.is_dir():
        # A dedicated child output folder is supported and skipped during scanning.
        # The output folder must never be the source folder or its parent.
        overlaps = output_root == source or output_root in source.parents
    else:
        # For a single PDF, a child output folder is safe; the file's parent is not.
        overlaps = output_root == source.parent or output_root in source.parents
    if overlaps:
        raise ValueError(
            "OUTPUT_ROOT must be a dedicated delivery folder. It may be a child of the input folder, "
            "but it cannot be the input folder itself or a parent containing the input."
        )


def _clear_delivery_folder(output_root):
    """Remove all existing items from a dedicated delivery folder without following symlinks."""
    output_root = Path(output_root)
    output_root.mkdir(parents=True, exist_ok=True)
    for child in output_root.iterdir():
        try:
            if child.is_symlink() or child.is_file():
                child.unlink()
            elif child.is_dir():
                shutil.rmtree(child)
            else:
                child.unlink(missing_ok=True)
        except Exception as exc:
            raise RuntimeError(f"Could not clean delivery folder item {child}: {exc}") from exc


def _safe_delivery_name(output_root, filename):
    """Choose a non-overwriting delivery filename when cleanup is disabled."""
    output_root = Path(output_root)
    candidate = output_root / filename
    if not candidate.exists():
        return candidate
    stem, suffix = candidate.stem, candidate.suffix
    index = 2
    while True:
        candidate = output_root / f"{stem}_{index}{suffix}"
        if not candidate.exists():
            return candidate
        index += 1


def _inspect_pdf_content_inventory(pdf_path):
    """Count extractable visual/text content occurrences using PyMuPDF."""
    import pymupdf as pymupdf_module
    result = {
        "page_count": 0, "text_blocks": 0, "word_count": 0,
        "image_occurrences": 0, "link_annotations": 0,
        "pages_with_text": 0, "pages_with_images": 0,
    }
    with pymupdf_module.open(str(Path(pdf_path).resolve())) as document:
        result["page_count"] = len(document)
        for page in document:
            text = page.get_text("text") or ""
            blocks = [b for b in page.get_text("blocks") if len(b) > 4 and str(b[4]).strip()]
            words = page.get_text("words") or []
            try:
                images = page.get_image_info(xrefs=True) or []
            except Exception:
                images = []
            try:
                links = page.get_links() or []
            except Exception:
                links = []
            result["text_blocks"] += len(blocks)
            result["word_count"] += len(words)
            result["image_occurrences"] += len(images)
            result["link_annotations"] += len(links)
            if text.strip():
                result["pages_with_text"] += 1
            if images:
                result["pages_with_images"] += 1
    return result


def _safe_metric_call(function, pdf_path):
    """Capture a metrics failure as data so the workbook can disclose the gap."""
    try:
        return function(pdf_path)
    except Exception as exc:
        return {"error": f"{type(exc).__name__}: {exc}"}


def _count_metric(mapping, key):
    mapping = mapping or {}
    if mapping.get("error"):
        return "Not measured"
    value = mapping.get(key, 0)
    try:
        return int(value or 0)
    except Exception:
        return "Not measured"


def _create_remediation_report_workbook(pipeline_result, workbook_path):
    """Create the retained Excel remediation report from measured source/final PDF data."""
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    from openpyxl.worksheet.table import Table, TableStyleInfo
    from openpyxl.utils import get_column_letter

    result = pipeline_result or {}
    workbook_path = Path(workbook_path)
    workbook_path.parent.mkdir(parents=True, exist_ok=True)
    wb = Workbook()
    ws = wb.active
    ws.title = "Summary"
    navy = "203864"
    blue = "D9EAF7"
    pale = "EEF3F8"
    white = "FFFFFF"
    border_color = "D7DEE8"
    thin = Side(style="thin", color=border_color)

    def title(sheet, text, subtitle=None, end_col=4):
        sheet.merge_cells(start_row=1, start_column=1, end_row=1, end_column=end_col)
        c = sheet.cell(1, 1, text)
        c.font = Font(name="Aptos Display", size=16, bold=True, color=white)
        c.fill = PatternFill("solid", fgColor=navy)
        c.alignment = Alignment(vertical="center")
        sheet.row_dimensions[1].height = 30
        if subtitle:
            sheet.merge_cells(start_row=2, start_column=1, end_row=2, end_column=end_col)
            c2 = sheet.cell(2, 1, subtitle)
            c2.font = Font(italic=True, color="526477", size=10)
            c2.alignment = Alignment(wrap_text=True, vertical="center")
            sheet.row_dimensions[2].height = 28

    def header_row(sheet, row, values):
        for col, value in enumerate(values, 1):
            cell = sheet.cell(row, col, value)
            cell.font = Font(bold=True, color=white)
            cell.fill = PatternFill("solid", fgColor=navy)
            cell.alignment = Alignment(wrap_text=True, vertical="center")
            cell.border = Border(bottom=thin)
        sheet.row_dimensions[row].height = 28

    def format_data(sheet, min_row, max_row, min_col, max_col):
        for row in sheet.iter_rows(min_row=min_row, max_row=max_row, min_col=min_col, max_col=max_col):
            for cell in row:
                cell.alignment = Alignment(vertical="top", wrap_text=True)
                cell.border = Border(bottom=thin)
                if cell.row % 2 == 0:
                    cell.fill = PatternFill("solid", fgColor="F7F9FC")

    def add_table(sheet, ref, name):
        if sheet.max_row < 2:
            return
        table = Table(displayName=name, ref=ref)
        table.tableStyleInfo = TableStyleInfo(name="TableStyleMedium2", showRowStripes=True,
                                               showColumnStripes=False, showFirstColumn=False,
                                               showLastColumn=False)
        sheet.add_table(table)
        sheet.freeze_panes = "A2"

    def finish(sheet, widths=None):
        sheet.sheet_view.showGridLines = False
        for col, width in (widths or {}).items():
            sheet.column_dimensions[col].width = width
        sheet.sheet_properties.pageSetUpPr.fitToPage = True

    source_path = result.get("source", "")
    final_path = result.get("output_pdf", "")
    source_tags = result.get("source_tag_metrics") or {}
    final_tags = result.get("final_tag_metrics") or {}
    source_content = result.get("source_content_inventory") or {}
    final_content = result.get("final_content_inventory") or {}
    source_coverage = result.get("source_text_coverage") or {}
    final_coverage = result.get("text_coverage_final") or {}
    form_stats = result.get("form_xobject_processing") or {}
    source_forms = form_stats.get("source_form_inventory") or {}
    preprocessed_forms = form_stats.get("preprocessed_form_inventory") or {}
    final_forms = result.get("final_form_xobject_inventory") or {}
    toc_stats = result.get("link_toc") or {}
    table_stats = result.get("table_remediation") or {}
    merge_stats = result.get("line_content_merge") or {}
    recovery_meta = result.get("tagging_recovery_metadata") or {}
    tier1_stats = result.get("tier1") or {}
    abbreviation_stats = tier1_stats.get("abbreviations") or {}
    qa = result.get("post_save_accessibility_audit") or {}
    qa_summary = qa.get("summary") or {}
    qa_checks = qa.get("checks") or {}
    qa_status = result.get("post_save_accessibility_status", qa.get("status", "not_run"))
    qa_was_run = qa_status in ("passed", "manual_review_required", "rejected")
    figure_audit = qa_checks.get("figures") or {}
    figure_audit_ran = qa_was_run and "figures" in qa_checks
    abbreviation_audit = qa_checks.get("abbreviations") or {}
    final_roles = final_tags.get("role_counts") or {}
    source_roles = source_tags.get("role_counts") or {}
    source_roles_measured = not bool(source_tags.get("error"))
    final_roles_measured = not bool(final_tags.get("error"))

    # Summary dashboard.
    title(ws, "PDF REMEDIATION REPORT", "Measured counts from the source PDF and saved final remediated PDF.", 4)
    summary_rows = [
        ("Source PDF", Path(str(source_path)).name if source_path else "Not recorded"),
        ("Final remediated PDF", Path(str(final_path)).name if final_path else "Not published"),
        ("Pipeline status", result.get("status", "unknown")),
        ("Automated QA status", result.get("post_save_accessibility_status", qa.get("status", "not_run"))),
        ("Tagging engine used", result.get("tagging_engine", "Not recorded")),
        ("Direct tagging recovery attempted", "Yes" if result.get("fallback_attempted") else "No"),
        ("Direct tagging recovery accepted", "Yes" if recovery_meta.get("recovered") else "No"),
        ("Table-cell P wrappers unwrapped", table_stats.get("paragraph_children_unwrapped", "Not measured")),
        ("Table-cell P wrappers transferred to Span", table_stats.get("paragraph_children_unwrapped_as_span", "Not measured")),
        ("Table-cell P wrappers preserved after safety checks", table_stats.get("paragraph_children_unwrap_skipped", "Not measured")),
        ("Table-cell P wrappers remaining", table_stats.get("paragraph_children_preserved", "Not measured")),
        ("Tables with inferred header rows", table_stats.get("tables_with_inferred_header_rows", 0)),
        ("Header cells inferred as TH", table_stats.get("header_cells_inferred", 0)),
        ("Table structure QA", "Pass" if (qa_checks.get("tables") or {}).get("pass") else "Review required"),
        ("Pages", _count_metric(final_content, "page_count") or _count_metric(final_tags, "page_count")),
        ("Extractable text characters", _count_metric(final_tags, "extractable_text_characters")),
        ("Visible glyphs", _count_metric(final_coverage, "visible")),
        ("Tagged glyphs", _count_metric(final_coverage, "tagged")),
        ("Artifact glyphs", _count_metric(final_coverage, "artifact")),
        ("Untagged glyphs", _count_metric(final_coverage, "untagged")),
        ("Structure elements", _count_metric(final_tags, "struct_elements")),
        ("MCID references", _count_metric(final_tags, "mcid_references")),
        ("MCR dictionaries", _count_metric(final_tags, "mcr_dictionaries")),
        ("OBJR references", _count_metric(final_tags, "objr_references")),
        ("Empty structure elements", _count_metric(final_tags, "empty_struct_elements")),
        ("Image occurrences", _count_metric(final_content, "image_occurrences")),
        ("Figure structure tags", _count_metric(final_roles, "Figure")),
        ("Image occurrences without Figure owner", _count_metric(figure_audit, "images_without_figure_tag") if figure_audit_ran else "Not audited"),
        ("Figures missing alternative text", _count_metric(figure_audit, "figures_needing_alt") if figure_audit_ran else "Not audited"),
        ("Link annotations", _count_metric(final_content, "link_annotations")),
        ("Existing link destinations preserved", toc_stats.get("link_destinations_preserved", 0)),
        ("Missing web/email destinations created", toc_stats.get("link_uri_destinations_created", 0)),
        ("Empty/invalid URL destinations repaired", toc_stats.get("link_uri_destinations_repaired", 0)),
        ("Original URI destinations restored from link metadata", toc_stats.get("link_uri_destinations_restored", 0)),
        ("URL annotations created from existing Link tags", toc_stats.get("link_uri_annotations_created_from_existing_tagged_links", 0)),
        ("Link destinations unresolved", len(toc_stats.get("link_destinations_unresolved", []) or [])),
        ("QA critical failures", _count_metric(qa_summary, "critical_failure_count") if qa_was_run else "Not run"),
        ("QA manual review items", _count_metric(qa_summary, "manual_review_item_count") if qa_was_run else "Not run"),
        ("QA warnings", _count_metric(qa_summary, "warning_count") if qa_was_run else "Not run"),
    ]
    header_row(ws, 4, ["Metric", "Measured value", "", ""])
    for row_no, (label, value) in enumerate(summary_rows, 5):
        ws.cell(row_no, 1, label)
        ws.cell(row_no, 2, value)
    format_data(ws, 5, 4 + len(summary_rows), 1, 2)
    finish(ws, {"A": 34, "B": 48, "C": 18, "D": 18})

    # A per-PDF stage ledger makes it possible to verify that every pipeline
    # stage was attempted, and to distinguish completed, disabled, warning,
    # failed, and prerequisite-limited stages without treating them as rejects.
    stage_ws = wb.create_sheet("Stage Execution")
    title(stage_ws, "STAGE EXECUTION LEDGER",
          "One row per remediation stage. A warning or manual-review status does not discard the PDF.", 4)
    header_row(stage_ws, 4, ["#", "Stage", "Status", "Action / details"])
    stage_rows = result.get("stage_execution_ledger") or []
    if not stage_rows:
        stage_rows = [{"stage": "Stage ledger not recorded", "status": "not_available",
                       "action": "Inspect the run log; this report does not prove stage completion."}]
    for row_num, item in enumerate(stage_rows, 5):
        details = item.get("action") or item.get("note") or item.get("error") or ""
        nested = item.get("details")
        if nested and not details:
            if isinstance(nested, dict):
                details = "; ".join(f"{key}: {value}" for key, value in nested.items()
                                     if value not in (None, "", [], {}))
            else:
                details = str(nested)
        if item.get("warnings"):
            warning_text = json.dumps(item.get("warnings"), ensure_ascii=False, default=str)
            details = (str(details) + " | " if details else "") + "Warnings: " + warning_text
        for col_num, value in enumerate([row_num - 4, item.get("stage", ""),
                                         item.get("status", "unknown"), str(details)], 1):
            stage_ws.cell(row_num, col_num, value)
    format_data(stage_ws, 5, 4 + len(stage_rows), 1, 4)
    add_table(stage_ws, f"A4:D{4+len(stage_rows)}", "StageExecutionLedger")
    finish(stage_ws, {"A": 8, "B": 42, "C": 24, "D": 100})

    # Content inventory comparison.
    content_ws = wb.create_sheet("Content Inventory")
    title(content_ws, "CONTENT INVENTORY", "Source PDF compared with the final saved remediated PDF.", 4)
    header_row(content_ws, 4, ["Content metric", "Source PDF", "Final PDF", "Change (Final - Source)"])
    content_keys = [
        ("Pages", "page_count"), ("Text blocks", "text_blocks"), ("Words", "word_count"),
        ("Extractable text characters", "extractable_text_characters"),
        ("Visible glyphs", "visible"), ("Tagged glyphs", "tagged"),
        ("Artifact glyphs", "artifact"), ("Untagged glyphs", "untagged"),
        ("Image occurrences", "image_occurrences"), ("Link annotations", "link_annotations"),
        ("Pages containing text", "pages_with_text"), ("Pages containing images", "pages_with_images"),
    ]
    for r, (label, key) in enumerate(content_keys, 5):
        if key == "extractable_text_characters":
            source_value, final_value = source_tags.get(key), final_tags.get(key)
        elif key in ("visible", "tagged", "artifact", "untagged"):
            source_value, final_value = source_coverage.get(key), final_coverage.get(key)
        else:
            source_value, final_value = source_content.get(key), final_content.get(key)
        if isinstance(source_value, (int, float)) and isinstance(final_value, (int, float)):
            delta = final_value - source_value
        else:
            delta = "Not measured"
        content_ws.cell(r, 1, label)
        content_ws.cell(r, 2, source_value if source_value is not None else "Not measured")
        content_ws.cell(r, 3, final_value if final_value is not None else "Not measured")
        content_ws.cell(r, 4, delta)
    format_data(content_ws, 5, 4 + len(content_keys), 1, 4)
    add_table(content_ws, f"A4:D{4+len(content_keys)}", "ContentInventory")
    finish(content_ws, {"A": 34, "B": 20, "C": 20, "D": 24})

    # Raw structure-role counts, showing pre-existing and final roles.
    tag_ws = wb.create_sheet("Tag Counts")
    title(tag_ws, "STRUCTURE TAG COUNTS", "Counts are taken from the PDF structure tree; role names are the raw /S values.", 4)
    header_row(tag_ws, 4, ["Structure tag (/S)", "Source count", "Final count", "Change"])
    all_roles = sorted(set(source_roles) | set(final_roles), key=str.casefold)
    for r, role in enumerate(all_roles, 5):
        tag_ws.cell(r, 1, role)
        tag_ws.cell(r, 2, _count_metric(source_roles, role) if source_roles_measured else "Not measured")
        tag_ws.cell(r, 3, _count_metric(final_roles, role) if final_roles_measured else "Not measured")
        tag_ws.cell(r, 4, f"=C{r}-B{r}" if source_roles_measured and final_roles_measured else "Not measured")
    if all_roles:
        total_row = 5 + len(all_roles)
        tag_ws.cell(total_row, 1, "TOTAL STRUCTURE ELEMENTS")
        tag_ws.cell(total_row, 2, f"=SUM(B5:B{total_row-1})" if source_roles_measured else "Not measured")
        tag_ws.cell(total_row, 3, f"=SUM(C5:C{total_row-1})" if final_roles_measured else "Not measured")
        tag_ws.cell(total_row, 4, f"=C{total_row}-B{total_row}" if source_roles_measured and final_roles_measured else "Not measured")
        for c in range(1, 5):
            tag_ws.cell(total_row, c).font = Font(bold=True)
            tag_ws.cell(total_row, c).fill = PatternFill("solid", fgColor=blue)
        data_end = total_row
    else:
        note = ("Final structure-role counts could not be measured; see QA Findings."
                if not final_roles_measured else "No structure-role tags were present in the readable structure tree.")
        tag_ws.cell(5, 1, note)
        data_end = 5
    format_data(tag_ws, 5, data_end, 1, 4)
    if all_roles:
        add_table(tag_ws, f"A4:D{4+len(all_roles)}", "StructureTagCounts")
    finish(tag_ws, {"A": 30, "B": 18, "C": 18, "D": 18})

    # TOC and list tag details.
    toc_ws = wb.create_sheet("TOC & Lists")
    title(toc_ws, "TOC, LISTS & HEADINGS", "Final counts come from the saved structure tree. Stage counters are shown separately.", 3)
    header_row(toc_ws, 4, ["Element / metric", "Final or stage count", "Source / interpretation"])
    role_count = lambda role: (_count_metric(final_roles, role) if final_roles_measured else "Not measured")
    final_toci = role_count("TOCI")
    stage_toci = _count_metric(toc_stats, "toc_entries_tagged")
    toc_delta = (final_toci - stage_toci) if isinstance(final_toci, int) and isinstance(stage_toci, int) else "Not comparable"
    toc_rows = [
        ("TOC containers (TOC)", role_count("TOC"), "Actual /S=TOC elements in final structure tree"),
        ("TOC items (TOCI)", final_toci, "Actual /S=TOCI elements in final structure tree"),
        ("TOC entries tagged by TOC stage", stage_toci, "Stage report counter; not a substitute for final TOCI count"),
        ("Final TOCI count minus TOC stage count", toc_delta, "Diagnostic difference only; investigate when the counts differ"),
        ("TOC pages tagged by stage", ", ".join(map(str, toc_stats.get("toc_pages_tagged", []))) if isinstance(toc_stats.get("toc_pages_tagged"), (list, tuple)) else str(toc_stats.get("toc_pages_tagged", "Not reported")), "TOC remediation stage"),
        ("TOC link annotations created", _count_metric(toc_stats, "toc_link_annotations_created"), "Created by TOC stage"),
        ("Unresolved TOC destinations", len(toc_stats.get("toc_destinations_unresolved", []) or []), "TOC stage unresolved-target list"),
        ("Link tags (Link)", role_count("Link"), "Actual /S=Link elements in final structure tree"),
        ("Reference tags (Reference)", role_count("Reference"), "Actual /S=Reference elements in final structure tree"),
        ("List containers (L)", role_count("L"), "Actual /S=L elements in final structure tree"),
        ("List items (LI)", role_count("LI"), "Actual /S=LI elements in final structure tree"),
        ("List labels (Lbl)", role_count("Lbl"), "Actual /S=Lbl elements in final structure tree"),
        ("List bodies (LBody)", role_count("LBody"), "Actual /S=LBody elements in final structure tree"),
        ("Abbreviation Span tags with spaced ActualText (saved tree)",
         abbreviation_audit.get("spaced_actualtext_span_count", "Not measured"),
         "Actual /S=Span elements with spaced uppercase /ActualText in the saved PDF"),
        ("Abbreviation spans added by remediation stage",
         abbreviation_stats.get("abbreviation_spans_added", "Not measured"),
         "Stage counter; a separate measure from final saved-tree Span elements"),
        ("Abbreviation candidates skipped for safety",
         len(abbreviation_stats.get("skipped", []) or []),
         "Candidate runs left unchanged when the original MCID could not be safely split"),
    ]
    for role in ("H", "H1", "H2", "H3", "H4", "H5", "H6"):
        toc_rows.append((f"Heading tags ({role})", role_count(role), "Actual structure-tree count"))
    for r, row in enumerate(toc_rows, 5):
        for c, value in enumerate(row, 1):
            toc_ws.cell(r, c, value)
    format_data(toc_ws, 5, 4 + len(toc_rows), 1, 3)
    add_table(toc_ws, f"A4:C{4+len(toc_rows)}", "TocListCounts")
    finish(toc_ws, {"A": 34, "B": 25, "C": 66})

    # Table-cell paragraph unwrapping and paragraph-continuity evidence.
    table_ws = wb.create_sheet("Table Cell Structure")
    title(table_ws, "TABLE CELL STRUCTURE & PARAGRAPH CONTINUITY",
          "Shows whether table-cell P wrappers were actually removed and whether adjacent MCID fragments were merged first.", 4)
    header_row(table_ws, 4, ["Metric", "Count / status", "Interpretation", "Evidence"])
    table_rows = [
        ("Table remediation status", table_stats.get("status", "Not run"),
         "Status returned by the saved-PDF table remediation stage.", table_stats.get("error", "")),
        ("Tagged tables inspected", table_stats.get("tagged_tables_found", "Not measured"),
         "Number of /Table elements traversed in the saved structure tree.", ""),
        ("Rows inspected", table_stats.get("rows_checked", "Not measured"),
         "Number of /TR elements inspected.", ""),
        ("Cells inspected", table_stats.get("cells_checked", "Not measured"),
         "Number of /TH and /TD cells inspected.", ""),
        ("P wrappers unwrapped", table_stats.get("paragraph_children_unwrapped", "Not measured"),
         "Direct /P children removed from table cells.", ""),
        ("P wrappers converted to Span", table_stats.get("paragraph_children_unwrapped_as_span", "Not measured"),
         "P-level semantic properties preserved on a /Span after removing /P.", ""),
        ("P wrappers skipped for safety", table_stats.get("paragraph_children_unwrap_skipped", "Not measured"),
         "P wrappers retained because an MCID/Form/ParentTree relationship could not safely be reassigned.", ""),
        ("P wrappers remaining", table_stats.get("paragraph_children_preserved", "Not measured"),
         "Direct /P children still present in TH/TD after the stage.", ""),
        ("Paragraph MCID fragments merged", merge_stats.get("tags_merged", "Not measured"),
         "Adjacent same-role marked-content containers merged while the P boundary still existed.", ""),
        ("Paragraph containers removed", merge_stats.get("containers_removed", "Not measured"),
         "Duplicate BDC/EMC wrappers removed during paragraph reconstruction.", ""),
        ("Paragraph runs left split", merge_stats.get("skipped_runs", "Not measured"),
         "Runs not merged because a semantic or paint boundary was encountered.", ""),
        ("Table-cell P unwrapping mode", table_stats.get("paragraph_unwrap_mode", "Not reported"),
         "Selected table-cell paragraph policy.", ""),
        ("Visual table candidates", table_stats.get("visual_table_candidate_count", "Not measured"),
         "Geometric table regions detected independently of structure-tree tables.", ""),
        ("Visual header text recovered", table_stats.get("visual_header_text_cells_recovered", 0),
         "Missing first-row table-cell text filled from a same-page visual grid; conflicting nonempty tagged text is never overwritten.",
         json.dumps(table_stats.get("visual_header_candidate_matches", []), ensure_ascii=False, default=str)),
        ("Tables with inferred header rows", table_stats.get("tables_with_inferred_header_rows", 0),
         "Existing /Table structures where a text-recognized first row was promoted from /TD to /TH.",
         json.dumps(table_stats.get("header_inference_details", []), ensure_ascii=False, default=str)),
        ("Header cells inferred as TH", table_stats.get("header_cells_inferred", 0),
         "Header cells promoted in place without changing their MCID or ParentTree ownership.", ""),
        ("Table structure QA", "Pass" if (qa_checks.get("tables") or {}).get("pass") else "Review required",
         "Pass means the saved PDF has no table-structure findings in the post-save audit.",
         json.dumps(qa_checks.get("tables", {}), ensure_ascii=False, default=str)),
    ]
    for r, row in enumerate(table_rows, 5):
        for c, value in enumerate(row, 1):
            table_ws.cell(r, c, value)
    format_data(table_ws, 5, 4 + len(table_rows), 1, 4)
    add_table(table_ws, f"A4:D{4+len(table_rows)}", "TableCellStructureMetrics")
    detail_start = 23
    header_row(table_ws, detail_start, ["Detail type", "Table", "Row / cell", "Issue / evidence"])
    table_detail_rows = []
    for item in table_stats.get("tables_requiring_manual_review", []) or []:
        for issue in item.get("issues", []) or []:
            table_detail_rows.append(("Manual review", item.get("table"), "", issue))
    for warning in table_stats.get("warnings", []) or []:
        table_detail_rows.append(("Warning", "", "", warning))
    if table_detail_rows:
        for r, row in enumerate(table_detail_rows, detail_start + 1):
            for c, value in enumerate(row, 1):
                table_ws.cell(r, c, value)
        format_data(table_ws, detail_start + 1, detail_start + len(table_detail_rows), 1, 4)
        add_table(table_ws, f"A{detail_start}:D{detail_start+len(table_detail_rows)}", "TableCellStructureDetails")
    else:
        table_ws.cell(detail_start + 1, 1, "No table-cell P unwrapping or table-structure exceptions were reported.")
    finish(table_ws, {"A": 42, "B": 24, "C": 70, "D": 76})

    # Link destination preservation, repair and creation audit.
    links_ws = wb.create_sheet("Links")
    title(links_ws, "LINK DESTINATIONS & ANNOTATIONS",
          "Existing authored destinations are preserved. New web/email destinations are inferred only from one unambiguous visible target.", 4)
    header_row(links_ws, 4, ["Metric", "Count", "Interpretation", "Result details"])
    link_metrics = [
        ("Existing destinations preserved", toc_stats.get("link_destinations_preserved", 0),
         "Existing /URI, /Dest, /GoTo and /GoToR destinations kept without replacement."),
        ("New URI destinations created", toc_stats.get("link_uri_destinations_created", 0),
         "Existing Link annotations with no destination received one unambiguous visible web URL or email address (mailto:)."),
        ("URI destinations repaired", toc_stats.get("link_uri_destinations_repaired", 0),
         "Blank/invalid /URI action repaired from one clear visible URL or email address."),
        ("Original URI destinations restored from parser metadata", toc_stats.get("link_uri_destinations_restored", 0),
         "Restores the existing source URI from independent annotation metadata when the low-level annotation action is missing or empty."),
        ("Annotations created from existing tagged Link elements",
         toc_stats.get("link_uri_annotations_created_from_existing_tagged_links", 0),
         "Existing /Link structure elements with visible URL text received missing Link annotations and OBJRs."),
        ("Existing Link structure elements reused", toc_stats.get("link_existing_struct_elements_reused", 0),
         "Existing Link tags were matched to source link annotations by visible MCID glyph geometry."),
        ("Link destinations unresolved", len(toc_stats.get("link_destinations_unresolved", []) or []),
         "No usable destination and no single unambiguous URL was available; no destination was guessed."),
        ("Unsupported existing actions preserved", len(toc_stats.get("link_unsupported_actions_preserved", []) or []),
         "Existing nonstandard/unsupported actions were not overwritten."),
        ("Existing annotation overlap conflicts", len(toc_stats.get("link_tagged_text_existing_annotation_overlap", []) or []),
         "A source Link tag had a URL but an existing Link annotation overlapped it, so no duplicate was created."),
        ("Tagged Link elements without a recoverable URL", len(toc_stats.get("link_struct_elements_without_annotation", []) or []),
         "A Link tag had no OBJR and no single visible URL; manual review is required."),
        ("Tagged Link elements with multiple visible destinations", len(toc_stats.get("link_struct_elements_with_multiple_visible_targets", []) or []),
         "Multiple URLs/emails inside one Link structure element are not split into separate actions automatically; manual review is required."),
    ]
    for r, (label, count, meaning) in enumerate(link_metrics, 5):
        links_ws.cell(r, 1, label)
        links_ws.cell(r, 2, count)
        links_ws.cell(r, 3, meaning)
    format_data(links_ws, 5, 4 + len(link_metrics), 1, 3)
    add_table(links_ws, f"A4:C{4+len(link_metrics)}", "LinkMetrics")
    detail_start = 17
    header_row(links_ws, detail_start, ["Detail type", "Page", "Annotation / destination", "Reason / operation"])
    detail_rows = []
    for item in toc_stats.get("link_destinations_preserved_detail", []) or []:
        detail_rows.append(("Preserved", item.get("page"), item.get("destination") or item.get("xref"), item.get("operation")))
    for item in toc_stats.get("link_uri_destination_changes_detail", []) or []:
        detail_rows.append(("Created/repaired/restored destination", item.get("page"), item.get("uri"),
                            f"{item.get('operation')}: {item.get('visible_label', '')}"))
    for item in toc_stats.get("link_annotation_labels_recovered_from_mcid_glyphs", []) or []:
        detail_rows.append(("Label recovered from MCID glyphs", item.get("page"), item.get("label"), item.get("source")))
    for item in toc_stats.get("link_uri_annotations_created_detail", []) or []:
        detail_rows.append(("Created from tagged Link", item.get("page"), item.get("uri"), item.get("source")))
    for item in toc_stats.get("link_destinations_unresolved", []) or []:
        detail_rows.append(("Unresolved", item.get("page"), item.get("label") or item.get("xref"), item.get("reason")))
    for item in toc_stats.get("link_unsupported_actions_preserved", []) or []:
        detail_rows.append(("Unsupported action preserved", item.get("page"), item.get("xref"), item.get("reason")))
    for item in toc_stats.get("link_struct_elements_without_annotation", []) or []:
        detail_rows.append(("Tagged Link needs review", item.get("page"), item.get("text"), item.get("reason")))
    for item in toc_stats.get("link_struct_elements_with_multiple_visible_targets", []) or []:
        detail_rows.append(("Multiple visible targets need review", item.get("page"), "; ".join(item.get("targets", [])), item.get("reason")))
    if detail_rows:
        for r, row in enumerate(detail_rows, detail_start + 1):
            for c, value in enumerate(row, 1):
                links_ws.cell(r, c, value)
        format_data(links_ws, detail_start + 1, detail_start + len(detail_rows), 1, 4)
        add_table(links_ws, f"A{detail_start}:D{detail_start+len(detail_rows)}", "LinkDetails")
    else:
        links_ws.cell(detail_start + 1, 1, "No link destination exceptions or inferred URL annotations were reported.")
    finish(links_ws, {"A": 40, "B": 14, "C": 76, "D": 72})

    # Form XObject inventory and stage transitions.
    form_ws = wb.create_sheet("Form XObjects")
    title(form_ws, "FORM XOBJECT ACCOUNTING", "Unique Form objects, invocation counts and explicit structure associations are measured separately.", 5)
    header_row(form_ws, 4, ["Stage", "Unique Form XObjects", "Invocations", "Structurally associated", "Forms with MCID content"])
    stage_form_data = [
        ("Original source PDF", source_forms),
        ("After Form XObject preprocessing", preprocessed_forms),
        ("Final remediated PDF", final_forms),
    ]
    for r, (stage, metrics) in enumerate(stage_form_data, 5):
        values = [stage, metrics.get("unique_form_xobjects", "Not measured"),
                  metrics.get("form_invocations", "Not measured"),
                  metrics.get("forms_with_structure_association", "Not measured"),
                  metrics.get("forms_with_mcid_marked_content", "Not measured")]
        for c, value in enumerate(values, 1):
            form_ws.cell(r, c, value)
    action_start = 10
    header_row(form_ws, action_start, ["Processing action / comparison", "Count", "Definition", "", ""])
    source_unique = source_forms.get("unique_form_xobjects")
    pre_unique = preprocessed_forms.get("unique_form_xobjects")
    final_unique = final_forms.get("unique_form_xobjects")
    def delta_count(a, b, direction):
        if not isinstance(a, int) or not isinstance(b, int):
            return "Not measured"
        return max(0, (b - a) if direction == "increase" else (a - b))
    form_actions = [
        ("Form invocations encountered by inliner", form_stats.get("form_invocations_seen", "Not measured"), "Invocation instances inspected during preprocessing"),
        ("Form invocations inlined", form_stats.get("forms_inlined", "Not measured"), "Invocation instances expanded into page content"),
        ("Empty Form invocations removed", form_stats.get("empty_form_invocations_removed", "Not measured"), "Empty invocation instances removed"),
        ("Form invocations skipped", form_stats.get("forms_skipped", "Not measured"), "Invocations retained because safe inlining was not possible"),
        ("Resource entries pruned", form_stats.get("xobject_resource_entries_pruned", "Not measured"), "Unused XObject resource dictionary entries pruned"),
        ("Unique Forms removed by preprocessing (net)", delta_count(source_unique, pre_unique, "decrease"), "Source unique count minus post-preprocessing unique count, floored at zero"),
        ("Unique Forms added by preprocessing (net)", delta_count(source_unique, pre_unique, "increase"), "Post-preprocessing unique count minus source count, floored at zero"),
        ("Unique Forms removed by later tagging stages (net)", delta_count(pre_unique, final_unique, "decrease"), "Post-preprocessing unique count minus final unique count, floored at zero"),
        ("Unique Forms added by later tagging stages (net)", delta_count(pre_unique, final_unique, "increase"), "Final unique count minus post-preprocessing unique count, floored at zero"),
        ("Final Forms with ParentTree-backed /StructParents", final_forms.get("forms_with_parenttree_association", "Not measured"), "Explicit StructParents association with a matching ParentTree key"),
        ("Final Forms referenced by MCR /Stm", final_forms.get("forms_with_mcr_stream_reference", "Not measured"), "Structure-tree marked-content reference points directly to the Form stream"),
    ]
    for r, (label, value, note) in enumerate(form_actions, action_start + 1):
        form_ws.cell(r, 1, label)
        form_ws.cell(r, 2, value)
        form_ws.cell(r, 3, note)
    note_row = action_start + len(form_actions) + 2
    form_ws.merge_cells(start_row=note_row, start_column=1, end_row=note_row + 1, end_column=5)
    form_ws.cell(note_row, 1, "Counting note: 'Added' and 'removed' are net differences in unique Form XObject resource objects between measured stages, not the number of Do operators. Inlined and empty-removed values count invocation instances. An MCID inside a Form is not by itself proof of a structure-tree association.")
    form_ws.cell(note_row, 1).alignment = Alignment(wrap_text=True, vertical="top")
    form_ws.cell(note_row, 1).fill = PatternFill("solid", fgColor="FFF2CC")
    form_ws.row_dimensions[note_row].height = 36
    finish(form_ws, {"A": 48, "B": 22, "C": 68, "D": 22, "E": 22})

    # QA findings and audit check summary.
    qa_ws = wb.create_sheet("QA Findings")
    title(qa_ws, "POST-SAVE QA FINDINGS", "Automated findings from the saved PDF. Manual review items are not presented as automatic failures.", 5)
    header_row(qa_ws, 4, ["Severity", "Check", "Issue", "Count", "Evidence / details"])
    finding_rows = []
    for metric_label, metric_data in (
        ("Source tag metrics", source_tags), ("Final tag metrics", final_tags),
        ("Source content inventory", source_content), ("Final content inventory", final_content),
        ("Source text coverage", source_coverage), ("Final text coverage", final_coverage),
        ("Source Form XObject inventory", source_forms), ("Preprocessed Form XObject inventory", preprocessed_forms),
        ("Final Form XObject inventory", final_forms),
    ):
        if isinstance(metric_data, dict) and metric_data.get("error"):
            finding_rows.append(("Measurement gap", metric_label, "metric_collection_failed", 1,
                                 str(metric_data.get("error"))[:30000]))
    for severity, key in (("Critical", "critical_failures"), ("Manual review", "manual_review_required"), ("Warning", "warnings")):
        for item in qa.get(key, []) or []:
            evidence = item.get("evidence", item.get("items", item.get("issues", item.get("error", ""))))
            if isinstance(evidence, (dict, list, tuple)):
                evidence = json.dumps(evidence, ensure_ascii=False, default=str)
            finding_rows.append((severity, item.get("check", ""), item.get("issue", ""),
                                 item.get("count", 1), str(evidence)[:30000]))
    tagging_audit = result.get("tagging_content_audit") or {}
    if tagging_audit.get("status") == "failed":
        finding_rows.append(("Critical gate warning", "tagging_content_gate", "tagging_quality_gate_failed", 1,
                             str(tagging_audit.get("failure_reason", "Tagged content associations could not be verified."))[:30000]))
    if result.get("processing_interrupted"):
        finding_rows.append(("Manual review", "pipeline", "processing_interrupted_partial_pdf_retained", 1,
                             str(result.get("error", "A stage failed after a PDF candidate had been created."))[:30000]))
    if not qa_was_run:
        finding_rows.append(("Not run", "post_save_accessibility_audit", "post_save_audit_not_run", 1,
                             f"Audit status: {qa_status}. This PDF is a retained candidate; zero findings must not be inferred."))
    source_chars = source_tags.get("extractable_text_characters")
    final_chars = final_tags.get("extractable_text_characters")
    if isinstance(source_chars, (int, float)) and isinstance(final_chars, (int, float)) and final_chars < source_chars:
        delta = int(source_chars - final_chars)
        finding_rows.append(("Manual review", "content_preservation", "extractable_text_character_count_decreased", delta,
                             f"Source: {int(source_chars)} characters; final: {int(final_chars)} characters; decrease: {delta}. Review the source/final text diff."))
    if not finding_rows and qa_was_run:
        finding_rows.append(("None", "Automated post-save audit", "No findings were reported", 0, ""))
    for r, values in enumerate(finding_rows, 5):
        for c, value in enumerate(values, 1):
            qa_ws.cell(r, c, value)
    format_data(qa_ws, 5, 4 + len(finding_rows), 1, 5)
    add_table(qa_ws, f"A4:E{4+len(finding_rows)}", "PostSaveFindings")
    finish(qa_ws, {"A": 18, "B": 26, "C": 40, "D": 12, "E": 90})

    # Definitions and provenance.
    defs = wb.create_sheet("Definitions")
    title(defs, "METRIC DEFINITIONS", "Definitions prevent stage counters from being mistaken for final structural facts.", 2)
    header_row(defs, 4, ["Metric", "Definition / limitation"])
    definition_rows = [
        ("Structure tag counts", "Count of structure elements grouped by their raw /S role in the final structure tree. Source counts are shown only when the source PDF has a readable structure tree."),
        ("TOCI final count", "Actual number of /S=TOCI structure elements found in the saved final PDF."),
        ("TOC stage counter", "The TOC remediation stage's own toc_entries_tagged counter. It is shown separately because it is not independent proof that all visible TOC text was correctly tagged."),
        ("List tags", "L, LI, Lbl and LBody counts are actual final structure-tree element counts."),
        ("Spaced abbreviation Span", "A detected abbreviation is wrapped in an inline /Span structure element with /ActualText containing separated letters (for example, visible (PAO) uses ActualText '(P A O)'). The visible page appearance is unchanged."),
        ("Abbreviation stage count", "Count of abbreviation spans successfully added by the stage. Compare with the post-save count because later stages or existing spans can affect the saved structure tree."),
        ("Skipped abbreviation candidates", "Potential abbreviations that were not changed because the MCID/glyph sequence could not be split safely. These remain in the original structure and are reported for review."),
        ("Form XObject unique count", "Unique Form stream objects discovered in page resource dictionaries and recursively referenced Form resources."),
        ("Form XObject invocations", "Count of page-stream Do calls plus nested Do calls found by scanning each unique Form stream definition once. It is a structural operator count, not a rendering-frequency estimate when a Form is invoked repeatedly."),
        ("Form structurally associated", "A Form has /StructParents with a matching ParentTree key, or a structure-tree MCR points to the Form using /Stm."),
        ("Form contains MCID", "The Form stream has BDC marked-content with /MCID. This does not alone prove a valid ParentTree/structure association."),
        ("Forms added/removed", "Net difference in unique Form XObject resources between stages, floored at zero. It is not a count of inlined invocations."),
        ("Images", "Image occurrences reported by the PDF content/resource scanner; repeated placements are counted individually where detected. Safe image-containing Form XObjects are reported as composite Figure occurrences."),
        ("Figure tag ownership", "An image occurrence counts as tagged only when its active page MCID resolves through the ParentTree to a Figure structure element. A Figure object merely existing elsewhere in the tree is not enough."),
        ("Images without Figure owner", "Final image placements whose active marked-content owner is not a Figure. These are retained as manual-review findings; Artifact-contained mixed content and complex pre-tagged Forms may require specialist handling."),
        ("Paragraph line merging", "Adjacent same-role marked-content containers inside one structure element are fused across BT/ET and q/Q boundaries when no semantic marked-content marker or actual paint occurs between them. A Span, Link, Artifact or other marked-content tag remains a hard boundary. This stage runs before table-cell P unwrapping so each cell paragraph can be coalesced first."),
        ("Table-cell P unwrapping", "When enabled, direct /P wrappers under /TH or /TD are removed after paragraph MCID fragments are merged. Essential P-level attributes are retained on /Span children; unsafe Form-XObject MCRs remain intact and are counted as skipped."),
        ("Tagging recovery continuation", "The tagging association gate is diagnostic and never skips downstream stages. Direct OpenDataLoader recovery is attempted when configured; if no tagged candidate is usable, the best available candidate or preprocessed source is still passed to downstream stage functions. Missing structure prerequisites are recorded for manual review."),
        ("Text coverage", "Visible glyphs are counted separately as tagged, Artifact, or untagged by the engine's coverage routine."),
        ("QA status", "Automated preflight only. It does not replace manual Acrobat inspection, PAC/veraPDF checks, or screen-reader testing."),
    ]
    for r, values in enumerate(definition_rows, 5):
        defs.cell(r, 1, values[0])
        defs.cell(r, 2, values[1])
    format_data(defs, 5, 4 + len(definition_rows), 1, 2)
    finish(defs, {"A": 32, "B": 110})

    # Stage timings: one row per engine operation for this PDF.
    timing_ws = wb.create_sheet("Timings")
    title(timing_ws, "PER-STAGE TIMINGS", "Wall-clock time measured inside this file's isolated worker process.", 6)
    header_row(timing_ws, 4, ["Stage", "Started at", "Duration (seconds)", "Soft limit (seconds)", "Outcome", "Rolled back / error"])
    timing_rows = result.get("stage_timings") or []
    if not timing_rows:
        timing_rows = [{"stage": "No timing records", "started_at": "", "duration_seconds": "Not recorded",
                        "time_limit_seconds": "", "outcome": "not_available", "rolled_back": False, "error": ""}]
    for row_num, item in enumerate(timing_rows, 5):
        vals = [item.get("stage", ""), item.get("started_at", ""), item.get("duration_seconds", ""),
                item.get("time_limit_seconds", ""), item.get("outcome", ""),
                ("Yes" if item.get("rolled_back") else "No") + (f" | {item.get('error')}" if item.get("error") else "")]
        for col_num, value in enumerate(vals, 1):
            timing_ws.cell(row_num, col_num, value)
    if timing_rows:
        format_data(timing_ws, 5, 4 + len(timing_rows), 1, 6)
        add_table(timing_ws, f"A4:F{4+len(timing_rows)}", "StageTimings")
    finish(timing_ws, {"A": 38, "B": 26, "C": 20, "D": 20, "E": 20, "F": 80})

    # Consistent workbook appearance and print setup.
    for sheet in wb.worksheets:
        sheet.sheet_view.showGridLines = False
        sheet.sheet_properties.pageSetUpPr.fitToPage = True
        sheet.page_setup.fitToWidth = 1
        sheet.page_setup.fitToHeight = 0
        sheet.sheet_properties.outlinePr.summaryBelow = True
        for row in sheet.iter_rows():
            for cell in row:
                if cell.value is not None and cell.row > 2 and cell.font.name is None:
                    cell.font = Font(name="Aptos", size=10)
    wb.save(str(workbook_path))
    wb.close()
    return {
        "path": str(workbook_path),
        "sheets": ["Summary", "Stage Execution", "Content Inventory", "Tag Counts", "TOC & Lists", "Table Cell Structure", "Links", "Form XObjects", "QA Findings", "Definitions", "Timings"],
        "final_structure_tag_types": len(final_roles),
        "final_toci_count": role_count("TOCI"),
        "final_list_count": role_count("L"),
        "final_form_xobjects": final_forms.get("unique_form_xobjects", "Not measured"),
    }


def _create_image_review_workbook(pdf_path, workbook_path):
    """Create an Excel inventory with an embedded preview for each image occurrence.

    Page numbers are 1-based PDF page numbers. The workbook is an auxiliary manual
    review aid, not a substitute for the PDF's Figure tags or alternative text.
    Returns None when the PDF has no extractable image occurrences.
    """
    from io import BytesIO
    import fitz as pymupdf
    from PIL import Image as PILImage
    from openpyxl import Workbook
    from openpyxl.drawing.image import Image as XLImage
    from openpyxl.styles import Font, PatternFill, Alignment

    pdf_path, workbook_path = Path(pdf_path), Path(workbook_path)
    workbook_path.parent.mkdir(parents=True, exist_ok=True)
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Images by Page"
    headers = ["PDF Page", "Image on Page", "Image XRef", "Width (px)", "Height (px)",
               "Page Bounding Box (pt)", "Preview"]
    sheet.append(headers)
    for cell in sheet[1]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="244062")
        cell.alignment = Alignment(vertical="center")
    sheet.freeze_panes = "A2"
    sheet.auto_filter.ref = "A1:G1"
    widths = {"A": 12, "B": 15, "C": 13, "D": 13, "E": 13, "F": 35, "G": 48}

    vector_ws = workbook.create_sheet("Vector Figure Candidates")
    vector_ws.append(["PDF Page", "Candidate", "Vector Paths", "Bounding Box (pt)", "Page Area Share", "Detection Notes"])
    for cell in vector_ws[1]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="244062")
        cell.alignment = Alignment(vertical="center")
    vector_ws.freeze_panes = "A2"
    vector_ws.auto_filter.ref = "A1:F1"
    vector_ws.column_dimensions["A"].width = 12
    vector_ws.column_dimensions["B"].width = 16
    vector_ws.column_dimensions["C"].width = 14
    vector_ws.column_dimensions["D"].width = 34
    vector_ws.column_dimensions["E"].width = 18
    vector_ws.column_dimensions["F"].width = 72
    for col, width in widths.items():
        sheet.column_dimensions[col].width = width

    image_count = 0
    vector_count = 0
    retained_streams = []
    table_pages, figure_pages = set(), set()
    visual_table_regions = _t1_visual_table_regions(pdf_path)
    try:
        with pikepdf.Pdf.open(pdf_path) as structure_pdf:
            struct_root = structure_pdf.Root.get("/StructTreeRoot")
            page_index_by_key = {_note_obj_key(p.obj): i for i, p in enumerate(structure_pdf.pages)}
            nodes, seen = [], set()
            if _is_pdf_dictionary(struct_root):
                for root_item in _note_k_items(struct_root.get("/K")):
                    _note_collect_tree_nodes(root_item, None, page_index_by_key, nodes, seen)
            for node in nodes:
                role = str(node["obj"].get("/S", "")).lstrip("/")
                target = table_pages if role == "Table" else figure_pages if role == "Figure" else None
                if target is not None:
                    target.update(pi for pi, _mcid in node.get("entries", []))
                    page_ref = node.get("page_ref")
                    if page_ref is not None and _note_obj_key(page_ref) in page_index_by_key:
                        target.add(page_index_by_key[_note_obj_key(page_ref)])
    except Exception:
        pass

    with pymupdf.open(str(pdf_path)) as document:
        for page_index, page in enumerate(document, start=1):
            for cand_index, candidate in enumerate(_t1_find_vector_drawing_clusters(page), start=1):
                region = candidate["bbox"]
                if page_index - 1 in table_pages:
                    note = "Existing Table structure on this page; candidate-level table BBoxes determine whether this region is excluded."
                elif any(_t1_bbox_overlap_ratio(region, t["bbox"]) >= 0.60
                         for t in visual_table_regions.get(page_index - 1, [])):
                    note = "High-confidence visual table detected; excluded from vector Figure inference."
                elif page_index - 1 in figure_pages:
                    note = "A Figure structure already exists on this page; candidate-level BBox overlap determines whether another Figure is appropriate."
                elif page.get_images(full=True):
                    note = "Mixed page with raster image(s); candidate-level overlap checks decide whether independent vector artwork can be tagged."
                elif page.get_xobjects():
                    note = "Vector Form candidate; page-level Form invocation is checked separately."
                else:
                    note = "Vector-only candidate; included in Figure detection and tagging."
                vector_ws.append([page_index, cand_index, candidate["path_count"],
                                  ", ".join(f"{float(v):.1f}" for v in (region.x0, region.y0, region.x1, region.y1)),
                                  round(candidate["area_share"], 4), note])
                vector_count += 1
            try:
                image_infos = page.get_image_info(xrefs=True)
            except Exception:
                image_infos = []
            occurrence = 0
            for info in image_infos:
                bbox = info.get("bbox")
                if not bbox or len(bbox) != 4:
                    continue
                xref = int(info.get("xref") or 0)
                raw = None
                if xref > 0:
                    try:
                        extracted = document.extract_image(xref)
                        raw = extracted.get("image") if extracted else None
                    except Exception:
                        raw = None
                try:
                    if raw:
                        preview = PILImage.open(BytesIO(raw))
                        preview.load()
                    else:
                        # Inline images may have no XRef. Render just their page rectangle.
                        rect = pymupdf.Rect(bbox)
                        pix = page.get_pixmap(matrix=pymupdf.Matrix(1.5, 1.5), clip=rect, alpha=False)
                        raw = pix.tobytes("png")
                        preview = PILImage.open(BytesIO(raw))
                        preview.load()
                    if preview.mode not in ("RGB", "RGBA"):
                        preview = preview.convert("RGB")
                    preview.thumbnail((320, 220))
                    image_buffer = BytesIO()
                    preview.save(image_buffer, format="PNG", optimize=True)
                    image_buffer.seek(0)
                except Exception:
                    continue

                occurrence += 1
                image_count += 1
                row = image_count + 1
                sheet.cell(row, 1, page_index)
                sheet.cell(row, 2, occurrence)
                sheet.cell(row, 3, xref if xref > 0 else "inline")
                sheet.cell(row, 4, int(info.get("width") or 0))
                sheet.cell(row, 5, int(info.get("height") or 0))
                sheet.cell(row, 6, ", ".join(f"{float(v):.1f}" for v in bbox))
                image = XLImage(image_buffer)
                image.anchor = f"G{row}"
                sheet.add_image(image)
                sheet.row_dimensions[row].height = 170
                retained_streams.append(image_buffer)

    if image_count == 0 and vector_count == 0:
        workbook.close()
        return None

    sheet.sheet_view.showGridLines = False
    vector_ws.sheet_view.showGridLines = False
    sheet.sheet_properties.pageSetUpPr.fitToPage = True
    workbook.save(str(workbook_path))
    workbook.close()
    return {"path": str(workbook_path), "image_occurrences": image_count,
            "vector_figure_candidates": vector_count,
            "page_numbering": "1-based PDF page numbers"}


def _publish_one_final_deliverable(result, output_root):
    """Publish one generated PDF and its requested workbooks immediately.

    QA status never suppresses an existing PDF candidate. Failed processing with
    no readable candidate is the only case that has no PDF to publish.
    """
    output_root = Path(output_root).resolve()
    warnings_out = []
    if result.get("_delivery_published"):
        return {
            "pdf": result.get("output_pdf"),
            "image_workbook": result.get("delivery_image_workbook"),
            "report_workbook": result.get("delivery_remediation_report_workbook"),
            "warnings": [],
        }

    candidate_value = result.get("output_pdf") or result.get("rejected_pdf")
    if not candidate_value:
        return {"pdf": None, "image_workbook": None, "report_workbook": None,
                "warnings": ["No generated PDF candidate was available to publish."]}

    candidate = Path(candidate_value).expanduser()
    if not candidate.is_file():
        warning = f"Generated PDF candidate was not found for {result.get('source')}: {candidate}"
        warnings_out.append(warning)
        return {"pdf": None, "image_workbook": None, "report_workbook": None, "warnings": warnings_out}

    # If it is already in the delivery folder, leave it in place. Otherwise use
    # a collision-safe name and move it atomically within the same filesystem.
    if candidate.resolve().parent == output_root:
        destination = candidate.resolve()
    else:
        preferred_name = candidate.name
        if "_rejected_post_save_QA" in preferred_name or "_rejected_tagging_output" in preferred_name:
            source_name = Path(str(result.get("source", candidate.name))).stem.strip()
            preferred_name = source_name + "_a11y.pdf"
        destination = _safe_delivery_name(output_root, preferred_name)
        shutil.move(str(candidate), str(destination))

    result["output_pdf"] = str(destination)
    result["delivery_status"] = "published_for_user_review"
    result["_delivery_published"] = True
    result.pop("rejected_pdf", None)
    result.pop("preprocessed", None)
    result.pop("workspace", None)

    image_info = None
    report_info = None
    if EXPORT_IMAGE_REVIEW_XLSX:
        workbook_path = _safe_delivery_name(
            output_root, destination.stem.replace("_a11y", "") + "_images_by_page.xlsx")
        try:
            image_info = _create_image_review_workbook(destination, workbook_path)
            if image_info is None and workbook_path.exists():
                workbook_path.unlink()
        except Exception as exc:
            warnings_out.append(
                f"Image review workbook could not be created for {destination.name}: "
                f"{type(exc).__name__}: {exc}")
            workbook_path.unlink(missing_ok=True)

    if EXPORT_REMEDIATION_REPORT_XLSX:
        report_path = _safe_delivery_name(
            output_root, destination.stem.replace("_a11y", "") + "_remediation_report.xlsx")
        try:
            report_info = _create_remediation_report_workbook(result, report_path)
        except Exception as exc:
            warnings_out.append(
                f"Remediation report workbook could not be created for {destination.name}: "
                f"{type(exc).__name__}: {exc}")
            report_path.unlink(missing_ok=True)

    result["delivery_image_workbook"] = image_info
    result["delivery_remediation_report_workbook"] = report_info
    result["delivery_warnings"] = list(warnings_out)
    return {"pdf": str(destination), "image_workbook": image_info,
            "report_workbook": report_info, "warnings": warnings_out}


def _print_one_file_result(result, index, total):
    """Emit the published result as soon as this input PDF finishes."""
    source_name = Path(str(result.get("source", "PDF"))).name
    print(f"\n================ FILE RESULT {index}/{total}: {source_name} ================")
    print("  Pipeline status:", result.get("status", "unknown"))
    print("  QA verdict:", result.get("qa_verdict", result.get("post_save_accessibility_status", "not_run")))
    if result.get("post_save_accessibility_status"):
        print("  Post-save QA status:", result.get("post_save_accessibility_status"))
    if result.get("tagging_quality_gate_status"):
        print("  Tagging content gate:", result.get("tagging_quality_gate_status"))
    if result.get("output_pdf"):
        print("  Final PDF:", result["output_pdf"])
    else:
        print("  Final PDF: NOT PRODUCED")
    image_info = result.get("delivery_image_workbook")
    if image_info:
        print("  Image/page workbook:", image_info.get("path"),
              "| image occurrences:", image_info.get("image_occurrences", 0))
    report_info = result.get("delivery_remediation_report_workbook")
    if report_info:
        print("  Remediation report workbook:", report_info.get("path"))
    if result.get("fallback_attempted"):
        print("  Tagging fallback:", result.get("fallback_engine", "heuristic"),
              "| primary failure:", result.get("primary_error", "see processing note"))
    if result.get("error"):
        print("  Processing note:", result["error"])
    if result.get("fallback_error"):
        print("  Fallback failure:", result["fallback_error"])
    for warning in result.get("delivery_warnings", []):
        print("  DELIVERY WARNING:", warning)
    if result.get("output_pdf"):
        print("  Result retained in delivery folder for your manual inspection.")
    print("=" * 78)


def _publish_final_deliverables(summary, output_root):
    """Finalize delivery lists; publish any candidate not already published inline."""
    output_root = Path(output_root).resolve()
    published_pdfs, workbooks, remediation_workbooks, warnings_out = [], [], [], []
    for result in summary.get("pipeline_results", []):
        info = _publish_one_final_deliverable(result, output_root)
        if info.get("pdf"):
            published_pdfs.append(info["pdf"])
        if info.get("image_workbook"):
            workbooks.append(info["image_workbook"])
        if info.get("report_workbook"):
            remediation_workbooks.append(info["report_workbook"])
        warnings_out.extend(info.get("warnings", []))
        warnings_out.extend(result.get("delivery_warnings", []))

    # Deduplicate warnings while preserving order.
    warnings_out = list(dict.fromkeys(warnings_out))
    summary["output_files"] = published_pdfs
    summary["image_review_workbooks"] = workbooks
    summary["remediation_report_workbooks"] = remediation_workbooks
    summary["delivery_folder"] = str(output_root)
    summary["delivery_warnings"] = warnings_out
    summary["remediated_count"] = len(published_pdfs)
    summary["published_candidate_count"] = len(published_pdfs)
    # Legacy compatibility: count only older/external result objects already labelled
    # rejected. The current engine never emits that status for its own QA findings.
    summary["qa_rejected_but_published_count"] = sum(
        1 for item in summary.get("pipeline_results", [])
        if item.get("output_pdf") and item.get("post_save_accessibility_status") == "rejected"
    )
    summary["qa_critical_review_published_count"] = sum(
        1 for item in summary.get("pipeline_results", [])
        if item.get("output_pdf") and (
            item.get("post_save_accessibility_audit", {}).get("critical_failure_detected")
            or item.get("post_save_accessibility_audit", {}).get("critical_failures")
        )
    )
    return summary


def _tag_metrics_quality_key(metrics):
    """Comparable structural-quality key; usable associations outrank raw tag counts."""
    metrics = metrics or {}
    return (
        1 if metrics.get("has_usable_tag_tree") else 0,
        1 if metrics.get("has_text_content_associations") else 0,
        int(metrics.get("mcid_references", 0) or 0) + int(metrics.get("mcr_dictionaries", 0) or 0),
        int(metrics.get("objr_references", 0) or 0),
        int(metrics.get("parenttree_number_entries", 0) or 0),
        int(metrics.get("struct_elements", 0) or 0),
        -int(metrics.get("empty_struct_elements", 0) or 0),
    )


def _run_direct_opendataloader_fallback(input_pdf, output_dir):
    """Run OpenDataLoader's native tagged-pdf exporter, bypassing pdf_a11y wrappers.

    The candidate is accepted only when a fresh structural audit confirms MCID/MCR
    text associations and a non-empty ParentTree. A PDF file alone is not success.
    """
    input_pdf = Path(input_pdf).expanduser().resolve()
    output_dir = Path(output_dir).expanduser().resolve()
    output_dir.mkdir(parents=True, exist_ok=True)
    for old in output_dir.glob("*.pdf"):
        old.unlink(missing_ok=True)
    result = {
        "attempted": True, "engine": "opendataloader_direct_tagged_pdf",
        "input_pdf": str(input_pdf), "output_dir": str(output_dir),
        "candidate_count": 0, "accepted": False, "candidate": None,
        "metrics": None, "candidates": [], "error": None,
    }
    hybrid_process = None
    hybrid_log_handle = None
    try:
        # This is the OpenDataLoader public API for generating a Tagged PDF.
        convert_kwargs = {
            "input_path": [str(input_pdf)],
            "output_dir": str(output_dir),
            "format": "tagged-pdf",
        }
        hybrid_backend = str(OPENDATALOADER_HYBRID or "off").strip().lower()
        if hybrid_backend not in ("", "off", "none", "false"):
            convert_kwargs["hybrid"] = hybrid_backend
            convert_kwargs["hybrid_mode"] = str(OPENDATALOADER_HYBRID_MODE or "auto").strip().lower()
            convert_kwargs["hybrid_fallback"] = bool(FALLBACK_TO_JAVA_IF_HYBRID_UNAVAILABLE)
            if OPENDATALOADER_HYBRID_URL:
                convert_kwargs["hybrid_url"] = str(OPENDATALOADER_HYBRID_URL)
            elif AUTO_START_HYBRID_BACKEND:
                try:
                    hybrid_process, hybrid_url, hybrid_log_handle, hybrid_server_state = (
                        _start_opendataloader_hybrid_server(output_dir, port=5002)
                    )
                    convert_kwargs["hybrid_url"] = hybrid_url
                    result["hybrid_server_state"] = hybrid_server_state
                except Exception as server_exc:
                    result["hybrid_server_warning"] = f"{type(server_exc).__name__}: {server_exc}"
                    # Keep hybrid_fallback enabled; native OpenDataLoader retries Java-only.
        try:
            conversion_result = opendataloader_pdf.convert(**convert_kwargs)
        except TypeError as hybrid_api_error:
            if "hybrid" not in convert_kwargs:
                raise
            # Older point releases may not expose the hybrid kwargs. Retain a
            # deterministic Java-only retry rather than abandoning tagging.
            result["hybrid_retry_warning"] = f"Hybrid options unsupported; retried Java-only: {hybrid_api_error}"
            for key in ("hybrid", "hybrid_mode", "hybrid_fallback", "hybrid_url"):
                convert_kwargs.pop(key, None)
            conversion_result = opendataloader_pdf.convert(**convert_kwargs)
        candidates = sorted((p for p in output_dir.rglob("*.pdf") if p.is_file()),
                            key=lambda p: (p.stat().st_size, str(p).casefold()), reverse=True)
        result["conversion_result_type"] = type(conversion_result).__name__
        result["candidate_count"] = len(candidates)
        audited = []
        for candidate in candidates:
            metrics = inspect_pdf_tag_content(candidate)
            semantic_quality = assess_existing_tag_quality(candidate, metrics)
            audited.append({"path": str(candidate), "metrics": metrics,
                            "semantic_quality": semantic_quality,
                            "quality_key": (_tag_metrics_quality_key(metrics),
                                            _semantic_tag_quality_key(semantic_quality))})
        result["candidates"] = audited
        if audited:
            best = max(audited, key=lambda item: item["quality_key"])
            result["candidate"] = best["path"]
            result["metrics"] = best["metrics"]
            result["semantic_quality"] = best["semantic_quality"]
            result["accepted"] = bool(
                best["metrics"].get("has_usable_tag_tree") and
                best["semantic_quality"].get("preserve_existing_tags")
            )
            if not result["accepted"]:
                result["error"] = (
                    "OpenDataLoader produced a structurally readable candidate, but semantic QA found "
                    "missing/incomplete table, link, or list semantics: " +
                    ", ".join(best["semantic_quality"].get("reasons") or [])
                )
        else:
            result["error"] = "OpenDataLoader tagged-pdf conversion produced no PDF candidate."
    except Exception as exc:
        result["error"] = f"{type(exc).__name__}: {exc}"
    finally:
        _stop_opendataloader_hybrid_server(hybrid_process, hybrid_log_handle)
    return result


def normalize_objr_first_and_roles(pdf_path, reports_dir=None):
    """Enforce document-wide H1, OBJR-first ordering, and Div-only containers."""
    pdf_path = Path(pdf_path).resolve()
    report = {
        "status": "started", "objr_reordered": 0, "art_sect_normalized": 0,
        "h1_before": 0, "h1_demoted": 0, "h1_promoted": 0, "h1_promoted_from_paragraph": False, "h1_after": 0,
        "remaining_art_sect_roles": 0, "objr_order_violations_after": 0,
    }
    temp = pdf_path.with_name(pdf_path.stem + "_objr_roles_tmp.pdf")
    try:
        with pikepdf.Pdf.open(pdf_path) as pdf:
            root = pdf.Root.get("/StructTreeRoot")
            seen = set()
            nodes = []
            role_map_normalized = 0

            # Art and Sect are disallowed in delivered output. Enforce Div even
            # when the optional legacy flag is False, and repair RoleMap aliases
            # whose target resolves to either forbidden role.
            role_map = root.get("/RoleMap") if _is_pdf_dictionary(root) else None
            if _is_pdf_dictionary(role_map):
                for role_key in list(role_map.keys()):
                    target_role = str(role_map.get(role_key, ""))
                    resolved_target = _standard_role(root, target_role).lstrip("/")
                    if resolved_target in {"Art", "Sect"} or str(role_key).lstrip("/") in {"Art", "Sect"}:
                        role_map[role_key] = pikepdf.Name("/Div")
                        role_map_normalized += 1

            def walk(value, ancestors=frozenset()):
                if not _is_pdf_dictionary(value):
                    return
                key = _note_obj_key(value)
                if key in seen:
                    return
                seen.add(key)
                raw_role = str(value.get("/S", "")).lstrip("/")
                role = _standard_role(root, str(value.get("/S", ""))).lstrip("/")
                nodes.append((value, ancestors, role))
                if raw_role in {"Art", "Sect"} or role in {"Art", "Sect"}:
                    value["/S"] = pikepdf.Name("/Div")
                    report["art_sect_normalized"] += 1
                    role = "Div"
                kids = _note_k_items(value.get("/K"))
                if kids:
                    objr = [item for item in kids if _is_pdf_dictionary(item) and
                            str(item.get("/Type", "")) == "/OBJR"]
                    content = [item for item in kids if not (_is_pdf_dictionary(item) and
                                str(item.get("/Type", "")) == "/OBJR")]
                    if objr and content and kids != objr + content:
                        value["/K"] = pikepdf.Array(objr + content)
                        report["objr_reordered"] += 1
                    for item in content:
                        if _note_is_struct_elem(item):
                            walk(item, ancestors | {role})

            if _is_pdf_dictionary(root):
                for item in _note_k_items(root.get("/K")):
                    if _note_is_struct_elem(item):
                        walk(item, frozenset())

            # The first meaningful document-level heading is the sole H1. Any H1
            # missed by the earlier heading pass (for example, nested in a blocked
            # container) is demoted here, after all pipeline mutations have finished.
            h1_items = [(elem, ancestors) for elem, ancestors, role in nodes if role == "H1"]
            report["h1_before"] = len(h1_items)
            report["single_h1_enforced"] = bool(_t1_opt("SINGLE_H1_DOCUMENT", True))
            if report["single_h1_enforced"]:
                forbidden_heading_ancestors = {"Table", "TR", "TH", "TD", "L", "LI", "Lbl", "LBody",
                                               "TOC", "TOCI", "Note", "Figure", "Caption", "Link",
                                               "Reference", "Form", "Formula"}
                eligible_h1 = [(elem, ancestors) for elem, ancestors in h1_items
                               if not (ancestors & forbidden_heading_ancestors)]
                if eligible_h1:
                    keep_h1 = eligible_h1[0][0]
                    for elem, _ancestors in h1_items:
                        if _note_obj_key(elem) != _note_obj_key(keep_h1):
                            elem["/S"] = pikepdf.Name("/H2")
                            report["h1_demoted"] += 1
                else:
                    # Prefer a heading outside a Figure/table/list over preserving a
                    # structurally misplaced H1. Only fall back to the first existing
                    # H1 when the document has no eligible heading at all.
                    candidates = [(elem, ancestors, role) for elem, ancestors, role in nodes
                                  if role in {"H", "H2", "H3", "H4", "H5", "H6"}
                                  and not (ancestors & forbidden_heading_ancestors)]
                    if candidates:
                        for elem, _ancestors in h1_items:
                            elem["/S"] = pikepdf.Name("/H2")
                            report["h1_demoted"] += 1
                        candidates[0][0]["/S"] = pikepdf.Name("/H1")
                        report["h1_promoted"] = 1
                    else:
                        # Last-resort guarantee: when the source/tagger supplied no
                        # heading element at all, promote the first non-empty paragraph
                        # outside tables, figures, lists, notes, captions, and links.
                        # This changes only the structure role, not the visible text.
                        paragraph_candidates = [
                            (elem, ancestors) for elem, ancestors, role in nodes
                            if role == "P" and not (ancestors & forbidden_heading_ancestors)
                            and _note_k_items(elem.get("/K"))
                        ]
                        for elem, _ancestors in h1_items:
                            elem["/S"] = pikepdf.Name("/H2")
                            report["h1_demoted"] += 1
                        if paragraph_candidates:
                            paragraph_candidates[0][0]["/S"] = pikepdf.Name("/H1")
                            report["h1_promoted"] = 1
                            report["h1_promoted_from_paragraph"] = True
                        elif h1_items:
                            keep_h1 = h1_items[0][0]
                            keep_h1["/S"] = pikepdf.Name("/H1")
                            for elem, _ancestors in h1_items[1:]:
                                elem["/S"] = pikepdf.Name("/H2")
                                report["h1_demoted"] += 1
            else:
                report["h1_enforcement_note"] = "Multiple/zero H1 tags are permitted because SINGLE_H1_DOCUMENT=False."

            if (report["objr_reordered"] or report["art_sect_normalized"] or role_map_normalized
                    or report["h1_demoted"] or report["h1_promoted"]):
                pdf.save(temp)
                _replace_file_with_retry(temp, pdf_path)

        # Reopen the saved PDF and count the actual final tags/order, not just
        # intended changes. This audit also catches any hierarchy left untouched.
        with pikepdf.Pdf.open(pdf_path) as check_pdf:
            check_root = check_pdf.Root.get("/StructTreeRoot")
            check_seen, h1_after, art_sect_after, objr_violations = set(), 0, 0, 0
            def audit(value):
                nonlocal h1_after, art_sect_after, objr_violations
                if not _is_pdf_dictionary(value):
                    return
                key = _note_obj_key(value)
                if key in check_seen:
                    return
                check_seen.add(key)
                raw_role = str(value.get("/S", "")).lstrip("/")
                role = _standard_role(check_root, str(value.get("/S", ""))).lstrip("/")
                h1_after += int(role == "H1")
                art_sect_after += int(raw_role in {"Art", "Sect"} or role in {"Art", "Sect"})
                kids = _note_k_items(value.get("/K"))
                first_content_seen = False
                for item in kids:
                    is_objr = _is_pdf_dictionary(item) and str(item.get("/Type", "")) == "/OBJR"
                    if is_objr and first_content_seen:
                        objr_violations += 1
                    elif not is_objr:
                        first_content_seen = True
                    if _note_is_struct_elem(item):
                        audit(item)
            if _is_pdf_dictionary(check_root):
                for child in _note_k_items(check_root.get("/K")):
                    if _note_is_struct_elem(child):
                        audit(child)
            role_map_after = check_root.get("/RoleMap") if _is_pdf_dictionary(check_root) else None
            remaining_role_map_targets = []
            if _is_pdf_dictionary(role_map_after):
                for role_key in role_map_after.keys():
                    target_role = _standard_role(check_root, str(role_map_after.get(role_key, ""))).lstrip("/")
                    if target_role in {"Art", "Sect"} or str(role_key).lstrip("/") in {"Art", "Sect"}:
                        remaining_role_map_targets.append({"role": str(role_key), "target": str(role_map_after.get(role_key))})
            report["h1_after"] = h1_after
            report["remaining_art_sect_roles"] = art_sect_after
            report["remaining_role_map_art_sect_targets"] = remaining_role_map_targets
            report["role_map_entries_normalized"] = role_map_normalized
            report["objr_order_violations_after"] = objr_violations
            if _t1_opt("SINGLE_H1_DOCUMENT", True) and h1_after != 1:
                report["h1_warning"] = ("No eligible document heading was available to promote to H1." if h1_after == 0
                                        else f"Expected exactly one H1; found {h1_after} after final save.")
            if art_sect_after or remaining_role_map_targets:
                report["role_warning"] = (f"Forbidden Art/Sect roles remain after normalization: "
                                           f"{art_sect_after} structure tags, "
                                           f"{len(remaining_role_map_targets)} RoleMap targets.")
            report["art_sect_normalization_enabled"] = True
            report["art_sect_policy"] = "strict_div_only (cannot be disabled by config)"
            if objr_violations:
                report["objr_warning"] = f"{objr_violations} OBJR references still appear after content."
        validation_warnings = []
        if _t1_opt("SINGLE_H1_DOCUMENT", True) and report.get("h1_after") != 1:
            validation_warnings.append(report.get("h1_warning") or "Expected exactly one H1 after save.")
        if report.get("remaining_art_sect_roles", 0) or report.get("remaining_role_map_art_sect_targets"):
            validation_warnings.append(report.get("role_warning") or "Art/Sect roles remain after normalization.")
        if report.get("objr_order_violations_after", 0):
            validation_warnings.append(report.get("objr_warning") or "OBJR ordering violations remain after normalization.")
        report["validation_warnings"] = validation_warnings
        forbidden_roles_remain = bool(report.get("remaining_art_sect_roles", 0) or
                                      report.get("remaining_role_map_art_sect_targets"))
        report["status"] = ("failed" if forbidden_roles_remain else
                            ("completed_with_warnings" if validation_warnings else "completed"))
        if forbidden_roles_remain:
            report["error"] = "Strict Div-only policy failed; output contains forbidden Art/Sect roles."
    except Exception as exc:
        temp.unlink(missing_ok=True)
        report["status"] = "failed"
        report["error"] = f"{type(exc).__name__}: {exc}"
    if reports_dir is not None:
        path = Path(reports_dir) / (pdf_path.stem + "_objr_role_normalization.json")
        path.write_text(json.dumps(report, indent=2), encoding="utf-8")
        report["report_json"] = str(path)
    return report


# =============================================================================
# PIPELINE (original Cell 4)
# =============================================================================
def _run_pipeline():
    """Original Cell 4: runs every stage over INPUT_PATH and writes to OUTPUT_ROOT."""
    global PREPROCESSED_DIR, REJECTED_DIR, REMEDIATED_DIR, REPORTS_DIR, RUN_DIR, WORK_DIR

    source = INPUT_PATH.expanduser().resolve()
    output_root = OUTPUT_ROOT.expanduser().resolve()
    if not source.exists():
        raise FileNotFoundError(f"Input path does not exist: {source}")
    _assert_output_folder_is_separate(source, output_root)
    if source.is_file():
        if source.suffix.lower() != ".pdf":
            raise ValueError(f"Input path is not a PDF: {source}")
        pdf_files = [source]
    else:
        pattern = "**/*.pdf" if RECURSIVE else "*.pdf"
        # A dedicated OUTPUT_ROOT child is excluded from recursive scanning. Also ignore
        # legacy engine run folders so previous temporary outputs are never re-processed.
        output_inside_input = output_root == source or source in output_root.parents

        _run_folder_re = re.compile(r"^run_\d{8}_\d{6}_\d{6}(?:_\d+)?$")

        def _is_previous_output(p):
            if output_inside_input and output_root != source and output_root in p.parents:
                return True
            # Any engine run folder or tools folder anywhere in the input tree.
            folders = p.relative_to(source).parts[:-1]
            return any(_run_folder_re.match(f) or f == "_pdf_a11y_tools" for f in folders)

        pdf_files = sorted((p.resolve() for p in source.glob(pattern)
                            if p.is_file() and not _is_previous_output(p.resolve())),
                           key=lambda p: str(p).lower())
        if output_inside_input:
            print("NOTE: output folder is inside the input folder; its contents are skipped.")
    if not pdf_files:
        raise FileNotFoundError(f"No PDF files found in: {source}")

    name_map = {}
    for pdf_path in pdf_files:
        name_map.setdefault(pdf_path.name.casefold(), []).append(pdf_path)
    duplicates = {name: paths for name, paths in name_map.items() if len(paths) > 1}
    if duplicates:
        raise ValueError("Duplicate PDF filenames found; rename them or process separately:\n" +
                         "\n".join(f"  - {p}" for paths in duplicates.values() for p in paths))

    # Clean only after the input has been validated, so a bad input path cannot wipe prior outputs.
    output_root.mkdir(parents=True, exist_ok=True)
    if CLEAN_OUTPUT_FOLDER:
        print("Preparing dedicated delivery folder (previous contents will be removed):", output_root)
        _clear_delivery_folder(output_root)

    # All intermediate files, reports and temporary PDFs live outside OUTPUT_ROOT.
    scratch_root = Path(tempfile.gettempdir()) / "pdf_a11y_engine_work"
    RUN_DIR = _make_unique_run_dir(scratch_root)
    PREPROCESSED_DIR = RUN_DIR / "formxobject_preprocessed"
    REMEDIATED_DIR = RUN_DIR / "remediated"
    REPORTS_DIR = RUN_DIR / "reports"
    WORK_DIR = RUN_DIR / "_work"
    REJECTED_DIR = RUN_DIR / "rejected_tagging_outputs"
    for folder in (PREPROCESSED_DIR, REMEDIATED_DIR, REPORTS_DIR, WORK_DIR, REJECTED_DIR):
        folder.mkdir(parents=True, exist_ok=True)

    print("PDFs found:", len(pdf_files))
    print("Run folder:", RUN_DIR)
    print("Original PDFs will not be modified.")

    # ---- Stage 1: Form XObject inlining ----
    preprocessed_files, formxobject_reports = [], []
    for index, source_pdf in enumerate(pdf_files, start=1):
        # Windows drops trailing spaces from folder names, which breaks the tagger.
        preprocessed_pdf = PREPROCESSED_DIR / (source_pdf.stem.strip() + source_pdf.suffix)
        print(f"\n[{index}/{len(pdf_files)}] Form XObject scan: {source_pdf.name}")
        global _ACTIVE_STAGE_TIMINGS, _CURRENT_FILE_PAGE_COUNT, _CURRENT_FILE_LABEL
        _ACTIVE_STAGE_TIMINGS = []
        _CURRENT_FILE_LABEL = source_pdf.name
        try:
            with pymupdf.open(str(source_pdf)) as _doc_count:
                _CURRENT_FILE_PAGE_COUNT = _doc_count.page_count
        except Exception:
            _CURRENT_FILE_PAGE_COUNT = 1
        try:
            with _stage_clock("form_xobject_preprocessing", page_count=_CURRENT_FILE_PAGE_COUNT) as _timing:
                if INLINE_SAFE_FORM_XOBJECTS:
                    stats = inline_form_xobjects(source_pdf, preprocessed_pdf)
                else:
                    shutil.copy2(source_pdf, preprocessed_pdf)
                    stats = {"input_pdf": str(source_pdf), "output_pdf": str(preprocessed_pdf), "form_invocations_seen": 0,
                             "forms_inlined": 0, "empty_form_invocations_removed": 0, "forms_skipped": 0}
                _check_stage_deadline()
                _timing["outcome"] = stats.get("status", "completed")
        except StageTimeLimitExceeded as exc:
            # Preprocessing is optional. On timeout, fall back to the untouched source
            # PDF and continue tagging; do not abort the whole file/batch.
            shutil.copy2(source_pdf, preprocessed_pdf)
            stats = {"input_pdf": str(source_pdf), "output_pdf": str(preprocessed_pdf),
                     "status": "timed_out", "error": str(exc), "rolled_back": True,
                     "form_invocations_seen": 0, "forms_inlined": 0,
                     "empty_form_invocations_removed": 0, "forms_skipped": 0,
                     "warnings": ["Form XObject preprocessing timed out; source PDF copied unchanged for tagging."]}
        except Exception as exc:
            # A malformed/unsupported Form XObject must not stop this PDF or the batch.
            # Keep the original bytes as the working input and let later stages run.
            shutil.copy2(source_pdf, preprocessed_pdf)
            stats = {"input_pdf": str(source_pdf), "output_pdf": str(preprocessed_pdf),
                     "status": "failed_source_retained", "error": f"{type(exc).__name__}: {exc}",
                     "rolled_back": True, "form_invocations_seen": 0, "forms_inlined": 0,
                     "empty_form_invocations_removed": 0, "forms_skipped": 0,
                     "warnings": ["Form XObject preprocessing failed; untouched source PDF copied forward for all remaining stages."]}
        # Preserve measured source-versus-preprocessed evidence for the retained workbook.
        stats["source_form_inventory"] = _safe_metric_call(_form_xobject_inventory, source_pdf)
        stats["preprocessed_form_inventory"] = _safe_metric_call(_form_xobject_inventory, preprocessed_pdf)
        stats["source_tag_metrics"] = _safe_metric_call(inspect_pdf_tag_content, source_pdf)
        stats["source_content_inventory"] = _safe_metric_call(_inspect_pdf_content_inventory, source_pdf)
        stats["source_text_coverage"] = _safe_metric_call(measure_text_coverage, source_pdf)
        preprocessed_files.append(preprocessed_pdf)
        stats["stage_timings"] = [dict(x) for x in (_ACTIVE_STAGE_TIMINGS or [])]
        formxobject_reports.append(stats)
        if stats.get("report_json") and Path(stats["report_json"]).is_file():
            shutil.copy2(stats["report_json"], REPORTS_DIR / Path(stats["report_json"]).name)
        print("  seen:", stats.get("form_invocations_seen", 0), "| inlined:", stats.get("forms_inlined", 0),
              "| empty removed:", stats.get("empty_form_invocations_removed", 0), "| skipped:", stats.get("forms_skipped", 0))
        print("  remaining Form invocations:", stats.get("remaining_form_xobject_invocations_after_save", "n/a"),
              "| remaining Form resources:", stats.get("remaining_form_xobject_resources_after_save", "n/a"))
    print("\nForm XObject preprocessing complete.")

    # ---- Stage 2+: tagging and post-processing ----
    from pdf_a11y import Config, RemediationPipeline


    def _run_pdf_a11y_with_quality_backend(preprocessed_pdf, workspace, run_dir, engine_override,
                                         Config, RemediationPipeline):
        """Run the primary pdf_a11y tagger without undocumented hybrid config keys.

        Hybrid routing is deliberately reserved for the native OpenDataLoader
        tagged-PDF recovery path, where the documented convert() API accepts
        `hybrid`, `hybrid_mode`, `hybrid_url` and `hybrid_fallback`. Keeping those
        options out of the pdf_a11y YAML wrapper prevents a truthy string such as
        "docling-fast" from being misinterpreted as a boolean `use_hybrid` flag.
        """
        with _stage_clock("pdf_a11y_config_load", page_count=_CURRENT_FILE_PAGE_COUNT) as config_timing:
            cfg_path = prepare_pdf_a11y_config(
                run_dir, engine_override=engine_override, source_pdf=preprocessed_pdf,
                hybrid_override="off",
            )
            print("  pdf-a11y config source:", cfg_path)
            cfg = Config.load(str(cfg_path.resolve()))
            _check_stage_deadline()
            config_timing["outcome"] = "completed"
        with _stage_clock("pdf_a11y_tagging", page_count=_CURRENT_FILE_PAGE_COUNT) as timing:
            report = RemediationPipeline(cfg).run(str(preprocessed_pdf.resolve()))
            _check_stage_deadline()
            timing["outcome"] = "completed"
        return report, {
            "requested_backend": str(OPENDATALOADER_HYBRID or "off"),
            "used_backend": "off",
            "fallback": False,
            "hybrid_policy": "native_direct_fallback_only",
        }


    def _resolve_report_pdf(report, workspace, input_pdf):
        report_path = getattr(report, "output_pdf", None)
        if report_path:
            candidate = Path(str(report_path)).expanduser()
            if not candidate.is_absolute():
                candidate = (workspace / candidate).resolve()
            if candidate.is_file():
                return candidate
        matches = sorted(workspace.rglob(input_pdf.stem + "_a11y.pdf")) or sorted(
            (p for p in workspace.rglob("*.pdf") if p.name.endswith("_a11y.pdf")), key=lambda p: str(p).lower())
        if matches:
            return matches[0]
        raise FileNotFoundError(f"pdf_a11y produced no *_a11y.pdf for {input_pdf.name}. Inspect: {workspace}")


    pipeline_results, note_tagging_results, link_toc_results, table_results = [], [], [], []
    tagging_audit_results, semantic_tagging_results, tier1_results = [], [], []
    runtime_config_cache = {}
    original_working_directory = Path.cwd()

    for index, preprocessed_pdf in enumerate(preprocessed_files, start=1):
        source_pdf = pdf_files[index - 1]
        _ACTIVE_STAGE_TIMINGS = [dict(x) for x in (formxobject_reports[index - 1].get("stage_timings", [])
                                                    if index - 1 < len(formxobject_reports) else [])]
        _CURRENT_FILE_LABEL = source_pdf.name
        workspace = WORK_DIR / source_pdf.stem.strip()
        workspace.mkdir(parents=True, exist_ok=True)
        produced_pdf = None
        final_pdf = None
        engine_for_pdf = str(TAGGING_ENGINE)
        # A direct OpenDataLoader retry must enter the same downstream remediation
        # stages as a primary tagger output. Track it per file to prevent duplicate
        # retries and to retain a failed recovery candidate if every path fails.
        direct_fallback_attempted = False
        recovery_candidate = None
        tagging_recovery_metadata = {}
        print(f"\n[{index}/{len(preprocessed_files)}] pdf_a11y: {source_pdf.name}")
        try:
            os.chdir(workspace)

            # Assess the existing structure BEFORE any destructive tag stripping.
            # A good tagged source is more valuable than throwing it away and
            # rebuilding it with a weaker generic tagger.
            pretag_stage_warnings = []
            original_input_tag_metrics = inspect_pdf_tag_content(preprocessed_pdf)
            source_tag_quality = assess_existing_tag_quality(preprocessed_pdf, original_input_tag_metrics)
            preserve_good_source_tags = bool(
                AUTO_PRESERVE_GOOD_EXISTING_TAGS and source_tag_quality.get("preserve_existing_tags")
            )
            if source_tag_quality.get("warnings"):
                pretag_stage_warnings.append({"stage": "source_tag_quality_scan",
                                              "warnings": source_tag_quality["warnings"]})
            if preserve_good_source_tags:
                print("  SOURCE TAG DECISION: preserving existing semantic structure; the pdf_a11y skip-engine "
                      "will still run metadata and downstream repair stages.")
            elif RETAG_FROM_SCRATCH:
                strip_stats = run_stage_with_rollback(
                    "strip_existing_tags", preprocessed_pdf, strip_existing_tags, preprocessed_pdf
                )
                if strip_stats.get("status") in ("failed", "timed_out"):
                    pretag_stage_warnings.append({"stage": "strip_existing_tags", **strip_stats})
                if REMOVE_EMPTY_MARKED_CONTENT:
                    pre_clean = run_stage_with_rollback(
                        "pretag_empty_container_cleanup", preprocessed_pdf,
                        remove_empty_containers, preprocessed_pdf, REPORTS_DIR, prune_structure=False
                    )
                    print("  Old tags removed | empty containers removed:", pre_clean.get("empty_containers_removed", 0))
                    if pre_clean.get("status") in ("failed", "timed_out"):
                        pretag_stage_warnings.append({"stage": "pretag_empty_container_cleanup", **pre_clean})
                try:
                    verify_untagged(preprocessed_pdf)
                except Exception as verify_exc:
                    pretag_stage_warnings.append({
                        "stage": "verify_untagged", "status": "failed",
                        "error": f"{type(verify_exc).__name__}: {verify_exc}",
                    })
                    print("  TAG STRIP WARNING: verification failed; continuing with the retained PDF.")

            input_tag_metrics = inspect_pdf_tag_content(preprocessed_pdf)
            if input_tag_metrics.get("errors"):
                pretag_stage_warnings.append({"stage": "input_tag_inspection", "status": "failed",
                                              "errors": input_tag_metrics["errors"]})
                print("  INPUT TAG AUDIT WARNING:", input_tag_metrics["errors"])
            if preserve_good_source_tags:
                engine_for_pdf = "skip"
            elif (not RETAG_FROM_SCRATCH and PRESERVE_EXISTING_TAGS
                  and input_tag_metrics.get("has_usable_tag_tree")):
                engine_for_pdf = "skip"
            else:
                engine_for_pdf = TAGGING_ENGINE
            print("  Source tag audit:", f"StructElems={input_tag_metrics['struct_elements']}",
                  f"MCIDs={input_tag_metrics['mcid_references'] + input_tag_metrics['mcr_dictionaries']}",
                  f"OBJRs={input_tag_metrics['objr_references']}",
                  f"textChars={input_tag_metrics['extractable_text_characters']}",
                  f"empty={input_tag_metrics['empty_struct_elements']}")
            print("  Selected tagging engine:", engine_for_pdf)

            report = None
            primary_tagging_error = None
            tagging_runtime_info = {"requested_backend": str(OPENDATALOADER_HYBRID),
                                    "used_backend": "not_started", "fallback": False}
            try:
                report, tagging_runtime_info = _run_pdf_a11y_with_quality_backend(
                    preprocessed_pdf, workspace, RUN_DIR, engine_for_pdf, Config, RemediationPipeline
                )
                config_cache_key = (engine_for_pdf, str(preprocessed_pdf.resolve()),
                                    tagging_runtime_info.get("used_backend"))
                runtime_config_cache[config_cache_key] = tagging_runtime_info
                for finding in getattr(report, "findings", []) or []:
                    if getattr(finding, "severity", None) == "error":
                        print("  PIPELINE ERROR:", getattr(finding, "message", finding))
                produced_pdf = _resolve_report_pdf(report, workspace, preprocessed_pdf)
            except Exception as tagger_exc:
                primary_tagging_error = f"{type(tagger_exc).__name__}: {tagger_exc}"
                print("  PRIMARY PDF-A11Y TAGGER ERROR:", primary_tagging_error)
                if AUTO_FALLBACK_TAGGING_ENGINE and engine_for_pdf not in {"heuristic", "skip"}:
                    direct_fallback_attempted = True
                    print("  TAGGING RECOVERY: primary tagger failed before producing a candidate; "
                          "trying direct OpenDataLoader tagged-pdf conversion.")
                    try:
                        with _stage_clock("opendataloader_direct_tagged_pdf_fallback",
                                          page_count=_CURRENT_FILE_PAGE_COUNT) as _fallback_timing:
                            direct_retry = _run_direct_opendataloader_fallback(
                                preprocessed_pdf, workspace / "_fallback_opendataloader_tagged_pdf"
                            )
                            _check_stage_deadline()
                            _fallback_timing["outcome"] = (
                                "completed" if direct_retry.get("accepted") and direct_retry.get("candidate")
                                else "failed"
                            )
                    except Exception as fallback_exc:
                        direct_retry = {
                            "accepted": False, "candidate": None,
                            "error": f"{type(fallback_exc).__name__}: {fallback_exc}",
                        }
                    retry_path = direct_retry.get("candidate")
                    if retry_path and Path(retry_path).is_file():
                        recovery_candidate = Path(retry_path).resolve()
                    tagging_recovery_metadata = {
                        "primary_error": primary_tagging_error,
                        "fallback": direct_retry,
                        "recovered": bool(direct_retry.get("accepted") and recovery_candidate),
                        "recovered_by": "opendataloader_direct_tagged_pdf" if
                            direct_retry.get("accepted") and recovery_candidate else None,
                    }
                    if direct_retry.get("accepted") and recovery_candidate:
                        # Critical: do not publish-and-continue here. Feed the
                        # recovered tagged PDF into the normal semantic, Tier-1,
                        # notes, links/TOC, paragraph merge, table, cleanup and
                        # post-save QA stages below.
                        produced_pdf = recovery_candidate
                        engine_for_pdf = "opendataloader_direct_tagged_pdf_fallback"
                        report = None
                        print("  TAGGING RECOVERY: usable tagged PDF recovered; continuing through all "
                              "downstream remediation stages.")
                    else:
                        reason = direct_retry.get("error") or "fallback candidate failed structure audit"
                        # Do not abandon the PDF here. Use the preprocessed source as
                        # a last-resort candidate; structure-dependent stages must still
                        # be invoked and will record an explicit skipped/manual-review
                        # result when the source has no usable tag tree.
                        produced_pdf = (recovery_candidate if recovery_candidate is not None and recovery_candidate.is_file()
                                        else preprocessed_pdf)
                        engine_for_pdf = ("opendataloader_direct_tagged_pdf_unverified"
                                          if produced_pdf != preprocessed_pdf
                                          else "source_retained_after_tagging_failure")
                        report = None
                        tagging_recovery_metadata["last_resort_source_used"] = produced_pdf == preprocessed_pdf
                        tagging_recovery_metadata["recovery_failure_reason"] = reason
                        print("  TAGGING WARNING: no usable tagged candidate was produced; "
                              "continuing all downstream stages on the retained source PDF.")
                else:
                    produced_pdf = preprocessed_pdf
                    engine_for_pdf = "source_retained_after_tagging_failure"
                    report = None
                    tagging_recovery_metadata = {
                        "primary_error": primary_tagging_error,
                        "fallback_attempted": False,
                        "last_resort_source_used": True,
                        "recovery_failure_reason": "Automatic fallback disabled or not applicable.",
                    }
                    print("  TAGGING WARNING: tagging did not produce a candidate; "
                          "continuing all downstream stages on the retained source PDF.")

            # Semantic role normalization. Use the common backup/rollback wrapper
            # so a timeout or corrupt save restores the tagger's original candidate.
            if AUTO_NORMALIZE_CUSTOM_SEMANTIC_TAGS:
                semantic_stats = run_stage_with_rollback(
                    "semantic_role_normalization", produced_pdf, normalize_custom_semantic_tags,
                    produced_pdf, REPORTS_DIR, role_map=CUSTOM_SEMANTIC_TAG_MAP
                )
            else:
                semantic_stats = {"pdf": str(produced_pdf), "status": "disabled", "normalized_elements": {},
                                  "content_structure_preserved": None}
            semantic_tagging_results.append(semantic_stats)
            print("  Semantic tag normalization:", semantic_stats.get("normalized_elements", {}),
                  "| status:", semantic_stats.get("status"))

            # Tagging association audit: if pdf_a11y returned a PDF with empty or
            # disconnected StructElems, try OpenDataLoader's native Tagged-PDF API.
            # A failed audit remains advisory and never stops downstream stages.
            primary_output_tag_metrics = inspect_pdf_tag_content(produced_pdf)
            output_tag_metrics = primary_output_tag_metrics
            output_semantic_quality = assess_existing_tag_quality(produced_pdf, output_tag_metrics)
            tagging_audit = {
                "source_pdf": str(preprocessed_pdf), "candidate_output_pdf": str(produced_pdf),
                "tagging_engine": engine_for_pdf, "source": input_tag_metrics,
                "original_source_before_strip": original_input_tag_metrics,
                "source_tag_quality_decision": source_tag_quality,
                "preserved_existing_tags": bool(preserve_good_source_tags),
                "tagging_runtime": tagging_runtime_info,
                "primary_output": primary_output_tag_metrics, "output": output_tag_metrics,
                "semantic_quality": output_semantic_quality,
                "semantic_quality_key": _semantic_tag_quality_key(output_semantic_quality),
                "status": "passed", "fallback_attempted": bool(direct_fallback_attempted),
            }
            if tagging_recovery_metadata:
                tagging_audit["fallback"] = tagging_recovery_metadata.get("fallback", {})
                tagging_audit["primary_error"] = tagging_recovery_metadata.get("primary_error")
                tagging_audit["recovered"] = bool(tagging_recovery_metadata.get("recovered"))
                tagging_audit["recovered_by"] = tagging_recovery_metadata.get("recovered_by")
            if output_tag_metrics.get("errors"):
                tagging_audit.update(status="failed", failure_reason="Output inspection failed.")
            elif REQUIRE_TAGGED_CONTENT_ASSOCIATIONS and not output_tag_metrics.get("has_usable_tag_tree"):
                tagging_audit.update(
                    status="failed",
                    failure_reason="Output has no usable MCID/MCR text associations and/or a populated ParentTree.",
                )
            elif not output_semantic_quality.get("preserve_existing_tags"):
                tagging_audit.update(
                    status="failed",
                    failure_reason="Output is structurally connected but semantic role coverage is incomplete: " +
                                   ", ".join(output_semantic_quality.get("reasons") or []),
                )

            if (tagging_audit["status"] != "passed" and AUTO_FALLBACK_TAGGING_ENGINE
                    and not direct_fallback_attempted):
                direct_fallback_attempted = True
                print("  TAGGING RECOVERY: primary candidate failed structural or semantic role coverage QA.")
                direct_retry = _run_direct_opendataloader_fallback(
                    preprocessed_pdf, workspace / "_fallback_opendataloader_tagged_pdf"
                )
                tagging_audit["fallback_attempted"] = True
                tagging_audit["fallback"] = direct_retry
                if direct_retry.get("candidate") and Path(direct_retry["candidate"]).is_file():
                    fallback_candidate = Path(direct_retry["candidate"]).resolve()
                    fallback_semantic_stats = {"status": "disabled", "normalized_elements": {}}
                    if AUTO_NORMALIZE_CUSTOM_SEMANTIC_TAGS:
                        fallback_semantic_stats = run_stage_with_rollback(
                            "semantic_role_normalization_direct_fallback", fallback_candidate,
                            normalize_custom_semantic_tags, fallback_candidate, REPORTS_DIR,
                            role_map=CUSTOM_SEMANTIC_TAG_MAP,
                        )
                    fallback_metrics = inspect_pdf_tag_content(fallback_candidate)
                    fallback_semantic_quality = assess_existing_tag_quality(fallback_candidate, fallback_metrics)
                    fallback_key = _semantic_tag_quality_key(fallback_semantic_quality)
                    primary_key = _semantic_tag_quality_key(output_semantic_quality)
                    fallback_is_usable = bool(fallback_metrics.get("has_usable_tag_tree") and not fallback_metrics.get("errors"))
                    fallback_is_better = fallback_is_usable and fallback_key > primary_key
                    tagging_audit["fallback"]["post_normalization_metrics"] = fallback_metrics
                    tagging_audit["fallback"]["post_normalization_semantic_quality"] = fallback_semantic_quality
                    tagging_audit["fallback"]["semantic_quality_key"] = fallback_key
                    tagging_audit["fallback"]["selected_over_primary"] = bool(fallback_is_better)
                    if fallback_is_better:
                        produced_pdf = fallback_candidate
                        output_tag_metrics = fallback_metrics
                        output_semantic_quality = fallback_semantic_quality
                        engine_for_pdf = "opendataloader_direct_tagged_pdf_fallback"
                        report = None
                        semantic_stats = fallback_semantic_stats
                        if semantic_tagging_results:
                            semantic_tagging_results[-1] = fallback_semantic_stats
                        tagging_audit.update(
                            recovered=True,
                            recovered_by="opendataloader_direct_tagged_pdf",
                            candidate_output_pdf=str(produced_pdf), output=output_tag_metrics,
                            semantic_quality=output_semantic_quality,
                        )
                        if output_semantic_quality.get("preserve_existing_tags"):
                            tagging_audit.update(status="passed", failure_reason=None)
                            print("  TAGGING RECOVERY: direct OpenDataLoader candidate passed structural and semantic QA.")
                        else:
                            tagging_audit.update(
                                status="failed",
                                failure_reason="Fallback candidate was the better available structure but still has semantic review findings: " +
                                               ", ".join(output_semantic_quality.get("reasons") or []),
                            )
                            print("  TAGGING RECOVERY: selected the semantically better fallback; remaining findings require review.")
                    else:
                        tagging_audit["fallback"]["accepted"] = False
                        tagging_audit["fallback"]["error"] = (
                            "Fallback was not structurally usable or did not improve the semantic quality score; "
                            "the better primary candidate was retained."
                        )
                else:
                    print("  TAGGING RECOVERY FAILED:", direct_retry.get("error", "no valid candidate"))

            audit_path = REPORTS_DIR / f"{source_pdf.stem}_tagging_content_audit.json"
            tagging_audit["report_json"] = str(audit_path)
            tagging_gate_requires_review = tagging_audit["status"] != "passed"
            tagging_audit["pipeline_action"] = (
                "continue_all_stages_manual_review" if tagging_gate_requires_review
                else "continue_all_stages"
            )
            audit_path.write_text(json.dumps(tagging_audit, indent=2, default=str), encoding="utf-8")
            tagging_audit_results.append(tagging_audit)
            if tagging_gate_requires_review:
                # This is diagnostic, not a stop condition. Run every downstream
                # remediation/audit stage on the best available candidate.
                print("  TAGGING QUALITY WARNING: content associations are not verified; "
                      "continuing through all downstream stages. Candidate will be retained for review.")

            final_pdf = REMEDIATED_DIR / f"{source_pdf.stem.strip()}_a11y.pdf"
            shutil.copy2(produced_pdf, final_pdf)
            form_processing_stats = formxobject_reports[index - 1] if index - 1 < len(formxobject_reports) else {}
            if engine_for_pdf == "opendataloader_direct_tagged_pdf_fallback" or tagging_recovery_metadata.get("recovered"):
                tagging_stage_status = "recovered"
            elif primary_tagging_error and produced_pdf == preprocessed_pdf:
                tagging_stage_status = "failed_source_retained"
            elif primary_tagging_error:
                tagging_stage_status = "failed_candidate_retained"
            else:
                tagging_stage_status = "completed"
            stage_results = {
                "form_xobject_preprocessing": form_processing_stats,
                "pdf_a11y_tagging": {
                    "status": tagging_stage_status,
                    "engine": engine_for_pdf,
                    "primary_error": primary_tagging_error,
                    "fallback_attempted": bool(direct_fallback_attempted),
                    "last_resort_source_used": bool(tagging_recovery_metadata.get("last_resort_source_used")),
                },
                "semantic_role_normalization": semantic_stats,
                "source_tag_quality": source_tag_quality,
                "preserved_existing_tags": bool(preserve_good_source_tags),
                "tagging_runtime": tagging_runtime_info,
                "pretag_cleanup_warnings": pretag_stage_warnings,
                "tagging_content_gate": tagging_audit,
            }

            # Note / Reference tagging runs directly after the base tagger and
            # before Tier-1. This preserves the previously validated behaviour:
            # later artifact, list, table and reading-order repairs must not
            # change the MCID/layout evidence used to identify footnotes/endnotes.
            # Stage 3: Note / Reference tags.
            if AUTO_TAG_FOOTNOTES:
                print("  Note/Reference tagging:")
                if RETAG_FROM_SCRATCH:
                    retag_stats = run_stage_with_rollback("retag_notes", final_pdf, retag_notes, final_pdf)
                else:
                    retag_stats = run_stage_with_rollback("repair_existing_notes", final_pdf, repair_existing_notes, final_pdf)
                print("    list-based pass:", retag_stats)
                note_stats = run_stage_with_rollback("footnote tagging", final_pdf, tag_footnotes_and_references,
                                                     final_pdf, REPORTS_DIR, bottom_zone=NOTE_BOTTOM_ZONE)
                note_stats["list_based_pass"] = retag_stats
                note_stats["total_note_tags_created"] = (
                    int(retag_stats.get("notes", 0) or 0) + int(note_stats.get("note_elements_tagged", 0) or 0)
                )
                note_stats["total_reference_tags_created"] = (
                    int(retag_stats.get("references", 0) or 0) + int(note_stats.get("reference_elements_tagged", 0) or 0)
                )
            else:
                retag_stats = {"status": "disabled", "notes": 0, "references": 0}
                note_stats = {"pdf": str(final_pdf), "status": "disabled", "note_elements_tagged": 0,
                              "reference_elements_tagged": 0, "list_based_pass": retag_stats,
                              "total_note_tags_created": 0, "total_reference_tags_created": 0}
            note_tagging_results.append(note_stats)
            stage_results["note_reference_tagging"] = note_stats
            print("    list-based Note/Reference tags:", retag_stats.get("notes", 0), "/", retag_stats.get("references", 0),
                  "| paragraph Note/Reference tags:", note_stats.get("note_elements_tagged", 0), "/",
                  note_stats.get("reference_elements_tagged", 0),
                  "| existing Note/Endnote/Reference elements:", note_stats.get("existing_note_elements", 0), "/",
                  note_stats.get("existing_reference_elements", 0), "| status:", note_stats.get("status"))
            for warning in note_stats.get("warnings", []):
                print("    NOTE:", warning)
            for unresolved in note_stats.get("unresolved_reference_candidates", []):
                print("    REFERENCE MANUAL REVIEW: page", unresolved.get("page"), "label", unresolved.get("label"), unresolved.get("reason"))


            glyph_index = None
            try:
                with _stage_clock("tier1:glyph_index_initial_build") as _timing:
                    glyph_index = _GlyphIndex(final_pdf)
                    coverage_after_tagging = measure_text_coverage(final_pdf, glyph_index=glyph_index)
                    _timing["outcome"] = "completed"
                print("  Text coverage after tagging:", _coverage_line(coverage_after_tagging))
            except Exception as exc:
                coverage_after_tagging = {"error": f"{type(exc).__name__}: {exc}"}
            stage_results["text_coverage_after_tagging"] = coverage_after_tagging

            # Stage 2b: Tier-1 structure recognition.
            print("  Tier-1 structure recognition:")
            try:
                tier1 = run_tier1_structure_recognition(final_pdf, REPORTS_DIR, glyph_index=glyph_index)
            except Exception as exc:
                tier1 = {"status": "failed", "error": f"{type(exc).__name__}: {exc}",
                         "note": "Tier-1 stage failed; the remaining pipeline stages will still run."}
                print("  WARNING: Tier-1 stage failed; continuing with remaining stages:", tier1["error"])
            stage_results["tier1"] = tier1
            tier1_results.append({"pdf": str(final_pdf), "stages": tier1})

            # Stage 4: inline URLs + inline markers (before TOC links are created).
            if AUTO_TAG_LINK_ANNOTATIONS or AUTO_TAG_FOOTNOTES:
                inline_stats = run_stage_with_rollback(
                    "inline URL/reference tagging", final_pdf,
                    tag_inline_links_and_references, final_pdf,
                    create_missing_url_links=(AUTO_TAG_LINK_ANNOTATIONS and AUTO_CREATE_MISSING_URL_LINKS))
            else:
                inline_stats = {"status": "disabled"}
            stage_results["inline_links"] = inline_stats
            print("  URL links / inline references:",
                  {k: inline_stats.get(k) for k in ("links", "link_annotations", "inline_references", "status", "error") if k in inline_stats},
                  "| skipped items:", len(inline_stats.get("skipped", [])))

            # Stage 5: Link/OBJR, TOC, bookmarks.
            print("  Link / OBJR / TOC / bookmark remediation:")
            link_toc_stats = run_stage_with_rollback(
                "link/TOC/bookmark remediation", final_pdf, remediate_links_toc_and_bookmarks, final_pdf, REPORTS_DIR,
                tag_links=AUTO_TAG_LINK_ANNOTATIONS, tag_visual_toc=AUTO_TAG_VISUAL_TOC,
                create_bookmarks=AUTO_GENERATE_BOOKMARKS_FROM_TAGGED_HEADINGS,
                create_missing_toc_links=AUTO_CREATE_MISSING_TOC_LINKS,
                create_missing_url_links=AUTO_CREATE_MISSING_URL_LINKS)
            link_toc_results.append(link_toc_stats)
            print("    link annotations:", link_toc_stats.get("link_annotations_tagged", 0),
                  "| with link text:", link_toc_stats.get("link_text_associated", 0),
                  "| without text:", len(link_toc_stats.get("link_annotations_without_text_association", [])),
                  "| TOC pages:", link_toc_stats.get("toc_pages_tagged", []),
                  "| TOC links created:", link_toc_stats.get("toc_link_annotations_created", 0),
                  "| TOC entries:", link_toc_stats.get("toc_entries_tagged", 0),
                  "| unresolved TOC targets:", len(link_toc_stats.get("toc_destinations_unresolved", [])),
                  "| bookmarks:", link_toc_stats.get("bookmarks_created", 0),
                  "| existing destinations preserved:", link_toc_stats.get("link_destinations_preserved", 0),
                  "| URI destinations created/repaired/restored:",
                  link_toc_stats.get("link_uri_destinations_created", 0), "/",
                  link_toc_stats.get("link_uri_destinations_repaired", 0), "/",
                  link_toc_stats.get("link_uri_destinations_restored", 0),
                  "| URL annotations created from existing Link tags:",
                  link_toc_stats.get("link_uri_annotations_created_from_existing_tagged_links", 0),
                  "| unresolved destinations:", len(link_toc_stats.get("link_destinations_unresolved", [])),
                  "| status:", link_toc_stats.get("status"))
            for warning in link_toc_stats.get("warnings", []):
                print("    LINK/TOC:", warning)

            # Optional Reference -> Link -> MCID + OBJR. Disabled by default:
            # plain References remain Reference elements that directly own their MCIDs.
            if AUTO_CREATE_REFERENCE_LINKS:
                reference_link_stats = run_stage_with_rollback(
                    "optional reference-to-note links", final_pdf,
                    create_links_for_reference_tags, final_pdf, REPORTS_DIR)
            else:
                reference_link_stats = {
                    "status": "disabled", "enabled": False,
                    "reference_links_created": 0,
                    "note": "Reference elements retain direct MCID/MCR content; no reference Link/OBJR is created.",
                }
            stage_results["reference_links"] = reference_link_stats
            print("    optional reference links:", reference_link_stats.get("reference_links_created", 0),
                  "| status:", reference_link_stats.get("status"))

            # Merge MCID fragments while P still defines the paragraph boundary.
            # The following table stage can then unwrap P without leaving separate
            # "A" / "N" / "SWERS" content items in a header cell.
            # Stage 6: merge paragraph fragments before unwrapping table-cell P wrappers.
            if MERGE_LINE_LEVEL_CONTENT:
                print("  Paragraph-level content merge (before table-cell P unwrapping):")
                merge_stats = run_stage_with_rollback("merge line-level content", final_pdf,
                                                      merge_line_level_marked_content, final_pdf, REPORTS_DIR)
                print("    tags merged:", merge_stats.get("tags_merged", 0), merge_stats.get("merged_by_role", {}),
                      "| line containers removed:", merge_stats.get("containers_removed", 0),
                      "| runs left split:", merge_stats.get("skipped_runs", 0), "| status:", merge_stats.get("status"))
                for warning in merge_stats.get("warnings", []):
                    print("    MERGE:", warning)
            else:
                merge_stats = {"status": "disabled"}
            stage_results["line_content_merge"] = merge_stats

            # Table-cell P wrappers are removed only after paragraph fragments have
            # been coalesced. This ordering is required when the toggle is True.
            # Stage 7: tables.
            print("  Table structure / complex header remediation:")
            if AUTO_REMEDIATE_TABLE_STRUCTURE:
                table_stats = run_stage_with_rollback("table remediation", final_pdf, remediate_tagged_tables,
                                                      final_pdf, REPORTS_DIR,
                                                      unwrap_paragraphs=_table_cell_paragraph_unwrap_enabled())
            else:
                table_stats = {"pdf": str(final_pdf), "status": "disabled", "tagged_tables_found": 0, "warnings": []}
            table_results.append(table_stats)
            stage_results["table_remediation"] = table_stats
            print("    tagged tables:", table_stats.get("tagged_tables_found", 0), "| simple:", table_stats.get("simple_tables", 0),
                  "| complex:", table_stats.get("complex_tables", 0), "| Scope added/repaired:",
                  table_stats.get("scope_attributes_added", 0), "/", table_stats.get("scope_attributes_repaired", 0),
                  "| row headers inferred:", table_stats.get("row_header_cells_inferred", 0),
                  "| Headers added:", table_stats.get("headers_associations_added", 0), "| status:", table_stats.get("status"))
            for warning in table_stats.get("warnings", []):
                print("    TABLE:", warning)
            for item in table_stats.get("tables_requiring_manual_review", []):
                print("    TABLE MANUAL REVIEW:", item)

            # Stage 7: delete empty Content-panel containers and empty tags.
            print("  Empty container cleanup:")
            if REMOVE_EMPTY_MARKED_CONTENT or PRUNE_EMPTY_STRUCT_ELEMS:
                cleanup_stats = run_stage_with_rollback("empty container cleanup", final_pdf,
                                                        remove_empty_containers, final_pdf, REPORTS_DIR)
            else:
                cleanup_stats = {"status": "disabled"}
            stage_results["empty_container_cleanup"] = cleanup_stats
            print("    containers removed:", cleanup_stats.get("empty_containers_removed", 0), cleanup_stats.get("removed_by_tag", {}),
                  "| tagged MCIDs detached:", cleanup_stats.get("tagged_mcids_detached", 0),
                  "| empty tags pruned:", cleanup_stats.get("empty_struct_elems_pruned", {}),
                  "| status:", cleanup_stats.get("status"))
            for warning in cleanup_stats.get("warnings", []):
                print("    CLEANUP:", warning)

            # Final structural ordering policy: Link OBJR first, then visible
            # content; enforce the strict Div-only container policy (Art/Sect forbidden).
            objr_role_stats = run_stage_with_rollback(
                "OBJR ordering and role normalization", final_pdf,
                normalize_objr_first_and_roles, final_pdf, REPORTS_DIR)
            stage_results["objr_role_normalization"] = objr_role_stats
            print("    OBJR reordered:", objr_role_stats.get("objr_reordered", 0),
                  "| Art/Sect normalized:", objr_role_stats.get("art_sect_normalized", 0),
                  "| status:", objr_role_stats.get("status"))

            # Stage 8: build one fresh post-save glyph map after every content-changing
            # remediation stage, then reuse it for coverage, structure and TOC audits.
            final_glyph_index = None
            try:
                with _stage_clock("final_glyph_index_build", page_count=_CURRENT_FILE_PAGE_COUNT) as _timing:
                    final_glyph_index = _GlyphIndex(final_pdf)
                    coverage_final = measure_text_coverage(final_pdf, glyph_index=final_glyph_index)
                    _check_stage_deadline()
                    _timing["outcome"] = "completed"
                print("  Text coverage final:      ", _coverage_line(coverage_final))
                if coverage_final.get("untagged"):
                    print("  WARNING: some text is neither tagged nor an artifact; check the Content panel.")
            except Exception as exc:
                coverage_final = {"error": f"{type(exc).__name__}: {exc}"}
                print("  WARNING: final glyph cache could not be built:", coverage_final["error"])
            stage_results["text_coverage_final"] = coverage_final

            try:
                with _stage_clock("tag_integrity_audit", page_count=_CURRENT_FILE_PAGE_COUNT) as _timing:
                    integrity = audit_tag_integrity(final_pdf, REPORTS_DIR)
                    _check_stage_deadline()
                    _timing["outcome"] = "completed"
            except Exception as exc:
                integrity = {"error": f"{type(exc).__name__}: {exc}"}
            stage_results["tag_integrity"] = integrity
            # Keep final inventory collection measurable as a distinct read-only stage.
            try:
                with _stage_clock("final_metrics_inventory", page_count=_CURRENT_FILE_PAGE_COUNT) as _timing:
                    stage_results["final_tag_metrics"] = _safe_metric_call(inspect_pdf_tag_content, final_pdf)
                    stage_results["final_content_inventory"] = _safe_metric_call(_inspect_pdf_content_inventory, final_pdf)
                    stage_results["final_form_xobject_inventory"] = _safe_metric_call(_form_xobject_inventory, final_pdf)
                    _check_stage_deadline()
                    _timing["outcome"] = "completed"
            except Exception as exc:
                stage_results.setdefault("final_tag_metrics", {"error": f"{type(exc).__name__}: {exc}"})
                stage_results.setdefault("final_content_inventory", {"error": f"{type(exc).__name__}: {exc}"})
                stage_results.setdefault("final_form_xobject_inventory", {"error": f"{type(exc).__name__}: {exc}"})
            print("  Tag integrity:", integrity)
            if any(integrity.values()):
                print("  WARNING: tag integrity issues remain; see *_tag_integrity.json.")

            post_save_qa = None
            if POST_SAVE_ACCESSIBILITY_AUDIT:
                print("  Comprehensive post-save accessibility audit:")
                try:
                    with _stage_clock("post_save_accessibility_audit", page_count=_CURRENT_FILE_PAGE_COUNT) as _timing:
                        post_save_qa = audit_accessibility_post_save(
                            final_pdf, REPORTS_DIR, glyph_index=final_glyph_index)
                        _check_stage_deadline()
                        _timing["outcome"] = "completed"
                except StageTimeLimitExceeded as exc:
                    post_save_qa = {
                        "status": "manual_review_required", "critical_failures": [],
                        "manual_review_required": [{"check": "post_save_audit", "issue": "audit_timed_out",
                                                     "error": str(exc)}], "warnings": [],
                        "summary": {"critical_failure_count": 0, "manual_review_item_count": 1,
                                    "warning_count": 0},
                    }
                except Exception as exc:
                    post_save_qa = {
                        "status": "manual_review_required", "critical_failures": [],
                        "manual_review_required": [{"check": "post_save_audit", "issue": "audit_exception",
                                                     "error": f"{type(exc).__name__}: {exc}"}], "warnings": [],
                        "summary": {"critical_failure_count": 0, "manual_review_item_count": 1,
                                    "warning_count": 0},
                    }
                stage_results["post_save_accessibility_audit"] = post_save_qa
                print("    status:", post_save_qa.get("status"),
                      "| critical:", post_save_qa.get("summary", {}).get("critical_failure_count", 0),
                      "| manual review:", post_save_qa.get("summary", {}).get("manual_review_item_count", 0))
                if post_save_qa.get("critical_failure_detected") or post_save_qa.get("critical_failures"):
                    # Critical findings are serious, but they do not automatically
                    # reject or withhold the generated PDF.
                    print("    QA found critical issues; retaining this PDF for manual inspection.")

            for artifact in workspace.rglob("*_report.json"):
                shutil.copy2(artifact, REPORTS_DIR / artifact.name)
            for artifact in workspace.rglob("*_images_review.csv"):
                shutil.copy2(artifact, REPORTS_DIR / artifact.name)

            findings = getattr(report, "findings", []) or []
            form_processing_stats = formxobject_reports[index - 1] if index - 1 < len(formxobject_reports) else {}
            qa_status = post_save_qa.get("status") if post_save_qa else "not_run"
            if not POST_SAVE_ACCESSIBILITY_AUDIT:
                stage_results["post_save_accessibility_audit"] = {
                    "status": "disabled", "note": "Post-save accessibility audit was disabled by configuration."
                }
            pipeline_status = (
                "manual_review_required"
                if tagging_gate_requires_review or qa_status != "passed" else "completed"
            )
            stage_execution_ledger = [
                {"stage": "form_xobject_preprocessing", "status": form_processing_stats.get("status", "completed")},
                {"stage": "strip_existing_tags_and_pretag_cleanup",
                 "status": "warning" if pretag_stage_warnings else ("completed" if RETAG_FROM_SCRATCH else "disabled"),
                 "warnings": pretag_stage_warnings},
                {"stage": "pdf_a11y_config_load", "status": (
                    "completed" if any(x.get("stage") == "pdf_a11y_config_load" and x.get("outcome") == "completed"
                                       for x in (_ACTIVE_STAGE_TIMINGS or [])) else "failed_or_not_reached"
                )},
                {"stage": "pdf_a11y_tagging", "status": tagging_stage_status,
                 "primary_error": primary_tagging_error,
                 "recovery_engine": tagging_recovery_metadata.get("recovered_by")},
                {"stage": "semantic_role_normalization", "status": semantic_stats.get("status", "completed")},
                {"stage": "tagging_content_gate", "status": tagging_audit.get("status", "unknown"),
                 "action": tagging_audit.get("pipeline_action", "continue_all_stages")},
                {"stage": "tier1_structure_recognition", "status": "attempted", "details": tier1},
                {"stage": "note_reference_tagging", "status": note_stats.get("status", "completed")},
                {"stage": "inline_link_reference_tagging", "status": inline_stats.get("status", "completed")},
                {"stage": "link_toc_bookmark_remediation", "status": link_toc_stats.get("status", "completed")},
                {"stage": "paragraph_content_merge", "status": merge_stats.get("status", "completed")},
                {"stage": "table_structure_remediation", "status": table_stats.get("status", "completed")},
                {"stage": "empty_container_cleanup", "status": cleanup_stats.get("status", "completed")},
                {"stage": "final_glyph_coverage", "status": "completed" if "error" not in coverage_final else "failed"},
                {"stage": "tag_integrity_audit", "status": "completed" if "error" not in integrity else "failed"},
                {"stage": "final_metrics_inventory", "status": "completed" if "error" not in stage_results.get("final_tag_metrics", {}) else "failed"},
                {"stage": "post_save_accessibility_audit",
                 "status": qa_status if POST_SAVE_ACCESSIBILITY_AUDIT else "disabled"},
            ]
            stage_results["stage_execution_ledger"] = stage_execution_ledger
            completed_result = {
                "source": str(source_pdf), "preprocessed": str(preprocessed_pdf), "output_pdf": str(final_pdf),
                "source_tag_metrics": form_processing_stats.get("source_tag_metrics", {}),
                "source_content_inventory": form_processing_stats.get("source_content_inventory", {}),
                "source_text_coverage": form_processing_stats.get("source_text_coverage", {}),
                "form_xobject_processing": form_processing_stats,
                "link_toc": link_toc_stats,
                "status": pipeline_status,
                "qa_verdict": qa_status,
                "tagging_quality_gate_status": tagging_audit.get("status", "unknown"),
                "tagging_gate_requires_review": bool(tagging_gate_requires_review),
                "tagging_stage_status": tagging_stage_status,
                "primary_tagging_error": primary_tagging_error,
                "tagging_content_audit": tagging_audit,
                "fallback_attempted": bool(direct_fallback_attempted),
                "fallback_engine": ("opendataloader_direct_tagged_pdf_fallback" if direct_fallback_attempted else None),
                "tagging_recovery_metadata": tagging_recovery_metadata or None,
                "table_remediation": table_stats,
                "line_content_merge": merge_stats,
                "stage_timings": [dict(x) for x in (_ACTIVE_STAGE_TIMINGS or [])],
                "post_save_accessibility_status": qa_status,
                "finding_count": len(findings), "tagging_engine": engine_for_pdf,
                "output_tag_mcid_references": output_tag_metrics.get("mcid_references", 0) + output_tag_metrics.get("mcr_dictionaries", 0),
                "semantic_tag_normalization_status": semantic_stats.get("status"),
                "note_tagging_status": note_stats.get("status"),
                "note_elements_tagged": note_stats.get("note_elements_tagged", 0),
                "reference_elements_tagged": note_stats.get("reference_elements_tagged", 0),
                "link_toc_status": link_toc_stats.get("status"),
                "link_annotations_tagged": link_toc_stats.get("link_annotations_tagged", 0),
                "toc_entries_tagged": link_toc_stats.get("toc_entries_tagged", 0),
                "bookmarks_created": link_toc_stats.get("bookmarks_created", 0),
                "table_tagging_status": table_stats.get("status"),
                "tagged_tables_found": table_stats.get("tagged_tables_found", 0),
                **stage_results,
            }
            pipeline_results.append(completed_result)
            _publish_one_final_deliverable(completed_result, output_root)
            _print_one_file_result(completed_result, index, len(preprocessed_files))
            for finding in findings:
                if getattr(finding, "severity", None) == "manual_required":
                    print("  MANUAL REVIEW:", f"[{getattr(finding, 'wcag', 'n/a')}]", getattr(finding, "message", str(finding)))
        except Exception as exc:
            error_text = f"{type(exc).__name__}: {exc}"
            candidate = None
            for possible in (final_pdf, produced_pdf):
                if possible is not None and Path(possible).is_file():
                    candidate = Path(possible)
                    break

            fallback_error = None
            fallback_attempted = False
            fallback_engine_used = None
            if (candidate is None and AUTO_FALLBACK_TAGGING_ENGINE
                    and not direct_fallback_attempted
                    and engine_for_pdf not in {"heuristic", "skip"}
                    and preprocessed_pdf.is_file()):
                fallback_attempted = True
                direct_retry = _run_direct_opendataloader_fallback(
                    preprocessed_pdf, workspace / "_fallback_opendataloader_no_candidate"
                )
                if direct_retry.get("accepted") and direct_retry.get("candidate"):
                    # An unexpected earlier exception means we cannot safely jump
                    # into the middle of the remediation sequence. Retain this as an
                    # explicitly interrupted candidate, never as a completed fallback.
                    candidate = Path(direct_retry["candidate"]).resolve()
                    fallback_engine_used = "opendataloader_direct_tagged_pdf_fallback"
                else:
                    fallback_error = direct_retry.get("error")
            if (candidate is None and AUTO_FALLBACK_TAGGING_ENGINE
                    and engine_for_pdf not in {"heuristic", "skip"}
                    and preprocessed_pdf.is_file()):
                fallback_attempted = True
                fallback_workspace = workspace / "_fallback_heuristic"
                fallback_workspace.mkdir(parents=True, exist_ok=True)
                fallback_input = fallback_workspace / (preprocessed_pdf.stem + "_fallback_input.pdf")
                try:
                    shutil.copy2(preprocessed_pdf, fallback_input)
                    fallback_config = prepare_pdf_a11y_config(RUN_DIR, engine_override="heuristic", source_pdf=preprocessed_pdf)
                    os.chdir(fallback_workspace)
                    fallback_report = RemediationPipeline(Config.load(str(fallback_config.resolve()))).run(
                        str(fallback_input.resolve())
                    )
                    candidate = _resolve_report_pdf(fallback_report, fallback_workspace, fallback_input)
                    with pymupdf.open(str(candidate)) as verify_fallback:
                        if not len(verify_fallback):
                            raise RuntimeError("Heuristic fallback produced an empty PDF.")
                    fallback_engine_used = "heuristic"
                except Exception as fallback_exc:
                    fallback_error = f"{type(fallback_exc).__name__}: {fallback_exc}"
                    candidate = None
                finally:
                    os.chdir(workspace)

            if candidate is None and recovery_candidate is not None and recovery_candidate.is_file():
                candidate = recovery_candidate

            # Absolute delivery fallback: even if an unexpected exception escaped
            # before a tagger candidate was created and both tagging recoveries fail,
            # preserve the best available input PDF as a clearly labelled partial
            # output. This is not represented as an accessibility-QA pass; it is a
            # retained candidate for inspection, and every interrupted stage remains
            # disclosed in the execution record.
            last_resort_source_used = False
            if candidate is None:
                for last_resort in (produced_pdf, preprocessed_pdf, source_pdf):
                    try:
                        last_resort = Path(last_resort) if last_resort is not None else None
                        if last_resort is not None and last_resort.is_file():
                            candidate = last_resort.resolve()
                            last_resort_source_used = True
                            fallback_engine_used = fallback_engine_used or "source_retained_last_resort"
                            fallback_error = fallback_error or (
                                "No tagging fallback produced a candidate; the available input PDF "
                                "was retained so an output PDF is still delivered."
                            )
                            print("  LAST-RESORT DELIVERY: retaining available PDF candidate:", candidate)
                    except Exception as last_resort_exc:
                        print("  LAST-RESORT CANDIDATE CHECK WARNING:", last_resort_exc)
                    if candidate is not None:
                        break

            if candidate is not None:
                if candidate.parent.resolve() != REMEDIATED_DIR.resolve():
                    partial_name = f"{source_pdf.stem.strip()}_a11y_partial.pdf"
                    partial_path = REMEDIATED_DIR / partial_name
                    shutil.copy2(candidate, partial_path)
                    candidate = partial_path
                partial_result = {
                    "source": str(source_pdf), "preprocessed": str(preprocessed_pdf),
                    "output_pdf": str(candidate), "status": "manual_review_required",
                    "qa_verdict": "processing_interrupted", "post_save_accessibility_status": "not_run_processing_interrupted",
                    "processing_interrupted": True, "error": error_text,
                    "stage_execution_ledger": [{
                        "stage": "per_pdf_pipeline",
                        "status": "interrupted",
                        "note": "An unexpected exception interrupted the common stage sequence; this is not a QA rejection.",
                        "error": error_text,
                    }],
                    "fallback_attempted": bool(direct_fallback_attempted or fallback_attempted),
                    "fallback_engine": fallback_engine_used,
                    "last_resort_source_used": last_resort_source_used,
                    "fallback_error": fallback_error,
                    "fallback_qa_verdict": ("primary_tagging_failed_heuristic_fallback"
                                            if fallback_engine_used == "heuristic" else None),
                    "tagging_recovery_metadata": tagging_recovery_metadata or None,
                    "stage_timings": [dict(x) for x in (_ACTIVE_STAGE_TIMINGS or [])],
                    "source_tag_metrics": (formxobject_reports[index - 1].get("source_tag_metrics", {})
                                            if index - 1 < len(formxobject_reports) else {}),
                    "source_content_inventory": (formxobject_reports[index - 1].get("source_content_inventory", {})
                                                  if index - 1 < len(formxobject_reports) else {}),
                    "source_text_coverage": (formxobject_reports[index - 1].get("source_text_coverage", {})
                                             if index - 1 < len(formxobject_reports) else {}),
                    "form_xobject_processing": (formxobject_reports[index - 1]
                                                if index - 1 < len(formxobject_reports) else {}),
                    "final_tag_metrics": _safe_metric_call(inspect_pdf_tag_content, candidate),
                    "final_content_inventory": _safe_metric_call(_inspect_pdf_content_inventory, candidate),
                    "final_form_xobject_inventory": _safe_metric_call(_form_xobject_inventory, candidate),
                    "text_coverage_final": _safe_metric_call(measure_text_coverage, candidate),
                }
                pipeline_results.append(partial_result)
                _publish_one_final_deliverable(partial_result, output_root)
                _print_one_file_result(partial_result, index, len(preprocessed_files))
            else:
                failed_result = {"source": str(source_pdf), "preprocessed": str(preprocessed_pdf),
                                 "status": "failed", "error": error_text, "workspace": str(workspace),
                                 "fallback_attempted": fallback_attempted,
                                 "fallback_error": fallback_error}
                pipeline_results.append(failed_result)
                _print_one_file_result(failed_result, index, len(preprocessed_files))
        finally:
            os.chdir(original_working_directory)

    # ---- Run summary ----
    summary = {
        "input_count": len(pdf_files), "preprocessed_count": len(preprocessed_files),
        "remediated_count": len(list(REMEDIATED_DIR.glob("*_a11y.pdf"))),
        "form_xobject_reports": formxobject_reports, "tagging_content_audits": tagging_audit_results,
        "semantic_tagging_results": semantic_tagging_results, "tier1_results": tier1_results,
        "note_tagging_results": note_tagging_results, "link_toc_results": link_toc_results,
        "table_results": table_results, "pipeline_results": pipeline_results,
        "qa_passed_count": sum(1 for item in pipeline_results if item.get("post_save_accessibility_status") == "passed"),
        "manual_review_required_count": sum(1 for item in pipeline_results if item.get("status") == "manual_review_required"),
        "failed_count": sum(1 for item in pipeline_results if item.get("status") == "failed"),
        # Legacy compatibility key; v1.5.8 never auto-rejects generated candidates.
        "post_save_rejected_count": 0,
        "post_save_critical_review_count": sum(
            1 for item in pipeline_results
            if item.get("post_save_accessibility_audit", {}).get("critical_failure_detected")
        ),
        "tagging_quality_gate_failed_count": sum(1 for item in pipeline_results
                                                  if item.get("tagging_quality_gate_status") == "failed"),
        "fallback_attempt_count": sum(1 for item in pipeline_results if item.get("fallback_attempted")),
        "fallback_success_count": sum(1 for item in pipeline_results
                                      if item.get("fallback_engine") in {
                                          "heuristic", "opendataloader_direct_tagged_pdf_fallback",
                                          "opendataloader_direct_tagged_pdf"
                                      } and item.get("output_pdf")),
    }
    _publish_final_deliverables(summary, output_root)

    print("\n================ RUN TOTALS ================")
    print("INPUT PDFs:", len(pdf_files), "| PDF CANDIDATES DELIVERED:", summary["remediated_count"],
          "| IMAGE WORKBOOKS:", len(summary.get("image_review_workbooks", [])),
          "| REMEDIATION REPORT WORKBOOKS:", len(summary.get("remediation_report_workbooks", [])))
    print("  QA passed:", summary["qa_passed_count"],
          "| manual review:", summary["manual_review_required_count"],
          "| critical QA findings (retained):", summary["post_save_critical_review_count"],
          "| tagging gate warnings:", summary["tagging_quality_gate_failed_count"],
          "| heuristic fallback attempts/successes:", summary["fallback_attempt_count"], "/", summary["fallback_success_count"],
          "| files with no candidate:", summary["failed_count"])
    print("  Delivery folder:", output_root)
    for warning in summary.get("delivery_warnings", []):
        print("  DELIVERY WARNING:", warning)
    print("\nPer-file PDF and workbook paths were printed immediately after each file finished.")
    print("QA findings require manual review; generated PDF candidates are never automatically rejected or withheld.")
    print("Check the Content and Tags panels in Acrobat, run PAC, then test with NVDA before delivery.")
    return summary


# =============================================================================
# ISOLATED PER-FILE WORKERS / HARD TIME LIMIT / PARALLEL BATCH SCHEDULER
# =============================================================================
class _QueueTextWriter:
    """Line-buffered stdout bridge so only the parent prints worker output."""
    def __init__(self, output_queue, job_id):
        self.queue = output_queue
        self.job_id = job_id
        self.buffer = ""
        self.encoding = "utf-8"
    def write(self, value):
        if not value:
            return 0
        self.buffer += str(value)
        while "\n" in self.buffer:
            line, self.buffer = self.buffer.split("\n", 1)
            if line:
                self.queue.put(("log", self.job_id, line))
        return len(value)
    def flush(self):
        if self.buffer:
            self.queue.put(("log", self.job_id, self.buffer))
            self.buffer = ""
    def isatty(self):
        return False
    def writable(self):
        return True


def _emit_worker_log(source_name, line):
    """Parent-owned timestamped worker output; safe when several workers run."""
    stamp = datetime.now().astimezone().strftime("%H:%M:%S")
    print(f"[{stamp}] [{source_name}] {str(line)}")


def _is_internal_worker_summary_line(line):
    line = str(line)
    prefixes = (
        "================ FILE RESULT", "Pipeline status:", "QA verdict:",
        "Post-save QA status:", "Tagging content gate:", "Final PDF:",
        "Image/page workbook:", "Remediation report workbook:",
        "Result retained in delivery folder", "================ RUN TOTALS",
        "INPUT PDFs:", "Per-file PDF and workbook paths were printed",
        "QA findings require manual review", "Check the Content and Tags panels",
        "Completed:",
    )
    return line.startswith(prefixes)

def _worker_summary_payload(summary):
    pipeline_results = summary.get("pipeline_results") or []
    item = pipeline_results[0] if pipeline_results else {}
    return {
        "pipeline_result": item,
        "input_count": summary.get("input_count", 1),
        "remediated_count": summary.get("remediated_count", 0),
        "qa_passed_count": summary.get("qa_passed_count", 0),
        "manual_review_required_count": summary.get("manual_review_required_count", 0),
        "post_save_rejected_count": summary.get("post_save_rejected_count", 0),
        "post_save_critical_review_count": summary.get("post_save_critical_review_count", 0),
        "tagging_quality_gate_failed_count": summary.get("tagging_quality_gate_failed_count", 0),
        "failed_count": summary.get("failed_count", 0),
        "delivery_warnings": summary.get("delivery_warnings", []),
    }


def _parallel_worker_entry(job_id, source_pdf, worker_output, work_root, options, output_queue):
    """Top-level spawn target. Every worker owns its module globals and cwd."""
    os.environ["PDF_A11Y_ENGINE_WORKER"] = "1"
    os.environ["PDF_A11Y_WORK_ROOT"] = str(work_root)
    writer = _QueueTextWriter(output_queue, job_id)
    old_stdout = sys.stdout
    try:
        sys.stdout = writer
        worker_options = dict(options)
        worker_options["MAX_WORKERS"] = 1
        worker_options["SHOW_PROGRESS"] = False
        worker_options["CLEAN_OUTPUT_FOLDER"] = True
        result = run(str(source_pdf), str(worker_output), **worker_options)
        writer.flush()
        output_queue.put(("result", job_id, _worker_summary_payload(result)))
    except BaseException as exc:
        writer.write(f"WORKER ERROR: {type(exc).__name__}: {exc}\n")
        writer.write(traceback.format_exc(limit=15) + "\n")
        writer.flush()
        output_queue.put(("result", job_id, {"pipeline_result": {
            "source": str(source_pdf), "status": "failed",
            "error": f"{type(exc).__name__}: {exc}", "output_pdf": None
        }}))
    finally:
        sys.stdout = old_stdout
        output_queue.put(("done", job_id, None))


def _discover_inputs_for_parent(source, recursive, output_root):
    source = Path(source).expanduser().resolve()
    output_root = Path(output_root).expanduser().resolve()
    if not source.exists():
        raise FileNotFoundError(f"Input path does not exist: {source}")
    _assert_output_folder_is_separate(source, output_root)
    if source.is_file():
        if source.suffix.lower() != ".pdf":
            raise ValueError(f"Input path is not a PDF: {source}")
        pdf_files = [source]
    else:
        pattern = "**/*.pdf" if recursive else "*.pdf"
        output_inside_input = source in output_root.parents
        run_folder_re = re.compile(r"^run_\d{8}_\d{6}_\d{6}(?:_\d+)?$")
        def skip(path):
            path = path.resolve()
            if output_inside_input and output_root != source and output_root in path.parents:
                return True
            parts = path.relative_to(source).parts[:-1]
            return any(run_folder_re.match(p) or p in {"_pdf_a11y_tools", "_pdf_a11y_workers"} for p in parts)
        pdf_files = sorted((p.resolve() for p in source.glob(pattern)
                            if p.is_file() and not skip(p)), key=lambda p: str(p).casefold())
    if not pdf_files:
        raise FileNotFoundError(f"No PDF files found in: {source}")
    names = {}
    for p in pdf_files:
        names.setdefault(p.name.casefold(), []).append(p)
    duplicates = {k: v for k, v in names.items() if len(v) > 1}
    if duplicates:
        raise ValueError("Duplicate PDF filenames found; rename them or process separately:\n" +
                         "\n".join(str(p) for v in duplicates.values() for p in v))
    return source, output_root, pdf_files


def _effective_worker_count(requested, cap, memory_per_worker_gb):
    """Bound workers by user request, CPU count, memory and the configured hard cap."""
    try:
        import psutil
        available_gb = psutil.virtual_memory().available / (1024 ** 3)
        memory_limit = max(1, int(available_gb // float(memory_per_worker_gb)))
    except Exception:
        memory_limit = 1
    cpu_limit = max(1, (os.cpu_count() or 2) - 1)
    return max(1, min(int(requested), int(cap), cpu_limit, memory_limit))


def _terminate_process_tree(process):
    """Terminate worker and all descendants (including Java/pdf-a11y processes)."""
    try:
        import psutil
        parent = psutil.Process(process.pid)
        children = parent.children(recursive=True)
        for child in reversed(children):
            try:
                child.terminate()
            except psutil.Error:
                pass
        try:
            parent.terminate()
        except psutil.Error:
            pass
        _, alive = psutil.wait_procs(children + [parent], timeout=5)
        for proc in alive:
            try:
                proc.kill()
            except psutil.Error:
                pass
    except Exception:
        try:
            process.terminate()
        except Exception:
            pass
    process.join(timeout=5)
    if process.is_alive():
        try:
            process.kill()
        except Exception:
            process.terminate()
        process.join(timeout=5)


def _copy_worker_deliverables(worker_output, output_root):
    mapping = {}
    worker_output, output_root = Path(worker_output), Path(output_root)
    for item in sorted(worker_output.glob("*")):
        if not item.is_file() or item.suffix.lower() not in {".pdf", ".xlsx"}:
            continue
        target = output_root / item.name
        if target.exists():
            stem, suffix = target.stem, target.suffix
            seq = 2
            while (output_root / f"{stem}_{seq}{suffix}").exists():
                seq += 1
            target = output_root / f"{stem}_{seq}{suffix}"
        shutil.copy2(item, target)
        mapping[item.name] = str(target)
    return mapping


def _salvage_worker_candidates(work_root, output_root, source_pdf):
    """Recover an already-written remediated candidate if the hard timeout kills a worker."""
    work_root, output_root = Path(work_root), Path(output_root)
    candidates = []
    if work_root.exists():
        for path in work_root.rglob("*.pdf"):
            if path.name.endswith(("_a11y.pdf", "_a11y_partial.pdf")) or "remediated" in path.parts:
                try:
                    if path.stat().st_size > 1000:
                        candidates.append(path)
                except OSError:
                    pass
    if not candidates:
        return None
    candidates.sort(key=lambda p: p.stat().st_mtime, reverse=True)
    picked = candidates[0]
    target = output_root / f"{Path(source_pdf).stem.strip()}_a11y_partial.pdf"
    shutil.copy2(picked, target)
    return str(target)


def _remap_worker_result_paths(payload, output_root, mapping, source_pdf):
    item = dict(payload.get("pipeline_result") or {})
    item["source"] = str(source_pdf)
    old_pdf = item.get("output_pdf")
    if old_pdf:
        item["output_pdf"] = mapping.get(Path(old_pdf).name, old_pdf)
        if item["output_pdf"] and not Path(item["output_pdf"]).exists():
            item["output_pdf"] = None
    for key in ("delivery_image_workbook", "delivery_remediation_report_workbook"):
        info = item.get(key)
        if isinstance(info, dict) and info.get("path"):
            info["path"] = mapping.get(Path(info["path"]).name, info["path"])
    return item


def _run_isolated_batch(source, output_root, options):
    """Run one spawned process per PDF; parent alone owns progress and delivery folder."""
    source, output_root, pdf_files = _discover_inputs_for_parent(
        source, bool(options.get("RECURSIVE", True)), output_root
    )

    # Shared, read-only prerequisites are prepared once in the parent before any
    # worker starts. Workers then consume the same config and veraPDF executable,
    # avoiding concurrent downloads/installers racing in a shared cache directory.
    scratch_root = Path(tempfile.mkdtemp(prefix="pdf_a11y_workers_"))
    try:
        shared_config_dir = scratch_root / "shared_config"
        shared_config_dir.mkdir(parents=True, exist_ok=True)
        shared_config = locate_or_download_pdf_a11y_config(shared_config_dir)
        shared_verapdf = ensure_verapdf()
        options = dict(options)
        options["LOCAL_PDF_A11Y_CONFIG"] = str(shared_config)
        options["VERAPDF_PATH"] = str(shared_verapdf)
        output_root.mkdir(parents=True, exist_ok=True)
        if bool(options.get("CLEAN_OUTPUT_FOLDER", True)):
            _clear_delivery_folder(output_root)
    except Exception:
        shutil.rmtree(scratch_root, ignore_errors=True)
        raise

    max_workers = _effective_worker_count(
        options.get("MAX_WORKERS", 1), options.get("MAX_WORKERS_CAP", 4),
        options.get("WORKER_MEMORY_GB", 2.5)
    )
    file_limit = float(options.get("FILE_TIME_LIMIT_SECONDS", 3600) or 0)
    print("Isolated file workers:", max_workers, "| hard file limit:", (f"{file_limit:.0f}s" if file_limit else "disabled"))
    print("Files scheduled (largest first):", len(pdf_files))

    # Larger PDFs first improves load balancing when multiple workers are enabled.
    ordered = sorted(pdf_files, key=lambda p: p.stat().st_size if p.exists() else 0, reverse=True)
    context = mp.get_context("spawn")
    output_queue = context.Queue()
    pending = iter(enumerate(ordered, 1))
    active = {}
    results = []
    completed = 0
    try:
        try:
            from tqdm.auto import tqdm
            progress = tqdm(total=len(ordered), desc="Remediating PDFs", unit="file", disable=not options.get("SHOW_PROGRESS", True))
        except Exception:
            progress = None

        while active or True:
            # Start as many file workers as the bounded scheduler allows.
            while len(active) < max_workers:
                try:
                    job_number, source_pdf = next(pending)
                except StopIteration:
                    break
                job_id = f"job_{job_number}"
                job_root = scratch_root / job_id
                worker_output = job_root / "delivery"
                work_root = job_root / "work"
                worker_output.mkdir(parents=True, exist_ok=True)
                work_root.mkdir(parents=True, exist_ok=True)
                proc = context.Process(
                    target=_parallel_worker_entry,
                    args=(job_id, str(source_pdf), str(worker_output), str(work_root), dict(options), output_queue),
                    name=f"pdf-a11y-{source_pdf.stem[:32]}"
                )
                # Inherited before spawn imports the engine: prevents pip/package setup inside workers.
                old_worker_flag = os.environ.get("PDF_A11Y_ENGINE_WORKER")
                os.environ["PDF_A11Y_ENGINE_WORKER"] = "1"
                try:
                    proc.start()
                finally:
                    if old_worker_flag is None:
                        os.environ.pop("PDF_A11Y_ENGINE_WORKER", None)
                    else:
                        os.environ["PDF_A11Y_ENGINE_WORKER"] = old_worker_flag
                active[job_id] = {
                    "process": proc, "source": source_pdf, "job_number": job_number, "started": time.monotonic(),
                    "worker_output": worker_output, "work_root": work_root,
                    "payload": None, "done_message": False,
                }

            if not active:
                break

            try:
                message_type, job_id, payload = output_queue.get(timeout=0.2)
                state = active.get(job_id)
                if message_type == "log":
                    if state is not None:
                        line = str(payload)
                        # Worker-local delivery paths are temporary. Parent prints the
                        # final FILE RESULT block only after remapping paths to OUTPUT_ROOT.
                        if not _is_internal_worker_summary_line(line):
                            _emit_worker_log(Path(state['source']).name, line)
                elif message_type == "result" and state is not None:
                    state["payload"] = payload
                elif message_type == "done" and state is not None:
                    state["done_message"] = True
            except queue_module.Empty:
                pass

            now = time.monotonic()
            for job_id, state in list(active.items()):
                proc = state["process"]
                elapsed = now - state["started"]
                if file_limit > 0 and elapsed > file_limit and proc.is_alive():
                    source_pdf = state["source"]
                    print(f"[{source_pdf.name}] HARD TIME LIMIT after {elapsed:.1f}s; terminating worker and child processes.")
                    _terminate_process_tree(proc)
                    mapping = _copy_worker_deliverables(state["worker_output"], output_root)
                    published_pdfs = [v for k, v in mapping.items() if k.lower().endswith(".pdf")]
                    salvaged = published_pdfs[0] if published_pdfs else _salvage_worker_candidates(
                        state["work_root"], output_root, source_pdf)
                    item = {
                        "source": str(source_pdf), "status": "manual_review_required" if salvaged else "failed",
                        "qa_verdict": "file_timed_out", "post_save_accessibility_status": "not_run_file_timeout",
                        "output_pdf": salvaged, "error": f"File exceeded hard time limit ({file_limit:.0f}s).",
                        "stage_timings": [], "timed_out": True,
                        "delivery_image_workbook": next(({"path": v} for k, v in mapping.items() if k.endswith("_images_by_page.xlsx")), None),
                        "delivery_remediation_report_workbook": next(({"path": v} for k, v in mapping.items() if k.endswith("_remediation_report.xlsx")), None),
                    }
                    results.append(item)
                    _print_one_file_result(item, state["job_number"], len(ordered))
                    completed += 1
                    if progress is not None:
                        progress.update(1)
                    del active[job_id]
                    continue

                if not proc.is_alive():
                    proc.join(timeout=0.1)
                    # Drain any final queue records that arrived immediately before exit.
                    if state["payload"] is None:
                        try:
                            while True:
                                mt, jid, pl = output_queue.get_nowait()
                                if jid == job_id and mt == "result":
                                    state["payload"] = pl
                                elif jid == job_id and mt == "log":
                                    if not _is_internal_worker_summary_line(pl):
                                        _emit_worker_log(Path(state['source']).name, pl)
                        except queue_module.Empty:
                            pass
                    mapping = _copy_worker_deliverables(state["worker_output"], output_root)
                    if state["payload"] is not None:
                        item = _remap_worker_result_paths(state["payload"], output_root, mapping, state["source"])
                        if item.get("output_pdf") is None:
                            salvaged = _salvage_worker_candidates(state["work_root"], output_root, state["source"])
                            if salvaged:
                                item["output_pdf"] = salvaged
                                item["status"] = "manual_review_required"
                                item["error"] = (str(item.get("error") or "") + " Candidate salvaged from worker workspace.").strip()
                    else:
                        salvaged = _salvage_worker_candidates(state["work_root"], output_root, state["source"])
                        item = {"source": str(state["source"]),
                                "status": "manual_review_required" if salvaged else "failed",
                                "output_pdf": salvaged,
                                "error": f"Worker exited with code {proc.exitcode} without a result message."}
                    results.append(item)
                    _print_one_file_result(item, state["job_number"], len(ordered))
                    completed += 1
                    if progress is not None:
                        progress.update(1)
                    del active[job_id]

        if progress is not None:
            progress.close()
    finally:
        for state in active.values():
            if state["process"].is_alive():
                _terminate_process_tree(state["process"])
        try:
            output_queue.close()
            output_queue.join_thread()
        except Exception:
            pass
        shutil.rmtree(scratch_root, ignore_errors=True)

    # Return a consistent summary shape for notebooks and callers.
    results.sort(key=lambda r: next((i for i,p in enumerate(pdf_files) if str(p) == str(r.get("source"))), 10**9))
    delivered = [r for r in results if r.get("output_pdf") and Path(r["output_pdf"]).exists()]
    image_books = sorted(str(p) for p in output_root.glob("*_images_by_page.xlsx"))
    report_books = sorted(str(p) for p in output_root.glob("*_remediation_report.xlsx"))
    return {
        "input_count": len(pdf_files), "preprocessed_count": len(pdf_files),
        "remediated_count": len(delivered), "published_candidate_count": len(delivered),
        "output_files": [r["output_pdf"] for r in delivered],
        "image_review_workbooks": image_books,
        "remediation_report_workbooks": report_books,
        "pipeline_results": results,
        "qa_passed_count": sum(1 for r in results if r.get("post_save_accessibility_status") == "passed"),
        "manual_review_required_count": sum(1 for r in results if r.get("status") == "manual_review_required"),
        "failed_count": sum(1 for r in results if r.get("status") == "failed"),
        "post_save_rejected_count": 0,
        "post_save_critical_review_count": sum(
            1 for r in results if r.get("post_save_accessibility_audit", {}).get("critical_failure_detected")
        ),
        "tagging_quality_gate_failed_count": sum(1 for r in results if r.get("tagging_quality_gate_status") == "failed"),
        "delivery_folder": str(output_root), "delivery_warnings": [],
        "max_workers_effective": max_workers, "file_time_limit_seconds": file_limit,
        "stage_time_limit_base_seconds": float(options.get("STAGE_TIME_LIMIT_BASE_SECONDS", 120)),
        "stage_time_limit_per_page_seconds": float(options.get("STAGE_TIME_LIMIT_PER_PAGE_SECONDS", 2)),
    }

# =============================================================================
# PUBLIC ENTRY POINT
# =============================================================================
_DEFAULT_OPTIONS = {k: v for k, v in dict(globals()).items()
                    if k.isupper() and not k.startswith("_") and k in _OPTION_NAMES}


def _refresh_inline_link_patterns():
    """Rebuild the URL regex when INLINE_LINK_TLDS is overridden."""
    global _TLDS, _TLD_PATTERN, _URL_START
    _TLDS = tuple(INLINE_LINK_TLDS or ("com", "org", "net", "gov", "edu", "io", "info", "biz", "mil", "int"))
    _TLD_PATTERN = "|".join(re.escape(t.lstrip(".")) for t in sorted(_TLDS, key=len, reverse=True))
    _URL_START = re.compile(
        r"(?P<scheme>https?://|ftp://|www\.)"
        r"|(?P<bare>(?<![\w@/.\-])(?:[a-z0-9](?:[a-z0-9-]*[a-z0-9])?\.)+(?:" + _TLD_PATTERN + r")(?![\w@-]|\.\w))",
        re.I)


def list_options():
    """Return {option_name: default_value} for every option run() accepts."""
    return dict(_DEFAULT_OPTIONS)


def run(input_path, output_root, **options):
    """Run isolated PDF workers (serial by default, bounded parallel when MAX_WORKERS>1).

    The parent validates/cleans the delivery folder once. Each PDF runs in its own
    spawned process, which isolates module globals and cwd, supports a hard file timeout,
    and prevents OpenDataLoader/veraPDF child processes from leaking between files.
    """
    unknown = sorted(k for k in options if k not in _DEFAULT_OPTIONS)
    if unknown:
        raise KeyError(f"Unknown option(s): {unknown}. See engine.list_options().")
    effective_options = dict(_DEFAULT_OPTIONS)
    effective_options.update(options)
    source = Path(str(input_path).strip().strip('"')).expanduser().resolve()
    output = Path(str(output_root).strip().strip('"')).expanduser().resolve()
    if os.environ.get("PDF_A11Y_ENGINE_WORKER") == "1":
        # This process owns exactly one input. No pool recursion and no pip side effects.
        _ensure_packages(install_missing=False)
        _runtime_dependency_report()
        g = globals()
        g.update(_DEFAULT_OPTIONS)
        g.update(effective_options)
        g["INPUT_PATH"] = source
        g["OUTPUT_ROOT"] = output
        g["RUN_DIR"] = None
        _configure_logging()
        # The parent already validated options, Java and shared prerequisites once
        # before it cleared OUTPUT_ROOT or spawned any file workers.
        _refresh_inline_link_patterns()
        old_work_root = os.environ.get("PDF_A11Y_WORK_ROOT")
        if old_work_root:
            # Keep each process' temporary work tree separate from other workers.
            tempfile.tempdir = str(Path(old_work_root))
        try:
            return _run_pipeline()
        finally:
            scratch = g.get("RUN_DIR")
            if scratch:
                shutil.rmtree(Path(scratch), ignore_errors=True)
    # Dependency setup happens once in the parent. Spawned imports inherit the worker flag.
    _ensure_packages(install_missing=True)
    _runtime_dependency_report()
    # Validate options and Java/runtime before the parent clears the delivery folder.
    g = globals()
    g.update(_DEFAULT_OPTIONS)
    g.update(effective_options)
    g["INPUT_PATH"] = source
    g["OUTPUT_ROOT"] = output
    _configure_logging()
    _check_environment()
    _refresh_inline_link_patterns()
    return _run_isolated_batch(source, output, effective_options)


if __name__ == "__main__":
    mp.freeze_support()
    if len(sys.argv) < 3:
        print("Usage: python pdf_a11y_engine.py <input_pdf_or_folder> <output_folder>")
        sys.exit(1)
    run(sys.argv[1], sys.argv[2])
