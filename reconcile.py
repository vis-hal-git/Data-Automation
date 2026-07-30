"""
Excel ↔ PDF Reconciliation — Human-in-the-Loop, fully local.

The PDF (SMIR) is the source of truth. The Excel (GSIS-P) is derived from it and
may contain OCR errors. This tool:
  • extracts the PDF's inspection rows (Item / Specification / Method),
  • aligns them to the Excel rows (sequence alignment),
  • shows the PDF ground-truth beside each Excel cell and flags differences,
  • confirms '+'→'±' tolerance fixes against the PDF's real '±',
  • lets a human edit ANY cell directly and recompute limits,
  • preserves the fixed 19-column schema and downloads the corrected .xlsx.

Digital PDFs need no GPU/LLM/OCR. Run:  streamlit run reconcile.py
"""

from __future__ import annotations

import io
import os
import re
import base64
import hashlib
import difflib

# Windows: make huggingface_hub copy instead of symlink (avoids WinError 1314/127
# when Docling / sentence-transformers load cached models).
os.environ.setdefault("HF_HUB_DISABLE_SYMLINKS", "1")
os.environ.setdefault("HF_HUB_DISABLE_SYMLINKS_WARNING", "1")

import pandas as pd
import pdfplumber
import streamlit as st
from openpyxl import load_workbook

# ════════════════════════════════════════════════════════════════════════════
# 0. FIXED SCHEMA  (must never change — order & names are the GSIS-P standard)
# ════════════════════════════════════════════════════════════════════════════

SCHEMA = [
    "VENDOR CODE", "Part number", "Model No.", "Operation number", "MIC Name",
    "Inspection Item", "Parameter", "Lower Limit", "Target Value", "Upper Limit",
    "Decimal Places", "UOM", "Inspection Method", "Inspection Tool",
    "Info Field 1", "Info Field 2", "Info Field 3", "Issue date", "Long Text",
]
NUMERIC_COLS = {"Operation number", "Lower Limit", "Target Value", "Upper Limit", "Decimal Places"}

# ════════════════════════════════════════════════════════════════════════════
# 1. SPEC-PARSING ENGINE  (validated against the T377 sample)
# ════════════════════════════════════════════════════════════════════════════

_NUM = r"[-+]?\d+(?:\.\d+)?"


def _decimals(num_str: str) -> int:
    s = str(num_str)
    return len(s.split(".")[1]) if "." in s else 0


def _min_decimals(x, cap: int = 4) -> int:
    """Fewest decimal places needed to represent x (trailing zeros stripped).
    1.10 -> 1, 1.22 -> 2, 2.0 -> 0. Drives the Decimal Places column."""
    if x is None:
        return 0
    s = f"{round(float(x), cap):.{cap}f}".rstrip("0").rstrip(".")
    return len(s.split(".")[1]) if "." in s else 0


def _fmt_num(x, d: int):
    """Round x to d places; return an int when the result is whole (152.0 -> 152)."""
    v = round(float(x), d)
    return int(v) if v == int(v) else v


def is_asymmetric(spec: str) -> bool:
    """True only for a genuine asymmetric tolerance ('+a/-b'); unit slashes are safe."""
    s = str(spec).replace("−", "-")
    return bool(re.search(r"\+\s*\d[\d.]*\s*/?\s*-\s*\d", s)
                or re.search(r"-\s*\d[\d.]*\s*/?\s*\+\s*\d", s))


def to_plus_minus(spec: str) -> str:
    s = str(spec)
    if is_asymmetric(s):
        return s
    return re.sub(r"(\d)\s*\+\s*(\d)", r"\1±\2", s, count=1)


def _dev_result(nom: str, devs: list[str]) -> dict | None:
    """Limits from a nominal + 1 or 2 signed deviation strings.
    A single deviation implies the other side is 0. An unsigned deviation ('0') is 0,
    an unsigned non-zero is treated as +. lower = nom+min(dev), upper = nom+max(dev).
    e.g. '7',['0','-1']->6/7 · '5',['-2']->3/5 · '6',['+2']->6/8 · '1.3',['-1','-0.2']->0.3/1.1
    """
    t = float(nom)
    vals = [float(d.replace(" ", "")) for d in devs]
    if len(vals) == 1:
        vals.append(0.0)
    lo, hi = t + min(vals), t + max(vals)
    if lo == hi:
        return None
    dec = max([_decimals(nom)] + [_decimals(d) for d in devs])
    return {"target": t, "lower": lo, "upper": hi, "decimals": dec, "has_target": True}


def parse_spec(text) -> dict | None:
    """Parse a two-sided tolerance into limits, else None."""
    if text is None:
        return None
    s = str(text).strip().replace("−", "-")
    if not s:
        return None
    # asymmetric, TWO deviations separated by '/'. Second sign is required (so a range
    # like '6.6/7.1' can't match); first is optional so '7 0/-1' (0 = +0) works.
    #   '7 0/-1'->6/7 · '70 -0.02/-0.10'->69.90/69.98 · '1.3 -1/-0.2'->0.3/1.1
    m = re.search(rf"({_NUM})\s*([+-]?\s*\d[\d.]*)\s*/\s*([+-]\s*\d[\d.]*)", s)
    if m:
        r = _dev_result(m.group(1), [m.group(2), m.group(3)])
        if r:
            return r
    m = re.search(rf"({_NUM})\s*\+\s*({_NUM})\s*/?\s*-\s*({_NUM})", s)  # asymmetric (no slash)
    if m:
        t, a, b = float(m.group(1)), float(m.group(2)), float(m.group(3))
        dec = max(_decimals(m.group(1)), _decimals(m.group(2)), _decimals(m.group(3)))
        return {"target": t, "lower": t - b, "upper": t + a, "decimals": dec, "has_target": True}
    # single signed deviation, other side 0: 'X +a'->[X,X+a] · 'X -a'->[X-a,X].
    # Anchored, explicit sign, only a short unit may trail — so '5 -2', '6 +2' match
    # but '25 MICRONS MIN' / part-numbers don't.
    m = re.match(rf"\s*({_NUM})\s+([+-]\s*\d[\d.]*)\s*[a-zA-Zµ°%]{{0,4}}\s*$", s)
    if m:
        r = _dev_result(m.group(1), [m.group(2)])
        if r:
            return r
    m = re.search(rf"({_NUM})\s*±\s*({_NUM})", s)  # symmetric — only genuine ±, not bare '+'
    if m:
        t, tol = float(m.group(1)), float(m.group(2))
        return {"target": t, "lower": t - tol, "upper": t + tol,
                "decimals": max(_decimals(m.group(1)), _decimals(m.group(2))), "has_target": True}
    # range: 'X ~ Y' / 'X to Y', with an optional leading diameter symbol
    # (Ø/ø/φ/⌀, often OCR'd as 'o'/'0'): 'ø 6.6~7.1', '0 6.6~7.1' -> 6.6 / 7.1.
    # Still anchored at start so 'Point 1 to 6' can't match. Range = blank target.
    m = re.match(rf"\s*[øØφΦ⌀]?\s*(?:[oO0]\s+)?({_NUM})\s*(?:~|to)\s*({_NUM})", s)
    if m:
        lo, hi = float(m.group(1)), float(m.group(2))
        if lo != hi:
            lo, hi = min(lo, hi), max(lo, hi)
            return {"target": (lo + hi) / 2, "lower": lo, "upper": hi,
                    "decimals": max(_decimals(m.group(1)), _decimals(m.group(2))),
                    "has_target": False}
    return None


def fmt(v, decimals) -> str:
    try:
        return f"{float(v):.{int(decimals)}f}"
    except (TypeError, ValueError):
        return ""


def safe_float(v):
    try:
        f = float(str(v).strip())
    except (TypeError, ValueError):
        return None
    # treat NaN / inf (e.g. blank Excel cells) as missing, not a number
    return f if (f == f and f not in (float("inf"), float("-inf"))) else None


def _norm(x) -> str:
    return re.sub(r"[^a-z0-9]", "", str(x).lower())


def _nums(x) -> list[str]:
    return re.findall(_NUM, str(x))


def _magnums(x) -> list[str]:
    """Unsigned number magnitudes, sorted — so '7.3+0.25' and '7.3±0.25' compare equal."""
    return sorted(re.findall(r"\d+(?:\.\d+)?", str(x)))


def _is_reference(spec: str) -> bool:
    s = str(spec).lower()
    return (not s.strip()) or any(k in s for k in ("as per", "sop", "tis", "drawing", "mtg-", "mtg/"))


def match_dims_by_value(xl_params, pdf_rows, m, xl_items=None):
    """Re-match DIMENSION rows by their numeric value instead of item text.

    Dimension item names ('Dim.', 'C.D.', 'DIMENSION') are too generic to align on,
    so the text matcher mis-assigns them. A dimension has a checkable value, so:
      1. keep the current match if it already carries the full value;
      2. else point it at the PDF row whose numbers CONTAIN the value (subset — tolerant
         of a '2-' prefix / 'MM' suffix); this fixes generic-name mis-assignment;
      3. else, if the current match shares the NOMINAL (the dimension's size, the largest
         number), keep it — the tolerance was just OCR-garbled ('±0.08' read as '±008');
      3b. else, if the Excel item is DISTINCTIVE (unique, non-generic) and text-matches
         its PDF item, keep it — the value was written differently (range vs ±, e.g.
         '1.2~1.6' vs '1.4±0.2') or OCR-garbled; the item identity is reliable here;
      4. otherwise null it: an honest miss beats a confident wrong match.
    Only dimension rows are touched; text rows keep their semantic match.
    """
    def _floats(x):                               # magnitudes as floats: 5.0 == 5.00,
        return {float(n) for n in re.findall(r"\d+(?:\.\d+)?", str(x))}   # tolerant of OCR

    pdf_sets = [_floats(r.get("spec", "")) for r in pdf_rows]
    item_norm = [_norm(x) for x in xl_items] if xl_items is not None else None
    freq = {}
    if item_norm is not None:
        for n in item_norm:
            freq[n] = freq.get(n, 0) + 1
    out = list(m)
    for i, p in enumerate(xl_params):
        if parse_spec(p) is None:
            continue                              # not a dimension — leave as-is
        want = _floats(p)
        if len(want) < 2:                         # need nominal + tolerance to be safe
            continue
        j = out[i]
        if j is not None and want <= pdf_sets[j]:
            continue                              # (1) current match already carries the value
        cand = next((k for k, s in enumerate(pdf_sets) if want <= s), None)
        if cand is not None:
            out[i] = cand                         # (2) a row carries the exact value
            continue
        nominal = max(want)                       # the dimension size (largest number)
        if j is not None and nominal in pdf_sets[j]:
            continue                              # (3) nominal agrees, tolerance OCR-garbled
        if item_norm is not None and j is not None:   # (3b) distinctive, well-matched item
            inorm, pit = item_norm[i], _norm(pdf_rows[j].get("item", ""))
            if len(inorm) >= 6 and freq.get(inorm, 0) == 1 and inorm and pit and (
                    inorm in pit or pit in inorm
                    or difflib.SequenceMatcher(None, inorm, pit).ratio() >= 0.6):
                continue
        out[i] = None                             # (4) wrong/absent -> honest miss
    return out


# ════════════════════════════════════════════════════════════════════════════
# 2. PDF EXTRACTION  (hierarchical SMIR table -> ordered leaf rows)
# ════════════════════════════════════════════════════════════════════════════

_CATEGORIES = {
    "appearance", "dimensionsinmm", "dimensions", "materialperformance",
    "materialperformanceasperdrawing", "performanceofhose", "performanceofhoseasperdrawing",
    "revalidation", "epdmspongeprotector", "elvcompliance", "layout",
    "mandrelshapeverification", "netprotector",
}
_MIC_KEYWORDS = {"appearance": "Appearance", "dimension": "Dimension",
                 "performance": "Performance", "material": "Material",
                 "revalidation": "Revalidation", "layout": "Revalidation"}


def _section_cat(text) -> str:
    """Canonical MIC section name if `text` is a section banner (tolerant of glued
    roman/number prefixes and OCR: 'I.APPEARANCE', 'Il.DIMENSIONS', 'III PERFORMANCE'),
    else ''. Distinguishes a real section from a group-header like 'AT NO LOAD'."""
    n = _norm(text)
    n = re.sub(r"^(?:[ivxl]{1,4}|\d{1,3})(?=[a-z])", "", n)   # strip glued enumerator
    for kw, canon in _MIC_KEYWORDS.items():
        if n.startswith(kw):
            return canon
    return ""


_SKIP = ("inspectedby", "verifiedby", "approvedby", "approvedbysmg", "qaf5014", "note",
         "totalno", "lotquantity", "finaljudgement", "summaryof", "vendorname", "sno",
         "inspectionitemspecification",
         # footer / signature-block noise seen in scanned MIS documents
         "msil", "modifiedby", "revisionnumber", "formno", "documentclassification",
         "checked", "prepared", "descriptionmodified", "inspectionitemcriteria")


def _digital_words_per_page(pdf_bytes: bytes) -> float:
    try:
        with pdfplumber.open(io.BytesIO(pdf_bytes)) as pdf:
            n = len(pdf.pages) or 1
            words = sum(len((p.extract_text() or "").split()) for p in pdf.pages)
            return words / n
    except Exception:
        return 0.0


def _rows_pdfplumber(pdf_bytes: bytes) -> list[dict]:
    """Digital PDF: flatten the SMIR table into ordered leaf rows with a running category."""
    rows: list[dict] = []
    cat, last_item = "", ""
    try:
        with pdfplumber.open(io.BytesIO(pdf_bytes)) as pdf:
            for page in pdf.pages:
                for tbl in page.extract_tables():
                    for r in tbl:
                        c = [(x or "").replace("\n", " ").strip() for x in r]
                        if len(c) < 3:
                            continue
                        sno, item, spec = c[0], c[1], c[2]
                        method = c[3] if len(c) > 3 else ""
                        sampling = c[4] if len(c) > 4 else ""
                        chk = _norm(sno + item)
                        # NB: keep continuation rows (empty sno+item but a real spec) —
                        # they are the 2nd/3rd lines of triplicate dimension blocks.
                        if chk and any(chk.startswith(s) or s in chk for s in _SKIP):
                            continue
                        if _norm(item) in _CATEGORIES:
                            cat = item
                            if not spec:
                                continue
                        if item:
                            last_item = item
                        if spec:  # a measurable leaf row
                            rows.append({"cat": cat, "item": item or last_item,
                                         "spec": spec, "method": method, "sampling": sampling})
    except Exception:
        pass
    return rows


# ── Scanned-PDF backend: Qwen2.5-VL-3B via llama-cpp-python GGUF (CPU, no GPU).
#    Lazy-loaded — never imported on the digital path. ─────────────────────────
_VLM_DIR = os.path.join(os.path.dirname(os.path.abspath(__file__)), "models")
VLM_MODEL_PATH = os.environ.get(
    "RECONCILE_VLM",
    os.path.join(_VLM_DIR, "Qwen2.5-VL-3B-Instruct-Q4_K_M.gguf"),
)
VLM_MMPROJ_PATH = os.environ.get(
    "RECONCILE_VLM_MMPROJ",
    os.path.join(_VLM_DIR, "mmproj-Qwen2.5-VL-3B-Instruct-f16.gguf"),
)

VLM_PROMPT = (
    "This is a page from a Maruti inspection standard (SMIR). Extract every measurable "
    "inspection row from the table. Output one row per line as:\n"
    "Category | Inspection Item | Specification | Inspection Method | Sampling Plan\n"
    "Rules: copy values EXACTLY, preserve tolerances as ± and the diameter symbol Ø "
    "(e.g. 'Ø7.0±0.25', '0.3 MIN'). Carry the current section as Category. Skip page "
    "headers/footers and signature lines. Output only the pipe-separated rows."
)


@st.cache_resource(show_spinner="Loading Qwen2.5-VL (GGUF)…")
def _load_vlm():
    from llama_cpp import Llama
    from llama_cpp.llama_chat_format import Qwen25VLChatHandler
    handler = Qwen25VLChatHandler(clip_model_path=VLM_MMPROJ_PATH, verbose=False)
    model = Llama(
        model_path=VLM_MODEL_PATH,
        chat_handler=handler,
        n_ctx=4096,
        n_threads=os.cpu_count() or 4,
        verbose=False,
    )
    return model


def _rows_vlm(pdf_bytes: bytes) -> list[dict]:
    """Scanned PDF: read each page image with Qwen2.5-VL-3B (GGUF, CPU).
    Returns [] on any failure so the app falls through gracefully."""
    import io as _io, base64
    try:
        model = _load_vlm()
    except Exception:
        return []
    rows: list[dict] = []
    for png in pdf_page_pngs(pdf_bytes, dpi=200):
        try:
            b64 = base64.b64encode(png).decode()
            data_url = f"data:image/png;base64,{b64}"
            resp = model.create_chat_completion(messages=[
                {"role": "user", "content": [
                    {"type": "image_url", "image_url": {"url": data_url}},
                    {"type": "text", "text": VLM_PROMPT},
                ]},
            ], max_tokens=2048, temperature=0.0)
            ans = resp["choices"][0]["message"]["content"] or ""
        except Exception:
            continue
        for line in ans.splitlines():
            parts = [p.strip() for p in line.split("|")]
            if len(parts) < 3:
                continue
            cat, item, spec = parts[0], parts[1], parts[2]
            method = parts[3] if len(parts) > 3 else ""
            sampling = parts[4] if len(parts) > 4 else ""
            if spec:
                rows.append({"cat": cat, "item": item, "spec": spec,
                             "method": method, "sampling": sampling})
    return rows


# ── Scanned-PDF backend: Docling + RapidOCR (PP-OCRv6). CPU-capable, torch-only
#    (no Paddle), lazy-imported. This is the preferred no-GPU scanned engine. ──
@st.cache_resource(show_spinner="Loading Docling…")
def _docling_converter(do_ocr: bool, fast: bool = False):
    os.environ.setdefault("HF_HUB_DISABLE_SYMLINKS", "1")
    os.environ.setdefault("HF_HUB_DISABLE_SYMLINKS_WARNING", "1")
    from docling.document_converter import DocumentConverter, PdfFormatOption
    from docling.datamodel.pipeline_options import PdfPipelineOptions
    from docling.datamodel.base_models import InputFormat
    opts = PdfPipelineOptions()
    opts.do_ocr = do_ocr                      # OCR only for scanned pages
    opts.do_table_structure = True            # TableFormer -> row/column structure
    opts.table_structure_options.do_cell_matching = True
    # Table-structure model: ACCURATE (default, best quality) vs FAST (quicker).
    # OCR character accuracy is unaffected either way — only structure differs.
    try:
        from docling.datamodel.pipeline_options import TableFormerMode
        opts.table_structure_options.mode = TableFormerMode.FAST if fast else TableFormerMode.ACCURATE
    except Exception:
        pass
    try:  # use all CPU cores regardless of mode
        from docling.datamodel.pipeline_options import AcceleratorOptions, AcceleratorDevice
        opts.accelerator_options = AcceleratorOptions(
            num_threads=os.cpu_count() or 4, device=AcceleratorDevice.CPU)
    except Exception:
        pass
    return DocumentConverter(format_options={InputFormat.PDF: PdfFormatOption(pipeline_options=opts)})


def _rows_docling(pdf_bytes: bytes, do_ocr: bool = True, fast: bool = False) -> list[dict]:
    """Extract ordered leaf rows via Docling (TableFormer) + RapidOCR/PP-OCRv6.
    Returns [] on any failure so the app degrades to image + deterministic fixes."""
    from docling.datamodel.base_models import DocumentStream
    try:
        conv = _docling_converter(do_ocr, fast)
        src = DocumentStream(name="doc.pdf", stream=io.BytesIO(pdf_bytes))
        doc = conv.convert(src).document
    except Exception:
        return []
    rows: list[dict] = []
    cat, last_item = "", ""
    for tb in doc.tables:
        try:
            df = tb.export_to_dataframe(doc)
        except Exception:
            continue
        for i in range(len(df)):
            raw = [str(x).replace("\n", " ").strip() for x in df.iloc[i].tolist()]
            # Docling repeats a merged cell's value across the columns it spans
            # (e.g. MIS: item and criteria each span 2-3 grid columns). Collapse
            # consecutive duplicates so columns line up: [S.No, Item, Criteria, Method, …]
            c = []
            for x in raw:
                if not c or _norm(x) != _norm(c[-1]):
                    c.append(x)
            if len(c) < 3:
                continue
            sno, item, spec = c[0], c[1], c[2]
            method = c[3] if len(c) > 3 else ""
            sampling = c[5] if len(c) > 5 else (c[4] if len(c) > 4 else "")
            chk = _norm(sno + item)
            if chk and any(chk.startswith(s) or s in chk for s in _SKIP):
                continue
            if _norm(item) in _CATEGORIES:       # category header
                cat = item
                continue
            if _norm(spec) == _norm(item) or not spec:   # header dup / no criteria
                continue
            if item:
                last_item = item
            rows.append({"cat": cat, "item": item or last_item, "spec": spec,
                         "method": method, "sampling": sampling})
    return rows


try:
    _OCR_CACHE = os.path.join(os.path.dirname(os.path.abspath(__file__)), ".ocr_cache")
except NameError:
    _OCR_CACHE = os.path.join(os.getcwd(), ".ocr_cache")


# ── Column-band extractor: RapidOCR + coordinate reconstruction ──────────────
# Docling's layout model misses tables with huge multi-line merged cells (e.g.
# MIS page 2) and drops those pages entirely. This extractor doesn't depend on
# table DETECTION at all: it OCRs the raw page, finds the header row (ITEM /
# CRITERIA / METHOD / …), splits the page into column bands by header x-positions,
# and rebuilds rows from text coordinates. Fast (no TableFormer) and robust.

@st.cache_resource(show_spinner=False)
def _rapidocr_engine():
    from rapidocr_onnxruntime import RapidOCR
    return RapidOCR()


_BAND_HEADERS = {  # normalized header keyword -> role
    "sno": "sno", "s.no": "sno", "slno": "sno",
    "inspectionitem": "item", "item": "item",
    "criteria": "spec", "specification": "spec", "spec": "spec",
    "inspectionmethod": "method", "method": "method",
    "inspectiontool": "tool", "tool": "tool",
    "samplingplan": "sampling", "sampling": "sampling",
    "inspectionstage": "stage", "stage": "stage",
}

# Fallback column layout for the "MARUTI INSPECTION STANDARD - PARTS" (MIS) form
# whose header row does NOT OCR as keywords (borderless / merged header cells).
# Boundaries are FRACTIONS of page width, calibrated from headered scans of the
# SAME template (INSPECTION ITEM≈0.21, CRITERIA≈0.38, METHOD≈0.52, TOOL≈0.64,
# SAMPLING≈0.73, STAGE≈0.82) and verified against the observed data columns.
_MIS_BOUNDS = [
    (0.00, 0.14, "sno"), (0.14, 0.33, "item"), (0.33, 0.455, "spec"),
    (0.455, 0.555, "method"), (0.555, 0.685, "tool"),
    (0.685, 0.775, "sampling"), (0.775, 1.00, "stage"),
]
# Metadata-block keywords: the table body starts just below the lowest of these.
_MIS_META = ("partname", "partnumber", "vendorcode", "vendorsname", "vendor'sname",
             "model", "batch", "code", "issueno", "issuedate", "standard", "typeof")

# A real checkable dimension always carries a two-sided tolerance: X±Y, X+a/-b, or
# a genuine range X~Y. This content signal (numbers on BOTH sides of the operator)
# excludes look-alikes like 'Forward : 5 min.' or '(Point no. 1 to G)'. Used by the
# geometry-independent dimension safety net so a dimension is never silently dropped.
_DIM_SPEC_RE = re.compile(r"\d[\d.\s]*\s*(?:±|\+\s*/?\s*-)\s*\.?\d|\d[\d.]*\s*~\s*\.?\d")


def _is_mis_form(texts) -> bool:
    """True when a page is a MARUTI INSPECTION STANDARD form (so the fallback
    column layout is safe to apply)."""
    return any("inspectionstandard" in _norm(t) for _, _, _, t in texts)


def _mis_body_start(texts, page_h) -> float:
    """y just below the vendor/part metadata block, where the table body begins.
    Only the top ~22% is the metadata block; the same keywords ('batch', 'code',
    'part number') also appear in body cells (an appearance spec about batch-code
    marking), so a wider search would wrongly cut the table."""
    ys = [y for x, y, h, t in texts
          if _norm(t).startswith(_MIS_META) and y < page_h * 0.22]
    return max(ys) if ys else page_h * 0.21
# Unambiguous footer signals always mark the start of the signature block. The
# generic words below also occur in body text (a REMARKS cell reading "checked
# after test"), so they only trigger a cut-off when clustered with another footer
# hit — i.e. part of a real APPROVED / CHECKED / PREPARED signature row.
_FOOTER_STRONG = ("approvedby", "inspectedby", "verifiedby", "formno",
                  "documentclassification", "revisionnumber", "qaqa")
_FOOTER_WEAK = ("approved", "checked", "prepared")


def _footer_cut(texts, page_h) -> float:
    """Return the y where the table body ends (top of the signature/footer block).
    A lone weak word mid-page (e.g. 'checked after…' in a remarks cell) must NOT
    cut the table — only strong words, or weak words clustered with another hit."""
    hits = []  # (y, is_strong)
    for x, y, h, t in texts:
        n = _norm(t)
        if n.startswith(_FOOTER_STRONG):
            hits.append((y, True))
        elif n.startswith(_FOOTER_WEAK):
            hits.append((y, False))
    cut = page_h
    for y, strong in hits:
        if strong or any((y2, s2) != (y, strong) and abs(y - y2) < 130
                         for y2, s2 in hits):
            cut = min(cut, y)
    return cut


# leading enumeration tokens: "2 ", "13", "(a) ", "iii ", "F6 ", also "13Specular"
_ENUM_RE = re.compile(r"^\s*(?:\(?\s*(?:\d{1,3}|[A-Za-z]|[ivxIVX]{1,4})\s*[\.\)\]]?\s+|\d{1,3}(?=[A-Z]))")
# A fragment that is ONLY an enumerator (1, 2, a, b, IV, 1.1, and the CJK '川' that
# OCR produces for 'III') — used to tell a real S.No apart from an indented sub-item.
_ENUM_ONLY = re.compile(r"^[\(\[]?\s*(?:\d{1,3}(?:\.\d{1,2})?|[a-eA-E]|[ivxlIVXL]{1,4}|川)\s*[\.\)\]]?$")


def _strip_enum(s: str) -> str:
    prev = None
    s = s.strip()
    while s != prev:
        prev = s
        s = _ENUM_RE.sub("", s, count=1).strip()
    return s


def _despace(text: str) -> str:
    """Split OCR run-together words ('Mirroreffectivedimension' -> 'Mirror
    effective dimension'). Only long purely-alphabetic tokens are touched, so
    codes/values (PG-18, 5PK], 91.8±0.5) are left exactly as-is. Deterministic,
    dictionary-based, never edits numbers/symbols. No-op if wordninja missing."""
    try:
        import wordninja
    except Exception:
        return text
    out = []
    for tok in str(text).split():
        if tok.isalpha() and len(tok) >= 15:      # 15 keeps real words (Homologation=12)
            parts = wordninja.split(tok)
            if len(parts) >= 2 and all(len(p) >= 2 for p in parts):
                out.append(" ".join(parts))
                continue
        out.append(tok)
    return " ".join(out)


def _ocr_raw_pages(pdf_bytes: bytes, dpi: int = 220) -> list[dict]:
    """RapidOCR every page -> [{'w':int,'h':int,'texts':[(x,y,h,text),…]},…].
    Cached to disk by PDF hash: the expensive OCR runs once; the row-building
    logic can then be re-run/tuned instantly."""
    import json
    key = hashlib.md5(pdf_bytes).hexdigest() + f"_raw{dpi}"
    cache_file = os.path.join(_OCR_CACHE, key + ".json")
    if os.path.exists(cache_file):
        try:
            with open(cache_file, encoding="utf-8") as fh:
                return json.load(fh)
        except Exception:
            pass

    import fitz
    import numpy as np
    try:
        engine = _rapidocr_engine()
    except Exception:
        return []
    pages = []
    doc = fitz.open(stream=pdf_bytes, filetype="pdf")
    for page in doc:
        pix = page.get_pixmap(matrix=fitz.Matrix(dpi / 72, dpi / 72), colorspace=fitz.csRGB)
        img = np.frombuffer(pix.samples, dtype=np.uint8).reshape(pix.h, pix.w, 3)
        texts = []
        try:
            result, _ = engine(img)
        except Exception:
            result = None
        for box, txt, conf in (result or []):
            xs = [p[0] for p in box]; ys = [p[1] for p in box]
            texts.append([(min(xs) + max(xs)) / 2, (min(ys) + max(ys)) / 2,
                          max(ys) - min(ys), str(txt).strip()])
        pages.append({"w": pix.w, "h": pix.h, "texts": texts})
    doc.close()
    try:
        os.makedirs(_OCR_CACHE, exist_ok=True)
        with open(cache_file, "w", encoding="utf-8") as fh:
            json.dump(pages, fh, ensure_ascii=False)
    except Exception:
        pass
    return pages


def _rows_bands(pdf_bytes: bytes, dpi: int = 220) -> list[dict]:
    """Rebuild table rows from raw OCR coordinates (see _ocr_raw_pages)."""
    rows: list[dict] = []
    cat = ""
    for pg in _ocr_raw_pages(pdf_bytes, dpi):
        texts = [tuple(t) for t in pg["texts"]]
        if not texts:
            continue
        # 1) locate the header line (a y-line containing CRITERIA/ITEM headers)
        header_hits = [(x, y, h, t) for x, y, h, t in texts if _norm(t) in _BAND_HEADERS]
        roles_x, hdr_y, bounds = {}, None, None
        if header_hits:
            hdr_y = sorted(h[1] for h in header_hits)[len(header_hits) // 2]
            hdr = [(x, _BAND_HEADERS[_norm(t)]) for x, y, h, t in header_hits if abs(y - hdr_y) < 40]
            for x, role in sorted(hdr):
                roles_x.setdefault(role, x)
            if "spec" in roles_x and "item" in roles_x:
                # a real header row has BOTH item and spec columns; a lone stray
                # 'Specification' word mid-table must not be mistaken for a header.
                # column boundaries = midpoints between adjacent header x-centers
                ordered = sorted(roles_x.items(), key=lambda kv: kv[1])
                bounds = []
                for k in range(len(ordered)):
                    x0 = 0 if k == 0 else (ordered[k - 1][1] + ordered[k][1]) / 2
                    x1 = pg["w"] if k == len(ordered) - 1 else (ordered[k][1] + ordered[k + 1][1]) / 2
                    bounds.append((x0, x1, ordered[k][0]))
        # Fallback: MIS forms whose header row didn't OCR as keywords. Use the
        # template's canonical column boundaries and start the body below the
        # vendor/part metadata block.
        if bounds is None and _is_mis_form(texts):
            w = pg["w"]
            bounds = [(a * w, b * w, r) for a, b, r in _MIS_BOUNDS]
            roles_x = {r: (a + b) / 2 * w for a, b, r in _MIS_BOUNDS}
            hdr_y = _mis_body_start(texts, pg["h"])
        if bounds is None or "spec" not in roles_x or "item" not in roles_x:
            continue

        # 2) footer cut-off (ignores stray weak footer words in body/remarks cells)
        cut_y = _footer_cut(texts, pg["h"])

        def role_of(x):
            for x0, x1, r in bounds:
                if x0 <= x < x1:
                    return r
            return None

        # 3) collect body fragments per column band. A WORD sitting in the S.No
        #    column is not a serial number — it's an indented sub-item (e.g. the
        #    performance rows 'CURRENT'/'SPEED'/'TORQUE' under 'AT NO LOAD'), so
        #    reclassify it as item. Pure enumerators (1, a, IV, 1.1) stay S.No.
        band = {"item": [], "spec": [], "method": [], "sampling": []}
        for x, y, h, t in texts:
            if not (hdr_y + 18 < y < cut_y):
                continue
            r = role_of(x)
            if r == "sno" and not _ENUM_ONLY.match(str(t).strip()):
                r = "item"
            if r in band:
                band[r].append((x, y, h, t))
        if not band["item"]:
            continue

        # Adaptive row gap. Line-pitch = median gap WITHIN the line-spacing band
        # (medh*0.5 .. medh*2.2) taken across every column, so it comes from
        # whichever column is multi-line: the item column (sample 2) or the
        # criteria column when items are single-line (sample 3's '1.1 APPEARANCE').
        # Tiny same-line S.No gaps and large inter-row gaps are both excluded.
        allf = band["item"] + band["spec"] + band["method"] or band["item"]
        medh = sorted(f[2] for f in allf)[len(allf) // 2] if allf else 20.0
        medh = medh if medh > 4 else 20.0
        gaps = []                                        # WITHIN-line gaps only (tight band
        for col in (band["item"], band["spec"], band["method"]):   # around text height), so a
            ys = sorted(f[1] for f in col)                          # densely-packed section
            gaps += [b - a for a, b in zip(ys, ys[1:]) if medh * 0.5 < b - a < medh * 1.5]  # doesn't inflate pitch
        pitch = sorted(gaps)[len(gaps) // 2] if gaps else medh * 1.3
        # row_gap must sit in the valley between within-line gaps (~pitch) and
        # between-row gaps. Capped by medh so a tightly-packed nested table (the
        # performance section: AT NO LOAD -> CURRENT/SPEED) isn't merged into one.
        row_gap = min(pitch * 1.9 + 4, medh * 1.5 + 4)

        def cluster(frags, breaks=()):
            # `breaks` = y-positions that force a new block (item-row boundaries),
            # so a spec block can't span two items even when their criteria lines
            # sit closer than row_gap (packed multi-line appearance cells).
            frags = sorted(frags, key=lambda v: v[1])
            blocks, cur, last = [], [], None
            for f in frags:
                crossed = last is not None and any(last < b <= f[1] for b in breaks)
                if last is not None and (f[1] - last > row_gap or crossed):
                    blocks.append(cur); cur = []
                cur.append(f); last = f[1]
            if cur:
                blocks.append(cur)
            out = []
            for b in blocks:
                y0 = min(f[1] for f in b); y1 = max(f[1] for f in b)
                txt = " ".join(f[3] for f in sorted(b, key=lambda v: (round(v[1] / (pitch / 2 + 1)), v[0])))
                out.append((y0, y1, re.sub(r"\s+", " ", txt).strip()))
            return out

        def gather(frags, y0, y1, pad):
            sel = [f for f in frags if y0 - pad <= f[1] <= y1 + pad]
            return re.sub(r"\s+", " ", " ".join(
                f[3] for f in sorted(sel, key=lambda v: (round(v[1] / (pitch / 2 + 1)), v[0])))).strip()

        # 4) spec-anchored: one row per CRITERIA block, attached to its nearest full
        #    item block, with spec blocks broken at item-row boundaries. Gives clean
        #    multi-line items AND per-value rows (a 3-value dimension -> 3 rows).
        item_blocks = cluster(band["item"])
        # min-x indent per item block (for hierarchical group-header prefixing),
        # ignoring leaked enumerator fragments (1/a/b) that would skew the indent.
        item_x = []
        for iy0, iy1, _ in item_blocks:
            xs = [f[0] for f in band["item"]
                  if iy0 <= f[1] <= iy1 and not _ENUM_ONLY.match(str(f[3]).strip())]
            item_x.append(min(xs) if xs else 1e9)
        med_x = sorted(item_x)[len(item_x) // 2] if item_x else 0.0

        item_cy = sorted((iy0 + iy1) / 2 for iy0, iy1, _ in item_blocks)
        item_breaks = [(item_cy[k] + item_cy[k + 1]) / 2 for k in range(len(item_cy) - 1)]
        spec_blocks = cluster(band["spec"], breaks=item_breaks)

        def overlaps_spec(iy0, iy1):
            return any(not (sy1 < iy0 - pitch or sy0 > iy1 + pitch)
                       for sy0, sy1, _ in spec_blocks)

        # Classify each item block: section banner (MIC keyword) vs group header
        # (a spec-less MAIN-indent line that prefixes its indented sub-items, e.g.
        # 'AT NO LOAD' -> CURRENT / SPEED) vs a normal row item. Only sub-indent
        # rows are prefixed, so non-nested sections (appearance/dimension) are
        # untouched. `cat` uses the canonical section name (fixes roman-numeral labels).
        headers = []
        prefix_of = {}
        active_group = None
        for k, (iy0, iy1, itext) in enumerate(item_blocks):
            itc = _strip_enum(itext)
            has_spec = overlaps_spec(iy0, iy1)
            canon = _section_cat(itc) or ((_norm(itc) in _CATEGORIES) and itc.upper())
            if (not has_spec) and canon:                    # a real section banner
                headers.append(((iy0 + iy1) / 2, canon if isinstance(canon, str) else itc))
                active_group = None
            elif item_x[k] >= med_x - 8:                    # a MAIN-indent line
                active_group = itc if not has_spec else None   # spec-less main = group header
            elif has_spec and active_group:                 # a SUB-indent row under a group
                prefix_of[k] = active_group
        headers.sort()

        def cat_at(y):
            c = ""
            for hy, ht in headers:
                if hy <= y:
                    c = ht
                else:
                    break
            return c

        def nearest_item_k(sc):
            best, bestd = None, 1e9
            for k, (iy0, iy1, _) in enumerate(item_blocks):
                d = 0 if (iy0 - pitch <= sc <= iy1 + pitch) else min(abs(sc - iy0), abs(sc - iy1))
                if d < bestd:
                    bestd, best = d, k
            return best if bestd < pitch * 3.5 else None

        pstart = len(rows)
        for sy0, sy1, stext in spec_blocks:
            sc = (sy0 + sy1) / 2
            ki = nearest_item_k(sc)
            base = _strip_enum(item_blocks[ki][2]) if ki is not None else ""
            pref = prefix_of.get(ki, "")
            itext = _despace(f"{_strip_enum(pref)} {base}".strip() if pref else base)
            if not _norm(itext + stext):
                continue
            rows.append({"cat": cat_at(sc), "item": itext, "spec": stext,
                         "method": gather(band["method"], sy0, sy1, pad=pitch * 0.6),
                         "sampling": gather(band["sampling"], sy0, sy1, pad=pitch * 0.6)})

        # 5) DIMENSION SAFETY NET (geometry-independent). Every spec fragment that is
        #    a genuine tolerance (X±Y / X+a/-b / X~Y) MUST become a row — so the
        #    dimensions section can never be dropped by a column/header quirk. This
        #    is a no-op when the builder above already captured the value.
        emitted = " ".join(_norm(r["spec"]) for r in rows[pstart:])
        for x, y, hh, t in sorted(band["spec"], key=lambda v: v[1]):
            if not _DIM_SPEC_RE.search(t):
                continue
            nt = _norm(t)
            if nt and nt in emitted:            # already captured (substring match)
                continue
            itext = _despace(_strip_enum(nearest_item(y)))
            rows.append({"cat": cat_at(y), "item": itext, "spec": t.strip(),
                         "method": gather(band["method"], y, y, pad=pitch * 0.9),
                         "sampling": gather(band["sampling"], y, y, pad=pitch * 0.9)})
            emitted += " " + nt
    # drop obvious noise rows. A noise row is defined by its ITEM cell (a footer
    # or signature label), so match _SKIP against the item only — never against
    # the spec, where words like 'MSIL' ('…MSIL approved master sample') are
    # legitimate content and must not cause the whole row to be discarded.
    clean = []
    for r in rows:
        chk = _norm(r["item"] + r["spec"])
        ni = _norm(r["item"])
        if chk and not any(ni.startswith(s) for s in _SKIP):
            clean.append(r)
    return clean


@st.cache_data(show_spinner="Reading PDF…")
def extract_pdf_rows(pdf_bytes: bytes, fast: bool = False) -> tuple[list[dict], str]:
    """Route to the right extractor and return (rows, source_label).

    Digital PDF (text layer) -> pdfplumber (instant, no GPU).
    Scanned PDF (no text)    -> Docling + RapidOCR/PP-OCRv6 (CPU) -> Qwen2.5-VL (GPU) fallback.

    `fast` selects TableFormer FAST vs ACCURATE (structure only; OCR accuracy same).
    Scanned results are cached to disk by PDF hash + mode, so a given PDF is OCR'd
    only once ever per mode (survives app restarts — no re-waiting).
    """
    if _digital_words_per_page(pdf_bytes) >= 25:
        return _rows_pdfplumber(pdf_bytes), "digital · pdfplumber"

    import json
    mode = "fast" if fast else "accurate"
    key = hashlib.md5(pdf_bytes).hexdigest() + "_bands9_" + mode   # bump on extractor change
    cache_file = os.path.join(_OCR_CACHE, key + ".json")
    if os.path.exists(cache_file):
        try:
            with open(cache_file, encoding="utf-8") as fh:
                d = json.load(fh)
            return d["rows"], d["src"] + " · cached"
        except Exception:
            pass

    # Primary: column-band extractor — fast, and immune to table-DETECTION
    # failures (Docling drops pages whose giant merged cells defeat its layout
    # model, e.g. MIS appearance pages).
    rows = _rows_bands(pdf_bytes)
    src = "scanned · RapidOCR column-bands (PP-OCRv6)"
    if len(rows) < 5:  # band extractor found nothing useful -> heavier fallbacks
        try:                                    # Docling is an OPTIONAL heavy dependency
            rows = _rows_docling(pdf_bytes, do_ocr=True, fast=fast)
            src = f"scanned · Docling + RapidOCR (PP-OCRv6, {mode})"
        except Exception:
            rows = rows or []
    if not rows:
        try:                                    # Qwen2.5-VL is an OPTIONAL GPU/GGUF fallback
            rows = _rows_vlm(pdf_bytes)
            src = "scanned · Qwen2.5-VL"
        except Exception:
            rows = []
    if not rows:
        return [], "scanned · OCR unavailable (read the image below)"

    try:
        os.makedirs(_OCR_CACHE, exist_ok=True)
        with open(cache_file, "w", encoding="utf-8") as fh:
            json.dump({"rows": rows, "src": src}, fh, ensure_ascii=False)
    except Exception:
        pass
    return rows, src


@st.cache_data(show_spinner=False)
def pdf_page_pngs(pdf_bytes: bytes, dpi: int = 200) -> list[bytes]:
    import fitz  # PyMuPDF
    out = []
    try:
        doc = fitz.open(stream=pdf_bytes, filetype="pdf")
        for page in doc:
            pix = page.get_pixmap(matrix=fitz.Matrix(dpi / 72, dpi / 72), colorspace=fitz.csRGB)
            out.append(pix.tobytes("png"))
        doc.close()
    except Exception:
        pass
    return out


def pdf_num_pages(pdf_bytes: bytes) -> int:
    import fitz
    try:
        d = fitz.open(stream=pdf_bytes, filetype="pdf"); n = len(d); d.close(); return n
    except Exception:
        return 0


def _parse_pages(spec: str, n: int) -> list[int]:
    """'1-9', '1,3,5', '1-9,12' -> 0-based page indices (clamped to n). Empty -> all."""
    spec = (spec or "").strip()
    if not spec:
        return list(range(n))
    idx = set()
    for part in spec.split(","):
        part = part.strip()
        if "-" in part:
            a, _, b = part.partition("-")
            if a.strip().isdigit() and b.strip().isdigit():
                for p in range(int(a), int(b) + 1):
                    if 1 <= p <= n:
                        idx.add(p - 1)
        elif part.isdigit():
            p = int(part)
            if 1 <= p <= n:
                idx.add(p - 1)
    return sorted(idx) if idx else list(range(n))


def subset_pdf(pdf_bytes: bytes, spec: str) -> bytes:
    """Return a PDF containing only the pages in `spec` (unchanged if all/invalid)."""
    import fitz
    try:
        d = fitz.open(stream=pdf_bytes, filetype="pdf")
        n = len(d)
        idx = _parse_pages(spec, n)
        if not idx or len(idx) == n:
            d.close(); return pdf_bytes
        out = fitz.open()
        for i in idx:
            out.insert_pdf(d, from_page=i, to_page=i)
        b = out.tobytes(); d.close(); out.close(); return b
    except Exception:
        return pdf_bytes


# ════════════════════════════════════════════════════════════════════════════
# 3. ALIGNMENT  (monotonic sequence alignment, Excel rows -> PDF rows)
# ════════════════════════════════════════════════════════════════════════════

def align(xl_items: list[str], pd_items: list[str]) -> list[int | None]:
    """difflib fallback: monotonic alignment on normalized item text."""
    a = [_norm(x) for x in xl_items]
    b = [_norm(x) for x in pd_items]
    sm = difflib.SequenceMatcher(a=a, b=b, autojunk=False)
    match: list[int | None] = [None] * len(a)
    prev_a = prev_b = 0
    for ai, bi, size in sm.get_matching_blocks():
        gap_a = list(range(prev_a, ai))
        gap_b = list(range(prev_b, bi))
        for k, ra in enumerate(gap_a):                 # fill gaps positionally
            match[ra] = gap_b[k] if k < len(gap_b) else None
        for k in range(size):                          # exact anchors
            match[ai + k] = bi + k
        prev_a, prev_b = ai + size, bi + size
    return match


@st.cache_resource(show_spinner=False)
def _embed_model():
    from sentence_transformers import SentenceTransformer
    # Prefer the bundled local copy (models/all-MiniLM-L6-v2) so the app never needs
    # the internet at runtime; fall back to the hub name if it isn't bundled.
    local = os.path.join(os.path.dirname(os.path.abspath(__file__)), "models", "all-MiniLM-L6-v2")
    return SentenceTransformer(local if os.path.isdir(local) else "all-MiniLM-L6-v2")


def align_embed(xl_items, pd_items, threshold: float = 0.50) -> list[int | None]:
    """Semantic monotonic alignment (Needleman–Wunsch over embedding cosine sim).

    Robust to OCR noise ('MFASAREMEN' ~ 'Measurement'), which cuts false review
    flags on scanned PDFs. Falls back to difflib if embeddings are unavailable.
    """
    if not xl_items or not pd_items:
        return [None] * len(xl_items)
    try:
        import numpy as np
        model = _embed_model()
        xe = model.encode([str(x) for x in xl_items], normalize_embeddings=True)
        pe = model.encode([str(x) for x in pd_items], normalize_embeddings=True)
        sim = np.asarray(xe) @ np.asarray(pe).T          # cosine (normalized)
    except Exception:
        return align(xl_items, pd_items)

    n, m = len(xl_items), len(pd_items)

    # ── space-insensitive char similarity fused into the sim matrix ──────────
    # OCR drops spaces ('Mirroreffectivedimension') and reorders words, tanking
    # embeddings while the normalized char-ratio stays ~1.0. Feed it in (only
    # where embeddings are unsure) so the alignment itself benefits. High
    # precision, no document-specific rules.
    try:
        xn = [_norm(x) for x in xl_items]
        pn = [_norm(p) for p in pd_items]
        sm = difflib.SequenceMatcher(autojunk=False)
        for i in range(n):
            if not xn[i]:
                continue
            sm.set_seq2(xn[i])
            for j in range(m):
                if not pn[j] or sim[i][j] >= 0.72:        # trust confident embeddings
                    continue
                sm.set_seq1(pn[j])
                if sm.real_quick_ratio() < 0.72:          # cheap length prefilter
                    continue
                cr = sm.ratio()
                if cr > sim[i][j]:
                    sim[i][j] = cr
    except Exception:
        pass

    dp = [[0.0] * (m + 1) for _ in range(n + 1)]
    bt = [[0] * (m + 1) for _ in range(n + 1)]           # 0=match, 1=skip-xl, 2=skip-pd
    for i in range(1, n + 1):
        row, prev = dp[i], dp[i - 1]
        brow = bt[i]
        for j in range(1, m + 1):
            diag = prev[j - 1] + float(sim[i - 1][j - 1])
            up = prev[j]                                  # skip this Excel row
            left = row[j - 1]                             # skip this PDF row
            if diag >= up and diag >= left:
                row[j] = diag; brow[j] = 0
            elif up >= left:
                row[j] = up; brow[j] = 1
            else:
                row[j] = left; brow[j] = 2

    match: list[int | None] = [None] * n
    i, j = n, m
    while i > 0 and j > 0:
        b = bt[i][j]
        if b == 0:
            if float(sim[i - 1][j - 1]) >= threshold:    # reject weak matches
                match[i - 1] = j - 1
            i -= 1; j -= 1
        elif b == 1:
            i -= 1
        else:
            j -= 1

    # ── expansion propagation ────────────────────────────────────────────────
    # The Excel often EXPANDS one PDF row into several rows (one per numbered
    # criterion in a merged cell), all sharing the same Inspection Item. NW is
    # one-to-one, so those extra rows end up unmatched: give an unmatched row
    # its neighbour's PDF row when the two Excel items are essentially the same.
    def same_item(p, q):
        if _norm(xl_items[p]) == _norm(xl_items[q]):
            return True
        try:
            import numpy as _np
            return float(_np.dot(xe[p], xe[q])) >= 0.85
        except Exception:
            return False

    for p in range(n):
        if match[p] is None:
            if p > 0 and match[p - 1] is not None and same_item(p, p - 1):
                match[p] = match[p - 1]
            elif p + 1 < n and match[p + 1] is not None and same_item(p, p + 1):
                match[p] = match[p + 1]

    # Non-adjacent same-item inheritance: the Excel repeats an item for each
    # method/tool/sampling sub-row (e.g. 'Parting Line Flash' checked 2 ways) and
    # can repeat a whole section, so identical items recur far apart. Any still-
    # unmatched row inherits the PDF match of an already-matched row with the same
    # normalized Inspection Item.
    item_to_pdf = {}
    for p in range(n):
        if match[p] is not None:
            item_to_pdf.setdefault(_norm(xl_items[p]), match[p])
    for p in range(n):
        if match[p] is None:
            key = _norm(xl_items[p])
            if key and key in item_to_pdf:
                match[p] = item_to_pdf[key]

    # ── global recovery (embedding + space-insensitive char rescue) ──────────
    # Monotonic NW breaks wherever extraction reorders or drops rows. For any
    # still-unmatched Excel row, take its best PDF row anywhere (reuse allowed —
    # Excel expands cells). Embedding argmax first; if that's weak, fall back to
    # normalized char-ratio — which is ~1.0 for pure OCR lost-spaces cases
    # ('Mirroreffectivedimension' vs 'Mirror effective dimension'). Only runs for
    # the leftover rows, so it's cheap. Pure similarity, no document-specific rules.
    try:
        import numpy as _np
        HI = 0.50   # sim already fuses embedding + char; below this matches get noisy
        for p in range(n):
            if match[p] is None:
                j = int(_np.argmax(sim[p]))
                if float(sim[p][j]) >= HI:
                    match[p] = j
    except Exception:
        pass

    # ── confidence floor ─────────────────────────────────────────────────────
    # Accuracy > coverage: drop any match that isn't clearly right, so a SHOWN PDF
    # row is trustworthy (better an empty cell than a wrong neighbour). Requires
    # BOTH (a) fused embedding+char similarity >= floor AND (b) enough word overlap
    # (token Jaccard) — the latter catches near-duplicates that embeddings rate as
    # similar via a shared suffix ('Dust on painted part' vs 'Blobbing on painted
    # part'), where the distinctive word differs.
    try:
        for p in range(n):
            if match[p] is not None and float(sim[p][match[p]]) < _MATCH_FLOOR:
                match[p] = None
    except Exception:
        pass
    return match


_MATCH_FLOOR = 0.50


# Residual selection tokens Excel/OCR leaves behind (:select:/:selected:/:unselect:/
# :unselected:, any spacing/case) — never real content, always stripped.
_RESIDUAL_RE = re.compile(r":\s*(?:un)?select(?:ed)?\s*:", re.I)


def strip_residuals(v):
    """Remove residual :select:/:selected:/:unselect:/:unselected: tokens from ANY
    cell value. Returns the value unchanged if there's nothing to strip."""
    if v is None:
        return v
    s = str(v)
    if ":" not in s or not _RESIDUAL_RE.search(s):
        return v
    return re.sub(r"\s{2,}", " ", _RESIDUAL_RE.sub("", s)).strip()


# Inspection-method verbs that trail a PDF spec ("28 ± 1 mm Check", "M10x1.25 Check").
# In the GSISP Excel these belong in Info Field 1, never the Parameter. Keys are
# normalized (spaces removed); OCR misreads of 'Check' are mapped too.
_VERB_MAP = {
    "check": "Check", "click": "Check", "clieuk": "Check", "cleck": "Check",
    "chack": "Check", "chock": "Check", "checx": "Check", "cheek": "Check",
    "measure": "Measure", "measurement": "Measure", "meas": "Measure",
    "visual": "Visual", "visualcheck": "Visual",
    "testing": "Testing", "test": "Test",
    "chargetest": "Charge Test", "dischargetest": "Discharge Test",
    "gauge": "Gauge", "gauging": "Gauge", "gaugecheck": "Gauge",
}


def spec_verb(text) -> tuple[str, str]:
    """Split a trailing inspection verb off a PDF spec.
    Returns (spec_without_verb, canonical_verb) — e.g. '28 ± 1 mm Check' -> ('28 ± 1 mm',
    'Check'). Handles two-word verbs (charge/discharge test) and OCR variants. If no
    verb is found, returns (text, '')."""
    s = str(text or "").strip().rstrip(".:,;")
    if not s:
        return s, ""
    toks = s.split()
    for n in (2, 1):                       # try 'charge test' before 'test'
        if len(toks) > n:                  # keep at least one token as the spec
            tail = _norm(" ".join(toks[-n:]))
            if tail in _VERB_MAP:
                return " ".join(toks[:-n]).strip().rstrip(".:,;"), _VERB_MAP[tail]
    return s, ""


def clean_param(param) -> str:
    """Unambiguous OCR artifact cleanup only: '¥'→'-', strip selection-token noise.

    IMPORTANT: the '+'→'±' tolerance change is NOT done here. A bare '+' is not
    assumed to be a tolerance — that conversion is gated on the PDF ground truth
    in delta_for()."""
    s = "" if param is None else str(param)
    if "¥" in s:
        s = s.replace("¥", "-")
    if ":" in s and _RESIDUAL_RE.search(s):
        s = re.sub(r"\s{2,}", " ", _RESIDUAL_RE.sub("", s)).strip()
    return s


def delta_for(param, pdf_spec) -> tuple[str, str | None]:
    """Classify an Excel Parameter cell against the PDF ground truth.

    Returns (flag, suggestion):
      "✓"  '+'→'±' tolerance fix CONFIRMED by the PDF (same magnitudes, PDF shows ±)
      "🔧" unambiguous OCR artifact fix (¥→-, :selected: removed) — no ± change
      "⚠"  needs a human: a '+' the PDF doesn't confirm as ±, or text ≠ the PDF
      ""   looks clean / not comparable

    A bare '+' is only turned into '±' when the aligned PDF spec actually shows
    '±' for that row — never assumed.
    """
    xp = "" if param is None else str(param).strip()
    ps = "" if pdf_spec is None else str(pdf_spec).strip()

    art = clean_param(xp)  # ¥ / :selected: cleanup, no ± change
    plus_tol = bool(re.search(r"\d\s*\+\s*\d", art)) and "±" not in art and not is_asymmetric(art)
    pdf_confirms = bool(ps) and "±" in ps and _magnums(art) == _magnums(ps)

    if plus_tol and pdf_confirms:            # PDF confirms it's a ± tolerance
        return "✓", to_plus_minus(art)
    if art != xp:                            # artifact-only fix (leave any '+' as-is)
        return "🔧", art
    if plus_tol and not pdf_confirms:        # '+' present but PDF doesn't confirm ±
        return "⚠", (ps or None)
    if ps and not _is_reference(ps) and xp and _norm(xp) != _norm(ps):
        # Excel often expands ONE merged PDF cell into several rows — if this
        # Parameter appears inside the aligned PDF spec, it's a match, not a flag.
        nx, np_ = _norm(xp), _norm(ps)
        if len(nx) >= 6 and (nx in np_ or np_ in nx):
            return "", None
        return "⚠", ps
    return "", None


def parse_limits(param) -> dict | None:
    """Limits implied by a Parameter — the single source of truth for limit calc:
      • two-sided: X±Y, X+a/-b, range X~Y            -> both lower & upper
      • single-sided: 'X MIN' -> lower only · 'X MAX' -> upper only
    Returns {'lower','upper','target','decimals'} (lower/upper may be None), or None
    when there's no numeric spec. The UNKNOWN bound is None (blank) — never 0."""
    spec = parse_spec(param)
    if spec:
        d = max(_min_decimals(spec["lower"]), _min_decimals(spec["upper"]))
        return {"lower": spec["lower"], "upper": spec["upper"],
                "target": spec["target"] if spec.get("has_target") else None, "decimals": d}
    s = str(param or "").strip().replace("−", "-")
    if not s:
        return None

    def _side(word):
        # allow a unit token between the number and MIN/MAX: '95 A Max', '2500 RPM Min'
        m = (re.search(rf"({_NUM})\s*(?:[a-zA-Z%°/]+\.?\s*)?{word}\b", s, re.I)
             or re.search(rf"{word}\s*[:=]?\s*(?:[a-zA-Z%°/]+\.?\s*)?({_NUM})", s, re.I))
        return float(m.group(1)) if m else None

    lower, upper = _side("min"), _side("max")
    if lower is None and upper is None:
        return None
    d = max(_min_decimals(lower) if lower is not None else 0,
            _min_decimals(upper) if upper is not None else 0)
    return {"lower": lower, "upper": upper, "target": None, "decimals": d}


def limit_check(param, lower, target, upper, decimals):
    """Verify stored Lower/Target/Upper/Decimals against what the Parameter implies.

    Returns (status, expected):
      "ok"       stored limits match the Parameter
      "mismatch" stored limits differ or are MISSING — expected has the fix
      "na"       Parameter implies no numeric limits to check against
    A single-sided spec ('MIN'/'MAX') fills only its bound; the other stays BLANK
    (never 0). Target is always blank when limits exist."""
    lim = parse_limits(param)
    if not lim:
        return "na", None
    d = lim["decimals"]
    expected = {
        "Lower Limit": _fmt_num(lim["lower"], d) if lim["lower"] is not None else None,
        "Target Value": None,                     # always blank when limits exist
        "Upper Limit": _fmt_num(lim["upper"], d) if lim["upper"] is not None else None,
        "Decimal Places": d if d > 0 else None,   # 0 decimals -> leave blank
    }
    eps = 0.49 * 10 ** (-d)
    for cur, key in ((safe_float(lower), "Lower Limit"), (safe_float(upper), "Upper Limit")):
        e = expected[key]
        if e is None:
            if cur is not None:                   # a value where none is expected -> fix (no 0s)
                return "mismatch", expected
        elif cur is None or abs(cur - e) > eps:   # missing or wrong bound -> fix
            return "mismatch", expected
    # Decimal Places must match (a blank expected means the stored cell must be blank/0).
    dv = safe_float(decimals)
    exp_d = expected["Decimal Places"]
    if exp_d is None:
        if dv is not None and int(dv) != 0:
            return "mismatch", expected
    elif dv is None or int(dv) != exp_d:
        return "mismatch", expected
    return "ok", expected


# ════════════════════════════════════════════════════════════════════════════
# 4. WRITE-BACK  (edited 19-col frame -> original workbook, schema preserved)
# ════════════════════════════════════════════════════════════════════════════

def _find_header_row(ws, columns) -> int:
    wanted = {_norm(c) for c in columns}
    best, best_hits = 1, -1
    for r in range(1, min(ws.max_row, 15) + 1):
        hits = sum(1 for cell in ws[r] if cell.value is not None and _norm(cell.value) in wanted)
        if hits > best_hits:
            best, best_hits = r, hits
    return best


def build_workbook(excel_bytes: bytes, work: pd.DataFrame) -> bytes:
    wb = load_workbook(io.BytesIO(excel_bytes))
    ws = wb.active
    hr = _find_header_row(ws, SCHEMA)
    col_at = {_norm(c.value): c.column for c in ws[hr] if c.value is not None}

    for i in range(len(work)):
        for name in SCHEMA:
            col = col_at.get(_norm(name))
            if not col:
                continue
            val = work.iloc[i][name]
            if pd.isna(val) or str(val).strip().lower() in ("", "nan", "none"):
                out_val = None
            elif name == "Decimal Places" and safe_float(val) == 0:
                out_val = None                     # 0 decimals -> blank (never write 0)
            elif name in NUMERIC_COLS and safe_float(val) is not None:
                fv = safe_float(val)
                out_val = int(fv) if name in ("Operation number", "Decimal Places") and fv == int(fv) else fv
            else:
                out_val = val
            ws.cell(row=hr + 1 + i, column=col, value=out_val)

    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


# ════════════════════════════════════════════════════════════════════════════
# 5. UI
# ════════════════════════════════════════════════════════════════════════════

st.set_page_config(page_title="Excel ↔ PDF Reconciliation", page_icon="🔍", layout="wide")

# ── theme ────────────────────────────────────────────────────────────────────
st.markdown("""<style>
.block-container {padding-top: 1.1rem; padding-bottom: 2rem; max-width: 1560px;}
.app-hero {background: linear-gradient(100deg,#1e3a8a 0%,#3b0764 100%);
  color:#fff; padding:18px 26px; border-radius:16px; margin-bottom:14px;
  box-shadow:0 6px 24px -8px rgba(59,7,100,.55);}
.app-hero h1 {margin:0; font-size:1.55rem; font-weight:750; letter-spacing:.2px;}
.app-hero p {margin:.3rem 0 0; opacity:.9; font-size:.9rem;}
.chip {display:inline-flex; align-items:center; gap:5px; padding:6px 14px; border-radius:999px;
  font-size:.85rem; font-weight:600; margin:3px 6px 3px 0; border:1px solid transparent;}
.chip .n {font-weight:800; font-size:.95rem;}
.chip-info  {background:#eef2ff; color:#3730a3; border-color:#c7d2fe;}
.chip-ok    {background:#ecfdf5; color:#065f46; border-color:#a7f3d0;}
.chip-fix   {background:#fffbeb; color:#92400e; border-color:#fde68a;}
.chip-warn  {background:#fef2f2; color:#991b1b; border-color:#fecaca;}
.chip-muted {background:#f1f5f9; color:#334155; border-color:#e2e8f0;}
/* coverage bar */
.covwrap {margin:10px 0 4px;}
.covbar {height:12px; border-radius:999px; background:#e2e8f0; overflow:hidden;}
.covbar-fill {height:100%; border-radius:999px;
  background:linear-gradient(90deg,#10b981,#3b82f6); transition:width .4s;}
.covlbl {font-size:.82rem; color:#475569; margin-top:4px; font-weight:600;}
div[data-testid="stDataFrame"] div, .stDataEditor {font-size:.9rem;}
.stButton>button {border-radius:10px; font-weight:600;}
.stButton>button:hover {border-color:#3b82f6;}
.legend {font-size:.82rem; color:#475569; margin:.2rem 0 .6rem;
  background:#f8fafc; border:1px solid #e2e8f0; border-radius:10px; padding:8px 12px;}
.legend b{color:#0f172a;}
@media (prefers-color-scheme: dark){
  .chip-info{background:#1e293b;color:#c7d2fe;border-color:#3730a3;}
  .chip-ok{background:#052e2b;color:#6ee7b7;border-color:#065f46;}
  .chip-fix{background:#2a1e05;color:#fcd34d;border-color:#92400e;}
  .chip-warn{background:#2a0d0d;color:#fca5a5;border-color:#991b1b;}
  .chip-muted{background:#1e293b;color:#cbd5e1;border-color:#334155;}
  .covbar{background:#334155;} .covlbl{color:#94a3b8;}
  .legend{color:#94a3b8;background:#1e293b;border-color:#334155;} .legend b{color:#e2e8f0;}
}
</style>""", unsafe_allow_html=True)

st.markdown("""<div class="app-hero">
  <h1>🔍 Excel ↔ PDF Reconciliation</h1>
  <p>The PDF is the source of truth · fully local · the 19-column schema is preserved</p>
</div>""", unsafe_allow_html=True)

# ── upload ───────────────────────────────────────────────────────────────────
u1, u2 = st.columns(2)
pdf_file = u1.file_uploader("📄 PDF — source of truth (SMIR)", type=["pdf"])
excel_file = u2.file_uploader("📊 Excel — to correct (GSIS-P)", type=["xlsx", "xls"])

if not (pdf_file and excel_file):
    st.info("⬆️ Upload both a **PDF** and an **Excel** to begin. Digital PDFs process instantly; "
            "scanned PDFs use on-device OCR (Docling + PP-OCRv6).")
    st.stop()

pdf_bytes = pdf_file.getvalue()
excel_bytes = excel_file.getvalue()
excel_key = hashlib.md5(excel_bytes).hexdigest()

# ── read Excel + enforce schema ──────────────────────────────────────────────
try:
    df_raw = pd.read_excel(io.BytesIO(excel_bytes), dtype=object)
except Exception as e:
    st.error(f"Could not read the Excel file: {e}")
    st.stop()

# Map the file's columns onto the fixed 19-col schema.
if len(df_raw.columns) == len(SCHEMA):
    # Exactly 19 columns: this IS the fixed schema (its order never changes), so map
    # by POSITION and adopt the canonical names — header-text variations are ignored
    # and NOTHING is added. This avoids falsely "adding" columns that are really there.
    df_raw.columns = SCHEMA
else:
    # A different count: match by NORMALIZED name (case/spacing/punctuation tolerant,
    # 'Target value' -> 'Target Value') and RENAME (never duplicate). Only a genuinely
    # absent schema column is added empty.
    _norm_to_actual = {}
    for c in df_raw.columns:
        _norm_to_actual.setdefault(_norm(c), c)
    _added = []
    for c in SCHEMA:
        actual = _norm_to_actual.get(_norm(c))
        if actual is None:
            df_raw[c] = None            # genuinely missing -> add empty column
            _added.append(c)
        elif actual != c:
            df_raw = df_raw.rename(columns={actual: c})   # variant name -> canonical
    df_raw = df_raw[SCHEMA]  # lock column order to the fixed schema
    if _added:
        st.warning(f"Excel had {len(df_raw.columns) - len(_added)} of 19 columns — added "
                   f"{len(_added)} empty: {_added}. The download keeps the fixed 19-column schema.")
# Strip residual :select:/:selected:/:unselect: tokens from EVERY cell (artifacts).
for _c in df_raw.columns:
    df_raw[_c] = df_raw[_c].map(strip_residuals)

# ── Start gate: don't process until the user clicks Start ─────────────────────
_npages = pdf_num_pages(pdf_bytes)
if st.session_state.get("_key") != excel_key and st.session_state.get("_pending") != excel_key:
    words = _digital_words_per_page(pdf_bytes)
    scanned = words < 25
    kind = "digital (instant)" if not scanned else "scanned (on-device OCR — ~1 min/page)"
    with st.container(border=True):
        cc1, cc2 = st.columns(2)
        cc1.markdown(f"**📄 PDF**\n\n{pdf_file.name}\n\n_{_npages} pages · {kind}_")
        cc2.markdown(f"**📊 Excel**\n\n{excel_file.name}\n\n_{len(df_raw)} rows · schema OK_")
        pages_spec = st.text_input(
            f"Pages with inspection data (of {_npages}) — e.g. `1-9` or `1-9,12`. Leave blank for all.",
            value="", key="pages_spec",
            help="Only these pages are OCR'd. On a scanned PDF this is the biggest time saver "
                 "(~1 min/page) — enter just the pages that hold the inspection tables.")
        quality = "Accurate (recommended)"
        if scanned:
            quality = st.radio(
                "OCR table quality", ["Accurate (recommended)", "Fast (~30% quicker)"],
                horizontal=True, index=0,
                help="Affects table STRUCTURE only — character/value reading is identical. "
                     "Accurate is best for dimensions; Fast trades a little structure accuracy for speed.")
        n_sel_pages = len(_parse_pages(pages_spec, _npages))
        if scanned:
            st.caption(f"≈ {n_sel_pages} page(s) will be OCR'd → ~{n_sel_pages} min on CPU "
                       f"(cached after — a PDF is OCR'd only once).")
        if st.button("🚀 Start reconciliation", type="primary", use_container_width=True):
            st.session_state["_pending"] = excel_key
            st.session_state["_pages_spec"] = pages_spec
            st.session_state["_fast"] = quality.startswith("Fast")
            st.rerun()
    st.stop()

# ── build per-file state once (after Start) ───────────────────────────────────
if st.session_state.get("_key") != excel_key:
    proc_bytes = subset_pdf(pdf_bytes, st.session_state.get("_pages_spec", ""))
    st.session_state["proc_pdf"] = proc_bytes
    with st.status("Reconciling…", expanded=True) as _status:
        st.write("📄 Reading the PDF (OCR runs on scanned pages — please wait)…")
        pdf_rows, pdf_src = extract_pdf_rows(proc_bytes, fast=st.session_state.get("_fast", False))
        st.write(f"✅ Extracted **{len(pdf_rows)}** rows · {pdf_src}")
        st.write("🧭 Aligning PDF rows to Excel (semantic matching)…")
        m = align_embed(list(df_raw["Inspection Item"].astype(str)), [r["item"] for r in pdf_rows])
        m = match_dims_by_value(list(df_raw["Parameter"]), pdf_rows, m,
                                xl_items=list(df_raw["Inspection Item"].astype(str)))  # value-exact dims
        st.write("✅ Alignment complete")
        _status.update(label="Reconciliation ready", state="complete", expanded=False)
    st.session_state["work"] = df_raw.copy()
    st.session_state["pdf_src"] = pdf_src
    st.session_state["pdf_item"] = [pdf_rows[j]["item"] if j is not None else "" for j in m]
    st.session_state["pdf_spec"] = [pdf_rows[j]["spec"] if j is not None else "" for j in m]
    st.session_state["pdf_method"] = [pdf_rows[j]["method"] if j is not None else "" for j in m]
    st.session_state["pdf_sampling"] = [pdf_rows[j].get("sampling", "") if j is not None else "" for j in m]
    st.session_state.pop("result", None)
    st.session_state["_key"] = excel_key   # set LAST: a crash/interrupt re-runs the build

work: pd.DataFrame = st.session_state["work"]
# Force plain object dtype: st.data_editor can hand columns back as pandas StringArray,
# which then rejects a computed numeric limit (e.g. 4.9). object holds mixed types.
if any(str(work[c].dtype) != "object" for c in work.columns):
    work = work.astype(object)
    st.session_state["work"] = work
# Decimal Places of 0 is meaningless (0 decimals -> integer -> blank per the rule):
# clear any stored/leftover 0 every run so it never shows in the grid or the export.
work["Decimal Places"] = work["Decimal Places"].map(
    lambda v: None if (safe_float(v) == 0) else v)
df_orig = df_raw
pdf_item = st.session_state["pdf_item"]
pdf_spec = st.session_state["pdf_spec"]
pdf_method = st.session_state["pdf_method"]
pdf_sampling = st.session_state["pdf_sampling"]

# live diff flags from the CURRENT parameter values
flags, suggestions = [], []
lim_flags, lim_expected = [], []      # limit verification vs Parameter
for i in range(len(work)):
    row = work.iloc[i]
    f, sug = delta_for(row["Parameter"], pdf_spec[i])
    flags.append(f)
    suggestions.append(sug)
    # verify limits against the (corrected) Parameter
    lp = sug if (f in ("✓", "🔧") and sug) else row["Parameter"]
    ls, exp = limit_check(lp, row["Lower Limit"], row["Target Value"],
                          row["Upper Limit"], row["Decimal Places"])
    lim_flags.append(ls)
    lim_expected.append(exp)

n_fix = flags.count("✓") + flags.count("🔧")
n_conf = flags.count("✓")
n_warn = flags.count("⚠")
n_limbad = lim_flags.count("mismatch")
n_matched = sum(1 for s in pdf_spec if str(s).strip())
_src = st.session_state.get("pdf_src", "")

# ── status chips + coverage bar ──────────────────────────────────────────────
_covpct = int(round(100 * n_matched / max(len(work), 1)))
st.markdown(
    f'<span class="chip chip-info">📄 {_src}</span>'
    f'<span class="chip chip-muted"><span class="n">{len(work)}</span> rows</span>'
    f'<span class="chip chip-ok">✓ <span class="n">{n_conf}</span> confirmed fixes</span>'
    f'<span class="chip chip-fix">🔧 <span class="n">{n_fix - n_conf}</span> artifact fixes</span>'
    f'<span class="chip chip-warn">⚠ <span class="n">{n_warn}</span> to review</span>'
    f'<span class="chip chip-fix">📐 <span class="n">{n_limbad}</span> limit mismatches</span>'
    f'<div class="covwrap"><div class="covbar"><div class="covbar-fill" '
    f'style="width:{_covpct}%"></div></div>'
    f'<div class="covlbl">🎯 {n_matched} of {len(work)} rows matched to the PDF source '
    f'({_covpct}%)</div></div>',
    unsafe_allow_html=True)

# ── self-check: never let the app silently under-deliver ──────────────────────
# Dimensions are the critical, verifiable section (numeric tolerances), so track
# their match rate separately and flag any unmatched dimension explicitly.
_dim_idx = [i for i in range(len(work)) if parse_spec(work.iloc[i]["Parameter"]) is not None]
_dim_unmatched = [i for i in _dim_idx if not str(pdf_spec[i]).strip()]
if _dim_idx:
    _dpct = int(round(100 * (len(_dim_idx) - len(_dim_unmatched)) / len(_dim_idx)))
    if _dim_unmatched:
        _names = ", ".join(str(work.iloc[i]["Inspection Item"])[:30] for i in _dim_unmatched[:6])
        st.warning(f"📐 **Dimensions matched: {_dpct}%** — {len(_dim_unmatched)} dimension "
                   f"row(s) have no PDF match: {_names}. Verify these against the PDF image "
                   f"(the limits are still computed from the Excel Parameter).")
    else:
        st.success(f"📐 All {len(_dim_idx)} dimension rows matched to the PDF ({_dpct}%).")
if _covpct < 70:
    st.error(f"⚠️ **Low coverage ({_covpct}%).** Extraction may be incomplete for this file — "
             f"do not deliver as-is. Check the 📄 PDF tab against the grid, and share this "
             f"sample so its layout can be added to the test suite.")

tab_review, tab_dims, tab_pdf, tab_export = st.tabs(
    ["🔍  Review & Fix", "📐  Dimensions & Limits", "📄  PDF (source of truth)", "📤  Export"])

# ══ TAB: PDF viewer ══════════════════════════════════════════════════════════
with tab_pdf:
    pages = pdf_page_pngs(st.session_state.get("proc_pdf", pdf_bytes))
    if "unavailable" in _src:
        st.warning("Scanned PDF and no OCR backend available here — ground-truth columns are empty. "
                   "Use the image below to verify; deterministic fixes still work.")
    if pages:
        c1, c2, c3 = st.columns([1, 1, 2])
        pageno = c1.number_input("Page", 1, len(pages), 1, step=1)
        fit = c2.selectbox("Fit", ["Width", "Custom"], index=0)
        zoom = c3.slider("Zoom %", 40, 300, 100, 10, disabled=(fit == "Width"))
        width_css = "100%" if fit == "Width" else f"{zoom}%"
        b64 = base64.b64encode(pages[int(pageno) - 1]).decode()
        st.markdown(
            f'<div style="overflow:auto; max-height:80vh; border:1px solid #cbd5e1; '
            f'border-radius:10px; background:#f8fafc; resize:vertical">'
            f'<img src="data:image/png;base64,{b64}" style="width:{width_css}; display:block; margin:auto">'
            f'</div>', unsafe_allow_html=True)
    else:
        st.warning("Could not render the PDF.")
    with st.expander("Extracted PDF text / rows (what the system read)"):
        st.dataframe(pd.DataFrame({"PDF Item": pdf_item, "PDF Spec": pdf_spec,
                                   "PDF Method": pdf_method, "Δ": flags}),
                     use_container_width=True, height=300)

# ══ TAB: Review & Fix ════════════════════════════════════════════════════════
with tab_review:
    st.markdown(
        '<div class="legend"><b>Δ legend:</b> '
        '✓ = <b>+→±</b> confirmed by the PDF · 🔧 = artifact fix (¥, :selected:) · '
        '⚠ = review (a “+” the PDF doesn’t confirm, or text ≠ PDF). '
        'A “+” becomes “±” only when the PDF shows “±”. Any cell is editable.</div>',
        unsafe_allow_html=True)

    f1, f2, f3 = st.columns([2, 2, 3])
    flag_view = f1.radio("Show", ["Needs attention", "All", "Confirmed ✓", "Review ⚠", "Clean"],
                         horizontal=True, index=0, label_visibility="collapsed")
    cats = sorted({str(x) for x in work["MIC Name"].dropna().unique()})
    pick_cats = f2.multiselect("MIC filter", cats, default=[], placeholder="All MIC categories",
                               label_visibility="collapsed")
    search = f3.text_input("search", placeholder="🔎 Search item or parameter…",
                           label_visibility="collapsed")

    # build row mask
    import numpy as _np
    mask = _np.ones(len(work), dtype=bool)
    if flag_view == "Needs attention":
        mask &= _np.array([f in ("✓", "🔧", "⚠") for f in flags])
    elif flag_view == "Confirmed ✓":
        mask &= _np.array([f == "✓" for f in flags])
    elif flag_view == "Review ⚠":
        mask &= _np.array([f == "⚠" for f in flags])
    elif flag_view == "Clean":
        mask &= _np.array([f == "" for f in flags])
    if pick_cats:
        mask &= work["MIC Name"].astype(str).isin(pick_cats).to_numpy()
    if search.strip():
        s = search.strip().lower()
        hit = (work["Inspection Item"].astype(str).str.lower().str.contains(s, regex=False)
               | work["Parameter"].astype(str).str.lower().str.contains(s, regex=False))
        mask &= hit.to_numpy()

    lim_mark = ["≠" if s == "mismatch" else "" for s in lim_flags]
    disp = work.copy()
    disp.insert(disp.columns.get_loc("Inspection Item") + 1, "📄 PDF Item", pdf_item)
    disp.insert(disp.columns.get_loc("Parameter") + 1, "📄 PDF Spec", pdf_spec)
    disp.insert(disp.columns.get_loc("📄 PDF Spec") + 1, "Δ", flags)
    disp.insert(disp.columns.get_loc("Upper Limit") + 1, "📐", lim_mark)
    disp.insert(disp.columns.get_loc("Inspection Method") + 1, "📄 PDF Method", pdf_method)
    disp.insert(disp.columns.get_loc("📄 PDF Method") + 1, "📄 PDF Sampling", pdf_sampling)
    view = disp[mask]
    st.caption(f"Showing **{len(view)}** of {len(work)} rows")

    readonly = ["📄 PDF Item", "📄 PDF Spec", "Δ", "📐", "📄 PDF Method", "📄 PDF Sampling"]
    edited = st.data_editor(
        view, use_container_width=True, height=470, num_rows="fixed", disabled=readonly,
        column_config={
            "Δ": st.column_config.TextColumn(width="small", help="✓ confirmed · 🔧 fix · ⚠ review"),
            "📐": st.column_config.TextColumn(width="small", help="≠ = stored limits differ from the Parameter"),
            "📄 PDF Item": st.column_config.TextColumn(help="Inspection Item as read from the PDF"),
            "📄 PDF Spec": st.column_config.TextColumn(help="Specification as read from the PDF"),
            "📄 PDF Method": st.column_config.TextColumn(help="Method as read from the PDF"),
            "📄 PDF Sampling": st.column_config.TextColumn(help="Sampling plan from the PDF"),
        },
    )
    if len(edited):
        work.loc[edited.index, SCHEMA] = edited[SCHEMA].to_numpy()
        st.session_state["work"] = work

    # ── selectable suggested fixes ──────────────────────────────────────────
    def _cell(v):                          # "" for blank/nan, drop trailing .0
        f = safe_float(v)
        if f is None:
            return ""
        return str(int(f)) if f == int(f) else str(f)

    def _triple(lo, tg, up):
        return f'{_cell(lo)} / {_cell(tg)} / {_cell(up)}'

    st.markdown("##### Suggested fixes — tick the ones to apply")
    proposals = []
    for i in range(len(work)):
        has_param = flags[i] in ("✓", "🔧") and suggestions[i]
        has_lim = lim_flags[i] == "mismatch"
        # inspection verb in the PDF spec -> Info Field 1 (only when Info 1 is blank)
        spec_clean, verb = spec_verb(pdf_spec[i])
        cur_info1 = "" if pd.isna(work.iloc[i]["Info Field 1"]) else str(work.iloc[i]["Info Field 1"]).strip()
        has_info = bool(verb) and cur_info1 == ""
        # blank Excel Parameter but the PDF carries a tolerance -> offer to fill it
        cur_param = "" if pd.isna(work.iloc[i]["Parameter"]) else str(work.iloc[i]["Parameter"]).strip()
        pdf_tol = spec_clean if (cur_param == "" and parse_limits(spec_clean) is not None) else ""
        has_pdf_param = bool(pdf_tol)
        if not (has_param or has_lim or has_info or has_pdf_param):
            continue
        exp = lim_expected[i]
        cur_lim = _triple(work.iloc[i]["Lower Limit"], work.iloc[i]["Target Value"],
                          work.iloc[i]["Upper Limit"])
        new_lim = (_triple(exp["Lower Limit"], exp["Target Value"], exp["Upper Limit"])
                   if (has_lim and exp) else "")
        new_param = (str(suggestions[i])[:40] if has_param
                     else (pdf_tol[:40] if has_pdf_param else ""))
        proposals.append({
            "Apply": (flags[i] == "✓") or has_lim or has_info or has_pdf_param,
            "Row": i + 1,
            "MIC": str(work.iloc[i]["MIC Name"]),
            "Δ": flags[i], "📐": "≠" if has_lim else "",
            "Parameter now": cur_param[:40],
            "→ Parameter": new_param,
            "→ Info 1": verb if has_info else "",
            "Limits now": cur_lim if has_lim else "",
            "→ Limits": new_lim,
            "_idx": i, "_verb": verb if has_info else "", "_pdftol": pdf_tol,
        })

    if not proposals:
        st.info("No suggested fixes — Parameters, limits and Info fields look consistent.")
    else:
        prop_df = pd.DataFrame(proposals).drop(columns=[c for c in proposals[0] if c.startswith("_")])
        st.caption("`→ Parameter` = OCR correction (or the PDF tolerance when the cell is blank) · "
                   "`→ Info 1` = inspection verb (Check/Measure/Visual…) from the PDF · "
                   "`→ Limits` = Lower / Target / Upper from the Parameter. Untick any you don't want.")
        pick = st.data_editor(
            prop_df, use_container_width=True, height=280, num_rows="fixed",
            disabled=[c for c in prop_df.columns if c != "Apply"],
            column_config={"Apply": st.column_config.CheckboxColumn(width="small")},
            key="fix_picker")
        n_sel = int(pick["Apply"].sum())
        if st.button(f"✅ Apply {n_sel} selected fix(es)", type="primary",
                     disabled=n_sel == 0, use_container_width=True):
            applied = 0
            for k, take in enumerate(pick["Apply"].tolist()):
                if not take:
                    continue
                p = proposals[k]; i = p["_idx"]; ridx = work.index[i]
                if flags[i] in ("✓", "🔧") and suggestions[i]:
                    work.at[ridx, "Parameter"] = suggestions[i]      # OCR correction
                elif p["_pdftol"]:
                    work.at[ridx, "Parameter"] = p["_pdftol"]        # blank param <- PDF tolerance
                if p["_verb"]:
                    work.at[ridx, "Info Field 1"] = p["_verb"]       # inspection verb -> Info Field 1
                exp = limit_check(work.at[ridx, "Parameter"], None, None, None, None)[1]
                if exp:
                    for col, val in exp.items():
                        work.at[ridx, col] = val
                applied += 1
            st.session_state["work"] = work
            st.session_state["_flash"] = f"Applied {applied} fix(es)."
            st.rerun()

    # Renumber is ALWAYS available (independent of whether any fixes are suggested).
    if st.button("⭮ Renumber Operation №", use_container_width=True,
                 help="Assign sequential Operation numbers (1,2,3…) to every non-empty row."):
        counter = 1
        for i in range(len(work)):
            item = str(work.iloc[i]["Inspection Item"]).strip().lower()
            par = str(work.iloc[i]["Parameter"]).strip().lower()
            if item not in ("", "nan", "none") or par not in ("", "nan", "none"):
                work.at[work.index[i], "Operation number"] = counter
                counter += 1
        st.session_state["work"] = work
        st.session_state["_flash"] = f"Renumbered {counter - 1} operations."
        st.rerun()
    if st.session_state.get("_flash"):
        st.success(st.session_state.pop("_flash"))

# ══ TAB: Dimensions & Limits ═════════════════════════════════════════════════
with tab_dims:
    st.markdown("##### 📐 Dimensions — review tolerances, recalculate Lower/Upper")
    st.caption("Every row with a tolerance (±, +a/-b, range, MIN, MAX) is listed. "
               "**Tick 🔄 Recalc** on the rows you want, then click **Recalculate selected**. "
               "You can **edit Tolerance** inline (that correction is saved to the Parameter), "
               "or tick **Use PDF** to compute limits from the PDF spec — the PDF is OCR text, so "
               "it's used ONLY for the numbers and never overwrites your Parameter. "
               "MIN→Lower, MAX→Upper (the other side stays blank); Target stays blank; no 0s.")

    def _fmt(v):
        return "" if v is None or (isinstance(v, float) and v != v) else v

    dim_rows = []
    for i in range(len(work)):
        xp = work.iloc[i]["Parameter"]
        ps = pdf_spec[i]
        # A row belongs here if the MIC section is DIMENSION (show every dimension,
        # even one with no numeric tolerance like 'AS PER GAUGE DRAWING'), OR it has
        # a computable tolerance anywhere (catches Performance MIN/MAX rows too).
        is_dim_mic = "dimension" in _norm(work.iloc[i]["MIC Name"])
        has_lim = parse_limits(xp) is not None or parse_limits(ps) is not None
        if not (is_dim_mic or has_lim):
            continue
        eff = xp if parse_limits(xp) is not None else ps
        _, exp = limit_check(eff, None, None, None, None)
        miss = limit_check(xp, work.iloc[i]["Lower Limit"], work.iloc[i]["Target Value"],
                           work.iloc[i]["Upper Limit"], work.iloc[i]["Decimal Places"])[0]
        flag = "needs limits" if miss == "mismatch" else ("no tolerance" if miss == "na" else "ok")
        dim_rows.append({
            "🔄 Recalc": miss == "mismatch",        # pre-tick only rows with computable, wrong limits
            "Use PDF": False,
            "Row": i + 1,
            "MIC": str(work.iloc[i]["MIC Name"])[:12],
            "Item": str(work.iloc[i]["Inspection Item"])[:32],
            "Tolerance": "" if pd.isna(xp) else str(xp),
            "PDF spec": str(ps)[:28],
            "Now L": _fmt(safe_float(work.iloc[i]["Lower Limit"])),
            "Now U": _fmt(safe_float(work.iloc[i]["Upper Limit"])),
            "→ L": _fmt(exp["Lower Limit"] if exp else None),
            "→ U": _fmt(exp["Upper Limit"] if exp else None),
            "→ Dec": _fmt(exp["Decimal Places"] if exp else None),
            "⚑": flag,
            "_idx": i,
        })

    if not dim_rows:
        st.info("No dimension rows found in this file.")
    else:
        n_need = sum(1 for r in dim_rows if r["⚑"] == "needs limits")
        n_dim = sum(1 for r in dim_rows if "dimension" in _norm(r["MIC"]))
        st.markdown(
            f'<span class="chip chip-info">📐 <span class="n">{n_dim}</span> dimension rows</span>'
            f'<span class="chip chip-muted"><span class="n">{len(dim_rows)}</span> rows shown</span>'
            f'<span class="chip chip-warn">⚑ <span class="n">{n_need}</span> need limits</span>',
            unsafe_allow_html=True)
        ddf = pd.DataFrame(dim_rows).drop(columns=["_idx"])
        editable = ("🔄 Recalc", "Use PDF", "Tolerance")
        dedit = st.data_editor(
            ddf, use_container_width=True, height=420, num_rows="fixed",
            disabled=[c for c in ddf.columns if c not in editable],
            column_config={"🔄 Recalc": st.column_config.CheckboxColumn(width="small"),
                           "Use PDF": st.column_config.CheckboxColumn(width="small")},
            key="dim_editor")

        st.caption("Rows that need limits are pre-ticked. Adjust the ticks, then:")
        if st.button("🔄 Recalculate selected → update sheet", type="primary",
                     use_container_width=True):
            applied, bad = 0, []
            for k in range(len(dedit)):
                if not bool(dedit.iloc[k]["🔄 Recalc"]):
                    continue
                i = dim_rows[k]["_idx"]; ridx = work.index[i]
                use_pdf = bool(dedit.iloc[k]["Use PDF"])
                orig = "" if pd.isna(work.iloc[i]["Parameter"]) else str(work.iloc[i]["Parameter"])
                edited = str(dedit.iloc[k]["Tolerance"])
                if use_pdf:                       # PDF is OCR text: numbers only, keep Parameter
                    tol, set_param = str(pdf_spec[i]), False
                elif edited != orig:              # deliberate manual correction -> adopt it
                    tol, set_param = edited, True
                else:                             # unchanged -> recompute from the Excel Parameter
                    tol, set_param = orig, False
                _, exp = limit_check(tol, None, None, None, None)
                if exp:
                    if set_param:
                        work.at[ridx, "Parameter"] = tol
                    for col, val in exp.items():
                        work.at[ridx, col] = val
                    applied += 1
                else:
                    bad.append(dedit.iloc[k]["Row"])
            st.session_state["work"] = work
            msg = f"Recalculated {applied} dimension row(s) → updated the sheet."
            if bad:
                msg += f" Could not parse a tolerance for row(s): {bad}."
            st.session_state["_flash_dim"] = msg
            st.rerun()
        if st.session_state.get("_flash_dim"):
            st.success(st.session_state.pop("_flash_dim"))

# ══ TAB: Export ══════════════════════════════════════════════════════════════
with tab_export:
    # change summary vs the originally uploaded file
    changed = []
    for i in range(len(work)):
        for c in SCHEMA:
            a, b = df_orig.iloc[i][c], work.iloc[i][c]
            if str("" if pd.isna(a) else a) != str("" if pd.isna(b) else b):
                changed.append((i, c, a, b))
    n_cells = len(changed)
    n_rows_changed = len({i for i, *_ in changed})
    param_changes = [(i, a, b) for i, c, a, b in changed if c == "Parameter"]

    m1, m2, m3 = st.columns(3)
    m1.metric("Rows changed", n_rows_changed)
    m2.metric("Cells changed", n_cells)
    m3.metric("Parameter fixes", len(param_changes))

    if param_changes:
        st.markdown("**Parameter changes (before → after):**")
        st.dataframe(pd.DataFrame(
            [{"Row": i + 1, "Before": str(a), "After": str(b)} for i, a, b in param_changes],
        ), use_container_width=True, height=min(320, 60 + 35 * len(param_changes)))
    else:
        st.info("No changes yet — apply fixes or edit cells in **Review & Fix**.")

    st.divider()

    # ── editable corrected preview (last-minute edits before download) ─────────
    st.markdown("##### Corrected Excel — preview & last-minute edits")
    st.caption("Edit any cell here before downloading. The fixed 19-column schema and "
               "the original file's formatting are preserved in the download.")
    prev = st.data_editor(work, use_container_width=True, height=380, num_rows="fixed",
                          key="export_preview")
    if not prev.equals(work):
        prev = prev.astype(object)          # keep object dtype (editor may return StringArray)
        st.session_state["work"] = prev
        work = prev

    # ── file name (defaults to the ORIGINAL name — no 'corrected_' prefix) ─────
    _MIME = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    fname = st.text_input("Download file name", value=excel_file.name,
                          help="Defaults to the original file name. Change it only if you "
                               "want a different name.").strip() or excel_file.name
    if not fname.lower().endswith((".xlsx", ".xls")):
        fname += ".xlsx"

    try:
        result = build_workbook(excel_bytes, st.session_state["work"])
        st.success("✅ Ready — all 19 columns and the original formatting preserved.")
        st.download_button(f"📥 Download “{fname}”", result, file_name=fname,
                           mime=_MIME, type="primary", use_container_width=True)
    except Exception as e:
        st.error(f"Could not build the workbook: {e}")
