# GSIS-P / SMIR Reconciliation

A fully-local Streamlit tool that reconciles Maruti Suzuki **GSIS-P inspection Excel**
files against their source **SMIR / MIS PDF** (the PDF is the source of truth). It
extracts the PDF's inspection tables (digital or scanned), matches each Excel row to the
correct PDF row, verifies dimension limits, and lets a reviewer apply fixes — then exports
a corrected Excel that keeps the original file name and the fixed 19-column layout.

- **Fully offline at runtime** — OCR (RapidOCR) and semantic matching (all-MiniLM-L6-v2)
  run on CPU. The PDF/Excel data never leaves the machine.
- **Human-in-the-loop** — every fix is opt-in; dimensions are matched by value (0 wrong
  matches by design) and unmatched rows are flagged honestly for review.

## Quick start

```bash
python -m pip install -r requirements.txt
docling-tools models download        # one-time, optional fallback engine
python test_reconcile.py             # should print: ALL TESTS PASSED
```

Then launch (double-click `start.bat`, or):

```bash
python -m streamlit run reconcile.py --server.port 8502 --server.address 0.0.0.0
```

Open `http://<pc-ip>:8502` in any browser on the LAN.

See **DELIVERY.md** for the full setup / usage guide.

## How it works

| Stage | Engine |
|---|---|
| Digital PDF | pdfplumber |
| Scanned PDF (primary) | RapidOCR (PP-OCRv6) + coordinate-based column-band reconstruction |
| Scanned PDF (fallback) | Docling (TableFormer) |
| Row matching | sentence-transformers (all-MiniLM-L6-v2) + Needleman-Wunsch alignment; dimensions re-matched by numeric value |
| Limit checks | deterministic tolerance parser (±, +a/-b, ranges, MIN/MAX, signed deviations) |

## Tests

`python test_reconcile.py` runs the regression suite (limit rules, dimension value
matching, and per-sample coverage floors). Run it before any release.

## Note

The embedding model (`models/all-MiniLM-L6-v2`) and OCR caches are **not** tracked in
git. The model auto-downloads from HuggingFace on first run, or ship it alongside the
code for a fully-offline install.
