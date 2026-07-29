# GSIS-P / SMIR Reconciliation — Delivery & Setup

A fully-local tool that reconciles GSIS-P inspection Excel files against their source
SMIR/MIS PDF (the PDF is the source of truth). **No internet is used at runtime** — all
OCR and matching run on the PC's CPU.

## What ships (the folder)

```
reconcile.py                     the application
test_reconcile.py                regression tests (pre-flight check)
requirements.txt                 pinned dependencies
start.bat                        double-click to launch (LAN browser access)
models/all-MiniLM-L6-v2/         bundled embedding model (~92 MB, no download needed)
.streamlit/                      app settings (optional)
```

> The large `*.gguf` files in `models/` are **not** needed and can be deleted before
> shipping — they are an experimental VLM fallback, unused in production.

## One-time setup on the shared PC (internet OK for this step only)

1. Install **Python 3.11** (64-bit) from python.org — tick *"Add Python to PATH"*.
2. Open **Command Prompt** in this folder and run:

   ```bat
   python -m pip install --upgrade pip
   python -m pip install -r requirements.txt
   ```

3. Pre-download the Docling fallback models (needs HuggingFace access; one-time):

   ```bat
   docling-tools models download
   ```

4. Verify everything is correct (should print `ALL TESTS PASSED`):

   ```bat
   python test_reconcile.py
   ```

> RapidOCR (primary) and the embedding model are already bundled/offline. Docling is a
> rarely-used fallback; its models come from HuggingFace. Downloading *model weights*
> is fine — the app never uploads the PDF or Excel data anywhere.

## Running it

Double-click **`start.bat`** (or run it from the command line). It prints two URLs:

- On this PC:       `http://localhost:8502`
- On the network:   `http://<this-pc-ip>:8502`  ← quality team opens this in any browser

The app runs offline. To stop it, press `Ctrl+C` in its window.

## Using it

1. Upload the **PDF** (source of truth) and the **Excel** to correct.
2. For a scanned PDF, enter the pages that hold the inspection tables (e.g. `1-2`) to
   skip OCR of irrelevant pages. OCR runs once and is cached.
3. **Review & Fix** — tick the suggested fixes to apply (Parameter/limits/verb→Info 1).
4. **Dimensions & Limits** — recalculate Lower/Upper for any dimension.
5. **Export** — edit the preview if needed, then download. The file keeps its original
   name and the fixed 19-column layout.

## Notes / limits

- Dimensions are matched by value (0 wrong matches by design); unmatched rows are shown
  honestly for the reviewer rather than force-matched.
- Runtime is fully offline; first launch may take ~30 s to warm the models.
- Support: run `python test_reconcile.py` any time — `ALL TESTS PASSED` means the
  extractor and matcher are in the validated state.
