# Reformatting Existing PDFs, Validated Forms, Hybrid/Scanned OCR, and Platform Boundaries

## 1. Reformatting an Existing PDF's Layout (Route E)

PDF stores fixed glyph coordinates rather than reflowable paragraphs. Never try to alter body fonts, line spacing, or margins in-place on an existing PDF.

### Path E1 — Chinese Reports / Theses / General Business PDFs (`convert pdf-reformat`)

Run the integrated one-command pipeline (or step-by-step via `convert pdf-to-word` → `word format` → `convert word-to-pdf`):

```powershell
uv run --no-project --with pymupdf --with pdf2docx --with python-docx `
  python "<skill_dir>/scripts/document_ops.py" convert pdf-reformat "<input.pdf>" --render-dir "<png_dir>"
```

What the integrated pipeline executes automatically:
1. Converts the born-digital PDF to an editable `.docx` headlessly via `pdf2docx`.
2. Runs internal Word structural inspection (`scripts/word/inspect_docx.py`), automatically splits merged heading+body paragraphs (`split_merged_heading_body_paragraphs`), applies academic formatting (`scripts/word/format_docx.py`), and verifies zero content/numeric loss (`scripts/word/verify_docx.py`).
3. Exports the formatted `.docx` back to PDF via the unified Word COM engine (`scripts/word/word_com_ops.ps1` with `-SourcePdfPath "<input.pdf>"`), protecting the original PDF against overwrite and ensuring clean COM exit.
4. Verifies content & layout integrity (`pdf verify --mode reformat` + `pdf check-layout`) and renders preview PNGs.

### Path E2 — Formula-Heavy STEM Papers / Handouts / Exams (via Typst Closed-Loop)

1. Extract prose, tables, and formulas cleanly (via `pdf extract-text` + `pdf extract-tables`, or Route G below for scanned/hybrid/multi-column equations).
2. Re-author into a `.typ` file using [typst-recipes.md](./typst-recipes.md).
3. Run closed-loop build + STEM audit + layout verification (`typst auto-repair`):
   ```powershell
   uv run --no-project --with typst --with pymupdf python "<skill_dir>/scripts/document_ops.py" typst auto-repair "<handout.typ>" --render-dir "<png_dir>"
   ```

---

## 2. Validated Interactive PDF Form Filling (Route D)

1. **Always inspect field schema first** (`name`, `type`, `choices`, `readonly`, `on_state`):
   ```powershell
   uv run --no-project --with pymupdf python "<skill_dir>/scripts/document_ops.py" pdf forms-list "<form.pdf>"
   ```
2. **Write a UTF-8 JSON mapping exact PDF field names to values**:
   ```json
   {
     "student_name": "张三",
     "student_id": "20260001",
     "agree_checkbox": true
   }
   ```
3. **Fill while keeping the form editable by default** (add `--flatten` **ONLY** when the user explicitly requests permanent non-editable solidification):
   ```powershell
   uv run --no-project --with pymupdf python "<skill_dir>/scripts/document_ops.py" pdf forms-fill "<form.pdf>" --output "<form_filled.pdf>" --data "<fields.json>"
   ```
   - `forms-fill` automatically validates all field names/types/choices before writing, refuses `--flatten` if 0 fields matched or unmatched keys exist, embeds subsetted CJK font appearances (fixing MuPDF's Japanese `/Mincho` missing-Simplified-Chinese glyph bug such as `"张三"` → `"三"`), re-opens the saved editable PDF to verify round-trip values, and checks rendered appearance glyphs before committing.
4. Render filled form pages (`document_ops.py pdf render "<form_filled.pdf>" "<png_dir>"`) and inspect visually to confirm alignment and checkbox marks.

---

## 3. Scanned & Hybrid PDFs / Complex Formula OCR (Route G)

Always check `pdf_type` and `ocr_needed_pages` from `pdf_ops.py inspect`:

### Case G1 — Hybrid Text + Scan PDFs (`pdf_type: "hybrid-text-and-scan"`)

- Plain `extract-text` will silently miss scanned pages!
- Use `ocr_needed_pages` from `inspect` (e.g. `[4, 9]`):
  1. Extract born-digital pages directly via `extract-text`.
  2. Render **only** the missing-text pages:
     ```powershell
     uv run --no-project --with pymupdf python "<skill_dir>/scripts/document_ops.py" pdf render "<hybrid.pdf>" "<png_dir>" --pages "4,9" --dpi 180
     ```
  3. Transcribe those rendered pages via multimodal vision (or OCR) and merge the per-page transcriptions back in exact 1..N page order.

### Case G2 — Short Scanned PDFs (≤ 15 pages, Zero Extra Downloads)

- Render all pages safely using `--pages all` (never hardcode `--pages "1-10"`, which crashes on <10-page docs and truncates 11–15-page docs!):
  ```powershell
  uv run --no-project --with pymupdf python "<skill_dir>/scripts/document_ops.py" pdf render "<scan.pdf>" "<png_dir>" --pages all --dpi 180
  ```
- Inspect every rendered PNG batch in order (e.g. 3–5 images per turn using the environment's image viewer tool), tracking `transcribed_pages` vs `remaining_pages` until `1..total_pages` are 100% covered.

### Case G3 — Long / Batch Scanned or Multi-Column Formula PDFs (On-Demand Heavy Parsers)

- **User Confirmation Gate**: Before running `MinerU` or `Docling` for the first time, inform the user and obtain confirmation because first-run execution downloads multi-hundred-MB / GB OCR & layout model weights from the network.
- **Docling (IBM, MIT)**:
  ```powershell
  uvx docling "<input.pdf>" --output "<out_dir>"
  ```
- **MinerU (OpenDataLab, AGPL-3.0)** — best for Chinese/English multi-column papers + LaTeX equations:
  ```powershell
  uvx --from "mineru[core]" mineru -p "<input.pdf>" -o "<out_dir>"
  ```

---

## 4. Dependency, Platform Boundaries & Fallback Matrix

| Capability | Required Dependency | Supported Platforms | Fallback When Unavailable | User Confirmation Required? |
| :--- | :--- | :--- | :--- | :--- |
| Core page ops (`rotate`, `reorder`, `split`, `merge`) | `uv` + `pypdf >= 6.21` | Windows / macOS / Linux | None (core offline wheel) | No |
| Inspect, crop, stamp, forms, render, QA (`verify`, `check-layout`, `check-stem`) | `uv` + `pymupdf >= 1.25.5` (image downsample requires `>= 2.0`) | Windows / macOS / Linux (+ OS CJK font for Chinese stamp/forms) | If `pymupdf < 2.0`, `compress` reports `unchanged_by_backend` and falls back to lossless stream deflate | No (`--flatten` or `--overwrite` requires explicit user intent) |
| Table extraction | `uv` + `pdfplumber >= 0.11` | Windows / macOS / Linux | `render` PNG + multimodal vision | No |
| Authoring / STEM re-typesetting | `uv` + `typst >= 0.15` | Windows / macOS / Linux | Word `.docx` authoring | No |
| Word layout export (`scripts/word/word_com_ops.ps1` / `word_ops.sh`) | Local Microsoft Word Desktop (Windows COM or macOS AppleScript) | **Windows / macOS with MS Word** | Re-author via Typst (Path E2) or `dual-generate` | Confirm before major style overhaul |
| Heavy batch OCR (`MinerU` / `Docling`) | `uvx` + network/cached OCR weights | Windows / macOS / Linux | Short docs: `render --pages all` + multimodal vision | **Yes** (model weight download & disk usage) |
