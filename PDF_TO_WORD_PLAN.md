# PDF → Word Feature — Plan

## Why

The app already converts Excel ⇄ PDF and PDF → Excel. PDF → Word is the
natural fifth tool: same source format (PDF) as `pdf_to_excel`, same
underlying question — "what tables/text are actually on these pages?" —
just rendered into a different destination format (`.docx` instead of
`.xlsx`). Nothing about PDF parsing changes; only the writer changes.

## Key design decision: extraction becomes a shared module

`services/pdf_to_excel.py` already solves PDF extraction well:
ruled-line table detection (`find_tables`) with a text-strategy fallback
for borderless tables, per-cell alignment detection, header-row detection
that correctly demotes a merged title banner instead of treating it as
column labels, and multi-page table merging (same header across page
breaks → one continuous table, not one per page). PDF → Word needs exactly
this, not a variant of it.

So the extraction half of `pdf_to_excel.py` moves into a new
**`services/pdf_extraction.py`**, with a format-agnostic return shape:

```python
def extract_blocks(input_path) -> list[Block]
```

where `Block = {header, info_rows, rows, aligns, is_text}` — the same
shape `_extract_blocks`/`_combine_blocks` already produce today. Both
`services/pdf_to_excel.py` and the new `services/pdf_to_word.py` import
`extract_blocks` (and `combine_blocks`, which flattens blocks into an
ordered row/section plan) and each writes it out in their own format.
`pdf_to_excel.py` keeps its `_write_plan`/`_style_worksheet` (openpyxl)
exactly as they are today — only the extraction functions move, not the
writer — so **all of its existing tests should pass unchanged**, which is
itself the regression check that the refactor didn't alter extraction
behavior.

## What "convert" means here

Same direct-conversion pattern as `excel-to-pdf`/`pdf-to-excel`: one
file in, one file out, no multi-step inspect/preview/confirm flow (that
pattern is for split/replace, where the user makes choices first — a PDF
has no choices to make, just like the other two convert routes).

Per extracted block, the Word renderer makes a **medium-appropriate**
choice that Excel didn't have to:

- **A detected table block** (`header` is not `None`) → a real Word
  table (`python-docx` `Table`), header row bold with light shading,
  `Table Grid` borders, per-cell alignment carried over from the same
  `aligns` data `pdf_to_excel` already extracts.
- **A plain-text block** (`is_text: True` — a page with no detected
  table) → regular paragraphs, **not** a one-column table. Word is
  paragraph-native; dumping prose into a single-cell table the way Excel
  dumps it into a single-column sheet would look wrong in a document
  meant to be read, not tabulated.
- **`info_rows`** (a title banner / "Product Name: ..." line sitting
  above the real header) → a bold paragraph directly above the table,
  mirroring the bold-row-above-header treatment in `pdf_to_excel`.
- **Consecutive blocks with the same header** (a table continuing across
  pages) → rows appended to the *same* Word table, not a new table per
  page — this is `combine_blocks`'s existing job, reused as-is.
- **A different header** → a spacer paragraph, then a new table — same
  "new section" boundary `pdf_to_excel` already draws with a blank row.

## Language & script support

Extraction (`pdfplumber`/`pdfminer.six`) and the `.docx` writer
(`python-docx`) are both Unicode-based throughout, not tied to any
specific language — the pipeline works the same way for Bangla as for
English as long as the source PDF actually contains Unicode text.

- **Bangla (Bengali script)** works with **no special-case code**: it's
  left-to-right and space-delimited, so it hits neither of the two known
  script problems in this pipeline — no bidi/reading-order issue (that's
  an RTL-only problem, Arabic/Hebrew), and no borderless-table
  column-detection degradation (that's a no-word-spacing problem,
  CJK/Thai). Conjuncts and vowel-sign (মাত্রা) reordering are handled by
  Word's own complex-script shaping at render time, not by our code — as
  long as extracted codepoints are in correct logical order (which
  `pdfminer`'s Unicode extraction preserves), Word renders them correctly.
- **One explicit v1 task**: set the output document's default run font to
  a Bangla-capable font (`Nirmala UI` or `Noto Sans Bengali`) in
  `pdf_to_word.py` rather than leaving it on Word's default `Calibri`.
  Calibri has no Bengali glyphs, so without this the output depends on
  Word's automatic font-fallback substitution, which is usually fine but
  not guaranteed consistent across every Word/LibreOffice version. Setting
  it explicitly makes Bangla output render consistently everywhere.
- **The one real risk is a source-PDF problem, not a code problem**: many
  real-world Bangla PDFs (older documents, government forms, invoices)
  are built with legacy 8-bit glyph-substitution fonts (SutonnyMJ,
  Bijoy-style encodings) rather than true Unicode — each byte maps to an
  arbitrary glyph shape, not a real Bengali codepoint. Extracting text
  from those produces garbage, because there's no real Unicode text in
  the PDF to extract. This has no general code fix (it would need a
  font-specific glyph-remapping table, a much larger and per-font
  problem) — documented as a known limitation, same treatment as scanned/
  image-only PDFs below.
- **RTL scripts (Arabic, Hebrew, Persian, Urdu)** remain the actual
  problem case discussed earlier — reading-order and paragraph-direction
  issues — and stay out of scope for v1 (see below). Bangla is unaffected
  by this since it's LTR.

## User flow

1. New fifth tab: **"PDF → Word"**, positioned after "PDF → Excel" (same
   position in the tab order as the source-format pairing suggests).
2. User uploads a `.pdf` (drag-and-drop, consistent with the other tools).
3. **Confirm** posts to the server, which converts and returns the
   `.docx`. The browser renders a **real preview of the actual document**
   — tables and paragraphs as they'll actually appear — from the returned
   blob, via a newly-vendored client-side `.docx` renderer (see below).
   This keeps the house rule ("every tool shows the real output, not a
   text summary") true for all five tools, not four.
4. **Download** saves the file. Same unique-filename-per-conversion
   behavure as the other converters.

## Architecture

```
services/pdf_extraction.py   # NEW — extraction moved out of pdf_to_excel.py:
                              #   extract_blocks(path) -> list[Block]
                              #   combine_blocks(blocks) -> list[PlanEntry]
services/pdf_to_excel.py     # unchanged behavior; imports extract_blocks/combine_blocks,
                              # keeps its own _write_plan/_style_worksheet (openpyxl)
services/pdf_to_word.py      # NEW — imports extract_blocks/combine_blocks,
                              # writes the plan out via python-docx
api/convert.py               # add POST /api/v1/convert/pdf-to-word (reuses _run_conversion)
app.py                       # no change — convert_bp already registered
templates/index.html         # fifth <section>/tabpanel: file drop, docx preview container
static/js/main.js            # setupPdfToWordTool() — mirrors setupPdfToExcelTool()
static/js/vendor/            # NEW vendored docx renderer (e.g. docx-preview), added
                              # alongside the existing SheetJS/PDF.js vendor files
requirements.txt             # add python-docx
tests/test_convert.py        # extend with pdf-to-word cases (or a new tests/test_pdf_to_word.py)
```

### `services/pdf_extraction.py` (new, extracted from `pdf_to_excel.py`)

Moves as-is, renamed to drop the leading underscore (now a public,
shared API instead of a private module-internal helper):

- `extract_blocks(input_path)` (was `_extract_blocks`)
- `combine_blocks(blocks)` (was `_combine_blocks`)
- everything those two call: `_extract_tables_from_page`,
  `_extract_line_based`, `_extract_text_based`, `_find_header_index`,
  `_texts_to_block`, `_clean`, `_cell_text`, `_cell_alignment`

No behavior changes — this is a pure move-and-rename refactor, verified
by the existing `pdf_to_excel` test suite continuing to pass unchanged.

### `services/pdf_to_word.py` (new)

- `convert_pdf_to_word(input_path, output_path)` — calls
  `extract_blocks` + `combine_blocks` (same "extract everything before
  touching the output document" ordering `pdf_to_excel` uses, so a
  corrupt/non-PDF upload surfaces pdfplumber's real error rather than a
  confusing failure from saving a near-empty `.docx`), then walks the
  plan and builds a `docx.Document()`:
  - `_add_table(doc, header, rows, aligns)` — `doc.add_table()`, styled
    `Table Grid`, header cells bold with shading (needs a small
    `oxml`-level shading helper — `python-docx` doesn't expose cell
    background color directly, this is a well-known ~10-line snippet),
    per-cell alignment applied from `aligns` when present, column widths
    set proportionally from a character-length heuristic (same idea as
    `_column_widths` in `excel_to_pdf.py`, adapted — `python-docx`
    requires setting `cell.width` on every cell in a column, not just
    once on the column, or Word ignores it).
  - `_add_text_block(doc, rows)` — one `doc.add_paragraph()` per line,
    for `is_text` blocks.
  - `_add_info_paragraph(doc, info_rows)` — bold paragraph(s) above a
    table for banner/context rows.
  - Document-level default run font set to a Bangla-capable font
    (`Nirmala UI` or `Noto Sans Bengali`) instead of Word's default
    `Calibri` — see **Language & script support** above. A single
    `doc.styles["Normal"].font.name` (plus the East-Asian/complex-script
    font override, since OOXML tracks those separately) covers every
    paragraph/table cell without per-run overrides.
  - Section boundaries from `combine_blocks`'s plan (`"blank"` /
    `"header"` / `"info"` / `"data"` entries) drive when a new table
    starts vs. rows append to the current one — same plan format
    `pdf_to_excel`'s `_write_plan` already consumes, just a different
    writer.
  - `doc.save(output_path)`.

### `api/convert.py`

- `DOCX_MIMETYPE = "application/vnd.openxmlformats-officedocument.wordprocessingml.document"`
- `POST /api/v1/convert/pdf-to-word` — reuses `_run_conversion` exactly
  like the other two routes:
  ```python
  @convert_bp.route("/pdf-to-word", methods=["POST"])
  def pdf_to_word():
      return _run_conversion(
          extensions=PDF_EXTENSIONS,
          error_message="Only .pdf files are supported",
          convert_fn=convert_pdf_to_word,
          output_ext="docx",
          output_mimetype=DOCX_MIMETYPE,
      )
  ```
  No new error cases beyond what `_run_conversion` already handles
  (missing file, empty filename, bad extension, conversion exception →
  500).

### Frontend

- `templates/index.html`: fifth tab button + tabpanel
  (`panel-convert-word`), structurally identical to `panel-convert-excel`
  — file-drop for `.pdf`, a preview container (`.doc-preview`, new CSS
  class, a scrollable div rather than a `<canvas>` or table), Confirm/
  Download button pair, status line.
- `static/js/vendor/`: add a vendored `.docx`-to-HTML renderer (e.g.
  `docx-preview`), self-hosted like `xlsx.full.min.js`/`pdf.min.js` — no
  runtime CDN dependency, consistent with the project's stated
  no-external-dependency stance for client libs.
- `static/js/main.js`: `setupPdfToWordTool()`, structurally identical to
  `setupPdfToExcelTool()` — Confirm posts the file, gets the `.docx`
  blob back, renders it into the preview div via the vendored renderer
  (parsed entirely client-side from the blob already in hand, no extra
  request — same principle as `renderXlsxTablePreview`), then
  Download saves the blob.
- `static/css/style.css`: new `.doc-preview` rules (page-like white
  background, readable line length, table borders) — reuses existing
  spacing/color tokens rather than introducing a new palette.

## What's explicitly out of scope for v1

- **Scanned/image-only PDFs (OCR)** — `pdfplumber` only reads embedded
  text, same limitation `pdf_to_excel` already has. A PDF with no text
  layer produces an empty document, same "no extractable text" fallback
  message pattern as `pdf_to_excel`'s empty-blocks case.
- **Images/graphics reproduction** — only text and detected tables carry
  over, matching `pdf_to_excel`'s scope. Embedding extracted images is a
  real but separate follow-up.
- **Exact visual/layout fidelity** (fonts, precise positioning, headers/
  footers, page numbers) — this is a content-extraction tool, not a
  format-preserving converter, same positioning as the existing PDF →
  Excel tool.
- **Password-protected/encrypted PDFs** — surfaces as a 500 via the
  existing generic `Conversion failed: {exc}` handling, no special-cased
  UX for v1.
- **Legacy non-Unicode Bangla fonts** (SutonnyMJ, Bijoy-style glyph
  encodings) — extraction produces garbled text since these PDFs contain
  no real Unicode codepoints to extract; see **Language & script
  support** above. No general fix planned; PDFs built with a Unicode
  Bangla font extract and convert correctly.
- **RTL scripts** (Arabic, Hebrew, Persian, Urdu) — reading-order/bidi
  correctness not handled; see **Language & script support** above.

## Testing plan

Mirror `tests/test_convert.py`'s existing PDF/Excel style — synthetic
files built with `openpyxl`/`python-docx`, round-tripped through the
Flask test client. Reuses the same "generate a real PDF via the
`excel-to-pdf` endpoint" trick already used for the `pdf-to-excel` round
trip test, so no new PDF-generation scaffolding is needed:

- `services/pdf_extraction.py` refactor is a no-op: the full existing
  `pdf_to_excel` test suite (borderless tables, multi-page merge, banner
  demotion, alignment detection, styled output) passes unchanged — this
  is the regression check for the move.
- `POST /api/v1/convert/pdf-to-word` round trip: generate `.xlsx` →
  `.pdf` (existing `excel-to-pdf`) → `.docx` (`pdf-to-word`), then open
  the result with `python-docx` and assert header/data cells match.
- Multi-page table (60+ rows, same header) → **one continuous Word
  table**, not one per page — same scenario as
  `test_pdf_to_excel_combines_multipage_table_into_one_sheet`.
- Two distinct tables (different headers, e.g. from different sheets) →
  **two separate Word tables** in the output, not merged into one.
- A page with no detected table (plain prose) → **paragraphs**, and
  explicitly *not* a one-column table.
- A merged title banner above the real header → kept as its own **bold
  paragraph directly above the table**, not mistaken for the header row
  and not silently dropped — same scenario as
  `test_pdf_to_excel_skips_merged_banner_and_finds_real_header`.
- Header row renders **bold** in the output `.docx`.
- Per-cell alignment (left/center/right) detected from the source PDF
  carries into the corresponding Word cell's paragraph alignment.
- Missing file / bad extension → 400, matching the other convert routes.
- Download filenames are unique per request (same
  `unique_download_name` check as the existing convert tests).
- A table with Bangla (Unicode) header and data cells round-trips
  correctly — same `.xlsx` → `.pdf` → `.docx` path as the main round-trip
  test, with Bengali strings, asserting the extracted `python-docx` cell
  text matches exactly (covers Unicode-through-the-pipeline correctness,
  not just ASCII).
