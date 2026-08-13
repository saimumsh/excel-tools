# Excel Tools

A small Flask app for converting, find-and-replacing, and splitting Excel
(`.xlsx`, `.xls`) files, right in the browser.

## Status

The homepage ([templates/index.html](templates/index.html)) is a single
tabbed page — one tool visible at a time via a standard, keyboard-navigable
tab bar (`static/js/main.js`'s `setupTabs()`: click or arrow-key/Home/End
between tabs, proper ARIA `tablist`/`tab`/`tabpanel` roles) — rather than
stacking all four tools in one long scroll.

Every tool follows the same pattern: **Confirm** runs the operation
server-side and shows a **real preview of the actual output** — not just a
text summary — before anything downloads; a separate **Download** button
then saves it. Excel outputs get a genuine spreadsheet-style table preview
(via the vendored [SheetJS](static/js/vendor/xlsx.full.min.js), parsed
entirely client-side from the blob already in the browser — no extra
request). The one PDF output (Excel → PDF) gets an actual rendered PDF
page via the vendored
[PDF.js](static/js/vendor/pdf.min.js)/[worker](static/js/vendor/pdf.worker.min.js),
drawn to a `<canvas>` rather than handed to an `<iframe>`/`<embed>` — the
iframe approach was tried first and silently triggered a browser download
instead of rendering in some contexts (headless Chromium included), which
would have defeated the point; canvas rendering has no such dependency on
the browser's native PDF viewer being enabled.

Four tools, all working end to end:

- **Excel → PDF**: upload an `.xlsx`/`.xls` file, Confirm renders the
  actual generated PDF's first page inline, then Download saves it. One
  table per sheet in the output; cell fill colors, bold text, font colors,
  text alignment, merged cells, proportional column widths, and number
  formats (currency, percentage, thousands separators, dates) carry over
  from the source spreadsheet rather than rendering as a flat generic
  table.
- **PDF → Excel**: upload a `.pdf` file, Confirm shows a real table preview
  of the resulting spreadsheet, then Download saves it. Everything lands in
  **one sheet**, not one sheet per page: tables that continue across pages
  with the same repeated header (the common case for a multi-page export)
  are merged seamlessly — the header is written once and every page's rows
  stack beneath it; genuinely different tables (different headers) get
  their own header row within that same sheet, separated by a blank row,
  rather than being scattered across separate sheets. Tries ruled-line
  table detection first, then falls back to text-alignment-based detection
  for borderless tables, then falls back to a plain-text dump per page so
  nothing is silently lost. For ruled-line tables, a merged/spanning cell
  above the real header row (a title banner, a "Product Name: ..." line, a
  date-range line — the kind of context row a real-world report export
  often has) is detected and kept **out of the header role** so it doesn't
  get mistaken for the column labels, but it isn't discarded either: it's
  written as its own bold row directly above the header, so nothing a
  reader actually needs disappears. Each data cell's left/center/right text
  alignment is detected from its position in the source PDF and carried
  over to the output cell.

- **Excel Find & Replace**: upload a mapping (`Old Name`/`New Name`
  columns — a "Download a sample mapping file" link shows the expected
  format) or type mappings directly. The manual table supports pasting a
  copied two-column range straight from Excel — pasting a multi-row,
  tab-separated block into any cell auto-creates rows and fills both
  columns, instead of dumping the raw block into one field; a plain
  single-value paste still behaves like a normal text field. Upload a main
  `.xlsx`/`.xls`, and get a live preview — mapping count, per-sheet impact,
  and a sample diff table
  — **before** applying anything. A zero-match result shows as an inline
  warning immediately, instead of silently producing an unchanged file.
  Applying and downloading are two separate steps: **Confirm** runs the
  replacement server-side and reports the result; a **Download** button
  then appears to actually save the file, so nothing downloads until you've
  seen the outcome — Confirm also renders a real table preview of the
  updated file's actual content underneath the dry-run diff. Replacements
  are applied in place (via `openpyxl`, not a pandas round-trip), across
  every sheet, so formatting/formulas on untouched cells are preserved and
  no sheet is silently dropped.

- **Split Excel**: the split strategy (by column / by row count / find
  duplicates) and output shape (separate files / sheets in one file)
  toggles are visible and clickable **immediately**, before any file is
  uploaded — so the tool's capabilities are visible up front instead of a
  bare empty file-drop box. Upload an `.xlsx`/`.xls`, pick a sheet, then
  **click which row is the header** in a raw preview table — this is
  always a required, explicit choice, never guessed, so a title banner or
  blank row above the real header can't silently misalign the output. Then
  split **by column** (one group per unique value, blank cells grouped as
  `"(Blank)"`), **by a fixed row count**, or **find duplicates** (whole-row
  exact match — every column must match; a value repeated 3 times puts all
  3 rows in "Duplicates" and none in "Unique"), and choose the output
  shape: **separate files** (bundled into one `.zip`) or **sheets in one
  workbook**. A live preview shows exactly how many groups/rows will be
  produced before Confirm; Confirm applies it, renders a real table
  preview of the first resulting sheet ("sheets" output — a `.zip` of
  files instead shows an explanatory note, since there's no single sheet
  to preview), and a separate Download button saves the result. Each split
  file/sheet keeps the header row's formatting, column widths, and each
  data cell's original number format.

Downloaded filenames are unique per conversion (derived from the original
filename plus a short random suffix), so converting the same file twice
never produces colliding downloads.

Routes:

- `GET /` renders the upload page ([templates/index.html](templates/index.html)).
- `POST /api/v1/convert/excel-to-pdf` — [services/excel_to_pdf.py](services/excel_to_pdf.py)
  (pandas/openpyxl to read, reportlab to render).
- `POST /api/v1/convert/pdf-to-excel` — [services/pdf_to_excel.py](services/pdf_to_excel.py)
  (pdfplumber to extract tables/text, pandas/openpyxl to write).
- `GET /api/v1/replace/sample-mapping` — downloads a template mapping
  `.xlsx` with the expected `Old Name`/`New Name` columns.
- `POST /api/v1/replace/preview` and `POST /api/v1/replace/excel` —
  [services/excel_replace.py](services/excel_replace.py) (`compute_replacements()`
  for the dry-run plan used by both preview and the real apply, so they can
  never drift apart).
- `POST /api/v1/split/inspect`, `/preview`, and `/excel` —
  [services/excel_split.py](services/excel_split.py). `/inspect` returns
  only a raw row preview (no header guess); `header_row` is a required
  parameter on `/preview` and `/excel` — missing or out-of-range is a 400,
  never a silent fallback.

The convert routes ([api/convert.py](api/convert.py)), replace routes
([api/replace.py](api/replace.py)), and split routes
([api/split.py](api/split.py)) all validate uploads, process them, stream
the result back, and delete the temporary upload/output files afterward —
nothing lingers in `uploads/` or `outputs/`.

Tests: [tests/test_convert.py](tests/test_convert.py) covers the convert
routes (including a full Excel → PDF → Excel round trip, unique download
names, cell-formatting fidelity, borderless-table extraction, a merged
title banner correctly demoted so the real header is found, per-cell
alignment detection, a multi-page table combining into one sheet with a
single header, and two distinct tables staying separated within that one
sheet).
[tests/test_replace.py](tests/test_replace.py) covers the replace routes
(multi-sheet replacement, formatting preservation, whitespace-tolerant
matching, formulas left untouched, zero-match reporting, manual vs.
file-based mapping parity). [tests/test_split.py](tests/test_split.py)
covers the split routes (column and row-count splitting, duplicate-row
detection, a title-banner header-row scenario, zip vs. multi-sheet output,
column-width/number-format preservation, required-header-row validation).

## Requirements

- Python 3
- See [requirements.txt](requirements.txt): `flask`, `pandas`, `openpyxl`,
  `reportlab`, `pdfplumber`, `python-dotenv`

## Setup

```bash
python -m venv venv
source venv/bin/activate
pip install -r requirements.txt
```

## Run

```bash
source venv/bin/activate
FLASK_APP=app.py flask run
```

Then open http://127.0.0.1:5000 (or http://localhost:5000 — same thing).

## Tests

```bash
source venv/bin/activate
python -m pytest -v
```

## Project layout

```
app.py                    # Flask entry point, registers the convert/replace/split blueprints
api/convert.py            # POST /api/v1/convert/excel-to-pdf and /pdf-to-excel routes
api/replace.py            # POST /api/v1/replace/preview and /excel routes
api/split.py              # POST /api/v1/split/inspect, /preview, and /excel routes
services/excel_to_pdf.py  # pandas/openpyxl -> reportlab conversion logic
services/pdf_to_excel.py  # pdfplumber -> pandas/openpyxl conversion logic
services/excel_replace.py # mapping parsing + dry-run plan + in-place apply
services/excel_split.py   # column/row split planning + zip-of-files / multi-sheet output
utils/file_handling.py    # upload validation and file saving
config.py                 # upload/output folders, allowed extensions, size limit
templates/index.html      # tabbed UI (all four tools) + vendored library script tags
static/js/main.js         # drag-and-drop, live preview, diff table, manual mapping entry,
                           # header-row picker, tabs, Confirm/Download flows, result previews
static/js/vendor/         # vendored SheetJS (xlsx parsing) and PDF.js (PDF rendering) —
                           # no runtime CDN dependency, both used purely client-side
uploads/                  # incoming files (gitignored, cleaned up per request)
outputs/                  # generated files (gitignored, cleaned up per request)
tests/test_convert.py     # convert-route tests
tests/test_replace.py     # replace-route tests
tests/test_split.py       # split-route tests
```
