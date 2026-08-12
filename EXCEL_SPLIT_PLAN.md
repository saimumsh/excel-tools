# Excel Split Feature — Plan

## Why

This is a generalized, hardened version of the per-customer file-splitting
Colab script reviewed earlier. That script split a loan sheet into one file
per customer, and had real bugs worth designing around from the start:

- **Grouping used the raw (unnormalized) value**, so the same customer with
  slightly different spelling/casing/whitespace silently produced two
  separate output files instead of one.
- **Filename collisions**: different group values could sanitize to the
  same filename, silently overwriting one group's output with another's.
- **Formatting was only preserved on header rows**, not on data cells — a
  currency/date column would render as a raw number in every split file.
- **No summary of what happened** — a blanket success message regardless
  of how many groups were actually produced.
- **Hardcoded to one specific use case** (customer name, one file per
  group, a fixed 2-row header) rather than a general column/row split tool.

This feature generalizes it: split by **any column** (not just customer
name) or by a **fixed row count**, output as **either** multiple files or
multiple sheets in one file, with the grouping/formatting/collision bugs
above fixed by design.

## What "split" means here (two independent choices)

**1. Split strategy — how rows get grouped:**
- **By column** — pick a column; every unique value in that column becomes
  its own group (e.g., split a transactions sheet into one group per
  customer, region, or status).
- **By row count** — pick a number of rows per chunk; rows are split
  sequentially into fixed-size groups (e.g., 500 rows per file), useful
  when there's no natural grouping column and the file is just too big.
- **Find duplicates** *(added post-v1, same day)* — no extra input; every
  data row is compared across **every column** (whitespace-trimmed).  Rows
  whose full value-set matches another row go to a `"Duplicates"` group
  (**all** copies, including the first occurrence — not just the "extra"
  ones); everything else goes to `"Unique"`. Implemented as
  `plan_duplicate_split(path, sheet_name, header_row)` in
  `services/excel_split.py`, returning the same `{label, rows}` shape as
  the other two strategies, so it needed zero changes to
  `build_files_zip`/`build_multi_sheet_workbook`/the preview renderer —
  only `_parse_strategy()`/`_compute_plan()` in `api/split.py` and a third
  toggle button in the UI.

**2. Output shape — where each group goes:**
- **Multiple files** — one `.xlsx` per group, bundled into a single
  downloadable `.zip` (browsers can't cleanly trigger N separate downloads
  from one click, so a zip is the standard answer here — no new dependency,
  `zipfile` is stdlib).
- **Multiple sheets in one file** — one sheet per group, in a single
  `.xlsx` (simpler when the groups are meant to stay together, e.g.
  "one workbook, one tab per region").

These two choices are independent — column-split-into-files,
column-split-into-sheets, row-split-into-files, and row-split-into-sheets
are all valid combinations the UI should support.

## User flow

1. New fourth section on the homepage: **"Split Excel"**.
2. User uploads a `.xlsx`/`.xls` file (drag-and-drop, consistent with the
   other tools).
3. The page inspects the file and shows: a **sheet picker** (if the
   workbook has more than one sheet — default to the first), and once a
   sheet is chosen, a **raw preview of its first ~10 rows** in a small
   table with row numbers alongside them.
4. The user **must pick which row is the header row** by clicking it in
   that preview table (or typing its row number) — this is a required
   input, not a guess. Nothing is auto-detected: the app never assumes row
   1 is the header, since that assumption is exactly what broke the
   reviewed script the moment a title banner or blank row sat above the
   real header. Once picked, the column dropdown for split-by-column mode
   is populated directly from that row's values (derived client-side from
   the preview already fetched — no extra round trip).
5. User picks:
   - **Split by**: a column (dropdown of headers from the row picked in
     step 4) *or* a row count (number input — data is understood to start
     the row immediately after the chosen header row).
   - **Output as**: separate files (zip) *or* sheets in one file.
6. As soon as enough is selected, an **automatic preview** (same
   debounced-preview pattern as Excel Find & Replace) shows what will be
   produced, before anything is generated:
   - Column split: *"14 groups detected: ABC Corp (32 rows), XYZ Ltd (18
     rows), Acme Inc (9 rows), … +11 more"* — with blank/empty values
     called out as their own "(Blank)" group rather than silently dropped.
   - Row split: *"5 files will be created: 4 × 500 rows, 1 × 213 rows."*
7. **Confirm** applies the split server-side and reports the result (reusing
   the Confirm → Download two-step pattern just built for Find & Replace,
   for consistency across the app — nothing downloads until the user has
   seen the outcome). A **Download** button then appears to save the
   `.zip` or `.xlsx`.

## Architecture (follows existing conventions)

```
services/excel_split.py   # inspect_workbook(), plan_column_split(), plan_row_split(), build_files_zip(), build_multi_sheet_workbook()
api/split.py               # POST /api/v1/split/inspect, /preview, /excel — new blueprint
app.py                      # register split_bp
templates/index.html       # fourth <section class="tool">: sheet picker, column/row-count controls, output-shape toggle, preview panel
static/js/main.js          # setupSplitTool() — mirrors setupReplaceTool()'s inspect-then-preview-then-confirm/download shape
tests/test_split.py        # mirrors tests/test_replace.py style
```

### `services/excel_split.py`

- `inspect_workbook(path, sheet_name=None, preview_rows=10)` — opens with
  `openpyxl`, returns the sheet names and a **raw preview** of the chosen
  (or first) sheet's first ~10 rows as plain values, row numbers included.
  Deliberately does **not** guess a header row — that decision is the
  user's, made from this preview, per the "no silent assumption" call
  above. `header_row` and column headers are supplied by the caller to
  every function below, never inferred here.
- `plan_column_split(path, sheet_name, header_row, column)` — reads the
  sheet with data understood to start at `header_row + 1`, groups row
  indices by the (whitespace-trimmed) value in the chosen column.
  Blank/`None` values become an explicit `"(Blank)"` group instead of being
  dropped. Returns `{group_label: [row_indices]}` plus counts — this is
  the "plan" both the preview and the real split consume, same
  compute-plan-once pattern used in `services/excel_replace.py` so preview
  and the real output can't drift apart.
- `plan_row_split(path, sheet_name, header_row, rows_per_chunk)` — same
  output shape, chunks the rows after `header_row` sequentially instead of
  by value.
- `safe_group_filename(label, used_names)` — sanitizes a group label into a
  filesystem-safe name **and** de-duplicates against names already used in
  this run (append `_2`, `_3`, … on collision) — this directly fixes the
  silent-overwrite bug from the reviewed script.
- `build_group_workbook(source_path, sheet_name, header_row, row_indices)`
  — writes one output workbook for a group: copies the **user-specified**
  header row (font, fill, border, alignment, **and** column widths — the
  reviewed script only copied per-cell styles, not column widths), then
  writes each data row with the **source column's `number_format`**
  applied per cell (fixing the "headers preserved, data isn't" gap from
  the reviewed script).
- `build_files_zip(groups) -> BytesIO` — builds one workbook per group via
  the above and writes them into an in-memory `zipfile.ZipFile`.
- `build_multi_sheet_workbook(groups) -> BytesIO` — same per-group content,
  written as sheets in a single workbook instead of separate files (sheet
  names sanitized/truncated to Excel's 31-character limit, de-duplicated
  the same way as filenames).

### `api/split.py`

- `POST /api/v1/split/inspect` — accepts the uploaded file (and optional
  sheet name), returns the sheet list + the raw row preview described
  above. **No header row is returned or assumed** — powers step 3 of the
  flow above, nothing more.
- `POST /api/v1/split/preview` — accepts file + sheet + **`header_row`
  (required)** + split strategy (column or row count), returns the
  group/chunk summary (counts, sample labels) without writing any output —
  mirrors `/api/v1/replace/preview`. Missing `header_row` is a 400, not a
  fallback to row 1.
- `POST /api/v1/split/excel` — same required inputs as `/preview`, applies
  the split and returns the `.zip` or `.xlsx`, with a `X-Group-Count`
  response header (same header-based count-reporting pattern as
  `X-Replacement-Count` in the replace feature) so the Confirm step can
  show "*8 files created*" before the separate Download click.

Error cases (400, mirroring existing endpoints): missing/empty file, bad
extension, sheet not found, **missing or out-of-range `header_row`**,
split column not found, row count ≤ 0, column split producing zero groups
(e.g., an entirely blank split column).

### Frontend

- `templates/index.html`: fourth section with the file drop zone, a sheet
  `<select>` (populated after `/inspect`), a **row-preview table** (row
  number + cell values for the first ~10 rows) where each row is clickable
  to designate it the header row, a strategy toggle ("Split by column" /
  "Split by row count") switching between a column `<select>` and a number
  input, an output-shape toggle ("Separate files (.zip)" / "Sheets in one
  file"), the preview panel (reusing the same
  `.preview-panel`/`.preview-summary`/warnings CSS classes already built
  for Find & Replace), and the Confirm/Download button pair. The
  split-strategy and output-shape controls stay disabled/hidden until a
  header row has been picked.
- `static/js/main.js`: `setupSplitTool()`, structurally close to
  `setupReplaceTool()` — debounced auto-preview on any control change,
  resetting the pending download whenever inputs change, Confirm fetching
  and holding the blob, Download saving it. The new pieces relative to
  Find & Replace: the `/inspect` call firing on file selection to populate
  the sheet picker and row-preview table, a `selectedHeaderRow` piece of
  state that gates everything downstream, and deriving the column dropdown
  client-side from `previewRows[selectedHeaderRow]` once it's picked
  (no extra request needed).
- `static/css/style.css`: reuses existing `.preview-panel`, `.toggle-btn`,
  `.button-row` etc. Only new rules needed: the sheet/column `<select>`
  elements (styled consistently with `.file-drop`/`.toggle-btn`), and a
  small clickable-row-preview table style (reusing `.diff-table`'s
  scrollable-table look, with a highlighted/selected state for whichever
  row the user has picked as the header).

## What's explicitly out of scope for v1

- **Multi-row/title-banner headers** (the reviewed script's 2-row header
  copy). v1 copies exactly **one** header row — whichever single row the
  user picked in the preview table — not a banner-plus-header block. The
  header row itself is always user-specified (never assumed row 1, unlike
  the rest of this app's other tools), but support for designating a
  *range* of rows as the header block is a real pattern worth adding
  later; it's more UI surface (a range instead of a single row) than v1
  needs to cover the common case.
- **Merged-cell preservation** in the copied header row. Reasonable Phase 2
  addition once the basic per-cell style + column-width copying is proven
  out.
- **Splitting by multiple columns at once** (e.g., group by Region **and**
  Customer). Single-column grouping covers the common case; compound
  grouping is a natural but separate follow-up.
- **Case-insensitive grouping** — v1 groups by exact (trimmed) value,
  preserving case, since arbitrary business data may have legitimately
  distinct values that only differ by case. A case-insensitive toggle is a
  cheap, valuable follow-up (and directly avoids the "ABC Corp" vs.
  "abc corp" fragmentation bug found in the reviewed script) but isn't
  required for a correct v1 as long as it's not silently computed-and-
  ignored the way that script did it.

## Testing plan

Mirror `tests/test_replace.py`'s style — synthetic `.xlsx` files built with
`openpyxl`/`pytest`, posted through the Flask test client:

- `plan_column_split` groups rows correctly by column value **given an
  explicit `header_row`**, including a dedicated `"(Blank)"` group for
  empty cells, and correctly handles a `header_row` other than 1 (e.g. a
  title banner sitting above it) — this is the case the reviewed script
  got wrong.
- `plan_row_split` chunks correctly relative to the given `header_row`,
  including a correctly-sized final partial chunk.
- `safe_group_filename` de-duplicates colliding sanitized names instead of
  overwriting.
- `/inspect` returns correct sheet names and a correct raw row preview for
  a multi-sheet workbook — and specifically returns **no** header-row
  field, confirming nothing is guessed server-side.
- `/preview` and `/excel` both **reject a request with no `header_row`**
  with a 400, and both reject a `header_row` beyond the sheet's row count.
- `/preview` returns correct group/chunk counts without writing to
  `outputs/`.
- `/excel` with output-as-files returns a valid `.zip` containing the
  expected number of `.xlsx` entries, each with the right rows.
- `/excel` with output-as-sheets returns a single `.xlsx` with one sheet
  per group and the right row counts per sheet.
- A split against a file with a **title row above the real header**
  (`header_row=2`) produces correct groups and correctly positions the
  copied header block — the concrete scenario that motivated making
  `header_row` required in the first place.
- Header **column widths** and a data cell's **number format** (e.g.
  currency) survive into a split output — the two things the reviewed
  script's formatting handling missed.
- Missing file / bad extension / sheet not found / split column not found
  / non-positive row count → 400 with a clear error message.
