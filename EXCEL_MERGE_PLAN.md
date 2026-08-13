# Excel Merge Feature — Plan

## Why

This generalizes the reviewed Colab script, which uploads N Excel files and
stacks them into one via `pandas.concat`. It works for its author's exact
files, but has real bugs worth designing around from the start:

- **`skiprows=2` is a hardcoded, unconfigurable guess.** Any file with a
  different banner size (0, 1, 3 rows) silently loses real data rows or
  keeps banner junk as if it were data. It's also applied identically to
  every uploaded file, so a batch of files with inconsistent layouts breaks
  silently rather than being flagged.
- **`header=None` means columns are matched by position, not name.** If
  file B has "Region" and "Amount" swapped relative to file A, `pd.concat`
  still "succeeds" — it just interleaves Region values into the Amount
  column with no error. This is the same class of silent-misalignment bug
  as the unnormalized grouping key found in the script that became
  [[excel-split]] — here it's column position instead of a group key, same
  failure shape.
- **No check that files have the same column count.** A file with an extra
  trailing column shifts every column after it for that file only;
  `pd.concat` pads with `NaN` rather than erroring.
- **`dtype=str` + `fillna("")` throws away types.** Numbers, dates, and
  currency all become plain strings in the output, and genuine blanks
  become indistinguishable from the literal empty string `""` a source
  cell might contain.
- **The output has no header row.** Because `header=None` was used on
  read, `to_excel(..., index=False)` writes pandas's default integer
  column labels (`0, 1, 2, …`) as the header row of `merged_output.xlsx`
  — the real column names are gone.
- **No row provenance.** Once merged, there's no way to tell which output
  row came from which source file — useful for auditing which upload
  contributed what.
- **All-or-nothing failure.** If one uploaded file is unreadable or has an
  unexpected shape, the whole batch throws and nothing is produced; there's
  no per-file error reporting.
- **No preview before download** — Colab downloads immediately on run,
  with no chance to sanity-check row counts or column alignment first.

## What "merge" means here (two independent choices, same shape as [[excel-split]])

**No number of rows is ever typed blindly.** Every file gets its own
clickable row-preview (the same `inspect_workbook()` + click-a-row UI
already built for Split), and the user picks the data-start point **per
file, by looking at that file's actual rows** — not by entering a count
and hoping it matches. A 2-row banner in file A and a 3-row banner in file
B are two separate clicks on two separate previews, not one number applied
to both. This is the direct fix for the "hardcoded `skiprows=2` applied to
every file" bug: hardcoding *and* blind numeric entry are the same failure
mode (a value chosen without looking at the data it's applied to), so both
are out.

**1. Merge mode — how columns get aligned across files:**
- **By position** (hardened version of the reviewed script's behavior) —
  for each file, the user clicks the **last row before real data starts**
  in that file's preview (a banner/title row, or none if data starts at
  row 1). Everything below that click is treated as data, stacked in
  column order — no header is assumed to exist. This mode is for
  legacy/no-header data exports where "by name" doesn't apply, but the
  app still validates that every file has the **same column count** once
  its own data-start point is applied, and rejects (naming the offending
  file) rather than silently padding/shifting when they don't.
- **By header name** — for each file, the user clicks the row that *is*
  the header in that file's own preview (not just once on a reference
  file — headers can sit at different row numbers in different files).
  Every file is then matched to the first file's column set **by name**,
  not position. Columns present in some files but not others are handled
  explicitly: missing columns become blank cells (not silently dropped
  rows), and the preview surfaces a warning listing which files are
  missing which columns. This directly fixes the swapped-column
  silent-misalignment bug.

**2. Provenance — optional, applies to both modes:**
- **Add source file column** — a checkbox that appends a `Source File`
  column (original filename) to every row, so the merged sheet stays
  auditable back to which upload it came from. Off by default to match
  the original script's output shape.

These two choices are independent, same as Split's strategy × output-shape
matrix.

## User flow

1. New fifth tab on the homepage: **"Merge Excel"**.
2. User selects **multiple** `.xlsx`/`.xls` files at once (the file input
   needs `multiple` added — every other tool in this app takes exactly one
   file today, so this is new UI surface, not a reuse). Selected files
   list with individual remove (×) buttons, mirroring the mapping-table
   row-remove pattern already used in Find & Replace.
3. Merge-mode toggle: **"By position"** vs **"By header name"**, same
   `.toggle-btn` component used for Split's strategy picker.
4. Each uploaded file gets its own row-preview table (the same clickable
   preview Split uses), one per file, so the user can see and click on
   that specific file's actual rows:
   - **By position mode**: click the last banner row (or nothing, if data
     starts at row 1) in each file's own preview — no number is typed.
   - **By header name mode**: click the header row in each file's own
     preview. The first file's header becomes the reference column set;
     every other file's picked header row is matched to it by name.
   A file is not included in the merge until its row has been picked —
   there's no default (e.g. "assume row 1") to fall back on.
5. "Add source file column" checkbox (off by default).
6. As soon as enough is selected, an **automatic debounced preview**
   (same pattern as Replace/Split) shows, before anything is generated:
   - Per-file row counts and detected column count/names.
   - Any column-count mismatch (position mode) or missing-column warning
     (header mode), called out explicitly rather than silently merged.
   - Total combined row count.
7. **Confirm** applies the merge server-side and reports the result (same
   Confirm → Download two-step already standard in this app — nothing
   downloads until the outcome is shown). **Download** then saves the
   merged `.xlsx`.

## Architecture (follows existing conventions)

```
services/excel_merge.py   # inspect_workbook() [reused from excel_split.py], plan_position_merge(), plan_header_merge(), build_merged_workbook()
api/merge.py               # POST /api/v1/merge/inspect, /preview, /excel — new blueprint
app.py                      # register merge_bp
utils/file_handling.py      # add save_uploads(files, folder) for multi-file save (existing save_upload() is single-file)
templates/index.html       # fifth <section>: multi-file picker, mode toggle, one clickable row-preview per file, source-column checkbox, preview panel
static/js/main.js          # setupMergeTool() — mirrors setupSplitTool()'s inspect-then-preview-then-confirm/download shape, extended for a file *list* instead of one file
tests/test_merge.py        # mirrors tests/test_split.py style
```

### `services/excel_merge.py`

- Reuses `inspect_workbook()` from `services/excel_split.py` per uploaded
  file (no need to duplicate it — same "raw preview, no guessing" contract
  applies here).
- `plan_position_merge(paths_and_sheets, data_start_rows)` — takes an
  explicit **per-file** `data_start_row` (the row number the user clicked
  as "first real data row" in that file's own preview — no shared/typed
  count, no default). Reads each file's rows from its own start row
  onward, using `data_only=True` to keep native types (fixes the
  `dtype=str` type-loss bug). Validates every file produces the **same
  column count** once its own start row is applied; raises a `ValueError`
  naming the offending file(s) if not, rather than letting them silently
  misalign. Returns `{filename: [row_tuples]}` plus counts.
- `plan_header_merge(paths_and_sheets, header_rows)` — takes an explicit
  header row **per file** (each independently picked by the user from
  that file's own preview — never defaulted or copied from another file,
  since a title banner's size can differ file to file), reads each file's
  header cells, and builds a **union of column names**
  across all files, preserving the reference file's column order first.
  Returns the same `{filename: [row_dicts]}` shape plus a
  `missing_columns: {filename: [names]}` map for the preview to surface
  as warnings.
- `build_merged_workbook(plan, column_order, add_source_column) -> BytesIO`
  — writes one `.xlsx` with a single header row (fixes the "output has no
  header" bug), one row per source row, cell types preserved, and an
  optional `Source File` column appended when requested.

### `api/merge.py`

- `POST /api/v1/merge/inspect` — accepts multiple files, returns each
  file's sheet names + raw row preview (first ~10 rows), same shape as
  `/api/v1/split/inspect` but per-file, keyed by filename.
- `POST /api/v1/merge/preview` — accepts the files + mode + a
  `data_start_row` or `header_row` **per file** (required for every file
  included — no default), returns per-file row counts, detected/matched
  columns, mismatch warnings, and total row count — without writing any
  output.
- `POST /api/v1/merge/excel` — same inputs as `/preview`, returns the
  merged `.xlsx`, with an `X-Row-Count` and `X-File-Count` response header
  (same pattern as `X-Group-Count` in Split) so Confirm can report the
  outcome before the separate Download click.

Error cases (400, mirroring existing endpoints): fewer than 2 files
provided, any file with a disallowed extension, sheet not found in a file,
column-count mismatch in position mode (names the offending file), a
`data_start_row`/`header_row` **missing for any included file** (no file
merges on a default), a picked row beyond that file's row count, a file
with zero data rows after its own start row.

### Frontend

- `templates/index.html`: fifth section — multi-file `<input type="file"
  multiple>` with a selected-files list (filename + remove ×, reusing the
  mapping-table row style), the mode toggle, and **one row-preview table
  per selected file** (same clickable-row component as Split, repeated
  per file — clicking sets that file's start/header row; unclicked files
  are visually flagged as incomplete and block Confirm), the
  source-column checkbox, the preview panel
  (`.preview-panel`/`.preview-warnings`, reused as-is), and the
  Confirm/Download pair.
- `static/js/main.js`: `setupMergeTool()` — structurally close to
  `setupSplitTool()`. New relative to Split: tracking a `File[]` array
  instead of one `File`, an `/inspect` call per newly-added file (or
  batched in one multipart request) to populate per-file previews, and
  building the merged-preview summary from a per-file map instead of a
  single group list.
- `static/css/style.css`: reuses `.preview-panel`, `.toggle-btn`,
  `.mapping-table`-style row list, `.diff-table` for the header-row
  picker. No new component classes expected.

## Decisions to confirm before implementation

- **`MAX_CONTENT_LENGTH` is currently 10 MB per request** (`config.py`).
  Multiple files in one multipart request share that cap — worth deciding
  now whether to raise it for this tool specifically, or keep it and let
  the 413 response be the natural "too many/too large files" error.
- **Sheet selection across files** — v1 assumption is "same sheet index
  (first sheet) in every file" unless a file's sheet is explicitly picked;
  files without that sheet name available should be a per-file error in
  `/inspect`, not a skipped file, so nothing merges silently short of what
  the user expects.

## What's explicitly out of scope for v1

- **CSV or mixed-format input** — `.xlsx`/`.xls` only, consistent with
  every other tool in this app.
- **Fuzzy/case-insensitive column-name matching** in header mode — exact
  (trimmed) name match only, same reasoning as Split's exact-match
  grouping choice: a case-insensitive toggle is a cheap valuable follow-up,
  not required for a correct v1.
- **Per-file row filtering or transformation during merge** (e.g. drop
  duplicate rows post-merge) — this tool only concatenates; use Split's
  "Find duplicates" strategy on the merged output afterward if needed.
- **Merging into multiple sheets** (e.g. one sheet per source file instead
  of stacked) — that's closer to Split's "sheets" output shape inverted;
  a real follow-up but not what the reviewed script does.
- **Streaming/very large batches** — no special handling beyond the
  existing per-request size cap; large-batch performance is a later
  concern if it comes up.

## Testing plan

Mirror `tests/test_split.py`'s style — synthetic `.xlsx` files built with
`openpyxl`, posted through the Flask test client:

- `plan_position_merge` stacks rows correctly across files given
  **different `data_start_row` values per file** (e.g. file A starts at
  row 3, file B at row 1) with matching column counts, and raises with a
  clear per-file message when column counts differ once each file's own
  start row is applied — the concrete bug the reviewed script had.
- `plan_header_merge` aligns columns by name when file B's columns are in
  a different order than file A's, **and** when file B's header sits at a
  different row number than file A's — the concrete swapped-column bug
  plus the differing-banner-size case.
- Both plan functions raise a clear error when a `data_start_row`/
  `header_row` is missing for any file passed in — confirming there is no
  silent default (e.g. "assume row 1") anywhere in the merge path.
- `plan_header_merge` fills blank cells (not dropped rows) for a column
  missing from one file, and reports it in `missing_columns`.
- Native types (a number, a date) survive a merge unchanged — the
  `dtype=str` regression check.
- `build_merged_workbook` writes a real header row from the reference
  file's column names — the "output has no header" regression check.
- `add_source_column=True` appends a correct filename per row.
- `/inspect` returns per-file sheet names and previews for a multi-file
  upload.
- `/preview` returns correct per-file and total row counts without
  writing to `outputs/`, and surfaces column-mismatch/missing-column
  warnings without erroring (preview should show the problem, not just
  reject).
- `/excel` rejects fewer than 2 files, a bad extension, and a position-mode
  column-count mismatch, each with 400 + a clear message.
- `/excel` for both modes returns a valid `.xlsx` with the expected total
  row count and correct header.
