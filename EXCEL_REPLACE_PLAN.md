# Excel Find & Replace Feature — Plan

## Why

The Colab script reviewed earlier (bulk find-and-replace via a mapping
file of Old Name → New Name) is a real, common workflow — but it has
several failure modes worth fixing rather than reproducing:

- **Silent no-op**: if nothing matches (type mismatch, whitespace, case),
  the script still prints success. The user has no idea it did nothing —
  and only finds out after opening the downloaded file.
- **Single sheet only**: `pd.read_excel`/`to_excel` only touch the first
  sheet — other tabs are silently dropped from the output.
- **All formatting lost**: round-tripping through a pandas DataFrame
  strips colors, column widths, merged cells, and formulas.
- **Duplicate mapping keys silently overwrite** each other with no
  warning.
- **No visibility before committing**: the only way to know what actually
  changed is to open the output file afterward and manually check.

This feature fixes the first four the same way as before (edit the
workbook in place with `openpyxl`, sweep every sheet, whitespace-trim
matching). The change in this revision is the fifth point: **make the
result visible before the user commits to it**, and make starting the task
require less prep work.

## User flow (revised — interactive preview, not blind submit)

1. New third section on the homepage: **"Excel Find & Replace"**.
2. User provides mappings one of two ways (a toggle, not two separate
   forms):
   - **Upload a mapping file** — `.xlsx`/`.xls` with `Old Name` / `New
     Name` columns (drag-and-drop or click, same as the other tools).
   - **Type mappings directly** — a small inline table (Old value | New
     value) with an "+ Add row" button. Useful for the common case of
     renaming a handful of values without leaving the browser to build a
     spreadsheet first.
3. User uploads the **main file** to update (drag-and-drop or click).
4. As soon as both a mapping source and a main file are present, the page
   **automatically previews the result** (no button needed, debounced
   ~400ms) by calling the server for a dry run. This is the core
   usability change: the user sees the outcome *before* deciding to
   download anything.
   - **Mapping summary**: "18 mappings loaded" (+ any warnings, e.g.
     "2 blank rows skipped", "1 duplicate Old Name — last one used").
   - **Impact summary**: "This will replace 42 cells across 2 sheets"
     with a per-sheet breakdown (Sheet1: 30, Sheet2: 12).
   - **Sample diff table**: first ~10 actual changes shown as
     `Sheet | Cell | Old value → New value`, so the user can sanity-check
     real examples, not just a count.
   - **Zero matches is caught here, not after download**: if nothing
     matches, an inline warning appears immediately — "No matches found.
     Check spelling, case, or extra spaces." — and the confirm button
     stays disabled rather than producing a useless downloaded file.
5. A **"Confirm & Download"** button is disabled until a successful
   preview with at least one match exists. Clicking it re-sends the same
   files/mappings to actually apply and download the result — the status
   line then confirms what was downloaded and the final count.

This turns the feature from "upload two files and hope" into "see the
result, then decide" — the single biggest usability win available here,
and it directly forecloses the exact silent-failure mode the reviewed
script had.

## Architecture (follows existing conventions)

```
services/excel_replace.py   # build_replacement_map() + compute_replacements() + apply_replacements()
api/replace.py               # POST /api/v1/replace/preview and /api/v1/replace/excel — new blueprint
app.py                        # register replace_bp
templates/index.html         # third <section class="tool">: mapping toggle, main file, preview panel
static/js/main.js            # new setupReplaceTool() (existing setupTool() only handles 1 file, no preview step)
static/css/style.css         # styles for the mapping table, diff table, preview panel, drag-and-drop state
tests/test_replace.py        # mirrors tests/test_convert.py style, plus preview-endpoint coverage
```

No changes needed to `utils/file_handling.py` — the existing
`allowed_file`, `save_upload`, `output_path_for`, and
`unique_download_name` helpers are already generic enough to reuse.

### `services/excel_replace.py`

- `build_replacement_map(mapping_path)` — unchanged from the original
  plan: load with `openpyxl`, require `Old Name`/`New Name` headers,
  build `{old_name.strip(): new_name}`, skip blank keys.
- `build_replacement_map_from_pairs(pairs)` — same output shape, but from
  the manually-typed table (a list of `{old, new}` dicts sent as JSON)
  instead of a file. Lets both mapping sources feed the same downstream
  logic.
- `compute_replacements(main_path, mapping)` — **new**, and the key
  refactor enabling the preview step. Opens the main workbook read-only,
  walks every sheet/cell, and returns a **plan** rather than mutating
  anything: a list of `(sheet_name, cell_ref, old_value, new_value)`
  tuples plus per-sheet counts. No file is written.
- `apply_replacements(main_path, plan, output_path)` — takes the plan
  already computed above (so preview and confirm never compute the diff
  twice or risk it drifting between the two calls), writes the matched
  cells in place, saves, and returns the same counts for the response
  header. Loading the main file **without** `data_only=True` is what
  preserves formulas — a formula cell's `.value` is the formula string,
  which won't accidentally match a plain-text key.

### `api/replace.py`

Two routes, both accepting the same multipart shape (`mapping_file` XOR
`mapping_json`, plus `main_file`):

- `POST /api/v1/replace/preview` — runs `build_replacement_map*` +
  `compute_replacements`, returns JSON: mapping count/warnings, total +
  per-sheet impact counts, and a capped sample (first 10) of planned
  changes. Does **not** touch `outputs/` — nothing is written to disk
  beyond the temp upload, which is cleaned up same as the other routes.
- `POST /api/v1/replace/excel` — re-validates, recomputes the plan (the
  request is stateless between preview and confirm — no server-side
  session needed, since the browser just re-sends the same two inputs),
  applies it, and streams back the `.xlsx` with `X-Replacement-Count` in
  the response headers, same as the original plan.

Error cases (400 with a clear `{"error": ...}` message, mirroring existing
endpoints): missing/empty files, disallowed extensions, mapping file
missing required columns, mapping file/table with zero usable rows.

### Frontend

- `templates/index.html`: third section with:
  - A toggle ("Upload file" / "Type manually") switching between the
    file-drop input and the inline mappings table.
  - The main-file drop zone.
  - A preview panel (hidden until a preview response arrives): mapping
    summary, impact summary, sample diff table, inline warning state for
    zero matches.
  - The "Confirm & Download" button, disabled by default.
- `static/js/main.js`: `setupReplaceTool()` handles:
  - Toggling between the two mapping-input modes.
  - Debounced auto-preview whenever both required inputs are present and
    valid (fires on file selection / table edits).
  - Rendering the preview panel from the JSON response (summary + diff
    table + warnings), and enabling/disabling the confirm button based on
    whether the preview succeeded with `count > 0`.
  - On confirm: re-sends the same inputs to `/api/v1/replace/excel`,
    triggers the download, and shows the final status line.
- `static/css/style.css`: drag-and-drop hover/active state for the
  `.file-drop` zones (upgrading them from click-only to actually accept a
  drop — a small, broadly-applicable usability fix, not unique to this
  feature), plus styles for the mapping table and diff table.

## What's explicitly out of scope for v1

- **Substring/partial replacement** — still whole-cell-value exact match
  only. Regex/substring matching changes the risk profile (special
  regex characters in real values, unintended partial matches) and is a
  reasonable standalone follow-up.
- **Case-insensitive matching** — still case-sensitive by default, to
  avoid silently merging distinct values that differ only by case. Could
  be an opt-in checkbox later.
- **Editing the diff table itself** (e.g. unchecking specific planned
  changes before confirming) — the preview is informational, not yet
  interactive at the per-row level. A reasonable Phase 2 if the sample
  diff table proves people want fine-grained control.

## Testing plan

Mirror `tests/test_convert.py`'s style — build synthetic `.xlsx` files
in-memory with `openpyxl`/`pytest`, post them through the Flask test
client:

- `compute_replacements` returns the correct plan (sheet, cell ref, old →
  new) for a known set of changes across multiple sheets.
- `/preview` returns correct counts/sample without writing anything to
  `outputs/`.
- `/excel` applies the same plan the preview reported, and the final
  `X-Replacement-Count` matches the previewed count.
- Cell **formatting** (a fill color) on an untouched neighbor cell
  survives the round trip.
- A cell value with **trailing whitespace** still matches a mapping key
  without whitespace.
- A **formula cell** is left untouched.
- **Zero matches** → `/preview` reports 0 with no crash, `/excel` returns
  `X-Replacement-Count: 0`.
- Manual JSON mapping input (`mapping_json`) produces the same result as
  an equivalent uploaded mapping file.
- Missing files / bad extensions / mapping missing required columns / all
  mapping sources empty → 400 with a clear error message.
