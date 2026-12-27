# MCP Server

This guide explains how to run ExStruct as an MCP (Model Context Protocol) server
so AI agents can call it safely as a tool.

## Positioning

MCP is the host-managed integration / compatibility layer around ExStruct's
public extraction and editing APIs.

- Use `openpyxl` / `xlwings` for ordinary direct Python workbook editing, and
  use `exstruct.edit` only when you specifically need ExStruct's patch
  contract inside Python.
- Use the editing CLI (`exstruct patch`, `make`, `ops`, `validate`) when you
  need the canonical local operational / agent interface.
- Use MCP when you need host-owned `PathPolicy`, transport mapping, artifact
  mirroring, or approval-aware execution around the same core behavior.

## What it provides

- Convert Excel into structured JSON (file output)
- Export worksheet images as PNG (COM-only, optional sheet/range target)
- Create a new workbook and apply initial ops in one call
- Edit Excel by applying patch operations (cell/sheet updates)
- Read large JSON outputs in chunks
- Read A1 ranges / specific cells / formulas directly from extracted JSON
- Pre-validate input files

## Installation

### Option 1: Using uvx (recommended)

No installation required! Run directly with uvx:

```bash
uvx --from 'exstruct[mcp]' exstruct-mcp --root C:\data
```

Benefits:
- No `pip install` needed
- Automatic dependency management  
- Environment isolation
- Easy version pinning: `uvx --from 'exstruct[mcp]==0.4.4' exstruct-mcp`

### Option 2: Traditional pip install

```bash
pip install "exstruct[mcp]"
```

### Option 3: Development version from Git

```bash
uvx --from 'exstruct[mcp] @ git+https://github.com/harumiWeb/exstruct.git@main' exstruct-mcp --root .
```

**Note:** When using Git URLs, the `[mcp]` extra must be explicitly included in the dependency specification.

## Start (stdio)

```bash
exstruct-mcp --root C:\\data --log-file C:\\logs\\exstruct-mcp.log --on-conflict rename
```

### Key options

- `--root`: Allowed root directory (required)
- `--deny-glob`: Deny glob patterns (repeatable)
- `--log-level`: `DEBUG` / `INFO` / `WARNING` / `ERROR`
- `--log-file`: Log file path (stderr is still used by default)
- `--on-conflict`: Output conflict policy (`overwrite` / `skip` / `rename`)
- `--artifact-bridge-dir`: Directory used by `mirror_artifact=true` to copy output files
- `--warmup`: Preload heavy imports to reduce first-call latency

## Tools

- `exstruct_extract`
- `exstruct_capture_sheet_images`
- `exstruct_make`
- `exstruct_patch`
- `exstruct_list_ops`
- `exstruct_describe_op`
- `exstruct_read_json_chunk`
- `exstruct_read_range`
- `exstruct_read_cells`
- `exstruct_read_formulas`
- `exstruct_validate_input`
- `exstruct_get_runtime_info`

### `exstruct_capture_sheet_images` (COM only, Experimental)

- Purpose: export worksheet images as PNG through the existing PDF -> PNG pipeline.
- Input:
  - `xlsx_path` (required)
  - `out_dir` (optional)
  - `dpi` (default `144`, must be `>= 1`)
  - `sheet` (optional; required when `range` is provided)
  - `range` (optional; `A1:B2`, `Sheet1!A1:B2`, `'Sheet 1'!A1:B2`)
- Output:
  - `out_dir` (always returned, resolved path)
  - `image_paths`
  - `warnings`
- Notes:
  - If `out_dir` is omitted, a unique `<workbook_stem>_images` directory is created under MCP `--root`.
  - COM/Excel desktop is required.
  - This tool is currently shipped as `experimental` in MCP deployments.
  - MCP server runtime defaults `EXSTRUCT_RENDER_SUBPROCESS=1` via `setdefault` (subprocess PDF->PNG). If you prefer in-process rendering, set `EXSTRUCT_RENDER_SUBPROCESS=0` explicitly before starting the server.
  - Timeout tuning:
    - `EXSTRUCT_MCP_CAPTURE_SHEET_IMAGES_TIMEOUT_SEC` (default `120`)
    - `EXSTRUCT_RENDER_SUBPROCESS_STARTUP_TIMEOUT_SEC` (default `5`)
    - `EXSTRUCT_RENDER_SUBPROCESS_JOIN_TIMEOUT_SEC` (default `120`)
    - `EXSTRUCT_RENDER_SUBPROCESS_RESULT_TIMEOUT_SEC` (default `5`)
  - Stage-aware errors are returned from render subprocess mode:
    - `stage=startup`: worker bootstrap/import/startup failed.
    - `stage=join`: timed out while worker remained alive.
    - `stage=result`: worker exited but result payload was missing/invalid.
    - `stage=worker`: worker returned an explicit rendering failure.
  - Trade-offs:
    - `EXSTRUCT_RENDER_SUBPROCESS=0`: lower crash isolation and potentially higher long-running process memory pressure.
    - `EXSTRUCT_RENDER_SUBPROCESS=1`: requires `sys.executable` + `exstruct` module resolution in the worker process.

Example:

```json
{
  "tool": "exstruct_capture_sheet_images",
  "xlsx_path": "C:\\data\\book.xlsx",
  "sheet": "Sheet 1",
  "range": "'Sheet 1'!A1:F20",
  "dpi": 144
}
```

### `exstruct_extract` defaults and mode guide

- `options.alpha_col` defaults to `true` in MCP (column keys become `A`, `B`, ...).
- Set `options.alpha_col=false` if you need legacy 0-based numeric string keys.
- `options.include_backend_metadata` defaults to `false` to keep shape/chart output compact.
- Set `options.include_backend_metadata=true` when you need `provenance`, `approximation_level`, and `confidence`.
- `options.cell_value_mode` defaults to `"legacy"`. Set it to `"typed"` to preserve stored strings and number/boolean types, with sparse `cell_metadata` for Excel errors, OOXML formulas without cached results, and date serials. BIFF `.xls` readers cannot always distinguish an uncached formula from a blank cell.
- Set `options.include_cell_formats=true` with typed mode to include number formats for other cells, including error metadata. Date serial metadata always carries its format and 1900/1904 date system.
- Typed extraction requires an MCP server version that supports `cell_value_mode`. Older servers may silently ignore unknown option fields. If a request was handled by an older server, rerun `exstruct_extract` from the original workbook with a typed-capable server before relying on typed values or metadata; an existing legacy output cannot be upgraded by a read tool.
- `mode` is an extraction detail level (not sheet scope):

| Mode | When to use | Main output characteristics |
|---|---|---|
| `light` | Fast pure-Python extraction on any host | cells + table candidates + print areas, and on `.xlsx/.xlsm` best-effort OOXML shapes + connectors + charts |
| `libreoffice` | Optional non-COM enrichment for `.xlsx/.xlsm` | `light` baseline + LibreOffice refinement for merged cells + shapes + connectors + charts when runtime is available |
| `standard` | Default for Windows + Excel agent flows | balanced COM-backed detail and size |
| `verbose` | Need the richest COM metadata | adds links/maps and richer metadata |

Notes:

- `light` is now the default non-COM baseline for OOXML rich artifacts; prefer it unless you specifically want LibreOffice refinement.
- `libreoffice` is available for `.xlsx/.xlsm` only.
- `libreoffice` is best-effort and not a strict subset of COM output.
- `libreoffice` does not render PDFs/PNGs and does not compute auto page-break areas in v1.

## Quick start for extraction agents (recommended)

1. Validate file readability with `exstruct_validate_input`
2. Run `exstruct_extract` with `mode="standard"`
3. Read the result with `exstruct_read_json_chunk` using `sheet` and `max_bytes`

Example sequence:

```json
{ "tool": "exstruct_validate_input", "xlsx_path": "C:\\data\\book.xlsx" }
```

```json
{ "tool": "exstruct_extract", "xlsx_path": "C:\\data\\book.xlsx", "mode": "standard", "format": "json" }
```

To keep stored product codes such as `"00123"` distinct from numeric `123`,
pass the options through the extraction tool:

```json
{
  "tool": "exstruct_extract",
  "xlsx_path": "C:\\data\\products.xlsx",
  "options": { "cell_value_mode": "typed", "include_cell_formats": true }
}
```

```json
{ "tool": "exstruct_read_json_chunk", "out_path": "C:\\data\\book.json", "sheet": "Sheet1", "max_bytes": 50000 }
```

If path behavior is unclear, inspect runtime info first:

```json
{ "tool": "exstruct_get_runtime_info" }
```

When a path is outside `--root`, the error message also recommends
`exstruct_get_runtime_info` with a relative path example.

## Basic flow

1. Call `exstruct_extract` to generate the output JSON file
2. Use `exstruct_read_json_chunk` to read only the parts you need

## Direct read tools (A1-oriented)

Use these tools when you already know the target addresses and want faster,
less verbose reads than chunk traversal.

- `exstruct_read_range`
  - Read a rectangular A1 range (example: `A1:G10`)
  - Optional: `include_formulas`, `include_empty`, `max_cells`
- `exstruct_read_cells`
  - Read specific cells in one call (example: `["J98", "J124"]`)
  - Optional: `include_formulas`
- `exstruct_read_formulas`
  - Read formulas only (optionally restricted by A1 range)
  - Optional: `include_values`

The chunk reader applies a requested column filter to row values, hyperlinks,
and `cell_metadata`, accepting either numeric or alpha column keys. If filtering
removes all typed metadata from a metadata-only row, that row is omitted. Legacy
rows keep their existing empty `c` map behavior when the selected columns have no
values. Metadata outside the requested columns does not leak into the chunk.

`exstruct_read_range` and `exstruct_read_cells` return matching
`cell_metadata` in each cell item. Metadata counts as evidence that a cell is
present even when it has no `value` or formula text. Therefore error cells and
OOXML formulas with missing cached values remain visible when
`include_empty=false`, and are not listed as missing by `exstruct_read_cells`.
These readers do not reconstruct formula text from metadata; formula text is
returned only when it is available through `formulas_map`.

Examples:

```json
{
  "tool": "exstruct_read_range",
  "out_path": "C:\\data\\book.json",
  "sheet": "Data",
  "range": "A1:G10"
}
```

```json
{
  "tool": "exstruct_read_cells",
  "out_path": "C:\\data\\book.json",
  "sheet": "Data",
  "addresses": ["J98", "J124"]
}
```

```json
{
  "tool": "exstruct_read_formulas",
  "out_path": "C:\\data\\book.json",
  "sheet": "Data",
  "range": "J2:J201",
  "include_values": true
}
```

## Chunking guide

### Key parameters

- `sheet`: target sheet name. Strongly recommended when workbook has multiple sheets.
- `max_bytes`: chunk size budget in bytes. Start at `50_000`; increase (for example `120_000`) if chunks are too small.
- `filter.rows`: `[start, end]` (1-based, inclusive).
- `filter.cols`: `[start, end]` (1-based, inclusive). Works for both numeric keys (`"0"`, `"1"`) and alpha keys (`"A"`, `"B"`).
- `cursor`: pagination cursor (`next_cursor` from the previous response).

### Retry guide by error/warning

| Message | Meaning | Next action |
|---|---|---|
| `Output is too large...` | Whole JSON cannot fit in one response | Retry with `sheet`, or narrow with `filter.rows`/`filter.cols` |
| `Sheet is required when multiple sheets exist...` | Workbook has multiple sheets and target is ambiguous | Pick one value from `workbook_meta.sheet_names` and set `sheet` |
| `Base payload exceeds max_bytes...` | Even metadata-only payload is larger than `max_bytes` | Increase `max_bytes` |
| `max_bytes too small...` | Row payload is too large for the current size | Increase `max_bytes`, or narrow row/col filters |

### Cursor example

1. Call without `cursor`
2. If response has `next_cursor`, call again with that cursor
3. Repeat until `next_cursor` is `null`

## Edit flow (make/patch)

### Choose make vs patch

| Tool | Use when | Required path input |
| --- | --- | --- |
| `exstruct_make` | Create a brand-new workbook and apply initial ops in one call | `out_path` |
| `exstruct_patch` | Edit an existing workbook (in-place style via `out_name` + `on_conflict=overwrite` is possible) | `xlsx_path` |

### New workbook flow (`exstruct_make`)

1. Build patch operations (`ops`) for initial sheets/cells
2. Call `exstruct_make` with `out_path`
3. Re-run `exstruct_extract` to verify results if needed

### `exstruct_make` highlights

- Creates a new workbook and applies `ops` in one call
- `out_path` is required
- `ops` is optional (empty list is allowed)
- Supported output extensions: `.xlsx`, `.xlsm`, `.xls`
- Initial sheet behavior:
  - default is `Sheet1`
  - when `sheet` is specified and the same name is not created by `add_sheet`,
    the initial sheet is created with that `sheet` name
  - when `add_sheet` creates the same name, initial sheet remains `Sheet1`
- Reuses patch pipeline, so `patch_diff`/`error` shape is compatible with `exstruct_patch`
- Supports the same extended flags as `exstruct_patch`:
  - `dry_run`
  - `return_inverse_ops`
  - `preflight_formula_check`
  - `auto_formula`
  - `backend`
  - `sheet` (top-level default sheet for non-`add_sheet` ops)
- `.xls` constraints:
  - requires Windows Excel COM
  - rejects `backend="openpyxl"`
  - rejects `dry_run`/`return_inverse_ops`/`preflight_formula_check`

Example:

```json
{
  "tool": "exstruct_make",
  "out_path": "C:\\data\\new_book.xlsx",
  "ops": [
    { "op": "add_sheet", "sheet": "Data" },
    { "op": "set_value", "sheet": "Data", "cell": "A1", "value": "hello" }
  ]
}
```

### Implementation note

Workbook editing also has a public Python import path under `exstruct.edit`.
MCP remains the host/integration layer and keeps `PathPolicy`, transport, and
tool payload concerns outside that public API.

For MCP users, the stable surfaces are:

- `exstruct.edit`: shared-contract Python editing API
- `exstruct.mcp.patch_runner`: compatibility facade for existing import paths
- MCP server / tool entrypoints: host-owned path policy, transport, and artifact behavior

Internal module layering is documented in
`dev-docs/architecture/overview.md` and `dev-docs/specs/editing-api.md`.

### Migration note

If you currently use `exstruct_patch` / `exstruct_make` only because editing
used to be MCP-first, prefer the editing CLI for new local workflows. Keep MCP
when you specifically need host-level path restrictions, transport, or artifact
policy, and use `exstruct.edit` only when you need the same patch contract
inside Python.

## Edit flow (patch)

1. Inspect workbook structure with `exstruct_extract` (and `exstruct_read_json_chunk` if needed)
2. Build patch operations (`ops`) for target cells/sheets
3. Call `exstruct_patch` with `dry_run=true` and inspect `PatchResult`, warnings, and diff
4. If you want dry-run and apply to exercise the same engine, pin `backend="openpyxl"`
5. If you keep `backend="auto"`, inspect `PatchResult.engine`; on Windows/Excel hosts the real apply may switch from openpyxl to COM
6. Re-run without `dry_run` only after the reviewed result is acceptable
7. Re-run `exstruct_extract` to verify results if needed

### `exstruct_patch` highlights

- Atomic apply: all operations succeed, or no changes are saved
- `ops` accepts an object list as the canonical form.
  For compatibility, JSON object strings in `ops` are also accepted and normalized.
- Supports:
  - `set_value`
  - `set_formula`
  - `add_sheet`
  - `set_range_values`
  - `fill_formula`
  - `set_value_if`
  - `set_formula_if`
  - `draw_grid_border`
  - `set_bold`
  - `set_font_size`
  - `set_font_color`
  - `set_fill_color`
  - `set_dimensions`
  - `auto_fit_columns`
  - `merge_cells`
  - `unmerge_cells`
  - `set_alignment`
  - `set_style`
  - `apply_table_style`
  - `create_chart` (COM only)
  - `restore_design_snapshot` (internal inverse op)
- Useful flags:
  - `dry_run`: compute diff only (no file write)
  - `return_inverse_ops`: return undo operations
  - `preflight_formula_check`: detect formula issues before save
  - `auto_formula`: treat `=...` in `set_value` as formula
  - `sheet`: top-level default sheet used when `op.sheet` is omitted (non-`add_sheet` only)
  - default `out_name`: `{stem}_patched{ext}`. If input stem already ends with `_patched`,
    ExStruct reuses the same name to avoid `_patched_patched` chaining.
  - `mirror_artifact`: copy output workbook to `--artifact-bridge-dir` on success
- Large ops guidance:
  - `ops` over `200` still runs, but returns a warning that recommends splitting into batches.
- Backend selection:
  - `backend="auto"` (default): prefers COM when available; otherwise openpyxl.
    Also uses openpyxl when `dry_run`/`return_inverse_ops`/`preflight_formula_check` is enabled.
  - `backend="com"`: forces COM. Requires Excel COM and rejects
    `dry_run`/`return_inverse_ops`/`preflight_formula_check`.
  - `backend="openpyxl"`: forces openpyxl (`.xls` is not supported).
- `create_chart` constraints:
  - Supported only with COM backend.
  - `chart_type` supports: `line`, `column`, `bar`, `area`, `pie`, `doughnut`, `scatter`, `radar`.
    - Alias input is accepted: `column_clustered`, `bar_clustered`, `xy_scatter`, `donut`.
  - `data_range` accepts either one A1 range string or an array of ranges (multi-series).
  - `data_range`/`category_range` support sheet-qualified form (`Sheet2!A1:B10`, `'Sales Data'!A1:B10`).
  - Optional explicit labels: `chart_title`, `x_axis_title`, `y_axis_title`.
  - Rejects `dry_run`/`return_inverse_ops`/`preflight_formula_check`.
  - Can be combined with `apply_table_style` in one request when backend resolves to COM.
  - If COM is unavailable, mixed `create_chart` + `apply_table_style` requests return a COM-required error.
- Output includes `engine` (`"com"` or `"openpyxl"`) to show which backend was actually used.
- Output includes `mirrored_out_path` when mirroring is requested and succeeds.
- Conflict handling follows server `--on-conflict` unless overridden per tool call
- `restore_design_snapshot` remains openpyxl-only.
- Sheet resolution order:
  - `op.sheet` is used when present
  - otherwise top-level `sheet` is used for non-`add_sheet` ops
  - `add_sheet` still requires explicit `op.sheet` (or alias `name`)

### `set_style` quick guide

- Purpose: apply multiple style fields in one op.
- Target: exactly one of `cell` or `range`.
- Need at least one style field: `bold`, `font_size`, `color`, `fill_color`,
  `horizontal_align`, `vertical_align`, `wrap_text`.

Example:

```json
{
  "tool": "exstruct_patch",
  "xlsx_path": "C:\\data\\book.xlsx",
  "ops": [
    {
      "op": "set_style",
      "sheet": "Sheet1",
      "range": "A1:D1",
      "bold": true,
      "color": "#FFFFFF",
      "fill_color": "#1F3864",
      "horizontal_align": "center",
      "vertical_align": "center",
      "wrap_text": true
    }
  ]
}
```

### `apply_table_style` quick guide

- Purpose: create a table and apply an Excel table style in one op.
- Required: `sheet`, `range`, `style`.
- Optional: `table_name`.
- Fails when range intersects an existing table, or table name duplicates.
- COM execution checklist (recommended on Windows):
  - Microsoft Excel desktop app is installed and launchable in the current user session.
  - Use `backend="com"` for deterministic behavior, or `backend="auto"` with COM availability.
  - `range` includes the header row and points to one contiguous A1 range.
  - Avoid protected sheets/workbooks and existing tables intersecting the target range.
- Common error codes:
  - `table_style_invalid`: `style` is not a valid Excel table style name.
  - `list_object_add_failed`: Excel COM `ListObjects.Add(...)` failed for all compatible signatures.
  - `com_api_missing`: required COM members such as `ListObjects.Add` are unavailable.

Example:

```json
{
  "tool": "exstruct_patch",
  "xlsx_path": "C:\\data\\book.xlsx",
  "ops": [
    {
      "op": "apply_table_style",
      "sheet": "Sheet1",
      "range": "A1:D11",
      "style": "TableStyleMedium9",
      "table_name": "SalesTable"
    }
  ]
}
```

### `apply_table_style` minimal MCP sample (`exstruct_make`)

Use this for Windows + Excel COM smoke checks when you need a reproducible minimal request.

```json
{
  "tool": "exstruct_make",
  "out_path": "C:\\data\\table_style_smoke.xlsx",
  "backend": "com",
  "ops": [
    {
      "op": "set_range_values",
      "sheet": "Sheet1",
      "range": "A1:C4",
      "values": [
        ["Month", "Revenue", "Cost"],
        ["Jan", 120, 80],
        ["Feb", 150, 90],
        ["Mar", 140, 88]
      ]
    },
    {
      "op": "apply_table_style",
      "sheet": "Sheet1",
      "range": "A1:C4",
      "style": "TableStyleMedium2",
      "table_name": "SalesTable"
    }
  ]
}
```

### `auto_fit_columns` quick guide

- Purpose: auto-fit column widths and optionally clamp with min/max bounds.
- Required: `sheet`.
- Optional: `columns`, `min_width`, `max_width`.
- `columns` supports Excel letters and numeric indexes (for example `["A", 2]`).
- If `columns` is omitted, used columns are targeted.

Example:

```json
{
  "tool": "exstruct_patch",
  "xlsx_path": "C:\\data\\book.xlsx",
  "ops": [
    {
      "op": "auto_fit_columns",
      "sheet": "Sheet1",
      "columns": ["A", 2],
      "min_width": 8,
      "max_width": 40
    }
  ]
}
```

### Color fields (`color` / `fill_color`)

- `set_font_color` uses `color` (font color only)
- `set_fill_color` uses `fill_color` (background fill only)
- Accepted formats for both fields:
  - `RRGGBB`
  - `AARRGGBB`
  - `#RRGGBB`
  - `#AARRGGBB`
- Values are normalized internally to uppercase with leading `#`.

Examples:

```json
{
  "tool": "exstruct_patch",
  "xlsx_path": "C:\\data\\book.xlsx",
  "ops": [
    { "op": "set_font_color", "sheet": "Sheet1", "cell": "A1", "color": "1f4e79" },
    { "op": "set_fill_color", "sheet": "Sheet1", "range": "A1:C1", "fill_color": "CC336699" }
  ]
}
```

### Alias and shorthand inputs

- `add_sheet`: `name` is accepted as an alias of `sheet`
- `set_dimensions`:
  - `row` -> `rows`
  - `col` -> `columns`
  - `height` -> `row_height`
  - `width` -> `column_width`
  - `columns` accepts both letters (`"A"`, `"AA"`) and positive indexes (`1`, `2`, ...)
- `draw_grid_border`: `range` shorthand is accepted and normalized to
  `base_cell` + `row_count` + `col_count`
- `set_alignment`:
  - `horizontal` -> `horizontal_align`
  - `vertical` -> `vertical_align`
- `set_fill_color`:
  - `color` -> `fill_color`
- Relative `out_path` for `exstruct_make` is resolved from MCP `--root`.

### Mirror artifact handoff

- `exstruct_patch` / `exstruct_make` input:
  - `mirror_artifact` (default: `false`)
- Output:
  - `mirrored_out_path` (`null` when not mirrored)
- Behavior:
  - Mirroring runs only on success.
  - If `--artifact-bridge-dir` is not set, process still succeeds and warning is returned.
  - If copy fails, process still succeeds and warning is returned.

### Claude Desktop artifact handoff recipe

1. Start MCP server with `--artifact-bridge-dir`.
2. Call `exstruct_patch` or `exstruct_make` with `mirror_artifact=true`.
3. Read `mirrored_out_path` from tool output and pass that path to Claude for follow-up tasks.

Example Claude Desktop MCP args:

```json
{
  "command": "uvx",
  "args": [
    "--from",
    "exstruct[mcp]",
    "exstruct-mcp",
    "--root",
    "C:\\data",
    "--artifact-bridge-dir",
    "C:\\data\\artifacts",
    "--on-conflict",
    "overwrite"
  ]
}
```

Example tool call:

```json
{
  "tool": "exstruct_patch",
  "xlsx_path": "C:\\data\\book.xlsx",
  "mirror_artifact": true,
  "ops": [
    { "op": "set_value", "sheet": "Sheet1", "cell": "A1", "value": "updated" }
  ]
}
```

## Op schema discovery tools

- `exstruct_list_ops`
  - Returns available op names and short descriptions.
- `exstruct_describe_op`
  - Input: `op`
  - Output: `required`, `optional`, `constraints`, `example`, `aliases`

For date/time or elapsed-duration values in JSON patch ops, use `value_type`
with `set_value` / `set_value_if`, or `expected_type` with `set_value_if` /
`set_formula_if`. `date` parses ISO date/time strings and `duration` parses ISO
8601 standalone week or day/time durations; calendar months/years and mixed week
forms are excluded. The default `auto` leaves strings unchanged. `set_value`
and `set_formula` also accept `number_format`, which inverse operations use to
restore the original cell display format. Typed temporal values preserve
same-family custom formats and select a compatible calendar, clock, or elapsed
duration format when needed. The op schemas returned here and by
`exstruct ops describe` list these fields.

Examples:

```json
{ "tool": "exstruct_list_ops" }
```

```json
{ "tool": "exstruct_describe_op", "op": "set_fill_color" }
```

## Mistake catalog (error -> fix)

- Wrong (conflicting alias and canonical field):
  - `{"op":"set_fill_color","sheet":"Sheet1","cell":"A1","color":"#D9E1F2","fill_color":"#FFFFFF"}`
- Correct:
  - `{"op":"set_fill_color","sheet":"Sheet1","cell":"A1","fill_color":"#D9E1F2"}`

- Wrong (conflicting alias and canonical field):
  - `{"op":"set_alignment","sheet":"Sheet1","cell":"A1","horizontal":"center","horizontal_align":"left"}`
- Correct:
  - `{"op":"set_alignment","sheet":"Sheet1","cell":"A1","horizontal_align":"center","vertical_align":"center"}`

- Note:
  - `color` (`set_fill_color`) and `horizontal`/`vertical` (`set_alignment`) are accepted aliases.
  - Canonical fields (`fill_color`, `horizontal_align`, `vertical_align`) are recommended.

### In-place overwrite recipe

To overwrite the original workbook path explicitly:

1. set `out_name` to the same filename as the input workbook
2. set `on_conflict` to `overwrite`
3. keep `out_dir` empty (or set it to the same directory)

Example:

```json
{
  "tool": "exstruct_patch",
  "xlsx_path": "C:\\data\\book.xlsx",
  "out_name": "book.xlsx",
  "on_conflict": "overwrite",
  "ops": [
    { "op": "set_value", "sheet": "Sheet1", "cell": "A1", "value": "updated" }
  ]
}
```

### Runtime info tool

- `exstruct_get_runtime_info` returns:
  - `root`
  - `cwd`
  - `platform`
  - `path_examples` (`relative` and `absolute`)

Example response (shape):

```json
{
  "root": "C:\\data",
  "cwd": "C:\\Users\\agent\\workspace",
  "platform": "win32",
  "path_examples": {
    "relative": "outputs/book.xlsx",
    "absolute": "C:\\data\\outputs\\book.xlsx"
  }
}
```

## AI agent configuration examples

### Using uvx (recommended)

#### Claude Desktop / GitHub Copilot

```json
{
  "mcpServers": {
    "exstruct": {
      "command": "uvx",
      "args": [
        "--from",
        "exstruct[mcp]",
        "exstruct-mcp",
        "--root",
        "C:\\data",
        "--log-file",
        "C:\\logs\\exstruct-mcp.log",
        "--on-conflict",
        "rename"
      ]
    }
  }
}
```

#### Codex

```toml
[mcp_servers.exstruct]
command = "uvx"
args = [
  "--from",
  "exstruct[mcp]",
  "exstruct-mcp",
  "--root",
  "C:\\data",
  "--log-file",
  "C:\\logs\\exstruct-mcp.log",
  "--on-conflict",
  "rename"
]
```

### Using pip install

#### Codex

`~/.codex/config.toml`

```toml
[mcp_servers.exstruct]
command = "exstruct-mcp"
args = ["--root", "C:\\data", "--log-file", "C:\\logs\\exstruct-mcp.log", "--on-conflict", "rename"]
```

#### GitHub Copilot / Claude Desktop / Gemini CLI

Register an MCP server with a command + args in your MCP settings:

```json
{
  "mcpServers": {
    "exstruct": {
      "command": "exstruct-mcp",
      "args": ["--root", "C:\\data"]
    }
  }
}
```

## Operational notes

- Logs go to stderr (and optionally `--log-file`) to avoid contaminating stdio responses.
- On Windows with Excel, standard/verbose can use COM for richer extraction.
  On non-Windows, COM is unavailable and openpyxl-based fallbacks are used.
- For large outputs, use `read_json_chunk` to avoid hitting client limits.
