# Typed cell values

Status: implemented for Issue #167.

`cell_value_mode="legacy"` remains the default at every extraction entry point.
`cell_value_mode="typed"` preserves stored strings without numeric conversion or
missing-token filtering, including distinguishable empty strings and whitespace.
Numeric and boolean cells remain numbers and booleans. Actual blanks are absent.
Cells hold stored/cached values, never reconstructed display strings or recalculated
formula results. Existing mode/backend selection is unchanged.

`CellRow.c` holds `str | int | float | bool` values with existing coordinates.
`CellRow.cell_metadata` is an optional map using the same column keys as `c`.
Its entries have `kind` (`text`, `number`, `boolean`, `date_serial`, `iso_date`,
`error`, `formula`), optional `error`, `cache_status` (`missing`), `number_format`,
and `date_system` (`1900` or `1904`). Typed mode itself opts into the minimum
metadata needed to distinguish values. Errors have metadata containing their token
and no `c` value. With `include_cell_formats=True`, error metadata also includes
its number format. OOXML formula cells without a stored cached value have
`kind="formula"`, `cache_status="missing"` and no `c` value. BIFF `.xls` formula
cache absence is not guaranteed: xlrd does not expose sufficient formula-record
evidence to distinguish every uncached formula from a blank cell. Rows containing
only metadata are retained and remain ordered by ascending row index.
An explicitly cached empty text result is a text value, not a missing cache.
Empty text has `kind="text"` metadata so serializers retain the key and empty value.

Numeric date/time/duration storage stays as its raw Excel serial, with
`kind="date_serial"`, `date_system` and its number format for interpretation.
No inverse conversion from an already converted Python datetime is permitted.
OOXML `t="d"` retains its ISO lexical value with `kind="iso_date"`.
Neither contract claims Excel-exact display rendering.

`include_cell_formats=False` is the default. When true it requires typed mode and
adds number-format strings for other stored cells as well, including error
metadata. Date-serial metadata always includes its format and epoch, independent
of this flag.

Values, metadata and links use matching column keys after numeric or alpha
column-name conversion. Metadata follows merged-value filtering and print-area
slicing/coordinate normalization; metadata-only rows are retained in ascending
row order so coordinate and hyperlink lookup stay aligned. JSON, YAML and TOON
preserve typed text, numeric and boolean values and empty text keys through
persisted output. Generic legacy empty-value pruning outside typed cell values
remains unchanged.

OOXML readers retain source type/cache evidence before normalization. The openpyxl
compatibility pipeline obtains typed cell values from a separate raw OOXML
cell/style/merge/link reader, avoiding the irreversible conversion performed by
openpyxl's scalar decoder. This reader does not require the full OOXML rich/table
reader to accept the workbook. Explicit cell styles take precedence over row,
column and default styles, in that order. BIFF uses xlrd raw values, types, date
system and XF format information. Stored values are not taken from live COM/UNO
recalculation.

xlrd does not expose sufficient formula-record evidence to distinguish all
uncached BIFF formulas from blank cells. Such BIFF cells follow the exposed xlrd
cell type and value; extraction does not invent `cache_status` metadata. Missing
formula-cache metadata is guaranteed for OOXML inputs only. BIFF hyperlinks retain
their existing unsupported behavior. A worksheet-only helper without raw storage
evidence rejects decoded Python date/time objects instead of guessing a serial.

## Verification

- `tests/typed_cell_fixture.py` provides a fixed-timestamp OOXML fixture, including
  shared/inline strings, explicit empty text, errors, cached/uncached formulas,
  booleans, dates, merges, links and sparse coordinates.
- `tests/core/test_typed_cell_values.py` checks stored values and persisted
  JSON/YAML/TOON output, date systems and openpyxl compatibility routing.
- `tests/core/test_typed_cell_readers.py` checks inherited row/column styles,
  independence from the full OOXML reader, synthetic xlrd values/formats and a real
  BIFF workbook. Frozen legacy reader expectations remain unchanged.
- `tests/core/test_typed_review_regressions.py` checks sorted metadata-only rows,
  hyperlink alignment, and error-format behavior across the OOXML, openpyxl and
  BIFF readers.
- Model/IO tests cover metadata-only rows, empty text, alpha columns, print-area
  slicing and normalization; `test_typed_pipeline_metadata.py` covers merged-value
  removal. `tests/integration/test_typed_cli_consumer.py` runs the real CLI from a
  separate working directory.
- `tests/io/test_print_area_views.py` covers alpha/numeric column filtering for
  values, links and metadata in print-area and auto-page-break views.
- `tests/mcp/test_sheet_reader.py` and `tests/mcp/test_chunk_reader.py` cover
  metadata-backed A1 cell presence and column filtering across numeric/alpha keys,
  including metadata-only rows and chunk pagination.
- `tests/com/test_typed_cell_runtime.py` checks successful Excel standard/verbose
  extraction and LibreOffice enrichment against saved-file values. These runtime
  checks are sequential; fallback success alone is not accepted as runtime success.
- `benchmark/issue167_typed.py` compares archived legacy source with current
  legacy/typed/typed-with-formats in fresh processes and rejects changed legacy
  output hashes or source changes during a measurement. Local observations and
  limitations belong in `benchmark/issue167-results.md`.

Local runtime and installed-consumer verification is recorded in
[`../testing/typed-cell-values.md`](../testing/typed-cell-values.md).
