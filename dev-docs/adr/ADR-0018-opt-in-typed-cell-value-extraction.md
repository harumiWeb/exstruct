# ADR-0018: Opt-in Typed Cell-Value Extraction

## Status

`proposed`

## Background

The historical cell-reader contract normalizes numeric-looking strings and
filters missing-like text such as `NA` and `NULL`. Consumers working with
identifiers and forms need the stored value and source type to remain visible,
but changing the default would alter existing workbook output and serialized
data. A string cell containing `"00123"` must also remain distinguishable from
a numeric value `123` displayed with a zero-padded format.

Cell values are extracted through direct OOXML, the openpyxl compatibility
reader, and xlrd for BIFF files. Output is also exposed through the Python API,
CLI, and MCP. The policy must keep those entry points aligned and must not make
Excel display rendering or formula recalculation part of cell extraction.

## Decision

- Keep `cell_value_mode="legacy"` as the default and preserve its current
  normalization contract.
- Add `cell_value_mode="typed"` as an explicit opt-in across Python, CLI, and
  MCP extraction entry points. Typed mode retains stored strings, numbers, and
  booleans, including distinguishable empty strings.
- Keep source distinctions that do not fit in `CellRow.c` in sparse
  `cell_metadata`: Excel errors carry their error token without a `c` value,
  and OOXML formulas without a stored result carry `cache_status="missing"`
  without a `c` value. Rows containing only metadata remain present and are
  ordered by ascending row index. Do not claim formula-cache absence for BIFF
  `.xls` when xlrd does not expose enough source evidence to make that distinction.
- Preserve numeric date/time/duration cells as raw Excel serials and include
  their number format and 1900/1904 date system. Preserve OOXML ISO-date values
  as stored strings tagged with `kind="iso_date"`. Do not generate display
  strings or recalculate formulas.
- Keep number-format metadata for other cells behind
  `include_cell_formats=True`, which requires typed mode. Date-serial metadata
  always includes the format and date system needed to interpret the serial;
  error metadata also includes its number format when the option is enabled.
- Keep persisted metadata aligned with cell coordinates in downstream MCP reads.
  Numeric and alpha column filters apply to values, links and metadata together;
  A1 cell/range readers treat metadata as cell presence but do not infer formula
  text from it. Preserve legacy empty-row behavior after chunk filtering.
- Require a typed-capable MCP server for the typed extraction contract. Older
  servers may ignore unknown option fields, so consumers must re-extract the
  original workbook with a typed-capable server after using an older server.
- Keep extraction mode selection, backend priorities, and fallback behavior
  unchanged. The COM and LibreOffice enriched modes continue to use saved-file
  cell readers.

## Consequences

- Consumers can distinguish stored identifiers, literal missing-like text,
  true blanks, explicit empty text, Excel errors, and missing formula caches.
- Existing consumers retain the historical output unless they request typed
  mode.
- Typed output carries extra metadata and can be larger. Consumers interpreting
  date serials need to use the accompanying number format and date system;
  ExStruct does not claim to reproduce Excel's rendered display.
- Direct OOXML and openpyxl compatibility readers can use OOXML storage
  evidence, while BIFF support is bounded by the values and format evidence
  available through xlrd. Formula cache absence must not be inferred from a
  missing BIFF value unless the source format exposes that distinction.
- MCP chunk and A1 readers preserve typed metadata when slicing persisted JSON.
  Older MCP servers may silently ignore the typed option; output produced by
  those servers does not satisfy typed guarantees and must be regenerated from
  the original workbook with a compatible server.
- Empty-string preservation is specific to typed cell values; the existing
  generic empty-value pruning policy remains in effect elsewhere.

## Rationale

- Tests:
  - `tests/core/test_typed_cell_values.py` covers legacy parity, OOXML typed
    values, openpyxl fallback, JSON/YAML/TOON persistence, and date systems.
  - `tests/core/test_typed_cell_readers.py` covers stored OOXML source kinds,
    inherited cell formats, BIFF value/error/date/epoch handling, and the
    existing `.xls` sample.
  - `tests/core/test_typed_review_regressions.py` covers metadata-only row
    ordering, error number formats, and reader format-option behavior.
  - `tests/core/test_typed_pipeline_metadata.py` covers metadata coordinate
    filtering.
  - `tests/core/test_cells_reader_parity.py` locks legacy reader behavior.
  - `tests/engine/test_engine_alpha_col.py`, `tests/cli/test_cli.py`, and
    `tests/mcp/test_extract_runner_utils.py` cover option forwarding.
  - `tests/mcp/test_sheet_reader.py` covers metadata-backed A1 cell presence;
    `tests/mcp/test_chunk_reader.py` covers numeric/alpha column filtering of
    values, links and metadata, including metadata-only rows across pages.
- Code:
  - `src/exstruct/core/typed_cells.py`
  - `src/exstruct/core/ooxml_session.py`
  - `src/exstruct/core/cells.py`
  - `src/exstruct/core/backends/openpyxl_backend.py`
  - `src/exstruct/core/pipeline.py`
  - `src/exstruct/models/__init__.py`
  - `src/exstruct/io/__init__.py`
  - `src/exstruct/mcp/sheet_reader.py`
  - `src/exstruct/mcp/chunk_reader.py`
- Related specs:
  - `dev-docs/specs/typed-cell-values.md`
  - `dev-docs/specs/data-model.md`
  - `dev-docs/specs/excel-extraction.md`
  - `dev-docs/specs/ooxml-core-extraction.md`
  - `docs/api.md`
  - `docs/cli.md`
  - `docs/mcp.md`

## Supersedes

- None

## Superseded by

- None
