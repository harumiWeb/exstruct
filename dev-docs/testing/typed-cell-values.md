# Issue #167 local verification

The typed-value contract is specified in
[`../specs/typed-cell-values.md`](../specs/typed-cell-values.md), with rationale in
ADR-0018. These are local Windows observations, not remote CI results.
Implementation-stage results are retained below; current PR #168 review-follow-up
validation is recorded at the end of this document.

## Automated checks

The locked Python 3.11.13 environment was used with all optional extras:

```powershell
rtk uv run --frozen --all-extras --dev pytest -m "not com and not render" -q --cov=exstruct --cov-report=xml --cov-fail-under=80
rtk uv run --frozen --all-extras --dev pytest tests/core/test_typed_cell_readers.py tests/core/test_typed_formula_cache.py -q
rtk uv run --frozen --all-extras --dev ruff check --no-fix src tests scripts/gen_json_schema.py
rtk uv run --frozen --all-extras --dev mypy src/exstruct --strict
rtk uv run --frozen --all-extras --dev mkdocs build --strict
```

- Broad non-COM suite: **1301 passed, 2 skipped**, coverage **84.32%**.
- Subsequently added reader regressions: **4 passed**.
- Subsequently added formula-cache result-type regressions: **12 passed**.
- Ruff, strict mypy (91 source files), and strict documentation build passed.
- After removing unused typed branches from the legacy XML loop and retaining
  the original dictionary fast path for legacy serialization, **108 related
  reader/model/IO tests passed**; strict mypy and Ruff also passed again.
- PR preparation applied Ruff formatting through the repository's pre-commit
  hooks and verified identical Python source ASTs before/after formatting.
  All pre-commit hooks passed, followed by **114 related tests** on the formatted
  source (reader/model/IO, benchmark runner and real CLI consumer checks).
- Legacy reader frozen expectations were not changed. Initially detected default
  `model_dump()` differences were fixed by omitting absent `cell_metadata`, while
  retaining the historical `links=None` representation.

## Runtime checks

`tests/com/test_typed_cell_runtime.py` was executed sequentially:

- Excel `standard` and `verbose`: **2 passed**. Tests require actual COM success,
  not merely a fallback result, and compare typed saved-file cells and links with
  equivalent options in `light` mode.
- LibreOffice: **1 passed**, with `RUN_LIBREOFFICE_SMOKE=1` and
  `FORCE_LIBREOFFICE_SMOKE=1`. The test rejects runtime fallback and checks saved
  cell values against `light` mode.

Excel runs emitted Windows COM RPC diagnostics (`0x800706be`) during application
teardown. The process returned success and both COM-success/value assertions
passed. These diagnostics are recorded separately; this is not a claim of an
error-free Excel lifecycle. No runtime tests or measurements ran concurrently
with another Excel owner.

BIFF evidence includes the existing real `tests/assets/sample.xls` and synthetic
xlrd cell/type/format/date-system tests. It does not establish that xlrd can
recover uncached-formula identity; that limitation remains documented in the
contract. macOS/Linux runtime combinations were not executed locally.

## Installed consumer

A wheel built from this worktree was installed into a separate virtual
environment with YAML/TOON extras. A consumer outside the repository import path
verified that `exstruct.__file__` resolved to that environment's `site-packages`.
Both `extract` and `extract_workbook`, plus the actual CLI in separate processes,
produced JSON/YAML/TOON files that were decoded and checked for exact text, numeric
types, booleans, empty text, errors and cache metadata. The normal typed light
path did not import openpyxl, xlwings, pandas or SciPy.

## Performance and review

Performance and serialized-size observations, source hashes, commands and
limitations are recorded in
[`../../benchmark/issue167-results.md`](../../benchmark/issue167-results.md).
The runner rejects legacy output changes and changes to source during a run.
Independent implementation review found no remaining confirmed bugs after
remediation. ADR lint had no findings and ADR design review returned `ready`;
ADR-0018 remains `proposed`.

## PR #168 review follow-up coverage

The review regressions add focused coverage for the output details that typed
metadata exposes downstream:

- `tests/core/test_typed_review_regressions.py` checks metadata-only row order,
  hyperlink alignment, and number formats on error metadata when formats are
  requested.
- `tests/io/test_print_area_views.py` checks numeric and alpha column keys across
  print-area and auto-page-break slicing for values, links, and metadata.
- `tests/mcp/test_sheet_reader.py` checks that error and `cache_status="missing"`
  metadata makes A1 cells present, including with `include_empty=false`; formula
  text is not reconstructed from metadata.
- `tests/mcp/test_chunk_reader.py` checks that numeric and alpha column filters
  scope values, links, and metadata together, and retain metadata-only rows when
  they contain a selected column.

The typed formula-cache guarantee remains OOXML-only because xlrd does not expose
enough BIFF formula-record evidence for every `.xls` cell. Typed extraction also
requires a typed-capable MCP server; after an older server ignores the option,
the original workbook must be extracted again with a compatible server. This
section records regression coverage, not execution outcomes.

## Current PR #168 review-follow-up validation

The latest local Windows validation after the review fixes reported:

- Broad non-COM suite: **1328 passed, 2 skipped, 38 deselected**, coverage
  **84.36%**.
- Pre-commit checks across all files: Ruff, formatting, and strict mypy passed.
- `mkdocs build --strict` passed.
- The typed format-provenance verifier checked **91 source files**.

At the time of this local validation, the review corrections had not yet been
pushed. Remote checks on the earlier PR head are not validation evidence for
this worktree.

## Unicode metadata-key follow-up

The next external review identified an additional malformed-input case after
`662f2f4`: a non-ASCII alphabetic metadata column key could raise while reading
otherwise valid A1 cells. A public-reader regression reproduced this failure
before the fix. Column-label parsing now rejects non-ASCII labels before case
conversion while preserving the existing numeric-key branch. Regression cases
include accented and fullwidth letters and `ß`, whose uppercase form must not
be mistaken for a genuine `SS` column.

The complete MCP test selection passed **376 tests** after this change; scoped
Ruff/format checks and strict mypy (91 source files) also passed. Independent
bounded review found no additional issue in the guard or its public-reader
regression. These are local results; merge eligibility is assessed from the
published head's remote checks and reviews.
