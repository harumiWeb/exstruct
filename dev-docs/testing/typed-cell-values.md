# Issue #167 local verification

The typed-value contract is specified in
[`../specs/typed-cell-values.md`](../specs/typed-cell-values.md), with rationale in
ADR-0018. These are local Windows observations, not remote CI results.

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
