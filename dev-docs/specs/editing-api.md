# Editing API Specification

This document defines the Phase 1 public editing contract exposed from
`exstruct.edit`.

Phase 2 adds a CLI wrapper around this contract; the CLI-specific surface is
documented separately in `dev-docs/specs/editing-cli.md`.

## Public import path

- Primary public package: `exstruct.edit`
- Primary functions:
  - `patch_workbook(request: PatchRequest) -> PatchResult`
  - `make_workbook(request: MakeRequest) -> PatchResult`
- Primary public models:
  - `PatchOp`
  - `PatchRequest`
  - `MakeRequest`
  - `PatchResult`
  - `PatchDiffItem`
  - `PatchErrorDetail`
  - `FormulaIssue`

## Phase 1 guarantees

- Python callers can edit workbooks through `exstruct.edit` without providing
  MCP-specific `PathPolicy` restrictions.
- The patch operation vocabulary, field names, defaults, warnings, and error
  payload shapes remain aligned with the existing MCP patch contract.
- `exstruct.edit` exposes the same operation normalization and schema metadata
  used by MCP:
  - `coerce_patch_ops`
  - `resolve_top_level_sheet_for_payload`
  - `list_patch_op_schemas`
  - `get_patch_op_schema`
- Existing MCP compatibility imports remain valid:
  - `exstruct.mcp.patch_runner`
  - `exstruct.mcp.patch.normalize`
  - `exstruct.mcp.patch.specs`
  - `exstruct.mcp.op_schema`

## Temporal scalar values

- Patch cell snapshots and scalar values support strings, numbers, null, and
  Python `datetime`, `date`, `time`, and `timedelta` values.
- `set_value` and `set_value_if` support explicit `value_type` hints `auto`,
  `date`, and `duration`; conditional operations support `expected_type` hints
  with the same values. `auto` preserves strings without date coercion.
- The `duration` hint accepts standalone ISO week durations or ISO day/time
  durations. Calendar months, calendar years, and mixed week forms are not
  accepted.
- `set_value` and `set_formula` accept optional `number_format`. Generated
  inverse operations carry the original format, including `General`, so JSON
  Undo restores the display format for every scalar/formula before-value.
- Typed temporal writes preserve custom formats within the same calendar,
  clock, or elapsed-duration family and select a compatible default when the
  current format belongs to another family.
- Unsupported non-default hints are rejected during operation validation.

## Canonical usage documentation obligations

- Public docs may describe `exstruct.edit`, but should frame it as an advanced
  or shared-contract surface rather than the default recommendation for Python
  workbook editing.
- Public docs should state that ordinary imperative Python editing is usually
  better served by `openpyxl` / `xlwings`.
- Public docs should direct shell / agent operational flows to the editing CLI
  and reserve MCP for host-owned policy concerns.

## Host-only responsibilities

The following behaviors are not part of the Python editing API contract and
remain owned by MCP / agent hosts:

- `PathPolicy` root restrictions and deny-glob enforcement
- MCP tool input/output models and transport mapping
- artifact mirroring for MCP hosts
- server-level defaults such as `--on-conflict`
- thread offloading, timeouts, and confirmation flows

## Current implementation boundary

- `exstruct.edit` is now both the canonical public import path and the
  canonical editing core implementation boundary.
- `src/exstruct/edit/**` does not import `exstruct.mcp.*`; MCP depends downward
  on the edit core, not the other way around.
- Canonical edit-core modules:
  - `exstruct.edit.models`
  - `exstruct.edit.internal`
  - `exstruct.edit.runtime`
  - `exstruct.edit.engine.*`
  - `exstruct.edit.service`
- `exstruct.mcp.patch_runner` and `exstruct.mcp.patch.*` remain compatibility
  and host-integration facades around that edit core.
- `PathPolicy` path canonicalization is resolved in the MCP integration layer
  before requests are handed to `exstruct.edit.service`.
- Contract metadata moved to `exstruct.edit`:
  - patch op types
  - chart type metadata
  - patch op alias/spec metadata
  - public op schema discovery

## Explicit non-goals for Phase 1

- No top-level `from exstruct import patch_workbook` export
- No new CLI subcommands
- No op renaming (`set_value` remains the public op name)
- No change to backend selection or fallback policy
- No change to `PatchResult` shape
