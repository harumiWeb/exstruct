# ADR-0017: Typed Date and Duration Patch Values

## Status

`proposed`

## Background

Openpyxl returns `datetime`, `date`, `time`, and `timedelta` values for typed
Excel cells. The patch pipeline snapshots those values before writing, and its
inverse operations cross JSON serialization when callers save an undo script.
JSON represents these temporal scalars as strings, so replaying them without
explicit interpretation silently changes typed cells into text. Conditional
patches have the same ambiguity: a JSON expectation is a string even when the
current cell contains a temporal scalar.

Automatically parsing ISO-looking strings would change the existing meaning of
ordinary text values. The editing API, CLI, and MCP also share operation
contracts and schema discovery, so the choice needs to remain consistent across
those entry points.

## Decision

- Support `str`, numeric, null, `datetime`, `date`, `time`, and `timedelta`
  scalar values in patch snapshots and Python patch operations.
- Add `value_type` values `auto`, `date`, and `duration` for `set_value` and
  `set_value_if`. `auto` is the default and leaves strings unchanged; `date`
  parses an ISO date/time string, and `duration` parses the fixed-length ISO
  8601 subset: standalone week durations (for example, `P1W`) or day/time
  durations (for example, `P2DT3H4M5S`). Calendar months, calendar years, and
  week components mixed with day/time components are excluded.
- Add `expected_type` values `auto`, `date`, and `duration` for `set_value_if`
  and `set_formula_if`, so JSON expectations can be parsed before comparison.
  `auto` is the default and leaves strings unchanged.
- Generate inverse operations with the original cell `number_format` for every
  before-value, including numbers, text, formulas, and empty cells. Use the
  matching explicit type hint for temporal before-values so JSON round trips
  restore both the scalar type and display format.
- Allow `number_format` only on `set_value` and `set_formula` so JSON inverse
  operations can restore the original format. When a typed temporal write
  changes format family, choose a compatible default; preserve custom formats
  within the same calendar, clock, or elapsed-duration family.
- Reject non-default hints on operations that do not support them. Keep the
  edit-core models, engine-facing models, mini schemas, CLI, and MCP contracts
  aligned.
- Do not define typed JSON matrix semantics for `set_range_values` here.

## Consequences

- Date, time, and elapsed-duration cells can be snapshotted and restored
  without silently turning into text after JSON undo serialization.
- Typed temporal writes display in a compatible format family, and JSON Undo
  restores the original format for temporal and non-temporal before-values.
- Callers can write typed temporal scalars and conditionally compare typed cell
  values through CLI/MCP JSON while existing ISO-looking text stays text by
  default.
- Callers must opt into parsing JSON temporal strings, and the two model
  definitions plus operation metadata must stay synchronized.
- Duration hint strings follow the documented fixed-length subset; Excel
  elapsed durations are stored as day serials, and `number_format` can be
  replayed through scalar/formula cell operations.
- Typed date/duration values in `set_range_values` remain outside this contract
  until their matrix representation is designed separately.

## Rationale

- Tests:
  - `tests/edit/test_datetime_cells.py`
- Code:
  - `src/exstruct/edit/types.py`
  - `src/exstruct/edit/internal.py`
  - `src/exstruct/edit/models.py`
  - `src/exstruct/edit/op_schema.py`
- Related specs:
  - `dev-docs/specs/editing-api.md`
  - `dev-docs/specs/editing-cli.md`
  - `docs/api.md`
  - `docs/cli.md`
  - `docs/mcp.md`

## Supersedes

- None

## Superseded by

- None
