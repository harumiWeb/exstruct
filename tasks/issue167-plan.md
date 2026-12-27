# Issue #167 implementation

- [x] Specify typed cell values, sparse metadata and output preservation.
- [x] Implement source-aware OOXML/openpyxl/BIFF readers without changing legacy defaults.
- [x] Propagate options across Python, engine, CLI and MCP.
- [x] Preserve metadata through row transformations and all serializers.
- [x] Verify deterministic fixtures, backend parity, installed consumers and legacy tests.
- [x] Measure performance and serialized size against the unchanged baseline.
- [x] Update user documentation, ADR and derived indexes; perform independent review.

Permanent guarantees belong in `dev-docs/specs/typed-cell-values.md`; policy rationale belongs in a new ADR. Excel-dependent checks and benchmarks run sequentially.
