# PR #138 Date Cell Patching Follow-up

## Findings

- PR #138 is open at `714d774a40b27301fe4af73b29246da6fdeba860`, based on `92bc12044984ee10ef4752460a6a3df8fa832b37`; current `origin/main` is `8e6b2f86e03e90a42a2d4ad8c2c4a694dada0fa5`.
- The PR's scalar typing, date hint, inverse operation, and five-file regression work are not present on current main. The PR has one original commit, so it can be retained as a parent when rebased/cherry-picked onto current main.
- Current main still models patch cell values as `str | int | float | None`; the date-cell snapshot crash and text-corrupting undo remain reproducible by code inspection.
- The owner requested duration-safe inverse JSON round trips, rejection of non-default `value_type` outside supported operations, and explicit conditional `expected_type` parsing for `set_value_if` and `set_formula_if`. The CodeRabbit findings on the first two points remain valid.
- Temporal JSON values use Pydantic's ISO serialization; `timedelta` is emitted as an ISO 8601 duration such as `P1DT2H`. The `auto` behavior must remain non-coercing for ISO-looking strings.
- The task's scope excludes typed `set_range_values` matrix design, PR/fork mutation, GitHub comments or reviews, merge/close, and release/version operations.

## Implementation plan

1. Start a local branch at current `origin/main` and preserve the original PR commit in its history; integrate it with current edit-core models and confirm no mainline equivalent exists.
2. Extend shared scalar coercion with explicit `date` and `duration` hints, use `duration` for timedelta inverse operations, and validate `value_type` on both edit-core PatchOp models.
3. Add `expected_type` for conditional value/formula ops, normalize the expected value before comparison, and align the mini schema and CLI/MCP-discovered model schema.
4. Add regression tests for date/datetime/time/timedelta paths, JSON inverse round trips, conditional match/mismatch/null behavior, formatting, dry-run/undo, and invalid hints.
5. Run focused tests, type/lint checks, and repository-required checks; record exact results and unverified runtime surfaces in the final report.

## Validation record

- Initial validation: PR #138 checks report 11 passed and 0 failed as observed during this follow-up; this is historical PR CI, not validation of the new local branch.
- ADR review: ADR required by the public-contract criteria; ADR-0017 was added as proposed, linted with all required sections/evidence/trade-offs, reviewed for policy overlap and implementation alignment, and the index artifacts were synchronized. No outstanding structural or design findings remain; residual limitation is no COM runtime execution.
- Local verification: focused datetime tests 40 passed; edit/CLI/MCP regression selection 459 passed; strict unit suite 1178 passed, 1 skipped, 12 deselected, 84.90% coverage; full ruff and strict mypy passed; `git diff --check` passed (Git emitted only a line-ending normalization warning).
- Documentation build: `mkdocs build` succeeded with a pre-existing warning that `docs/generated/models.md` is absent from the nav; `mkdocs build --strict` therefore fails on that warning. The missing file is a generated artifact not changed by this work.
- Runtime boundary: Excel COM and render-marked tests were not run; the 12 deselected tests are outside this unit command. PR #138 remote checks are historical and separate from local results.
