# macOS Script Provider successor PR follow-up

## Integration and publication plan

1. Preserve the reviewed implementation commit `e98e9fea9937e63dc20d76cfff08582f50952770` and fetch current `origin/main` (`fc2ca022a6a36fbef7309f1022efa070c74586ff`). Merge `origin/main` into this task branch with a merge commit; resolve shared documentation, ADR index, and task-note conflicts by retaining both the macOS and typed-date work. Keep ADR-0016 and ADR-0017 and all latest PR #163 changes, including COM, formatting, and inverse fixes.
2. Re-read the independent Pass 1 report and inspect the complete post-merge diff against both parents. Preserve the original contributor's investigation credit. Do not add design scope and do not claim a macOS runtime pass.
3. Run focused tests, full required suites, repository lint/type/pre-commit checks and documentation checks appropriate to current `main`; distinguish skipped render/COM RPC and existing MkDocs warnings from completed checks.
4. Confirm there is no existing open Script Provider successor PR, push this branch to `harumiWeb/exstruct`, and open a `main` PR with a UTF-8 body validated and read back using `github-pr-description` workflow.
5. Watch GitHub checks and review threads. If all required checks are green, no unresolved valid review requests remain, and the PR head is unchanged, merge using the repository's allowed history-preserving method. Verify merge and `main` inclusion, then close PR #139 as superseded with a short comment pointing to the successor and crediting the original investigation. Close no unrelated issues.

## Starting state

- Task branch HEAD and reviewed implementation commit: `e98e9fea9937e63dc20d76cfff08582f50952770`; initial base: `8e6b2f86e03e90a42a2d4ad8c2c4a694dada0fa5`.
- Current fetched `origin/main`: `fc2ca022a6a36fbef7309f1022efa070c74586ff`, PR #163 merge commit.
- PR #163 is merged; PR #139 remains open and is the only open PR. There are no open issues.
- Independent Pass 1 report: `C:/Users/HARUMI/.orca/bots/new-bot/reports/exstruct-macos-final-review-pass1.md`. It found no blocking or valid in-scope issue on the reviewed frozen target; it leaves actual macOS Script Provider execution unverified.
- No remote branch, PR, issue, review, comment, or merge state has been changed in this task so far.

## Integrated review and verification

- The independent Pass 1 review targets the frozen implementation commit `e98e9fea9937e63dc20d76cfff08582f50952770` from base `8e6b2f86e03e90a42a2d4ad8c2c4a694dada0fa5`. It reports no blocking or valid in-scope findings. It explicitly leaves real macOS Script Provider launch/extraction and process lifetime unverified.
- Merged current `origin/main` at `fc2ca022a6a36fbef7309f1022efa070c74586ff`, which includes PR #163 merge `fc2ca022a6a36fbef7309f1022efa070c74586ff`. Conflicts in ADR README/index and `tasks/todo.md` were resolved with both ADR-0016 and ADR-0017 and both workstreams' notes retained. PR #163's code/docs/tests remain part of `main`; this PR's diff against current `main` remains the macOS Script Provider work.
- Focused Mac/provider and typed-date unit tests: **268 passed**.
- COM temporal integration tests: **24 passed**. During Excel COM RPC, Windows emitted repeated fatal diagnostics `0x800706be` and `0x800706ba`; they did not fail the pytest process, but are reported separately from the passing assertion count.
- Required non-COM/non-render suite with coverage: **1,267 passed, 1 skipped, 36 deselected**, 85.10% coverage; four existing openpyxl DrawingML warnings.
- `ruff check .`: passed with the configured removed-rule notices. `mypy src/exstruct --strict`: passed for 90 files. `task precommit-run`: Ruff, formatter and mypy passed.
- `mkdocs build`: succeeded with the existing missing navigation reference warning for `generated/models.md` and the Material for MkDocs upstream notice. `mkdocs build --strict`: exited 1 because of that one navigation warning.
- Render tests were deselected by the required non-render suite and were not run separately. No macOS machine/runner was available; all Darwin tests remain mocked and do not claim a macOS execution pass.

## PR publication record

To be completed with the successor PR URL/number, pushed branch head, GitHub checks/review state, merge commit, and PR #139 superseded/closed read-back after those remote actions complete.
