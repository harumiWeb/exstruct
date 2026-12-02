# macOS LibreOffice Script Provider implementation report

## Scope and source context

- Workspace branch: `harumiWeb/macos-script-provider`.
- Base and fetched `origin/main`: `8e6b2f86e03e90a42a2d4ad8c2c4a694dada0fa5`.
- PR #139 remains open and unchanged. Its author, `kungsamu-ldu`, corrected the initial Python-path-only report with the signed-parent launch constraint and a working Script Provider route. The owner approved the replacement architecture in `issuecomment-5844725138`.
- No changes were made to PR #138 or any remote PR, issue, review, or comment.

## Implementation

- Darwin `LibreOfficeSession` skips external Python discovery, validates the `soffice` runtime, creates an owned isolated profile, and copies the bridge into `user/Scripts/python/`.
- It invokes `soffice` with `vnd.sun.star.script:exstruct_bridge.py$run_in_office?language=Python&location=user`. The in-process bridge uses `uno.getComponentContext()`, reuses the current document load/extract/close helpers, and exchanges versioned request/result JSON in the temporary profile.
- Result/request schema checks, subprocess timeout/error mapping, profile cleanup on setup failure and session exit, absolute Unicode workbook paths, and profile-local IPC are covered by tests. The backend requests chart and draw-page payloads together, giving one process invocation per workbook.
- Windows and Linux continue to use external Python + UNO socket. Public `libreoffice` mode semantics and fallback behavior remain unchanged.
- Updated `README.md` / `README.ja.md` in parity and `dev-docs/specs/excel-extraction.md`. Added proposed ADR-0016 and synchronized ADR index artifacts.

## Verification

- Focused: `uv run --frozen --all-extras --dev pytest tests/core/test_libreoffice_macos_script_provider.py tests/core/test_libreoffice_bridge.py tests/core/test_libreoffice_backend.py -q` — 73 passed.
- Required non-COM suite: `uv run --frozen --all-extras --dev pytest -m "not com and not render" --maxfail=1 --disable-warnings -q` — 1,144 passed, 1 skipped, 12 deselected.
- `uv run --frozen pre-commit run -a` — Ruff, Ruff format, and mypy passed.
- ADR-0016 was checked for required sections, valid status, balanced consequences, evidence, and alignment with ADR-0002; no unresolved structural/design findings. The `index.yaml` parses and contains all 16 ADR entries.
- LibreOffice official SDK/help documentation supports ScriptProvider execution and `vnd.sun.star.script:` URIs: <https://api.libreoffice.org/docs/idl/ref/servicecom_1_1sun_1_1star_1_1script_1_1provider_1_1ScriptProvider.html> and <https://help.libreoffice.org/latest/en-US/text/sbasic/guide/basic_2_python.html>.

## Limits and follow-up

- This is a Windows machine. No macOS host or macOS LibreOffice runtime is available here, and the repository's current LibreOffice CI jobs run Linux and Windows only. Tests exercise routing, schemas, IPC and cleanup with mocks; they do not prove Script Provider launch, signature behavior, or extraction on Darwin.
- A macOS integration run is still needed before claiming the Darwin route was executed on real LibreOffice. PR #139's author's empirical report is attribution/context, not verification of this implementation.
- Independent review is coordinated separately.
