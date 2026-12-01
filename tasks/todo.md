# macOS LibreOffice Script Provider implementation

## Plan

1. Confirm PR #139's corrected proposal, owner-approved architecture, clean checkout, current `origin/main`, existing LibreOffice session/bridge contracts, extraction fallback specification, and CI/runtime coverage.
2. Add an independent Darwin strategy that launches `soffice`, uses an isolated temporary profile with a copied Python Script Provider bridge, passes validated request/result JSON files, and performs one process invocation per workbook while preserving the existing external-Python UNO socket strategy elsewhere.
3. Add focused tests for Darwin routing, request/result validation, cleanup and timeout/failure handling, plus regression coverage for the existing strategy. Update internal specification and user-facing documentation only if needed, keeping English/Japanese parity.
4. Run focused tests, lint/type checks and the repository-required non-COM suite; inspect the final diff and commit the verified work locally. Report that actual macOS execution remains unverified if no Mac runner is available.

## Decisions and evidence

- PR #139's original Python discovery change is not the intended fix; its correction identifies a signed-parent launch constraint and demonstrates that the supported route is LibreOffice's in-process Python Script Provider.
- Owner comment `issuecomment-5844725138` approves an independent macOS strategy, isolated `user/Scripts/python` profile, `vnd.sun.star.script:` URL, `uno.getComponentContext()`, reuse of existing extraction helpers, explicit file IPC, and one soffice process per workbook. Windows/Linux keep the existing external-Python + UNO socket strategy.
- Current checkout was clean at `8e6b2f86e03e90a42a2d4ad8c2c4a694dada0fa5`, equal to fetched `origin/main`.
- Official LibreOffice SDK/help references document ScriptProvider and `vnd.sun.star.script:` invocation. This Windows workspace has Linux and Windows LibreOffice smoke jobs but no macOS runner.
- ADR classification: `required` for the new platform-specific runtime strategy. Evidence triad: `dev-docs/specs/excel-extraction.md`; `LibreOfficeSession` and `_libreoffice_bridge.py`; tests in `test_libreoffice_macos_script_provider.py`. A proposed ADR-0016 records the rationale without changing the public extraction contract or ADR-0002 fallback policy.
