# ADR-0016: Use LibreOffice Script Provider on macOS

## Status

`proposed`

## Background

LibreOffice's signed macOS distribution constrains how its bundled Python may
be launched. PR #139's corrected investigation reports that invoking the
bundled interpreter directly is rejected, while running a Python Script
Provider inside `soffice` works. The project owner approved this as the macOS
runtime direction. Windows and Linux already use an external Python bridge and
UNO socket, and that path remains appropriate on those platforms.

## Decision

- On macOS, launch `soffice` and execute ExStruct's bridge through the Python
  Script Provider in a per-session isolated LibreOffice profile.
- Exchange extraction requests and results through validated JSON files in that
  owned temporary profile. Load and close each workbook within one `soffice`
  process invocation.
- Keep the existing external-Python + UNO socket strategy on Windows and Linux.
- Preserve the public `libreoffice` mode and its existing best-effort fallback
  contract. Do not bypass or weaken LibreOffice's signing or launch constraints.

## Consequences

- The macOS route does not need to execute the constrained bundled Python from
  ExStruct. It reuses the existing document loading and extraction helpers.
- Temporary profile ownership scopes bridge files, IPC data, and LibreOffice
  configuration; session cleanup removes that profile after success or failure.
- Each workbook incurs a separate `soffice` startup. This is accepted for the
  initial implementation; reliable process reuse can be evaluated later.
- Cross-platform mock tests can verify routing and IPC contracts, but macOS
  LibreOffice behavior still requires a macOS runtime for integration evidence.

## Rationale

- Tests: `tests/core/test_libreoffice_macos_script_provider.py`,
  `tests/core/test_libreoffice_bridge.py`.
- Code: `src/exstruct/core/libreoffice.py`,
  `src/exstruct/core/_libreoffice_bridge.py`,
  `src/exstruct/core/backends/libreoffice_backend.py`.
- Related specs: `dev-docs/specs/excel-extraction.md`,
  `dev-docs/adr/ADR-0002-rich-backend-fallback-policy.md`.
- Related context: PR #139 owner decision in comment `issuecomment-5844725138`.
- Classification: `required`; primary domain: `backend`; other domains:
  `extraction`, `compatibility`, `fallback`.

## Supersedes

- None

## Superseded by

- None
