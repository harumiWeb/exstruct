# PR #164 Codacy and CodeRabbit follow-up

## Scope and reviewed refs

- PR: https://github.com/harumiWeb/exstruct/pull/164
- Branch: `harumiWeb/macos-script-provider`
- Base: `fc2ca022a6a36fbef7309f1022efa070c74586ff` (current `origin/main`, including merged PR #163)
- Starting PR/local head: `e9683c3bfc99ab7ce9122323283556ba3137d8ae`
- Implementation commit: `2a10e68dd575771eec42486a7d948347e88315df`
- Original independent review reports are unchanged.

## Findings and changes

### Script Provider `__file__`

CodeRabbit thread `discussion_r4769783039` was valid. LibreOffice's official `pythonscript.py` source for 25.2.0.3 and current upstream shows that the provider converts a `file:` URL to a system path for compilation, then assigns the original URL to module `__file__`; the official UNO module exposes `fileUrlToSystemPath()` (also in 26.8.0.3). See [LibreOffice 25.2.0.3 Script Provider](https://github.com/LibreOffice/core/blob/libreoffice-25.2.0.3/scripting/source/pyprov/pythonscript.py), [current upstream Script Provider](https://github.com/LibreOffice/core/blob/master/scripting/source/pyprov/pythonscript.py), and [UNO API wrapper at 26.8.0.3](https://github.com/LibreOffice/core/blob/libreoffice-26.8.0.3/pyuno/source/module/uno.py).

The bridge now converts only `file:` URLs with `uno.fileUrlToSystemPath()` before deriving the temporary profile path. Native filesystem `__file__` values keep the previous path handling. The regression fixture creates a profile path with a space and Japanese characters, supplies its encoded `Path.as_uri()` value, asserts the exact URL is delegated to the UNO conversion method, and verifies the request file is read from the resolved profile. The existing native-path regression remains.

### Platform-specific backend test

CodeRabbit thread `discussion_r4769783051` was valid: `test_libreoffice_backend_avoids_probe_only_startup` asserted two per-consumer sessions but was implicitly platform dependent. It now explicitly runs as Linux; the Darwin-specific backend regression separately asserts one session factory entry and one combined payload call.

### Codacy subprocess warning

Check `143472988739` annotated `subprocess.run` in `src/exstruct/core/libreoffice.py`. The called executable is the locally configured/discovered LibreOffice runtime; `LibreOfficeSession.__enter__` verifies it by running the fixed `--version` probe before extraction. The process receives an argument list, explicit `shell=False`, fixed switches and Script Provider URL, and a temporary profile URI. The workbook path is written only to profile-local request JSON and is asserted absent from argv in the regression test. The executable path also goes through the existing normalized runtime-path helper.

The line-local `# nosec B603` is justified by that verified boundary and matches the existing documented treatment on adjacent trusted subprocess helpers. No analyzer threshold, CI protection, or Codacy setting was changed. The original Codacy check was `ACTION_REQUIRED`; the new check must be read back from the pushed head. If Codacy still reports the issue, request manual disposition in the Codacy issue page linked from the check; no service-side disposition has been applied here.

## Local verification

- Focused: `rtk uv run --frozen --all-extras --dev pytest tests/core/test_libreoffice_bridge.py tests/core/test_libreoffice_backend.py tests/core/test_libreoffice_macos_script_provider.py -q` — 74 passed.
- Required non-COM/non-render suite: `rtk uv run --frozen --all-extras --dev pytest -m "not com and not render" -q --cov=exstruct --cov-report=xml --cov-fail-under=80` — 1268 passed, 1 skipped, 36 deselected; coverage 85.10%, above the 80% requirement. Four existing openpyxl DrawingML warnings were emitted.
- Strict types: `rtk uv run --frozen mypy src/exstruct --strict` — 90 files passed.
- Ruff on touched Python files — passed; repository pre-commit task — Ruff, format, and mypy passed.
- `rtk git diff --check` — passed.

## Remaining evidence and actions

- All Darwin runtime tests are mocked. This Windows environment has no Mac host and the repository's current LibreOffice smoke workflows cover Linux and Windows only; actual macOS Script Provider execution remains unverified.
- No PR description or version metadata was changed.
- The implementation was pushed normally to PR #164 at `81f11c2015fcadce52b896915d4768e0c77a2442`; it remained OPEN and MERGEABLE against `fc2ca022a6a36fbef7309f1022efa070c74586ff`. Codacy Static Code Analysis and CodeQL passed; lint, both base-install jobs, Ubuntu 3.11 tests, and Linux LibreOffice smoke passed. Ubuntu 3.12 tests, both Windows test jobs, Windows LibreOffice smoke, Analyze (python), and CodeRabbit review were still in progress at read-back.
- Replied with source and test evidence to `discussion_r4769783039` and `discussion_r4769783051`, then confirmed both review threads resolved. A report-only commit below updates this record and will cause another PR-head check run; use the final head from the worker completion message for subsequent watch setup. Do not merge PR #164 or close PR #139 in this follow-up; coordinator owns the final merge decision after checking the final PR state.
