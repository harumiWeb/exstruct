"""Tests for the macOS in-process LibreOffice Script Provider route."""

from __future__ import annotations

from contextlib import nullcontext
import json
from pathlib import Path

import pytest

from exstruct.core import libreoffice
from exstruct.core.backends.libreoffice_backend import LibreOfficeRichBackend


def _session(path: Path) -> libreoffice.LibreOfficeSession:
    return libreoffice.LibreOfficeSession(
        libreoffice.LibreOfficeSessionConfig(
            soffice_path=path,
            startup_timeout_sec=1,
            exec_timeout_sec=2,
            profile_root=None,
        )
    )


def test_macos_provider_uses_one_invocation_and_profile_local_file_ipc(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    monkeypatch.setattr(libreoffice.sys, "platform", "darwin")
    monkeypatch.setattr(libreoffice, "_probe_soffice_runtime", lambda **_kwargs: None)
    soffice = tmp_path / "LibreOffice app" / "soffice"
    soffice.parent.mkdir()
    soffice.touch()
    workbook = tmp_path / "入力 workbook.xlsx"
    workbook.touch()
    calls: list[list[str]] = []
    run_kwargs: list[dict[str, object]] = []

    def _fake_run(command: list[str], **kwargs: object) -> object:
        calls.append(command)
        run_kwargs.append(kwargs)
        assert str(workbook.resolve()) not in command
        cwd = Path(str(kwargs["cwd"]))
        request = json.loads((cwd / "exstruct-request.json").read_text("utf-8"))
        assert request == {
            "version": 1,
            "file": str(workbook.resolve()),
            "kinds": ["draw-page", "charts"],
        }
        assert (cwd / "user" / "Scripts" / "python" / "exstruct_bridge.py").is_file()
        (cwd / "exstruct-result.json").write_text(
            json.dumps(
                {
                    "version": 1,
                    "draw-page": {"sheets": {"Sheet1": []}},
                    "charts": {"sheets": {"Sheet1": []}},
                }
            ),
            encoding="utf-8",
        )
        return object()

    monkeypatch.setattr(libreoffice.subprocess, "run", _fake_run)
    session = _session(soffice)
    with session:
        draw_payload, chart_payload = session.extract_workbook_payloads(workbook)
        assert session.extract_draw_page_shapes(workbook) == draw_payload
        assert session.extract_chart_geometries(workbook) == chart_payload
        profile = session._temp_profile_dir
        assert profile is not None
        assert len(calls) == 1
        assert calls[0][-1].startswith(
            "vnd.sun.star.script:exstruct_bridge.py$run_in_office"
        )
        assert "-env:UserInstallation=file:///" in calls[0][-2]
        assert run_kwargs[0]["shell"] is False
    assert profile is not None and not profile.exists()


def test_macos_provider_rejects_invalid_result_and_exit_removes_profile(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    monkeypatch.setattr(libreoffice.sys, "platform", "darwin")
    monkeypatch.setattr(libreoffice, "_probe_soffice_runtime", lambda **_kwargs: None)
    soffice = tmp_path / "soffice"
    soffice.touch()

    def _fake_run(_command: list[str], **kwargs: object) -> object:
        cwd = Path(str(kwargs["cwd"]))
        (cwd / "exstruct-result.json").write_text('{"version": 2}', encoding="utf-8")
        return object()

    monkeypatch.setattr(libreoffice.subprocess, "run", _fake_run)
    session = _session(soffice)
    with session:
        profile = session._temp_profile_dir
        with pytest.raises(RuntimeError, match="result schema is invalid"):
            session.extract_workbook_payloads(tmp_path / "book.xlsx")
    assert profile is not None and not profile.exists()


def test_macos_provider_skips_external_python_resolution(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    monkeypatch.setattr(libreoffice.sys, "platform", "darwin")
    monkeypatch.setattr(
        libreoffice,
        "_resolve_python_path",
        lambda _path: pytest.fail("macOS must not resolve an external Python"),
    )
    session = _session(tmp_path / "soffice")
    assert session._python_path is None
    assert session._macos_script_provider is True


def test_macos_provider_timeout_surfaces_and_cleans_profile(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    monkeypatch.setattr(libreoffice.sys, "platform", "darwin")
    monkeypatch.setattr(libreoffice, "_probe_soffice_runtime", lambda **_kwargs: None)
    soffice = tmp_path / "soffice"
    soffice.touch()

    def _timeout(command: list[str], **kwargs: object) -> object:
        raise libreoffice.subprocess.TimeoutExpired(command, float(kwargs["timeout"]))

    monkeypatch.setattr(libreoffice.subprocess, "run", _timeout)
    session = _session(soffice)
    with session:
        profile = session._temp_profile_dir
        with pytest.raises(
            libreoffice.LibreOfficeUnavailableError,
            match="Script Provider extraction timed out",
        ):
            session.extract_workbook_payloads(tmp_path / "book.xlsx")
    assert profile is not None and not profile.exists()


def test_macos_backend_requests_both_payloads_once(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    monkeypatch.setattr(libreoffice.sys, "platform", "darwin")
    calls = 0

    class _Session:
        def extract_workbook_payloads(
            self, file_path: Path
        ) -> tuple[dict[str, list[object]], dict[str, list[object]]]:
            nonlocal calls
            calls += 1
            assert file_path == workbook
            return {}, {}

    workbook = tmp_path / "book.xlsx"
    session = _Session()
    sessions = 0

    def _session_factory() -> object:
        nonlocal sessions
        sessions += 1
        return nullcontext(session)

    backend = LibreOfficeRichBackend(
        workbook,
        session_factory=_session_factory,  # type: ignore[arg-type]
    )

    assert backend._read_chart_geometries() == {}
    assert backend._read_draw_page_shapes() == {}
    assert calls == 1
    assert sessions == 1
