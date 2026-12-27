"""Contract tests for the isolated Issue #167 performance runner."""

import json
from pathlib import Path

from benchmark import issue167_typed
from openpyxl import Workbook
import pytest


def _tiny_workbook(path: Path) -> None:
    workbook = Workbook()
    sheet = workbook.active
    sheet["A1"] = "00123"
    sheet["B1"] = 123
    sheet["C1"] = "NA"
    workbook.save(path)
    workbook.close()


def test_isolated_child_imports_requested_source_and_reports_metrics(
    tmp_path: Path,
) -> None:
    path = tmp_path / "typed-source-probe.xlsx"
    _tiny_workbook(path)
    repository = Path(__file__).resolve().parents[2]

    result = issue167_typed._run_case(
        path, repository, "legacy", False, repeats=1, timeout=60
    )

    assert (
        Path(result["package_file"]).resolve()
        == (repository / "src" / "exstruct" / "__init__.py").resolve()
    )
    assert result["mode"] == "light"
    assert result["cell_value_mode"] == "legacy"
    assert result["output_bytes"] > 0
    assert len(result["output_sha256"]) == 64
    assert len(result["repeated"]) == 1
    assert result["peak_rss_bytes"] is None or result["peak_rss_bytes"] > 0


def test_archived_baseline_source_is_a_separate_tree(tmp_path: Path) -> None:
    source = issue167_typed._archive_source("HEAD", tmp_path)

    assert source["ref"] == "HEAD"
    assert len(source["archive_sha256"]) == 64
    assert (tmp_path / "src" / "exstruct" / "__init__.py").is_file()


def test_source_hash_gate_detects_intervening_edits(tmp_path: Path) -> None:
    source = tmp_path / "src" / "exstruct" / "probe.py"
    source.parent.mkdir(parents=True)
    source.write_text("VALUE = 1\n", encoding="utf-8")

    before = issue167_typed._source_sha256(tmp_path)
    assert issue167_typed._source_sha256(tmp_path) == before
    source.write_text("VALUE = 2\n", encoding="utf-8")
    assert issue167_typed._source_sha256(tmp_path) != before


@pytest.mark.parametrize("installed_version", ["0.10.0", None])
def test_report_survives_missing_distribution_metadata(
    monkeypatch: pytest.MonkeyPatch, installed_version: str | None
) -> None:
    def distribution_version(name: str) -> str:
        assert name == "exstruct"
        if installed_version is None:
            raise issue167_typed.PackageNotFoundError(name)
        return installed_version

    monkeypatch.setattr(issue167_typed, "version", distribution_version)
    monkeypatch.setattr(
        issue167_typed,
        "_archive_source",
        lambda ref, _destination: {"ref": ref},
    )

    report = issue167_typed.run_benchmark([], "HEAD", repeats=1, timeout=60)

    assert report["environment"]["exstruct_version"] == installed_version
    assert (
        json.loads(json.dumps(report))["environment"]["exstruct_version"]
        == installed_version
    )


def test_main_rejects_source_changes_without_replacing_output(
    capsys: pytest.CaptureFixture[str],
    monkeypatch: pytest.MonkeyPatch,
    tmp_path: Path,
) -> None:
    path = tmp_path / "input.xlsx"
    _tiny_workbook(path)
    output = tmp_path / "benchmark.json"
    output.write_text("existing artifact\n", encoding="utf-8")
    hashes = iter(("before", "after"))
    monkeypatch.setattr(
        issue167_typed, "_source_sha256", lambda _repository: next(hashes)
    )
    monkeypatch.setattr(
        issue167_typed,
        "_archive_source",
        lambda ref, _destination: {
            "ref": ref,
            "revision": "baseline-revision",
            "archive_sha256": "archive-hash",
        },
    )
    monkeypatch.setattr(
        issue167_typed,
        "_run_case",
        lambda *_args, **_kwargs: {"output_sha256": "same-output"},
    )

    code = issue167_typed.main(
        [
            "--input",
            str(path),
            "--baseline-ref",
            "HEAD",
            "--repeats",
            "1",
            "--output",
            str(output),
        ]
    )

    assert code == 1
    assert output.read_text(encoding="utf-8") == "existing artifact\n"
    assert "Source changed during benchmark measurement" in capsys.readouterr().err


def test_representative_benchmark_passes_requested_baseline_ref(
    capsys: pytest.CaptureFixture[str],
    monkeypatch: pytest.MonkeyPatch,
    tmp_path: Path,
) -> None:
    from benchmark import performance_fixtures

    fixtures = []
    for name in ("small", "large", "sparse", "style-heavy", "table-heavy"):
        path = tmp_path / f"{name}.xlsx"
        path.touch()
        fixtures.append(path)
    monkeypatch.setattr(
        performance_fixtures, "generate_fixtures", lambda _directory: fixtures
    )
    captured: dict[str, str] = {}

    def fake_run_benchmark(
        _inputs: list[Path], baseline_ref: str, _repeats: int, _timeout: float
    ) -> dict[str, object]:
        captured["baseline_ref"] = baseline_ref
        return {"results": []}

    monkeypatch.setattr(issue167_typed, "run_benchmark", fake_run_benchmark)

    code = issue167_typed.main(
        ["--representative", "--baseline-ref", "HEAD", "--repeats", "1"]
    )

    result = json.loads(capsys.readouterr().out)
    assert code == 0
    assert captured["baseline_ref"] == "HEAD"
    assert len(result["workload_set"]) == 6


def test_formats_option_requires_typed_mode(capsys: pytest.CaptureFixture[str]) -> None:
    with pytest.raises(SystemExit) as error:
        issue167_typed.main(["--input", "unused.xlsx", "--include-cell-formats"])

    assert error.value.code == 2
    assert "requires --cell-value-mode typed" in capsys.readouterr().err


def test_worker_mode_serializes_json(
    capsys: pytest.CaptureFixture[str], tmp_path: Path
) -> None:
    path = tmp_path / "worker.xlsx"
    _tiny_workbook(path)
    repository = Path(__file__).resolve().parents[2]

    code = issue167_typed.main(
        [
            "--worker",
            "--input",
            str(path),
            "--source-root",
            str(repository),
            "--repeats",
            "1",
        ]
    )

    assert code == 0
    payload = json.loads(capsys.readouterr().out)
    assert payload["cell_value_mode"] == "legacy"
    assert payload["output_bytes"] > 0
