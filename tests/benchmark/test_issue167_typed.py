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
    source = issue167_typed._archive_source("69ed56c", tmp_path)

    assert source["ref"] == "69ed56c"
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
