"""Real Excel/LibreOffice mode checks for stored typed cell values."""

from __future__ import annotations

from pathlib import Path
from typing import Literal

import pytest
from tests.typed_cell_fixture import make_typed_cell_workbook

from exstruct import extract_workbook
from exstruct.core import integrate, pipeline


@pytest.mark.com
@pytest.mark.parametrize("mode", ["standard", "verbose"])
def test_excel_mode_preserves_file_typed_values(
    tmp_path: Path,
    monkeypatch: pytest.MonkeyPatch,
    mode: Literal["standard", "verbose"],
) -> None:
    """Check real COM success as well as cell parity with the pure file reader."""
    path = make_typed_cell_workbook(tmp_path / "typed-runtime.xlsx")
    expected = extract_workbook(
        path,
        mode="light",
        cell_value_mode="typed",
        include_cell_links=mode == "verbose",
    )
    results: list[pipeline.PipelineResult] = []
    original = integrate.run_extraction_pipeline

    def capture(inputs: pipeline.ExtractionInputs) -> pipeline.PipelineResult:
        result = original(inputs)
        results.append(result)
        return result

    monkeypatch.setattr(integrate, "run_extraction_pipeline", capture)
    actual = integrate.extract_workbook(
        path,
        mode=mode,
        cell_value_mode="typed",
        include_colors_map=False,
        include_formulas_map=True,
    )
    assert results[0].state.com_attempted
    assert results[0].state.com_succeeded
    assert actual.sheets["Probe"].rows == expected.sheets["Probe"].rows


@pytest.mark.libreoffice
def test_libreoffice_mode_preserves_file_typed_values(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    """Verify UNO enrichment succeeds while typed cells keep their file values."""
    path = make_typed_cell_workbook(tmp_path / "typed-runtime.xlsx")
    expected = extract_workbook(path, mode="light", cell_value_mode="typed")
    results: list[pipeline.PipelineResult] = []
    original = integrate.run_extraction_pipeline

    def capture(inputs: pipeline.ExtractionInputs) -> pipeline.PipelineResult:
        result = original(inputs)
        results.append(result)
        return result

    monkeypatch.setattr(integrate, "run_extraction_pipeline", capture)
    actual = integrate.extract_workbook(
        path, mode="libreoffice", cell_value_mode="typed"
    )
    assert results[0].state.fallback_reason is None
    assert actual.sheets["Probe"].rows == expected.sheets["Probe"].rows
