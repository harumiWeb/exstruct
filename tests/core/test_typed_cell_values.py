"""Public typed cell-value contract regressions for Issue #167."""

from __future__ import annotations

from collections.abc import Callable
from importlib import util
import json
from pathlib import Path
from typing import Any, cast
from xml.etree import ElementTree as ET
from zipfile import ZipFile

import pytest
from tests.typed_cell_fixture import make_typed_cell_workbook

from exstruct import engine
from exstruct.core import pipeline
from exstruct.models import CellRow, WorkbookData

_MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
HAS_PYYAML = util.find_spec("yaml") is not None
HAS_TOON = util.find_spec("toon") is not None
_SkipIf = Callable[[Callable[..., Any]], Callable[..., Any]]


def _row(workbook: WorkbookData, row_number: int) -> CellRow:
    """Find one emitted row by its 1-based worksheet coordinate."""
    return next(row for row in workbook.sheets["Probe"].rows if row.r == row_number)


def test_fixture_retains_ooxml_type_and_cache_evidence(tmp_path: Path) -> None:
    """Verify the fixture carries distinctions in stored XML, not display text."""
    path = make_typed_cell_workbook(tmp_path / "cell-values.xlsx")
    with ZipFile(path) as archive:
        root = ET.fromstring(archive.read("xl/worksheets/sheet1.xml"))
    cells = {
        node.attrib["r"]: node
        for node in root.findall(f".//{{{_MAIN}}}c")
        if "r" in node.attrib
    }

    assert cells["A2"].attrib["t"] == "s"
    assert cells["C4"].attrib["t"] == "inlineStr"
    assert cells["C4"].find(f"{{{_MAIN}}}is/{{{_MAIN}}}t").text in (None, "")
    assert "E2" not in cells
    assert cells["B4"].attrib["t"] == "e"
    assert cells["B4"].findtext(f"{{{_MAIN}}}v") == "#N/A"
    assert cells["H4"].attrib["t"] == "str"
    assert cells["H4"].find(f"{{{_MAIN}}}v") is not None
    assert cells["I4"].find(f"{{{_MAIN}}}v") is None
    assert cells["O4"].find(f"{{{_MAIN}}}f") is not None
    assert cells["O4"].findtext(f"{{{_MAIN}}}v") == "#N/A"


def test_default_legacy_values_remain_unchanged(tmp_path: Path) -> None:
    """Keep the Issue #145 normalization when typed mode is not requested."""
    path = make_typed_cell_workbook(tmp_path / "cell-values.xlsx")
    workbook = engine.extract_workbook(path, mode="light")

    assert _row(workbook, 2).c == {
        "0": 123,
        "1": 123,
        "2": 123,
        "5": "PO-00123",
        "8": " NA ",
        "9": 0,
        "10": 1.2,
        "11": 123,
        "12": "1E3",
    }
    assert all(row.cell_metadata is None for row in workbook.sheets["Probe"].rows)


def test_typed_mode_preserves_values_types_and_absence(tmp_path: Path) -> None:
    """Distinguish stored text, numbers, errors, blanks and formula caches."""
    path = make_typed_cell_workbook(tmp_path / "cell-values.xlsx")
    workbook = engine.extract_workbook(path, mode="light", cell_value_mode="typed")

    issue_row = _row(workbook, 2)
    assert issue_row.c == {
        "0": "00123",
        "1": 123,
        "2": 123,
        "3": "NA",
        "5": "PO-00123",
        "6": "N/A",
        "7": "NULL",
        "8": " NA ",
        "9": 0,
        "10": "01.20",
        "11": "+123",
        "12": "1E3",
    }
    assert isinstance(issue_row.c["0"], str)
    assert type(issue_row.c["1"]) is int
    assert type(issue_row.c["9"]) is int
    assert "4" not in issue_row.c  # physically absent cell E2
    assert "13" not in issue_row.c  # typed Excel error is metadata-only
    assert issue_row.cell_metadata is not None
    assert issue_row.cell_metadata["13"].kind == "error"
    assert issue_row.cell_metadata["13"].error == "#N/A"

    row4 = _row(workbook, 4)
    assert row4.c["0"] == "rich string"
    assert row4.c["2"] == ""
    assert row4.c["3"] == "   "
    assert type(row4.c["4"]) is bool and row4.c["4"] is True
    assert type(row4.c["5"]) is bool and row4.c["5"] is False
    assert row4.c["6"] == 2  # cached formula value
    assert row4.c["7"] == ""  # cached empty text is present
    assert "8" not in row4.c  # formula with no cached result
    assert row4.cell_metadata is not None
    assert row4.cell_metadata["2"].kind == "text"
    assert row4.cell_metadata["1"].kind == "error"
    assert row4.cell_metadata["1"].error == "#N/A"
    assert row4.c["13"] == "#N/A"
    assert row4.cell_metadata["14"].kind == "error"
    assert row4.cell_metadata["14"].error == "#N/A"
    assert row4.cell_metadata["8"].kind == "formula"
    assert row4.cell_metadata["8"].cache_status == "missing"

    for column, serial, number_format in (
        ("9", 45292, "yyyy-mm-dd"),
        ("10", 0.5, "hh:mm:ss"),
        ("11", 1.5, "[h]:mm:ss"),
    ):
        assert row4.c[column] == serial
        assert row4.cell_metadata[column].kind == "date_serial"
        assert row4.cell_metadata[column].number_format == number_format
        assert row4.cell_metadata[column].date_system == "1900"
    assert row4.c["12"] == "2026-01-02T03:04:05"
    assert row4.cell_metadata["12"].kind == "iso_date"

    assert _row(workbook, 6).c == {"3": "merged"}
    assert _row(workbook, 1000).c == {"0": "sampled"}


def test_format_opt_in_adds_plain_numeric_formats(tmp_path: Path) -> None:
    """Expose display format separately while retaining stored numeric values."""
    path = make_typed_cell_workbook(tmp_path / "cell-values.xlsx")
    workbook = engine.extract_workbook(
        path,
        mode="light",
        cell_value_mode="typed",
        include_cell_formats=True,
    )
    row = _row(workbook, 2)
    assert row.c["0"] == "00123"
    assert row.c["1"] == 123
    assert row.cell_metadata is not None
    assert row.cell_metadata["1"].number_format == "00000"
    assert row.cell_metadata["2"].number_format == "General"


def test_openpyxl_fallback_keeps_typed_cell_contract(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    """Exercise the selected openpyxl fallback and compare its cell output."""
    path = make_typed_cell_workbook(tmp_path / "cell-values.xlsx")
    direct = engine.extract_workbook(path, mode="light", cell_value_mode="typed")

    original = pipeline._run_openpyxl_pipeline
    calls: list[pipeline.ExtractionInputs] = []

    def tracked(inputs: pipeline.ExtractionInputs) -> pipeline.ExtractionResult:
        calls.append(inputs)
        return original(inputs)

    monkeypatch.setattr(pipeline, "_run_openpyxl_pipeline", tracked)
    fallback = engine.extract_workbook(
        path,
        mode="light",
        cell_value_mode="typed",
        include_colors_map=True,
    )

    assert calls
    assert fallback.sheets["Probe"].rows == direct.sheets["Probe"].rows


def test_typed_values_survive_json_file_output(tmp_path: Path) -> None:
    """Check persisted JSON rather than only the in-memory Pydantic model."""
    path = make_typed_cell_workbook(tmp_path / "cell-values.xlsx")
    workbook = engine.extract_workbook(path, mode="light", cell_value_mode="typed")
    output = tmp_path / "typed.json"
    workbook.save(output)

    payload = json.loads(output.read_text(encoding="utf-8"))
    rows = {row["r"]: row for row in payload["sheets"]["Probe"]["rows"]}
    issue_row = rows[2]
    assert issue_row["c"]["0"] == "00123"
    assert type(issue_row["c"]["1"]) is int
    assert issue_row["c"]["10"] == "01.20"
    assert issue_row["c"]["11"] == "+123"
    assert "13" not in issue_row["c"]
    assert issue_row["cell_metadata"]["13"]["error"] == "#N/A"

    formula_row = rows[4]
    assert "2" in formula_row["c"] and formula_row["c"]["2"] == ""
    assert "8" not in formula_row["c"]
    assert formula_row["cell_metadata"]["8"]["cache_status"] == "missing"


@cast(_SkipIf, pytest.mark.skipif(not HAS_PYYAML, reason="pyyaml not installed"))
def test_typed_values_survive_yaml_file_output(tmp_path: Path) -> None:
    """Check persisted YAML cell types and empty text values."""
    import yaml

    path = make_typed_cell_workbook(tmp_path / "cell-values.xlsx")
    workbook = engine.extract_workbook(path, mode="light", cell_value_mode="typed")
    output = tmp_path / "typed.yaml"
    workbook.save(output)

    payload = yaml.safe_load(output.read_text(encoding="utf-8"))
    rows = {row["r"]: row for row in payload["sheets"]["Probe"]["rows"]}
    assert rows[2]["c"]["0"] == "00123"
    assert type(rows[2]["c"]["1"]) is int
    assert rows[2]["c"]["10"] == "01.20"
    assert rows[2]["c"]["11"] == "+123"
    assert rows[2]["c"]["12"] == "1E3"
    assert rows[4]["c"]["2"] == ""
    assert type(rows[4]["c"]["4"]) is bool


@cast(_SkipIf, pytest.mark.skipif(not HAS_TOON, reason="python-toon not installed"))
def test_typed_values_survive_toon_file_output(tmp_path: Path) -> None:
    """Check persisted TOON cell types and empty text values."""
    import toon

    path = make_typed_cell_workbook(tmp_path / "cell-values.xlsx")
    workbook = engine.extract_workbook(path, mode="light", cell_value_mode="typed")
    output = tmp_path / "typed.toon"
    workbook.save(output)

    payload = toon.decode(output.read_text(encoding="utf-8"))
    rows = {row["r"]: row for row in payload["sheets"]["Probe"]["rows"]}
    assert rows[2]["c"]["0"] == "00123"
    assert type(rows[2]["c"]["1"]) is int
    assert rows[2]["c"]["10"] == "01.20"
    assert rows[2]["c"]["11"] == "+123"
    assert rows[2]["c"]["12"] == "1E3"
    assert rows[4]["c"]["2"] == ""
    assert type(rows[4]["c"]["4"]) is bool


def test_date_serial_metadata_tracks_1904_workbook_epoch(tmp_path: Path) -> None:
    """Preserve the workbook epoch with raw numeric date serials."""
    path = make_typed_cell_workbook(
        tmp_path / "cell-values-1904.xlsx", date_system="1904"
    )
    workbook = engine.extract_workbook(path, mode="light", cell_value_mode="typed")
    row4 = _row(workbook, 4)
    assert row4.c["9"] == 45292
    assert row4.cell_metadata is not None
    assert row4.cell_metadata["9"].date_system == "1904"
