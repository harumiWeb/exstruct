"""Excel COM integration tests for typed temporal patch values."""

from __future__ import annotations

from datetime import time, timedelta
from pathlib import Path

from openpyxl import Workbook, load_workbook
import pytest

from exstruct.edit import PatchOp, PatchRequest, patch_workbook

pytestmark = pytest.mark.com


def _create_cell_workbook(path: Path, value: object, number_format: str) -> None:
    workbook = Workbook()
    sheet = workbook.active
    assert sheet is not None
    sheet.title = "Sheet1"
    sheet["A1"] = value
    sheet["A1"].number_format = number_format
    workbook.save(path)
    workbook.close()


@pytest.mark.parametrize(
    ("value", "value_type", "original_format", "expected_format", "expected"),
    [
        ("P1W", "duration", "yyyy-mm-dd", "[h]:mm:ss", timedelta(days=7)),
        ("03:04:05", "date", "[h]:mm:ss", "hh:mm:ss", time(3, 4, 5)),
    ],
)
def test_com_temporal_write_reopens_with_typed_value_and_format(
    tmp_path: Path,
    value: str,
    value_type: str,
    original_format: str,
    expected_format: str,
    expected: time | timedelta,
) -> None:
    source = tmp_path / "source.xlsx"
    output = tmp_path / "output.xlsx"
    _create_cell_workbook(source, "old", original_format)

    result = patch_workbook(
        PatchRequest(
            xlsx_path=source,
            out_dir=tmp_path,
            out_name="output.xlsx",
            ops=[
                PatchOp(
                    op="set_value",
                    sheet="Sheet1",
                    cell="A1",
                    value=value,
                    value_type=value_type,
                )
            ],
            backend="com",
        )
    )

    assert result.error is None
    assert result.engine == "com"
    restored = load_workbook(output)["Sheet1"]["A1"]
    assert restored.value == expected
    assert restored.number_format == expected_format


@pytest.mark.parametrize("conditional_op", ["set_value_if", "set_formula_if"])
def test_com_duration_expectation_matches_for_both_conditional_ops(
    tmp_path: Path, conditional_op: str
) -> None:
    source = tmp_path / "source.xlsx"
    output = tmp_path / "output.xlsx"
    _create_cell_workbook(source, timedelta(days=7), "[h]:mm:ss")
    operation: dict[str, object] = {
        "op": conditional_op,
        "sheet": "Sheet1",
        "cell": "A1",
        "expected": "P1W",
        "expected_type": "duration",
    }
    if conditional_op == "set_value_if":
        operation["value"] = "updated"
        expected_value = "updated"
    else:
        operation["formula"] = "=1+1"
        expected_value = "=1+1"

    result = patch_workbook(
        PatchRequest(
            xlsx_path=source,
            out_dir=tmp_path,
            out_name="output.xlsx",
            ops=[PatchOp.model_validate(operation)],
            backend="com",
        )
    )

    assert result.error is None
    assert result.engine == "com"
    assert result.patch_diff[0].status == "applied"
    assert (
        load_workbook(output, data_only=False)["Sheet1"]["A1"].value == expected_value
    )
